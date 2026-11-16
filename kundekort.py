"""#295 (v1.58.0, PR A1): kundekortet bygget på Navision-debitorer – model, import, handlinger og opgradering.

Ejerens krav 1–30 (godkendt 10-11-2026 kl. 09:37), beslutningerne E1–E9 (10-11-2026) og designet (spec + tillæg 1–3,
godkendt 10-11-2026 kl. 14:18). Hvor tillæggene er uenige, gælder tillæg 3.

Grundregler:
* Navision-debitoren er grundstenen. Ét debitornummer = én kunde med sine egne linjer (krav 1). Koncernen er selv en
  debitor: den øverste debitor (krav 2). Præcis to niveauer (krav 3).
* Importen træffer ingen beslutninger (krav 6): hvert debitornummer står på sit eget kundekort, indtil teamet lægger det
  under eller sammen med et andet. QS-importen registrerer kun kildefelterne (Debitor Navn, Look-Up Customer Name,
  KoncernRelation og Spærret) i kk_debitors. Uden de nye Navision-kolonner virker alt, blot uden Navision-forslag (krav 24).
* Ciscos GU og konti styrer ikke strukturen (krav 8). Ciscos adresse, End Customer Party ID og Party Name bruges aldrig (E1).
* Teamets handlinger (krav 9, E7, E8, E4): Læg under, Læg sammen, Løsn, Del op, Flyt, Læg alle under (kun Navision-forslag, én
  koncern ad gangen), Ikke samme koncern (afvis forslag) og fortryd, Placér Cisco-konto uden debitor, Placér/Knyt aftale.
  Alt kan kun tilføjes til: en fjernet kobling markeres med tid og person (triggere forhindrer sletning). Hver handling
  logges i aktivitetsloggen i samme transaktion (én hændelse pr. debitor/konto/aftale). Ret: Koncernstruktur (app.py).
* Et forslag ændrer intet, før brugeren vælger det (krav 10). Kilder: KoncernRelation, samme Look-Up Customer Name i QS,
  mulig dublet i Navision (samme navn i samme koncern); Ciscos konti kun som støtte.
* Spærret, mulig dublet og fejl i Navisions koncernrelation er kun oplysninger (krav 3, 11, 12) – ingen tal ændres.
* En linjes debitor (E7): QS-linjens Debitor Nummer (sikkert QS-match, qs_id), ellers Cisco-kontoens placering fra fanen Uden
  debitor (gælder også nye linjer på kontoen). QS vinder altid for den enkelte linje. Status, kommentar, booking og
  periodehistorik følger linjen – aldrig debitoren.
* Kontakter, noter og kortets ansvarlige hører til debitoren (E2): cust_groups-rækken 'DEB:<nr>' og
  customer_contacts.debitor_no. Kundekortets ansvarlige (trin 7) er den øverste debitors.
* Rækkefølgen for ansvarlig (E5) står i `derive`: fast regel (#229: Kun debitor → Hele koncernen → Cisco-konto) → QS → PMC-arket
  → samme Cisco-konto → samme debitor → samme Navision-koncern → Kundekartotek → tilbud. Uafgjort i trin 5 springer trin 6 over.
* Kilden til Navision-felterne kan skiftes fra QS til et Navision-udtræk senere (krav 23): kk_debitors.src. Strukturen
  (kk_links), placeringerne og teamets valg er uafhængige af kilden.

Opgraderingen (E2, E3, krav 21) kører én gang ved opstart (`upgrade`): et gammelt kundekort med debitornumre (Kundematch)
→ kortets øvrige debitorer lægges under hoveddebitoren (kilde 'kundematch'); kontakter, noter, kortets ansvarlige,
navnekoblinger og aliaser hører fremover til hoveddebitoren (kk_upgrade + nye rækker – de gamle rækker omskrives ikke);
kortregler (#229) → "Hele koncernen"-regel på hoveddebitoren med samme person; øvrige kortregler ophører (markeres, slettes
aldrig); #228's "Knyt til" for en Cisco-konto → kontoens placering. Gamle kort uden debitornummer vises ikke (slettes aldrig).
"""
import collections
import datetime
import hashlib
import json
import secrets
import sqlite3
import threading
import time
import uuid

import activity
import blanks
from recon import NOT_TAKEOVER_SQL, TAKEOVER_RULE, TAKEOVER_SQL   # #261: takeover-reglen står kun i recon

UPGRADE_TAG = 'opgradering (#295)'
SRC_SAME_DEBITOR = 'Samme debitor'                  # E5 trin 5 (afløser "Samme kunde (andre Cisco-konti)")
SRC_SAME_KONCERN = 'Samme Navision-koncern'         # E5 trin 6 (afløser "Samme koncern" på Ciscos GU)
SRC_CARD = 'Kundekartotek'                          # E5 trin 7: den øverste debitors ansvarlige
SUG_LABELS = {'nav': 'Navisions koncernrelation', 'lookup': 'Samme navn i QS (samlet manuelt)', 'dub': 'Mulig dublet i Navision'}
LINK_SOURCES = {'user': 'lagt her af en bruger', 'nav': 'Navisions koncernrelation', 'kundematch': 'fra Kundematch', 'lookup': 'samme navn i QS',
                'dub': 'mulig dublet i Navision', 'undo': 'fortrudt'}
ACTIONS = ('under', 'merge', 'release', 'split', 'move', 'under_all', 'reject', 'unreject', 'undo',
           'place_account', 'release_account', 'sub_place', 'sub_link', 'sub_release')
DEPTH = 6            # vagt mod cirkler i gamle/forkerte koblinger (to niveauer er reglen)


class Conflict(ValueError):
    """Strukturen er ændret, siden handlingen blev vist (fx fortryd efter en senere ændring) – intet er gemt."""


def _now():
    return datetime.datetime.now().isoformat(timespec='seconds')


def clean(v):
    """Et felt fra QS/Navision: trimmet; tommarkører (#252) er tomme."""
    return str(blanks.clean(str(v or '').strip()) or '')


# v1.59.3 (ejerens svar 12-11-2026): Spærret har i Navisions fil værdierne Alle, Nej og N/A. "Nej", tom og en tommarkør (#252,
# fx N/A) = ikke spærret; alt andet (Alle, Faktura, Levering …) = spærret. Reglen står kun her (blocked_value).
NOT_BLOCKED = ('nej',)


def blocked_value(v):
    """Spærret-feltet som programmet bruger det: tom = ikke spærret, ellers Navisions tekst (fx "Alle")."""
    x = clean(v)
    return '' if x.casefold() in NOT_BLOCKED else x


def name_key(v):
    return ' '.join(clean(v).casefold().split())


# ---------------------------------------------------------------- lageret

_TABLES = {
    # Kildefelterne pr. debitor (QS i dag, et Navision-udtræk senere – krav 23). Rækker slettes aldrig; en tom celle
    # sletter aldrig et gemt navn. nav=1: KoncernRelation/Spærret kom fra en fil med kolonnerne (ellers ukendt).
    'kk_debitors': "debitor_no TEXT PRIMARY KEY, name TEXT NOT NULL DEFAULT '', lookup_name TEXT NOT NULL DEFAULT '', "
                   "koncern_rel TEXT NOT NULL DEFAULT '', blocked TEXT NOT NULL DEFAULT '', nav INTEGER NOT NULL DEFAULT 0, "
                   "src TEXT NOT NULL DEFAULT 'qs', first_seen TEXT, updated TEXT, first_import INTEGER, last_import INTEGER",
    # Teamets struktur: kind 'under' (debitoren hører til koncernen target_no) eller 'merge' (samme kunde som target_no).
    'kk_links': "id INTEGER PRIMARY KEY, debitor_no TEXT NOT NULL, kind TEXT NOT NULL, target_no TEXT NOT NULL, "
                "source TEXT NOT NULL DEFAULT 'user', op TEXT NOT NULL DEFAULT '', added TEXT, actor TEXT NOT NULL DEFAULT '', "
                "removed TEXT, removed_by TEXT NOT NULL DEFAULT '', removed_op TEXT NOT NULL DEFAULT ''",
    # Afviste forslag ("Ikke samme koncern") – kommer ikke igen, før nogen fortryder afvisningen.
    'kk_rejects': "id INTEGER PRIMARY KEY, sug_key TEXT NOT NULL, debitor_no TEXT NOT NULL DEFAULT '', target_no TEXT NOT NULL DEFAULT '', "
                  "kind TEXT NOT NULL DEFAULT '', op TEXT NOT NULL DEFAULT '', added TEXT, actor TEXT NOT NULL DEFAULT '', "
                  "removed TEXT, removed_by TEXT NOT NULL DEFAULT '', removed_op TEXT NOT NULL DEFAULT ''",
    # Cisco-konto uden debitor placeret på en debitor (E7: gælder kontoens nuværende og nye linjer uden QS-debitor).
    'kk_acc_places': "id INTEGER PRIMARY KEY, customer_id TEXT NOT NULL, debitor_no TEXT NOT NULL, source TEXT NOT NULL DEFAULT 'user', "
                     "op TEXT NOT NULL DEFAULT '', added TEXT, actor TEXT NOT NULL DEFAULT '', removed TEXT, "
                     "removed_by TEXT NOT NULL DEFAULT '', removed_op TEXT NOT NULL DEFAULT ''",
    # Aftale (Subscription ID) placeret på en koncern (kind 'koncern') eller knyttet til en debitor (kind 'debitor') – E4.
    'kk_sub_links': "id INTEGER PRIMARY KEY, sub_id TEXT NOT NULL, kind TEXT NOT NULL, target_no TEXT NOT NULL, "
                    "source TEXT NOT NULL DEFAULT 'user', op TEXT NOT NULL DEFAULT '', added TEXT, actor TEXT NOT NULL DEFAULT '', "
                    "removed TEXT, removed_by TEXT NOT NULL DEFAULT '', removed_op TEXT NOT NULL DEFAULT ''",
    # Opgraderingen (E2): det gamle kundekort (koncern.py-nøgle) -> hoveddebitoren. Oplysningerne følger via denne tabel.
    'kk_upgrade': "old_key TEXT PRIMARY KEY, debitor_no TEXT NOT NULL, at TEXT",
    'kk_meta': 'k TEXT PRIMARY KEY, v TEXT',
}
_ACTIVE_UNIQUE = {'kk_links': 'debitor_no', 'kk_acc_places': 'customer_id', 'kk_sub_links': 'sub_id'}


def setup(c_or_db):
    if isinstance(c_or_db, sqlite3.Connection):
        _setup(c_or_db)
        return
    with sqlite3.connect(c_or_db) as c:
        _setup(c)


def _setup(c):
    activity.setup(c)
    for t, cols in _TABLES.items():
        c.execute(f'CREATE TABLE IF NOT EXISTS {t} ({cols})')
    for t, col in _ACTIVE_UNIQUE.items():
        c.execute(f'CREATE UNIQUE INDEX IF NOT EXISTS {t}_one ON {t}({col}) WHERE removed IS NULL')
    c.execute('CREATE INDEX IF NOT EXISTS kk_links_target ON kk_links(target_no)')
    c.execute('CREATE INDEX IF NOT EXISTS kk_links_op ON kk_links(op)')
    for t in ('kk_debitors', 'kk_links', 'kk_rejects', 'kk_acc_places', 'kk_sub_links', 'kk_upgrade'):
        c.execute(f"CREATE TRIGGER IF NOT EXISTS {t}_no_delete BEFORE DELETE ON {t} BEGIN SELECT RAISE(ABORT,'Kundekortets historik kan ikke slettes'); END")
    # E2: kontakter hører til debitoren (ny kolonne – den gamle group_key bevares uændret til sporbarhed)
    cols = {r[1] for r in c.execute('PRAGMA table_info(customer_contacts)')}
    if cols and 'debitor_no' not in cols:
        c.execute("ALTER TABLE customer_contacts ADD COLUMN debitor_no TEXT NOT NULL DEFAULT ''")


def _bump(c):
    c.execute("INSERT INTO kk_meta(k,v) VALUES('rev','1') ON CONFLICT(k) DO UPDATE SET v=CAST(CAST(v AS INTEGER)+1 AS TEXT)")


def rev(c):
    try:
        r = c.execute("SELECT v FROM kk_meta WHERE k='rev'").fetchone()
        return r[0] if r else '0'
    except sqlite3.OperationalError:
        return '-'


def _meta(c, k, default=''):
    try:
        r = c.execute('SELECT v FROM kk_meta WHERE k=?', (k,)).fetchone()
        return r[0] if r else default
    except sqlite3.OperationalError:
        return default


def _set_meta(c, k, v):
    c.execute('INSERT INTO kk_meta(k,v) VALUES(?,?) ON CONFLICT(k) DO UPDATE SET v=excluded.v', (k, str(v)))


def nav_known(c):
    """Krav 24: True, når mindst én indlæst fil havde Navisions kolonne KoncernRelation."""
    return _meta(c, 'nav_cols') == '1'


# ---------------------------------------------------------------- registrering af debitorer (import – ingen beslutninger)

NAV_FIELDS = ('koncern_rel', 'blocked')


def _file_debitors(records, present):
    """Pr. debitornummer i filen: navn, Look-Up Customer Name, KoncernRelation og Spærret. Står der forskellige værdier for
    samme debitor i filen, ændres feltet ikke (intet gættes – samme princip som #259)."""
    vals = collections.defaultdict(lambda: collections.defaultdict(collections.Counter))
    for r in records:
        no = clean(r.get('debitor_no'))
        if not no:
            continue
        v = vals[no]
        for f, k in (('debitor_name', 'name'), ('lookup_customer', 'lookup_name'), ('koncern_rel', 'koncern_rel'), ('blocked', 'blocked')):
            x = blocked_value(r.get(f)) if k == 'blocked' else clean(r.get(f))
            if k in ('koncern_rel', 'blocked'):
                if f in present:
                    v[k][x] += 1          # med kolonnen: en tom celle betyder "ingen relation" / "ikke spærret"
            elif x:
                v[k][x] += 1
    out = {}
    for no, v in vals.items():
        d = {}
        for k, cnt in v.items():
            if len(cnt) == 1:
                d[k] = next(iter(cnt))
            else:
                d[k] = None               # flere forskellige -> intet ændres
        out[no] = d
    return out


def _registry(c):
    try:
        return {r[0]: dict(zip(('no', 'name', 'lookup_name', 'koncern_rel', 'blocked', 'nav', 'src'), r[:4] + (blocked_value(r[4]),) + r[5:]))
                for r in c.execute('SELECT debitor_no,name,lookup_name,koncern_rel,blocked,nav,src FROM kk_debitors')}
    except sqlite3.OperationalError:
        return {}


def _merged_registry(reg, filed, present):
    """Registret efter en fil (ren beregning – bruges af både forhåndsvisning og gem). Returnerer (nyt register, nye numre)."""
    out = {k: dict(v) for k, v in reg.items()}
    new = []
    has_nav = 'koncern_rel' in present
    for no, d in filed.items():
        cur = out.get(no)
        if cur is None:
            cur = out[no] = {'no': no, 'name': '', 'lookup_name': '', 'koncern_rel': '', 'blocked': '', 'nav': 0, 'src': 'qs'}
            new.append(no)
        for k in ('name', 'lookup_name'):
            if d.get(k):
                cur[k] = d[k]
        if has_nav:
            for k in NAV_FIELDS:
                if k in d and d[k] is not None:
                    cur[k] = d[k]
            cur['nav'] = 1
    return out, new


def present_fields(missing_columns):
    """Felter, som filen havde (QS-forhåndsvisningens missing_columns er overskrifterne, der manglede)."""
    import qs
    miss = set(missing_columns or ())
    return {k for k, h in qs.HEADERS.items() if h not in miss}


def import_plan(c, records, present, plan=None):
    """Hvad en QS-fil gør ved kundekortene – samme beregning i forhåndsvisningen og ved gem (tal i forhåndsvisningen = tal
    efter gem). Skriver intet."""
    reg = _registry(c)
    filed = _file_debitors(records, present)
    after, new = _merged_registry(reg, filed, present)
    links = _links(c)
    rejected = _rejected(c)
    before = {s['key'] for s in suggestions(State(reg, links)) if s['key'] not in rejected}
    st_after = State(after, links)
    sugs = [s for s in suggestions(st_after) if s['key'] not in rejected]
    return {'debitors': len(filed), 'new': len(new), 'new_list': sorted(new),
            'suggestions_new': sum(1 for s in sugs if s['key'] not in before),
            'nav_errors': sum(1 for no in filed if no in st_after.errors),
            'moved': _moved_lines(c, plan or []), 'nav_columns': 'koncern_rel' in present,
            '_after': after, '_filed': filed}


def _moved_lines(c, plan):
    """E7: Cisco-linjer (i det senest byggede overblik), hvis QS-linje får et andet debitornummer med denne fil."""
    ids = []
    for p in plan:
        if p.get('old_id') is None:
            continue
        for f, old, new in p.get('changes') or ():
            if f == 'debitor_no' and clean(old) and clean(new) and clean(old) != clean(new):
                ids.append(p['old_id'])
    if not ids:
        return 0
    try:
        return c.execute("SELECT COUNT(*) FROM renewal_rows WHERE src='cisco' AND qs_id IN (SELECT value FROM json_each(?))",
                         (json.dumps(ids),)).fetchone()[0]
    except sqlite3.OperationalError:
        return 0


def register_import(c, records, import_id, present, plan=None):
    """Til qs.confirm (samme transaktion): registrér filens debitorer og felter. Ingen sammenlægning, ingen flytning,
    ingen kobling – hvert nyt debitornummer er sit eget kundekort (krav 6). Returnerer tallene til importens log."""
    _setup(c)
    p = import_plan(c, records, present, plan)
    now = _now()
    for no, d in p['_after'].items():
        if no not in p['_filed']:
            continue
        c.execute('INSERT INTO kk_debitors(debitor_no,name,lookup_name,koncern_rel,blocked,nav,src,first_seen,updated,first_import,last_import) '
                  "VALUES(?,?,?,?,?,?,'qs',?,?,?,?) ON CONFLICT(debitor_no) DO UPDATE SET name=excluded.name,lookup_name=excluded.lookup_name,"
                  'koncern_rel=excluded.koncern_rel,blocked=excluded.blocked,nav=excluded.nav,updated=excluded.updated,last_import=excluded.last_import',
                  (no, d['name'], d['lookup_name'], d['koncern_rel'], d['blocked'], d['nav'], now, now, import_id, import_id))
    if p['nav_columns']:
        _set_meta(c, 'nav_cols', '1')
    _set_meta(c, 'moved_last_qs', p['moved'])
    _bump(c)
    return {k: v for k, v in p.items() if not k.startswith('_') and k != 'new_list'}


def backfill(c):
    """Første opstart efter #295: debitorer fra de gemte QS-linjer og fra Kundematch (cust_debitors) registreres, så alle
    kendte debitornumre har deres eget kundekort. Kun tilføjelse – kendte numre ændres ikke."""
    _setup(c)
    have = set(_registry(c))
    now = _now()
    seen = {}
    try:
        lc = 'lookup_customer' if 'lookup_customer' in {r[1] for r in c.execute('PRAGMA table_info(qs_lines)')} else "''"
        for no, name, look, imp in c.execute(f"SELECT debitor_no,debitor_name,{lc},COALESCE(last_import,0) FROM qs_lines ORDER BY COALESCE(last_import,0),id"):
            no = clean(no)
            if no:
                d = seen.setdefault(no, {'name': '', 'lookup_name': '', 'imp': imp})
                if clean(name):
                    d['name'] = clean(name)
                if clean(look):
                    d['lookup_name'] = clean(look)
                d['imp'] = max(d['imp'] or 0, imp or 0)
    except sqlite3.OperationalError:
        pass
    try:
        lc = 'lookup_name' if 'lookup_name' in {r[1] for r in c.execute('PRAGMA table_info(cust_debitors)')} else "''"
        for no, name, look in c.execute(f'SELECT debitor_no,qs_name,{lc} FROM cust_debitors WHERE removed IS NULL ORDER BY id'):
            no = clean(no)
            if no and no not in seen:
                seen[no] = {'name': clean(name), 'lookup_name': clean(look), 'imp': None}
    except sqlite3.OperationalError:
        pass
    n = 0
    for no, d in seen.items():
        if no in have:
            continue
        c.execute("INSERT INTO kk_debitors(debitor_no,name,lookup_name,src,first_seen,updated,first_import,last_import) VALUES(?,?,?,'qs',?,?,?,?)",
                  (no, d['name'], d['lookup_name'], now, now, d['imp'], d['imp']))
        n += 1
    if n:
        _bump(c)
    return n


# ---------------------------------------------------------------- strukturen

def _links(c):
    try:
        return {r[0]: {'id': r[1], 'kind': r[2], 'target': r[3], 'source': r[4], 'op': r[5], 'added': r[6], 'actor': r[7]}
                for r in c.execute('SELECT debitor_no,id,kind,target_no,source,op,added,actor FROM kk_links WHERE removed IS NULL')}
    except sqlite3.OperationalError:
        return {}


def _rejected(c):
    try:
        return {r[0] for r in c.execute('SELECT sug_key FROM kk_rejects WHERE removed IS NULL')}
    except sqlite3.OperationalError:
        return set()


class State:
    """Debitorer + teamets koblinger -> koncern (øverste debitor) og række (sammenlagte debitorer = én række)."""

    def __init__(self, reg, links):
        self.reg, self.links = reg, links
        self._top, self._head = {}, {}
        self.errors = _nav_errors(reg)

    def known(self, no):
        return no in self.reg

    def head(self, no):
        """Rækken, debitoren står på (en sammenlagt debitor står på den andens række)."""
        if no in self._head:
            return self._head[no]
        cur, seen = no, set()
        while True:
            l = self.links.get(cur)
            if not l or l['kind'] != 'merge' or l['target'] in seen or len(seen) > DEPTH:
                break
            seen.add(cur)
            cur = l['target']
        self._head[no] = cur
        return cur

    def top(self, no):
        """Koncernen (den øverste debitor). En debitor uden kobling er sin egen koncern (krav 6)."""
        if no in self._top:
            return self._top[no]
        cur, seen = self.head(no), set()
        while True:
            l = self.links.get(cur)
            if not l or l['target'] in seen or len(seen) > DEPTH:
                break
            seen.add(cur)
            cur = self.head(l['target']) if l['kind'] == 'merge' else l['target']
        self._top[no] = cur
        return cur

    def members(self):
        """{koncern: [debitorer]} for alle kendte debitorer (også dem uden linjer)."""
        out = collections.defaultdict(list)
        for no in self.reg:
            out[self.top(no)].append(no)
        for t in list(out):
            out[t].sort(key=lambda n: (n != t, n))
        return out

    def name(self, no):
        d = self.reg.get(no) or {}
        return d.get('name') or ''


def _nav_errors(reg):
    """Krav 3: fejl i Navisions koncernrelation – en debitor peger på en debitor, der selv peger videre, to peger på hinanden,
    eller en øverste debitor (som andre peger på) har selv en relation. Kun oplysning; intet forslag for de berørte."""
    rel = {no: d['koncern_rel'] for no, d in reg.items() if d.get('nav') and d.get('koncern_rel') and d['koncern_rel'] != no}
    pointed = collections.defaultdict(list)
    for no, p in rel.items():
        pointed[p].append(no)
    err = {}
    for no, p in rel.items():
        if p in rel:   # p peger selv videre (kæde eller hinanden)
            err[no] = {'kind': 'chain', 'to': p, 'next': rel[p]}
    for p, srcs in pointed.items():
        if p in rel and p not in err:
            err[p] = {'kind': 'top_has_rel', 'to': rel[p], 'from': sorted(srcs)}
    return err


def suggestions(st, rejected=frozenset()):
    """Forslag (krav 10) – ændrer intet. Hvert forslag: key, kind, subject (debitoren, der skal flyttes), target (koncern),
    sources, text. Peger to kilder på samme placering, vises ét forslag med begge kilder."""
    out = {}

    def add(kind, key, subject, target, text, extra=None):
        if key in rejected:
            return
        k2 = (subject, target, 'merge' if kind == 'dub' else 'under')
        s = out.get(k2)
        if s:
            s['sources'].append(kind)
            s['keys'].append(key)
            s['texts'].append(text)
            return
        out[k2] = dict({'key': key, 'keys': [key], 'kind': kind, 'sources': [kind], 'subject': subject, 'target': target,
                        'action': 'merge' if kind == 'dub' else 'under', 'texts': [text]}, **(extra or {}))

    # 1 · Navisions koncernrelation: debitor -> den koncern, relationens debitor står i
    for no, d in sorted(st.reg.items()):
        p = d.get('koncern_rel') if d.get('nav') else ''
        if not p or p == no or no in st.errors or p not in st.reg:
            continue
        h = st.head(no)
        if h != no:
            continue                      # sammenlagt: rækken flyttes samlet fra hovedet
        t = st.top(p)
        if st.top(no) == t or t == no:
            continue
        add('nav', f'nav|{no}|{p}', no, t, f'KoncernRelation på debitor {no} peger på {p}.')
    # 2 · samme Look-Up Customer Name i QS: koncernerne med samme værdi foreslås samlet under den, der har flest debitorer
    groups = collections.defaultdict(set)
    for no, d in st.reg.items():
        v = name_key(d.get('lookup_name'))
        if v:
            groups[v].add(st.top(no))
    size = collections.Counter(st.top(n) for n in st.reg)
    for v, tops in sorted(groups.items()):
        if len(tops) < 2:
            continue
        pref = min(tops, key=lambda t: (-size[t], t))
        for t in sorted(tops - {pref}):
            label = next((st.reg[n]['lookup_name'] for n in st.reg if name_key(st.reg[n].get('lookup_name')) == v), v)
            add('lookup', f'lookup|{t}|{v}', t, pref, f'Debitorerne har Look-Up Customer Name "{label}" i QS.',
                {'choose_top': sorted(tops)})
    # 3 · mulig dublet: to aktive (ikke spærrede) debitorer med samme navn i samme koncern, ikke allerede lagt sammen
    for t, nos in st.members().items():
        byname = collections.defaultdict(list)
        for no in nos:
            d = st.reg[no]
            if name_key(d.get('name')) and not clean(d.get('blocked')):
                byname[name_key(d['name'])].append(no)
        for nm, dl in byname.items():
            heads = sorted({st.head(n) for n in dl})
            if len(heads) < 2:
                continue
            for i, a in enumerate(heads):
                for b in heads[i + 1:]:
                    # koncernens øverste debitor lægges aldrig ind i en anden; ellers lægges det højeste nummer ind i det laveste
                    subj, tgt = (a, b) if b == t else (b, a)
                    add('dub', f'dub|{a}|{b}', subj, tgt, f'{a} og {b} har samme navn i samme koncern.')
    return sorted(out.values(), key=lambda s: (s['target'], s['subject']))


def dublets(st):
    """Krav 12: debitorer med mærket "Mulig dublet i Navision" (uanset afvisning – det er en oplysning)."""
    out = set()
    for s in suggestions(st):
        if 'dub' in s['sources']:
            out |= {s['subject'], s['target']}
    return out


def load(c):
    return State(_registry(c), _links(c))


# ---------------------------------------------------------------- linjernes debitor (til renewal._rebuild)

def account_places(c):
    try:
        return {r[0]: {'no': r[1], 'source': r[2], 'added': r[3], 'actor': r[4], 'id': r[5]} for r in c.execute(
            'SELECT customer_id,debitor_no,source,added,actor,id FROM kk_acc_places WHERE removed IS NULL')}
    except sqlite3.OperationalError:
        return {}


def acc(r):
    """#261: den Cisco-konto, programmet må koble på for en linje – tom for en takeover-række (recon.TAKEOVER_RULE), så dens
    maskerede kunde-ID hverken giver eller får ansvarlig, placering eller kontoregel. Står samme ID på en almindelig række,
    bruges det dér som før."""
    if r.get('rule') == TAKEOVER_RULE:
        return ''
    return str(r.get('acc_id') if r.get('acc_id') is not None else (r.get('customer_id') or '')).strip()


def takeover_only(c, accounts):
    """#261: de af kontiene, der i Ciscos seneste data KUN står på takeover-rækker (maskeret kunde-ID). En konto uden rækker i
    seneste eksport er ikke med (intet at afgøre). Kun læsning – bruger indekset på end_customer_id."""
    accs = sorted({str(a or '').strip() for a in accounts if str(a or '').strip()})
    out = set()
    for k in range(0, len(accs), 500):
        part = accs[k:k + 500]
        try:
            tot = collections.Counter()
            for cid, n, nt in c.execute(f"SELECT end_customer_id,COUNT(*),SUM(CASE WHEN {TAKEOVER_SQL} THEN 1 ELSE 0 END) FROM ccwr_lines "
                                        f"WHERE in_latest=1 AND end_customer_id IN ({','.join('?' * len(part))}) GROUP BY end_customer_id", part):
                k_ = str(cid or '').strip()
                tot[k_] += n - (nt or 0)
            out |= {k_ for k_, rest in tot.items() if rest == 0}
        except sqlite3.OperationalError:
            return set()
    return out


TAKEOVER_ONLY_TEXT = 'Cisco-kontoen findes kun på takeover-linjer hos Cisco og kan ikke placeres.'


def line_debitors(c, rows):
    """E7: r['deb_no']/r['deb_src'] for Cisco-linjer: QS-linjens Debitor Nummer (sikkert match, r['qs_id']) vinder altid;
    ellers Cisco-kontoens placering; ellers ingen debitor. Skriver intet."""
    qno = {}
    if any(r.get('qs_id') for r in rows):
        try:
            qno = {r[0]: clean(r[1]) for r in c.execute('SELECT id,debitor_no FROM qs_lines')}
        except sqlite3.OperationalError:
            qno = {}
    places = account_places(c)
    for r in rows:
        r['deb_no'], r['deb_src'] = '', ''
        if r.get('src') != 'cisco':
            continue
        no = qno.get(r.get('qs_id')) if r.get('qs_id') else ''
        if no:
            r['deb_no'], r['deb_src'] = no, 'qs'
            continue
        p = places.get(acc(r))   # #261: aldrig en takeover-rækkes maskerede kunde-ID
        if p:
            r['deb_no'], r['deb_src'] = p['no'], 'placed'


def deb_owners(c):
    """Trin 7 (E2/E5): ansvarlig og note pr. debitor ('DEB:<nr>' i cust_groups; ellers det gamle kort via opgraderingen)."""
    out = {}
    try:
        old = {r[0]: r[1] for r in c.execute('SELECT old_key,debitor_no FROM kk_upgrade')}
        stored = {r[0]: r[1] for r in c.execute("SELECT key,owner FROM cust_groups WHERE owner<>''")}
    except sqlite3.OperationalError:
        return out
    for k, no in old.items():
        if stored.get(k):
            out.setdefault(no, stored[k])
    for k, o in stored.items():
        if k.startswith('DEB:'):
            out[k[4:]] = o      # debitorens egen række vinder over det gamle kort
    return out


def card_owner(counts, starts):
    """#228 (beslutning 6): flest linjer; lige mange -> seneste startdato; stadig lige/startdato mangler -> None."""
    if not counts:
        return None
    top = max(counts.values())
    tied = sorted(o for o, n in counts.items() if n == top)
    if len(tied) == 1:
        return tied[0]
    dates = [starts.get(o, '') for o in tied]
    if not all(dates):
        return None
    best = max(dates)
    win = [o for o, d in zip(tied, dates) if d == best]
    return win[0] if len(win) == 1 else None


def derive(rows, st, rules, owners, canon=lambda v: v):
    """E5: trin 4–7 og de faste regler (#229) for rækker, der allerede har ansvarlig fra QS/PMC-arket i r['owner'].
    Sætter r['owner'], r['owner_src'], r['owner_auto'], r['owner_auto_src'], r['card_key'] (koncernen) og r['deb_row'].
    Samme funktion bruges af ombygningen og af forhåndsvisningen "n linjer får en anden ansvarlig" (ingen to beregninger)."""
    import owner_rules
    by_acc = collections.defaultdict(collections.Counter)
    by_row = collections.defaultdict(collections.Counter)
    by_kon = collections.defaultdict(collections.Counter)
    st_row, st_kon = collections.defaultdict(dict), collections.defaultdict(dict)
    for r in rows:
        no = r.get('deb_no') or ''
        r['deb_row'] = st.head(no) if no else ''
        r['card_key'] = st.top(no) if no else ''
        if r.get('src') != 'cisco' or not r.get('owner'):
            continue
        if acc(r):   # #261: takeover-rækker er hverken kilde ...
            by_acc[acc(r)][r['owner']] += 1
        if no:
            start = str(r.get('_start') or '')[:10]
            for cnt, sts, k in ((by_row, st_row, r['deb_row']), (by_kon, st_kon, r['card_key'])):
                cnt[k][r['owner']] += 1
                if start > sts[k].get(r['owner'], ''):
                    sts[k][r['owner']] = start
    for r in rows:
        if r.get('src') != 'cisco' or r.get('owner'):
            continue
        cid, row, kon = acc(r), r['deb_row'], r['card_key']   # #261: ... eller modtager i trin "Samme Cisco-konto"
        if cid and by_acc.get(cid):
            r['owner'], r['owner_src'] = by_acc[cid].most_common(1)[0][0], 'Samme Cisco-konto'
            continue
        who = None
        if row and by_row.get(row):
            who = card_owner(by_row[row], st_row[row])
            if who:
                r['owner'], r['owner_src'] = who, SRC_SAME_DEBITOR
                continue
            # uafgjort efter startdato: ingen gæt – trin 6 springes over (#228); trin 7 er intet gæt
        elif kon and by_kon.get(kon):
            who = card_owner(by_kon[kon], st_kon[kon])
            if who:
                r['owner'], r['owner_src'] = who, SRC_SAME_KONCERN
                continue
        if kon and owners.get(kon):
            r['owner'], r['owner_src'] = canon(owners[kon]), SRC_CARD
    for r in rows:
        r['owner_auto'], r['owner_auto_src'] = r.get('owner') or '', r.get('owner_src') or ''
        if r.get('src') != 'cisco':
            continue
        rule = owner_rules.effective_for(r, rules)
        if rule:
            r['owner'], r['owner_src'] = canon(rule['owner']), owner_rules.SRC


# ---------------------------------------------------------------- forhåndsvisning af ændret ansvarlig (E3)

def _impact_rows(c, tops, debs):
    cols = ('rid', 'src', 'customer', 'customer_id', 'deb_no', 'owner_qp', 'owner_qp_src', 'start10', 'minor', 'instance', 'serial',
            'end_iso', 'owner', 'owner_src', 'category', 'product', 'rule', 'acc_id')
    sel = ("SELECT rid,src,customer,customer_id,COALESCE(deb_no,''),COALESCE(owner_qp,''),COALESCE(owner_qp_src,''),COALESCE(start10,''),"
           "minor,instance,serial,end_iso,owner,owner_src,category,product,COALESCE(rule,''),COALESCE(acc_id,'') FROM renewal_rows WHERE src='cisco' AND ")
    try:
        first = [dict(zip(cols, x)) for x in c.execute(sel + "(card_key IN (SELECT value FROM json_each(?)) OR deb_no IN (SELECT value FROM json_each(?)))",
                                                         (json.dumps(sorted(tops)), json.dumps(sorted(debs))))]
    except sqlite3.OperationalError:
        return []
    have = {r['rid'] for r in first}
    accs = sorted({acc(r) for r in first if acc(r)})
    extra = [dict(zip(cols, x)) for x in c.execute(sel + 'acc_id IN (SELECT value FROM json_each(?))', (json.dumps(accs),))
             if x[0] not in have]
    for r in extra:
        r['_ctx'] = True          # kun med for "samme Cisco-konto" (trin 4) – tælles ikke
    return first + extra


def _final(c, rows, st, rules, owners, canon, qlinks):
    import renewal
    work = []
    for r in rows:
        w = dict(r, owner=r['owner_qp'], owner_src=r['owner_qp_src'], _start=r['start10'])
        work.append(w)
    derive(work, st, rules, owners, canon)
    out = {}
    for w in work:
        o, s = w['owner'], w['owner_src']
        if not o and not w.get('minor'):
            qo = renewal.quote_owner(w, qlinks)
            if qo:
                o, s = canon(qo[0]), 'Tilbud ' + qo[1]
        out[w['rid']] = (o or '', s or '')
    return out


def owner_impact(c, st_before, st_after, rules_before=None, rules_after=None, subjects=()):
    """E3: "n linjer får en anden ansvarlig" – linjer, hvis ansvarlige er forskellig efter handlingen. Regnes med samme
    funktion som ombygningen (derive + tilbuddets ansvarlige som sidste udvej). Returnerer {n, lines (højst 20), changes}."""
    import owner_rules
    import pmc
    import renewal
    tops, debs = set(), set()
    for st in (st_before, st_after):
        mem = st.members()
        for s in subjects:
            tops.add(st.top(s))
        for t in list(tops):
            debs |= set(mem.get(t, ()))
    for s in subjects:
        debs.add(s)
    rows = _impact_rows(c, tops, debs)
    if not rows:
        return {'n': 0, 'lines': [], 'changes': []}
    rb = rules_before if rules_before is not None else owner_rules.rules(c)
    ra = rules_after if rules_after is not None else rb
    owners = deb_owners(c)
    canon = renewal._employees(c)
    qlinks = pmc.quote_links_c(c)
    a = _final(c, rows, st_before, rb, owners, canon, qlinks)
    b = _final(c, rows, st_after, ra, owners, canon, qlinks)
    ch = [r for r in rows if not r.get('_ctx') and a[r['rid']][0] != b[r['rid']][0]]
    moves = collections.Counter((a[r['rid']][0], b[r['rid']][0]) for r in ch)
    return {'n': len(ch), 'rids': [r['rid'] for r in ch],
            'changes': [{'from': f, 'to': t, 'n': n} for (f, t), n in sorted(moves.items(), key=lambda x: -x[1])],
            'lines': [{'rid': r['rid'], 'customer': r['customer'], 'product': r['product'], 'serial': r['serial'], 'instance': r['instance'],
                       'end_iso': r['end_iso'], 'from': a[r['rid']][0], 'to': b[r['rid']][0]} for r in ch[:20]]}


# ---------------------------------------------------------------- handlinger (teamets valg på kundekortet)

def _clean_no(d, k):
    v = clean(d.get(k))
    if len(v) > 40:
        raise ValueError('Ugyldigt debitornummer')
    return v


def _add_link(c, no, kind, target, source, op, actor, now):
    c.execute('INSERT INTO kk_links(debitor_no,kind,target_no,source,op,added,actor) VALUES(?,?,?,?,?,?,?)',
              (no, kind, target, source, op, now, actor or ''))


def _remove_link(c, no, op, actor, now):
    c.execute('UPDATE kk_links SET removed=?,removed_by=?,removed_op=? WHERE debitor_no=? AND removed IS NULL', (now, actor or '', op, no))


class _Plan:
    """Ændringerne i en handling – regnes på en kopi af strukturen (forhåndsvisning) og skrives samlet (gem)."""

    def __init__(self, st):
        self.st = st
        self.links = {k: dict(v) for k, v in st.links.items()}
        self.ops = []          # ('remove', no) / ('add', no, kind, target, source)
        self.events = []       # (action, no, old, new, details)

    def remove(self, no):
        if no in self.links:
            self.links.pop(no)
            self.ops.append(('remove', no))

    def add(self, no, kind, target, source):
        self.remove(no)
        self.links[no] = {'kind': kind, 'target': target, 'source': source}
        self.ops.append(('add', no, kind, target, source))

    def after(self):
        return State(self.st.reg, self.links)


def _need(st, no):
    if not no:
        raise ValueError('Vælg en debitor')
    if not st.known(no):
        raise ValueError(f'Debitor {no} findes ikke i kundekartoteket')


def _plan_under(p, no, target, source='user', event='kk_under'):
    st = p.after()
    _need(st, no)
    _need(st, target)
    if st.head(no) != no:
        raise ValueError(f'Debitor {no} er lagt sammen med {st.head(no)}. Del dem op først, eller flyt rækken.')
    t = st.top(target)
    if t != target:
        raise ValueError(f'Debitor {target} ligger selv under {t}. Vælg den øverste debitor.')
    if t == no:
        raise ValueError('En debitor kan ikke lægges under sig selv')
    old = st.top(no)
    if old == t:
        raise ValueError(f'Debitor {no} ligger allerede under {t}')
    children = sorted(k for k, l in p.links.items() if l['kind'] == 'under' and l['target'] == no)
    p.add(no, 'under', t, source)
    for ch in children:               # to niveauer (krav 3): debitorerne under følger med og står direkte under koncernen
        p.add(ch, 'under', t, source)
    p.events.append((event, no, old if old != no else '', t, {'children': children, 'source': source}))


def _plan_merge(p, no, into):
    st = p.after()
    _need(st, no)
    _need(st, into)
    if no == into:
        raise ValueError('Vælg en anden debitor')
    if st.head(no) != no or st.head(into) != into:
        raise ValueError('Debitoren er allerede lagt sammen med en anden. Del den op først.')
    if st.top(no) != st.top(into):
        raise ValueError('Læg først debitoren under samme koncern.')
    if st.top(no) == no:
        raise ValueError('Koncernens øverste debitor kan ikke lægges ind i en anden. Vælg den anden vej.')
    merged = sorted(k for k, l in p.links.items() if l['kind'] == 'merge' and l['target'] == no)
    p.add(no, 'merge', into, 'user')
    for m in merged:
        p.add(m, 'merge', into, 'user')
    p.events.append(('kk_merge', no, '', into, {'koncern': st.top(into), 'with': merged}))


def _plan_release(p, no):
    st = p.after()
    _need(st, no)
    l = p.links.get(no)
    if not l:
        raise ValueError(f'Debitor {no} er ikke lagt under en koncern')
    if l['kind'] == 'merge':
        raise ValueError(f'Debitor {no} er lagt sammen med {l["target"]}. Brug "Del op…".')
    p.remove(no)
    p.events.append(('kk_release', no, l['target'], '', {'source': l.get('source', '')}))


def _plan_split(p, no):
    st = p.after()
    _need(st, no)
    l = p.links.get(no)
    if not l or l['kind'] != 'merge':
        raise ValueError(f'Debitor {no} er ikke lagt sammen med en anden')
    t = st.top(no)
    p.remove(no)
    if t != no:
        p.add(no, 'under', t, 'user')
    p.events.append(('kk_split', no, l['target'], '', {'koncern': t}))


def _plan_move(p, no, target):
    st = p.after()
    _need(st, no)
    l = p.links.get(no)
    if not l or l['kind'] != 'under':
        raise ValueError(f'Debitor {no} ligger ikke under en koncern. Brug "Læg under en koncern…".')
    _plan_under(p, no, target, 'user', 'kk_move')


def plan_action(c, d):
    """Forhåndsvisning af en strukturhandling (skriver intet): resultatet, beskeden og "n linjer får en anden ansvarlig"."""
    act = str(d.get('action') or '')
    st = load(c)
    p = _Plan(st)
    no, target = _clean_no(d, 'debitor'), _clean_no(d, 'target')
    if act == 'under':
        _plan_under(p, no, target, str(d.get('source') or 'user') if d.get('source') in ('nav', 'lookup') else 'user')
    elif act == 'merge':
        _plan_merge(p, no, target)
    elif act == 'release':
        _plan_release(p, no)
    elif act == 'split':
        _plan_split(p, no)
    elif act == 'move':
        _plan_move(p, no, target)
    elif act == 'under_all':
        _need(st, no)
        if st.top(no) != no:
            raise ValueError('Vælg koncernens øverste debitor')
        rej = _rejected(c)
        todo = [s for s in suggestions(st, rej) if s['action'] == 'under' and 'nav' in s['sources'] and s['target'] == no]
        if not todo:
            raise ValueError('Der er ingen forslag fra Navisions koncernrelation til denne koncern')
        for s in todo:
            _plan_under(p, s['subject'], no, 'nav')
        skipped = [s for s in suggestions(st, rej) if s['target'] == no and 'nav' not in s['sources']]
        errs = [e for e in st.errors if st.reg[e].get('koncern_rel') in st.reg and st.top(st.reg[e]['koncern_rel']) == no]
        p.skipped = {'other_sources': len(skipped), 'nav_errors': len(errs)}
    else:
        raise ValueError('Ukendt handling')
    after = p.after()
    subjects = {e[1] for e in p.events} | {o[1] for o in p.ops}
    imp = owner_impact(c, st, after, subjects=subjects)
    return p, {'action': act, 'events': [{'action': e[0], 'debitor': e[1], 'from': e[2], 'to': e[3], 'details': e[4]} for e in p.events],
               'owner_change': imp, 'skipped': getattr(p, 'skipped', None), 'check': _check(c)}


def _check(c):
    """Kontrolnøgle: strukturen er uændret siden forhåndsvisningen."""
    try:
        r = c.execute('SELECT COUNT(*),COALESCE(MAX(id),0),COALESCE(MAX(removed),"") FROM kk_links').fetchone()
        return f'{rev(c)}|{r[0]}|{r[1]}|{r[2]}'
    except sqlite3.OperationalError:
        return '-'


def _write_plan(c, p, op, actor, now):
    for o in p.ops:
        if o[0] == 'remove':
            _remove_link(c, o[1], op, actor, now)
        else:
            _remove_link(c, o[1], op, actor, now)
            _add_link(c, o[1], o[2], o[3], o[4], op, actor, now)


def _log(c, action, no, old, new, details, actor, customer=''):
    activity.log(c, action, 'debitor', no, field='struktur', old=old or '', new=new or '', customer=customer,
                 details=details, actor=actor or None)


def _tx(db, fn):
    c = sqlite3.connect(db, timeout=30, isolation_level=None)
    try:
        _setup(c)
        c.execute('BEGIN IMMEDIATE')
        res = fn(c)
        c.execute('COMMIT')
        return res
    except BaseException:
        if c.in_transaction:
            c.execute('ROLLBACK')
        raise
    finally:
        c.close()


def _after_change(db):
    import renewal
    try:
        renewal.rebuild(db)   # overblikket (ansvarlig, koncern) følger strukturen med det samme
    except Exception:
        pass


def act(db, d, actor=''):
    """Udfør en handling. Strukturhandlinger regnes igen inde i skrivelåsen; har strukturen ændret sig siden
    forhåndsvisningen (kontrolnøgle), gemmes intet (Conflict). Alt eller intet: koblinger og aktivitetslog i samme transaktion."""
    a = str(d.get('action') or '')
    if a not in ACTIONS:
        raise ValueError('Ukendt handling')
    import renewal
    renewal.rebuild(db)

    def run(c):
        now, op = _now(), uuid.uuid4().hex[:16]
        if a in ('under', 'merge', 'release', 'split', 'move', 'under_all'):
            p, prev = plan_action(c, d)
            if d.get('check') and str(d['check']) != prev['check']:
                raise Conflict('Kundestrukturen er ændret, mens du havde vinduet åbent. Se forhåndsvisningen igen.')
            _write_plan(c, p, op, actor, now)
            for e in p.events:
                _log(c, e[0], e[1], e[2], e[3], dict(e[4], op=op, lines_changed_owner=prev['owner_change']['n']), actor, p.st.name(e[1]))
            _bump(c)
            return dict(prev, ok=True, op=op)
        if a == 'reject':
            return _reject(c, d, op, actor, now)
        if a == 'unreject':
            return _unreject(c, d, op, actor, now)
        if a == 'undo':
            return _undo(c, d, op, actor, now)
        if a in ('place_account', 'release_account'):
            return _account(c, a, d, op, actor, now)
        return _sub(c, a, d, op, actor, now)
    res = _tx(db, run)
    _after_change(db)
    return res


def _reject(c, d, op, actor, now):
    key = str(d.get('key') or '')[:300]
    st = load(c)
    s = next((x for x in suggestions(st, _rejected(c)) if key in x['keys']), None)
    if not s:
        raise Conflict('Forslaget findes ikke længere')
    for k in s['keys']:
        c.execute('INSERT INTO kk_rejects(sug_key,debitor_no,target_no,kind,op,added,actor) VALUES(?,?,?,?,?,?,?)',
                  (k, s['subject'], s['target'], k.split('|')[0], op, now, actor or ''))
    _log(c, 'kk_suggestion_rejected', s['subject'], '', s['target'], {'keys': s['keys'], 'sources': s['sources'], 'op': op}, actor, st.name(s['subject']))
    _bump(c)
    return {'ok': True, 'op': op}


def _unreject(c, d, op, actor, now):
    rid = int(d.get('id') or 0)
    r = c.execute('SELECT sug_key,debitor_no,target_no FROM kk_rejects WHERE id=? AND removed IS NULL', (rid,)).fetchone()
    if not r:
        raise Conflict('Afvisningen findes ikke længere')
    c.execute('UPDATE kk_rejects SET removed=?,removed_by=?,removed_op=? WHERE id=?', (now, actor or '', op, rid))
    _log(c, 'kk_suggestion_restored', r[1], r[2], '', {'key': r[0], 'op': op}, actor)
    _bump(c)
    return {'ok': True, 'op': op}


_UNDO_TABLES = (('kk_links', 'debitor_no', ('kind', 'target_no', 'source')), ('kk_acc_places', 'customer_id', ('debitor_no', 'source')),
                ('kk_sub_links', 'sub_id', ('kind', 'target_no', 'source')), ('kk_rejects', 'sug_key', ('debitor_no', 'target_no', 'kind')))


def _structure_faults(links):
    """De koblinger, der bryder strukturens regler (krav 3): en debitor lagt under en debitor, der selv har en kobling
    (tre niveauer eller en ring – fx A under B og B under A), en sammenlægning ind i en debitor, der selv er lagt sammen
    med en anden, eller en kobling til sig selv. Det er de samme regler, som Læg under og Læg sammen kontrollerer."""
    out = set()
    for no, l in links.items():
        t = l['target']
        tl = links.get(t)
        if t == no:
            out.add((no, l['kind'], t))
        elif l['kind'] == 'merge':
            if tl and tl['kind'] == 'merge':
                out.add((no, 'merge', t))
        elif tl:
            out.add((no, l['kind'], t))
    return out


def _undo(c, d, op, actor, now):
    """Fortryd en handling (beskeden "… Fortryd"): det, handlingen tilføjede, markeres fjernet, og det, den fjernede,
    tilføjes igen som nye rækker. Kun når intet er ændret siden (ellers Conflict). Én hændelse pr. debitor/konto/aftale.
    Review AFL-298-2: den samlede struktur efter fortrydelsen kontrolleres, før der gemmes. Giver fortrydelsen en kobling,
    der bryder strukturens regler (fx en ring, fordi en anden debitor siden er lagt under den løsnede), gemmes intet."""
    target = str(d.get('op') or '')[:40]
    if not target:
        raise ValueError('Mangler handlingen, der skal fortrydes')
    done = 0
    msg = 'Handlingen kan ikke fortrydes, fordi der er ændret noget bagefter. Ret det på kundekortet i stedet.'
    faults_before = _structure_faults(_links(c))
    for t, key, cols in _UNDO_TABLES:
        # Rækker, handlingen både tilføjede og selv fjernede (mellemtrin), er hverken tilføjet eller fjernet
        added = c.execute(f'SELECT id,{key},removed FROM {t} WHERE op=? AND removed_op<>?', (target, target)).fetchall()
        gone = c.execute(f'SELECT id,{key},{",".join(cols)} FROM {t} WHERE removed_op=? AND op<>?', (target, target)).fetchall()
        if any(r[2] is not None for r in added):
            raise Conflict(msg)
        mine = {x[1] for x in added}
        if t != 'kk_rejects':
            for r in gone:
                if r[1] not in mine and c.execute(f'SELECT 1 FROM {t} WHERE {key}=? AND removed IS NULL', (r[1],)).fetchone():
                    raise Conflict(msg)
        for r in added:
            c.execute(f'UPDATE {t} SET removed=?,removed_by=?,removed_op=? WHERE id=?', (now, actor or '', op, r[0]))
        orig = {}
        for r in sorted(gone, key=lambda x: x[0]):
            orig.setdefault(r[1], r)      # den oprindelige kobling (den første, handlingen fjernede)
        for k, r in orig.items():
            if t == 'kk_rejects':
                c.execute('INSERT INTO kk_rejects(sug_key,debitor_no,target_no,kind,op,added,actor) VALUES(?,?,?,?,?,?,?)',
                          (k, r[2], r[3], r[4], op, now, actor or ''))
            else:
                c.execute(f'INSERT INTO {t}({key},{",".join(cols)},op,added,actor) VALUES(?,{",".join("?" * len(cols))},?,?,?)',
                          (k,) + tuple(r[2:]) + (op, now, actor or ''))
        for k in sorted(mine | set(orig)):
            no = k if t == 'kk_links' else ''
            _log(c, 'kk_undone', no or k, '', '', {'table': t, 'undone_op': target, 'op': op}, actor)
            done += 1
    if not done:
        raise Conflict('Handlingen findes ikke')
    # Hele strukturen, som den ville blive (skrevet i transaktionen, men ikke gemt): nye brud = afvis, alt rulles tilbage
    if _structure_faults(_links(c)) - faults_before:
        raise Conflict('Handlingen kan ikke fortrydes, fordi kundestrukturen er ændret bagefter, og fortrydelsen ville give '
                       'en ugyldig struktur (fx to debitorer under hinanden). Ret det på kundekortet i stedet.')
    _bump(c)
    return {'ok': True, 'op': op, 'undone': target}


def _account(c, a, d, op, actor, now):
    cid = clean(d.get('customer_id'))[:60]
    if not cid:
        raise ValueError('Vælg en Cisco-konto')
    cur = account_places(c).get(cid)
    if a == 'release_account':
        if not cur:
            raise ValueError('Cisco-kontoen er ikke placeret')
        c.execute('UPDATE kk_acc_places SET removed=?,removed_by=?,removed_op=? WHERE customer_id=? AND removed IS NULL', (now, actor or '', op, cid))
        _log(c, 'kk_account_released', cur['no'], cid, '', {'customer_id': cid, 'op': op}, actor)
    else:
        no = _clean_no(d, 'debitor')
        st = load(c)
        _need(st, no)
        if takeover_only(c, [cid]):   # #261: et maskeret kunde-ID kan ikke placeres
            raise ValueError(TAKEOVER_ONLY_TEXT)
        if cur and cur['no'] == no:
            raise ValueError(f'Cisco-kontoen er allerede placeret på {no}')
        c.execute('UPDATE kk_acc_places SET removed=?,removed_by=?,removed_op=? WHERE customer_id=? AND removed IS NULL', (now, actor or '', op, cid))
        c.execute("INSERT INTO kk_acc_places(customer_id,debitor_no,source,op,added,actor) VALUES(?,?,'user',?,?,?)", (cid, no, op, now, actor or ''))
        _log(c, 'kk_account_placed', no, cur['no'] if cur else '', no, {'customer_id': cid, 'op': op}, actor, st.name(no))
    _bump(c)
    return {'ok': True, 'op': op}


def _sub(c, a, d, op, actor, now):
    sid = clean(d.get('sub_id'))[:80]
    if not sid:
        raise ValueError('Vælg en aftale')
    known = c.execute('SELECT 1 FROM sub_rows WHERE sub_id=?', (sid,)).fetchone() if _has(c, 'sub_rows') else None
    if not known:
        raise ValueError('Aftalen findes ikke')
    cur = c.execute('SELECT kind,target_no FROM kk_sub_links WHERE sub_id=? AND removed IS NULL', (sid,)).fetchone()
    c.execute('UPDATE kk_sub_links SET removed=?,removed_by=?,removed_op=? WHERE sub_id=? AND removed IS NULL', (now, actor or '', op, sid))
    old = f'{cur[0]}:{cur[1]}' if cur else ''
    if a == 'sub_release':
        if not cur:
            raise ValueError('Aftalen er ikke knyttet eller placeret')
        _log(c, 'kk_sub_released', cur[1], old, '', {'sub_id': sid, 'op': op}, actor)
    else:
        no = _clean_no(d, 'debitor' if a == 'sub_link' else 'target')
        st = load(c)
        _need(st, no)
        kind = 'debitor' if a == 'sub_link' else 'koncern'
        if kind == 'koncern':
            no = st.top(no)
        c.execute("INSERT INTO kk_sub_links(sub_id,kind,target_no,source,op,added,actor) VALUES(?,?,?,'user',?,?,?)", (sid, kind, no, op, now, actor or ''))
        _log(c, 'kk_sub_linked' if kind == 'debitor' else 'kk_sub_placed', no, old, f'{kind}:{no}', {'sub_id': sid, 'op': op}, actor, st.name(no))
    _bump(c)
    return {'ok': True, 'op': op}


def _has(c, t):
    return bool(c.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (t,)).fetchone())


# ---------------------------------------------------------------- Subscriptions (E4)

def subs(c, st=None):
    """E4: hver aftale (Subscription ID) én gang: knyttet til en debitor (teamets valg), placeret på en koncern (teamets valg),
    automatisk på en koncern (kun når ALLE aftalens Cisco-kontos linjer med debitor ligger i samme koncern), eller "uden sikker
    kunde" med koncernen med flest linjer som forslag. Skriver intet."""
    st = st or load(c)
    out = {}
    if not _has(c, 'sub_rows'):
        return out
    acc_of = {}
    try:
        for sid, cid in c.execute("SELECT contract_id,end_customer_id FROM ccwr_lines WHERE in_latest=1 AND category='subscription' "
                                  f"AND COALESCE(contract_id,'')<>'' AND {NOT_TAKEOVER_SQL} ORDER BY line_key"):   # #261
            acc_of.setdefault(str(sid).strip().upper(), str(cid or '').strip())
    except sqlite3.OperationalError:
        pass
    lines = collections.defaultdict(collections.Counter)      # konto -> koncern -> antal linjer med debitor
    debl = collections.defaultdict(collections.Counter)       # konto -> række (debitor) -> antal
    try:
        # #261 (E4): takeover-rækker tæller ikke, når en aftale placeres ud fra sin Cisco-kontos linjer (acc_id er tom for dem)
        for cid, no, n in c.execute("SELECT acc_id,deb_no,COUNT(*) FROM renewal_rows WHERE src='cisco' AND COALESCE(deb_no,'')<>'' "
                                    "AND COALESCE(acc_id,'')<>'' GROUP BY acc_id,deb_no"):
            lines[cid][st.top(no)] += n
            debl[cid][st.head(no)] += n
    except sqlite3.OperationalError:
        pass
    links = {}
    try:
        links = {r[0]: {'kind': r[1], 'target': r[2], 'added': r[3], 'actor': r[4], 'op': r[5]} for r in c.execute(
            'SELECT sub_id,kind,target_no,added,actor,op FROM kk_sub_links WHERE removed IS NULL')}
    except sqlite3.OperationalError:
        pass
    for (sid,) in c.execute('SELECT DISTINCT sub_id FROM sub_rows'):
        sid = str(sid or '').strip()
        if not sid:
            continue
        cid = acc_of.get(sid.upper(), '')
        kon = lines.get(cid, collections.Counter())
        dl = debl.get(cid, collections.Counter())
        sug_deb = next(iter(dl)) if len(dl) == 1 else ''
        x = {'sub_id': sid, 'account': cid, 'koncerns': dict(kon), 'debitor': '', 'koncern': '', 'how': '', 'reason': '', 'suggest': '',
             'suggest_debitor': sug_deb, 'suggest_lines': sum(dl.values()) if sug_deb else 0}
        l = links.get(sid)
        if l and l['kind'] == 'debitor' and st.known(l['target']):
            x.update(debitor=l['target'], koncern=st.top(l['target']), how='linked', by=l['actor'], at=l['added'], op=l['op'])
        elif l and l['kind'] == 'koncern' and st.known(l['target']):
            x.update(koncern=st.top(l['target']), how='placed', by=l['actor'], at=l['added'], op=l['op'])
        elif len(kon) == 1:
            x.update(koncern=next(iter(kon)), how='auto')
        else:
            x['how'] = 'unsure'
            x['reason'] = 'no_account' if not cid else ('spread' if kon else 'no_debitor')
            if kon:
                top = max(kon.values())
                best = sorted(k for k, n in kon.items() if n == top)
                x['suggest'] = best[0] if len(best) == 1 else ''
        out[sid] = x
    return out


# ---------------------------------------------------------------- aflæsning (til Kundekartoteket i A2 og testene)

def _line_counts(c, st):
    lines, openn = collections.Counter(), collections.Counter()
    try:
        import renewal
        import statuses
        for no, cat_st, nav in c.execute(f"SELECT deb_no,customer_status,nav FROM renewal_rows WHERE {renewal.work_where()} AND COALESCE(deb_no,'')<>''"):
            lines[no] += 1
            st_ = (cat_st or '').strip()
            opt = statuses.is_optout(nav)
            if not statuses.is_booked(st_, opt) and not statuses.is_closed(st_, opt):
                openn[no] += 1
    except sqlite3.OperationalError:
        pass
    return lines, openn


def cards(db, q=''):
    """Kundekortene: én pr. koncern (øverste debitor) med debitorerne under. Kun læsning."""
    with sqlite3.connect(db) as c:
        st = load(c)
        rej = _rejected(c)
        sugs = suggestions(st, rej)
        lines, openn = _line_counts(c, st)
        dub = dublets(st)
        q = name_key(q)
        out = []
        for t, nos in st.members().items():
            rows = []
            for no in nos:
                d = st.reg[no]
                l = st.links.get(no)
                rows.append({'no': no, 'name': d['name'], 'lookup_name': d['lookup_name'], 'blocked': d['blocked'], 'head': st.head(no),
                             'link': l and {'kind': l['kind'], 'target': l['target'], 'source': l['source'], 'by': l['actor'], 'at': l['added'], 'op': l['op']},
                             'lines': lines.get(no, 0), 'open': openn.get(no, 0), 'dublet': no in dub, 'nav_error': st.errors.get(no)})
            hay = ' '.join(f"{r['no']} {r['name']} {r['lookup_name']}" for r in rows).casefold()
            if q and q not in hay:
                continue
            out.append({'key': t, 'name': st.name(t) or t, 'debitors': rows, 'lines': sum(r['lines'] for r in rows),
                        'suggestions': [s for s in sugs if s['target'] == t or s['subject'] in nos]})
        out.sort(key=lambda x: (x['name'].casefold(), x['key']))
        return {'cards': out, 'total': len(out), 'nav_columns': nav_known(c)}


def uden_debitor(db):
    """Fanen Uden debitor (afsnit 7 + tillæg 3 afsnit 4 B): Cisco-konti med linjer uden debitor (med forslag) og aftaler uden
    sikker kunde (E4). Linjer = hovedlinjer. Kun læsning."""
    with sqlite3.connect(db) as c:
        st = load(c)
        no_deb, with_deb, info = _acc_matrix(c)
        usug = _uden_suggest(no_deb, with_deb, st)
        gu_top = _gu_by_top(c, st)
        out = []
        sample = _acc_lines(c, list(no_deb))   # #324
        for cid, a in sorted(no_deb.items(), key=lambda x: (x[1]['name'].casefold(), x[0])):
            sug, n = usug.get(cid, ('', 0))
            support = ''
            if not sug and a['gu']:   # kun støtte: en debitor med linjer under samme Cisco-koncern (GU)
                tops = sorted(t for t, g in gu_top.items() if a['gu'] in g)
                if len(tops) == 1:
                    support = tops[0]
            out.append({'customer_id': cid, 'name': a['name'], 'gu': a['gu'], 'lines': a['n'], 'suggest': sug, 'suggest_name': st.name(sug),
                        'suggest_lines': n, 'support': support, 'support_name': st.name(support), 'sample': sample[cid],
                        **_acc_basis(cid, a['n'], with_deb, st, sug)})
        sx = []
        for x in subs(c, st).values():
            if x['how'] != 'unsure':
                continue
            x = dict(x, account_name=info.get(x['account'], {}).get('name', ''), suggest_name=st.name(x['suggest']),
                     koncern_names={k: st.name(k) for k in x['koncerns']}, suggest_debitor_name=st.name(x['suggest_debitor']))
            sx.append(x)
        try:
            meta = {r[0]: {'offer': r[1] or '', 'renewal': r[2] or '', 'customer': r[3] or ''} for r in c.execute(
                'SELECT sub_id,MAX(offer),MAX(renewal),MAX(customer) FROM sub_rows GROUP BY sub_id')}
        except sqlite3.OperationalError:
            meta = {}
        for x in sx:
            x.update(meta.get(x['sub_id'], {}))
        sx.sort(key=lambda x: x['sub_id'])
        places = account_places(c)
        dead = takeover_only(c, places)   # #261: "Gælder ikke – kun takeover-linjer"
        return {'accounts': out, 'lines': sum(a['n'] for a in no_deb.values()), 'subs': sx,
                'placed': [dict(v, customer_id=k, debitor_name=st.name(v['no']), takeover_only=k in dead) for k, v in sorted(places.items())],
                'qs_saved': _has(c, 'qs_lines') and bool(c.execute('SELECT 1 FROM qs_lines LIMIT 1').fetchone())}


def struktur(db):
    """Kundestruktur (afløser Kundematch-kassen): tal til teamet. Kun læsning."""
    with sqlite3.connect(db) as c:
        st = load(c)
        rej = _rejected(c)
        sugs = suggestions(st, rej)
        try:
            no_deb = c.execute("SELECT COUNT(*) FROM renewal_rows WHERE src='cisco' AND minor=0 AND COALESCE(deb_no,'')='' "
                               "AND COALESCE(rule,'')<>'takeover'").fetchone()[0]   # #261
        except sqlite3.OperationalError:
            no_deb = 0
        sx = subs(c, st)
        n_links = c.execute('SELECT COUNT(*) FROM kk_links WHERE removed IS NULL').fetchone()[0] if _has(c, 'kk_links') else 0
        n_km = c.execute("SELECT COUNT(*) FROM kk_links WHERE removed IS NULL AND source='kundematch'").fetchone()[0] if _has(c, 'kk_links') else 0
        return {'suggestions': len(sugs), 'cards_with_suggestions': len({s['target'] for s in sugs}), 'lines_without_debitor': no_deb,
                'dublets': len(dublets(st)), 'nav_errors': len(st.errors), 'team_links': n_links, 'from_kundematch': n_km,
                'subs_unsure': sum(1 for x in sx.values() if x['how'] == 'unsure'), 'moved_last_qs': int(_meta(c, 'moved_last_qs', '0') or 0),
                'nav_columns': nav_known(c), 'debitors': len(st.reg), 'koncerns': len(st.members()),
                'owner_changes_upgrade': upgrade_owner_changes(c)}


# ---------------------------------------------------------------- opgraderingen (E2, E3, krav 21)

def upgrade(db):
    """Én gang ved første opstart efter #295. Intet slettes og intet i de gamle tabeller omskrives, undtagen at gamle
    #229-kortregler markeres ophørt (removed_at – de slettes aldrig). Anden opstart gør ingenting. Returnerer tallene."""
    c = sqlite3.connect(db, timeout=30, isolation_level=None)
    try:
        _setup(c)
        if _meta(c, 'upgraded'):
            return None
        c.execute('BEGIN IMMEDIATE')
        if _meta(c, 'upgraded'):
            c.execute('ROLLBACK')
            return None
        res = _upgrade(c)
        _set_meta(c, 'upgraded', _now())
        _bump(c)
        c.execute('COMMIT')
        return res
    except BaseException:
        if c.in_transaction:
            c.execute('ROLLBACK')
        raise
    finally:
        c.close()


def _upgrade(c):
    import owner_rules
    owner_rules.setup(c)
    now = _now()
    added = backfill(c)
    res = {'debitors_registered': added, 'cards': 0, 'under': 0, 'owners': 0, 'notes': 0, 'contacts': 0, 'name_links': 0,
           'aliases': 0, 'rules_koncern': 0, 'rules_stopped': 0, 'accounts': 0}
    try:
        debs = collections.defaultdict(list)
        for no, gk, prim, src, added_at in c.execute('SELECT debitor_no,group_key,is_primary,source,added FROM cust_debitors WHERE removed IS NULL ORDER BY id'):
            no = clean(no)
            if no:
                debs[gk].append({'no': no, 'primary': bool(prim), 'source': src, 'added': added_at})
    except sqlite3.OperationalError:
        debs = {}
    reg = _registry(c)
    links = _links(c)
    primary = {}
    for gk, dl in debs.items():
        p = next((d for d in dl if d['primary']), dl[0])['no']
        primary[gk] = p
        res['cards'] += 1
        c.execute('INSERT OR IGNORE INTO kk_upgrade(old_key,debitor_no,at) VALUES(?,?,?)', (gk, p, now))
        for d in dl:
            if d['no'] == p or d['no'] in links or d['no'] not in reg:
                continue
            c.execute("INSERT INTO kk_links(debitor_no,kind,target_no,source,op,added,actor) VALUES(?,'under',?,'kundematch','upgrade',?,?)",
                      (d['no'], p, d['added'] or now, UPGRADE_TAG))
            res['under'] += 1
    # Kortets ansvarlige og note -> hoveddebitorens række (ny række 'DEB:<nr>'; den gamle bevares)
    try:
        for gk, owner, notes in c.execute('SELECT key,owner,notes FROM cust_groups').fetchall():
            p = primary.get(gk)
            if not p or not ((owner or '').strip() or (notes or '').strip()):
                continue
            ex = c.execute("SELECT owner,notes FROM cust_groups WHERE key=?", ('DEB:' + p,)).fetchone()
            if ex:
                continue
            c.execute('INSERT INTO cust_groups(key,name,owner,notes,manual,updated) VALUES(?,?,?,?,0,?)',
                      ('DEB:' + p, (reg.get(p) or {}).get('name', ''), owner or '', notes or '', now))
            res['owners'] += bool((owner or '').strip())
            res['notes'] += bool((notes or '').strip())
    except sqlite3.OperationalError:
        pass
    # Kontakter -> hoveddebitoren (ny kolonne debitor_no; group_key bevares)
    try:
        for cid, gk in c.execute("SELECT id,group_key FROM customer_contacts WHERE COALESCE(debitor_no,'')=''").fetchall():
            p = primary.get(gk)
            if p:
                c.execute('UPDATE customer_contacts SET debitor_no=? WHERE id=?', (p, cid))
                res['contacts'] += 1
    except sqlite3.OperationalError:
        pass
    try:
        res['name_links'] = sum(1 for (gk,) in c.execute('SELECT group_key FROM cust_name_links') if gk in primary)
        res['aliases'] = sum(1 for (gk,) in c.execute('SELECT group_key FROM cust_name_aliases WHERE removed IS NULL') if gk in primary)
    except sqlite3.OperationalError:
        pass
    # #229 (E3): kortregel på et kort med debitornumre -> "Hele koncernen" på hoveddebitoren; øvrige kortregler ophører
    for rid, key, owner, name, set_at, set_by in c.execute("SELECT id,key,owner,name,set_at,set_by FROM owner_rules WHERE scope='card' AND removed_at IS NULL").fetchall():
        c.execute('UPDATE owner_rules SET removed_at=?,removed_by=? WHERE id=?', (now, UPGRADE_TAG, rid))
        p = primary.get(key)
        if p and not c.execute("SELECT 1 FROM owner_rules WHERE scope='koncern' AND key=? AND removed_at IS NULL", (p,)).fetchone():
            c.execute("INSERT INTO owner_rules(scope,key,owner,name,set_at,set_by) VALUES('koncern',?,?,?,?,?)", (p, owner, name, set_at, set_by))
            res['rules_koncern'] += 1
        else:
            res['rules_stopped'] += 1
    # #228: "Knyt til" for en Cisco-konto -> kontoens placering på hoveddebitoren (vises med "fra Kundematch")
    try:
        dec = {}
        for item, action, gk, at in c.execute("SELECT item_key,action,group_key,at FROM cust_match_decisions WHERE undone IS NULL ORDER BY id"):
            if str(item).startswith('A:') and action in ('link', 'leave'):
                dec[item[2:]] = (action, gk, at)
        dead = takeover_only(c, [cid for cid, (action, _, _) in dec.items() if action == 'link'])   # #261
        for cid, (action, gk, at) in dec.items():
            p = primary.get(gk)
            if action == 'link' and p and cid not in dead and not c.execute('SELECT 1 FROM kk_acc_places WHERE customer_id=? AND removed IS NULL', (cid,)).fetchone():
                c.execute("INSERT INTO kk_acc_places(customer_id,debitor_no,source,op,added,actor) VALUES(?,?,'kundematch','upgrade',?,?)",
                          (cid, p, at or now, UPGRADE_TAG))
                res['accounts'] += 1
    except sqlite3.OperationalError:
        pass
    # E5: øjebliksbillede af ansvarlig før omsætningen, så "n linjer får en anden ansvarlig" kan vises på de rigtige data
    # (kun tal; tabellen kan kun tilføjes til og bruges kun til sammenligningen i upgrade_owner_changes)
    try:
        if _has(c, 'renewal_rows') and not _has(c, 'kk_upgrade_owners'):
            c.execute("CREATE TABLE kk_upgrade_owners AS SELECT ident,COALESCE(line_key,'') AS line_key,COALESCE(owner,'') AS owner,"
                      "COALESCE(owner_src,'') AS owner_src FROM renewal_rows WHERE src='cisco'")
            c.execute("CREATE TRIGGER IF NOT EXISTS kk_upgrade_owners_no_delete BEFORE DELETE ON kk_upgrade_owners BEGIN "
                      "SELECT RAISE(ABORT,'Kundekortets historik kan ikke slettes'); END")
            res['owner_snapshot'] = c.execute('SELECT COUNT(*) FROM kk_upgrade_owners').fetchone()[0]
    except sqlite3.OperationalError:
        pass
    if any(v for k, v in res.items() if k != 'owner_snapshot'):   # en ny installation har intet at omsætte
        activity.log(c, 'kk_upgraded', 'koncern', 'kundekort', details=res, actor='system', actor_kind='system', source='system')
    return res


def upgrade_owner_changes(c):
    """E5: antal linjer, hvis ansvarlige i det nuværende overblik er en anden end lige før opgraderingen (kun tal, pr. ny kilde).
    None, hvis der ikke var et overblik før opgraderingen."""
    if not _has(c, 'kk_upgrade_owners') or not _has(c, 'renewal_rows'):
        return None
    try:
        rows = c.execute("SELECT r.owner_src,COUNT(*) FROM renewal_rows r JOIN kk_upgrade_owners o ON o.ident=r.ident AND o.line_key=COALESCE(r.line_key,'') "
                         "WHERE r.src='cisco' AND COALESCE(r.owner,'')<>o.owner GROUP BY r.owner_src").fetchall()
    except sqlite3.OperationalError:
        return None
    return {'n': sum(n for _, n in rows), 'by_source': {s or 'ingen': n for s, n in rows}}


def upgraded_contacts(c, no):
    """Kontakter på en debitor (E2): debitor_no eller – for kontakter oprettet efter #295 – group_key 'DEB:<nr>'."""
    try:
        return [r for r in c.execute("SELECT id,name,email,phone,role,notes FROM customer_contacts WHERE debitor_no=? OR group_key=? ORDER BY name",
                                     (no, 'DEB:' + no))]
    except sqlite3.OperationalError:
        return []


# ---------------------------------------------------------------- PR A2: kundekortets brugerflade (kun aflæsning)
# Designspec afsnit 2–13 + tillæg 1 (roligt kort, Flyt, Cisco-konti som oplysning) + tillæg 3 (E1–E9). Linjer = Ciscos
# nuværende Service- og Licenslinjer (hovedlinjer) i overblikket med linjens debitor (E7). Åbne = Ikke behandlet + I gang
# efter den fælles regel (renewal.classify_row) for linjerne i arbejdsvinduet (renewal.work_where). Intet skrives.

def _acc_matrix(c):
    """(uden debitor {konto: {n, name, gu}}, med debitor {konto: Counter(debitor)}, navn/GU pr. konto) – hovedlinjer."""
    no_deb, with_deb, info = {}, collections.defaultdict(collections.Counter), {}
    try:
        # #261: takeover-rækker indgår ikke (acc_id er tom) – en konto, der kun står på takeover-rækker, vises ikke
        for cid, nm, gu, no, n in c.execute("SELECT acc_id,MAX(COALESCE(customer,'')),MAX(COALESCE(gu,'')),COALESCE(deb_no,''),COUNT(*) "
                                            "FROM renewal_rows WHERE src='cisco' AND minor=0 AND COALESCE(acc_id,'')<>'' "
                                            "GROUP BY acc_id,COALESCE(deb_no,'')"):
            info.setdefault(cid, {'name': nm or '', 'gu': gu or ''})
            if no:
                with_deb[cid][no] += n
            else:
                no_deb[cid] = {'n': n, 'name': nm or '', 'gu': gu or ''}
    except sqlite3.OperationalError:
        pass
    return no_deb, with_deb, info


def _deb_counts(c):
    """{debitor: [linjer, åbne, udløbet åbne, næste udløb]} efter den fælles regel."""
    import pmc
    import renewal
    import statuses
    out = collections.defaultdict(lambda: [0, 0, 0, ''])
    try:
        # #261 (PM afsnit 11.2): takeover-linjer tæller ikke i "Linjer" – kortet viser kun Ateas egne linjer
        for no, n in c.execute("SELECT deb_no,COUNT(*) FROM renewal_rows WHERE src='cisco' AND minor=0 AND COALESCE(deb_no,'')<>'' "
                               "AND COALESCE(rule,'')<>'takeover' GROUP BY deb_no"):
            out[no][0] = n
        c.row_factory = sqlite3.Row
        rows = c.execute(f"SELECT ident,deb_no,customer_status,nav,pmc_id,instance,serial,end_iso,cisco_next FROM renewal_rows "
                         f"WHERE {renewal.work_where()} AND COALESCE(deb_no,'')<>''").fetchall()
        c.row_factory = None
        if rows:
            offers, links = renewal._offers(c, [r['pmc_id'] for r in rows]), pmc.quote_links_c(c)
            today = datetime.date.today().isoformat()
            for r in rows:
                cat = renewal.classify_row(dict(r), offers, links)[0]
                if cat in (statuses.NONE, statuses.IN_PROGRESS):
                    x = out[r['deb_no']]
                    x[1] += 1
                    e = r['end_iso'] or ''
                    if e and e < today:
                        x[2] += 1
                    elif e and (not x[3] or e < x[3]):
                        x[3] = e
    except sqlite3.OperationalError:
        pass
    finally:
        c.row_factory = None
    return out


def _aliases(c):
    """{debitor: [{id, alias, source, added, actor}]} – aliaser fra opgraderede kort (via hoveddebitoren) og nye på 'DEB:<nr>'."""
    out = collections.defaultdict(list)
    try:
        old = {r[0]: r[1] for r in c.execute('SELECT old_key,debitor_no FROM kk_upgrade')}
        for i, gk, a, src, added, actor in c.execute('SELECT id,group_key,alias,source,added,actor FROM cust_name_aliases WHERE removed IS NULL ORDER BY id'):
            no = gk[4:] if gk.startswith('DEB:') else old.get(gk)
            if no:
                out[no].append({'id': i, 'alias': a, 'source': src, 'added': added or '', 'actor': actor or ''})
    except sqlite3.OperationalError:
        pass
    return out


def _deb_info(c):
    """E2: ansvarlig og note pr. debitor ('DEB:<nr>' vinder over det gamle kort via opgraderingen) + kontakter pr. debitor."""
    info = collections.defaultdict(lambda: {'owner': '', 'notes': '', 'contacts': []})
    try:
        old = {r[0]: r[1] for r in c.execute('SELECT old_key,debitor_no FROM kk_upgrade')}
        rows = c.execute('SELECT key,owner,notes FROM cust_groups').fetchall()
        for k, o, n in rows:
            if k in old and not k.startswith('DEB:'):
                x = info[old[k]]
                x['owner'] = x['owner'] or (o or '')
                x['notes'] = x['notes'] or (n or '')
        for k, o, n in rows:
            if k.startswith('DEB:'):
                info[k[4:]]['owner'], info[k[4:]]['notes'] = o or '', n or ''
    except sqlite3.OperationalError:
        pass
    try:
        for r in c.execute("SELECT id,name,email,phone,role,product_area,subscription_id,notes,COALESCE(debitor_no,''),group_key,entity_key "
                           "FROM customer_contacts WHERE COALESCE(debitor_no,'')<>'' OR group_key LIKE 'DEB:%' ORDER BY name COLLATE NOCASE"):
            no = r[8] or (r[9][4:] if str(r[9]).startswith('DEB:') else '')
            if no:
                info[no]['contacts'].append({'id': r[0], 'name': r[1], 'email': r[2], 'phone': r[3], 'role': r[4], 'product_area': r[5],
                                             'subscription_id': r[6], 'notes': r[7], 'debitor': no, 'account': r[10] or ''})
    except sqlite3.OperationalError:
        pass
    return info


def _hay(c):
    """Søgetekst pr. debitor (afsnit 8): debitorens navn og nummer, Look-Up Customer Name, aliaser og Ciscos kontonavne og
    -ID'er på debitorens linjer. Aldrig Party ID/Party Name eller adresser (E1)."""
    out = collections.defaultdict(set)
    try:
        for no, cu, cid in c.execute("SELECT DISTINCT deb_no,COALESCE(customer,''),COALESCE(acc_id,'') FROM renewal_rows "
                                     "WHERE src='cisco' AND COALESCE(deb_no,'')<>''"):   # #261: aldrig et maskeret kunde-ID
            out[no].add(cu)
            out[no].add(cid)
    except sqlite3.OperationalError:
        pass
    try:   # #295 B1 (afsnit 8): hovedkontraktnumre på debitorens linjer
        for no, hk in c.execute("SELECT DISTINCT deb_no,hk FROM renewal_rows WHERE src='cisco' AND COALESCE(deb_no,'')<>'' AND COALESCE(hk,'')<>''"):
            out[no].add(hk)
    except sqlite3.OperationalError:
        pass
    for no, al in _aliases(c).items():
        for a in al:
            out[no].add(a['alias'])
    return out


def _suggestion_view(st, s, acc_gu=None):
    v = dict(s)
    v['labels'] = [SUG_LABELS[k] for k in s['sources']]
    v['subject_name'] = st.name(s['subject'])
    v['target_name'] = st.name(s['target'])
    v['subject_top'] = st.top(s['subject'])
    if acc_gu is not None:   # Ciscos konti er kun støtte (krav 8): fælles Cisco-koncern (GU) nævnes, men giver aldrig forslaget
        a, b = acc_gu.get(st.top(s['subject']), set()), acc_gu.get(s['target'], set())
        both = sorted(a & b)
        v['support'] = f'Støtte: begge har linjer under Cisco-koncern {both[0]}.' if both else ''
    return v


def _gu_by_top(c, st):
    out = collections.defaultdict(set)
    try:
        for no, gu in c.execute("SELECT DISTINCT deb_no,COALESCE(gu,'') FROM renewal_rows WHERE src='cisco' AND COALESCE(deb_no,'')<>'' AND COALESCE(gu,'')<>'' "
                                "AND COALESCE(rule,'')<>'takeover'"):   # #261: aldrig en takeover-rækkes maskerede GU
            if st.known(no):
                out[st.top(no)].add(gu)
    except sqlite3.OperationalError:
        pass
    return out


def _uden_suggest(no_deb, with_deb, st):
    """Forslag for en Cisco-konto uden debitor (krav 7): debitoren (rækken) med flest af kontoens øvrige linjer via QS."""
    out = {}
    for cid, a in no_deb.items():
        o = collections.Counter()
        for no, n in with_deb.get(cid, {}).items():
            if st.known(no):
                o[st.head(no)] += n
        sug, n = '', 0
        if o:
            top = max(o.values())
            best = sorted(k for k, k_n in o.items() if k_n == top)
            if len(best) == 1:
                sug, n = best[0], top
        out[cid] = (sug, n)
    return out


# #324 (ejerens beslutning 16-11-2026): før en Cisco-konto placeres, skal teamet kunne se de konkrete linjer (instans,
# serienummer, produkt, slutdato) og grundlaget for forslaget. Kun aflæsning af det byggede overblik – reglerne for forslag
# (_uden_suggest) og placering er uændrede. Linjerne = kontoens hovedlinjer uden debitor (dem, placeringen giver debitoren).
ACC_LINES_MAX = 20


def _acc_lines(c, cids, limit=ACC_LINES_MAX):
    """{konto: [højst `limit` linjer uden debitor]} – tidligste slutdato først (uden dato sidst), så instans og serie."""
    out = {cid: [] for cid in cids}
    if not cids:
        return out
    try:
        for cid, inst, ser, prod, end in c.execute(
                "SELECT acc_id,COALESCE(instance,''),COALESCE(serial,''),COALESCE(product,''),COALESCE(end_iso,'') FROM renewal_rows "
                "WHERE src='cisco' AND minor=0 AND COALESCE(deb_no,'')='' AND acc_id IN (SELECT value FROM json_each(?)) "
                "ORDER BY acc_id, COALESCE(end_iso,'')='', end_iso, instance, serial, rid", (json.dumps(sorted(cids)),)):
            if len(out[cid]) < limit:
                out[cid].append({'instance': inst, 'serial': ser, 'product': prod, 'end_iso': end})
    except sqlite3.OperationalError:
        pass
    return out


def _acc_basis(cid, n_none, with_deb, st, sug):
    """Grundlaget (krav 3–4): alle kontoens hovedlinjer og de øvrige debitorer med antal (samme gruppering som forslaget)."""
    per = collections.Counter()
    for no, n in with_deb.get(cid, {}).items():
        per[st.head(no) if st.known(no) else no] += n
    others = [{'no': no, 'name': st.name(no), 'n': n} for no, n in sorted(per.items(), key=lambda x: (-x[1], x[0])) if no != sug]
    return {'total_lines': n_none + sum(per.values()), 'others': others}


def list_cards(db, q='', only_sug=False, offset=0, limit=None):
    """Kundekartotekets liste (afsnit 2): ét kort pr. koncern, alfabetisk, med mærkerne "n forslag", "Fejl i Navisions
    koncernrelation" og "n linjer uden debitor foreslået her". Søgningen (afsnit 8) giver altid koncernen; passede en
    underdebitor, står den under kortet ("Fundet: …")."""
    with sqlite3.connect(db) as c:
        st = load(c)
        sugs = suggestions(st, _rejected(c))
        counts = _deb_counts(c)
        no_deb, with_deb, _ = _acc_matrix(c)
        usug = _uden_suggest(no_deb, with_deb, st)
        hay = _hay(c) if q else {}
        qs_saved = _has(c, 'qs_lines') and bool(c.execute('SELECT 1 FROM qs_lines LIMIT 1').fetchone())
        nav = nav_known(c)
    by_target = collections.Counter()
    for s in sugs:
        by_target[s['target']] += 1
        if st.top(s['subject']) != s['target']:
            by_target[st.top(s['subject'])] += 1
    uden_here = collections.Counter()
    for cid, (sug, n) in usug.items():
        if sug:
            uden_here[st.top(sug)] += no_deb[cid]['n']
    qk = name_key(q)
    out = []
    for t, nos in st.members().items():
        found = None
        if qk:
            def text(no):
                d = st.reg[no]
                return ' '.join([no, d.get('name') or '', d.get('lookup_name') or ''] + sorted(hay.get(no, ()))).casefold()
            if qk not in ' '.join(text(no) for no in nos):
                continue
            if qk not in text(t):
                hit = next((no for no in nos if qk in text(no)), '')
                if hit:
                    found = {'no': hit, 'name': st.name(hit)}
        n_sug = by_target.get(t, 0)
        if only_sug and not n_sug:
            continue
        rows = {st.head(no) for no in nos}
        out.append({'key': t, 'name': st.name(t) or t, 'n_debitors': len(nos), 'n_rows': len(rows),
                    'lines': sum(counts[no][0] for no in nos if no in counts), 'open': sum(counts[no][1] for no in nos if no in counts),
                    'suggestions': n_sug, 'nav_error': any(no in st.errors for no in nos), 'uden_here': uden_here.get(t, 0), 'found': found})
    out.sort(key=lambda x: (x['name'].casefold(), x['key']))
    total = len(out)
    with_sug = sum(1 for t in st.members() if by_target.get(t))
    page = out[offset:offset + limit] if limit else out[offset:]
    return {'cards': page, 'total': total, 'with_suggestions': with_sug, 'all': len(st.members()), 'uden_accounts': len(no_deb),
            'uden_lines': sum(a['n'] for a in no_deb.values()), 'nav_columns': nav, 'qs_saved': qs_saved}


def card_detail(db, key):
    """Ét kundekort (afsnit 3 + tillæg 1 og 3). key kan være koncernen eller en debitor i den (så foldes den ud)."""
    import koncern
    with sqlite3.connect(db) as c:
        st = load(c)
        key = clean(key)
        if not st.known(key):
            raise ValueError('Kundekortet blev ikke fundet. Debitoren findes ikke (længere) i kundekartoteket.')
        top = st.top(key)
        mem = st.members().get(top, [top])
        rej = _rejected(c)
        sugs = suggestions(st, rej)
        counts = _deb_counts(c)
        no_deb, with_deb, accinfo = _acc_matrix(c)
        gu_top = _gu_by_top(c, st)
        info = _deb_info(c)
        aliases = _aliases(c)
        places = account_places(c)
        mine_places = [k for k, p in places.items() if p['no'] in mem]
        dead = takeover_only(c, mine_places)   # #261: placeringer, der kun rammer takeover-rækker (uden virkning, intet slettes)
        dead_names = {}
        if dead:
            try:
                dead_names = {r[0]: r[1] or '' for r in c.execute(
                    f"SELECT end_customer_id,MAX(end_customer_name) FROM ccwr_lines WHERE in_latest=1 AND end_customer_id IN "
                    f"({','.join('?' * len(dead))}) GROUP BY end_customer_id", sorted(dead))}
            except sqlite3.OperationalError:
                dead_names = {}
        dub = dublets(st)
        nav = nav_known(c)
        mset = set(mem)
        # Cisco-konti pr. række (tillæg 1 afsnit 2, kun oplysning): antal linjer på rækken + andre debitorer med samme konto
        acc_rows = collections.defaultdict(collections.Counter)
        acc_all = collections.defaultdict(collections.Counter)
        for cid, cn in with_deb.items():
            for no, n in cn.items():
                if st.known(no):
                    acc_all[cid][st.head(no)] += n
                    if no in mset:
                        acc_rows[st.head(no)][cid] += n
        # Rækker: sammenlagte debitorer står på hovedets række
        heads = collections.OrderedDict()
        for no in mem:
            heads.setdefault(st.head(no), []).append(no)
        rows = []
        for h, nos in heads.items():
            nos = sorted(nos, key=lambda n: (n != h, n))
            l = st.links.get(h)
            merged = []
            for n in nos:
                if n == h:
                    continue
                ml = st.links.get(n) or {}
                merged.append({'no': n, 'name': st.name(n), 'by': ml.get('actor', ''), 'at': ml.get('added', ''), 'source': ml.get('source', '')})
            debs = []
            for n in nos:
                d = st.reg[n]
                e = st.errors.get(n)
                debs.append({'no': n, 'name': d['name'], 'lookup_name': d['lookup_name'], 'blocked': d['blocked'], 'dublet': n in dub,
                             'nav_error': e, 'lines': counts[n][0] if n in counts else 0, 'open': counts[n][1] if n in counts else 0,
                             'owner': info[n]['owner'] if n in info else '', 'notes': info[n]['notes'] if n in info else '',
                             'contacts': info[n]['contacts'] if n in info else [], 'aliases': aliases.get(n, [])})
            accs = []
            for cid, n in sorted(acc_rows.get(h, {}).items(), key=lambda x: (-x[1], x[0])):
                others = [{'row': r, 'name': st.name(r), 'lines': k} for r, k in sorted(acc_all[cid].items()) if r != h]
                accs.append({'customer_id': cid, 'name': accinfo.get(cid, {}).get('name', ''), 'gu': accinfo.get(cid, {}).get('gu', ''),
                             'lines': n, 'others': others})
            placed = [{'customer_id': cid, 'name': accinfo.get(cid, {}).get('name', '') or (no_deb.get(cid) or {}).get('name', '') or dead_names.get(cid, ''),
                       'by': p['actor'], 'at': p['added'], 'source': p['source'], 'takeover_only': cid in dead}   # #261
                      for cid, p in sorted(places.items()) if p['no'] in nos]
            lk = None
            if l and l['kind'] == 'under':
                lk = {'kind': 'under', 'target': l['target'], 'source': l['source'], 'by': l.get('actor', ''), 'at': l.get('added', ''), 'op': l.get('op', '')}
            rows.append({'head': h, 'top': h == top, 'nos': nos, 'name': st.name(h), 'debitors': debs, 'merged': merged, 'link': lk,
                         'lines': sum(x['lines'] for x in debs), 'open': sum(x['open'] for x in debs), 'accounts': accs, 'placed': placed,
                         'gus': sorted({a['gu'] for a in accs if a['gu']})})
        # Fanernes tal (Service · Licenser · Subscriptions): samme afgrænsning som fanerne (scope) – Ciscos linjer i seneste eksport
        ccat = collections.defaultdict(collections.Counter)
        try:
            for no, cat, n in c.execute("SELECT r.deb_no,l.category,COUNT(*) FROM ccwr_lines l JOIN renewal_rows r ON r.line_key=l.line_key AND r.src='cisco' "
                                        "WHERE l.in_latest=1 AND l.category IS NOT NULL AND r.deb_no IN (SELECT value FROM json_each(?)) GROUP BY r.deb_no,l.category",
                                        (json.dumps(sorted(mem)),)):
                ccat[st.head(no)][cat] += n
        except sqlite3.OperationalError:
            pass
        for r in rows:
            r['service'], r['license'] = ccat[r['head']].get('service', 0), ccat[r['head']].get('license', 0)
        rows.sort(key=lambda r: (not r['top'], -r['lines'], r['name'].casefold(), r['head']))
        # Forslag på kortet: forslag, der peger på koncernen, eller hvor en af kortets debitorer skal flyttes
        mine = [_suggestion_view(st, s, gu_top) for s in sugs if s['target'] == top or s['subject'] in mset]
        nav_all = [s for s in mine if s['action'] == 'under' and 'nav' in s['sources'] and s['target'] == top]
        rejected = []
        try:
            for i, k, no, tg, kind, by, at in c.execute('SELECT id,sug_key,debitor_no,target_no,kind,actor,added FROM kk_rejects WHERE removed IS NULL ORDER BY id DESC'):
                if no in mset or (st.known(tg) and st.top(tg) == top):
                    rejected.append({'id': i, 'key': k, 'debitor': no, 'debitor_name': st.name(no), 'target': tg, 'target_name': st.name(tg),
                                     'kind': kind, 'label': SUG_LABELS.get(kind, kind), 'by': by, 'at': at})
        except sqlite3.OperationalError:
            pass
        # Linjer uden debitor foreslået her (afsnit 7)
        usug = _uden_suggest(no_deb, with_deb, st)
        uden = [{'customer_id': cid, 'name': no_deb[cid]['name'], 'gu': no_deb[cid]['gu'], 'lines': no_deb[cid]['n'], 'suggest': sug,
                 'suggest_name': st.name(sug), 'suggest_lines': n, **_acc_basis(cid, no_deb[cid]['n'], with_deb, st, sug)}
                for cid, (sug, n) in sorted(usug.items()) if sug and st.top(sug) == top]
        sample = _acc_lines(c, [u['customer_id'] for u in uden])   # #324
        for u in uden:
            u['sample'] = sample[u['customer_id']]
        # Nøgletal for hele koncernen (uændrede kilder): linjer i overblikket og Subscriptions
        stats = {'open': 0, 'overdue': 0, 'booked': 0, 'service': 0, 'license': 0, 'next_end': ''}
        names = set()
        try:
            import pmc
            import renewal
            import statuses
            c.row_factory = sqlite3.Row
            rs = c.execute(f"SELECT rid,ident,customer,category,customer_status,nav,pmc_id,instance,serial,end_iso,cisco_next,rule,minor FROM renewal_rows "
                           f"WHERE src='cisco' AND card_key=?", (top,)).fetchall()
            c.row_factory = None
            # Review af PR #300 (Codex P2): arbejdsvinduet afgøres pr. linje (rid) – flere linjer kan dele ident (samme instans, anden periode)
            work = set(r[0] for r in c.execute(f"SELECT rid FROM renewal_rows WHERE {renewal.work_where()} AND card_key=?", (top,)))
            offers, links = renewal._offers(c, [r['pmc_id'] for r in rs]), pmc.quote_links_c(c)
            today = datetime.date.today().isoformat()
            for r in rs:
                names.add(r['customer'] or '')
                if r['minor']:
                    continue
                if r['rule'] == TAKEOVER_RULE:
                    continue   # #261: takeover-linjer er muligheder, ikke kortets linjer
                stats['service' if r['category'] == 'service' else 'license'] += r['category'] in ('service', 'license')
                if r['rid'] not in work:
                    continue
                cat = renewal.classify_row(dict(r), offers, links)[0]
                if cat == statuses.BOOKED_CAT:
                    stats['booked'] += 1
                elif cat in (statuses.NONE, statuses.IN_PROGRESS):
                    stats['open'] += 1
                    e = r['end_iso'] or ''
                    if e and e < today:
                        stats['overdue'] += 1
                    elif e and (not stats['next_end'] or e < stats['next_end']):
                        stats['next_end'] = e
        except sqlite3.OperationalError:
            pass
        finally:
            c.row_factory = None
        sx = {k: v for k, v in subs(c, st).items() if v['koncern'] == top}
        for r in rows:
            r['subs'] = sum(1 for v in sx.values() if v['debitor'] and st.head(v['debitor']) == r['head'])
        quotes = []
        nm = sorted(n for n in names if n)
        try:
            if nm:
                quotes = [dict(zip(('id', 'name', 'draft', 'version', 'status', 'owner', 'created'), r)) for r in c.execute(
                    'SELECT id,name,draft,version,status,owner,created FROM quotes WHERE COALESCE(deleted,0)=0 AND name IN (%s) ORDER BY id DESC LIMIT 60'
                    % ','.join('?' * len(nm)), nm)]
        except sqlite3.OperationalError:
            pass
        topinfo = info[top] if top in info else {'owner': '', 'notes': '', 'contacts': []}
        lookups = {name_key(st.reg[n].get('lookup_name')) for n in mem}
        card_lookup = st.reg[top].get('lookup_name') if len(lookups) == 1 and '' not in lookups else ''
    ea = None
    try:
        import ea_engine
        gus = sorted(gu_top.get(top, set()))
        if len(gus) == 1:
            x = ea_engine.customer_detail(db, 'GU:' + gus[0])
            has = [x['archs'][k]['label'] for k in ea_engine.ARCHS if x['archs'][k]['has_ea']] + (['Services'] if x['services']['has_ea'] else [])
            best = sorted([(x['archs'][k]['label'] + ' EA', x['archs'][k]['score']) for k in ea_engine.ARCHS if not x['archs'][k]['has_ea']] +
                          ([('Services EA', x['services']['score'])] if not x['services']['has_ea'] else []), key=lambda t: -t[1])
            ea = {'has': has, 'best': [{'type': t, 'score': s} for t, s in best[:2] if s > 0], 'status': x.get('status', '')}
    except Exception:
        ea = None
    return {'key': top, 'focus': key if key != top else '', 'name': st.name(top) or top, 'name_source': 'nav' if nav else 'qs',
            'nav_columns': nav, 'lookup_name': card_lookup, 'n_debitors': len(mem), 'rows': rows, 'suggestions': mine, 'nav_all': len(nav_all),
            'rejected': rejected, 'uden': uden, 'stats': stats, 'subs': sorted(sx.values(), key=lambda x: x['sub_id']), 'sub_total': len(sx),
            'quotes': quotes, 'names': nm, 'ea': ea, 'gus': sorted(gu_top.get(top, set())),
            'owner': topinfo['owner'], 'notes': topinfo['notes'], 'contacts': topinfo['contacts'],
            'lines': sum(r['lines'] for r in rows), 'open': sum(r['open'] for r in rows),
            'ccwr': {'service': sum(r['service'] for r in rows), 'license': sum(r['license'] for r in rows)}}


def row_lines(db, no, limit=10):
    """Linjerne på en debitorrække (＋ på kortet). #295 B1 (krav 13, designspec afsnit 3 og tillæg 1 afsnit 3): opdelt pr.
    hovedkontrakt med den nyeste åbne kontrakt øverst, derefter efter startdato; "Ingen hovedkontrakt" sidst. Højst `limit` linjer
    pr. gruppe + antal i alt (= "Vis alle n i Fornyelsesoverblikket"). Uden hovedkontrakter (ingen Navision-data) én gruppe uden
    nummer (`main` = False) som før. Kun læsning."""
    import hovedkontrakt
    import pmc
    import renewal
    import statuses
    with sqlite3.connect(db) as c:
        st = load(c)
        no = clean(no)
        if not st.known(no):
            raise ValueError('Debitoren findes ikke')
        h = st.head(no)
        nos = sorted(n for n in st.reg if st.head(n) == h)
        c.row_factory = sqlite3.Row
        try:
            rs = c.execute("SELECT ident,rid,customer,customer_id,category,product,serial,instance,end_iso,customer_status,owner,owner_src,nav,pmc_id,"
                           "cisco_next,deb_no,COALESCE(hk,'') AS hk,qs_id FROM renewal_rows WHERE src='cisco' AND minor=0 "
                           "AND deb_no IN (SELECT value FROM json_each(?)) ORDER BY end_iso,rid", (json.dumps(nos),)).fetchall()
            work = {r[0] for r in c.execute(f"SELECT rid FROM renewal_rows WHERE {renewal.work_where()} AND minor=0 "
                                            f"AND deb_no IN (SELECT value FROM json_each(?))", (json.dumps(nos),))}
        except sqlite3.OperationalError:
            rs, work = [], set()
        c.row_factory = None
        info = hovedkontrakt.contracts(c)
        exp = hovedkontrakt.line_values(c) if any(r['hk'] for r in rs) else {}
        offers = renewal._offers(c, [r['pmc_id'] for r in rs])
        links = pmc.quote_links_c(c) if rs else None
        bygroup = collections.OrderedDict()
        for r in rs:
            bygroup.setdefault(r['hk'], []).append(r)
        main = any(k for k in bygroup)
        newest = hovedkontrakt.newest([k for k in bygroup if k], info)
        keys = [k for k in hovedkontrakt.order([k for k in bygroup if k], info)]
        if newest:
            keys = [newest] + [k for k in keys if k != newest]
        if '' in bygroup:
            keys.append('')
        groups = []
        for k in keys:
            g = bygroup[k]
            items, n_open = [], 0
            for r in g:
                cat, derived, _, _ = renewal.classify_row(dict(r), offers, links)
                if r['rid'] in work and cat in (statuses.NONE, statuses.IN_PROGRESS):
                    n_open += 1
                if len(items) < limit:
                    items.append({'rid': r['rid'], 'customer': r['customer'], 'customer_id': r['customer_id'], 'category': r['category'],
                                  'product': r['product'], 'serial': r['serial'], 'instance': r['instance'], 'end_iso': r['end_iso'],
                                  'status': r['customer_status'] or derived or '', 'category_label': statuses.LABELS.get(cat, ''),
                                  'owner': r['owner'] or '', 'owner_src': r['owner_src'] or '', 'debitor': r['deb_no'],
                                  'main_expiry': (exp.get(r['qs_id']) or ('', ''))[1] if k else ''})
            d = info.get(k) or {}
            groups.append({'no': k, 'start': d.get('start', ''), 'status': d.get('status', ''), 'open_contract': bool(d.get('open')),
                           'billto': d.get('billto', ''), 'newest': bool(k) and k == newest, 'conflict': hovedkontrakt.conflict_text(d),
                           'total': len(g), 'open': n_open, 'lines': items})
        flat = [x for g in groups for x in g['lines']][:limit]
        # #295 A3: værdierne i Fornyelsesoverblikkets kolonne Debitor (renewal_rows.deb_label – samme navneopslag) til "Vis alle n i Fornyelsesoverblikket"
        labels = [f"{n} {st.name(n)}".strip() for n in nos]
        return {'row': h, 'nos': nos, 'labels': labels, 'total': len(rs), 'lines': flat, 'main': main, 'groups': groups,
                'n_contracts': sum(1 for k in bygroup if k), 'newest': newest,
                'customers': sorted({r['customer'] for r in rs if r['customer']})}


# Review AFL-300-3 (P2): kortets faner (Service · Licenser · Subscriptions) må ikke kunne afgrænses fra URL'en. Når kortet hentes
# (/api/kundekort/card), giver serveren en nøgle, der kun gælder for den samme login-session og kun for netop det kundekort
# (koncern). Fanerne sender kun nøglen (og evt. en af kortets egne debitorrækker); koncernen kommer KUN fra nøglen. En ukendt,
# udløbet eller andens nøgle, en koncern i forespørgslen eller en debitor fra et andet kort afvises. Nøglerne ligger kun i hukommelsen.
SCOPE_TTL = 8 * 3600          # som den længste login-session (#183)
SCOPE_MAX_PER_OWNER = 50
_scopes = {}
_scopes_lock = threading.Lock()


def _owner_key(owner):
    return hashlib.sha256(str(owner or '').encode()).hexdigest()


def open_scope(owner, top):
    """Nøglen til kortets faner for koncernen top i denne login-session."""
    if not owner:
        return ''
    now, ok = time.time(), _owner_key(owner)
    with _scopes_lock:
        for k in [k for k, r in _scopes.items() if now - r['ts'] > SCOPE_TTL]:
            _scopes.pop(k, None)
        mine = sorted((r['ts'], k) for k, r in _scopes.items() if r['owner'] == ok)
        for _, k in mine[:max(0, len(mine) - SCOPE_MAX_PER_OWNER + 1)]:
            _scopes.pop(k, None)
        token = secrets.token_urlsafe(18)
        _scopes[token] = {'owner': ok, 'top': top, 'ts': now}
    return token


def scope_from_key(db, owner, token, entity=''):
    """Afgrænsningen for en nøgle fra open_scope. Koncernen kommer kun fra nøglen; entity skal være en af kortets debitorrækker."""
    now = time.time()
    with _scopes_lock:
        r = _scopes.get(str(token or '')[:100])
        if not r or not owner or r['owner'] != _owner_key(owner) or now - r['ts'] > SCOPE_TTL:
            raise ValueError('Kundekortet er udløbet. Åbn kundekortet igen.')
        top = r['top']
    return scope(db, top, entity)


def scope(db, key, entity=''):
    """Afgrænsning af kortets faner Service · Licenser · Subscriptions (kun server-side – kaldes med koncernen fra nøglen):
    Cisco-linjerne med debitor i koncernen (eller kun den valgte debitorrække) og aftalerne, der står på koncernen (E4)."""
    with sqlite3.connect(db) as c:
        st = load(c)
        key, entity = clean(key), clean(entity)
        if not st.known(key) or st.top(key) != key:
            raise ValueError('Kundekortet blev ikke fundet. Åbn kundekortet igen.')
        mem = st.members().get(key, [key])
        if entity:
            if entity not in mem:
                raise ValueError('Debitoren hører ikke til kundekortet')
            h = st.head(entity)
            nos = [n for n in mem if st.head(n) == h]
        else:
            nos = list(mem)
        sx = subs(c, st)
        if entity:
            sids = {k for k, v in sx.items() if v['koncern'] == key and (v['debitor'] and st.head(v['debitor']) == st.head(entity))}
        else:
            sids = {k for k, v in sx.items() if v['koncern'] == key}
    return {'group': key, 'entity': entity, 'debitors': sorted(nos), 'subs': sids}


def save_info(db, d):
    """E2: ansvarlig og note for én debitor ('DEB:<nr>' i cust_groups – det gamle kort bevares uændret)."""
    no = _clean_no(d, 'debitor')
    owner, notes = clean(d.get('owner'))[:100], str(d.get('notes') or '').strip()[:10000]
    with sqlite3.connect(db) as c:
        st = load(c)
        _need(st, no)
        old = c.execute('SELECT owner,notes FROM cust_groups WHERE key=?', ('DEB:' + no,)).fetchone()
        c.execute("INSERT INTO cust_groups(key,name,owner,notes,manual,updated) VALUES(?,?,?,?,0,?) ON CONFLICT(key) DO UPDATE SET "
                  "owner=excluded.owner,notes=excluded.notes,updated=excluded.updated", ('DEB:' + no, st.name(no), owner, notes, _now()))
    return {'ok': True, 'debitor': no, 'name': st.name(no), 'old_owner': old[0] if old else ''}


def save_contact(db, d):
    """E2: kontaktperson på en debitor (customer_contacts.debitor_no). En kontakt kan kun rettes på den debitor, den hører til."""
    no = _clean_no(d, 'debitor')
    name = str(d.get('name') or '').strip()[:120]
    if not name:
        raise ValueError('Kontaktpersonens navn er påkrævet')
    vals = {k: str(d.get(k) or '').strip()[:n] for k, n in (('email', 200), ('phone', 60), ('role', 100), ('product_area', 120),
                                                             ('subscription_id', 100), ('notes', 2000))}
    with sqlite3.connect(db) as c:
        _setup(c)
        st = load(c)
        _need(st, no)
        if d.get('id'):
            r = c.execute("SELECT COALESCE(debitor_no,''),group_key FROM customer_contacts WHERE id=?", (int(d['id']),)).fetchone()
            if not r or no not in (r[0], r[1][4:] if str(r[1]).startswith('DEB:') else ''):
                raise ValueError('Kontaktpersonen findes ikke på debitoren')
            c.execute('UPDATE customer_contacts SET name=?,email=?,phone=?,role=?,product_area=?,subscription_id=?,notes=?,debitor_no=? WHERE id=?',
                      (name, vals['email'], vals['phone'], vals['role'], vals['product_area'], vals['subscription_id'], vals['notes'], no, int(d['id'])))
        else:
            c.execute('INSERT INTO customer_contacts(customer,group_key,entity_key,name,email,phone,role,product_area,subscription_id,notes,debitor_no) '
                      "VALUES(?,?,'',?,?,?,?,?,?,?,?)", (st.name(no) or no, 'DEB:' + no, name, vals['email'], vals['phone'], vals['role'],
                                                        vals['product_area'], vals['subscription_id'], vals['notes'], no))
    return {'ok': True, 'debitor': no}


def add_alias(db, d, actor=''):
    """Tilføj alias på kundekortet (afsnit 3: "Navne", kun oplysning) – gemmes på koncernen ('DEB:<nr>'), kun tilføjelse."""
    no = _clean_no(d, 'debitor')
    alias = ' '.join(str(d.get('alias') or '').split())[:160]
    if not alias:
        raise ValueError('Skriv et navn')
    with sqlite3.connect(db) as c:
        st = load(c)
        _need(st, no)
        top = st.top(no)
        c.execute("INSERT INTO cust_name_aliases(group_key,alias,source,note,added,actor) VALUES(?,?,'user','{}',?,?)", ('DEB:' + top, alias, _now(), actor or ''))
    return {'ok': True, 'debitor': top, 'alias': alias}


def debitor_options(db, q='', limit=40):
    """Søgefelter i dialogerne (Læg under, Flyt, Vælg debitor, Knyt): debitorer med koncern, kun læsning."""
    with sqlite3.connect(db) as c:
        st = load(c)
        counts = _deb_counts(c)
    qk = name_key(q)
    out = []
    for no in sorted(st.reg, key=lambda n: (name_key(st.name(n)), n)):
        d = st.reg[no]
        if qk and qk not in f"{no} {d['name']} {d['lookup_name']}".casefold():
            continue
        t = st.top(no)
        out.append({'no': no, 'name': d['name'], 'top': t, 'top_name': st.name(t), 'is_top': t == no, 'head': st.head(no),
                    'lines': counts[no][0] if no in counts else 0, 'children': sum(1 for x in st.links.values() if x['kind'] == 'under' and x['target'] == no)})
        if len(out) >= limit:
            break
    return {'options': out}


def quote_debitors(db, lines, debitor=''):
    """#295 A3 (E6, tillæg 3 afsnit 6): hvilke debitorer tilbuddets linjer ligger på (kun oplysning – advarslen i tilbuddet og før
    booking). Linjen findes i Fornyelsesoverblikket på instansnummer, ellers serienummer (aldrig kundenavn); en linje, der ikke
    findes, eller som ingen debitor har, tæller som "uden debitor". Kun læsning.
    #295 B2 (krav 16–17): hver debitor får også linjernes hovedkontrakter (`contracts` = {kontraktnr.: antal}, `no_contract`), og
    `main` er forslaget pr. debitor (hovedkontrakt.suggest) – også for `debitor` (feltet Debitor nr. i tilbuddet)."""
    import hovedkontrakt
    import renewal
    keys = []
    for x in (lines or [])[:5000]:
        if not isinstance(x, dict):
            continue
        keys.append((renewal.num_key(x.get('instance')), renewal.num_key(x.get('serial'))))
    with sqlite3.connect(db) as c:
        st = load(c)
        by_i, by_s = {}, {}
        try:
            for i_n, s_n, no, hk in c.execute("SELECT instance_n,serial_n,COALESCE(deb_no,''),COALESCE(hk,'') FROM renewal_rows WHERE src='cisco' AND minor=0"):
                if i_n:
                    by_i.setdefault(i_n, {}).setdefault(no, set()).add(hk)
                if s_n:
                    by_s.setdefault(s_n, {}).setdefault(no, set()).add(hk)
        except sqlite3.OperationalError:
            pass
        counts, none, hks = collections.Counter(), 0, collections.defaultdict(collections.Counter)
        for i_n, s_n in keys:
            hit = by_i.get(i_n) if i_n else None
            if not hit and s_n:
                hit = by_s.get(s_n)
            nos = {n: h for n, h in (hit or {}).items() if n}
            if len(nos) == 1:
                no, h = next(iter(nos.items()))
                counts[no] += 1
                hks[no][next(iter(h)) if len(h) == 1 else ''] += 1   # flere hovedkontrakter på samme nummer: intet gættes
            else:
                none += 1          # ingen eller flertydig debitor: intet gættes
        want = set(counts) | ({clean(debitor)} if clean(debitor) else set())
        main = {'known': hovedkontrakt.known(c), 'debitors': hovedkontrakt.suggest(c, want)}
    debs = [{'no': no, 'label': f"{no} {st.name(no)}".strip(), 'n': n, 'top': st.top(no) if st.known(no) else no,
             'contracts': {k: v for k, v in sorted(hks[no].items(), key=lambda x: (-x[1], x[0])) if k}, 'no_contract': hks[no].get('', 0)}
            for no, n in sorted(counts.items(), key=lambda x: (-x[1], x[0]))]
    return {'debitors': debs, 'none': none, 'lines': len(keys), 'main': main}


def warning_text(info, debtor_number):
    """#295 A3 (E6): advarslens tekst – samme ordlyd som under Debitor nr. (Navision) i tilbuddet. Tom tekst ved under to debitorer."""
    debs = info.get('debitors') or []
    if len(debs) < 2:
        return ''
    L = lambda n: f"{n} {'linje' if n == 1 else 'linjer'}"
    none = info.get('none') or 0
    f = str(debtor_number or '').strip()
    if f:
        others = [x for x in debs if x['no'] != f]
        tail = ''
        if others:
            tail = ' – også ' + (' og ' if len(others) > 1 else '').join(f"{x['n']} fra {x['no']}" for x in others) + (f' og {none} uden debitor' if none else '')
        return (f"Tilbuddet har linjer fra {len(debs)} debitorer. Når I booker i Navision, overtager {f} alle {L(info.get('lines') or 0)}{tail}. "
                'Kun oplysning. Skal hver debitor have sin egen regning, så del gentegningskladden op.')
    return (f"Linjerne ligger på {len(debs)} debitorer: " + ', '.join(f"{x['no']} ({x['n']})" for x in debs) + (f' og {none} uden debitor' if none else '')
            + '. Skriv debitornummeret, kladden oprettes på.')


def quote_warning(db, quote_id):
    """#295 A3 (E6, review AFL-303-2 fund 1): advarslen før booking regnes af NETOP det gemte tilbud, der bookes – dets linjer, type og
    debitornummer – ikke af det tilbud, der tilfældigvis er åbent i editoren. Kun Renewal-tilbud. Kun læsning."""
    with sqlite3.connect(db) as c:
        r = c.execute("SELECT COALESCE(kind,'renewal'),COALESCE(lines,'[]'),COALESCE(debtor_number,'') FROM quotes WHERE id=?", (int(quote_id),)).fetchone()
    if not r or r[0] != 'renewal':
        return {'debitors': [], 'none': 0, 'lines': 0, 'text': ''}
    try:
        src = json.loads(r[1] or '[]')
    except ValueError:
        src = []
    info = quote_debitors(db, [{'instance': x.get('instance', ''), 'serial': x.get('serial', '')} for x in src if isinstance(x, dict)])
    info['debtor_number'] = r[2]
    info['text'] = warning_text(info, r[2])
    return info
