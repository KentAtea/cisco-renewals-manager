"""#230 (v1.50.0): Kundematch – debitornummer og -navn fra QS som kundekort og aliasgrundlag.

Ejerens beslutninger 03-11-2026 (issue #230, beslutning 1–4) og den godkendte designspec (issuecomment-6616944396 med svar
på spørgsmål 1 og 2):

1. Et helt nyt debitornummer UDEN en mulig eksisterende kunde får automatisk et kundekort med Debitor Navn fra QS som
   hovednavn. Mangler nummeret, er det modstridende, er det allerede knyttet til en anden kunde, eller ligner navnet en
   eksisterende kunde, oprettes eller sammenlægges intet – sagen går til køen Kundematch.
2. Et kundekort må have flere debitornumre; hvert debitornummer hører kun til ét kundekort (aktivt). Et nummer flyttes
   aldrig automatisk.
3. Ændret Debitor Navn på et kendt nummer: automatisk nyt navn – det gamle bliver alias, skiftet logges. Kontakter, noter og
   koblinger bliver på kortet, fordi kortet har en fast nøgle (koncernens nøgle) – navnet er kun det viste navn.
   Ligner det nye navn PRÆCIS en ANDEN kunde, skiftes intet automatisk (nummeret kan høre til en anden kunde – køen).
4. Køen ligger i Datakontrol under Data og import (sektionen Kundematch). Én række pr. unik debitor (eller pr. navn, når
   nummeret mangler). En afgørelse gælder alle QS-linjer med samme debitor og genbruges ved næste import.
Spec-svar 1: det første debitornummer på kortet er hoveddebitor og giver hovednavnet; "Brug som hovednavn" skifter.
Spec-svar 2: se listen = Se på Kundekartotek; afgøre = Koncernstruktur (se og rette) – kontrolleres på serveren.

Lager (kun tilføjelse – intet slettes; en fjernet kobling markeres med tid, person og årsag):
  cust_debitors        debitornummer → kundekort (koncernens nøgle), QS-navnet, hoveddebitor
  cust_name_aliases    aliaser, programmet eller en bruger har lagt på kortet (tidligere hovednavn, Kundematch, bruger)
  cust_match_decisions afgørelser i Kundematch (fortryd = markering, ikke sletning)
  kundematch_meta      ændringsnummer (cache i koncern.py og her)
Køen gemmes IKKE som rækker: den regnes ud af QS-linjerne, koblingerne og afgørelserne, så den altid passer til dataene.
Aflæsning skriver aldrig (heller ikke de automatiske handlinger – de udføres kun ved QS-import, i samme transaktion).
Match på navn giver KUN forslag – aldrig en kobling. Kundenavn bruges aldrig til at koble QS-linjer til Cisco-linjer.
"""
import collections
import datetime
import difflib
import json
import re
import sqlite3
import threading

import activity
import blanks   # #252: tommarkører ("-", "--", "–", "N/A") = tomt felt
import customers

# Årsager i køen (designspec afsnit 4). Rækkefølgen er visningens vigtighed (ikke sortering – listen sorteres efter antal).
KINDS = {
    'like1': 'Ligner en kunde',
    'likeN': 'Ligner flere kunder',
    'conflict': 'Nummer på en anden kunde',
    'names': 'Forskellige navne på samme nummer',
    'missing': 'Mangler debitornummer',
    'none': 'Ingen kunde valgt',
    'noname': 'Mangler debitornavn',
    'accounts': 'Cisco-konto med flere debitornumre',   # #228 (beslutning 5)
}
KIND_TONE = {'like1': 'pending', 'likeN': 'pending', 'conflict': 'risk', 'names': 'risk', 'missing': 'neutral', 'none': 'pending',
             'noname': 'neutral', 'accounts': 'risk'}
DONE_ACTIONS = ('link', 'create', 'move')
REJECT_ACTIONS = ('keep', 'leave', 'reject')
ACTIONS = DONE_ACTIONS + REJECT_ACTIONS
# Juridiske former og fyldord, der ikke tæller med, når to navne sammenlignes ("TESTKUNDE ALFA A/S" ~ "Testkunde Alfa ApS")
LEGAL = {'as', 'aps', 'a', 's', 'ab', 'oy', 'oyj', 'ltd', 'limited', 'gmbh', 'inc', 'bv', 'nv', 'sa', 'ag', 'is', 'ks', 'ps', 'amba',
         'fmba', 'smba', 'asa', 'plc', 'llc', 'co', 'corp'}
SIMILAR = 0.8             # mindste lighed (0–1) pr. ord for et forslag "ligner" (fx BETA ~ BETTA, men ikke BETA ~ DELTA)
RENAME_NOTICE_DAYS = 30   # designspec afsnit 7: infoboksen om et automatisk navneskift vises i 30 dage
SOURCE_LABELS = {'previous': 'Tidligere hovednavn', 'kundematch': 'Kundematch', 'user': 'Tilføjet af en bruger',
                 'debitor': 'Debitor Navn (QS)'}
# #259 (beslutning 8): Debitor Navn gemmes som alias med kilden 'debitor', når Look-Up Customer Name er kortets visningsnavn.
# Det alias er KUN en registrering til visning: navnereglerne (Cards, #228's account_cards og koncern.py's alias-kobling)
# bruger fortsat Debitor Navn fra debitorkoblingen som i dag – ikke dette alias. Look-Up Customer Name er aldrig et alias.
DISPLAY_ALIAS = 'debitor'


def match_aliases(al):
    """#259: kortets aliaser, som navnereglerne må bruge (uden visningsaliaset 'debitor')."""
    return [a for a in al if a.get('source') != DISPLAY_ALIAS]

_LOCK = threading.Lock()
_CACHE = {'key': None, 'data': None}


class Conflict(ValueError):
    """Køen er ændret, siden listen blev vist (fx en anden har afgjort rækken) – intet er gemt."""


def _now():
    return datetime.datetime.now().isoformat(timespec='seconds')


def setup(c_or_db):
    if isinstance(c_or_db, sqlite3.Connection):
        _setup(c_or_db)
        return
    with sqlite3.connect(c_or_db) as c:
        _setup(c)


def _setup(c):
    activity.setup(c)
    c.execute('CREATE TABLE IF NOT EXISTS cust_debitors (id INTEGER PRIMARY KEY, debitor_no TEXT NOT NULL, group_key TEXT NOT NULL, '
              "qs_name TEXT NOT NULL DEFAULT '', is_primary INTEGER NOT NULL DEFAULT 0, source TEXT NOT NULL DEFAULT '', added TEXT, "
              "actor TEXT NOT NULL DEFAULT '', removed TEXT, removed_by TEXT NOT NULL DEFAULT '', removed_reason TEXT NOT NULL DEFAULT '')")
    # Beslutning 2: et debitornummer hører kun til ét kundekort ad gangen (fjernede koblinger bevares som historik)
    c.execute('CREATE UNIQUE INDEX IF NOT EXISTS cust_debitors_one ON cust_debitors(debitor_no) WHERE removed IS NULL')
    c.execute('CREATE INDEX IF NOT EXISTS cust_debitors_group ON cust_debitors(group_key)')
    # #259: Look-Up Customer Name fra QS pr. debitor – kun kundekortets visningsnavn (tilføjes en ældre database)
    if 'lookup_name' not in {r[1] for r in c.execute('PRAGMA table_info(cust_debitors)')}:
        c.execute("ALTER TABLE cust_debitors ADD COLUMN lookup_name TEXT NOT NULL DEFAULT ''")
    c.execute('CREATE TABLE IF NOT EXISTS cust_name_aliases (id INTEGER PRIMARY KEY, group_key TEXT NOT NULL, alias TEXT NOT NULL, '
              "source TEXT NOT NULL DEFAULT 'user', note TEXT NOT NULL DEFAULT '{}', added TEXT, actor TEXT NOT NULL DEFAULT '', "
              "removed TEXT, removed_by TEXT NOT NULL DEFAULT '')")
    c.execute('CREATE INDEX IF NOT EXISTS cust_name_aliases_group ON cust_name_aliases(group_key)')
    c.execute('CREATE TABLE IF NOT EXISTS cust_match_decisions (id INTEGER PRIMARY KEY, item_key TEXT NOT NULL, action TEXT NOT NULL, '
              "group_key TEXT NOT NULL DEFAULT '', name TEXT NOT NULL DEFAULT '', details TEXT NOT NULL DEFAULT '{}', at TEXT, "
              "actor TEXT NOT NULL DEFAULT '', undone TEXT, undone_by TEXT NOT NULL DEFAULT '')")
    c.execute('CREATE INDEX IF NOT EXISTS cust_match_decisions_item ON cust_match_decisions(item_key)')
    c.execute('CREATE TABLE IF NOT EXISTS kundematch_meta (k TEXT PRIMARY KEY, v TEXT)')
    for t in ('cust_debitors', 'cust_name_aliases', 'cust_match_decisions'):
        c.execute(f"CREATE TRIGGER IF NOT EXISTS {t}_no_delete BEFORE DELETE ON {t} BEGIN SELECT RAISE(ABORT,'Kundematch-historik kan ikke slettes'); END")


def _bump(c):
    c.execute("INSERT INTO kundematch_meta(k,v) VALUES('rev','1') ON CONFLICT(k) DO UPDATE SET v=CAST(CAST(v AS INTEGER)+1 AS TEXT)")


def rev(c):
    try:
        r = c.execute("SELECT v FROM kundematch_meta WHERE k='rev'").fetchone()
        return r[0] if r else '0'
    except sqlite3.OperationalError:
        return '-'


# ---------------------------------------------------------------- navne

def core(name):
    """Sammenligningsform af et kundenavn: normaliseret (æøå, accenter, store/små bogstaver), uden tegn og juridisk form."""
    n = customers.normalize(name)
    for a, b in (('a/s', 'as'), ('i/s', 'is'), ('k/s', 'ks'), ('p/s', 'ps'), ('a.m.b.a', 'amba'), ('&', ' og ')):
        n = n.replace(a, b)
    toks = [t for t in re.sub(r'[^0-9a-z]+', ' ', n).split()]
    keep = [t for t in toks if t not in LEGAL]
    return ' '.join(keep or toks)


def _word_close(t, w, sm=None):
    """Kan ordene t og w være et ordpar, som close() godkender? Samme grænse (SIMILAR), og forholdet beregnes begge veje,
    så forudvalget altid er mindst så rummeligt som close() (review AFL-237-4, P1). Billige øvre grænser først: længde
    (2·min/(la+lb)) og fælles bogstaver (quick_ratio) – de kan kun udelukke par, der aldrig kan nå grænsen."""
    if t == w:
        return True
    la, lb = len(t), len(w)
    if 2.0 * min(la, lb) / (la + lb) < SIMILAR:
        return False
    sm = sm or difflib.SequenceMatcher(None, w, t)
    sm.set_seq1(w)
    if sm.quick_ratio() < SIMILAR:
        return False
    return sm.ratio() >= SIMILAR or difflib.SequenceMatcher(None, t, w).ratio() >= SIMILAR


def close(a, b):
    """To sammenligningsformer ligner hinanden: højst ét ord forskel i antal, og hvert ord i det korteste navn ligner et
    (forskelligt) ord i det andet med mindst SIMILAR. Et fælles ord som "TESTKUNDE" eller "Region" er derfor ikke nok."""
    ta, tb = a.split(), b.split()
    if not ta or not tb or abs(len(ta) - len(tb)) > 1:
        return False
    short, other = (ta, tb) if len(ta) <= len(tb) else (tb, ta)
    used = set()
    for t in short:
        best, bj = 0.0, None
        for j, u in enumerate(other):
            if j in used:
                continue
            r = 1.0 if t == u else difflib.SequenceMatcher(None, t, u).ratio()
            if r > best:
                best, bj = r, j
        if best < SIMILAR:
            return False
        used.add(bj)
    return True


def name_key(name):
    return 'N:' + core(name)


def clean_no(v):
    """#252: "-", "--", "–" og "N/A" er intet debitornummer (før blev alle linjer uden debitor samlet som debitor "-")."""
    return str(blanks.clean(str(v or '').strip()) or '')


def clean_name(v):
    """#252: et debitornavn, der kun er en tommarkør, er intet navn."""
    return clean_no(v)


# ---------------------------------------------------------------- lageret (aflæsning)

def _lookup_col(c):
    """#259: kolonnen lookup_name – eller en tom tekst, hvis databasen er fra før kolonnen (aflæsning skriver intet)."""
    try:
        return 'lookup_name' if 'lookup_name' in {r[1] for r in c.execute('PRAGMA table_info(cust_debitors)')} else "''"
    except sqlite3.OperationalError:
        return "''"


def load_cards(c):
    """Til koncern.py: aktive debitorer pr. kundekort og aliaser. Tom, hvis tabellerne ikke findes endnu."""
    debs, aliases = collections.defaultdict(list), collections.defaultdict(list)
    try:
        lc = _lookup_col(c)
        for r in c.execute(f'SELECT id,debitor_no,group_key,qs_name,is_primary,source,added,{lc} FROM cust_debitors WHERE removed IS NULL ORDER BY id'):
            debs[r[2]].append({'id': r[0], 'no': r[1], 'name': r[3], 'primary': bool(r[4]), 'source': r[5], 'added': r[6],
                               'lookup': r[7] or ''})
        for r in c.execute('SELECT id,group_key,alias,source,note,added FROM cust_name_aliases WHERE removed IS NULL ORDER BY id'):
            try:
                note = json.loads(r[4] or '{}')
            except ValueError:
                note = {}
            aliases[r[1]].append({'id': r[0], 'name': r[2], 'source': r[3], 'note': note, 'added': r[5]})
    except sqlite3.OperationalError:
        pass
    return debs, aliases


def _account_name(name):
    """#228: et kontonavn sammenlignes med kortets navne uden forskel på store/små bogstaver og mellemrum – ingen lighed."""
    return ' '.join(str(name or '').casefold().split())


def _account_obs(c, rows):
    """#228: pr. Cisco-konto (End Customer ID): debitornumre fra kontoens linjer, der er sikkert matchet til QS (qs_id fra
    qs.overlay) med antal linjer, kontoens navne og visningsnavnet. Skriver intet."""
    qno = {}
    if any(r.get('qs_id') for r in rows):
        try:
            qno = {r[0]: clean_no(r[1]) for r in c.execute('SELECT id,debitor_no FROM qs_lines')}
        except sqlite3.OperationalError:
            qno = {}
    acc = {}
    for r in rows:
        cid = str(r.get('customer_id') or '').strip()
        if r.get('src') != 'cisco' or not cid:
            continue
        a = acc.setdefault(cid, {'nos': collections.Counter(), 'names': set(), 'raw': collections.Counter()})
        no = qno.get(r.get('qs_id')) if r.get('qs_id') else ''
        if no:
            a['nos'][no] += 1
        nm = str(r.get('customer') or '').strip()
        if _account_name(nm):
            a['names'].add(_account_name(nm))
            a['raw'][nm] += 1
    for a in acc.values():
        a['name'] = min(a['raw'], key=lambda n: (-a['raw'][n], n.casefold())) if a['raw'] else ''
    return acc


def _account_decisions(decisions):
    """#228: seneste gældende afgørelse (Knyt/Lad stå) pr. konto – kun når kontoens debitornumre er de samme som ved
    afgørelsen. Kommer et nyt nummer til (eller forsvinder et), skal kontoen afklares igen."""
    out = {}
    for d in decisions:
        if d['item'].startswith('A:') and d['action'] in ('link', 'leave'):
            out[d['item'][2:]] = d
    return out


def account_cards(c, rows):
    """#228 (ejerens beslutning 5, 03-11-2026): Cisco-konto (End Customer ID) -> kundekort, KUN når kunden er sikkert genkendt.

    * Debitornummer: kontoens linjer, der er sikkert matchet til QS på instans/serie (r['qs_id'] fra qs.overlay), giver
      kontoens debitornummer. Et nummer, der ikke er knyttet til et kundekort (fx i køen), -> ingen kobling.
    * Flere forskellige debitornumre på samme konto -> ingen automatisk kobling; kontoen står i Kundematch (årsagen
      'accounts'), og kun en afgørelse dér ("Knyt til <kunde>") kobler den. Afgørelsen gælder, så længe kontoens
      debitornumre er de samme.
    * Alias: kontonavnet er præcis et af kundekortets kendte navne – Debitor Navn på et af kortets debitornumre eller et aktivt
      alias på kortet. Navnet skal høre til netop ét kort. Navnelighed (stavefejl) giver aldrig en kobling.
    * Peger kontoen på flere kort (fx debitornummer på ét kort og alias på et andet), kobles intet.
    Skriver intet. Returnerer {customer_id: kortets nøgle}."""
    debs, aliases = load_cards(c)
    deb_card, name_cards = {}, collections.defaultdict(set)
    for gk, dl in debs.items():
        for d in dl:
            deb_card[d['no']] = gk
            if _account_name(d['name']):
                name_cards[_account_name(d['name'])].add(gk)
    for gk, al in aliases.items():
        for a in match_aliases(al):   # #259: Debitor Navn indgår via debitorkoblingen som i dag – visningsaliaset ikke
            if _account_name(a['name']):
                name_cards[_account_name(a['name'])].add(gk)
    acc = _account_obs(c, rows)
    decided = _account_decisions(_state(c)[2]) if any(len(a['nos']) > 1 for a in acc.values()) else {}
    out = {}
    for cid, a in acc.items():
        nos, names = a['nos'], a['names']
        if len(nos) > 1:
            d = decided.get(cid)
            if d and d['action'] == 'link' and d['group'] and d['details'].get('debitors') == sorted(nos):
                out[cid] = d['group']      # manuel afklaring i Kundematch
            continue                       # ellers: flere debitornumre på samme konto -> ingen kobling (står i køen)
        cards = set()
        if nos:
            no = next(iter(nos))
            if no not in deb_card:
                continue                   # nummeret er ikke på et kundekort (kunden er ikke sikkert genkendt)
            cards.add(deb_card[no])
        unsure = False
        for n in names:
            ks = name_cards.get(n, set())
            if len(ks) > 1:
                unsure = True              # samme navn på flere kort
            cards |= ks
        if not unsure and len(cards) == 1:
            out[cid] = next(iter(cards))
    return out


def overview_stale(c):
    """#228 (review AFL-240-3): True, når Fornyelsesoverblikket (renewal_rows) ikke er bygget på de seneste CCW-R- og QS-data –
    så kan Cisco-konti med flere debitornumre mangle i køen. Kun læsning (en GET-rute bygger aldrig overblikket)."""
    import renewal
    try:
        have = (c.execute("SELECT v FROM renewal_meta WHERE k='fp'").fetchone() or [''])[0] or ''
        now = renewal._fingerprint(c)
    except sqlite3.OperationalError:
        return False   # intet overblik endnu – ingen Cisco-konti at vise
    a, b = have.split('|'), now.split('|')
    return len(a) < 4 or (a[0], a[1], a[3]) != (b[0], b[1], b[3])   # version, seneste CCW-R-import, seneste QS-import


def account_conflicts(c):
    """#228 (beslutning 5): Cisco-konti, hvis sikkert QS-matchede linjer har flere debitornumre – til køen i Kundematch.
    Læser det overblik, der senest er bygget (renewal_rows), som QS-listen. Skriver intet."""
    try:
        rows = [{'src': 'cisco', 'customer_id': r[0], 'customer': r[1], 'qs_id': r[2]} for r in c.execute(
            "SELECT customer_id,customer,qs_id FROM renewal_rows WHERE src='cisco' AND COALESCE(customer_id,'')<>'' AND qs_id IS NOT NULL")]
    except sqlite3.OperationalError:
        return []
    return [dict(a, cid=cid) for cid, a in sorted(_account_obs(c, rows).items()) if len(a['nos']) > 1]


def primary_name(debs):
    """Hovednavnet fra QS (spec-svar 1): hoveddebitorens navn – ellers det første debitornummer på kortet."""
    if not debs:
        return ''
    p = next((d for d in debs if d['primary']), debs[0])
    return p['name']


def _primary(debs):
    return next((d for d in debs if d['primary']), debs[0]) if debs else None


def display_name(debs):
    """#259 (beslutning 8): kundekortets visningsnavn = hoveddebitorens Look-Up Customer Name, når feltet er udfyldt –
    ellers som i #230 (hoveddebitorens Debitor Navn). Kun visning: bruges aldrig til match eller kobling."""
    p = _primary(debs)
    if not p:
        return ''
    return p.get('lookup') or p['name']


def name_source(debs):
    """#259: hvor visningsnavnet kommer fra: 'lookup' (Look-Up Customer Name), 'debitor' (Debitor Navn) eller ''."""
    p = _primary(debs)
    if not p:
        return ''
    return 'lookup' if p.get('lookup') else ('debitor' if p['name'] else '')


def _obs(c):
    """QS-linjerne som (debitornummer, Debitor Navn, import, Look-Up Customer Name). #252: gemt "-" = tomt."""
    try:
        rows = [(clean_no(r[0]), clean_name(r[1]), r[2], clean_name(r[3])) for r in c.execute(
            "SELECT TRIM(COALESCE(debitor_no,'')),TRIM(COALESCE(debitor_name,'')),COALESCE(last_import,0),"
            "TRIM(COALESCE(lookup_customer,'')) FROM qs_lines")]
        return [r for r in rows if r[0] or r[1]]
    except sqlite3.OperationalError:
        return []


def _state(c):
    active, ever = {}, set()
    try:
        lc = _lookup_col(c)
        for r in c.execute(f'SELECT id,debitor_no,group_key,qs_name,is_primary,removed,{lc} FROM cust_debitors ORDER BY id'):
            ever.add(r[1])
            if r[5] is None:
                active[r[1]] = {'id': r[0], 'no': r[1], 'group': r[2], 'name': r[3], 'primary': bool(r[4]), 'lookup': r[6] or ''}
        dec = [dict(zip(('id', 'item', 'action', 'group', 'name', 'details', 'at', 'actor'), r)) for r in c.execute(
            'SELECT id,item_key,action,group_key,name,details,at,actor FROM cust_match_decisions WHERE undone IS NULL ORDER BY id')]
    except sqlite3.OperationalError:
        dec = []
    for d in dec:
        try:
            d['details'] = json.loads(d['details'] or '{}')
        except ValueError:
            d['details'] = {}
    return active, ever, dec


# ---------------------------------------------------------------- kundekort som søgegrundlag

class Cards:
    """Alle kundekort (koncerner og manuelle kunder) med de navne, et forslag må sammenlignes med."""

    def __init__(self, kd, debs, aliases):
        self.info, self.names = {}, collections.defaultdict(set)
        self.core = collections.defaultdict(set)
        self.cores = collections.defaultdict(set)   # kortets sammenligningsformer (beregnes én gang)
        self.vocab = collections.defaultdict(set)   # ord -> kort, der har ordet i et af deres navne
        self.by_len = collections.defaultdict(set)  # ordlængde -> ord
        self._near = {}                             # ord -> ([kendte ord, der kan ligne det], antal ord vurderet)
        self.order = []                             # kendte ord i den rækkefølge, de kom til
        self._cores = {}
        for key, g in kd['groups'].items():
            stored = kd['stored'].get(key, {})
            base = stored.get('name') if stored.get('manual') else g['name']
            dl = debs.get(key, [])
            # #259: info['name'] er kun det viste navn (Look-Up Customer Name, når det findes). Navnene, der sammenlignes, er
            # de samme som i #230 – Look-Up Customer Name og visningsaliaset er ikke med.
            self.info[key] = {'key': key, 'name': display_name(dl) or base or key, 'gu': g.get('gu', ''),
                              'entities': len(g.get('entities') or ()), 'debitors': [d['no'] for d in dl]}
            for n in [base, g['name']] + [kd['entities'][e]['name'] for e in g.get('entities') or () if e in kd['entities']] + \
                    list(g.get('names') or ()) + [a['name'] for a in match_aliases(aliases.get(key, []))] + [d['name'] for d in dl]:
                self.add(key, n)

    def add(self, key, name):
        name = str(name or '').strip()
        if not name:
            return
        cr = core(name)
        if not cr:
            return
        self.names[key].add(name)
        self.cores[key].add(cr)
        self.core[cr].add(key)
        self._cores.setdefault(cr, cr)
        for t in cr.split():
            if t not in self.vocab:
                self.by_len[len(t)].add(t)
                self.order.append(t)   # near() vurderer nye ord, når et ord slås op igen
            self.vocab[t].add(key)

    def near(self, t):
        """Alle kendte ord, som kan danne et ordpar med t i close(). Komplet: hvert ord af en mulig længde vurderes
        (længden kan højst afvige, så 2·min/(la+lb) ≥ SIMILAR)."""
        la = len(t)
        lo, hi = max(1, int(la * SIMILAR / (2 - SIMILAR))), int(la * (2 - SIMILAR) / SIMILAR) + 1
        sm = difflib.SequenceMatcher(None, '', t)
        memo = self._near.get(t)
        if memo is None:
            hit = [w for L in range(lo, hi + 1) for w in self.by_len.get(L, ()) if _word_close(t, w, sm)]
        else:   # kun de ord, der er kommet til siden sidst (fx nye kundekort under en import)
            hit = memo[0] + [w for w in self.order[memo[1]:] if lo <= len(w) <= hi and _word_close(t, w, sm)]
        self._near[t] = (hit, len(self.order))
        return hit

    def new_card(self, key, name, display=''):
        self.info[key] = {'key': key, 'name': display or name, 'gu': '', 'entities': 0, 'debitors': []}
        self.add(key, name)   # #259: kun Debitor Navn sammenlignes – aldrig Look-Up Customer Name

    def exact(self, name, exclude=()):
        return sorted(k for k in self.core.get(core(name), ()) if k not in exclude and k in self.info)

    def similar(self, name, exclude=()):
        """[(nøgle, 'exact'|'similar')] – præcis samme sammenligningsform, ellers ligner (close) et af kortets navne."""
        cr = core(name)
        if not cr:
            return []
        out = {k: 'exact' for k in self.core.get(cr, ()) if k not in exclude}
        # Forudvalg (hastighed med mange kort), komplet i forhold til close(): godkender close() et kort, ligner hvert ord i
        # det korteste navn et forskelligt ord i det andet. Derfor ligner kortet mindst alle navnets forskellige ord på nær ét –
        # og near() finder ALLE kendte ord, der kan ligne et ord (review AFL-237-4, P1). Et fælles ord som "TESTKUNDE" eller
        # "Region" gør ikke hvert kort til en kandidat.
        qt = set(cr.split())
        need = max(1, len(qt) - 1)
        hits = collections.Counter()
        for t in qt:
            ks = set()
            for w in self.near(t):
                ks |= self.vocab[w]
            hits.update(ks)
        skip = set(out) | set(exclude)
        for k, h in hits.items():
            if h < need or k in skip:
                continue
            if any(close(cr, other) for other in self.cores.get(k, ())):
                out[k] = 'similar'
        return sorted(((k, v) for k, v in out.items() if k in self.info), key=lambda t: (t[1] != 'exact', self.info[t[0]]['name'].casefold()))


# ---------------------------------------------------------------- analysen (bruges af forhåndsvisning, import og køen)

def _collect(obs, file_lookups=None):
    """QS-linjer samlet pr. debitornummer – og pr. navn for linjer uden nummer. Navnene er dem fra den nyeste import,
    der har et navn for debitoren (ældre linjer kan stadig bære et tidligere navn)."""
    deb, miss = {}, {}
    for ob in obs:
        no, name, imp = ob[0], ob[1], ob[2]
        lookup = ob[3] if len(ob) > 3 else ''
        if no:
            d = deb.setdefault(no, {'lines': 0, 'imps': set(), 'by_imp': collections.defaultdict(collections.Counter),
                                    'lk_imp': collections.defaultdict(set)})
            d['lines'] += 1
            d['imps'].add(imp)
            if name:
                d['by_imp'][imp][name] += 1
            if lookup:
                d['lk_imp'][imp].add(lookup)
        elif name:
            k = name_key(name)
            m = miss.setdefault(k, {'lines': 0, 'imps': set(), 'names': collections.Counter()})
            m['lines'] += 1
            m['imps'].add(imp)
            m['names'][name] += 1
    for d in deb.values():
        top = max(d['by_imp']) if d['by_imp'] else None
        names = {}
        for raw, n in (d['by_imp'][top].most_common() if top is not None else []):
            names.setdefault(raw.casefold(), raw)   # samme navn med andre store/små bogstaver er samme navn
        d['names'] = sorted(names.values(), key=str.casefold)
        # #259: Look-Up Customer Name. Ved en QS-import (forhåndsvisning og gem) bruges KUN de navne, der faktisk står udfyldt i den
        # aktuelle fil (file_lookups) – en QS-linje bevarer sit gamle navn ved en tom celle, men får den nye import som
        # last_import, så den gemte værdi må ikke ligne en værdi fra filen (review af PR #277, AFL-277-2 og Codex P1). En tom celle
        # ændrer derfor intet. Uden for en import: den nyeste import, der har feltet for debitoren. Flere forskellige navne = ikke
        # entydigt – så ændres intet (None).
    for no, d in deb.items():
        if file_lookups is not None:
            lk = file_lookups.get(no, set())
        else:
            lk = d['lk_imp'][max(d['lk_imp'])] if d['lk_imp'] else set()
        d['lookup'] = next(iter(lk)) if len(lk) == 1 else None
    return deb, miss


def _sig(names):
    return sorted(n.casefold() for n in names)


def analyze(kd, obs, active, ever, decisions, debs, aliases, new_import=None, accounts=None, file_lookups=None):
    """Regn køen og de automatiske handlinger ud. Skriver intet. Returnerer
    {'items': [...], 'auto': [...], 'counts': {...}}. Deterministisk: samme data giver samme resultat (forhåndsvisning
    og import regner med samme funktion – tallene er de samme)."""
    cards = Cards(kd, debs, aliases)
    deb, miss = _collect(obs, file_lookups)
    dec_by = collections.defaultdict(list)
    for d in decisions:
        dec_by[d['item']].append(d)
    items, auto = [], []
    counts = collections.Counter({k: 0 for k in ('known', 'created', 'renamed', 'display', 'pending', 'done', 'rejected', 'in_file')})
    man_n = [0]
    after = {}   # #259: debitornummer -> (Debitor Navn, Look-Up Customer Name) efter importen (kun de ændrede)

    def lookup_auto(no, a, name):
        """#259: et nyt Look-Up Customer Name på en sikkert koblet debitor ændrer kun visningsnavnet."""
        new = deb[no]['lookup']
        if new and new != a['lookup']:
            auto.append({'kind': 'lookup', 'debitor_no': no, 'group': a['group'], 'old': a['lookup'], 'new': new,
                         'primary': a['primary'], 'id': a['id'], 'debitor_name': name or a['name']})
            after[no] = (name or a['name'], new)

    def rejected_groups(key):
        return {d['group'] for d in dec_by.get(key, []) if d['action'] == 'reject' and d['group']}

    def last(key, acts):
        ds = [d for d in dec_by.get(key, []) if d['action'] in acts]
        return ds[-1] if ds else None

    def cand_list(pairs):
        return [dict(cards.info[k], match=v) for k, v in pairs]

    # 1) kendte debitornumre først (navneskift), så 2) ukendte (forslag eller nyt kundekort) – i fast rækkefølge
    order = sorted(deb, key=lambda no: (no not in active, no))
    for no in order:
        d = deb[no]
        key = 'D:' + no
        in_file = new_import is not None and new_import in d['imps']
        counts['in_file'] += in_file
        names = d['names']
        base = {'key': key, 'debitor_no': no, 'names': names, 'name': names[0] if names else '', 'lines': d['lines'],
                'lookup': d['lookup'] or ''}
        if no in active:
            a = active[no]
            g = a['group']
            if len(names) > 1:
                dl = last(key, DONE_ACTIONS)
                if dl and dl['details'].get('names') == _sig(names):
                    counts['known'] += in_file
                    lookup_auto(no, a, '')
                    continue
                pairs = [(g, 'exact')] if g in cards.info else []
                seen = {g}
                for n in names:
                    for k, v in cards.similar(n, exclude=seen | rejected_groups(key)):
                        seen.add(k)
                        pairs.append((k, v))
                items.append(dict(base, kind='names', current=cards.info.get(g), candidates=cand_list(pairs)))
                continue
            name = names[0] if names else ''
            if not name or name.casefold() == a['name'].casefold():
                counts['known'] += in_file
                lookup_auto(no, a, '')
                continue
            other = [k for k in cards.exact(name, exclude={g}) if k not in rejected_groups(key)]
            if other:
                kept = last(key, ('keep',))
                if kept and kept['name'].casefold() == name.casefold():
                    continue   # "Behold hos <kunde>": QS-navnet er afvist for kunden – intet skiftes (vises under Afvist)
                items.append(dict(base, kind='conflict', current=cards.info.get(g), candidates=cand_list([(k, 'exact') for k in other])))
                continue
            # Beslutning 3: automatisk nyt navn – det gamle bliver alias
            auto.append({'kind': 'rename', 'debitor_no': no, 'group': g, 'old': a['name'], 'new': name, 'primary': a['primary'],
                         'id': a['id'], 'lookup': deb[no]['lookup'] or a['lookup']})
            after[no] = (name, after.get(no, (name, a['lookup']))[1])
            lookup_auto(no, a, name)
            cards.add(g, name)
            counts['renamed'] += 1
            counts['known'] += in_file
            continue
        # Ukendt (ikke aktivt) debitornummer
        if last(key, ('keep', 'leave')):
            continue
        rej = rejected_groups(key)
        if len(names) > 1:
            pairs, seen = [], set()
            for n in names:
                for k, v in cards.similar(n, exclude=rej):
                    if k not in seen:
                        seen.add(k)
                        pairs.append((k, v))
            items.append(dict(base, kind='names', current=None, candidates=cand_list(pairs)))
            continue
        name = names[0] if names else ''
        if not name:
            items.append(dict(base, kind='noname', current=None, candidates=[]))
            continue
        pairs = cards.similar(name, exclude=rej)
        if pairs:
            items.append(dict(base, kind='like1' if len(pairs) == 1 else 'likeN', current=None, candidates=cand_list(pairs)))
            continue
        if rej or no in ever:
            # Et afvist forslag eller en tidligere kobling (fortrudt/fjernet): intet oprettes automatisk
            items.append(dict(base, kind='none', current=None, candidates=[]))
            continue
        # Beslutning 1: helt nyt nummer uden mulig kunde -> nyt kundekort (nøglen gives først ved import)
        man_n[0] += 1
        vkey = f'NEW:{man_n[0]}'
        auto.append({'kind': 'create', 'debitor_no': no, 'name': name, 'vkey': vkey, 'lookup': d['lookup'] or ''})
        cards.new_card(vkey, name, d['lookup'] or '')
        counts['created'] += 1
    for k in sorted(miss):
        m = miss[k]
        if last(k, ('link', 'leave')):
            continue
        name = m['names'].most_common(1)[0][0]
        rej = rejected_groups(k)
        items.append({'key': k, 'debitor_no': '', 'names': sorted(m['names'], key=str.casefold), 'name': name, 'lines': m['lines'],
                      'kind': 'missing', 'current': None, 'candidates': cand_list(cards.similar(name, exclude=rej))})
    # #228 (beslutning 5): Cisco-konto med flere debitornumre -> én række pr. konto. Forslagene er kundekortene for kontoens
    # debitornumre. En afgørelse gælder, så længe kontoens debitornumre er de samme.
    decided = _account_decisions(decisions)
    for a in accounts or ():
        sig = sorted(a['nos'])
        d = decided.get(a['cid'])
        if d and d['details'].get('debitors') == sig:
            continue
        pairs, seen = [], set()
        for no in sig:
            g = active.get(no, {}).get('group')
            if g and g in cards.info and g not in seen:
                seen.add(g)
                pairs.append((g, 'exact'))
        items.append({'key': 'A:' + a['cid'], 'debitor_no': '', 'account_id': a['cid'], 'names': [a['name']] if a['name'] else [],
                      'name': a['name'], 'lines': sum(a['nos'].values()), 'kind': 'accounts', 'current': None,
                      'debitors': [{'no': no, 'lines': a['nos'][no], 'card': (cards.info.get(active[no]['group']) or {}).get('name', '')
                                    if no in active else ''} for no in sig],
                      'candidates': cand_list(pairs)})
    # #259 (krav 6): antal eksisterende kundekort, der får et nyt visningsnavn fra Look-Up Customer Name (samme beregning ved
    # forhåndsvisning og gemning). Et nyt Debitor Navn uden Look-Up tælles som før under 'renamed'; nye kort under 'created'.
    if after:
        for gk, dl in debs.items():
            if not any(x['no'] in after for x in dl):
                continue
            new_dl = [dict(x, name=after[x['no']][0], lookup=after[x['no']][1]) if x['no'] in after else x for x in dl]
            counts['display'] += display_name(new_dl) != display_name(dl) and name_source(new_dl) == 'lookup'
    for it in items:
        it['tab'] = 'pending'
        it['kind_label'] = KINDS[it['kind']]
        it['tone'] = KIND_TONE[it['kind']]
    counts['pending'] = len(items)
    counts['done'] = sum(1 for d in decisions if d['action'] in DONE_ACTIONS)
    counts['rejected'] = sum(1 for d in decisions if d['action'] in REJECT_ACTIONS)
    return {'items': items, 'auto': auto, 'counts': dict(counts), 'cards': cards}


def _koncern(db):
    import koncern
    return koncern._build(db)


def _analyze_conn(c, db, obs=None, new_import=None, file_lookups=None):
    active, ever, dec = _state(c)
    debs, aliases = load_cards(c)
    # #228: Cisco-konti med flere debitornumre står kun i selve køen (listen og afgørelserne) – ikke i QS-forhåndsvisningens
    # og importens tal, fordi de regnes af overblikket, der først bygges efter importen.
    accts = account_conflicts(c) if obs is None and new_import is None else None
    return analyze(_koncern(db), _obs(c) if obs is None else obs, active, ever, dec, debs, aliases, new_import=new_import, accounts=accts,
                   file_lookups=file_lookups)


def _fp(c):
    parts = [rev(c)]
    for sql in ('SELECT COUNT(*),MAX(last_import) FROM qs_lines', 'SELECT MAX(id) FROM qs_field_log',
                "SELECT v FROM renewal_meta WHERE k='build'"):   # #228: kontoerne i køen læses af overblikket
        try:
            parts.append(str(c.execute(sql).fetchone()))
        except sqlite3.OperationalError:
            parts.append('-')
    return '|'.join(parts)


def cached(db):
    """Køen for den nuværende tilstand (kun læsning). Bygges igen, når QS, kundekortene eller Kundematch ændres."""
    import koncern
    with sqlite3.connect(db) as c:
        key = (str(db), _fp(c), koncern._fingerprint(c))
        with _LOCK:
            if _CACHE['key'] == key:
                return _CACHE['data']
        data = _analyze_conn(c, db)
    with _LOCK:
        _CACHE['key'], _CACHE['data'] = key, data
    return data


# ---------------------------------------------------------------- QS-import: forhåndsvisning og automatiske handlinger

def file_lookups(records):
    """#259: debitornummer -> de udfyldte Look-Up Customer Name i selve QS-filen (tommarkører er tomme). Regnes af ALLE rækker i
    filen før grupperingen (#253) – også rækker i en konfliktgruppe, som ikke gemmes – så et navn kun ændres, når filen er
    entydig for debitoren (review af PR #277, AFL-277-4). Samme grundlag ved forhåndsvisning og gem (de samme gemte rækker)."""
    out = collections.defaultdict(set)
    for rec in records or ():
        no, lookup = clean_no(rec.get('debitor_no')), clean_name(rec.get('lookup_customer'))
        if no and lookup:
            out[no].add(lookup)
    return dict(out)


def preview_counts(c, db, plan, records=None):
    """Tallene til QS-forhåndsvisningen: som om importen var gemt (samme regler som ved gemning)."""
    try:
        cur = {r[0]: [clean_no(r[1]), clean_name(r[2]), r[3], clean_name(r[4])] for r in c.execute(   # #252: gemt "-" = tomt
            "SELECT id,TRIM(COALESCE(debitor_no,'')),TRIM(COALESCE(debitor_name,'')),COALESCE(last_import,0),"
            "TRIM(COALESCE(lookup_customer,'')) FROM qs_lines")}
        nxt = (c.execute('SELECT MAX(id) FROM qs_imports').fetchone()[0] or 0) + 1
    except sqlite3.OperationalError:
        cur, nxt = {}, 1
    obs = [v for k, v in cur.items()]
    lines = dict(cur)
    extra = []
    for p in plan:
        rec = p['rec']
        no, name = clean_no(rec.get('debitor_no')), clean_name(rec.get('debitor_name'))   # #252
        lookup = clean_name(rec.get('lookup_customer'))   # #259
        if p.get('old_id') is not None and p['old_id'] in lines:
            o = lines[p['old_id']]
            o[0], o[1], o[2], o[3] = no or o[0], name or o[1], nxt, lookup or o[3]   # en tom QS-celle sletter aldrig en gemt værdi
        else:
            extra.append([no, name, nxt, lookup])
    obs = [tuple(v) for v in lines.values() if v[0] or v[1]] + [tuple(v) for v in extra if v[0] or v[1]]
    res = _analyze_conn(c, db, obs=obs, new_import=nxt, file_lookups=file_lookups(records if records is not None else [p['rec'] for p in plan]))
    return summary(res)


def summary(res):
    k = res['counts']
    return {'known': k.get('known', 0), 'created': k.get('created', 0), 'renamed': k.get('renamed', 0), 'display': k.get('display', 0),
            'pending': k.get('pending', 0)}


def _new_group_key(c):
    n = c.execute('SELECT COUNT(*) FROM cust_groups WHERE manual=1').fetchone()[0] + 1
    while c.execute('SELECT 1 FROM cust_groups WHERE key=?', (f'MAN:{n}',)).fetchone():
        n += 1
    return f'MAN:{n}'


def _add_alias(c, group, name, source, actor, note=None):
    """Læg et alias på kortet, medmindre det allerede findes (aktivt) på samme kort. Returnerer id eller None."""
    name = str(name or '').strip()[:160]
    if not name:
        return None
    # #259: visningsaliaset ('debitor') og de aliaser, navnereglerne bruger, tjekkes hver for sig – et Debitor Navn, der står som
    # visningsalias, forhindrer derfor aldrig et 'Tidligere hovednavn' (og omvendt)
    disp = 1 if source == DISPLAY_ALIAS else 0
    if c.execute('SELECT 1 FROM cust_name_aliases WHERE group_key=? AND alias=? COLLATE NOCASE AND removed IS NULL AND '
                 '(source=?)=?', (group, name, DISPLAY_ALIAS, disp)).fetchone():
        return None
    return c.execute('INSERT INTO cust_name_aliases(group_key,alias,source,note,added,actor) VALUES(?,?,?,?,?,?)',
                     (group, name, source, json.dumps(note or {}, ensure_ascii=False), _now(), str(actor or '')[:120])).lastrowid


def _link(c, no, group, name, source, actor, lookup=''):
    """Knyt et debitornummer til et kundekort. Det første aktive nummer på kortet bliver hoveddebitor (spec-svar 1).
    #259: lookup = Look-Up Customer Name fra QS (kun visningsnavn); Debitor Navn gemmes da også som visningsalias."""
    if c.execute('SELECT 1 FROM cust_debitors WHERE debitor_no=? AND removed IS NULL', (no,)).fetchone():
        raise Conflict(f'Debitor {no} er allerede knyttet til et kundekort. Opdatér listen.')
    first = not c.execute('SELECT 1 FROM cust_debitors WHERE group_key=? AND removed IS NULL', (group,)).fetchone()
    lid = c.execute('INSERT INTO cust_debitors(debitor_no,group_key,qs_name,is_primary,source,added,actor,lookup_name) VALUES(?,?,?,?,?,?,?,?)',
                    (no, group, str(name or '')[:160], 1 if first else 0, source, _now(), str(actor or '')[:120],
                     str(lookup or '')[:160])).lastrowid
    _debitor_alias(c, group, no, name, lookup, actor)
    return lid, first


def _debitor_alias(c, group, no, name, lookup, actor):
    """#259 (krav 3): er Look-Up Customer Name udfyldt og forskelligt fra Debitor Navn, gemmes Debitor Navn som alias på kortet
    (kun tilføjelse – findes det allerede, sker intet). Returnerer alias-id eller None."""
    if not lookup or not name or str(lookup).casefold() == str(name).casefold():
        return None
    return _add_alias(c, group, name, DISPLAY_ALIAS, actor, {'debitor': no})


def _promote(c, group):
    """Er hoveddebitoren fjernet, bliver det ældste tilbageværende nummer hoveddebitor."""
    if c.execute('SELECT 1 FROM cust_debitors WHERE group_key=? AND removed IS NULL AND is_primary=1', (group,)).fetchone():
        return
    r = c.execute('SELECT id FROM cust_debitors WHERE group_key=? AND removed IS NULL ORDER BY id LIMIT 1', (group,)).fetchone()
    if r:
        c.execute('UPDATE cust_debitors SET is_primary=1 WHERE id=?', (r[0],))


def apply_import(c, db, import_id, actor='', records=None):
    """Kaldes af qs.confirm i SAMME transaktion, efter at QS-linjerne er skrevet: udfør de automatiske handlinger
    (beslutning 1 og 3) og log dem. Returnerer tallene (samme som forhåndsvisningen)."""
    _setup(c)
    res = _analyze_conn(c, db, new_import=import_id, file_lookups=file_lookups(records) if records is not None else None)
    vmap = {}
    for a in res['auto']:
        if a['kind'] == 'create':
            gkey = _new_group_key(c)
            vmap[a['vkey']] = gkey
            c.execute("INSERT INTO cust_groups(key,name,manual,updated) VALUES(?,?,1,?)", (gkey, a['name'][:160], _now()))
            _link(c, a['debitor_no'], gkey, a['name'], 'qs_new', actor, a.get('lookup') or '')
            det = {'debitor': a['debitor_no'], 'import_id': import_id}
            if a.get('lookup'):
                det['visningsnavn'] = a['lookup']   # #259: kortet vises med Look-Up Customer Name
            activity.log(c, 'debitor_card_created', 'koncern', gkey, new=a['name'], source='import', details=det)
        elif a['kind'] == 'rename':
            c.execute('UPDATE cust_debitors SET qs_name=? WHERE id=?', (a['new'][:160], a['id']))
            # #259: var kortet vist med Look-Up Customer Name, var det gamle Debitor Navn ikke kortets navn (ingen navneskift-boks)
            _add_alias(c, a['group'], a['old'], 'previous', actor, {'debitor': a['debitor_no'], 'primary': a['primary'], 'new': a['new'],
                                                                     'display': not a.get('lookup')})
            _debitor_alias(c, a['group'], a['debitor_no'], a['new'], a.get('lookup'), actor)
            activity.log(c, 'debitor_renamed', 'koncern', a['group'], field='Debitor Navn', old=a['old'], new=a['new'], source='import',
                         details={'debitor': a['debitor_no'], 'hovednavn': a['primary'], 'import_id': import_id})
        else:   # #259 (krav 5): nyt Look-Up Customer Name – kun visningsnavnet ændres; nøgle, kontakter, noter og koblinger er urørte
            c.execute('UPDATE cust_debitors SET lookup_name=? WHERE id=?', (a['new'][:160], a['id']))
            _debitor_alias(c, a['group'], a['debitor_no'], a['debitor_name'], a['new'], actor)
            activity.log(c, 'debitor_display_renamed', 'koncern', a['group'], field='Look-Up Customer Name', old=a['old'], new=a['new'],
                         source='import', details={'debitor': a['debitor_no'], 'hovednavn': a['primary'], 'import_id': import_id})
    if res['auto']:
        _bump(c)
    return summary(res)


# ---------------------------------------------------------------- køen på skærmen

def _match_dt(d):
    return str(d or '')[:19]


def report(db, tab='pending', q='', offset=0, limit=100, group=''):
    """Listen i Kundematch. tab: pending | done | rejected. Kun aflæsning."""
    data = cached(db)
    with sqlite3.connect(db) as c:
        try:
            imp = c.execute('SELECT id,filename,imported,counts FROM qs_imports ORDER BY id DESC LIMIT 1').fetchone()
        except sqlite3.OperationalError:
            imp = None
        _, _, dec = _state(c)
        stale = overview_stale(c)
    imp_info = None
    if imp:
        try:
            cnt = json.loads(imp[3] or '{}').get('debitors') or {}
        except ValueError:
            cnt = {}
        imp_info = {'filename': imp[1], 'imported': imp[2], 'known': cnt.get('known'), 'created': cnt.get('created'),
                    'renamed': cnt.get('renamed')}
    cards = data['cards']
    waiting = sum(1 for a in data['auto'] if a['kind'] == 'create')
    if tab == 'pending':
        rows = [dict(it) for it in data['items']]
    else:
        acts = DONE_ACTIONS if tab == 'done' else REJECT_ACTIONS
        rows = []
        for d in reversed(dec):
            if d['action'] not in acts:
                continue
            g = cards.info.get(d['group']) or ({'key': d['group'], 'name': d['details'].get('group_name') or d['group']} if d['group'] else None)
            rows.append({'key': d['item'], 'debitor_no': d['item'][2:] if d['item'].startswith('D:') else '',
                         'account_id': d['item'][2:] if d['item'].startswith('A:') else '', 'name': d['name'] or d['details'].get('qs_name', ''),
                         'names': d['details'].get('names_raw') or [], 'lines': 0, 'tab': tab, 'kind': '', 'kind_label': '', 'tone': 'neutral',
                         'decision': {'id': d['id'], 'action': d['action'], 'at': d['at'], 'actor': d['actor'], 'group': g}})
    if group:
        rows = [r for r in rows if any(x['key'] == group for x in r.get('candidates') or ())]
    qn = str(q or '').strip().casefold()
    if qn:
        def hay(r):
            parts = [r.get('debitor_no', ''), r.get('account_id', ''), r.get('name', '')] + list(r.get('names') or [])
            parts += [x.get('no', '') for x in (r.get('debitors') or [])]
            parts += [x.get('name', '') for x in (r.get('candidates') or [])]
            for k in ('current',):
                if r.get(k):
                    parts.append(r[k].get('name', ''))
            if r.get('decision') and r['decision'].get('group'):
                parts.append(r['decision']['group'].get('name', ''))
            return ' '.join(str(p) for p in parts).casefold()
        rows = [r for r in rows if qn in hay(r)]
    if tab == 'pending':
        rows.sort(key=lambda r: (-r['lines'], str(r['name']).casefold(), r['key']))
    total = len(rows)
    offset = max(0, int(offset or 0))
    if offset >= total:
        offset = max(0, (total - 1) // max(1, limit) * max(1, limit))
    k = data['counts']
    return {'has_qs': imp is not None, 'import': imp_info, 'counts': {'pending': k['pending'], 'done': k['done'], 'rejected': k['rejected']},
            'waiting_auto': waiting, 'rows': rows[offset:offset + limit], 'total': total, 'offset': offset, 'kinds': KINDS,
            'stale': stale}


def pending_for_group(db, key):
    """Antal debitorer i køen, der ligner dette kundekort (til advarslen på kortet)."""
    return sum(1 for it in cached(db)['items'] if any(x['key'] == key for x in it.get('candidates') or ()))


def pending_total(db):
    return cached(db)['counts']['pending']


# ---------------------------------------------------------------- afgørelser (kræver Koncernstruktur – se og rette)

def _item(c, db, key):
    res = _analyze_conn(c, db)
    return next((it for it in res['items'] if it['key'] == key), None), res


def decide(db, d, actor=''):
    """Én afgørelse i Kundematch. Alt i én transaktion med hændelsen i aktivitetsloggen. Er rækken ændret (afgjort af en
    anden, ny import …), afvises afgørelsen (Conflict) – intet gemmes."""
    action = str(d.get('action') or '')
    key = str(d.get('key') or '')[:200]
    c = sqlite3.connect(db, timeout=30)
    c.isolation_level = None
    try:
        _setup(c)
        c.execute('BEGIN IMMEDIATE')
        out = _decide(c, db, action, key, d, actor)
        _bump(c)
        c.execute('COMMIT')
    except BaseException:
        if c.in_transaction:
            c.execute('ROLLBACK')
        raise
    finally:
        c.close()
    with _LOCK:
        _CACHE['key'] = None
    return out


def _group_exists(c, db, gkey):
    kd = _koncern(db)
    return gkey in kd['groups']


def _decide(c, db, action, key, d, actor):
    now = _now()
    if action == 'undo':
        try:
            did = int(d.get('decision'))
        except (TypeError, ValueError):
            raise ValueError('Ugyldig afgørelse')
        row = c.execute('SELECT item_key,action,group_key,name,details FROM cust_match_decisions WHERE id=? AND undone IS NULL', (did,)).fetchone()
        if not row:
            raise Conflict('Afgørelsen er allerede fortrudt eller findes ikke. Opdatér listen.')
        item, act, gkey, name, det = row
        det = json.loads(det or '{}')
        c.execute('UPDATE cust_match_decisions SET undone=?,undone_by=? WHERE id=?', (now, str(actor or '')[:120], did))
        for lid in det.get('link_ids') or []:
            r = c.execute('SELECT group_key FROM cust_debitors WHERE id=? AND removed IS NULL', (lid,)).fetchone()
            if r:
                c.execute("UPDATE cust_debitors SET removed=?,removed_by=?,removed_reason='Afgørelse i Kundematch fortrudt' WHERE id=?",
                          (now, str(actor or '')[:120], lid))
                _promote(c, r[0])
        for aid in det.get('alias_ids') or []:
            c.execute('UPDATE cust_name_aliases SET removed=?,removed_by=? WHERE id=? AND removed IS NULL', (now, str(actor or '')[:120], aid))
        # "Flyt": koblingen til den tidligere kunde kommer ikke automatisk tilbage – debitoren står igen i køen
        activity.log(c, 'kundematch_undone', 'koncern', gkey or item, old=act, details={'item': item, 'decision': did})
        return {'ok': True}
    if action not in ACTIONS:
        raise ValueError('Ukendt handling')
    it, res = _item(c, db, key)
    if not it:
        raise Conflict('Rækken er allerede afklaret eller findes ikke længere (fx efter en ny QS-import). Opdatér listen. Intet er gemt.')
    expect = str(d.get('kind') or '')
    if expect and expect != it['kind']:
        raise Conflict('Rækken er ændret, siden listen blev vist. Opdatér listen. Intet er gemt.')
    gkey = str(d.get('group_key') or '')[:200]
    if it['kind'] == 'accounts':
        return _decide_account(c, action, key, it, gkey, actor, now)
    no = it['debitor_no']
    name = str(d.get('name') or '').strip() or it['name']
    if it['names'] and name not in it['names']:
        raise ValueError('Navnet findes ikke på debitoren i QS-filen')
    det = {'qs_name': name, 'names_raw': it['names'], 'names': _sig(it['names']), 'kind': it['kind']}
    link_ids, alias_ids = [], []
    if action in ('link', 'move'):
        if not gkey or not _group_exists(c, db, gkey):
            raise ValueError('Vælg en kunde fra listen')
        det['group_name'] = res['cards'].info.get(gkey, {}).get('name', '')
        if no:
            cur = c.execute('SELECT id,group_key FROM cust_debitors WHERE debitor_no=? AND removed IS NULL', (no,)).fetchone()
            if cur and action == 'link' and cur[1] == gkey:
                c.execute('UPDATE cust_debitors SET qs_name=? WHERE id=?', (name[:160], cur[0]))
                # #259: kun hvis der ikke allerede er et gemt navn – uden for en import kan QS-linjerne bære et bevaret, ældre navn
                # (en tom celle), så en afgørelse ændrer aldrig et visningsnavn, en import har sat (review af PR #277)
                if it.get('lookup') and not c.execute("SELECT 1 FROM cust_debitors WHERE id=? AND lookup_name<>''", (cur[0],)).fetchone():
                    c.execute('UPDATE cust_debitors SET lookup_name=? WHERE id=?', (it['lookup'][:160], cur[0]))
                    a = _debitor_alias(c, gkey, no, name, it['lookup'], actor)
                    if a:
                        alias_ids.append(a)
            else:
                if cur:
                    if action != 'move':
                        raise Conflict(f'Debitor {no} hører allerede til en anden kunde. Brug "Flyt til anden kunde…".')
                    c.execute("UPDATE cust_debitors SET removed=?,removed_by=?,removed_reason='Flyttet i Kundematch' WHERE id=?",
                              (_now(), str(actor or '')[:120], cur[0]))
                    det['moved_from'] = cur[1]
                    _promote(c, cur[1])
                lid, _ = _link(c, no, gkey, name, 'kundematch', actor, it.get('lookup') or '')
                link_ids.append(lid)
            for other in it['names']:
                if other.casefold() != name.casefold():
                    a = _add_alias(c, gkey, other, 'kundematch', actor, {'debitor': no})
                    if a:
                        alias_ids.append(a)
        else:
            a = _add_alias(c, gkey, name, 'kundematch', actor, {'debitor': ''})
            if a:
                alias_ids.append(a)
    elif action == 'create':
        if not no:
            raise ValueError('Uden debitornummer oprettes intet kundekort. Vælg en kunde eller "Lad stå".')
        gkey = _new_group_key(c)
        c.execute("INSERT INTO cust_groups(key,name,manual,updated) VALUES(?,?,1,?)", (gkey, name[:160], _now()))
        lid, _ = _link(c, no, gkey, name, 'kundematch', actor, it.get('lookup') or '')
        link_ids.append(lid)
        det['group_name'] = it.get('lookup') or name
    elif action == 'reject':
        if not gkey:
            raise ValueError('Forslaget mangler')
        det['group_name'] = res['cards'].info.get(gkey, {}).get('name', '')
    elif action == 'keep':
        if it['kind'] != 'conflict' or not it.get('current'):
            raise ValueError('"Behold" gælder kun et nummer, der allerede hører til en kunde')
        gkey = it['current']['key']
        det['group_name'] = it['current']['name']
    elif action == 'leave':
        if it['kind'] not in ('missing', 'noname', 'none'):
            raise ValueError('"Lad stå" gælder kun rækker uden debitornummer eller uden forslag')
    det['link_ids'], det['alias_ids'] = link_ids, alias_ids
    did = c.execute('INSERT INTO cust_match_decisions(item_key,action,group_key,name,details,at,actor) VALUES(?,?,?,?,?,?,?)',
                    (key, action, gkey, name[:160], json.dumps(det, ensure_ascii=False), now, str(actor or '')[:120])).lastrowid
    activity.log(c, 'kundematch_decided', 'koncern', gkey or key, new=action, field='Kundematch',
                 details={'item': key if no else 'navn uden debitornummer', 'debitor': no, 'decision': did})
    return {'ok': True, 'decision': did, 'group_key': gkey}


def _decide_account(c, action, key, it, gkey, actor, now):
    """#228 (beslutning 5): en Cisco-konto med flere debitornumre. "Knyt til <kunde>" (kun en af kontoens kunder) kobler kontoen
    til kortet for ansvarlig på tværs af konti; "Lad stå" lader den være ukoblet. Intet debitornummer eller alias ændres."""
    det = {'kind': 'accounts', 'account': it['account_id'], 'debitors': sorted(x['no'] for x in it['debitors']),
           'qs_name': it['name'], 'names_raw': it['names'], 'link_ids': [], 'alias_ids': []}
    if action == 'link':
        g = next((x for x in it['candidates'] if x['key'] == gkey), None)
        if not g:
            raise ValueError('Vælg en af de kunder, kontoens debitornumre hører til')
        det['group_name'] = g['name']
    elif action == 'leave':
        gkey = ''
    else:
        raise ValueError('For en Cisco-konto kan du kun knytte den til en af dens kunder eller vælge "Lad stå"')
    did = c.execute('INSERT INTO cust_match_decisions(item_key,action,group_key,name,details,at,actor) VALUES(?,?,?,?,?,?,?)',
                    (key, action, gkey, str(it['name'] or '')[:160], json.dumps(det, ensure_ascii=False), now, str(actor or '')[:120])).lastrowid
    activity.log(c, 'kundematch_decided', 'koncern', gkey or key, new=action, field='Kundematch',
                 details={'item': key, 'debitors': det['debitors'], 'decision': did})
    return {'ok': True, 'decision': did, 'group_key': gkey}


# ---------------------------------------------------------------- kundekortet

def card_action(db, d, actor=''):
    """Handlinger på kundekortet: Brug som hovednavn, Fjern debitornummer, Tilføj/Fjern alias."""
    act = str(d.get('action') or '')
    gkey = str(d.get('group_key') or '')[:200]
    if not gkey:
        raise ValueError('Kunde mangler')
    c = sqlite3.connect(db, timeout=30)
    c.isolation_level = None
    try:
        _setup(c)
        c.execute('BEGIN IMMEDIATE')
        now, who = _now(), str(actor or '')[:120]
        if act in ('primary', 'remove'):
            no = clean_no(d.get('debitor_no'))
            r = c.execute('SELECT id,is_primary,qs_name FROM cust_debitors WHERE debitor_no=? AND group_key=? AND removed IS NULL', (no, gkey)).fetchone()
            if not r:
                raise Conflict('Debitornummeret findes ikke (længere) på kundekortet. Opdatér siden.')
            if act == 'primary':
                old = c.execute('SELECT qs_name FROM cust_debitors WHERE group_key=? AND removed IS NULL AND is_primary=1', (gkey,)).fetchone()
                c.execute('UPDATE cust_debitors SET is_primary=0 WHERE group_key=? AND removed IS NULL', (gkey,))
                c.execute('UPDATE cust_debitors SET is_primary=1 WHERE id=?', (r[0],))
                activity.log(c, 'debitor_primary', 'koncern', gkey, field='Hovednavn', old=old[0] if old else '', new=r[2], details={'debitor': no})
            else:
                c.execute('UPDATE cust_debitors SET removed=?,removed_by=?,removed_reason=? WHERE id=?',
                          (now, who, str(d.get('reason') or 'Fjernet fra kundekortet')[:300], r[0]))
                _promote(c, gkey)
                activity.log(c, 'debitor_removed', 'koncern', gkey, old=no, details={'debitor': no})
        elif act == 'alias_add':
            name = str(d.get('alias') or '').strip()
            if not name or len(name) > 160:
                raise ValueError('Skriv et alias (højst 160 tegn)')
            aid = _add_alias(c, gkey, name, 'user', who)
            if not aid:
                raise ValueError('Aliaset findes allerede på kundekortet')
            activity.log(c, 'customer_alias_added', 'koncern', gkey, new=name)
        elif act == 'alias_remove':
            try:
                aid = int(d.get('id'))
            except (TypeError, ValueError):
                raise ValueError('Ugyldigt alias')
            r = c.execute("SELECT alias FROM cust_name_aliases WHERE id=? AND group_key=? AND source='user' AND removed IS NULL", (aid, gkey)).fetchone()
            if not r:
                raise ValueError('Kun aliaser, en bruger har tilføjet, kan fjernes')
            c.execute('UPDATE cust_name_aliases SET removed=?,removed_by=? WHERE id=?', (now, who, aid))
            activity.log(c, 'customer_alias_removed', 'koncern', gkey, old=r[0])
        else:
            raise ValueError('Ukendt handling')
        _bump(c)
        c.execute('COMMIT')
    except BaseException:
        if c.in_transaction:
            c.execute('ROLLBACK')
        raise
    finally:
        c.close()
    with _LOCK:
        _CACHE['key'] = None
    return {'ok': True}


def card_info(c, key, g, kd_links, entities, debs, aliases, display):
    """Kortets sektion "Navne og debitornumre": debitornumre, aliaser med kilde og et automatisk navneskift (30 dage)."""
    dl = debs.get(key, [])
    out_aliases, seen = [], {display.casefold()}
    for a in aliases.get(key, []):
        if a['name'].casefold() in seen:
            continue
        seen.add(a['name'].casefold())
        lbl = SOURCE_LABELS.get(a['source'], a['source'])
        out_aliases.append({'id': a['id'], 'name': a['name'], 'source': a['source'], 'label': lbl, 'date': str(a['added'] or '')[:10],
                            'removable': a['source'] == 'user'})
    for d in dl:
        if d['name'] and d['name'].casefold() not in seen and not d['primary']:
            seen.add(d['name'].casefold())
    derived = []
    if g.get('name'):
        derived.append((g['name'], 'Cisco'))
    for e in g.get('entities') or ():
        if e in entities and entities[e]['name']:
            derived.append((entities[e]['name'], 'Cisco'))
    for n in sorted(g.get('names') or (), key=str.casefold):
        src = kd_links.get(n, {})
        derived.append((n, src.get('origin_label') or 'Kundenavn'))
    for n, lbl in derived:
        if n.casefold() in seen:
            continue
        seen.add(n.casefold())
        out_aliases.append({'id': None, 'name': n, 'source': 'derived', 'label': lbl, 'date': '', 'removable': False})
    rename = None
    lim = (datetime.date.today() - datetime.timedelta(days=RENAME_NOTICE_DAYS)).isoformat()
    for a in reversed(aliases.get(key, [])):
        if a['source'] == 'previous' and a['note'].get('primary') and a['note'].get('display', True) and str(a['added'] or '')[:10] >= lim:
            rename = {'old': a['name'], 'date': str(a['added'] or '')[:10]}
            break
    return {'debitors': [{'no': d['no'], 'name': d['name'], 'primary': d['primary'], 'source': d['source'], 'added': str(d['added'] or '')[:10]}
                         for d in dl],
            'aliases': out_aliases, 'rename': rename, 'name_from_qs': bool(dl), 'name_source': name_source(dl)}
