"""#229 (v1.52.0) og #295 (v1.58.0, E3): fast serviceansvarlig sat manuelt i Fornyelsesoverblikket.

Ejerens beslutninger 03-11-2026 (7 og 8), 04-11-2026 (valg A) og E3 af 10-11-2026 (#295):

* En fast ansvarlig gemmes som en REGEL – ikke pr. linje. Den gælder alle nuværende og fremtidige Service- og Licenslinjer i
  sit område (også minor, EA og fravalgte), indtil den ændres eller fjernes ("Brug automatisk ansvarlig").
* Områder (#295, E3): "Hele koncernen" (scope 'koncern', nøgle = den øverste debitor – også debitorer, der senere lægges
  ind), "Kun debitor <nr>" (scope 'debitor', nøgle = debitorens række) og Cisco-kontoen for linjer uden debitor (scope
  'account', valg A). Rækkefølge: Kun debitor -> Hele koncernen -> Cisco-konto. Gamle kortregler (scope 'card') er omsat
  eller ophørt ved opgraderingen (kundekort.upgrade) og bruges ikke længere – de slettes aldrig.
* Reglen ligger øverst i rækkefølgen for ansvarlig (kundekort.derive) og overskrives aldrig af en import.
* Status, kommentarer, bookinger, periodehistorik og Subscriptions røres ikke. Kun renewal_rows.owner/owner_src ændres
  (afledt visning, som bygges af reglerne).
* Tabellen owner_rules kan kun tilføjes til: en ændring eller fjernelse markerer den gamle regel fjernet med tid og
  person; en trigger forhindrer sletning. Hver rettelse og fjernelse logges i aktivitetsloggen i samme transaktion.
"""
import collections
import datetime
import hashlib
import json
import sqlite3

import activity
import recon

SRC = 'Sat manuelt'          # kildeteksten ved ansvarlig (designspec afsnit 6)
SCOPES = ('koncern', 'debitor', 'account')   # #295 (E3); 'card' findes kun som ophørt historik
SCOPE_LABELS = {'koncern': 'Hele koncernen', 'debitor': 'Kun debitor', 'account': 'Cisco-konto'}
LINES_MAX = 1000             # højst så mange linjer i "Vis de N linjer" (antallet er altid det fulde)


class Conflict(Exception):
    """Ændret imens: forhåndsvisningen passer ikke længere (409). data = den nye forhåndsvisning."""
    def __init__(self, msg, data=None):
        super().__init__(msg)
        self.data = data or {}


# #261: en takeover-rækkes maskerede kunde-ID bruges aldrig til en kontoregel (recon.TAKEOVER_RULE). En gemt regel på en konto,
# der kun står på takeover-rækker, er uden virkning; den vises som det og kan fjernes ("Brug automatisk"). Intet slettes.
TAKEOVER_TEXT = ('Linjen er en takeover-mulighed. Cisco skjuler kundens nummer på den, så ansvarlig kan ikke sættes for '
                 'Cisco-kontoen – kun for linjens debitor, når den har en.')

STALE_MSG = 'Nogen har ændret ansvarlig for kunden, mens du havde vinduet åbent. Se den nye forhåndsvisning, og gem igen.'


def _now():
    return datetime.datetime.now().isoformat(timespec='seconds')


def setup(c):
    c.execute('CREATE TABLE IF NOT EXISTS owner_rules (id INTEGER PRIMARY KEY, scope TEXT NOT NULL, key TEXT NOT NULL, '
              "owner TEXT NOT NULL, name TEXT NOT NULL DEFAULT '', set_at TEXT, set_by TEXT NOT NULL DEFAULT '', "
              "removed_at TEXT, removed_by TEXT NOT NULL DEFAULT '')")
    # højst én gældende regel pr. kunde/konto (fjernede regler bevares som historik)
    c.execute('CREATE UNIQUE INDEX IF NOT EXISTS owner_rules_one ON owner_rules(scope,key) WHERE removed_at IS NULL')
    c.execute("CREATE TRIGGER IF NOT EXISTS owner_rules_no_delete BEFORE DELETE ON owner_rules BEGIN "
              "SELECT RAISE(ABORT,'Reglerne for serviceansvarlig kan ikke slettes'); END")


def rules(c):
    """{'koncern': {nøgle: regel}, 'debitor': {...}, 'account': {...}} for de gældende regler. Tom, hvis tabellen ikke findes."""
    out = {k: {} for k in SCOPES}
    try:
        for r in c.execute('SELECT id,scope,key,owner,name,set_at,set_by FROM owner_rules WHERE removed_at IS NULL'):
            if r[1] in out:
                out[r[1]][r[2]] = {'id': r[0], 'scope': r[1], 'key': r[2], 'owner': r[3], 'name': r[4], 'set_at': r[5] or '', 'set_by': r[6] or ''}
    except sqlite3.OperationalError:
        pass
    return out


def effective_for(r, rs):
    """Den regel, der gælder for en Cisco-linje (E3): Kun debitor (linjens række eller debitor) -> Hele koncernen -> Cisco-konto."""
    for k in (r.get('deb_row'), r.get('deb_no')):
        if k and k in rs['debitor']:
            return rs['debitor'][k]
    k = r.get('card_key')
    if k and k in rs['koncern']:
        return rs['koncern'][k]
    if r.get('rule') == recon.TAKEOVER_RULE:
        return None   # #261: en kontoregel gælder aldrig en takeover-række
    cid = str((r.get('acc_id') if r.get('acc_id') is not None else r.get('customer_id')) or '')
    if cid and cid in rs['account']:
        return rs['account'][cid]
    return None


def _without(rs, drop_ids):
    return {s: {k: v for k, v in m.items() if v['id'] not in drop_ids} for s, m in rs.items()}


def _with(rs, scope, key, owner):
    out = {s: dict(m) for s, m in rs.items()}
    out[scope][key] = {'id': -1, 'scope': scope, 'key': key, 'owner': owner, 'name': '', 'set_at': '', 'set_by': ''}
    return out


def apply_table(c):
    """Læg de gældende regler på det nuværende overblik (renewal_rows) uden fuld ombygning – efter gem/fjern og efter en
    ombygning, der var i gang imens (renewal._reapply). Linjer uden regel får den automatiske ansvarlige tilbage; tilbuddets
    ansvarlige (sidste udvej) genberegnes bagefter. Kaldes i en åben skrivetransaktion. Returnerer antal ændrede linjer."""
    import kundekort
    import renewal
    rs = rules(c)
    st = kundekort.load(c)
    # Kun linjer, en regel kan ramme: linjer med "Sat manuelt" nu (en regel kan være fjernet) og linjerne i reglernes områder
    debs = sorted({n for n in st.reg if st.head(n) in rs['debitor']} | set(rs['debitor']))
    try:
        rows = c.execute(
            "SELECT rid,COALESCE(card_key,''),COALESCE(acc_id,''),COALESCE(deb_no,''),owner,owner_src,COALESCE(owner_base,owner),COALESCE(owner_base_src,owner_src),"
            "COALESCE(owner_auto,''),COALESCE(owner_auto_src,''),COALESCE(rule,'') FROM renewal_rows WHERE src='cisco' AND (owner_src=? OR owner_base_src=? OR "
            "card_key IN (SELECT value FROM json_each(?)) OR deb_no IN (SELECT value FROM json_each(?)) OR acc_id IN (SELECT value FROM json_each(?)))",
            (SRC, SRC, json.dumps(sorted(rs['koncern'])), json.dumps(debs), json.dumps(sorted(rs['account'])))).fetchall()
    except sqlite3.OperationalError:
        return 0
    canon = renewal._employees(c)
    changed = []
    for rid, ck, cid, no, owner, src, base, base_src, auto, auto_src, rl in rows:
        rule = effective_for({'deb_no': no, 'deb_row': st.head(no) if no else '', 'card_key': ck, 'acc_id': cid, 'rule': rl}, rs)
        if not rule and base_src != SRC and src != SRC:
            continue
        want = (canon(rule['owner']), SRC) if rule else (auto or '', auto_src or '')
        if want != (base or '', base_src or '') or (rule and want != (owner or '', src or '')):
            c.execute('UPDATE renewal_rows SET owner=?,owner_src=?,owner_base=?,owner_base_src=? WHERE rid=?', (want[0], want[1], want[0], want[1], rid))
            changed.append(rid)
    if changed:
        renewal.apply_quote_owners(c)   # tom igen -> tilbuddets ansvarlige som sidste udvej (som ved ombygning)
        renewal._refresh_stext(c, 'rid IN (SELECT value FROM json_each(?))', (json.dumps(changed),))
    return len(changed)


# ---------------------------------------------------------------- området bag en linje

def _card_names(db):
    """Koncernens navn (den øverste debitors) pr. card_key (#295). Bruges også af Flere serviceansvarlige (#235)."""
    try:
        import kundekort
        with sqlite3.connect(db) as c:
            st = kundekort.load(c)
            return {t: st.name(t) or t for t in st.members()}
    except Exception:
        return {}


def _employees(c):
    import home
    return home._employees(c)[1]


def target(c, db, d):
    """Området for en ny/ændret regel (E3). d: {rid | customer_id, scope: 'koncern' (standard) | 'debitor' | 'account',
    debitor}. En linje med debitor: Hele koncernen eller Kun debitor (linjens række, eller den valgte debitor i koncernen).
    En linje uden debitor: kun Cisco-kontoen (valg A). Returnerer {scope, key, name, unsure, koncern, debitors} eller ValueError."""
    import kundekort
    if not isinstance(d, dict):
        d = {'customer_id': d}
    rid = d.get('rid')
    if rid not in (None, ''):
        try:
            rid = int(rid)
        except (TypeError, ValueError):
            raise ValueError('Ugyldig linje')
        row = c.execute("SELECT customer_id,customer,COALESCE(card_key,''),COALESCE(deb_no,''),COALESCE(rule,'') FROM renewal_rows WHERE src='cisco' AND rid=?",
                        (rid,)).fetchone()
        if not row:
            raise ValueError('Linjen findes ikke længere i Fornyelsesoverblikket. Opdatér listen.')
    else:
        cid = str(d.get('customer_id') or '').strip()
        if not cid:
            raise ValueError('Linjen har ingen Cisco-konto. Ansvarlig kan kun rettes for linjer fra Ciscos data.')
        # #261: en takeover-række vælges kun, når kontoen ikke står på andre linjer (så afvises den nedenfor)
        row = c.execute("SELECT customer_id,customer,COALESCE(card_key,''),COALESCE(deb_no,''),COALESCE(rule,'') FROM renewal_rows WHERE src='cisco' "
                        "AND customer_id=? ORDER BY COALESCE(rule,'')='takeover',COALESCE(card_key,'')='' ,rid LIMIT 1", (cid,)).fetchone()
        if not row:
            raise ValueError('Cisco-kontoen findes ikke i Fornyelsesoverblikket.')
    cid, cust, kon, no, rl = row[0] or '', row[1] or '', row[2], row[3], row[4]
    st = kundekort.load(c)
    scope = str(d.get('scope') or ('koncern' if kon else 'account'))
    if scope not in SCOPES:
        raise ValueError('Ugyldigt område')
    if not kon or scope == 'account':
        if not cid:
            raise ValueError('Linjen har ingen Cisco-konto.')
        if rl == recon.TAKEOVER_RULE:
            # #261: Cisco-konto tilbydes aldrig for en takeover-linje. Kun en gemt regel på en konto, der KUN står på takeover-rækker
            # (uden virkning), kan åbnes – og kun for at fjerne den ("Brug automatisk").
            if not (cid in rules(c)['account'] and _takeover_only(c, cid)):
                raise ValueError(TAKEOVER_TEXT)
            return {'scope': 'account', 'key': cid, 'name': cust, 'unsure': True, 'koncern': '', 'debitors': [], 'customer_id': cid,
                    'takeover_only': True}
        return {'scope': 'account', 'key': cid, 'name': cust, 'unsure': True, 'koncern': '', 'debitors': [], 'customer_id': cid}
    debs = [{'no': n, 'name': st.name(n), 'row': st.head(n)} for n in st.members().get(kon, [kon])]
    line_row = st.head(no) if no and st.known(no) else ''   # #295 A2: linjens debitorrække ("Kun debitor <nr>" i vinduet)
    if scope == 'debitor':
        want = str(d.get('debitor') or '').strip() or st.head(no)
        if st.top(want) != kon:
            raise ValueError(f'Debitor {want} hører ikke til koncernen')
        key = st.head(want)
        return {'scope': 'debitor', 'key': key, 'name': st.name(key) or key, 'unsure': False, 'koncern': kon, 'koncern_name': st.name(kon),
                'debitors': debs, 'customer_id': cid, 'line_row': line_row}
    return {'scope': 'koncern', 'key': kon, 'name': st.name(kon) or kon, 'unsure': False, 'koncern': kon, 'koncern_name': st.name(kon),
            'debitors': debs, 'customer_id': cid, 'line_row': line_row}


_RCOLS = ('rid', 'ident', 'customer', 'customer_id', 'card_key', 'deb_no', 'category', 'product', 'serial', 'instance', 'end_iso', 'minor',
          'owner', 'owner_src', 'owner_auto', 'owner_auto_src', 'rule', 'acc_id')


def _takeover_only(c, cid):
    import kundekort
    return bool(kundekort.takeover_only(c, [cid]))


def takeover_lines(c, cid):
    """#261: antal takeover-linjer med Cisco-kontoen (de ændres aldrig af en kontoregel)."""
    try:
        return c.execute("SELECT COUNT(*) FROM renewal_rows WHERE src='cisco' AND customer_id=? AND rule=?", (cid, recon.TAKEOVER_RULE)).fetchone()[0]
    except sqlite3.OperationalError:
        return 0


def _scope_rows(c, t):
    import kundekort
    sel = ("SELECT rid,ident,customer,customer_id,COALESCE(card_key,''),COALESCE(deb_no,''),category,product,serial,instance,end_iso,minor,owner,owner_src,"
           "COALESCE(owner_auto,''),COALESCE(owner_auto_src,''),COALESCE(rule,''),COALESCE(acc_id,'') FROM renewal_rows WHERE src='cisco' AND ")
    if t['scope'] == 'account':   # #261: kun linjer, kontoreglen kan ramme (acc_id er tom for takeover-rækker)
        rows = [dict(zip(_RCOLS, r)) for r in c.execute(sel + 'acc_id=? ORDER BY customer_id,end_iso,rid', (t['key'],))]
    else:
        rows = [dict(zip(_RCOLS, r)) for r in c.execute(sel + 'card_key=? ORDER BY customer_id,end_iso,rid', (t['koncern'],))]
    st = kundekort.load(c)
    for r in rows:
        r['deb_row'] = st.head(r['deb_no']) if r['deb_no'] else ''
    if t['scope'] == 'debitor':
        rows = [r for r in rows if r['deb_row'] == t['key']]
    return rows


def _after(c, rows, rs):
    """Forventet ansvarlig med reglerne rs: gældende regel; ellers den automatiske ansvarlige; tom -> tilbuddets ansvarlige
    som sidste udvej (samme funktion som ombygningen)."""
    import pmc
    import renewal
    canon = renewal._employees(c)
    qlinks = None
    out = []
    for r in rows:
        rule = effective_for(r, rs)
        if rule:
            out.append((canon(rule['owner']), SRC))
            continue
        o, s = r['owner_auto'], r['owner_auto_src']
        if not o and not r['minor']:
            if qlinks is None:
                qlinks = pmc.quote_links_c(c)
            qo = renewal.quote_owner(r, qlinks)
            if qo:
                o, s = canon(qo[0]), 'Tilbud ' + qo[1]
        out.append((o, s))
    return out


def _count(pairs):
    n = collections.Counter(o for o, _ in pairs)
    return [{'owner': o, 'n': k} for o, k in sorted(n.items(), key=lambda x: (-x[1], x[0] == '', x[0].casefold()))]


def _key(t, rules_, rows, action, owner):
    h = hashlib.sha256()
    h.update(json.dumps([t['scope'], t['key'], action, owner, [[r['id'], r['owner']] for r in rules_],
                         [(r['ident'], r['customer_id'], r['owner'], r['owner_src'], r['owner_auto'], r['owner_auto_src']) for r in rows]],
                        ensure_ascii=False).encode())
    return h.hexdigest()[:24]


def _rule_view(r):
    return r and {'scope': r['scope'], 'key': r['key'], 'owner': r['owner'], 'set_by': r['set_by'], 'set_at': r['set_at']}


def plan(c, db, d):
    """Forhåndsvisningen – den samme beregning, som gem bruger. d: {rid | customer_id, scope, debitor, action: 'set'|'auto',
    owner}. Skriver intet."""
    action = str(d.get('action') or 'set')
    if action not in ('set', 'auto'):
        raise ValueError('Ugyldig handling')
    t = target(c, db, d)
    rs = rules(c)
    rule = rs[t['scope']].get(t['key'])
    rows = _scope_rows(c, t)
    # Review AFL-247-2 (P1), stadig gældende: en kontoregel (valg A), der gælder for linjer i området, fordi området ingen
    # højere regel har, vises i vinduet og fjernes med "Brug automatisk ansvarlig" – ellers ville linjerne stå "Sat manuelt"
    # uden en regel, man kan fjerne. Kontoens øvrige linjer regnes med i forhåndsvisningen.
    sub = []
    dead = []   # #261: gemte kontoregler på konti, der kun står på takeover-rækker – uden virkning, men kan fjernes
    if t['scope'] != 'account':
        live = {effective_for(r, rs)['key'] for r in rows if (effective_for(r, rs) or {}).get('scope') == 'account'}
        sub = [rs['account'][k] for k in sorted(live)]
        tk = sorted({r['customer_id'] for r in rows if r['rule'] == recon.TAKEOVER_RULE and r['customer_id'] in rs['account']} - live)
        if tk:
            import kundekort
            only = kundekort.takeover_only(c, tk)
            dead = [rs['account'][k] for k in tk if k in only]
        # Review AFL-312-2 (P1): fjernes en kontoregel fra et koncern-/debitorområde, regnes kontoens øvrige linjer med, så
        # forhåndsvisningens antal, linjeliste og kontrolnøgle dækker alt, gem ændrer (apply_table genberegner hele kontoen).
        # Døde regler (kun takeover-rækker) har ingen linjer, den kan ramme (acc_id er tom for takeover-rækker).
        if sub and action == 'auto':
            have = {r['rid'] for r in rows}
            for a in sub:
                extra = _scope_rows(c, {'scope': 'account', 'key': a['key'], 'koncern': ''})
                rows += [r for r in extra if r['rid'] not in have]
                have |= {r['rid'] for r in extra}
    elif t.get('takeover_only'):
        dead = [rule] if rule else []
        rule = None
        if action != 'auto':
            raise ValueError(TAKEOVER_TEXT)
    employees = _employees(c)
    owner = str(d.get('owner') or '').strip()
    accounts = collections.OrderedDict()
    for r in rows:
        a = accounts.setdefault(r['customer_id'], {'id': r['customer_id'], 'name': r['customer'] or '', 'n': 0, 'now': collections.Counter()})
        a['n'] += 1
        a['now'][r['owner'] or ''] += 1
    # "Nu" (tillæg 3 afsnit 3): alle faste valg på koncernen
    now_rules = []
    if t['koncern']:
        if rs['koncern'].get(t['koncern']):
            now_rules.append(_rule_view(rs['koncern'][t['koncern']]))
        for x in t['debitors']:
            if x['row'] == x['no'] and rs['debitor'].get(x['no']):
                now_rules.append(_rule_view(rs['debitor'][x['no']]))
    elif rule:
        now_rules.append(_rule_view(rule))
    out = {'scope': t['scope'], 'scope_label': SCOPE_LABELS[t['scope']], 'key': t['key'], 'name': t['name'], 'unsure': t['unsure'],
           'koncern': t['koncern'], 'koncern_name': t.get('koncern_name', ''), 'debitors': t['debitors'], 'line_row': t.get('line_row', ''),
           'rule': _rule_view(rule), 'rules_now': now_rules,
           'account_rules': [{'account': r['key'], 'owner': r['owner'], 'set_by': r['set_by'], 'set_at': r['set_at'], 'active': True} for r in sub] +
                            [{'account': r['key'], 'owner': r['owner'], 'set_by': r['set_by'], 'set_at': r['set_at'], 'active': False,
                              'takeover_only': True} for r in dead],   # #261: "Gælder ikke – kun takeover-linjer"
           'takeover_same': takeover_lines(c, t['key']) if t['scope'] == 'account' else 0,   # #261: "N takeover-linjer … ændres ikke"
           'takeover_only': bool(t.get('takeover_only')),
           'employees': employees, 'total': len(rows), 'now': _count([(r['owner'] or '', r['owner_src']) for r in rows]),
           'action': action, 'owner': owner}
    after = None
    if action == 'set' and owner:
        if owner not in employees:
            raise ValueError('Vælg en medarbejder fra listen.')
        after = _after(c, rows, _with(rs, t['scope'], t['key'], owner))
    elif action == 'auto':
        if not rule and not sub and not dead:
            raise ValueError('Der er ingen fast ansvarlig for det valgte område.')
        after = _after(c, rows, _without(rs, {x['id'] for x in ([rule] if rule else []) + sub + dead}))
    if after is not None:
        change = [r for r, a in zip(rows, after) if (r['owner'] or '') != a[0] or (action == 'auto' and (r['owner_src'] or '') != a[1])]
        for r, a in zip(rows, after):
            accounts[r['customer_id']].setdefault('after', collections.Counter())[a[0]] += 1
        out['change'] = {'n': len(change), 'service': sum(1 for r in change if r['category'] == 'service'),
                         'license': sum(1 for r in change if r['category'] == 'license'),
                         'rids': [r['rid'] for r in change]}
        out['after'] = [dict(x, src=sorted({s for (o, s) in after if o == x['owner']})) for x in _count(after)]
        # "Forventet bagefter" (tillæg 3): linjer, der beholder en anden fast ansvarlig (Kun debitor vinder)
        if action == 'set':
            keep = collections.Counter(a[0] for r, a in zip(rows, after) if a[0] != owner)
            out['keep_other'] = [{'owner': o, 'n': n} for o, n in keep.most_common()]
        # En kontoregel i området kan altid gøres til områdets regel – også med samme person (AFL-247-2)
        out['nothing'] = action == 'set' and ((not change and rule is None and not sub) or (rule is not None and rule['owner'] == owner))
        out['lines'] = [{'rid': r['rid'], 'customer': r['customer'], 'customer_id': r['customer_id'], 'category': r['category'],
                         'product': r['product'], 'serial': r['serial'], 'instance': r['instance'], 'end_iso': r['end_iso'],
                         'owner': r['owner'] or '', 'minor': r['minor'], 'debitor': r['deb_no']} for r in change[:LINES_MAX]]
    out['accounts'] = [{'id': a['id'], 'name': a['name'], 'n': a['n'], 'now': _count([(o, '') for o, k in a['now'].items() for _ in range(k)]),
                        'after': _count([(o, '') for o, k in a.get('after', {}).items() for _ in range(k)]) if after is not None else None}
                       for a in accounts.values()]
    out['n_accounts'] = len(accounts)
    out['key_check'] = _key(t, ([rule] if rule else []) + sub + dead, rows, action, owner)
    out['_rule_ids'] = ([rule['id']] if rule else []) + ([x['id'] for x in sub + dead] if action == 'auto' else [])
    return out


def _summary(counts):
    return ', '.join(f"{x['owner'] or 'ingen'} ({x['n']})" for x in counts)


def save(db, d, actor=''):
    """Gem (action 'set') eller fjern (action 'auto') reglen for det valgte område. Planen beregnes igen inde i skrivelåsen;
    passer kontrolnøglen ikke (ændret imens), gemmes intet (Conflict med den nye forhåndsvisning). Alt eller intet: regel,
    overblik og aktivitetslog i samme transaktion."""
    import renewal
    renewal.rebuild(db)
    action = str(d.get('action') or 'set')
    c = sqlite3.connect(db, timeout=30, isolation_level=None)
    try:
        c.execute('BEGIN IMMEDIATE')
        p = plan(c, db, d)
        ids = p.pop('_rule_ids')
        if p['key_check'] != str(d.get('key_check') or ''):
            raise Conflict(STALE_MSG, p)
        if action == 'set' and (not p['owner'] or p.get('nothing')):
            raise ValueError('Der er intet at gemme.' if p['owner'] else 'Vælg en ny serviceansvarlig.')
        now = _now()
        old = ([p['rule']['owner'] + ' (sat manuelt)'] if p['rule'] else []) + \
              ([f"{a['owner']} (sat manuelt for Cisco-konto {a['account']})" for a in p['account_rules']] if action == 'auto' else [])
        c.execute('UPDATE owner_rules SET removed_at=?,removed_by=? WHERE removed_at IS NULL AND id IN (SELECT value FROM json_each(?))',
                  (now, actor or '', json.dumps(ids)))
        if action == 'set':
            c.execute('INSERT INTO owner_rules(scope,key,owner,name,set_at,set_by) VALUES(?,?,?,?,?,?)',
                      (p['scope'], p['key'], p['owner'], p['name'], now, actor or ''))
        renewal._mark(c, 'ownerrules', p['key'])   # en ombygning, der kører imens, lægger reglerne på bagefter
        n = apply_table(c)
        activity.log(c, 'owner_rule_set' if action == 'set' else 'owner_rule_removed', 'customer', p['scope'] + ':' + p['key'], field='owner',
                     old=('; '.join(old) if old else _summary(p['now'])),
                     new=(p['owner'] if action == 'set' else _summary(p['after'])), customer=p['name'],
                     details={'scope': p['scope'], 'lines': p['change']['n'], 'total': p['total'], 'accounts': p['n_accounts'],
                              'koncern': p['koncern'], 'removed_rules': len(ids)},
                     actor=actor or None)
        c.execute('COMMIT')
    except BaseException:
        if c.in_transaction:
            c.execute('ROLLBACK')
        raise
    finally:
        c.close()
    renewal._changed(db)
    return {'ok': True, 'scope': p['scope'], 'name': p['name'], 'owner': p['owner'], 'changed': p['change']['n'], 'applied': n,
            'rids': p['change']['rids'], 'after': p.get('after')}
