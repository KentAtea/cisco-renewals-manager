"""v1.26.0 (issue #32): EA-test v1 – kundeoverblik, muligheder og opfølgning for Cisco EA-teamet.

Ejerens godkendelse 21-10-2026: en afgrænset test, mens faglige svar fra EA-teamet afventes. Derfor:
* Ingen EA-prisberegning, DG/kredit, True Forward-priser, finansiering, konkurrence, bookingomsætning, DB, kickback eller
  win rate som beregnede mål. Importerede økonomifelter gemmes rå med kilde og "betydning uafklaret".
* Manglende klassifikation/status = "Ikke afklaret". Tomme importerede statusser bliver ikke automatisk åben pipeline.
  Original fokus/status gemmes altid (…_raw) og vises ved tvivl.
* Fælles Cisco-/Renewal-data (subscriptions, service-/licenslinjer, LDOS, tilbud) vises kun – efter se-rettigheder –
  og ændres aldrig herfra.
* Data har et "scope": 'real' (rigtige importer og manuelle registreringer) eller 'demo' (syntetisk demodatasæt).
  Demo kan ryddes uden at røre rigtige data.

Tabellerne har præfikset eaa_ for ikke at blande sig med EA Opportunity Finder (ea_opportunities).
"""
import datetime
import json
import sqlite3
import unicodedata

import dktime

SCOPES = ('real', 'demo')
STATUS_UNKNOWN = 'Ikke afklaret'
CUSTOMER_STATUSES = (STATUS_UNKNOWN, 'Aktiv', 'Potentiel', 'Parkeret', 'Ikke relevant')
OPP_STATUSES = (STATUS_UNKNOWN, 'Åben', 'I gang', 'Vundet', 'Tabt', 'Parkeret')
FOCUS = ('Convert', 'Expand', 'Renewal', 'Nyt logo')
ACTIVITY_KINDS = ('note', 'aktivitet', 'opgave')
TF_DAYS = 90               # kommende True Forward
EXPIRY_MONTHS = 18         # foreløbigt testvindue for aftaleudløb (issue #32)


def now():
    return dktime.now().isoformat(timespec='seconds')


def norm(name):
    """Kun til at finde mulige dubletter – lægger aldrig kunder sammen alene på navn."""
    t = str(name or '').strip().casefold().replace('ø', 'o').replace('æ', 'ae').replace('å', 'aa')
    t = ''.join(ch for ch in unicodedata.normalize('NFKD', t) if not unicodedata.combining(ch))
    for suf in (' a/s', ' aps', ' a.s.', ' as', ' i/s', ' p/s', ' k/s'):
        if t.endswith(suf):
            t = t[: -len(suf)]
    return ' '.join(t.replace(',', ' ').replace('.', ' ').split())


def setup(c):
    c.execute('''CREATE TABLE IF NOT EXISTS eaa_customers (id INTEGER PRIMARY KEY, scope TEXT NOT NULL DEFAULT 'real', name TEXT NOT NULL,
        norm TEXT NOT NULL DEFAULT '', card TEXT NOT NULL DEFAULT '', potential INTEGER NOT NULL DEFAULT 0, owner TEXT NOT NULL DEFAULT '',
        co_owners TEXT NOT NULL DEFAULT '[]', focus TEXT NOT NULL DEFAULT '', focus_raw TEXT NOT NULL DEFAULT '',
        status TEXT NOT NULL DEFAULT 'Ikke afklaret', status_raw TEXT NOT NULL DEFAULT '', mapping TEXT NOT NULL DEFAULT '{}',
        manual TEXT NOT NULL DEFAULT '[]', source TEXT NOT NULL DEFAULT 'manual', src TEXT NOT NULL DEFAULT '{}',
        created TEXT, updated TEXT, created_by TEXT NOT NULL DEFAULT '')''')
    c.execute('''CREATE TABLE IF NOT EXISTS eaa_activities (id INTEGER PRIMARY KEY, scope TEXT NOT NULL DEFAULT 'real', customer_id INTEGER NOT NULL,
        kind TEXT NOT NULL, text TEXT NOT NULL, day TEXT NOT NULL DEFAULT '', due TEXT NOT NULL DEFAULT '', done INTEGER NOT NULL DEFAULT 0,
        owner TEXT NOT NULL DEFAULT '', created TEXT, created_by TEXT NOT NULL DEFAULT '', source TEXT NOT NULL DEFAULT 'manual')''')
    c.execute('''CREATE TABLE IF NOT EXISTS eaa_opps (id INTEGER PRIMARY KEY, scope TEXT NOT NULL DEFAULT 'real', customer_id INTEGER NOT NULL,
        title TEXT NOT NULL DEFAULT '', focus TEXT NOT NULL DEFAULT '', focus_raw TEXT NOT NULL DEFAULT '',
        status TEXT NOT NULL DEFAULT 'Ikke afklaret', status_raw TEXT NOT NULL DEFAULT '', owner TEXT NOT NULL DEFAULT '',
        notes TEXT NOT NULL DEFAULT '', portfolio TEXT NOT NULL DEFAULT '', lead_type TEXT NOT NULL DEFAULT '', raw TEXT NOT NULL DEFAULT '{}',
        fingerprint TEXT NOT NULL DEFAULT '', manual TEXT NOT NULL DEFAULT '[]', source TEXT NOT NULL DEFAULT 'manual',
        src TEXT NOT NULL DEFAULT '{}', created TEXT, updated TEXT)''')
    c.execute('''CREATE TABLE IF NOT EXISTS eaa_agreements (id INTEGER PRIMARY KEY, scope TEXT NOT NULL DEFAULT 'real', sub_id TEXT NOT NULL,
        customer_id INTEGER, owner TEXT NOT NULL DEFAULT '', offer TEXT NOT NULL DEFAULT '', status_raw TEXT NOT NULL DEFAULT '',
        start TEXT NOT NULL DEFAULT '', end TEXT NOT NULL DEFAULT '', renewal TEXT NOT NULL DEFAULT '', next_tf TEXT NOT NULL DEFAULT '',
        next_tf_raw TEXT NOT NULL DEFAULT '', raw TEXT NOT NULL DEFAULT '{}', prov TEXT NOT NULL DEFAULT '[]',
        conflicts TEXT NOT NULL DEFAULT '[]', updated TEXT, UNIQUE(scope, sub_id))''')
    c.execute('''CREATE TABLE IF NOT EXISTS eaa_umbrella (id INTEGER PRIMARY KEY, scope TEXT NOT NULL DEFAULT 'real', ukey TEXT NOT NULL,
        customer_id INTEGER, customer_raw TEXT NOT NULL DEFAULT '', product TEXT NOT NULL DEFAULT '', fy_raw TEXT NOT NULL DEFAULT '',
        partner TEXT NOT NULL DEFAULT '', qty_raw TEXT NOT NULL DEFAULT '', total_suggest INTEGER NOT NULL DEFAULT 0,
        raw TEXT NOT NULL DEFAULT '{}', src TEXT NOT NULL DEFAULT '{}', updated TEXT, UNIQUE(scope, ukey))''')
    if 'raw' not in {r[1] for r in c.execute('PRAGMA table_info(eaa_umbrella)')}:
        c.execute("ALTER TABLE eaa_umbrella ADD COLUMN raw TEXT NOT NULL DEFAULT '{}'")
    # v1.26.3: én registrering pr. række i Account Mapping (udløb, Next TF, Contract Status). En kunde kan have flere aftaler med
    # hver sin udløbsdato – de skal ikke slås sammen til én værdi på kunden. link: 'subscription' (Subscription ID i rækken),
    # 'slutdato' (præcis én aftale for kunden med samme slutdato), 'uafklaret' eller 'ingen' (rækken har kun kundeoplysninger).
    # data: alle rækkens værdier, så felter der varierer mellem rækkerne for samme kunde (fx Info pr. aftale) ikke går tabt.
    c.execute('''CREATE TABLE IF NOT EXISTS eaa_mapregs (id INTEGER PRIMARY KEY, scope TEXT NOT NULL DEFAULT 'real', rkey TEXT NOT NULL,
        customer_id INTEGER, end TEXT NOT NULL DEFAULT '', next_tf TEXT NOT NULL DEFAULT '', next_tf_raw TEXT NOT NULL DEFAULT '',
        contract_status TEXT NOT NULL DEFAULT '', sub_id TEXT NOT NULL DEFAULT '', link TEXT NOT NULL DEFAULT 'uafklaret',
        data TEXT NOT NULL DEFAULT '{}', src TEXT NOT NULL DEFAULT '{}', updated TEXT, fp TEXT NOT NULL DEFAULT '', UNIQUE(scope, rkey))''')
    if 'fp' not in {r[1] for r in c.execute('PRAGMA table_info(eaa_mapregs)')}:
        c.execute("ALTER TABLE eaa_mapregs ADD COLUMN fp TEXT NOT NULL DEFAULT ''")
    c.execute('''CREATE TABLE IF NOT EXISTS eaa_raw (id INTEGER PRIMARY KEY, scope TEXT NOT NULL DEFAULT 'real', kind TEXT NOT NULL,
        import_id INTEGER NOT NULL, sheet TEXT NOT NULL, rownum INTEGER NOT NULL, data TEXT NOT NULL)''')
    c.execute('''CREATE TABLE IF NOT EXISTS eaa_imports (id INTEGER PRIMARY KEY, scope TEXT NOT NULL DEFAULT 'real', filename TEXT NOT NULL,
        imported TEXT NOT NULL, by_profile TEXT NOT NULL DEFAULT '', summary TEXT NOT NULL DEFAULT '{}')''')
    for t in ('eaa_customers', 'eaa_activities', 'eaa_opps', 'eaa_agreements', 'eaa_umbrella', 'eaa_raw', 'eaa_mapregs'):
        c.execute(f'CREATE INDEX IF NOT EXISTS {t}_scope ON {t}(scope)')
    # #54 (v1.40.0): filtypen gemmes på importen, og en fjernet import markeres (rækken slettes aldrig). Kun tilføjelser.
    icols = {r[1] for r in c.execute('PRAGMA table_info(eaa_imports)')}
    for col in ('format', 'removed', 'removed_by', 'remove_reason'):
        if col not in icols:
            c.execute(f"ALTER TABLE eaa_imports ADD COLUMN {col} TEXT NOT NULL DEFAULT ''")


def _scope(s):
    s = str(s or 'real')
    if s not in SCOPES:
        raise ValueError('Ukendt datasæt')
    return s


def _j(v, default):
    try:
        return json.loads(v) if v else default
    except ValueError:
        return default


def _date(v):
    try:
        return datetime.date.fromisoformat(str(v)[:10]) if v and len(str(v)) >= 10 else None
    except ValueError:
        return None


def add_months(d, n):
    y, m = divmod(d.month - 1 + n, 12)
    y += d.year
    m += 1
    import calendar
    return datetime.date(y, m, min(d.day, calendar.monthrange(y, m)[1]))


def _clean(v, n, label):
    v = str(v or '').strip()
    if len(v) > n:
        raise ValueError(f'{label} er for lang (højst {n} tegn)')
    return v


# ---------------------------------------------------------------- læsning
def _customer_row(r):
    d = dict(r)
    d['co_owners'] = _j(d['co_owners'], [])
    d['mapping'] = _j(d['mapping'], {})
    d['manual'] = _j(d['manual'], [])
    d['src'] = _j(d['src'], {})
    return d


def _mine(cust, me):
    return bool(me) and (cust['owner'] == me or me in cust['co_owners'])


def _load(c, scope):
    c.row_factory = sqlite3.Row
    custs = {r['id']: _customer_row(r) for r in c.execute('SELECT * FROM eaa_customers WHERE scope=?', (scope,))}
    acts = [dict(r) for r in c.execute('SELECT * FROM eaa_activities WHERE scope=?', (scope,))]
    opps = [dict(r) for r in c.execute('SELECT * FROM eaa_opps WHERE scope=?', (scope,))]
    agrs = [dict(r) for r in c.execute('SELECT * FROM eaa_agreements WHERE scope=?', (scope,))]
    return custs, acts, opps, agrs


def _last_import(c, scope):
    r = c.execute('SELECT filename,imported FROM eaa_imports WHERE scope=? ORDER BY id DESC LIMIT 1', (scope,)).fetchone()
    return {'filename': r[0], 'imported': r[1]} if r else None


def _last_manual(c, scope):
    vals = []
    for t, col in (('eaa_customers', 'updated'), ('eaa_activities', 'created'), ('eaa_opps', 'updated')):
        r = c.execute(f"SELECT MAX({col}) FROM {t} WHERE scope=? AND source='manual'", (scope,)).fetchone()
        if r and r[0]:
            vals.append(r[0])
    return max(vals) if vals else ''


def cards(db, scope='real', me='', today=None):
    """EA-forsiden. Hvert tal har tælleenhed, kilde og opdateringsdato; ids er præcis posterne bag tallet.
    me='' = hele teamet. En kunde tælles én gang, også med medansvarlige (ingen dobbelttælling)."""
    scope = _scope(scope)
    today = today or dktime.today()
    with sqlite3.connect(db) as c:
        setup(c)
        custs, acts, opps, agrs = _load(c, scope)
        imp, manual = _last_import(c, scope), _last_manual(c, scope)
    sel = {i for i, x in custs.items() if not me or _mine(x, me)}
    tf_end, exp_end = today + datetime.timedelta(days=TF_DAYS), add_months(today, EXPIRY_MONTHS)
    a_sel = [a for a in agrs if a['customer_id'] in sel]
    tf = [a['id'] for a in a_sel if _date(a['next_tf']) and today <= _date(a['next_tf']) <= tf_end]
    tf_unknown = [a['id'] for a in a_sel if not _date(a['next_tf'])]
    exp = [a['id'] for a in a_sel if _date(a['end']) and today <= _date(a['end']) <= exp_end]
    exp_unknown = [a['id'] for a in a_sel if not _date(a['end'])]
    overdue = [t['id'] for t in acts if t['customer_id'] in sel and t['kind'] == 'opgave' and not t['done'] and _date(t['due']) and _date(t['due']) < today]
    no_due = [t['id'] for t in acts if t['customer_id'] in sel and t['kind'] == 'opgave' and not t['done'] and not _date(t['due'])]
    no_owner = [o['id'] for o in opps if o['customer_id'] in sel and not o['owner'].strip()]
    unclear = [o['id'] for o in opps if o['customer_id'] in sel and o['status'] == STATUS_UNKNOWN]
    src_imp = f"EA-import {imp['imported'][8:10]}-{imp['imported'][5:7]}-{imp['imported'][:4]}" if imp else 'ingen import'
    upd = max([x for x in ((imp or {}).get('imported', ''), manual) if x] or [''])
    return {
        'scope': scope, 'me': me, 'today': today.isoformat(), 'tf_days': TF_DAYS, 'expiry_months': EXPIRY_MONTHS,
        'updated': upd, 'last_import': imp,
        'cards': [
            {'key': 'customers', 'label': 'Kunder', 'unit': 'kunder', 'count': len(sel), 'ids': sorted(sel), 'kind': 'customer',
             'source': 'EA-kunder (manuelle og importerede)', 'unknown': None},
            {'key': 'tf', 'label': f'True Forward inden {TF_DAYS} dage', 'unit': 'aftaler', 'count': len(tf), 'ids': tf, 'kind': 'agreement',
             'source': src_imp, 'unknown': {'count': len(tf_unknown), 'ids': tf_unknown, 'label': 'aftaler uden gyldig TF-dato (ukendt)'}},
            {'key': 'expiry', 'label': f'Aftaleudløb inden {EXPIRY_MONTHS} mdr.', 'unit': 'aftaler', 'count': len(exp), 'ids': exp, 'kind': 'agreement',
             'source': src_imp, 'note': 'Foreløbigt testvindue – afventer EA-teamets afklaring',
             'unknown': {'count': len(exp_unknown), 'ids': exp_unknown, 'label': 'aftaler uden slutdato (ukendt)'}},
            {'key': 'overdue', 'label': 'Forfaldne opgaver', 'unit': 'opgaver', 'count': len(overdue), 'ids': overdue, 'kind': 'task',
             'source': 'Opgaver registreret her', 'unknown': {'count': len(no_due), 'ids': no_due, 'label': 'åbne opgaver uden frist (ukendt)'}},
            {'key': 'no_owner', 'label': 'Muligheder uden ansvarlig', 'unit': 'muligheder', 'count': len(no_owner), 'ids': no_owner, 'kind': 'opp',
             'source': 'Muligheder (manuelle og importerede)', 'unknown': {'count': len(unclear), 'ids': unclear, 'label': 'muligheder med status Ikke afklaret'}},
        ]}


def items(db, kind, ids, scope='real'):
    """Posterne bag et tal (samme ids som cards())."""
    scope = _scope(scope)
    ids = [int(i) for i in (ids or [])][:2000]
    if kind not in ('customer', 'agreement', 'task', 'opp'):
        raise ValueError('Ukendt liste')
    with sqlite3.connect(db) as c:
        setup(c)
        custs, acts, opps, agrs = _load(c, scope)
    name = lambda cid: custs.get(cid, {}).get('name', '(ukendt kunde)')
    s = set(ids)
    if kind == 'customer':
        rows = [{'id': x['id'], 'customer_id': x['id'], 'customer': x['name'], 'owner': x['owner'], 'status': x['status'], 'focus': x['focus'] or x['focus_raw']}
                for x in custs.values() if x['id'] in s]
    elif kind == 'agreement':
        rows = [{'id': a['id'], 'customer_id': a['customer_id'], 'customer': name(a['customer_id']), 'sub_id': a['sub_id'], 'offer': a['offer'],
                 'next_tf': a['next_tf'] or ('ukendt' + (f" ({a['next_tf_raw']})" if a['next_tf_raw'] else '')), 'end': a['end'] or 'ukendt',
                 'status': a['status_raw']} for a in agrs if a['id'] in s]
    elif kind == 'task':
        rows = [{'id': t['id'], 'customer_id': t['customer_id'], 'customer': name(t['customer_id']), 'text': t['text'], 'due': t['due'] or 'ukendt',
                 'owner': t['owner']} for t in acts if t['id'] in s]
    else:
        rows = [{'id': o['id'], 'customer_id': o['customer_id'], 'customer': name(o['customer_id']), 'title': o['title'], 'focus': o['focus'] or o['focus_raw'],
                 'status': o['status'], 'owner': o['owner'] or '–'} for o in opps if o['id'] in s]
    return {'kind': kind, 'rows': sorted(rows, key=lambda r: (str(r['customer']).casefold(), r['id']))}


def list_customers(db, scope='real', q='', owner='', focus='', status='', me=''):
    scope = _scope(scope)
    with sqlite3.connect(db) as c:
        setup(c)
        custs, acts, opps, agrs = _load(c, scope)
    today = dktime.today()
    out = []
    for x in custs.values():
        if q and q.casefold() not in x['name'].casefold() and norm(q) not in x['norm']:
            continue
        if owner and owner != x['owner'] and owner not in x['co_owners']:
            continue
        if me and not _mine(x, me):
            continue
        if focus and focus not in (x['focus'], x['focus_raw']):
            continue
        if status and status != x['status']:
            continue
        open_tasks = [t for t in acts if t['customer_id'] == x['id'] and t['kind'] == 'opgave' and not t['done']]
        nxt = sorted(open_tasks, key=lambda t: (t['due'] or '9999', t['id']))
        out.append({'id': x['id'], 'name': x['name'], 'owner': x['owner'], 'co_owners': x['co_owners'], 'focus': x['focus'], 'focus_raw': x['focus_raw'],
                    'status': x['status'], 'potential': bool(x['potential']), 'card': x['card'], 'source': x['source'],
                    'opps': sum(o['customer_id'] == x['id'] for o in opps), 'agreements': sum(a['customer_id'] == x['id'] for a in agrs),
                    'next_action': ({'text': nxt[0]['text'], 'due': nxt[0]['due'], 'overdue': bool(_date(nxt[0]['due']) and _date(nxt[0]['due']) < today)} if nxt else None)})
    return {'customers': sorted(out, key=lambda r: r['name'].casefold())[:1000], 'total': len(out),
            'owners': sorted({o for x in custs.values() for o in [x['owner'], *x['co_owners']] if o}, key=str.casefold),
            'focus_values': sorted({v for x in custs.values() for v in (x['focus'] or x['focus_raw'],) if v}, key=str.casefold),
            'statuses': list(CUSTOMER_STATUSES), 'opp_statuses': list(OPP_STATUSES), 'focus_options': list(FOCUS)}


def detail(db, cid, scope='real', can_subs=False, can_renewal=False, quote_kinds=(), can_contacts=False):
    """Kundevisning. Fælles Cisco-/Renewal-data medtages kun efter se-rettigheder og er altid skrivebeskyttede.
    quote_kinds: de tilbudstyper ('renewal', 'ea'), profilen må se – filtreres her på serveren (review af PR #43).
    can_contacts: se-adgang til kundekartoteket (kontakter)."""
    quote_kinds = tuple(k for k in ('renewal', 'ea') if k in set(quote_kinds or ()))
    scope = _scope(scope)
    with sqlite3.connect(db) as c:
        setup(c)
        c.row_factory = sqlite3.Row
        r = c.execute('SELECT * FROM eaa_customers WHERE id=? AND scope=?', (int(cid), scope)).fetchone()
        if not r:
            raise ValueError('Kunden findes ikke')
        cust = _customer_row(r)
        acts = [dict(x) for x in c.execute('SELECT * FROM eaa_activities WHERE customer_id=? AND scope=? ORDER BY COALESCE(NULLIF(day,""),created) DESC, id DESC', (cust['id'], scope))]
        opps = [dict(x) | {'raw': _j(x['raw'], {}), 'src': _j(x['src'], {}), 'manual': _j(x['manual'], [])}
                for x in c.execute('SELECT * FROM eaa_opps WHERE customer_id=? AND scope=? ORDER BY id', (cust['id'], scope))]
        agrs = [dict(x) | {'raw': _j(x['raw'], {}), 'prov': _j(x['prov'], []), 'conflicts': _j(x['conflicts'], [])}
                for x in c.execute('SELECT * FROM eaa_agreements WHERE customer_id=? AND scope=? ORDER BY sub_id', (cust['id'], scope))]
        umb = [dict(x) | {'src': _j(x['src'], {}), 'raw': _j(x['raw'], {})} for x in c.execute('SELECT * FROM eaa_umbrella WHERE customer_id=? AND scope=? ORDER BY product', (cust['id'], scope))]
        regs = [dict(x) | {'src': _j(x['src'], {}), 'data': _j(x['data'], {})} for x in c.execute(
            "SELECT * FROM eaa_mapregs WHERE customer_id=? AND scope=? ORDER BY COALESCE(NULLIF(end,''),'9999'), id", (cust['id'], scope))]
        shared = {'card': cust['card'], 'contacts': None, 'subscriptions': None, 'lines': None, 'quotes': None}
        name = cust['card']
        if name:
            if can_contacts:
                try:
                    shared['contacts'] = [dict(x) for x in c.execute('SELECT name,email,phone,role FROM customer_contacts WHERE customer=? ORDER BY name', (name,))]
                except sqlite3.OperationalError:
                    shared['contacts'] = []
            if can_subs:
                try:
                    shared['subscriptions'] = [dict(x) for x in c.execute(
                        'SELECT sub_id,offer,agent,status,notice,renewal,end,cisco_status FROM sub_rows WHERE customer=? COLLATE NOCASE ORDER BY renewal LIMIT 200', (name,))]
                except sqlite3.OperationalError:
                    shared['subscriptions'] = []
            if can_renewal:
                try:
                    shared['lines'] = [dict(x) for x in c.execute(
                        'SELECT product,serial,instance,end_iso,ldos_iso,service_level,customer_status,category FROM renewal_rows WHERE customer=? COLLATE NOCASE '
                        'ORDER BY end_iso LIMIT 200', (name,))]
                except sqlite3.OperationalError:
                    shared['lines'] = []
            if quote_kinds:
                try:
                    shared['quotes'] = [dict(x) for x in c.execute(
                        f"SELECT id,draft,version,status,COALESCE(kind,'renewal') AS kind FROM quotes WHERE name=? COLLATE NOCASE AND COALESCE(deleted,0)=0 "
                        f"AND COALESCE(kind,'renewal') IN ({','.join('?' * len(quote_kinds))}) ORDER BY id DESC LIMIT 50", (name, *quote_kinds))]
                except sqlite3.OperationalError:
                    shared['quotes'] = []
            shared['quote_kinds'] = list(quote_kinds)
    return {'customer': cust, 'activities': acts, 'opps': opps, 'agreements': agrs, 'umbrella': umb, 'mapregs': regs, 'shared': shared,
            'opp_statuses': list(OPP_STATUSES), 'statuses': list(CUSTOMER_STATUSES), 'focus_options': list(FOCUS)}


def duplicates(db, name, scope='real'):
    """Mulige dubletter ved oprettelse: EA-kunder og kundekort med samme eller lignende navn. Ingen automatisk sammenlægning."""
    scope = _scope(scope)
    n = norm(name)
    if not n:
        return {'ea': [], 'cards': []}
    with sqlite3.connect(db) as c:
        setup(c)
        ea = [{'id': r[0], 'name': r[1]} for r in c.execute('SELECT id,name,norm FROM eaa_customers WHERE scope=?', (scope,))
              if r[2] == n or (len(n) >= 3 and (n in r[2] or r[2] in n))]
        cards_ = set()
        for sql in ('SELECT name FROM customer_cards', 'SELECT DISTINCT customer FROM sub_rows', 'SELECT DISTINCT customer FROM renewal_rows'):
            try:
                cards_.update(r[0] for r in c.execute(sql) if r[0])
            except sqlite3.OperationalError:
                pass
    cards_l = sorted((x for x in cards_ if norm(x) == n or (len(n) >= 3 and (n in norm(x) or norm(x) in n))), key=str.casefold)[:20]
    return {'ea': ea[:20], 'cards': cards_l}


# ---------------------------------------------------------------- manuelle ændringer (rette-adgang kontrolleres i app.py)
def _touch_manual(c, table, rid, fields):
    m = set(_j(c.execute(f'SELECT manual FROM {table} WHERE id=?', (rid,)).fetchone()[0], []))
    m.update(fields)
    c.execute(f'UPDATE {table} SET manual=? WHERE id=?', (json.dumps(sorted(m)), rid))


def create_customer(c, d, actor=''):
    scope = _scope(d.get('scope'))
    name = _clean(d.get('name'), 160, 'Kundenavnet')
    card = _clean(d.get('card'), 160, 'Kundekortet')
    if not name and card:
        name = card
    if not name:
        raise ValueError('Kundenavn skal udfyldes')
    owner = _clean(d.get('owner') or actor, 120, 'Ansvarlig')
    status = str(d.get('status') or STATUS_UNKNOWN)
    if status not in CUSTOMER_STATUSES:
        raise ValueError('Ukendt status')
    focus = str(d.get('focus') or '')
    if focus and focus not in FOCUS:
        raise ValueError('Ukendt fokus')
    t = now()
    cid = c.execute('INSERT INTO eaa_customers(scope,name,norm,card,potential,owner,focus,status,source,created,updated,created_by) '
                    "VALUES(?,?,?,?,?,?,?,?,'manual',?,?,?)",
                    (scope, name, norm(name), card, 0 if card else 1, owner, focus, status, t, t, actor)).lastrowid
    return {'id': cid}


def update_customer(c, d, actor=''):
    cid = int(d.get('id'))
    row = c.execute('SELECT scope FROM eaa_customers WHERE id=?', (cid,)).fetchone()
    if not row:
        raise ValueError('Kunden findes ikke')
    sets, vals, fields = [], [], []
    if 'owner' in d:
        sets.append('owner=?'); vals.append(_clean(d['owner'], 120, 'Ansvarlig')); fields.append('owner')
    if 'co_owners' in d:
        co = [_clean(x, 120, 'Medansvarlig') for x in (d['co_owners'] or []) if str(x).strip()][:10]
        sets.append('co_owners=?'); vals.append(json.dumps(co)); fields.append('co_owners')
    if 'status' in d:
        if d['status'] not in CUSTOMER_STATUSES:
            raise ValueError('Ukendt status')
        sets.append('status=?'); vals.append(d['status']); fields.append('status')
    if 'focus' in d:
        if d['focus'] and d['focus'] not in FOCUS:
            raise ValueError('Ukendt fokus')
        sets.append('focus=?'); vals.append(d['focus']); fields.append('focus')
    if 'card' in d:   # senere verificeret kobling til et kundekort (manuel – aldrig automatisk på navn)
        card = _clean(d['card'], 160, 'Kundekortet')
        sets += ['card=?', 'potential=?']; vals += [card, 0 if card else 1]; fields.append('card')
    if 'name' in d:
        name = _clean(d['name'], 160, 'Kundenavnet')
        if not name:
            raise ValueError('Kundenavn skal udfyldes')
        sets += ['name=?', 'norm=?']; vals += [name, norm(name)]; fields.append('name')
    if not sets:
        raise ValueError('Intet at gemme')
    c.execute(f"UPDATE eaa_customers SET {','.join(sets)},updated=? WHERE id=?", (*vals, now(), cid))
    _touch_manual(c, 'eaa_customers', cid, fields)
    return {'id': cid}


def add_activity(c, d, actor=''):
    cid = int(d.get('customer_id'))
    row = c.execute('SELECT scope FROM eaa_customers WHERE id=?', (cid,)).fetchone()
    if not row:
        raise ValueError('Kunden findes ikke')
    kind = str(d.get('kind') or 'note')
    if kind not in ACTIVITY_KINDS:
        raise ValueError('Ukendt type')
    text = _clean(d.get('text'), 2000, 'Teksten')
    if not text:
        raise ValueError('Skriv en tekst')
    day, due = str(d.get('day') or '')[:10], str(d.get('due') or '')[:10]
    for v, lbl in ((day, 'Dato'), (due, 'Frist')):
        if v and not _date(v):
            raise ValueError(f'{lbl} er ugyldig')
    if kind != 'opgave':
        due = ''
    aid = c.execute('INSERT INTO eaa_activities(scope,customer_id,kind,text,day,due,owner,created,created_by) VALUES(?,?,?,?,?,?,?,?,?)',
                    (row[0], cid, kind, text, day or dktime.today().isoformat(), due, _clean(d.get('owner') or actor, 120, 'Ansvarlig'), now(), actor)).lastrowid
    c.execute('UPDATE eaa_customers SET updated=? WHERE id=?', (now(), cid))
    return {'id': aid}


def set_task_done(c, d):
    aid = int(d.get('id'))
    if not c.execute("SELECT 1 FROM eaa_activities WHERE id=? AND kind='opgave'", (aid,)).fetchone():
        raise ValueError('Opgaven findes ikke')
    c.execute('UPDATE eaa_activities SET done=? WHERE id=?', (1 if d.get('done') else 0, aid))
    return {'id': aid}


def save_opp(c, d, actor=''):
    oid = d.get('id')
    fields = {}
    for k, n in (('title', 200), ('owner', 120), ('notes', 4000), ('portfolio', 200), ('lead_type', 120)):
        if k in d:
            fields[k] = _clean(d[k], n, k)
    if 'status' in d:
        if d['status'] not in OPP_STATUSES:
            raise ValueError('Ukendt status')
        fields['status'] = d['status']
    if 'focus' in d:
        if d['focus'] and d['focus'] not in FOCUS:
            raise ValueError('Ukendt fokus')
        fields['focus'] = d['focus']
    t = now()
    if oid:
        oid = int(oid)
        if not c.execute('SELECT 1 FROM eaa_opps WHERE id=?', (oid,)).fetchone():
            raise ValueError('Muligheden findes ikke')
        if not fields:
            raise ValueError('Intet at gemme')
        c.execute(f"UPDATE eaa_opps SET {','.join(k + '=?' for k in fields)},updated=? WHERE id=?", (*fields.values(), t, oid))
        _touch_manual(c, 'eaa_opps', oid, list(fields))
        return {'id': oid}
    cid = int(d.get('customer_id'))
    row = c.execute('SELECT scope FROM eaa_customers WHERE id=?', (cid,)).fetchone()
    if not row:
        raise ValueError('Kunden findes ikke')
    fields.setdefault('status', STATUS_UNKNOWN)
    if not fields.get('title'):
        raise ValueError('Giv muligheden en kort titel')
    cols = ['scope', 'customer_id', *fields, 'source', 'created', 'updated']
    oid = c.execute(f"INSERT INTO eaa_opps({','.join(cols)}) VALUES({','.join('?' * len(cols))})",
                    (row[0], cid, *fields.values(), 'manual', t, t)).lastrowid
    c.execute('UPDATE eaa_customers SET updated=? WHERE id=?', (t, cid))
    return {'id': oid}


def demo_clear(c):
    """Rydder kun demodatasættet – rigtige importer og manuelle registreringer røres ikke."""
    n = 0
    for t in ('eaa_activities', 'eaa_opps', 'eaa_agreements', 'eaa_umbrella', 'eaa_mapregs', 'eaa_raw', 'eaa_imports', 'eaa_customers'):
        n += c.execute(f"DELETE FROM {t} WHERE scope='demo'").rowcount
    return {'deleted': n}


def scopes(db):
    with sqlite3.connect(db) as c:
        setup(c)
        return {s: c.execute('SELECT COUNT(*) FROM eaa_customers WHERE scope=?', (s,)).fetchone()[0] for s in SCOPES}
