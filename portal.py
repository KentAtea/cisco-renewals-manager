"""Kundeportal – fase B (#95, v1.39.0): model, afgrænsning og kundesvar. Kun intern demo.

Ejerens beslutninger 24-10-2026 (issue #95):
- Data: Ciscos data (CCW-R) for de tildelte kundekonti. Intet ekstra filter på "dokumenteret Atea-leverance" i fase B.
- Adgangsenhed: Cisco-kundekonto (End Customer ID), valgt aktivt. GU'en giver aldrig adgang, og nye konti under GU'en
  tilføjes ikke af sig selv. Flere kundebrugere under samme GU kan have adgang til hver sine konti.
- EA vises kun via subscription-ID på en tildelt konto – aldrig via kundenavn – og kun EA-data fra datasættet 'real'.
- Interne brugere ser kundevisningen KUN via "Vis som kunde" i kundekartoteket (ingen anden indgang, intet kundelogin).
- Faste rammer: ingen "Fornyelse booket" og ingen booket ny slutdato (først med #88); kun opdigtede kundebrugere og
  e-mailadresser; aktivitetsloggen gemmer kun ID'er; "sidst set i Ciscos data" i stedet for "ikke i seneste eksport".

Sikkerhedsprincipper (bruges af alle visninger, opslag, søgning, tællere og EA):
- ÉN afgrænsningsfunktion (`allowed_accounts`) – ingen genbrug af koncern.scope (som også tager navnekoblede selskaber og
  subscriptions med) og ingen genbrug af kundekartotekets ruter.
- Svaret bygges kun af felterne i DEVICE_FIELDS / EA_FIELDS. Interne felter (priser, DG, noter, PMC/QS-kommentarer,
  interne statusser, medarbejdere, gentegningskladder) læses slet ikke.
- Et ID uden for afgrænsningen svarer som et ukendt ID ("findes ikke"), så det ikke afslører, at noget findes.
- En tildelt konto, der i Ciscos seneste data ligger under en anden GU end ved tildelingen (flyttet), eller under flere
  GU'er, giver ingen adgang. Adgangen er sat i bero, til kontoen igen ligger under kundens GU, eller medarbejderen fjerner
  den. Kunden ser kun konti under sin egen GU (ejerens beslutning 24-10-2026) – derfor ingen "bekræft" på tværs af GU'er.

Rettighedskontrollen ("Kundeportal – administrér adgang") og serverruterne kommer, når #55 del B (PR #94) er lagt sammen.
"""
import datetime
import hashlib
import json
import re
import secrets
import sqlite3
import threading
import time

import activity
from recon import NOT_TAKEOVER_SQL, TAKEOVER_SQL   # #261: takeover-reglen står kun i recon

# Faste felter i kundesvaret (ejerens plan, #95 afsnit 2). Intet andet må med.
DEVICE_FIELDS = ('id', 'type', 'product', 'description', 'serial', 'instance', 'account', 'company', 'contract',
                 'start', 'end', 'coverage', 'seen')
EA_FIELDS = ('sub_id', 'agreement', 'start', 'end', 'next_true_forward', 'source')
ACCOUNT_FIELDS = ('account', 'company')
CONTACT_FIELDS = ('label', 'email')
# Ejerens beslutning 24-10-2026: kunden ser en FÆLLES teamadresse som kontakt – aldrig en navngiven medarbejder.
CONTACT_KEY = 'portal_contact'
EMAIL = re.compile(r'^[^@\s]+@[^@\s]+\.[^@\s]+$')
TYPE_LABELS = {'service': 'Service', 'license': 'Licens'}
WINDOWS = (30, 60, 90, 180)
PREVIEW_LOG_MINUTES = 10
# Fase B: kun opdigtede kundebrugere (RFC 2606/6761-domæner, der aldrig kan være rigtige postkasser).
DEMO_EMAIL = re.compile(r'^[^@\s]+@(?:[a-z0-9-]+\.)*(?:example\.(?:com|org|net)|example|test|invalid)$', re.I)


class NotFound(ValueError):
    """Ukendt eller uvedkommende ID – samme svar i begge tilfælde."""


class Conflict(ValueError):
    """Adgangen er ændret af en anden siden forhåndsvisningen (svarer til HTTP 409)."""


def _now():
    return datetime.datetime.now().isoformat(timespec='seconds')


def norm_account(v):
    """Kundekonto (End Customer ID) som tekst: uden mellemrum, store bogstaver og uden Excel-endelsen '.0'."""
    s = str(v if v is not None else '').strip().upper()
    return s[:-2] if s.endswith('.0') and s[:-2].isdigit() else s


def _variants(accounts):
    """Formerne, en konto kan stå i i ccwr_lines (fx '9000001' og '9000001.0') – så indekset bruges uden TRIM."""
    out = []
    for a in accounts:
        out.append(a)
        if a.isdigit():
            out.append(a + '.0')
    return out


def setup(c):
    c.execute('''CREATE TABLE IF NOT EXISTS portal_users (id INTEGER PRIMARY KEY, name TEXT NOT NULL, email TEXT NOT NULL,
        gu TEXT NOT NULL, status TEXT NOT NULL DEFAULT 'active', created TEXT NOT NULL, created_by TEXT NOT NULL DEFAULT '',
        revoked TEXT, revoked_by TEXT, revoke_reason TEXT)''')
    c.execute('''CREATE TABLE IF NOT EXISTS portal_grants (id INTEGER PRIMARY KEY, user_id INTEGER NOT NULL, account TEXT NOT NULL,
        gu_at_grant TEXT NOT NULL, granted TEXT NOT NULL, granted_by TEXT NOT NULL DEFAULT '', reason TEXT NOT NULL DEFAULT '',
        removed TEXT, removed_by TEXT, remove_reason TEXT)''')
    c.execute('CREATE INDEX IF NOT EXISTS portal_grants_user_idx ON portal_grants(user_id, removed)')
    c.execute("CREATE UNIQUE INDEX IF NOT EXISTS portal_users_email_idx ON portal_users(email COLLATE NOCASE) WHERE status='active'")


def setup_db(db):
    with sqlite3.connect(db) as c:
        setup(c)


# ---------------------------------------------------------------- Ciscos konto/GU-struktur
def _account_gus(c, accounts):
    """{konto: set(GU)} fra Ciscos seneste data (alle kategorier). Bruger indekset på end_customer_id."""
    out = {a: set() for a in accounts}
    if not accounts:
        return out
    v = _variants(accounts)
    # #261: takeover-rækker (maskeret kunde-ID/GU) indgår aldrig i kontoens GU-struktur
    for ec, gu in c.execute(f"SELECT DISTINCT end_customer_id, end_customer_gu FROM ccwr_lines WHERE end_customer_id IN "
                            f"({','.join('?' * len(v))}) AND in_latest=1 AND {NOT_TAKEOVER_SQL}", v):
        a = norm_account(ec)
        if a in out:
            out[a].add(str(gu or '').strip())
    return out


TAKEOVER_NOTE = 'I bero – kontoen findes kun på takeover-linjer hos Cisco'


def _takeover_only(c, accounts):
    """#261: konti, der i Ciscos seneste data KUN står på takeover-rækker (maskeret kunde-ID) – de kan aldrig tildeles, og en
    eksisterende tildeling står i bero. En konto uden rækker i seneste eksport er ikke med."""
    if not accounts:
        return set()
    v = _variants(accounts)
    rest = {}
    for ec, n, nt in c.execute(f"SELECT end_customer_id, COUNT(*), SUM(CASE WHEN {TAKEOVER_SQL} THEN 1 ELSE 0 END) FROM ccwr_lines "
                               f"WHERE end_customer_id IN ({','.join('?' * len(v))}) AND in_latest=1 GROUP BY end_customer_id", v):
        a = norm_account(ec)
        rest[a] = rest.get(a, 0) + n - (nt or 0)
    return {a for a, k in rest.items() if k == 0}


def gu_accounts(c, gu):
    """Konti under en GU i Ciscos seneste data (til medarbejderens valg) – med navn og om kontoen kan tildeles."""
    gu = str(gu or '').strip()
    if not gu:
        return []
    rows = c.execute("SELECT end_customer_id, MAX(end_customer_name) FROM ccwr_lines WHERE end_customer_gu=? AND in_latest=1 "
                     f"AND TRIM(COALESCE(end_customer_id,''))<>'' AND {NOT_TAKEOVER_SQL} GROUP BY end_customer_id", (gu,)).fetchall()   # #261
    accs = {}
    for ec, name in rows:
        accs.setdefault(norm_account(ec), str(name or '').strip())
    gus = _account_gus(c, list(accs))
    return [{'account': a, 'company': accs[a], 'assignable': gus.get(a) == {gu},
             'note': '' if gus.get(a) == {gu} else 'Kontoen ligger under flere GU\'er i Ciscos data og kan ikke tildeles'}
            for a in sorted(accs)]


# ---------------------------------------------------------------- afgrænsning
def _user(c, user_id):
    try:
        uid = int(user_id)
    except (TypeError, ValueError):
        raise NotFound('Kundebrugeren findes ikke')
    r = c.execute('SELECT id,name,email,gu,status FROM portal_users WHERE id=?', (uid,)).fetchone()
    if not r:
        raise NotFound('Kundebrugeren findes ikke')
    return {'id': r[0], 'name': r[1], 'email': r[2], 'gu': r[3], 'status': r[4]}


def grants(c, user_id):
    """Brugerens aktive tildelinger med status: 'ok', 'moved' (flyttet til anden GU – i bero), 'ambiguous' (flere GU'er – i bero)
    eller 'takeover' (#261: kontoen findes kun på takeover-linjer hos Cisco – i bero)."""
    rows = c.execute('SELECT account, gu_at_grant, granted FROM portal_grants WHERE user_id=? AND removed IS NULL '
                     'ORDER BY account', (int(user_id),)).fetchall()
    gus = _account_gus(c, [r[0] for r in rows])
    dead = _takeover_only(c, [r[0] for r in rows])
    out = []
    for account, gu0, granted in rows:
        now = gus.get(account) or set()
        if account in dead:
            state = 'takeover'
        elif not now:
            state = 'ok'            # kontoen er ikke i Ciscos seneste data – der er intet at vise, men adgangen består
        elif now == {gu0}:
            state = 'ok'
        elif len(now) > 1:
            state = 'ambiguous'
        else:
            state = 'moved'
        out.append({'account': account, 'gu_at_grant': gu0, 'gu_now': sorted(now), 'state': state, 'granted': granted})
    return out


def allowed_accounts(c, user_id):
    """DEN ENESTE afgrænsning: konti, kundebrugeren må se lige nu. Tom liste = intet."""
    u = _user(c, user_id)
    if u['status'] != 'active':
        return []
    return [g['account'] for g in grants(c, user_id) if g['state'] == 'ok']


# ---------------------------------------------------------------- kundesvar
def _iso(v):
    s = str(v or '').strip()
    return s[:10] if re.match(r'^\d{4}-\d{2}-\d{2}', s) else ''


COVERAGE = ('Dækket', 'Ikke startet', 'Udløbet', 'Ukendt')


def _coverage(start, end, today):
    """Dækning i dag. En kendt start efter i dag er ikke aktuel dækning ("Ikke startet" – review AFL-97-1).
    Mangler startdatoen, vurderes kun på slutdatoen (som før)."""
    if start and start > today:
        return 'Ikke startet'
    if not end:
        return 'Ukendt'
    return 'Dækket' if end >= today else 'Udløbet'


def _devices(c, accounts, today):
    if not accounts:
        return []
    v = _variants(accounts)
    # Kun hovedlinjer i service og licens (ikke minor, ikke udækkede enheder, ikke subscriptions – de vises som EA).
    sql = (f"SELECT line_key, category, product, description, serial, instance, end_customer_id, end_customer_name, contract_id, "
           f"start_date_iso, end_date_iso, last_seen FROM ccwr_lines WHERE end_customer_id IN ({','.join('?' * len(v))}) "
           f"AND in_latest=1 AND category IN ('service','license') AND LOWER(COALESCE(major_minor,''))<>'minor' "
           f"AND {NOT_TAKEOVER_SQL}")   # #261: takeover-rækker vises aldrig for kunden
    out = []
    for r in c.execute(sql, v):
        start, end = _iso(r[9]), _iso(r[10])
        out.append({'id': r[0], 'type': TYPE_LABELS[r[1]], 'product': r[2] or '', 'description': r[3] or '', 'serial': r[4] or '',
                    'instance': r[5] or '', 'account': norm_account(r[6]), 'company': r[7] or '', 'contract': r[8] or '',
                    'start': start, 'end': end, 'coverage': _coverage(start, end, today), 'seen': _iso(r[11])})
    out.sort(key=lambda d: (d['end'] or '9999-99-99', d['company'], d['product'], d['id']))
    return out


def _ea(c, accounts):
    """EA-aftaler KUN via subscription-ID, der i Ciscos seneste data står på en tildelt konto – og kun datasættet 'real'."""
    if not accounts:
        return []
    v = _variants(accounts)
    subs = {str(s or '').strip().upper() for (s,) in c.execute(
        f"SELECT DISTINCT contract_id FROM ccwr_lines WHERE end_customer_id IN ({','.join('?' * len(v))}) AND in_latest=1 "
        f"AND category='subscription' AND TRIM(COALESCE(contract_id,''))<>'' AND {NOT_TAKEOVER_SQL}", v)}
    subs.discard('')
    if not subs:
        return []
    try:
        rows = c.execute(f"SELECT sub_id, offer, start, end, next_tf FROM eaa_agreements WHERE scope='real' AND UPPER(sub_id) IN "
                         f"({','.join('?' * len(subs))}) ORDER BY sub_id", sorted(subs)).fetchall()
    except sqlite3.OperationalError:   # EA-tabellerne findes ikke (ingen EA-data)
        return []
    return [{'sub_id': r[0], 'agreement': r[1] or '', 'start': _iso(r[2]), 'end': _iso(r[3]), 'next_true_forward': _iso(r[4]),
             'source': 'Cisco subscription ' + str(r[0])} for r in rows]


def contact(c):
    """Kundens kontakt: den fælles teamadresse fra indstillingen (tom, hvis den ikke er sat)."""
    try:
        r = c.execute('SELECT value FROM app_settings WHERE key=?', (CONTACT_KEY,)).fetchone()
        d = json.loads(r[0]) if r else {}
    except (sqlite3.OperationalError, ValueError, TypeError):
        d = {}
    return {'label': str(d.get('label', '') or ''), 'email': str(d.get('email', '') or '')}


def _freshness(c):
    out = {'cisco': '', 'ea': ''}
    try:
        out['cisco'] = str((c.execute('SELECT MAX(imported) FROM ccwr_imports').fetchone() or [''])[0] or '')[:16]
    except sqlite3.OperationalError:
        pass
    try:
        out['ea'] = str((c.execute("SELECT MAX(imported) FROM eaa_imports WHERE scope='real'").fetchone() or [''])[0] or '')[:16]
    except sqlite3.OperationalError:
        pass
    return out


def _match(d, q):
    return not q or any(q in str(d[k]).casefold() for k in ('product', 'description', 'serial', 'instance', 'company', 'contract'))


def view(c, user_id, args=None, today=None):
    """Hele kundesvaret for én kundebruger – den ENESTE funktion, både "Vis som kunde" og et senere kunde-API bruger.
    args: q (søgning), account (kun én af de tilladte konti), window (30/60/90/180 dage), coverage (Dækket/Ikke startet/Udløbet/Ukendt)."""
    args = args or {}
    today = (today or datetime.date.today()).isoformat()
    u = _user(c, user_id)
    accounts = allowed_accounts(c, user_id)
    devices = _devices(c, accounts, today)
    names = {}
    for d in devices:
        names.setdefault(d['account'], d['company'])
    if accounts:
        v = _variants(accounts)
        for ec, name in c.execute(f"SELECT end_customer_id, MAX(end_customer_name) FROM ccwr_lines WHERE end_customer_id IN "
                                  f"({','.join('?' * len(v))}) AND in_latest=1 AND {NOT_TAKEOVER_SQL} GROUP BY end_customer_id", v):
            names.setdefault(norm_account(ec), str(name or '').strip())
    ea = _ea(c, accounts)
    tday = datetime.date.fromisoformat(today)
    counts = {'devices': len(devices), 'ea': len(ea)}
    for n in WINDOWS:
        hi = (tday + datetime.timedelta(days=n)).isoformat()
        counts[f'd{n}'] = sum(1 for d in devices if d['end'] and today <= d['end'] <= hi)
    # filtre – alle inden for afgrænsningen
    q = str(args.get('q', '') or '').strip().casefold()[:200]
    acc = norm_account(args.get('account', ''))
    rows = [d for d in devices if _match(d, q)]
    if acc:
        rows = [d for d in rows if d['account'] == acc]   # en konto uden for afgrænsningen giver blot ingen rækker
    win = str(args.get('window', '') or '')
    if win.isdigit() and int(win) in WINDOWS:
        hi = (tday + datetime.timedelta(days=int(win))).isoformat()
        rows = [d for d in rows if d['end'] and today <= d['end'] <= hi]
    cov = str(args.get('coverage', '') or '')
    if cov in COVERAGE:
        rows = [d for d in rows if d['coverage'] == cov]
    return {'user': {'name': u['name']} if u['status'] == 'active' else {'name': ''},
            'accounts': [{'account': a, 'company': names.get(a, '')} for a in accounts],
            'counts': counts, 'devices': rows, 'total': len(rows), 'ea': ea,
            'contact': contact(c), 'updated': _freshness(c), 'today': today}


def device(c, user_id, device_id):
    """Opslag på én enhed. Uden for afgrænsningen = samme svar som et ukendt ID."""
    accounts = allowed_accounts(c, user_id)
    did = str(device_id or '')[:400]
    for d in _devices(c, accounts, datetime.date.today().isoformat()):
        if d['id'] == did:
            return d
    raise NotFound('Enheden findes ikke')


def preview_as_customer(c, actor, user_id, args=None, today=None):
    """"Vis som kunde" fra kundekartoteket: logger forhåndsvisningen (kun ID) og returnerer PRÆCIS kundesvaret."""
    u = _user(c, user_id)
    # Logges højst én gang pr. medarbejder og kundebruger pr. PREVIEW_LOG_MINUTES (søgning og filtre giver ikke nye hændelser).
    since = (datetime.datetime.now(datetime.timezone.utc) - datetime.timedelta(minutes=PREVIEW_LOG_MINUTES)).isoformat(timespec='seconds').replace('+00:00', 'Z')
    who = activity.current()[0] if actor is None else str(actor)
    if not c.execute("SELECT 1 FROM activity_log WHERE action='portal_preview' AND entity_key=? AND actor=? AND ts>=? LIMIT 1",
                     (str(u['id']), who, since)).fetchone():
        activity.log(c, 'portal_preview', 'portal_user', str(u['id']), actor=actor)
    return view(c, u['id'], args, today)


# ---------------------------------------------------------------- administration (medarbejdere)
def set_contact(c, actor, label, email, reason):
    """Sæt den fælles teamadresse, kunden ser som kontakt. Skal være en fælles postkasse – ikke en medarbejders egen."""
    reason = _reason(reason)
    label = str(label or '').strip()[:80]
    email = str(email or '').strip()[:200]
    if not label:
        raise ValueError('Angiv et navn til kontakten, fx "Ateas Cisco Renewal-team"')
    if not EMAIL.match(email):
        raise ValueError('Angiv en gyldig e-mailadresse til teamets fælles postkasse')
    old = contact(c)
    c.execute('CREATE TABLE IF NOT EXISTS app_settings (key TEXT PRIMARY KEY, value TEXT NOT NULL)')
    c.execute('INSERT INTO app_settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value',
              (CONTACT_KEY, json.dumps({'label': label, 'email': email}, ensure_ascii=False)))
    # Loggen gemmer ikke adresserne (kun ID'er og hvad der er ændret – review AFL-97-1). Den aktuelle adresse står i indstillingen.
    activity.log(c, 'setting_changed', 'setting', CONTACT_KEY, field='kundeportal-kontakt',
                 old='sat' if old['email'] else 'ikke sat', new='ændret', reason=reason, actor=actor)
    return contact(c)


def _check_demo_email(email):
    e = str(email or '').strip()
    if not DEMO_EMAIL.match(e):
        raise ValueError('I fase B må kun opdigtede kundebrugere oprettes – brug en e-mailadresse på fx example.com')
    return e.lower()


def _reason(v):
    r = str(v or '').strip()
    if not r:
        raise ValueError('Angiv en årsag')
    return r[:300]


def list_users(c, gu=''):
    """Medarbejderens oversigt (intern): kundebrugere – evt. kun under én GU – med tildelinger og deres status."""
    gu = str(gu or '').strip()
    sql = 'SELECT id,name,email,gu,status,created,revoked,revoke_reason FROM portal_users'
    rows = c.execute(sql + (' WHERE gu=?' if gu else '') + ' ORDER BY gu, status, name', (gu,) if gu else ()).fetchall()
    out = []
    for r in rows:
        out.append({'id': r[0], 'name': r[1], 'email': r[2], 'gu': r[3], 'status': r[4], 'created': r[5], 'revoked': r[6] or '',
                    'revoke_reason': r[7] or '', 'grants': grants(c, r[0]) if r[4] == 'active' else []})
    return {'users': out, 'contact': contact(c)}


def create_user(c, actor, name, email, gu):
    name = str(name or '').strip()[:120]
    gu = str(gu or '').strip()
    if not name:
        raise ValueError('Angiv et navn')
    if not gu:
        raise ValueError('Vælg kundens Cisco GU')
    email = _check_demo_email(email)
    if c.execute("SELECT 1 FROM portal_users WHERE email=? COLLATE NOCASE AND status='active'", (email,)).fetchone():
        raise ValueError('Der findes allerede en aktiv kundebruger med den e-mailadresse')
    uid = c.execute('INSERT INTO portal_users(name,email,gu,status,created,created_by) VALUES(?,?,?,?,?,?)',
                    (name, email, gu, 'active', _now(), str(actor or ''))).lastrowid
    activity.log(c, 'portal_user_created', 'portal_user', str(uid), actor=actor)
    return uid


def revoke_user(c, actor, user_id, reason):
    u = _user(c, user_id)
    reason = _reason(reason)
    if u['status'] != 'active':
        raise ValueError('Kundebrugeren er allerede tilbagekaldt')
    c.execute("UPDATE portal_users SET status='revoked', revoked=?, revoked_by=?, revoke_reason=? WHERE id=?",
              (_now(), str(actor or ''), reason, u['id']))
    activity.log(c, 'portal_user_revoked', 'portal_user', str(u['id']), reason=reason, actor=actor)


def _key(c, user_id):
    """Kontrolnøgle for brugerens nuværende tildelinger (opdager ændringer mellem forhåndsvisning og gem)."""
    rows = c.execute('SELECT id, account, gu_at_grant FROM portal_grants WHERE user_id=? AND removed IS NULL '
                     'ORDER BY id', (int(user_id),)).fetchall()
    return hashlib.sha256(json.dumps(rows).encode()).hexdigest()[:16]


def preview_grants(c, user_id, accounts_after):
    """Kladde → før/efter. Ændrer intet. Konti skal ligge under brugerens GU – og kun under den – i Ciscos seneste data."""
    u = _user(c, user_id)
    if u['status'] != 'active':
        raise ValueError('Kundebrugeren er tilbagekaldt')
    before = [g['account'] for g in grants(c, user_id)]
    after = sorted({norm_account(a) for a in (accounts_after or []) if norm_account(a)})
    added = [a for a in after if a not in before]
    removed = [a for a in before if a not in after]
    gus = _account_gus(c, added)
    problems = []
    dead = _takeover_only(c, added)
    for a in added:
        if a in dead:
            problems.append({'account': a, 'problem': 'Kontoen findes kun på takeover-linjer hos Cisco og kan ikke tildeles'})   # #261
        elif not gus.get(a):
            problems.append({'account': a, 'problem': 'Kontoen findes ikke i Ciscos seneste data'})
        elif gus[a] != {u['gu']}:
            problems.append({'account': a, 'problem': 'Kontoen ligger ikke (kun) under kundens GU i Ciscos data'})
    return {'user_id': u['id'], 'before': before, 'after': after, 'added': added, 'removed': removed, 'problems': problems,
            'key': _key(c, user_id)}


def save_grants(c, actor, user_id, accounts_after, reason, key):
    """Gem kladden – alt eller intet. Afvises, hvis tildelingerne er ændret siden forhåndsvisningen (Conflict)."""
    reason = _reason(reason)
    if key != _key(c, user_id):
        raise Conflict('Adgangen er ændret af en anden siden forhåndsvisningen – genindlæs')
    p = preview_grants(c, user_id, accounts_after)
    if p['problems']:
        raise ValueError('Kladden kan ikke gemmes: ' + '; '.join(f"{x['account']}: {x['problem']}" for x in p['problems']))
    u = _user(c, user_id)
    now, who = _now(), str(actor or '')
    for a in p['added']:
        c.execute('INSERT INTO portal_grants(user_id,account,gu_at_grant,granted,granted_by,reason) VALUES(?,?,?,?,?,?)',
                  (u['id'], a, u['gu'], now, who, reason))
    for a in p['removed']:
        c.execute('UPDATE portal_grants SET removed=?, removed_by=?, remove_reason=? WHERE user_id=? AND account=? AND removed IS NULL',
                  (now, who, reason, u['id'], a))
    if p['added'] or p['removed']:
        activity.log(c, 'portal_access_changed', 'portal_user', str(u['id']), old=p['before'], new=p['after'], reason=reason,
                     actor=actor)
    return p



# ---------------------------------------------------------------- #219: login-forhåndsvisning (trin 1 af fase C)
# Kun intern forhåndsvisning for en medarbejder med ret til kundeportalen (ejerens godkendelse 02-11-2026, #219).
# Den fiktive bruger gemmes ikke i portal_users, og der oprettes ingen portal_grants. Kontolisten er en UNDTAGELSE, der kun
# gælder denne forhåndsvisning: alle nuværende konti, der i Ciscos seneste data KUN ligger under den valgte GU (som
# gu_accounts → assignable). For rigtige kundebrugere er allowed_accounts uændret den eneste afgrænsning.
PREVIEW_USER = 'Kundeadministrator (forhåndsvisning)'
# Faste kundefelter i Overblikket – intet andet må med (ingen priser, DG, kostpris, PMC/QS, interne statusser).
OVERVIEW_FIELDS = ('id', 'product', 'description', 'kind', 'area', 'sub_number', 'serial', 'instance', 'service_level',
                   'start', 'end', 'ldos', 'account', 'company', 'quantity', 'ea', 'status', 'days')
KIND_SUB, KIND_LIC, KIND_SVC = 'Subscriptions', 'Licenser', 'Enheder og service'
AREA_LABELS = {'collaboration': 'Collaboration', 'networking': 'Network', 'security': 'Security'}
AREA_OTHER = 'Øvrige'
TABS = ('all', 'collaboration', 'network', 'security', 'ea', 'subscriptions', 'other')
STATUS_LABELS = ('Aktiv', 'Udløber', 'Udløbet', 'Under EA', 'Ikke oplyst')
EXPIRY = ('u30', 'u90', 'x90', 'x', 'missing')
PAGE = 200
MAX_ROWS = 5000
SORTS = ('end', '-end')
_SUB_PREFIX = ('SUB', 'SR')


def preview_accounts(c, gu):
    """Konti i forhåndsvisningen: kun konti, der i Ciscos seneste data ligger under GU'en og KUN under den."""
    return [{'account': a['account'], 'company': a['company']} for a in gu_accounts(c, gu) if a['assignable']]


def sub_number(category, contract):
    """Subscription Number (AFL-I95-19): Ciscos subscription-linjer og linjer, hvis kontrakt er et Sub-/SR-nummer
    (samme genkendelse som ccwr_lines.classify og eastate)."""
    contract = str(contract or '').strip()
    if category == 'subscription' or contract.upper().startswith(_SUB_PREFIX):
        return contract
    return ''


def kind_of(category, contract):
    """Kategoriregel (AFL-I95-19): Subscription Number → Subscriptions; ellers Ciscos licenslinjer → Licenser;
    ellers Ciscos servicelinjer → Enheder og service – også hardware med serie- og instansnummer."""
    if sub_number(category, contract):
        return KIND_SUB
    return KIND_LIC if category == 'license' else KIND_SVC


def _status(end, ea, today, tday):
    """Kundestatus – tekst + farve, ingen interne statusser. Returnerer (status, dage til udløb eller None)."""
    if not end:
        return 'Ikke oplyst', None
    try:
        days = (datetime.date.fromisoformat(end) - tday).days
    except ValueError:
        return 'Ikke oplyst', None
    if days < 0:
        return 'Udløbet', days
    if ea:
        return 'Under EA', days
    return ('Udløber' if days <= 90 else 'Aktiv'), days


def _overview_lines(c, accounts, today):
    """Hovedlinjer (service, licens, subscription) på konti i forhåndsvisningen. Kun felterne i OVERVIEW_FIELDS."""
    if not accounts:
        return []
    import eastate      # lokal import: EA-genkendelsen er den samme som resten af programmets
    import ea_engine
    v = _variants(accounts)
    sql = (f"SELECT line_key, category, product, description, product_sub_type, service_level, contract_id, related_sub_id, "
           f"serial, instance, start_date_iso, end_date_iso, last_date_of_support_iso, end_customer_id, end_customer_name, "
           f"quantity, status FROM ccwr_lines WHERE end_customer_id IN ({','.join('?' * len(v))}) AND in_latest=1 "
           f"AND category IN ('service','license','subscription') AND LOWER(COALESCE(major_minor,''))<>'minor' "
           f"AND {NOT_TAKEOVER_SQL}")   # #261: takeover-rækker vises aldrig for kunden
    rows = c.execute(sql, v).fetchall()
    tday = datetime.date.fromisoformat(today)
    # EA-subscriptions blandt kontiens egne linjer (samme regel som eastate.load – kun på de viste konti)
    ea_subs = set()
    for r in rows:
        sn = sub_number(r[1], r[6])
        offer = ' '.join(str(x or '') for x in (r[2], r[5], r[3])).upper()
        if sn and eastate.EA_SUB_RX.search(offer) and str(r[16] or '').upper() in eastate.ACTIVE:
            ea_subs.add(sn.upper())
    out = []
    for (key, cat, prod, desc, subtype, lvl, contract, rel, serial, inst, start, end, ldos, ec, ecn, qty, _st) in rows:
        sn = sub_number(cat, contract)
        ea = bool((sn and sn.upper() in ea_subs) or (str(rel or '').strip().upper() in ea_subs and str(rel or '').strip())
                  or str(lvl or '').strip().upper() == 'EAEMB')
        arch = ea_engine.classify_arch(prod, subtype, desc, lvl)
        e = _iso(end)
        status, days = _status(e, ea, today, tday)
        out.append({'id': key, 'product': str(prod or ''), 'description': str(desc or ''), 'kind': kind_of(cat, contract),
                    'area': AREA_LABELS.get(arch, AREA_OTHER), 'sub_number': sn, 'serial': str(serial or ''),
                    'instance': str(inst or ''), 'service_level': str(lvl or '').strip(), 'start': _iso(start), 'end': e,
                    'ldos': _iso(ldos), 'account': norm_account(ec), 'company': str(ecn or ''),
                    'quantity': str(qty or '').strip(), 'ea': ea, 'status': status, 'days': days})
    return out


def _missing(d):
    """"Mangler serviceoplysninger": ingen slutdato, eller en linje under Enheder og service uden servicelevel."""
    return not d['end'] or (d['kind'] == KIND_SVC and not d['service_level'])


def _expiry_match(d, exp):
    days = d['days']
    if exp == 'missing':
        return _missing(d)
    if days is None:
        return False
    return {'u30': 0 <= days <= 30, 'u90': 0 <= days <= 90, 'x90': -90 <= days < 0, 'x': days < 0}.get(exp, True)


def _tab_match(d, tab):
    if tab == 'collaboration':
        return d['area'] == 'Collaboration'
    if tab == 'network':
        return d['area'] == 'Network'
    if tab == 'security':
        return d['area'] == 'Security'
    if tab == 'ea':
        return d['ea']
    if tab == 'subscriptions':
        return d['kind'] == KIND_SUB
    if tab == 'other':
        return d['area'] == AREA_OTHER
    return True


def _q_match(d, q):
    return not q or any(q in str(d[k]).casefold() for k in ('product', 'description', 'serial', 'instance', 'sub_number',
                                                            'company', 'account'))


def overview(c, gu, args=None, today=None):
    """Overblikket (tavle E1) for forhåndsvisningen. Al afgrænsning sker her: kontolisten kommer KUN fra GU'en
    (preview_accounts); browserens kontovalg kan kun indsnævre den. Svaret har kun kundefelter – ingen priser."""
    args = args or {}
    today = (today or datetime.date.today()).isoformat()
    gu = str(gu or '').strip()
    accounts = preview_accounts(c, gu)
    allowed = [a['account'] for a in accounts]
    chosen = args.get('accounts')
    if isinstance(chosen, list) and chosen:
        want = {norm_account(a) for a in chosen[:500]}
        shown = [a for a in allowed if a in want]   # en konto uden for listen giver blot ingen linjer
    else:
        shown = list(allowed)
    lines = _overview_lines(c, shown, today)
    ea_ids = {d['sub_number'].upper() for d in lines if d['ea'] and d['sub_number']}
    ea_ids |= {e['sub_id'].upper() for e in _ea(c, shown)}
    counts = {'devices': sum(1 for d in lines if d['kind'] == KIND_SVC),
              'subscriptions': sum(1 for d in lines if d['kind'] == KIND_SUB),
              'licenses': sum(1 for d in lines if d['kind'] == KIND_LIC),
              'ea': len(ea_ids),
              'u90': sum(1 for d in lines if _expiry_match(d, 'u90'))}
    attention = []
    u30 = [d for d in lines if _expiry_match(d, 'u30')]
    if u30:
        attention.append({'key': 'u30', 'n': len(u30), 'first': min(d['end'] for d in u30),
                          'days': min(d['days'] for d in u30)})
    x90 = [d for d in lines if _expiry_match(d, 'x90')]
    if x90:
        attention.append({'key': 'x90', 'n': len(x90), 'last': max(d['end'] for d in x90)})
    miss = [d for d in lines if _missing(d)]
    if miss:
        attention.append({'key': 'missing', 'n': len(miss)})
    # filtre
    q = str(args.get('q', '') or '').strip().casefold()[:200]
    status = str(args.get('status', '') or '')
    exp = str(args.get('expiry', '') or '')
    tab = str(args.get('tab', '') or 'all')
    tab = tab if tab in TABS else 'all'
    base = [d for d in lines if _q_match(d, q)]
    if status in STATUS_LABELS:
        base = [d for d in base if d['status'] == status]
    if exp in EXPIRY:
        base = [d for d in base if _expiry_match(d, exp)]
    tabs = {t: sum(1 for d in base if _tab_match(d, t)) for t in TABS}
    rows = [d for d in base if _tab_match(d, tab)]
    sort = str(args.get('sort', '') or 'end')
    sort = sort if sort in SORTS else 'end'
    rows.sort(key=lambda d: (d['end'] or '9999-99-99', d['company'], d['product'], d['id']), reverse=(sort == '-end'))
    try:
        limit = max(PAGE, min(MAX_ROWS, int(args.get('limit') or PAGE)))
    except (TypeError, ValueError):
        limit = PAGE
    shown_rows = [{k: d[k] for k in OVERVIEW_FIELDS} for d in rows[:limit]]
    return {'user': {'name': PREVIEW_USER}, 'gu': gu, 'accounts': accounts, 'shown': shown, 'counts': counts,
            'attention': attention, 'tabs': tabs, 'tab': tab, 'sort': sort, 'rows': shown_rows, 'total': len(rows),
            'limit': limit, 'contact': contact(c), 'updated': _freshness(c), 'today': today}


# Review AFL-221-2 (P1): serveren ved ikke, hvilket kundekort der er åbent i browseren, og retten til kundeportalen gælder alle
# kunder (designspec F1). Derfor bindes forhåndsvisningen til en servervalideret kontekst: "Log ind" (start_preview) vælger
# GU'en én gang, logger det og giver en nøgle, der kun gælder for den samme login-session. Alle senere kald (filtre, faner,
# kontovalg, "Vis flere") bruger KUN nøglens GU – en GU i forespørgslen bruges aldrig. Nøglerne ligger kun i hukommelsen.
PREVIEW_TTL = 8 * 3600          # som den længste login-session (#183)
PREVIEW_MAX_PER_OWNER = 20
_previews = {}
_previews_lock = threading.Lock()


def _owner_key(owner):
    return hashlib.sha256(str(owner or '').encode()).hexdigest()


def _prune(now):
    for k in [k for k, r in _previews.items() if now - r['ts'] > PREVIEW_TTL]:
        _previews.pop(k, None)


def start_preview(c, actor, owner, gu, args=None, today=None):
    """"Log ind" i forhåndsvisningen: GU'en skal findes i Ciscos seneste data. Logger handlingen (medarbejder, GU og tidspunkt
    – kun ID'er) og returnerer Overblikket med en ny nøgle ('preview'). Intet skrives i portal_users/portal_grants."""
    gu = str(gu or '').strip()[:100]
    if not owner or not gu or not gu_accounts(c, gu):
        raise NotFound('Kunden findes ikke i Ciscos seneste data')
    token = secrets.token_urlsafe(24)
    now = time.time()
    ok = _owner_key(owner)
    with _previews_lock:
        _prune(now)
        mine = sorted((r['ts'], k) for k, r in _previews.items() if r['owner'] == ok)
        for _, k in mine[:max(0, len(mine) - PREVIEW_MAX_PER_OWNER + 1)]:
            _previews.pop(k, None)
        _previews[token] = {'owner': ok, 'gu': gu, 'ts': now}
    activity.log(c, 'portal_login_preview', 'portal_gu', gu, actor=actor)
    return dict(overview(c, gu, args, today), preview=token)


def preview_view(c, owner, token, args=None, today=None):
    """Filtre, faner og kontovalg i en startet forhåndsvisning. GU'en kommer KUN fra nøglen; en ukendt, udløbet eller
    andens nøgle svarer som "findes ikke". Logger ikke."""
    now = time.time()
    with _previews_lock:
        _prune(now)
        r = _previews.get(str(token or '')[:100])
        if not r or not owner or r['owner'] != _owner_key(owner):
            raise NotFound('Forhåndsvisningen er udløbet – luk den og log ind igen')
        gu = r['gu']
    return dict(overview(c, gu, args, today), preview=str(token))


def end_previews(owner=None):
    """Glem nøglerne (alle eller én sessions) – fx i test."""
    with _previews_lock:
        if owner is None:
            _previews.clear()
        else:
            ok = _owner_key(owner)
            for k in [k for k, r in _previews.items() if r['owner'] == ok]:
                _previews.pop(k, None)
