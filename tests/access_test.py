"""v1.25.0 (issue #6): rettigheder pr. funktion kontrolleres på serveren (testsimulering via profilskifteren).
Kræver kørende server (python app.py) i en mappe uden rigtig renewals.db (tom database).
Kun opdigtede profiler. Kør fra repo-roden: python tests/access_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import urllib.request, urllib.parse, json, sys, re

B = 'http://127.0.0.1:8765'
op = crm_login.opener()
tok = re.search(r"const T='([^']+)'", op.open(B + '/').read().decode())
TOKEN = tok.group(1) if tok else ''
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
def call(method, path, data=None, profile=''):
    h = {'X-CRM-Token': TOKEN}
    if profile: h['X-CRM-Profile'] = urllib.parse.quote(profile)
    req = urllib.request.Request(B + path, data=json.dumps(data).encode() if data is not None else None, headers=h, method=method)
    try:
        with op.open(req, timeout=60) as r: return r.status, json.loads(r.read())
    except urllib.error.HTTPError as e: return e.code, json.loads(e.read() or b'{}')

emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
ADMIN, REN, EA = 'Anna', 'Bo', 'Carl'   # kun to testprofiler (Bo = Renewal, Carl = EA) + administrator

print('1) Login (#183, v1.40.0): førstegangsopsætningen gør Anna til administrator – programmet er aldrig åbent uden login:')
st, me = call('GET', '/api/me', profile=REN)
check(st == 200 and not me['admin_missing'] and not me['simulation'] and me['profile']['name'] == REN, 'Bo er logget ind; der findes en administrator, og profilen er ikke en testsimulering')
st, _, _, _ = crm_login.raw('POST', '/api/renewal/threshold', {'value': '1000'})
check(st == 401, 'Uden login afvises en handling (401) – den tidligere regel "alt er åbent uden administrator" er fjernet')

print('2) Første administrator og testprofiler:')
st, r = call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, profile=ADMIN)
check(st == 200 and r['active'], 'Den første administrator sættes')
for name, teams in ((REN, ['renewal']), (EA, ['ea'])):
    st, _ = call('POST', '/api/users/access', {'id': emps[name], 'teams': teams, 'is_admin': False, 'reset': True}, profile=ADMIN)
    check(st == 200, f'{name} sat i {teams[0]} med teamets forvalg')
st, r = call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['renewal'], 'is_admin': True}, profile=REN)
check(st == 403 and r.get('forbidden'), 'En almindelig profil kan ikke ændre brugere eller rettigheder (403)')
st, r = call('GET', '/api/users', profile=EA)
check(st == 403, 'Brugeradministrationen kan kun ses af administratoren')

print('3) Teamenes forvalg på serveren:')
st, me = call('GET', '/api/me', profile=EA)
p = me['profile']
check(p['teams'] == ['ea'] and p['perms'].get('quotes_ea') == 'edit' and p['perms'].get('quotes_renewal') == 'view' and 'renewal' not in p['perms'],
      f"EA: retter EA-tilbud, ser Renewal-tilbud, ingen Fornyelsesoverblik ({p['perms']})")
st, me = call('GET', '/api/me', profile=REN)
check(me['profile']['perms'].get('renewal') == 'edit' and me['profile']['perms'].get('quotes_ea') == 'view' and 'koncern' not in me['profile']['perms'],
      'Renewal: retter Fornyelsesoverblik, ser EA-tilbud, ingen koncernstruktur')
st, r = call('POST', '/api/renewal/edit', {'rids': [1], 'field': 'comment', 'value': 'x', 'build': 'x'}, profile=EA)
check(st == 403 and 'Fornyelsesoverblik' in r['error'], f"EA kan ikke rette status/kommentar i Fornyelsesoverblikket (403): {r.get('error', '')[:70]}")
st, r = call('POST', '/api/renewal/edit', {'rids': [1], 'field': 'comment', 'value': 'x', 'build': 'x'}, profile=REN)
check(st != 403, f'Renewal kommer forbi rettighedskontrollen ({st})')
st, r = call('POST', '/api/subscriptions/edit', {'id': 'Sub9', 'field': 'notice', 'value': 'x'}, profile=EA)
check(st == 403, 'EA kan se, men ikke rette Renewals status/notice på subscriptions')
st, r = call('POST', '/api/save', {'kind': 'renewal', 'lines': [], 'dg': '20', 'fx': '6.9'}, profile=EA)
check(st == 403 and 'Renewal tilbud' in r['error'], 'EA kan ikke gemme Renewal-tilbud')
st, r = call('POST', '/api/save', {'kind': 'ea', 'lines': [], 'dg': '20', 'fx': '6.9'}, profile=EA)
check(st != 403, 'EA kommer forbi rettighedskontrollen ved EA-tilbud')
st, r = call('POST', '/api/koncern/move', {}, profile=REN)
check(st == 403, 'Koncernstruktur kræver særskilt flueben (ikke i forvalget)')

print('4) Kun administratoren må importere og ændre fælles indstillinger (demo):')
for path in ('/api/pmc/import', '/api/ccwr/confirm', '/api/subscriptions/import', '/api/fx/markup', '/api/renewal/threshold', '/api/employees/save', '/api/update'):
    st, r = call('POST', path, {}, profile=REN)
    check(st == 403, f'{path}: afvist for Renewal-profil')
st, r = call('POST', '/api/fx/markup', {'markup': '2'}, profile=ADMIN)
check(st == 200, 'Administratoren må ændre fælles indstillinger')

print('5) Tilpassede flueben og den sidste administrator:')
st, r = call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'perms': {'quotes_ea': 'edit', 'renewal': 'edit'}}, profile=ADMIN)
st, r = call('POST', '/api/renewal/edit', {'rids': [1], 'field': 'comment', 'value': 'x', 'build': 'x'}, profile=EA)
check(st != 403, 'Administratoren kan give en EA-profil adgang til at rette i Fornyelsesoverblikket med et flueben')
st, r = call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': False}, profile=ADMIN)
check(st == 400 and 'sidste aktive administrator' in r['error'], 'Den sidste aktive administrator kan ikke fjernes')
st, r = call('POST', '/api/employees/save', {'id': emps[ADMIN], 'display_name': ADMIN, 'initials': 'ANDA', 'aliases': [], 'active': False}, profile=ADMIN)
check(st == 400 and 'sidste aktive administrator' in r['error'], '... og kan ikke deaktiveres')
st, r, _, _ = crm_login.raw('POST', '/api/renewal/edit', {'rids': [1], 'field': 'comment', 'value': 'x', 'build': 'x'})
check(st == 401, 'Uden login afvises en handling (401)')

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
