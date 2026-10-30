"""v1.36.0 (#55): de nye ruter for brugere og adgang på serveren – kun administrator, kladde/forhåndsvisning skriver intet,
gem er alt-eller-intet, forældet grundlag giver 409, undtagelse uden årsag giver 400, log med før/efter, og den hidtidige
side (/api/users og /api/users/access) virker videre. Kræver kørende server (python app.py) i en mappe UDEN rigtig
renewals.db (tom database). Kun opdigtede profiler (Anna = administrator, Bo = Renewal, Carl = EA).
Kør fra repo-roden: python tests/access_model_http_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import json, re, sys, urllib.request, urllib.parse

B = 'http://127.0.0.1:8765'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
op = crm_login.opener()
TOKEN = re.search(r"const T='([^']+)'", op.open(B + '/').read().decode()).group(1)
def call(method, path, data=None, profile=''):
    h = {'X-CRM-Token': TOKEN, 'Content-Type': 'application/json'}
    if profile: h['X-CRM-Profile'] = urllib.parse.quote(profile)
    req = urllib.request.Request(B + path, data=None if data is None else json.dumps(data).encode(), headers=h, method=method)
    try:
        with op.open(req, timeout=60) as r: return r.status, json.loads(r.read())
    except urllib.error.HTTPError as e: return e.code, json.loads(e.read() or b'{}')
ADMIN, REN, EA = 'Anna', 'Bo', 'Carl'

print('0) Opstart: første administrator og to profiler via den hidtidige side:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
st1 = call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)[0]
st2 = call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)[0]
st3 = call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'reset': True}, ADMIN)[0]
check((st1, st2, st3) == (200, 200, 200), 'Den hidtidige side virker på den nye model')
st, ul = call('GET', '/api/users', profile=ADMIN)
check(st == 200 and next(u for u in ul['users'] if u['name'] == REN)['teams'] == ['renewal'], 'GET /api/users: samme svar som før')

print('1) Kun administrator:')
for path in ('/api/access',):
    check(call('GET', path, profile=REN)[0] == 403 and crm_login.raw('GET', path)[0] == 401, f'{path}: afvist for Bo (403) og uden login (401)')
st, ov = call('GET', '/api/access', profile=ADMIN)
check(st == 200 and {'rev', 'users', 'roles', 'teams', 'not_assignable'} <= set(ov), 'Administrator får oversigten')
RID = {r['key']: r['id'] for r in ov['roles']}
rev = ov['rev']
for path in ('/api/access/preview', '/api/access/save'):
    st, x = call('POST', path, {'rev': rev, 'changes': [{'op': 'set_admin', 'employee_id': emps[REN], 'is_admin': True}]}, REN)
    check(st == 403, f'{path}: Bo kan ikke give sig selv administratorret (403)')
check(not call('GET', '/api/me', profile=REN)[1]['profile']['is_admin'], 'Bo er stadig ikke administrator')

print('2) Forhåndsvisning skriver intet; gem er alt eller intet:')
change = [{'op': 'add_role', 'employee_id': emps[EA], 'role_id': RID['renewal_member']}]
st, pv = call('POST', '/api/access/preview', {'rev': rev, 'changes': change}, ADMIN)
carl = next((x for x in pv.get('changes', []) if x['name'] == EA), {})
check(st == 200 and carl.get('added', {}).get('renewal') == 'edit' and carl['after']['roller'] == ['EA-medarbejder', 'Renewal-medarbejder'], 'Forhåndsvisning: før/efter for Carl')
check(call('GET', '/api/access', profile=ADMIN)[1]['rev'] == rev and not call('GET', '/api/me', profile=EA)[1]['profile']['perms'].get('renewal'), 'Intet gemt')
bad = change + [{'op': 'set_exception', 'employee_id': emps[EA], 'func': 'subs', 'level': 'edit', 'reason': ''}]
st, x = call('POST', '/api/access/save', {'rev': rev, 'changes': bad}, ADMIN)
check(st == 400 and 'årsag' in x.get('error', ''), 'Undtagelse uden årsag: 400')
check(not call('GET', '/api/me', profile=EA)[1]['profile']['perms'].get('renewal'), 'Alt eller intet: den gyldige ændring i samme kladde er heller ikke gemt')

print('3) Gem, forældet grundlag og log:')
st, sv = call('POST', '/api/access/save', {'rev': rev, 'changes': change + [{'op': 'set_exception', 'employee_id': emps[EA], 'func': 'subs', 'level': 'view', 'reason': 'Kun læse subscriptions'}]}, ADMIN)
me = call('GET', '/api/me', profile=EA)[1]['profile']
check(st == 200 and sv['rev'] == rev + 1 and me['perms'].get('renewal') == 'edit' and me['perms'].get('subs') == 'view', 'Gemt: rolle + undtagelse virker straks i serverens kontrol')
st, x = call('POST', '/api/access/save', {'rev': rev, 'changes': [{'op': 'remove_role', 'employee_id': emps[EA], 'role_id': RID['renewal_member']}]}, ADMIN)
check(st == 409 and x.get('stale') and call('GET', '/api/me', profile=EA)[1]['profile']['perms'].get('renewal') == 'edit', 'Gammelt ændringsnummer: 409 "genindlæs" – intet ændret')
st, log = call('GET', '/api/activity/log?' + urllib.parse.urlencode({'limit': 50}), profile=ADMIN)
txt = json.dumps(log, ensure_ascii=False)
check(st == 200 and 'Teams og rettigheder ændret' in txt and 'Kun læse subscriptions' in txt and 'Renewal-medarbejder' in txt, 'Aktivitetsloggen har før/efter og årsagen')
st, v = call('GET', '/api/activity/verify', profile=ADMIN)
check(st == 200 and v.get('ok'), 'Aktivitetsloggen er intakt')

print('4) Sidste administrator:')
rev = call('GET', '/api/access', profile=ADMIN)[1]['rev']
st, x = call('POST', '/api/access/save', {'rev': rev, 'changes': [{'op': 'set_admin', 'employee_id': emps[ADMIN], 'is_admin': False}]}, ADMIN)
check(st == 400 and 'sidste aktive administrator' in x.get('error', '') and call('GET', '/api/me', profile=ADMIN)[1]['profile']['is_admin'], 'Kan ikke fjernes (400) – intet ændret')
print('5) [AFL-92-4] Blandet ændringsliste via serveren: tilbagekaldelse for en flyttet bruger + rolle til en ny medarbejder:')
st, x = call('POST', '/api/employees/save', {'display_name': 'Testprofil N', 'initials': 'TPN', 'active': True}, ADMIN)
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
check(st == 200 and 'Testprofil N' in emps, 'Ny medarbejder oprettet (endnu ikke flyttet)')
rev = call('GET', '/api/access', profile=ADMIN)[1]['rev']
mixed = [{'op': 'set_exception', 'employee_id': emps[REN], 'func': 'renewal', 'level': 'none', 'reason': 'Test: ingen fornyelser'},
         {'op': 'add_role', 'employee_id': emps['Testprofil N'], 'role_id': RID['ea_member']}]
st, sv = call('POST', '/api/access/save', {'rev': rev, 'changes': mixed}, ADMIN)
bo = call('GET', '/api/me', profile=REN)[1]['profile']
check(st == 200 and 'renewal' not in bo['perms'] and {emps[REN], emps['Testprofil N']} <= {c['id'] for c in sv.get('changes', [])},
      'Bo har ikke længere Renewal (tilbagekaldelsen er ikke ophævet), og svaret omfatter begge')
print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
