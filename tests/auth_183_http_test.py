"""#183 (v1.40.0): lokal login på serveren – ingen /api/-rute giver data eller handlinger uden login, identiteten kommer kun
fra sessionen, startkode giver kun kodeskift, administratorens "Se som …" er skrivebeskyttet, log ud og nulstilling.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede profiler.
Kør fra repo-roden: python tests/auth_183_http_test.py"""
import os, re, sys, urllib.parse
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import crm_login as L

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
SRC = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'app.py'), encoding='utf-8').read()
ROUTES = sorted(set(re.findall(r"'(/api/[a-z0-9/_.-]*)'", SRC)) | {'/api/eaa/x', '/api/portal/view', '/api/ukendt'})
PUBLIC_POST = {'/api/auth/state', '/api/auth/login', '/api/auth/setup', '/api/auth/password', '/api/auth/logout'}

print('0) Ny installation – før første opsætning:')
st, state, _, _ = L.raw('POST', '/api/auth/state', {})
check(st == 200 and state['setup_needed'] and state['employees'] and not state['logged_in'], 'Opsætning kræves; medarbejderlisten vises kun nu')
page = L.op.open(L.B + '/').read().decode()
check('/api/auth/state' in page and 'CRM_STATUS' not in page and 'renewalPanel' not in page, "'/' uden login: login-siden – ikke programmets kode")

print('1) Alle /api/-ruter uden login: 401 uden data (%d ruter):' % len(ROUTES))
bad = []
for r in ROUTES:
    for m in ('GET', 'POST'):
        if m == 'POST' and r in PUBLIC_POST:
            continue
        st, js, _, blob = L.raw(m, r, {} if m == 'POST' else None)
        if st != 401 or set(js) - {'error', 'login', 'expired'}:
            bad.append(f'{m} {r} → {st}')
check(not bad, 'Ingen rute slipper igennem' + (': ' + ', '.join(bad[:10]) if bad else ''))
for asset in ('/assets/atea-tokens.css', '/assets/atea-logo-white.svg', '/cisco-logo.png', '/assets/fonts/Inter-Regular.woff2'):
    check(L.op.open(L.B + asset).status == 200, f'Login-sidens fil {asset} kan hentes uden login')
st, js, _, _ = L.raw('POST', '/api/auth/login', {'initials': 'ANDA', 'password': 'x'}, headers={'X-CRM-Token': 'forkert'})
check(st == 403, 'Login kræver stadig sikkerhedsnøglen (X-CRM-Token) – den lokale beskyttelse er bevaret')
st, js, _, _ = L.raw('GET', '/api/me', headers={'Host': 'example.com'})
check(st == 403, 'Fremmed Host afvises som før')

print('2) Førstegangsopsætning og login:')
emp = {e['name']: e for e in state['employees']}
st, js, _, _ = L.raw('POST', '/api/auth/setup', {'employee_id': emp['Anna']['id'], 'password': 'kort', 'password2': 'kort'})
check(st == 400 and 'Mindst 15 tegn' in js.get('error', ''), 'For kort kode afvises')
for body in ({'new': {'initials': 'HANE', 'name': 'Hanne'}, 'password': 'passwordpassword', 'password2': 'passwordpassword'},
             {'new': {'initials': 'HANE', 'name': 'Hanne'}, 'password': 'en lang opdigtet sætning', 'password2': 'en anden sætning her'}):
    st, js, _, _ = L.raw('POST', '/api/auth/setup', body)
    st2, state2, _, _ = L.raw('POST', '/api/auth/state', {})
    check(st == 400 and 'findes' not in js.get('error', '') and 'HANE' not in [e['initials'] for e in state2['employees']],
          f'Afvist opsætning med ny medarbejder: intet gemt – formularen kan prøves igen ({js.get("error")})')   # review AFL-191-2, fund 2
adm = L.admin_sid()
check(L.raw('POST', '/api/auth/setup', {'employee_id': emp['Bo']['id'], 'password': L.TEST_PASSWORD})[0] == 409, 'Opsætning kun én gang (409)')
st, js, _, _ = L.raw('POST', '/api/auth/state', {})
check(st == 200 and 'employees' not in js, 'Efter opsætning: ingen medarbejderliste uden login')
req = L.urllib.request.Request(L.B + '/api/auth/login', data=L.json.dumps({'initials': 'anda', 'password': L.TEST_PASSWORD}).encode(),
                               headers={'X-CRM-Token': L.token(), 'Content-Type': 'application/json'}, method='POST')
ck = L.op.open(req).headers.get('Set-Cookie', '')
check('HttpOnly' in ck and 'SameSite=Strict' in ck and 'Path=/' in ck and 'Expires' not in ck and 'Max-Age' not in ck,
      'Cookien: HttpOnly, SameSite=Strict, ingen "Husk mig"')
st, me = L.call('GET', '/api/me')
check(st == 200 and me['profile']['name'] == 'Anna' and me['profile']['is_admin'] and me['session']['idle'] == 3600 and me['session']['absolute'] == 28800,
      'Administratoren er logget ind med administratoradgang (1 time / 8 timer)')
st, js, _, _ = L.raw('POST', '/api/auth/state', {}, sid=L.sid())
check(st == 200 and js['logged_in'] and 0 < js['idle_left'] <= 3600 and 0 < js['absolute_left'] <= 28800 and 'employees' not in js,
      'auth/state giver den fælles sessions resterende tid (til andre faner) – review AFL-192-2, fund 1')
page = L.fetch('GET', '/')[1].decode()
check('renewalPanel' in page and '"name": "Anna"' in page, "'/' med login: programmet med serverens identitet")

print('3) Identiteten kommer kun fra sessionen:')
st, me = L.call('GET', '/api/me', profile='Bo', headers={'X-CRM-Profile': urllib.parse.quote('Anna')})
check(st == 200 and me['profile']['name'] == 'Bo', 'X-CRM-Profile ignoreres – Bo forbliver Bo')
st, hm = L.call('GET', '/api/home?me=Anna', profile='Bo', headers={'X-CRM-Profile': 'Anna'})
check(st == 200 and 'kpi' in hm, 'Min side bruger profilen fra login (regression: /api/home læste før profilnavnet fra browseren)')
st, js = L.call('POST', '/api/access/save', {'rev': 0, 'changes': []}, profile='Bo', headers={'X-CRM-Profile': 'Anna'})
check(st == 403, 'Bo kan ikke bruge administratorruter ved at sende et andet profilnavn')
st, js = L.call('POST', '/api/auth/accounts/create', {'employee_id': emp['Carl']['id']}, profile='Bo')
check(st == 403, 'Kun administratoren kan oprette login')
st, js = L.call('POST', '/api/auth/view-as', {'employee_id': emp['Carl']['id']}, profile='Bo')
check(st == 403, 'Kun administratoren kan bruge "Se som …"')

print('4) Forkert kode og ventetid:')
r = [L.raw('POST', '/api/auth/login', {'initials': ini, 'password': 'forkert forkert forkert'}) for ini in ('CAMO', 'CAMO', 'CAMO', 'CAMO', 'ZZZZ')]
check(all(x[0] == 401 and x[1] == {'error': 'Initialerne eller adgangskoden passer ikke. Prøv igen.'} for x in r), 'Samme svar for konto uden login og ukendte initialer')
x = L.raw('POST', '/api/auth/login', {'initials': 'CAMO', 'password': 'forkert forkert forkert'})
check(x[0] == 429 and x[1].get('wait') == 60 and set(x[1]) == {'error', 'wait'}, '5. forsøg: ventetid 1 minut – intet andet i svaret')
x = L.raw('POST', '/api/auth/login', {'initials': 'BOHE', 'password': 'forkert forkert forkert'})
check(x[0] == 401 and x[1] == r[0][1], 'Konto med login og forkert kode: samme svar')

print('5) Startkode giver kun kodeskift:')
st, js = L.call('POST', '/api/auth/accounts/create', {'employee_id': emp['Dorthe']['id']})
check(st == 200 and js.get('code') and js.get('days') == 7, 'Administratoren opretter login: startkode vises én gang (7 dage)')
st, js, tmp, _ = L.raw('POST', '/api/auth/login', {'initials': 'DOLU', 'password': js['code']})
check(st == 200 and js.get('temporary') and tmp, 'Login med startkode')
st, js, _, _ = L.raw('GET', '/api/me', sid=tmp)
check(st == 403 and js.get('must_change'), 'GET med startkode: afvist (vælg egen kode)')
st, js, _, _ = L.raw('POST', '/api/renewal/edit', {}, sid=tmp)
check(st == 403 and js.get('must_change'), 'POST med startkode: afvist')
page = L.op.open(L.urllib.request.Request(L.B + '/', headers={'Cookie': 'crm_session=' + tmp})).read().decode()
check('renewalPanel' not in page, "'/' med startkode: login-siden (Vælg din egen adgangskode)")
st, js, new, _ = L.raw('POST', '/api/auth/password', {'new': 'Dorthes egen lange opdigtede kode', 'new2': 'Dorthes egen lange opdigtede kode'}, sid=tmp)
check(st == 200 and new and new != tmp, 'Egen kode valgt: nyt sessions-id')
check(L.raw('GET', '/api/me', sid=tmp)[0] == 401 and L.raw('GET', '/api/me', sid=new)[0] == 200, 'Den gamle session virker ikke, den nye gør')

print('6) Skift egen kode lukker andre sessioner:')
s1 = L.raw('POST', '/api/auth/login', {'initials': 'DOLU', 'password': 'Dorthes egen lange opdigtede kode'})[2]
st, js, s1b, _ = L.raw('POST', '/api/auth/password', {'current': 'forkert', 'new': 'Dorthes anden lange kode'}, sid=s1)
check(st == 400 and js.get('field') == 'current', 'Forkert nuværende kode afvises')
st, js, s1b, _ = L.raw('POST', '/api/auth/password', {'current': 'Dorthes egen lange opdigtede kode', 'new': 'Dorthes anden lange kode', 'new2': 'Dorthes anden lange kode'}, sid=s1)
check(st == 200 and L.raw('GET', '/api/me', sid=new)[0] == 401 and L.raw('GET', '/api/me', sid=s1b)[0] == 200, 'Andre steder logget ud – her forbliver man logget ind')

print('7) Ny startkode kræver administratorens egen kode og lukker brugerens sessioner:')
st, js = L.call('POST', '/api/auth/accounts/reset', {'employee_id': emp['Dorthe']['id'], 'password': 'forkert'})
check(st == 400 and js.get('field') == 'password', 'Uden korrekt egen adgangskode: afvist')
st, js = L.call('POST', '/api/auth/accounts/reset', {'employee_id': emp['Dorthe']['id'], 'password': L.TEST_PASSWORD})
check(st == 200 and js.get('code') and L.raw('GET', '/api/me', sid=s1b)[0] == 401, 'Ny startkode: Dorthe er logget ud alle steder')
st, acc = L.call('POST', '/api/auth/accounts')
stat = {a['name']: a['status'] for a in acc['accounts']}
check(stat['Dorthe'] == 'waiting' and stat['Anna'] == 'active' and stat['Erik'] == 'none', 'Login-status pr. medarbejder')

print('8) "Se som …" er kun visning:')
st, opts = L.call('POST', '/api/auth/view-as/options')
check(st == 200 and 'Anna' not in [o['name'] for o in opts['employees']], 'Valgmuligheder uden en selv')
st, js = L.call('POST', '/api/auth/view-as', {'employee_id': emp['Bo']['id']})
st, me = L.call('GET', '/api/me')
check(me['profile']['name'] == 'Bo' and me['session']['name'] == 'Anna' and me['session']['view_as']['name'] == 'Bo', 'Administratoren ser som Bo – stadig logget ind som Anna')
page = L.fetch('GET', '/')[1].decode()
check('"view_as": {"id"' in page, 'Siden får skiftet fra serveren')
blocked = []
for r in ROUTES:
    if r.startswith('/api/auth/') or r in ('/api/calculate', '/api/link-report/xlsx', '/api/hwcalc/xlsx', '/api/kundekort/quote-debitors') or r.startswith('/api/portal/'):
        continue
    st, js = L.call('POST', r, {})
    if st != 403 or not js.get('read_only'):
        blocked.append(f'{r} → {st}')
check(not blocked, 'Alle ændrende POST-ruter afvises under skiftet' + (': ' + ', '.join(blocked[:10]) if blocked else ''))
for r in ('/api/auth/accounts/create', '/api/auth/accounts/reset', '/api/auth/view-as', '/api/auth/password'):
    st, js = L.call('POST', r, {'employee_id': emp['Erik']['id'], 'password': L.TEST_PASSWORD, 'current': L.TEST_PASSWORD, 'new': 'x' * 20})
    check(st == 403, f'{r} afvist under skiftet')
st, blob = L.fetch('GET', '/api/renewal/export')
check(st == 200 and blob[:2] == b'PK', 'Eksport til Excel er tilladt (visning)')
check(L.call('GET', '/api/renewal')[0] == 200, 'Visning virker')
st, js = L.call('POST', '/api/auth/view-as/stop')
st, me = L.call('GET', '/api/me')
check(st == 200 and me['profile']['name'] == 'Anna' and me['session']['view_as'] is None, 'Tilbage til mig med ét kald – uden adgangskode')
check(L.call('POST', '/api/me/menu', {'hidden': []})[0] == 200, 'Som sig selv kan administratoren ændre igen')
st, log = L.call('GET', '/api/activity/log?limit=200')
acts = [x.get('action') for x in log.get('rows', log if isinstance(log, list) else [])]
check({'login_setup', 'login', 'login_failed', 'login_created', 'login_reset', 'password_changed', 'view_as_started', 'view_as_stopped'} <= set(acts),
      'Aktivitetsloggen har login-hændelserne')
check(L.TEST_PASSWORD not in str(log), 'Ingen adgangskode i aktivitetsloggen')

print('9) Log ud:')
sb = L.sid('Bo')
st, js, cl, _ = L.raw('POST', '/api/auth/logout', {}, sid=sb)
check(st == 200 and cl == '' and L.raw('GET', '/api/me', sid=sb)[0] == 401, 'Log ud sletter sessionen på serveren')
L.forget('Bo')

print('10) Deaktivering lukker sessionerne – også uden kald imellem (review AFL-191-2, fund 3):')
emps = {e['display_name']: e for e in L.call('GET', '/api/employees')[1]['employees']}
sb = L.sid('Bo')
check(L.raw('GET', '/api/me', sid=sb)[0] == 200, 'Bo er logget ind')
bo = emps['Bo']
save = lambda active: L.call('POST', '/api/employees/save', {'id': bo['id'], 'display_name': 'Bo', 'initials': bo['initials'], 'aliases': [], 'active': active})[0]
check(save(False) == 200 and save(True) == 200, 'Bo deaktiveret og genaktiveret af administratoren')
check(L.raw('GET', '/api/me', sid=sb)[0] == 401, 'Bos gamle session virker ikke efter genaktivering (kræver nyt login)')
L.forget('Bo')
sb2 = L.sid('Bo')
check(save(False) == 200 and L.raw('GET', '/api/me', sid=sb2)[0] == 401, 'Med et kald fra den deaktiverede session: 401')
save(True); L.forget('Bo')

print('11) Navne kan ikke bryde ud af sidens script (review AFL-191-2, fund 4):')
carl = emps['Carl']
MARK = '</script><script>globalThis.crmReviewMarker=191</script>'
st = L.call('POST', '/api/employees/save', {'id': carl['id'], 'display_name': 'Carl' + MARK, 'initials': carl['initials'], 'aliases': [], 'active': True})[0]
L.call('POST', '/api/auth/view-as', {'employee_id': carl['id']})
page = L.fetch('GET', '/')[1].decode()
head = page.split('</head>')[0]
check(st == 200 and 'crmReviewMarker' in page and '<script>globalThis.crmReviewMarker' not in page and '\\u003c/script\\u003e' in page,
      'Navnet under "Se som …" står som tekst i scriptet – intet nyt script-element')
L.call('POST', '/api/auth/view-as/stop')
an = emps['Anna']
L.call('POST', '/api/employees/save', {'id': an['id'], 'display_name': 'Anna' + MARK, 'initials': an['initials'], 'aliases': [], 'active': True})
page = L.fetch('GET', '/')[1].decode()
check('<script>globalThis.crmReviewMarker' not in page, 'Også eget navn er sikkert indlejret')
L.call('POST', '/api/employees/save', {'id': an['id'], 'display_name': 'Anna', 'initials': an['initials'], 'aliases': [], 'active': True})
L.call('POST', '/api/employees/save', {'id': carl['id'], 'display_name': 'Carl', 'initials': carl['initials'], 'aliases': [], 'active': True})

print('\nRESULTAT:', 'ALT OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
