"""#95 fase B1 (v1.39.0): kundeportalens ruter på serveren. Kræver kørende server (python app.py) i en mappe UDEN rigtig
renewals.db (tom database). Kun opdigtede data og profiler (Anna = administrator, Bo = Renewal, Carl = EA) og
example.com-adresser. EA-aftaler har ingen import-rute i testen og skrives direkte i testmappens database.
Kontrollerer: rettigheder (rettighederne slået til, se/rette), at "Vis som kunde" giver PRÆCIS kundesvaret fra
portal.view, opslag/søgning holder sig inden for kundekontiene, 404/409, logning kun med ID og ingen GET-indgang.
Kør fra repo-roden: python tests/portal_http_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import io, os, sys, json, re, sqlite3, datetime, urllib.request, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('tests'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import xlsxwriter
import portal_fixtures as F
import portal

B = 'http://127.0.0.1:8765'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
op = crm_login.opener()
TOKEN = re.search(r"const T='([^']+)'", op.open(B + '/').read().decode()).group(1)
def call(method, path, data=None, profile='', raw=None, headers=None):
    h = {'X-CRM-Token': TOKEN, 'Content-Type': 'application/json', **(headers or {})}
    if profile: h['X-CRM-Profile'] = urllib.parse.quote(profile)
    body = raw if raw is not None else (None if data is None else json.dumps(data).encode())
    req = urllib.request.Request(B + path, data=body, headers=h, method=method)
    try:
        with op.open(req, timeout=120) as r:
            t = r.read()
            try: return r.status, json.loads(t)
            except ValueError: return r.status, t.decode('utf-8', 'replace')
    except urllib.error.HTTPError as e:
        t = e.read() or b'{}'
        try: return e.code, json.loads(t)
        except ValueError: return e.code, t.decode('utf-8', 'replace')
ADMIN, REN = 'Anna', 'Bo'
DB = os.path.abspath('renewals.db')
if not os.path.exists(DB):
    sys.exit('Fandt ikke renewals.db i testmappen – start programmet (python app.py) fra repo-roden først.')

print('0) Uden login er kundeportalen lukket (#183: førstegangsopsætningen gør Anna til administrator):')
check(crm_login.raw('POST', '/api/portal/users', {})[0] == 401, 'Uden login: 401')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
check(call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)[0] == 200, 'Anna er administrator')
check(call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)[0] == 200, 'Bo er Renewal')

print('1) Opdigtede Cisco-data via import og EA-aftaler i databasen:')
def imp(rows, cat):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', F.T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, F.HDR)
    for n, r in enumerate(rows): ws.write_row(5 + n, 0, [r.get(h, '') for h in F.HDR])
    wb.close()
    st, p = call('POST', '/api/ccwr/preview', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': cat + '.xlsx', 'Content-Type': 'application/octet-stream'})
    st2, r = call('POST', '/api/ccwr/confirm', {'token': p['token'], 'force_category': cat}, ADMIN)
    return st, st2
check(imp(F.service_rows() + F.uncovered_rows(), 'service') == (200, 200) and imp(F.license_rows(), 'license') == (200, 200)
      and imp(F.subscription_rows(), 'subscription') == (200, 200), 'CCW-R service, licens og subscriptions importeret')
with sqlite3.connect(DB, timeout=30) as c:
    import ea_accounts
    ea_accounts.setup(c)
    now = datetime.datetime.now().isoformat(timespec='seconds')
    for scope, sid, nxt in (('real', 'SUB0001', F.d(90, '%Y-%m-%d')), ('demo', 'SUB0002', ''), ('real', 'SUB2001', ''), ('real', 'SUBNAVN', '')):
        c.execute("INSERT INTO eaa_agreements(scope,sub_id,customer_id,owner,offer,start,end,next_tf,raw,prov,updated) VALUES(?,?,1,'ANDA',"
                  "'Networking EA 3.0',?,?,?,'{\"intern\":\"INTERN-NOTE-XYZ\"}','[]',?)", (scope, sid, F.d(-200, '%Y-%m-%d'), F.d(900, '%Y-%m-%d'), nxt, now))
    c.execute("INSERT INTO eaa_imports(scope,filename,imported) VALUES('real','ea.xlsx',?)", (now,))

print('2) Rettigheder:')
for path in ('/api/portal/users', '/api/portal/view', '/api/portal/user/create', '/api/portal/contact'):
    check(call('POST', path, {}, REN)[0] == 403 and crm_login.raw('POST', path, {})[0] == 401, f'{path}: Bo afvist (403), uden login 401')
st, me = call('GET', '/api/me', profile=ADMIN)
check(any(f['key'] == 'portal' and f['special'] for f in me.get('functions', [])), 'Den nye ret findes og er en særskilt tilladelse')
st, ov = call('GET', '/api/access', profile=ADMIN)
st, _ = call('POST', '/api/access/save', {'rev': ov['rev'], 'changes': [{'op': 'set_exception', 'employee_id': emps[REN], 'func': 'portal',
                                                                         'level': 'view', 'reason': 'Test: må vise som kunde'}]}, ADMIN)
check(st == 200, 'Administrator giver Bo "se" på kundeportalen (undtagelse med årsag)')
check(call('POST', '/api/portal/users', {}, REN)[0] == 200, 'Bo kan se kundebrugere')
check(call('POST', '/api/portal/user/create', {'name': 'X', 'email': 'x@example.com', 'gu': 'GU100'}, REN)[0] == 403, 'Bo kan ikke oprette (kræver "rette")')

print('3) Administration (Anna):')
st, r = call('POST', '/api/portal/user/create', {'name': 'Kunde A1', 'email': 'a1@example.com', 'gu': 'GU100'}, ADMIN); a1 = r.get('id')
st2, r2 = call('POST', '/api/portal/user/create', {'name': 'Kunde B', 'email': 'b@example.com', 'gu': 'GU200'}, ADMIN); b = r2.get('id')
check(st == 200 and st2 == 200 and a1 and b, 'Kundebrugere oprettet')
check(call('POST', '/api/portal/user/create', {'name': 'Rigtig', 'email': 'kunde@testkunde.local', 'gu': 'GU100'}, ADMIN)[0] == 400, 'Ikke-opdigtet adresse afvises (400)')
st, acc = call('POST', '/api/portal/accounts', {'gu': 'GU100'}, ADMIN)
check(st == 200 and [a['account'] for a in acc['accounts']] == ['1001', '1002', '1003', '1004'], 'Konti under GU100')
st, pv = call('POST', '/api/portal/grants/preview', {'user': a1, 'accounts': ['1001', '1002', '1004']}, ADMIN)
check(st == 200 and pv['added'] == ['1001', '1002', '1004'] and not pv['problems'], 'Kladde: før/efter uden problemer')
st, _ = call('POST', '/api/portal/grants/save', {'user': a1, 'accounts': ['1001', '1002', '1004'], 'reason': 'Test', 'key': pv['key']}, ADMIN)
check(st == 200, 'Tildelinger gemt')
check(call('POST', '/api/portal/grants/save', {'user': a1, 'accounts': ['1001'], 'reason': 'Test', 'key': pv['key']}, ADMIN)[0] == 409,
      'Forældet kladde: 409')
pb = call('POST', '/api/portal/grants/preview', {'user': b, 'accounts': ['2001', '1001']}, ADMIN)[1]
check(call('POST', '/api/portal/grants/save', {'user': b, 'accounts': ['2001', '1001'], 'reason': 'Test', 'key': pb['key']}, ADMIN)[0] == 400,
      'Konto fra en anden GU kan ikke tildeles (400)')
pb = call('POST', '/api/portal/grants/preview', {'user': b, 'accounts': ['2001']}, ADMIN)[1]
check(call('POST', '/api/portal/grants/save', {'user': b, 'accounts': ['2001'], 'reason': 'Test', 'key': pb['key']}, ADMIN)[0] == 200, 'Kunde B: 2001')
check(call('POST', '/api/portal/contact', {'label': 'Cisco Renewal-teamet', 'email': 'renewal-team@example.com', 'reason': 'Test'}, ADMIN)[0] == 200,
      'Fælles teamadresse sat')

print('4) "Vis som kunde" = kundesvaret fra portal.view:')
for who, uid, args in (('A1', a1, {}), ('A1 søg', a1, {'q': 'foca'}), ('B', b, {}), ('A1 filter på B\'s konto', a1, {'account': '2001'})):
    st, v = call('POST', '/api/portal/view', dict(args, user=uid), REN)
    with sqlite3.connect(DB, timeout=30) as c:
        direct = json.loads(json.dumps(portal.view(c, uid, args), ensure_ascii=False))
    check(st == 200 and v == direct, f'{who}: serverens svar er præcis portal.view')
st, v = call('POST', '/api/portal/view', {'user': a1}, REN)
check(sorted(d['serial'] for d in v['devices']) == ['FOCA0001', 'FOCA0099', 'FOCB0001', 'FOCB0002', 'FOCD0001', 'LICA0001'],
      'A1 ser sine hovedlinjer i service og licens')
check([e['sub_id'] for e in v['ea']] == ['SUB0001'] and v['contact']['email'] == 'renewal-team@example.com', 'EA kun SUB0001; teamadressen vises')
txt = json.dumps(v, ensure_ascii=False)
check(not any(s in txt for s in F.SECRET_TEXTS + ('example.com/a1', 'a1@example.com', 'GU100', 'TESTPARTNER')), 'Ingen interne tekster, e-mail eller GU')
check(call('POST', '/api/portal/view', {'user': a1, 'account': '2001'}, REN)[1]['total'] == 0, 'Filter på en anden kundes konto: ingen rækker')

print('5) Opslag på ID og ukendte ID\'er:')
own = v['devices'][0]['id']
bdev = call('POST', '/api/portal/view', {'user': b}, REN)[1]['devices'][0]['id']
check(call('POST', '/api/portal/device', {'user': a1, 'id': own}, REN)[0] == 200, 'Egen enhed: 200')
s1, e1 = call('POST', '/api/portal/device', {'user': a1, 'id': bdev}, REN)
s2, e2 = call('POST', '/api/portal/device', {'user': a1, 'id': 'findes|ikke'}, REN)
check(s1 == s2 == 404 and e1 == e2, f'Anden kundes enhed og ukendt ID: samme svar ({s1} {e1})')
check(call('POST', '/api/portal/view', {'user': 999999}, REN)[0] == 404 and call('POST', '/api/portal/view', {'user': "1 OR 1=1"}, REN)[0] == 404,
      'Ukendt eller manipuleret kundebruger: 404')

print('6) Log kun med ID – og højst én "Vis som kunde" pr. 10 minutter:')
with sqlite3.connect(DB, timeout=30) as c:
    rows = c.execute("SELECT actor, entity_key, customer, old_value, new_value, reason FROM activity_log WHERE action LIKE 'portal_%' OR entity_key='portal_contact'").fetchall()
    prev = c.execute("SELECT actor, entity_key FROM activity_log WHERE action='portal_preview'").fetchall()
check(sorted(set(prev)) == sorted({('Bo', str(a1)), ('Bo', str(b))}) and len(prev) == 2, f'Bo har vist A1 og B én gang hver ({prev})')
check(not any(x in json.dumps(rows, ensure_ascii=False) for x in ('example.com', 'Kunde A1', 'Kunde B')), 'Loggen har ingen navne eller e-mail (også kontaktændringen)')
st, h = call('GET', '/api/activity?type=portal_user&key=' + str(a1), profile=REN)
check(st == 200 and len(h.get('rows', [])) >= 2, 'Kundebrugerens historik kan ses med se-retten')
check(call('GET', '/api/activity?type=portal_user&key=' + str(a1), profile='Carl')[0] == 403, 'Uden ret: historikken afvises')

print('7) Tilbagekaldelse og ingen anden indgang:')
check(call('POST', '/api/portal/user/revoke', {'user': b, 'reason': 'Test'}, ADMIN)[0] == 200, 'Kunde B tilbagekaldt')
st, vb = call('POST', '/api/portal/view', {'user': b}, REN)
check(st == 200 and vb['devices'] == [] and vb['ea'] == [] and vb['accounts'] == [], 'Tilbagekaldt kunde: tomt svar')
st, g = call('GET', '/api/portal/view?user=' + str(a1), profile=REN)
check(not (isinstance(g, dict) and g.get('devices')) and 'FOCA0001' not in str(g), f'GET giver ingen kundedata (status {st})')
check(call('POST', '/api/portal/ukendt', {}, ADMIN)[0] == 404, 'Ukendt portalrute: 404')

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
