"""#347 (v1.65.0, PR A): ruterne for Ciscos listepriser (GPL) på serveren – upload, forhåndsvisning, gem, annullér, status,
fremdrift, mangler, internt udtræk og listeprisen på linjerne. Rettigheder (K7, beslutning 3): import, udtræk og fanens oplysninger
kun for administratoren (også under "Se som …"); listeprisen på linjerne kun med Se på Fornyelsesoverblik.
Kræver kørende program med tom database (python tools/run_tests.py starter det). Kun opdigtede SKU'er, kunder og brugere.
Kør fra repo-roden: python tests/gpl_347_http_test.py"""
import os, sys, io, json, sqlite3, datetime, tempfile
sys.path.insert(0, os.path.abspath('tests'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import crm_login as L
import gpl_files as G

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

DB = os.path.abspath('renewals.db')
TMP = tempfile.mkdtemp(prefix='gpl347http_')
T = datetime.date.today()
FD = lambda d: d.strftime('%d-%b-%Y')

print('0) Opdigtede brugere og CCW-R-linjer')
L.admin_sid()
st, emps = L.call('GET', '/api/employees')
EMP = {e['display_name']: e['id'] for e in emps['employees']}
for nm, perms in (('Bo', {'home': 'view', 'renewal': 'view'}), ('Dorthe', {'home': 'view', 'customers': 'view'})):
    st, r = L.call('POST', '/api/users/access', {'id': EMP[nm], 'teams': ['renewal'], 'is_admin': False, 'perms': perms})
    check(st == 200, f'{nm}: {perms} ({st})')
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
rows = [{'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '93470001', 'Status': 'ACTIVE', 'End Date': FD(T + datetime.timedelta(90)),
         'Start Date': FD(T - datetime.timedelta(275)), 'PAK/Serial Number': 'FHTTP0001', 'Instance Number': '3478001', 'Service SKU': 'TEST-S1',
         'Service Level/Offer Type': 'SNT', 'End Customer ID': '834901', 'End Customer Name': 'TESTKUNDE HTTP 347 A/S', 'Item Type': 'CHASSIS',
         'Major/Minor': 'Major', 'Quantity': '3'}]
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, r in enumerate(rows):
    ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
wb.close()
st, pv = L.call('POST', '/api/ccwr/preview', headers={'X-Filename': 'svc.xlsx', 'Content-Type': 'application/octet-stream'}, body=b.getvalue())
st2, cf = L.call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'})
check(st == 200 and st2 == 200, f'CCW-R-linjen er indlæst ({st}, {st2})')

FILE = G.write(os.path.join(TMP, 'A.xlsx'), [[G.group('TESTFAMILIE'), G.item('TEST-S1', '$.95'), G.item('TEST-S1', '$0.95')],
                                             [G.item('TEST-P1', '$12.345')]])
BLOB = open(FILE, 'rb').read()
UP = lambda name='A.xlsx': {'X-Filename': name, 'Content-Type': 'application/octet-stream'}

print('1) Rettigheder på fanens ruter (kun administrator)')
for path in ('/api/gpl', '/api/gpl/fremdrift', '/api/gpl/mangler'):
    check(L.call('GET', path, profile='Bo')[0] == 403, f'Bo (Se på Fornyelsesoverblik) afvises på {path}')
    check(L.call('GET', path)[0] == 200, f'Administratoren kan læse {path}')
st, r = L.call('POST', '/api/gpl/kontrol', headers=UP(), body=BLOB, profile='Bo')
check(st == 403, f'Bo kan ikke indlæse en prisliste ({st})')
st, r = L.call('POST', '/api/gpl/eksport', {}, profile='Bo')
check(st == 403, f'Bo kan ikke lave udtrækket ({st})')
st, r = L.call('GET', '/api/gpl')
check(st == 200 and r['active'] is None and r['max_mb'] == 200 and r['age_limit'] == 30, 'Tom tilstand: ingen aktiv liste; grænse 200 MB og 30 dage')
st, r = L.call('POST', '/api/gpl/eksport', {})
check(st == 400 and r.get('nolist') and 'Indlæs Ciscos prisliste først' in r['error'], f'Udtræk uden liste: ingen fil ({st})')

print('2) Upload, forhåndsvisning, annullér og gem')
st, r = L.call('POST', '/api/gpl/kontrol', headers=UP('liste.csv'), body=b'a;b')
check(st == 400 and 'Vælg Ciscos prisliste som .xlsx-fil' in r['error'] and 'Intet er gemt' in r['error'], f'Ikke .xlsx: dansk besked ({r.get("error")})')
st, r = L.call('POST', '/api/gpl/kontrol', headers=UP(), body=b'ikke en excel-fil')
check(st == 400 and 'Filen kunne ikke læses' in r['error'], f'Ødelagt fil: dansk besked ({r.get("error")})')
st, pv = L.call('POST', '/api/gpl/kontrol', headers=UP(), body=BLOB)
check(st == 200 and pv['counts']['skus'] == 2 and pv['counts']['dups'] == 1 and pv['counts']['groups'] == 1 and pv['token'], f'Forhåndsvisning ({st}, {pv.get("counts")})')
check(pv['coverage']['lines'] == 1 and pv['coverage']['lines_priced'] == 1, 'Dækningen i forhåndsvisningen')
with sqlite3.connect(DB) as c:
    check(c.execute('SELECT COUNT(*) FROM gpl_lists').fetchone()[0] == 0, 'Intet gemt efter forhåndsvisningen')
st, r = L.call('POST', '/api/gpl/annuller', {'token': pv['token']})
check(st == 200 and r['cancelled'], 'Annullér')
st, r = L.call('POST', '/api/gpl/gem', {'token': pv['token']})
check(st == 410 and r.get('gone'), f'En annulleret forhåndsvisning kan ikke gemmes ({st})')
st, pv = L.call('POST', '/api/gpl/kontrol', headers=UP(), body=BLOB)
st, r = L.call('POST', '/api/gpl/gem', {'token': pv['token']})
check(st == 200 and r['ok'] and r['active']['filename'] == 'A.xlsx', f'Gem prisliste ({st})')
with sqlite3.connect(DB) as c:
    ev = c.execute("SELECT actor,details FROM activity_log WHERE action='gpl_list_imported'").fetchall()
check(len(ev) == 1 and ev[0][0] == 'Anna' and '0.95' not in ev[0][1], f'Hændelsen med personen fra login-sessionen og uden priser ({ev})')
st, s = L.call('GET', '/api/gpl')
check(s['active']['cisco_date'] == '2026-11-20' and s['history'][0]['active'] and s['coverage']['lines_priced'] == 1, 'Aktiv liste, historik og dækning')
check('0.95' not in json.dumps(s), 'Fanens status har ingen priser')
check(L.call('GET', '/api/gpl/fremdrift')[1] == {}, 'Ingen fremdrift, når intet kører')

print('3) Listeprisen på linjerne (K4, K7)')
st, rr = L.call('GET', '/api/renewal?tab=all&view=all&declined=show', profile='Bo')
x = next((r for r in rr['rows'] if r.get('serial') == 'FHTTP0001'), {})
check(st == 200 and x.get('gpl') == {'total': '2.85', 'unit': '0.95', 'qty': '3'}, f'Bo (Se på Fornyelsesoverblik) ser 2,85 USD ({x.get("gpl")})')
st, rr = L.call('GET', '/api/renewal?tab=all&view=all&declined=show&_gpl=1', profile='Dorthe')
check(all('gpl' not in r for r in rr.get('rows', [])), 'Dorthe (uden Se på Fornyelsesoverblik) får ingen listepris – heller ikke med _gpl i adressen')
st, cs = L.call('GET', '/api/ccwr?category=service', profile='Bo')
check(st == 200 and cs['rows'][0].get('gpl', {}).get('total') == '2.85', 'Cisco Service: samme listepris')
st, cs = L.call('GET', '/api/ccwr?category=service&_gpl=1', profile='Dorthe')
check(all('gpl' not in r for r in cs.get('rows', [])), 'Dorthe ser ingen listepris i Cisco-visningen')
st, nf = L.call('GET', '/api/gpl/info', profile='Bo')
check(st == 200 and nf['has'] and nf['cisco_date'] == '2026-11-20' and 'age' in nf, 'Bo kan se listens dato og alder ("Sådan regnes tallene")')
check(L.call('GET', '/api/gpl/info', profile='Dorthe')[0] == 403, 'Dorthe afvises på /api/gpl/info')
st, blob = L.fetch('GET', '/api/renewal/export?tab=all&view=all&declined=show', profile='Bo')
xt = ' '.join(str(v) for ws in openpyxl.load_workbook(io.BytesIO(blob)) for r in ws.iter_rows(values_only=True) for v in r if v is not None)
check(st == 200 and 'GPL' not in xt and '2.85' not in xt and '2,85' not in xt, 'Fornyelsesoverblikkets Excel-eksport har ingen listepris')

print('4) Internt udtræk og "Se som …"')
st, blob = L.fetch('POST', '/api/gpl/eksport', {})
check(st == 200 and blob[:2] == b'PK', 'Administratoren får Excel-filen')
w = openpyxl.load_workbook(io.BytesIO(blob))
check(w.sheetnames == ["SKU'er med pris", 'Uden pris', 'Om udtrækket'], 'Fanerne i udtrækket')
with sqlite3.connect(DB) as c:
    ex = c.execute("SELECT entity_key,ref,details FROM activity_log WHERE action='export' AND entity_key='gpl'").fetchall()
check(len(ex) == 1 and 'TESTKUNDE' not in json.dumps(ex) and '0.95' not in ex[0][2], f'Hændelsen export uden kundedata og priser ({ex})')
st, js = L.call('POST', '/api/auth/view-as', {'employee_id': EMP['Bo']})
for path in ('/api/gpl/kontrol', '/api/gpl/gem', '/api/gpl/annuller', '/api/gpl/eksport'):
    st, r = L.call('POST', path, {})
    check(st == 403 and r.get('read_only'), f'Under "Se som Bo" afvises {path} ({st})')
check(L.call('GET', '/api/gpl')[0] == 403, 'Under "Se som Bo" vises fanens oplysninger ikke')
L.call('POST', '/api/auth/view-as/stop')
check(L.call('GET', '/api/gpl')[0] == 200, 'Efter "Se som …" igen administrator')

print('5) Optaget plads: en afvist upload efterlader ingen åben fil (Codex-review af PR #352)')
import socket, time, urllib.parse
def server_pid():   # programmet, som runneren har startet i denne mappe (kun Linux: /proc)
    for d in os.listdir('/proc') if os.path.isdir('/proc') else []:
        try:
            if d.isdigit() and b'app.py' in open(f'/proc/{d}/cmdline', 'rb').read() and os.path.realpath(f'/proc/{d}/cwd') == os.path.realpath('.'):
                return int(d)
        except OSError:
            pass
pid = server_pid()
if not pid:
    print('  (springes over: programmets proces kan ikke findes – kun på Linux)')
else:
    def nfd():   # åbne uploadfiler i programmet (også slettede, men stadig åbne)
        n = 0
        for f in os.listdir(f'/proc/{pid}/fd'):
            try:
                n += 'crm_gplup_' in os.readlink(f'/proc/{pid}/fd/{f}')
            except OSError:
                pass
        return n
    hold = socket.create_connection(('127.0.0.1', 8765))   # en upload, der står stille: pladsen er optaget, og browseren "venter"
    hold.sendall(('POST /api/gpl/kontrol HTTP/1.1\r\nHost: 127.0.0.1:8765\r\nX-CRM-Token: %s\r\nCookie: %s=%s\r\nX-Filename: hold.xlsx\r\n'
                  'Content-Type: application/octet-stream\r\nContent-Length: 5000000\r\n\r\n' % (L.token(), L.COOKIE, L.sid())).encode() + b'PK')
    time.sleep(1.0)
    before = nfd()
    ups = lambda: {f for f in os.listdir(tempfile.gettempdir()) if f.startswith('crm_gplup_')}
    up0 = ups()
    res = [L.call('POST', '/api/gpl/kontrol', headers=UP(), body=BLOB) for _ in range(5)]
    time.sleep(0.5)
    after = nfd()
    check(all(st == 409 and r.get('busy') for st, r in res), f'Fem forsøg, mens pladsen er optaget, afvises med 409 ({[st for st, _ in res]})')
    check(after <= before, f'Ingen ekstra åbne uploadfiler i programmet efter de afviste forsøg ({before} → {after})')
    check(ups() <= up0, 'Ingen nye midlertidige uploadfiler fra de afviste forsøg')
    hold.close(); time.sleep(1.5)
    st, r = L.call('POST', '/api/gpl/kontrol', headers=UP(), body=BLOB)
    check(st == 200 and r.get('token'), f'Når den stillestående upload er væk, kan en ny forhåndsvisning laves ({st})')
    if r.get('token'):
        L.call('POST', '/api/gpl/annuller', {'token': r['token']})

import shutil
shutil.rmtree(TMP, ignore_errors=True)
print()
print('RESULTAT:', 'ALT OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
