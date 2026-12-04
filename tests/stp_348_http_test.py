"""#348 (v1.66.0, PR A): ruterne for Ciscos Service til produkt og serviceforslagene i Find enhed. Rettigheder (testplan E, K7):
import, Annullér, Gem og kassens oplysninger kun for administratoren (også under "Se som …" = 403); uden login 401; priserne i
forslagene kun med Se på Fornyelsesoverblik – også i serverens svar. Intet til kunder.
Kræver kørende program med tom database (python tools/run_tests.py starter det). Kun opdigtede SKU'er, kunder og brugere.
Kør fra repo-roden: python tests/stp_348_http_test.py"""
import os, sys, io, json, sqlite3, datetime, tempfile, urllib.request, urllib.error
sys.path.insert(0, os.path.abspath('tests'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import crm_login as L
import gpl_files as G
import stp_files as S

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

DB = os.path.abspath('renewals.db')
TMP = tempfile.mkdtemp(prefix='stp348http_')
T = datetime.date.today()
FD = lambda d: d.strftime('%d-%b-%Y')

print('0) Opdigtede brugere og en udækket enhed')
L.admin_sid()
st, emps = L.call('GET', '/api/employees')
EMP = {e['display_name']: e['id'] for e in emps['employees']}
for nm, perms in (('Bo', {'home': 'view', 'renewal': 'view'}), ('Dorthe', {'home': 'view', 'customers': 'view'})):
    st, r = L.call('POST', '/api/users/access', {'id': EMP[nm], 'teams': ['renewal'], 'is_admin': False, 'perms': perms})
    check(st == 200, f'{nm}: {perms} ({st})')
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
rows = [{'Product /Offer Name': 'TEST-P1', 'Subscription ID/Contract Number': '', 'Status': 'NOT COVERED', 'End Date': '', 'PAK/Serial Number': 'FHTTPSTP1',
         'Instance Number': '3488001', 'End Customer ID': '834801', 'End Customer Name': 'TESTKUNDE HTTP 348 A/S', 'Item Type': 'CHASSIS',
         'Major/Minor': 'Major', 'Quantity': '3'}]
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, r in enumerate(rows):
    ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
wb.close()
st, pv = L.call('POST', '/api/ccwr/preview', headers={'X-Filename': 'unc.xlsx', 'Content-Type': 'application/octet-stream'}, body=b.getvalue())
st2, cf = L.call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'unc.xlsx', 'force_category': 'service'})
check(st == 200 and st2 == 200, f'Den udækkede enhed er indlæst ({st}, {st2})')

FILE = S.write(os.path.join(TMP, 'css.xlsx'), [[S.m('TEST-P1', 'TEST-S1', 'Basis', '$110'), S.m('', 'TEST-S2', 'Udvidet', 'N/A')]])
BLOB = open(FILE, 'rb').read()
UP = lambda name='Service_to_Product.xlsx': {'X-Filename': name, 'Content-Type': 'application/octet-stream'}

print('1) Uden login og rettigheder (testplan E)')
req = urllib.request.Request('http://127.0.0.1:8765/api/stp', headers={'X-CRM-Token': L.token()})
try:
    urllib.request.urlopen(req, timeout=10); check(False, 'Uden login: /api/stp afvises')
except urllib.error.HTTPError as e:
    check(e.code == 401, f'Uden login: /api/stp = {e.code}')
req = urllib.request.Request('http://127.0.0.1:8765/api/find/serviceforslag?product=TEST-P1', headers={'X-CRM-Token': L.token()})
try:
    urllib.request.urlopen(req, timeout=10); check(False, 'Uden login: serviceforslag afvises')
except urllib.error.HTTPError as e:
    check(e.code == 401, f'Uden login: /api/find/serviceforslag = {e.code}')
for path in ('/api/stp', '/api/stp/fremdrift'):
    check(L.call('GET', path, profile='Bo')[0] == 403, f'Bo (Se på Fornyelsesoverblik) afvises på {path}')
    check(L.call('GET', path)[0] == 200, f'Administratoren kan læse {path}')
st, r = L.call('POST', '/api/stp/kontrol', headers=UP(), body=BLOB, profile='Bo')
check(st == 403, f'Bo kan ikke indlæse Service til produkt ({st})')
for path in ('/api/stp/gem', '/api/stp/annuller'):
    st, r = L.call('POST', path, {'token': 'x'}, profile='Bo')
    check(st == 403, f'Bo kan ikke bruge {path} ({st})')
st, r = L.call('GET', '/api/stp')
check(st == 200 and r['programs'] == [] and r['max_mb'] == 200 and r['age_limit'] == 30, 'Tom tilstand: ingen programmer; grænse 200 MB og 30 dage')
st, r = L.call('GET', '/api/find/serviceforslag?product=TEST-P1&antal=3', profile='Bo')
check(st == 200 and r['state'] == 'nofile', f'Find enhed uden fil: "nofile" ({r.get("state")})')

print('2) Upload, forhåndsvisning, annullér og gem')
st, r = L.call('POST', '/api/stp/kontrol', headers=UP('liste.csv'), body=b'a;b')
check(st == 400 and 'Vælg Ciscos fil Service til produkt som .xlsx-fil' in r['error'] and 'Intet er gemt' in r['error'], f'Ikke .xlsx ({r.get("error")})')
GPLF = open(G.write(os.path.join(TMP, 'gpl.xlsx'), [[G.item('TEST-S1', '$120')]]), 'rb').read()
st, r = L.call('POST', '/api/stp/kontrol', headers=UP('gpl.xlsx'), body=GPLF)
check(st == 400 and 'Træk den i kassen Ciscos listepriser (GPL) ovenfor' in r['error'], f'GPL-filen i kassen Service til produkt ({r.get("error")})')
st, r = L.call('POST', '/api/gpl/kontrol', headers=UP('stp.xlsx'), body=BLOB)
check(st == 400 and 'Træk den i kassen Service til produkt herunder' in r['error'], f'Service til produkt-filen i GPL-kassen ({r.get("error")})')
st, pv = L.call('POST', '/api/stp/kontrol', headers=UP(), body=BLOB)
check(st == 200 and pv['counts']['mappings'] == 2 and pv['program']['situation'] == 'first' and pv['token'], f'Forhåndsvisning ({st}, {pv.get("counts")})')
check(pv['coverage'] == {'units': 1, 'products': 1, 'before': 0, 'after': 1}, f'Dækning i forhåndsvisningen ({pv.get("coverage")})')
check('110' not in json.dumps(pv), 'Forhåndsvisningen viser ingen priser')
with sqlite3.connect(DB) as c:
    check(c.execute('SELECT COUNT(*) FROM gpl_stp_files').fetchone()[0] == 0, 'Intet gemt efter forhåndsvisningen')
st, r = L.call('POST', '/api/stp/annuller', {'token': pv['token']})
check(st == 200 and r['cancelled'], 'Annullér')
st, r = L.call('POST', '/api/stp/gem', {'token': pv['token']})
check(st == 410 and r.get('gone'), f'En annulleret forhåndsvisning kan ikke gemmes ({st})')
st, pv = L.call('POST', '/api/stp/kontrol', headers=UP(), body=BLOB)
st, r = L.call('POST', '/api/stp/gem', {'token': pv['token']})
check(st == 200 and r['ok'] and r['program'] == 'CISCO SERVICES & SUPPORT', f'Gem serviceliste ({st})')
with sqlite3.connect(DB) as c:
    ev = c.execute("SELECT actor,details FROM activity_log WHERE action='stp_file_imported'").fetchall()
check(len(ev) == 1 and ev[0][0] == 'Anna' and '110' not in ev[0][1], f'Hændelsen med personen fra login-sessionen og uden priser ({ev})')
st, s = L.call('GET', '/api/stp')
check(len(s['programs']) == 1 and s['programs'][0]['cisco_date'] == '2026-11-26' and s['history'][0]['active'] and s['coverage']['before'] == 1,
      'Indlæste programmer, historik og dækning')
check('110' not in json.dumps(s), 'Kassens status har ingen priser')
check(L.call('GET', '/api/stp/fremdrift')[1] == {}, 'Ingen fremdrift, når intet kører')
st, pv = L.call('POST', '/api/stp/kontrol', headers=UP(), body=BLOB)
check(pv['program']['situation'] == 'same', 'Samme fil igen: situationen "same"')
st, r = L.call('POST', '/api/stp/gem', {'token': pv['token']})
check(st == 200 and r['unchanged'] and r['changes'] == 0, 'Samme fil gemt alligevel: 0 ændringer')
st, r = L.call('POST', '/api/stp/eksport', {})
check(st == 404, f'Intet Excel-udtræk for Service til produkt ({st})')

print('2b) Ekstra led i adressen (review AFL-359-2): rettighedskontrollen gælder netop den adresse, der udføres')
FILE2 = S.write(os.path.join(TMP, 'css2.xlsx'), [[S.m('TEST-P1', 'TEST-S9', 'Basis', '$90')]], program='TEST PROGRAM AFL')
BLOB2 = open(FILE2, 'rb').read()
st, pv2 = L.call('POST', '/api/stp/kontrol', headers=UP(), body=BLOB2)
check(st == 200 and pv2['program']['situation'] == 'new', f'Administratorens forhåndsvisning af et nyt program ({st})')
st, gpv = L.call('POST', '/api/gpl/kontrol', headers=UP('gpl.xlsx'), body=GPLF)
check(st == 200 and gpv.get('token'), f'Administratorens forhåndsvisning af en GPL-liste ({st})')
def counts():
    with sqlite3.connect(DB) as c:
        return (c.execute('SELECT COUNT(*) FROM gpl_stp_files').fetchone()[0], c.execute('SELECT COUNT(*) FROM gpl_stp_programs').fetchone()[0],
                c.execute('SELECT COUNT(*) FROM gpl_lists').fetchone()[0],
                c.execute("SELECT COUNT(*) FROM activity_log WHERE action IN ('export','stp_file_imported','gpl_list_imported')").fetchone()[0])
before = counts()
EXTRA = [('/api/stp/extra/gem', {'token': pv2['token']}), ('/api/stp/extra/annuller', {'token': pv2['token']}),
         ('/api/stp/x/y/gem', {'token': pv2['token']}), ('/api/stp/gem/', {'token': pv2['token']}),
         ('/api/gpl/extra/eksport', {}), ('/api/gpl/extra/gem', {'token': gpv['token']}), ('/api/gpl/extra/annuller', {'token': gpv['token']}),
         ('/api/gpl/eksport/', {}), ('/api/stp/extra/eksport', {})]
for path, body in EXTRA:
    st, r = L.call('POST', path, body, profile='Bo')
    check(st == 403 and r.get('forbidden'), f'Bo (ikke administrator) får 403 på {path} ({st})')
for path in ('/api/stp/extra/kontrol', '/api/gpl/extra/kontrol'):
    st, r = L.call('POST', path, headers=UP(), body=BLOB2, profile='Bo')
    check(st == 403 and r.get('forbidden'), f'Bo får 403 på upload til {path} ({st})')
check(counts() == before, f'Intet er gemt, eksporteret eller logget efter forsøgene ({before} → {counts()})')
check(L.call('GET', '/api/stp/fremdrift')[1] == {}, 'Ingen upload er startet af forsøgene')
for path, body in EXTRA:
    st, r = L.call('POST', path, body)
    check(st == 404, f'Også for administratoren er {path} en ukendt adresse (404, intet udføres) ({st})')
st, r = L.call('POST', '/api/stp/extra/kontrol', headers=UP(), body=BLOB2)
check(st == 404, f'Administratoren: upload til /api/stp/extra/kontrol = 404 ({st})')
check(counts() == before, 'Stadig intet gemt, eksporteret eller logget')
st, r = L.call('POST', '/api/stp/annuller', {'token': pv2['token']})
check(st == 200 and r.get('cancelled'), 'Forhåndsvisningen fandtes stadig (ingen af forsøgene annullerede den) og annulleres nu ad den rigtige adresse')
st, r = L.call('POST', '/api/gpl/annuller', {'token': gpv['token']})
check(st == 200 and r.get('cancelled'), 'GPL-forhåndsvisningen fandtes stadig og annulleres nu ad den rigtige adresse')

print('3) Serviceforslag i Find enhed (K5, K7)')
st, fr = L.call('GET', '/api/find?q=FHTTPSTP1', profile='Dorthe')
u = [x for x in fr.get('ccwr', []) if x['category'] == 'uncovered']
check(st == 200 and u and u[0]['stp']['count'] == 2 and u[0]['quantity'] == '3', f'Find enhed: 2 forslag og antal 3 på rækken ({u[0].get("stp") if u else None})')
st, r = L.call('GET', '/api/find/serviceforslag?product=TEST-P1&antal=3', profile='Bo')
x = {row['sku']: row for row in r['rows']}
check(st == 200 and x['TEST-S1']['unit'] == '110' and x['TEST-S1']['text'] == 'Pris fra Service til produkt' and x['TEST-S1']['total'] == '330',
      f'Bo (Se på Fornyelsesoverblik) ser 110 USD fra Service til produkt og 330 for 3 enheder ({x.get("TEST-S1")})')
check(x['TEST-S2']['unit'] is None and x['TEST-S2']['text'] == 'Pris ikke oplyst af Cisco', 'N/A = "Pris ikke oplyst af Cisco"')
st, r = L.call('GET', '/api/find/serviceforslag?product=TEST-P1&antal=3&_gpl=1&prices=1', profile='Dorthe')
blob = json.dumps(r)
check(st == 200 and len(r['rows']) == 2 and '110' not in blob and 'Pris fra' not in blob and 'unit' not in blob,
      'Dorthe (uden Se på Fornyelsesoverblik): SKU og niveau, men ingen priser i svaret – heller ikke med ekstra felter i adressen')
st, gp = L.call('POST', '/api/gpl/kontrol', headers=UP('gpl.xlsx'), body=GPLF)
st, r = L.call('POST', '/api/gpl/gem', {'token': gp['token']})
check(st == 200, 'GPL-liste med TEST-S1 = 120 gemt (TEST-S1 er i brug som forslag, punkt 1)')
st, r = L.call('GET', '/api/find/serviceforslag?product=TEST-P1&antal=3', profile='Bo')
x = {row['sku']: row for row in r['rows']}
check(x['TEST-S1']['unit'] == '120' and x['TEST-S1']['src'] == 'gpl' and x['TEST-S1']['text'] == '' and r['gpl']['has'],
      f'Med GPL: 120 USD fra GPL uden ekstra tekst ({x.get("TEST-S1")})')

print('4) "Se som …" og intet til kunder')
st, js = L.call('POST', '/api/auth/view-as', {'employee_id': EMP['Bo']})
for path in ('/api/stp/kontrol', '/api/stp/gem', '/api/stp/annuller', '/api/stp/extra/gem', '/api/gpl/extra/eksport'):
    st, r = L.call('POST', path, {})
    check(st == 403 and r.get('read_only'), f'Under "Se som Bo" afvises {path} ({st})')
check(L.call('GET', '/api/stp')[0] == 403, 'Under "Se som Bo" vises kassens oplysninger ikke')
L.call('POST', '/api/auth/view-as/stop')
check(L.call('GET', '/api/stp')[0] == 200, 'Efter "Se som …" igen administrator')
st, blob = L.fetch('GET', '/api/renewal/export?tab=all&view=all&declined=show', profile='Bo')
xt = ' '.join(str(v) for ws in openpyxl.load_workbook(io.BytesIO(blob)) for r in ws.iter_rows(values_only=True) for v in r if v is not None)
check(st == 200 and 'TEST-S1' not in xt and 'Pris fra Service til produkt' not in xt, 'Fornyelsesoverblikkets Excel-eksport har ingen serviceforslag')
# Udækkede enheder har ingen Excel-eksport; forslagene findes kun i /api/find/serviceforslag (Find enhed)

import shutil
shutil.rmtree(TMP, ignore_errors=True)
print()
print('RESULTAT:', 'ALT OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
