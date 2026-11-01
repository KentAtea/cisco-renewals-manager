"""#66: QS-import gennem det eksisterende PMC-felt – rettigheder på serveren, genkendelse, forhåndsvisning, bekræftelse,
backup, forældet forhåndsvisning (409), oversigten "Kun i QS – ikke afstemt" og QS-oplysninger i linjens historik.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE OMEGA, Anna = administrator, Bo = Renewal, Carl = EA). Kør fra repo-roden: python tests/qs_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import sys, os, io, json, re, datetime, urllib.request, urllib.parse, glob
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
from playwright.sync_api import sync_playwright
import qs

B = 'http://127.0.0.1:8765'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
op = crm_login.opener()
TOKEN = re.search(r"const T='([^']+)'", op.open(B + '/').read().decode()).group(1)
def call(method, path, data=None, profile='', raw=None, headers=None):
    h = {'X-CRM-Token': TOKEN, **(headers or {})}
    if profile: h['X-CRM-Profile'] = urllib.parse.quote(profile)
    body = raw if raw is not None else (json.dumps(data).encode() if data is not None else None)
    req = urllib.request.Request(B + path, data=body, headers=h, method=method)
    try:
        with op.open(req, timeout=300) as r: return r.status, json.loads(r.read())
    except urllib.error.HTTPError as e: return e.code, json.loads(e.read() or b'{}')
ADMIN, REN, EA = 'Anna', 'Bo', 'Carl'
T = datetime.date.today()
INST = lambda n: str(660100 + n)
END = {n: T + datetime.timedelta(days=50 + n) for n in range(1, 6)}

def xlsx(sheet, headers, rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet(sheet); ws.write_row(0, 0, headers)
    for i, r in enumerate(rows):
        for j, h in enumerate(headers):
            v = r.get(h, '')
            ws.write_number(1 + i, j, v) if isinstance(v, (int, float)) else ws.write_string(1 + i, j, str(v))
    wb.close(); return b.getvalue()
QS_H = list(qs.HEADERS.values())
def xd(d): return (d - datetime.date(1899, 12, 30)).days
def line(n, **kw):
    d = {'TableName': 'Service', '[D Item Name]': 'C9300-24P', 'SerieNummer': 'FOCU%04d' % n, 'InstansId': INST(n), 'D Service Level': 'SNT',
         '[D Item End Date]': xd(END[n]) if n in END else xd(T), 'Debitor Navn': 'TESTKUNDE OMEGA A/S', 'Service Ansvarlig': 'Bo', 'KAM': 'Carl',
         'Servicetilstand': 'Tilvalgt', '[Adjusted Opportunity]': 100 * n}
    d.update(kw); return d

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'reset': True}, ADMIN)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(range(1, 5)):
    row = {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '7%07d' % n, 'Status': 'ACTIVE', 'End Date': END[n].strftime('%d-%b-%Y'),
           'PAK/Serial Number': 'FOCU%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
           'End Customer ID': '996', 'End Customer Name': 'TESTKUNDE OMEGA A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
    ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
wb.close()
st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
st2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'}, ADMIN)
check(st == 200 and st2 == 200, f'CCW-R-eksport indlæst ({st}/{st2})')
PMC = xlsx('Data', QS_H + ['Kommentar', 'Status på kunden'], [line(n, **{'Status på kunden': 'Booket' if n == 2 else ''}) for n in (1, 2, 3)])
st, r = call('POST', '/api/pmc/import', raw=PMC, profile=ADMIN, headers={'X-Filename': 'PMC%20test.xlsx'})
check(st == 200 and r.get('count') == 3 and r.get('kind') is None, f'PMC-arket (fanen Data med Kommentar/Status på kunden) importeres som hidtil ({st})')
pmc_imp = call('GET', '/api/pmc', profile=ADMIN)[1].get('import')
QS1 = xlsx('Sheet1', QS_H, [line(1, **{'Service Ansvarlig': 'Anna', 'Tilbuds nr.': 'T-501'}), line(2), line(3, Servicetilstand='Fravalgt'),
                            line(4, **{'Service Ansvarlig': 'Anna'}), line(9, InstansId='999999911', SerieNummer='FOCUNEW')])
os.makedirs('shots', exist_ok=True); os.makedirs('tdb', exist_ok=True); F = os.path.abspath('tdb/QS_test_UI.xlsx'); open(F, 'wb').write(QS1)

print('1) Rettigheder på serveren:')
st, x = call('POST', '/api/pmc/import', raw=QS1, profile=EA, headers={'X-Filename': 'QS.xlsx'})
check(st == 403, f'QS-forhåndsvisning uden administratorret: afvist ({st})')
st, x = call('POST', '/api/qs/confirm', {'token': 'x'}, EA)
check(st == 403, f'QS-bekræftelse uden administratorret: afvist ({st})')
st, x = call('GET', '/api/qs/overview', profile=EA)
check(st == 403, f'QS-oversigt uden se-ret til Fornyelsesoverblikket: afvist ({st})')
st, x = call('GET', '/api/qs/overview', profile=REN)
check(st == 200 and x.get('import') is None, 'Renewal-profil kan se QS-oversigten (tom endnu)')

print('2) Forældet forhåndsvisning via serveren (409):')
st, p1 = call('POST', '/api/pmc/import', raw=QS1, profile=ADMIN, headers={'X-Filename': 'QS.xlsx'})
check(st == 200 and p1.get('kind') == 'qs' and p1.get('token'), 'QS-filen i PMC-feltet giver en forhåndsvisning')
st, r = call('GET', '/api/pmc', profile=ADMIN)
check(r.get('import') == pmc_imp and r['import']['row_count'] == 3, 'PMC-snapshottet er uændret efter QS-forhåndsvisningen')
call('POST', '/api/pmc/import', raw=PMC, profile=ADMIN, headers={'X-Filename': 'PMC%20test.xlsx'})
st, x = call('POST', '/api/qs/confirm', {'token': p1['token']}, ADMIN)
check(st == 409 and x.get('stale'), f'Bekræftelse efter nyt PMC-ark: 409 forældet ({st})')
st, x = call('GET', '/api/qs/overview', profile=ADMIN)
check(x.get('import') is None, 'Intet QS-data er gemt')

with sync_playwright() as p:
    br = p.chromium.launch(); pg = crm_login.browser_page(br, viewport={'width': 1500, 'height': 1000})
    errs = []; dialogs = []
    pg.on('pageerror', lambda e: errs.append(str(e))); pg.on('dialog', lambda d: (dialogs.append(d.message), d.accept()))
    pg.goto(B); pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(ADMIN)})"); pg.reload(); pg.wait_for_timeout(1300)
    pg.click('a.nav-item[href="#settingsPanel"]'); pg.click('#settingsTabs [data-tab="data"]'); pg.wait_for_timeout(500)
    print('3) Brugerfladen – samme felt, forhåndsvisning, bekræft:')
    check('PMC-arket eller QS-filen' in pg.inner_text('#pmcDrop'), 'Feltet hedder nu "PMC-arket eller QS-filen"')
    check('Ingen QS-fil indlæst' in pg.inner_text('#qsSummary'), 'QS-blokken viser, at der ikke er indlæst en QS-fil')
    pg.set_input_files('#pmcFile', F); pg.wait_for_selector('#qsPreviewBox', timeout=30000)
    prev = pg.inner_text('#qsPreviewBox')
    check(any('QS-fil' in d for d in dialogs), 'Bekræftelsen før indlæsning nævner, at en QS-fil kun vises som forhåndsvisning')
    check('Kun i QS – ikke afstemt' in prev and 'Sikkert matchet med Cisco' in prev and 'Serviceansvarlig ændres' in prev, 'Forhåndsvisningen viser tilstande og virkninger')
    check('Servicetilstand: uenighed med PMC-arket (PMC gælder)' in prev, 'Servicetilstand-konflikten vises (linje 3: QS Fravalgt, PMC Tilvalgt)')
    check('erstatter ikke PMC-arket' in prev, 'Det står tydeligt, at QS ikke erstatter PMC-arket')
    pg.locator('#qsPreviewBox tr[data-qs-ex="selection_conflicts"] summary').click(); pg.wait_for_timeout(200)
    check('PMC gælder' in pg.inner_text('#qsPreviewBox tr[data-qs-ex="selection_conflicts"]'), 'Eksemplet viser begge værdier og at PMC gælder')
    bx = pg.locator('#qsPreviewBox').bounding_box(); nb_ = pg.locator('#qsPreviewBox tr[data-qs-count="rows"] td').nth(1).bounding_box()
    check(nb_['x'] + nb_['width'] <= bx['x'] + bx['width'] + 1, 'Tallene står inden for forhåndsvisningen, også når eksempler er foldet ud')
    pg.screenshot(path='shots/qs_preview.png', full_page=False)
    # Gennemgang af PR #71: robust over for grænsen på 30 sikkerhedskopier (BACKUP_KEEP) og genbrug af filnavn i samme
    # sekund – der tælles ikke filer. I stedet: en manuel sikkerhedskopi skrevet EFTER klikket, som er en gyldig database
    # og har indholdet fra FØR gemningen (ingen QS-linjer endnu).
    import time, sqlite3 as _sq
    t_click = time.time() - 1
    pg.click('#qsConfirm'); pg.wait_for_function("document.getElementById('settingsPmcStatus').textContent.includes('QS-data gemt')", timeout=30000)
    check('QS-data gemt' in pg.inner_text('#settingsPmcStatus'), 'Bekræft gemmer QS-data')
    fresh_bk = [f for f in glob.glob('backups/renewals_*_manuel.db') if os.path.getmtime(f) >= t_click]
    bk_ok = False
    if fresh_bk:
        newest = max(fresh_bk, key=os.path.getmtime)
        with _sq.connect(f'file:{os.path.abspath(newest)}?mode=ro', uri=True) as bc:
            valid = bc.execute('PRAGMA integrity_check').fetchone()[0] == 'ok'
            try: in_bk = bc.execute('SELECT COUNT(*) FROM qs_lines').fetchone()[0]
            except _sq.OperationalError: in_bk = 0
        with _sq.connect(f'file:{os.path.abspath("renewals.db")}?mode=ro', uri=True) as wc:
            in_db = wc.execute('SELECT COUNT(*) FROM qs_lines').fetchone()[0]
        bk_ok = valid and in_bk == 0 and in_db > 0
    check(bk_ok, f'Der er lavet en gyldig sikkerhedskopi lige før gemning – uden QS-linjerne, som nu er i databasen ({len(fresh_bk)} ny(e))')
    pg.wait_for_timeout(600)
    # #214 (ejerens valg "én QS-liste"): boksen viser links med antal, som åbner QS-listen under Fornyelsesoverblik
    check('Seneste QS-fil' in pg.inner_text('#qsSummary') and 'Kun i QS · 1' in pg.inner_text('#qsLinks'),
          'Oversigten viser seneste QS-fil og linket "Kun i QS" med antal')
    pg.click('#qsLinks [data-qs-match="unmatched"]'); pg.wait_for_function("document.querySelector('#qsRows') && document.querySelector('#qsRows').innerText.includes('999999911')", timeout=15000)
    check('Kun i QS' in pg.inner_text('#qsRows'), 'Linket åbner QS-listen med linjen "Kun i QS"')
    pg.click('a.nav-item[href="#settingsPanel"]'); pg.click('#settingsTabs [data-tab="data"]'); pg.wait_for_timeout(500)
    pg.click('#qsLinks [data-qs-match="conflict"]'); pg.wait_for_function("document.querySelector('#qsRows').innerText.includes('PMC-arket gælder')", timeout=15000)
    t = pg.inner_text('#qsRows')
    check(INST(3) in t and 'PMC-arket gælder' in t and 'Fravalgt' in t and 'Tilvalgt' in t, 'Servicetilstand-uenighed vises med begge værdier og datoer')
    pg.screenshot(path='shots/qs_overview.png', full_page=False)
    st, r = call('GET', '/api/pmc', profile=ADMIN)
    check(r.get('import', {}).get('row_count') == 3, 'PMC-snapshottet er stadig PMC-arket (3 linjer)')
    O = {r['instance']: r for r in call('GET', '/api/renewal?' + urllib.parse.urlencode({'q': 'TESTKUNDE OMEGA'}), profile=REN)[1]['rows']}
    check(O[INST(1)]['owner'] == 'Anna' and O[INST(1)]['owner_src'] == 'QS', 'Fornyelsesoverblikket: linje 1 har serviceansvarlig fra QS')
    check(O[INST(2)]['customer_status'] == 'Booket' and O[INST(3)]['nav'] == 'Tilvalgt', 'Booket og PMC-arkets Servicetilstand er uændrede')
    check('999999911' not in O, 'Linjen "Kun i QS" er ikke i Fornyelsesoverblikket')
    st, ds = call('GET', '/api/datasources', profile=ADMIN)
    check(any(s['source'].startswith('QS-fil') and s['imported'] for s in ds['sources']) and any(s['source'].startswith('PMC') for s in ds['sources']),
          'Datakilder viser PMC-arket og QS-filen hver for sig')
    print('4) QS-oplysninger i linjens historik:')
    ident = O[INST(1)]['ident']
    pg.evaluate("k=>{const a=document.createElement('a');a.dataset.histType='line';a.dataset.histKey=k;a.dataset.histTitle='Linje 1';a.textContent='x';document.body.append(a);a.click();a.remove()}", ident)
    pg.wait_for_selector('#histQs', timeout=15000)
    h = pg.inner_text('#histQs')
    check('Anna' in h and 'T-501' in h and 'kun reference' in h, 'Historikken viser QS-ansvarlig og QS-tilbudsnr. (kun reference)')
    pg.screenshot(path='shots/qs_history.png', full_page=False)
    check(not errs, 'Ingen JavaScript-fejl: ' + '; '.join(errs[:3]))
    br.close()
print('\n' + ('ALLE QS-UI-TESTS OK' if not fails else f'{len(fails)} FEJL'))
sys.exit(1 if fails else 0)
