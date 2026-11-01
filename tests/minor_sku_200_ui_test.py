"""#200 (v1.44.1): CCW-R-forhåndsvisningen viser minor-linjer uden Service SKU (Services) – antal pr. valg af Line Category,
allerede gemte der slettes, og gemte linjer med brugerdata, der beholdes. Intet ændres før Bekræft; sikkerhedskopi før
sletningen; resultatet efter Bekræft. Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database).
Kun opdigtede data (TESTKUNDE DELTA, Anna = administrator). Kør fra repo-roden: python tests/minor_sku_200_ui_test.py"""
import crm_login
import sys, os, io, json, re, glob, time, sqlite3, datetime, urllib.request, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
from playwright.sync_api import sync_playwright

B = 'http://127.0.0.1:8765'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
op = crm_login.opener()
TOKEN = re.search(r"const T='([^']+)'", op.open(B + '/').read().decode()).group(1)
def call(method, path, data=None, raw=None, headers=None):
    h = {'X-CRM-Token': TOKEN, **(headers or {})}
    body = raw if raw is not None else (json.dumps(data).encode() if data is not None else None)
    req = urllib.request.Request(B + path, data=body, headers=h, method=method)
    try:
        with op.open(req, timeout=300) as r: return r.status, json.loads(r.read())
    except urllib.error.HTTPError as e: return e.code, json.loads(e.read() or b'{}')
ADMIN = 'Anna'
T = datetime.date.today()
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def d(days): return (T + datetime.timedelta(days=days)).strftime('%d-%b-%Y')
def major(i):
    return {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '7300%03d' % i, 'Status': 'ACTIVE', 'End Date': d(90),
            'PAK/Serial Number': 'FOCD%04d' % i, 'Instance Number': str(300000 + i), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
            'End Customer ID': '301', 'End Customer Name': 'TESTKUNDE DELTA A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
def minor(i, sku=''):
    return {'Product /Offer Name': 'CAB-D%03d' % i, 'Subscription ID/Contract Number': '', 'Status': 'ACTIVE', 'End Date': d(90),
            'PAK/Serial Number': 'MIND%04d' % i, 'Instance Number': str(310000 + i), 'Service SKU': sku, 'End Customer ID': '301',
            'End Customer Name': 'TESTKUNDE DELTA A/S', 'Item Type': 'CABLE', 'Major/Minor': 'Minor', 'Parent Instance Number': '300001', 'Quantity': '1'}
def xlsx(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for n, r in enumerate(rows): ws.write_row(5 + n, 0, [r.get(h, '') for h in HDR])
    wb.close(); return b.getvalue()
def db(sql, *a):
    with sqlite3.connect('renewals.db') as c: return c.execute(sql, a).fetchall()

print('0) Opdigtede data: 4 gemte minor-linjer uden Service SKU (som fra en ældre version), én med en kommentar:')
st, pv = call('POST', '/api/ccwr/preview', raw=xlsx([major(1)] + [minor(i, 'CON-OLD') for i in range(1, 5)]), headers={'X-Filename': 'svc_old.xlsx'})
st2, cf = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc_old.xlsx', 'force_category': 'service'})
check(st == 200 and st2 == 200 and cf.get('rows') == 5, f'Første CCW-R-eksport indlæst ({st}/{st2})')
db("UPDATE ccwr_lines SET service_sku='' WHERE instance BETWEEN '310001' AND '310004'")
db("INSERT INTO renewal_edits(ident,customer_status,comment,changed) VALUES('I:310001','','Ring til kunden','x')")
FILE = 'tdb/svc_200.xlsx'
os.makedirs('tdb', exist_ok=True)
open(FILE, 'wb').write(xlsx([major(1), major(2), minor(5, 'CON-SNT-INCL'), minor(6), minor(7)]))

with sync_playwright() as p:
    br = p.chromium.launch(); pg = crm_login.browser_page(br, viewport={'width': 1500, 'height': 1000})
    errs = []; dialogs = []
    pg.on('pageerror', lambda e: errs.append(str(e))); pg.on('dialog', lambda dl: (dialogs.append(dl.message), dl.accept()))
    pg.goto(B); pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(ADMIN)})"); pg.reload(); pg.wait_for_timeout(1300)
    pg.click('a.nav-item[href="#settingsPanel"]'); pg.click('#settingsTabs [data-tab="data"]'); pg.wait_for_timeout(500)

    print('1) Forhåndsvisning:')
    pg.set_input_files('#ccwrFile', FILE); pg.wait_for_selector('#ccwrConfirm', timeout=30000)
    pg.check('input[name="ccwrCat"][value="service"]'); pg.wait_for_timeout(150)
    txt = pg.inner_text('#ccwrMinor')
    check('Minor-linjer uden Service SKU' in txt and '2 i filen frasorteres' in txt and '3 allerede gemte slettes' in txt and 'sikkerhedskopi' in txt,
          f'Services: antal frasorteres og allerede gemte, der slettes ({txt!r})')
    check(pg.inner_text('#ccwrConfirm') == 'Importér 3 linjer', f"Knappen viser antal, der indlæses ({pg.inner_text('#ccwrConfirm')!r})")
    summ = pg.locator('#ccwrMinor details summary')
    check(summ.count() == 1 and '1 gemte minor-linjer' in summ.inner_text(), 'Beskyttede linjer vises særskilt')
    summ.click(); pg.wait_for_timeout(150)
    row = pg.inner_text('#ccwrMinor details tbody')
    check('310001' in row and 'Status/kommentar' in row and 'TESTKUNDE DELTA' in row, f'Den beskyttede linje vises med årsag ({row!r})')
    pg.check('input[name="ccwrCat"][value="license"]'); pg.wait_for_timeout(150)
    check(pg.inner_text('#ccwrMinor').strip() == '' and pg.inner_text('#ccwrConfirm') == 'Importér 5 linjer', 'Term Software: intet frasorteres eller slettes')
    pg.check('input[name="ccwrCat"][value="service"]'); pg.wait_for_timeout(150)
    check(db("SELECT COUNT(*) FROM ccwr_lines WHERE instance BETWEEN '310001' AND '310004'")[0][0] == 4, 'Forhåndsvisningen har ikke slettet noget')
    pg.screenshot(path='shots/minor_sku_200_preview.png', full_page=False)

    print('2) Bekræft:')
    t_click = time.time() - 1
    pg.click('#ccwrConfirm'); pg.wait_for_function("document.getElementById('ccwrStatus').textContent.includes('Importeret')", timeout=30000)
    stt = pg.inner_text('#ccwrStatus')
    check('Minor-linjer uden Service SKU: 2 frasorteret, 3 slettet, 1 beholdt (brugerdata)' in stt, f'Resultatet vises ({stt!r})')
    left = {r[0] for r in db("SELECT instance FROM ccwr_lines WHERE category='service'")}
    check('310001' in left and not {'310002', '310003', '310004', '310006', '310007'} & left and {'300001', '300002', '310005'} <= left,
          'Kun nul-linjer uden brugerdata er væk; resten er indlæst')
    bk = [f for f in glob.glob('backups/renewals_*_manuel.db') if os.path.getmtime(f) >= t_click]
    ok = False
    for f in bk:
        try:
            with sqlite3.connect(f) as c:
                ok = ok or c.execute("SELECT COUNT(*) FROM ccwr_lines WHERE instance BETWEEN '310002' AND '310004'").fetchone()[0] == 3
        except sqlite3.Error:
            pass
    check(ok, 'Sikkerhedskopien er taget FØR sletningen (indeholder de slettede linjer)')
    ev = db("SELECT details,customer FROM activity_log WHERE action='ccwr_minor_purged'")
    check(len(ev) == 1 and json.loads(ev[0][0]) == {'frasorteret': 2, 'slettet': 3, 'beskyttet': 1} and not ev[0][1],
          f'Én hændelse i aktivitetsloggen med antal og uden kundedata ({ev})')
    pg.screenshot(path='shots/minor_sku_200_done.png', full_page=False)

    print('3) 375 px:')
    pg.set_viewport_size({'width': 375, 'height': 800})
    pg.set_input_files('#ccwrFile', FILE); pg.wait_for_selector('#ccwrConfirm', timeout=30000)
    pg.check('input[name="ccwrCat"][value="service"]'); pg.wait_for_timeout(150)
    sw = pg.evaluate('document.documentElement.scrollWidth')
    check(sw <= 376 and '2 i filen frasorteres' in pg.inner_text('#ccwrMinor'), f'375 px: linjen vises uden vandret rulning ({sw})')
    pg.click('#ccwrCancel'); pg.wait_for_timeout(400)
    check(not errs, f'Ingen JavaScript-fejl ({errs[:3]})')
    br.close()

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
