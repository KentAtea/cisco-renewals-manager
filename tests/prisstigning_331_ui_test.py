"""#331 (v1.62.3): "Se alle" på kortet Cisco-prisstigning og Excel-knappen ved prisfilen i brugerfladen.
Kortet: "Top 5 af 7" + "Se alle (7)" viser alle 7 i valgt sortering, sorteringsskift beholder den udfoldede liste, Fold sammen, Mine tal kun
egne kunder (≤ 5 = ingen knap), klik på en kunde i den fulde liste åbner "Grundlaget for <kunde>", tastatur (aria-expanded, fokus), 375 px.
Excel-knappen: kun for administratoren ved prisfilen med valget Teamets tal / Kun mine kunder, slået fra uden prisliste ("Indlæs Ciscos
prisliste først"), download med filnavn uden kundenavne, den ændrede hjælpetekst; 403 for en medarbejder uden administrator; hændelsen
export uden kundedata. Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE … A/S, opdigtede SKU'er og priser; Anna = administrator, Bo). Kør fra repo-roden: python tests/prisstigning_331_ui_test.py"""
import crm_login   # #183: testene logger ind som de opdigtede brugere
import sys, os, io, json, re, sqlite3, datetime, urllib.request, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import recon   # #336: standardperioden (i dag + 6 måneder)
from playwright.sync_api import sync_playwright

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
ADMIN, BO = 'Anna', 'Bo'
if call('GET', '/api/renewal?view=all', profile=ADMIN)[1].get('total'):
    sys.exit('Testen kræver en tom database (start serveren i en mappe uden renewals.db).')
T = datetime.date.today()
D = lambda n: T + datetime.timedelta(days=n)
EFF = D(30)
dk = lambda d: d.strftime('%d-%m-%Y')
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
K = lambda s: 'TESTKUNDE %s 331 UI A/S' % s
# kunde, SKU, antal, udløb om dage. 7 kunder med stigning (5 vises, "Se alle (7)").
SVC = [(K('A'), 'CON-E-A', 1, 20), (K('B'), 'CON-E-B', 1, 25), (K('C'), 'CON-E-C', 4, 30), (K('D'), 'CON-E-A', 2, 35), (K('E'), 'CON-E-B', 3, 40),
       (K('F'), 'CON-E-C', 1, 45), (K('G'), 'CON-E-A', 5, 50)]
PRICES = [('CON-E-A', 100, 125), ('CON-E-B', 1000, 1100), ('CON-E-C', 10, 12)]


def book(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, r in enumerate(rows):
        ws.write_row(5 + i, 0, [str(r.get(h, '')) for h in HDR])
    wb.close(); return b.getvalue()


def pricefile(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True})
    ws = wb.add_worksheet('Services'); ws.write_row(0, 0, ['Published'])
    ws.write_row(1, 0, [' Service SKU', ' EMEA Current GPL', ' EMEA Future GPL '])
    for i, r in enumerate(rows):
        ws.write_row(2 + i, 0, list(r))
    wb.close(); return b.getvalue()


print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
stc, _ = call('POST', '/api/users/access', {'id': emps[BO], 'teams': ['renewal'], 'is_admin': False, 'perms': {'home': 'view', 'renewal': 'view'}}, ADMIN)
rows = [{'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '83310%02d' % i, 'Status': 'ACTIVE', 'End Date': D(d).strftime('%d-%b-%Y'),
         'Start Date': D(d - 364).strftime('%d-%b-%Y'), 'PAK/Serial Number': 'FEUI%04d' % i, 'Instance Number': str(8331000 + i), 'Service SKU': sku,
         'Service Level/Offer Type': 'SNT', 'End Customer ID': str(83310 + i), 'End Customer Name': cust, 'Item Type': 'CHASSIS', 'Major/Minor': 'Major',
         'Quantity': str(q)} for i, (cust, sku, q, d) in enumerate(SVC)]
s1, pv = call('POST', '/api/ccwr/preview', raw=book(rows), profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
s2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'}, ADMIN)
own = []
for cid in ('83310', '83311'):   # Anna er ansvarlig for kunde A og B (Mine tal = 2 kunder)
    st, pl = call('POST', '/api/renewal/owner/preview', {'customer_id': cid, 'action': 'set', 'owner': ADMIN}, ADMIN)
    st2, _ = call('POST', '/api/renewal/owner/save', {'customer_id': cid, 'action': 'set', 'owner': ADMIN, 'key_check': pl.get('key_check')}, ADMIN)
    own += [st, st2]
check((s1, s2, stc) == (200, 200, 200) and set(own) == {200}, f'CCW-R Services indlæst og Anna ansvarlig for 2 kunder ({s1}, {s2}, {stc}, {own})')
PF = pricefile(PRICES)

print('1) Rettigheder:')
st, _ = call('POST', '/api/prisliste/eksport', {'scope': 'team'}, BO)
check(st == 403, f'Bo (Se på Fornyelsesoverblik, ikke administrator) får 403 på eksporten ({st})')
st, r0 = call('POST', '/api/prisliste/eksport', {'scope': 'team'}, ADMIN)
check(st == 400 and r0.get('error') == 'Indlæs Ciscos prisliste først.', f'Uden prisliste: 400 med forklaringen ({st}, {r0})')
s, pr = call('POST', '/api/prisliste/kontrol', raw=PF, profile=ADMIN, headers={'X-Price-Effective': dk(EFF)})
s2, _ = call('POST', '/api/prisliste/gem', raw=PF, profile=ADMIN, headers={'X-Price-Effective': dk(EFF), 'X-Price-Check': pr.get('token', ''), 'X-Filename': 'pris.xlsx'})
check((s, s2) == (200, 200), f'Prislisten gemt ({s}, {s2})')
H = call('GET', '/api/home?' + urllib.parse.urlencode({'me': '', 'focus': ''}), profile=BO)[1]
check((H.get('pricerise') or {}).get('total') == 7 and len(H['pricerise']['order']['total']) == 7, 'Bo (Se på Fornyelsesoverblik) får alle 7 kunder til "Se alle"')

with sync_playwright() as p:
    br = p.chromium.launch()
    ctx = crm_login.browser_context(br, viewport={'width': 1400, 'height': 900}, accept_downloads=True)
    ctx.add_init_script("if(!sessionStorage.getItem('t')){sessionStorage.setItem('t','1');localStorage.setItem('crm_me',%s);localStorage.setItem('crm_home_scope','team')}" % json.dumps(ADMIN))
    pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    def go_home():
        crm_login.nav(pg, '#homePanel'); pg.wait_for_function("document.querySelector('#homePriceCard') && !document.querySelector('#homePriceCard').hidden && document.querySelector('#homePriceBody').innerHTML.trim()", timeout=30000); pg.wait_for_timeout(400)
    names = lambda: pg.eval_on_selector_all('#homePriceBody .pr329-cust', 'x=>x.map(e=>e.textContent)')
    pg.goto(B + '/#homePanel'); pg.wait_for_timeout(800); go_home()

    print('2) Se alle på kortet:')
    btn = '[data-pr-all]'
    check(len(names()) == 5 and pg.inner_text(btn).startswith('Se alle (7)') and pg.get_attribute(btn, 'aria-expanded') == 'false'
          and 'Top 5 af 7' in pg.inner_text('#homePriceBody'), 'Top 5 af 7 og knappen "Se alle (7)"')
    top5 = names()
    pg.focus(btn); pg.keyboard.press('Enter'); pg.wait_for_timeout(200)
    check(len(names()) == 7 and names()[:5] == top5 and pg.get_attribute(btn, 'aria-expanded') == 'true' and 'Fold sammen' in pg.inner_text(btn)
          and pg.evaluate("document.activeElement.hasAttribute('data-pr-all')") and 'Alle 7' in pg.inner_text('#homePriceBody'),
          'Tastatur: Se alle viser alle 7 i samme sortering; fokus bliver på knappen')
    check(not re.search(r'\b(125|1\.100|1100|USD|DKK|kr\.)\b', pg.inner_text('#homePriceBody')), 'Ingen beløb eller priser i den fulde liste')
    pg.click('#homePriceSort [data-pr-sort="units"]'); pg.wait_for_timeout(200)
    check(len(names()) == 7 and names()[:2] == [K('G'), K('C')], f'Sorteringsskift beholder den udfoldede liste ({names()[:2]})')
    last = pg.locator('#homePriceBody .pr329-cust').nth(6)
    nm = last.inner_text(); last.click(); pg.wait_for_selector('#prBasisDlg[open] table', timeout=30000)
    check(pg.inner_text('#prBasisTitle') == 'Grundlaget for ' + nm, 'Klik på en kunde i den fulde liste åbner "Grundlaget for <kunde>"')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(300)
    pg.click(btn); pg.wait_for_timeout(200)
    check(len(names()) == 5 and pg.get_attribute(btn, 'aria-expanded') == 'false', 'Fold sammen viser top 5 igen')
    pg.set_viewport_size({'width': 375, 'height': 800}); pg.click(btn); pg.wait_for_timeout(200)
    sw = pg.evaluate('document.documentElement.scrollWidth'); hb = pg.evaluate("Math.round(document.querySelector('[data-pr-all]').getBoundingClientRect().height)")
    check(sw <= 375 and hb >= 44 and len(names()) == 7, f'375 px: ingen vandret rulning, knappen mindst 44 px ({sw}, {hb})')
    os.makedirs('shots', exist_ok=True); pg.locator('#homePriceCard').screenshot(path='shots/prisstigning_331_seealle_375.png')
    pg.set_viewport_size({'width': 1400, 'height': 900})

    print('3) Mine tal:')
    pg.evaluate("localStorage.setItem('crm_home_scope','me')"); pg.goto(B + '/#homePanel'); pg.wait_for_timeout(500); go_home()
    check(sorted(names()) == sorted([K('A'), K('B')]) and pg.locator(btn).count() == 0, f'Mine tal: kun Annas 2 kunder og ingen "Se alle" ({names()})')
    pg.evaluate("localStorage.setItem('crm_home_scope','team')")

    print('4) Excel-knappen ved prisfilen:')
    crm_login.nav(pg, '#settingsPanel'); pg.wait_for_timeout(500); pg.click('#settingsTabs [data-tab="pris"]'); pg.wait_for_selector('#prExport', timeout=30000)   # #347: kassen ligger i fanen Prisliste
    check(pg.is_enabled('#prExport') and pg.eval_on_selector_all('#prExpScope option', 'x=>x.map(e=>e.textContent)') == ['Teamets tal', 'Kun mine kunder']
          and pg.input_value('#prExpScope') == 'team', 'Knappen "Eksportér (.xlsx)" med valget Teamets tal (standard) / Kun mine kunder')
    check('Det interne Excel-udtræk' in pg.inner_text('#prBlock'), 'Hjælpeteksten siger, at det interne udtræk viser beløb')
    with pg.expect_download() as dl:
        pg.click('#prExport')
    f = dl.value
    check(f.suggested_filename == f'Cisco-prisstigning_{EFF.isoformat()}_team_{T.isoformat()}_{recon.add_months(T, 6).isoformat()}.xlsx', f'Download med filnavn uden kundenavne ({f.suggested_filename})')
    wb = openpyxl.load_workbook(io.BytesIO(open(f.path(), 'rb').read()))
    check(wb['Kunder'].max_row - 1 == 7 and wb['Enheder'].max_row - 1 == 7, 'Filen har 7 kunder og 7 enheder (Teamets tal)')
    pg.select_option('#prExpScope', 'mine')
    with pg.expect_download() as dl2:
        pg.click('#prExport')
    w2 = openpyxl.load_workbook(io.BytesIO(open(dl2.value.path(), 'rb').read()))
    check('_mine_' in dl2.value.suggested_filename and w2['Kunder'].max_row - 1 == 2, 'Kun mine kunder: 2 kunder')
    pg.wait_for_timeout(300)
    check('Excel-filen er dannet' in pg.inner_text('#prExpMsg'), 'Besked efter download')
    with sqlite3.connect('renewals.db') as c:
        ev = c.execute("SELECT details,ref FROM activity_log WHERE action='export' AND entity_key='prisstigning' ORDER BY id").fetchall()
    check(len(ev) == 2 and all('TESTKUNDE' not in (d or '') + (r or '') for d, r in ev) and '"valg":"team"' in ev[0][0], f'Hændelsen export med valg og antal – ingen kundedata ({ev[:1]})')

    print('5) Medarbejder uden administrator:')
    ctx2 = crm_login.browser_context(br, BO, viewport={'width': 1400, 'height': 900})
    pb = ctx2.new_page(); pb.goto(B + '/#settingsPanel'); pb.wait_for_timeout(1500)
    check(pb.locator('#settingsTabs [data-tab="pris"]').count() == 0, 'Bo har ingen fane Prisliste (#347)')
    tab = pb.locator('#settingsTabs [data-tab="data"]')
    if tab.count():
        tab.click(); pb.wait_for_timeout(800)
    check(not pb.is_visible('#prBlock') and not pb.is_visible('#prExport'), 'Bo ser hverken prisfilen eller eksportknappen')
    ctx2.close()
    check(not errs, f'Ingen JavaScript-fejl ({errs[:2]})')
    br.close()

print()
print('ALT OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
