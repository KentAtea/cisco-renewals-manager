"""#166: Gentegningskladder under Renewal Tilbud i brugerfladen (designspec afsnit B og D): ét synligt punkt lige efter
Gemte tilbud, aktiv markering, direkte link/genindlæsning (regression #34), "Flyt til gentegningskladde" og kladden åbnes,
tastatur (Tab fra Gemte tilbud, Enter åbner), menuen som skuffe under 768 px (#190 stil B) og 375 px uden vandret rulning, og en profil uden
adgang til Fornyelsesoverblik ser ikke punktet (som før). Flytningen ændrer ingen kladde, linje eller status.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE MENU A/S; Anna = administrator, Bo = Renewal, Carl = EA). Kør fra repo-roden: python tests/nav_166_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import sys, os, io, json, re, datetime, urllib.request, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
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
ADMIN, REN, EA = 'Anna', 'Bo', 'Carl'
T = datetime.date.today()
INST = lambda n: str(661600 + n)
BK = 'a.nav-item[href="#basketPanel"]'
# synlige menupunkter i rækkefølge (href) og den kategori, hvert punkt står under
VISIBLE = """[...document.querySelectorAll('.sidebar .nav-item')].filter(a=>a.offsetParent!==null).map(a=>{
  let n=a,l=null;while(n&&!l){let s=n.previousElementSibling;while(s&&!s.classList.contains('nav-label'))s=s.previousElementSibling;
  if(s)l=s;else n=n.parentElement;}return [a.getAttribute('href'),l?l.textContent.trim():'']})"""

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'reset': True}, ADMIN)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def svc(n):
    return {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '6%07d' % n, 'Status': 'ACTIVE',
            'End Date': (T + datetime.timedelta(days=50 + n)).strftime('%d-%b-%Y'), 'PAK/Serial Number': 'FOCM%04d' % n, 'Instance Number': INST(n),
            'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '166', 'End Customer Name': 'TESTKUNDE MENU A/S',
            'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(range(1, 3)): ws.write_row(5 + i, 0, [svc(n).get(h, '') for h in HDR])
wb.close()
st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
st2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'}, ADMIN)
check(st == 200 and st2 == 200, f'CCW-R-eksport indlæst ({st}/{st2})')
def overview(): return {r['instance']: r for r in call('GET', '/api/renewal?' + urllib.parse.urlencode({'q': 'TESTKUNDE MENU'}), profile=REN)[1]['rows']}

os.makedirs('shots', exist_ok=True)
with sync_playwright() as p:
    br = p.chromium.launch(); pg = crm_login.browser_page(br, viewport={'width': 1500, 'height': 1000})
    errs, dialogs = [], []
    pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.on('dialog', lambda d: (dialogs.append(d.message), d.accept()))
    def use(profile, hash_=''):
        pg.goto(B + '/' + hash_); pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(profile)})"); pg.reload(); pg.wait_for_timeout(1500)
    def active(): return pg.evaluate("[...document.querySelectorAll('.sidebar .nav-item.active')].map(a=>a.getAttribute('href'))")
    def shown(): return pg.evaluate("getComputedStyle(document.getElementById('basketPanel')).display!=='none'")

    print('1) Placering i menuen (Renewal-profil):')
    use(REN)
    vis = pg.evaluate(VISIBLE); hrefs = [h for h, _ in vis]
    check(hrefs.count('#basketPanel') == 1, f'Gentegningskladder vises præcis én gang ({hrefs.count("#basketPanel")})')
    i = hrefs.index('#basketPanel') if '#basketPanel' in hrefs else -1
    check(i > 0 and hrefs[i - 1] == '#managePanel', f'Står lige efter Gemte tilbud ({hrefs[max(i - 1, 0)]!r})')
    check(i >= 0 and vis[i][1] == 'RENEWAL TILBUD', f'Under overskriften Renewal Tilbud ({vis[i][1] if i >= 0 else None!r})')
    check(pg.locator('.nav-children[data-group="renewal"] ' + BK).count() == 0, 'Ikke længere under Fornyelsesoverblik')
    x = pg.evaluate(f"(()=>{{const a=document.querySelector('{BK}'),g=document.querySelector('a.nav-item[href=\"#managePanel\"]');"
                    "return [a.getBoundingClientRect().left,g.getBoundingClientRect().left,getComputedStyle(a).paddingLeft,getComputedStyle(g).paddingLeft]})()")
    check(x[0] == x[1] and x[2] == x[3], f'Samme niveau og indrykning som Gemte tilbud ({x})')
    txt = pg.locator(BK).inner_text().strip(); tip = pg.get_attribute(BK, 'title')
    check(txt == 'Gentegningskladder' and tip == 'Linjer samlet før CCW-R',
          f'#190: navn uden ikon og nummer, underteksten som værktøjstip ({txt!r}, {tip!r})')

    print('2) Aktiv markering og direkte link:')
    pg.click(BK); pg.wait_for_timeout(1200)
    check(shown() and active() == ['#basketPanel'] and pg.url.endswith('#basketPanel'),
          f'Klik åbner siden, kun punktet er markeret aktivt og adressen er #basketPanel ({active()}, {pg.url[-14:]})')
    pg.reload(); pg.wait_for_timeout(1800)
    check(shown() and active() == ['#basketPanel'], f'Genindlæsning på #basketPanel åbner samme side med aktiv markering ({active()})')
    pg.click('a.nav-item[href="#managePanel"]'); pg.wait_for_timeout(800)
    check(not shown() and '#basketPanel' not in active(), 'Klik på Gemte tilbud fjerner markeringen fra Gentegningskladder')
    pg2 = crm_login.browser_page(br, viewport={'width': 1500, 'height': 1000}); pg2.on('pageerror', lambda e: errs.append(str(e)))
    pg2.goto(B + '/'); pg2.evaluate(f"localStorage.setItem('crm_me',{json.dumps(REN)})"); pg2.goto('about:blank')
    pg2.goto(B + '/#basketPanel'); pg2.wait_for_timeout(1800)   # fuld indlæsning direkte på adressen (ikke kun et hash-skift)
    check(pg2.evaluate("getComputedStyle(document.getElementById('basketPanel')).display!=='none'"), 'Direkte link (#basketPanel) i en ny fane åbner siden (#34)')
    check('#basketPanel' in pg2.evaluate("[...document.querySelectorAll('.sidebar .nav-item.active')].map(a=>a.getAttribute('href'))"),
          'Direkte link: Gentegningskladder er markeret aktiv')
    pg2.close()

    print('3) "Flyt til gentegningskladde" og kladden (uændret):')
    pg.click('a.nav-item[href="#renewalPanel"]'); pg.wait_for_timeout(800)
    pg.fill('#rnQ', 'TESTKUNDE MENU'); pg.wait_for_timeout(1300)
    pg.check(f'#rnRows [data-sel="{overview()[INST(1)]["rid"]}"]')
    pg.click('#rnBasket'); pg.wait_for_selector('#bkDialog[open]')
    pg.wait_for_function("document.querySelector('#bkDlgPlan') && !document.querySelector('#bkDlgPlan').innerText.includes('Beregner')", timeout=15000)
    pg.fill('#bkDlgName', 'TESTKUNDE MENU – kladde'); pg.wait_for_timeout(600)
    pg.click('#bkDlgGo'); pg.wait_for_timeout(2500)
    O = overview()
    check(any('GK-00001' in d for d in dialogs) and O[INST(1)]['treatment'] == 'I gentegningskladde' and O[INST(1)]['status_cat'] == 'I gang',
          'Knappen virker som før: GK-00001 oprettet, linjen er "I gentegningskladde" (I gang)')
    check(O[INST(2)]['status_cat'] == 'Ikke behandlet', 'Linjen uden for kladden er uændret Ikke behandlet')
    pg.click(BK); pg.wait_for_timeout(1300)
    pg.click('#bkList tr[data-bk] >> text=GK-00001'); pg.wait_for_selector('#bkDetail h3')
    check('GK-00001' in pg.inner_text('#bkDetail h3') and INST(1) in pg.inner_text('#bkDetail'), 'Kladden åbnes fra det flyttede menupunkt med sin linje')

    print('4) Tastatur:')
    pg.click('a.nav-item[href="#renewalPanel"]'); pg.wait_for_timeout(600)
    pg.focus('a.nav-item[href="#managePanel"]'); pg.keyboard.press('Tab')
    foc = pg.evaluate("document.activeElement&&document.activeElement.getAttribute('href')")
    check(foc == '#basketPanel', f'Tab fra Gemte tilbud går til Gentegningskladder ({foc!r})')
    pg.keyboard.press('Enter'); pg.wait_for_timeout(1200)
    check(shown() and active() == ['#basketPanel'], 'Enter åbner siden med aktiv markering')
    ol = pg.evaluate(f"getComputedStyle(document.querySelector('{BK}')).outlineStyle")
    check(ol != 'none', f'Fokus vises på punktet ({ol})')

    print('5) Smal skærm (#190: menuen er en skuffe under 768 px):')
    for w in (700, 375):
        pg.set_viewport_size({'width': w, 'height': 900}); pg.reload(); pg.wait_for_timeout(1500)
        check(pg.is_hidden(BK) and pg.get_attribute('#crmMenuBtn', 'aria-expanded') == 'false', f'{w} px: skuffen er lukket, punktet er skjult bag Menu')
        pg.click('#crmMenuBtn'); pg.wait_for_timeout(400)
        hrefs = [h for h, _ in pg.evaluate(VISIBLE)]
        i = hrefs.index('#basketPanel') if '#basketPanel' in hrefs else -1
        check(pg.is_visible(BK) and i > 0 and hrefs[i - 1] == '#managePanel', f'{w} px: skuffen åbner, Gentegningskladder lige efter Gemte tilbud')
        # Også med en bred reserve-skrifttype: menuens indhold skal blive inden for skuffen
        for font in ('', "'DejaVu Sans'", "'Liberation Sans'"):
            if font: pg.add_style_tag(content=f'*{{font-family:{font}!important}}'); pg.wait_for_timeout(200)
            sw = pg.evaluate("[document.documentElement.scrollWidth,document.documentElement.clientWidth,document.querySelector('.sidebar').scrollWidth,document.querySelector('.sidebar').clientWidth]")
            wide = pg.evaluate("[...document.querySelectorAll('.sidebar .nav-item')].filter(a=>a.offsetParent&&a.scrollWidth>a.clientWidth+1).map(a=>a.getAttribute('href'))")
            check(sw[2] <= sw[3] and sw[0] <= sw[1] and not wide, f'{w} px{" med " + font if font else ""}: ingen vandret rulning, og intet menupunkt er bredere end skuffen ({sw}, {wide})')
        if w == 375: pg.screenshot(path='shots/nav_166_375.png')
        pg.click(BK); pg.wait_for_timeout(1200)
        check(shown() and active() == ['#basketPanel'] and pg.is_hidden(BK), f'{w} px: klik åbner siden og lukker skuffen')
        check(pg.evaluate("document.activeElement&&document.activeElement.id") == 'crmMenuBtn', f'{w} px: fokus går tilbage til Menu')
    pg.set_viewport_size({'width': 1500, 'height': 1000})

    print('6) Adgang som før:')
    use(EA)
    check(pg.locator(BK).is_hidden(), 'Profil uden adgang til Fornyelsesoverblik (EA) ser ikke Gentegningskladder')
    st, _ = call('GET', '/api/baskets', profile=EA)
    check(st == 403, f'Serveren afviser fortsat kladdelisten for profilen ({st})')
    use(ADMIN)
    check(pg.locator(BK).is_visible(), 'Administrator ser punktet')
    pg.screenshot(path='shots/nav_166.png')
    check(not errs, f'Ingen JS-fejl ({errs[:2]})')
    br.close()

print()
if fails: print(f'{len(fails)} FEJL'); sys.exit(1)
print('Alle kontroller bestået.')
