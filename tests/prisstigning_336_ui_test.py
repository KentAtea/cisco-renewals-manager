"""#336 (v1.64.1): perioden for udløb på kortet "Cisco-prisstigning" i brugerfladen (designspec issuecomment-7160627103).
Periodevalget (standard ved åbning og genindlæsning, "Vis periode" og Enter, intet hentes mens man skriver, "Brug standardperioden",
undertekst med begge datoer, fejltekster med rød kant og aria-invalid, "Kortet viser stadig …", fokus), sortering og "Se alle" bevares,
Mine/Teamets tal beholder perioden, "Grundlaget for …" med perioden, eksportvalget under Data og import (forslag fra kortet / standard,
info-boks, ingen fil ved fejl, Om udtrækket) og ikonet "Eksportér til Excel" (kun administrator, ikke under "Se som …", tastatur,
hjælpeboble, vindue med kortets periode og valg, kortet uændret bagefter), serverens svar (400 med felt, 403) og 375 px.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data (TESTKUNDE … A/S,
opdigtede SKU'er og priser; Anna = administrator, Bo). Kør fra repo-roden: python tests/prisstigning_336_ui_test.py"""
import crm_login   # #183: testene logger ind som de opdigtede brugere
import sys, os, io, json, re, sqlite3, datetime, urllib.request, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import recon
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
        with op.open(req, timeout=300) as r:
            b = r.read()
            return r.status, (json.loads(b) if r.headers.get('Content-Type', '').startswith('application/json') else b)
    except urllib.error.HTTPError as e: return e.code, json.loads(e.read() or b'{}')
ADMIN, BO = 'Anna', 'Bo'
if call('GET', '/api/renewal?view=all', profile=ADMIN)[1].get('total'):
    sys.exit('Testen kræver en tom database (start serveren i en mappe uden renewals.db).')
T = datetime.date.today()
D = lambda n: T + datetime.timedelta(days=n)
EFF = D(30)
HI = recon.add_months(T, 6)
dk = lambda d: d.strftime('%d-%m-%Y')
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
K = lambda s: 'TESTKUNDE %s 336 UI A/S' % s
# kunde, SKU, antal, udløb om dage. Standardperioden (i dag + 6 mdr.) har 6 kunder: A B C F G H. E ligger efter, PAST før.
SVC = [(K('A'), 'CON-P-A', 1, 20), (K('B'), 'CON-P-B', 1, 25), (K('C'), 'CON-P-C', 4, 40), (K('F'), 'CON-P-A', 2, 50), (K('G'), 'CON-P-B', 3, 60),
       (K('H'), 'CON-P-C', 1, 100), (K('E'), 'CON-P-A', 1, 200), (K('PAST'), 'CON-P-A', 1, -10)]
ANNA = ('83360', '83363')   # Anna er ansvarlig for A og F
PRICES = [('CON-P-A', 100, 125), ('CON-P-B', 1000, 1100), ('CON-P-C', 10, 12)]


def book(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, r in enumerate(rows):
        ws.write_row(5 + i, 0, [str(r.get(h, '')) for h in HDR])
    wb.close(); return b.getvalue()


def pricefile(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True})
    ws = wb.add_worksheet('Services'); ws.write_row(0, 0, ['Published'])
    ws.write_row(1, 0, ['Service SKU', 'EMEA Current GPL', 'EMEA Future GPL'])
    for i, r in enumerate(rows):
        ws.write_row(2 + i, 0, list(r))
    wb.close(); return b.getvalue()


def xl(raw):
    wb = openpyxl.load_workbook(io.BytesIO(raw))
    return wb, {r[0]: r[1] for r in wb['Om udtrækket'].iter_rows(min_row=4, values_only=True) if r[0]}


print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
stc, _ = call('POST', '/api/users/access', {'id': emps[BO], 'teams': ['renewal'], 'is_admin': False, 'perms': {'home': 'view', 'renewal': 'view'}}, ADMIN)
rows = [{'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '83360%02d' % i, 'Status': 'ACTIVE', 'End Date': D(d).strftime('%d-%b-%Y'),
         'Start Date': D(d - 364).strftime('%d-%b-%Y'), 'PAK/Serial Number': 'FEUP%04d' % i, 'Instance Number': str(8336000 + i), 'Service SKU': sku,
         'Service Level/Offer Type': 'SNT', 'End Customer ID': str(83360 + i), 'End Customer Name': cust, 'Item Type': 'CHASSIS', 'Major/Minor': 'Major',
         'Quantity': str(q)} for i, (cust, sku, q, d) in enumerate(SVC)]
s1, pv = call('POST', '/api/ccwr/preview', raw=book(rows), profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
s2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'}, ADMIN)
own = []
for cid in ANNA:
    st, pl = call('POST', '/api/renewal/owner/preview', {'customer_id': cid, 'action': 'set', 'owner': ADMIN}, ADMIN)
    st2, _ = call('POST', '/api/renewal/owner/save', {'customer_id': cid, 'action': 'set', 'owner': ADMIN, 'key_check': pl.get('key_check')}, ADMIN)
    own += [st, st2]
PF = pricefile(PRICES)
s3, pr = call('POST', '/api/prisliste/kontrol', raw=PF, profile=ADMIN, headers={'X-Price-Effective': dk(EFF)})
s4, _ = call('POST', '/api/prisliste/gem', raw=PF, profile=ADMIN, headers={'X-Price-Effective': dk(EFF), 'X-Price-Check': pr.get('token', ''), 'X-Filename': 'pris.xlsx'})
check((s1, s2, stc, s3, s4) == (200,) * 5 and set(own) == {200}, f'CCW-R Services, prisliste og Anna ansvarlig for A og F ({s1}, {s2}, {stc}, {s3}, {s4}, {own})')

print('1) Serveren:')
q = lambda **kw: '/api/home/prisstigning-kort?' + urllib.parse.urlencode(kw)
st, c1 = call('GET', q(**{'from': D(15).isoformat(), 'to': D(30).isoformat()}), profile=BO)
check(st == 200 and c1.get('chosen') is True and c1.get('total') == 2 and c1['from'] == D(15).isoformat(), f'Bo (Se) henter kortet for en periode ({st}, {c1.get("total")})')
st, c2 = call('GET', q(**{'from': D(15).isoformat(), 'to': D(30).isoformat(), 'me': '1'}), profile=ADMIN)
check(st == 200 and c2.get('total') == 1, f'Mine tal (Anna) for samme periode: 1 kunde ({c2.get("total")})')
for frm, to, field in [('', D(30).isoformat(), 'from'), ('31-02-2027', '31-03-2027', 'from'), ('02-04-2027', '01-04-2027', 'to')]:
    st, r = call('GET', q(**{'from': frm, 'to': to}), profile=ADMIN)
    check(st == 400 and r.get('field') == field and r.get('error'), f'Kortet: {frm!r} – {to!r} = 400 under {field} ({r.get("error")})')
st, r = call('GET', '/api/home/prisstigning?' + urllib.parse.urlencode({'key': K('A'), 'from': '31-02-2027', 'to': '31-03-2027'}), profile=ADMIN)
check(st == 400 and r.get('field') == 'from', f'Grundlaget: ugyldig periode = 400 ({st})')
st, r = call('POST', '/api/prisliste/eksport', {'scope': 'team', 'from': '02-04-2027', 'to': '01-04-2027'}, ADMIN)
check(st == 400 and r.get('field') == 'to', f'Eksport: fra efter til = 400 og ingen fil ({st}, {r})')
st, r = call('POST', '/api/prisliste/eksport', {'scope': 'team', 'from': dk(D(15)), 'to': dk(D(30))}, BO)
check(st == 403, f'Eksport: Bo (ikke administrator) får 403 ({st})')
st, raw = call('POST', '/api/prisliste/eksport', {'scope': 'team', 'from': dk(D(190)), 'to': dk(D(210))}, ADMIN)
wb, om = xl(raw) if st == 200 else (None, {})
check(st == 200 and om.get('Periode fra') and om['Periode fra'].date() == D(190) and om['Periode til (inklusive)'].date() == D(210)
      and om.get('Periode valgt') == 'Valgt ved eksporten' and wb['Kunder'].max_row - 1 == 1, 'Eksport med egen periode: Om udtrækket viser de anvendte datoer')
with sqlite3.connect('renewals.db') as c:
    prefs0 = c.execute('SELECT COUNT(*) FROM user_prefs').fetchone()[0]

with sync_playwright() as p:
    br = p.chromium.launch()
    ctx = crm_login.browser_context(br, viewport={'width': 1400, 'height': 900}, accept_downloads=True)
    ctx.add_init_script("if(!sessionStorage.getItem('t')){sessionStorage.setItem('t','1');localStorage.setItem('crm_me',%s);localStorage.setItem('crm_home_scope','team')}" % json.dumps(ADMIN))
    pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    reqs = []; pg.on('request', lambda r: reqs.append(r.url) if '/api/home/prisstigning-kort' in r.url or '/api/prisliste/eksport' in r.url else None)
    def go_home():
        crm_login.nav(pg, '#homePanel'); pg.wait_for_function("document.querySelector('#homePriceCard') && !document.querySelector('#homePriceCard').hidden && document.querySelector('#homePriceBody').innerHTML.trim()", timeout=30000); pg.wait_for_timeout(400)
    names = lambda: sorted(pg.eval_on_selector_all('#homePriceBody .pr329-cust', 'x=>x.map(e=>e.textContent)'))
    sub = lambda: pg.inner_text('#homePriceSub')
    def show(frm, to, enter=False):
        pg.fill('#prPerFrom', frm); pg.fill('#prPerTo', to)
        if enter:
            pg.focus('#prPerTo'); pg.keyboard.press('Enter')
        else:
            pg.click('#prPerShow')
        pg.wait_for_timeout(900)
    pg.goto(B + '/#homePanel'); pg.wait_for_timeout(800); go_home()

    print('2) Standardperioden ved åbning (krav 1 og 3):')
    check(pg.input_value('#prPerFrom') == dk(T) and pg.input_value('#prPerTo') == dk(HI), f'Felterne står på i dag – i dag + 6 måneder ({pg.input_value("#prPerFrom")} – {pg.input_value("#prPerTo")})')
    check(f'med udløb {dk(T)} – {dk(HI)} (i dag + 6 måneder)' in sub(), f'Underteksten viser begge datoer ({sub()[:90]!r})')
    check(pg.is_hidden('#prPerDef') and len(names()) == 5 and pg.inner_text('[data-pr-all]').startswith('Se alle (6)'), f'Ingen "Brug standardperioden"; top 5 af 6 kunder ({len(names())})')
    check(pg.get_attribute('#prPerFrom', 'inputmode') == 'numeric' and pg.get_attribute('#prPerFrom', 'placeholder') == 'dd-mm-åååå'
          and 'begge datoer tæller med' in pg.inner_text('#prPerHelp'), 'Felterne: dd-mm-åååå, numerisk tastatur og hjælpetekst')

    print('3) Vælg en periode (krav 2 og 3):')
    pg.click('[data-pr-all]'); pg.wait_for_timeout(200); pg.click('#homePriceSort [data-pr-sort="units"]'); pg.wait_for_timeout(200)
    n0 = len(reqs); pg.fill('#prPerFrom', dk(D(-20))); pg.type('#prPerTo', '', delay=10); pg.wait_for_timeout(300)
    check(len(reqs) == n0, 'Intet hentes, mens man skriver')
    show(dk(D(-20)), dk(D(250)), enter=True)
    check(len(names()) == 8 and K('PAST') in names() and K('E') in names(), f'Enter i feltet: perioden med en tidligere fra-dato tager udløbne med ({len(names())})')
    check(pg.get_attribute('[data-pr-all]', 'aria-expanded') == 'true' and pg.get_attribute('#homePriceSort [data-pr-sort="units"]', 'aria-pressed') == 'true',
          '"Se alle" og sorteringen beholder brugerens valg ved periodeskift')
    b = pg.inner_text('#homePriceSub b') if pg.locator('#homePriceSub b').count() else ''
    check(b == f'{dk(D(-20))} – {dk(D(250))} (valgt periode)', f'Underteksten: valgt periode med fed ({b!r})')
    check(pg.is_visible('#prPerDef') and 'Viser udløb' in pg.inner_text('#homePriceLive') and pg.evaluate("document.activeElement.id") == 'prPerShow',
          '"Brug standardperioden" vises; oplæsning; fokus på "Vis periode"')
    show(dk(D(15)), dk(D(30)))
    check(names() == [K('A'), K('B')] and pg.locator('[data-pr-all]').count() == 0, 'Periode med 2 kunder: "Se alle" forsvinder')
    show(dk(D(20)), dk(D(20)))
    check(names() == [K('A')], 'Samme dato i begge felter = én dag')

    print('4) Forkerte datoer (krav 6):')
    show(dk(D(15)), dk(D(30)))
    before = names()
    n0 = len(reqs); show('', dk(D(30)))
    check(pg.inner_text('#prPerFromErr') == 'Skriv en fra-dato.' and pg.get_attribute('#prPerFrom', 'aria-invalid') == 'true'
          and pg.evaluate("getComputedStyle(document.getElementById('prPerFrom')).borderTopWidth") == '2px'
          and 'prPerFromErr' in pg.get_attribute('#prPerFrom', 'aria-describedby'), 'Tomt felt: tekst under feltet, rød kant (2 px), aria-invalid og aria-describedby')
    check(f'Kortet viser stadig {dk(D(15))} – {dk(D(30))}.' in pg.inner_text('#prPerStill') and names() == before and len(reqs) == n0
          and pg.evaluate("document.activeElement.id") == 'prPerFrom', 'Kortet bliver stående, intet hentes, fokus på feltet med fejl')
    show('31-02-2027', dk(D(30)))
    check(pg.inner_text('#prPerFromErr') == '31-02-2027 findes ikke. Februar 2027 har 28 dage.', f'Datoen findes ikke ({pg.inner_text("#prPerFromErr")!r})')
    show('1/3', dk(D(30)))
    check(pg.inner_text('#prPerFromErr') == 'Skriv datoen som dd-mm-åååå, fx 01-03-2027.', 'Forkert form')
    show('02-04-2027', '01-04-2027')
    check(pg.inner_text('#prPerToErr') == 'Til-datoen skal være samme dag som fra-datoen eller senere.' and pg.inner_text('#prPerFromErr') == ''
          and pg.evaluate("document.activeElement.id") == 'prPerTo', 'Fra efter til: tekst under til-feltet og fokus dér')
    show(dk(D(15)), dk(D(30)))
    check(pg.get_attribute('#prPerTo', 'aria-invalid') is None and pg.is_hidden('#prPerStill') and names() == before, 'Rettet og vist igen: fejlen forsvinder')

    print('5) "Grundlaget for …" (krav 3):')
    pg.locator('#homePriceBody .pr329-cust').first.click(); pg.wait_for_selector('#prBasisDlg[open] table', timeout=30000)
    dp = pg.inner_text('#prBasisDlg .pr336-dper')
    check(dp == f'Udløb {dk(D(15))} – {dk(D(30))} (valgt periode) · Teamets kunder', f'Perioden er første linje i vinduet ({dp!r})')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(300)

    print('6) Mine tal / Teamets tal beholder perioden (krav 3):')
    pg.fill('#prPerFrom', '')   # ugyldigt felt nulstilles ved fanebytte
    pg.click('#homeTabs [data-tab="me"]'); pg.wait_for_timeout(2500)
    check(names() == [K('A')] and pg.input_value('#prPerFrom') == dk(D(15)) and pg.input_value('#prPerTo') == dk(D(30))
          and pg.inner_text('#homePriceSrc') == 'Dine kunder', f'Mine tal: egne kunder i samme periode; felterne står på perioden ({names()})')

    print('7) Ikonet "Eksportér til Excel" (krav 7):')
    check(pg.is_visible('#homePriceExp') and pg.get_attribute('#homePriceExp', 'aria-label') == 'Eksportér til Excel', 'Administratoren ser ikonet med navnet')
    pg.focus('#homePriceExp'); pg.keyboard.press('Shift+Tab'); pg.keyboard.press('Tab'); pg.wait_for_timeout(250)
    check(pg.evaluate("getComputedStyle(document.querySelector('#homePriceExp .pr336-tip')).opacity") == '1', 'Hjælpeboblen vises ved tastaturfokus')
    pg.keyboard.press('Enter'); pg.wait_for_selector('#prExpDlg[open]', timeout=10000)
    check(pg.evaluate("document.activeElement.id") == 'prDlgExpFrom' and pg.input_value('#prDlgExpFrom') == dk(D(15)) and pg.input_value('#prDlgExpTo') == dk(D(30))
          and pg.input_value('#prDlgExpScope') == 'mine' and 'Foreslået: kortets periode og valg.' in pg.inner_text('#prDlgExpHelp'),
          'Enter åbner vinduet: fokus på "Udløb fra", kortets periode og Kun mine kunder')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(300)
    check(not pg.evaluate("document.getElementById('prExpDlg').open") and pg.evaluate("document.activeElement.id") == 'homePriceExp', 'Escape lukker; fokus tilbage på ikonet')
    pg.focus('#homePriceExp'); pg.keyboard.press(' '); pg.wait_for_selector('#prExpDlg[open]', timeout=10000)
    check(True, 'Mellemrum åbner vinduet')
    n0 = len(reqs); pg.fill('#prDlgExpFrom', ''); pg.click('#prDlgExport'); pg.wait_for_timeout(300)
    check(pg.inner_text('#prDlgExpMsg') == 'Der er ikke dannet nogen fil.' and pg.inner_text('#prDlgExpFromErr') == 'Skriv en fra-dato.' and len(reqs) == n0,
          'Ugyldig dato i vinduet: ingen fil og intet sendt')
    pg.fill('#prDlgExpFrom', dk(D(45))); pg.fill('#prDlgExpTo', dk(D(55))); pg.wait_for_timeout(200)
    diff = pg.inner_text('#prDlgExpBox [data-ediff]') if pg.is_visible('#prDlgExpBox [data-ediff]') else ''
    check(diff == f'Filen får en anden periode end kortet. Kortet: {dk(D(15))} – {dk(D(30))} · filen: {dk(D(45))} – {dk(D(55))}.', f'Info-boksen ved en anden periode ({diff!r})')
    with pg.expect_download() as dl:
        pg.click('#prDlgExport')
    f = dl.value
    wb, om = xl(open(f.path(), 'rb').read())
    check(f.suggested_filename == f'Cisco-prisstigning_{EFF.isoformat()}_mine_{D(45).isoformat()}_{D(55).isoformat()}.xlsx'
          and [r[2] for r in wb['Kunder'].iter_rows(min_row=2, values_only=True)] == [K('F')] and om['Periode fra'].date() == D(45),
          f'Filen er for den valgte periode og Kun mine kunder ({f.suggested_filename})')
    pg.wait_for_timeout(300)
    check(pg.evaluate("document.getElementById('prExpDlg').open") and f'(udløb {dk(D(45))} – {dk(D(55))})' in pg.inner_text('#prDlgExpMsg'), 'Vinduet bliver åbent med beskeden')
    pg.click('#prExpDlg .fun-dlg-foot [data-x-close]'); pg.wait_for_timeout(300)
    check(names() == [K('A')] and pg.input_value('#prPerFrom') == dk(D(15)) and f'{dk(D(15))} – {dk(D(30))} (valgt periode)' in sub(),
          'Kortet viser stadig sin periode efter filen')

    print('8) Eksportvalget i fanen Prisliste (krav 4, flyttet i #347):')
    crm_login.nav(pg, '#settingsPanel'); pg.wait_for_timeout(500); pg.click('#settingsTabs [data-tab="pris"]'); pg.wait_for_selector('#prExport', timeout=30000); pg.wait_for_timeout(300)
    check(pg.input_value('#prExpFrom') == dk(D(15)) and pg.input_value('#prExpTo') == dk(D(30)) and 'Foreslået: kortets periode på Min uge.' in pg.inner_text('#prExpHelp')
          and pg.input_value('#prExpScope') == 'team', 'Kortets ændrede periode foreslås; Grundlag = Teamets tal')
    n0 = len(reqs); pg.fill('#prExpTo', '31-02-2027'); pg.click('#prExport'); pg.wait_for_timeout(300)
    check(pg.inner_text('#prExpMsg') == 'Der er ikke dannet nogen fil.' and pg.inner_text('#prExpToErr').startswith('31-02-2027 findes ikke') and len(reqs) == n0
          and pg.evaluate("document.activeElement.id") == 'prExpTo', 'Ugyldig dato: ingen fil, fokus på feltet')
    pg.reload(); pg.wait_for_timeout(800)
    if not pg.is_visible('#prExport'):
        crm_login.nav(pg, '#settingsPanel'); pg.wait_for_timeout(500); pg.click('#settingsTabs [data-tab="pris"]')
    pg.wait_for_selector('#prExport', timeout=30000); pg.wait_for_timeout(300)
    check(pg.input_value('#prExpFrom') == dk(T) and pg.input_value('#prExpTo') == dk(HI) and 'Foreslået: standardperioden (i dag + 6 måneder).' in pg.inner_text('#prExpHelp'),
          'Efter genindlæsning foreslås standardperioden')
    with pg.expect_download() as dl:
        pg.click('#prExport')
    _, om = xl(open(dl.value.path(), 'rb').read())
    check(om['Periode fra'].date() == T and om['Periode valgt'] == 'Standard (i dag + 6 måneder)', 'Filen med standardperioden')

    print('9) Genindlæsning = standardperioden (valg A):')
    go_home()
    check(pg.input_value('#prPerFrom') == dk(T) and pg.is_hidden('#prPerDef') and '(i dag + 6 måneder)' in sub(), 'Efter genindlæsning står kortet på standardperioden')
    show(dk(D(15)), dk(D(30))); pg.click('#prPerDef'); pg.wait_for_timeout(900)
    check(pg.input_value('#prPerFrom') == dk(T) and pg.is_hidden('#prPerDef') and pg.evaluate("document.activeElement.id") == 'prPerShow',
          '"Brug standardperioden" sætter standarden; fokus på "Vis periode"')
    with sqlite3.connect('renewals.db') as c:
        prefs1 = c.execute('SELECT COUNT(*) FROM user_prefs').fetchone()[0]
    check(prefs1 == prefs0, f'Perioden og eksportvalget gemmes ikke på profilen ({prefs0} -> {prefs1})')

    print('9b) Skift mellem Mine tal og Teamets tal, mens perioden hentes (review AFL-337-2, Codex P2):')
    # periodesvaret forsinkes 1,5 s i browseren; skiftet sker, mens det venter – kortet må aldrig vise det gamle grundlags svar
    pg.evaluate("""(()=>{if(window.__slowKort)return;window.__slowKort=1;const f=window.fetch;window.fetch=async(...a)=>{const u=String(a[0]&&a[0].url||a[0]);
      if(u.includes('/api/home/prisstigning-kort'))await new Promise(r=>setTimeout(r,1500));return f(...a)}})()""")
    pg.click('#homeTabs [data-tab="team"]'); pg.wait_for_timeout(2500)
    pg.fill('#prPerFrom', dk(D(15))); pg.fill('#prPerTo', dk(D(30))); pg.click('#prPerShow'); pg.wait_for_timeout(200)
    pg.click('#homeTabs [data-tab="me"]'); pg.wait_for_timeout(5000)
    check(names() == [K('A')] and pg.inner_text('#homePriceSrc') == 'Dine kunder' and pg.input_value('#prPerFrom') == dk(D(15)) and pg.input_value('#prPerTo') == dk(D(30))
          and f'{dk(D(15))} – {dk(D(30))} (valgt periode)' in sub(), f'Valgt periode: skift til Mine tal under hentningen giver egne kunder i perioden – ikke teamets ({names()}, {pg.inner_text("#homePriceSrc")})')
    pg.click('#prPerDef'); pg.wait_for_timeout(200)
    pg.click('#homeTabs [data-tab="team"]'); pg.wait_for_timeout(5000)
    check(len(names()) == 5 and pg.inner_text('#homePriceSrc') == 'Teamets kunder' and pg.input_value('#prPerFrom') == dk(T) and '(i dag + 6 måneder)' in sub()
          and pg.is_hidden('#prPerDef'), f'"Brug standardperioden": skift til Teamets tal under hentningen giver teamets kunder i standardperioden ({len(names())}, {pg.inner_text("#homePriceSrc")})')
    pg.evaluate("window.location.reload()"); pg.wait_for_timeout(1500); go_home()

    print('9c) Forsinket /api/home og bortfaldet periodekald (review AFL-337-4):')
    # (1) Opdater på Teamets tal forsinkes 2 s (et svar og et fejlsvar); imens skiftes til Mine tal – det gamle svar må intet ændre
    for fail in (False, True):
        pg.click('#homeTabs [data-tab="team"]'); pg.wait_for_timeout(2500)
        pg.evaluate("""fail=>{window.__homeSlow={fail};if(window.__homeSlowOn)return;window.__homeSlowOn=1;const f=window.fetch;window.fetch=async(...a)=>{const u=String(a[0]&&a[0].url||a[0]);
          if(window.__homeSlow&&/\\/api\\/home\\?/.test(u)&&/[?&]me=(&|$)/.test(u)){const o=window.__homeSlow;window.__homeSlow=null;await new Promise(r=>setTimeout(r,2000));
            if(o.fail)return new Response(JSON.stringify({error:'Testfejl'}),{status:500,headers:{'Content-Type':'application/json'}})}return f(...a)}}""", fail)
        pg.click('#homeRefresh'); pg.wait_for_timeout(150); pg.click('#homeTabs [data-tab="me"]'); pg.wait_for_timeout(4500)
        pg.click('#homePriceExp'); pg.wait_for_selector('#prExpDlg[open]', timeout=10000)
        scope = pg.input_value('#prDlgExpScope'); pg.keyboard.press('Escape'); pg.wait_for_timeout(300)
        tab = pg.get_attribute('#homeTabs [aria-selected="true"]', 'data-tab')
        err = pg.evaluate("!!document.querySelector('#homeKpis .home-err')")
        check(tab == 'me' and pg.inner_text('#homePriceSrc') == 'Dine kunder' and scope == 'mine' and not err and K('A') in names() and len(names()) < 5,
              f"Forsinket {'fejlsvar' if fail else 'svar'} for Teamets tal efter skift til Mine tal: fane, kort, kundeliste og eksport bruger Mine tal ({tab}, {pg.inner_text('#homePriceSrc')}, {scope}, {names()}, fejl={err})")
    # (2) kortet forsvinder, mens en periode hentes – "Vis periode" kan bruges igen, når kortet kommer tilbage
    pg.evaluate("""(()=>{if(window.__slowKort)return;window.__slowKort=1;const f=window.fetch;window.fetch=async(...a)=>{const u=String(a[0]&&a[0].url||a[0]);
      if(u.includes('/api/home/prisstigning-kort'))await new Promise(r=>setTimeout(r,1500));return f(...a)}})()""")
    pg.click('#homeTabs [data-tab="team"]'); pg.wait_for_timeout(2500)
    pg.fill('#prPerFrom', dk(D(15))); pg.fill('#prPerTo', dk(D(30))); pg.click('#prPerShow'); pg.wait_for_timeout(200)
    busy = pg.evaluate("[document.getElementById('prPerShow').disabled,document.getElementById('prPerShow').textContent]")
    pg.evaluate("window.crmPrice({today:'', me:''},{renewal:true})"); pg.wait_for_timeout(2500)   # /api/home uden kort, mens perioden hentes
    pg.click('#homeRefresh'); pg.wait_for_timeout(2500)
    ok2 = pg.evaluate("[document.getElementById('prPerShow').disabled,document.getElementById('prPerShow').textContent,document.getElementById('homePriceTbl')?document.getElementById('homePriceTbl').hasAttribute('aria-busy'):false]")
    check(busy == [True, 'Henter …'] and ok2 == [False, 'Vis periode', False], f'Kortet væk under hentningen og tilbage: "Vis periode" kan bruges igen ({busy} → {ok2})')
    # (3) et ældre svar låser ikke op under et nyere kald (begge periodekald forsinkes 1,5 s)
    pg.fill('#prPerFrom', dk(D(15))); pg.fill('#prPerTo', dk(D(30))); pg.click('#prPerShow'); pg.wait_for_timeout(700)
    pg.focus('#prPerTo'); pg.keyboard.press('Enter'); pg.wait_for_timeout(1100)   # nyt kald via Enter (knappen er deaktiveret): første svar er kommet (1,5 s), det andet venter endnu ~0,4 s
    mid = pg.evaluate("[document.getElementById('prPerShow').disabled,document.getElementById('prPerShow').textContent]")
    pg.wait_for_timeout(1500)
    end = pg.evaluate("[document.getElementById('prPerShow').disabled,document.getElementById('prPerShow').textContent]")
    check(mid == [True, 'Henter …'] and end == [False, 'Vis periode'], f'Et ældre svar låser ikke knappen op under et nyere kald ({mid} → {end})')
    pg.evaluate("window.location.reload()"); pg.wait_for_timeout(1500); go_home()

    print('10) 375 px:')
    pg.set_viewport_size({'width': 375, 'height': 800}); pg.wait_for_timeout(400)
    sw = pg.evaluate('document.documentElement.scrollWidth')
    y1, y2 = [pg.evaluate(f"Math.round(document.getElementById('{i}').getBoundingClientRect().top)") for i in ('prPerFrom', 'prPerTo')]
    hb = pg.evaluate("Math.round(document.getElementById('prPerShow').getBoundingClientRect().height)")
    hi = pg.evaluate("Math.round(document.getElementById('homePriceExp').getBoundingClientRect().height)")
    check(sw <= 375 and y1 == y2 and hb >= 44 and hi >= 44, f'Ingen vandret rulning, felterne side om side, knapper 44 px ({sw}, {y1}/{y2}, {hb}, {hi})')
    os.makedirs('shots', exist_ok=True); pg.locator('#homePriceCard').screenshot(path='shots/prisstigning_336_375.png')
    show('', '')
    check(pg.inner_text('#prPerFromErr') == 'Skriv en fra-dato.' and pg.evaluate('document.documentElement.scrollWidth') <= 375, '375 px: fejlteksten ombrydes uden vandret rulning')
    pg.locator('#homePriceCard').screenshot(path='shots/prisstigning_336_fejl_375.png')
    pg.set_viewport_size({'width': 1400, 'height': 900})
    check(not errs, f'Ingen JavaScript-fejl ({errs[:2]})')
    ctx.close()

    print('11) "Se som …" og medarbejder uden administrator:')
    st, _ = crm_login.call('POST', '/api/auth/view-as', {'employee_id': emps[BO]})
    ctx3 = crm_login.browser_context(br, viewport={'width': 1400, 'height': 900})
    pv = ctx3.new_page(); pv.goto(B + '/#homePanel'); pv.wait_for_function("document.querySelector('#homePriceCard') && !document.querySelector('#homePriceCard').hidden && document.querySelector('#homePriceBody').innerHTML.trim()", timeout=30000)
    pv.wait_for_timeout(300)
    check(st == 200 and pv.is_hidden('#homePriceExp') and pv.is_visible('#prPerFrom'), '"Se som …": intet ikon, men periodevalget kan bruges')
    pv.fill('#prPerFrom', dk(D(15))); pv.fill('#prPerTo', dk(D(30))); pv.click('#prPerShow'); pv.wait_for_timeout(900)
    check(f'{dk(D(15))} – {dk(D(30))} (valgt periode)' in pv.inner_text('#homePriceSub'), '"Se som …": perioden vises (kun visning)')
    ctx3.close(); crm_login.call('POST', '/api/auth/view-as/stop')
    ctx2 = crm_login.browser_context(br, BO, viewport={'width': 1400, 'height': 900})
    pb = ctx2.new_page(); pb.goto(B + '/#homePanel'); pb.wait_for_function("document.querySelector('#homePriceCard') && !document.querySelector('#homePriceCard').hidden && document.querySelector('#homePriceBody').innerHTML.trim()", timeout=30000)
    pb.wait_for_timeout(300)
    check(pb.is_hidden('#homePriceExp') and pb.is_visible('#prPerFrom'), 'Bo (ikke administrator): intet ikon, men periodevalget')
    ctx2.close()
    br.close()

print()
print('ALT OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
