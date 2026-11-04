"""#241 (v1.51.1, designspec AFL-I241-2): kundeklik fra Min uge ("Kunder at tage fat i · Fornyelser") i brugerfladen.
Landing: kundemærket "Kunde: <navn> ✕" (#213), Udløb = "Udløbet eller inden 90 dage", Status = kassens valg, samme antal som
kassen, ingen skjult afgrænsning og ingen "(Nulstil for at fjerne)". Periodeskift (Alle, Næste 12 mdr., Senere end 12 mdr.) og
statusskift beholder kunden; ✕ fjerner kun kunden; Nulstil fjerner alt; tom tilstand "Fjern firmafilteret"; "fra Min uge" i
antal-linjen; oplæsning; exp90 valgt manuelt uden kunde; 375 px uden vandret rulning.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE … A/S; Anna = administrator, Bo). Kør fra repo-roden: python tests/kundeklik_241_ui_test.py"""
import crm_login   # #183: testene logger ind som de opdigtede brugere
import sys, os, io, json, re, datetime, urllib.request, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import qs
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
ADMIN = 'Anna'
if call('GET', '/api/renewal?view=all', profile=ADMIN)[1].get('total'):
    sys.exit('Testen kræver en tom database (start serveren i en mappe uden renewals.db).')
T = datetime.date.today()
D = lambda n: T + datetime.timedelta(days=n)
INST = lambda n: str(824200 + n)
A, BR = 'TESTKUNDE ALFA 241 UI A/S', 'TESTKUNDE BRAVO 241 UI A/S'
# n: (kunde, udløb om dage, ansvarlig, Status på kunden)
L = {1: (A, -40, 'Anna', ''), 2: (A, 10, 'Anna', ''), 3: (A, 30, 'Anna', 'Afventer kunden'), 4: (A, 91, 'Anna', ''),
     5: (A, 200, 'Anna', ''), 6: (A, 20, 'Anna', 'Booket'), 7: (BR, 15, 'Bo', ''), 8: (BR, 400, 'Bo', '')}
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
xd = lambda d: (d - datetime.date(1899, 12, 30)).days
def book(sheet, rows, hdr, start):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet(sheet)
    if start: ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')])
    ws.write_row(start, 0, hdr)
    for i, r in enumerate(rows):
        for j, h in enumerate(hdr):
            v = r.get(h, ''); ws.write_number(start + 1 + i, j, v) if isinstance(v, (int, float)) else ws.write_string(start + 1 + i, j, str(v))
    wb.close(); return b.getvalue()

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
svc = book('LineDetails', [{'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '7%07d' % n, 'Status': 'ACTIVE', 'End Date': D(v[1]).strftime('%d-%b-%Y'),
                            'PAK/Serial Number': 'FOCW%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
                            'End Customer ID': '24%d' % (v[0] == BR), 'End Customer Name': v[0], 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'} for n, v in L.items()], HDR, 4)
st1, pv = call('POST', '/api/ccwr/preview', raw=svc, profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
st2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'}, ADMIN)
PH = list(qs.HEADERS.values()) + ['Kommentar', 'Status på kunden', 'Tilbuds nr.']
pmc = book('Data', [{'TableName': 'Service', '[D Item Name]': 'C9300-24P', 'SerieNummer': 'FOCW%04d' % n, 'InstansId': INST(n), 'D Service Level': 'SNT',
                     '[D Item End Date]': xd(D(v[1])), 'Debitor Navn': v[0], 'Service Ansvarlig': v[2], 'KAM': '', 'Servicetilstand': 'Tilvalgt',
                     '[Adjusted Opportunity]': 1000 * n, 'Status på kunden': v[3], 'Tilbuds nr.': ''} for n, v in L.items()], PH, 0)
st3, _ = call('POST', '/api/pmc/import', raw=pmc, profile=ADMIN, headers={'X-Filename': 'PMC%20test.xlsx'})
check({st1, st2, st3} == {200}, f'CCW-R og PMC-ark indlæst ({st1}/{st2}/{st3})')
H = call('GET', '/api/home?' + urllib.parse.urlencode({'me': '', 'focus': ''}), profile=ADMIN)[1]
want = {pick: {g['customer']: g['n'] for g in H['act']['renewal'][pick]['customers']} for pick in ('both', 'none', 'in_progress')}
check(H.get('source') == 'Fornyelsesoverblik' and want['both'].get(A) == 3 and want['none'].get(A) == 2 and want['in_progress'].get(A) == 1,
      f"Min uge læser Fornyelsesoverblikket: ALFA 3 åbne inden 90 dage (2 + 1) ({H.get('source')}, {want})")

with sync_playwright() as p:
    br = p.chromium.launch()
    ctx = crm_login.browser_context(br, viewport={'width': 1400, 'height': 900})
    ctx.add_init_script("if(!sessionStorage.getItem('t')){sessionStorage.setItem('t','1');localStorage.setItem('crm_me',%s);localStorage.setItem('crm_home_scope','team')}" % json.dumps(ADMIN))
    pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    def go_home():
        pg.click('a.nav-item[href="#homePanel"]'); pg.wait_for_function("document.querySelectorAll('#homeCustomers [data-act-kind]').length>0", timeout=30000); pg.wait_for_timeout(500)
    pg.goto(B + '/#homePanel'); pg.wait_for_timeout(800); go_home()
    actchip = lambda k: f'[data-act-box="renewal"] [data-act-pick="{k}"]'
    nrows = lambda: pg.locator('#rnRows tr[data-rid]:not(.rn-minor)').count()
    def settle(): pg.wait_for_timeout(1400)
    chip = lambda: pg.inner_text('#rnColFilterBar') if pg.is_visible('#rnColFilterBar') else ''
    udl = lambda: pg.evaluate("(document.querySelector('input[name=rnUdl]:checked')||{}).value")
    cats = lambda: pg.eval_on_selector_all('#rnFilters input[name=rnCat]:checked', 'x=>x.map(e=>e.value)')
    shw = lambda: pg.inner_text('#rnShowing')
    said = lambda: pg.evaluate("(document.getElementById('crmAnnounce')||{}).textContent||''")
    custs = lambda: sorted(set(pg.eval_on_selector_all('#rnRows tr[data-rid]:not(.rn-minor) .rn-cust', 'x=>x.map(e=>e.textContent)')))
    def land(name):
        pg.click(f'#homeCustomers [data-act-kind][data-customer="{name}"]'); settle()

    print('1) Landing – samme linjer som tallet, alt synligt:')
    land(A)
    check(pg.evaluate('document.body.dataset.view') == 'renewal', 'Kunden åbner Fornyelsesoverblikket')
    check(nrows() == want['both'][A] == 3 and custs() == [A], f'Samme antal som kassen (begge statusser): {nrows()} / {want["both"][A]}')
    check(('Kunde: ' + A) in chip() and pg.locator('#rnColFilterBar [data-remove=customer]').get_attribute('aria-label') == 'Fjern firmafilteret ' + A,
          f'Kundemærket "Kunde: <navn> ✕" (#213) ({chip()!r})')
    check(udl() == 'exp90' and pg.is_checked('#rnFilters input[name=rnUdl][value=exp90]'), f'Udløb: "Udløbet eller inden 90 dage" er valgt og synligt ({udl()})')
    check(sorted(cats()) == ['in_progress', 'none'], f'Status = kassens valg ({cats()})')
    check('udløbet eller inden 90 dage' in shw() and ('kun ' + A + ' · fra Min uge') in shw(), f'Antal-linjen ({shw()!r})')
    cnt = pg.inner_text('#rnCount')
    check('Fra Min uge' not in cnt and 'Nulstil for at fjerne' not in cnt and re.search(r'\b3 linjer', cnt), f'Under tabellen: kun det almindelige antal ({cnt!r})')
    check(pg.evaluate("document.activeElement.id") == 'rnMain', 'Fokus på listen (#rnMain)')
    check(said() == f'Viser 3 linjer for {A}. Udløbet eller inden 90 dage.', f'Oplæsning ({said()!r})')
    lbls = pg.eval_on_selector_all('#rnFilters input[name=rnUdl]', 'x=>x.map(e=>e.closest("label").textContent.trim().replace(/\\s+\\d+$/,""))')
    check(lbls[:6] == ['Alle', 'Inden 90 dage', 'Udløbet eller inden 90 dage', 'Næste 12 mdr.', 'Udløbet – kan vindes tilbage', 'Senere end 12 mdr.'],
          f'Rækkefølgen under Udløb ({lbls[:6]})')
    n_exp = pg.evaluate("(document.querySelector('[data-fc=\"udl:exp90\"]')||{}).textContent||''")
    check(n_exp.strip() == '3', f'Antal ved den nye værdi = listen ({n_exp!r})')
    for pick, n in (('none', 2), ('in_progress', 1)):
        go_home()
        for k in ('none', 'in_progress'):
            on = pg.get_attribute(actchip(k), 'aria-pressed') == 'true'
            if on != (k == pick): pg.click(actchip(k))
        land(A)
        check(nrows() == want[pick][A] == n and cats() == [pick] and udl() == 'exp90', f'Kun {pick}: {nrows()} / {want[pick][A]} linjer, status {cats()}')
    go_home()
    for k in ('none', 'in_progress'):
        if pg.get_attribute(actchip(k), 'aria-pressed') != 'true': pg.click(actchip(k))
    land(A)

    print('2) Periodeskift – kunden bliver, perioden gælder:')
    pg.check('#rnFilters input[name=rnUdl][value=""]'); settle()
    check(('Kunde: ' + A) in chip() and nrows() == 5 and custs() == [A] and sorted(cats()) == ['in_progress', 'none'],
          f'Alle: kundens åbne linjer, også fremtidige (dag 91 og 200) – status uændret ({nrows()})')
    check('fra Min uge' in shw() and 'udløbet eller' not in shw(), f'Antal-linjen: ingen periode ved Alle, "fra Min uge" står ({shw()!r})')
    pg.check('#rnFilters input[name=rnUdl][value="12m"]'); settle()
    check(('Kunde: ' + A) in chip() and nrows() >= 3 and custs() == [A] and 'næste 12 mdr.' in shw(), f'Næste 12 mdr.: kunden bliver ({nrows()}, {shw()!r})')
    pg.check('#rnFilters input[name=rnUdl][value="later"]'); settle()
    st_txt = pg.inner_text('#rnRows')
    check(f'Ingen linjer for {A} passer til de øvrige filtre.' in st_txt and pg.locator('#rnEmptyFirm').count() == 1, f'Senere end 12 mdr. uden linjer: tom tilstand (#213) ({st_txt!r})')

    print('3) Statusskift – kunden og perioden bliver:')
    pg.check('#rnFilters input[name=rnUdl][value=exp90]'); settle()
    pg.check('#rnFilters input[name=rnCat][value=booked]'); settle()
    check(('Kunde: ' + A) in chip() and udl() == 'exp90' and nrows() == 4 and 'fra Min uge' in shw(), f'Booket slået til: den bookede linje kommer med ({nrows()})')
    pg.uncheck('#rnFilters input[name=rnCat][value=booked]'); settle()

    print('4) ✕ på kundemærket – kun kunden fjernes:')
    pg.click('#rnColFilterBar [data-remove=customer]'); settle()
    check('Kunde:' not in chip() and udl() == 'exp90' and sorted(cats()) == ['in_progress', 'none'] and custs() == sorted([A, BR]) and nrows() == 4,
          f'Periode og status bliver, alle kunders linjer ({custs()}, {nrows()})')
    check('fra Min uge' not in shw(), f'"fra Min uge" er væk ({shw()!r})')
    check(said().startswith('Firmafilteret er fjernet. Viser 4 linjer.'), f'Oplæsning ({said()!r})')
    pg.locator('#rnRows .rn-cust', has_text=A).first.click(); settle()
    check(('Kunde: ' + A) in chip() and 'fra Min uge' not in shw(), 'Firmaklik bagefter er et almindeligt firmafilter (ikke "fra Min uge")')

    print('5) Nulstil – alt ryddes:')
    go_home(); land(A)
    pg.click('#rnReset'); settle()
    check('Kunde:' not in chip() and udl() == '' and cats() == [] and 'fra Min uge' not in shw(), 'Kunde, periode og status er væk')
    go_home(); land(A)
    pg.click('a.nav-item[href="#homePanel"]'); pg.wait_for_timeout(600); pg.click('a.nav-item[href="#renewalPanel"]'); settle()
    check('fra Min uge' not in shw() and ('Kunde: ' + A) in chip(), f'Siden forladt: "fra Min uge" er væk, kundemærket er et almindeligt filter ({shw()!r})')

    print('6) "Udløbet eller inden 90 dage" valgt manuelt uden kunde:')
    pg.click('#rnReset'); settle()
    pg.check('#rnFilters input[name=rnUdl][value=exp90]'); settle()
    srv = call('GET', '/api/renewal?' + urllib.parse.urlencode({'view': 'counts', 'udl': 'exp90'}), profile=ADMIN)[1]
    check(nrows() == srv.get('total') == 5 and 'Kunde:' not in chip() and 'udløbet eller inden 90 dage' in shw(), f'Samme regel uden kunde ({nrows()} / {srv.get("total")})')

    print('7) 375 px:')
    pg.click('#rnReset'); settle(); go_home()
    pg.set_viewport_size({'width': 375, 'height': 800}); pg.wait_for_timeout(500)
    pg.click(f'#homeCustomers [data-act-kind][data-customer="{A}"]') if pg.is_visible(f'#homeCustomers [data-act-kind][data-customer="{A}"]') else pg.evaluate("window.rnGo({customer:%s,to:%s,cats:['none','in_progress'],kc:true})" % (json.dumps(A), json.dumps(D(90).isoformat())))
    settle()
    sw = pg.evaluate('document.documentElement.scrollWidth<=window.innerWidth+1')
    check(sw and nrows() == 3 and 'udløbet eller inden 90 dage' in shw(), f'Ingen vandret rulning, perioden ses i antal-linjen uden at åbne skuffen ({shw()!r})')
    xb = pg.locator('#rnColFilterBar [data-remove=customer]').bounding_box() or {}
    check(xb.get('width', 0) >= 44 and xb.get('height', 0) >= 44, f'✕ er mindst 44 × 44 px ({xb})')
    check(not errs, f'Ingen JavaScript-fejl ({errs[:2]})')
    br.close()

print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
