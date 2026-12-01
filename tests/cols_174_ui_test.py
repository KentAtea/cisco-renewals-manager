"""#174 (Del 1 af #173): rene Cisco-visninger og kolonnevalg med alle CCW-R-kolonner – brugerfladen.
Cisco Service, Licenser og Subscriptions: ingen PMC-/Navision-kolonner, -filtre eller -kort; PMC-fravalgte linjer vises;
standardkolonner (Start og Slut i alle tre); "Kolonner …" med alle Cisco-kolonner i grupper, søgning (dansk og Ciscos navn),
ingen træf, Escape (først søgefeltet, så menuen), kolonner kun fra originalrækken (vises uden filtertragt), Gendan standard,
gemt valg med pmc/nav uden fejl; hjælpeteksterne med link; Kundekartotekets fane med standardkolonnerne; Find enhed med det
røde mærke "Fravalgt via PMC", der ikke skjuler enheden; 375 px uden vandret rulning.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data (testdata/synth_*
og en opdigtet CCW-R-fil, TESTKUNDE …, example.com; Anna = administrator). Kør fra repo-roden: python tests/cols_174_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import sys, os, io, json, re, sqlite3, urllib.request, urllib.parse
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
ADMIN = 'Anna'
if call('GET', '/api/pmc', profile=ADMIN)[1].get('total'):
    sys.exit('Testen kræver en tom database (start serveren i en mappe uden renewals.db).')
cols = lambda view: call('GET', '/api/me/cols?view=' + view, profile=ADMIN)[1]

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
# PMC-ark: de første 5 enheder har Servicetilstand = Fravalgt
wb = openpyxl.load_workbook('testdata/synth_pmc.xlsx'); ws = wb.active
for r in range(2, 7): ws.cell(r, 5).value = 'Fravalgt'
pmc_blob = io.BytesIO(); wb.save(pmc_blob)
# Service: opdigtet CCW-R-fil med Ciscos 105 overskrifter; samme serie-/instansnumre som PMC-arket; også kolonner uden eget felt
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def line(i):
    return {'Product /Offer Name': 'C9300-48P', 'Description': 'TESTSWITCH', 'Subscription ID/Contract Number': str(90_000_000 + i // 10), 'Status': 'ACTIVE',
            'Start Date': '16-Jun-2026', 'End Date': '15-Jun-2027', 'Ship Date': '01-Mar-2021', 'PAK/Serial Number': 'TST%08d' % i,
            'Instance Number': str(7_000_000_000 + i), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
            'End Customer ID': str(9100 + i % 2), 'End Customer Name': 'TESTKUNDE %s A/S' % ('OMEGA', 'SIGMA')[i % 2],
            'End Customer GU': 'GU%d' % (9100 + i % 2), 'End Customer GU Name': ('TESTKONCERN OMEGA', 'TESTKONCERN SIGMA')[i % 2],
            'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1', 'Site URL': 'https://example.com/%d' % i}
def service_file(extra=None):
    b = io.BytesIO(); xw = xlsxwriter.Workbook(b, {'in_memory': True}); xs = xw.add_worksheet('LineDetails')
    xs.write_row(0, 0, ['Report']); xs.write_row(2, 0, ['Date', '29-Oct-2026']); xs.write_row(4, 0, HDR)
    for n in range(60): xs.write_row(5 + n, 0, [{**line(n), **(extra(n) if extra else {})}.get(h, '') for h in HDR])
    xw.close(); return b.getvalue()
def import_ccwr(name, blob, cat):
    st, pv = call('POST', '/api/ccwr/preview', raw=blob, profile=ADMIN, headers={'X-Filename': name})
    return call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': name, 'force_category': cat}, ADMIN)[0] if st == 200 else st
ok = [call('POST', '/api/pmc/import', raw=pmc_blob.getvalue(), profile=ADMIN, headers={'X-Filename': 'synth_pmc_174.xlsx'})[0]]
for name, blob, cat in [('synth_service_174.xlsx', service_file(), 'service')] + [(n, open(os.path.join('testdata', n), 'rb').read(), c) for n, c in
                        (('synth_ccwr_licenses.xlsx', 'license'), ('synth_ccwr_subscriptions.xlsx', 'subscription'))]:
    ok.append(import_ccwr(name, blob, cat))
check(ok == [200] * 4, f'PMC-ark og tre CCW-R-filer importeret ({ok})')
svc = call('GET', '/api/ccwr?category=service', profile=ADMIN)[1]
check(svc['total'] == 60 and 'Site URL' in svc['raw_cols'], f'Alle 60 Cisco-linjer vises – også de 5 fravalgte i PMC ({svc["total"]}); ekstra kolonner {svc["raw_cols"]}')

STD = {'service': ['Kunde', 'Produkt', 'Serienummer', 'Instans', 'Serviceniveau', 'Kontrakt', 'Start', 'Slut', 'Last Date of Support', 'Status'],
       'license': ['Kunde', 'Produkt', 'Licenstype', 'Subscription / kontrakt', 'Start', 'Slut', 'Status', 'Antal', 'Smart Account'],
       'subscription': ['Kunde', 'Produkt', 'Subscription ID', 'Type', 'Start', 'Slut', 'Status', 'Antal']}
NAV = {'service': '#ciscoServicePanel', 'license': '#ciscoLicensePanel', 'subscription': '#ciscoSubPanel'}
os.makedirs('shots', exist_ok=True)
# #295 PR A2: Kundekartoteket bygger på Navision-debitorer – koncernens Cisco-konto placeres på en opdigtet debitor (E7)
sys.path.insert(0, os.path.abspath('tests'))
import kk_seed
kk_seed.place(os.path.abspath('renewals.db'), {'91000': ('TESTKONCERN OMEGA', ['9100']), '91001': ('TESTKONCERN SIGMA', ['9101'])})
call('GET', '/api/renewal?limit=1', profile=ADMIN)

with sync_playwright() as p:
    br = p.chromium.launch()
    def browser(width=1500, height=900):
        ctx = crm_login.browser_context(br, viewport={'width': width, 'height': height})
        ctx.add_init_script("if(!sessionStorage.getItem('crm174')){localStorage.setItem('crm_show_collection_modules','1');localStorage.setItem('crm_me',%s);sessionStorage.setItem('crm174','1')}" % json.dumps(ADMIN))
        pg = ctx.new_page(); pg.errs = []; pg.on('pageerror', lambda e: pg.errs.append(str(e)))
        pg.goto(B); pg.wait_for_timeout(1200)
        return ctx, pg
    T = lambda cat: '#ccwr_%s_table' % cat
    M = lambda cat: '#ccwr_%s_colsMenu' % cat
    def openv(pg, cat):
        crm_login.nav(pg, NAV[cat])   # #190: på smal skærm via Menu
        pg.wait_for_function("t=>{const r=document.querySelectorAll(t+'>tbody>tr');return r.length>1||(r.length===1&&!/Henter/.test(r[0].innerText))}", arg=T(cat), timeout=30000)
        pg.wait_for_timeout(700)
    heads = lambda pg, t: pg.eval_on_selector_all(t + '>thead>tr>th', 'x=>x.filter(e=>getComputedStyle(e).display!=="none").map(e=>(e.querySelector(".cf-head>span")||e).textContent.trim())')
    allheads = lambda pg, t: pg.eval_on_selector_all(t + '>thead>tr>th', 'x=>x.map(e=>(e.querySelector(".cf-head>span")||e).textContent.trim())')
    def menu(pg, cat, show=True):
        if pg.is_visible(M(cat)) != show: pg.click('#ccwr_%s_cols' % cat); pg.wait_for_timeout(250)

    ctx, pg = browser()
    print('1) Rene Cisco-visninger og standardkolonner:')
    for cat in ('service', 'license', 'subscription'):
        openv(pg, cat)
        h = heads(pg, T(cat))
        check(h == STD[cat], f'{cat}: standardkolonnerne (Start og Slut med) {h}')
        ah = allheads(pg, T(cat))
        check(not {'PMC', 'Navision'} & set(ah), f'{cat}: ingen PMC- eller Navision-kolonne – heller ikke som tilvalg ({len(ah)} kolonner i alt)')
        txt = pg.inner_text(NAV[cat])
        check('Fravalgt i Navision' not in txt and pg.locator(f'#ccwr_{cat}_optout').count() == 0, f'{cat}: ingen vælger eller kort for fravalg i Navision')
    openv(pg, 'service')
    check('af 60' in pg.inner_text('#ccwr_service_count'), 'Cisco Service: alle 60 linjer – også de PMC-fravalgte')
    hint = pg.inner_text('#ciscoServicePanel > p.hint')
    check(hint.startswith('Hardware og servicekontrakter præcis som i Ciscos CCW-R-eksport – også linjer, teamet har fravalgt.') and 'Opdateres ved' not in hint,
          'Cisco Service: ny hjælpetekst')
    lic_hint = pg.evaluate("document.querySelector('#ciscoLicensePanel > p.hint').textContent")
    sub_hint = pg.evaluate("document.querySelector('#ciscoSubPanel > p.hint').textContent")
    check(lic_hint.startswith('Tidsbegrænsede licenser (Term Software) præcis som') and sub_hint.startswith('Ciscos subscription-linjer præcis som i CCW-R-eksporten.'),
          'Cisco Licenser og Subscriptions: nye hjælpetekster')
    pg.click('#ciscoServicePanel > p.hint a.ccwr-go'); pg.wait_for_timeout(900)
    check(pg.is_visible('#renewalPanel'), 'Linket "Fornyelsesoverblikket" åbner Fornyelsesoverblikket')

    print('2) "Kolonner …" med alle Cisco-kolonner:')
    openv(pg, 'service'); menu(pg, 'service')
    check(pg.evaluate("document.activeElement&&document.activeElement.matches('[data-cols-q]')"), 'Fokus lander i søgefeltet, når menuen åbner')
    n_all = len(allheads(pg, T('service')))
    cnt = pg.inner_text(M('service') + ' [data-cols-count]')
    check(cnt == f'10 af {n_all} kolonner vises' and n_all == 50 + 1 + 1, f'Antal: "{cnt}" (50 Cisco-felter + 1 ekstra kolonne fra filen + Listepris (GPL, #347))')
    grp = pg.eval_on_selector_all(M('service') + ' [data-grp-btn]', 'b=>b.map(x=>[x.innerText.trim(),x.getAttribute("aria-expanded")])')
    check([g[0].split(' (')[0] for g in grp] == ['Standardkolonner', 'Kunde og partner', 'Produkt', 'Kontrakt og ordre', 'Datoer', 'Enhed og status', 'Pris', 'Øvrige Cisco-kolonner'],
          f'Grupperne i designspecens rækkefølge ({len(grp)})')
    check(grp[0] == ['Standardkolonner (9 af 9)', 'true'] and all(g[1] == 'false' for g in grp[1:]), f'Standardkolonner er åben, resten lukket ({grp[0]}, {grp[1]})')
    names = pg.eval_on_selector_all(M('service') + ' label.crm-opt', 'x=>x.map(e=>e.querySelector("input").dataset.col)')
    check(len(names) == len(set(names)) == n_all - 1, 'Hver Cisco-kolonne står kun ét sted (Kunde er fast)')
    std_cisco = pg.eval_on_selector_all(M('service') + ' [data-grp=std] .crm-cisco', 'x=>x.map(e=>e.textContent)')
    check('PAK/Serial Number' in std_cisco and 'Start Date' in std_cisco, 'Ciscos overskrift står ved det danske navn')
    q = M('service') + ' [data-cols-q]'
    pg.fill(q, 'serial'); pg.wait_for_timeout(150)
    vis = pg.eval_on_selector_all(M('service') + ' label.crm-opt', 'x=>x.filter(e=>e.offsetParent).map(e=>e.querySelector("input").dataset.col)')
    check(set(vis) == {'serial', 'parent_serial'} and pg.inner_text(M('service') + ' [data-cols-count]') == '2 kolonner matcher',
          f'Søgning på Ciscos navn ("serial") finder Serienummer og Parent PAK/Serial Number ({vis})')
    check(pg.is_visible(M('service') + ' [data-grp=unit] [data-col=parent_serial]') and pg.is_hidden(M('service') + ' [data-grp=price]'),
          'Grupper med træf foldes ud, grupper uden træf skjules')
    pg.fill(q, 'slut'); pg.wait_for_timeout(150)
    vis = pg.eval_on_selector_all(M('service') + ' label.crm-opt', 'x=>x.filter(e=>e.offsetParent).map(e=>e.querySelector("input").dataset.col)')
    check(vis == ['end'], f'Søgning på dansk navn ("slut") ({vis})')
    pg.fill(q, 'zzqq'); pg.wait_for_timeout(150)
    check(pg.inner_text(M('service') + ' [data-cols-none]') == 'Ingen kolonner matcher «zzqq».', 'Ingen træf vises med søgeordet')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(150)
    check(pg.is_visible(M('service')) and pg.input_value(q) == '', 'Escape tømmer først søgefeltet – menuen er stadig åben')
    grp2 = pg.eval_on_selector_all(M('service') + ' [data-grp-btn]', 'b=>b.map(x=>x.getAttribute("aria-expanded"))')
    check(grp2 == [g[1] for g in grp] and pg.inner_text(M('service') + ' [data-cols-count]') == cnt, 'Tømmes feltet, står grupperne som før')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(150)
    check(not pg.is_visible(M('service')) and pg.evaluate('document.activeElement&&document.activeElement.id') == 'ccwr_service_cols', 'Escape igen lukker menuen; fokus til knappen')

    print('3) Slå kolonner til – også fra en lukket gruppe og fra originalrækken:')
    menu(pg, 'service')
    pg.click(M('service') + ' [data-grp-btn=dates]'); pg.wait_for_timeout(100)
    pg.screenshot(path='shots/cols_174_menu.png')
    check(pg.get_attribute(M('service') + ' [data-grp-btn=dates]', 'aria-expanded') == 'true', 'En gruppe foldes ud med et klik (aria-expanded)')
    pg.check(M('service') + ' input[data-col=ship_date]'); pg.wait_for_timeout(500)
    h = heads(pg, T('service'))
    check(h[-1] == 'Ship Date' and 'Kolonnen Ship Date vises' in pg.inner_text('#crmAnnounce'), f'Ship Date vises efter standardkolonnerne og læses op ({h[-2:]})')
    check(pg.locator(T('service') + ' th[data-col=ship_date]').count() == 1, 'Den nye kolonne kan filtreres/sorteres (filtertragt)')
    pg.click(M('service') + ' [data-grp-btn=raw]'); pg.check(M('service') + ' input[data-col="raw:Site URL"]'); pg.wait_for_timeout(500)
    cell = pg.evaluate("(()=>{const t=document.querySelector('#ccwr_service_table'),i=[...t.tHead.rows[0].cells].findIndex(c=>c.textContent.trim()==='Site URL');return t.tBodies[0].rows[0].cells[i].textContent})()")
    check(heads(pg, T('service'))[-1] == 'Site URL' and cell.startswith('https://example.com/'), f'En kolonne, der kun findes i Ciscos originalrække, vises ({cell})')
    check(pg.evaluate("[...document.querySelectorAll('#ccwr_service_table th')].find(c=>c.textContent.trim()==='Site URL').dataset.col") is None,
          'Den har ingen filtertragt (kun visning i Del 1)')
    check(pg.inner_text(M('service') + ' [data-grp-btn=raw]').endswith('(1 af 1)') and pg.inner_text(M('service') + ' [data-cols-count]') == f'12 af {n_all} kolonner vises',
          'Gruppetal og antal følger med')
    saved = cols('ccwr_service')['cols']
    check('ship_date' in saved and 'raw:Site URL' in saved, f'Valget er gemt på Annas profil ({saved[-2:]})')
    pg.keyboard.press('Escape')
    pg.reload(); pg.wait_for_timeout(1200); openv(pg, 'service')
    check(heads(pg, T('service'))[-2:] == ['Ship Date', 'Site URL'], 'Valget gælder efter genåbning')
    menu(pg, 'service'); pg.click(M('service') + ' [data-cols-reset]'); pg.wait_for_timeout(600)
    check(heads(pg, T('service')) == STD['service'] and cols('ccwr_service')['saved'] is False, 'Gendan standard viser standardkolonnerne og fjerner valget')
    pg.keyboard.press('Escape')

    print('4) Et valg gemt før #174 med pmc/nav:')
    db = os.path.abspath('renewals.db')
    with sqlite3.connect(db) as c:
        c.execute("INSERT INTO user_prefs(employee_id,key,value) VALUES(?,?,?) ON CONFLICT(employee_id,key) DO UPDATE SET value=excluded.value",
                  (emps[ADMIN], 'cols.ccwr_service', json.dumps(['product', 'serial', 'pmc', 'nav', 'po'])))
    pg.reload(); pg.wait_for_timeout(1200); openv(pg, 'service')
    check(heads(pg, T('service')) == ['Kunde', 'Produkt', 'Serienummer', 'PO'], f'Det gemte valg vises; pmc/nav ignoreres uden besked ({heads(pg, T("service"))})')
    check(cols('ccwr_service')['cols'] == ['product', 'serial', 'pmc', 'nav', 'po'], 'Intet andet i profilen ændres ved visningen')
    check(not pg.errs, f'Ingen JS-fejl ({pg.errs[:2]})')
    menu(pg, 'service'); pg.click(M('service') + ' [data-cols-reset]'); pg.wait_for_timeout(500); pg.keyboard.press('Escape')

    print('4b) Ny import med en ekstra Cisco-kolonne bevarer søgning, filtre og sortering (review af PR #176, P2):')
    openv(pg, 'service')
    pg.fill('#ccwr_service_q', 'TESTKUNDE OMEGA'); pg.wait_for_timeout(1200)
    pg.select_option('#ccwr_service_status', 'ACTIVE'); pg.wait_for_timeout(1200)
    pg.select_option('#ccwr_service_stale', 'all'); pg.wait_for_timeout(1200)
    pg.click('#ccwr_service_table th[data-col=contract]'); pg.wait_for_selector('.cf-pop:not([hidden]) .cf-search')
    pg.fill('.cf-pop .cf-search', '90000002'); pg.wait_for_timeout(900); pg.click('.cf-pop .cf-ok'); pg.wait_for_timeout(1200)
    pg.click('#ccwr_service_table th[data-col=serial]'); pg.wait_for_selector('.cf-pop:not([hidden]) [data-act=desc]')
    pg.click('.cf-pop [data-act=desc]'); pg.wait_for_timeout(1200)
    first = lambda: pg.evaluate("(()=>{const t=document.querySelector('#ccwr_service_table'),i=[...t.tHead.rows[0].cells].findIndex(c=>c.dataset.col==='serial');return [...t.tBodies[0].rows].map(r=>r.cells[i].textContent)})()")
    state = lambda: [pg.input_value('#ccwr_service_q'), pg.input_value('#ccwr_service_status'), pg.input_value('#ccwr_service_stale'),
                     pg.inner_text('#ccwr_service_count'), pg.inner_text('#ccwr_serviceColFilterBar'), first()]
    s0 = state()
    check(s0[3] == 'Viser 1–5 af 5' and s0[5][0] == 'TST00000028' and 'Kontrakt' in s0[4] and 'Sorteret' in s0[4], f'Udgangspunkt: 5 linjer, sorteret faldende ({s0[3]}, {s0[5][:2]})')
    st = import_ccwr('synth_service_174_v2.xlsx', service_file(lambda n: {'Carton ID': 'CARTON-%d' % n}), 'service')
    check(st == 200 and 'Carton ID' in call('GET', '/api/ccwr?category=service', profile=ADMIN)[1]['raw_cols'], 'Ny import med den ekstra kolonne "Carton ID"')
    pg.click('a.nav-item[href="#ciscoLicensePanel"]'); pg.wait_for_timeout(800)
    pg.click('a.nav-item[href="#ciscoServicePanel"]'); pg.wait_for_timeout(2500)
    check(pg.locator(M('service') + ' input[data-col="raw:Carton ID"]').count() == 1, 'Tabellen er bygget igen med den nye kolonne i kolonnevalget')
    s1 = state()
    check(s1[:3] == s0[:3], f'Søgning og filtre er bevaret ({s1[:3]})')
    check(s1[4] == s0[4], f'Kolonnefilter og sortering er bevaret ({s1[4]!r})')
    check(s1[3] == s0[3] and s1[5] == s0[5], f'Samme udsnit og rækkefølge som før importen ({s1[3]}, {s1[5][:2]})')
    check(pg.evaluate("document.querySelector('#ccwr_service_table th[data-col=serial] .cf-sort').textContent") == '↓', 'Sorteringspilen vises stadig')
    pg.click('#ccwr_service_reset'); pg.wait_for_timeout(1200)
    check('af 60' in pg.inner_text('#ccwr_service_count'), 'Nulstil fjerner stadig alle filtre')
    check(not pg.errs, f'Ingen JS-fejl ({pg.errs[:2]})')

    print('4c) Ekstra Cisco-kolonner, mens listen beregnes efter opstart (review AFL-179-5, P1):')
    call('POST', '/api/me/cols', {'view': 'ccwr_service', 'cols': ['product', 'serial', 'raw:Site URL']}, ADMIN)
    pend = {'on': True, 'n': 0, 'after': 0}
    def hold(route):   # som lige efter opstart: listen over ekstra kolonner er ikke beregnet, indtil testen siger, den er klar
        resp = route.fetch(); body = resp.json()
        if pend['on']:
            pend['n'] += 1; body['raw_cols'] = []; body['raw_pending'] = True
        else:
            pend['after'] += 1
        route.fulfill(response=resp, json=body)
    pg.route('**/api/ccwr?*', hold)
    pg.reload(); pg.wait_for_timeout(1200); openv(pg, 'service')
    check(pg.locator(M('service') + ' input[data-col="raw:Site URL"]').count() == 0 and 'Site URL' not in heads(pg, T('service')),
          'Mens listen beregnes, findes den ekstra kolonne endnu ikke på siden')
    menu(pg, 'service'); pg.uncheck(M('service') + ' input[data-col=serial]'); pg.wait_for_timeout(600); pg.keyboard.press('Escape')
    saved = cols('ccwr_service')['cols']
    check('serial' not in saved and 'raw:Site URL' in saved, f'Et flueben i mellemtiden fjerner ikke den gemte ekstra kolonne ({saved})')
    pend['on'] = False   # listen er nu beregnet – brugeren gør ingenting
    try:
        pg.wait_for_function("()=>document.querySelector('#ccwr_service_colsMenu input[data-col=\"raw:Site URL\"]')", timeout=15000)
    except Exception:
        pass
    pg.wait_for_timeout(800)
    check(pend['n'] >= 1 and pend['after'] >= 1 and heads(pg, T('service')) == ['Kunde', 'Produkt', 'Site URL'],
          f'Når listen er klar, henter siden selv igen, og det gemte valg vises med den ekstra kolonne ({heads(pg, T("service"))})')
    pg.unroute('**/api/ccwr?*')
    menu(pg, 'service'); pg.click(M('service') + ' [data-cols-reset]'); pg.wait_for_timeout(500); pg.keyboard.press('Escape')
    check(not pg.errs, f'Ingen JS-fejl ({pg.errs[:2]})')

    print('5) Kundekartoteket:')
    pg.click('a.nav-item[href="#customerPanel"]'); pg.wait_for_timeout(1500)
    pg.fill('#kcSearch', 'TESTKONCERN OMEGA'); pg.wait_for_timeout(900); pg.click('#kcList .kc-item'); pg.wait_for_timeout(1200)
    pg.click('#kcDetail [data-kctab="service"]')
    pg.wait_for_function("()=>{const t=document.querySelector('#kcPaneData .pmc-table');return t&&t.tBodies[0].rows.length&&!/Henter/.test(t.tBodies[0].innerText)}", timeout=30000)
    kh = pg.eval_on_selector_all('#kcPaneData .pmc-table>thead>tr>th', 'x=>x.filter(e=>getComputedStyle(e).display!=="none").map(e=>(e.querySelector(".cf-head>span")||e).textContent.trim())')
    check(kh == STD['service'], f'Fanen Service viser visningens standardkolonner uden PMC/Navision ({kh})')
    check(pg.locator('#kcPaneData details.crm-pop').count() == 0, 'Fanen har intet kolonnevalg (som #165)')
    pager = pg.inner_text('#kcPaneData .pmc-pager')
    check('af 30' in pager, f'Fanen viser koncernens linjer – også de PMC-fravalgte ({pager!r})')

    print('6) Find enhed:')
    pg.fill('#findInput', 'TST00000001'); pg.press('#findInput', 'Enter'); pg.wait_for_selector('#findBody .find-row', timeout=20000)
    tag = pg.locator('#findBody .find-tag.pmc-out').first
    check(tag.count() == 1 and tag.inner_text() == 'Fravalgt via PMC', 'Mærket "Fravalgt via PMC" vises på Cisco-linjen')
    bg = tag.evaluate('e=>getComputedStyle(e).backgroundColor'); fg = tag.evaluate('e=>getComputedStyle(e).color')
    check(bg == 'rgb(249, 222, 223)', f'Mærket er rødt – statusfarven for fravalg ({bg}, {fg})')
    check('Enheden vises stadig i Cisco-visningerne' in (tag.get_attribute('title') or '') and 'Fravalgt via PMC' in (tag.get_attribute('aria-label') or ''),
          'Hjælpetekst ved mus og skærmlæser')
    body = pg.inner_text('#findBody')
    check('skjult som standard' not in body and 'Navision: Fravalgt' not in body, 'Den gamle tekst om "skjult som standard" er væk')
    pg.click('#findBody [data-go=ccwr]'); pg.wait_for_timeout(1500)
    check(pg.is_visible('#ciscoServicePanel') and 'af 1' in pg.inner_text('#ccwr_service_count') and pg.input_value('#ccwr_service_q') == 'TST00000001',
          '"Vis" åbner Cisco Service med enheden – mærket skjuler eller filtrerer intet')
    check(not pg.errs, f'Ingen JS-fejl ({pg.errs[:2]})')
    ctx.close()

    print('7) Smal skærm (375 px):')
    ctx, pg = browser(375, 800)
    for cat in ('service', 'license', 'subscription'):
        openv(pg, cat)
        before = pg.evaluate('document.documentElement.scrollWidth')
        menu(pg, cat)
        r = pg.evaluate(f"(()=>{{const m=document.querySelector('{M(cat)}'),r=m.getBoundingClientRect(),b=m.querySelector('[data-cols-reset]').getBoundingClientRect(),q=m.querySelector('[data-cols-q]').getBoundingClientRect();return [Math.round(r.left),Math.round(r.right),innerWidth,document.documentElement.scrollWidth,Math.round(r.height),innerHeight,b.bottom<=r.bottom+1,q.top>=r.top]}})()")
        check(r[0] >= 0 and r[1] <= r[2] and r[3] <= r[2] and before <= r[2], f'{cat}: menuen er inden for skærmen, siden ruller ikke vandret ({r[:4]}, før {before})')
        check(r[4] <= 0.6 * r[5] + 2 and r[6] and r[7], f'{cat}: højst 60 % af skærmen; søgefelt øverst og Gendan standard nederst kan nås ({r[4]}/{r[5]})')
        hh = pg.eval_on_selector_all(M(cat) + ' [data-grp-btn], ' + M(cat) + ' [data-grp=std] label.crm-opt', 'x=>Math.min(...x.map(e=>e.getBoundingClientRect().height))')
        check(hh >= 44, f'{cat}: gruppeknapper og flueben er mindst 44 px høje ({hh})')
        if cat == 'service':
            d = pg.evaluate(f"getComputedStyle(document.querySelector('{M(cat)} [data-grp=std] .crm-optname')).flexDirection")
            check(d == 'column', 'Ciscos navn står under det danske navn')
            pg.screenshot(path='shots/cols_174_375.png')
        pg.keyboard.press('Escape')
    check(not pg.errs, f'Ingen JS-fejl ({pg.errs[:2]})')
    ctx.close()
    br.close()

print()
if fails: print(f'{len(fails)} FEJL'); sys.exit(1)
print('Alle kontroller bestået.')
