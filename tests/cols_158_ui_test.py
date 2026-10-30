"""#158: Fornyelsesoverblikkets 13 standardkolonner og kolonnevalg gemt pr. medarbejderprofil på serveren – i brugerfladen
og via /api/me/cols: standardudvalg og rækkefølge, til-/fravalg, genindlæsning, profilskift (også uden genindlæsning),
anden browser, Gendan standard, gammelt browservalg, tidligere perioder (skrivebeskyttet) og 375 px.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE KOLONNE A/S; Anna = administrator, Bo = Renewal, Carl = kun Se). Kør fra repo-roden:
python tests/cols_158_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import sys, os, io, json, re, datetime, urllib.request, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import qs, home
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
ADMIN, REN, VIEWER = 'Anna', 'Bo', 'Carl'
if call('GET', '/api/renewal?view=all', profile=ADMIN)[1].get('total'):
    sys.exit('Testen kræver en tom database (start serveren i en mappe uden renewals.db).')
T = datetime.date.today()
D = datetime.timedelta
DK = lambda x: x.strftime('%d-%m-%Y')
INST = lambda n: str(881580 + n)
# n: (start, udløb, ansvarlig, KAM, Status på kunden). 3 har ingen startdato hos Cisco. 4 bliver en tidligere periode.
LINES = {1: (T - D(300), T + D(65), 'Anna', 'Carl', ''), 2: (T - D(200), T + D(70), 'Bo', 'Anna', 'Afventer kunden'),
         3: (None, T + D(80), 'Bo', '', ''), 4: (T - D(100), T + D(75), 'Anna', 'Bo', 'Booket')}
NEW4 = LINES[4][1] + D(365)
STANDARD = ['', 'Kunde', 'Produkt', 'Serienummer', 'Instansnummer', 'Service', 'Startdato', 'Slutdato', 'Ansvarlig', 'KAM',
            'Status på kunden', 'Tilbudsbehandling', 'Kommentar', 'Tilbudsnr.']
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]

def ccwr(ends, name):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, n in enumerate(sorted(ends)):
        r = {'Product /Offer Name': 'C9300-24T', 'Subscription ID/Contract Number': '7%07d' % n, 'Status': 'ACTIVE', 'End Date': ends[n].strftime('%d-%b-%Y'),
             'Start Date': LINES[n][0].strftime('%d-%b-%Y') if LINES[n][0] else '', 'PAK/Serial Number': 'FOCK%04d' % n, 'Instance Number': INST(n),
             'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNTP', 'End Customer ID': '158', 'End Customer Name': 'TESTKUNDE KOLONNE A/S',
             'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
        ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
    wb.close()
    st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': name})
    st2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': name, 'force_category': 'service'}, ADMIN)
    return st == st2 == 200
def xlsx(sheet, headers, rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet(sheet); ws.write_row(0, 0, headers)
    for i, r in enumerate(rows):
        for j, h in enumerate(headers):
            v = r.get(h, '')
            ws.write_number(1 + i, j, v) if isinstance(v, (int, float)) else ws.write_string(1 + i, j, str(v))
    wb.close(); return b.getvalue()
xd = lambda d: (d - datetime.date(1899, 12, 30)).days
api = lambda prof=ADMIN, **a: call('GET', '/api/renewal?' + urllib.parse.urlencode(a), profile=prof)[1]
cols = lambda prof: call('GET', '/api/me/cols?view=renewal', profile=prof)

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[VIEWER], 'teams': ['renewal'], 'is_admin': False, 'perms': {'renewal': 'view'}}, ADMIN)
ok1 = ccwr({n: v[1] for n, v in LINES.items()}, 'svc.xlsx')
QS_H = list(qs.HEADERS.values())
PMC = xlsx('Data', QS_H + ['Kommentar', 'Status på kunden'], [
    {'TableName': 'Service', '[D Item Name]': 'C9300-24T', 'SerieNummer': 'FOCK%04d' % n, 'InstansId': INST(n), 'D Service Level': 'SNTP',
     '[D Item End Date]': xd(v[1]), 'Debitor Navn': 'TESTKUNDE KOLONNE A/S', 'Service Ansvarlig': v[2], 'KAM': v[3], 'Servicetilstand': 'Tilvalgt',
     '[Adjusted Opportunity]': 100 * n, 'Status på kunden': v[4]} for n, v in LINES.items()])
st3, _ = call('POST', '/api/pmc/import', raw=PMC, profile=ADMIN, headers={'X-Filename': 'PMC%20test.xlsx'})
rid = {r['instance']: r['rid'] for r in api(view='all', q='TESTKUNDE KOLONNE')['rows']}
st4, _ = call('POST', '/api/renewal/edit', {'rids': [rid[INST(4)]], 'field': 'customer_status', 'value': 'Booket', 'reason': 'Testårsag (opdigtet)',
                                            'build': api(view='all')['build']}, ADMIN)
ok2 = st4 == 200 and ccwr({**{n: v[1] for n, v in LINES.items()}, 4: NEW4}, 'svc2.xlsx')   # Cisco forlænger linje 4: den bookede periode bliver tidligere
check(ok1 and ok2 and st3 == 200, f'CCW-R-eksport, PMC-ark og Ciscos forlængelse indlæst ({st3})')
by = {r['instance']: r for r in api(view='all', q='TESTKUNDE KOLONNE')['rows']}
check(by[INST(1)]['start_iso'] == LINES[1][0].isoformat() and by[INST(3)]['start_iso'] == '' and by[INST(4)]['start_iso'] == LINES[4][0].isoformat(),
      'Serveren: Startdato fra netop linjens Cisco-række; uden dato hos Cisco er den tom')
check(by[INST(1)]['kam'] == 'Carl' and by[INST(2)]['kam'] == 'Anna' and by[INST(3)]['kam'] == '', 'Serveren: KAM fra PMC-arket (ingen QS)')
check(by[INST(1)]['service_level'] == 'SNTP' and by[INST(1)]['nav'] != 'SNTP', 'Service = Ciscos serviceniveau, ikke Servicetilstand (E)')
check(all('treatment' in r for r in by.values()), 'Tilbudsbehandling følger med hver linje')

print('1) /api/me/cols – serveren afgør profilen:')
check(cols(ADMIN) == (200, {'profile': 'Anna', 'saved': False, 'cols': None}), 'Intet gemt for Anna: standarden')
st, d, _, _ = crm_login.raw('POST', '/api/me/cols', {'view': 'renewal', 'cols': ['sel', 'customer', 'kam']})
check(st == 401, f'Uden login kan intet gemmes ({st})')   # #183: "uden profil" findes ikke længere – uden login 401
st, d = call('POST', '/api/me/cols', {'view': 'renewal', 'cols': ['kam'], 'id': emps[REN], 'employee_id': emps[REN], 'profile': REN}, VIEWER)
check(st == 200 and d['profile'] == 'Carl' and cols(REN)[1]['saved'] is False and cols(VIEWER)[1]['cols'] == ['kam'],
      'Et ID/navn fra browseren ignoreres – valget gemmes på den valgte profil; Carl (kun Se) må gemme sit eget')
st, _ = call('POST', '/api/me/cols', {'view': 'renewal', 'reset': True}, VIEWER)
check(st == 200 and cols(VIEWER)[1]['saved'] is False, 'Gendan standard via API')
st, _ = call('POST', '/api/me/cols', {'view': 'ukendt', 'cols': ['x']}, ADMIN)
check(st >= 400, f'Ukendte visninger kan ikke gemmes ({st})')   # #161: Subscriptions har nu sin egen visning ('subs')

with sync_playwright() as p:
    br = p.chromium.launch()
    def browser(prof, width=1500, old=None):
        ctx = crm_login.browser_context(br, viewport={'width': width, 'height': 900})
        init = "localStorage.setItem('crm_show_collection_modules','1');localStorage.setItem('crm.renewal.tab',JSON.stringify('team'));localStorage.setItem('crm_me',%s);" % json.dumps(prof)
        if old is not None: init += "localStorage.setItem('crm.cols.renewal',%s);" % json.dumps(json.dumps(old))
        ctx.add_init_script("if(!sessionStorage.getItem('crm158')){" + init + "sessionStorage.setItem('crm158','1')}")   # kun ved første åbning
        pg = ctx.new_page(); pg.errs = []; pg.on('pageerror', lambda e: pg.errs.append(str(e))); pg.on('dialog', lambda dl: dl.accept())
        pg.goto(B); pg.wait_for_timeout(1200); openp(pg)
        return ctx, pg
    def openp(pg):
        pg.click('a.nav-item[href="#renewalPanel"]')
        pg.wait_for_function("document.querySelectorAll('#rnTabs [data-tab=team]').length>0", timeout=30000)
        if pg.get_attribute('#rnTabs [aria-selected=true]', 'data-tab') != 'team': pg.click('#rnTabs [data-tab=team]')
        pg.wait_for_function("document.querySelectorAll('#rnRows tr[data-rid]').length>0", timeout=30000); pg.wait_for_timeout(900)
    heads = lambda pg: pg.eval_on_selector_all('#rnTable thead th', 'x=>x.filter(e=>getComputedStyle(e).display!=="none").map(e=>e.textContent.replace("▾","").trim())')
    def toggle(pg, key, on):
        if not pg.is_visible('#rnColsMenu'): pg.click('#rnCols')
        (pg.check if on else pg.uncheck)(f'#rnColsMenu input[data-col={key}]'); pg.wait_for_timeout(400)
    def reload(pg): pg.reload(); pg.wait_for_timeout(1200); openp(pg)

    print('2) Standardudvalg ved første åbning (Anna, intet gemt):')
    ctxA, pg = browser(ADMIN, old=['sel', 'customer', 'value', 'tags'])   # gammelt fælles browservalg fra før #158
    h = heads(pg)
    check(h == STANDARD, f'Præcis de 13 standardkolonner i aftalt rækkefølge efter markeringsfeltet ({h})')
    check(pg.evaluate("localStorage.getItem('crm.cols.renewal')") is None and cols(ADMIN)[1]['saved'] is False,
          'Et gammelt browservalg bruges ikke, overføres ikke til profilen og fjernes')
    pg.fill('#rnQ', 'FOCK0001'); pg.wait_for_timeout(1200)
    cells = pg.eval_on_selector_all('#rnRows tr[data-rid] td', 'x=>x.filter(e=>getComputedStyle(e).display!=="none").map(e=>e.innerText.trim())')
    check(cells[1].startswith('TESTKUNDE KOLONNE') and cells[5] == 'SNTP' and cells[6] == DK(LINES[1][0]) and cells[7].startswith(DK(LINES[1][1]))
          and cells[8].startswith('Anna') and cells[9] == 'Carl', f'Cellerne følger overskrifterne: Service, Startdato, Slutdato, Ansvarlig, KAM ({cells[:10]})')
    pg.fill('#rnQ', 'FOCK0003'); pg.wait_for_timeout(1200)
    check('ukendt' in pg.inner_text('#rnRows tr[data-rid] td:nth-child(7)'), 'Mangler Ciscos startdato: "ukendt" (ingen opfundet dato)')
    pg.fill('#rnQ', ''); pg.wait_for_timeout(1200)
    check(pg.locator('#rnRows tr[data-rid] input[data-sel]').count() >= 3, 'Markeringsfeltet er bevaret')
    pg.click('#rnCols'); pg.wait_for_timeout(200)
    note = pg.inner_text('#rnColsMenu [data-cols-note]')
    check('gemmes på din profil (Anna)' in note and pg.locator('#rnColsMenu input[data-col=customer]').count() == 0
          and pg.locator('#rnColsMenu input[data-col=product]').count() == 1, f'Menuen: valget gemmes på profilen; kun Kunde og markeringen er faste ({note!r})')
    allc = pg.eval_on_selector_all('#rnColsMenu input[data-col]', 'x=>x.map(e=>e.dataset.col)')
    check(all(k in allc for k in ('category', 'cisco_status', 'in_pmc', 'status_cat', 'value', 'nav', 'tags')), 'De øvrige kolonner kan vælges til')

    print('3) Til-/fravalg, genindlæsning og anden browser:')
    toggle(pg, 'value', True); toggle(pg, 'kam', False)
    h = heads(pg)
    check('Listepris (PMC)' in h and 'KAM' not in h, 'Til- og fravalg virker straks (også en standardkolonne)')
    check(cols(ADMIN)[1]['saved'] and 'value' in cols(ADMIN)[1]['cols'] and 'kam' not in cols(ADMIN)[1]['cols'], 'Valget er gemt på Annas profil på serveren')
    reload(pg)
    check(heads(pg) == h, 'Valget gendannes efter genindlæsning')
    ctxA2, pg2 = browser(ADMIN)
    check(heads(pg2) == h, 'Samme profil i en anden browser får samme valg')
    ctxA2.close()

    print('4) Profilskift:')
    ctxB, pb = browser(REN)
    check(heads(pb) == STANDARD, 'Bo (intet gemt) får standarden – ikke Annas valg')
    toggle(pb, 'serial', False)
    hb = heads(pb)
    check('Serienummer' not in hb and heads(pg) == h, 'Bos ændring påvirker ikke Annas valg')
    pg.evaluate("localStorage.setItem('crm_me','Bo')"); reload(pg)
    check(heads(pg) == hb, 'Profilskift i samme browser (bånd → genindlæsning): Bos valg')
    pg.click('a.nav-item[href="#homePanel"]'); pg.wait_for_timeout(1200)
    pg.select_option('#homeMe', ADMIN); pg.wait_for_timeout(1500)
    openp(pg)
    check(heads(pg) == h, 'Profilskift på Min side uden genindlæsning: Annas valg hentes igen')

    print('5) Gendan standard og senere åbning:')
    pg.click('#rnCols'); pg.click('#rnColsMenu [data-cols-reset]'); pg.wait_for_timeout(500)
    check(heads(pg) == STANDARD and cols(ADMIN)[1]['saved'] is False, 'Gendan standard viser de 13 standardkolonner og fjerner det gemte valg')
    check(heads(pb) == hb and cols(REN)[1]['cols'] and 'serial' not in cols(REN)[1]['cols'], 'Bos gemte valg er uændret')
    reload(pb)
    check(heads(pb) == hb, 'Et gemt valg overskrives ikke ved senere åbning')
    pg.keyboard.press('Escape')

    print('6) Tidligere periode (skrivebeskyttet):')
    q = home._quarter(LINES[4][1])
    pv = api(view='period', quarters=q)['period']
    pg.evaluate("q=>window.rnGo&&window.rnGo({quarters:[q]})", q); pg.wait_for_timeout(1800)
    nprev = pg.locator('#rnRows tr.crm-prev-row').count()
    check(pv and pv['previous_total'] == 1 and nprev == 1, f'Den afsluttede periode vises som en række ({nprev})')
    if nprev:
        n_head = pg.locator('#rnTable thead th').count()
        n_prev = pg.evaluate("document.querySelector('#rnRows tr.crm-prev-row').children.length")
        n_row = pg.evaluate("document.querySelector('#rnRows tr[data-rid]').children.length")
        check(n_head == n_prev == n_row == 21, f'Samme antal celler i overskrift, linje og tidligere periode ({n_head}/{n_row}/{n_prev})')
        pr = pg.eval_on_selector_all('#rnRows tr.crm-prev-row td', 'x=>x.filter(e=>getComputedStyle(e).display!=="none").map(e=>e.innerText.trim())')
        check(pr[3] == 'FOCK0004' and 'ikke registreret' in pr[6] and pr[7].startswith(DK(LINES[4][1])), f'Tidligere periode: oprindelig slutdato; startdato "ikke registreret" ({pr[:8]})')
        check(pg.locator('#rnRows tr.crm-prev-row input, #rnRows tr.crm-prev-row select').count() == 0, 'Rækken kan ikke markeres eller rettes')

    print('6b) Kapløb (AFL-159-3): profilskift, mens en gemning venter, og Gendan standard under indlæsning:')
    pg.keyboard.press('Escape')
    bo_before = cols(REN)[1]['cols']
    held, later, n_post = [], [], [0]   # kun den første gemning holdes tilbage; en senere gemning når serveren (så fejlen kan ses)
    def hold_post(r):
        if r.request.method != 'POST': return r.continue_()
        n_post[0] += 1
        if n_post[0] == 1: held.append(r)
        else: later.append(urllib.parse.unquote(r.request.headers.get('x-crm-profile', ''))); r.continue_()
    pg.route('**/api/me/cols*', hold_post)
    toggle(pg, 'kam', False)            # 1. gemning (Anna) holdes tilbage hos serveren
    toggle(pg, 'serial', False)         # 2. gemning venter i køen bag den første
    pg.evaluate("localStorage.setItem('crm_me','Bo')")   # hurtigt profilskift – før crm-profile er udsendt
    for _ in range(30):
        if held: break
        pg.wait_for_timeout(100)
    check(len(held) == 1, f'Kun den første gemning er sendt, mens den venter ({len(held)})')
    held.pop(0).continue_(); pg.wait_for_timeout(1500)
    a_now, b_now = cols(ADMIN)[1]['cols'] or [], cols(REN)[1]['cols']
    check(not later, f'Den ventende gemning sendes ikke efter profilskiftet ({later})')
    check(b_now == bo_before, f'Bos gemte valg er uændret af Annas ventende ændring ({b_now})')
    check('kam' not in a_now and 'serial' in a_now, f'Annas første ændring er gemt på Anna; den ventende er ikke gemt nogen steder ({a_now})')
    check(heads(pg) == hb, 'Siden henter den nye profils (Bos) valg')
    pg.unroute('**/api/me/cols*', hold_post)
    pg.evaluate("localStorage.setItem('crm_me','Anna')"); reload(pg)
    check(cols(ADMIN)[1]['saved'] and 'KAM' not in heads(pg), 'Anna har et gemt valg før næste forløb')
    held_get = []
    hold_get = lambda r: held_get.append(r) if r.request.method == 'GET' else r.continue_()
    pg.route('**/api/me/cols*', hold_get)
    pg.reload(); pg.wait_for_timeout(1200); openp(pg)
    for _ in range(30):
        if held_get: break
        pg.wait_for_timeout(100)
    pg.click('#rnCols'); pg.click('#rnColsMenu [data-cols-reset]'); pg.wait_for_timeout(300)
    check(len(held_get) == 1 and cols(ADMIN)[1]['saved'], 'Gendan standard trykket, mens profilens valg stadig hentes')
    held_get.pop(0).continue_(); pg.wait_for_timeout(1500)
    check(cols(ADMIN)[1]['saved'] is False and heads(pg) == STANDARD,
          'Når profilen er kendt, slettes det gemte valg, og standarden bliver stående (ikke det gamle valg)')
    pg.unroute('**/api/me/cols*', hold_get); pg.keyboard.press('Escape')
    reload(pg)
    check(heads(pg) == STANDARD, 'Efter genindlæsning: standarden')

    print('7) 375 px:')
    ctxM, pm = browser(VIEWER, width=375)
    over = pm.evaluate("document.documentElement.scrollWidth>innerWidth+1")
    check(heads(pm)[:3] == ['', 'Kunde', 'Produkt'], 'Tabellen vises med standardkolonnerne på 375 px')
    pm.click('#rnCols'); pm.wait_for_timeout(300)
    box = pm.locator('#rnColsMenu').bounding_box()
    check(not over and box and box['x'] >= 0 and box['x'] + box['width'] <= 376, f'Ingen vandret rulning af siden; kolonnemenuen er inden for skærmen ({box})')
    toggle(pm, 'tags', True)
    check('Mærker' in heads(pm) and cols(VIEWER)[1]['cols'] and 'tags' in cols(VIEWER)[1]['cols'], 'Carl (kun Se) kan gemme sit eget valg')
    errs = pg.errs + pb.errs + pm.errs
    check(not errs, f'Ingen JavaScript-fejl ({errs[:2]})')
    br.close()

print('\nALLE OK' if not fails else f'\n{len(fails)} FEJL')
sys.exit(1 if fails else 0)
