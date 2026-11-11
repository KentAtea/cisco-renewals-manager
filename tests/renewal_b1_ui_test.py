"""v1.39.3 (#146, Del A): Fornyelsesoverblik i B1-stil i brugerfladen – faner, opgavekort, filterpanel med antal,
handlingsbjælke kun ved markering, kolonnevalg (#158: gemt på profilen), "x dage"-mærke, tastatur, oplæsning og 375 px.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE DELTA B1 A/S, TESTKUNDE EPSILON B1 A/S; Anna = administrator, Bo = Renewal). Kør fra repo-roden:
python tests/renewal_b1_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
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
ADMIN, REN, VIEWER = 'Anna', 'Bo', 'Carl'
T = datetime.date.today()
INST = lambda n: str(880100 + n)
# n: (udløb om dage, ansvarlig, Status på kunden, kunde)
CASES = {1: (20, 'Anna', '', 'DELTA'), 2: (40, 'Anna', 'Afventer kunden', 'DELTA'), 3: (200, 'Bo', '', 'DELTA'),
         4: (30, '', '', 'EPSILON'), 5: (-20, 'Bo', '', 'DELTA'), 6: (75, 'Bo', 'Booket', 'DELTA')}
END = {n: T + datetime.timedelta(days=c[0]) for n, c in CASES.items()}

def xlsx(sheet, headers, rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet(sheet); ws.write_row(0, 0, headers)
    for i, r in enumerate(rows):
        for j, h in enumerate(headers):
            v = r.get(h, '')
            ws.write_number(1 + i, j, v) if isinstance(v, (int, float)) else ws.write_string(1 + i, j, str(v))
    wb.close(); return b.getvalue()
QS_H = list(qs.HEADERS.values())
def xd(d): return (d - datetime.date(1899, 12, 30)).days

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
# Carl: kun Se på Fornyelsesoverblikket (rigtig serverprofil – review AFL-148-2)
stc, _ = call('POST', '/api/users/access', {'id': emps[VIEWER], 'teams': ['renewal'], 'is_admin': False, 'perms': {'renewal': 'view'}}, ADMIN)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(sorted(CASES)):
    cust = CASES[n][3]
    row = {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '9%07d' % n, 'Status': 'ACTIVE', 'End Date': END[n].strftime('%d-%b-%Y'),
           'PAK/Serial Number': 'FOCD%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
           'End Customer ID': '994' if cust == 'DELTA' else '995', 'End Customer Name': f'TESTKUNDE {cust} B1 A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
    ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
wb.close()
st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
st2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'}, ADMIN)
PMC = xlsx('Data', QS_H + ['Kommentar', 'Status på kunden'], [
    {'TableName': 'Service', '[D Item Name]': 'C9300-24P', 'SerieNummer': 'FOCD%04d' % n, 'InstansId': INST(n), 'D Service Level': 'SNT',
     '[D Item End Date]': xd(END[n]), 'Debitor Navn': f'TESTKUNDE {c[3]} B1 A/S', 'Service Ansvarlig': c[1], 'KAM': '', 'Servicetilstand': 'Tilvalgt',
     '[Adjusted Opportunity]': 100 * n, 'Status på kunden': c[2]} for n, c in CASES.items()])
st3, _ = call('POST', '/api/pmc/import', raw=PMC, profile=ADMIN, headers={'X-Filename': 'PMC%20test.xlsx'})
check(st == 200 and st2 == 200 and st3 == 200, f'CCW-R-eksport og PMC-ark indlæst ({st}/{st2}/{st3})')
api = lambda prof='', **a: call('GET', '/api/renewal?' + urllib.parse.urlencode(a), profile=prof)[1]
check(api(ADMIN, scope='me')['total'] == 2 and api(REN, scope='me')['total'] == 3, 'Serveren afgør "Min arbejdsliste" ud fra profilen (Anna 2, Bo 3)')
check(crm_login.raw('GET', '/api/renewal?scope=me')[0] == 401, 'Uden login: ingen linjer (401)')   # #183
check(api(REN, scope='me', me='Anna')['total'] == 3, 'Et navn sendt fra browseren ignoreres – profilen gælder')
st, f = call('GET', '/api/renewal/facets?' + urllib.parse.urlencode({'scope': 'me'}), profile=ADMIN)
check(st == 200 and f['udl']['90'] == 2 and f['cat']['in_progress'] == 1, f'Filterpanelets antal for Annas linjer ({st})')

with sync_playwright() as p:
    br = p.chromium.launch()
    ctx = crm_login.browser_context(br, viewport={'width': 1400, 'height': 900})
    ctx.add_init_script("localStorage.setItem('crm_show_collection_modules','1');localStorage.setItem('crm_me',%s)" % json.dumps(ADMIN))
    pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e))); pg.on('dialog', lambda d: d.accept('Ordre modtaget (opdigtet)'))
    pg.goto(B); pg.wait_for_timeout(1500)
    pg.click('a.nav-item[href="#renewalPanel"]')
    pg.wait_for_function("document.querySelectorAll('#rnRows tr[data-rid]').length>0", timeout=30000); pg.wait_for_timeout(900)
    rows = lambda: pg.locator('#rnRows tr[data-rid]').count()
    showing = lambda: pg.inner_text('#rnShowing')
    def wait_rows(n, t=8000):
        try: pg.wait_for_function(f"document.querySelectorAll('#rnRows tr[data-rid]').length=={n}", timeout=t)
        except Exception: pass
        pg.wait_for_timeout(500)

    print('1) Faner:')
    sel = pg.get_attribute('#rnTabs [role=tab][aria-selected=true]', 'data-tab')
    check(sel == 'me' and rows() == 2 and 'Min arbejdsliste' in showing(), f'Med en profil åbner Min arbejdsliste (linjer, hvor brugeren er ansvarlig): {rows()} linjer')
    tabs = pg.eval_on_selector_all('#rnTabs [role=tab]', 'x=>x.map(e=>e.textContent.trim())')
    check([t.split(' ')[0] for t in tabs] == ['Min', 'Teamets', 'Skal', 'Teamets', 'Alle'] and pg.get_attribute('#rnTabs', 'role') == 'tablist', f'Fem faner med antal ({tabs})')
    check(pg.get_attribute('#rnTabs [aria-selected=true]', 'tabindex') == '0' and pg.locator('#rnTabs [tabindex="-1"]').count() == 4, 'Kun den aktive fane er i tab-rækkefølgen')
    pg.focus('#rnTabs [data-tab=me]'); pg.keyboard.press('ArrowRight'); wait_rows(6)
    check(pg.get_attribute('#rnTabs [aria-selected=true]', 'data-tab') == 'team' and pg.evaluate("document.activeElement.dataset.tab") == 'team' and rows() == 6,
          f'Piletast skifter til Teamets arbejdsliste, og fokus følger med ({rows()} linjer)')
    pg.keyboard.press('End'); pg.wait_for_timeout(1200)
    check(pg.get_attribute('#rnTabs [aria-selected=true]', 'data-tab') == 'all', 'End går til sidste fane (Alle linjer)')
    pg.keyboard.press('Home'); wait_rows(2)
    check(pg.get_attribute('#rnTabs [aria-selected=true]', 'data-tab') == 'me', 'Home går til første fane')

    print('2) Opgavekort:')
    cards = pg.eval_on_selector_all('#rnCards [data-card]', 'x=>x.map(e=>[e.dataset.card,e.querySelector(".crm-card-n").textContent,e.getAttribute("aria-pressed")])')
    check([c[0] for c in cards] == ['action', 'dear', 'soon90', 'unassigned'] and all(c[2] == 'false' for c in cards), f'Fire opgavekort som knapper med aria-pressed ({cards})')
    check(dict((c[0], c[1]) for c in cards)['soon90'] == '1', 'Udløber inden 90 dage følger fanen (Annas linjer uden status: 1)')
    pg.click('#rnCards [data-card=soon90]'); wait_rows(1)
    check(pg.get_attribute('#rnCards [data-card=soon90]', 'aria-pressed') == 'true' and 'Vises nu' in pg.inner_text('#rnCards [data-card=soon90]') and rows() == 1
          and 'Udløber inden 90 dage' in showing(), 'Klik på kortet filtrerer listen og viser "Vises nu ✓"')
    pg.click('#rnCards [data-card=soon90]'); wait_rows(2)
    check(pg.get_attribute('#rnCards [data-card=soon90]', 'aria-pressed') == 'false' and rows() == 2, 'Klik igen fjerner filteret')
    pg.click('#rnTabs [data-tab=team]'); wait_rows(6)
    check(pg.inner_text('#rnCards [data-card=soon90] .crm-card-n') == '2' and pg.inner_text('#rnCards [data-card=unassigned] .crm-card-n') == '1'
          and 'Teamets opgaver' in pg.inner_text('#rnTaskH'), 'Tallene følger den valgte fane (teamet: 2 udløber, 1 mangler ansvarlig)')

    print('3) Filterpanel:')
    n90 = pg.inner_text('#rnFilters [data-fc="udl:90"]')
    pg.check('#rnFilters input[name=rnUdl][value="90"]'); wait_rows(int(n90 or 0))
    check(n90 == '4' and rows() == 4, f'Udløb: Inden 90 dage – antallet ved valget passer med listen ({n90}/{rows()})')
    check(pg.inner_text('#rnFilters [data-fc="cat:booked"]') == '1' and pg.inner_text('#rnFilters [data-fc="udl:90"]') == '4', 'Antal regnes ud fra de øvrige valg')
    pg.check('#rnFilters input[name=rnCat][value=booked]'); wait_rows(1)
    check(rows() == 1 and pg.inner_text('#rnRows').count('Booket') >= 1 and '2 filtre' in showing(), f'Status på kunden: Booket ({showing()})')
    check(pg.inner_text('#rnFiltersToggle').startswith('Filtre'), 'Filterknappen viser antal valgte filtre')
    pg.click('#rnReset'); wait_rows(6)
    check(rows() == 6 and pg.is_checked('#rnFilters input[name=rnUdl][value=""]') and not pg.is_checked('#rnFilters input[name=rnCat][value=booked]'), 'Nulstil fjerner alle filtre')
    check(pg.locator('#rnCatOpts .status--booked').count() == 1 and pg.locator('#rnCatOpts .status--lost').count() == 1, 'Statusvalgene har statusmærker (tekst + farve)')
    pg.click('#rnMore summary'); pg.wait_for_timeout(200)
    opts = pg.eval_on_selector_all('#rnView option', 'x=>x.map(e=>e.textContent)')
    check(any(o.startswith('Mangler i PMC') for o in opts) and any(o.startswith('Historik') for o in opts) and any(o.startswith('Kun i PMC') for o in opts) and len(opts) >= 24,
          f'Mere → Kategori: alle de tidligere tal kan stadig vælges ({len(opts)} valg)')
    check(pg.is_visible('#rnOwner') and pg.is_visible('#rnCstat') and pg.locator('#rnCstat option').count() >= 2, 'Mere: ansvarlig, kategori og Cisco-status')
    # v1.39.6 (#153, ejerens tillæg): Fra/Til dato er flyttet fra "Mere" til Udløb → Datointerval (intet er fjernet)
    check(pg.locator('#rnMore #rnFrom').count() == 0 and pg.locator('#rnRange #rnFrom').count() == 1, 'Fra/Til dato ligger under Udløb → Datointerval')

    print('4) Tabel, kolonnevalg og "x dage":')
    heads = pg.eval_on_selector_all('#rnTable thead th', 'x=>x.filter(e=>getComputedStyle(e).display!=="none").map(e=>e.textContent.replace("▾","").trim())')
    check(heads == ['', 'Kunde', 'Koncern', 'Debitor', 'Produkt', 'Serienummer', 'Instansnummer', 'Service', 'Startdato', 'Slutdato', 'Ansvarlig', 'KAM', 'Status på kunden',
                   'Tilbudsbehandling', 'Kommentar', 'Tilbudsnr.'], f'Standardkolonner (#158: de 13 aftalte) ({heads})')
    pg.fill('#rnQ', 'FOCD0001'); wait_rows(1)
    d1 = pg.inner_text('#rnRows .crm-days'); cls = pg.get_attribute('#rnRows .crm-days', 'class')
    check(d1 == '20 dage' and 'soon' in cls, f'Slutdato har "x dage"-mærke, orange under 60 dage ({d1})')
    pg.fill('#rnQ', 'FOCD0003'); wait_rows(1)
    check(pg.inner_text('#rnRows .crm-days') == '200 dage' and 'soon' not in pg.get_attribute('#rnRows .crm-days', 'class'), 'Over 60 dage: gråt mærke')
    pg.fill('#rnQ', ''); wait_rows(6)
    pg.click('#rnCols'); pg.check('#rnColsMenu input[data-col=value]'); pg.wait_for_timeout(400)
    check(pg.is_visible('#rnTable thead th:nth-child(20)'), 'Kolonnen Listepris (PMC) kan vælges')
    pg.reload(); pg.click('a.nav-item[href="#renewalPanel"]'); pg.wait_for_function("document.querySelectorAll('#rnRows tr[data-rid]').length>0", timeout=30000); pg.wait_for_timeout(800)
    check(pg.is_visible('#rnTable thead th:nth-child(20)') and 'value' in (call('GET', '/api/me/cols?view=renewal', profile=ADMIN)[1].get('cols') or []),
          'Kolonnevalget huskes på profilen efter genindlæsning (#158)')
    check(pg.get_attribute('#rnTabs [aria-selected=true]', 'data-tab') == 'team', 'Den valgte fane huskes i browseren')
    pg.click('#rnCols'); pg.click('#rnColsMenu [data-cols-reset]'); pg.wait_for_timeout(200)
    check(not pg.is_visible('#rnTable thead th:nth-child(20)'), 'Gendan standard nulstiller valget')
    pg.keyboard.press('Escape')

    print('5) Handlingsbjælke:')
    check(pg.is_hidden('#rnBulk') and pg.locator('#rnMain .crm-searchrow button:disabled:visible, #rnMain .crm-showing input:disabled').count() == 0, 'Ingen handlingsbjælke og ingen grå knapper, når intet er valgt')
    pg.check('#rnRows tr:has-text("FOCD0003") input[data-sel]'); pg.wait_for_timeout(200)
    check(pg.is_visible('#rnBulk') and pg.inner_text('#rnSel') == '1 af 6 valgt', f"Bjælken vises ved markering ({pg.inner_text('#rnSel')})")
    check(all(pg.is_enabled(f'#rnBulk {x}') for x in ('#rnBulkApply', '#rnCopySerial', '#rnBasket')), 'Knapperne i bjælken er aktive')
    pg.click('#rnSelMore summary'); pg.wait_for_timeout(150)
    check(pg.is_visible('#rnCopyInstance') and pg.is_visible('#rnFollowPmc') and pg.is_visible('#rnRelease'), 'Mere ▾ har de sjældne handlinger')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(150)
    check(not pg.is_visible('#rnCopyInstance'), 'Escape lukker menuen')
    pg.click('#rnClearSel'); pg.wait_for_timeout(300)
    check(pg.is_hidden('#rnBulk') and pg.locator('#rnRows input[data-sel]:checked').count() == 0, 'Fravælg alle skjuler bjælken')
    pg.check('#rnAllPage'); pg.wait_for_timeout(200)
    check(pg.inner_text('#rnSel') == '6 af 6 valgt' and 'Markér alle viste (6)' in pg.inner_text('#rnAllPageTxt'), 'Markér alle gælder de viste rækker, og antallet står i teksten')
    pg.check('#rnFilters input[name=rnUdl][value="90"]'); wait_rows(4)
    check(pg.is_hidden('#rnBulk') and pg.locator('#rnRows input[data-sel]:checked').count() == 0, 'Markeringen nulstilles ved filterskift (ingen skjulte valgte rækker)')
    pg.check('#rnRows tr:has-text("FOCD0001") input[data-sel]'); pg.select_option('#rnBulkStatus', 'Afventer kunden'); pg.click('#rnBulkApply')
    pg.wait_for_function("document.getElementById('rnBulk').hidden", timeout=8000); pg.wait_for_timeout(800)
    rr = {r['instance']: r for r in api(ADMIN, q='TESTKUNDE DELTA')['rows']}
    check(rr[INST(1)]['customer_status'] == 'Afventer kunden', 'Sæt status → Anvend gemmer som i dag')
    check('1 linje opdateret' in pg.inner_text('#crmAnnounce') and pg.evaluate("document.activeElement.id") == 'rnMain', 'Resultatet læses op, og fokus går tilbage til listen')
    pg.click('#rnReset'); wait_rows(6)
    # Skrivebeskyttet med en rigtig serverprofil (Carl: kun Se): rettehandlinger skjules, kopiering bevares, og serveren afviser ændringer
    me_c = call('GET', '/api/me', profile=VIEWER)[1]
    check(stc == 200 and (me_c.get('profile') or {}).get('perms', {}).get('renewal') == 'view', f"Testforudsætning: Carl har kun Se ({stc}, {(me_c.get('profile') or {}).get('perms', {}).get('renewal')})")
    v = crm_login.browser_context(br, viewport={'width': 1400, 'height': 900}); v.add_init_script("localStorage.setItem('crm_show_collection_modules','1');localStorage.setItem('crm_me',%s)" % json.dumps(VIEWER))
    vp = v.new_page(); verr = []; vp.on('pageerror', lambda e: verr.append(str(e))); vp.goto(B); vp.wait_for_timeout(1500)
    vp.click('a.nav-item[href="#renewalPanel"]'); vp.wait_for_timeout(800)
    if vp.get_attribute('#rnTabs [aria-selected=true]', 'data-tab') != 'team': vp.click('#rnTabs [data-tab=team]')
    vp.wait_for_function("document.querySelectorAll('#rnRows tr[data-rid]').length>0", timeout=30000); vp.wait_for_timeout(600)
    vp.check('#rnRows tr:has-text("FOCD0003") input[data-sel]'); vp.wait_for_timeout(200)
    check(vp.is_visible('#rnReadonly') and vp.is_visible('#rnCopySerial') and vp.is_hidden('#rnBulkApply') and vp.is_hidden('#rnBasket') and vp.is_hidden('#rnFollowPmc'),
          'Se-profil: rettehandlinger skjult, kopiering bevaret og kort tekst om hvorfor')
    o = api(VIEWER, q='FOCD0003')
    st, x = call('POST', '/api/renewal/edit', {'rids': [o['rows'][0]['rid']], 'field': 'comment', 'value': 'x', 'build': o['build']}, VIEWER)
    check(st == 403 and api(ADMIN, q='FOCD0003')['rows'][0]['comment'] == '', f'Se-profil: serveren afviser ændringer som før ({st}) – intet gemt')
    check(verr == [], f'Ingen JavaScript-fejl for Se-profilen ({verr[:2]})'); v.close()
    check(pg.is_hidden('#rnReadonly'), 'Profil med Se og rette: ingen skrivebeskyttet-tekst')

    print('6) Skal rettes, dashboard og søgning:')
    pg.click('#rnTabs [data-tab=fix]'); pg.wait_for_timeout(1200)
    chips = pg.inner_text('#rnFixChips')
    check(pg.is_visible('#rnFixChips') and 'Mangler ansvarlig' in chips and 'Mangler listepris' in chips and 'Mangler slutdato' in chips, f'Skal rettes har de tre datakvalitetstal ({chips})')
    pg.click('#rnFixChips [data-kat=unassigned]'); wait_rows(1)
    check(rows() == 1 and 'TESTKUNDE EPSILON' in pg.inner_text('#rnRows') and pg.get_attribute('#rnFixChips [data-kat=unassigned]', 'aria-pressed') == 'true', 'Mangler ansvarlig viser linjen uden ejer')
    pg.click('#rnTabs [data-tab=dash]'); pg.wait_for_timeout(1500)
    dash = pg.inner_text('#rnDash')
    check(pg.is_visible('#rnDash') and 'fornyelsesdashboard' in dash and 'Booket' in dash and pg.is_hidden('#rnTaskWrap'), 'Teamets dashboard viser måleren (opgavekortene er skjult)')
    check(not pg.is_visible('#rnHowto p') and (pg.click('#rnHowto summary') or True) and pg.is_visible('#rnHowto p'), 'Forklaringen ligger bag "? Sådan regnes tallene"')
    # v1.39.6 (#153, PR B): toplinjens tre nøgletal er erstattet af periodekortene (samme tal, fælles formel)
    kp = pg.inner_text('#rnPCards')
    check(pg.is_hidden('#rnKpis') and 'Booket' in kp and 'Færdigbehandlet' in kp and 'Mangler booking' in kp and '%' in kp and 'Grundlag' in pg.inner_text('#rnBasis'),
          f'Periodekortene viser Booket %, Færdigbehandlet %, Fravalgt og Mangler booking ({kp!r})')
    pg.click('#rnTabs [data-tab=me]'); wait_rows(2)
    pg.fill('#rnQ', 'FOCD0003'); wait_rows(1)
    check(rows() == 1 and 'søgning i alle linjer' in showing(), 'Søgning i Min arbejdsliste finder også andres linjer – og siger det')
    pg.fill('#rnQ', ''); wait_rows(2)

    print('6b) Søgning fra Skal rettes og kort, og ingen skjulte markeringer (review AFL-148-2):')
    pg.click('#rnTabs [data-tab=fix]'); wait_rows(1)
    pg.fill('#rnQ', 'FOCD0003')
    try: pg.wait_for_function("document.getElementById('rnRows').textContent.includes('FOCD0003')", timeout=8000)
    except Exception: pass
    pg.wait_for_timeout(400)
    check(rows() == 1 and 'FOCD0003' in pg.text_content('#rnRows') and 'søgning i alle linjer' in showing(), 'Søgning fra Skal rettes finder en almindelig linje')
    pg.fill('#rnQ', ''); pg.click('#rnTabs [data-tab=team]'); wait_rows(6)
    pg.click('#rnCards [data-card=soon90]'); wait_rows(2)
    pg.fill('#rnQ', 'FOCD0003'); wait_rows(1)
    check(rows() == 1 and pg.get_attribute('#rnCards [data-card=soon90]', 'aria-pressed') == 'false', 'Søgning fra et opgavekort finder alle linjer, og kortet slås fra')
    pg.fill('#rnQ', 'FOCD0001\nFOCD0005'); wait_rows(2)
    check(rows() == 2, 'Flere indsatte numre findes også efter et kort')
    pg.fill('#rnQ', 'TESTKUNDE DELTA'); wait_rows(5)
    pg.check('#rnRows tr:has-text("FOCD0003") input[data-sel]'); pg.wait_for_timeout(150)
    check(pg.is_visible('#rnBulk'), 'Testforudsætning: linje A er markeret')
    pg.fill('#rnQ', 'FOCD0001'); wait_rows(1)
    sel = pg.evaluate("window.rnBasketSel().rids.length")
    check(sel == 0 and pg.is_hidden('#rnBulk'), f'Markér A → søg B: ingen skjulte valgte rækker, ingen handlingsbjælke ({sel})')
    pg.fill('#rnQ', 'TESTKUNDE DELTA'); wait_rows(5)
    pg.fill('#rnQ', 'FOCD0005')   # ny søgning; den gamle liste står stadig, indtil svaret kommer
    pg.check('#rnRows tr:has-text("FOCD0003") input[data-sel]')   # markering i den gamle liste lige efter søgningen
    wait_rows(1); pg.wait_for_timeout(400)
    check(pg.evaluate("window.rnBasketSel().rids.length") == 0 and pg.is_hidden('#rnBulk'), 'Også en markering lavet, mens søgningen hentes, nulstilles, når det nye resultat vises')
    pg.fill('#rnQ', 'FOCD0001\nFOCD0005'); wait_rows(2); pg.click('#rnMultiAll'); pg.wait_for_timeout(200)
    check(pg.evaluate("window.rnBasketSel().rids.length") == 2 and pg.inner_text('#rnSel').startswith('2 af'), '"Vælg alle fundne linjer" er fortsat et særskilt, aktivt valg')
    pg.click('#rnClearSel'); pg.fill('#rnQ', ''); pg.click('#rnTabs [data-tab=me]'); wait_rows(2)
    check(errs == [], f'Ingen JavaScript-fejl ({errs[:3]})')

    print('7) Smal skærm (375 px):')
    m = crm_login.browser_context(br, viewport={'width': 375, 'height': 800}); m.add_init_script("localStorage.setItem('crm_show_collection_modules','1');localStorage.setItem('crm_me','Anna')")
    mp = m.new_page(); merr = []; mp.on('pageerror', lambda e: merr.append(str(e)))
    mp.goto(B + '/#renewalPanel'); mp.wait_for_timeout(1500)
    mp.evaluate("document.querySelector('a.nav-item[href=\"#renewalPanel\"]').click()")
    mp.wait_for_function("document.querySelectorAll('#rnRows tr[data-rid]').length>0", timeout=30000); mp.wait_for_timeout(800)
    check(mp.evaluate("document.documentElement.scrollWidth") <= 375, f"Ingen vandret rulning af siden ({mp.evaluate('document.documentElement.scrollWidth')} px)")
    cols = mp.evaluate("getComputedStyle(document.getElementById('rnCards')).gridTemplateColumns.split(' ').length")
    check(cols == 2, f'Opgavekortene står i to kolonner ({cols})')
    check(mp.is_visible('#rnFiltersToggle') and mp.is_hidden('#rnFiltersBody'), 'Filtrene er foldet sammen bag knappen "Filtre"')
    mp.click('#rnFiltersToggle'); mp.wait_for_timeout(200)
    check(mp.is_visible('#rnFiltersBody') and mp.get_attribute('#rnFiltersToggle', 'aria-expanded') == 'true', 'Knappen folder filtrene ud')
    tw = mp.evaluate("(()=>{const t=document.getElementById('rnTabs');return [t.scrollWidth>t.clientWidth,getComputedStyle(t).overflowX]})()")
    check(tw[1] == 'auto', 'Fanerne kan rulles vandret i deres egen række')
    small = mp.evaluate("[...document.querySelectorAll('#rnTabs [role=tab], #rnCards [data-card]')].filter(e=>e.getBoundingClientRect().height<44).length")
    check(small == 0, 'Faner og kort er mindst 44 px høje (berøringsflade)')
    check(merr == [], f'Ingen JavaScript-fejl på smal skærm ({merr[:3]})')
    br.close()

print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
