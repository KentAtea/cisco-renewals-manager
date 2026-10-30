"""v1.39.4 (#146 Del B): Subscriptions i B1-stil i brugerfladen – faner (Mine/Teamets/Alle aftaler), fire nøgletalskort
(nøgletal = liste), filterrække og "Flere filtre og kolonner", markering og fælles handlingsbjælke (nulstilles ved filterskift,
"Markér alle" kun for viste rækker), detaljer (fokus tilbage til rækken, filtre bevares), kolonnevalg (fra #161 gemt på profilen),
skrivebeskyttet visning, tastatur og 375 px uden vandret rulning af siden.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE … A/S; Anna = administrator, Bo = Renewal, Carl = kun Se på Subscriptions). Kør fra repo-roden:
python tests/subs_b1_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import os, sys, io, re, json, datetime, urllib.request, urllib.parse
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
ADMIN, REN, VIEWER = 'Anna', 'Bo', 'Carl'
if call('GET', '/api/subscriptions?window=all&show_inactive=1&show_declined=1')[1].get('total'):
    sys.exit('Testen kræver en tom database (start serveren i en mappe uden renewals.db).')
T = datetime.date.today()
def d(days, fmt='%d-%b-%Y'): return (T + datetime.timedelta(days=days)).strftime(fmt) if days is not None else ''
# Samme opdigtede data som tests/subs_search_ui_test.py
CISCO = [('SubB0000001', 'TESTKUNDE BRAVO A/S', 120, 'ACTIVE'), ('SubC0000001', 'TESTKUNDE CHARLIE A/S', 200, 'ACTIVE'),
         ('SubD0000001', 'TESTKUNDE DELTA A/S', 900, 'ACTIVE'), ('SubE0000001', 'TESTKUNDE ECHO A/S', None, 'ACTIVE'),
         ('SubF0000001', 'TESTKUNDE FOXTROT A/S', -60, 'EXPIRED'), ('SubG0000001', 'TESTKUNDE GOLF A/S', -800, 'ACTIVE'),
         ('SubH0000001', 'TESTKUNDE HOTEL A/S', 900, 'ACTIVE'), ('SubI0000001', 'TESTKUNDE INDIA A/S', 400, 'CANCELLED')]
SHEET = [('SubA0000001', 'TESTKUNDE ALFA A/S', 'Anna', 'I gang', 'Kun i arket', 90),
         ('SubC0000001', 'TESTKUNDE CHARLIE A/S', 'Bo', 'Booket', 'I begge', 200),
         ('SubH0000001', 'TESTKUNDE HOTEL A/S', 'Carl', 'Fravalgt', 'Kunden har fravalgt', 900)]
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
SH = [c.value for c in openpyxl.load_workbook('testdata/synth_internt_subscriptions.xlsx').worksheets[0][1]]

print('0) Opdigtede data og profiler:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
stc, _ = call('POST', '/api/users/access', {'id': emps[VIEWER], 'teams': ['renewal'], 'is_admin': False, 'perms': {'subs': 'view'}}, ADMIN)
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for n, (sid, cust, days, st) in enumerate(CISCO):
    r = {'Product /Offer Name': 'E3-N-AIR', 'Subscription ID/Contract Number': sid, 'Status': st, 'Renewal Date': d(days), 'End Date': d(days),
         'End Customer ID': str(910000 + n), 'End Customer Name': cust, 'Item Type': 'Software', 'Major/Minor': 'Major', 'Quantity': '1', 'Currency': 'USD'}
    ws.write_row(5 + n, 0, [r.get(h, '') for h in HDR])
wb.close()
st1, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'subs.xlsx'})
st2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'force_category': 'subscription'}, ADMIN)
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Subscription Details-Header'); ws.write_row(0, 0, SH)
for n, (sid, cust, agent, st, note, days) in enumerate(SHEET):
    v = [''] * len(SH); v[0], v[1], v[2], v[3], v[4], v[5], v[12], v[13], v[17] = cust, 'E3-N-AIR', sid, agent, st, note, sid, 'ACTIVE', d(days, '%d %b %Y')
    ws.write_row(1 + n, 0, v)
wb.close()
st3, _ = call('POST', '/api/subscriptions/import', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'ark.xlsx'})
check(st1 == st2 == st3 == 200 and stc == 200, f'Cisco-eksport og teamets ark indlæst, Carl har kun Se ({st1}/{st2}/{st3}/{stc})')
api = lambda prof='', **a: call('GET', '/api/subscriptions?' + urllib.parse.urlencode(a), profile=prof)[1]
check(api(ADMIN, scope='me', window='counts', show_declined='1')['total'] == 1 and api(REN, scope='me', window='counts', show_declined='1')['total'] == 1,
      'Serveren afgør "Mine aftaler" ud fra profilen (Anna: A, Bo: C)')
check(api(REN, scope='me', me='Anna', window='counts', show_declined='1')['rows'][0]['sub_id'] == 'SubC0000001', 'Et navn sendt fra browseren ignoreres – profilen gælder')
check(crm_login.raw('GET', '/api/subscriptions?scope=me&window=counts')[0] == 401, 'Uden login: ingen aftaler (401)')   # #183
sub = lambda sid: next(x for x in api(ADMIN, q=sid, window='all', show_inactive='1', show_declined='1')['rows'] if x['sub_id'] == sid)

with sync_playwright() as p:
    br = p.chromium.launch()
    ctx = crm_login.browser_context(br, viewport={'width': 1400, 'height': 900})
    ctx.add_init_script("localStorage.setItem('crm_show_collection_modules','1');if(!sessionStorage.getItem('crm_t_init')){sessionStorage.setItem('crm_t_init','1');localStorage.setItem('crm_me',%s)}" % json.dumps(ADMIN))
    pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e))); pg.on('dialog', lambda dl: dl.accept())
    pg.goto(B); pg.wait_for_timeout(1500)
    pg.click('a.nav-item[href="#subPanel"]')
    pg.wait_for_function("document.querySelectorAll('#subRows tr[data-sid]').length>0", timeout=30000); pg.wait_for_timeout(800)
    rows = lambda: pg.locator('#subRows tr[data-sid]').count()
    listed = lambda: int(pg.inner_text('#subCount').split(' ')[0])
    def settle(t=900): pg.wait_for_timeout(t)

    print('1) Faner:')
    tabs = pg.eval_on_selector_all('#subTabs [role=tab]', 'x=>x.map(e=>e.textContent.trim())')
    check(tabs == ['Mine aftaler', 'Teamets aftaler', 'Alle aftaler'] and pg.get_attribute('#subTabs', 'role') == 'tablist', f'Tre faner ({tabs})')
    check(pg.get_attribute('#subTabs [aria-selected=true]', 'data-tab') == 'me' and rows() == 1 and 'SubA0000001' in pg.inner_text('#subRows'),
          'Med en profil åbner "Mine aftaler" (Annas aftale A)')
    check('Dine aftaler' in pg.inner_text('#subScope') and pg.is_disabled('#subAgent'), 'Afgrænsningen siger "Dine aftaler"; ansvarlig-valget er låst på fanen')
    pg.focus('#subTabs [data-tab=me]'); pg.keyboard.press('ArrowRight'); settle(1200)
    check(pg.get_attribute('#subTabs [aria-selected=true]', 'data-tab') == 'team' and pg.evaluate('document.activeElement.dataset.tab') == 'team' and rows() == 3,
          f'Piletast skifter til "Teamets aftaler", og fokus følger med ({rows()} aftaler)')
    pg.keyboard.press('End'); settle(1200)
    alln = api(ADMIN, window='all')['total']   # v1.39.6 (#153): "Vis fravalgte" er fra som standard
    check(pg.get_attribute('#subTabs [aria-selected=true]', 'data-tab') == 'all' and listed() == alln and pg.is_disabled('#subWindow') and pg.input_value('#subWindow') == 'all',
          f'"Alle aftaler": alle datoer ({listed()} = {alln}), datovalget er låst')
    pg.keyboard.press('Home'); settle(1000); pg.click('#subTabs [data-tab=team]'); settle(1000)
    check(pg.get_attribute('#subTabs [aria-selected=true]', 'data-tab') == 'team', 'Tilbage på "Teamets aftaler"')

    # v1.39.6 (#153, PR B): de fire periodekort (samme tal som Fornyelsesoverblik og Min side) erstatter "Aftaler i visningen ·
    # Ikke behandlet · I gang · Booket". Grundlaget står over kortene; klik på et kort viser de aftaler i listen.
    print('2) Periodekort og liste:')
    basis = lambda: int(re.search(r'Grundlag: (\d+)', pg.inner_text('#subBasis')).group(1))
    cs = pg.eval_on_selector_all('#subStats [data-card]', 'x=>x.map(e=>[e.dataset.card,e.querySelector(".crm-card-t").textContent,e.getAttribute("aria-pressed")])')
    check([c[1] for c in cs] == ['Booket', 'Færdigbehandlet', 'Fravalgt', 'Mangler booking'] and all(c[2] == 'false' for c in cs), f'Fire periodekort som knapper ({cs})')
    check(basis() == listed() == 3 and pg.inner_text('#subStats [data-card=p_booked] .crm-card-n') == '33,3 %', f'Grundlaget = listen ({basis()}/{listed()})')
    for k, n in (('p_booked', 1), ('p_missing', 2)):
        pg.click(f'#subStats [data-card={k}]'); settle()
        check(pg.get_attribute(f'#subStats [data-card={k}]', 'aria-pressed') == 'true' and 'Vises nu' in pg.inner_text(f'#subStats [data-card={k}]') and listed() == n,
              f'Kortet "{k}" viser {n} aftale(r) i listen')
        pg.click(f'#subStats [data-card={k}]'); settle()
    check(listed() == 3, 'Klik igen fjerner filteret')
    pg.fill('#subSearch', 'TESTKUNDE'); settle(1200)
    check(basis() == 8 and listed() == 8 and 'SubH0000001' not in pg.inner_text('#subRows') and '1 fravalgte skjult' in pg.inner_text('#subShowing'),
          f'Søgning: grundlaget følger søgningen (opsagt indgår ikke); fravalgte er skjult i listen ({basis()}/{listed()})')
    pg.select_option('#subStatus', 'declined'); settle()
    check(listed() == 1 and 'SubH0000001' in pg.inner_text('#subRows') and 'Status: Fravalgt' in pg.inner_text('#subScope'), 'Fravalgt kan vælges i statusfilteret')
    pg.select_option('#subStatus', ''); pg.fill('#subSearch', ''); settle(1200)

    print('3) Filterrække og "Flere filtre og kolonner":')
    check(pg.is_visible('#subSearch') and pg.is_visible('#subWindow') and pg.is_visible('#subAgent') and pg.is_visible('#subStatus') and pg.is_visible('#subReset'), 'Søgning, fornyelsesdato, ansvarlig, statuskategori og Nulstil i én række')
    check(not pg.is_visible('#subSource') and pg.is_hidden('#subMoreN'), 'Sekundære valg er foldet sammen; intet antal uden valg')
    pg.evaluate("document.getElementById('subMore').open=true"); settle(200)
    pg.select_option('#subSource', 'sheet'); settle()
    check(listed() == 1 and 'SubA0000001' in pg.inner_text('#subRows') and 'Kilde: kun teamets ark' in pg.inner_text('#subScope') and pg.inner_text('#subMoreN') == '1',
          'Kilde: kun teamets ark (A); antal valg vises ved "Flere filtre"')
    pg.select_option('#subSource', 'both'); settle()
    check(listed() == 1 and 'SubC0000001' in pg.inner_text('#subRows'), 'Kilde: både Cisco og arket (C i vinduet)')
    pg.click('#subReset'); settle()
    check(listed() == 3 and pg.input_value('#subSource') == '' and pg.inner_text('#subFiltersToggle') == 'Filtre', 'Nulstil filtre fjerner alle valg')
    pg.select_option('#subAgent', 'Bo'); settle()
    check(listed() == 1 and 'SubC0000001' in pg.inner_text('#subRows'), 'Ansvarlig kan stadig vælges i filterrækken (Bo: C)')
    pg.select_option('#subAgent', ''); settle()

    print('4) Markering og handlingsbjælke:')
    check(pg.is_hidden('#subBulk'), 'Handlingsbjælken er skjult uden markering')
    pg.check('#subRows [data-sel="SubB0000001"]'); settle(200)
    check(pg.is_visible('#subBulk') and pg.inner_text('#subSel') == '1 af 3 valgt', f'Markering viser bjælken: "{pg.inner_text("#subSel")}"')
    pg.select_option('#subStatus', 'unhandled'); settle()
    check(pg.is_hidden('#subBulk') and pg.locator('#subRows [data-sel]:checked').count() == 0, 'Filterskift nulstiller markeringen (ingen skjulte valgte aftaler)')
    pg.select_option('#subStatus', ''); settle()
    check('Markér alle viste (3)' in pg.inner_text('#subAllPageWrap'), 'Teksten "Markér alle viste" har antal')
    pg.check('#subAllPage'); settle(200)
    check(pg.inner_text('#subSel') == '3 af 3 valgt' and pg.locator('#subRows [data-sel]:checked').count() == 3, '"Markér alle" gælder de viste rækker')
    pg.click('#subClearSel'); settle(200)
    check(pg.is_hidden('#subBulk') and pg.evaluate("document.activeElement.id") == 'subListRegion', 'Fravælg alle skjuler bjælken; fokus går til listen')
    pg.check('#subRows [data-sel="SubB0000001"]'); pg.select_option('#subBulkAction', 'status:I gang'); pg.click('#subBulkApply'); settle(1500)
    check(sub('SubB0000001')['status'] == 'I gang' and '1 aftale opdateret' in pg.inner_text('#subMsg') and pg.is_hidden('#subBulk'),
          'Anvend: status sat via den eksisterende handling (efter bekræftelse); resultatet vises')
    # v1.39.6 (#153): "I gang" står nu i underteksten på kortet "Mangler booking"
    check('2 i gang' in pg.inner_text('#subStats [data-card=p_missing] .crm-card-h'), 'Kortet "Mangler booking" er opdateret (2 i gang)')
    pg.check('#subRows [data-sel="SubB0000001"]'); pg.select_option('#subBulkAction', 'agent:Bo'); pg.click('#subBulkApply'); settle(1500)
    check(sub('SubB0000001')['agent'] == 'Bo', 'Anvend: ansvarlig sat via den eksisterende handling')
    call('POST', '/api/subscriptions/edit', {'sub_id': 'SubB0000001', 'field': 'status', 'value': ''}, ADMIN)
    call('POST', '/api/subscriptions/edit', {'sub_id': 'SubB0000001', 'field': 'agent', 'value': ''}, ADMIN)

    print('5) Detaljepanel:')
    pg.fill('#subSearch', 'CHARLIE'); settle(1200)
    pg.click('#subRows [data-open="SubC0000001"]'); settle(600)
    det = pg.inner_text('#subDetail')
    check(pg.is_visible('#subDetail') and 'SubC0000001' in det and 'Cisco (CCW-R) · Teamets ark' in det and 'Automatisk fornyelse' in det and 'Ukendt' in det,
          'Panelet viser subscription-ID, kilder og "Ukendt" for en ukendt værdi')
    check(pg.evaluate("document.getElementById('subDetail').contains(document.activeElement)") and pg.get_attribute('#subRows [data-open="SubC0000001"]', 'aria-expanded') == 'true',
          'Fokus flyttes til panelet; rækken er markeret som åben')
    pg.select_option('#subDStatus', 'Fravalgt'); settle(1500)
    check(sub('SubC0000001')['status'] == 'Fravalgt' and 'Status er gemt' in pg.inner_text('#subDetailMsg') and pg.is_visible('#subDetail'), 'Status ændres i panelet med den eksisterende handling')
    pg.select_option('#subDStatus', 'Booket'); settle(1500)
    pg.fill('#subDNotice', 'Opdigtet note fra test'); pg.click('#subNoteSave'); settle(1500)
    check(sub('SubC0000001')['notice'] == 'Opdigtet note fra test', 'Kommentaren gemmes')
    pg.click('#subLinesBtn'); settle(900)
    check(pg.get_attribute('#subLinesBtn', 'aria-expanded') == 'true' and len(pg.inner_text('#subLinesBox')) > 5, 'Licenslinjer kan vises i panelet')
    pg.click('#subDetailClose'); settle(300)
    check(pg.is_hidden('#subDetail') and pg.evaluate("document.activeElement.dataset.open") == 'SubC0000001' and pg.input_value('#subSearch') == 'CHARLIE',
          '"Luk detaljer": fokus tilbage på rækken, søgningen er bevaret')
    pg.keyboard.press('Enter'); settle(500); pg.keyboard.press('Escape'); settle(300)
    check(pg.is_hidden('#subDetail') and pg.evaluate("document.activeElement.dataset.open") == 'SubC0000001', 'Tastatur: Enter åbner, Escape lukker')
    pg.fill('#subSearch', ''); settle(1200)

    print('5b) Sent gemmesvar må ikke fjerne nyere tekst (review AFL-149-2):')
    held = []
    def hold(route):
        held.append(route)
    def release():
        while held: held.pop(0).continue_()
    note = lambda: pg.input_value('#subDNotice')
    pg.route('**/api/subscriptions/edit', hold)
    pg.click('#subRows [data-open="SubC0000001"]'); settle(500)
    pg.fill('#subDNotice', 'Kommentar A'); pg.click('#subNoteSave'); settle(400)
    check(len(held) == 1 and 'Gemmer' in pg.inner_text('#subDetailMsg'), 'Gemningen af "Kommentar A" afventer svar ("Gemmer …" vises)')
    pg.click('#subDNotice'); pg.keyboard.press('End'); pg.keyboard.type(' med ny tekst B'); settle(200)
    release(); settle(1800)
    check(sub('SubC0000001')['notice'] == 'Kommentar A', f'Serveren har den sendte tekst ({sub("SubC0000001")["notice"]!r})')
    check(note() == 'Kommentar A med ny tekst B', f'Den nyere tekst B er bevaret efter svaret og genindlæsningen ({note()!r})')
    check('ikke gemt endnu' in pg.inner_text('#subDetailMsg') and 'ikke gemt endnu' in pg.inner_text('#subNoteState'), 'Panelet siger tydeligt, at den nye tekst ikke er gemt')
    check(pg.evaluate("document.activeElement.id") == 'subDNotice' and pg.evaluate("document.activeElement.selectionStart") == len('Kommentar A med ny tekst B'),
          'Fokus og markørens placering er bevaret i kommentarfeltet')
    pg.click('#subNoteSave'); settle(400); release(); settle(1800)
    check(sub('SubC0000001')['notice'] == 'Kommentar A med ny tekst B' and 'ikke gemt' not in pg.inner_text('#subDetailMsg'), 'Næste gemning gemmer B')

    print('5c) Gemning af ansvarlig, mens der skrives i kommentaren:')
    pg.select_option('#subDAgent', 'Anna'); settle(300)
    pg.click('#subDNotice'); pg.keyboard.press('End'); pg.keyboard.type(' og C'); settle(200)
    check(len(held) == 1, 'Gemningen af ansvarlig afventer svar')
    release(); settle(1800)
    check(sub('SubC0000001')['agent'] == 'Anna' and pg.input_value('#subDAgent') == 'Anna', 'Ansvarlig er gemt og vist')
    check(note() == 'Kommentar A med ny tekst B og C' and sub('SubC0000001')['notice'] == 'Kommentar A med ny tekst B', f'Kommentarteksten skrevet imens er bevaret og ikke gemt ({note()!r})')
    pg.click('#subNoteSave'); settle(400); release(); settle(1500)
    pg.select_option('#subDAgent', 'Bo'); settle(400); release(); settle(1500)
    check(sub('SubC0000001')['agent'] == 'Bo' and sub('SubC0000001')['notice'] == 'Kommentar A med ny tekst B og C', 'Begge dele er gemt bagefter')

    print('5d) Lukning og skift af panel under en gemning:')
    pg.fill('#subDNotice', 'Tekst D'); pg.click('#subNoteSave'); settle(400)
    pg.click('#subDetailClose'); settle(300); pg.click('#subRows [data-open="SubB0000001"]'); settle(500)
    check(len(held) == 1 and pg.input_value('#subDNotice') == (sub('SubB0000001')['notice'] or ''), 'Et andet panel er åbent, mens gemningen afventer')
    release(); settle(1800)
    check('Kommentaren er gemt' not in pg.inner_text('#subDetailMsg') and 'Gemmer' not in pg.inner_text('#subDetailMsg'), f'Ingen misvisende besked i den anden aftales panel ({pg.inner_text("#subDetailMsg")!r})')
    check(sub('SubC0000001')['notice'] == 'Tekst D' and sub('SubB0000001')['notice'] in ('', None), 'Teksten er gemt på den rigtige aftale, intet på den anden')
    pg.click('#subDetailClose'); settle(300); pg.click('#subRows [data-open="SubC0000001"]'); settle(500)
    check(pg.input_value('#subDNotice') == 'Tekst D', 'Genåbnet aftale viser den gemte tekst')

    print('5e) To gemninger undervejs, og teksten rettes tilbage (review AFL-149-4):')
    pg.fill('#subDNotice', 'Kommentar A'); pg.click('#subNoteSave'); settle(400)
    pg.fill('#subDNotice', 'Kommentar B'); pg.click('#subNoteSave'); settle(400)
    pg.fill('#subDNotice', 'Kommentar A'); settle(200)
    check(len(held) == 2, f'To gemninger afventer svar ({len(held)})')
    held.pop(0).continue_(); settle(1800)
    check(sub('SubC0000001')['notice'] == 'Kommentar A' and note() == 'Kommentar A', 'Svar 1: serveren og feltet har A')
    held.pop(0).continue_(); settle(1800)
    check(sub('SubC0000001')['notice'] == 'Kommentar B', 'Svar 2: serveren har B (den anden gemning)')
    check(note() == 'Kommentar A' and 'ikke gemt' in pg.inner_text('#subNoteState'), f'Den seneste lokale A er bevaret og markeret som ikke gemt ({note()!r})')
    check('ikke gemt endnu' in pg.inner_text('#subDetailMsg'), f'Beskeden siger, at den nye tekst ikke er gemt ({pg.inner_text("#subDetailMsg")!r})')
    pg.click('#subNoteSave'); settle(400); release(); settle(1800)
    check(sub('SubC0000001')['notice'] == 'Kommentar A' and pg.inner_text('#subNoteState') == '' and 'ikke gemt' not in pg.inner_text('#subDetailMsg'),
          'En efterfølgende gemning gemmer A, og markeringen forsvinder')
    pg.unroute('**/api/subscriptions/edit'); pg.click('#subDetailClose'); settle(300)

    # #161 (ejerens beslutning 28-10-2026): erstatter v1.39.4-reglen "kun i browseren" – valget gemmes på profilen (se også subs_161_ui_test)
    print('6) Kolonnevalg (gemt på profilen, #161):')
    heads = lambda: pg.eval_on_selector_all('#subTable thead th', 'x=>x.filter(e=>getComputedStyle(e).display!=="none").map(e=>e.textContent.replace("▾","").trim())')
    STD = ['', 'Kunde', 'Subscription ID', 'Produkt / offer', 'Service ansvarlig', 'Status', 'Notice / kommentar', 'Fornyelse', 'Slut', 'Månedspris', 'Valuta', 'PO']
    check(heads() == STD, f'Standardkolonner ({heads()})')
    pg.evaluate("document.getElementById('subColsPop').open=true"); settle(200); pg.uncheck('#subColsMenu input[data-col=po]'); settle(600)
    saved = call('GET', '/api/me/cols?view=subs', profile=ADMIN)[1]
    check('PO' not in heads() and saved['saved'] and 'po' not in saved['cols'] and pg.evaluate("localStorage.getItem('crm_cols_subs')") is None,
          'PO skjules, og valget gemmes på profilen (ikke i browseren)')
    pg.reload(); pg.wait_for_timeout(1200); pg.click('a.nav-item[href="#subPanel"]'); pg.wait_for_function("document.querySelectorAll('#subRows tr[data-sid]').length>0", timeout=30000); settle()
    check('PO' not in heads(), 'Kolonnevalget er bevaret efter genindlæsning')
    check(pg.get_attribute('#subTabs [aria-selected=true]', 'data-tab') == 'team', 'Den valgte fane huskes i browseren')
    pg.evaluate("document.getElementById('subColsPop').open=true"); settle(200); pg.click('#subColsMenu [data-cols-reset]'); settle(600)
    check(heads() == STD and call('GET', '/api/me/cols?view=subs', profile=ADMIN)[1]['saved'] is False, 'Gendan standard')
    pg.evaluate("document.getElementById('subColsPop').open=false")
    pg.screenshot(path='shots/subs_b1_desktop.png', full_page=True) if os.makedirs('shots', exist_ok=True) is None else None

    print('7) Skrivebeskyttet visning (Carl: kun Se):')
    pg.evaluate("localStorage.setItem('crm_me','%s')" % VIEWER); pg.reload(); pg.wait_for_timeout(1500)
    pg.click('a.nav-item[href="#subPanel"]'); pg.wait_for_function("document.querySelectorAll('#subRows tr[data-sid]').length>0", timeout=30000); settle()
    if pg.get_attribute('#subTabs [aria-selected=true]', 'data-tab') == 'me': pg.click('#subTabs [data-tab=team]'); settle()
    check(pg.is_visible('#subReadonly') and pg.locator('#subRows [data-sel]').count() == 0 and pg.is_hidden('#subAllPageWrap'), 'Kun Se: ingen markering, forklaring vises')
    pg.click('#subRows [data-open]  >> nth=0'); settle(500)
    check(pg.locator('#subDetail select, #subDetail textarea').count() == 0 and pg.is_visible('#subDetail'), 'Panelet viser værdier uden redigering')
    st, _ = call('POST', '/api/subscriptions/edit', {'sub_id': 'SubA0000001', 'field': 'status', 'value': 'Booket'}, VIEWER)
    check(st == 403, f'Serveren afviser ændringer fra en profil med kun Se ({st})')
    pg.evaluate("localStorage.setItem('crm_me','%s')" % ADMIN)

    print('8) Smal skærm (375 px):')
    m = crm_login.browser_context(br, viewport={'width': 375, 'height': 800}, is_mobile=True, has_touch=True)
    m.add_init_script("localStorage.setItem('crm_show_collection_modules','1');localStorage.setItem('crm_me',%s)" % json.dumps(ADMIN))
    mp = m.new_page(); mp.on('pageerror', lambda e: errs.append(str(e))); mp.goto(B + '/#subPanel'); mp.wait_for_timeout(1800)
    if not mp.is_visible('#subPanel'):
        mp.evaluate("document.querySelector('a.nav-item[href=\"#subPanel\"]').click()"); mp.wait_for_timeout(1500)
    mp.wait_for_function("document.querySelectorAll('#subRows tr[data-sid]').length>0", timeout=30000); mp.wait_for_timeout(600)
    sw = mp.evaluate('document.documentElement.scrollWidth')
    check(sw <= 376, f'Ingen vandret rulning af siden ({sw} px)')
    check(mp.is_visible('#subFiltersToggle') and mp.is_hidden('#subSearch'), 'Filtrene er foldet sammen bag "Filtre"')
    mp.click('#subFiltersToggle'); mp.wait_for_timeout(200)
    check(mp.is_visible('#subSearch') and mp.get_attribute('#subFiltersToggle', 'aria-expanded') == 'true', 'Filtrene foldes ud')
    cols = mp.evaluate("getComputedStyle(document.getElementById('subStats')).gridTemplateColumns.split(' ').length")
    check(cols == 2, f'Kortene står to og to ({cols} kolonner)')
    mp.click('#subRows [data-open] >> nth=0'); mp.wait_for_timeout(500)
    # #161 (design C): detaljerne foldes ud direkte under aftalens kort i listen (tidligere: panel over listen)
    box = mp.eval_on_selector('#subDetail', 'e=>e.getBoundingClientRect().width'); row = mp.eval_on_selector('#subRows tr.crm-row-open', 'e=>e.getBoundingClientRect().bottom'); dt = mp.eval_on_selector('#subDetail', 'e=>e.getBoundingClientRect().top')
    lw = mp.eval_on_selector('#subListRegion', 'e=>e.clientWidth')
    check(box >= lw - 20 and dt >= row - 1 and mp.evaluate('document.documentElement.scrollWidth') <= 376, f'Detaljerne fylder bredden under aftalens kort ({box:.0f} px)')
    tgt = mp.eval_on_selector_all('#subDetailClose, #subTabs [role=tab], #subStats [data-card]', 'x=>Math.min(...x.map(e=>e.getBoundingClientRect().height))')
    check(tgt >= 44, f'Berøringsflader mindst 44 px ({tgt:.0f})')
    mp.screenshot(path='shots/subs_b1_375.png', full_page=True); m.close()
    check(not errs, f'Ingen JavaScript-fejl ({errs[:2]})')
    br.close()
print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
