"""#161 i brugerfladen: Subscriptions – de 11 standardkolonner og kolonnevalg gemt på profilen (som Fornyelsesoverblikket,
#158), Fornyelse/Slut som dansk dato også for Excel-datoceller i teamets ark, og detaljer foldet ud direkte under rækken
(design C · Kompakt arbejdsfelt) med tastatur, skrivebeskyttet visning og 375 px.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE … A/S; Anna = administrator, Bo = alle rettigheder, Carl = kun Se på Subscriptions). Kør fra repo-roden:
python tests/subs_161_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import os, sys, io, re, json, datetime, urllib.request, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import xlsxwriter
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
ADMIN, OTHER, VIEWER = 'Anna', 'Bo', 'Carl'
if call('GET', '/api/subscriptions?window=all&show_inactive=1&show_declined=1')[1].get('total'):
    sys.exit('Testen kræver en tom database (start serveren i en mappe uden renewals.db).')
T = datetime.date.today()
dk = lambda d: d.strftime('%d-%m-%Y')

print('0) Opdigtede data og profiler:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[OTHER], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
stc, _ = call('POST', '/api/users/access', {'id': emps[VIEWER], 'teams': ['renewal'], 'is_admin': False, 'perms': {'subs': 'view'}}, ADMIN)
SH = ['End Customer', 'Offer Name', 'Subscription ID', 'Service Agent', 'Status', 'Notice', 'Subscription ID', 'Status',
      'Start Date', 'End Date', 'Renewal Date', 'Currency', 'Monthly Charge', 'Purchase Order Number', 'Auto Renewal Term']
R1 = T + datetime.timedelta(days=100); R2 = T + datetime.timedelta(days=40); R3 = T + datetime.timedelta(days=200)
# Teamets ark med blandede datoformater i samme kolonne: datocelle, tekst, tal uden datoformat
ROWS = [('SubU161001', 'TESTKUNDE ALFA A/S', 'Anna', 'I gang', 'Lang kommentar ' + 'x' * 120, ('date', R1), ('date', R1 - datetime.timedelta(days=1))),
        ('SubU161002', 'TESTKUNDE BRAVO A/S', 'Anna', '', 'Kort', ('text', R2.strftime('%d %b %Y')), ('text', (R2 - datetime.timedelta(days=1)).strftime('%d %b %Y'))),
        ('SubU161003', 'TESTKUNDE CHARLIE A/S', 'Anna', '', '', ('num', (R3 - datetime.date(1899, 12, 30)).days), ('text', '')),
        ('SubU161004', 'TESTKUNDE ALFA A/S', 'Bo', 'Booket', 'Anden aftale for samme kunde', ('date', R3), ('date', R3))]
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Subscription Details-Header')
fd = wb.add_format({'num_format': 'dd-mm-yyyy'}); ws.write_row(0, 0, SH)
for n, (sid, cust, agent, st, note, rn, en) in enumerate(ROWS, 1):
    ws.write_row(n, 0, [cust, 'E3-N-AIR', sid, agent, st, note, sid, 'ACTIVE', '', '', '', 'USD', '250', 'PO-' + sid[-3:], '12'])
    for col, (kind, v) in ((10, rn), (9, en)):
        if kind == 'date': ws.write_datetime(n, col, datetime.datetime.combine(v, datetime.time()), fd)
        elif kind == 'num': ws.write_number(n, col, v)
        else: ws.write_string(n, col, v)
wb.close()
st, imp = call('POST', '/api/subscriptions/import', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'ark.xlsx'})
check(st == 200 and imp.get('count') == 4 and stc == 200, f'Teamets ark med blandede datoformater indlæst ({st}, {imp})')
rows = {x['sub_id']: x for x in call('GET', '/api/subscriptions?window=all&show_inactive=1&show_declined=1', profile=ADMIN)[1]['rows']}
check(rows['SubU161001']['renewal_iso'] == R1.isoformat() and rows['SubU161003']['renewal_iso'] == R3.isoformat() and rows['SubU161002']['renewal_iso'] == R2.isoformat(),
      'Serveren læser datocelle, tal uden datoformat og tekstdato som datoer')
call('POST', '/api/me/cols', {'view': 'renewal', 'cols': ['sel', 'customer', 'kam']}, ADMIN)   # Fornyelsesoverblikkets valg må ikke påvirkes

with sync_playwright() as p:
    br = p.chromium.launch()
    ctx = crm_login.browser_context(br, viewport={'width': 1400, 'height': 900})
    ctx.add_init_script("localStorage.setItem('crm_show_collection_modules','1');if(!sessionStorage.getItem('crm_t_init')){sessionStorage.setItem('crm_t_init','1');localStorage.setItem('crm_me',%s);localStorage.setItem('crm_cols_subs','[\"sel\",\"customer\"]')}" % json.dumps(ADMIN))
    pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e))); pg.on('dialog', lambda dl: dl.accept())
    def open_subs(page):
        page.goto(B); page.wait_for_timeout(1500); page.click('a.nav-item[href="#subPanel"]')
        page.wait_for_function("document.querySelectorAll('#subRows tr[data-sid]').length>0", timeout=30000); page.wait_for_timeout(900)
        if page.get_attribute('#subTabs [aria-selected=true]', 'data-tab') != 'team': page.click('#subTabs [data-tab=team]'); page.wait_for_timeout(900)
    def settle(t=900): pg.wait_for_timeout(t)
    heads = lambda page=pg: page.eval_on_selector_all('#subTable thead th', 'x=>x.filter(e=>getComputedStyle(e).display!=="none").map(e=>e.textContent.replace("▾","").trim())')
    cell = lambda sid, n: pg.inner_text(f'#subRows tr[data-sid="{sid}"] > td:nth-child({n})')
    STD = ['', 'Kunde', 'Subscription ID', 'Produkt / offer', 'Service ansvarlig', 'Status', 'Notice / kommentar', 'Fornyelse', 'Slut', 'Månedspris', 'Valuta', 'PO']
    open_subs(pg)

    print('1) Standardkolonner og Fornyelse som dato:')
    check(heads() == STD, f'De 11 standardkolonner i ejerens rækkefølge efter markeringen ({heads()})')
    check(pg.evaluate("localStorage.getItem('crm_cols_subs')") is None, 'Et gammelt browservalg bruges ikke (og fjernes)')
    check(pg.is_visible('#subColsPop') and pg.inner_text('#subCols').startswith('Kolonner'), 'Kolonner-valget står synligt ved søgningen (som Fornyelsesoverblikket)')
    for sid, d in (('SubU161001', R1), ('SubU161002', R2), ('SubU161003', R3)):
        c = cell(sid, 8)
        check(c.startswith(dk(d)) and not re.search(r'\b4\d{4}\b', c), f'{sid}: Fornyelse vises som {dk(d)} ({c.splitlines()[0]!r})')
    check(cell('SubU161001', 9).startswith(dk(R1 - datetime.timedelta(days=1))), f"Slut vises som dansk dato ({cell('SubU161001', 9)!r})")
    pg.evaluate("document.getElementById('subColsPop').open=true"); settle(200)
    opts = pg.eval_on_selector_all('#subColsMenu label', 'x=>x.map(e=>e.textContent.trim())')
    check(opts[:10] == STD[2:] and {'Automatisk fornyelse', 'Frist for ændring/opsigelse', 'Kilder'} <= set(opts) and pg.is_visible('#subColsMenu [data-cols-reset]'),
          f'Menuen: standardkolonnerne, de øvrige kolonner og Gendan standard ({opts})')
    check('Valget gemmes på din profil (Anna)' in pg.inner_text('#subColsMenu'), 'Menuen siger, at valget gemmes på profilen')

    print('2) Til-/fravalg, genindlæsning, anden profil og Gendan standard:')
    pg.uncheck('#subColsMenu input[data-col=monthly]'); pg.check('#subColsMenu input[data-col=auto_renew]'); settle(700)
    want = [h for h in STD if h != 'Månedspris'] + ['Automatisk fornyelse']
    sv = call('GET', '/api/me/cols?view=subs', profile=ADMIN)[1]
    check(heads() == want and sv['saved'] and 'monthly' not in sv['cols'] and 'auto_renew' in sv['cols'], f'Månedspris fra, Automatisk fornyelse til – gemt på Annas profil ({heads()})')
    check(cell('SubU161001', 13) == '12 mdr.', 'Den valgte kolonne viser data')
    open_subs(pg)
    check(heads() == want, 'Valget er bevaret efter genindlæsning')
    pg.evaluate("localStorage.setItem('crm_me','%s')" % OTHER); open_subs(pg)
    check(heads() == STD, 'Bo får standardkolonnerne (overtager ikke Annas valg)')
    pg.evaluate("localStorage.setItem('crm_me','%s')" % ADMIN); open_subs(pg)
    check(heads() == want, 'Tilbage på Anna: hendes valg')
    check(call('GET', '/api/me/cols?view=renewal', profile=ADMIN)[1]['cols'] == ['sel', 'customer', 'kam'], 'Fornyelsesoverblikkets kolonnevalg er uberørt')
    pg.evaluate("document.getElementById('subColsPop').open=true"); settle(200); pg.click('#subColsMenu [data-cols-reset]'); settle(700)
    check(heads() == STD and call('GET', '/api/me/cols?view=subs', profile=ADMIN)[1]['saved'] is False, 'Gendan standard genskaber de 11 kolonner')
    pg.evaluate("document.getElementById('subColsPop').open=false")

    print('3) Detaljer foldet ud under rækken (design C):')
    pg.click('#subRows [data-open="SubU161001"]'); settle(500)
    nxt = pg.evaluate("(()=>{const tr=document.querySelector('#subRows tr[data-sid=\"SubU161001\"]');return tr.nextElementSibling&&tr.nextElementSibling.contains(document.getElementById('subDetail'))})()")
    check(nxt, 'Detaljerne står i rækken direkte under den valgte aftale')
    wl = pg.eval_on_selector('#subListRegion', 'e=>e.getBoundingClientRect().width'); wt = pg.eval_on_selector('#subTable', 'e=>e.getBoundingClientRect().width')
    check(pg.locator('aside#subDetail, .crm-split.open').count() == 0 and wt >= wl - 2, 'Intet højrepanel: listen beholder hele bredden')
    btn = '#subRows [data-open="SubU161001"]'
    check(pg.get_attribute(btn, 'aria-expanded') == 'true' and pg.get_attribute(btn, 'aria-controls') == 'subDetail' and '▾' in pg.inner_text(btn), 'Knappen: aria-expanded, aria-controls og ▾')
    check(pg.get_attribute('#subDetail', 'role') == 'region' and pg.get_attribute('#subDetail', 'aria-labelledby') == 'subDetailH'
          and pg.evaluate("document.activeElement.id") == 'subDetail', 'Detaljefeltet er en region med overskrift og får fokus')
    nums = pg.eval_on_selector_all('#subDetail .sub-xnums dt', 'x=>x.map(e=>e.textContent)')
    check(nums == ['Fornyelse', 'Frist for ændring/opsigelse', 'Slut', 'Automatisk fornyelse', 'Månedlig pris'], f'Én række med de fem nøgletal ({nums})')
    det = pg.inner_text('#subDetail')
    check(dk(R1) in det and '12 mdr.' in det and '250 USD' in det and 'TESTKUNDE ALFA A/S' in det and 'SubU161001 · E3-N-AIR' in det, 'Overskrift og nøgletal viser aftalens data')
    info = pg.inner_text('#subDetail .sub-xinfo')
    check(all(t in info for t in ('Aftaleoplysninger', 'Subscription-ID', 'Åbn i Cisco', 'Produkt', 'PO-001', 'Statuskategori', 'Kilder', 'Teamets ark')), 'Grå boks "Aftaleoplysninger" med alle felter')
    check(pg.locator('#subDetail #subDAgent, #subDetail #subDStatus, #subDetail #subDNotice, #subDetail #subNoteSave, #subDetail #subHistBtn, #subDetail #subLinesBtn').count() == 6,
          'Arbejdsfeltet (Ansvarlig, Status, Kommentar) og handlingerne er med')
    pos = pg.evaluate("(()=>{const w=document.querySelector('.sub-xwork').getBoundingClientRect(),i=document.querySelector('.sub-xinfo').getBoundingClientRect();return [w.left<i.left, Math.abs(w.top-i.top)<5]})()")
    check(pos == [True, True], f'Arbejdsfeltet til venstre, Aftaleoplysninger til højre ({pos})')
    vis = pg.evaluate("(()=>{const r=document.getElementById('subListRegion').getBoundingClientRect(),i=document.querySelector('.sub-xinfo').getBoundingClientRect();return i.right<=r.right+1})()")
    check(vis, 'Hele detaljefeltet er synligt uden vandret rulning, selv om tabellen er bred')
    pg.click('#subRows [data-open="SubU161004"]'); settle(500)
    check(pg.locator('#subRows tr.sub-xrow').count() == 1 and pg.get_attribute('#subRows [data-open="SubU161001"]', 'aria-expanded') == 'false'
          and 'Anden aftale for samme kunde' in pg.input_value('#subDNotice'), 'Kun én aftale er åben; samme kundes anden aftale åbner sine egne data')
    pg.click('#subRows [data-open="SubU161004"]'); settle(300)
    check(pg.locator('#subRows tr.sub-xrow').count() == 0 and pg.evaluate("document.activeElement.dataset.open") == 'SubU161004', 'Klik på kundenavnet igen lukker; fokus tilbage på knappen')
    pg.keyboard.press('Enter'); settle(500); pg.keyboard.press('Escape'); settle(300)
    check(pg.locator('#subRows tr.sub-xrow').count() == 0 and pg.evaluate("document.activeElement.dataset.open") == 'SubU161004', 'Tastatur: Enter åbner, Escape lukker')
    pg.click('#subRows [data-open="SubU161002"]'); settle(500)
    pg.fill('#subDNotice', 'Ny kommentar fra testen'); pg.click('#subNoteSave'); settle(1200)
    x2 = call('GET', '/api/subscriptions?q=SubU161002&window=all', profile=ADMIN)[1]['rows'][0]
    check(x2['notice'] == 'Ny kommentar fra testen' and 'Kommentaren er gemt' in pg.inner_text('#subDetailMsg') and pg.locator('#subRows tr.sub-xrow').count() == 1,
          'Gem kommentar gemmer med den eksisterende handling; detaljerne forbliver åbne')
    pg.fill('#subDNotice', 'Ikke gemt endnu'); pg.select_option('#subStatus', 'unhandled'); settle(1200)
    pg.select_option('#subDStatus', 'Booket'); settle(1500)
    stale = pg.locator('#subRows tr[data-sid="SubU161002"][data-stale]').count()
    check(call('GET', '/api/subscriptions?q=SubU161002&window=all', profile=ADMIN)[1]['rows'][0]['status'] == 'Booket' and stale == 1
          and pg.locator('#subRows tr.sub-xrow').count() == 1 and pg.input_value('#subDNotice') == 'Ikke gemt endnu',
          'Status skiftet under filteret "Ikke behandlet": aftalen bliver stående med detaljerne og den ikke-gemte tekst')
    check('Passer ikke længere til filtrene' in pg.inner_text('#subRows tr[data-sid="SubU161002"]'), 'Rækken forklarer, at den forsvinder, når detaljerne lukkes')
    pg.click('#subDetailClose'); settle(400)
    check(pg.locator('#subRows tr[data-sid="SubU161002"]').count() == 0 and pg.locator('#subRows tr.sub-xrow').count() == 0, 'Luk detaljer: aftalen forsvinder fra den filtrerede liste')
    pg.select_option('#subStatus', ''); settle(1000)
    pg.click('#subRows [data-open="SubU161001"]'); settle(400); pg.click('#subLinesBtn'); settle(800)
    check(pg.get_attribute('#subLinesBtn', 'aria-expanded') == 'true' and 'Ingen licenslinjer' in pg.inner_text('#subLinesBox'), 'Vis licenslinjer foldes ud nederst i detaljerne')
    os.makedirs('shots', exist_ok=True); pg.screenshot(path='shots/subs_161_open.png', full_page=False)
    pg.click('#subDetailClose'); settle(300)

    print('4) Subscriptions-ark (kildevisning) viser datoer:')
    pg.click('a.nav-item[href="#subSheetPanel"]') if pg.locator('a.nav-item[href="#subSheetPanel"]').count() else pg.evaluate("window.subSheetLoad()")
    pg.wait_for_function("document.querySelectorAll('#ssRows tr td').length>3", timeout=15000); settle(500)
    ss = pg.inner_text('#ssRows')
    check(dk(R1) in ss and dk(R3) in ss and not re.search(r'\b4\d{4}\b', ss), 'Fornyelse og Slut vises som dansk dato i kildevisningen (ingen serietal)')

    print('5) Skrivebeskyttet visning (Carl: kun Se):')
    pg.evaluate("localStorage.setItem('crm_me','%s')" % VIEWER); open_subs(pg)
    pg.click('#subRows [data-open="SubU161001"]'); settle(500)
    check(pg.locator('#subDetail select, #subDetail textarea, #subNoteSave').count() == 0 and 'Ansvarlig' in pg.inner_text('#subDetail .sub-xwork'),
          'Ansvarlig, Status og Kommentar vises som tekst; ingen Gem kommentar')
    check(pg.is_visible('#subNoteMore') or len(pg.inner_text('#subNoteRO')) > 100, 'Lang kommentar: de første linjer + "Vis hele kommentaren" (når den er længere end 6 linjer)')
    st, _ = call('POST', '/api/me/cols', {'view': 'subs', 'cols': ['sel', 'customer']}, VIEWER)
    check(st == 200, f'Carl (kun Se) må gemme sit eget kolonnevalg ({st})')
    st = crm_login.raw('POST', '/api/me/cols', {'view': 'subs', 'cols': ['sel', 'customer']})[0]
    check(st == 401, f'Uden login gemmes intet ({st})')   # #183
    pg.evaluate("localStorage.setItem('crm_me','%s')" % ADMIN)

    print('6) Smal skærm (375 px):')
    m = crm_login.browser_context(br, viewport={'width': 375, 'height': 800}, is_mobile=True, has_touch=True)
    m.add_init_script("localStorage.setItem('crm_show_collection_modules','1');localStorage.setItem('crm_me',%s)" % json.dumps(ADMIN))
    mp = m.new_page(); mp.on('pageerror', lambda e: errs.append(str(e))); mp.goto(B + '/#subPanel'); mp.wait_for_timeout(1800)
    if not mp.is_visible('#subPanel'):
        mp.evaluate("document.querySelector('a.nav-item[href=\"#subPanel\"]').click()"); mp.wait_for_timeout(1500)
    mp.wait_for_function("document.querySelectorAll('#subRows tr[data-sid]').length>0", timeout=30000); mp.wait_for_timeout(600)
    if mp.get_attribute('#subTabs [aria-selected=true]', 'data-tab') != 'team': mp.click('#subTabs [data-tab=team]'); mp.wait_for_timeout(900)
    check(mp.evaluate('document.documentElement.scrollWidth') <= 376, 'Ingen vandret rulning af siden')
    vis = mp.eval_on_selector('#subRows tr[data-sid="SubU161001"]', 'tr=>[...tr.children].filter(td=>getComputedStyle(td).display!=="none").map(td=>td.className)')
    card = mp.inner_text('#subRows tr[data-sid="SubU161001"]')
    check(set(vis) >= {'sc-customer', 'sc-status', 'sc-renewal'} and len(vis) <= 4 and 'SubU161001 · E3-N-AIR' in card and dk(R1) in card,
          f'Hver aftale som et kort: kunde + status, ID · produkt og Fornyelse ({vis})')
    mp.click('#subRows [data-open="SubU161001"]'); mp.wait_for_timeout(600)
    w = mp.eval_on_selector('#subDetail', 'e=>e.getBoundingClientRect().width'); gc = mp.evaluate("getComputedStyle(document.querySelector('.sub-xnums')).gridTemplateColumns.split(' ').length")
    lay = mp.evaluate("(()=>{const w=document.querySelector('.sub-xwork').getBoundingClientRect(),i=document.querySelector('.sub-xinfo').getBoundingClientRect();return i.top>=w.bottom-1})()")
    lw = mp.eval_on_selector('#subListRegion', 'e=>e.clientWidth')
    check(w >= lw - 20 and gc == 2 and lay and mp.evaluate('document.documentElement.scrollWidth') <= 376, f'Detaljer i fuld bredde ({w:.0f} px), nøgletal 2×2, felterne under hinanden')
    tgt = mp.eval_on_selector_all('#subDetailClose, #subNoteSave, #subHistBtn, #subLinesBtn', 'x=>Math.min(...x.map(e=>e.getBoundingClientRect().height))')
    check(tgt >= 44, f'Knapper mindst 44 px ({tgt:.0f})')
    mp.screenshot(path='shots/subs_161_375.png', full_page=True); m.close()

    # Fornyelsesoverblikkets skærm (13 kolonner, profilgemt valg) dækkes af cols_158_ui_test; her kun at valgene er adskilte
    print('7) Fornyelsesoverblikket (regression):')
    check(call('GET', '/api/me/cols?view=renewal', profile=ADMIN)[1]['cols'] == ['sel', 'customer', 'kam'], 'Annas valg i Fornyelsesoverblikket er uændret efter alt ovenfor')
    check(not errs, f'Ingen JavaScript-fejl ({errs[:2]})')
    br.close()
print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
