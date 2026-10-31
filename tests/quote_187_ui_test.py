"""#187 (ejerens beslutninger 31-10-2026, designspec 6542981705): sortering, kolonnefiltre og kolonnevalg i tilbudslisten –
brugerfladen og serverens kontrol.
* standard: alle nuværende kolonner undtagen Rabat % (mærket "Rabat <r> %" i DG-feltet, når Rabat % er skjult); Kolonner …
  gemmes på profilen, gælder alle tilbud og efter genindlæsning; Gendan standard; ✓ står fast;
* sortering op/ned/fjern på tal og dato, ens værdier i oprindelig rækkefølge, tomme sidst, aria-sort;
* kolonnefiltre (vælg værdier og "indeholder") på Status og Valgt service; mærker; "X linjer skjult af filter"; tom liste;
* valget bevares ved filterskift; "Markér alle viste linjer"; massehandlinger rammer kun viste linjer; advarsel ved skjulte
  valgte linjer; skjulte linjer ændres ikke; "Fravælg <m> viste linjer?";
* rettelse i en sorteret liste: linjen bliver stående + "Sortér igen";
* totaler, forhåndsvisning og Gem er ens med og uden filtre/skjulte kolonner (alle linjer); filter og sortering nulstilles,
  når tilbuddet lukkes; tastatur (Enter/Escape i overskriftsmenuen); 375 px uden vandret rulning; kun med tilbudsadgang.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE …, Anna = administrator, Bo = uden tilbudsadgang). Kør fra repo-roden: python tests/quote_187_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import sys, os, json, re, urllib.request, urllib.parse
from playwright.sync_api import sync_playwright

B = 'http://127.0.0.1:8765'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
op = crm_login.opener()
TOKEN = re.search(r"const T='([^']+)'", op.open(B + '/').read().decode()).group(1)
def call(method, path, data=None, profile=''):
    h = {'X-CRM-Token': TOKEN, 'Content-Type': 'application/json'}
    if profile: h['X-CRM-Profile'] = urllib.parse.quote(profile)
    req = urllib.request.Request(B + path, data=None if data is None else json.dumps(data).encode(), headers=h, method=method)
    try:
        with op.open(req, timeout=120) as r: return r.status, json.loads(r.read() or b'{}')
    except urllib.error.HTTPError as e: return e.code, json.loads(e.read() or b'{}')

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps['Anna'], 'teams': ['renewal'], 'is_admin': True}, 'Anna')
st_bo = call('POST', '/api/users/access', {'id': emps['Bo'], 'teams': ['renewal'], 'is_admin': False,
                                            'perms': {'home': 'view', 'renewal': 'view', 'quotes_renewal': '', 'quotes_ea': ''}}, 'Anna')[0]
LDOS = ['2029-01-31', '2029-01-31', '2029-05-31', '2029-05-31', '2030-06-30', '2030-06-30', '2030-06-30', '2030-06-30']
def line(i, service, list_usd, net, end, **kw):
    x = {'product': f'TEST-PROD-{i}', 'serial': f'FOCT18700{i}', 'instance': f'18700{i}', 'qty': '1', 'service': service, 'major_minor': 'Major',
         'start': str(int(end) - 365), 'end': end, 'last_support': LDOS[i], 'net_usd': net, 'list_usd': list_usd, 'description': f'Opdigtet linje {i}', 'excluded': False, 'tier': 'Basic', 'line_dg': '20'}
    x.update(kw); return x
L = [line(0, 'PSRT', '300.00', '100.00', '46365'),
     line(1, 'C4P', '500.00', '200.00', '46300', discount='10'),
     line(2, 'PSRT', '', '150.00', '46200', tier='Premium', line_dg='40'),
     line(3, 'C4P', '200.00', '50.00', '46100', excluded=True),
     line(4, 'SNT', '500.00', '120.00', '46400'),
     line(5, 'PSRT', '100.00', '40.00', '46000'),
     line(6, 'C4P', '50.00', '20.00', '46500'),
     line(7, 'SNT', '', '80.00', '46250')]
def quote(draft):
    return {'kind': 'renewal', 'lines': L, 'name': 'TESTKUNDE TILBUDSLISTE A/S', 'draft': draft, 'owner': 'Anna', 'dg': '20', 'fx': '1',
            'fx_date': '2026-10-31', 'currency': 'USD', 'language': 'da', 'save_mode': 'new_version', 'fx_meta': {'mode': 'manual', 'reason': 'Test'}}
st1, q1 = call('POST', '/api/save', quote('KL-18701'), 'Anna')
st2, q2 = call('POST', '/api/save', quote('KL-18702'), 'Anna')
QA, QB = q1.get('id'), q2.get('id')
check(st1 == 200 and st2 == 200 and QA and QB and st_bo == 200, f'To opdigtede tilbud med 8 linjer oprettet ({st1}, {st2}, Bo: {st_bo})')

print('1) Serverens kontrol af kolonnevalget:')
st, d = call('GET', '/api/me/cols?view=quote', profile='Anna')
check(st == 200 and d.get('saved') is False, 'Intet gemt fra start – standarden gælder')
st, d = call('POST', '/api/me/cols', {'view': 'quote', 'cols': ['product', 'kam']}, 'Bo')
check(st == 403, f'Uden adgang til tilbud kan kolonnevalget ikke gemmes ({st})')
st, d = call('POST', '/api/me/cols', {'view': 'quote', 'reset': True}, 'Anna')
check(st == 200, 'Administratoren kan gemme/gendanne')

ROWS = "()=>[...document.querySelectorAll('#lines tr [data-pick]')].map(e=>+e.dataset.pick)"
HEADS = "()=>[...document.querySelectorAll('#lineTable>thead>tr>th')].filter(e=>getComputedStyle(e).display!=='none').map(e=>e.dataset.col||'pick')"
os.makedirs('shots', exist_ok=True)
with sync_playwright() as p:
    br = p.chromium.launch()
    ctx = crm_login.browser_context(br, viewport={'width': 1600, 'height': 1000})
    ctx.add_init_script("try{localStorage.setItem('crm_me','Anna')}catch(e){}")
    pg = ctx.new_page(); errs, dialogs = [], []
    pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.on('dialog', lambda dl: (dialogs.append(dl.message), dl.accept()))
    pg.goto(B + '/'); pg.wait_for_timeout(1200)
    def open_quote(qid):
        pg.evaluate(f'openQuote({qid})'); pg.wait_for_function("()=>document.querySelectorAll('#lines tr [data-pick]').length>0", timeout=15000); pg.wait_for_timeout(500)
    def colmenu(col):
        pg.click(f'#lineTable th[data-col="{col}"] .cf-btn'); pg.wait_for_selector('.cf-pop:not([hidden]) .cf-list input', timeout=5000)
    def act(a):
        pg.click(f'.cf-pop:not([hidden]) [data-act="{a}"]'); pg.wait_for_timeout(600)
    def rows(): return pg.evaluate(ROWS)
    def src(i, k): return pg.evaluate(f'String(source[{i}].{k}??"")')
    open_quote(QA)

    print('2) Standard, Kolonner … og rabat-mærket:')
    h = pg.evaluate(HEADS)
    check(len(h) == 19 and 'disc' not in h and h[0] == 'pick' and h[1] == 'status' and h[-1] == 'sales', f'Standard: ✓ + 18 kolonner i nuværende rækkefølge, Rabat % skjult ({len(h)})')
    check(pg.locator('#filterTier, #filterStatus').count() == 0 and pg.is_visible('#search'), 'Søgefeltet er bevaret; de to faste valg er væk')
    badge = pg.locator('#lines tr:has([data-pick="1"]) .q-discbadge')
    check(badge.count() == 1 and badge.is_visible() and 'Rabat 10 %' in badge.inner_text(), 'Linje med kunderabat: mærket "Rabat 10 %" i DG-feltet')
    check(pg.locator('#lines tr:has([data-pick="0"]) .q-discbadge').count() == 0, 'Linje uden rabat: intet mærke')
    check('Viser 8 af 8 linjer' in pg.inner_text('#qCount') and 'skjult' not in pg.inner_text('#qCount'), f'Antal: {pg.inner_text("#qCount")!r}')
    check(pg.is_hidden('#qBulk'), 'Handlingsbjælken vises kun med valgte linjer')
    pg.click('#qCols'); pg.wait_for_timeout(600)
    menu = pg.inner_text('#qColsMenu')
    check('gemmes på din profil (Anna)' in menu and 'ændrer ikke kundetilbud, PDF, Excel eller Navision' in menu and '18 af 19 kolonner vises' in menu
          and 'står altid først' in menu and 'standard: skjult' in menu, 'Menuen: profil, "ændrer ikke kundetilbud …", 18 af 19, ✓ fast, "standard: skjult"')
    pv0 = pg.inner_text('#preview'); sum0 = pg.inner_text('#summary')
    pg.uncheck('#qColsMenu input[data-col="cost"]'); pg.wait_for_timeout(700)
    pg.check('#qColsMenu input[data-col="disc"]'); pg.wait_for_timeout(700)
    h = pg.evaluate(HEADS)
    check('cost' not in h and 'disc' in h and not badge.is_visible(), 'Kostpris USD skjules; Rabat % vælges til – mærket forsvinder')
    check(pg.inner_text('#preview') == pv0 and pg.inner_text('#summary') == sum0, 'Forhåndsvisning og nøgletal er uændrede af kolonnevalget')
    st, d = call('GET', '/api/me/cols?view=quote', profile='Anna')
    check(d.get('saved') and 'cost' not in d['cols'] and 'disc' in d['cols'], 'Valget er gemt på profilen')
    pg.click('#qCols')
    pg.reload(); pg.wait_for_timeout(1200); open_quote(QB)
    h = pg.evaluate(HEADS)
    check('cost' not in h and 'disc' in h, 'Valget gælder efter genindlæsning og på et andet tilbud')
    pg.click('#qCols'); pg.wait_for_timeout(300); pg.click('#qColsMenu [data-cols-reset]'); pg.wait_for_timeout(700); pg.click('#qCols')
    h = pg.evaluate(HEADS)
    check(len(h) == 19 and 'cost' in h and 'disc' not in h and call('GET', '/api/me/cols?view=quote', profile='Anna')[1].get('saved') is False, 'Gendan standard')

    print('3) Sortering:')
    open_quote(QA)
    colmenu('list'); act('desc')
    check(rows() == [1, 4, 0, 3, 5, 6, 2, 7], f'Listepris største først; ens værdier i oprindelig rækkefølge; uden listepris sidst ({rows()})')
    th = pg.locator('#lineTable th[data-col="list"]')
    check(th.get_attribute('aria-sort') == 'descending' and '↓' in th.inner_text(), 'aria-sort="descending" og pil i overskriften')
    check(pg.locator('#lineTable th[data-col="product"]').get_attribute('aria-sort') == 'none', 'Andre kolonner: aria-sort="none"')
    check('Sorteret' in pg.inner_text('#qColFilterBar') and pg.is_visible('#qResetView'), 'Mærket "Sorteret" og "Nulstil filtre og sortering" vises')
    colmenu('end'); act('asc')
    check(rows() == [5, 3, 2, 7, 1, 0, 4, 6], f'Slutdato ældste først (én sortering ad gangen) ({rows()})')
    colmenu('end')
    check(pg.locator('.cf-pop:not([hidden]) [data-act="unsort"]').is_enabled(), '"Fjern sortering" findes i menuen')
    act('unsort')
    check(rows() == list(range(8)) and pg.locator('#lineTable th[data-col="end"]').get_attribute('aria-sort') == 'none', 'Fjern sortering: oprindelig rækkefølge')

    print('4) Kolonnefiltre:')
    colmenu('status')
    pg.click('.cf-pop:not([hidden]) .cf-list label:has-text("Fravalgt") input'); pg.click('.cf-pop:not([hidden]) .cf-ok'); pg.wait_for_timeout(700)
    check(rows() == [0, 1, 2, 4, 5, 6, 7], f'Status: kun Aktiv ({rows()})')
    check('Viser 7 af 8 linjer · 1 linje skjult af filter' in pg.inner_text('#qCount'), f'Antal: {pg.inner_text("#qCount")!r}')
    check('cf-on' in (pg.locator('#lineTable th[data-col="status"]').get_attribute('class') or '') and 'Status' in pg.inner_text('#qColFilterBar'), 'Overskriften er markeret, og mærket vises')
    check(pg.inner_text('#summary') == sum0 and pg.inner_text('#preview') == pv0, 'Totaler og forhåndsvisning omfatter fortsat alle linjer')
    colmenu('service'); pg.fill('.cf-pop:not([hidden]) .cf-search', 'atea'); pg.wait_for_timeout(500); pg.click('.cf-pop:not([hidden]) .cf-ok'); pg.wait_for_timeout(700)
    check(rows() == [0, 2, 5], f'Valgt service indeholder "atea": kun PSRT-linjerne (Basic og Premium) ({rows()})')

    print('4b) Datofiltre med dansk dato kan åbnes og justeres igen (review AFL-198-2):')
    import datetime
    def dk(v):
        d = datetime.date.fromisoformat(v) if '-' in v else datetime.date(1899, 12, 30) + datetime.timedelta(int(v))
        return d.strftime('%d-%m-%Y')
    colmenu('status'); act('clear'); colmenu('service'); act('clear')
    for col, field in (('ldos', 'last_support'), ('start', 'start'), ('end', 'end')):
        lab = [dk(x[field]) for x in L]
        def apply_search(term):
            colmenu(col); pg.fill('.cf-pop:not([hidden]) .cf-search', term); pg.wait_for_timeout(500)
            pg.click('.cf-pop:not([hidden]) .cf-ok'); pg.wait_for_timeout(700)
        def reopen():
            colmenu(col); pg.wait_for_timeout(300)
            return (pg.locator('.cf-pop:not([hidden]) .cf-list input[data-i]').count(), pg.locator('.cf-pop:not([hidden]) .cf-list input[data-i]:checked').count(),
                    pg.is_enabled('.cf-pop:not([hidden]) .cf-ok'))
        apply_search(lab[0])
        want = [i for i in range(8) if lab[i] == lab[0]]
        check(rows() == want, f'{col}: søgning på {lab[0]} viser de matchende linjer ({rows()})')
        n, k, ok = reopen()
        check(n == 1 and k == 1 and ok, f'{col}: genåbnet – den matchende dato er markeret, og OK er aktiv ({n} værdier, {k} markeret, OK {ok})')
        pg.keyboard.press('Escape'); pg.wait_for_timeout(300)
        check(rows() == want, f'{col}: Escape ændrer ikke filteret')
        years = {}
        for v in set(lab): years.setdefault(v[-4:], set()).add(v)
        year = max(years, key=lambda y: len(years[y]))
        apply_search('-' + year)
        inyear = [i for i in range(8) if lab[i].endswith(year)]
        n, k, ok = reopen()
        check(rows() == inyear and n == len(years[year]) >= 2 and k == n and ok, f'{col}: "-{year}" – alle {n} datoer markeret ved genåbning, OK aktiv')
        first = min(years[year], key=lambda v: v[6:] + v[3:5] + v[:2])
        pg.click('.cf-pop:not([hidden]) .cf-list input[data-i="0"]'); pg.click('.cf-pop:not([hidden]) .cf-ok'); pg.wait_for_timeout(700)
        check(rows() == [i for i in inyear if lab[i] != first], f'{col}: justeret – {first} fravalgt, de øvrige datoer i {year} vises ({rows()})')
        colmenu(col); act('clear')
    check(rows() == list(range(8)), 'Datofiltrene er ryddet igen')
    colmenu('status'); pg.click('.cf-pop:not([hidden]) .cf-list label:has-text("Fravalgt") input'); pg.click('.cf-pop:not([hidden]) .cf-ok'); pg.wait_for_timeout(700)
    colmenu('service'); pg.fill('.cf-pop:not([hidden]) .cf-search', 'atea'); pg.wait_for_timeout(500); pg.click('.cf-pop:not([hidden]) .cf-ok'); pg.wait_for_timeout(700)
    check(rows() == [0, 2, 5], 'Status- og servicefilteret er sat igen')

    print('5) Valgte linjer og massehandlinger:')
    pg.check('#selectAll'); pg.wait_for_timeout(500)
    check(pg.is_visible('#qBulk') and pg.inner_text('#selectionCount').startswith('3 valgt'), 'Markér alle viste linjer: 3 valgt, bjælken vises')
    pg.click('#lineTable th[data-col="service"] .cf-btn'); act('clear')
    check(pg.evaluate('selected.size') == 3 and len(rows()) == 7, 'Valget bevares, når filteret ændres')
    pg.check('[data-pick="1"]'); pg.wait_for_timeout(300)
    colmenu('service'); pg.fill('.cf-pop:not([hidden]) .cf-search', 'atea'); pg.wait_for_timeout(500); pg.click('.cf-pop:not([hidden]) .cf-ok'); pg.wait_for_timeout(700)
    w = pg.inner_text('#qHiddenWarn')
    check(pg.is_visible('#qHiddenWarn') and '1 af de valgte linjer er skjult af filter' in w and 'kun de 3 viste linjer' in w and '(3 vises)' in pg.inner_text('#selectionCount'),
          f'Advarsel før handling: {w!r}')
    before1 = (src(1, 'line_dg'), src(1, 'excluded'))
    pg.fill('#bulkDg', '33'); pg.click('#applyDg'); pg.wait_for_timeout(900)
    check([src(i, 'line_dg') for i in (0, 2, 5)] == ['33'] * 3 and (src(1, 'line_dg'), src(1, 'excluded')) == before1, 'Anvend DG rammer kun de viste valgte linjer – den skjulte er uændret')
    dialogs.clear(); pg.click('#removeSelected'); pg.wait_for_timeout(900)
    check(dialogs and dialogs[-1] == 'Fravælg 3 viste linjer?', f'Bekræftelsen nævner de viste linjer ({dialogs[-1:]})')
    check([src(i, 'excluded') for i in (0, 2, 5)] == ['true'] * 3 and src(1, 'excluded') == 'false', 'Kun de viste valgte linjer er fravalgt')
    check(rows() == [0, 2, 5] and pg.is_visible('#qFrozen'), 'Linjerne bliver stående efter rettelsen (også selv om Status-filteret nu ikke passer) + besked')
    pg.click('#qResort'); pg.wait_for_timeout(700)
    check(rows() == [] and 'Ingen linjer passer til filtrene' in pg.inner_text('#lines') and 'tæller med i totalen' in pg.inner_text('#lines'), 'Sortér igen: filtrene gælder igen – tom liste med forklaring')
    pg.click('#lines [data-q-resetview]'); pg.wait_for_timeout(700)
    check(rows() == list(range(8)) and pg.is_hidden('#qResetView'), 'Nulstil filtre og sortering: alle 8 linjer igen')
    pg.click('#qUnselect'); pg.wait_for_timeout(400)
    pg.click('#restoreSelected') if pg.is_visible('#restoreSelected') else None
    pg.evaluate('for(const i of [0,2,5])selected.add(i)'); pg.evaluate('render()'); pg.wait_for_timeout(600); pg.click('#restoreSelected'); pg.wait_for_timeout(800)
    check(all(src(i, 'excluded') == 'false' for i in (0, 2, 5)), 'Gendan valgte')

    print('6) Rettelse i en sorteret liste:')
    colmenu('dg'); act('asc')
    first = rows()[0]
    pg.fill(f'[data-dg="{first}"]', '99'); pg.dispatch_event(f'[data-dg="{first}"]', 'change'); pg.wait_for_timeout(900)
    check(rows()[0] == first and pg.is_visible('#qFrozen') and 'Rækkefølgen er holdt fast' in pg.inner_text('#qFrozen'), 'Den rettede linje bliver stående – beskeden vises')
    pg.click('#qResort'); pg.wait_for_timeout(700)
    check(rows()[-1] == first and pg.is_hidden('#qFrozen'), 'Sortér igen: linjen flytter til sin nye plads')

    print('7) Gem omfatter alle linjer; filter nulstilles, når tilbuddet lukkes:')
    pg.fill('#search', 'TEST-PROD-3'); pg.wait_for_timeout(700)
    check(rows() == [3] and 'Viser 1 af 8 linjer · 7 linjer skjult af filter' in pg.inner_text('#qCount'), 'Søgning: 1 af 8 vises')
    pg.click('#save'); pg.wait_for_timeout(1500)
    if pg.is_visible('#lrX'): pg.click('#lrX'); pg.wait_for_timeout(300)   # koblingsresultatet efter Gem (#80)
    st, qd = call('GET', f'/api/quotes/{QA}', profile='Anna')
    check(st == 200 and len(qd.get('lines', [])) == 8, f'Opdater tilbud med filter: alle 8 linjer gemmes ({len(qd.get("lines", []))})')
    open_quote(QA)
    check(pg.input_value('#search') == '' and rows() == list(range(8)) and pg.is_hidden('#qColFilterBar') and pg.evaluate('selected.size') == 0,
          'Åbnes tilbuddet igen: søgning, filtre, sortering og valg er nulstillet')

    print('8) Tastatur:')
    pg.focus('#lineTable th[data-col="product"] .cf-btn'); pg.keyboard.press('Enter'); pg.wait_for_timeout(500)
    check(pg.evaluate("document.activeElement.classList.contains('cf-search')"), 'Enter åbner menuen med fokus i "Søg i værdier"')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(300)
    check(pg.locator('.cf-pop:not([hidden])').count() == 0 and pg.evaluate("document.activeElement===document.querySelector('#lineTable th[data-col=\"product\"] .cf-btn')"),
          'Escape lukker uden ændring, og fokus går tilbage til overskriften')
    lbl = pg.get_attribute('#lineTable th[data-col="product"] .cf-btn', 'aria-label')
    check(lbl == 'Produktnummer. Sortér og filtrér', f'Overskriftsknappens navn ({lbl!r})')
    pg.screenshot(path='shots/quote_187_1600.png', full_page=False)

    print('9) 375 px:')
    m = br.new_context(viewport={'width': 375, 'height': 800}); crm_login.browser(m); m.add_init_script("try{localStorage.setItem('crm_me','Anna')}catch(e){}")
    pm = m.new_page(); pm.on('pageerror', lambda e: errs.append(str(e))); pm.goto(B + '/'); pm.wait_for_timeout(1200)
    pm.evaluate(f'openQuote({QA})'); pm.wait_for_function("()=>document.querySelectorAll('#lines tr [data-pick]').length>0", timeout=15000); pm.wait_for_timeout(600)
    pm.check('[data-pick="0"]'); pm.wait_for_timeout(400)
    over = pm.evaluate('document.documentElement.scrollWidth-document.documentElement.clientWidth')
    bh = pm.evaluate("Math.min(...[...document.querySelectorAll('#qBulk button')].filter(b=>b.offsetParent).map(b=>b.getBoundingClientRect().height))")
    check(over <= 0 and bh >= 44, f'Ingen vandret rulning af siden ({over}); knapper i bjælken mindst 44 px ({bh})')
    pm.screenshot(path='shots/quote_187_375.png', full_page=False)
    m.close()
    check(not errs, f'Ingen JavaScript-fejl ({errs[:2]})')
    br.close()

print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
