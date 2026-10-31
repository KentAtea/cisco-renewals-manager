"""#165: kolonnevalg på PMC-ark, Cisco Service, Cisco Licenser, Cisco Subscriptions og Subscriptions-ark – gemt pr.
medarbejderprofil og visning på serveren (/api/me/cols), i brugerfladen og via API: standard = sidens nuværende kolonner,
fast Kunde/markering, skjul og vis, genåbning, anden browser, anden profil, Gendan standard kun for den aktuelle side,
"· filter er aktivt" ved en skjult kolonne med kolonnefilter (filteret gælder stadig, antal uændret), menuhøjde med
rulning, Escape, 375 px, og at hver visning kræver Se på den funktion, siden hører under.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data (testdata/synth_*,
Anna = administrator, Bo = kun Fornyelsesoverblik, Carl = Fornyelsesoverblik og Subscriptions). Kør fra repo-roden:
python tests/cols_165_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import sys, os, json, re, urllib.request, urllib.parse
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
ADMIN, REN, BOTH = 'Anna', 'Bo', 'Carl'
if call('GET', '/api/pmc', profile=ADMIN)[1].get('total'):
    sys.exit('Testen kræver en tom database (start serveren i en mappe uden renewals.db).')
cols = lambda view, prof: call('GET', '/api/me/cols?view=' + view, profile=prof)[1]
# (visning, menupunkt, tabel, knap, menu, antal standardkolonner, en kolonne der skjules, dens overskrift)
# #174: Cisco-siderne har nu alle CCW-R-kolonner i grupper; standard = designspecens kolonner (Start og Slut i alle tre) –
# den lange liste, søgning og grupper testes i tests/cols_174_ui_test.py
PAGES = [('pmc', '#pmcPanel', '#pmcTable', '#pmcCols', '#pmcColsMenu', 18, 'serial', 'Serienummer'),
         ('ccwr_service', '#ciscoServicePanel', '#ccwr_service_table', '#ccwr_service_cols', '#ccwr_service_colsMenu', 10, 'serial', 'Serienummer'),
         ('ccwr_license', '#ciscoLicensePanel', '#ccwr_license_table', '#ccwr_license_cols', '#ccwr_license_colsMenu', 9, 'licence_type', 'Licenstype'),
         ('ccwr_subscription', '#ciscoSubPanel', '#ccwr_subscription_table', '#ccwr_subscription_cols', '#ccwr_subscription_colsMenu', 8, 'quantity', 'Antal'),
         ('subsheet', '#subSheetPanel', '#ssTable', '#ssCols', '#ssColsMenu', 11, 'agent', 'Service ansvarlig')]

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'perms': {'home': 'view', 'renewal': 'edit', 'subs': ''}}, ADMIN)
call('POST', '/api/users/access', {'id': emps[BOTH], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
def upload(path, name, extra=None):
    raw = open(os.path.join('testdata', name), 'rb').read()
    return call('POST', path, raw=raw, profile=ADMIN, headers={'X-Filename': name, **(extra or {})})
ok = [upload('/api/pmc/import', 'synth_pmc.xlsx')[0], upload('/api/subscriptions/import', 'synth_internt_subscriptions.xlsx')[0]]
for name, cat in (('synth_ccwr_services.xlsx', 'service'), ('synth_ccwr_licenses.xlsx', 'license'), ('synth_ccwr_subscriptions.xlsx', 'subscription')):
    st, pv = upload('/api/ccwr/preview', name)
    ok.append(call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': name, 'force_category': cat}, ADMIN)[0] if st == 200 else st)
check(ok == [200] * 5, f'PMC-ark, subscription-ark og tre CCW-R-eksporter indlæst ({ok})')

print('1) /api/me/cols for de fem visninger:')
for v, *_ in PAGES:
    check(cols(v, ADMIN) == {'profile': 'Anna', 'saved': False, 'cols': None}, f'{v}: intet gemt for Anna = standarden')
st = crm_login.raw('POST', '/api/me/cols', {'view': 'pmc', 'cols': ['sel', 'customer']})[0]
check(st == 401, f'Uden login kan intet gemmes ({st})')   # #183
st, d = call('POST', '/api/me/cols', {'view': 'pmc', 'cols': ['customer', 'kam'], 'profile': BOTH, 'employee_id': emps[BOTH]}, REN)
check(st == 200 and d['profile'] == 'Bo' and cols('pmc', BOTH)['saved'] is False, 'Et navn/ID fra browseren ignoreres – valget gemmes på den valgte profil')
call('POST', '/api/me/cols', {'view': 'pmc', 'reset': True}, REN)
st1, _ = call('POST', '/api/me/cols', {'view': 'subsheet', 'cols': ['customer']}, REN)
st2, _ = call('POST', '/api/me/cols', {'view': 'ccwr_subscription', 'cols': ['customer']}, REN)
st3, _ = call('POST', '/api/me/cols', {'view': 'ccwr_service', 'cols': ['customer']}, REN)
check(st1 == 403 and st2 == 403 and st3 == 200, f'Subscriptions-siderne kræver Se på Subscriptions; Cisco Service kræver Se på Fornyelsesoverblik ({st1}/{st2}/{st3})')
call('POST', '/api/me/cols', {'view': 'ccwr_service', 'reset': True}, REN)

os.makedirs('shots', exist_ok=True)
with sync_playwright() as p:
    br = p.chromium.launch()
    def browser(prof, width=1500, height=900):
        ctx = crm_login.browser_context(br, viewport={'width': width, 'height': height})
        ctx.add_init_script("if(!sessionStorage.getItem('crm165')){localStorage.setItem('crm_show_collection_modules','1');localStorage.setItem('crm_me',%s);sessionStorage.setItem('crm165','1')}" % json.dumps(prof))
        pg = ctx.new_page(); pg.errs = []; pg.on('pageerror', lambda e: pg.errs.append(str(e))); pg.on('dialog', lambda dl: dl.accept())
        pg.goto(B); pg.wait_for_timeout(1200)
        return ctx, pg
    def openp(pg, page):
        crm_login.nav(pg, page[1])   # #190: på smal skærm via Menu
        pg.wait_for_function("t=>{const r=document.querySelectorAll(t+'>tbody>tr');return r.length>1||(r.length===1&&!/Henter/.test(r[0].innerText))}", arg=page[2], timeout=30000)
        pg.wait_for_timeout(700)
    heads = lambda pg, t: pg.eval_on_selector_all(t + '>thead>tr>th', 'x=>x.filter(e=>getComputedStyle(e).display!=="none").map(e=>(e.querySelector(".cf-head>span")||e.querySelector(":scope>span")||e).textContent.replace(/ [▲▼]$/,"").trim())')
    cells = lambda pg, t: pg.eval_on_selector_all(t + '>tbody>tr:first-child>td', 'x=>x.filter(e=>getComputedStyle(e).display!=="none").length')
    def menu(pg, page, show=True):
        if pg.is_visible(page[4]) != show: pg.click(page[3]); pg.wait_for_timeout(250)
    def toggle(pg, page, key, on):
        menu(pg, page); (pg.check if on else pg.uncheck)(f'{page[4]} input[data-col={key}]'); pg.wait_for_timeout(500)

    print('2) Hver af de fem sider (Anna):')
    ctxA, pg = browser(ADMIN)
    for page in PAGES:
        v, _, t, btn, mn, n, key, label = page
        openp(pg, page)
        h = heads(pg, t)
        check(len(h) == n and cells(pg, t) == n, f'{v}: standard = sidens {n} standardkolonner i sidens rækkefølge ({h[:4]} …)')
        menu(pg, page)
        note = pg.inner_text(mn + ' [data-cols-note]')
        check('gemmes på din profil (Anna)' in note, f'{v}: hjælpelinjen siger, at valget gemmes på profilen ({note!r})')
        check(pg.locator(mn + ' input[data-col=customer]').count() == 0 and pg.locator(mn + ' input[data-col=sel]').count() == 0,
              f'{v}: Kunde (og markeringen) står ikke i menuen og kan ikke skjules')
        sel = mn + (' [data-grp=std] label.crm-opt' if v.startswith('ccwr_') else ' label.crm-opt')   # #174: standardgruppen
        labels = pg.eval_on_selector_all(sel, 'x=>x.map(e=>(e.querySelector(".crm-optname>span")||e).innerText.trim())')
        check(labels == [x for x in h if x not in ('Vælg', 'Kunde')], f'{v}: ét flueben pr. datakolonne med overskriftens navn og rækkefølge')
        toggle(pg, page, key, False)
        h2 = heads(pg, t)
        check(label not in h2 and len(h2) == n - 1 and cells(pg, t) == n - 1, f'{v}: "{label}" skjules straks (overskrift og celler)')
        check(f'Kolonnen {label} er skjult' in pg.inner_text('#crmAnnounce'), f'{v}: ændringen læses op')
        check(cols(v, ADMIN)['cols'] is not None and key not in cols(v, ADMIN)['cols'], f'{v}: valget er gemt på Annas profil på serveren')
        pg.keyboard.press('Escape'); pg.wait_for_timeout(200)
        check(not pg.is_visible(mn) and pg.evaluate('document.activeElement&&document.activeElement.id') == btn[1:], f'{v}: Escape lukker menuen og sender fokus til knappen')
    others = {v: cols(v, ADMIN)['cols'] for v, *_ in PAGES}

    print('3) Genåbning, anden browser og anden profil:')
    pg.reload(); pg.wait_for_timeout(1200)
    for page in PAGES:
        openp(pg, page)
        check(page[7] not in heads(pg, page[2]), f'{page[0]}: valget gælder efter genåbning')
    ctxA2, pg2 = browser(ADMIN)
    for page in PAGES:
        openp(pg2, page)
        check(page[7] not in heads(pg2, page[2]) and len(heads(pg2, page[2])) == page[5] - 1, f'{page[0]}: samme valg i en anden browser')
    ctxA2.close()
    ctxC, pgc = browser(BOTH)
    for page in PAGES:
        openp(pgc, page)
        check(len(heads(pgc, page[2])) == page[5], f'{page[0]}: Carl ser standarden – overtager ikke Annas valg')
    ctxC.close()
    ctxB, pgb = browser(REN)
    check(pgb.locator('a.nav-item[href="#subSheetPanel"]').is_hidden() and pgb.locator('a.nav-item[href="#ciscoSubPanel"]').is_hidden(),
          'Bo (uden Subscriptions) ser ikke Subscriptions-siderne – kolonnevalget giver ingen adgang')
    openp(pgb, PAGES[0])
    check(len(heads(pgb, '#pmcTable')) == 18, 'Bo ser PMC-arkets standard')
    ctxB.close()

    print('4) Gendan standard kun for den aktuelle side:')
    page = PAGES[1]; openp(pg, page); menu(pg, page)
    pg.click(page[4] + ' [data-cols-reset]'); pg.wait_for_timeout(600)
    check(len(heads(pg, page[2])) == page[5] and cols(page[0], ADMIN)['saved'] is False, 'Cisco Service: alle standardkolonner vises igen, og det gemte valg er fjernet')
    check('Standardkolonnerne vises' in pg.inner_text('#crmAnnounce'), 'Gendannelsen læses op')
    check(all(cols(v, ADMIN)['cols'] == others[v] for v, *_ in PAGES if v != page[0]), 'De fire andre sider beholder deres valg')
    check(cols('renewal', ADMIN)['saved'] is False and cols('subs', ADMIN)['saved'] is False, 'Fornyelsesoverblik og Subscriptions-overblik er urørte')
    pg.keyboard.press('Escape')

    print('5) Skjult kolonne med aktivt kolonnefilter (PMC-ark):')
    page = PAGES[0]; openp(pg, page)
    serial = pg.evaluate("document.querySelector('#pmcRows tr td:nth-child(4)').textContent")
    toggle(pg, page, 'serial', True); pg.keyboard.press('Escape')
    pg.click('#pmcTable th[data-col=serial]'); pg.wait_for_selector('.cf-pop:not([hidden]) .cf-search')
    pg.fill('.cf-pop .cf-search', serial); pg.wait_for_timeout(900); pg.click('.cf-pop .cf-ok'); pg.wait_for_timeout(1200)
    cnt = pg.inner_text('#pmcCount')
    toggle(pg, page, 'serial', False)
    flt = pg.locator('#pmcColsMenu [data-col-flt=serial]')
    check(flt.is_visible() and flt.inner_text() == '· filter er aktivt', 'Menuen viser "· filter er aktivt" ved den skjulte kolonne')
    check(pg.locator('#pmcColsMenu [data-col-flt]:visible').count() == 1, 'Kun ved den skjulte kolonne med filter')
    check(pg.inner_text('#pmcCount') == cnt and 'Serienummer' in pg.inner_text('#pmcColFilterBar'), f'Filteret gælder stadig, og antallet er uændret ({cnt})')
    pg.keyboard.press('Escape'); pg.click('#pmcReset'); pg.wait_for_timeout(1200); menu(pg, page)
    check(not flt.is_visible() and pg.inner_text('#pmcCount') != cnt, '"Nulstil" fjerner filteret – og noten forsvinder')
    pg.keyboard.press('Escape')
    check(not pg.errs, f'Ingen JS-fejl ({pg.errs[:2]})')
    ctxA.close()

    print('6) Menuhøjde og smal skærm:')
    ctxS, pgs = browser(ADMIN, width=1200, height=520)
    openp(pgs, PAGES[0]); menu(pgs, PAGES[0])
    m = pgs.evaluate("(()=>{const m=document.querySelector('#pmcColsMenu'),r=m.getBoundingClientRect(),b=m.querySelector('[data-cols-reset]').getBoundingClientRect();return [m.clientHeight,m.scrollHeight,innerHeight,b.bottom<=r.bottom+1&&b.top>=r.top-1]})()")
    check(m[0] <= 0.6 * m[2] + 1 and m[1] > m[0] and m[3], f'PMC-arkets 17 kolonner: menuen er højst 60 % af skærmen, ruller indeni, og "Gendan standard" kan nås ({m})')
    ctxS.close()
    ctxN, pgn = browser(ADMIN, width=375, height=800)
    for page in PAGES:
        openp(pgn, page)
        before = pgn.evaluate('document.documentElement.scrollWidth')
        menu(pgn, page)
        r = pgn.evaluate(f"(()=>{{const r=document.querySelector('{page[4]}').getBoundingClientRect();return [Math.round(r.left),Math.round(r.right),innerWidth,document.documentElement.scrollWidth]}})()")
        check(r[0] >= 0 and r[1] <= r[2] and r[3] <= max(before, r[2]), f'{page[0]} ved 375 px: menuen holder sig inden for skærmen ({r}, før {before})')
        if page[0] == 'pmc': pgn.screenshot(path='shots/cols_165_375.png')
        toggle(pgn, page, page[6], True); pgn.keyboard.press('Escape')
        check(page[7] in heads(pgn, page[2]), f'{page[0]} ved 375 px: kolonnen kan vælges til igen')
    check(not pgn.errs, f'Ingen JS-fejl ({pgn.errs[:2]})')
    ctxN.close()
    br.close()

print()
if fails: print(f'{len(fails)} FEJL'); sys.exit(1)
print('Alle kontroller bestået.')
