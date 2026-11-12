"""#208 (v1.46.0): Datakontrol i brugerfladen og på serveren – placering A (fanen Data og import), adgang pr. modul, "Se som …",
klik til den afgrænsede visning (mærke, ✕, Tilbage), tal = listen, intet ændres, advarsler i CCW-R-forhåndsvisningen og 375 px.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data:
Anna = administrator, Bo = Renewal-teamet med kun Fornyelsesoverblik, Carl = kun Subscriptions, Dorthe = ingen af de to.
Kør fra repo-roden: python tests/datakontrol_208_ui_test.py"""
import crm_login as L
import sys, os, io, json, re, sqlite3, datetime, hashlib
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
from playwright.sync_api import sync_playwright

B = L.B
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
D = datetime.timedelta
F = lambda d: d.strftime('%d-%b-%Y')
END = T + D(60)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
CUST = {'2081': 'TESTKUNDE ALFA A/S', '2082': 'TESTKUNDE BETA A/S', '2083': 'TESTKUNDE GAMMA A/S'}


def svc(inst, serial, cust='2081', **kw):
    d = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9208' + inst[-3:], 'Status': 'ACTIVE', 'End Date': F(END),
         'Start Date': F(END - D(364)), 'PAK/Serial Number': serial, 'Instance Number': inst, 'Service SKU': 'CON-SNT-C9300',
         'Service Level/Offer Type': 'SNT', 'End Customer ID': cust, 'End Customer Name': CUST[cust], 'Item Type': 'CHASSIS',
         'Major/Minor': 'Major', 'Quantity': '1'}
    d.update(kw)
    return d


def sub(inst, prod):
    return {'Product /Offer Name': prod, 'Subscription ID/Contract Number': 'Sub208001', 'Status': 'ACTIVE', 'End Date': F(END),
            'Start Date': F(END - D(364)), 'Instance Number': inst, 'End Customer ID': '2081', 'End Customer Name': CUST['2081'],
            'Major/Minor': 'Major', 'Quantity': '1'}


def xlsx(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for n, r in enumerate(rows): ws.write_row(5 + n, 0, [r.get(h, '') for h in HDR])
    wb.close(); return b.getvalue()


def ccwr(rows, name, cat):
    st, pv = L.call('POST', '/api/ccwr/preview', body=xlsx(rows), headers={'X-Filename': name})
    st2, cf = L.call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': name, 'force_category': cat})
    assert st == 200 and st2 == 200, (pv, cf)
    return pv


def state():
    """Alt fagligt indhold (ikke staging/overblikkets afledte tabeller) og aktivitetsloggen – til "intet ændres"."""
    h = hashlib.sha256()
    with sqlite3.connect('renewals.db') as c:
        for (t,) in c.execute("SELECT name FROM sqlite_master WHERE type='table' ORDER BY name"):
            if t in ('ccwr_stage', 'ccwr_stage_void', 'renewal_meta', 'renewal_dirty', 'home_snapshots', 'sqlite_sequence') or t.startswith('renewal_rows'):
                continue
            for row in c.execute(f'SELECT * FROM "{t}" ORDER BY 1'):
                h.update(repr((t, row)).encode())
    return h.hexdigest()


print('0) Opdigtede data og brugere')
L.admin_sid()
st, emps = L.call('GET', '/api/employees')
EMP = {e['display_name']: e['id'] for e in emps['employees']}
for name, teams, perms in (('Bo', ['renewal'], {'home': 'view', 'renewal': 'edit'}), ('Carl', ['ea'], {'home': 'view', 'subs': 'view'}), ('Dorthe', ['ea'], {'home': 'view'})):
    body = {'id': EMP[name], 'teams': teams, 'is_admin': False}
    body.update({'perms': perms} if perms is not None else {'reset': True})
    st, r = L.call('POST', '/api/users/access', body)
    assert st == 200, r
ALFA = [svc('2081001', 'FOCS1'), svc('2081001', 'FOCS1', Status='SIGNED', **{'Start Date': F(END + D(1)), 'End Date': F(END + D(365))}),
        svc('2081002', 'FOCS2'), svc('2081002', 'FOCS2R'), svc('2081003', 'FOCS3'), svc('2081003', 'FOCS3'),
        svc('2081006', 'FOCS67'), svc('2081007', 'FOCS67')]
ccwr(ALFA + [svc('2082001', 'FOCB1', '2082'), svc('2082002', 'FOCB2', '2082'), svc('2083001', 'FOCG1', '2083')], 'A_services.xlsx', 'service')
ccwr([sub('2086001', 'E2-WEBEX'), sub('2086001', 'E2-WEBEX-ADDON')], 'A_subscriptions.xlsx', 'subscription')
import pmc   # PMC-arket lægges direkte i testdatabasen (samme funktion som importen bruger)
pmc.save_import('renewals.db', 'pmc.xlsx', [
    {'row_number': 1, 'customer': CUST['2081'], 'product': 'C9300-48P', 'serial': 'FOCS67', 'instance': '', 'service': 'SNT', 'expiry': END.strftime('%d-%m-%Y'),
     'owner': 'Bo', 'customer_status': '', 'comment': '', 'opportunity': '100', 'selection': 'Tilvalgt', 'offer': ''},
    {'row_number': 2, 'customer': CUST['2082'], 'product': 'C9300-48P', 'serial': 'FOCX9', 'instance': '2089999', 'service': 'SNT', 'expiry': END.strftime('%d-%m-%Y'),
     'owner': 'Bo', 'customer_status': '', 'comment': '', 'opportunity': '100', 'selection': 'Tilvalgt', 'offer': ''}], {}, {})
# komplet fil uden GAMMA (2 af 3 kunder) -> kontrol 6
pvB = ccwr(ALFA + [svc('2082001', 'FOCB1', '2082'), svc('2082002', 'FOCB2', '2082')], 'B_services.xlsx', 'service')
check(pvB.get('datakontrol') and pvB['datakontrol']['service']['k6'][0]['lines'] == 1, 'forhåndsvisningen fra serveren har kontrol 6 (1 linje)')

print('1) Serveren: tal pr. profil (kun moduler med Se-adgang) og afgrænsninger')
def report(profile=''):
    st, d = L.call('GET', '/api/datakontrol', profile=profile)
    return st, {c['id']: c for c in d.get('checks', [])}
st, A = report()
want = {1: 6, 2: 2, 3: 1, 4: 2, 6: 1}
check(st == 200 and {k: v['count'] for k, v in A.items()} == want, f'administrator: kontrol 1, 2, 3, 4, 6 = {want} ({ {k: v["count"] for k, v in A.items()} })')
st, Bo = report('Bo')
check(st == 200 and sorted(Bo) == [1, 2, 3, 4, 6] and Bo[1]['count'] == 4 and all(x['view'] != 'subscription' for x in Bo[1]['links']),
      'Bo (Fornyelsesoverblik): alle kontroller, men uden Cisco Subscriptions')
st, Ca = report('Carl')
check(st == 200 and sorted(Ca) == [1, 6] and Ca[1]['count'] == 2 and [x['view'] for x in Ca[1]['links']] == ['subscription'],
      'Carl (kun Subscriptions): kun kontrol 1 og 6 med Cisco Subscriptions – ingen tal fra Fornyelsesoverblikket')
st, _ = L.call('GET', '/api/datakontrol', profile='Dorthe')
check(st == 403, f'Dorthe (ingen af modulerne): 403 ({st})')
st, d = L.call('GET', '/api/ccwr?category=service&dk=1')
check(st == 200 and d['total'] == 4, f'Cisco Service afgrænset til kontrol 1 = 4 linjer = tallet ({d.get("total")})')
st, d = L.call('GET', '/api/ccwr?category=service&dk=6&stale=1')
check(st == 200 and d['total'] == 1 and d['rows'][0]['end_customer_name'] == CUST['2083'], 'kontrol 6 → Cisco Service viser GAMMAs linje')
st, d = L.call('GET', '/api/ccwr?category=service&stale=1')
check(st == 200 and d['total'] == 1 == A[4]['stale'], f'kontrol 4 "Ikke i seneste eksport" (GAMMA) = Cisco Service-filteret ({d.get("total")})')
st, d = L.call('GET', '/api/pmc?dk=3')
check(st == 200 and d['total'] == 1, f'PMC-arket afgrænset til kontrol 3 = 1 række ({d.get("total")})')
st, d = L.call('GET', '/api/ccwr/values?category=service&dk=2&col=serial')
check(st == 200 and [v['v'] for v in d['values']] == ['FOCS67'], 'kolonnefiltrets værdier følger afgrænsningen')
st, _ = L.call('GET', '/api/ccwr?category=subscription&dk=1', profile='Bo')
check(st == 400, 'Bo kan ikke afgrænse Cisco Subscriptions (ingen Subscriptions-adgang)')
st, _ = L.call('GET', '/api/ccwr?category=service&dk=1', profile='Carl')
check(st == 400, 'Carl kan ikke afgrænse Cisco Service')
st, d = L.call('GET', '/api/ccwr?category=service&_dk=x')
check(st == 200 and d['total'] == 10, 'en intern afgrænsning kan ikke sættes fra URL\'en (ignoreres)')
st, d = L.call('GET', '/api/pmc?_dk=%5B%5D')
check(st == 200 and d['total'] == 2, f'PMC-arket: _dk fra URL\'en ignoreres – begge PMC-rækker vises ({d.get("total")})')

print('2) "Se som …" (kun visning)')
st, _ = L.call('POST', '/api/auth/view-as', {'employee_id': EMP['Carl']})
st2, Va = report()
L.call('POST', '/api/auth/view-as/stop')
check(st == 200 and sorted(Va) == [1, 6], 'administrator, der ser som Carl, får Carls kontroller')

print('3) Intet ændres')
before = state()
for p in ('', 'Bo', 'Carl'):
    L.call('GET', '/api/datakontrol?refresh=1', profile=p)
L.call('GET', '/api/ccwr?category=service&dk=1'); L.call('GET', '/api/pmc?dk=3')

with sync_playwright() as p:
    br = p.chromium.launch()
    errs = []
    def page(profile, **kw):
        pg = L.browser_page(br, profile, viewport=kw.get('viewport', {'width': 1500, 'height': 1000}))
        pg.on('pageerror', lambda e: errs.append(str(e)))
        pg.goto(B); pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(profile or 'Anna')})"); pg.reload(); pg.wait_for_timeout(1200)
        return pg

    print('4) Administrator: Datakontrol øverst i Data og import')
    pg = page('')
    L.nav(pg, '#settingsPanel'); pg.click('#settingsTabs [data-tab="data"]')
    pg.wait_for_selector('#dkBlock .dk-item', timeout=30000)
    box = pg.locator('#dkBlock')
    check(box.is_visible() and pg.is_visible('#ccwrDrop'), 'Datakontrol og importfelterne vises for administratoren')
    top = pg.evaluate("[...document.querySelectorAll('#settingsPanel [data-stab=data]')].find(x=>!x.hidden)?.id")
    check(top == 'dkBlock', f'Datakontrol står øverst i fanen ({top})')
    items = pg.locator('#dkBlock .dk-item')
    check(items.count() == 5 and [items.nth(i).get_attribute('data-dk') for i in range(5)] == ['1', '2', '3', '4', '6'], 'fem kontroller i rækkefølgen 1, 2, 3, 4, 6')
    t1 = items.nth(0).inner_text()
    check('Samme instans flere gange' in t1 and 'Hvad betyder det?' in t1 and 'Hvad gør jeg?' in t1 and 'Tjek' in t1, 'kontrol 1: overskrift, de to afsnit og mærket Tjek')
    check(pg.locator('#dkBlock a[data-dk-go]').count() >= 5 and not pg.locator('#dkBlock button:not(#dkRefresh)').count(),
          'kun links og Opdatér – ingen knapper, der retter, sletter eller sammenlægger')
    check('Kontrolleret' in pg.inner_text('#dkMeta') and 'PMC-arket' in pg.inner_text('#dkMeta'), 'linjen "Kontrolleret …" med kilderne')
    pg.locator('#dkBlock').screenshot(path='shots/datakontrol_208_side.png')
    pg.click('#dkRefresh'); pg.wait_for_selector('#dkBlock .dk-item', timeout=30000); pg.wait_for_timeout(300)
    check(pg.evaluate('document.activeElement.id') == 'dkRefresh', 'Opdatér: fokus bliver på knappen')

    print('5) Klik → afgrænset liste, ✕ og Tilbage')
    link = pg.locator('#dkBlock .dk-item[data-dk="1"] a[data-dk-go]').first
    check('Vis i Cisco Service' in link.inner_text() and '4' in link.inner_text(), f'link med antal ({link.inner_text()!r})')
    check((link.get_attribute('aria-label') or '').startswith('Vis 4 linjer i Cisco Service – Samme instans'), 'linkets aria-label')
    link.click(); pg.wait_for_selector('#ciscoServicePanel .dk-scope', timeout=20000); pg.wait_for_timeout(400)
    chip = pg.inner_text('#ciscoServicePanel .dk-scope')
    check('Datakontrol: Samme instans flere gange' in chip and 'Viser 4 linjer' in chip, f'mærket og antallet ({chip!r})')
    rows = pg.locator('#ccwr_service_rows tr').count()
    check(rows == 4 and 'af 4' in pg.inner_text('#ccwr_service_count'), f'listen viser de 4 linjer ({rows})')
    pg.click('#ciscoServicePanel [data-dk-clear]'); pg.wait_for_timeout(800)
    check(not pg.locator('#ciscoServicePanel .dk-scope').count() and 'af 10' in pg.inner_text('#ccwr_service_count'),
          f'✕ fjerner kun afgrænsningen ({pg.inner_text("#ccwr_service_count")!r})')
    check(pg.evaluate('document.activeElement.id') == 'ccwr_service_count', 'efter ✕ står fokus på antal-linjen')
    L.nav(pg, '#settingsPanel'); pg.wait_for_selector('#dkBlock .dk-item')
    pg.locator('#dkBlock .dk-item[data-dk="6"] a[data-dk-go]').first.click(); pg.wait_for_selector('#ciscoServicePanel .dk-scope', timeout=20000); pg.wait_for_timeout(400)
    check(pg.input_value('#ccwr_service_stale') == '1' and 'af 1' in pg.inner_text('#ccwr_service_count'), 'kontrol 6 → "Ikke i seneste eksport" afgrænset til den import')
    pg.click('#ciscoServicePanel [data-dk-back]'); pg.wait_for_timeout(500)
    check(pg.evaluate('document.activeElement.id') == 'dkH6', 'Tilbage til Datakontrol: fokus på kontrollens overskrift')
    pg.locator('#dkBlock .dk-item[data-dk="3"] a[data-dk-go]').first.click(); pg.wait_for_selector('#pmcPanel .dk-scope', timeout=20000); pg.wait_for_timeout(400)
    check('Viser 1 linje' in pg.inner_text('#pmcPanel .dk-scope') and pg.locator('#pmcRows tr[data-customer]').count() == 1, 'kontrol 3 → PMC-arket med 1 række')
    L.nav(pg, '#ciscoServicePanel'); pg.wait_for_timeout(800)
    check(not pg.locator('#pmcPanel .dk-scope').count() or not pg.evaluate('!!window.pmcDk'), 'afgrænsningen huskes ikke, når man går til et andet menupunkt')
    L.nav(pg, '#settingsPanel'); pg.wait_for_selector('#dkBlock .dk-item')
    pg.locator('#dkBlock .dk-item[data-dk="4"] a[data-dk-go]', has_text='Kun i PMC').click(); pg.wait_for_selector('#renewalPanel .dk-scope', timeout=30000); pg.wait_for_timeout(600)
    check('Viser 1 linje' in pg.inner_text('#renewalPanel .dk-scope') and pg.input_value('#rnView') == 'pmc_only', 'kontrol 4 → Fornyelsesoverblik, kategori Kun i PMC')
    pg.close()

    print('5b) Første åbning af Cisco Service fra Datakontrol: en langsom, uafgrænset hentning overskriver ikke den afgrænsede (review AFL-249-2)')
    pg = L.browser_page(br, '', viewport={'width': 1500, 'height': 1000})
    pg.on('pageerror', lambda e: errs.append(str(e)))
    # Gør Cisco Service-hentninger UDEN Datakontrol-afgrænsning 1,5 sek. langsommere – så lander de efter den afgrænsede
    pg.add_init_script("(()=>{const f=window.fetch.bind(window);window.fetch=(u,o)=>{const s=typeof u==='string'?u:(u&&u.url)||'';"
                       "if(s.startsWith('/api/ccwr?')&&s.includes('category=service')&&!s.includes('dk='))return new Promise(r=>setTimeout(r,1500)).then(()=>f(u,o));return f(u,o)}})()")
    pg.goto(B); pg.wait_for_timeout(1200)
    L.nav(pg, '#settingsPanel'); pg.click('#settingsTabs [data-tab="data"]'); pg.wait_for_selector('#dkBlock .dk-item[data-dk="1"] a[data-dk-go]', timeout=30000)
    pg.locator('#dkBlock .dk-item[data-dk="1"] a[data-dk-go]').first.click()
    pg.wait_for_selector('#ciscoServicePanel .dk-scope', timeout=20000); pg.wait_for_timeout(2500)   # også den langsomme hentning er færdig
    chip = pg.inner_text('#ciscoServicePanel .dk-scope'); rows = pg.locator('#ccwr_service_rows tr').count()
    check('Viser 4 linjer' in chip and rows == 4 and 'af 4' in pg.inner_text('#ccwr_service_count'), f'listen viser stadig de 4 linjer ({rows}, {chip!r})')
    pg.close()

    print('6) Bo (ikke administrator): kun Datakontrol i Data og import')
    pg = page('Bo')
    L.nav(pg, '#settingsPanel')
    check(pg.locator('#settingsTabs [data-tab="data"]').count() == 1, 'fanen Data og import vises for Bo')
    check('Under Data og import ser du Datakontrollen' in pg.inner_text('#settingsTabs'), 'teksten ved fanerne er tilpasset')
    pg.click('#settingsTabs [data-tab="data"]'); pg.wait_for_selector('#dkBlock .dk-item', timeout=30000)
    vis = pg.evaluate("[...document.querySelectorAll('#settingsPanel [data-stab=data]')].filter(x=>!x.hidden).map(x=>x.id||x.className)")
    # #235: kassen Flere serviceansvarlige ses også med Se på Fornyelsesoverblik (designspec afsnit 9)
    check(vis == ['dkBlock', 'msBlock'] and not pg.is_visible('#ccwrDrop'), f'kun Datakontrol og Flere serviceansvarlige – ingen importfelter ({vis})')
    check(pg.locator('#dkBlock .dk-item').count() == 5, 'Bo ser kontrol 1, 2, 3, 4, 6')
    pg.close()

    print('7) Carl (kun Subscriptions) og Dorthe (ingen)')
    pg = page('Carl')
    L.nav(pg, '#settingsPanel'); pg.click('#settingsTabs [data-tab="data"]'); pg.wait_for_selector('#dkBlock .dk-item', timeout=30000)
    check([pg.locator('#dkBlock .dk-item').nth(i).get_attribute('data-dk') for i in range(pg.locator('#dkBlock .dk-item').count())] == ['1', '6'],
          'Carl ser kun kontrol 1 og 6')
    check('Cisco Subscriptions' in pg.inner_text('#dkBlock .dk-item[data-dk="1"]') and 'Cisco Service' not in pg.inner_text('#dkBlock'), 'kun Cisco Subscriptions-links')
    pg.close()
    pg = page('Dorthe')
    L.nav(pg, '#settingsPanel')
    check(pg.locator('#settingsTabs [data-tab="data"]').count() == 0, 'Dorthe: ingen fane Data og import')
    pg.close()

    print('8) CCW-R-forhåndsvisningen: advarsler for kontrol 1 og 6 (standser ikke importen)')
    pg = page('')
    L.nav(pg, '#settingsPanel'); pg.click('#settingsTabs [data-tab="data"]'); pg.wait_for_timeout(400)
    os.makedirs('tdb', exist_ok=True)
    open('tdb/dk208_c.xlsx', 'wb').write(xlsx(ALFA))   # kun ALFA: BETA mangler (komplet fil: 1 af 2 kunder)
    pg.set_input_files('#ccwrFile', 'tdb/dk208_c.xlsx'); pg.wait_for_selector('#ccwrConfirm', timeout=30000)
    pg.check('input[name="ccwrCat"][value="service"]'); pg.wait_for_timeout(200)
    w = pg.inner_text('#ccwrDk')
    check('Samme instans flere gange: 4 linjer (2 instanser)' in w, f'kontrol 1 i forhåndsvisningen ({w[:120]!r})')
    check('Filen bruges som komplet eksport, men 1 af 2 kendte kunder er ikke med' in w and '2 linjer (Cisco Service)' in w, 'kontrol 6 i forhåndsvisningen')
    check(pg.locator('#ccwrDk .notice[role=note]').count() == 2, 'to advarsler (stil B, role=note)')
    order = pg.evaluate("(()=>{const a=document.getElementById('ccwrDk'),b=[...document.querySelectorAll('#ccwrPreview legend')].find(x=>/Line Category/.test(x.textContent));return !!(a&&b&&(a.compareDocumentPosition(b)&Node.DOCUMENT_POSITION_FOLLOWING))})()")
    check(order, 'advarslerne står før "Hvilket filter (Line Category) brugte du i CCW-R?"')
    pg.locator('#ccwrDk details summary').first.click(); pg.wait_for_timeout(150)
    check('2081002' in pg.inner_text('#ccwrDk details') and 'FOCS2R' in pg.inner_text('#ccwrDk details'), 'Vis linjerne: instans og serienumre')
    pg.locator('#ccwrDk details summary', has_text='Vis kunderne').click(); pg.wait_for_timeout(150)
    check(CUST['2082'] in pg.inner_text('#ccwrDk'), 'Vis kunderne: BETA')
    pg.locator('#ccwrPreview').screenshot(path='shots/datakontrol_208_ccwr.png')
    check(pg.is_enabled('#ccwrConfirm') and pg.inner_text('#ccwrConfirm').startswith('Importér'), 'Importér er uændret – ingen ekstra bekræftelse')
    pg.check('input[name="ccwrCat"][value="subscription"]'); pg.wait_for_timeout(200)
    w2 = pg.inner_text('#ccwrDk')
    check('Cisco Subscriptions' in w2 or 'kendte kunder' not in w2, 'advarslen følger valget af Line Category')
    pg.click('#ccwrCancel'); pg.wait_for_timeout(400)
    pg.close()

    print('9) 375 px')
    pg = page('Bo', viewport={'width': 375, 'height': 800})
    L.nav(pg, '#settingsPanel'); pg.click('#settingsTabs [data-tab="data"]'); pg.wait_for_selector('#dkBlock .dk-item', timeout=30000); pg.wait_for_timeout(300)
    sw = pg.evaluate('document.scrollingElement.scrollWidth')
    check(sw <= 375, f'ingen vandret rulning ({sw})')
    hgt = pg.evaluate("Math.min(...[...document.querySelectorAll('#dkBlock .dk-links a, #dkRefresh')].map(a=>a.getBoundingClientRect().height))")
    check(hgt >= 44, f'links og Opdatér er mindst 44 px høje ({hgt})')
    pg.screenshot(path='shots/datakontrol_208_375.png', full_page=True)
    pg.close()
    br.close()

after = state()
check(before == after, 'siden, Opdatér, klik og afgrænsede lister har ikke ændret noget i databasen eller aktivitetsloggen')
check(not errs, f'ingen JavaScript-fejl ({errs[:3]})')
print()
print(('FEJL: %d' % len(fails)) if fails else 'Alle Datakontrol-UI-tests (#208) bestået')
sys.exit(1 if fails else 0)
