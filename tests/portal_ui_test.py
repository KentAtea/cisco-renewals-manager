"""#95 fase B2 (v1.39.0): Kundeportal i kundekartoteket (browser). Kræver kørende server (python app.py) i en mappe UDEN
rigtig renewals.db (tom database). Kun opdigtede data og profiler (Anna = administrator, Bo = Renewal med "se" på
kundeportalen, Carl = EA) og example.com-adresser. Skærmbilleder i shots/ (ignoreres af git).
Kontrollerer: fanen Kundeportal findes kun i kundekartoteket og kun med retten; opret kundebruger, adgang pr. konto
(vis ændringen → årsag → gem, 409 ved forældet kladde), tilbagekald, fælles kontakt; "Vis som kunde" viser præcis
serverens kundesvar (enheder, filtre, enhedsopslag, EA, kontakt) uden interne data; tastatur og smal skærm (375 px).
Kør fra repo-roden: python tests/portal_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import io, os, sys, json, re, sqlite3, datetime, urllib.request, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('tests'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import xlsxwriter
from playwright.sync_api import sync_playwright
import portal_fixtures as F

B = 'http://127.0.0.1:8765'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
ADMIN, REN, EA = 'Anna', 'Bo', 'Carl'
DB = os.path.abspath('renewals.db')
if not os.path.exists(DB):
    sys.exit('Fandt ikke renewals.db i testmappen – start programmet (python app.py) fra repo-roden først.')
os.makedirs('shots', exist_ok=True)
op = crm_login.opener()
TOKEN = re.search(r"const T='([^']+)'", op.open(B + '/').read().decode()).group(1)
def call(method, path, data=None, profile='', raw=None, headers=None):
    h = {'X-CRM-Token': TOKEN, 'Content-Type': 'application/json', **(headers or {})}
    if profile: h['X-CRM-Profile'] = urllib.parse.quote(profile)
    body = raw if raw is not None else (None if data is None else json.dumps(data).encode())
    req = urllib.request.Request(B + path, data=body, headers=h, method=method)
    try:
        with op.open(req, timeout=120) as r:
            return r.status, json.loads(r.read() or b'{}')
    except urllib.error.HTTPError as e:
        t = e.read() or b'{}'
        try: return e.code, json.loads(t)
        except ValueError: return e.code, {}
def imp(rows, cat):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', F.T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, F.HDR)
    for n, r in enumerate(rows): ws.write_row(5 + n, 0, [r.get(h, '') for h in F.HDR])
    wb.close()
    st, p = call('POST', '/api/ccwr/preview', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': cat + '.xlsx', 'Content-Type': 'application/octet-stream'})
    return call('POST', '/api/ccwr/confirm', {'token': p['token'], 'force_category': cat}, ADMIN)[0]

print('0) Opdigtede data, profiler og rettigheder:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'reset': True}, ADMIN)
check(imp(F.service_rows() + F.uncovered_rows(), 'service') == 200 and imp(F.license_rows(), 'license') == 200 and imp(F.subscription_rows(), 'subscription') == 200,
      'CCW-R service, licens og subscriptions importeret')
with sqlite3.connect(DB, timeout=30) as c:
    import ea_accounts
    ea_accounts.setup(c)
    now = datetime.datetime.now().isoformat(timespec='seconds')
    for scope, sid, nxt in (('real', 'SUB0001', F.d(90, '%Y-%m-%d')), ('demo', 'SUB0002', ''), ('real', 'SUB2001', '')):
        c.execute("INSERT INTO eaa_agreements(scope,sub_id,customer_id,owner,offer,start,end,next_tf,raw,prov,updated) VALUES(?,?,1,'ANDA',"
                  "'Networking EA 3.0',?,?,?,'{\"intern\":\"INTERN-NOTE-XYZ\"}','[]',?)", (scope, sid, F.d(-200, '%Y-%m-%d'), F.d(900, '%Y-%m-%d'), nxt, now))
    c.execute("INSERT INTO eaa_imports(scope,filename,imported) VALUES('real','ea.xlsx',?)", (now,))
st, ov = call('GET', '/api/access', profile=ADMIN)
ch = [{'op': 'set_exception', 'employee_id': emps[REN], 'func': 'portal', 'level': 'view', 'reason': 'Test: må vise som kunde'}]
bo_me = call('GET', '/api/me', profile=REN)[1]
if not (bo_me.get('profile') or {}).get('perms', {}).get('customers'):
    ch.append({'op': 'set_exception', 'employee_id': emps[REN], 'func': 'customers', 'level': 'view', 'reason': 'Test: kundekartotek'})
carl_me = call('GET', '/api/me', profile=EA)[1]
if not (carl_me.get('profile') or {}).get('perms', {}).get('customers'):
    ch.append({'op': 'set_exception', 'employee_id': emps[EA], 'func': 'customers', 'level': 'view', 'reason': 'Test: kundekartotek'})
check(call('POST', '/api/access/save', {'rev': ov['rev'], 'changes': ch}, ADMIN)[0] == 200, 'Bo: "se" på kundeportalen; Bo og Carl kan se kundekartoteket')

# #295 PR A2: Kundekartoteket bygger på Navision-debitorer – koncernernes Cisco-konti placeres på opdigtede debitorer (E7)
import kk_seed
kk_seed.place(DB, {'90001': ('TESTKONCERN NORD', ['1001', '1002', '1003', '1004']), '90002': ('TESTKONCERN SYD', ['2001'])})
call('GET', '/api/renewal?limit=1', profile=ADMIN)

with sync_playwright() as p:
    br = p.chromium.launch(); pg = crm_login.browser_page(br, viewport={'width': 1440, 'height': 1000})
    errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    def as_profile(name):
        pg.goto(B + '/'); pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(name)})")
        pg.goto(B + '/'); pg.wait_for_timeout(1500)
        pg.click('a.nav-item[href="#customerPanel"]'); pg.wait_for_timeout(1500)
    def open_group(q):
        pg.fill('#kcSearch', q); pg.wait_for_timeout(900)
        pg.click('#kcList .kc-item'); pg.wait_for_timeout(1200)
    def tabs():
        return pg.eval_on_selector_all('#kcDetail .kc360-tabs [data-kctab]', 'b=>b.map(x=>x.dataset.kctab)')
    def to_portal():
        pg.click('#kcDetail .kc360-tabs [data-kctab="portal"]'); pg.wait_for_timeout(900)
    def users_api(gu='GU100'):
        return call('POST', '/api/portal/users', {'gu': gu}, ADMIN)[1]['users']
    def active():
        return pg.evaluate("(()=>{const a=document.activeElement;if(!a)return '';return a.id||a.dataset.pt||a.getAttribute('name')||(a.type==='checkbox'?'checkbox':a.tagName)})()")

    print('1) Fanen Kundeportal findes kun i kundekartoteket og kun for en Cisco-koncern:')
    as_profile(ADMIN)
    nav = pg.eval_on_selector_all('.sidebar a.nav-item', 'b=>b.map(x=>x.innerText+" "+x.getAttribute("href"))')
    check(not any('portal' in n.lower() for n in nav), 'Ingen menupunkter til kundeportalen uden for kundekartoteket')
    open_group('NORD')
    check('portal' in tabs(), f'Koncernen GU100 har fanen Kundeportal ({tabs()})')
    check(pg.evaluate("window.crmPortal.available({gu:''})") is False, 'Uden Cisco GU (fx manuel kunde eller navnekobling): ingen fane')
    to_portal()
    body = pg.inner_text('#ptAdmin')
    check('GU100' in body and 'Ingen kundebrugere' in body and 'opdigtede' in body, 'Fanen forklarer GU, konti og testfase')
    check(pg.is_hidden('#kc360Entity') or not pg.is_visible('#kc360Entity'), 'Kontovalget for Service/Licenser vises ikke i fanen')

    print('2) Opret kundebruger og giv adgang pr. konto:')
    pg.fill('[data-pt-form="create"] input[name=name]', 'Rigtig Kunde'); pg.fill('[data-pt-form="create"] input[name=email]', 'kunde@testkunde.local')
    pg.click('[data-pt-form="create"] button[type=submit]'); pg.wait_for_timeout(700)
    check('opdigtede' in pg.inner_text('#ptMsg') and not users_api(), 'En adresse, der ikke er opdigtet, afvises med forklaring')
    pg.fill('[data-pt-form="create"] input[name=name]', 'Kunde A1'); pg.fill('[data-pt-form="create"] input[name=email]', 'a1@example.com')
    pg.click('[data-pt-form="create"] button[type=submit]'); pg.wait_for_timeout(1200)
    a1 = next(u['id'] for u in users_api() if u['email'] == 'a1@example.com')
    check(pg.is_visible('.pt-grants-form') and active() == 'checkbox', 'Efter oprettelse åbner adgangsvalget med fokus på første konto')
    boxes = pg.eval_on_selector_all('.pt-grants-form input[data-acc]', 'b=>b.map(x=>x.dataset.acc+":"+(x.disabled?"låst":"fri"))')
    check(boxes == ['1001:fri', '1002:fri', '1003:fri', '1004:fri'], f'Kun konti under kundens GU kan vælges ({boxes})')
    check(pg.locator('.pt-grants-form button[type=submit]').count() == 0, 'Gem kræver, at ændringen er vist først')
    pg.check('.pt-grants-form input[data-acc="1001"]'); pg.check('.pt-grants-form input[data-acc="1002"]')
    pg.click('[data-pt="preview"]'); pg.wait_for_timeout(700)
    pv = pg.inner_text('#ptPreview')
    check('Tilføjes' in pv and 'TESTKUNDE ALFA A/S (1001)' in pv and 'Fjernes' not in pv, 'Ændringen vises før gem (før/efter, tilføjes)')
    pg.click('.pt-grants-form button[type=submit]'); pg.wait_for_timeout(400)
    check(pg.locator('#ptPreview input[name=reason]:invalid').count() == 1, 'Gem uden årsag stoppes af formularen')
    pg.fill('#ptPreview input[name=reason]', 'Kundens IT-ansvarlige'); pg.click('.pt-grants-form button[type=submit]'); pg.wait_for_timeout(1200)
    g = [x['account'] for x in next(u for u in users_api() if u['id'] == a1)['grants']]
    check('gemt' in pg.inner_text('#ptMsg') and g == ['1001', '1002'], f'Adgang gemt: 1001 og 1002 ({g})')
    check(active() == 'grants', 'Fokus tilbage på "Ret adgang…" efter gem')
    row = pg.inner_text(f'tr[data-user="{a1}"]')
    check('TESTKUNDE ALFA A/S' in row and 'TESTKUNDE BRAVO A/S' in row and 'CHARLIE' not in row, 'Rækken viser kundens konti')

    print('3) Tastatur: ret adgang, vis ændringen og annullér:')
    pg.focus(f'[data-pt="grants"][data-user="{a1}"]'); pg.keyboard.press('Enter'); pg.wait_for_timeout(500)
    check(active() == 'checkbox', 'Enter på "Ret adgang…" giver fokus på første konto')
    pg.keyboard.press('Space'); pg.wait_for_timeout(200)
    check(pg.evaluate("[...window.crmPortal.state.edit.sel].sort().join(',')") == '1002', 'Mellemrum fjerner konto 1001 fra kladden')
    pg.focus('[data-pt="preview"]'); pg.keyboard.press('Enter'); pg.wait_for_timeout(700)
    check('Fjernes' in pg.inner_text('#ptPreview') and active() == 'reason', 'Enter viser ændringen (fjernes) og giver fokus på årsagen')
    pg.focus('[data-pt="cancel"]'); pg.keyboard.press('Enter'); pg.wait_for_timeout(400)
    check(pg.locator('.pt-grants-form').count() == 0 and active() == 'grants', 'Annullér lukker uden at gemme; fokus tilbage')
    check([x['account'] for x in next(u for u in users_api() if u['id'] == a1)['grants']] == ['1001', '1002'], 'Intet er ændret')

    print('4) Forældet kladde (en anden har ændret imens): 409 med besked:')
    pg.click(f'[data-pt="grants"][data-user="{a1}"]'); pg.wait_for_timeout(400)
    pg.check('.pt-grants-form input[data-acc="1004"]'); pg.click('[data-pt="preview"]'); pg.wait_for_timeout(600)
    other = call('POST', '/api/portal/grants/preview', {'user': a1, 'accounts': ['1001']}, ADMIN)[1]
    call('POST', '/api/portal/grants/save', {'user': a1, 'accounts': ['1001'], 'reason': 'Anden medarbejder', 'key': other['key']}, ADMIN)
    pg.fill('#ptPreview input[name=reason]', 'Test'); pg.click('.pt-grants-form button[type=submit]'); pg.wait_for_timeout(1200)
    g = [x['account'] for x in next(u for u in users_api() if u['id'] == a1)['grants']]
    check('ændret af en anden' in pg.inner_text('#ptMsg') and g == ['1001'], f'Forældet kladde gemmes ikke ({g})')
    pg.click('[data-pt="cancel"]'); pg.wait_for_timeout(300)
    p2 = call('POST', '/api/portal/grants/preview', {'user': a1, 'accounts': ['1001', '1002', '1004']}, ADMIN)[1]
    call('POST', '/api/portal/grants/save', {'user': a1, 'accounts': ['1001', '1002', '1004'], 'reason': 'Test', 'key': p2['key']}, ADMIN)

    print('4b) Forsinkede og ombyttede svar (review AFL-100-2):')
    held, saves = [], []
    def hold(url):
        held.clear()
        pg.route(url, lambda route: held.append(route))
    def release(i):
        held[i].continue_(); pg.wait_for_timeout(700)
    pg.on('request', lambda r: saves.append(json.loads(r.post_data or '{}')) if r.url.endswith('/api/portal/grants/save') else None)
    a3 = call('POST', '/api/portal/user/create', {'name': 'Kunde A3', 'email': 'a3@example.com', 'gu': 'GU100'}, ADMIN)[1]['id']
    bu = call('POST', '/api/portal/user/create', {'name': 'Kunde B', 'email': 'b@example.com', 'gu': 'GU200'}, ADMIN)[1]['id']
    pb = call('POST', '/api/portal/grants/preview', {'user': bu, 'accounts': ['2001']}, ADMIN)[1]
    call('POST', '/api/portal/grants/save', {'user': bu, 'accounts': ['2001'], 'reason': 'Test', 'key': pb['key']}, ADMIN)
    grants_of = lambda uid: [x['account'] for x in next(u for u in users_api('GU100') if u['id'] == uid)['grants']]
    as_profile(ADMIN); open_group('NORD'); to_portal()
    # Fund 1a: valget ændres, mens forhåndsvisningen er undervejs
    pg.click(f'[data-pt="grants"][data-user="{a3}"]'); pg.wait_for_timeout(300)
    pg.check('.pt-grants-form input[data-acc="1001"]')
    hold('**/api/portal/grants/preview'); pg.click('[data-pt="preview"]'); pg.wait_for_timeout(300)
    pg.check('.pt-grants-form input[data-acc="1002"]'); release(0)
    check(pg.locator('#ptPreview').count() == 0 and pg.locator('.pt-grants-form button[type=submit]').count() == 0,
          'Et forsinket svar for et ændret valg vises ikke og kan ikke gemmes')
    pg.unroute('**/api/portal/grants/preview')
    pg.click('[data-pt="preview"]'); pg.wait_for_timeout(700)
    check('1001, 1002' in pg.inner_text('#ptPreview'), 'Ny forhåndsvisning viser det aktuelle valg (1001, 1002)')
    pg.fill('#ptPreview input[name=reason]', 'Test'); saves.clear(); pg.click('.pt-grants-form button[type=submit]'); pg.wait_for_timeout(1200)
    check([x.get('accounts') for x in saves] == [['1001', '1002']] and grants_of(a3) == ['1001', '1002'],
          f'Gem sender og gemmer præcis det viste valg ({saves}, {grants_of(a3)})')
    # Fund 1b: to forhåndsvisninger svarer i omvendt rækkefølge
    pg.click(f'[data-pt="grants"][data-user="{a3}"]'); pg.wait_for_timeout(300)
    hold('**/api/portal/grants/preview')
    pg.uncheck('.pt-grants-form input[data-acc="1002"]'); pg.click('[data-pt="preview"]'); pg.wait_for_timeout(300)   # efter = 1001
    pg.check('.pt-grants-form input[data-acc="1003"]'); pg.click('[data-pt="preview"]'); pg.wait_for_timeout(300)     # efter = 1001, 1003
    release(1); release(0)
    pv = pg.inner_text('#ptPreview') if pg.locator('#ptPreview').count() else ''
    check('Efter: 1001, 1003' in pv, f'Kun det nyeste svar vises, selv om det ældre ankommer sidst ({pv[:120]!r})')
    pg.unroute('**/api/portal/grants/preview')
    pg.fill('#ptPreview input[name=reason]', 'Test'); saves.clear(); pg.click('.pt-grants-form button[type=submit]'); pg.wait_for_timeout(1200)
    check([x.get('accounts') for x in saves] == [['1001', '1003']] and grants_of(a3) == ['1001', '1003'],
          f'Gem sender og gemmer det viste valg 1001, 1003 ({saves}, {grants_of(a3)})')
    # Fund 2: indlæsning for GU A svarer efter GU B
    if not pg.is_visible('#kcSearch'):
        pg.click('#kcDetail [data-kcside]'); pg.wait_for_timeout(300)   # vis kundelisten fra fanen Kundeportal
    check(pg.is_visible('#kcSearch'), 'Kundelisten kan vises fra fanen Kundeportal (☰ Kundeliste)')
    pg.fill('#kcSearch', 'TESTKONCERN'); pg.wait_for_timeout(900)
    hold('**/api/portal/users')
    pg.click('#kcList .kc-item:has-text("NORD")'); pg.wait_for_timeout(800)   # A (GU100) – holdes tilbage
    pg.click('#kcList .kc-item:has-text("SYD")'); pg.wait_for_timeout(800)    # B (GU200) – holdes tilbage
    n_held = len(held)
    release(n_held - 1); release(0)
    pg.unroute('**/api/portal/users')
    body = pg.inner_text('#ptAdmin') if pg.locator('#ptAdmin').count() else ''
    ids = pg.eval_on_selector_all('#ptAdmin [data-user]', 'b=>[...new Set(b.map(x=>x.dataset.user))]')
    st = pg.evaluate("({gu:window.crmPortal.state.d.gu,acc:window.crmPortal.state.accounts.map(a=>a.account)})")
    check(n_held == 2 and 'b@example.com' in body and 'a1@example.com' not in body and ids == [str(bu)] and st == {'gu': 'GU200', 'acc': ['2001']},
          f'GU B viser kun B\'s kundebrugere og konti, selv om A svarer sidst ({n_held}, {ids}, {st})')

    print('4c) Sene svar på Gem efter koncernskift og annullering (review AFL-100-4):')
    def to_group(name):
        if not pg.is_visible('#kcSearch'):
            pg.click('#kcDetail [data-kcside]'); pg.wait_for_timeout(300)
        pg.fill('#kcSearch', 'TESTKONCERN'); pg.wait_for_timeout(900)
        pg.click(f'#kcList .kc-item:has-text("{name}")'); pg.wait_for_timeout(1300)
    def cancel_if_open():
        if pg.locator('[data-pt="cancel"]').count():
            pg.click('[data-pt="cancel"]'); pg.wait_for_timeout(300)
    def a3_draft(acc):
        pg.click(f'[data-pt="grants"][data-user="{a3}"]'); pg.wait_for_timeout(300)
        pg.click(f'.pt-grants-form input[data-acc="{acc}"]'); pg.click('[data-pt="preview"]'); pg.wait_for_timeout(700)
        pg.fill('#ptPreview input[name=reason]', 'Sen gemning')
    # (a) sent 409 for A må ikke fjerne B's viste ændring eller skrive en besked på B's fane
    to_group('NORD'); a3_draft('1004')
    st_, k_ = call('POST', '/api/portal/grants/preview', {'user': a3, 'accounts': ['1001']}, ADMIN)
    call('POST', '/api/portal/grants/save', {'user': a3, 'accounts': ['1001'], 'reason': 'Anden medarbejder', 'key': k_['key']}, ADMIN)
    hold('**/api/portal/grants/save'); pg.click('.pt-grants-form button[type=submit]'); pg.wait_for_timeout(300)
    to_group('SYD'); pg.click(f'[data-pt="grants"][data-user="{bu}"]'); pg.wait_for_timeout(300)
    pg.uncheck('.pt-grants-form input[data-acc="2001"]')
    pg.click('[data-pt="preview"]'); pg.wait_for_timeout(700)
    release(0); pg.unroute('**/api/portal/grants/save')
    st = pg.evaluate("(()=>{const e=window.crmPortal.state.edit;return {user:e&&e.user,pv:!!(e&&e.preview)}})()")
    check(st == {'user': bu, 'pv': True} and pg.locator('#ptPreview').count() == 1 and 'ændret af en anden' not in pg.inner_text('#ptMsg'),
          f'Et sent 409 for GU A rører ikke B\'s kladde, forhåndsvisning eller besked ({st}, {pg.inner_text("#ptMsg")!r})')
    cancel_if_open()
    # (b) sent gemmesvar for A efter skift til B: B's nye kladde bevares, ingen "gemt" på B's fane
    to_group('NORD'); a3_draft('1002')
    hold('**/api/portal/grants/save'); pg.click('.pt-grants-form button[type=submit]'); pg.wait_for_timeout(300)
    to_group('SYD'); pg.click(f'[data-pt="grants"][data-user="{bu}"]'); pg.wait_for_timeout(300)
    release(0); pg.unroute('**/api/portal/grants/save')
    st = pg.evaluate("(()=>{const e=window.crmPortal.state.edit;return {user:e&&e.user,gu:window.crmPortal.state.d.gu}})()")
    check(st == {'user': bu, 'gu': 'GU200'} and pg.locator('.pt-grants-form').count() == 1 and 'gemt' not in pg.inner_text('#ptMsg')
          and grants_of(a3) == ['1001', '1002'], f'Sent gemmesvar for A: B\'s kladde bevares, ingen besked på B; A er gemt ({st}, {grants_of(a3)})')
    cancel_if_open()
    # (c) Annullér under Gem og ny kladde for en anden kundebruger: ingen fejl, den nye kladde bevares
    to_group('NORD'); n_err = len(errs); a3_draft('1003')
    hold('**/api/portal/grants/save'); pg.click('.pt-grants-form button[type=submit]'); pg.wait_for_timeout(300)
    pg.click('[data-pt="cancel"]'); pg.wait_for_timeout(200)
    pg.click(f'[data-pt="grants"][data-user="{a1}"]'); pg.wait_for_timeout(300)
    release(0); pg.unroute('**/api/portal/grants/save')
    st = pg.evaluate("(()=>{const e=window.crmPortal.state.edit;return e&&e.user})()")
    check(len(errs) == n_err and st == a1 and pg.locator('.pt-grants-form').count() == 1 and grants_of(a3) == ['1001', '1002', '1003'],
          f'Annullér under Gem: ingen JavaScript-fejl, den nye kladde (A1) bevares, A3 er gemt ({errs[n_err:]}, {st}, {grants_of(a3)})')
    cancel_if_open()

    print('5) Fælles kontakt:')
    as_profile(ADMIN); open_group('NORD'); to_portal()
    f = '[data-pt-form="contact"]'
    pg.fill(f + ' input[name=label]', 'Cisco Renewal-teamet'); pg.fill(f + ' input[name=email]', 'renewal-team@example.com'); pg.fill(f + ' input[name=reason]', 'Fælles postkasse')
    pg.click(f + ' button[type=submit]'); pg.wait_for_timeout(1000)
    check('renewal-team@example.com' in pg.inner_text('#ptAdmin') and 'gemt' in pg.inner_text('#ptMsg'), 'Kontakten er gemt og vises')

    print('6) "Vis som kunde" = serverens kundesvar:')
    pg.click(f'[data-pt="view"][data-user="{a1}"]'); pg.wait_for_timeout(1500)
    check(pg.evaluate("document.getElementById('ptDialog').open") and active() == 'ptClose', 'Dialogen åbner med fokus på Luk')
    api_v = call('POST', '/api/portal/view', {'user': a1}, ADMIN)[1]
    ui_ser = pg.eval_on_selector_all('#ptResults table.pt-devices:first-of-type tbody tr td[data-label="Serienummer"]', 'b=>b.map(x=>x.innerText)')
    check(ui_ser == [d['serial'] for d in api_v['devices']] and len(ui_ser) == 6, f'Enhederne er præcis kundesvaret ({ui_ser})')
    txt = pg.inner_text('#ptDialog')
    check('SUB0001' in txt and 'SUB0002' not in txt and 'SUB2001' not in txt, 'EA: kun den rigtige aftale på kundens konto')
    check('renewal-team@example.com' in txt and 'Cisco Renewal-teamet' in txt, 'Kunden ser den fælles kontakt')
    leaks = [s for s in ('INTERN-NOTE-XYZ', 'HEMMELIG-DG-42', 'Booket', 'ANDA', 'TB-INTERN-1', 'FOCC0001', 'FOCE0001', 'FOCN0001', 'FOCA0002', 'FOCU0001',
                         'Atea-design', 'godkendt', 'Fornyelse booket') if s in txt]
    check(not leaks, f'Ingen interne data, andre kunders enheder, minor/udækkede linjer eller designpåstande ({leaks})')
    check(pg.is_visible('.pt-logo') and pg.get_attribute('.pt-logo', 'aria-label') == 'Pladsholder for logo', 'Logoet er en pladsholder')
    cards = pg.eval_on_selector_all('#ptCards .pt-card b', 'b=>b.map(x=>x.innerText)')
    c_ = api_v['counts']
    check(cards == [str(c_[k]) for k in ('devices', 'd30', 'd60', 'd90', 'd180', 'ea')], f'Tallene er kundesvarets tællere ({cards})')
    pg.screenshot(path='shots/portal_customer.png', full_page=False)

    print('7) Filtre, søgning og enhedsopslag:')
    pg.select_option('#ptCov', 'Udløbet'); pg.wait_for_timeout(900)
    rows = lambda: pg.eval_on_selector_all('#ptResults tbody tr td[data-label="Serienummer"]', 'b=>b.map(x=>x.innerText)')
    check(rows() == ['FOCB0001'], f'Dækning: Udløbet ({rows()})')
    pg.select_option('#ptCov', ''); pg.click('#ptCards [data-win="60"]'); pg.wait_for_timeout(900)
    check(rows() == ['FOCA0001'] and pg.get_attribute('#ptCards [data-win="60"]', 'aria-pressed') == 'true' and pg.evaluate("document.activeElement.dataset.win") == '60', 'Kortet "60 dage" filtrerer og bevarer fokus')
    pg.click('#ptCards [data-win="60"]'); pg.wait_for_timeout(800)
    pg.click('#ptQ'); pg.keyboard.type('foca', delay=40); pg.wait_for_timeout(1000)
    check(rows() == ['FOCA0001', 'FOCA0099'] and active() == 'ptQ', 'Søgning, mens man skriver – fokus bliver i søgefeltet')
    pg.keyboard.press('Control+A'); pg.keyboard.type('ECHO'); pg.wait_for_timeout(900)
    check(rows() == [] and 'Ingen enheder' in pg.inner_text('#ptResults'), 'Søgning på en anden kunde: intet')
    pg.click('[data-reset]'); pg.wait_for_timeout(900)
    check(len(rows()) == 6 and pg.input_value('#ptQ') == '', 'Nulstil viser alle igen')
    pg.click('#ptResults [data-dev]'); pg.wait_for_timeout(900)
    det = pg.inner_text('#ptDetail')
    first = api_v['devices'][0]
    check(first['serial'] in det and 'Sidst set i Ciscos data' in det and active() == 'SECTION', 'Enhedsopslag viser detaljer og får fokus')
    pg.click('[data-close-detail]'); pg.wait_for_timeout(300)
    check(pg.inner_text('#ptDetail') == '' and pg.evaluate("document.activeElement.dataset.dev") == first['id'], 'Luk detaljer – fokus tilbage på enheden')

    print('7b) Sene enhedsopslag (review AFL-100-4):')
    devs = pg.eval_on_selector_all('#ptResults [data-dev]', 'b=>b.map(x=>x.dataset.dev)')
    sers = pg.eval_on_selector_all('#ptResults td[data-label="Serienummer"]', 'b=>b.map(x=>x.innerText)')
    hold('**/api/portal/device')
    pg.click(f'#ptResults [data-dev="{devs[0]}"]'); pg.wait_for_timeout(200); pg.click(f'#ptResults [data-dev="{devs[1]}"]'); pg.wait_for_timeout(200)
    release(1); release(0)
    det = pg.inner_text('#ptDetail')
    check(sers[1] in det and sers[0] not in det, f'Klik A, så B; A svarer sidst – detaljerne viser B ({sers[1]})')
    pg.click('[data-close-detail]'); pg.wait_for_timeout(200)
    pg.click(f'#ptResults [data-dev="{devs[2]}"]'); pg.wait_for_timeout(200)
    pg.evaluate("document.getElementById('ptDetail').innerHTML='<button type=button data-close-detail>x</button>'"); pg.click('#ptDetail [data-close-detail]'); pg.wait_for_timeout(200)
    release(2)
    check(pg.inner_text('#ptDetail') == '', 'Et svar, der ankommer efter "Luk detaljer", vises ikke')
    pg.click(f'#ptResults [data-dev="{devs[3]}"]'); pg.wait_for_timeout(200); pg.click('[data-reset]'); pg.wait_for_timeout(900)
    release(3); pg.unroute('**/api/portal/device')
    check(pg.inner_text('#ptDetail') == '', 'Et svar, der ankommer efter "Nulstil", vises ikke')

    print('7c) Planlagt søgning efter Nulstil, Luk og genåbning (review AFL-100-6, P3):')
    views = []
    pg.on('request', lambda r: views.append(json.loads(r.post_data or '{}').get('q', '')) if r.url.endswith('/api/portal/view') else None)
    pg.click('#ptQ'); pg.keyboard.type('foca', delay=10); pg.click('[data-reset]'); pg.wait_for_timeout(1000)
    check(len(rows()) == 6 and pg.input_value('#ptQ') == '' and views == [''], f'Nulstil inden for 300 ms: kun Nulstils egen forespørgsel – den planlagte søgning sendes ikke ({views})')
    views.clear()
    pg.click('#ptQ'); pg.keyboard.type('foca', delay=10); pg.click('#ptClose')
    pg.click(f'[data-pt="view"][data-user="{a1}"]'); pg.wait_for_timeout(1500)
    check(len(rows()) == 6 and pg.input_value('#ptQ') == '' and 'foca' not in views,
          f'Luk og genåbn inden for 300 ms: den gamle søgning genindsættes ikke ({views})')

    print('8) Escape lukker, fokus tilbage; loggen kun med ID:')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(400)
    check(not pg.evaluate("document.getElementById('ptDialog').open") and active() == 'view', 'Escape lukker; fokus tilbage på "Vis som kunde"')
    with sqlite3.connect(DB, timeout=30) as c:
        lg = c.execute("SELECT actor, entity_key FROM activity_log WHERE action='portal_preview'").fetchall()
        logtxt = json.dumps(c.execute("SELECT * FROM activity_log WHERE action LIKE 'portal_%' OR entity_key='portal_contact'").fetchall(), ensure_ascii=False)
    check(lg == [(ADMIN, str(a1))], f'Filtrering og bladring logges som én "Vis som kunde" ({lg})')
    check('example.com' not in logtxt and 'Kunde A1' not in logtxt, 'Loggen har ingen navne eller e-mailadresser')

    print('9) Smal skærm (375 px):')
    pg.set_viewport_size({'width': 375, 'height': 800}); pg.wait_for_timeout(300)
    pg.click(f'[data-pt="view"][data-user="{a1}"]'); pg.wait_for_timeout(1500)
    ov = pg.evaluate("(()=>{const d=document.getElementById('ptDialog');return [d.scrollWidth,d.clientWidth,d.getBoundingClientRect().width]})()")
    check(ov[0] <= ov[1] + 1 and ov[2] <= 375, f'Ingen vandret rulning i dialogen ({ov})')
    check(pg.evaluate("getComputedStyle(document.querySelector('#ptResults table.pt-devices thead')).display") == 'none'
          and pg.evaluate("getComputedStyle(document.querySelector('#ptResults table.pt-devices tr')).display") == 'block', 'Enhederne vises som kort med feltnavne')
    pg.screenshot(path='shots/portal_customer_375.png', full_page=True)
    pg.keyboard.press('Escape'); pg.wait_for_timeout(300)
    adm = pg.evaluate("document.querySelector('#ptAdmin').scrollWidth<=document.querySelector('#ptAdmin').clientWidth+1")
    check(adm, 'Administrationen passer i 375 px')
    pg.screenshot(path='shots/portal_admin_375.png', full_page=True)
    pg.set_viewport_size({'width': 1440, 'height': 1000}); pg.wait_for_timeout(300)

    print('10) Tilbagekald:')
    st, r = call('POST', '/api/portal/user/create', {'name': 'Kunde A2', 'email': 'a2@example.com', 'gu': 'GU100'}, ADMIN); a2 = r['id']
    as_profile(ADMIN); open_group('NORD'); to_portal()
    pg.click(f'[data-pt="revoke"][data-user="{a2}"]'); pg.wait_for_timeout(400)
    check(active() == 'reason', 'Tilbagekald: fokus på årsag')
    pg.fill('[data-pt-form="revoke"] input[name=reason]', 'Kunden er stoppet'); pg.click('[data-pt-form="revoke"] button[type=submit]'); pg.wait_for_timeout(1200)
    u2 = next(u for u in users_api() if u['id'] == a2)
    check(u2['status'] == 'revoked' and 'Tilbagekaldte kundebrugere (1)' in pg.inner_text('#ptAdmin'), 'Kundebrugeren er tilbagekaldt og står i listen (intet slettet)')
    check(pg.locator(f'[data-pt="view"][data-user="{a2}"]').count() == 0, 'En tilbagekaldt kundebruger kan ikke vises som kunde')

    print('11) Bo (se-ret): kan vise som kunde, men ikke ændre:')
    as_profile(REN); open_group('NORD')
    check('portal' in tabs(), 'Bo har fanen Kundeportal')
    to_portal()
    check(pg.locator('[data-pt-form="create"], [data-pt="grants"], [data-pt="revoke"], [data-pt-form="contact"]').count() == 0, 'Ingen opret, ret, tilbagekald eller kontaktformular')
    pg.click(f'[data-pt="view"][data-user="{a1}"]'); pg.wait_for_timeout(1500)
    check(len(rows()) == 6, 'Bo ser samme kundesvar')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(300)

    print('12) Carl (ingen ret): ingen fane, og serveren afviser:')
    as_profile(EA); open_group('NORD')
    check('portal' not in tabs() and pg.locator('#ptAdmin').count() == 0, f'Carl har ingen Kundeportal-fane ({tabs()})')
    check(call('POST', '/api/portal/view', {'user': a1}, EA)[0] == 403, 'Serveren afviser Carl (403)')

    check(not errs, f'Ingen JavaScript-fejl ({errs[:3]})')
    br.close()
print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
