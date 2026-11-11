"""#219 (v1.47.0): "Log ind i kundeportal" fra kundekartoteket (browser). Kræver kørende server (python app.py) i en
mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data og profiler (Anna = administrator, Bo = Renewal med "se"
på kundeportalen, Carl = EA uden kundeportal). Skærmbilleder i shots/ (ignoreres af git).
Kontrollerer: knappen findes kun i kundekartotekets fane Kundeportal og kun med retten; login-siden (A1) – adgangskoden
sendes aldrig til serveren; Overblik (E1) viser kun konti alene under GU'en (konto under to GU'er og konto under anden GU
udelades); Kræver din opmærksomhed → Vis linjerne; faner med piletaster; kontovalg (A2) med Escape; ingen priser på
siden; Log ud / Luk; aktivitetsloggen; intet i portal_users/portal_grants; ruten kræver ret; "Vis som kunde" virker
stadig; 375 px uden vandret rulning.
Kør fra repo-roden: python tests/portal_219_ui_test.py"""
import crm_login
import io, os, sys, json, re, sqlite3, urllib.request, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('tests'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import xlsxwriter
from playwright.sync_api import sync_playwright
import portal_fixtures as F
import portal_219_test as T219

B = 'http://127.0.0.1:8765'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
ADMIN, REN, EA = 'Anna', 'Bo', 'Carl'
DB = os.path.abspath('renewals.db')
if not os.path.exists(DB):
    sys.exit('Fandt ikke renewals.db i testmappen – start programmet (python app.py) fra repo-roden først.')
os.makedirs('shots', exist_ok=True)
PW = 'HEMMELIG-ADGANGSKODE-219'   # opdigtet – må aldrig nå serveren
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
def db_count(sql):
    with sqlite3.connect(DB, timeout=30) as c:
        return c.execute(sql).fetchone()[0]

print('0) Opdigtede data, profiler og rettigheder:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'reset': True}, ADMIN)
svc = F.service_rows() + F.uncovered_rows() + T219.extra_service()
for r in svc:
    r.setdefault('Monthly Cost', T219.PRICE)
check(imp(svc, 'service') == 200 and imp(F.license_rows(), 'license') == 200 and imp(F.subscription_rows(), 'subscription') == 200,
      'CCW-R service (inkl. konto under to GU\'er), licens og subscriptions importeret')
st, ov = call('GET', '/api/access', profile=ADMIN)
ch = [{'op': 'set_exception', 'employee_id': emps[REN], 'func': 'portal', 'level': 'view', 'reason': 'Test: forhåndsvisning'}]
for who in (REN, EA):
    me = call('GET', '/api/me', profile=who)[1]
    if not (me.get('profile') or {}).get('perms', {}).get('customers'):
        ch.append({'op': 'set_exception', 'employee_id': emps[who], 'func': 'customers', 'level': 'view', 'reason': 'Test: kundekartotek'})
check(call('POST', '/api/access/save', {'rev': ov['rev'], 'changes': ch}, ADMIN)[0] == 200, 'Bo: "se" på kundeportalen; Bo og Carl kan se kundekartoteket')
users0, grants0 = db_count('SELECT COUNT(*) FROM portal_users'), db_count('SELECT COUNT(*) FROM portal_grants')
log0 = db_count("SELECT COUNT(*) FROM activity_log WHERE action='portal_login_preview'")

print('1) Ruten: kræver ret, GU\'en bindes til den startede forhåndsvisning (review AFL-221-2):')
ERIK = 'Erik'
call('POST', '/api/users/access', {'id': emps[ERIK], 'teams': [], 'is_admin': False, 'reset': True}, ADMIN)
st, ov = call('GET', '/api/access', profile=ADMIN)
call('POST', '/api/access/save', {'rev': ov['rev'], 'changes': [{'op': 'set_exception', 'employee_id': emps[ERIK], 'func': 'portal',
     'level': 'view', 'reason': 'Test: kundeportal uden kundekartotek'}]}, ADMIN)
st, js = call('POST', '/api/portal/login-preview', {'start': True, 'gu': 'GU100'}, EA)
check(st == 403, f'Carl (uden kundeportal) får 403 ({st})')
st, js = call('POST', '/api/portal/login-preview', {'start': True, 'gu': 'GU100'}, ERIK)
check(st == 403, f'Erik (kundeportal, men ikke kundekartotek) kan ikke starte forhåndsvisningen ({st})')
st, js = call('POST', '/api/portal/login-preview', {'gu': 'GU200'}, REN)
check(st == 404 and 'rows' not in js, f'Uden startet forhåndsvisning: en indsendt GU giver intet ({st})')
st, js = call('POST', '/api/portal/login-preview', {'start': True, 'gu': 'GU100', 'limit': 5000}, REN)
tok = js.get('preview')
txt = json.dumps(js, ensure_ascii=False)
check(st == 200 and tok and [a['account'] for a in js['accounts']] == ['1001', '1002', '1003', '1004'], 'Start for GU100: kun konti alene under GU\'en')
check(T219.PRICE not in txt and 'TESTPARTNER' not in txt and 'INTERN-NOTE-XYZ' not in txt, 'Ingen priser eller interne tekster i svaret')
log1 = db_count("SELECT COUNT(*) FROM activity_log WHERE action='portal_login_preview'")
st, js = call('POST', '/api/portal/login-preview', {'preview': tok, 'gu': 'GU200', 'limit': 5000}, REN)
check(st == 200 and js['gu'] == 'GU100' and '2001' not in [a['account'] for a in js['accounts']]
      and not any(d['account'] == '2001' or d['serial'] == 'FOCE0001' for d in js['rows']),
      'GU100-nøgle + manipuleret GU200: ingen GU200-konti eller -linjer')
st, js = call('POST', '/api/portal/login-preview', {'preview': tok, 'accounts': ['2001', '1005']}, REN)
check(st == 200 and js['rows'] == [] and js['shown'] == [], 'Manipuleret kontovalg (anden GU / to GU\'er): ingen linjer')
st, js = call('POST', '/api/portal/login-preview', {'preview': tok}, ADMIN)
check(st == 404, f'En anden medarbejders session kan ikke bruge nøglen ({st})')
check(db_count("SELECT COUNT(*) FROM activity_log WHERE action='portal_login_preview'") == log1, 'Kald med nøglen logger ikke')
# Ejerens beslutning 02-11-2026 (review AFL-221-5): begge læserettigheder må starte en logget forhåndsvisning for enhver GU
st, js = call('POST', '/api/portal/login-preview', {'start': True, 'gu': 'GU200', 'limit': 5000}, REN)
check(st == 200 and js.get('preview') and js['gu'] == 'GU200' and [a['account'] for a in js['accounts']] == ['2001']
      and js['rows'] and all(d['account'] == '2001' for d in js['rows']) and any(d['serial'] == 'FOCE0001' for d in js['rows'])
      and not any(d['serial'] in ('FOCX0001', 'FOCX0002') for d in js['rows']),
      'Ny start for GU200 (begge rettigheder): kun GU200\'s tildelbare konti og linjer (ikke konto under to GU\'er)')
with sqlite3.connect(DB, timeout=30) as c:
    ev = c.execute("SELECT actor, entity_type, entity_key, ts FROM activity_log WHERE action='portal_login_preview' AND entity_key='GU200'").fetchall()
check(len(ev) == 1 and ev[0][0] == REN and ev[0][1] == 'portal_gu' and ev[0][3], f'Starten for GU200 giver én loghændelse med medarbejder, GU og tidspunkt ({ev})')
st, js = call('POST', '/api/portal/login-preview', {'start': True, 'gu': 'GU200'}, ERIK)
check(st == 403, f'Uden Se på kundekartoteket kan en start for GU200 ikke laves ({st})')
log0 = db_count("SELECT COUNT(*) FROM activity_log WHERE action='portal_login_preview'")

seen = []
# #295 PR A2: Kundekartoteket bygger på Navision-debitorer – koncernernes Cisco-konti placeres på opdigtede debitorer (E7)
import kk_seed
kk_seed.place(DB, {'90001': ('TESTKONCERN NORD', ['1001', '1002', '1003', '1004']), '90002': ('TESTKONCERN SYD', ['2001'])})
call('GET', '/api/renewal?limit=1', profile=ADMIN)

with sync_playwright() as p:
    br = p.chromium.launch(); pg = crm_login.browser_page(br, viewport={'width': 1440, 'height': 1000})
    errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.on('request', lambda r: seen.append((r.url, r.post_data or '')))
    def as_profile(name):
        pg.goto(B + '/'); pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(name)})")
        pg.goto(B + '/'); pg.wait_for_timeout(1500)
        pg.click('a.nav-item[href="#customerPanel"]'); pg.wait_for_timeout(1500)
    def open_group(q):
        pg.fill('#kcSearch', q); pg.wait_for_timeout(900)
        pg.click('#kcList .kc-item'); pg.wait_for_timeout(1200)
    def tabs():
        return pg.eval_on_selector_all('#kcDetail .kc360-tabs [data-kctab]', 'b=>b.map(x=>x.dataset.kctab)')
    def active():
        return pg.evaluate("(()=>{const a=document.activeElement;if(!a)return '';return a.id||a.dataset.pt||a.dataset.cp||a.dataset.tab||a.dataset.acc||a.tagName})()")

    print('2) Knappen findes kun i fanen Kundeportal og kun med retten:')
    as_profile(EA); open_group('NORD')
    check('portal' not in tabs() and pg.locator('[data-pt="login"]').count() == 0, 'Carl (uden ret): ingen fane og ingen knap')
    as_profile(REN)
    nav = pg.eval_on_selector_all('.sidebar a.nav-item', 'b=>b.map(x=>x.innerText)')
    check(not any('kundeportal' in n.lower() for n in nav), 'Ingen anden indgang i menuen')
    open_group('NORD')
    pg.click('#kcDetail .kc360-tabs [data-kctab="portal"]'); pg.wait_for_timeout(900)
    btn = pg.locator('[data-pt="login"]')
    check(btn.count() == 1 and btn.inner_text() == 'Log ind i kundeportal', 'Bo ("se"): knappen "Log ind i kundeportal" i fanen')

    print('3) Login-siden (A1) – adgangskoden sendes ikke til serveren:')
    btn.click(); pg.wait_for_timeout(500)
    check(pg.evaluate("document.getElementById('cpDialog').open") and active() == 'cpEmail', 'Forhåndsvisningen åbner med fokus på E-mail')
    band = pg.inner_text('.cp-band')
    check('Forhåndsvisning – ikke rigtigt kundelogin' in band and 'GU100' in band and pg.is_visible('#cpClose'), 'Båndet øverst med Luk')
    card = pg.inner_text('#cpLoginForm')
    check('Atea Cisco-overblik' in card and 'E-mail' in card and 'Adgangskode' in card and 'Log ind' in card and 'LOGO' in card,
          'Login-kortet: logo-pladsholder, navn, E-mail, Adgangskode, Log ind')
    check(pg.get_attribute('#cpPw', 'name') is None and pg.get_attribute('#cpLoginForm', 'action') is None, 'Adgangskodefeltet har intet name, formularen ingen action')
    pg.screenshot(path='shots/portal_219_login.png')
    seen.clear()
    pg.fill('#cpEmail', 'kunde@example.com'); pg.fill('#cpPw', PW); pg.keyboard.press('Enter'); pg.wait_for_timeout(1500)
    check(not any(PW in d or PW in u for u, d in seen) and any('/api/portal/login-preview' in u for u, d in seen),
          f'Log ind sender ikke adgangskoden ({len(seen)} kald kontrolleret)')
    check(not any('kunde@example.com' in d for u, d in seen), 'E-mailen sendes heller ikke')
    check(pg.locator('#cpPw').count() == 0 or pg.input_value('#cpPw') == '', 'Adgangskoden ligger ikke tilbage på siden')

    print('4) Overblik (E1):')
    check(pg.is_visible('#cpMain') and active() == 'cpH', 'Overblik vises med fokus på overskriften')
    top = pg.inner_text('.cp-top')
    check('Kundeadministrator (forhåndsvisning)' in top and 'Viser 4 konti' in top and 'Log ud' in top, 'Toplinje: kontovalg, fiktiv bruger, Log ud')
    nav = pg.inner_text('#cpNav')
    check(all(x in nav for x in ('Overblik', 'Enheder og service', 'Subscriptions', 'Licenser', 'EA-aftaler')) and
          pg.locator('#cpNav a').count() == 1, 'Menu: kun Overblik er klikbart; øvrige punkter vises som "senere"')
    body = pg.inner_text('#cpMain')
    check('Kræver din opmærksomhed' in body and 'udløber inden 30 dage' in body and 'mangler serviceoplysninger' in body
          and 'Afventer dit svar' not in body, 'Kræver din opmærksomhed: udløber / udløbet / mangler – ikke "Afventer dit svar"')
    kp = pg.inner_text('#cpKpis')
    check(all(x in kp for x in ('Enheder med service', 'Subscriptions', 'Licenser', 'EA-aftaler', 'Udløber inden 90 dage')), 'Fem nøgletal')
    tabtxt = pg.eval_on_selector_all('#cpTabs [role=tab]', 'b=>b.map(x=>x.dataset.tab)')
    check(tabtxt == ['all', 'collaboration', 'network', 'security', 'ea', 'subscriptions', 'other'], f'Faner ({tabtxt})')
    rows = pg.inner_text('#cpList')
    check('FOCA0001' in rows and 'FOCX0001' not in rows and 'FOCE0001' not in rows and 'FOCN0001' not in rows,
          'Kun konti alene under GU\'en: ikke konto under to GU\'er, anden GU eller navnekobling')
    page_txt = pg.inner_text('#cpDialog')
    check(T219.PRICE not in page_txt and '987.654' not in page_txt and 'TESTPARTNER' not in page_txt, 'Ingen priser eller forhandler på siden')
    check('Ikke oplyst' in rows, '"Ikke oplyst" ved manglende værdier')
    pg.screenshot(path='shots/portal_219_overblik.png', full_page=True)

    print('5) Vis linjerne, faner og filtre:')
    pg.click('#cpAttn [data-exp="missing"]'); pg.wait_for_timeout(900)
    check(pg.input_value('#cpExp') == 'missing' and active() == 'cpList', 'Vis linjerne sætter Udløb-filteret og flytter fokus til listen')
    check('FOCB0002' in pg.inner_text('#cpList') and 'FOCA0001' not in pg.inner_text('#cpList'), 'Listen viser kun linjer, der mangler oplysninger')
    pg.click('[data-cp="reset"]'); pg.wait_for_timeout(800)
    pg.focus('#cpTabs [data-tab="all"]'); pg.keyboard.press('ArrowRight'); pg.wait_for_timeout(800)
    check(active() == 'collaboration' and pg.get_attribute('#cpTabs [data-tab="collaboration"]', 'aria-selected') == 'true'
          and 'FOCS0001' in pg.inner_text('#cpList') and 'FOCA0001' not in pg.inner_text('#cpList'), 'Pil højre → fanen Collaboration')
    pg.focus('#cpTabs [data-tab="collaboration"]'); pg.keyboard.press('Home'); pg.wait_for_timeout(800)
    check(active() == 'all', 'Home → Alle')
    pg.select_option('#cpStatus', 'Udløbet'); pg.wait_for_timeout(800)
    sts = pg.eval_on_selector_all('#cpList td[data-label="Status"]', 'b=>b.map(x=>x.innerText.trim())')
    check(sts and all(s == 'Udløbet' for s in sts), f'Statusfilter Udløbet ({sts})')
    pg.click('[data-cp="reset"]'); pg.wait_for_timeout(800)
    check(pg.get_attribute('#cpList th[aria-sort]', 'aria-sort') == 'ascending', 'Serviceperiode sorteret stigende (aria-sort)')
    pg.click('#cpList [data-cp="sort"]'); pg.wait_for_timeout(800)
    check(pg.get_attribute('#cpList th[aria-sort]', 'aria-sort') == 'descending', 'Klik → faldende')

    bodies = [json.loads(d) for u, d in seen if '/api/portal/login-preview' in u and d]
    later = [b for b in bodies if not b.get('start')]
    check(later and all('gu' not in b and b.get('preview') for b in later),
          f'Efter Log ind sender siden kun nøglen – aldrig en GU ({len(later)} kald)')
    print('6) Kontovalg (A2):')
    pg.click('[data-cp="acc"]'); pg.wait_for_timeout(300)
    labels = pg.eval_on_selector_all('#cpAccPop [data-acc]', 'b=>b.map(x=>x.dataset.acc)')
    check(labels == ['1001', '1002', '1003', '1004'] and 'Alle mine konti (4)' in pg.inner_text('#cpAccPop'), f'Kun konti alene under GU\'en ({labels})')
    pg.click('#cpAccPop [data-acc-all]'); pg.wait_for_timeout(900)   # fra: kun første konto
    check('Viser 1 konti' in pg.inner_text('.cp-top'), 'Alle fra → én konto (mindst én konto)')
    pg.click('#cpAccPop [data-acc="1002"]'); pg.wait_for_timeout(900)
    pg.click('#cpAccPop [data-acc="1001"]'); pg.wait_for_timeout(900)
    check('Viser 1 konti' in pg.inner_text('.cp-top') and 'FOCB0001' in pg.inner_text('#cpList') and 'FOCA0001' not in pg.inner_text('#cpList'),
          'Kun 1002 valgt: listen og tallene følger kontovalget')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(300)
    check(pg.evaluate("document.getElementById('cpDialog').open") and pg.is_hidden('#cpAccPop') and active() == 'acc',
          'Escape lukker kun kontovalget; fokus tilbage på knappen')

    print('7) Log ud, Luk og aktivitetsloggen:')
    pg.click('.cp-top [data-cp="logout"]'); pg.wait_for_timeout(400)
    check(pg.is_visible('#cpLoginForm') and active() == 'cpEmail', 'Log ud → login-siden')
    pg.click('#cpClose'); pg.wait_for_timeout(400)
    check(not pg.evaluate("document.getElementById('cpDialog').open") and active() == 'login', 'Luk → tilbage i kundekartoteket med fokus på knappen')
    rows = []
    with sqlite3.connect(DB, timeout=30) as c:
        rows = c.execute("SELECT actor, entity_type, entity_key, ts FROM activity_log WHERE action='portal_login_preview' ORDER BY id").fetchall()
    check(len(rows) == log0 + 1 and rows[-1][1:3] == ('portal_gu', 'GU100') and rows[-1][0] and rows[-1][3],
          f'Én hændelse: medarbejder, GU og tidspunkt (kun ID\'er) ({rows[-1:]})')
    check(db_count('SELECT COUNT(*) FROM portal_users') == users0 and db_count('SELECT COUNT(*) FROM portal_grants') == grants0,
          'Intet oprettet i portal_users/portal_grants')

    print('8) "Vis som kunde" virker uændret:')
    st, a1 = call('POST', '/api/portal/user/create', {'name': 'Kunde A1', 'email': 'a1@example.com', 'gu': 'GU100'}, ADMIN)
    pv = call('POST', '/api/portal/grants/preview', {'user': a1['id'], 'accounts': ['1001']}, ADMIN)[1]
    call('POST', '/api/portal/grants/save', {'user': a1['id'], 'accounts': ['1001'], 'reason': 'Test', 'key': pv['key']}, ADMIN)
    as_profile(REN); open_group('NORD'); pg.click('#kcDetail .kc360-tabs [data-kctab="portal"]'); pg.wait_for_timeout(1000)
    pg.click(f'[data-pt="view"][data-user="{a1["id"]}"]'); pg.wait_for_timeout(1200)
    pt = pg.inner_text('#ptPortal')
    check('FOCA0001' in pt and 'FOCB0001' not in pt, '"Vis som kunde" viser stadig kun den tildelte konto')
    pg.click('#ptClose'); pg.wait_for_timeout(300)

    print('9) 375 px – ingen vandret rulning:')
    pg.set_viewport_size({'width': 375, 'height': 800}); pg.wait_for_timeout(300)
    pg.click('[data-pt="login"]'); pg.wait_for_timeout(400)
    w = pg.evaluate("(()=>{const s=document.getElementById('cpStage');return [s.scrollWidth,s.clientWidth]})()")
    check(w[0] <= w[1] + 1, f'Login-siden ruller ikke vandret ({w})')
    pg.fill('#cpPw', PW); pg.click('#cpLoginForm button[type=submit]'); pg.wait_for_timeout(1500)
    w = pg.evaluate("(()=>{const s=document.getElementById('cpStage');return [s.scrollWidth,s.clientWidth]})()")
    check(w[0] <= w[1] + 1, f'Overblik ruller ikke vandret på 375 px ({w})')
    check(pg.is_visible('.cp-top [data-cp="menu"]') and not pg.is_visible('#cpNav'), 'Menuen er en knap på 375 px')
    pg.click('.cp-top [data-cp="menu"]'); pg.wait_for_timeout(200)
    check(pg.is_visible('#cpNav') and pg.get_attribute('.cp-top [data-cp="menu"]', 'aria-expanded') == 'true' and active() == 'menu',
          'Menu-knappen åbner menuen som skuffe med fokus på "Luk menu"')
    pg.screenshot(path='shots/portal_219_375_menu.png')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(200)
    check(not pg.is_visible('#cpNav') and pg.evaluate("document.getElementById('cpDialog').open"), 'Escape lukker kun menuen')
    h = pg.evaluate("Math.min(...[...document.querySelectorAll('#cpDialog button:not([role=tab])')].filter(b=>b.offsetParent).map(b=>b.getBoundingClientRect().height))")
    check(h >= 40, f'Knapperne er mindst 40 px høje ({h})')
    pg.screenshot(path='shots/portal_219_375.png')
    check(not any(PW in d for u, d in seen), 'Adgangskoden er heller ikke sendt på 375 px')
    check(not errs, f'Ingen JavaScript-fejl ({errs[:3]})')
    br.close()

print('\n' + ('ALLE OK' if not fails else f'{len(fails)} FEJL: ' + '; '.join(fails)))
sys.exit(1 if fails else 0)
