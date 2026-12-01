"""#291 (v1.57.0): Beregning HW Support – server og brugerflade.
* /api/hwcalc/xlsx: kræver Se på EA-team-tilbud (uden: 403); svarer med Excel-filen, filnavnet med dato og IB Assessment Number,
  antal linjer og antal "kan ikke beregnes"; en forkert fil giver 400 med besked (første og anden linje) og ingen fil;
  tilladt under "Se som …" (eksport = visning); eksporten logges uden kundedata; intet andet gemmes i databasen;
* menupunktet under Cisco EA Team efter Gemte EA-tilbud med værktøjstip/undertitel, i Min menu og Hjælp (?);
  uden adgang findes punktet ikke;
* siden: label, overskrift, forklaring og trækfelt; klik og tastatur (Enter/mellemrum) åbner filvælgeren;
  "mens filen laves" (aria-disabled/aria-busy, ingen ny fil); hentet (filnavn, antal linjer, Hent filen igen);
  "kan ikke beregnes"-advarslen (ental/flertal); fejl med role=alert (manglende kolonne, forkert filtype);
* 375 px: ingen vandret rulning, Hent filen igen i fuld bredde og mindst 44 px høj.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TEST-SW-…, TESTKUNDE ALFA A/S; Anna = administrator, Bo = Renewal, Carl = EA, Erik = ingen adgang).
Kør fra repo-roden: python tests/hwcalc_291_ui_test.py"""
import crm_login   # #183: testene logger ind som de opdigtede brugere
import datetime, io, json, os, sqlite3, sys
sys.path.insert(0, os.path.abspath('tests'))
sys.path.insert(0, os.path.abspath('.'))
import dktime   # serveren bruger dagens danske dato (dktime.today()) i filnavnet – ikke maskinens dato
from playwright.sync_api import sync_playwright
from hwcalc_291_data import ib_file, EXAMPLE, HEAD

B = 'http://127.0.0.1:8765'
DB = os.path.abspath('renewals.db')
ADMIN, REN, EA, NONE = 'Anna', 'Bo', 'Carl', 'Erik'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
call = crm_login.call
RAW = open('testdata/ib_assessment_291.xlsx', 'rb').read()
MONTHLY = ib_file(EXAMPLE + [('TEST-SW-M', 'Major', 'Monthly', 50.0, 10, 600.0, (0, 0, 0), 50.0, datetime.date(2028, 12, 31))])
MONTHLY3 = ib_file(EXAMPLE + [('TEST-SW-M%d' % k, 'Major', 'Monthly', 50.0, 10, 600.0, (0, 0, 0), 50.0, datetime.date(2028, 12, 31))
                              for k in range(3)])
NOCOL = ib_file(head=[h for h in HEAD if h != 'Unit List Price'])
os.makedirs('tdb', exist_ok=True)
FILES = {}
for k, v in (('ok', RAW), ('monthly', MONTHLY), ('monthly3', MONTHLY3), ('nocol', NOCOL)):
    FILES[k] = os.path.abspath(f'tdb/hwcalc_291_{k}.xlsx'); open(FILES[k], 'wb').write(v)
FILES['csv'] = os.path.abspath('tdb/hwcalc_291.csv'); open(FILES['csv'], 'w').write('Product Number;Extended Net Price\n')

def post(raw, profile):
    st, js, _, blob = crm_login.raw('POST', '/api/hwcalc/xlsx', sid=crm_login.sid(profile), body=raw,
                                    headers={'Content-Type': 'application/octet-stream'})
    return st, js, blob
def counts():
    with sqlite3.connect(DB, timeout=30) as c:
        tabs = [r[0] for r in c.execute("SELECT name FROM sqlite_master WHERE type='table'")]
        return {t: c.execute(f'SELECT COUNT(*) FROM "{t}"').fetchone()[0] for t in tabs
                if t not in ('activity_log', 'activity_seal', 'login_accounts')}

print('0) Opdigtede profiler og rettigheder:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'reset': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[NONE], 'teams': [], 'is_admin': False, 'reset': True}, ADMIN)
check(call('GET', '/api/me', profile=EA)[1]['profile']['perms'].get('quotes_ea') == 'edit'
      and call('GET', '/api/me', profile=REN)[1]['profile']['perms'].get('quotes_ea') == 'view'
      and not call('GET', '/api/me', profile=NONE)[1]['profile']['perms'].get('quotes_ea'), 'Carl: rette, Bo: se, Erik: ingen adgang til EA-team-tilbud')

print('1) Serveren:')
before = counts()
with sqlite3.connect(DB) as c:
    log0 = c.execute("SELECT COALESCE(MAX(id),0) FROM activity_log").fetchone()[0]
st, js, blob = post(RAW, EA)
import urllib.request
req = urllib.request.Request(B + '/api/hwcalc/xlsx', data=RAW, method='POST', headers={'X-CRM-Token': crm_login.token(),
      'Cookie': f'{crm_login.COOKIE}={crm_login.sid(EA)}', 'Content-Type': 'application/octet-stream'})
day0 = dktime.today()   # dansk dato før og efter kaldet: et midnatsskift undervejs giver ikke en falsk fejl
r = crm_login.op.open(req, timeout=120)
hd = r.headers; r.read()
days = {d.strftime('%d.%m.%Y') for d in (day0, dktime.today())}
check(st == 200 and blob[:2] == b'PK', f'Carl (EA): filen laves ({st})')
check('spreadsheetml' in hd.get('Content-Type', '') and any(f"filename*=UTF-8''Beregning%20HW%20Support%20{d}_123456789.xlsx" in hd.get('Content-Disposition', '') for d in days),
      f'Filnavnet "Beregning HW Support <dato>_<IB Assessment Number>.xlsx" ({hd.get("Content-Disposition")})')
check(hd.get('X-HW-Lines') == '4' and hd.get('X-HW-Cannot') == '0', f'Antal linjer og "kan ikke beregnes" sendes med ({hd.get("X-HW-Lines")}, {hd.get("X-HW-Cannot")})')
st, js, _ = post(RAW, REN)
check(st == 200, f'Bo (Se på EA-team-tilbud) kan også lave filen ({st})')
st, js, _ = post(RAW, NONE)
check(st == 403 and js.get('error'), f'Erik (ingen adgang) får 403 ({st})')
st, js, blob = post(NOCOL, EA)
check(st == 400 and js.get('title') == 'Filen mangler kolonnen "Unit List Price".' and js.get('hint', '').startswith('Den skal bruges')
      and blob[:2] != b'PK', f'Manglende kolonne: 400 med besked og ingen fil ({st}, {js.get("title")})')
st, js, _ = post(b'Product Number;Extended Net Price\n', EA)
check(st == 400 and js.get('title') == 'Filen kan ikke bruges.', f'CSV: 400 "Filen kan ikke bruges." ({st})')
st, js, _ = post(MONTHLY3, EA)
check(st == 200, 'Fil med linjer, der ikke kan beregnes, giver stadig en fil')
st, js = call('POST', '/api/auth/view-as', {'employee_id': emps[EA]}, ADMIN)
st2, js2, blob2 = post(RAW, ADMIN)
call('POST', '/api/auth/view-as/stop', {}, ADMIN)
check(st == 200 and st2 == 200 and blob2[:2] == b'PK', f'"Se som …" (kun visning): filen kan laves ({st}, {st2})')
with sqlite3.connect(DB) as c:
    rows = c.execute("SELECT action,entity_type,entity_key,customer,ref,details FROM activity_log WHERE id>? AND entity_key='beregning-hw-support'", (log0,)).fetchall()
txt = json.dumps(rows, ensure_ascii=False)
check(len(rows) == 5 and all(r[0] == 'export' and not r[3] for r in rows) and json.loads(rows[0][5]).get('linjer') == 4
      and 'TESTKUNDE' not in txt and 'TEST-SW' not in txt and '123456789' not in txt,
      f'Hver eksport logges som "Data eksporteret" uden kundedata ({len(rows)} hændelser, {rows[:1]})')
check(counts() == before, 'Intet andet gemmes i databasen (antal rækker i alle tabeller uændret)')

print('2) Brugerfladen:')
ITEM = '.sidebar a.nav-item[href="#hwcalcPanel"]'
with sync_playwright() as p:
    br = p.chromium.launch()
    ctx = crm_login.browser_context(br, viewport={'width': 1400, 'height': 1000}, accept_downloads=True)
    ctx.add_init_script("try{localStorage.setItem('crm_me','Carl')}catch(e){}")
    pg = ctx.new_page(); errs = []
    pg.on('pageerror', lambda e: errs.append(str(e)))
    crm_login.use(pg, EA, B + '/'); pg.wait_for_timeout(1500)
    order = pg.eval_on_selector_all('.sidebar .nav-label, .sidebar .nav-item', 'els=>els.map(e=>e.classList.contains("nav-label")?"#"+e.textContent.trim():e.getAttribute("href")+(e.dataset.qkind?"@"+e.dataset.qkind:""))')
    i = order.index('#CISCO EA TEAM') if '#CISCO EA TEAM' in order else -1
    check(i >= 0 and order[order.index('#managePanel@ea') + 1] == '#hwcalcPanel' and order.index('#hwcalcPanel') > i,
          'Menupunktet står under Cisco EA Team efter Gemte EA-tilbud')
    check(pg.is_visible(ITEM) and pg.get_attribute(ITEM, 'title') == 'Fra IB Assessment til Excel' and pg.inner_text(ITEM + ' b') == 'Beregning HW Support'
          and pg.locator(ITEM + ' .crm-step').count() == 0, f'Tekst, værktøjstip og intet trinnummer ({pg.get_attribute(ITEM, "title")})')
    crm_login.nav(pg, '#hwcalcPanel'); pg.wait_for_timeout(400)
    check(pg.is_visible('#hwcalcPanel') and not pg.is_visible('#createPanel') and pg.url.endswith('#hwcalcPanel'), 'Siden åbner alene')
    check(pg.inner_text('#hwcalcPanel .crm-steplabel').strip().lower() == 'cisco ea team' and pg.inner_text('#hwcalcPanel h2') == 'Beregning HW Support'
          and pg.inner_text('#hwcalcPanel .crm-navsub') == 'Fra IB Assessment til Excel', 'Label, overskrift og undertitel')
    check('Ciscos fil ændres ikke, og intet gemmes i programmet.' in pg.inner_text('#hwcalcPanel .hw-intro'), 'Forklaringen')
    check(pg.get_attribute('#hwZone', 'role') == 'button' and pg.get_attribute('#hwZone', 'tabindex') == '0'
          and pg.get_attribute('#hwZone', 'aria-label') == 'Vælg eller slip Ciscos IB Assessment-fil'
          and pg.inner_text('#hwZoneT') == 'Træk IB Assessment-filen hertil' and pg.inner_text('#hwZoneS') == 'eller klik her for at vælge en .xlsx-fil',
          'Trækfeltet: rolle, tastatur og tekster')
    check(pg.locator('#hwcalcPanel button, #hwcalcPanel select, #hwcalcPanel input:not([type=file])').count() == 0, 'Ingen knapper eller valg før filen')
    for key in ('Enter', ' '):
        pg.focus('#hwZone')
        with pg.expect_file_chooser(timeout=5000) as fc:
            pg.keyboard.press(key)
        check(fc.value is not None, f'Tastatur: {"Enter" if key == "Enter" else "mellemrum"} åbner filvælgeren')
    with pg.expect_file_chooser(timeout=5000) as fc:
        pg.click('#hwZone')
    check(fc.value is not None, 'Klik åbner filvælgeren')
    # Hentet
    dl_day0 = dktime.today()
    with pg.expect_download(timeout=20000) as dl:
        pg.set_input_files('#hwFile', FILES['ok'])
    name = dl.value.suggested_filename
    dl_days = {d.strftime('%d.%m.%Y') for d in (dl_day0, dktime.today())}
    pg.wait_for_selector('#hwMsg .crm-note--ok', timeout=10000)
    ok = pg.inner_text('#hwMsg .crm-note--ok')
    check(name in {f'Beregning HW Support {d}_123456789.xlsx' for d in dl_days}, f'Filen hentes med det rigtige navn ({name})')
    check('Beregningsarket er hentet.' in ok and f'{name} · 4 linjer' in ok and 'Ret dækningsgraden i fanen Parameter.' in ok
          and pg.get_attribute('#hwMsg .crm-note--ok', 'role') == 'status', 'Besked: hentet, filnavn og antal linjer')
    check(pg.locator('#hwMsg .crm-note--warn').count() == 0, 'Ingen advarsel, når alle linjer kan beregnes')
    check(pg.inner_text('#hwZoneT') == 'Træk IB Assessment-filen hertil' and pg.get_attribute('#hwZone', 'aria-disabled') == 'false',
          'Trækfeltet er straks klar igen')
    with pg.expect_download(timeout=10000) as dl2:
        pg.click('#hwAgain')
    check(dl2.value.suggested_filename == name, 'Hent filen igen henter samme fil')
    # Mens filen laves
    pg.route('**/api/hwcalc/xlsx', lambda route: (pg.wait_for_timeout(1200), route.continue_()))
    with pg.expect_download(timeout=20000):
        pg.set_input_files('#hwFile', FILES['monthly'])
        pg.wait_for_timeout(300)
        busy = (pg.inner_text('#hwZoneT'), pg.inner_text('#hwZoneS'), pg.get_attribute('#hwZone', 'aria-disabled'),
                pg.get_attribute('#hwZone', 'aria-busy'), pg.inner_text('#hwMsg'), pg.locator('#hwAgain').count())
        check(busy[:4] == ('Laver beregningsarket …', 'hwcalc_291_monthly.xlsx', 'true', 'true')
              and 'Laver beregningsarket ud fra hwcalc_291_monthly.xlsx …' in busy[4] and busy[5] == 0,
              f'Mens filen laves: tekst, filnavn, aria-disabled/aria-busy, "Hent filen igen" væk ({busy})')
        opened = []
        pg.once('filechooser', lambda f: opened.append(f))
        pg.focus('#hwZone'); pg.keyboard.press('Enter'); pg.wait_for_timeout(200)
        check(not opened, 'Mens filen laves: Enter åbner ikke filvælgeren')
    pg.unroute('**/api/hwcalc/xlsx')
    pg.wait_for_selector('#hwMsg .crm-note--warn', timeout=10000)
    w = pg.inner_text('#hwMsg .crm-note--warn')
    check(w.startswith('1 linje kan ikke beregnes.') and 'Den har en anden prisenhed end Annual.' in w and '5 linjer' in pg.inner_text('#hwMsg .crm-note--ok'),
          f'Advarsel i ental under den grønne besked ({w[:60]}…)')
    with pg.expect_download(timeout=20000):
        pg.set_input_files('#hwFile', FILES['monthly3'])
    pg.wait_for_selector('#hwMsg .crm-note--warn', timeout=10000)
    check(pg.inner_text('#hwMsg .crm-note--warn').startswith('3 linjer kan ikke beregnes. De har'), 'Advarsel i flertal')
    # Fejl
    dls = []
    pg.on('download', lambda d: dls.append(d))
    pg.set_input_files('#hwFile', FILES['nocol']); pg.wait_for_selector('#hwMsg .crm-note--err', timeout=10000)
    e1 = pg.inner_text('#hwMsg .crm-note--err')
    check(e1.startswith('Filen mangler kolonnen "Unit List Price".') and 'Hent filen fra Cisco igen' in e1
          and pg.get_attribute('#hwMsg .crm-note--err', 'role') == 'alert' and pg.locator('#hwAgain').count() == 0,
          f'Manglende kolonne: fejlbesked med kolonnens navn (role=alert), ingen "Hent filen igen" ({e1[:50]}…)')
    pg.set_input_files('#hwFile', FILES['csv']); pg.wait_for_timeout(500)
    check(pg.inner_text('#hwMsg .crm-note--err').startswith('Filen kan ikke bruges.'), 'CSV: "Filen kan ikke bruges."')
    pg.wait_for_timeout(500)
    check(not dls, 'Ingen fil hentes ved fejl')
    # Min menu og Hjælp
    pg.click('#crmHelpBtn'); pg.wait_for_selector('#crmHelpDlg[open]')
    check('Beregning HW Support' in pg.inner_text('#crmHelpDlg') and pg.locator('#crmHelpDlg [data-help-go="#hwcalcPanel"]').count() == 1,
          'Hjælp (?) har linjen Beregning HW Support med "Gå til"')
    pg.keyboard.press('Escape')
    st, js = call('GET', '/api/me', profile=EA)
    check(call('POST', '/api/me/menu', {'hidden': ['hwcalcPanel']}, EA)[0] == 200, 'Min menu: punktet kan skjules (kendt nøgle)')
    crm_login.use(pg, EA, B + '/#homePanel'); pg.reload(); pg.wait_for_timeout(1500)   # kun et skift af # genindlæser ikke siden
    check(not pg.is_visible(ITEM) and pg.locator(ITEM).count() == 1, 'Skjult i Min menu: punktet vises ikke')
    call('POST', '/api/me/menu', {'reset': True}, EA)
    # 375 px
    pg.set_viewport_size({'width': 375, 'height': 800})
    crm_login.use(pg, EA, B + '/#homePanel'); pg.reload(); pg.wait_for_timeout(1500)
    crm_login.nav(pg, '#hwcalcPanel'); pg.wait_for_timeout(400)
    with pg.expect_download(timeout=20000):
        pg.set_input_files('#hwFile', FILES['ok'])
    pg.wait_for_selector('#hwAgain', timeout=10000)
    box, zbox = pg.locator('#hwAgain').bounding_box(), pg.locator('#hwZone').bounding_box()
    sw = pg.evaluate('document.documentElement.scrollWidth')
    check(sw <= 375, f'375 px: ingen vandret rulning ({sw})')
    check(box['height'] >= 44 and abs(box['width'] - pg.locator('#hwMsg .crm-note--ok').bounding_box()['width']) < 80 and zbox['width'] > 280,
          f'375 px: Hent filen igen fylder bredden og er mindst 44 px høj ({box["width"]:.0f}×{box["height"]:.0f})')
    pg.screenshot(path='shots/hwcalc_291_375.png', full_page=True) if os.path.isdir('shots') else None
    check(not errs, f'Ingen JavaScript-fejl ({errs[:2]})')
    # Uden adgang
    ctx2 = crm_login.browser_context(br, viewport={'width': 1400, 'height': 1000})
    ctx2.add_init_script("try{localStorage.setItem('crm_me','Erik')}catch(e){}")
    p2 = ctx2.new_page(); crm_login.use(p2, NONE, B + '/'); p2.wait_for_timeout(1500)
    check(not p2.is_visible(ITEM), 'Erik (uden adgang): punktet findes ikke i menuen')
    # Kun "se" (Bo): siden kan bruges fuldt ud – ingen "Kun visning"-note
    ctx3 = crm_login.browser_context(br, viewport={'width': 1400, 'height': 1000}, accept_downloads=True)
    ctx3.add_init_script("try{localStorage.setItem('crm_me','Bo')}catch(e){}")
    p3 = ctx3.new_page(); crm_login.use(p3, REN, B + '/'); p3.wait_for_timeout(1500)
    crm_login.nav(p3, '#hwcalcPanel'); p3.wait_for_timeout(500)
    with p3.expect_download(timeout=20000):
        p3.set_input_files('#hwFile', FILES['ok'])
    p3.wait_for_selector('#hwMsg .crm-note--ok', timeout=10000)
    check(p3.is_visible(ITEM) and p3.locator('#hwcalcPanel .crm-readonly').count() == 0,
          'Bo (Se på EA-team-tilbud): punktet vises, filen hentes, og der står ingen "Kun visning"-note')
    br.close()

print()
if fails:
    print(f'{len(fails)} FEJL'); sys.exit(1)
print('Alle tests bestået')
