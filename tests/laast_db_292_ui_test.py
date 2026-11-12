"""#292: CCW-R-forhåndsvisningen gennem programmet – serveren og brugerfladen. Kræver kørende server (python app.py) i en mappe
UDEN rigtig renewals.db (tom database). Kun opdigtede data (TESTKUNDE …, Anna = administrator).
Kør fra repo-roden: python tests/laast_db_292_ui_test.py [antal linjer i den store testfil, standard 8000]

 1) to samtidige forhåndsvisninger: den anden afvises med en dansk besked (409), den første bliver færdig
 2) gem af status (og kolonnevalg) under en forhåndsvisning lykkes hurtigt
 3) en annulleret forhåndsvisning (forbindelsen lukkes) stopper på serveren, mellemlageret ryddes, og en ny kan starte med det samme
    (og en forhåndsvisning, der er annulleret, kan ikke importeres bagefter – review AFL-306-2)
 4) en låst database giver en dansk besked (503) – aldrig "database is locked"
 5) brugerfladen: ny fil i samme fane afbryder den første (ingen fejl, den nye vises), og beskeden ved en anden forhåndsvisning
"""
import crm_login
import sys, os, io, json, re, time, sqlite3, threading, http.client, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter

B = 'http://127.0.0.1:8765'
N = int(sys.argv[1]) if len(sys.argv) > 1 else 8000
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
BUSY = 'En anden forhåndsvisning af en CCW-R-fil er i gang'
DB_BUSY = 'Programmet er optaget af en anden handling, der gemmer i databasen'

HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
KEY = {'Product /Offer Name', 'Subscription ID/Contract Number', 'Status', 'End Date', 'Start Date', 'PAK/Serial Number', 'Instance Number',
       'Service SKU', 'Service Level/Offer Type', 'End Customer ID', 'End Customer GU', 'End Customer Name', 'Item Type', 'Major/Minor', 'Quantity',
       'Renewed From Instance', 'Renewed To Instance', 'Potential Takeover', 'Parent Instance Number', 'Parent Serial Number', 'Line Cancelled'}
FILL = [h for h in HDR if h not in KEY and 'Date' not in h]
def line(i, cust='TESTKUNDE SIGMA'):
    d = {h: 'TESTVÆRDI %d' % (i % 997) for h in FILL}
    d.update({'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': str(92_000_000 + i // 40), 'Status': 'ACTIVE',
              'End Date': '15-Jun-2027', 'Start Date': '16-Jun-2026', 'PAK/Serial Number': 'FOCS%08d' % i, 'Instance Number': str(20_000_000 + i),
              'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': str(2000 + i % 300),
              'End Customer GU': str(600 + i % 50), 'End Customer Name': '%s %d A/S' % (cust, i % 300), 'Item Type': 'CHASSIS',
              'Major/Minor': 'Major', 'Quantity': '1'})
    return d
def xlsx(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True, 'constant_memory': False}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', '20-Oct-2026']); ws.write_row(4, 0, HDR)
    for n, r in enumerate(rows): ws.write_row(5 + n, 0, [r.get(h, '') for h in HDR])
    wb.close(); return b.getvalue()
def db(sql, *a):
    with sqlite3.connect('renewals.db', timeout=30) as c: return c.execute(sql, a).fetchall()
def staged(): return db('SELECT COUNT(*) FROM ccwr_stage')[0][0]
def wait_staged(n=1, timeout=60, pg=None):
    # pg: i brugerfladedelen skal Playwright have lov at arbejde imens (testens login-cookie lægges på kaldet i Playwright)
    end = time.time() + timeout
    while time.time() < end:
        if staged() >= n: return True
        pg.wait_for_timeout(50) if pg else time.sleep(0.05)
    return False
def wait_empty(timeout=15):
    end = time.time() + timeout
    while time.time() < end:
        if staged() == 0: return True
        time.sleep(0.05)
    return False

def stopped_log():
    # programmets systemlog: én linje pr. forhåndsvisning, der er stoppet, fordi browseren ikke længere venter
    try: return open('renewals-system.log', encoding='utf-8', errors='replace').read().count('CCW-R-forhåndsvisning stoppet')
    except OSError: return 0
def call(method, path, data=None, body=None, headers=None):
    st, js, _, _ = crm_login.raw(method, path, data, sid=crm_login.sid(), headers=headers, body=body)
    return st, js
def preview(blob, name):
    return call('POST', '/api/ccwr/preview', body=blob, headers={'X-Filename': urllib.parse.quote(name), 'Content-Type': 'application/octet-stream'})

class Bg(threading.Thread):
    def __init__(self, blob, name):
        super().__init__(daemon=True); self.blob, self.name = blob, name; self.res = None
    def run(self): self.res = preview(self.blob, self.name)

BIG = xlsx(line(i) for i in range(N))
print(f'     testfil: {N} linjer, {len(BIG) / 1e6:.1f} MB')

print('0) Opdigtede data: én lille CCW-R-eksport og et overblik med linjer:')
st, pv = preview(xlsx(line(i, 'TESTKUNDE OMEGA') for i in range(5)), 'lille.xlsx')
st2, cf = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'lille.xlsx', 'force_category': 'service'})
check(st == 200 and st2 == 200 and cf.get('rows') == 5, f'Lille eksport indlæst ({st}/{st2})')
st, ov = call('GET', '/api/renewal?' + urllib.parse.urlencode({'q': 'TESTKUNDE OMEGA'}))
rows = ov.get('rows') or []
check(st == 200 and len(rows) == 5, f'Overblikket har de 5 linjer ({st})')
build = ov.get('build')

# ------------------------------------------------------------------ 1) to samtidige
print('1) To samtidige forhåndsvisninger:')
A = Bg(BIG, 'stor_a.xlsx'); t0 = time.time(); A.start()
check(wait_staged(1000), 'Den første er i gang (skriver i mellemlageret)')
t = time.time(); st, js = preview(BIG, 'stor_b.xlsx'); tb = time.time() - t
check(st == 409 and js.get('busy') and str(js.get('error', '')).startswith(BUSY) and 'locked' not in json.dumps(js),
      f'Den anden afvises med en dansk besked ({st}): "{js.get("error")}"')
check(tb < 5, f'Afvisningen kommer hurtigt ({tb:.1f} s – efter upload)')
A.join(); ta = time.time() - t0
check(A.res[0] == 200 and A.res[1].get('rows') == N and 'datakontrol' in A.res[1], f'Den første bliver færdig: {N} linjer ({ta:.1f} s)')
tokA = A.res[1].get('token')

# ------------------------------------------------------------------ 2) gem under forhåndsvisning
print('2) Gem af status under en forhåndsvisning:')
A = Bg(BIG, 'stor_c.xlsx'); A.start()
check(wait_staged(1000), 'Forhåndsvisningen er i gang')
times, oks = [], []
for i, val in enumerate(('Afventer kunden', 'Tilbud sendt', 'Kvalificeret')):
    t = time.time()
    st, js = call('POST', '/api/renewal/edit', {'rids': [rows[i]['rid']], 'field': 'customer_status', 'value': val, 'build': build})
    times.append(time.time() - t); oks.append(st == 200)
    if st != 200: print('     svar:', st, js)
    t = time.time(); st, js = call('POST', '/api/me/cols', {'view': 'renewal', 'cols': ['customer', 'product', 'serial', 'end', 'status']}); times.append(time.time() - t); oks.append(st == 200)
    time.sleep(0.3)
running = A.is_alive()
A.join()
check(all(oks), 'Status og kolonnevalg gemmes, mens forhåndsvisningen kører (200)')
check(running, 'Forhåndsvisningen kørte stadig, mens der blev gemt')
check(max(times) < 3, f'Længste svartid for at gemme: {max(times):.2f} s')
saved = dict(db("SELECT ident,customer_status FROM renewal_edits WHERE customer_status<>''"))
check(len(saved) >= 3 and set(saved.values()) <= {'Afventer kunden', 'Tilbud sendt', 'Kvalificeret'}, f'Statusserne er gemt ({len(saved)} linjer)')
check(A.res[0] == 200 and A.res[1].get('rows') == N, 'Forhåndsvisningen bliver færdig som normalt')
st, js = call('POST', '/api/ccwr/cancel', {'token': A.res[1].get('token')})
check(st == 200 and staged() == 0, 'Annullér rydder mellemlageret')
n_imp = db('SELECT COUNT(*) FROM ccwr_imports')[0][0]
st, js = call('POST', '/api/ccwr/confirm', {'token': A.res[1].get('token'), 'filename': 'stor_c.xlsx', 'force_category': 'service'})
check(st == 400 and 'annulleret' in str(js.get('error')) and db('SELECT COUNT(*) FROM ccwr_imports')[0][0] == n_imp,
      f'En annulleret forhåndsvisning kan ikke importeres bagefter ({st}): "{js.get("error")}" (review AFL-306-2)')

# ------------------------------------------------------------------ 3) annulleret forhåndsvisning stopper på serveren
print('3) En annulleret forhåndsvisning (browseren afbryder) stopper på serveren:')
conn = http.client.HTTPConnection('127.0.0.1', 8765, timeout=60)
conn.putrequest('POST', '/api/ccwr/preview')
for k, v in (('X-CRM-Token', crm_login.token()), ('Cookie', f'{crm_login.COOKIE}={crm_login.sid()}'), ('X-Filename', 'afbrudt.xlsx'),
             ('Content-Type', 'application/octet-stream'), ('Content-Length', str(len(BIG)))):
    conn.putheader(k, v)
conn.endheaders(); conn.send(BIG)
check(wait_staged(1000), 'Forhåndsvisningen er i gang')
n_before = staged(); logs0 = stopped_log(); t = time.time(); conn.sock.close(); conn.close()
check(wait_empty(10), f'Serveren stopper og rydder mellemlageret ({time.time() - t:.1f} s efter afbrydelsen, {n_before} linjer var skrevet)')
time.sleep(1.5)
check(staged() == 0, 'Intet skrives efter stoppet')
check(stopped_log() == logs0 + 1, 'Systemloggen viser, at forhåndsvisningen er stoppet')
t = time.time(); st, js = preview(xlsx(line(i) for i in range(50)), 'ny_efter.xlsx')
check(st == 200 and js.get('rows') == 50, f'En ny forhåndsvisning kan starte med det samme ({st}, {time.time() - t:.1f} s)')
call('POST', '/api/ccwr/cancel', {'token': js.get('token')})

# ------------------------------------------------------------------ 4) låst database
print('4) En låst database giver en dansk besked:')
lock = sqlite3.connect('renewals.db', timeout=5, isolation_level=None)
lock.execute('BEGIN IMMEDIATE')   # en anden skrivning, der holder låsen længere end programmets ventetid (30 sek.)
t = time.time()
st, js = call('POST', '/api/renewal/edit', {'rids': [rows[0]['rid']], 'field': 'comment', 'value': 'Opdigtet note', 'build': build})
tw = time.time() - t
lock.execute('ROLLBACK'); lock.close()
check(st == 503 and js.get('busy') and str(js.get('error', '')).startswith(DB_BUSY) and 'locked' not in json.dumps(js).lower(),
      f'Svar {st} efter {tw:.0f} s: "{js.get("error")}"')
st, js = call('POST', '/api/renewal/edit', {'rids': [rows[0]['rid']], 'field': 'comment', 'value': 'Opdigtet note', 'build': build})
check(st == 200, 'Når låsen er væk, lykkes det at gemme')

# ------------------------------------------------------------------ 5) brugerfladen
print('5) Brugerfladen:')
from playwright.sync_api import sync_playwright
os.makedirs('tdb', exist_ok=True)
F1, F2 = os.path.abspath('tdb/laast_292_a.xlsx'), os.path.abspath('tdb/laast_292_b.xlsx')
open(F1, 'wb').write(BIG); open(F2, 'wb').write(xlsx(line(i) for i in range(40)))
with sync_playwright() as p:
    br = p.chromium.launch(); pg = crm_login.browser_page(br, viewport={'width': 1400, 'height': 1000})
    errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.goto(B); pg.evaluate("localStorage.setItem('crm_me','Anna')"); pg.reload(); pg.wait_for_timeout(1300)
    pg.click('a.nav-item[href="#settingsPanel"]'); pg.click('#settingsTabs [data-tab="data"]'); pg.wait_for_timeout(400)
    logs0 = stopped_log()
    pg.set_input_files('#ccwrFile', F1)
    ok = wait_staged(1000, pg=pg)
    check(ok, 'Første fil: forhåndsvisningen er i gang' + ('' if ok else f' – status: "{pg.inner_text("#ccwrStatus")}", {staged()} linjer'))
    pg.set_input_files('#ccwrFile', F2)   # ny fil i samme fane, mens den første kører
    pg.wait_for_selector('#ccwrConfirm', timeout=60000)
    stt = pg.inner_text('#ccwrStatus')
    check('laast_292_b.xlsx' in stt and 'Fejl' not in stt, f'Den nye fil vises: "{stt}"')
    check('40 linjer fundet' in pg.inner_text('#ccwrPreview'), 'Forhåndsvisningen er den nye fils (40 linjer)')
    tok = db('SELECT DISTINCT token FROM ccwr_stage')
    check(len(tok) == 1 and staged() == 40 and stopped_log() == logs0 + 1, f'Serveren har stoppet den første og har kun den nye i mellemlageret ({staged()} linjer)')
    wait_txt = pg.evaluate("(document.querySelector('.crm-wait,[data-crm-wait],#crmWait')||{}).textContent||''")
    check('Ingen forbindelse' not in wait_txt and 'Ingen forbindelse' not in pg.inner_text('body'), 'Ingen fejlbesked om manglende forbindelse ved afbrydelsen')
    # Importér slår Annullér fra med det samme (review AFL-306-2)
    dis = pg.evaluate("(()=>{document.getElementById('ccwrConfirm').click();return document.getElementById('ccwrCancel').disabled})()")
    check(dis, 'Når Importér er trykket, kan Annullér ikke bruges')
    pg.wait_for_function("document.getElementById('ccwrStatus').textContent.startsWith('Importeret')", timeout=30000)
    check(staged() == 0, 'Importen er gennemført, og mellemlageret er tomt')
    # en anden forhåndsvisning (fx en kollega eller en anden fane) er i gang
    A = Bg(BIG, 'anden_fane.xlsx'); A.start(); wait_staged(1000, pg=pg)
    pg.set_input_files('#ccwrFile', F2)
    pg.wait_for_function("document.getElementById('ccwrStatus').textContent.startsWith('Fejl')", timeout=30000)
    stt = pg.inner_text('#ccwrStatus')
    check(BUSY in stt and 'locked' not in stt, f'Beskeden i brugerfladen: "{stt}"')
    while A.is_alive(): pg.wait_for_timeout(100)
    check(A.res[0] == 200, 'Den anden forhåndsvisning blev færdig uforstyrret')
    call('POST', '/api/ccwr/cancel', {'token': A.res[1].get('token')})
    pg.set_viewport_size({'width': 375, 'height': 800}); pg.wait_for_timeout(300)
    w = pg.evaluate("document.getElementById('ccwrStatus').getBoundingClientRect().right<=window.innerWidth+1")
    check(w, 'Beskeden står inden for skærmen ved 375 px')
    check(not errs, 'Ingen JavaScript-fejl' + (f': {errs[:2]}' if errs else ''))
    br.close()

print()
print('ALLE TESTS BESTÅET' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
