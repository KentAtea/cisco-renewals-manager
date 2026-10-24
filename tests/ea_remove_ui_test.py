"""#54 (v1.40.0): fjern importerede EA-data – server og brugerflade. Kræver kørende server (python app.py) i en mappe UDEN
rigtig renewals.db (tom database). Kun syntetiske data (ea_demo.py) og opdigtede profiler (Anna = administrator, Bo = Renewal).
Kontrollerer: kun administrator; forkert valg og manglende årsag afvises før sikkerhedskopi; fejlet sikkerhedskopi stopper
alt; Indstillinger → EA-data: liste med filtype, forhåndsvisning, årsag + bekræftelse, resultat og fjernet import; forældet
forhåndsvisning (409); ændret valg mens forhåndsvisningen beregnes; EA-oversigtens tal; tastatur og 375 px.
Kør fra repo-roden: python tests/ea_remove_ui_test.py"""
import sys, os, json, sqlite3, urllib.request, urllib.parse, re, time, glob, shutil
sys.path.insert(0, os.path.abspath('.'))
import dktime, ea_demo
from playwright.sync_api import sync_playwright

B = 'http://127.0.0.1:8765'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
op = urllib.request.build_opener(urllib.request.ProxyHandler({}))
TOKEN = re.search(r"const T='([^']+)'", op.open(B + '/').read().decode()).group(1)
def call(method, path, data=None, profile='', raw=None, headers=None):
    h = {'X-CRM-Token': TOKEN, 'Content-Type': 'application/json', **(headers or {})}
    if profile: h['X-CRM-Profile'] = urllib.parse.quote(profile)
    body = raw if raw is not None else (json.dumps(data).encode() if data is not None else None)
    req = urllib.request.Request(B + path, data=body, headers=h, method=method)
    try:
        with op.open(req, timeout=120) as r: return r.status, json.loads(r.read() or b'{}')
    except urllib.error.HTTPError as e:
        t = e.read() or b'{}'
        try: return e.code, json.loads(t)
        except ValueError: return e.code, {}
ADMIN, REN = 'Anna', 'Bo'
DB = os.path.abspath('renewals.db')
if not os.path.exists(DB):
    sys.exit('Fandt ikke renewals.db i testmappen – start programmet (python app.py) fra repo-roden først.')
T = dktime.today()
def q(sql, *a):
    with sqlite3.connect(DB, timeout=30) as c: return c.execute(sql, a).fetchall()
def ea_import(blob, name, reuse=False):
    """reuse=True: genimport – tvivl om muligheder/registreringer kobles til en eksisterende post (som ea_fy27_import_test)."""
    st, p = call('POST', '/api/eaa/import/preview', profile=ADMIN, raw=blob, headers={'X-Filename': name, 'X-EA-Scope': 'real', 'Content-Type': 'application/octet-stream'})
    ch, used = {x['id']: 0 for x in p['conflicts']}, set()
    for x in p['doubts']:
        if x['kind'] == 'kunde':
            ch[x['id']] = next((c['id'] for c in x['candidates'] if c.get('same_name')), 'new')
        elif reuse:
            ids = [c['id'] for c in x['candidates'] if c['id'] == 'same' or c['id'] not in used]
            ch[x['id']] = ids[0] if ids else 'new'
            used.add(ch[x['id']])
        else:
            ch[x['id']] = 'new'
    ch['ack:columns'] = True
    st2, r = call('POST', '/api/eaa/import/confirm', {'token': p['token'], 'choices': ch}, ADMIN)
    time.sleep(1.1)
    return st, st2, r
def cust(name):
    return bool(q("SELECT 1 FROM eaa_customers WHERE scope='real' AND name=?", name))

print('0) Profiler og to EA-importer via serveren (Account Mapping og attackliste):')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
ra, rb = ea_import(ea_demo.build_mapping(T), 'EA_Account_Mapping_TEST.xlsx'), ea_import(ea_demo.build_attack(T), 'Kunde_attackliste_TEST.xlsx')
check(ra[:2] == (200, 200) and rb[:2] == (200, 200), 'Begge EA-filer er importeret')
IA, IB = ra[2]['import_id'], rb[2]['import_id']

print('1) Kun administrator, og ugyldige valg afvises før sikkerhedskopi:')
for path in ('/api/eaa/remove/list', '/api/eaa/remove/preview', '/api/eaa/remove/confirm'):
    check(call('POST', path, {'scope': 'real', 'ids': [IB]}, REN)[0] == 403 and call('POST', path, {'scope': 'real', 'ids': [IB]})[0] == 403,
          f'{path}: Bo og uden profil afvises (403)')
st, L = call('POST', '/api/eaa/remove/list', {'scope': 'real'}, ADMIN)
check(st == 200 and [i['format_label'] for i in L['imports']] == ['Kunde attackliste FY27', 'EA Account Mapping'], 'Listen viser filtype')
check(call('POST', '/api/eaa/remove/preview', {'scope': 'real', 'ids': ['1']}, ADMIN)[0] == 400, 'Ugyldige id\'er afvises (400)')
nb = len(glob.glob('backups/*.db'))
st, pv = call('POST', '/api/eaa/remove/preview', {'scope': 'real', 'ids': [IB]}, ADMIN)
check(call('POST', '/api/eaa/remove/confirm', {'scope': 'real', 'ids': [IB], 'key': pv['key'], 'reason': ''}, ADMIN)[0] == 400
      and call('POST', '/api/eaa/remove/confirm', {'scope': 'real', 'ids': [999], 'key': 'x', 'reason': 'Test'}, ADMIN)[0] == 400
      and len(glob.glob('backups/*.db')) == nb, 'Manglende årsag og ukendt import afvises – uden sikkerhedskopi')

print('2) Fejlet sikkerhedskopi stopper alt:')
before = q("SELECT COUNT(*) FROM eaa_customers")[0][0]
shutil.move('backups', 'backups_gemt'); open('backups', 'w').write('ikke en mappe')     # sikkerhedskopien kan ikke laves
try:
    st, r = call('POST', '/api/eaa/remove/confirm', {'scope': 'real', 'ids': [IB], 'key': pv['key'], 'reason': 'Test'}, ADMIN)
finally:
    os.remove('backups'); shutil.move('backups_gemt', 'backups')
check(st >= 400 and q("SELECT COUNT(*) FROM eaa_customers")[0][0] == before and not q("SELECT removed FROM eaa_imports WHERE removed<>''"),
      f'Uden sikkerhedskopi fjernes intet ({st})')

with sync_playwright() as p:
    br = p.chromium.launch(); pg = br.new_page(viewport={'width': 1440, 'height': 1000})
    errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.goto(B + '/'); pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(ADMIN)})"); pg.goto(B + '/'); pg.wait_for_timeout(1200)
    def open_remove():
        pg.click('a.nav-item[href="#settingsPanel"]'); pg.wait_for_timeout(400)
        pg.click('#settingsTabs [data-tab="data"]'); pg.wait_for_timeout(500)
        if not pg.evaluate("document.getElementById('eaaRemove').open"):
            pg.click('#eaaRemove > summary')
        pg.wait_for_timeout(900)
    active = lambda: pg.evaluate("(()=>{const a=document.activeElement;return a?(a.id||a.getAttribute('name')||a.tagName):''})()")

    print('3) Indstillinger → EA-data: vælg attacklisten, se omfanget og fjern:')
    open_remove()
    rows = pg.eval_on_selector_all('#eaaRemList tbody tr', 'b=>b.map(x=>x.innerText)')
    check(len(rows) == 2 and 'Kunde attackliste FY27' in rows[0] and 'Aktiv' in rows[0], f'To importer med filtype og status ({rows})')
    check(pg.is_disabled('#eaaRemShow'), '"Vis hvad der fjernes" kræver et valg')
    pg.check(f'#eaaRemList input[data-rem="{IB}"]'); pg.click('#eaaRemShow'); pg.wait_for_timeout(1200)
    s = pg.inner_text('#eaaRemPreview')
    check('Fjernes i alt' in s and 'Kunde_attackliste_TEST.xlsx' in s and active() == 'eaaRemSum', 'Forhåndsvisningen vises og får fokus')
    pg.click('#eaaRemPreview details:has-text("Kunder") > summary'); pg.wait_for_timeout(200)
    s = pg.inner_text('#eaaRemPreview')
    check('TESTKUNDE EPSILON A/S' in s and 'Oprettet af en anden import' in s, 'Fjernes og bevares vises pr. post med årsag')
    check('Cisco-/CCW-R-data' in s, 'Det, der aldrig røres, står i forhåndsvisningen')
    pg.click('#eaaRemForm button[type=submit]'); pg.wait_for_timeout(300)
    check(pg.locator('#eaaRemForm :invalid').count() >= 1 and cust('TESTKUNDE EPSILON A/S'), 'Uden årsag og bekræftelse sker intet')
    nb = len(glob.glob('backups/*.db'))
    pg.fill('#eaaRemForm input[name=reason]', 'Testdata erstattes af rigtige filer'); pg.check('#eaaRemForm input[name=ack]')
    pg.click('#eaaRemForm button[type=submit]'); pg.wait_for_timeout(2000)
    m = pg.inner_text('#eaaRemMsg')
    check('Fjernet:' in m and 'Bevaret:' in m and not cust('TESTKUNDE EPSILON A/S') and cust('TESTKUNDE ALFA A/S'), f'Resultatet vises; kun B\'s egne poster er fjernet ({m[:120]})')
    check(len(glob.glob('backups/*.db')) == nb + 1, 'Der er lavet en sikkerhedskopi før fjernelsen')
    rows = pg.eval_on_selector_all('#eaaRemList tbody tr', 'b=>b.map(x=>x.innerText)')
    check('Fjernet' in rows[0] and 'Anna' in rows[0] and 'Testdata erstattes' in rows[0] and pg.locator(f'#eaaRemList input[data-rem="{IB}"]').count() == 0,
          'Importen står som fjernet med person og årsag og kan ikke vælges igen')
    lg = q("SELECT actor,reason FROM activity_log WHERE action='ea_import_removed'")
    check(lg == [(ADMIN, 'Testdata erstattes af rigtige filer')], 'Hændelse i aktivitetsloggen med aktør fra serveren')

    print('4) Forældet forhåndsvisning (409) og ændret valg undervejs:')
    pg.check(f'#eaaRemList input[data-rem="{IA}"]'); pg.click('#eaaRemShow'); pg.wait_for_timeout(1200)
    alfa = q("SELECT id FROM eaa_customers WHERE name='TESTKUNDE ALFA A/S'")[0][0]
    check(call('POST', '/api/eaa/activity', {'customer_id': alfa, 'kind': 'note', 'text': 'Note imens', 'scope': 'real'}, ADMIN)[0] == 200, 'En kollega skriver en note imens')
    pg.fill('#eaaRemForm input[name=reason]', 'Test'); pg.check('#eaaRemForm input[name=ack]'); pg.click('#eaaRemForm button[type=submit]'); pg.wait_for_timeout(1500)
    check('ændret siden forhåndsvisningen' in pg.inner_text('#eaaRemMsg') and pg.locator('#eaaRemForm').count() == 0 and cust('TESTKUNDE ALFA A/S'),
          'Forældet forhåndsvisning: besked, intet fjernet, vis igen')
    held = []
    pg.route('**/api/eaa/remove/preview', lambda route: held.append(route))
    pg.click('#eaaRemShow'); pg.wait_for_timeout(300)
    pg.uncheck(f'#eaaRemList input[data-rem="{IA}"]'); held[0].continue_(); pg.wait_for_timeout(800)
    pg.unroute('**/api/eaa/remove/preview')
    check(pg.locator('#eaaRemSum').count() == 0 and pg.is_disabled('#eaaRemShow'), 'Et svar for et ændret valg vises ikke')

    print('5) Fjern resten – noten bevarer kunden; EA-oversigten følger med:')
    pg.check(f'#eaaRemList input[data-rem="{IA}"]'); pg.click('#eaaRemShow'); pg.wait_for_timeout(1200)
    pg.click('#eaaRemPreview details:has-text("Kunder") > summary'); pg.wait_for_timeout(200)
    check('Har noter eller opgaver' in pg.inner_text('#eaaRemPreview'), 'Kunden med noten bevares med årsag')
    pg.fill('#eaaRemForm input[name=reason]', 'Alt testdata ud'); pg.check('#eaaRemForm input[name=ack]'); pg.click('#eaaRemForm button[type=submit]'); pg.wait_for_timeout(2000)
    n_left = q("SELECT COUNT(*) FROM eaa_customers WHERE scope='real'")[0][0]
    check(cust('TESTKUNDE ALFA A/S') and n_left >= 1 and q("SELECT COUNT(*) FROM eaa_activities WHERE scope='real'")[0][0] == 1, f'Kun bevarede kunder er tilbage ({n_left}); noten består')
    pg.click('.sidebar a[href="#eaaPanel"]'); pg.wait_for_timeout(1500)
    card = pg.evaluate("(()=>{const b=[...document.querySelectorAll('#eaaPanel b,#eaaPanel strong')].find(x=>x.closest('[data-card=\"customers\"]'));return b?b.textContent.trim():''})()")
    st, cards = call('GET', '/api/eaa/cards?scope=real&me=', profile=ADMIN)
    check(cards['cards'][0]['count'] == n_left and (card == '' or card == str(n_left)), f'EA-forsidens kundetal = tilbageværende kunder ({cards["cards"][0]["count"]}, {card!r})')

    print('6) Genimport og smal skærm (375 px):')
    r3 = ea_import(ea_demo.build_attack(T), 'Kunde_attackliste_TEST.xlsx')
    check(r3[:2] == (200, 200) and cust('TESTKUNDE EPSILON A/S'), 'Samme fil kan importeres igen')
    pg.set_viewport_size({'width': 375, 'height': 800}); pg.wait_for_timeout(300)
    open_remove()
    pg.check(f'#eaaRemList input[data-rem="{r3[2]["import_id"]}"]'); pg.click('#eaaRemShow'); pg.wait_for_timeout(1200)
    # Kun denne blok måles: QS-blokken på samme fane er bredere end 375 px fra før (#54 ændrer den ikke – nævnt i PR'en)
    w = pg.evaluate("(()=>{const e=document.getElementById('eaaRemove'),r=e.getBoundingClientRect();return [e.scrollWidth,e.clientWidth,Math.round(r.right),innerWidth]})()")
    check(w[0] <= w[1] + 1 and w[2] <= w[3], f'Fjern-blokken har ingen vandret rulning og holder sig inden for skærmen ({w})')
    os.makedirs('shots', exist_ok=True); pg.locator('#eaaRemove').screenshot(path='shots/ea_remove_375.png')
    print('7) Alt bevares – importen kan stadig markeres som fjernet (review AFL-106-2 fund 2):')
    pg.set_viewport_size({'width': 1440, 'height': 1000}); pg.wait_for_timeout(300)
    m1, m2 = ea_import(ea_demo.build_mapping(T), 'M1.xlsx', reuse=True), ea_import(ea_demo.build_mapping(T), 'M2.xlsx', reuse=True)
    api_pv = call('POST', '/api/eaa/remove/preview', {'scope': 'real', 'ids': [m1[2]['import_id']]}, ADMIN)[1]
    check(api_pv['total_remove'] == 0, f'Serveren: M1 er helt genleveret af M2 – intet kan fjernes sikkert ({api_pv["total_remove"]}: '
          + str([(t['table'], t['remove_examples'][:2]) for t in api_pv['tables'] if t['remove']]) + ')')
    eat = ('eaa_customers', 'eaa_agreements', 'eaa_opps', 'eaa_mapregs', 'eaa_umbrella', 'eaa_raw', 'eaa_activities')
    snap = lambda: {t: q(f"SELECT COUNT(*) FROM {t} WHERE scope='real'")[0][0] for t in eat}
    before = snap()
    open_remove()
    for cb in pg.locator('#eaaRemList input[data-rem]:checked').all():   # markeringen fra afsnit 6 (attacklisten) fjernes
        cb.uncheck()
    pg.check(f'#eaaRemList input[data-rem="{m1[2]["import_id"]}"]'); pg.click('#eaaRemShow'); pg.wait_for_timeout(1200)
    s = pg.inner_text('#eaaRemPreview')
    check('Ingen poster kan fjernes sikkert' in s and pg.inner_text('#eaaRemForm button[type=submit]') == 'Markér som fjernet',
          'Forhåndsvisningen siger, at alt bevares, og tilbyder "Markér som fjernet"')
    pg.fill('#eaaRemForm input[name=reason]', 'Første testimport erstattet'); pg.check('#eaaRemForm input[name=ack]')
    pg.click('#eaaRemForm button[type=submit]'); pg.wait_for_timeout(2000)
    st = {r[0]: r[1] for r in q("SELECT id,removed FROM eaa_imports WHERE scope='real'")}
    check(st[m1[2]['import_id']] and not st[m2[2]['import_id']] and snap() == before,
          f'M1 er markeret som fjernet, M2 er aktiv, og alle data er uændrede ({before} → {snap()})')

    check(not errs, f'Ingen JavaScript-fejl ({errs[:3]})')
    br.close()
print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
