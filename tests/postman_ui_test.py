"""v1.25.1 (#24/#26) · v1.36.1 (#102): toplinje (klokke og profilbillede, "TESTSIMULERING – ikke login"), Min profil (kun eget
billede – serveren bruger den valgte profils ID), Ugens postmand til højre på Min side (responsivt), deltagelse sat på
brugerprofilen (administrator, før/efter for de kommende uger), rækkefølge med træk ELLER knapper (samme resultat), 8 uger
før → efter, Gem/Annullér, 409 ved forældet kladde, +/− folder kun indstillingerne, dagens joke. Kræver kørende server
(python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede personer (Anna = administrator, Bo =
Renewal, Carl = EA). Kør fra repo-roden: python tests/postman_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import sys, os, json, struct, zlib, sqlite3, urllib.request, urllib.parse, re
sys.path.insert(0, os.path.abspath('.'))
import dktime
from playwright.sync_api import sync_playwright

B = 'http://127.0.0.1:8765'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
op = crm_login.opener()
TOKEN = re.search(r"const T='([^']+)'", op.open(B + '/').read().decode()).group(1)
def call(method, path, data=None, profile=''):
    h = {'X-CRM-Token': TOKEN}
    if profile: h['X-CRM-Profile'] = urllib.parse.quote(profile)
    req = urllib.request.Request(B + path, data=json.dumps(data).encode() if data is not None else None, headers=h, method=method)
    try:
        with op.open(req, timeout=60) as r: return r.status, json.loads(r.read())
    except urllib.error.HTTPError as e: return e.code, json.loads(e.read() or b'{}')
def raw(path):
    try:
        with op.open(urllib.request.Request(B + path), timeout=30) as r: return r.status, r.headers.get('Content-Type'), r.read()
    except urllib.error.HTTPError as e: return e.code, '', b''
os.makedirs('tdb', exist_ok=True)
def png(w, h, g=140):
    raw_ = b''.join(b'\x00' + bytes((40, g + (y % 60), 60)) * w for y in range(h))
    ch = lambda t, d: struct.pack('>I', len(d)) + t + d + struct.pack('>I', zlib.crc32(t + d) & 0xffffffff)
    return b'\x89PNG\r\n\x1a\n' + ch(b'IHDR', struct.pack('>IIBBBBB', w, h, 8, 2, 0, 0, 0)) + ch(b'IDAT', zlib.compress(raw_)) + ch(b'IEND', b'')
PIC = os.path.abspath('tdb/test_portraet.png'); open(PIC, 'wb').write(png(600, 600))
MON = dktime.monday(dktime.today()); WEEK = dktime.today().isocalendar()[1]
ADMIN, REN, EA = 'Anna', 'Bo', 'Carl'
def pm(): return call('GET', '/api/postman/config', profile=ADMIN)[1]

with sync_playwright() as p:
    b = p.chromium.launch(); pg = crm_login.browser_page(b, viewport={'width': 1500, 'height': 1000})
    errs, dialogs = [], []; pg.on('pageerror', lambda e: errs.append(str(e))); pg.on('dialog', lambda d: (dialogs.append(d.message), d.accept()))
    def use(profile):
        pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(profile)});localStorage.setItem('crm_show_collection_modules','1')")
        pg.reload(); pg.wait_for_timeout(1300)
    def home(): pg.click('a.nav-item[href="#homePanel"]'); pg.wait_for_timeout(1500)
    def users_tab(): pg.click('a.nav-item[href="#settingsPanel"]'); pg.click('#settingsTabs [data-tab="brugere"]'); pg.wait_for_timeout(1300)
    pg.goto(B); use('')
    emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}

    print('1) Før opsætning:')
    home()
    check(pg.is_visible('#crmPostman') and 'Ingen postmand valgt' in pg.inner_text('#crmPostman'), 'Min side: ingen postmand valgt endnu (regel 7)')
    check(pg.locator('header #crmBell').count() == 1 and pg.locator('#homePanel #crmBell').count() == 0, 'Klokken står i toplinjen (ikke længere på Min side)')

    print('2) Rettigheder på serveren:')
    call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
    call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
    call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'reset': True}, ADMIN)
    st, r = call('POST', '/api/postman/save', {'participant': emps[REN], 'on': True, 'rev': pm()['rev']}, REN)
    check(st == 403 and r.get('forbidden'), 'En almindelig profil kan ikke ændre deltagelse eller rækkefølge (403)')
    st, r = call('POST', '/api/postman/photo', {'id': emps[ADMIN], 'remove': True}, EA)
    check(st == 403, 'En almindelig profil kan ikke ændre andres billeder (403)')
    st = crm_login.raw('POST', '/api/me/photo', {'id': emps[ADMIN], 'remove': True})[0]
    check(st == 401, 'Uden login kan man ikke ændre et billede')   # #183
    check(call('GET', '/api/postman/config', profile=EA)[0] == 403, 'Opsætningen kan kun ses af administratoren')

    print('3) Toplinje og Min profil – kun eget billede:')
    use(REN)
    bar = pg.inner_text('#crmProfileBar')
    check('Bo (BOHE)' in bar and 'Log ud' in bar and 'TESTSIMULERING' not in bar, '#183: toplinjen viser den indloggede og Log ud')
    check(pg.locator('#crmAvatar img').count() == 0 and pg.inner_text('#crmAvatar').strip() == 'B', 'Uden billede viser profilknappen initialer')
    pg.click('#crmAvatar'); pg.wait_for_timeout(700)
    check(pg.is_visible('#crmMyProfile') and pg.locator('#settingsTabs [data-tab="profil"][aria-selected="true"]').count() == 1, 'Klik på profilbilledet åbner Min profil')
    pg.set_input_files('#mpPhoto', PIC); pg.wait_for_timeout(1800)
    st, ct, img = raw(f"/api/photo/{emps[REN]}")
    check(st == 200 and ct == 'image/jpeg' and len(img) < 120_000 and raw(f"/api/photo/{emps[ADMIN]}")[0] == 404, f'Eget billede gemt (lille JPEG) – kun for Bo ({st}, {len(img) // 1024} kB)')
    check(pg.locator('#crmAvatar img').count() == 1 and pg.evaluate("document.querySelector('#crmAvatar img').naturalWidth>0"), 'Profilknappen i toplinjen viser billedet')
    st, r = call('POST', '/api/me/photo', {'id': emps[ADMIN], 'remove': True}, REN)
    check(st == 200 and r['id'] == emps[REN] and raw(f"/api/photo/{emps[REN]}")[0] == 404, 'Et andet ID fra browseren ignoreres: /api/me/photo rammer altid profilens eget billede')
    pg.set_input_files('#mpPhoto', PIC); pg.wait_for_timeout(1500)
    ev = call('GET', f'/api/activity/log?entity_type=user&entity_key={emps[REN]}&limit=20', profile=ADMIN)[1].get('rows', [])
    check(sum(1 for x in ev if x.get('action') == 'employee_photo') >= 3, 'Billedskift står i aktivitetsloggen')

    print('4) Deltagelse sættes på brugerprofilen (administrator) – gælder fra næste mandag:')
    use(ADMIN); users_tab()
    pg.click(f'[data-uid="{emps[ADMIN]}"]'); pg.wait_for_timeout(800)
    pg.check('#uaPostman'); pg.wait_for_timeout(800)
    d = pg.inner_text('dialog.ua-dlg')
    check('fra næste mandag' in d and 'Efter' in d, 'Bekræftelse viser de kommende uger før og efter')
    pg.click('dialog.ua-dlg [data-v=""]'); pg.wait_for_timeout(500)
    check(pm()['order'] == [] and not pg.is_checked('#uaPostman'), 'Annullér: intet gemt')
    pg.check('#uaPostman'); pg.wait_for_timeout(800); pg.click('dialog.ua-dlg [data-v="ok"]'); pg.wait_for_timeout(1500)
    check(pm()['order'] == [emps[ADMIN]], 'Gem: Anna deltager')
    for n in (REN, EA):
        call('POST', '/api/postman/save', {'participant': emps[n], 'on': True, 'rev': pm()['rev']}, ADMIN)
    c0 = pm()
    check(c0['order'] == [emps[ADMIN], emps[REN], emps[EA]] and c0['schedule'][0]['name'] == '' and c0['schedule'][1]['name'] == ADMIN,
          f"Nye deltagere nederst; denne uge uændret (ingen), Anna fra næste mandag ({[w['name'] for w in c0['schedule'][:3]]})")
    with sqlite3.connect('renewals.db') as c:   # testopsætning: som om rotationen var sat op i en tidligere uge – Anna har denne uge
        c.execute("INSERT INTO postman_settings(key,value) VALUES('pin_week',?) ON CONFLICT(key) DO UPDATE SET value=excluded.value", (MON.isoformat(),))
        c.execute("INSERT INTO postman_settings(key,value) VALUES('pin_id',?) ON CONFLICT(key) DO UPDATE SET value=excluded.value", (str(emps[ADMIN]),))
        c.execute("INSERT INTO postman_settings(key,value) VALUES('anchor',?) ON CONFLICT(key) DO UPDATE SET value=excluded.value", (MON.isoformat(),))

    print('5) Rækkefølge: knapper og træk giver samme resultat – 8 uger før → efter, Gem/Annullér:')
    use(ADMIN); users_tab()
    check(pg.locator('#pmList .pm-row').count() == 3 and 'Denne uge' in pg.inner_text('#crmPostmanCfg'), 'Deltagerne vises i rækkefølge')
    pg.click('[data-pm-down="0"]'); pg.wait_for_timeout(900)
    by_btn = pg.evaluate("[...document.querySelectorAll('#pmList .pm-row')].map(x=>+x.dataset.pmId)")
    t = pg.inner_text('#pmDirty')
    check(by_btn == [emps[REN], emps[ADMIN], emps[EA]] and 'Efter Gem' in t and pg.locator('#pmDirty .pm-weeks tbody tr').count() == 8, 'Knappen ↓: ny rækkefølge og 8 uger før/efter')
    rows = pg.eval_on_selector_all('#pmDirty .pm-weeks tbody tr', 'r=>r.map(x=>x.innerText)')
    check(ADMIN in rows[0].split('\t')[2] and ADMIN in rows[0].split('\t')[3], 'Denne uges postmand er den samme før og efter (regel 2)')
    pg.click('#pmCancel'); pg.wait_for_timeout(500)
    check(pm()['order'] == [emps[ADMIN], emps[REN], emps[EA]] and pg.locator('#pmDirty').count() == 0, 'Annullér: intet ændret')
    pg.drag_and_drop(f'#pmList .pm-row[data-pm-id="{emps[REN]}"]', f'#pmList .pm-row[data-pm-id="{emps[ADMIN]}"]'); pg.wait_for_timeout(900)
    by_drag = pg.evaluate("[...document.querySelectorAll('#pmList .pm-row')].map(x=>+x.dataset.pmId)")
    check(by_drag == by_btn, f'Træk-og-slip giver samme rækkefølge som knapperne ({by_drag})')
    rev0 = pm()['rev']
    call('POST', '/api/postman/save', {'order': [emps[EA], emps[ADMIN], emps[REN]], 'rev': rev0}, ADMIN)   # en anden gemmer imens
    pg.click('#pmSave'); pg.wait_for_timeout(1500)
    check('ændret af en anden' in pg.inner_text('#crmPostmanMsg') and pm()['order'] == [emps[EA], emps[ADMIN], emps[REN]], 'Forældet kladde: Gem afvises (409) – intet overskrives')
    pg.click(f'[data-pm-down="0"]'); pg.wait_for_timeout(900); pg.click('#pmSave'); pg.wait_for_timeout(1500)
    c1 = pm()
    check(c1['order'] == [emps[ADMIN], emps[EA], emps[REN]] and c1['schedule'][0]['name'] == ADMIN and 'næste mandag' in pg.inner_text('#crmPostmanMsg'),
          f"Gemt: gælder fra næste mandag, Anna har stadig denne uge ({[w['name'] for w in c1['schedule'][:3]]})")
    ev = call('GET', '/api/activity/log?entity_type=postman&entity_key=rotation&limit=20', profile=ADMIN)[1].get('rows', [])
    check(len([x for x in ev if x.get('action') == 'postman_changed']) >= 5, 'Hver gemning står i aktivitetsloggen')

    print('6) +/− folder kun indstillingerne:')
    pg.click('#pmFold'); pg.wait_for_timeout(300)
    check(pg.locator('#pmList').count() == 0 and 'foldet sammen' in pg.inner_text('#crmPostmanCfg') and ADMIN in pg.inner_text('#crmPostmanCfg'), '−: listen skjules, denne uges postmand vises stadig')
    home()
    check(pg.is_visible('#crmPostman') and ADMIN in pg.inner_text('#crmPostman'), 'Kortet på Min side vises fortsat')
    users_tab(); pg.click('#pmFold'); pg.wait_for_timeout(300)
    check(pg.locator('#pmList').count() == 1, '+: indstillingerne vises igen')

    print('7) Kortet står til højre – responsivt:')
    use(REN); home()
    box, head, title = (pg.locator(s).bounding_box() for s in ('#crmPostman', '#homePanel .home-head', '#homeHello'))
    check(box['x'] > title['x'] + title['width'] and abs((box['x'] + box['width']) - (head['x'] + head['width'])) < 4, 'Bred skærm: kortet står til højre i Min side-hovedet')
    box_txt = pg.inner_text('#crmPostman')
    check(f'uge {WEEK}' in box_txt.lower() and ADMIN in box_txt and f'Næste uge: {EA}' in box_txt, 'Kortet: uge, navn og næste uge')
    pg.set_viewport_size({'width': 375, 'height': 800}); pg.wait_for_timeout(500)
    over = pg.evaluate('document.documentElement.scrollWidth>window.innerWidth+1')
    bx = pg.locator('#crmPostman').bounding_box()
    check(not over and bx['width'] > 300, f'375 px: kortet fylder bredden uden vandret rulning ({int(bx["width"])} px)')
    # #190 stil B: klokken står i det mørke bånd; profilbilledet står i skuffens fod (Menu)
    bell = pg.is_visible('#crmBell'); pg.click('#crmMenuBtn'); pg.wait_for_timeout(400)
    check(bell and pg.is_visible('#crmAvatar'), '375 px: klokke og profilbillede kan stadig nås (profilbilledet via Menu)')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(300)
    pg.set_viewport_size({'width': 1500, 'height': 1000}); pg.wait_for_timeout(300)

    print('8) Profilskift: billede og klokke følger profilen; EA og dagens joke:')
    use(EA); home()
    check(pg.locator('#crmAvatar img').count() == 0 and 'Carl' in pg.get_attribute('#crmAvatar', 'title'), 'Profilskift: profilknappen følger den valgte profil (Carl uden billede)')
    check(pg.get_attribute('#crmBell', 'aria-label').startswith('Notifikationer'), 'Klokken er i toplinjen for alle profiler')
    check(not pg.is_visible('#crmPostman') and pg.is_visible('#crmEaHome'), "Ugens postmand vises ikke på EA's Min side (ejerens beslutning 21-10-2026)")
    joke = call('GET', '/api/joke')[1]['joke']
    check(pg.is_visible('#crmEaJoke') and joke in pg.inner_text('#crmEaJoke'), "EA's Min side viser dagens joke")
    check(not errs, f'Ingen JS-fejl ({errs[:2]})')
    b.close()

print('RESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
