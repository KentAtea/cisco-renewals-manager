"""v1.25.1 (issue #24 og #26): Ugens postmand og dagens joke i brugerfladen. Kræver kørende server (python app.py) i en mappe
uden rigtig renewals.db (tom database). Kun opdigtede personer (Anna = administrator, Bo = Renewal, Carl = EA).
Kør fra repo-roden: python tests/postman_ui_test.py"""
import sys, os, json, struct, zlib, datetime, urllib.request, urllib.parse, re
sys.path.insert(0, os.path.abspath('.'))
import dktime
from playwright.sync_api import sync_playwright

B = 'http://127.0.0.1:8765'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
op = urllib.request.build_opener(urllib.request.ProxyHandler({}))
TOKEN = re.search(r"const T='([^']+)'", op.open(B + '/').read().decode()).group(1)
def call(method, path, data=None, profile=''):
    h = {'X-CRM-Token': TOKEN}
    if profile: h['X-CRM-Profile'] = urllib.parse.quote(profile)
    req = urllib.request.Request(B + path, data=json.dumps(data).encode() if data is not None else None, headers=h, method=method)
    try:
        with op.open(req, timeout=60) as r: return r.status, json.loads(r.read())
    except urllib.error.HTTPError as e: return e.code, json.loads(e.read() or b'{}')

# et opdigtet "portræt": 600 × 600 px PNG (gøres mindre i browseren før det gemmes)
os.makedirs('tdb', exist_ok=True)
def png(w, h):
    raw = b''.join(b'\x00' + bytes((40, 140 + (y % 60), 60)) * w for y in range(h))
    ch = lambda t, d: struct.pack('>I', len(d)) + t + d + struct.pack('>I', zlib.crc32(t + d) & 0xffffffff)
    return b'\x89PNG\r\n\x1a\n' + ch(b'IHDR', struct.pack('>IIBBBBB', w, h, 8, 2, 0, 0, 0)) + ch(b'IDAT', zlib.compress(raw)) + ch(b'IEND', b'')
PIC = os.path.abspath('tdb/test_portraet.png'); open(PIC, 'wb').write(png(600, 600))
this_monday = dktime.monday(dktime.today())
WEEK = dktime.today().isocalendar()[1]
ADMIN, REN, EA = 'Anna', 'Bo', 'Carl'

with sync_playwright() as p:
    b = p.chromium.launch(); pg = b.new_page(viewport={'width': 1500, 'height': 1000})
    errs = []; pg.on('pageerror', lambda e: errs.append(str(e))); pg.on('dialog', lambda d: d.accept())
    def use(profile):
        pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(profile)});localStorage.setItem('crm_show_collection_modules','1')")
        pg.reload(); pg.wait_for_timeout(1300)
    def home():
        pg.click('a.nav-item[href="#homePanel"]'); pg.wait_for_timeout(1500)
    pg.goto(B); use('')
    emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}

    print('1) Før opsætning:')
    home()
    check(pg.is_visible('#crmPostman') and 'ikke sat op' in pg.inner_text('#crmPostman'), 'Min side viser, at Ugens postmand ikke er sat op (rettigheder ikke slået til)')

    print('2) Kun administratoren må sætte rotation og billeder:')
    call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
    call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
    call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'reset': True}, ADMIN)
    st, r = call('POST', '/api/postman/config', {'order': [emps[REN]]}, REN)
    check(st == 403 and r.get('forbidden'), 'En almindelig profil kan ikke ændre rotationen (403)')
    st, r = call('POST', '/api/postman/photo', {'id': emps[REN], 'remove': True}, EA)
    check(st == 403, 'En almindelig profil kan ikke ændre billeder (403)')
    check(call('GET', '/api/postman/config', profile=EA)[0] == 403, 'Opsætningen kan kun ses af administratoren')

    print('3) Opsætning under Indstillinger → Brugeradministration:')
    use(ADMIN)
    pg.click('a.nav-item[href="#settingsPanel"]'); pg.click('#settingsTabs [data-tab="brugere"]'); pg.wait_for_timeout(1200)
    check(pg.is_visible('#crmPostmanAdmin') and pg.input_value('#pmAnchor') == '2026-10-19', 'Feltet vises med den aftalte startuge (mandag i uge 43, 2026)')
    for n in (ADMIN,):
        pg.select_option('#pmAdd', str(emps[n])); pg.wait_for_timeout(150)
    check(not pg.is_visible('#crmPostmanCfg input[type=file]') and pg.is_visible('#crmPostmanCfg label:has-text("Vælg billede")'), 'Kun linket "Vælg billede" vises – ikke en rå filvælger')
    pg.click('#crmPostmanCfg tr[data-i="0"] [data-pm-del]'); pg.wait_for_timeout(150)
    # Første opsætning (gennemgang af PR #37): ugemte valg må ikke nulstilles af billedvalg eller genoptegning
    rows = lambda: pg.eval_on_selector_all('#crmPostmanCfg [data-pm-emp]', 'x=>x.map(e=>+e.value)')
    pg.fill('#pmAnchor', this_monday.isoformat()); pg.wait_for_timeout(150)
    check(pg.input_value('#pmAnchor') == this_monday.isoformat() and f'Uge {WEEK},' in pg.inner_text('#pmAnchorWeek'), 'Valgt startuge vises med ugenummer, før der er gemt')
    for n in (EA, ADMIN):
        pg.select_option('#pmAdd', str(emps[n])); pg.wait_for_timeout(150)
    check(pg.input_value('#pmAnchor') == this_monday.isoformat(), 'Startugen bevares, når der tilføjes personer (genoptegning)')
    pg.click('#crmPostmanCfg tr[data-i="1"] [data-pm-up]'); pg.wait_for_timeout(150)
    check(rows() == [emps[ADMIN], emps[EA]] and pg.input_value('#pmAnchor') == this_monday.isoformat(), 'Startugen bevares, når en person flyttes')
    check(pg.is_visible('#pmDirty'), 'Formularen viser, at ændringerne ikke er gemt endnu')
    pg.set_input_files('#crmPostmanCfg tr[data-i="0"] [data-pm-photo]', PIC); pg.wait_for_timeout(1500)
    check('gemt lokalt' in pg.inner_text('#crmPostmanMsg') and pg.locator('#crmPostmanCfg tr[data-i="0"] [title="Har billede"]').count() == 1, 'Billedet uploades og gemmes lokalt')
    check(rows() == [emps[ADMIN], emps[EA]] and pg.input_value('#pmAnchor') == this_monday.isoformat() and pg.is_visible('#pmDirty'),
          'Billedvalg før "Gem rotation" bevarer den ugemte rækkefølge og startuge')
    check(call('GET', '/api/postman/config', profile=ADMIN)[1]['order'] == [], '... og intet af rotationen er gemt endnu')
    pg.select_option('#pmAdd', str(emps[REN])); pg.wait_for_timeout(150)
    pg.click('#crmPostmanCfg tr[data-i="2"] [data-pm-up]'); pg.wait_for_timeout(150)
    pg.click('#settingsTabs [data-tab="profil"]'); pg.wait_for_timeout(300); pg.click('#settingsTabs [data-tab="brugere"]'); pg.wait_for_timeout(900)
    check(rows() == [emps[ADMIN], emps[REN], emps[EA]] and pg.input_value('#pmAnchor') == this_monday.isoformat(), 'Ugemte valg bevares, når fanen skiftes og vises igen')
    pg.click('#pmSave'); pg.wait_for_timeout(1000)
    msg = pg.inner_text('#crmPostmanMsg')
    check('Gemt' in msg and f'uge {WEEK}' in msg and ADMIN in msg and f'næste uge: {REN}' in msg and not pg.is_visible('#pmDirty'),
          f'Rotationen gemmes og viser denne og næste uges postmand ({msg!r})')
    st, cfg = call('GET', '/api/postman/config', profile=ADMIN)
    check(cfg['order'] == [emps[ADMIN], emps[REN], emps[EA]] and cfg['anchor'] == this_monday.isoformat() and cfg['photos'] == [emps[ADMIN]],
          'Rotation, startuge og billede er gemt på serveren')
    # Efter gemt opsætning: ændring af startuge + billede til en anden person bevarer også den ugemte dato
    other = (this_monday - datetime.timedelta(weeks=1)).isoformat()
    pg.fill('#pmAnchor', other); pg.wait_for_timeout(150)
    pg.set_input_files('#crmPostmanCfg tr[data-i="1"] [data-pm-photo]', PIC); pg.wait_for_timeout(1500)
    check(pg.input_value('#pmAnchor') == other and call('GET', '/api/postman/config', profile=ADMIN)[1]['anchor'] == this_monday.isoformat(),
          'Ændret startuge bevares ved billedvalg og gemmes ikke uden "Gem rotation"')
    pg.fill('#pmAnchor', this_monday.isoformat()); pg.click('#pmSave'); pg.wait_for_timeout(900)
    pg.click('#crmPostmanCfg tr[data-i="1"] [data-pm-nophoto]'); pg.wait_for_timeout(900)
    check(call('GET', '/api/postman/config', profile=ADMIN)[1]['photos'] == [emps[ADMIN]], 'Billede kan fjernes igen')
    pic = call('GET', '/api/postman')[1]['person']['photo']
    check(pic.startswith('data:image/jpeg;base64,') and len(pic) < 120_000, f'Billedet er gjort lille (JPEG, {len(pic) // 1024} kB som tekst)')
    pg.click('#crmPostmanCfg tr[data-i="0"] [data-pm-down]'); pg.click('#pmSave'); pg.wait_for_timeout(900)
    check(REN in pg.inner_text('#crmPostmanMsg') and call('GET', '/api/postman')[1]['person']['name'] == REN, 'Rækkefølgen kan ændres (↓) og gælder med det samme')
    pg.click('#crmPostmanCfg tr[data-i="1"] [data-pm-up]'); pg.click('#pmSave'); pg.wait_for_timeout(900)
    check(call('GET', '/api/postman')[1]['person']['name'] == ADMIN, '... og flyttes tilbage (↑)')

    print('4) Synlig for alle profiler og teams:')
    for prof, team in ((REN, 'Renewal'),):
        use(prof); home()
        box = pg.inner_text('#crmPostman') if pg.is_visible('#crmPostman') else ''
        check(f'uge {WEEK}' in box.lower() and ADMIN in box and pg.locator('#crmPostman img.pm-pic').count() == 1 and f'Næste uge: {REN}' in box,
              f'{team}: Ugens postmand med uge, navn, billede og næste uge')
    same = {call('GET', '/api/postman', profile=x)[1]['person']['name'] for x in (ADMIN, REN, EA, '')}
    check(same == {ADMIN}, f'Samme postmand for alle profiler – også uden valgt profil ({same})')
    use(EA); home()
    check(not pg.is_visible('#crmPostman') and pg.is_visible('#crmEaHome'), "Ugens postmand vises ikke på EA's Min side (ejerens beslutning 21-10-2026)")
    joke = call('GET', '/api/joke')[1]['joke']
    check(pg.is_visible('#crmEaJoke') and joke in pg.inner_text('#crmEaJoke'), "EA's Min side viser dagens joke")
    use(REN); home()
    check(joke in pg.inner_text('#homeJoke'), 'Renewal Min side viser samme joke som alle andre i dag')
    call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'perms': {'home': 'view'}}, ADMIN)
    use(REN); home()
    check(pg.is_visible('#crmPostman') and joke in pg.inner_text('#homeJoke'), 'Profil med kun Min side: postmand og dagens joke vises stadig')
    call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)

    print('5) Uden billede vises navnet:')
    use(REN); home()
    pg.evaluate("document.querySelector('#crmPostman img.pm-pic').src='data:image/png;base64,ikke-et-billede'"); pg.wait_for_timeout(400)
    check(pg.is_visible('#crmPostman .pm-ini') and ADMIN in pg.inner_text('#crmPostman'), 'Kan billedet ikke indlæses, vises initialer og navn')
    pg.locator('#crmPostman').screenshot(path='tdb/ugens_postmand.png')
    check(not errs, f'Ingen JS-fejl ({errs[:2]})')
    b.close()

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
