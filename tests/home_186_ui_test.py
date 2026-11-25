"""#186 (designspec forslag A): Min side – personligt layout i brugerfladen. Tilpas siden: bjælke med håndtag, ↑ ↓ og Skjul,
indhold nedtonet og utilgængeligt, Skjulte kort med Vis, Ugens postmand Skjul/Vis, flyt med træk (mus), pile og tastatur
(Mellemrum, piletaster, Escape), oplæsning, Gendan standard, Annullér fortryder alt, Færdig gemmer på profilen og huskes efter
genindlæsning, halve kort to og to (alene fylder rækken), forlad-dialog (Kassér / Bliv her / Gem) kun med ændringer, tom
tilstand når alle kort er skjult, Nyt kort nederst med "Nyt" og besked én gang, Mine tal / Teamets tal under tilpasning,
EA – Min side med eget layout, "Se som …" låst, 375 px (bjælker, 44 px knapper, ingen vandret rulning) og ingen JS-fejl.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(Anna = administrator, Bo = Renewal, Carl = EA). Kør fra repo-roden: python tests/home_186_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import sys, os, json, re, sqlite3, urllib.request, urllib.parse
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
        with op.open(req, timeout=120) as r: return r.status, json.loads(r.read())
    except urllib.error.HTTPError as e: return e.code, json.loads(e.read() or b'{}')
ADMIN, REN, EAU = 'Anna', 'Bo', 'Carl'
# #222 del 4: tre nye kort (Kvartalets fremdrift, Hvad mangler jeg?, Mine største åbne kunder) lige efter Status i kvartalet
HOME = ['tasks', 'period', 'progress', 'noowner', 'missing', 'topcust',   # #244: Uden serviceansvarlig
        'pricerise',   # #329: Cisco-prisstigning
        'act_r', 'act_s', 'quotes', 'forecast', 'targets', 'fun']
NH = len(HOME)
# #339 (ejerens beslutning 25-11-2026): Dine opgaver står fast i den mørke top – kan skjules/vises, ikke flyttes. Kortene i gitteret:
GRID = [k for k in HOME if k != 'tasks']
NG = len(GRID)
# #227: kortet Snart fredag er skjult som standard og testes i tests/home_227_ui_test.py. Her testes mekanikken med de øvrige kort
# som før: kortet tælles ikke med i rækkefølger, synlige kort og bjælker, men står altid i Skjulte kort.
X227 = ('friday', 'ea_friday')
def layout(prof, page='home'):
    d = call('GET', '/api/me/layout?page=' + page, profile=prof)[1]
    for k in ('order', 'hidden', 'default'):
        if isinstance(d.get(k), list): d[k] = [x for x in d[k] if x not in X227]
    return d

print('0) Opdigtede brugere og serveren:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal', 'ea'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[EAU], 'teams': ['ea'], 'is_admin': False, 'reset': True}, ADMIN)
st = crm_login.raw('POST', '/api/me/layout', {'page': 'home', 'order': HOME[::-1], 'hidden': []})[0]
check(st == 401, f'Uden login kan intet gemmes ({st})')
st, d = call('POST', '/api/me/layout', {'page': 'home', 'order': HOME[::-1], 'hidden': [], 'profile': REN, 'employee_id': emps[REN]}, EAU)
check(st == 200 and d['profile'] == EAU and not layout(REN)['saved'], 'Et navn/ID fra browseren ignoreres – layoutet gemmes på den indloggede profil')
call('POST', '/api/me/layout', {'page': 'home', 'reset': True}, EAU)
check(layout(ADMIN)['order'] == HOME and not layout(ADMIN)['saved'], f'Standard: kort 1–{NH} i specens rækkefølge, intet gemt')

with sync_playwright() as p:
    br = p.chromium.launch()
    def browser(prof, width=1400, height=1000):
        ctx = crm_login.browser_context(br, viewport={'width': width, 'height': height})
        ctx.add_init_script("if(!sessionStorage.getItem('crm186')){localStorage.setItem('crm_me',%s);sessionStorage.setItem('crm186','1')}" % json.dumps(prof))
        pg = ctx.new_page(); pg.errs = []; pg.on('pageerror', lambda e: pg.errs.append(str(e)))
        pg.goto(B + '/#homePanel'); pg.wait_for_timeout(2000)
        return ctx, pg
    order = lambda pg, g='#homeLayout': [k for k in pg.eval_on_selector_all(g + '>[data-hcard]', 'x=>x.map(e=>e.dataset.hcard)') if k not in X227]
    shown = lambda pg, g='#homeLayout': [k for k in pg.eval_on_selector_all(g + '>[data-hcard]', 'x=>x.filter(e=>e.offsetParent!==null).map(e=>e.dataset.hcard)') if k not in X227]
    said = lambda pg: pg.evaluate("(document.getElementById('crmAnnounce')||{}).textContent||''")
    bar = lambda k, sel: f'[data-hcard="{k}"] > .crm-hc-bar {sel}'
    focused = lambda pg: pg.evaluate("(()=>{const a=document.activeElement;const c=a&&a.closest('[data-hcard]');return [c?c.dataset.hcard:'',a?(a.dataset.hc||a.id||a.dataset.hl||a.dataset.hcShow||a.className):'']})()")
    def start(pg):
        pg.click('#homeCustomize'); pg.wait_for_timeout(300)

    print('1) Min uge og knappen Tilpas siden:')
    ctxA, pg = browser(ADMIN)
    check(order(pg) == GRID and pg.evaluate("!!document.querySelector('#crmHomeTop>#homeTasks')"), f'Kortene står i standardrækkefølgen – Dine opgaver i toppen (#339) ({order(pg)})')
    check(pg.is_visible('#homeCustomize') and pg.inner_text('#homeCustomize').strip() == 'Tilpas siden'
          and pg.evaluate("document.getElementById('homeCustomize').nextElementSibling.id") == 'homeRefresh', 'Tilpas siden står i sidehovedet før Opdater')
    check('Vis konkurrence og dagens joke' not in pg.inner_text('#homePanel') and pg.locator('#homeFun [data-fun]').count() == 0,
          'Knappen "Vis konkurrence og dagens joke" (og Skjul i kortet) er udgået')
    ga = pg.eval_on_selector('[data-hcard="act_r"]', 'e=>e.getBoundingClientRect().width'); gl = pg.eval_on_selector('#homeLayout', 'e=>e.getBoundingClientRect().width')
    check(ga < gl * 0.6 and pg.locator('[data-hcard="act_r"].crm-hc-alone').count() == 0, f'Halve kort står to og to ({ga:.0f} af {gl:.0f} px)')

    print('2) Tilpasning starter:')
    start(pg)
    check(pg.get_attribute('#homeCustomize', 'aria-pressed') == 'true' and 'Tilpasser' in pg.inner_text('#homeCustomize'), 'Knappen er valgt: "Tilpasser …", aria-pressed')
    msg = pg.inner_text('.crm-hl-msg')
    check('Du tilpasser din side.' in msg and 'Gendan standard' in msg and 'Annullér' in msg and 'Færdig' in msg, 'Beskeden øverst med Gendan standard · Annullér · Færdig')
    check(focused(pg)[1] and pg.evaluate("document.activeElement.classList.contains('crm-hl-msg')"), 'Fokus går til beskeden')
    check(pg.locator('#homeLayout>[data-hcard]:not([data-hcard=friday])>.crm-hc-bar').count() == NG and pg.locator('#homeTasks>.crm-hc-bar').count() == 0, f'Hvert kort i gitteret har en bjælke ({NG}) – Dine opgaver har ingen (#339)')
    check(pg.evaluate("[...document.querySelectorAll('#homeLayout>[data-hcard]>:not(.crm-hc-bar):not(.crm-hc-new)')].every(e=>e.inert)"), 'Indholdet kan ikke klikkes eller fokuseres (inert)')
    check(pg.get_attribute(bar('period', '[data-hc=up]'), 'aria-disabled') == 'true' and pg.get_attribute(bar('fun', '[data-hc=down]'), 'aria-disabled') == 'true'
          and pg.get_attribute(bar('period', '[data-hc=down]'), 'aria-disabled') == 'false', 'Første ↑ og sidste ↓ er grå (aria-disabled)')
    check(pg.get_attribute(bar('act_r', '.crm-hc-handle'), 'aria-label') == 'Flyt Kunder at tage fat i · Fornyelser'
          and pg.get_attribute(bar('act_r', '[data-hc=hide]'), 'aria-label') == 'Skjul Kunder at tage fat i · Fornyelser', 'Knapperne har navne (Flyt … / Skjul …)')
    check('Skjulte kort (1)' in pg.inner_text('.crm-hl-hidden') and 'Snart fredag' in pg.inner_text('.crm-hl-hidden'), 'Skjulte kort (1): kun "Snart fredag" (#227, skjult som standard)')
    check(pg.is_visible('#crmHlPm') and pg.inner_text('#crmHlPm') == 'Skjul Ugens postmand', 'Ugens postmand har sin egen Skjul-knap i sidehovedet')
    check(pg.is_visible('#crmHlTasks') and pg.inner_text('#crmHlTasks') == 'Skjul Dine opgaver', 'Dine opgaver har sin egen Skjul-knap i toppen (#339)')
    # Review AFL-197-2 (P3): Tab-rækkefølge = beskedens knapper → Ugens postmand → kortenes knapper (specens afsnit 10)
    seq = []
    pg.focus('.crm-hl-msg [data-hl=reset]')
    for _ in range(6):
        pg.keyboard.press('Tab'); seq.append(focused(pg))
    # #339 (review AFL-340-2): Vis/Skjul Dine opgaver i toppen følger lige efter Ugens postmand
    check(seq[:6] == [['', 'cancel'], ['', 'done'], ['', 'crmHlPm'], ['tasks', 'crmHlTasks'], ['period', 'drag'], ['period', 'up']] or seq[:6] == [['', 'cancel'], ['', 'done'], ['', 'crmHlPm'], ['tasks', 'crmHlTasks'], ['period', 'drag'], ['period', 'down']],
          f'Tab: Gendan standard → Annullér → Færdig → Ugens postmand → Dine opgaver → første korts håndtag ({seq})')
    back = []
    for _ in range(4):
        pg.keyboard.press('Shift+Tab'); back.append(focused(pg))
    check(back[-3:] == [['tasks', 'crmHlTasks'], ['', 'crmHlPm'], ['', 'done']], f'Skift+Tab går samme vej tilbage ({back})')
    pg.focus('#homeTabs [role=tab]'); pg.keyboard.press('Tab'); pg.wait_for_timeout(50)
    check(focused(pg)[1] != 'crmHlPm', f'Ugens postmand springes over i sidehovedets rækkefølge ({focused(pg)})')

    print('3) Flyt med pile og tastatur:')
    pg.click(bar('period', '[data-hc=down]')); pg.wait_for_timeout(200)
    check(order(pg)[:2] == ['progress', 'period'] and focused(pg) == ['period', 'down'] and said(pg) == f'Flyttet til plads 2 af {NG}.',
          f'↓ flytter én plads; fokus bliver på samme knap; oplæsning ({order(pg)[:2]}, {focused(pg)}, "{said(pg)}")')
    pg.focus(bar('fun', '.crm-hc-handle')); pg.keyboard.press('Space'); pg.wait_for_timeout(150)
    check(said(pg) == f'Konkurrence og dagens joke er taget op. Plads {NG} af {NG}.' and pg.get_attribute(bar('fun', '.crm-hc-handle'), 'aria-pressed') == 'true',
          f'Mellemrum på håndtaget tager kortet op ("{said(pg)}")')
    pg.keyboard.press('ArrowUp'); pg.keyboard.press('ArrowUp'); pg.wait_for_timeout(150)
    check(said(pg) == f'Flyttet til plads {NG - 2} af {NG}.' and focused(pg) == ['fun', 'drag'], f'Pil op flytter; fokus bliver på håndtaget ("{said(pg)}")')
    pg.keyboard.press('Space'); pg.wait_for_timeout(150)
    check(said(pg) == f'Lagt på plads {NG - 2} af {NG}.' and order(pg)[NG - 3] == 'fun', f'Mellemrum slipper ("{said(pg)}")')
    pg.focus(bar('quotes', '.crm-hc-handle')); before = order(pg)
    pg.keyboard.press('Enter'); pg.keyboard.press('ArrowDown'); pg.keyboard.press('ArrowRight'); pg.wait_for_timeout(100)
    moved = order(pg); pg.keyboard.press('Escape'); pg.wait_for_timeout(150)
    check(moved != before and order(pg) == before and 'er lagt tilbage på plads' in said(pg) and pg.is_visible('.crm-hl-msg'),
          'Escape lægger kortet tilbage (og afslutter ikke tilpasningen)')

    print('4) Flyt med træk (mus):')
    # Hele siden i vinduet. AFL-I186-8: en fast højde (2600 px) var for lav i GitHub-CI, hvor siden kan være højere
    # (skrifttyper, dagens joke, data) – så lå håndtaget uden for vinduet, og musen nåede det aldrig. Vinduet følger nu sidens højde.
    for _ in range(3):
        hh = pg.evaluate('document.documentElement.scrollHeight') + 200
        pg.set_viewport_size({'width': 1400, 'height': min(max(hh, 2600), 8000)}); pg.evaluate('window.scrollTo(0,0)'); pg.wait_for_timeout(300)
    hb = pg.locator(bar('targets', '.crm-hc-handle')).bounding_box(); tb = pg.locator(f'[data-hcard="{order(pg)[0]}"]').bounding_box()   # det øverste kort lige nu
    vh = pg.evaluate('innerHeight')
    check(hb['y'] + hb['height'] <= vh, f'Håndtaget ligger i vinduet (y {hb["y"]:.0f}, vindue {vh} px)')
    pg.mouse.move(hb['x'] + hb['width'] / 2, hb['y'] + hb['height'] / 2); pg.mouse.down()
    pg.mouse.move(hb['x'] + 30, hb['y'] - 40, steps=4); pg.mouse.move(tb['x'] + 200, tb['y'] + 5, steps=8); pg.wait_for_timeout(150)
    drop = pg.locator('.crm-hc-drop')
    check(drop.count() == 1 and drop.inner_text().startswith('Slip her · plads') and pg.locator('[data-hcard="targets"].crm-hc-lifted').count() == 1,
          f'Kortet løftes, og slip-pladsen vises ("{drop.inner_text() if drop.count() else ""}")')
    pg.mouse.up(); pg.wait_for_timeout(200)
    check(order(pg)[0] == 'targets' and pg.locator('.crm-hc-drop').count() == 0 and said(pg) == f'Lagt på plads 1 af {NG}.', f'Slip: kortet står øverst ({order(pg)[:3]}, "{said(pg)}")')
    hb = pg.locator(bar('targets', '.crm-hc-handle')).bounding_box(); cur = order(pg)
    pg.mouse.move(hb['x'] + 5, hb['y'] + 5); pg.mouse.down(); pg.mouse.move(hb['x'] + 60, hb['y'] + 400, steps=8); pg.keyboard.press('Escape'); pg.mouse.up(); pg.wait_for_timeout(200)
    check(order(pg) == cur and pg.locator('.crm-hc-drop').count() == 0, 'Escape under træk: kortet går tilbage')
    pg.mouse.move(hb['x'] + 5, hb['y'] + 5); pg.mouse.down(); pg.mouse.move(hb['x'] + 60, hb['y'] + 300, steps=6); pg.mouse.move(5, hb['y'] + 300, steps=4)
    pg.evaluate("document.dispatchEvent(new PointerEvent('pointerup',{clientX:2,clientY:2,bubbles:true}))"); pg.mouse.up(); pg.wait_for_timeout(200)
    check(order(pg) == cur, 'Slip udenfor: kortet går tilbage')

    pg.set_viewport_size({'width': 1400, 'height': 1000}); pg.wait_for_timeout(200)
    print('5) Skjul og vis, Ugens postmand og halve kort:')
    vis0 = [k for k in order(pg) if k in shown(pg)]
    pg.click(bar('forecast', '[data-hc=hide]')); pg.wait_for_timeout(200)
    check('forecast' not in shown(pg) and 'Skjulte kort (2)' in pg.inner_text('.crm-hl-hidden') and said(pg) == 'Prognose er skjult.',
          f'Skjul: kortet flyttes til Skjulte kort ("{said(pg)}")')
    nxt = vis0[vis0.index('forecast') + 1] if vis0[-1] != 'forecast' else ''
    check(focused(pg) == ([nxt, 'drag'] if nxt else ['', 'forecast']),
          f'Fokus går til næste korts håndtag – eller Vis i Skjulte kort, når kortet var det sidste ({focused(pg)}, {vis0})')
    check(pg.locator('[data-hcard="act_r"].crm-hc-alone').count() == 0, 'Halve kort side om side under tilpasning')
    pg.click('#crmHlPm'); pg.wait_for_timeout(150)
    check(pg.inner_text('#crmHlPm') == 'Vis Ugens postmand' and said(pg) == 'Ugens postmand er skjult.', 'Ugens postmand kan skjules (ikke flyttes)')
    pg.click(bar('quotes', '[data-hc=hide]')); pg.wait_for_timeout(150)
    pg.click('.crm-hl-hidden [data-hc-show="quotes"]'); pg.wait_for_timeout(200)
    check(order(pg)[len(shown(pg)) - 1] == 'quotes' and focused(pg) == ['quotes', 'drag'] and said(pg) == 'Tilbud der afventer kunden vises nederst.',
          f'Vis: kortet sættes nederst blandt de synlige, fokus på dets håndtag ({shown(pg)})')

    print('6) Annullér fortryder alt:')
    pg.click('.crm-hl-msg [data-hl=cancel]'); pg.wait_for_timeout(300)
    check(order(pg) == GRID and pg.get_attribute('#homeCustomize', 'aria-pressed') == 'false' and pg.locator('.crm-hc-bar').count() == 0
          and not pg.is_visible('.crm-hl-msg') and not layout(ADMIN)['saved'], 'Annullér: standard igen, intet gemt, tilpasning forladt')
    check(focused(pg)[1] == 'homeCustomize' and pg.is_visible('#crmPostman'), 'Fokus til Tilpas siden; Ugens postmand vises igen')
    check(not pg.evaluate("[...document.querySelectorAll('#homeLayout [inert]')].length"), 'Indholdet kan bruges igen (ingen inert)')

    print('7) Færdig gemmer på profilen:')
    start(pg)
    pg.click(bar('fun', '[data-hc=up]')); pg.click(bar('fun', '[data-hc=up]')); pg.click(bar('forecast', '[data-hc=hide]')); pg.click('#crmHlPm'); pg.wait_for_timeout(200)
    want = order(pg)
    pg.click('.crm-hl-msg [data-hl=done]'); pg.wait_for_timeout(600)
    L = layout(ADMIN)
    check(pg.is_visible('.crm-hl-notes [data-role=ok]') and 'Din side er gemt.' in pg.inner_text('.crm-hl-notes') and focused(pg)[1] == 'homeCustomize',
          'Færdig: "Din side er gemt.", fokus til Tilpas siden')
    check(L['saved'] and [k for k in L['order'] if k != 'tasks'] == want and L['order'][0] == 'tasks' and sorted(L['hidden']) == ['forecast', 'postman'], f'Gemt på profilen ({L["order"]}, {L["hidden"]})')
    check(pg.locator('[data-hcard="targets"].crm-hc-alone').count() == 1, 'Et halvt kort alene (Prognose skjult) fylder rækken')
    tw = pg.eval_on_selector('[data-hcard="targets"]', 'e=>e.getBoundingClientRect().width')
    check(tw > gl * 0.9, f'… og er bredt som rækken ({tw:.0f} px)')
    pg.reload(); pg.wait_for_timeout(2000)
    check(order(pg) == want and 'forecast' not in shown(pg) and not pg.is_visible('#crmPostman'), 'Huskes efter genindlæsning (rækkefølge, skjult kort og postmand)')
    _, pgB = browser(REN)
    check(order(pgB) == GRID and not layout(REN)['saved'], 'Bo har sit eget (standard) layout')
    pgB.close()
    for i in (1, 0):   # Teamets tal, Mine tal
        pg.locator('#homeTabs [role=tab]').nth(i).click(); pg.wait_for_timeout(900)
    check(order(pg) == want, 'Mine tal / Teamets tal: samme layout')

    print('8) Forlad siden med og uden ændringer:')
    start(pg); crm_login.nav(pg, '#renewalPanel'); pg.wait_for_timeout(500)
    check(pg.evaluate("document.body.dataset.view") == 'renewal' and pg.locator('dialog.crm-hl-dlg[open]').count() == 0, 'Uden ændringer: siden forlades uden spørgsmål')
    crm_login.nav(pg, '#homePanel'); pg.wait_for_timeout(1500)
    check(pg.get_attribute('#homeCustomize', 'aria-pressed') == 'false' and order(pg) == want, 'Tilbage på Min uge: ikke i tilpasning')
    start(pg); pg.click(bar('period', '[data-hc=hide]')); crm_login.nav(pg, '#renewalPanel'); pg.wait_for_timeout(300)
    dl = pg.locator('dialog.crm-hl-dlg[open]')
    check(dl.count() == 1 and 'Gem ændringerne på din side?' in dl.inner_text() and [b.strip() for b in dl.locator('button').all_inner_texts()] == ['Kassér', 'Bliv her', 'Gem'],
          'Med ændringer: dialogen Gem ændringerne på din side? (Kassér · Bliv her · Gem)')
    dl.locator('[data-v=stay]').click(); pg.wait_for_timeout(200)
    check(pg.evaluate("document.body.dataset.view") == 'home' and pg.is_visible('.crm-hl-msg') and 'period' not in shown(pg), 'Bliv her: stadig i tilpasning med ændringen')
    crm_login.nav(pg, '#renewalPanel'); pg.wait_for_timeout(300); pg.locator('dialog.crm-hl-dlg[open] [data-v=discard]').click(); pg.wait_for_timeout(600)
    check(pg.evaluate("document.body.dataset.view") == 'renewal' and [k for k in layout(ADMIN)['order'] if k != 'tasks'] == want and 'period' not in layout(ADMIN)['hidden'], 'Kassér: siden forlades, intet gemt')
    crm_login.nav(pg, '#homePanel'); pg.wait_for_timeout(1500)
    start(pg); pg.click('.crm-hl-hidden [data-hc-show="forecast"]'); crm_login.nav(pg, '#renewalPanel'); pg.wait_for_timeout(300)
    pg.locator('dialog.crm-hl-dlg[open] [data-v=save]').click(); pg.wait_for_timeout(900)
    check(pg.evaluate("document.body.dataset.view") == 'renewal' and 'forecast' not in layout(ADMIN)['hidden'], 'Gem: ændringen gemmes, og siden forlades')

    print('9) Gendan standard og alle kort skjult:')
    crm_login.nav(pg, '#homePanel'); pg.wait_for_timeout(1500)
    start(pg); pg.click('.crm-hl-msg [data-hl=reset]'); pg.wait_for_timeout(200)
    check(order(pg) == GRID and 'Skjulte kort (1)' in pg.inner_text('.crm-hl-hidden') and pg.inner_text('#crmHlPm') == 'Skjul Ugens postmand' and layout(ADMIN)['saved'],
          'Gendan standard: standardrækkefølge, alle kort vises – først gemt ved Færdig')
    pg.click('.crm-hl-msg [data-hl=done]'); pg.wait_for_timeout(600)
    check(not layout(ADMIN)['saved'] and order(pg) == GRID, 'Færdig efter Gendan standard: det gemte valg er fjernet')
    start(pg)
    for k in GRID: pg.click(bar(k, '[data-hc=hide]')); pg.wait_for_timeout(60)
    check(focused(pg)[1] == 'data-hc-show' or pg.evaluate("document.activeElement.dataset.hcShow||''") != '', 'Skjul det sidste kort: fokus til Vis i Skjulte kort')
    pg.click('#crmHlTasks'); pg.wait_for_timeout(100)   # #339 (review AFL-340-2): den tomme tilstand kræver, at Dine opgaver også er skjult
    pg.click('.crm-hl-msg [data-hl=done]'); pg.wait_for_timeout(600)
    em = pg.locator('.crm-hl-empty')
    check(em.is_visible() and 'Alle kort er skjult.' in em.inner_text() and 'Tryk Tilpas siden for at vise dem igen.' in em.inner_text() and shown(pg) == [],
          'Alle kort skjult: tom tilstand med Tilpas siden')
    em.locator('[data-hl=start]').click(); pg.wait_for_timeout(300)
    check(pg.is_visible('.crm-hl-msg') and not pg.is_visible('.crm-hl-empty') and f'Skjulte kort ({NG + 1})' in pg.inner_text('.crm-hl-hidden'), 'Knappen i den tomme tilstand starter tilpasning')
    pg.click('.crm-hl-msg [data-hl=reset]'); pg.click('.crm-hl-msg [data-hl=done]'); pg.wait_for_timeout(600)

    print('10) Nyt kort hos en bruger med eget layout:')
    with sqlite3.connect('renewals.db') as c:   # et nyt kort = et kort, der ikke står i det gemte layout (fx tilføjet i en ny version)
        c.execute("INSERT INTO user_prefs(employee_id,key,value) VALUES(?,?,?) ON CONFLICT(employee_id,key) DO UPDATE SET value=excluded.value",
                  (emps[ADMIN], 'layout.home', json.dumps({'order': ['quotes'] + [k for k in HOME if k not in ('quotes', 'fun')], 'hidden': [], 'new_since': {}})))
    pg.reload(); pg.wait_for_timeout(2000)
    nt = pg.locator('.crm-hl-notes [data-role=notice]')
    check(order(pg)[-1] == 'fun' and 'fun' in shown(pg) and pg.locator('[data-hcard="fun"] > .crm-hc-new').inner_text() == 'Nyt', 'Nyt kort: nederst og synligt med mærket "Nyt"')
    check(nt.is_visible() and 'Nyt kort på Min uge: "Konkurrence og dagens joke" står nederst på din side. Du kan flytte eller skjule det under Tilpas siden.' in nt.inner_text()
          and 'Vis kortet' in nt.inner_text() and 'Luk' in nt.inner_text(), 'Besked øverst med Vis kortet · Luk')
    nt.locator('[data-hl=shownew]').click(); pg.wait_for_timeout(300)
    check(focused(pg)[0] == 'fun' and not nt.is_visible(), 'Vis kortet: fokus til kortet, beskeden lukkes')
    pg.reload(); pg.wait_for_timeout(2000)
    check(not pg.is_visible('.crm-hl-notes [data-role=notice]') and pg.locator('[data-hcard="fun"] > .crm-hc-new').count() == 1, 'Beskeden vises én gang; mærket står stadig')
    start(pg)
    check(pg.is_visible(bar('fun', '.crm-hc-newtag')), 'Mærket står i kortets bjælke under tilpasning')
    pg.click('.crm-hl-msg [data-hl=done]'); pg.wait_for_timeout(600)
    check(pg.locator('.crm-hc-new').count() == 0 and layout(ADMIN)['new'] == [], 'Færdig fjerner mærket')
    call('POST', '/api/me/layout', {'page': 'home', 'reset': True}, ADMIN)

    print('11) "Se som …": kun visning:')
    _, pgv = browser(ADMIN)
    call('POST', '/api/auth/view-as', {'employee_id': emps[REN]}, ADMIN); pgv.reload(); pgv.wait_for_timeout(2000)
    check('crm-locked' in (pgv.get_attribute('#homeCustomize', 'class') or '') and pgv.get_attribute('#homeCustomize', 'aria-disabled') == 'true'
          and pgv.get_attribute('#homeCustomize', 'title') == 'Kun visning', 'Tilpas siden er låst ("Kun visning")')
    pgv.click('#homeCustomize', force=True); pgv.wait_for_timeout(300)
    check(pgv.locator('.crm-hc-bar').count() == 0 and not pgv.is_visible('.crm-hl-msg'), 'Et klik starter ikke tilpasning')
    st = call('POST', '/api/me/layout', {'page': 'home', 'order': HOME[::-1], 'hidden': []}, ADMIN)[0]
    check(st == 403 and not layout(REN)['saved'], f'Serveren afviser at gemme under "Se som …" ({st})')
    call('POST', '/api/auth/view-as/stop', {}, ADMIN); pgv.close()

    print('12) EA – Min side:')
    ctxE, pe = browser(EAU)
    eo = lambda: order(pe, '#crmEaLayout')
    check(pe.is_visible('#crmEaHome') and eo() == ['ea_quotes', 'ea_finder', 'ea_joke'] and pe.is_visible('#crmEaJoke'), f'EA-kort i standardrækkefølge, dagens joke i sit kort ({eo()})')
    pe.click('#homeCustomize'); pe.wait_for_timeout(300)
    check(pe.locator('#crmEaLayout>[data-hcard]:not([data-hcard=ea_friday])>.crm-hc-bar').count() == 3 and pe.locator('#crmHlPm').count() == 0, 'Tilpasning med tre kort; ingen Ugens postmand på EA')
    pe.click('[data-hcard="ea_joke"] > .crm-hc-bar [data-hc=up]'); pe.click('[data-hcard="ea_joke"] > .crm-hc-bar [data-hc=up]'); pe.click('.crm-hl-msg [data-hl=done]'); pe.wait_for_timeout(600)
    pe.reload(); pe.wait_for_timeout(2000)
    check(eo()[0] == 'ea_joke' and layout(EAU, 'ea')['saved'] and not layout(EAU, 'home')['saved'], 'Gemt for EA – Min side; Min uge er uændret')
    ctxE.close()

    print('13) 375 px:')
    ctxM, pm = browser(ADMIN, 375, 800)
    pm.click('#homeCustomize'); pm.wait_for_timeout(400)
    hidden_content = pm.evaluate("[...document.querySelectorAll('#homeLayout>[data-hcard]>:not(.crm-hc-bar):not(.crm-hc-new)')].every(e=>getComputedStyle(e).display==='none')")
    sizes = pm.eval_on_selector_all('#homeLayout .crm-hc-bar button', 'x=>x.filter(b=>b.offsetParent).map(b=>[b.getBoundingClientRect().width,b.getBoundingClientRect().height])')
    check(hidden_content and pm.locator('#homeLayout .crm-hc-bar').first.is_visible(), 'Kortene er foldet sammen til deres bjælke')
    check(sizes and all(w >= 44 and h >= 44 for w, h in sizes), f'Håndtag, ↑, ↓ og Skjul er mindst 44 × 44 px ({min(sizes) if sizes else None})')
    check(pm.evaluate('document.documentElement.scrollWidth') <= 375, 'Ingen vandret rulning')
    pm.click(bar('act_s', '[data-hc=up]')); pm.wait_for_timeout(150)
    check(order(pm)[GRID.index('act_s') - 1] == 'act_s', 'Pilene virker på smal skærm')
    pm.screenshot(path='shots/home_186_375.png')
    pm.click('.crm-hl-msg [data-hl=cancel]'); pm.wait_for_timeout(300)
    check(pm.evaluate('document.documentElement.scrollWidth') <= 375, 'Ingen vandret rulning efter tilpasning')

    check(not pg.errs and not pm.errs, f'Ingen JS-fejl ({(pg.errs + pm.errs)[:2]})')
    br.close()

print('\nRESULTAT:', 'ALT OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
