"""#167: Min menu i brugerfladen (designspec C/D): afsnittet under Indstillinger → Min profil, administrator og almindelig
bruger, skjul en hel kategori (Cisco EA Team) og et enkelt punkt, delvist valgt kategori, ingen tomme grupper i venstremenuen,
gemt på profilen (genåbning, anden browser, profilskift), den åbne side skjult (også via direkte link) med note og
"Gå til Min menu", Indstillinger altid synlig, Gendan standard, det gamle modulflueben erstattet ved valgt profil, uden
profil som i dag, tastatur og 375 px. Menuvalget giver og fjerner aldrig adgang (serveren afviser fortsat det samme).
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data (Anna =
administrator i begge teams, Bo = Renewal, Carl = Renewal). Kør fra repo-roden: python tests/menu_167_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import sys, os, json, re, urllib.request, urllib.parse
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
ADMIN, REN, OTHER = 'Anna', 'Bo', 'Carl'
hidden = lambda prof: call('GET', '/api/me', profile=prof)[1].get('menu_hidden')
EA = ['eaaPanel', 'createPanel@ea', 'servicePanel@ea', 'managePanel@ea']

print('0) Opdigtede data og serveren:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
with sync_playwright() as p:
    br = p.chromium.launch()
    # Før der er en administrator: Min menu vises ikke, og det gamle modulflueben virker som i dag
    pg0 = crm_login.browser_page(br); pg0.goto(B); pg0.wait_for_timeout(1200); pg0.click('a.nav-item[href="#settingsPanel"]'); pg0.wait_for_timeout(500)
    check(pg0.locator('#crmMyMenuBlock').is_hidden() and pg0.locator('#showCollectionModules').is_visible(),
          'Uden rettigheder (ingen administrator): Min menu vises ikke, det gamle modulflueben er der som i dag')
    pg0.close()
    call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal', 'ea'], 'is_admin': True}, ADMIN)
    call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
    call('POST', '/api/users/access', {'id': emps[OTHER], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
    st, d = call('POST', '/api/me/menu', {'hidden': ['pmcPanel']}, '')
    check(st == 403, f'Uden profil kan intet gemmes ({st})')
    st, d = call('POST', '/api/me/menu', {'hidden': ['pmcPanel'], 'profile': OTHER, 'employee_id': emps[OTHER]}, REN)
    check(st == 200 and d['profile'] == 'Bo' and hidden(OTHER) == [], 'Et navn/ID fra browseren ignoreres – valget gemmes på den valgte profil')
    call('POST', '/api/me/menu', {'reset': True}, REN)

    def browser(prof, width=1400, height=1000, hash_=''):
        ctx = crm_login.browser_context(br, viewport={'width': width, 'height': height})
        ctx.add_init_script("if(!sessionStorage.getItem('crm167')){localStorage.setItem('crm_me',%s);sessionStorage.setItem('crm167','1')}" % json.dumps(prof))
        pg = ctx.new_page(); pg.errs = []; pg.on('pageerror', lambda e: pg.errs.append(str(e))); pg.on('dialog', lambda dl: dl.accept())
        pg.goto(B + '/' + hash_); pg.wait_for_timeout(1500)
        return ctx, pg
    def settings(pg):
        pg.click('a.nav-item[href="#settingsPanel"]'); pg.wait_for_timeout(500)
        if pg.get_attribute('#settingsTabs [data-tab=profil]', 'aria-selected') != 'true': pg.click('#settingsTabs [data-tab=profil]'); pg.wait_for_timeout(300)
    box = lambda pg, name: pg.locator(f'#crmMyMenu input[data-mm-name="{name}"]')
    shown = lambda pg, href: pg.locator(f'.sidebar a.nav-item[href="{href}"]').evaluate_all('x=>x.filter(a=>a.offsetParent!==null).map(a=>a.dataset.qkind||"")')
    labels = lambda pg: pg.eval_on_selector_all('.sidebar .nav-label', 'x=>x.filter(e=>e.offsetParent!==null).map(e=>e.textContent.trim())')

    print('1) Afsnittet Min menu (administrator):')
    ctxA, pg = browser(ADMIN); settings(pg)
    txt = pg.inner_text('#crmMyMenuBlock')
    check('Min menu' in txt and 'Det ændrer ikke, hvad du har adgang til.' in txt and 'Valget gemmes på din profil (Anna).' in txt
          and 'Indstillinger vises altid, så du kan finde tilbage hertil.' in txt, 'Overskrift, hjælpetekst, linje om gemning og fast linje om Indstillinger')
    cats = pg.eval_on_selector_all('#crmMyMenu .mm-l0', 'x=>x.map(e=>e.innerText.trim())')
    check(cats == ['Overblik', 'Fornyelser', 'Øvrige data', 'Renewal Tilbud', 'Cisco EA Team'], f'Kategorierne i menuens rækkefølge, skrevet som almindelige ord ({cats})')
    check(pg.locator('#crmMyMenu input[data-mm-name="Indstillinger"]').count() == 0, 'Indstillinger står ikke på listen (kan ikke skjules)')
    check(pg.locator('#crmMyMenu .mm-l2 input[data-mm-name="PMC-ark"]').count() == 1, 'PMC-ark står som underpunkt til Fornyelsesoverblik')
    check(pg.locator('#crmCollectionPref').is_hidden(), 'Det gamle flueben "Vis Dataindsamling og Kundekartotek" er erstattet af Min menu (ejerens beslutning)')
    for t in ('data', 'system', 'brugere'):   # review PR #170: Min menu hører kun til fanen Min profil
        pg.click(f'#settingsTabs [data-tab={t}]'); pg.wait_for_timeout(300)
        check(pg.locator('#crmMyMenuBlock').is_hidden(), f'Min menu vises ikke på fanen "{t}"')
    pg.click('#settingsTabs [data-tab=profil]'); pg.wait_for_timeout(300)
    check(pg.locator('#crmMyMenuBlock').is_visible(), 'Min menu vises igen på fanen Min profil')

    print('2) Skjul hele kategorien Cisco EA Team:')
    box(pg, 'Cisco EA Team').click(); pg.wait_for_timeout(700)
    check(all(not box(pg, n).is_checked() for n in ('Cisco EA Team', 'EA-kunder (test)', 'Opret EA-tilbud', 'Gemte EA-tilbud')), 'Kategoriens flueben fjerner alle dens punkters flueben')
    check('CISCO EA TEAM' not in labels(pg) and shown(pg, '#eaaPanel') == [] and 'ea' not in shown(pg, '#createPanel'),
          f'Overskriften og alle punkter er væk fra venstremenuen – ingen tom gruppe ({labels(pg)})')
    check(sorted(hidden(ADMIN)) == sorted(EA), f'Valget er gemt på Annas profil ({hidden(ADMIN)})')
    check('Cisco EA Team er skjult i menuen' in pg.inner_text('#crmAnnounce'), 'Ændringen læses op')
    st, _ = call('GET', '/api/quotes', profile=ADMIN)
    check(st == 200 and call('GET', '/api/me', profile=ADMIN)[1]['profile']['is_admin'], 'Administratorens adgang og status er uændret')

    print('3) Enkeltpunkt og delvist valgt:')
    box(pg, 'Opret EA-tilbud').click(); pg.wait_for_timeout(600)
    mixed = box(pg, 'Cisco EA Team').evaluate('e=>[e.indeterminate,e.getAttribute("aria-checked")]')
    check(mixed == [True, 'mixed'], f'Kategorien står som delvist valgt ({mixed})')
    check('CISCO EA TEAM' in labels(pg) and shown(pg, '#createPanel') == ['renewal', 'ea'] and shown(pg, '#eaaPanel') == [],
          'Kun Opret EA-tilbud vises under Cisco EA Team')
    box(pg, 'Cisco EA Team').click(); pg.wait_for_timeout(600)
    check(box(pg, 'Cisco EA Team').is_checked() and shown(pg, '#eaaPanel') == [''] and hidden(ADMIN) == [], 'Klik på et delvist flueben viser alle punkterne')
    box(pg, 'PMC-ark').click(); pg.wait_for_timeout(600)
    check(shown(pg, '#pmcPanel') == [] and shown(pg, '#ciscoServicePanel') == [''] and hidden(ADMIN) == ['pmcPanel'], 'Et enkelt underpunkt (PMC-ark) kan skjules')
    m2 = box(pg, 'Fornyelsesoverblik').evaluate('e=>e.indeterminate')
    check(m2 and box(pg, 'Fornyelser').evaluate('e=>e.indeterminate'), 'Fornyelsesoverblik og kategorien Fornyelser står som delvist valgt')

    print('4) Tastatur:')
    box(pg, 'PMC-ark').focus(); pg.keyboard.press('Space'); pg.wait_for_timeout(600)
    check(hidden(ADMIN) == [] and pg.evaluate("document.activeElement.dataset.mm") == 'pmcPanel', 'Mellemrum sætter fluebenet igen, og fokus bliver på fluebenet')
    pg.keyboard.press('Shift+Tab')
    check(pg.evaluate("document.activeElement.dataset.mmName") == 'Fornyelsesoverblik', 'Shift+Tab går til det forrige flueben (læserækkefølge)')

    print('5) Den åbne side skjules – og direkte link:')
    box(pg, 'Kundekartotek').click(); pg.wait_for_timeout(500)
    pg.goto(B + '/#customerPanel'); pg.reload(); pg.wait_for_timeout(1800)
    note = pg.locator('#crmMenuNote')
    check(not pg.url.endswith('#customerPanel') and note.is_visible() and 'Siden Kundekartotek er skjult i din menu.' in note.inner_text()
          and 'Indstillinger → Min profil → Min menu' in note.inner_text(), f'Direkte link til en skjult side åbner den første synlige side med en note ({pg.url[-16:]})')
    pg.click('#crmMenuNoteGo'); pg.wait_for_timeout(800)
    check(pg.url.endswith('#settingsPanel') and pg.locator('#crmMyMenuBlock').is_visible() and pg.evaluate("document.activeElement.closest('#crmMyMenu')!==null"),
          '"Gå til Min menu" åbner Indstillinger → Min profil med fokus i Min menu')

    print('6) Genåbning, anden browser og profilskift:')
    pg.reload(); pg.wait_for_timeout(1500)
    check(shown(pg, '#customerPanel') == [], 'Valget gælder efter genåbning')
    ctx2, pg2 = browser(ADMIN)
    check(shown(pg2, '#customerPanel') == [] and shown(pg2, '#pmcPanel') == [''], 'Samme valg i en anden browser')
    ctx2.close()
    ctxC, pgc = browser(OTHER)
    check(pgc.locator('.sidebar [data-crm-menu]').count() == 0 and shown(pgc, '#pmcPanel') == [''], 'Carl påvirkes ikke af Annas valg')
    check(hidden(OTHER) == [], 'Carl har intet gemt valg')
    ctxC.close()

    print('6b) Kun den ene tilbudstype skjult (review PR #170):')
    pg.click('.sidebar a.nav-item[href="#managePanel"][data-qkind=ea]'); pg.wait_for_timeout(800)
    call('POST', '/api/me/menu', {'hidden': ['managePanel@ea']}, ADMIN)
    pg.reload(); pg.wait_for_timeout(1800)
    note = pg.locator('#crmMenuNote')
    check(shown(pg, '#managePanel') == ['renewal'] and note.is_visible() and 'Siden Gemte EA-tilbud er skjult i din menu.' in note.inner_text(),
          f'Skjult Gemte EA-tilbud (mens Gemte tilbud vises): siden åbnes ikke, og noten vises ({pg.url[-14:]})')
    call('POST', '/api/me/menu', {'reset': True}, ADMIN)
    pg.reload(); pg.wait_for_timeout(1500)
    pg.click('.sidebar a.nav-item[href="#managePanel"][data-qkind=renewal]'); pg.wait_for_timeout(600)
    call('POST', '/api/me/menu', {'hidden': ['managePanel@ea']}, ADMIN)
    pg.reload(); pg.wait_for_timeout(1800)
    check(pg.url.endswith('#managePanel') and pg.locator('#crmMenuNote').count() == 0, 'Gemte tilbud (Renewal) åbner som normalt, når kun EA-varianten er skjult')
    call('POST', '/api/me/menu', {'reset': True}, ADMIN)
    pg.reload(); pg.wait_for_timeout(1500)

    print('7) Alt skjult: Indstillinger kan altid nås, og Gendan standard:')
    settings(pg)
    for c in ('Overblik', 'Fornyelser', 'Øvrige data', 'Renewal Tilbud', 'Cisco EA Team'):
        for _ in range(2):   # et delvist valgt flueben viser først alle punkterne; næste klik skjuler dem
            if box(pg, c).is_checked() or box(pg, c).evaluate('e=>e.indeterminate'): box(pg, c).click(); pg.wait_for_timeout(300)
    vis = pg.eval_on_selector_all('.sidebar .nav-item', 'x=>x.filter(a=>a.offsetParent!==null).map(a=>a.getAttribute("href"))')
    check(vis == ['#settingsPanel'] and labels(pg) == ['ADMINISTRATION'], f'Alt skjult: kun Indstillinger står i menuen ({vis})')
    pg.goto(B + '/#homePanel'); pg.reload(); pg.wait_for_timeout(1800)
    check(pg.url.endswith('#settingsPanel') and pg.locator('#crmMenuNote').is_visible(), 'Genåbnes en skjult side, når alt er skjult, åbnes Indstillinger med noten')
    settings(pg); pg.click('#crmMyMenuReset'); pg.wait_for_timeout(700)
    check(hidden(ADMIN) == [] and len(pg.eval_on_selector_all('.sidebar .nav-item', 'x=>x.filter(a=>a.offsetParent!==null)')) > 15,
          'Gendan standard viser hele menuen igen efter profilens rettigheder')
    check('Standardmenuen vises' in pg.inner_text('#crmAnnounce'), 'Gendannelsen læses op')
    st, _ = call('GET', '/api/me/cols?view=renewal', profile=ADMIN)
    check(st == 200, 'Kolonnevalg er urørt af Gendan standard (egen nøgle)')
    check(not pg.errs, f'Ingen JS-fejl ({pg.errs[:2]})')
    ctxA.close()

    print('8) Almindelig bruger (Bo) og adgang:')
    ctxB, pgb = browser(REN); settings(pgb)
    mine = pgb.eval_on_selector_all('#crmMyMenu .mm-l1 input, #crmMyMenu .mm-l2 input', 'x=>x.map(e=>e.dataset.mm)')
    perm = pgb.eval_on_selector_all('.sidebar .nav-item[data-crm-perm]', 'x=>x.map(a=>a.getAttribute("href").slice(1)+(a.dataset.qkind?"@"+a.dataset.qkind:"")).filter(k=>k!=="settingsPanel")')
    check(mine == perm and 'eaaPanel' not in mine and len(mine) < 18, f'Bo ser kun de punkter, han har adgang til ({len(mine)} af 18; ikke EA-kunder)')
    box(pgb, 'Renewal Tilbud').click(); pgb.wait_for_timeout(600)
    check('RENEWAL TILBUD' not in labels(pgb) and shown(pgb, '#basketPanel') == [], 'Skjult Renewal Tilbud skjuler også Gentegningskladder (#166)')
    st, _ = call('GET', '/api/baskets', profile=REN)
    check(st == 200, 'Bo har fortsat adgang til kladderne på serveren – menuvalget fjerner ingen adgang')
    call('POST', '/api/me/menu', {'hidden': []}, REN)
    st, _ = call('GET', '/api/eaa/cards', profile=REN)
    check(st == 403, f'Et menuvalg giver ingen ekstra adgang (EA-kunder afvises fortsat for Bo: {st})')

    print('8b) Profilskift i en anden fane – valget lander aldrig på en anden profil (review PR #170, AFL-170-4):')
    BO_MENU = ['customerPanel']
    call('POST', '/api/me/menu', {'reset': True}, ADMIN); call('POST', '/api/me/menu', {'hidden': BO_MENU}, REN)
    ctxT, pgt = browser(ADMIN); settings(pgt)
    who = lambda pg: pg.evaluate('(window.CRM_ME&&CRM_ME.profile&&CRM_ME.profile.name)||""')
    # (a) profilen skiftes uden at fanen opdager det (ingen storage-hændelse i samme fane) – klik og Gendan standard
    pgt.evaluate("localStorage.setItem('crm_me','Bo')"); box(pgt, 'Cisco EA Team').click(); pgt.wait_for_timeout(900)
    check(hidden(REN) == BO_MENU and hidden(ADMIN) == [], f'Et klik i en fane, der viser Anna, ændrer hverken Bos eller Annas valg ({hidden(REN)}, {hidden(ADMIN)})')
    check('Profilen er skiftet i en anden fane' in pgt.inner_text('#crmMyMenuBlock'), 'Fanen siger, at profilen er skiftet, og at intet er gemt')
    check(who(pgt) == 'Bo' and not box(pgt, 'Kundekartotek').is_checked(), f'Fanen henter den aktuelle profil (Bo) og hans menu igen ({who(pgt)})')
    pgt.evaluate("localStorage.setItem('crm_me','Anna')"); pgt.click('#crmMyMenuReset'); pgt.wait_for_timeout(900)
    check(hidden(REN) == BO_MENU and hidden(ADMIN) == [] and who(pgt) == 'Anna', 'Gendan standard efter profilskift nulstiller ingen af profilerne')
    # (b) profilskift i en anden fane (storage-hændelse): fanen viser straks den nye profils menu
    pgt.reload(); pgt.wait_for_timeout(1500); settings(pgt)
    pg2 = ctxT.new_page(); pg2.goto(B); pg2.wait_for_timeout(1200); pg2.evaluate("localStorage.setItem('crm_me','Bo')"); pgt.wait_for_timeout(1200)
    check(who(pgt) == 'Bo' and 'Valget gemmes på din profil (Bo).' in pgt.inner_text('#crmMyMenuBlock')
          and not box(pgt, 'Kundekartotek').is_checked(), 'Profilskift i en anden fane: Min menu viser straks Bos profil og valg')
    pg2.close()
    # (c) profilskift, mens et gem venter i kø: det ventende gem sendes ikke
    pgt.evaluate("localStorage.setItem('crm_me','Anna')"); pgt.reload(); pgt.wait_for_timeout(1500); settings(pgt)
    held = []; pgt.route('**/api/me/menu', lambda r: held.append(r))
    box(pgt, 'PMC-ark').click(); pgt.wait_for_timeout(300); box(pgt, 'Cisco EA Team').click(); pgt.wait_for_timeout(300)
    pgt.evaluate("localStorage.setItem('crm_me','Bo')"); held[0].continue_(); pgt.wait_for_timeout(1200)
    check(len(held) == 1 and hidden(ADMIN) == ['pmcPanel'] and hidden(REN) == BO_MENU,
          f'Kun gemmet fra før skiftet sendes (på Anna); det ventende sendes ikke til Bo ({len(held)}, {hidden(ADMIN)}, {hidden(REN)})')
    check(who(pgt) == 'Bo', 'Bagefter viser fanen den aktuelle profil (Bo)')
    pgt.unroute('**/api/me/menu')
    check(not pgt.errs, f'Ingen JS-fejl ({pgt.errs[:2]})')
    ctxT.close(); call('POST', '/api/me/menu', {'reset': True}, ADMIN); call('POST', '/api/me/menu', {'reset': True}, REN)

    print('9) Valgt rettighedsmodel uden profil og 375 px:')
    ctxN, pgn = browser(''); pgn.evaluate("localStorage.removeItem('crm_me')"); pgn.reload(); pgn.wait_for_timeout(1500); settings(pgn)
    check('Vælg din profil for at vælge din menu.' in pgn.inner_text('#crmMyMenuBlock') and pgn.locator('#crmMyMenu input:not([disabled])').count() == 0
          and pgn.locator('#showCollectionModules').count() == 1 and not pgn.locator('#crmCollectionPref').is_hidden(),
          'Uden profil: fluebenene er ikke aktive, og det gamle flueben vises som i dag')
    ctxN.close()
    ctxS, pgs = browser(ADMIN, width=375, height=800); settings(pgs)
    hs = pgs.eval_on_selector_all('#crmMyMenu .crm-opt', 'x=>x.map(e=>Math.round(e.getBoundingClientRect().height))')
    ind = pgs.eval_on_selector_all('#crmMyMenu .mm-l0,#crmMyMenu .mm-l1,#crmMyMenu .mm-l2', 'x=>[...new Set(x.map(e=>getComputedStyle(e).paddingLeft))]')
    sw = pgs.evaluate('[document.documentElement.scrollWidth,document.documentElement.clientWidth]')
    check(min(hs) >= 44 and sw[0] <= sw[1], f'375 px: hvert flueben mindst 44 px højt og ingen vandret rulning ({min(hs)}, {sw})')
    check(ind == ['0px', '20px', '40px'], f'Indrykning 20 px pr. niveau ({ind})')
    pgs.screenshot(path='shots/menu_167_375.png', full_page=True)
    check(not pgs.errs, f'Ingen JS-fejl ({pgs.errs[:2]})')
    ctxS.close()
    br.close()

print()
if fails: print(f'{len(fails)} FEJL'); sys.exit(1)
print('Alle kontroller bestået.')
