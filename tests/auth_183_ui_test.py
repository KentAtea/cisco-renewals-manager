"""#183 (v1.40.0, PR B): lokal login i brugerfladen efter designspec B + tillæg 1 og 2 – førstegangsopsætning, login med fejl og
ventetid, startkode og "Vælg din egen adgangskode", toplinjen (navn, Log ud, "Se som …" kun for administrator), båndet "Kun visning"
med låste knapper og "Tilbage til mig", advarsel før udløb (1 time) og automatisk log ud, Skift adgangskode under Min profil,
kolonnen Login og startkode-dialogen i Brugeradministration samt 375 px.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede brugere og koder.
Kør fra repo-roden: python tests/auth_183_ui_test.py"""
import crm_login as L
import os, sys, re
from playwright.sync_api import sync_playwright

B = L.B
PW = L.TEST_PASSWORD
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
os.makedirs('shots', exist_ok=True)

with sync_playwright() as p:
    br = p.chromium.launch()
    ctx = br.new_context(viewport={'width': 1400, 'height': 900})
    pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))

    print('1) Opsæt første administrator (kun uden konti):')
    pg.goto(B + '/'); pg.wait_for_timeout(1200)
    check(pg.is_visible('text=Gør programmet klar til teamet') and 'Trin 1 af 3' in pg.inner_text('main'), 'Guiden vises på en ny installation')
    check(pg.locator('.logos .atea').count() == 1 and pg.locator('.logos .cisco[alt="Cisco"]').count() == 1, 'Atea- og Cisco-logo på den mørke flade')
    check('renewalPanel' not in pg.content(), 'Login-siden indeholder ikke programmets kode')
    anna = pg.eval_on_selector('#emp', 's=>[...s.options].find(o=>o.textContent.includes("Anna")).value')
    pg.select_option('#emp', anna); pg.click('main button[type=submit]'); pg.wait_for_timeout(400)
    check('Trin 2 af 3' in pg.inner_text('main') and 'ANDA – Anna' in pg.inner_text('main'), 'Trin 2: valgt administrator vises')
    pg.fill('#a1', 'for kort'); pg.fill('#a2', 'for kort'); pg.click('main button[type=submit]'); pg.wait_for_timeout(300)
    check(pg.evaluate('document.activeElement.id') == 'a1' and 'Mindst 15 tegn (du har 8)' in pg.inner_text('#regler'), 'For kort: fokus i feltet, reglen vises')
    pg.click('[data-for=a1]')
    check(pg.get_attribute('#a1', 'type') == 'text' and pg.get_attribute('[data-for=a1]', 'aria-pressed') == 'true', 'Vis/Skjul skifter feltets type og aria-pressed')
    pg.fill('#a1', PW); pg.fill('#a2', PW); pg.wait_for_timeout(100)
    check(pg.locator('#regler li.ok').count() == 3, 'Alle tre regler opfyldt')
    pg.click('main button[type=submit]'); pg.wait_for_timeout(2500)
    check(pg.is_visible('#homePanel') and 'Du er administrator' in pg.inner_text('body'), 'Lander på Min side med beskeden om Brugeradministration')
    L._sids['Anna'] = next(c['value'] for c in ctx.cookies() if c['name'] == 'crm_session')

    print('2) Toplinjen: navn og Log ud – profilskifteren er væk:')
    bar = pg.inner_text('#crmProfileBar')
    check('Anna (ANDA)' in bar and 'Log ud' in bar and 'Se som' in bar and 'TESTSIMULERING' not in pg.inner_text('body'), f'Navn, "Se som …" og Log ud ({bar!r})')
    check(not pg.is_visible('#homeMe') and pg.locator('#crmProfileSel').count() == 0, 'Ingen testprofil-skifter')

    print('3) Brugeradministration: kolonnen Login, Opret login og startkode-dialogen:')
    pg.click('a.nav-item[href="#settingsPanel"]'); pg.click('#settingsTabs [data-tab="brugere"]'); pg.wait_for_timeout(1800)
    rows = pg.eval_on_selector_all('#uaList [data-uid]', 'x=>x.map(e=>e.innerText)')
    check(any('Anna' in r and 'Login: Aktiv' in r for r in rows) and any('Bo' in r and 'Intet login' in r for r in rows), 'Login-status pr. bruger')
    bo_id = pg.eval_on_selector_all('#uaList [data-uid]', 'x=>x.find(e=>e.innerText.includes("Bo")).dataset.uid')
    pg.click(f'[data-uid="{bo_id}"]'); pg.wait_for_timeout(1200)
    pg.click('#crmLoginBtn'); pg.wait_for_timeout(1500)
    code = pg.inner_text('#crmCode').strip()
    check(re.fullmatch(r'[A-Z2-9]{4}(-[A-Z2-9]{4}){3}', code) and not set(code) & set('01OIL'), f'Startkode i fire grupper uden forvekslelige tegn ({code})')
    check(pg.evaluate('document.activeElement.id') == 'crmCodeCopy' and 'Koden vises kun nu.' in pg.inner_text('dialog.crm-auth-dlg'), 'Fokus på Kopiér, advarslen om udlevering')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(300)
    check(pg.is_visible('dialog.crm-auth-dlg'), 'Escape lukker ikke dialogen (koden ville gå tabt)')
    pg.click('#crmCodeClose'); pg.wait_for_timeout(1500)
    check('Venter på første login' in pg.inner_text(f'[data-uid="{bo_id}"]'), 'Bo: "Venter på første login"')

    print('4) Bo logger ind med startkoden og vælger sin egen adgangskode:')
    c2 = br.new_context(viewport={'width': 1300, 'height': 850}); b2 = c2.new_page(); b2.on('pageerror', lambda e: errs.append(str(e)))
    b2.goto(B + '/'); b2.wait_for_timeout(800)
    check(b2.evaluate('document.activeElement.id') == 'ini', 'Fokus i Initialer')
    b2.fill('#ini', 'BOHE'); b2.fill('#pw', 'helt forkert kode her'); b2.press('#pw', 'Enter'); b2.wait_for_timeout(1500)
    err1 = b2.inner_text('#msg')
    b2.fill('#ini', 'ZZZZ'); b2.fill('#pw', 'helt forkert kode her'); b2.press('#pw', 'Enter'); b2.wait_for_timeout(1500)
    check(err1 == b2.inner_text('#msg') and 'passer ikke' in err1 and b2.input_value('#pw') == '' and b2.input_value('#ini') == 'ZZZZ',
          'Samme fejltekst for kendte og ukendte initialer; kodefeltet tømmes, initialerne bevares')
    b2.fill('#ini', 'bohe'); b2.fill('#pw', code.lower()); b2.press('#pw', 'Enter'); b2.wait_for_timeout(2500)
    check('Vælg din egen adgangskode' in b2.inner_text('main') and 'Velkommen, Bo' in b2.inner_text('aside'), 'Startkode: kun "Vælg din egen adgangskode"')
    b2.goto(B + '/#renewalPanel'); b2.wait_for_timeout(1000)
    check('Vælg din egen adgangskode' in b2.inner_text('main'), 'Ingen anden side kan åbnes før koden er valgt')
    b2.fill('#n1', 'Bos egen lange opdigtede kode'); b2.fill('#n2', 'Bos egen lange opdigtede kode'); b2.click('main button[type=submit]'); b2.wait_for_timeout(2500)
    check(b2.is_visible('#homePanel') and 'Bo (BOHE)' in b2.inner_text('#crmProfileBar') and not b2.locator('#crmViewAs').count(), 'Bo er inde; ingen "Se som …" for en almindelig bruger')

    print('5) "Se som …": båndet, låste knapper og Tilbage til mig:')
    pg.click('a.nav-item[href="#homePanel"]'); pg.wait_for_timeout(600)
    pg.click('#crmViewAs'); pg.wait_for_timeout(800)
    check(pg.evaluate('document.activeElement.id') == 'crmVaQ' and 'Anna' not in pg.inner_text('#crmVaList'), 'Vinduet: fokus i søgefeltet, uden en selv')
    pg.fill('#crmVaQ', 'zzz'); check('Ingen medarbejdere matcher «zzz».' in pg.inner_text('#crmVaList'), 'Ingen træf: besked')
    pg.fill('#crmVaQ', 'bohe'); pg.keyboard.press('Enter'); pg.wait_for_timeout(2500)
    band = pg.inner_text('.crm-va')
    check('Du ser programmet som Bo (BOHE)' in band and 'Kun visning' in band, 'Båndet "Kun visning" vises')
    check(pg.evaluate('document.activeElement.id') == 'crmVaBack', 'Fokus på Tilbage til mig')
    pg.keyboard.press('Tab'); pg.keyboard.press('Shift+Tab')
    check('Anna (ANDA)' in pg.inner_text('#crmProfileBar') and not pg.locator('#crmViewAs').count(), 'Toplinjen viser stadig administratoren; "Se som …" skjult under skiftet')
    check('· Bo' in pg.inner_text('#homePanel h2'), 'Sidens overskrift får navnet')
    pg.click('a.nav-item[href="#settingsPanel"]'); pg.click('#settingsTabs [data-tab="profil"]'); pg.wait_for_timeout(800)
    lk = pg.locator('.crm-locked:visible').first
    check(pg.locator('.crm-locked:visible').count() >= 1 and lk.get_attribute('aria-disabled') == 'true', 'Knapper, der gemmer, er låst (aria-disabled)')
    lk.click(force=True); pg.wait_for_timeout(500)
    check('Du kan ikke ændre noget, mens du ser programmet som Bo.' in pg.inner_text('body'), 'Tryk på låst knap: infoboksen')
    st = pg.evaluate("fetch('/api/me/menu',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({hidden:[]})}).then(r=>r.status)")
    check(st == 403, 'Et kald, der gemmer, sendes ikke (403 og samme infoboks)')
    check(pg.locator('#crmPwCard').count() == 0, 'Skift adgangskode vises ikke under skiftet')
    pg.screenshot(path='shots/auth_183_viewas.png')

    print('5b) Visning virker under "Se som …": Nulstil filtre og kolonnevalg uden at gemme (review AFL-192-2, fund 2):')
    saved = []; pg.on('request', lambda r: saved.append(r.url) if r.method == 'POST' and '/api/me/cols' in r.url else None)
    bo_cols = L.call('GET', '/api/me/cols?view=renewal', profile='Bo')[1]
    heads = lambda: pg.eval_on_selector_all('#rnTable thead th', 'x=>x.filter(e=>getComputedStyle(e).display!=="none").map(e=>e.textContent.replace("▾","").trim())')
    pg.click('a.nav-item[href="#renewalPanel"]'); pg.wait_for_timeout(1800)
    pg.fill('#rnQ', 'TESTKUNDE'); pg.wait_for_timeout(900)
    check(pg.locator('#rnReset.crm-locked').count() == 0, 'Fornyelsesoverblik: Nulstil er ikke låst')
    pg.click('#rnReset'); pg.wait_for_timeout(900)
    check(pg.input_value('#rnQ') == '' and pg.locator('#renewalPanel .crm-ro-box').count() == 0, 'Nulstil rydder filtrene – ingen infoboks')
    h0 = heads(); pg.click('#rnCols'); pg.uncheck('#rnColsMenu input[data-col=kam]'); pg.wait_for_timeout(600)
    check('KAM' in h0 and 'KAM' not in heads(), 'Kolonnevalg ændrer skærmen')
    pg.click('#rnColsMenu [data-cols-reset]'); pg.wait_for_timeout(600)
    check(heads() == h0 and pg.locator('#rnColsMenu [data-cols-reset].crm-locked').count() == 0, 'Gendan standard virker på skærmen')
    check(not saved and L.call('GET', '/api/me/cols?view=renewal', profile='Bo')[1] == bo_cols and pg.locator('#renewalPanel .crm-ro-box').count() == 0,
          'Intet kolonnevalg sendt eller gemt på Bos profil – og ingen infoboks')
    pg.keyboard.press('Escape')
    pg.click('a.nav-item[href="#subPanel"]'); pg.wait_for_timeout(1800)
    pg.fill('#subSearch', 'TESTKUNDE'); pg.wait_for_timeout(900)
    check(pg.locator('#subReset.crm-locked').count() == 0, 'Subscriptions: "Nulstil filtre" er ikke låst')
    pg.click('#subReset'); pg.wait_for_timeout(900)
    check(pg.input_value('#subSearch') == '' and pg.locator('#subPanel .crm-ro-box').count() == 0, 'Subscriptions: filtrene nulstilles – ingen infoboks')
    pg.click('#crmVaBack'); pg.wait_for_timeout(2500)
    check(pg.locator('.crm-va').count() == 0 and pg.locator('#crmViewAs').count() == 1, 'Tilbage til mig: båndet er væk')

    print('6) Skift adgangskode under Min profil:')
    pg.click('a.nav-item[href="#settingsPanel"]'); pg.click('#settingsTabs [data-tab="profil"]'); pg.wait_for_timeout(800)
    pg.fill('#crmPwCur', 'forkert nuværende kode'); pg.fill('#crmPwNew', 'Annas nye lange opdigtede kode'); pg.fill('#crmPwNew2', 'Annas nye lange opdigtede kode')
    pg.click('#crmPwSave'); pg.wait_for_timeout(2000)
    check('Den nuværende adgangskode passer ikke.' in pg.inner_text('#crmPwCard'), 'Forkert nuværende kode: rød tekst')
    pg.fill('#crmPwCur', PW); pg.click('#crmPwSave'); pg.wait_for_timeout(2500)
    check('Din adgangskode er skiftet.' in pg.inner_text('#crmPwCard') and pg.evaluate("fetch('/api/me').then(r=>r.status)") == 200, 'Skiftet – her forbliver man logget ind')
    L._sids['Anna'] = next(c['value'] for c in ctx.cookies() if c['name'] == 'crm_session')
    pg.fill('#crmPwCur', 'Annas nye lange opdigtede kode'); pg.fill('#crmPwNew', PW); pg.fill('#crmPwNew2', PW); pg.click('#crmPwSave'); pg.wait_for_timeout(2500)
    L._sids['Anna'] = next(c['value'] for c in ctx.cookies() if c['name'] == 'crm_session')

    print('7) Advarsel før udløb og automatisk log ud (1 time uden brug):')
    c3 = br.new_context(viewport={'width': 1300, 'height': 850}); L.login_context(c3, 'Bo'); b3 = c3.new_page()
    # Serverens svar på /api/auth/state følger testens falske ur (serveren selv bruger det rigtige ur): ingen brug → 110 sek. tilbage
    srv = {'state': '{"logged_in": true, "idle_left": 110, "absolute_left": 20000, "setup_needed": false}'}
    b3.route('**/api/auth/state', lambda r: r.fulfill(status=200, content_type='application/json', body=srv['state']))
    b3.clock.install(); b3.goto(B + '/'); b3.wait_for_timeout(1500)
    b3.clock.run_for('57:50')
    check(not b3.locator('[role=alertdialog]').count(), 'Ingen advarsel før 58 minutter')
    b3.clock.run_for('00:20')
    check(b3.locator('[role=alertdialog]').count() == 1 and 'Du bliver snart logget ud' in b3.inner_text('[role=alertdialog]')
          and b3.evaluate('document.activeElement.id') == 'crmIdleGo', 'Advarsel efter 58 min. med fokus på Fortsæt')
    b3.keyboard.press('Escape'); b3.clock.run_for('00:02'); b3.wait_for_timeout(600)
    check(not b3.locator('[role=alertdialog]').count(), 'Escape = Fortsæt')
    srv['state'] = '{"logged_in": false, "expired": "idle", "setup_needed": false}'   # nu udløbet på serveren
    L.raw('POST', '/api/auth/logout', {}, sid=next(c['value'] for c in c3.cookies() if c['name'] == 'crm_session'))   # serveren afviser nu også sessionen
    b3.clock.run_for('59:59'); b3.wait_for_timeout(3000)
    check('/?ud=idle' in b3.url or 'ikke var i brug i 1 time' in b3.inner_text('body'), f'Efter 1 time uden brug: logget ud med infoboksen ({b3.url})')
    check('Du blev logget ud, fordi programmet ikke var i brug i 1 time.' in b3.inner_text('body'), 'Login-siden forklarer hvorfor')
    L.forget('Bo')

    print('7b) Flere faner deler login (review AFL-192-2, fund 1):')
    c4 = br.new_context(viewport={'width': 1300, 'height': 850}); L.login_context(c4, 'Bo')
    ta = c4.new_page(); ta.goto(B + '/'); ta.wait_for_timeout(1200)
    tb = c4.new_page(); tb.clock.install(); tb.goto(B + '/'); tb.wait_for_timeout(1500)
    calls = []; tb.on('request', lambda r: calls.append(r.url.split('8765')[1]) if '/api/auth/' in r.url else None)
    tb.clock.run_for('58:10'); tb.wait_for_timeout(1500)
    check(not tb.locator('[role=alertdialog]').count() and '/api/auth/state' in calls, 'En ubrugt fane spørger serveren før advarslen – ingen advarsel, når sessionen er i brug')
    tb.clock.run_for('02:10'); tb.wait_for_timeout(2000)
    check('/api/auth/logout' not in calls and B + '/' == tb.url.split('#')[0] and ta.evaluate("fetch('/api/me').then(r=>r.status)") == 200,
          'Ved fanens egen frist: intet log ud – den anden fane er stadig logget ind')
    L.raw('POST', '/api/auth/logout', {}, sid=next(c['value'] for c in c4.cookies() if c['name'] == 'crm_session'))   # den fælles session udløber på serveren
    tb.route('**/api/auth/state', lambda r: r.fulfill(status=200, content_type='application/json', body='{"logged_in": false, "expired": "idle", "setup_needed": false}'))
    tb.clock.run_for('01:00:10'); tb.wait_for_timeout(2500)
    check('ikke var i brug i 1 time' in tb.inner_text('body') and '/api/auth/logout' not in calls, 'Er den fælles session udløbet på serveren: login-siden med årsagen (ingen log ud fra siden)')
    c4.close()

    print('8) Log ud og ventetid efter forkerte forsøg:')
    b2.click('#crmLogout'); b2.wait_for_timeout(1500)
    check('Du er logget ud.' in b2.inner_text('body') and b2.evaluate("fetch('/api/me').then(r=>r.status)") == 401, 'Log ud: besked, og sessionen er slettet')
    for i in range(5):
        b2.fill('#ini', 'GUSO'); b2.fill('#pw', 'forkert kode nummer %d' % i); b2.click('#lb'); b2.wait_for_timeout(900)
    check(b2.is_disabled('#lb') and 'Vent' in b2.inner_text('#lb') and 'For mange forkerte forsøg.' in b2.inner_text('#msg'), 'Ventetid: knappen viser "Vent m:ss"')

    print('9) 375 px:')
    m = br.new_context(viewport={'width': 375, 'height': 800}); mp = m.new_page(); mp.goto(B + '/'); mp.wait_for_timeout(800)
    check(mp.evaluate('document.documentElement.scrollWidth') <= 375 and mp.is_visible('.bandnavn'), 'Login: mørkt bånd øverst, ingen vandret rulning')
    L.login_context(m, ''); mp.goto(B + '/'); mp.wait_for_timeout(1500)
    L.call('POST', '/api/auth/view-as', {'employee_id': int(bo_id)})
    mp.reload(); mp.wait_for_timeout(2000)
    bw = mp.eval_on_selector('#crmVaBack', 'b=>[b.getBoundingClientRect().width,b.getBoundingClientRect().height]')
    check(bw[1] >= 44 and bw[0] >= 300, f'Bånd: Tilbage til mig i fuld bredde, mindst 44 px ({bw})')
    mp.screenshot(path='shots/auth_183_375.png'); L.call('POST', '/api/auth/view-as/stop')

    check(not errs, f'Ingen JavaScript-fejl ({errs[:2]})')
    br.close()

print('\nRESULTAT:', 'ALT OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
