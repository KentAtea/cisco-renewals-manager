"""#190 (stil B, PR A): rammen med tastatur – "Gå til indhold", skuffen på smal skærm, "Se som …" åbnet fra skuffen
(regression for review AFL-193-2 / Codex: skuffens fokusfælde må ikke trække fokus ud af dialogen) og Hjælp (?) i toplinjen
(ejerens beslutning 31-10-2026 på #190): kort vejledning, der kun bruger den eksisterende navigation, tastatur og fokus ved
åbning og lukning, og som kun viser områder, profilen kan se. Ingen data ændres (Se som … er kun visning).
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede brugere
(Anna = administrator, Bo = Renewal). Kør fra repo-roden: python tests/stilb_190_ui_test.py"""
import crm_login   # #183: testene logger ind som de opdigtede brugere
import os, sys
from playwright.sync_api import sync_playwright

B = 'http://127.0.0.1:8765'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
crm_login.sid('Bo')   # Bo får login, så "Se som …" har en anden aktiv medarbejder at vælge
active = lambda pg: pg.evaluate("(()=>{const a=document.activeElement;return a?(a.id||a.getAttribute('href')||a.tagName):''})()")
in_ = lambda pg, sel: pg.evaluate(f"!!(document.activeElement&&document.activeElement.closest('{sel}'))")

os.makedirs('shots', exist_ok=True)
with sync_playwright() as p:
    br = p.chromium.launch()

    print('1) Smal skærm (375 px): "Se som …" åbnet fra skuffen kan betjenes med tastatur:')
    ctx = crm_login.browser_context(br, viewport={'width': 375, 'height': 800})
    pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.goto(B + '/'); pg.wait_for_timeout(1500)
    pg.keyboard.press('Tab')
    check(active(pg) == '#crmMain' or pg.evaluate("document.activeElement.classList.contains('crm-skip')"), f'Første Tab går til "Gå til indhold" ({active(pg)})')
    pg.focus('#crmMenuBtn'); pg.keyboard.press('Enter'); pg.wait_for_timeout(400)
    check(pg.get_attribute('#crmMenuBtn', 'aria-expanded') == 'true' and in_(pg, '.sidebar'), 'Menu åbner skuffen med fokus i skuffen')
    pg.focus('#crmViewAs'); pg.keyboard.press('Enter'); pg.wait_for_selector('.crm-va-pop #crmVaQ', timeout=5000); pg.wait_for_timeout(300)
    check(active(pg) == 'crmVaQ', f'Dialogen åbner med fokus i søgefeltet ({active(pg)})')
    for _ in range(3): pg.keyboard.press('Tab')
    check(in_(pg, '.crm-va-pop'), f'Tab bliver i dialogen – skuffen trækker ikke fokus væk ({active(pg)})')
    pg.keyboard.press('Shift+Tab')
    check(in_(pg, '.crm-va-pop'), f'Shift+Tab bliver også i dialogen ({active(pg)})')
    r = pg.evaluate("(()=>{const b=document.querySelector('.crm-va-pop').getBoundingClientRect();return [b.left,b.right,b.top,b.bottom,innerWidth,innerHeight]})()")
    check(r[0] >= 0 and r[1] <= r[4] and r[2] >= 0 and r[3] <= r[5] + 1, f'Dialogen står helt inden for skærmen ({[round(x) for x in r]})')
    pg.focus('#crmVaQ'); pg.keyboard.type('Bo'); pg.wait_for_timeout(200)
    check(pg.locator('.crm-va-pop [role=option]').count() >= 1 and 'Bo' in pg.inner_text('.crm-va-pop [role=option][aria-selected=true]'),
          'Søgning med tastaturet viser Bo som valgt')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(300)
    check(pg.locator('.crm-va-pop').count() == 0 and active(pg) == 'crmViewAs' and pg.get_attribute('#crmMenuBtn', 'aria-expanded') == 'true',
          f'Escape lukker kun dialogen; fokus tilbage på "Se som …", skuffen er stadig åben ({active(pg)})')
    pg.keyboard.press('Enter'); pg.wait_for_selector('.crm-va-pop #crmVaQ', timeout=5000); pg.wait_for_timeout(200)
    pg.keyboard.type('Bo'); pg.wait_for_timeout(200); pg.keyboard.press('Enter'); pg.wait_for_timeout(2500)
    check(pg.is_visible('.crm-va') and 'Bo' in pg.inner_text('.crm-va'), 'Enter vælger Bo: båndet "Kun visning" vises (kun visning, intet gemt)')
    pg.screenshot(path='shots/stilb_190_viewas_375.png')
    pg.click('#crmVaBack'); pg.wait_for_timeout(2000)
    check(pg.locator('.crm-va').count() == 0, '"Tilbage til mig" virker')
    sw = pg.evaluate('[document.documentElement.scrollWidth, innerWidth]')
    check(sw[0] <= sw[1], f'Ingen vandret rulning ({sw})')

    print('1b) #357: "Se som …" står inden for skærmen, uanset hvor knappen står (uafhængigt af dato og sæsonpynt):')
    inside = "(()=>{const b=document.querySelector('.crm-va-pop').getBoundingClientRect(),k=document.getElementById('crmViewAs').getBoundingClientRect();return [b.left,b.right,b.top,b.bottom,innerWidth,innerHeight,k.top,k.bottom]})()"
    for vw, vh, push, label in ((1280, 800, 0, 'bred skærm, knappen i toplinjen'), (375, 800, 0, 'smal skærm, knappen i skuffen'),
                                (375, 800, 'low', 'knappen tæt på nederste kant'), (375, 420, 'low', 'lav skærm (375 × 420)')):
        ctx2 = crm_login.browser_context(br, viewport={'width': vw, 'height': vh})
        q = ctx2.new_page(); e2 = []; q.on('pageerror', lambda e: e2.append(str(e)))
        q.goto(B + '/'); q.wait_for_timeout(1500)
        if vw < 768: q.focus('#crmMenuBtn'); q.keyboard.press('Enter'); q.wait_for_timeout(400)
        if push == 'low':   # skub knappen ned, som julepynten gør – til ca. 40 px over nederste kant
            q.evaluate("(()=>{const k=document.getElementById('crmViewAs');const d=innerHeight-40-k.getBoundingClientRect().bottom;if(d>0)k.style.marginTop=d+'px'})()")
        q.focus('#crmViewAs'); q.keyboard.press('Enter'); q.wait_for_selector('.crm-va-pop #crmVaQ', timeout=5000); q.wait_for_timeout(300)
        r = q.evaluate(inside)
        check(r[0] >= 0 and r[1] <= r[4] and r[2] >= 0 and r[3] <= r[5] + 1, f'{label}: dialogen står helt inden for skærmen ({[round(x) for x in r]})')
        if push == 'low' and vh == 800:
            check(r[3] <= r[6] + 1, f'{label}: dialogen åbner over knappen ({[round(x) for x in r]})')
        if vw > 768:
            check(r[2] >= r[7], f'{label}: dialogen åbner under knappen, når der er plads ({[round(x) for x in r]})')
        if vh == 420:
            sh = q.evaluate("(()=>{const b=document.querySelector('.crm-va-pop');return [b.scrollHeight,b.clientHeight]})()")
            check(q.evaluate("document.activeElement.id") == 'crmVaQ', 'Lav skærm: søgefeltet har fokus og kan bruges')
            print(f'       (dialogens indhold {sh[0]} px, synligt {sh[1]} px – resten nås ved at rulle i dialogen)')
        q.keyboard.press('Escape'); q.wait_for_timeout(200)
        check(q.locator('.crm-va-pop').count() == 0 and not e2, f'{label}: Escape lukker, ingen JS-fejl ({e2})')
        ctx2.close()

    print('2) Hjælp (?) på smal skærm:')
    check(pg.is_visible('#crmHelpBtn'), 'Hjælp (?) kan nås i det mørke bånd')
    pg.focus('#crmHelpBtn'); pg.keyboard.press('Enter'); pg.wait_for_timeout(400)
    check(pg.is_visible('#crmHelpDlg') and in_(pg, '#crmHelpDlg'), 'Vejledningen åbner med fokus i dialogen')
    r = pg.evaluate("(()=>{const b=document.getElementById('crmHelpDlg').getBoundingClientRect();return [b.left,b.right,innerWidth]})()")
    check(r[0] >= 0 and r[1] <= r[2], f'Vejledningen passer i 375 px ({[round(x) for x in r]})')
    pg.screenshot(path='shots/stilb_190_help_375.png')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(300)
    check(not pg.is_visible('#crmHelpDlg') and active(pg) == 'crmHelpBtn', f'Escape lukker; fokus tilbage på Hjælp ({active(pg)})')
    check(not errs, f'Ingen JS-fejl ({errs[:2]})')
    ctx.close()

    print('3) Hjælp (?) på bred skærm – tastatur, indhold og eksisterende navigation:')
    ctx = crm_login.browser_context(br, viewport={'width': 1440, 'height': 900})
    pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.goto(B + '/'); pg.wait_for_timeout(1500)
    check(pg.get_attribute('#crmHelpBtn', 'aria-label') == 'Hjælp' and pg.get_attribute('#crmHelpBtn', 'aria-haspopup') == 'dialog', 'Knappen har navnet Hjælp og siger, at den åbner en dialog')
    pg.focus('#crmHelpBtn'); pg.keyboard.press('Enter'); pg.wait_for_timeout(400)
    txt = pg.inner_text('#crmHelpDlg')
    check(pg.is_visible('#crmHelpDlg') and in_(pg, '#crmHelpDlg') and pg.get_attribute('#crmHelpDlg', 'aria-labelledby') == 'crmHelpH',
          'Dialogen åbner, har en overskrift og fokus er i dialogen')
    for area in ('Min uge', 'Fornyelsesoverblik', 'Subscriptions-overblik', 'Opret tilbud', 'Gemte tilbud', 'Indstillinger', 'Find enhed'):
        check(area in txt, f'Vejledningen nævner {area}')
    # #291: kontrollér hvert trin – fokus er i dialogen eller kort i browserens egen ramme (document.body), aldrig på siden bagved
    outside = []
    for _ in range(25):
        pg.keyboard.press('Tab')
        if not in_(pg, '#crmHelpDlg') and pg.evaluate('document.activeElement!==document.body'):
            outside.append(active(pg))
    check(not outside, f'Tab bliver i dialogen (modal) ({outside[:3]})')
    pg.click('#crmHelpDlg [data-help-go="#renewalPanel"]'); pg.wait_for_timeout(1200)
    check(not pg.is_visible('#crmHelpDlg') and pg.evaluate("getComputedStyle(document.getElementById('renewalPanel')).display!=='none'")
          and pg.get_attribute('.sidebar a.nav-item[href="#renewalPanel"]', 'aria-current') == 'page' and pg.url.endswith('#renewalPanel'),
          '"Gå til Fornyelsesoverblik" lukker vejledningen og åbner siden via menuen (aktiv markering og adresse som ved klik i menuen)')
    pg.click('#crmHelpBtn'); pg.wait_for_timeout(300); pg.click('#crmHelpClose'); pg.wait_for_timeout(300)
    check(not pg.is_visible('#crmHelpDlg') and active(pg) == 'crmHelpBtn', f'Luk lukker; fokus tilbage på Hjælp ({active(pg)})')
    check(not errs, f'Ingen JS-fejl ({errs[:2]})')
    ctx.close()

    print('4) Vejledningen viser kun områder, profilen kan se (rettigheder uændrede):')
    ctx = crm_login.browser_context(br, profile='Bo', viewport={'width': 1440, 'height': 900})
    ctx.add_init_script("localStorage.setItem('crm_me','Bo')")
    pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.goto(B + '/'); pg.wait_for_timeout(1800)
    pg.click('#crmHelpBtn'); pg.wait_for_timeout(300)
    gos = pg.eval_on_selector_all('#crmHelpDlg [data-help-go]', 'x=>x.map(e=>e.dataset.helpGo+(e.dataset.helpKind?"@"+e.dataset.helpKind:""))')
    vis = pg.evaluate("[...document.querySelectorAll('.sidebar a.nav-item')].filter(a=>!a.hidden&&!a.closest('[hidden]')).map(a=>a.getAttribute('href')+(a.dataset.qkind?'@'+a.dataset.qkind:''))")
    check(gos and all(g in vis for g in gos), f'Hvert "Gå til" svarer til et synligt menupunkt for profilen ({gos})')
    st, _ = crm_login.call('GET', '/api/me', profile='Bo')
    check(st == 200, 'Profilen er uændret efter brug af vejledningen')
    check(not errs, f'Ingen JS-fejl ({errs[:2]})')
    ctx.close()

    print('5) PR B – tilbudssiderne og Indstillinger (kun udseende):')
    for w in (1440, 375):
        ctx = crm_login.browser_context(br, viewport={'width': w, 'height': 900})
        pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
        pg.goto(B + '/'); pg.wait_for_timeout(1500)
        crm_login.nav(pg, '#createPanel', 'renewal'); pg.wait_for_timeout(1000)
        lab = pg.evaluate("[...document.querySelectorAll('#createPanel .crm-steplabel, #servicePanel .crm-steplabel, #managePanel .crm-steplabel')].map(e=>e.innerText.trim())")   # #291: andre sider har også en label
        check(lab == ['RENEWAL TILBUD · TRIN 1 AF 3', 'RENEWAL TILBUD · TRIN 2 AF 3', 'RENEWAL TILBUD · TRIN 3 AF 3'], f'{w} px: trin som label over Opret tilbud, Servicelinjer og Gemte tilbud ({lab})')
        check(pg.inner_text('#quoteCustomerHeading') == 'Opret tilbud', 'Overskriften er "Opret tilbud" uden trinnummer')
        tv = pg.locator('#createPanel > .crm-testver')
        check(tv.count() == 1 and tv.is_visible() and 'TESTVERSION:' in tv.inner_text() and pg.evaluate("document.querySelector('#createPanel').firstElementChild.classList.contains('crm-testver')"),
              'TESTVERSION står øverst på tilbudssiden med samme tekst')
        check(all(pg.locator(s).count() == 1 for s in ('#dropzone', '#file', '#createQuote', '#save', '#showPreview', '#downloadPdf', '#downloadCustomer', '#downloadJournal', '#lineTable')),
              'Træk-fil-feltet, Opret tilbud, Gem og eksportknapperne findes uændret')
        check(pg.evaluate('document.documentElement.scrollWidth') <= w, f'{w} px: ingen vandret rulning på tilbudssiden')
        crm_login.nav(pg, '#createPanel', 'ea'); pg.wait_for_timeout(1000)
        lab = pg.evaluate("[...document.querySelectorAll('#createPanel .crm-steplabel, #servicePanel .crm-steplabel, #managePanel .crm-steplabel')].map(e=>e.innerText.trim())")   # #291: andre sider har også en label
        check(lab and all(l.startswith('CISCO EA TEAM · TRIN') for l in lab), f'EA-tilbud: label "Cisco EA Team · Trin …" ({lab[:1]})')
        crm_login.nav(pg, '#renewalPanel'); pg.wait_for_timeout(1200)
        check(not pg.locator('.crm-testver').is_visible(), 'TESTVERSION vises ikke på de andre sider')
        crm_login.nav(pg, '#settingsPanel'); pg.wait_for_timeout(800)
        for t in ('data', 'profil'):
            pg.click(f'#settingsTabs [data-tab={t}]'); pg.wait_for_timeout(600)
            sel = pg.get_attribute(f'#settingsTabs [data-tab={t}]', 'aria-selected')
            bb = pg.evaluate(f"getComputedStyle(document.querySelector('#settingsTabs [data-tab={t}]')).borderBottomWidth")
            sw = pg.evaluate('document.documentElement.scrollWidth')
            check(sel == 'true' and bb == '3px' and sw <= w, f'{w} px: fanen {t} vælges, er understreget og uden vandret rulning ({sel}, {bb}, {sw})')
        check(not errs, f'Ingen JS-fejl ({errs[:2]})')
        if w == 375: pg.screenshot(path='shots/stilb_190_settings_375.png')
        ctx.close()
    br.close()

print()
if fails: print(f'{len(fails)} FEJL'); sys.exit(1)
print('Alle kontroller bestået.')
