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
    for _ in range(25): pg.keyboard.press('Tab')
    check(in_(pg, '#crmHelpDlg'), 'Tab bliver i dialogen (modal)')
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
    br.close()

print()
if fails: print(f'{len(fails)} FEJL'); sys.exit(1)
print('Alle kontroller bestået.')
