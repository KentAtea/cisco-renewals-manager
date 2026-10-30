"""v1.25.0 (issue #6): teamvisninger i brugerfladen – testprofil (TESTSIMULERING), menu efter flueben, teamskifter,
Indstillinger i undersider, Brugeradministration med flueben og EA's Min side. Kræver kørende server (python app.py) i en
mappe uden rigtig renewals.db (tom database). Kun opdigtede profiler (to testprofiler + administrator).
Kør fra repo-roden: python tests/teams_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import sys, json
from playwright.sync_api import sync_playwright

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
ADMIN, REN, EA = 'Anna', 'Bo', 'Carl'

with sync_playwright() as p:
    b = p.chromium.launch(); pg = crm_login.browser_page(b, viewport={'width': 1500, 'height': 1000})
    errs = []; pg.on('pageerror', lambda e: errs.append(str(e))); pg.on('dialog', lambda d: d.accept())
    def api(method, path, body=None, profile=''):
        return pg.evaluate("""async([m,p,b,pr])=>{try{localStorage.setItem('crm_me',pr)}catch(e){}const r=await fetch(p,{method:m,headers:{'Content-Type':'application/json'},body:b?JSON.stringify(b):undefined});return [r.status,await r.json()]}""", [method, path, body, profile])
    def nav_visible():
        return pg.evaluate("[...document.querySelectorAll('.sidebar .nav-item')].filter(a=>a.offsetParent!==null).map(a=>(a.dataset.qkind||'')+a.getAttribute('href'))")
    def use(profile):
        pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(profile)})"); pg.reload(); pg.wait_for_timeout(1500)

    pg.goto('http://127.0.0.1:8765/'); pg.wait_for_timeout(1500)
    print('1) Før der findes en administrator:')
    # #183 (v1.40.0): "ingen administrator" findes ikke længere – førstegangsopsætningen af login gør Anna til administrator
    emps = {e['display_name']: e['id'] for e in api('GET', '/api/employees')[1]['employees']}

    print('2) Brugeradministration med flueben:')
    pg.click('a.nav-item[href="#settingsPanel"]'); pg.wait_for_timeout(500)
    tabs = pg.eval_on_selector_all('#settingsTabs [data-tab]', 'b=>b.map(x=>x.textContent)')
    check(tabs == ['Min profil', 'Brugere og adgang', 'Data og import', 'Aktivitetslog', 'System og opdatering'], f'Indstillinger har fem undersider – Aktivitetslog fra v1.30.0 ({tabs})')
    unread = pg.evaluate("""[...document.querySelectorAll('#settingsTabs [data-tab]')].filter(b=>{const s=getComputedStyle(b);return s.color===s.backgroundColor}).map(b=>b.textContent)""")
    check(not unread, f'Alle faner har læsbar tekst – også de ikke-valgte (#36) ({unread})')
    untagged = pg.evaluate("[...document.querySelectorAll('#settingsPanel > *')].filter(x=>!x.matches('h2,#settingsTabs,[data-stab]')).map(x=>x.outerHTML.slice(0,60))")
    check(not untagged, f'Alle eksisterende indstillinger ligger på en underside ({untagged[:2]})')
    pg.click('#settingsTabs [data-tab="data"]'); pg.wait_for_timeout(300)
    check(pg.is_visible('#pmcDrop') and not pg.is_visible('#fxSettings'), 'Data og import viser import, ikke valutakurser')
    pg.click('#settingsTabs [data-tab="system"]'); pg.wait_for_timeout(300)
    check(pg.is_visible('#fxSettings') and pg.is_visible('#backupSettings') and not pg.is_visible('#pmcDrop'), 'System og opdatering viser valutakurs, backup og opdatering')
    pg.click('#settingsTabs [data-tab="brugere"]'); pg.wait_for_timeout(1200)
    api('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
    api('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'reset': True}, ADMIN)

    print('3) EA-testprofil:')
    use(EA)
    bar = pg.inner_text('#crmProfileBar')
    check('Carl (CAMO)' in bar and 'Log ud' in bar and 'TESTSIMULERING' not in bar, f'#183: toplinjen viser den indloggede og Log ud ({bar!r})')
    nv = nav_visible()
    check('#renewalPanel' not in nv and 'ea#createPanel' in nv and 'renewal#managePanel' in nv and '#eaPanel' in nv and '#customerPanel' in nv,
          f'Menuen følger EA-forvalget: ingen Fornyelsesoverblik; EA-tilbud, Renewal-tilbud (se), EA Finder og Kundekartotek ({nv})')
    check('renewal#createPanel' not in nv, '"Opret tilbud" vises ikke, når profilen kun må se Renewal-tilbud')
    pg.click('a.nav-item[href="#homePanel"]'); pg.wait_for_timeout(1500)
    check(pg.is_visible('#crmEaHome') and 'EA-tilbud' in pg.inner_text('#crmEaHome') and 'EA Opportunity Finder' in pg.inner_text('#crmEaHome'),
          "EA's Min side viser EA-tilbud og et udsnit af EA Finder")
    check(not pg.is_visible('#homeKpis'), 'Renewal-tallene vises ikke på EA-teamets Min side')
    check(pg.locator('#homePanel .crm-readonly').count() == 0, 'Intet "Kun visning"-banner på Min side, som ikke kan rettes (#38)')
    check(pg.is_visible('#crmProfileBar .crm-auth-me') and pg.evaluate("getComputedStyle(document.querySelector('#crmProfileBar .crm-auth-me')).color") != 'rgb(255, 255, 255)',
          'Navnet i toplinjen er læsbart (ikke hvid tekst)')
    pg.click('a.nav-item[href="#managePanel"][data-qkind="renewal"]'); pg.wait_for_timeout(600)
    check(pg.is_visible('.crm-readonly') and 'Kun visning' in pg.inner_text('.crm-readonly'), 'Renewal-tilbud: tydelig "Kun visning" for EA-profilen')
    pg.click('a.nav-item[href="#settingsPanel"]'); pg.wait_for_timeout(500)
    tabs = pg.eval_on_selector_all('#settingsTabs [data-tab]', 'b=>b.map(x=>x.textContent)')
    check(tabs == ['Min profil'], f'En almindelig profil ser kun Min profil under Indstillinger ({tabs})')
    check('EA-team-tilbud (se og rette)' in pg.inner_text('#crmMyProfile'), 'Min profil viser profilens adgang')

    print('4) Renewal-testprofil og "Hele teamet":')
    use(REN)
    nv = nav_visible()
    check('#renewalPanel' in nv and '#subPanel' in nv and '#eaPanel' not in nv and 'ea#managePanel' in nv, f'Menuen følger Renewal-forvalget ({nv})')
    check(pg.inner_text('.sidebar').count('RENEWAL TILBUD') == 1, 'Menupunktet hedder "Renewal tilbud"')
    pg.click('a.nav-item[href="#homePanel"]'); pg.wait_for_timeout(1000)
    check(pg.locator('#homePanel .crm-readonly').count() == 0, 'Renewal-profil: intet "Kun visning"-banner på Min side (#38)')
    pg.click('a.nav-item[href="#managePanel"][data-qkind="ea"]'); pg.wait_for_timeout(600)
    check(pg.is_visible('.crm-readonly') and 'Kun visning' in pg.inner_text('.crm-readonly'), 'Banneret vises fortsat, hvor profilen kun må se (EA-tilbud for Renewal-profil)')
    pg.click('a.nav-item[href="#homePanel"]'); pg.wait_for_timeout(1200)
    check(pg.is_visible('#homeKpis') and not pg.is_visible('#homeMe'), 'Min side for Bo – ingen testprofil-skifter (#183)')
    pg.click('#homeTabs [data-tab=team]'); pg.wait_for_timeout(1000)   # v1.39.5 (#146 Del C): fanen Teamets tal erstatter vælgeren
    check('Teamets' in pg.inner_text('#homeDate') and 'Bo (BOHE)' in pg.inner_text('#crmProfileBar'), '"Hele teamet" kan vælges, og brugeren er den samme')

    print('5) Teamskifter (bruger i begge teams):')
    api('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal', 'ea'], 'is_admin': False, 'reset': True}, ADMIN)
    use(REN)
    check(pg.is_visible('#crmTeam'), 'Teamskifteren vises for en bruger i begge teams')
    pg.select_option('#crmTeam', 'ea'); pg.wait_for_timeout(1500)
    pg.click('a.nav-item[href="#homePanel"]'); pg.wait_for_timeout(1200)
    check(pg.is_visible('#crmEaHome'), 'Skift til EA viser EA-teamets Min side')
    pg.reload(); pg.wait_for_timeout(1500)
    check(pg.input_value('#crmTeam') == 'ea', 'Seneste valg huskes efter genindlæsning')
    api('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)

    print('6) Profil uden adgang til noget – man kan altid logge ud (#39, #183):')
    api('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'perms': {}}, ADMIN)
    use(REN)
    check(not pg.is_visible('a.nav-item[href="#homePanel"]') and pg.is_visible('#crmLogout'),
          'Profil uden adgang: Min side er skjult, men man kan altid logge ud (#183: profilskifteren er fjernet)')
    api('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)

    # #183: afsnit 7 (uden profil) er udgået – uden login vises login-siden.
    check(not errs, f'Ingen JS-fejl ({errs[:2]})')
    b.close()

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
