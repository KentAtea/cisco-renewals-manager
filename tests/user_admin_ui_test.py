"""v1.36.1 (#99): samlet brugeradministration under Indstillinger → Brugere og adgang → Brugere. Opret bruger (også før den
første administrator), ret profil, navne fra data som alias, åbne ansvar, deaktivér/genaktivér (sidste administrator
bevares), administrator kun på profilen med bekræftelse, matrixcelle med dropdown (Ingen adgang / Se / Se og rette / Følg
roller) → personlig undtagelse med årsag i kladden, forældet kladde efter en profilændring (409), den gamle sektion er væk,
smal skærm. Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(Anna = administrator, Bo = Renewal, Carl = EA; nye: Dan, Hanne, "Eva Ukendt"). Kør fra repo-roden: python tests/user_admin_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import os, sys, json, datetime
from playwright.sync_api import sync_playwright

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
ADMIN, REN, EA = 'Anna', 'Bo', 'Carl'
os.makedirs('shots', exist_ok=True)
T = datetime.date.today()

with sync_playwright() as p:
    b = p.chromium.launch(); pg = crm_login.browser_page(b, viewport={'width': 1440, 'height': 1000})
    errs, alerts = [], []
    pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.on('dialog', lambda d: (alerts.append(d.message), d.accept()))
    def api(method, path, body=None, profile=ADMIN):
        return pg.evaluate("""async([m,p,b,pr])=>{const o=localStorage.getItem('crm_me');localStorage.setItem('crm_me',pr);const r=await fetch(p,{method:m,headers:{'Content-Type':'application/json'},body:b?JSON.stringify(b):undefined});if(o!==null)localStorage.setItem('crm_me',o);else localStorage.removeItem('crm_me');let d={};try{d=await r.json()}catch(e){}return [r.status,d]}""", [method, path, body, profile])
    def emps(): return {e['display_name']: e for e in api('GET', '/api/employees', profile='')[1]['employees']}
    def draft(): return pg.evaluate('window.crmUA.state.draft')
    def msg(): return pg.inner_text('#crmAccessMsg')
    def open_page():
        pg.click('a.nav-item[href="#settingsPanel"]'); pg.wait_for_timeout(300)
        pg.click('#settingsTabs [data-tab="brugere"]'); pg.wait_for_timeout(1000)
    def tab(k): pg.click(f'[data-uatab="{k}"]'); pg.wait_for_timeout(300)
    def side(uid): pg.click(f'[data-uid="{uid}"]'); pg.wait_for_timeout(700)
    def close_side():
        if pg.locator('#uaSide').count(): pg.keyboard.press('Escape'); pg.wait_for_timeout(200)
    def dlg_submit(): pg.click('dialog.ua-dlg button[type=submit]'); pg.wait_for_timeout(1200)

    pg.goto('http://127.0.0.1:8765/'); pg.wait_for_timeout(1200)
    print('0) Før den første administrator: tabellen og "Opret bruger" (den gamle sektion er væk):')
    open_page()
    check('Brugere / medarbejdere' not in pg.inner_text('#settingsPanel') and pg.locator('#settingsAgents').count() == 0, 'Den gamle sektion "Brugere / medarbejdere" findes ikke længere')
    check(pg.is_visible('#crmFirstAdd'), 'Uden administrator kan en bruger oprettes under Brugere og adgang')
    pg.fill('#crmFirstName', 'Dan'); pg.fill('#crmFirstIni', 'DAN'); pg.click('#crmFirstAdd'); pg.wait_for_timeout(1500)
    E = emps()
    check('Dan' in E and E['Dan']['active'] and pg.is_visible(f'#crmAccess tr[data-id="{E["Dan"]["id"]}"]'), 'Dan er oprettet og står i tabellen')
    pg.check(f'#crmAccess tr[data-id="{E[ADMIN]["id"]}"] input[data-admin]'); pg.click(f'#crmAccess tr[data-id="{E[ADMIN]["id"]}"] [data-save]'); pg.wait_for_timeout(1500)
    api('POST', '/api/users/access', {'id': E[REN]['id'], 'teams': ['renewal'], 'is_admin': False, 'reset': True})
    api('POST', '/api/users/access', {'id': E[EA]['id'], 'teams': ['ea'], 'is_admin': False, 'reset': True})
    pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(ADMIN)})"); pg.reload(); pg.wait_for_timeout(1200)
    open_page(); tab('users')
    E = emps(); ID = {k: v['id'] for k, v in E.items()}

    print('1) Opret bruger i den nye brugervisning:')
    check(pg.is_visible('#uaNewUser'), 'Knappen "+ Opret bruger" står i brugerlisten')
    pg.click('#uaNewUser'); pg.wait_for_timeout(300)
    pg.fill('dialog.ua-dlg input[name=display_name]', 'Hanne'); pg.fill('dialog.ua-dlg input[name=initials]', 'HAN'); dlg_submit()
    E = emps(); ID = {k: v['id'] for k, v in E.items()}
    check('Hanne' in E and 'oprettet uden adgang' in msg(), f'Hanne er oprettet ({msg()})')
    check(pg.locator('#uaSide').count() == 1 and 'Hanne' in pg.inner_text('#uaSideName'), 'Sidepanelet åbner på den nye bruger')
    acc = api('GET', '/api/access')[1]
    erik = next(u for u in acc['users'] if u['id'] == ID['Hanne'])
    check(erik['migrated'] and not erik['teams'] and not erik['roles'] and not erik['perms'], 'Den nye bruger er i den nye model uden teams, roller og adgang')
    check(not any(x['employee_id'] == ID['Hanne'] for x in (acc['migration'].get('items') or [])), 'Den nye bruger står ikke på listen over overgangen fra den gamle model')
    me = api('GET', '/api/me', profile='Hanne')[1]
    check(me.get('profile') and not any(me['profile']['perms'].values()), 'Profilen Hanne findes og har ingen adgang')

    print('2) Ret profil (navn, initialer, aliaser):')
    pg.click('#uaEditProfile'); pg.wait_for_timeout(300)
    pg.fill('dialog.ua-dlg input[name=aliases]', 'Hanne Hansen (opdigtet)'); dlg_submit()
    check(emps()['Hanne']['aliases'] == ['Hanne Hansen (opdigtet)'] and 'Hanne Hansen' in pg.inner_text('#uaSide'), 'Aliaset er gemt og vises på profilen')
    allemps = api('GET', '/api/employees', profile='')[1]['employees']
    check(len(allemps) == len({e['display_name'] for e in allemps}), 'Ret profil opdaterer brugeren – der oprettes ingen dublet')
    close_side()

    print('3) Navne fra data uden bruger → alias:')
    st, q = api('POST', '/api/save', {'kind': 'renewal', 'save_mode': 'new_version', 'lines': [{'product': 'C9300', 'serial': 'FOCZ0001', 'instance': '998001', 'qty': '1', 'net_usd': '100', 'major_minor': 'Major', 'excluded': False}],
                                      'name': 'TESTKUNDE PI A/S', 'draft': 'KL-UA-1', 'owner': 'Eva Ukendt', 'status': 'Kladde', 'dg': '20', 'fx': '6.9', 'fx_date': T.isoformat(),
                                      'fx_meta': {'mode': 'manual', 'reason': 'Test'}, 'currency': 'DKK', 'language': 'da'})
    check(st == 200, f'Opdigtet tilbud med ansvarlig "Eva Ukendt" ({st})')
    pg.reload(); pg.wait_for_timeout(1200); open_page(); tab('users')
    pg.click('.ua-found summary'); pg.wait_for_timeout(200)
    check('Eva Ukendt' in pg.inner_text('.ua-found'), 'Navnet vises under "Navne fra data uden bruger"')
    pg.select_option('[data-found-sel="Eva Ukendt"]', str(ID[REN])); pg.click('[data-found-link="Eva Ukendt"]'); pg.wait_for_timeout(300)
    pg.click('dialog.ua-dlg [data-v=ok]'); pg.wait_for_timeout(1500)
    check('Eva Ukendt' in emps()[REN]['aliases'] and 'Eva Ukendt' not in (pg.inner_text('.ua-found') if pg.locator('.ua-found:not([hidden])').count() else ''), 'Navnet er nu alias for Bo og forsvinder fra listen')

    print('4) Åbne ansvar og deaktivering (ingen automatisk omfordeling):')
    side(ID[REN])
    check('Tilbud, der ikke er booket: 1' in pg.inner_text('#uaResp'), f"Bos åbne ansvar vises på profilen ({pg.inner_text('#uaResp')})")
    pg.click('#uaDeactivate'); pg.wait_for_timeout(600)
    d = pg.inner_text('dialog.ua-dlg')
    check('Tilbud, der ikke er booket: 1' in d and 'omfordeles ikke automatisk' in d, 'Deaktiveringsdialogen viser de åbne ansvar')
    pg.click('dialog.ua-dlg [data-v=ok]'); pg.wait_for_timeout(1500)
    allemps = api('GET', '/api/employees', profile='')[1]['employees']
    check(not emps()[REN]['active'] and 'deaktiveret' in msg() and len(allemps) == len({e['display_name'] for e in allemps}), 'Bo er deaktiveret (samme bruger – ingen dublet)')
    check(api('GET', '/api/me', profile=REN)[1].get('profile') is None, 'En deaktiveret profil kan ikke bruges')
    check(api('GET', f"/api/quotes/{q['id']}")[1].get('owner') == 'Eva Ukendt', 'Tilbuddets ansvarlige er uændret (ingen omfordeling)')
    pg.select_option('#uaStatus', 'inactive'); pg.wait_for_timeout(200)
    check(pg.locator(f'[data-uid="{ID[REN]}"].inactive').count() == 1, 'Filteret "Inaktive" viser Bo')
    side(ID[REN]); pg.click('#uaReactivate'); pg.wait_for_timeout(300); pg.click('dialog.ua-dlg [data-v=ok]'); pg.wait_for_timeout(1500)
    check(emps()[REN]['active'] and api('GET', '/api/me', profile=REN)[1].get('profile'), 'Bo er genaktiveret og kan bruges igen')
    pg.select_option('#uaStatus', 'active'); close_side()
    side(ID[ADMIN]); pg.click('#uaDeactivate'); pg.wait_for_timeout(500)
    check('sidste aktive administrator' in pg.inner_text('dialog.ua-dlg'), 'Dialogen advarer, når brugeren er administrator')
    pg.click('dialog.ua-dlg [data-v=ok]'); pg.wait_for_timeout(1200)
    check(emps()[ADMIN]['active'] and 'administrator' in msg().lower(), f'Den sidste administrator kan ikke deaktiveres ({msg()})')
    close_side()
    ev = api('GET', '/api/activity/log?entity_type=user&entity_key=' + str(ID[REN]) + '&limit=20')[1].get('rows', [])
    check(sum(1 for r in ev if r.get('action') == 'employee_saved') >= 3, 'Alias, deaktivering og genaktivering står i aktivitetsloggen')

    print('5) Administrator kun på profilen – med bekræftelse:')
    side(ID['Dan']); pg.check('#uaAdmin'); pg.wait_for_timeout(300)
    check('må alt' in pg.inner_text('dialog.ua-dlg'), 'Bekræftelse forklarer administratorrollen')
    pg.click('dialog.ua-dlg [data-v=""]'); pg.wait_for_timeout(300)
    check(not draft() and not pg.is_checked('#uaAdmin'), 'Annullér: intet i kladden, fluebenet er nulstillet')
    close_side()

    print('6) Matrix: klik på cellen → dropdown → personlig undtagelse med årsag (kladde):')
    tab('access')
    check(pg.locator(f'[data-cell="{ID[ADMIN]}"]').count() == 0, 'Administratorens celler kan ikke ændres her (styres på profilen)')
    pg.click(f'[data-cell="{ID[REN]}"][data-f="subs"]'); pg.wait_for_timeout(300)
    opts = pg.eval_on_selector_all('.ua-cellsel option', 'o=>o.map(x=>x.textContent)')
    check(opts[0].startswith('Følg roller') and opts[1:] == ['Ingen adgang', 'Se', 'Se og rette'], f'Valgene: Følg roller, Ingen adgang, Se, Se og rette ({opts})')
    pg.select_option('.ua-cellsel', 'view'); pg.wait_for_timeout(400)
    check(pg.locator('dialog.ua-dlg input[name=reason]').count() == 1, 'Årsag skal angives')
    pg.fill('dialog.ua-dlg input[name=reason]', 'Hjælper med subscriptions (opdigtet)'); dlg_submit()
    check(draft() == [{'op': 'set_exception', 'employee_id': ID[REN], 'func': 'subs', 'level': 'view', 'reason': 'Hjælper med subscriptions (opdigtet)'}], f'Kladden har én personlig undtagelse ({draft()})')
    check('Se · U' in pg.inner_text(f'#uaMatrix tr:has([data-cell="{ID[REN]}"])'), 'Cellen viser kladdens niveau med U')
    home = next(f for f in api('GET', '/api/access')[1]['functions'] if not f['editable'])
    pg.click(f'[data-cell="{ID[REN]}"][data-f="{home["key"]}"]'); pg.wait_for_timeout(300)
    check('Se og rette' not in pg.eval_on_selector_all('.ua-cellsel option', 'o=>o.map(x=>x.textContent)'), f'{home["label"]}: kun gyldige niveauer (ikke "Se og rette")')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(300)
    check(pg.locator('.ua-cellsel').count() == 0 and len(draft()) == 1, 'Escape lukker dropdown uden ændring')
    pg.click('#uaSave'); pg.wait_for_timeout(800); pg.click('#uaConfirm'); pg.wait_for_timeout(1500)
    check(api('GET', '/api/me', profile=REN)[1]['profile']['perms'].get('subs') == 'view', 'Gemt: Bo kan nu se Subscriptions (håndhævet af serveren)')
    pg.click(f'[data-cell="{ID[REN]}"][data-f="subs"]'); pg.wait_for_timeout(300)
    pg.select_option('.ua-cellsel', 'follow'); pg.wait_for_timeout(900)
    check(draft() == [{'op': 'remove_exception', 'employee_id': ID[REN], 'func': 'subs'}], 'Følg roller: fjerner undtagelsen (kladde)')

    print('7) Forældet kladde: en profilændring imens giver 409 ved Gem:')
    api('POST', '/api/employees/save', {'id': ID['Hanne'], 'display_name': 'Hanne', 'initials': 'HAN', 'aliases': [], 'active': True})
    pg.click('#uaSave'); pg.wait_for_timeout(800); pg.click('#uaConfirm'); pg.wait_for_timeout(1500)
    check('ændret' in msg().lower() and api('GET', '/api/me', profile=REN)[1]['profile']['perms'].get('subs') == 'view', f'Gem afvist – intet ændret ({msg()})')
    pg.click('#uaReload'); pg.wait_for_timeout(1200)
    check(not draft(), 'Genindlæs kasserer kladden')

    print('8) Smal skærm (375 px):')
    pg.set_viewport_size({'width': 375, 'height': 800}); tab('users'); pg.wait_for_timeout(400)
    over = pg.evaluate('document.documentElement.scrollWidth>window.innerWidth+1')
    check(pg.is_visible('#uaNewUser') and not over, 'Brugerlisten og "Opret bruger" vises uden vandret rulning af siden')
    side(ID[REN]); check(pg.is_visible('#uaDeactivate'), 'Sidepanelet med Deaktivér vises på smal skærm')
    pg.screenshot(path='shots/user_admin_narrow.png')
    check(not errs, f'Ingen JS-fejl ({errs[:3]})')
    b.close()

print('RESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
