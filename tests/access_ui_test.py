"""v1.36.0 del B (#55): siden Indstillinger → Brugere og adgang (Brugere, Teams, Adgang) i browseren.
Kladde → før/efter → Gem eller Annullér, træk-og-slip = knapper (samme kladde), tilføj ≠ flyt, forældet grundlag, tastatur og
smal skærm (375 px). Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database).
Kun opdigtede profiler (Anna = administrator, Bo = Renewal, Carl = EA). Skærmbilleder i shots/ (ignoreres af git).
Kør fra repo-roden: python tests/access_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import os, sys, json
from playwright.sync_api import sync_playwright

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
ADMIN, REN, EA = 'Anna', 'Bo', 'Carl'
os.makedirs('shots', exist_ok=True)

with sync_playwright() as p:
    b = p.chromium.launch(); pg = crm_login.browser_page(b, viewport={'width': 1440, 'height': 1000})
    errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    def api(method, path, body=None, profile=ADMIN):
        return pg.evaluate("""async([m,p,b,pr])=>{const o=localStorage.getItem('crm_me');localStorage.setItem('crm_me',pr);const r=await fetch(p,{method:m,headers:{'Content-Type':'application/json'},body:b?JSON.stringify(b):undefined});if(o!==null)localStorage.setItem('crm_me',o);let d={};try{d=await r.json()}catch(e){}return [r.status,d]}""", [method, path, body, profile])
    def draft():
        return pg.evaluate('window.crmUA.state.draft')
    def cancel():
        if pg.locator('#uaSide').count():
            pg.keyboard.press('Escape'); pg.wait_for_timeout(150)
        pg.click('#uaCancel'); pg.wait_for_timeout(300)
    def open_page():
        pg.click('a.nav-item[href="#settingsPanel"]'); pg.wait_for_timeout(300)
        pg.click('#settingsTabs [data-tab="brugere"]'); pg.wait_for_timeout(1000)
    def tab(k):
        pg.click(f'[data-uatab="{k}"]'); pg.wait_for_timeout(300)

    pg.goto('http://127.0.0.1:8765/'); pg.wait_for_timeout(1200)
    emps = {e['display_name']: e['id'] for e in api('GET', '/api/employees', profile='')[1]['employees']}
    print('0) Første administrator (#183: sat ved førstegangsopsætningen af login – den hidtidige tabel bruges ikke længere til det):')
    check(api('GET', '/api/me')[1]['profile']['is_admin'], 'Anna er administrator fra førstegangsopsætningen')
    api('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True})
    api('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'reset': True})
    pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(ADMIN)})"); pg.reload(); pg.wait_for_timeout(1200)
    open_page()

    print('1) Siden Brugere og adgang – tre faner med samme data:')
    tabs = pg.eval_on_selector_all('[data-uatab]', 'b=>b.map(x=>x.textContent)')
    check(tabs == ['Brugere', 'Teams', 'Adgang'], f'Fanerne Brugere, Teams og Adgang ({tabs})')
    tab('users')
    rows = pg.eval_on_selector_all('[data-uid]', 'b=>b.map(x=>x.innerText)')
    check(any(ADMIN in r and 'Administrator' in r for r in rows) and any(REN in r and 'Renewal-medarbejder' in r for r in rows), 'Brugerlisten viser teams, roller og administrator')
    pg.fill('#uaQ', 'carl'); pg.wait_for_timeout(200)
    check(pg.locator('[data-uid]').count() == 1 and EA in pg.inner_text('#uaList'), 'Søgning finder Carl')
    pg.fill('#uaQ', ''); pg.select_option('#uaTeam', 'ea'); pg.wait_for_timeout(200)
    check(all('EA' in r for r in pg.eval_on_selector_all('[data-uid]', 'b=>b.map(x=>x.innerText)')), 'Teamfilter viser kun EA-medlemmer')
    pg.select_option('#uaTeam', ''); pg.wait_for_timeout(200)
    pg.screenshot(path='shots/access_users.png', full_page=False)

    print('2) Sidepanel: effektiv adgang og hvorfor:')
    pg.click(f'[data-uid="{emps[REN]}"]'); pg.wait_for_timeout(600)
    side = pg.inner_text('#uaSide')
    check('rolle: Renewal-medarbejder' in side and 'ingen rolle giver adgang' in side, 'Bo: kilde pr. funktion (rolle / ingen rolle)')
    check('Importere' in side and 'kan ikke tildeles endnu' in side, 'Import/eksport/sletning vises med den nuværende regel – ikke tildelbare')
    pg.wait_for_timeout(400); check('Henter' not in pg.inner_text('#uaHist'), 'Seneste ændringer er hentet')
    pg.screenshot(path='shots/access_side_bo.png')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(200)
    check(pg.locator('#uaSide').count() == 0, 'Escape lukker sidepanelet')

    print('3) Undtagelse kræver årsag; Annullér ændrer intet:')
    rev0 = api('GET', '/api/access')[1]['rev']
    pg.click(f'[data-uid="{emps[EA]}"]'); pg.wait_for_timeout(400)
    pg.select_option('#uaExcFunc', 'renewal'); pg.select_option('#uaExcLevel', 'view')
    pg.click('#uaExcForm button[type=submit]'); pg.wait_for_timeout(300)
    check(not draft(), 'Uden årsag lægges intet i kladden')
    pg.fill('#uaExcReason', 'Følger fornyelser for EA-kunder'); pg.click('#uaExcForm button[type=submit]'); pg.wait_for_timeout(700)
    check(len(draft()) == 1 and pg.is_visible('.ua-draft'), 'Kladdelinjen vises med én ændring')
    check('personlig undtagelse' in pg.inner_text('#uaSide') and 'Viser kladden' in pg.inner_text('#uaSide'), 'Sidepanelet viser kladden med undtagelsen (serverens beregning)')
    cancel()
    me = api('GET', '/api/me', profile=EA)[1]['profile']
    check(not draft() and api('GET', '/api/access')[1]['rev'] == rev0 and not me['perms'].get('renewal'), 'Annullér: intet gemt (samme rev, Carl uden Fornyelsesoverblik)')

    print('4) Gem med før/efter:')
    pg.click(f'[data-uid="{emps[EA]}"]'); pg.wait_for_timeout(400)
    pg.select_option('#uaExcFunc', 'renewal'); pg.select_option('#uaExcLevel', 'view'); pg.fill('#uaExcReason', 'Følger fornyelser for EA-kunder')
    pg.click('#uaExcForm button[type=submit]'); pg.wait_for_timeout(700)
    pg.click('#uaSideSave'); pg.wait_for_timeout(400)
    dlg = pg.inner_text('dialog.ua-dlg')
    check('1 bruger berøres' in dlg and '1</b> får mere adgang' in pg.inner_html('dialog.ua-dlg') and '+ Fornyelsesoverblik' in dlg, f'Før/efter viser Carl med + Fornyelsesoverblik: se ({dlg[:120]!r})')
    pg.screenshot(path='shots/access_before_after.png')
    pg.click('#uaConfirm'); pg.wait_for_timeout(1200)
    me = api('GET', '/api/me', profile=EA)[1]['profile']
    check('Gemt' in pg.inner_text('#crmAccessMsg') and me['perms'].get('renewal') == 'view' and not draft(), 'Gemt: Carl kan nu se Fornyelsesoverblikket (serverens kontrol)')
    pg.keyboard.press('Escape')

    print('5) Teams: træk-og-slip giver samme kladde som knapperne:')
    # Høj visning, så siden ikke ruller under et træk (Playwright trykker ned, før målet rulles frem)
    pg.set_viewport_size({'width': 1440, 'height': 2000}); tab('teams'); pg.wait_for_timeout(300)
    pg.screenshot(path='shots/access_teams.png')
    pg.drag_and_drop(f'.ua-palette [data-drag=\'{{"k":"user","id":{emps[REN]}}}\']', '.ua-card[data-team="ea"]'); pg.wait_for_timeout(800)
    d_drag = draft(); cancel(); tab('teams')
    pg.select_option('[data-addto="ea"]', str(emps[REN])); pg.click('[data-addbtn="ea"]'); pg.wait_for_timeout(800)
    d_btn = draft(); cancel(); tab('teams')
    check(d_drag == d_btn == [{'op': 'add_member', 'employee_id': emps[REN], 'team': 'ea'}], f'Tilføj medlemskab: træk = knap ({d_drag} / {d_btn})')
    rid = {r['key']: r['id'] for r in api('GET', '/api/access')[1]['roles']}
    pg.drag_and_drop(f'.ua-palette [data-drag=\'{{"k":"role","id":{rid["ea_member"]}}}\']', f'.ua-card[data-team="renewal"] .ua-mem[data-mem="{emps[REN]}"]'); pg.wait_for_timeout(800)
    d_drag = draft(); cancel(); tab('teams')
    pg.select_option(f'.ua-card[data-team="renewal"] select[data-act="{emps[REN]}"]', f'role:{rid["ea_member"]}'); pg.wait_for_timeout(800)
    d_btn = draft(); cancel(); tab('teams')
    check(d_drag == d_btn == [{'op': 'add_role', 'employee_id': emps[REN], 'role_id': rid['ea_member']}], f'Tildel rolle: træk = vælger ({d_drag} / {d_btn})')

    print('6) Tilføj ≠ flyt – intet skifter tavst:')
    pg.drag_and_drop(f'.ua-card[data-team="ea"] .ua-mem[data-mem="{emps[EA]}"] [draggable]', '.ua-card[data-team="renewal"]'); pg.wait_for_timeout(500)
    check(pg.is_visible('dialog.ua-dlg') and pg.is_checked('dialog.ua-dlg input[value="add"]'), 'Træk til et andet team spørger – "Tilføj medlemskab" er valgt som standard')
    pg.screenshot(path='shots/access_move_dialog.png')
    pg.check('dialog.ua-dlg input[value="swap"]'); pg.click('dialog.ua-dlg button[type=submit]'); pg.wait_for_timeout(800)
    d_drag = draft(); cancel(); tab('teams')
    pg.select_option(f'.ua-card[data-team="ea"] select[data-act="{emps[EA]}"]', 'move:renewal'); pg.wait_for_timeout(400)
    pg.check('dialog.ua-dlg input[value="swap"]'); pg.click('dialog.ua-dlg button[type=submit]'); pg.wait_for_timeout(800)
    d_btn = draft()
    check(d_drag == d_btn == [{'op': 'move_member', 'employee_id': emps[EA], 'from': 'ea', 'to': 'renewal', 'roles': 'swap'}], f'Flyt med rolleskift: træk = vælger ({d_btn})')
    ch = pg.evaluate('window.crmUA.state.changes')
    carl = next((c for c in ch if c['id'] == emps[EA]), {})
    check(carl.get('after', {}).get('roller') == ['Renewal-medarbejder'] and carl.get('before', {}).get('roller') == ['EA-medarbejder'], 'Før/efter viser rolleskiftet')
    cancel(); tab('teams')
    pg.drag_and_drop(f'.ua-card[data-team="ea"] .ua-mem[data-mem="{emps[EA]}"] [draggable]', '.ua-card[data-team="renewal"]'); pg.wait_for_timeout(500)
    pg.click('dialog.ua-dlg button[type=submit]'); pg.wait_for_timeout(800)
    check(draft() == [{'op': 'add_member', 'employee_id': emps[EA], 'team': 'renewal'}], 'Standardvalget tilføjer – det første team fjernes ikke')
    cancel(); tab('teams')
    pg.select_option(f'.ua-card[data-team="ea"] select[data-act="{emps[EA]}"]', 'remove'); pg.wait_for_timeout(300)
    pg.click('dialog.ua-dlg button[type=submit]'); pg.wait_for_timeout(300)
    check(pg.is_visible('dialog.ua-dlg') and not draft(), 'Fjern medlemskab kræver et aktivt valg om rollerne')
    pg.check('dialog.ua-dlg input[value="keep"]'); pg.click('dialog.ua-dlg button[type=submit]'); pg.wait_for_timeout(800)
    check(draft() == [{'op': 'remove_member', 'employee_id': emps[EA], 'team': 'ea', 'roles': 'keep'}], 'Fjern med "behold rollerne" i kladden')
    cancel()

    print('7) Nyt team uden moduler og rolle:')
    tab('teams'); pg.click('#uaNewTeam'); pg.fill('dialog.ua-dlg input[name=label]', 'Customer Success'); pg.click('dialog.ua-dlg button[type=submit]'); pg.wait_for_timeout(800)
    check(pg.locator('.ua-card').count() == 3 and 'Ingen egne visninger' in pg.inner_text('.ua-card:nth-child(3)'), 'Nyt team vises i kladden – uden egne visninger')
    cancel()

    pg.set_viewport_size({'width': 1440, 'height': 1000})
    print('8) Adgang: matrix med tekst og farve, roller og ærlig markering:')
    tab('access')
    m = pg.inner_text('#uaMatrix')
    check('Administrator' in m and 'Se og rette' in m and 'Se · U' in m and 'regel' in m, 'Matrixen viser niveau som tekst (v1.36.1: Ingen adgang/Se/Se og rette), undtagelse (U), Administrator og regel for import m.m.')
    note = pg.inner_text('#uaMatrixNote')
    check('#27' in note and 'Kun administrator' in note, 'Reglerne for import m.m. og det, serveren endnu ikke kontrollerer (#27), står under matrixen')
    pg.screenshot(path='shots/access_matrix.png')
    pg.click('[data-mx="roles"]'); pg.wait_for_timeout(300)
    check('Renewal-medarbejder' in pg.inner_text('#uaMatrix') and pg.locator('[data-editrole]').count() >= 4, 'Rollevisning med Ret-knapper')
    pg.click(f'[data-editrole="{rid["renewal_member"]}"]'); pg.wait_for_timeout(300)
    pg.select_option('dialog.ua-dlg select[name=p_customers]', 'view'); pg.click('dialog.ua-dlg button[type=submit]'); pg.wait_for_timeout(900)
    ch = pg.evaluate('window.crmUA.state.changes')
    check(any(c['id'] == emps[REN] and c['removed'].get('customers') == 'view' for c in ch), 'Rolleændring: før/efter viser de berørte brugere (Bo: Kundekartotek rette → se)')
    check(all(c['id'] != emps[ADMIN] or not c['removed'] for c in ch), 'Administratoren mister ingen adgang ved rolleændringen')
    pg.screenshot(path='shots/access_role_edit.png')
    cancel(); pg.click('[data-mx="users"]')

    print('9) Forældet grundlag: en anden har gemt imens (409):')
    tab('users'); pg.click(f'[data-uid="{emps[REN]}"]'); pg.wait_for_timeout(300)
    pg.select_option('#uaExcFunc', 'subs'); pg.select_option('#uaExcLevel', 'view'); pg.fill('#uaExcReason', 'Test af forældet grundlag'); pg.click('#uaExcForm button[type=submit]'); pg.wait_for_timeout(700)
    rev = api('GET', '/api/access')[1]['rev']
    api('POST', '/api/access/save', {'rev': rev, 'changes': [{'op': 'set_exception', 'employee_id': emps[EA], 'func': 'customers', 'level': 'view', 'reason': 'Ændret af en anden'}]})
    pg.click('#uaSideSave'); pg.wait_for_timeout(300); pg.click('#uaConfirm'); pg.wait_for_timeout(900)
    me = api('GET', '/api/me', profile=REN)[1]['profile']
    check('genindlæs' in pg.inner_text('#crmAccessMsg').lower() and pg.is_visible('#uaReload') and me['perms'].get('subs') == 'edit', '409: intet gemt, besked og "Genindlæs"')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(150)
    pg.click('#uaReload'); pg.wait_for_timeout(900)
    check(not draft() and not pg.is_visible('.ua-draft'), 'Genindlæs kasserer kladden')

    print('9b) [AFL-94-3] Forsinket forhåndsvisning: Annullér, Fortryd og Gem bruger aldrig et gammelt svar:')
    held = []
    def hold_first(route):
        if not held: held.append(route)
        else: route.continue_()
    def exc(func, reason):
        pg.select_option('#uaExcFunc', func); pg.select_option('#uaExcLevel', 'view'); pg.fill('#uaExcReason', reason)
        pg.click('#uaExcForm button[type=submit]'); pg.wait_for_timeout(500)
    def release():
        held.pop().continue_(); pg.wait_for_timeout(900); pg.unroute('**/api/access/preview', hold_first)
    def ops(): return [(o['op'], o.get('func')) for o in draft()]
    me0 = api('GET', '/api/me', profile=REN)[1]['profile']['perms']; rev0 = api('GET', '/api/access')[1]['rev']
    pg.click(f'[data-uid="{emps[REN]}"]'); pg.wait_for_timeout(400)
    # a) Annullér, mens svaret på B er undervejs – og en ny ændring C bagefter
    exc('subs', 'A'); pg.route('**/api/access/preview', hold_first); exc('customers', 'B')
    check(held and ops() == [('set_exception', 'subs')], 'B venter på serveren; kladden er stadig kun A')
    pg.evaluate("document.querySelector('#uaSideCancel').click()"); pg.wait_for_timeout(300)
    check(draft() == [], 'Annullér tømmer kladden med det samme')
    exc('quotes_ea', 'C')
    release()
    check(ops() == [('set_exception', 'quotes_ea')], f'Det forsinkede svar for [A, B] kasseres – kladden er kun C ({ops()})')
    check('Customers' not in json.dumps(pg.evaluate('window.crmUA.state.changes')) and
          not any(c['removed'].get('customers') or c['added'].get('customers') for c in pg.evaluate('window.crmUA.state.changes')), 'Før/efter indeholder ikke den annullerede B')
    pg.evaluate("document.querySelector('#uaSideCancel').click()"); pg.wait_for_timeout(300)
    # b) Fortryd, mens et svar er undervejs: afvises med besked; bagefter fortrydes det rigtige
    exc('subs', 'A'); pg.route('**/api/access/preview', hold_first); exc('customers', 'B')
    pg.evaluate("document.querySelector('#uaUndo').click()"); pg.wait_for_timeout(300)
    check('vent' in pg.inner_text('#crmAccessMsg').lower() and ops() == [('set_exception', 'subs')], 'Fortryd venter, til kladden er opdateret')
    release()
    check(ops() == [('set_exception', 'subs'), ('set_exception', 'customers')], 'Svaret på B lander, fordi intet blev annulleret')
    pg.evaluate("document.querySelector('#uaUndo').click()"); pg.wait_for_timeout(900)
    v = pg.evaluate(f"window.crmUA.state.view.users.find(u=>u.id==={emps[REN]}).exceptions")
    check(ops() == [('set_exception', 'subs')] and sorted(v) == ['subs'], 'Fortryd fjerner B – kladde og visning er enige')
    # c) Gem, mens et svar er undervejs: ingen dialog; bagefter gemmes præcis A + B
    pg.route('**/api/access/preview', hold_first); exc('customers', 'B')
    pg.evaluate("document.querySelector('#uaSideSave').click()"); pg.wait_for_timeout(300)
    check(pg.locator('dialog.ua-dlg').count() == 0 and 'vent' in pg.inner_text('#crmAccessMsg').lower(), 'Gem venter – ingen før/efter med en halvfærdig kladde')
    release()
    pg.click('#uaSideSave'); pg.wait_for_timeout(400)
    check('Kundekartotek' in pg.inner_text('dialog.ua-dlg') and 'Subscription' in pg.inner_text('dialog.ua-dlg'), 'Før/efter viser A og B')
    pg.click('#uaConfirm'); pg.wait_for_timeout(1200)
    me = api('GET', '/api/me', profile=REN)[1]['profile']['perms']
    check(me.get('subs') == 'view' and me.get('customers') == 'view' and me.get('quotes_ea') == me0.get('quotes_ea') and api('GET', '/api/access')[1]['rev'] == rev0 + 1,
          f'Gemt præcis A og B i én gemning – ikke den annullerede C ({me})')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(200)

    print('9c) [AFL-94-3] Historikken hentes med præcist filter på serveren:')
    reqs = []
    pg.on('request', lambda r: reqs.append(r.url) if '/api/activity/log' in r.url else None)
    pg.click(f'[data-uid="{emps[REN]}"]'); pg.wait_for_timeout(900)
    check(any(f'entity_key={emps[REN]}' in u and 'q=' not in u for u in reqs), f'Sidepanelet spørger på entity_key, ikke delstrengssøgning ({reqs[-1:]})')
    check('Teams og rettigheder ændret' in pg.inner_text('#uaHist'), 'Bos ændringer vises i historikken')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(200)

    print('9d) [AFL-94-6] Forsinket forhåndsvisning under indlæsning (faneskift) og to samtidige indlæsninger:')
    def reopen():   # forlad og genåbn fanen – loadAccess → crmUA.load genopbygger kladden
        pg.evaluate("document.querySelector('#settingsTabs [data-tab=\"profil\"]').click()"); pg.wait_for_timeout(150)
        pg.evaluate("document.querySelector('#settingsTabs [data-tab=\"brugere\"]').click()"); pg.wait_for_timeout(500)
    def changes_funcs():
        return sorted({f for c in pg.evaluate('window.crmUA.state.changes') for f in list(c['added']) + list(c['removed'])})
    me0 = api('GET', '/api/me', profile=REN)[1]['profile']['perms']; rev0 = api('GET', '/api/access')[1]['rev']
    tab('users'); pg.click(f'[data-uid="{emps[REN]}"]'); pg.wait_for_timeout(400)
    exc('ea_finder', 'A')                                     # A i kladden
    pg.route('**/api/access/preview', hold_first); reopen()   # indlæsningens forhåndsvisning af A holdes tilbage
    check(held and pg.evaluate('window.crmUA.state.busy'), 'Indlæsningen venter på forhåndsvisningen af A')
    pg.evaluate("document.querySelector('#uaSideCancel').click()"); pg.wait_for_timeout(300)
    check(draft() == [], 'Annullér under indlæsningen tømmer kladden')
    exc('koncern', 'C')                                       # ny ændring C (går igennem)
    check(ops() == [('set_exception', 'koncern')], f'C ligger i kladden ({ops()})')
    release()                                                 # det gamle svar for A kommer nu
    check(ops() == [('set_exception', 'koncern')] and changes_funcs() == ['koncern'], f'Det gamle svar kasseres: kladde og før/efter er kun C ({ops()} / {changes_funcs()})')
    v = pg.evaluate(f"window.crmUA.state.view.users.find(u=>u.id==={emps[REN]})")
    check('ea_finder' not in v['exceptions'] and v['exceptions'].get('koncern', {}).get('level') == 'view', 'Den viste adgang er C – ikke A')
    posted = []
    pg.on('request', lambda r: posted.append(r.post_data_json) if r.url.endswith('/api/access/save') else None)
    pg.click('#uaSideSave'); pg.wait_for_timeout(400)
    dlg = pg.inner_text('dialog.ua-dlg')
    check('Koncernstruktur' in dlg and 'EA Opportunity Finder' not in dlg, 'Før/efter i Gem viser C, ikke A')
    pg.click('#uaConfirm'); pg.wait_for_timeout(1200)
    me = api('GET', '/api/me', profile=REN)[1]['profile']['perms']
    check(posted and [o['func'] for o in posted[-1]['changes']] == ['koncern'], f'Gem sendte præcis [C] ({posted[-1:] and posted[-1]["changes"]})')
    check(me.get('koncern') == 'view' and me.get('ea_finder') == me0.get('ea_finder') and api('GET', '/api/access')[1]['rev'] == rev0 + 1, f'Serveren har gemt C og ikke A ({me})')
    # to samtidige indlæsninger: den første (langsomme) må ikke overskrive den anden
    pg.click(f'[data-uid="{emps[REN]}"]'); pg.wait_for_timeout(300)
    exc('ea_finder', 'A2')
    pg.route('**/api/access/preview', hold_first); reopen()   # indlæsning 1: forhåndsvisning holdes
    pg.evaluate("window.crmUA.load(document.querySelector('#crmAccess'))"); pg.wait_for_timeout(900)   # indlæsning 2 går igennem
    s2 = pg.evaluate('[window.crmUA.state.gen, window.crmUA.state.busy]')
    release()
    s3 = pg.evaluate('[window.crmUA.state.gen, window.crmUA.state.busy]')
    check(s2 == s3 and not s3[1] and ops() == [('set_exception', 'ea_finder')] and changes_funcs() == ['ea_finder'],
          f'Den første indlæsnings sene svar ændrer intet (generation {s2} → {s3}, kladde {ops()})')
    check(pg.evaluate('window.crmUA.state.shown === window.crmUA.state.draft'), 'Før/efter hører til præcis den viste kladde')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(150); pg.click('#uaCancel'); pg.wait_for_timeout(300)

    print('10) Tastatur alene:')
    tab('users'); pg.focus('[data-uatab="users"]'); pg.keyboard.press('ArrowRight'); pg.wait_for_timeout(300)
    check(pg.evaluate("document.activeElement.dataset.uatab") == 'teams', 'Piletaster skifter fane')
    pg.keyboard.press('ArrowLeft'); pg.wait_for_timeout(300)
    pg.focus(f'[data-uid="{emps[REN]}"]'); pg.keyboard.press('Enter'); pg.wait_for_timeout(500)
    check(pg.locator('#uaSide').count() == 1, 'Enter på en bruger åbner sidepanelet')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(200)
    check(pg.evaluate("document.activeElement.dataset.uid") == str(emps[REN]), 'Escape lukker og giver fokus tilbage til brugeren')

    print('11) Smal skærm (375 px):')
    pg.set_viewport_size({'width': 375, 'height': 800}); pg.wait_for_timeout(400)
    for k in ('users', 'teams', 'access'):
        tab(k)
        over = pg.evaluate("[...document.querySelectorAll('#crmAccess .ua > *:not(.tablewrap)')].filter(x=>x.getBoundingClientRect().right>window.innerWidth+1).length")
        check(over == 0, f'{k}: intet stikker ud over skærmen (matrixen ruller i sin egen ramme) ({over})')
    tab('users'); pg.click(f'[data-uid="{emps[REN]}"]'); pg.wait_for_timeout(400)
    w = pg.evaluate("document.querySelector('#uaSide').getBoundingClientRect().width")
    check(w <= 375 and w >= 360, f'Sidepanelet fylder skærmen ({w})')
    pg.screenshot(path='shots/access_375.png'); pg.keyboard.press('Escape')
    pg.set_viewport_size({'width': 1440, 'height': 1000})

    print('12) Ikke-administrator:')
    pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(REN)})"); pg.reload(); pg.wait_for_timeout(1200)
    pg.click('a.nav-item[href="#settingsPanel"]'); pg.wait_for_timeout(400)
    # #208 (placering A): med Se-adgang til Fornyelsesoverblik/Subscriptions ser Bo også fanen Data og import (kun Datakontrol)
    tabs = pg.eval_on_selector_all('#settingsTabs [data-tab]', 'b=>b.map(x=>x.textContent)')
    check('Brugere og adgang' not in tabs and tabs[0] == 'Min profil' and set(tabs) <= {'Min profil', 'Data og import'}, f'Bo ser ikke Brugere og adgang ({tabs})')
    check(api('GET', '/api/access', profile=REN)[0] == 403, 'Direkte API uden administrator: 403')

    check(not errs, f'Ingen JavaScript-fejl ({errs[:2]})')
    b.close()
print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
