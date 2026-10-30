"""v1.26.0 (issue #32): EA-test – rettigheder (API) og brugerflade (Playwright). Kræver kørende server (python app.py) i en mappe
uden rigtig renewals.db (tom database). Kun syntetiske data. Anna = administrator, Bo = Renewal, Carl = EA.
Kør fra repo-roden: python tests/ea_accounts_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import sys, os, json, base64, sqlite3, urllib.request, urllib.parse, re
sys.path.insert(0, os.path.abspath('.'))
import dktime, ea_demo
from playwright.sync_api import sync_playwright

B = 'http://127.0.0.1:8765'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
op = crm_login.opener()
TOKEN = re.search(r"const T='([^']+)'", op.open(B + '/').read().decode()).group(1)
def call(method, path, data=None, profile='', raw=None, headers=None):
    h = {'X-CRM-Token': TOKEN, **(headers or {})}
    if profile: h['X-CRM-Profile'] = urllib.parse.quote(profile)
    body = raw if raw is not None else (json.dumps(data).encode() if data is not None else None)
    req = urllib.request.Request(B + path, data=body, headers=h, method=method)
    try:
        with op.open(req, timeout=120) as r: return r.status, json.loads(r.read())
    except urllib.error.HTTPError as e: return e.code, json.loads(e.read() or b'{}')
ADMIN, REN, EA = 'Anna', 'Bo', 'Carl'
T = dktime.today()
os.makedirs('tdb', exist_ok=True)
FA, FB = os.path.abspath('tdb/EA_Account_Mapping_TEST.xlsx'), os.path.abspath('tdb/Kunde_attackliste_TEST.xlsx')
open(FA, 'wb').write(ea_demo.build_mapping(T)); open(FB, 'wb').write(ea_demo.build_attack(T))
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'reset': True}, ADMIN)

print('1) Rettigheder på serveren (også ved direkte API-kald):')
st, me = call('GET', '/api/me', profile=EA)
check(me['profile']['perms'].get('ea_accounts') == 'edit' and 'ea_accounts' not in call('GET', '/api/me', profile=REN)[1]['profile']['perms'],
      'EA-teamets forvalg: se og rette EA-kunder; Renewal-teamet har ikke adgang som standard')
check(call('GET', '/api/eaa/cards?scope=real&me=', profile=REN)[0] == 403 and call('POST', '/api/eaa/customer/create', {'name': 'X'}, REN)[0] == 403,
      'Renewal-profil uden flueben kan hverken se eller oprette EA-kunder (403)')
st, r = call('POST', '/api/eaa/import/preview', profile=EA, raw=open(FA, 'rb').read(), headers={'X-Filename': 'a.xlsx'})
check(st == 403, 'Import er kun for administrator (403 for EA-profil)')
check(call('POST', '/api/eaa/demo/load', {}, EA)[0] == 403 and call('POST', '/api/eaa/demo/clear', {}, EA)[0] == 403, 'Demodata indlæses og ryddes kun af administrator')
# fælles Cisco-/Renewal-data: EA kan ikke ændre
for path, body, what in (('/api/renewal/edit', {'rids': [1], 'field': 'customer_status', 'value': 'Fravalgt', 'build': 'x'}, 'fravalg/status i Fornyelsesoverblik'),
                         ('/api/renewal/edit', {'rids': [1, 2, 3], 'action': 'confirm', 'build': 'x'}, 'massestatus'),
                         ('/api/pmc/edit', {'id': 1, 'field': 'customer_status', 'value': 'Booket'}, 'PMC-status'),
                         ('/api/pmc/follow', {'id': 1}, '"Følg PMC-arket igen"'),
                         ('/api/subscriptions/edit', {'id': 'Sub1', 'field': 'status', 'value': 'Booket'}, 'subscription-status'),
                         ('/api/subscriptions/edit', {'id': 'Sub1', 'field': 'agent', 'value': EA}, 'ansvarlig på subscription'),
                         ('/api/save', {'kind': 'renewal', 'lines': [], 'dg': '20', 'fx': '6.9'}, 'Renewal-tilbud'),
                         ('/api/ccwr/confirm', {}, 'kildedata (CCW-R-import)'), ('/api/pmc/import', {}, 'kildedata (PMC-import)')):
    st, r = call('POST', path, body, EA)
    check(st == 403, f'EA-profil kan ikke ændre {what} (403)')
st, r = call('POST', '/api/renewal/edit', {'rids': [1], 'field': 'comment', 'value': 'x', 'build': 'x'}, REN)
check(st != 403, 'Renewal-profil bevarer sin ret til at rette i Fornyelsesoverblikket')
check(call('POST', '/api/subscriptions/edit', {'id': 'Sub1', 'field': 'notice', 'value': 'x'}, REN)[0] != 403, 'Renewal-profil bevarer sin ret til at rette subscriptions')

with sync_playwright() as p:
    b = p.chromium.launch(); pg = crm_login.browser_page(b, viewport={'width': 1500, 'height': 1000})
    errs = []; pg.on('pageerror', lambda e: errs.append(str(e))); pg.on('dialog', lambda d: d.accept())
    def use(profile):
        pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(profile)});localStorage.setItem('crm_eaa_scope','real');localStorage.setItem('crm_eaa_me','team')")
        pg.reload(); pg.wait_for_timeout(1300)
    def settings_data():
        pg.click('a.nav-item[href="#settingsPanel"]'); pg.click('#settingsTabs [data-tab="data"]'); pg.wait_for_timeout(400)
    def eaa():
        pg.click('a.nav-item[href="#eaaPanel"]'); pg.wait_for_timeout(1500)
    pg.goto(B); use(ADMIN)

    print('2) Import under Indstillinger → Data og import (administrator):')
    settings_data()
    check(pg.is_visible('#eaaDrop') and pg.is_visible('#eaaImportBlock'), 'Felt til EA-data med træk-og-slip og filvælger')
    pg.set_input_files('#eaaFile', FA); pg.wait_for_timeout(1500)
    prev = pg.inner_text('#eaaPreview')
    check('EA Account Mapping' in prev and 'Umbrella Attack' in prev and 'Template overview' in prev and 'Mulige totalrækker (1)' in prev,
          'Forhåndsvisning viser format, alle faner, tom skabelon og totalrække')
    with sqlite3.connect('renewals.db') as c:
        n0 = c.execute('SELECT COUNT(*) FROM eaa_customers').fetchone()[0]
    check(n0 == 0, 'Intet er gemt før bekræftelse')
    pg.click('#eaaCancel'); pg.wait_for_timeout(500)
    check('annulleret' in pg.inner_text('#eaaImportMsg'), 'Annuller: intet gemt')
    # træk-og-slip (rigtig drop-hændelse med en fil)
    b64 = base64.b64encode(open(FA, 'rb').read()).decode()
    pg.evaluate("""([b64,name])=>{const bin=atob(b64),u=new Uint8Array(bin.length);for(let i=0;i<bin.length;i++)u[i]=bin.charCodeAt(i);
        const dt=new DataTransfer();dt.items.add(new File([u],name,{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
        const z=document.getElementById('eaaDrop');z.dispatchEvent(new DragEvent('dragover',{dataTransfer:dt,bubbles:true,cancelable:true}));
        z.dispatchEvent(new DragEvent('drop',{dataTransfer:dt,bubbles:true,cancelable:true}))}""", [b64, 'EA_Account_Mapping_TEST.xlsx'])
    pg.wait_for_timeout(1500)
    check('Forhåndsvisning: EA_Account_Mapping_TEST.xlsx' in pg.inner_text('#eaaPreview'), 'Træk-og-slip af en fil giver forhåndsvisning')
    check('Ukendt testfelt' in pg.inner_text('.eaa-cols') and pg.is_disabled('#eaaConfirm') and 'Bekræft listen' in pg.inner_text('#eaaConfHint'),
          'Ukendte kolonner vises tydeligt, og importen kræver udtrykkelig bekræftelse (review af PR #43)')
    pg.check('#eaaAckCols'); pg.wait_for_timeout(200)
    check(not pg.is_disabled('#eaaConfirm'), 'Efter bekræftelse af kolonnelisten kan importen gennemføres')
    pg.click('#eaaConfirm'); pg.wait_for_timeout(2000)
    check('Importeret: 4 nye' in pg.inner_text('#eaaImportMsg'), f"Bekræft importerer ({pg.inner_text('#eaaImportMsg')[:90]})")
    pg.set_input_files('#eaaFile', FB); pg.wait_for_timeout(1500)
    nconf = pg.locator('#eaaPreview [data-conf]').count()
    check(nconf >= 1 and pg.is_disabled('#eaaConfirm') and 'Vælg' in pg.inner_text('#eaaConfHint'), f'Konflikter ({nconf}) skal vælges, før der kan importeres')
    check('Salg (kontrol)'.lower() in pg.inner_text('#eaaPreview').lower() and 'Skjult salgsfane' in pg.inner_text('#eaaPreview'), 'Skjult Salg-fane vises som kontrolkilde')
    for i in range(nconf):
        pg.locator('#eaaPreview [data-conf]').nth(i).locator('input[type=radio]').first.check()
    check(not pg.is_disabled('#eaaConfirm'), 'Når alt er valgt, kan importen bekræftes')
    pg.click('#eaaConfirm'); pg.wait_for_timeout(2000)
    check('Importeret' in pg.inner_text('#eaaImportMsg'), 'Fil B importeres')
    pg.set_input_files('#eaaFile', FA); pg.wait_for_timeout(1500)
    nd = pg.locator('#eaaPreview [data-kind="kunde"]').count()
    check(nd >= 1 and pg.is_disabled('#eaaConfirm'), f'Genimport: kunder uden sikker reference (Subscription ID) kræver koblingsvalg ({nd})')
    pg.click('#eaaSameAll'); pg.check('#eaaAckCols'); pg.wait_for_timeout(200)
    pg.click('#eaaConfirm'); pg.wait_for_timeout(1500)
    check('0 nye og' in pg.inner_text('#eaaImportMsg'), 'Genimport med "samme kunde" for ens navne giver ingen nye kunder (ingen dubletter)')

    print('3) EA-forsiden og kundevisning (EA-profil):')
    use(EA); eaa()
    cards = pg.eval_on_selector_all('#eaaCards [data-card]', 'x=>x.map(e=>[e.dataset.card,+e.querySelector("b").textContent])')
    check(len(cards) == 5 and all(t in pg.inner_text('#eaaCards') for t in ('kunder', 'aftaler', 'opgaver', 'muligheder', 'Kilde', 'Opdateret')),
          'Fem tal med tælleenhed, kilde og opdateringsdato')
    ok = True
    for key, n in cards:
        pg.click(f'#eaaCards [data-card="{key}"]'); pg.wait_for_timeout(700)
        rows = pg.locator('#eaaItems tbody tr').count() if n else 0
        ok &= rows == n
        pg.click(f'#eaaCards [data-card="{key}"]'); pg.wait_for_timeout(300)
    check(ok, f'Klik på hvert tal viser præcis posterne bag tallet ({cards})')
    pg.click('#eaaCards [data-card="tf"] .unk'); pg.wait_for_timeout(700)
    check('ukendt' in pg.inner_text('#eaaItems').lower(), 'Ukendt TF-dato kan åbnes som egen liste')
    pg.select_option('#eaaMe', 'me'); pg.wait_for_timeout(1000)
    mine = pg.locator('#eaaRows tr[data-id]').count()
    pg.select_option('#eaaMe', 'team'); pg.wait_for_timeout(1000)
    check(mine < pg.locator('#eaaRows tr[data-id]').count(), 'Mine / Hele teamet filtrerer kundelisten')
    pg.fill('#eaaQ', 'alfa'); pg.wait_for_timeout(800)
    check(pg.locator('#eaaRows tr[data-id]').count() == 1, 'Søgning på kunde')
    pg.fill('#eaaQ', ''); pg.wait_for_timeout(800)

    print('4) Opret kunde → mulighed og opgave → genindlæs → forsiden (acceptkriterium):')
    pg.click('#eaaNew'); pg.wait_for_timeout(400)
    pg.fill('#eaaNName', 'TESTKUNDE ALFA'); pg.wait_for_timeout(900)
    check('Mulige dubletter' in pg.inner_text('#eaaNDup') and 'TESTKUNDE ALFA A/S' in pg.inner_text('#eaaNDup'), 'Mulige dubletter vises – intet lægges sammen automatisk')
    pg.fill('#eaaNName', 'TESTKUNDE KAPPA (potentiel)'); pg.wait_for_timeout(700)
    pg.click('#eaaNSave'); pg.wait_for_timeout(1500)
    check(pg.is_visible('#eaaCustDlg') and 'potentiel EA-kunde' in pg.inner_text('#eaaCustDlg .dh'), 'Potentiel EA-kunde oprettet uden kundekort og åbnet')
    pg.fill('#eaaOTitle', 'Ny Security-aftale'); pg.select_option('#eaaOFocus', 'Nyt logo'); pg.select_option('#eaaOOwner', '')
    pg.click('#eaaOAdd'); pg.wait_for_timeout(1200)
    pg.select_option('#eaaAKind', 'opgave'); pg.fill('#eaaAText', 'Book møde'); pg.fill('#eaaADue', (T - __import__('datetime').timedelta(days=2)).isoformat())
    pg.click('#eaaAAdd'); pg.wait_for_timeout(1200)
    dl = pg.inner_text('#eaaCustDlg')
    check('Ny Security-aftale' in dl and 'Book møde' in dl and 'Ikke afklaret' in dl, 'Mulighed (status Ikke afklaret) og opgave er gemt')
    pg.click('#eaaCustDlg [data-close]'); pg.reload(); pg.wait_for_timeout(1300); eaa()
    cards2 = dict(pg.eval_on_selector_all('#eaaCards [data-card]', 'x=>x.map(e=>[e.dataset.card,+e.querySelector("b").textContent])'))
    before = dict(cards)
    check(cards2['customers'] == before['customers'] + 1 and cards2['overdue'] == before['overdue'] + 1 and cards2['no_owner'] == before['no_owner'] + 1,
          'Efter genindlæsning ses kunde, forfalden opgave og mulighed uden ansvarlig på forsiden')
    use(ADMIN); settings_data(); pg.set_input_files('#eaaFile', FA); pg.wait_for_timeout(1500)
    pg.click('#eaaSameAll'); pg.check('#eaaAckCols'); pg.wait_for_timeout(200); pg.click('#eaaConfirm'); pg.wait_for_timeout(1500)
    use(EA); eaa()
    check(dict(pg.eval_on_selector_all('#eaaCards [data-card]', 'x=>x.map(e=>[e.dataset.card,+e.querySelector("b").textContent])')) == cards2,
          'Import af opdateret fil bagefter: intet eget arbejde er tabt')

    print('5) Kundevisning: fælles data er skrivebeskyttede:')
    pg.fill('#eaaQ', 'gamma'); pg.wait_for_timeout(800); pg.click('#eaaRows tr[data-id] >> nth=0'); pg.wait_for_timeout(1200)
    dl = pg.inner_text('#eaaCustDlg')
    check('Fælles Cisco-/Renewal-data' in dl and 'kun visning' in dl.lower() and 'Aftaler fra EA-filer' in dl and 'Umbrella' in dl, 'Kundevisning: aftaler, Umbrella og fælles data (kun visning)')
    check(pg.locator('#eaaCustDlg .eaa-ro input, #eaaCustDlg .eaa-ro select, #eaaCustDlg .eaa-ro button').count() == 0, 'Ingen redigeringsfelter i fælles data')
    pg.click('#eaaCustDlg [data-close]')

    print('6) Kun visning for en profil med "se":')
    call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'perms': {'home': 'view', 'renewal': 'edit', 'ea_accounts': 'view'}}, ADMIN)
    use(REN); eaa()
    check(not pg.is_visible('#eaaNew') and pg.is_visible('.crm-readonly'), 'Renewal-profil med "se": ingen "Opret kunde" og tydelig "Kun visning"')
    pg.fill('#eaaQ', 'alfa'); pg.wait_for_timeout(800); pg.click('#eaaRows tr[data-id] >> nth=0'); pg.wait_for_timeout(1200)
    check(pg.locator('#eaaCustDlg select:not([disabled]), #eaaCustDlg #eaaAAdd, #eaaCustDlg #eaaOAdd').count() == 0, 'Kundevisningen er skrivebeskyttet')
    check(call('POST', '/api/eaa/opp', {'customer_id': 1, 'title': 'x'}, REN)[0] == 403, '... og serveren afviser ændringer (403)')
    pg.click('#eaaCustDlg [data-close]')

    print('7) Demodata er adskilt fra rigtige data:')
    use(ADMIN)
    real_before = call('GET', '/api/eaa/cards?scope=real&me=', profile=ADMIN)[1]['cards']
    settings_data(); pg.click('.eaa-demo-admin summary'); pg.click('#eaaDemoLoad'); pg.wait_for_timeout(3000)
    eaa()
    check(pg.is_visible('#eaaDemoBanner') and pg.is_visible('#eaaScopeWrap') and pg.input_value('#eaaScope') == 'demo', 'Demodata er tydeligt markeret (DEMODATA) og valgt som datasæt')
    pg.screenshot(path='tdb/ea_test_forside.png')
    pg.click('#eaaRows tr[data-id] >> nth=0'); pg.wait_for_timeout(1200); pg.screenshot(path='tdb/ea_test_kunde.png'); pg.click('#eaaCustDlg [data-close]')
    check(call('GET', '/api/eaa/cards?scope=real&me=', profile=ADMIN)[1]['cards'] == real_before, 'Rigtige tal er uændrede efter indlæsning af demodata')
    settings_data(); pg.click('#eaaDemoClear'); pg.wait_for_timeout(1500)
    check('ryddet' in pg.inner_text('#eaaImportMsg') and call('GET', '/api/eaa/scopes', profile=ADMIN)[1]['demo'] == 0
          and call('GET', '/api/eaa/cards?scope=real&me=', profile=ADMIN)[1]['cards'] == real_before, 'Ryd demodata: kun demo slettes')
    settings_data(); pg.set_input_files('#eaaFile', FB); pg.wait_for_timeout(1500); pg.screenshot(path='tdb/ea_test_import.png', full_page=True)
    pg.click('#eaaCancel')
    print('6b) "Samme kunde" kræver valg af ansvarlig (3. gennemgang af PR #43):')
    FE = os.path.abspath('tdb/ens_test.xlsx')
    import io as _io; sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip')); import xlsxwriter
    _b = _io.BytesIO(); _w = xlsxwriter.Workbook(_b, {'in_memory': True})
    for sh, rows in (('Farming', [['Kunde', 'Ansvarlig', 'Next Step'], ['TESTKUNDE OMIKRON A/S', 'Anna', 'Ring']]), ('Renewal prio', [['Kunde', 'Ansvarlig', 'Next Step'], ['TESTKUNDE OMIKRON ApS', 'Bo', 'Ring']])):
        _ws = _w.add_worksheet(sh)
        for i, r in enumerate(rows):
            for j, v in enumerate(r): _ws.write(i, j, v)
    _w.close(); open(FE, 'wb').write(_b.getvalue())
    settings_data(); pg.set_input_files('#eaaFile', FE); pg.wait_for_timeout(1500)
    check(pg.locator('#eaaPreview .eaa-when:visible').count() == 0, 'Ansvarlig-konflikten er skjult, indtil "samme kunde" vælges')
    pg.locator('#eaaPreview [data-kind="kunde"] input[value^="file:"]').check(); pg.wait_for_timeout(200)
    check(pg.locator('#eaaPreview .eaa-when:visible').count() == 1 and pg.is_disabled('#eaaConfirm') and 'Anna' in pg.inner_text('.eaa-when'),
          'Efter "samme kunde": ansvarlig (Anna/Bo) skal vælges, før der kan importeres')
    pg.locator('#eaaPreview .eaa-when label', has_text='Anna').locator('input').check(); pg.wait_for_timeout(200)
    check(not pg.is_disabled('#eaaConfirm'), 'Når ansvarlig er valgt, kan importen bekræftes')
    pg.click('#eaaConfirm'); pg.wait_for_timeout(1500)
    with sqlite3.connect('renewals.db') as c:
        om = c.execute("SELECT owner FROM eaa_customers WHERE name LIKE 'TESTKUNDE OMIKRON%' AND scope='real'").fetchall()
    check(om == [('Anna',)], f'Efter import: én kunde med den valgte ansvarlige Anna ({om})')
    check(not errs, f'Ingen JS-fejl ({errs[:2]})')
    b.close()

print('1b) Review af PR #43 – fund 3: tilbud pr. type og kontakter kun med se-adgang:')
st, cr = call('POST', '/api/eaa/customer/create', {'scope': 'real', 'name': 'TESTKUNDE KORT A/S', 'card': 'TESTKUNDE KORT A/S', 'owner': EA}, EA)
with sqlite3.connect('renewals.db') as c:
    cols = {x[1] for x in c.execute('PRAGMA table_info(quotes)')}
    for kind, draft in (('ea', 'EA-TEST-1'), ('renewal', 'REN-TEST-1')):
        c.execute(f"INSERT INTO quotes(name,draft,version{',kind' if 'kind' in cols else ''}) VALUES(?,?,1{',?' if 'kind' in cols else ''})",
                  ('TESTKUNDE KORT A/S', draft, *((kind,) if 'kind' in cols else ())))
    c.execute("INSERT INTO customer_contacts(customer,name,email) VALUES('TESTKUNDE KORT A/S','Kontakt Test','kontakt@example.com')")
def shared_as(perms):
    call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'perms': perms}, ADMIN)
    st, d = call('GET', f'/api/eaa/customer?scope=real&id={cr["id"]}', profile=EA)
    sh = d.get('shared') or {}
    return st, (None if sh.get('quotes') is None else sorted(q['draft'] for q in sh['quotes'])), sh.get('contacts')
st, qs_, ct = shared_as({'ea_accounts': 'edit', 'quotes_ea': 'view'})
check(st == 200 and qs_ == ['EA-TEST-1'] and ct is None, f'Kun se-adgang til EA-tilbud: kun EA-tilbuddet vises, ingen kontakter ({qs_}, {ct})')
st, qs_, ct = shared_as({'ea_accounts': 'view', 'quotes_renewal': 'view', 'customers': 'view'})
check(st == 200 and qs_ == ['REN-TEST-1'] and ct and ct[0]['name'] == 'Kontakt Test', f'Kun se-adgang til Renewal-tilbud: kun Renewal-tilbuddet; kontakter med kundekartotek ({qs_})')
st, qs_, ct = shared_as({'ea_accounts': 'view'})
check(st == 200 and qs_ is None and ct is None, 'Uden tilbuds- og kundekartoteksadgang: hverken tilbud eller kontakter')
st, qs_, ct = shared_as({'ea_accounts': 'view', 'quotes_ea': 'view', 'quotes_renewal': 'view'})
check(qs_ == ['EA-TEST-1', 'REN-TEST-1'], 'Adgang til begge typer: begge tilbud vises')
call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'reset': True}, ADMIN)   # tilbage til EA-forvalget

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
