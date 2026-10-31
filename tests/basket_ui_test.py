"""v1.31.0 (#59, første kodeleverance): fornyelseskurve i brugerfladen – knappen og dialogen i Fornyelsesoverblikket,
ingen forvalgte kildekurve, opsummering før bekræftelse, kurvnumre og gul ⚠ på linjerne, siden Fornyelseskurve (liste,
kurv, ret navn/ansvarlig/note, fjern, flyt kundekonto til ny kurv, historik), rettigheder og gentagne kald.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE PHI, Anna = administrator, Bo = Renewal, Carl = EA). Kør fra repo-roden: python tests/basket_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import sys, os, io, json, re, datetime, urllib.request, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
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
        with op.open(req, timeout=300) as r: return r.status, json.loads(r.read())
    except urllib.error.HTTPError as e: return e.code, json.loads(e.read() or b'{}')
ADMIN, REN, EA = 'Anna', 'Bo', 'Carl'
T = datetime.date.today()
INST = lambda n: str(890100 + n)

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'reset': True}, ADMIN)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def svc(n):
    acct, name = ('995', 'TESTKUNDE PHI DRIFT ApS') if n >= 5 else ('994', 'TESTKUNDE PHI A/S')
    return {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '9%07d' % n, 'Status': 'ACTIVE',
            'End Date': (T + datetime.timedelta(days=50 + n)).strftime('%d-%b-%Y'), 'PAK/Serial Number': 'FOCP%04d' % n, 'Instance Number': INST(n),
            'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': acct, 'End Customer Name': name,
            'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(range(1, 7)): ws.write_row(5 + i, 0, [svc(n).get(h, '') for h in HDR])
wb.close()
st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
st2, cf = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'category': 'service', 'force_category': 'service'}, ADMIN)
check(st == 200 and st2 == 200, f'CCW-R-eksport indlæst ({st}/{st2})')
def overview(): return {r['instance']: r for r in call('GET', '/api/renewal?' + urllib.parse.urlencode({'q': 'TESTKUNDE PHI'}), profile=REN)[1]['rows']}
O = overview()
check(len(O) == 6, f'6 linjer i overblikket ({len(O)})')
build = call('GET', '/api/renewal?q=TESTKUNDE+PHI', profile=REN)[1]['build']

print('1) Rettigheder på serveren:')
st, x = call('POST', '/api/baskets/move', {'source': 'overview', 'rids': [O[INST(6)]['rid']], 'build': build, 'target': {'new': {'name': 'x'}}, 'confirm': True}, EA)
check(st == 403 and x.get('forbidden'), 'En profil uden redigeringsret til overblikket kan ikke oprette en kurv (403)')
st, x = call('GET', '/api/baskets', profile=REN)
check(st == 200 and x['baskets'] == [], 'Bo kan se kurvelisten (tom)')
st, x = call('POST', '/api/baskets/move', {'source': 'overview', 'rids': [O[INST(6)]['rid']], 'build': 'gammel', 'target': {'new': {'name': 'x'}}, 'confirm': True}, REN)
check(st == 409 and x.get('stale'), 'Forældet udgave af overblikket afvises (409) – intet gemt')

with sync_playwright() as p:
    br = p.chromium.launch(); pg = crm_login.browser_page(br, viewport={'width': 1500, 'height': 1000})
    errs, dialogs, policy = [], [], {'answer': True}
    pg.on('pageerror', lambda e: errs.append(str(e)))
    def on_dialog(d):
        dialogs.append(d.message)
        d.accept() if policy['answer'] else d.dismiss()
    pg.on('dialog', on_dialog)
    def use(profile):
        # v1.39.3 (#146): kolonnen Tilbudsnr. (med kladdenumrene) vælges – standardkolonnerne viser den ikke
        pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(profile)});localStorage.setItem('crm.cols.renewal',JSON.stringify(['sel','customer','product','end','status','value','quote']))"); pg.reload(); pg.wait_for_timeout(1500)
    def to_overview():
        pg.click('a.nav-item[href="#renewalPanel"]'); pg.wait_for_timeout(800)
        pg.fill('#rnQ', 'TESTKUNDE PHI'); pg.wait_for_timeout(1200)
    def tick(*ns):
        for n in ns:
            rid = overview()[INST(n)]['rid']
            pg.check(f'#rnRows [data-sel="{rid}"]')
    def plan_text():
        pg.wait_for_function("document.querySelector('#bkDlgPlan') && !document.querySelector('#bkDlgPlan').innerText.includes('Beregner')", timeout=15000)
        return pg.inner_text('#bkDlgPlan')
    pg.goto(B); use(REN)

    print('2) Flyt til fornyelseskurv fra overblikket – ny kurv:')
    to_overview()
    check(pg.is_hidden('#rnBasket'), 'Knappen vises ikke uden markerede linjer (v1.39.3: handlingsbjælken kun ved markering)')
    tick(1, 2, 3)
    check(pg.is_visible('#rnBasket') and pg.is_enabled('#rnBasket'), 'Knappen vises og er aktiv, når linjer er markeret')
    pg.click('#rnBasket'); pg.wait_for_selector('#bkDialog[open]')
    t = plan_text()
    check('Tilføjes til (ny gentegningskladde): 3 linjer' in t, f'Opsummeringen viser, hvad der tilføjes ({t[:120]!r})')
    check(pg.inner_text('#bkDlgSrc').strip() == '', 'Ingen kildekurve at vælge (linjerne ligger ikke i en kurv)')
    pg.fill('#bkDlgName', 'TESTKUNDE PHI – switche'); pg.wait_for_timeout(700); plan_text()
    dialogs.clear(); policy['answer'] = True
    pg.dblclick('#bkDlgGo'); pg.wait_for_timeout(2500)
    check(any('lagt i GK-00001' in d for d in dialogs), f'Bekræftelse: lagt i GK-00001 ({[d[:60] for d in dialogs]})')
    st, L = call('GET', '/api/baskets?state=', profile=REN)
    check([b['number'] for b in L['baskets']] == ['GK-00001'], 'Dobbeltklik giver kun én kurv')
    pg.wait_for_selector('#bkDetail h3')
    check('GK-00001 · TESTKUNDE PHI – switche' in pg.inner_text('#bkDetail h3') and pg.locator('#bkDetail [data-bkm]').count() == 3,
          'Kurvsiden åbner med de 3 linjer')
    check(pg.locator('#bkDetail .rn-cat-in_progress').count() == 3, 'Linjerne er I gang i kurven')
    O = overview()
    check(all(O[INST(n)]['status_cat'] == 'I gang' and O[INST(n)]['customer_status'] == '' and O[INST(n)]['treatment'] == 'I gentegningskladde' for n in (1, 2, 3)),
          'Overblikket: I gang via kurven, ingen status skrevet')

    print('3) Anden kurv – kildekurve uden forvalg, linjen bevares (⚠):')
    to_overview(); tick(3, 4)
    pg.click('#rnBasket'); pg.wait_for_selector('#bkDialog[open]'); plan_text()
    box = pg.locator('#bkDlgSrc [data-bk-rm]')
    check(box.count() == 1 and not box.first.is_checked(), 'GK-00001 vises som kildekurv – IKKE valgt på forhånd')
    t = plan_text()
    check('Tilføjes til (ny gentegningskladde): 2 linjer' in t and 'Bevares i GK-00001: 1' in t and 'Fjernes fra' not in t, f'Opsummering: tilføjes 2, bevares 1 ({t[:160]!r})')
    pg.fill('#bkDlgName', 'TESTKUNDE PHI – WLAN'); pg.wait_for_timeout(600); plan_text()
    dialogs.clear(); policy['answer'] = False
    pg.click('#bkDlgGo'); pg.wait_for_timeout(2000)
    check(any('lagt i GK-00002' in d for d in dialogs), 'GK-00002 oprettet')
    to_overview()
    row3 = pg.locator(f'#rnRows tr[data-rid="{overview()[INST(3)]["rid"]}"]')
    check(row3.locator('.bk-warn').count() == 1 and row3.locator('.bk-warn').get_attribute('title') == 'Linjen ligger i gentegningskladde GK-00001 og GK-00002',
          'Gul ⚠ med kurvnumrene ved musen over')
    check(row3.locator('.rn-blink').all_inner_texts() == ['GK-00001', 'GK-00002'], 'Linjen viser begge kurvnumre')
    os.makedirs('shots', exist_ok=True); row3.locator('.bk-warn').hover(); pg.wait_for_timeout(300)
    pg.locator('#renewalPanel .tablewrap').screenshot(path='shots/basket_overblik.png')

    print('4) Flyt fra overblikket med aktivt valgt kilde:')
    tick(3)
    pg.click('#rnBasket'); pg.wait_for_selector('#bkDialog[open]'); plan_text()
    pg.check('input[name="bkTarget"][value="open"]')
    v = pg.evaluate("[...document.querySelectorAll('#bkDlgOpen option')].find(o=>o.textContent.startsWith('GK-00002')).value")
    pg.select_option('#bkDlgOpen', v)
    plan_text()
    pg.check('#bkDlgSrc [data-bk-rm]'); pg.wait_for_timeout(300)
    t = plan_text()
    pg.locator('#bkDialog').screenshot(path='shots/basket_dialog.png')
    check('Fjernes fra GK-00001: 1' in t and 'Ligger allerede i GK-00002: 1' in t and 'Tilføjes til GK-00002: 0' in t,
          f'Opsummering: fjernes fra GK-00001, ligger allerede i GK-00002 ({t[:200]!r})')
    dialogs.clear(); policy['answer'] = False
    pg.click('#bkDlgGo'); pg.wait_for_timeout(2000)
    O = overview()
    check([b['number'] for b in O[INST(3)]['baskets']] == ['GK-00002'] and O[INST(3)]['customer_status'] == '',
          'Linjen ligger nu kun i GK-00002 – ingen status ændret')

    print('5) Siden Fornyelseskurve – liste, ret, fjern, flyt kundekonto, historik:')
    pg.click('a.nav-item[href="#basketPanel"]'); pg.wait_for_timeout(1500)
    check(pg.locator('#bkList tr[data-bk]').count() == 2, 'Listen viser de to kurve')
    pg.click('#bkList tr[data-bk] >> text=GK-00002'); pg.wait_for_selector('#bkDetail h3')
    pg.fill('#bkName', 'TESTKUNDE PHI – WLAN og drift'); pg.select_option('#bkOwner', 'Anna'); pg.fill('#bkNote', 'Fælles udløb i CCWR')
    pg.click('#bkSave'); pg.wait_for_timeout(1500)
    st, L = call('GET', '/api/baskets', profile=REN)
    b2 = next(x for x in L['baskets'] if x['number'] == 'GK-00002')
    check(b2['name'] == 'TESTKUNDE PHI – WLAN og drift' and b2['owner'] == 'Anna' and b2['note'] == 'Fælles udløb i CCWR', 'Navn, ansvarlig og note er gemt')
    pg.locator('#bkDetail [data-bkm]').first.check()
    dialogs.clear(); policy['answer'] = True
    pg.click('#bkRemove'); pg.wait_for_timeout(2000)
    check(any('ikke et kundefravalg' in d for d in dialogs), 'Fjernelse forklarer, at det ikke er et kundefravalg')
    check('1 fjernet' in pg.inner_text('#bkMsg') and pg.locator('#bkDetail details summary').count() == 1, 'Linjen er fjernet og står under "Fjernede og flyttede linjer"')
    O = overview()
    check(sum(1 for n in (3, 4) if O[INST(n)]['baskets'] == []) == 1 and all(O[INST(n)]['customer_status'] == '' for n in (3, 4)), 'Ingen status skrevet ved fjernelse')
    # Kundekonto: læg 5 og 6 (anden kundekonto) i GK-00001 via API, og flyt kontoen til en ny kurv fra kurvsiden
    st, x = call('POST', '/api/baskets/move', {'source': 'overview', 'rids': [O[INST(5)]['rid'], O[INST(6)]['rid']], 'build': call('GET', '/api/renewal?q=TESTKUNDE+PHI', profile=REN)[1]['build'],
                                              'target': {'basket_id': next(x['id'] for x in L['baskets'] if x['number'] == 'GK-00001')}, 'confirm': True}, REN)
    check(st == 200 and x['added_now'] == 2, 'Linje 5 og 6 lagt i GK-00001')
    pg.click('#bkList tr[data-bk] >> text=GK-00001'); pg.wait_for_selector('#bkDetail #bkAcct')
    pg.select_option('#bkAcct', '995')
    check(pg.locator('#bkDetail [data-bkm]:checked').count() == 2 and 'kundekonto 995' in pg.inner_text('#bkMsg'), 'Markér kundekonto markerer kontoens 2 linjer')
    pg.locator('#basketPanel').screenshot(path='shots/basket_kurv.png')
    pg.click('#bkMove'); pg.wait_for_selector('#bkDialog[open]')
    check('fjernes kun fra denne gentegningskladde' in pg.inner_text('#bkDlgBody') and pg.locator('#bkDlgSrc [data-bk-rm]').count() == 0,
          'Fra en kurv: linjerne fjernes kun fra denne kurv (ingen andre kildekurve at vælge)')
    t = plan_text()
    check('Fjernes fra GK-00001: 2' in t and 'Tilføjes til (ny gentegningskladde): 2' in t, f'Opsummering ved flytning fra kurven ({t[:160]!r})')
    pg.fill('#bkDlgName', 'TESTKUNDE PHI DRIFT'); pg.wait_for_timeout(600); plan_text()
    pg.click('#bkDlgGo'); pg.wait_for_timeout(2000)
    st, L = call('GET', '/api/baskets', profile=REN)
    b3 = next((x for x in L['baskets'] if x['number'] == 'GK-00003'), None)
    check(b3 and b3['lines'] == 2 and b3['name'] == 'TESTKUNDE PHI DRIFT', 'Kundekontoen har fået sin egen kurv GK-00003')
    pg.click('#bkDetail [data-hist-type="basket"]'); pg.wait_for_selector('#histDialog[open]'); pg.wait_for_timeout(1200)
    h = pg.inner_text('#histBody')
    check('Linje lagt i gentegningskladde' in h and 'Linje fjernet fra gentegningskladde' in h and 'Bo' in h, '🕘 Historik på kurven viser hændelser med person')
    pg.click('#histClose')

    print('6) Uden redigeringsret: kun visning:')
    use(EA)
    pg.goto(B + '/#basketPanel'); pg.reload(); pg.wait_for_timeout(1800)
    if pg.locator('#bkList tr[data-bk]').count():
        pg.locator('#bkList tr[data-bk]').first.click(); pg.wait_for_timeout(1200)
        check(pg.locator('#bkRemove').count() == 0 and pg.locator('#bkName').is_disabled(), 'EA-profilen ser kurven uden knapper til at ændre')
    else:
        check('Ingen' in pg.inner_text('#bkList') or 'adgang' in pg.inner_text('#bkList').lower() or 'ret' in pg.inner_text('#bkList').lower(),
              'EA-profilen uden se-ret får ingen kurve vist')
    check(not errs, f'Ingen JS-fejl ({errs[:3]})')
    br.close()

st, v = call('GET', '/api/activity/verify', profile=ADMIN)
check(st == 200 and v.get('ok'), 'Aktivitetsloggen er intakt')
print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
