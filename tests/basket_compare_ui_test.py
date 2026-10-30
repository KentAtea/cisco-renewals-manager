"""v1.37.0 (#74, PR 2): "Sammenhold med CCWR-eksport" – rettigheder på serveren og skærmtest af dialogen: fire grupper,
valg pr. linje (også "sæt markerede til…"), Flyt hertil/Læg også her, låste linjer, gem samlet, markeringer og historik.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE SIGMA, Anna = administrator, Bo = Renewal, Carl = EA). Kør fra repo-roden: python tests/basket_compare_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import sys, os, io, json, re, datetime, urllib.request, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter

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
INST = lambda n: str(661200 + n)
END = {n: T + datetime.timedelta(days=50 + n) for n in range(1, 8)}

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'reset': True}, ADMIN)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def svc(n):
    return {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '5%07d' % n, 'Status': 'ACTIVE', 'End Date': END[n].strftime('%d-%b-%Y'),
            'PAK/Serial Number': 'FOCS%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
            'End Customer ID': '997', 'End Customer Name': 'TESTKUNDE SIGMA A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(sorted(END)): ws.write_row(5 + i, 0, [svc(n).get(h, '') for h in HDR])
wb.close()
st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
st2, cf = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'}, ADMIN)
check(st == 200 and st2 == 200, f'CCW-R-eksport indlæst ({st}/{st2})')
def ov(): return call('GET', '/api/renewal?' + urllib.parse.urlencode({'q': 'TESTKUNDE SIGMA'}), profile=REN)[1]
def overview(): return {r['instance']: r for r in ov()['rows']}
O = overview()
def move(ns, name):
    return call('POST', '/api/baskets/move', {'source': 'overview', 'rids': [O[INST(n)]['rid'] for n in ns], 'build': ov()['build'],
                                              'target': {'new': {'name': name}}, 'confirm': True}, REN)
st, r = move([1, 2, 3, 4], 'Sigma – UI (opdigtet)')
check(st == 200 and r.get('target') == 'GK-00001', f'GK-00001 med linje 1-4 ({st})')
bid = r['target_id']
st, r2 = move([5], 'Sigma – anden (opdigtet)')
bid2 = r2['target_id']
st, r = call('POST', '/api/renewal/edit', {'rids': [O[INST(2)]['rid']], 'field': 'customer_status', 'value': 'Booket', 'reason': 'Testårsag (opdigtet)', 'build': ov()['build']}, REN)
check(st == 200, 'Linje 2 er Booket (låst)')

def quote_file(spec):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet()
    ws.write(1, 1, 'Quote Number'); ws.write(1, 2, 'Q-SYN-74UI')
    head = {0: 'Product Number', 1: 'Product Description', 3: 'PAK/Serial Number', 4: 'Instance Number', 5: 'Major/Minor', 16: 'Start Date', 17: 'End Date',
            18: 'Quantity', 25: 'Extended Net Price', 30: 'End Customer Name', 35: 'Line Type'}
    for col, t in head.items(): ws.write(26, col, t)
    for i, (n, shift) in enumerate(spec):
        r = 27 + i; s = END[n] + datetime.timedelta(days=1 + shift)
        ws.write(r, 0, 'C9300-24P'); ws.write(r, 1, 'Switch (opdigtet)'); ws.write(r, 3, 'FOCS%04d' % n); ws.write(r, 4, INST(n)); ws.write(r, 5, 'Major')
        ws.write(r, 16, s.isoformat()); ws.write(r, 17, (s + datetime.timedelta(days=364)).isoformat())
        ws.write(r, 18, '1'); ws.write(r, 25, '100'); ws.write(r, 30, 'TESTKUNDE SIGMA A/S'); ws.write(r, 35, 'RENEW')
    wb.close()
    return b.getvalue()
FILE = quote_file([(1, 0), (2, 0), (5, 0), (6, 0), (3, 30)])   # mangler i filen: 4 · ændret dato: 3 · kun i filen: 5 (i GK-00002), 6
os.makedirs('shots', exist_ok=True)
fpath = os.path.abspath('shots/ccwr_compare_synth.xlsx')
open(fpath, 'wb').write(FILE)

print('1) Rettigheder på serveren:')
st, x = call('POST', f'/api/baskets/compare/preview?id={bid}', raw=FILE, profile=EA, headers={'X-Filename': 'ccwr.xlsx'})
check(st == 403 and x.get('forbidden'), f'Forhåndsvisning uden redigeringsret til overblikket: afvist (403) ({st})')
st, x = call('POST', '/api/baskets/compare/confirm', {'token': 'x', 'key': 'x'}, EA)
check(st == 403 and x.get('forbidden'), f'Gem uden redigeringsret: afvist (403) ({st})')
st, x = call('POST', f'/api/baskets/compare/preview?id={bid}', raw=FILE, profile=REN, headers={'X-Filename': 'ccwr.xlsx'})
check(st == 200 and x['counts']['match'] == 2 and x['counts']['missing'] == 1 and x['counts']['extra'] == 2 and x['counts']['date'] == 1,
      f"Bo får forhåndsvisningen ({x.get('counts')})")
st, y = call('POST', '/api/baskets/compare/confirm', {'token': x['token'], 'key': x['key']}, REN)
check(st == 400 and 'vælg Fravælg, Fjern eller Behold' in y.get('error', ''), f'Gem uden valg: afvist (400), intet gemt ({st})')
st, y = call('POST', '/api/baskets/compare/confirm', {'token': x['token'], 'key': 'forældet'}, REN)
check(st == 409 and y.get('plan'), 'Forældet kontrolnøgle: 409 med den nye forhåndsvisning')
check(not call('GET', f'/api/baskets/detail?id={bid}', profile=REN)[1]['compares'], 'Ingen sammenholdning gemt endnu')

from playwright.sync_api import sync_playwright
print('2) Brugerflade:')
with sync_playwright() as p:
    br = p.chromium.launch(); pg = crm_login.browser_page(br, viewport={'width': 1500, 'height': 1000})
    errs = []
    pg.on('pageerror', lambda e: errs.append(str(e)))
    def use(profile):
        pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(profile)})"); pg.reload(); pg.wait_for_timeout(1500)
    pg.goto(B + '/'); use(REN)
    pg.click('a.nav-item[href="#basketPanel"]'); pg.wait_for_timeout(1500)
    pg.click('#bkList tr[data-bk] >> text=GK-00001'); pg.wait_for_selector('#bkDetail h3')
    check(pg.locator('#bkCompare').is_visible(), 'Knappen "Sammenhold med CCWR-eksport…" vises på en åben gentegningskladde')
    pg.click('#bkCompare'); pg.wait_for_selector('#bkCmpFile', state='attached')
    pg.set_input_files('#bkCmpFile', fpath); pg.wait_for_selector('#bkCmpGo')
    txt = pg.inner_text('#bkCmpPlan')
    check(all(t in txt for t in ('Stemmer (2)', 'I gentegningskladden, men ikke i filen (1)', 'I filen, men ikke i gentegningskladden (2)', 'Ændret dato (1)')),
          'Dialogen viser de fire grupper med antal')
    check('Q-SYN-74UI' in txt, 'Cisco-tilbudsnummeret vises')
    check(pg.locator('#bkCmpGo').is_disabled() and '2 linjer mangler et valg' in pg.inner_text('#bkCmpGoMsg'),
          'Gem er låst, indtil linje 4 har et valg og linje 5 har Flyt/Læg også')
    check(pg.locator(f'[data-cmp-x="I:{INST(6)}"]').is_checked(), 'Linje 6 (kun i filen) har flueben på forhånd')
    # Sæt markerede til… Fravælg (foreløbigt) med årsag
    pg.check('#bkCmpMAll'); pg.select_option('#bkCmpBulk', 'decline'); pg.select_option('#bkCmpBulkR', 'Kunden har fravalgt'); pg.click('#bkCmpBulkGo'); pg.wait_for_timeout(300)
    check(pg.locator(f'[data-cmp-m]').first.input_value() == 'decline', '"Sæt markerede til…" sætter valget på linjerne')
    check('1 linje mangler et valg' in pg.inner_text('#bkCmpGoMsg'), 'Kun linje 5 mangler nu et valg')
    pg.check(f'[data-cmp-mode="I:{INST(5)}"][value="move"]'); pg.wait_for_timeout(200)
    check(not pg.locator('#bkCmpGo').is_disabled(), 'Gem er nu muligt')
    pg.locator('#bkCmpDlg').screenshot(path='shots/basket_compare_dialog.png')
    pg.click('#bkCmpGo'); pg.wait_for_timeout(2000)
    check(not pg.locator('#bkCmpDlg').is_visible(), 'Dialogen lukker efter gem')
    check('Sammenholdning 1 gemt' in pg.inner_text('#bkMsg'), f"Kvittering på kladdesiden ({pg.inner_text('#bkMsg')[:80]})")
    det = pg.inner_text('#bkDetail')
    check('Foreløbigt fravalgt i gentegningskladde (Kunden har fravalgt)' in det, 'Linje 4 markeret foreløbigt fravalgt på kladdesiden')
    check('Ændret dato' in det, 'Linje 3 markeret Ændret dato')
    pg.click('#bkDetail .bk-cmp-hist summary'); pg.wait_for_timeout(200)
    check('gælder' in pg.inner_text('#bkDetail .bk-cmp-hist') and 'Q-SYN-74UI' in pg.inner_text('#bkDetail .bk-cmp-hist'), 'Historikken viser runden')
    pg.locator('#basketPanel').screenshot(path='shots/basket_compare_after.png')
    O2 = overview()
    check(O2[INST(4)]['status_cat_key'] == 'in_progress' and O2[INST(4)]['customer_status'] == '' and 'Foreløbigt fravalgt i gentegningskladde GK-00001' in O2[INST(4)]['treatment'],
          f"Overblikket: linje 4 I gang, ingen status skrevet ({O2[INST(4)]['treatment']})")
    check([b['number'] for b in O2[INST(5)]['baskets']] == ['GK-00001'] and [b['number'] for b in O2[INST(6)]['baskets']] == ['GK-00001'],
          'Linje 5 flyttet fra GK-00002, linje 6 lagt i GK-00001')
    pg.click('#bkDetail [data-hist-type="basket"]'); pg.wait_for_timeout(900)
    h = pg.inner_text('#histBody')
    check('Gentegningskladde sammenholdt med CCWR-eksport' in h and 'Bo · testprofil' in h, 'Historikken viser sammenholdningen med person')
    pg.click('#histClose')

    print('3) Sene svar overtager ikke en ny dialog (gennemgang af PR #119):')
    held, posts, previews = [], [], {}
    def hold(route):
        held.append(route)
    pg.route('**/api/baskets/compare/preview**', hold)
    pg.on('request', lambda r: posts.append(json.loads(r.post_data)) if r.method == 'POST' and '/api/baskets/compare/confirm' in r.url else None)
    def on_resp(r):
        if '/api/baskets/compare/preview' in r.url:
            try: previews[urllib.parse.unquote(r.request.headers.get('x-filename', ''))] = r.json()
            except Exception: pass
    pg.on('response', on_resp)
    def release(i):
        held[i].continue_(); pg.wait_for_timeout(1200)
    fA, fB, fC = (os.path.abspath(f'shots/ccwr_{k}.xlsx') for k in 'ABC')
    open(fA, 'wb').write(FILE)                                               # GK-00001: linje 4 mangler → kræver valg
    open(fB, 'wb').write(quote_file([(n, 0) for n in (1, 2, 3, 4, 5, 6)]))   # GK-00001: alt stemmer
    open(fC, 'wb').write(quote_file([(7, 0)]))                               # GK-00002: linje 7 kan lægges i
    def ncompares(b): return len(call('GET', f'/api/baskets/detail?id={b}', profile=REN)[1]['compares'])
    n1, n2 = ncompares(bid), ncompares(bid2)
    # a) To kladder: preview A på GK-00001 holdes tilbage; Escape; ny dialog på GK-00002 med fil C; C svarer, derefter A.
    pg.click('#bkCompare'); pg.wait_for_selector('#bkCmpFile', state='attached'); pg.set_input_files('#bkCmpFile', fA); pg.wait_for_timeout(500)
    pg.keyboard.press('Escape'); pg.wait_for_timeout(300)
    check(not pg.locator('#bkCmpDlg').is_visible() and len(held) == 1, 'Escape lukker dialogen, mens svaret på fil A holdes tilbage')
    pg.click('#bkList tr[data-bk] >> text=GK-00002'); pg.wait_for_selector('#bkDetail h3 >> text=GK-00002')
    pg.click('#bkCompare'); pg.wait_for_selector('#bkCmpFile', state='attached'); pg.set_input_files('#bkCmpFile', fC); pg.wait_for_timeout(500)
    release(1); release(0)
    txt = pg.inner_text('#bkCmpPlan')
    check('Sammenhold GK-00002' in pg.inner_text('#bkCmpTitle') and 'ccwr_C.xlsx' in txt and 'ccwr_A.xlsx' not in txt and 'lægges i GK-00002' in txt,
          'Det sene svar for GK-00001 overtager ikke dialogen for GK-00002')
    pg.click('#bkCmpGo'); pg.wait_for_timeout(1800)
    check(posts and posts[-1]['basket_id'] == bid2 and posts[-1]['token'] == previews.get('ccwr_C.xlsx', {}).get('token'),
          f"Gem sender GK-00002 med fil C's forhåndsvisning ({posts[-1].get('basket_id') if posts else None})")
    check(ncompares(bid2) == n2 + 1 and ncompares(bid) == n1, 'Sammenholdningen er gemt på GK-00002 – intet på GK-00001')
    # b) Samme kladde: fil A og derefter fil B; B svarer først, A sidst → B gælder, og Gem sender B.
    held.clear()
    pg.click('#bkList tr[data-bk] >> text=GK-00001'); pg.wait_for_selector('#bkDetail h3 >> text=GK-00001')
    pg.click('#bkCompare'); pg.wait_for_selector('#bkCmpFile', state='attached')
    pg.set_input_files('#bkCmpFile', fA); pg.wait_for_timeout(400); pg.set_input_files('#bkCmpFile', fB); pg.wait_for_timeout(400)
    check(len(held) == 2, 'To forhåndsvisninger holdes tilbage')
    release(1); release(0)
    txt = pg.inner_text('#bkCmpPlan')
    check('ccwr_B.xlsx' in txt and 'ccwr_A.xlsx' not in txt, 'Det seneste filvalg (B) gælder, selv om svaret på A kommer sidst')
    check(not pg.locator('#bkCmpGo').is_disabled(), 'Gem er muligt (B kræver intet valg – A ville have krævet et valg)')
    pg.click('#bkCmpGo'); pg.wait_for_timeout(1800)
    check(posts[-1]['basket_id'] == bid and posts[-1]['token'] == previews.get('ccwr_B.xlsx', {}).get('token') and posts[-1]['token'] != previews.get('ccwr_A.xlsx', {}).get('token'),
          'Gem sender GK-00001 med fil B\'s forhåndsvisning')
    check(ncompares(bid) == n1 + 1, 'Én ny sammenholdning på GK-00001')
    pg.unroute('**/api/baskets/compare/preview**')
    check(not errs, f'Ingen JavaScript-fejl ({errs[:2]})')
    br.close()

print()
print('ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
