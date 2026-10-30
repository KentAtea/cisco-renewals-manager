"""#75 PR B (v1.38.0): "Opret tilbud fra gentegningskladde" i brugerfladen – rettigheder på serveren, besked uden
sammenholdning, knappen på kladden fylder tilbudsskærmen med linjerne fra Cisco-filen, gem giver henvisning til kladden
(også på en ny version), kladden viser sine tilbud, tilbuddet viser sin kladde, booking gør kladdens foreløbige fravalg
endelige og foreslår at afslutte kladden.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE MY, Anna = administrator, Bo = Renewal, Carl = EA). Kør fra repo-roden: python tests/basket_quote_ui_test.py"""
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
D = datetime.timedelta
INST = lambda n: str(663300 + n)
END = {n: T + D(50 + n) for n in range(1, 6)}

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'reset': True}, ADMIN)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def svc(n):
    return {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '6%07d' % n, 'Status': 'ACTIVE', 'End Date': END[n].strftime('%d-%b-%Y'),
            'PAK/Serial Number': 'FOCM%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
            'End Customer ID': '998', 'End Customer Name': 'TESTKUNDE MY A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(sorted(END)): ws.write_row(5 + i, 0, [svc(n).get(h, '') for h in HDR])
wb.close()
st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
st2, cf = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'category': 'service', 'force_category': 'service'}, ADMIN)
check(st == 200 and st2 == 200, f'CCW-R-eksport indlæst ({st}/{st2})')
def ov(): return call('GET', '/api/renewal?' + urllib.parse.urlencode({'q': 'TESTKUNDE MY'}), profile=REN)[1]
def overview(): return {r['instance']: r for r in ov()['rows']}
O = overview()
def move(ns, name):
    return call('POST', '/api/baskets/move', {'source': 'overview', 'rids': [O[INST(n)]['rid'] for n in ns], 'build': ov()['build'],
                                              'target': {'new': {'name': name}}, 'confirm': True}, REN)
st, r = move([1, 2, 3], 'My – tilbud (opdigtet)'); bid = r['target_id']
st, r = move([4], 'My – uden sammenholdning (opdigtet)'); bid2 = r['target_id']
def quote_file(spec):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet()
    ws.write(1, 1, 'Quote Number'); ws.write(1, 2, 'Q-SYN-75UI')
    head = {0: 'Product Number', 1: 'Product Description', 3: 'PAK/Serial Number', 4: 'Instance Number', 5: 'Major/Minor', 9: 'Service Level',
            16: 'Start Date', 17: 'End Date', 18: 'Quantity', 25: 'Extended Net Price', 30: 'End Customer Name', 35: 'Line Type'}
    for col, t in head.items(): ws.write(26, col, t)
    for i, (inst, ser, s, typ) in enumerate(spec):
        r = 27 + i
        ws.write(r, 0, 'C9300-24P'); ws.write(r, 1, 'Switch (opdigtet)'); ws.write(r, 3, ser); ws.write(r, 4, inst); ws.write(r, 5, 'Major'); ws.write(r, 9, 'C4P')
        ws.write(r, 16, s.isoformat()); ws.write(r, 17, (s + D(364)).isoformat()); ws.write(r, 18, '1'); ws.write(r, 25, '200')
        ws.write(r, 30, 'TESTKUNDE MY A/S'); ws.write(r, 35, typ)
    wb.close()
    return b.getvalue()
FILE = quote_file([(INST(1), 'FOCM0001', END[1] + D(1), 'RENEW'), (INST(2), 'FOCM0002', END[2] + D(1), 'RENEW'), ('663399', 'NEWM0001', T + D(5), 'NEW')])

print('1) Rettigheder og forudsætninger på serveren:')
st, x = call('GET', f'/api/baskets/quote-source?id={bid}', profile=EA)
check(st == 403, f'EA-profil: afvist (403) ({st})')
st, x = call('GET', f'/api/baskets/quote-source?id={bid}', profile=REN)
check(st == 409 and 'Sammenhold gentegningskladden' in x.get('error', ''), f'Uden sammenholdning: 409 med besked ({st})')
st, p = call('POST', f'/api/baskets/compare/preview?id={bid}', raw=FILE, profile=REN, headers={'X-Filename': 'ccwr_my.xlsx'})
mid3 = str({x['instance']: x for x in p['groups']['missing']}[INST(3)]['member_id'])
st, r = call('POST', '/api/baskets/compare/confirm', {'token': p['token'], 'key': p['key'], 'missing': {mid3: {'action': 'decline', 'reason': 'Tech refresh'}}}, REN)
check(st == 200 and r['run_no'] == 1, f'Sammenholdning gemt (linje 3 foreløbigt fravalgt "Tech refresh") ({st})')
st, x = call('GET', f'/api/baskets/quote-source?id={bid}', profile=REN)
check(st == 200 and [l['instance'] for l in x['lines']] == [INST(1), INST(2), '663399'], f"Kilde: linje 1, 2 og NEW ({[l['instance'] for l in x.get('lines', [])]})")

from playwright.sync_api import sync_playwright
print('2) Brugerflade:')
os.makedirs('shots', exist_ok=True)
with sync_playwright() as pw:
    br = pw.chromium.launch(); pg = crm_login.browser_page(br, viewport={'width': 1500, 'height': 1000})
    errs, alerts = [], []
    pg.on('pageerror', lambda e: errs.append(str(e)))
    dismiss = {'next': False}
    def on_dialog(d):
        alerts.append(d.message)
        if dismiss['next'] and d.message.startswith('Opret tilbud fra gentegningskladde?'):
            dismiss['next'] = False; d.dismiss()
        else:
            d.accept()
    pg.on('dialog', on_dialog)
    pg.goto(B + '/'); pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(REN)})"); pg.reload(); pg.wait_for_timeout(1500)
    pg.click('a.nav-item[href="#basketPanel"]'); pg.wait_for_timeout(1200)
    pg.click('#bkList tr[data-bk] >> text=GK-00002'); pg.wait_for_selector('#bkDetail h3 >> text=GK-00002')
    pg.click('#bkQuote'); pg.wait_for_timeout(800)
    check(any('Sammenhold gentegningskladden' in a for a in alerts), 'Kladde uden sammenholdning: besked om at sammenholde først')
    pg.click('#bkList tr[data-bk] >> text=GK-00001'); pg.wait_for_selector('#bkDetail h3 >> text=GK-00001')
    pg.click('#bkQuote'); pg.wait_for_timeout(2500)
    msg = pg.inner_text('#importMessage')
    check(pg.locator('#createPanel').is_visible() and '3 linjer fra gentegningskladden GK-00001' in msg and 'GK-00001' in pg.inner_text('#selectedFile'),
          f'Tilbudsskærmen er klar med kladdens linjer ({msg[:90]})')
    check(pg.input_value('#name') == 'TESTKUNDE MY A/S', 'Kunden er udfyldt fra Cisco-filen')
    pg.fill('#draft', 'KL-UI-75B')
    owner = pg.evaluate("[...document.querySelectorAll('#owner option')].map(o=>o.value).find(v=>v)")
    pg.select_option('#owner', owner)
    if not pg.input_value('#fx'):
        pg.click('#unlock'); pg.fill('#fx', '6.9'); pg.fill('#fxdate', T.isoformat()); pg.fill('#fxReason', 'Testkurs (opdigtet)'); pg.click('#relock'); pg.wait_for_timeout(300)
    pg.click('#createQuote'); pg.wait_for_timeout(2000)
    check(pg.locator('#lines tr').count() == 3, f"Tre tilbudslinjer i tilbuddet ({pg.locator('#lines tr').count()})")
    # Review PR #124 (P2-1): kladden ændres EFTER hentningen -> gem afvises med 409, og intet gemmes
    st, r = call('POST', '/api/baskets/move', {'source': 'overview', 'rids': [O[INST(5)]['rid']], 'build': ov()['build'],
                                                'target': {'basket_id': bid}, 'confirm': True}, REN)
    check(st == 200, f'Linje 5 lagt i GK-00001 efter hentningen ({st})')
    with pg.expect_response(lambda x: '/api/save' in x.url) as resp:
        pg.click('#save')
    pg.wait_for_timeout(800)
    stat = pg.inner_text('#status')
    check(resp.value.status == 409 and 'ændret siden sammenholdning 1' in stat, f'Gem afvises (409) med besked ({resp.value.status}: {stat[:90]})')
    st, ql = call('GET', '/api/quotes', profile=REN)
    check(not any(x['draft'] == 'KL-UI-75B' for x in (ql.get('quotes') if isinstance(ql, dict) else ql)), 'Intet tilbud er gemt')
    mid5 = next(m['id'] for m in call('GET', f'/api/baskets/detail?id={bid}', profile=REN)[1]['lines'] if m.get('instance') == INST(5))
    st, r = call('POST', '/api/baskets/remove', {'basket_id': bid, 'member_ids': [mid5], 'confirm': True}, REN)
    st, p2 = call('POST', f'/api/baskets/compare/preview?id={bid}', raw=FILE, profile=REN, headers={'X-Filename': 'ccwr_my.xlsx'})
    m3 = str({x['instance']: x for x in p2['groups']['missing']}[INST(3)]['member_id'])
    st, r = call('POST', '/api/baskets/compare/confirm', {'token': p2['token'], 'key': p2['key'], 'missing': {m3: {'action': 'decline', 'reason': 'Tech refresh'}}}, REN)
    check(st == 200 and r['run_no'] == 2, f'Ny sammenholdning (runde 2) ({st})')
    # Review PR #124 (P2-2): et åbent, ikke-gemt tilbud ryddes kun efter bekræftelse; Annullér bevarer det og autosave
    pg.wait_for_timeout(2500)
    auto0 = call('GET', '/api/autosave', profile=REN)[1].get('payload')
    pg.click('a.nav-item[href="#basketPanel"]'); pg.wait_for_timeout(1200)
    pg.click('#bkList tr[data-bk] >> text=GK-00001'); pg.wait_for_selector('#bkDetail h3 >> text=GK-00001')
    n0 = len(alerts); dismiss['next'] = True
    pg.click('#bkQuote'); pg.wait_for_timeout(1500)
    asked = [a for a in alerts[n0:] if a.startswith('Opret tilbud fra gentegningskladde?')]
    auto1 = call('GET', '/api/autosave', profile=REN)[1].get('payload')
    check(len(asked) == 1, f'Åbent tilbud: bekræftelse før det ryddes ({alerts[n0:]})')
    check(pg.evaluate('source.length') == 3 and pg.evaluate("document.getElementById('draft').value") == 'KL-UI-75B' and auto0 and auto1 == auto0,
          'Annullér: tilbuddet, formularen og autosave er bevaret')
    n0 = len(alerts)
    pg.click('#bkQuote'); pg.wait_for_timeout(2500)
    msg = pg.inner_text('#importMessage')
    check(any(a.startswith('Opret tilbud fra gentegningskladde?') for a in alerts[n0:]) and '3 linjer fra gentegningskladden GK-00001' in msg
          and 'sammenholdning 2' in pg.inner_text('#selectedFile') and pg.input_value('#draft') == '',
          f'Bekræftet: tilbudsskærmen er ryddet og har kladdens linjer fra runde 2 ({msg[:60]})')
    pg.fill('#draft', 'KL-UI-75B')
    pg.select_option('#owner', owner)
    if not pg.input_value('#fx'):
        pg.click('#unlock'); pg.fill('#fx', '6.9'); pg.fill('#fxdate', T.isoformat()); pg.fill('#fxReason', 'Testkurs (opdigtet)'); pg.click('#relock'); pg.wait_for_timeout(300)
    pg.click('#createQuote'); pg.wait_for_timeout(2000)
    check(pg.locator('#lines tr').count() == 3, 'Tre tilbudslinjer igen')
    pg.click('#save'); pg.wait_for_timeout(2500)
    st, ql = call('GET', '/api/quotes', profile=REN)
    q = next(x for x in (ql.get('quotes') if isinstance(ql, dict) else ql) if x['draft'] == 'KL-UI-75B')
    st, qd = call('GET', f"/api/quotes/{q['id']}", profile=REN)
    check(qd.get('basket_id') == bid and qd.get('basket_number') == 'GK-00001' and qd.get('basket_compare_id'), f"Gemt tilbud henviser til GK-00001 ({qd.get('basket_id')})")
    check('Oprettet fra gentegningskladde GK-00001' in pg.inner_text('#qBookBox'), 'Tilbuddet viser sin gentegningskladde')
    pg.locator('#createPanel').screenshot(path='shots/basket_quote_created.png')
    pg.click('#saveNew'); pg.wait_for_timeout(2500)
    st, ql = call('GET', '/api/quotes', profile=REN)
    v2 = [x for x in (ql.get('quotes') if isinstance(ql, dict) else ql) if x['draft'] == 'KL-UI-75B' and x['version'] == 2]
    check(v2 and call('GET', f"/api/quotes/{v2[0]['id']}", profile=REN)[1].get('basket_id') == bid, 'Ny version arver henvisningen til kladden')
    # Kladden viser sine tilbud
    pg.click('#qBasketRef button'); pg.wait_for_selector('#bkDetail h3 >> text=GK-00001')
    txt = pg.inner_text('#bkDetail .bk-quotes')
    check('KL-UI-75B' in txt and '2' in txt, f'Kladden viser tilbuddet (nyeste version) ({txt[:80]})')
    # Booking fra listen: endeligt fravalg af linje 3 og forslag om at afslutte kladden
    pg.click('#bkDetail [data-bk-quote]'); pg.wait_for_timeout(1500)
    pg.click('a.nav-item[href="#managePanel"][data-qkind="renewal"]'); pg.wait_for_timeout(900)
    pg.click(f"#history [data-book=\"{v2[0]['id']}\"]"); pg.wait_for_selector('#lrYes')
    check('1 fravalgte linjer får status' in pg.inner_text('#lrBody'), 'Bekræftelsen viser kladdens endelige fravalg')
    pg.click('#lrYes'); pg.wait_for_timeout(3000)
    O = overview()
    check(O[INST(1)]['customer_status'] == 'Booket' and O[INST(2)]['customer_status'] == 'Booket' and O[INST(3)]['customer_status'] == 'Tech refresh',
          f"Linje 1–2 Booket; linje 3 endeligt fravalgt med årsagen \"Tech refresh\" ({O[INST(3)]['customer_status']!r})")
    check(any('er nu Booket eller Fravalgt' in a and 'GK-00001' in a for a in alerts), 'Forslag om at afslutte GK-00001')
    check(pg.locator('#bkCRGo').is_visible(), 'Afslut-dialogen for kladden er åbnet (brugeren vælger selv)')
    pg.click('#bkCDClose'); pg.wait_for_timeout(300)
    check('Åben' in pg.inner_text('#bkDetail h3'), 'Kladden er ikke afsluttet automatisk')
    check(not errs, f'Ingen JavaScript-fejl ({errs[:2]})')
    br.close()

print()
print('ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
