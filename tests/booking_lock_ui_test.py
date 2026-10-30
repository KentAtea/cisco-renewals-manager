"""Leverance 3 (#63): bookinglås gennem serveren og brugerfladen – rettigheder, manuel Booket med årsag (dialog),
låsemærke i overblikket, Ophæv manuel Booket, gråtonet linje i tilbudsredigeringen og afvist anden booking.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE MY, Anna = administrator, Bo = Renewal, Carl = EA). Kør fra repo-roden: python tests/booking_lock_ui_test.py"""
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
INST = lambda n: str(440100 + n)

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'reset': True}, ADMIN)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def svc(n):
    return {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '4%07d' % n, 'Status': 'ACTIVE',
            'End Date': (T + datetime.timedelta(days=50 + n)).strftime('%d-%b-%Y'), 'PAK/Serial Number': 'FOCM%04d' % n, 'Instance Number': INST(n),
            'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '997', 'End Customer Name': 'TESTKUNDE MY A/S',
            'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(range(1, 5)): ws.write_row(5 + i, 0, [svc(n).get(h, '') for h in HDR])
wb.close()
st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
st2, cf = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'}, ADMIN)
check(st == 200 and st2 == 200, f'CCW-R-eksport indlæst ({st}/{st2})')
def ov(): return call('GET', '/api/renewal?' + urllib.parse.urlencode({'q': 'TESTKUNDE MY'}), profile=REN)[1]
def rows(): return {r['instance']: r for r in ov()['rows']}

print('1) Manuel Booket og rettigheder på serveren:')
R, bld = rows(), ov()['build']
st, x = call('POST', '/api/renewal/edit', {'rids': [R[INST(1)]['rid']], 'field': 'customer_status', 'value': 'Booket', 'build': bld}, REN)
check(st == 400 and 'årsag' in x.get('error', '').lower() and rows()[INST(1)]['customer_status'] == '', 'Manuel Booket uden årsag: afvist (400) – intet gemt')
st, x = call('POST', '/api/renewal/edit', {'rids': [R[INST(1)]['rid']], 'field': 'customer_status', 'value': 'Booket', 'reason': 'Ordre modtaget (opdigtet)', 'build': bld}, REN)
check(st == 200 and rows()[INST(1)]['lock']['kind'] == 'manual', 'Med årsag: gemt og låst')
st, x = call('POST', '/api/renewal/release-booked', {'rids': [R[INST(1)]['rid']], 'build': ov()['build'], 'reason': 'x'}, EA)
check(st == 403 and x.get('forbidden'), 'Ophæv manuel Booket uden redigeringsret: afvist (403)')
st, x = call('POST', '/api/renewal/release-booked', {'rids': [R[INST(1)]['rid']], 'build': ov()['build'], 'reason': ''}, REN)
check(st == 400 and rows()[INST(1)]['customer_status'] == 'Booket', 'Ophæv uden årsag: afvist (400)')
st, h = call('GET', '/api/activity?' + urllib.parse.urlencode({'type': 'line', 'key': 'I:' + INST(1)}), profile=REN)
check(st == 200 and any(e['action'] == 'line_status' and e['reason'] == 'Ordre modtaget (opdigtet)' and e['actor'] == REN for e in h['rows']),
      'Linjens historik viser årsag og person (serverbestemt)')

print('2) Tilbud: første booking låser, anden afvises (409) med reference:')
def mkquote(draft, ns):
    line = lambda n: {'row': n, 'product': 'CON-SNT-C9300', 'description': 'Test', 'net_usd': '100', 'qty': '1', 'tier': 'Basic', 'line_dg': '20',
                      'excluded': False, 'serial': 'FOCM%04d' % n, 'instance': INST(n), 'major_minor': 'Major'}
    st, r = call('POST', '/api/save', {'kind': 'renewal', 'lines': [line(n) for n in ns], 'name': 'TESTKUNDE MY A/S', 'draft': draft, 'owner': REN,
                                       'dg': '20', 'fx': '6.9', 'fx_date': '2026-10-20', 'currency': 'DKK', 'language': 'da', 'save_mode': 'new_version',
                                       'fx_meta': {'mode': 'manual', 'reason': 'Testkurs'}}, REN)
    return r.get('id')
qa, qb = mkquote('KL-4401', [2, 3]), mkquote('KL-4402', [2, 4])
st, r = call('POST', '/api/quote-action', {'id': qa, 'action': 'book', 'confirm': True, 'ack_overlap': True}, REN)
check(st == 200 and r.get('booked_now') == 2, f'KL-4401 booket ({st})')
st, r = call('POST', '/api/quote-action', {'id': qb, 'action': 'book', 'confirm': True, 'ack_overlap': True}, REN)
check(st == 409 and r.get('locked') and 'KL-4401' in r['locked'][0]['label'], 'KL-4402 afvises (409) – også med overlap-bekræftelse – med reference til KL-4401')
st, q = call('GET', f'/api/quotes/{qb}', profile=REN)
check(st == 200 and [x['instance'] for x in q.get('locks', []) if not x['own']] == [INST(2)], 'Tilbuddet sender den låste linje med (til gråtoning)')
st, x = call('POST', '/api/renewal/edit', {'rids': [rows()[INST(2)]['rid']], 'field': 'customer_status', 'value': 'Afventer kunden', 'build': ov()['build']}, REN)
check(st == 400 and 'Bookinglås' in x.get('error', ''), 'En statusændring på den tilbudsbookede linje afvises (bookinglås)')

from playwright.sync_api import sync_playwright
print('3) Brugerflade:')
os.makedirs('shots', exist_ok=True)
with sync_playwright() as p:
    br = p.chromium.launch(); pg = crm_login.browser_page(br, viewport={'width': 1600, 'height': 1000})
    errs, dialogs, answer = [], [], {'prompt': 'Kunden har bestilt (opdigtet)'}
    pg.on('pageerror', lambda e: errs.append(str(e)))
    def on_dialog(d):
        dialogs.append((d.type, d.message))
        if d.type == 'prompt':
            d.accept(answer['prompt']) if answer['prompt'] is not None else d.dismiss()
        else:
            d.accept()
    pg.on('dialog', on_dialog)
    pg.goto(B + '/'); pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(REN)})"); pg.reload(); pg.wait_for_timeout(1500)
    pg.click('a.nav-item[href="#renewalPanel"]'); pg.wait_for_timeout(800)
    pg.fill('#rnQ', 'TESTKUNDE MY'); pg.wait_for_timeout(1500)
    rid4 = rows()[INST(4)]['rid']
    answer['prompt'] = None   # annullér årsagsdialogen -> intet gemmes
    pg.select_option(f'#rnRows select.rn-status[data-rid="{rid4}"]', 'Booket'); pg.wait_for_timeout(1200)
    check(any(t == 'prompt' and 'Skriv årsagen' in m for t, m in dialogs) and rows()[INST(4)]['customer_status'] == '', 'Booket i rullelisten beder om en årsag – annulleret = intet gemt')
    answer['prompt'] = 'Kunden har bestilt (opdigtet)'
    pg.fill('#rnQ', 'TESTKUNDE MY '); pg.wait_for_timeout(1500)
    rid4 = rows()[INST(4)]['rid']
    pg.select_option(f'#rnRows select.rn-status[data-rid="{rid4}"]', 'Booket'); pg.wait_for_timeout(1500)
    check(rows()[INST(4)]['lock']['label'].endswith('Kunden har bestilt (opdigtet)'), 'Med årsag: gemt og låst – årsagen vises i låsen')
    pg.fill('#rnQ', 'TESTKUNDE MY'); pg.wait_for_timeout(1500)
    txt = pg.inner_text('#rnRows')
    check('🔒 Booket i KL-4401 v1' in txt and '🔒 Manuelt markeret Booket – årsag: Kunden har bestilt' in txt, 'Overblikket viser låsene med reference og årsag')
    check(pg.locator(f'#rnRows select.rn-status[data-rid="{rows()[INST(2)]["rid"]}"]').is_disabled(), 'Statusfeltet på en låst linje er låst')
    pg.screenshot(path='shots/booking_lock_overview.png')
    pg.check(f'#rnRows [data-sel="{rows()[INST(4)]["rid"]}"]'); pg.check(f'#rnRows [data-sel="{rows()[INST(2)]["rid"]}"]')
    answer['prompt'] = 'Fejlregistrering (opdigtet)'
    pg.click('#rnSelMore summary'); pg.click('#rnRelease'); pg.wait_for_timeout(1500)   # v1.39.3 (#146): under Mere ▾ i handlingsbjælken
    msg = dialogs[-1][1]
    check('Manuel Booket ophævet på 1 linjer' in msg and 'KL-4401' in msg, f'Ophæv manuel Booket: én ophævet, tilbudsbookingen sprunget over med forklaring')
    R = rows()
    check(R[INST(4)]['customer_status'] == '' and 'lock' not in R[INST(4)] and R[INST(2)]['customer_status'] == 'Booket', 'Linje 4 er ikke længere låst; linje 2 er stadig Booket')
    # Tilbudsredigering: KL-4402 med den låste linje
    pg.click('a.nav-item[href="#managePanel"]'); pg.wait_for_timeout(1000)
    pg.evaluate(f'openQuote({qb})'); pg.wait_for_timeout(2000)
    locked = pg.locator('#lines tr.q-locked')
    check(locked.count() == 1 and 'Booket i KL-4401 v1' in locked.first.inner_text(), 'Tilbudsredigeringen gråtoner den låste linje med reference')
    pg.screenshot(path='shots/booking_lock_quote.png')
    check(not errs, f'Ingen JS-fejl ({errs[:2]})')
    br.close()
st, v = call('GET', '/api/activity/verify', profile=ADMIN)
check(st == 200 and v['ok'], f'Aktivitetsloggen er intakt ({v.get("message")})')
print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
