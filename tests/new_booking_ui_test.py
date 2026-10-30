"""#75 PR A (v1.38.0): booking med ny dækning (NEW) i brugerfladen – et rent NEW-tilbud bookes via knappen "✓ Booket" (ikke
"alle fravalgt"), beskeden nævner ny dækning, Fornyelsesoverblikket er uændret; "Annullér booking…" kan annullere bookingen
af tilbuddet (NEW har ingen lås), så det kan bookes igen; ejerens eksempel (3 fravalgte Renewal + 1 NEW) gør fravalgene endelige.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE NYDÆK UI, Anna = administrator, Bo = Renewal, Carl = EA). Kør fra repo-roden: python tests/new_booking_ui_test.py"""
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
INST = lambda n: str(776600 + n)

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'reset': True}, ADMIN)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def svc(n):
    return {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '2%07d' % n, 'Status': 'ACTIVE',
            'End Date': (T + datetime.timedelta(days=80 + n)).strftime('%d-%b-%Y'), 'PAK/Serial Number': 'FOCY%04d' % n, 'Instance Number': INST(n),
            'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '995', 'End Customer Name': 'TESTKUNDE NYDÆK UI A/S',
            'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(range(1, 5)): ws.write_row(5 + i, 0, [svc(n).get(h, '') for h in HDR])
wb.close()
st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
st2, cf = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'category': 'service', 'force_category': 'service'}, ADMIN)
check(st == 200 and st2 == 200, f'CCW-R-eksport indlæst ({st}/{st2})')
def line(inst, excluded=False, new=False):
    return {'product': 'C9300-24P', 'serial': 'S' + inst, 'instance': inst, 'qty': '1', 'net_usd': '100', 'service': 'C4P', 'major_minor': 'Major',
            'start': '46000', 'end': '46365', 'excluded': excluded, 'line_type': 'NEW' if new else 'RENEW', 'description': 'Opdigtet'}
def save(draft, lines):
    st, q = call('POST', '/api/save', {'kind': 'renewal', 'save_mode': 'new_version', 'lines': lines, 'name': 'TESTKUNDE NYDÆK UI A/S', 'draft': draft,
                                       'owner': REN, 'status': 'Sendt til kunden', 'dg': '20', 'fx': '6.9', 'fx_date': T.isoformat(),
                                       'fx_meta': {'mode': 'manual', 'reason': 'Test'}, 'currency': 'DKK', 'language': 'da'}, REN)
    return q['id']
def overview(): return {r['instance']: r for r in call('GET', '/api/renewal?' + urllib.parse.urlencode({'q': 'TESTKUNDE NYDÆK UI'}), profile=REN)[1]['rows']}
def quote(qid): return call('GET', f'/api/quotes/{qid}', profile=REN)[1]
qa = save('KL-UI-751', [line('776690', new=True), line('776691', new=True)])
qb = save('KL-UI-752', [line(INST(1), True), line(INST(2), True), line(INST(3), True), line('776692', new=True)])
before = {i: r['customer_status'] for i, r in overview().items()}
check(quote(qa)['lines'][0].get('line_type') == 'NEW', 'Line Type NEW gemmes på tilbuddet')

print('1) Rettigheder på serveren:')
st, x = call('POST', '/api/quote-action', {'id': qa, 'action': 'book', 'confirm': True}, EA)
check(st == 403, f'EA-profil kan ikke booke Renewal-tilbud (403) ({st})')

from playwright.sync_api import sync_playwright
print('2) Brugerflade:')
os.makedirs('shots', exist_ok=True)
with sync_playwright() as p:
    br = p.chromium.launch(); pg = crm_login.browser_page(br, viewport={'width': 1500, 'height': 1000})
    errs, alerts = [], []
    pg.on('pageerror', lambda e: errs.append(str(e)))
    def on_dialog(d):
        alerts.append(d.message); d.accept()
    pg.on('dialog', on_dialog)
    pg.goto(B + '/'); pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(REN)})"); pg.reload(); pg.wait_for_timeout(1500)
    pg.click('a.nav-item[href="#managePanel"][data-qkind="renewal"]'); pg.wait_for_timeout(900)
    # a) Rent NEW-tilbud
    pg.click(f'#history [data-book="{qa}"]'); pg.wait_for_selector('#lrYes')
    body = pg.inner_text('#lrBody')
    check('ny dækning (NEW)' in body and 'Navision-udtrækket' in body and 'Fravalgt' not in pg.inner_text('#lrTitle'),
          'Bekræftelsen viser ny dækning og er ikke "alle fravalgt"')
    pg.locator('#lrBody').screenshot(path='shots/new_booking_confirm.png')
    pg.click('#lrYes'); pg.wait_for_timeout(2000)
    check(any('Tilbuddet er booket' in a and '2 linjer med ny dækning' in a for a in alerts), f'Kvittering nævner ny dækning ({alerts[-1:] })')
    q = quote(qa)
    check(q.get('booked_at') and q.get('status') == 'Godkendt' and q.get('cancellable') == 1, 'Tilbuddet er booket (Godkendt) og kan annulleres')
    check({i: r['customer_status'] for i, r in overview().items()} == before, 'Fornyelsesoverblikket er uændret')
    # b) Annullér bookingen af NEW-tilbuddet
    pg.click(f'#history tr[data-qid="{qa}"] button:has-text("Åbn")'); pg.wait_for_timeout(1500)
    pg.click('#qCancelBooking'); pg.wait_for_selector('#qcGo')
    txt = pg.inner_text('#qCancelBody')
    check('kun ny dækning' in txt and 'Ny dækning (NEW) i bookingen (2)' in txt and pg.is_disabled('#qcGo'),
          'Dialogen viser NEW-bookingen; knappen er inaktiv, før der er valgt')
    pg.check('#qcNew'); pg.check('input[name="qcR"][value="Fejlbooket"]')
    pg.locator('#qCancelDlg').screenshot(path='shots/new_booking_cancel.png')
    pg.click('#qcGo'); pg.wait_for_timeout(2000)
    check(any('Bookingen af tilbuddet er annulleret' in a for a in alerts), 'Kvittering for annulleringen')
    q = quote(qa)
    check(not q.get('booked_at') and q.get('status') == 'Sendt til kunden' and q.get('cancellable') == 0, 'Tilbuddet er ikke længere booket (status tilbage)')
    # c) Ejerens eksempel: 3 fravalgte Renewal + 1 NEW
    pg.click('a.nav-item[href="#managePanel"][data-qkind="renewal"]'); pg.wait_for_timeout(900)
    pg.click(f'#history [data-book="{qb}"]'); pg.wait_for_selector('#lrYes')
    check('3 fravalgte linjer får status "Kunden har fravalgt"' in pg.inner_text('#lrBody'), 'Bekræftelsen viser de 3 endelige fravalg')
    pg.click('#lrYes'); pg.wait_for_timeout(2000)
    O = overview()
    check(all(O[INST(n)]['customer_status'] == 'Kunden har fravalgt' for n in (1, 2, 3)) and O[INST(4)]['customer_status'] == '',
          'Linje 1–3 er Fravalgt; ingen falsk Booket-linje')
    check(quote(qb).get('booked_at') and quote(qb).get('status') == 'Godkendt', 'Det blandede tilbud er booket')
    check(not errs, f'Ingen JavaScript-fejl ({errs[:2]})')
    br.close()

print()
print('ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
