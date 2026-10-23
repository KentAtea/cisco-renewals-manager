"""#77 (v1.35.0): "Annullér booking…" i brugerfladen – rettigheder på serveren, knappen på det bookede tilbud, dialog med
årsag og valg for linjerne (fælles valg + pr. linje), resultat i Fornyelsesoverblikket, mærket "Booking annulleret",
historik og ingen knap, når der ikke er noget at annullere.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE TAU, Anna = administrator, Bo = Renewal, Carl = EA). Kør fra repo-roden: python tests/cancel_booking_ui_test.py"""
import sys, os, io, json, re, datetime, urllib.request, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter

B = 'http://127.0.0.1:8765'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
op = urllib.request.build_opener(urllib.request.ProxyHandler({}))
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
INST = lambda n: str(990300 + n)

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'reset': True}, ADMIN)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def svc(n):
    return {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '3%07d' % n, 'Status': 'ACTIVE',
            'End Date': (T + datetime.timedelta(days=80 + n)).strftime('%d-%b-%Y'), 'PAK/Serial Number': 'FOCT%04d' % n, 'Instance Number': INST(n),
            'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '993', 'End Customer Name': 'TESTKUNDE TAU A/S',
            'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(range(1, 4)): ws.write_row(5 + i, 0, [svc(n).get(h, '') for h in HDR])
wb.close()
st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
st2, cf = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'category': 'service', 'force_category': 'service'}, ADMIN)
check(st == 200 and st2 == 200, f'CCW-R-eksport indlæst ({st}/{st2})')
def line(n): return {'product': 'C9300-24P', 'serial': 'FOCT%04d' % n, 'instance': INST(n), 'qty': '1', 'net_usd': '100', 'service': 'C4P',
                     'major_minor': 'Major', 'start': '46000', 'end': '46365', 'excluded': False}
st, q = call('POST', '/api/save', {'kind': 'renewal', 'save_mode': 'new_version', 'lines': [line(1), line(2), line(3)], 'name': 'TESTKUNDE TAU A/S',
                                   'draft': 'KL-UI-77', 'owner': REN, 'status': 'Sendt til kunden', 'dg': '20', 'fx': '6.9', 'fx_date': T.isoformat(),
                                   'fx_meta': {'mode': 'manual', 'reason': 'Test'}, 'currency': 'DKK', 'language': 'da'}, REN)
qid = q['id']
st, r = call('POST', '/api/quote-action', {'id': qid, 'action': 'book', 'confirm': True, 'ack_overlap': True}, REN)
check(st == 200 and r.get('booked_now') == 3, f'Tilbud KL-UI-77 booket med 3 linjer ({st})')
def overview(): return {r['instance']: r for r in call('GET', '/api/renewal?' + urllib.parse.urlencode({'q': 'TESTKUNDE TAU'}), profile=REN)[1]['rows']}
check(all(overview()[INST(n)]['customer_status'] == 'Booket' for n in (1, 2, 3)), 'Linje 1–3 er Booket')
st, qq = call('GET', f'/api/quotes/{qid}', profile=REN)
check(qq.get('cancellable') == 3, f"Tilbuddet viser 3 linjer, der kan annulleres ({qq.get('cancellable')})")

print('1) Rettigheder på serveren:')
st, x = call('POST', '/api/quotes/cancel-booking', {'quote_id': qid}, EA)
check(st == 403 and x.get('forbidden'), 'EA-profil (kun se-ret til Renewal-tilbud): afvist (403)')
st, x = call('POST', '/api/quotes/cancel-booking', {'quote_id': qid, 'confirm': True, 'key': 'x', 'reason': 'Fejlbooket', 'action': 'reset'}, REN)
check(st == 409 and x.get('plan'), 'Forkert kontrolnøgle: 409 med den aktuelle plan')

from playwright.sync_api import sync_playwright
print('2) Brugerflade:')
os.makedirs('shots', exist_ok=True)
with sync_playwright() as p:
    br = p.chromium.launch(); pg = br.new_page(viewport={'width': 1500, 'height': 1000})
    errs, alerts = [], []
    pg.on('pageerror', lambda e: errs.append(str(e)))
    def on_dialog(d):
        alerts.append(d.message); d.accept()
    pg.on('dialog', on_dialog)
    pg.goto(B + '/'); pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(REN)})"); pg.reload(); pg.wait_for_timeout(1500)
    pg.click('a.nav-item[href="#managePanel"][data-qkind="renewal"]'); pg.wait_for_timeout(900)
    pg.click(f'#history tr[data-qid="{qid}"] button:has-text("Åbn")'); pg.wait_for_timeout(1500)
    check(pg.locator('#qCancelBooking').is_visible(), 'Det bookede tilbud viser knappen "Annullér booking…"')
    pg.click('#qCancelBooking'); pg.wait_for_selector('#qcGo')
    txt = pg.inner_text('#qCancelBody')
    check('annulleres for 3 linjer' in txt and 'Fejlbooket' in txt and 'Cisco-ordre annulleret' in txt and 'Tilbage til ikke behandlet' in txt,
          'Dialogen viser antal linjer, årsager og valgene for linjerne')
    pg.click('#qcGo'); pg.wait_for_timeout(300)
    check('årsag' in pg.inner_text('#qcMsg').lower(), 'Uden årsag: besked – intet sker')
    pg.check('input[name="qcR"][value="Cisco-ordre annulleret"]'); pg.click('#qcGo'); pg.wait_for_timeout(300)
    check('linjerne' in pg.inner_text('#qcMsg'), 'Uden valg for linjerne: besked – intet sker')
    pg.check('input[name="qcA"][value="decline"]'); pg.click('#qcGo'); pg.wait_for_timeout(300)
    check('fravalgsårsag' in pg.inner_text('#qcMsg'), 'Fravælg uden fravalgsårsag: besked – intet sker')
    check(all(overview()[INST(n)]['customer_status'] == 'Booket' for n in (1, 2, 3)), 'Intet er ændret endnu')
    pg.select_option('#qcDecl', 'Kunden har fravalgt')
    pg.select_option(f'[data-qc-line="I:{INST(2)}"]', 'reset')
    pg.fill('#qcText', 'Kunden trak ordren (opdigtet)')
    pg.locator('#qCancelDlg').screenshot(path='shots/cancel_booking_dialog.png')
    pg.click('#qcGo'); pg.wait_for_timeout(2500)
    O = overview()
    check(O[INST(1)]['customer_status'] == 'Kunden har fravalgt' and O[INST(3)]['customer_status'] == 'Kunden har fravalgt' and O[INST(2)]['customer_status'] == '',
          'Resultat: linje 1 og 3 Fravalgt (fælles valg), linje 2 tilbage til ikke behandlet (valg pr. linje)')
    check(not any(O[INST(n)].get('lock') for n in (1, 2, 3)), 'Ingen bookinglås på linjerne')
    check(any('Bookingen er annulleret for 3 linjer' in a for a in alerts), 'Kvitteringen siger, hvad der er sket')
    pg.wait_for_timeout(800)
    box = pg.inner_text('#qBookBox')
    check('Booking annulleret' in box and 'Cisco-ordre annulleret: Kunden trak ordren (opdigtet)' in box and pg.locator('#qCancelBooking').count() == 0,
          'Tilbuddet viser mærket "Booking annulleret" med årsag – og ingen annullér-knap, når der ikke er noget at annullere')
    check(pg.is_visible('#bookQuote'), 'Tilbuddet kan bookes igen')
    pg.locator('#servicePanel').screenshot(path='shots/cancel_booking_after.png')
    st, h = call('GET', '/api/activity?' + urllib.parse.urlencode({'type': 'quote', 'key': 'renewal:KL-UI-77'}), profile=REN)
    check(any(r_.get('action') == 'quote_booking_cancelled' and r_.get('actor') == REN for r_ in h.get('rows', [])), 'Historikken på tilbuddet viser "Booking annulleret" med person')
    check(not errs, f'Ingen JS-fejl ({errs[:2]})')
    br.close()
st, v = call('GET', '/api/activity/verify', profile=ADMIN)
check(st == 200 and v['ok'], f'Aktivitetsloggen er intakt ({v.get("message")})')
print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
