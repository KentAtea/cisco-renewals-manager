"""#88 del 1 (v1.37.1): "Booket til <dato> – afventer Cisco" i brugerfladen – Fornyelsesoverblikkets Slutdato, Find enhed,
afvigelse efter ny Cisco-import med knappen "Set" og rettigheden på serveren (kun "Se og rette" Fornyelsesoverblik).
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE UPSILON, Anna = administrator, Bo = Renewal, Carl = EA). Kør fra repo-roden: python tests/booked_cov_ui_test.py"""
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
D = datetime.timedelta
INST = lambda n: str(991400 + n)
END = {n: T + D(80 + n) for n in (1, 2)}
dk = lambda d: d.strftime('%d-%m-%Y')

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'reset': True}, ADMIN)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def import_ccwr(ends):
    def svc(n):
        return {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '4%07d' % n, 'Status': 'ACTIVE',
                'End Date': ends[n].strftime('%d-%b-%Y'), 'PAK/Serial Number': 'FOCU%04d' % n, 'Instance Number': INST(n),
                'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '994', 'End Customer Name': 'TESTKUNDE UPSILON A/S',
                'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, n in enumerate(sorted(ends)): ws.write_row(5 + i, 0, [svc(n).get(h, '') for h in HDR])
    wb.close()
    st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
    st2, cf = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'category': 'service', 'force_category': 'service'}, ADMIN)
    return st == 200 and st2 == 200
check(import_ccwr(END), 'CCW-R-eksport indlæst')
def line(n, days): return {'product': 'C9300-24P', 'serial': 'FOCU%04d' % n, 'instance': INST(n), 'qty': '1', 'net_usd': '100', 'service': 'C4P',
                           'major_minor': 'Major', 'start': (END[n] + D(1)).strftime('%d-%b-%Y'), 'end': (END[n] + D(days)).strftime('%d-%b-%Y')}
st, q = call('POST', '/api/save', {'kind': 'renewal', 'save_mode': 'new_version', 'lines': [line(1, 365), line(2, 365)], 'name': 'TESTKUNDE UPSILON A/S',
                                   'draft': 'KL-UI-88', 'owner': REN, 'status': 'Sendt til kunden', 'dg': '20', 'fx': '6.9', 'fx_date': T.isoformat(),
                                   'fx_meta': {'mode': 'manual', 'reason': 'Test'}, 'currency': 'DKK', 'language': 'da'}, REN)
st, r = call('POST', '/api/quote-action', {'id': q['id'], 'action': 'book', 'confirm': True, 'ack_overlap': True}, REN)
check(st == 200 and r.get('booked_now') == 2, f'Tilbud KL-UI-88 booket med 2 linjer ({st})')
def overview(): return {r['instance']: r for r in call('GET', '/api/renewal?' + urllib.parse.urlencode({'q': 'TESTKUNDE UPSILON'}), profile=REN)[1]['rows']}
want = f'Booket til {dk(END[1] + D(365))} – afventer Cisco'
check((overview()[INST(1)].get('booked_cov') or {}).get('text') == want, f'API: {want}')

with sync_playwright() as p:
    br = p.chromium.launch(); pg = crm_login.browser_page(br, viewport={'width': 1600, 'height': 1000})
    errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.goto(B + '/'); pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(REN)})"); pg.reload(); pg.wait_for_timeout(1500)
    def open_overview():
        pg.click('a.nav-item[href="#renewalPanel"]'); pg.wait_for_timeout(800)
        pg.fill('#rnQ', 'TESTKUNDE UPSILON'); pg.wait_for_timeout(1500)
    def end_cell(n):
        rid = overview()[INST(n)]['rid']
        return pg.locator(f'#rnRows tr[data-rid="{rid}"] td').nth(10)   # Slutdato (#158: Service og Startdato står foran; #295 A3: Koncern og Debitor)
    print('1) Fornyelsesoverblikket viser begge datoer i Slutdato:')
    open_overview()
    txt = end_cell(1).inner_text()
    check(dk(END[1]) in txt and want in txt, f'Slutdato: Ciscos dato og "{want}" ({txt!r})')
    title = end_cell(1).locator('.rn-cov').get_attribute('title') or ''
    check('KL-UI-88 v1' in title and dk(END[1] + D(1)) in title, f'Forklaring med tilbud og dækningsperiode ({title!r})')
    print('2) Find enhed:')
    pg.fill('#findInput', INST(1)); pg.press('#findInput', 'Enter'); pg.wait_for_timeout(1500)
    check(want in pg.inner_text('#findBody'), 'Find enhed viser den bookede dato')
    pg.click('#findClose')
    print('3) Ny Cisco-import med anden dato: afvigelse og "Set":')
    NEW = {1: END[1] + D(365), 2: END[2] + D(395)}
    check(import_ccwr(NEW), 'Ny CCW-R-eksport indlæst')
    pg.reload(); pg.wait_for_timeout(1500); open_overview()
    t1, t2 = end_cell(1).inner_text(), end_cell(2).inner_text()
    dev = f'Afvigelse: booket til {dk(END[2] + D(365))}, Cisco viser {dk(NEW[2])}'
    check('Booket til' not in t1 and 'Afvigelse' not in t1, f'Samme dato som bookingen: kun Ciscos dato ({t1!r})')
    check(dev in t2 and end_cell(2).locator('[data-cov-seen]').count() == 1, f'Anden dato: "{dev}" og knappen Set ({t2!r})')
    ov = overview()[INST(2)]
    st, r = call('POST', '/api/renewal/coverage-seen', {'ident': ov['ident'], 'booking': ov['booked_cov']['booking']}, EA)
    check(st == 403 and 'booked_cov' in overview()[INST(2)], f'EA-profil uden ret til at rette Fornyelsesoverblik: afvist ({st})')
    stale = (END[2] + D(380)).isoformat()   # AFL-120-2: en anden Cisco-dato end den viste
    st, r = call('POST', '/api/renewal/coverage-seen', {'ident': ov['ident'], 'booking': ov['booked_cov']['booking'], 'cisco': stale}, REN)
    check(st == 409 and 'booked_cov' in overview()[INST(2)], f'Forældet Cisco-dato: 409, intet logget ({st}, {r.get("error")})')
    st, r = call('POST', '/api/renewal/coverage-seen', {'ident': ov['ident'], 'booking': ov['booked_cov']['booking']}, REN)
    check(st == 400 and 'booked_cov' in overview()[INST(2)], f'Uden den viste Cisco-dato: afvist ({st})')
    check(end_cell(2).locator('[data-cov-seen]').get_attribute('data-cov-cisco') == NEW[2].isoformat(), 'Knappen sender den viste Cisco-dato')
    end_cell(2).locator('[data-cov-seen]').click(); pg.wait_for_timeout(1500)
    check('Afvigelse' not in end_cell(2).inner_text() and 'booked_cov' not in overview()[INST(2)], 'Efter "Set" er afvigelsen væk')
    st, h = call('GET', '/api/activity?' + urllib.parse.urlencode({'type': 'line', 'key': ov['ident']}), profile=REN)
    acts = [e.get('action') for e in h.get('rows') or []]
    check(st == 200 and 'booked_coverage_seen' in acts, f'Aktivitetsloggen har hændelsen ({st}, {acts[:5]})')
    check(not errs, f'Ingen JS-fejl ({errs})')
    br.close()

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
