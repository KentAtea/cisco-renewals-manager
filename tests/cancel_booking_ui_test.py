"""#77 (v1.35.0): "Annullér booking…" i brugerfladen – rettigheder på serveren, knappen på det bookede tilbud, dialog med
årsag og valg for linjerne (fælles valg + pr. linje), resultat i Fornyelsesoverblikket, mærket "Booking annulleret",
historik og ingen knap, når der ikke er noget at annullere.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE TAU, Anna = administrator, Bo = Renewal, Carl = EA). Kør fra repo-roden: python tests/cancel_booking_ui_test.py"""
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
for i, n in enumerate(range(1, 6)): ws.write_row(5 + i, 0, [svc(n).get(h, '') for h in HDR])
wb.close()
st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
st2, cf = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'category': 'service', 'force_category': 'service'}, ADMIN)
check(st == 200 and st2 == 200, f'CCW-R-eksport indlæst ({st}/{st2})')
def line(n, excluded=False): return {'product': 'C9300-24P', 'serial': 'FOCT%04d' % n, 'instance': INST(n), 'qty': '1', 'net_usd': '100', 'service': 'C4P',
                     'major_minor': 'Major', 'start': '46000', 'end': '46365', 'excluded': excluded}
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
    br = p.chromium.launch(); pg = crm_login.browser_page(br, viewport={'width': 1500, 'height': 1000})
    errs, alerts = [], []
    pg.on('pageerror', lambda e: errs.append(str(e)))
    def on_dialog(d):
        alerts.append(d.message); d.accept()
    pg.on('dialog', on_dialog)
    pg.goto(B + '/'); pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(REN)})"); pg.reload(); pg.wait_for_timeout(1500)
    pg.click('a.nav-item[href="#managePanel"][data-qkind="renewal"]'); pg.wait_for_timeout(900)
    pg.click(f'#history tr[data-qid="{qid}"] button:has-text("Åbn")'); pg.wait_for_timeout(1500)
    check(pg.locator('#qCancelBooking').is_visible(), 'Det bookede tilbud viser knappen "Annullér booking…"')
    # Gennemgang af PR #78 (ad1a139): en anden annullerer og genbooker, mens dialogen er åben – bekræftelsen afvises,
    # den nye oversigt vises, og den nye booking er urørt.
    pg.click('#qCancelBooking'); pg.wait_for_selector('#qcGo')
    st, pB = call('POST', '/api/quotes/cancel-booking', {'quote_id': qid}, ADMIN)
    st, _ = call('POST', '/api/quotes/cancel-booking', {'quote_id': qid, 'confirm': True, 'key': pB['plan']['key'], 'reason': 'Fejlbooket', 'action': 'reset'}, ADMIN)
    st2, _ = call('POST', '/api/quote-action', {'id': qid, 'action': 'book', 'confirm': True, 'ack_overlap': True}, ADMIN)
    check(st == 200 and st2 == 200 and all(overview()[INST(n)]['customer_status'] == 'Booket' for n in (1, 2, 3)), 'Imens: en anden har annulleret og booket tilbuddet igen')
    pg.uncheck('#qcAll'); pg.check(f'[data-qc-pick="I:{INST(1)}"]')
    pg.check('input[name="qcR"][value="Fejlbooket"]'); pg.check('input[name="qcA"][value="reset"]')
    pg.click('#qcGo'); pg.wait_for_timeout(1500)
    O = overview()
    check(pg.locator('#qCancelDlg[open]').count() == 1 and 'ændret' in pg.inner_text('#qCancelBody') and 'aktiv booking på 3 linjer' in pg.inner_text('#qCancelBody'),
          'Bekræft afvises: dialogen viser, at bookingen er ændret, og den nye oversigt skal bekræftes aktivt')
    check(all(O[INST(n)]['customer_status'] == 'Booket' and (O[INST(n)].get('lock') or {}).get('ref') == 'KL-UI-77 v1' for n in (1, 2, 3)),
          'Den nye booking er urørt (alle tre Booket og låst)')
    pg.click('#qCancelClose'); pg.wait_for_timeout(300)
    pg.click(f'#history tr[data-qid="{qid}"] button:has-text("Åbn")'); pg.wait_for_timeout(1500)
    # Gennemgang af PR #78: delvis annullering – vælg 1 af 3 linjer
    pg.click('#qCancelBooking'); pg.wait_for_selector('#qcGo')
    txt = pg.inner_text('#qCancelBody')
    check('aktiv booking på 3 linjer' in txt and 'Fejlbooket' in txt and 'Cisco-ordre annulleret' in txt and 'Tilbage til ikke behandlet' in txt and 'KL-UI-77 v1' in txt,
          'Dialogen viser antal linjer, hvilken version der bookede, årsager og valgene for linjerne')
    check('3 af 3 linjer markeret' in pg.inner_text('#qcCount'), 'Alle tre linjer er markeret fra start')
    pg.uncheck('#qcAll')
    check(pg.is_disabled('#qcGo') and '0 af 3' in pg.inner_text('#qcCount'), 'Ingen markerede linjer: knappen er inaktiv (intet annulleres)')
    pg.check(f'[data-qc-pick="I:{INST(1)}"]')
    check('1 af 3' in pg.inner_text('#qcCount') and 'for 1 linje' in pg.inner_text('#qcGo'), 'Én linje markeret – knappen siger "Annullér booking for 1 linje"')
    pg.click('#qcGo'); pg.wait_for_timeout(300)
    check('årsag' in pg.inner_text('#qcMsg').lower(), 'Uden årsag: besked – intet sker')
    pg.check('input[name="qcR"][value="Cisco-ordre annulleret"]'); pg.click('#qcGo'); pg.wait_for_timeout(300)
    check('linjerne' in pg.inner_text('#qcMsg'), 'Uden valg for linjerne: besked – intet sker')
    pg.check('input[name="qcA"][value="decline"]'); pg.click('#qcGo'); pg.wait_for_timeout(300)
    check('fravalgsårsag' in pg.inner_text('#qcMsg'), 'Fravælg uden fravalgsårsag: besked – intet sker')
    check(all(overview()[INST(n)]['customer_status'] == 'Booket' for n in (1, 2, 3)), 'Intet er ændret endnu')
    pg.select_option('#qcDecl', 'Kunden har fravalgt'); pg.fill('#qcText', 'Kunden trak én enhed (opdigtet)')
    pg.locator('#qCancelDlg').screenshot(path='shots/cancel_booking_dialog.png')
    pg.click('#qcGo'); pg.wait_for_timeout(2500)
    O = overview()
    check(O[INST(1)]['customer_status'] == 'Kunden har fravalgt' and not O[INST(1)].get('lock'), 'Kun linje 1 er annulleret (Fravalgt, ingen lås)')
    check(all(O[INST(n)]['customer_status'] == 'Booket' and (O[INST(n)].get('lock') or {}).get('ref') == 'KL-UI-77 v1' for n in (2, 3)),
          'Linje 2 og 3 er stadig Booket og låst af KL-UI-77 v1')
    st, qq = call('GET', f'/api/quotes/{qid}', profile=REN)
    check(qq.get('cancellable') == 2 and qq.get('booked_at'), 'Tilbuddet er stadig booket; to linjer kan annulleres')
    check(any('annulleret for 1 linje' in a and '2 linjer er stadig booket' in a for a in alerts), 'Kvitteringen siger, at to linjer stadig er booket')
    # Resten: fælles valg "Tilbage til ikke behandlet" og linje 3 Fravælg pr. linje
    pg.wait_for_timeout(600); pg.click('#qCancelBooking'); pg.wait_for_selector('#qcGo')
    check('aktiv booking på 2 linjer' in pg.inner_text('#qCancelBody'), 'Dialogen viser nu de to resterende linjer')
    pg.check('input[name="qcR"][value="Fejlbooket"]'); pg.check('input[name="qcA"][value="reset"]')
    pg.select_option(f'[data-qc-line="I:{INST(3)}"]', 'decline|Anden partner')
    pg.click('#qcGo'); pg.wait_for_timeout(2500)
    O = overview()
    check(O[INST(2)]['customer_status'] == '' and O[INST(3)]['customer_status'] == 'Anden partner' and O[INST(1)]['customer_status'] == 'Kunden har fravalgt',
          'Linje 2 tilbage til ikke behandlet, linje 3 Fravalgt (valg pr. linje); linje 1 uændret')
    check(not any(O[INST(n)].get('lock') for n in (1, 2, 3)), 'Ingen bookinglås på linjerne')
    pg.wait_for_timeout(800)
    box = pg.inner_text('#qBookBox')
    check('Booking annulleret' in box and 'Fejlbooket' in box and pg.locator('#qCancelBooking').count() == 0,
          'Tilbuddet viser mærket "Booking annulleret" med årsag – og ingen annullér-knap, når der ikke er noget at annullere')
    check(pg.is_visible('#bookQuote'), 'Tilbuddet kan bookes igen')
    pg.locator('#servicePanel').screenshot(path='shots/cancel_booking_after.png')
    st, h = call('GET', '/api/activity?' + urllib.parse.urlencode({'type': 'quote', 'key': 'renewal:KL-UI-77'}), profile=REN)
    check(any(r_.get('action') == 'quote_booking_cancelled' and r_.get('actor') == REN for r_ in h.get('rows', [])), 'Historikken på tilbuddet viser "Booking annulleret" med person')

    print('3) v1.37.0 (#74): bookingens fravalg kan fortrydes pr. linje – standard "Behold Fravalgt":')
    st, q8 = call('POST', '/api/save', {'kind': 'renewal', 'save_mode': 'new_version', 'lines': [line(4), line(5, True)], 'name': 'TESTKUNDE TAU A/S',
                                        'draft': 'KL-UI-78', 'owner': REN, 'status': 'Sendt til kunden', 'dg': '20', 'fx': '6.9', 'fx_date': T.isoformat(),
                                        'fx_meta': {'mode': 'manual', 'reason': 'Test'}, 'currency': 'DKK', 'language': 'da'}, REN)
    q8id = q8['id']
    check(st == 200 and q8['sync']['pending'] == 1 and overview()[INST(5)]['customer_status'] == '', 'Gem: linje 5 er foreløbigt fravalgt (ingen status)')
    st, r8 = call('POST', '/api/quote-action', {'id': q8id, 'action': 'book', 'confirm': True, 'ack_overlap': True}, REN)
    check(st == 200 and r8.get('booked_now') == 1 and r8.get('declined_now') == 1 and overview()[INST(5)]['customer_status'] == 'Kunden har fravalgt',
          'Booking: linje 4 Booket, linje 5 "Kunden har fravalgt"')
    pg.reload(); pg.wait_for_timeout(1500)   # tilbuddet er oprettet via API – hent oversigten igen
    pg.click('a.nav-item[href="#managePanel"][data-qkind="renewal"]'); pg.wait_for_timeout(900)
    pg.click(f'#history tr[data-qid="{q8id}"] button:has-text("Åbn")'); pg.wait_for_timeout(1500)
    pg.click('#qCancelBooking'); pg.wait_for_selector('#qcGo')
    body = pg.inner_text('#qCancelBody')
    check('Fravalgt ved bookingen (1)' in body and pg.input_value(f'[data-qc-decl="I:{INST(5)}"]') == 'keep', 'Dialogen viser bookingens fravalg med standardvalget "Behold Fravalgt"')
    pg.uncheck('#qcAll'); pg.wait_for_timeout(200)
    check(pg.is_disabled('#qcGo'), 'Intet markeret og fravalget beholdes: knappen er inaktiv')
    pg.select_option(f'[data-qc-decl="I:{INST(5)}"]', 'reset'); pg.wait_for_timeout(200)
    check('Fortryd' not in pg.inner_text('#qcGo') and '1 af 1 fravalg fortrydes' in pg.inner_text('#qcCount') and pg.is_enabled('#qcGo'), 'Valget pr. linje tælles med')
    pg.check('input[name="qcR"][value="Fejlbooket"]')
    pg.click('#qcGo'); pg.wait_for_timeout(2500)
    O = overview()
    check(O[INST(5)]['customer_status'] == '' and O[INST(4)]['customer_status'] == 'Booket', 'Kun fravalget er fortrudt – linje 4 er stadig Booket')
    check(any('1 fravalg fra bookingen er fortrudt' in a for a in alerts), 'Kvitteringen siger, at fravalget er fortrudt')
    check(not errs, f'Ingen JS-fejl ({errs[:2]})')
    br.close()
st, v = call('GET', '/api/activity/verify', profile=ADMIN)
check(st == 200 and v['ok'], f'Aktivitetsloggen er intakt ({v.get("message")})')
print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
