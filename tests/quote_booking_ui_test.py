"""v1.28.0 (issue #50): Booket og Genåbn i brugerfladen – begge knapper, grøn visning, ⚠ ved overlap, bekræftelser,
dobbeltklik, rettigheder og tilbud på linjerne i Fornyelsesoverblikket. Kræver kørende server (python app.py) i en mappe
UDEN rigtig renewals.db (tom database). Kun opdigtede data (TESTKUNDE, Anna = administrator, Bo = Renewal, Carl = EA).
Kør fra repo-roden: python tests/quote_booking_ui_test.py"""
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
ADMIN, REN, EA, REN2 = 'Anna', 'Bo', 'Carl', 'Dorthe'
T = datetime.date.today()
INST = lambda n: str(880100 + n)

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'reset': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN2], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def svc(n):
    return {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '8%07d' % n, 'Status': 'ACTIVE',
            'End Date': (T + datetime.timedelta(days=50 + n)).strftime('%d-%b-%Y'), 'PAK/Serial Number': 'FOCU%04d' % n, 'Instance Number': INST(n),
            'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '992', 'End Customer Name': 'TESTKUNDE TAU A/S',
            'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(range(1, 5)): ws.write_row(5 + i, 0, [svc(n).get(h, '') for h in HDR])
wb.close()
st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
st2, cf = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'category': 'service', 'force_category': 'service'}, ADMIN)
check(st == 200 and st2 == 200, f'CCW-R-eksport indlæst ({st}/{st2})')
def line(n, excluded=False):
    return {'product': 'C9300-24P', 'serial': 'FOCU%04d' % n, 'instance': INST(n), 'qty': '1', 'net_usd': '100', 'service': 'C4P', 'major_minor': 'Major',
            'start': '46000', 'end': '46365', 'excluded': excluded}
def save(draft, lines, owner, profile=REN, **kw):
    body = {'kind': 'renewal', 'save_mode': 'new_version', 'lines': lines, 'name': 'TESTKUNDE TAU A/S', 'draft': draft, 'owner': owner, 'status': 'Kladde',
            'dg': '20', 'fx': '6.9', 'fx_date': T.isoformat(), 'fx_meta': {'mode': 'manual', 'reason': 'Test'}, 'currency': 'DKK', 'language': 'da', **kw}
    return call('POST', '/api/save', body, profile)
st, r1 = save('KL-UI-1', [line(1), line(2, True), line(3)], REN)
check(st == 200 and r1['sync']['declined_now'] == 0 and r1['sync']['pending'] == 1 and r1['sync']['selected'] == 2,
      f"v1.37.0: gem – fravalgt linje foreløbigt fravalgt (intet skrevet), tilvalgte I gang ({st}, {r1.get('sync') or r1})")
st, r2 = save('KL-UI-2', [line(3), line(4)], ADMIN, profile=ADMIN)
q1, q2 = r1['id'], r2['id']
st, re_ = save('KL-UI-1', [line(1), line(2, True), line(3)], REN, save_mode='update', quote_id=q1)
check(st == 200 and re_['sync']['declined_now'] == 0 and re_['sync']['pending'] == 1, 'Gentaget gem: intet registreres')
def overview(): return {r['instance']: r for r in call('GET', '/api/renewal?' + urllib.parse.urlencode({'q': 'TESTKUNDE TAU', 'minor': 'show'}), profile=REN)[1]['rows']}
O = overview()
check(O[INST(2)]['status_cat'] == 'I gang' and O[INST(2)]['customer_status'] == '' and O[INST(2)]['treatment'] == 'Foreløbigt fravalgt i tilbud KL-UI-1 v1'
      and O[INST(1)]['status_cat'] == 'I gang' and O[INST(1)]['customer_status'] == '', f"Overblikket: foreløbigt fravalgt (I gang, markering) og I gang efter gem ({O[INST(2)]['treatment']})")

print('1) Rettigheder på serveren:')
st, x = call('POST', '/api/quote-action', {'id': q1, 'action': 'book', 'confirm': True, 'ack_overlap': True}, EA)
check(st == 403 and x.get('forbidden'), 'EA-profil (kun se Renewal-tilbud) kan ikke booke (403)')
st, x = call('POST', '/api/quote-action', {'id': q1, 'action': 'reopen', 'confirm': True}, EA)
check(st == 403, 'EA-profil kan ikke genåbne (403)')
st, x = call('POST', '/api/quote-action', {'id': q1, 'action': 'book', 'confirm': True}, REN)
check(st == 409 and x.get('need_ack'), 'Overlap med andet tilbud kræver bekræftelse (409, intet gemt)')
check(overview()[INST(1)]['customer_status'] == '', '... og ingen linjer er ændret')

with sync_playwright() as p:
    br = p.chromium.launch(); pg = crm_login.browser_page(br, viewport={'width': 1500, 'height': 1000})
    errs, dialogs, policy = [], [], {'answer': True}
    pg.on('pageerror', lambda e: errs.append(str(e)))
    def on_dialog(d):
        dialogs.append(d.message)
        d.accept() if (policy['answer'] or d.type == 'alert') else d.dismiss()
    pg.on('dialog', on_dialog)
    def use(profile):
        # v1.39.3 (#146): kolonnen Tilbudsnr. vælges (standardkolonnerne viser den ikke)
        pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(profile)});localStorage.setItem('crm.cols.renewal',JSON.stringify(['sel','customer','product','end','status','value','quote']))"); pg.reload(); pg.wait_for_timeout(1500)
    def manage():
        pg.click('a.nav-item[href="#managePanel"][data-qkind="renewal"]'); pg.wait_for_timeout(900)
    pg.goto(B); use(REN)

    print('1b) v1.37.0 (#74): foreløbigt fravalg vises på linjen i Fornyelsesoverblikket:')
    pg.click('a.nav-item[href="#renewalPanel"]'); pg.wait_for_timeout(800)
    pg.fill('#rnQ', INST(2)); pg.wait_for_timeout(2500)
    txt = pg.inner_text('#rnRows')
    check('Foreløbigt fravalgt i tilbud KL-UI-1 v1' in txt and 'I gang' in txt, 'Linjen viser "I gang" og "Foreløbigt fravalgt i tilbud KL-UI-1 v1"')
    check('foreløbigt fravalgt' in (pg.get_attribute('#rnRows .rn-qlink.excl', 'title') or ''), 'Tilbudsreferencen forklarer, at fravalget er foreløbigt')

    print('2) Booket fra tilbudsoversigten (ved siden af Åbn):')
    manage()
    row = f'#history tr[data-qid="{q1}"]'
    check(pg.is_visible(f'{row} .q-warn') and pg.is_visible(f'{row} [data-book="{q1}"]'), '⚠ ved overlap og Booket-knap ved siden af Åbn')
    dialogs.clear(); policy['answer'] = False
    pg.click(f'{row} [data-book="{q1}"]'); pg.wait_for_timeout(1500)
    check(dialogs and 'tilvalgte linjer får status "Booket"' in dialogs[0] and '1 fravalgte linjer får status "Kunden har fravalgt"' in dialogs[0], 'Bekræftelse viser, hvad der sker med linjerne (også det endelige fravalg)')
    check(not pg.is_visible(f'{row}.q-booked') and overview()[INST(1)]['customer_status'] == '', 'Annulleret: intet booket')
    dialogs.clear(); policy['answer'] = True
    pg.click(f'{row} [data-book="{q1}"]'); pg.click(f'{row} [data-book="{q1}"]', timeout=500, no_wait_after=True) if pg.is_enabled(f'{row} [data-book="{q1}"]') else None
    pg.wait_for_timeout(2500)
    check(any('findes også i andre tilbud' in d and 'KL-UI-2' in d for d in dialogs), 'Overlap skal bekræftes aktivt (andet tilbud vises)')
    check(any(d.startswith('✓ Tilbuddet er booket. 2 linjer') and '1 fravalgte linjer er sat til "Kunden har fravalgt"' in d for d in dialogs), f'Booket: 2 linjer sat til Booket, 1 fravalgt ({[d[:60] for d in dialogs]})')
    check(sum(d.startswith('✓ Tilbuddet er booket') for d in dialogs) == 1, 'Dobbeltklik giver kun én booking')
    check(pg.is_visible(f'#history tr.q-booked[data-qid="{q1}"]') and pg.is_visible(f'{row} .q-booked-tag') and pg.is_visible(f'{row} [data-reopen="{q1}"]')
          and not pg.is_visible(f'{row} [data-book="{q1}"]'), 'Booket tilbud vises diskret grønt med Genåbn i stedet for Booket')
    O = overview()
    check(O[INST(1)]['customer_status'] == 'Booket' and O[INST(3)]['customer_status'] == 'Booket' and O[INST(2)]['customer_status'] == 'Kunden har fravalgt',
          'Overblikket: tilvalgte Booket, fravalgte bliver Fravalgt ved bookingen')
    st, x = call('POST', '/api/quote-action', {'id': q1, 'action': 'book', 'confirm': True, 'ack_overlap': True}, REN)
    check(st == 409 and x.get('already'), 'Ny booking af samme tilbud afvises (409) – ingen dobbeltbooking')

    print('3) Åbn booket tilbud – grøn statusboks, advarsel ved ændring, eksport:')
    pg.click(f'{row} button:has-text("Åbn")'); pg.wait_for_timeout(1500)
    check(pg.is_visible('#qBookBox .q-booked-box') and 'Booket' in pg.inner_text('#qBookBox') and 'Bo' in pg.inner_text('#qBookBox'), 'Tydelig grøn Booket-boks øverst i tilbuddet (hvornår og af hvem)')
    check(not pg.is_visible('#bookQuote') and pg.is_enabled('#downloadCustomer'), 'Booket-knappen er skjult; eksport er stadig mulig')
    dialogs.clear(); policy['answer'] = False
    pg.click('#save'); pg.wait_for_timeout(1200)
    check(any('booket' in d.lower() and 'Vil du gemme ændringen alligevel' in d for d in dialogs) and 'Intet er gemt' in pg.inner_text('#status'),
          'Ændring af booket tilbud kræver aktiv bekræftelse – afvist: intet gemt')
    st, x = save('KL-UI-1', [line(1), line(2), line(3)], REN)
    check(st == 409 and x.get('booked'), 'Ny version af booket tilbud kræver bekræftelse på serveren (409)')

    print('4) Genåbn (alle med Renewal-redigeringsadgang, også andres tilbud):')
    use(REN2); manage()   # en anden Renewal-medarbejder (ikke administrator, ikke den der bookede)
    dialogs.clear(); policy['answer'] = True
    pg.click(f'#history tr[data-qid="{q1}"] [data-reopen="{q1}"]'); pg.wait_for_timeout(1500)
    check(any('beholder status "Booket"' in d for d in dialogs), 'Genåbning kræver bekræftelse og forklarer, at linjerne beholder Booket')
    check(pg.is_visible(f'#history tr[data-qid="{q1}"] [data-book="{q1}"]') and not pg.is_visible(f'#history tr.q-booked[data-qid="{q1}"]'), 'Genåbnet tilbud kan bookes igen')
    O = overview()
    check(O[INST(1)]['customer_status'] == 'Booket' and O[INST(3)]['customer_status'] == 'Booket', 'Genåbning fjerner IKKE Booket fra linjerne')
    q = call('GET', f'/api/quotes/{q1}', profile=REN2)[1]
    check(q['reopened_by'] == REN2 and [h['action'] for h in q['quote_history']][:2] == ['reopened', 'booked'], 'Hvem og hvornår registreres; historikken bevares')

    print('5) Booket inde i tilbuddet (samme handling):')
    pg.click(f'#history tr[data-qid="{q1}"] button:has-text("Åbn")'); pg.wait_for_timeout(1500)
    check(pg.is_visible('#bookQuote') and 'Genåbnet' in pg.inner_text('#qBookBox') and pg.is_visible('#qBookBox .q-overlap'), 'Booket-knap, "Genåbnet" og overlap-advarsel i tilbuddet')
    dialogs.clear()
    pg.click('#bookQuote'); pg.wait_for_timeout(2500)
    check(any('2 linjer står allerede som Booket' in d for d in dialogs) and any(d.startswith('✓ Tilbuddet er booket. 0 linjer') for d in dialogs),
          'Knappen i tilbuddet bruger samme handling – allerede bookede linjer bookes ikke igen')
    check(pg.is_visible('#qBookBox .q-booked-box') and not pg.is_visible('#bookQuote'), 'Grøn Booket-boks efter booking i tilbuddet')

    print('6) Tilbud på linjerne i Fornyelsesoverblikket:')
    pg.click('a.nav-item[href="#renewalPanel"]'); pg.wait_for_timeout(800)
    pg.fill('#rnQ', INST(2)); pg.wait_for_timeout(2500)
    check(pg.is_visible('#rnRows .rn-qlink.excl') and 'KL-UI-1' in pg.inner_text('#rnRows'), 'Fravalgt linje viser tilbudsreferencen (gennemstreget = fravalgt i tilbuddet)')
    pg.fill('#rnQ', INST(3)); pg.wait_for_timeout(2500)
    check(pg.is_visible('#rnRows .q-warn') and pg.is_visible('#rnRows .rn-qlink.booked'), '⚠ og booket tilbud vises på linjen, der er med i to tilbud')
    pg.click(f'#rnRows [data-openq="{q2}"]'); pg.wait_for_timeout(1500)
    check('KL-UI-2' in pg.inner_text('#serviceQuoteHeading'), 'Tilbuddet åbnes direkte fra linjen')
    check(not errs, f'Ingen JS-fejl ({errs[:3]})')
    br.close()

print('RESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
