"""v1.35.1 (#80): koblingsresultatet i brugerfladen – vinduet med overskrifter og forklaring pr. årsag efter gem og før
booking, "Ny dækning" i tilbudstabellen, "Eksportér til Excel" (rigtig fil) og rettighed på serveren.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE CHI, Anna = administrator, Bo = Renewal, Carl = EA). Kør fra repo-roden: python tests/link_report_ui_test.py"""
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
def call(method, path, data=None, profile='', raw=None, headers=None, as_json=True):
    h = {'X-CRM-Token': TOKEN, **(headers or {})}
    if profile: h['X-CRM-Profile'] = urllib.parse.quote(profile)
    body = raw if raw is not None else (json.dumps(data).encode() if data is not None else None)
    req = urllib.request.Request(B + path, data=body, headers=h, method=method)
    try:
        with op.open(req, timeout=300) as r: return r.status, (json.loads(r.read()) if as_json else r.read())
    except urllib.error.HTTPError as e: return e.code, json.loads(e.read() or b'{}')
ADMIN, REN, EA = 'Anna', 'Bo', 'Carl'
T = datetime.date.today()
INST = lambda n: str(990500 + n)

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'perms': {'home': 'view', 'quotes_ea': 'edit'}}, ADMIN)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def svc(n):
    return {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '2%07d' % n, 'Status': 'ACTIVE',
            'End Date': (T + datetime.timedelta(days=90 + n)).strftime('%d-%b-%Y'), 'PAK/Serial Number': 'FOCC%04d' % n, 'Instance Number': INST(n),
            'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '994', 'End Customer Name': 'TESTKUNDE CHI A/S',
            'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate((1, 2, 3)): ws.write_row(5 + i, 0, [svc(n).get(h, '') for h in HDR])
wb.close()
st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
st2, cf = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'category': 'service', 'force_category': 'service'}, ADMIN)
check(st == 200 and st2 == 200, f'CCW-R-eksport indlæst ({st}/{st2})')
def line(n, lt): return {'product': 'C9300-24P', 'description': ('Ny enhed' if lt == 'NEW' else 'Switch') + ' (opdigtet)', 'serial': 'FOCC%04d' % n,
                         'instance': INST(n), 'qty': '1', 'net_usd': '100', 'service': 'C4P', 'major_minor': 'Major', 'start': '46000', 'end': '46365',
                         'excluded': False, 'line_type': lt}
LINES = [line(1, 'RENEW'), line(2, 'RENEW'), line(3, 'RENEW'), line(4, 'NEW'), line(5, 'NEW'), line(9, 'RENEW')]
st, q = call('POST', '/api/save', {'kind': 'renewal', 'save_mode': 'new_version', 'lines': LINES, 'name': 'TESTKUNDE CHI A/S', 'draft': 'KL-UI-80',
                                   'owner': REN, 'status': 'Sendt til kunden', 'dg': '20', 'fx': '6.9', 'fx_date': T.isoformat(),
                                   'fx_meta': {'mode': 'manual', 'reason': 'Test'}, 'currency': 'DKK', 'language': 'da'}, REN)
qid = q['id']
check(st == 200 and q['sync']['new_coverage'] == [INST(4), INST(5)] and q['sync']['unmatched'] == [INST(9)], f"Gem: 2 ny dækning, 1 ikke fundet ({q.get('sync', {}).get('unmatched')})")

print('1) Rettighed på Excel-eksporten:')
st, x = call('POST', '/api/link-report/xlsx', {'rows': [{'section': 'x'}]}, EA)   # #183: en profil skal have login – Carl har ingen Renewal-tilbud
check(st == 403, f'Profil uden adgang til Renewal-tilbud: afvist (403) ({st})')
check(crm_login.raw('POST', '/api/link-report/xlsx', {'rows': [{'section': 'x'}]})[0] == 401, 'Uden login: afvist (401)')

from playwright.sync_api import sync_playwright
print('2) Brugerflade:')
os.makedirs('shots', exist_ok=True)
with sync_playwright() as p:
    br = p.chromium.launch(); ctx = crm_login.browser_context(br, viewport={'width': 1500, 'height': 1000}, accept_downloads=True); pg = ctx.new_page()
    errs, alerts = [], []
    pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.on('dialog', lambda d: (alerts.append(d.message), d.accept()))
    pg.goto(B + '/'); pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(REN)})"); pg.reload(); pg.wait_for_timeout(1500)
    pg.click('a.nav-item[href="#managePanel"][data-qkind="renewal"]'); pg.wait_for_timeout(900)
    pg.click(f'#history tr[data-qid="{qid}"] button:has-text("Åbn")'); pg.wait_for_timeout(1500)
    tags = pg.locator('#lines .q-new')
    check(tags.count() == 2 and 'Ny dækning' in tags.first.inner_text(), f'Tilbudstabellen markerer de to NEW-linjer "Ny dækning" ({tags.count()})')
    pg.click('#saveNew') if pg.is_visible('#saveNew') and pg.is_enabled('#saveNew') else pg.evaluate("saveCurrentQuote(true)")
    pg.wait_for_selector('#lrDlg[open]', timeout=20000)
    body = pg.inner_text('#lrBody')
    check('Ny dækning (NEW) (2)' in body and 'Ikke fundet i Fornyelsesoverblikket (1)' in body, 'Vinduet har overskrifter med antal pr. årsag')
    check('Hvad betyder det' in body and 'Hvad kan du gøre' in body and 'Hent den nyeste CCW-R-import' in body, 'Hver sektion forklarer, hvad det betyder, og hvad man kan gøre')
    check(INST(9) in body and 'FOCC0009' in body and 'Switch (opdigtet)' in body and 'RENEW' in body, 'Linjerne vises med instans, serie, beskrivelse og Line Type')
    check(pg.locator('#lrDlg details[data-lr="unmatched"][open]').count() == 1 and pg.locator('#lrDlg details[data-lr="new_coverage"][open]').count() == 0,
          'Advarsler er foldet ud; ny dækning (kun til orientering) er foldet sammen')
    pg.locator('#lrDlg').screenshot(path='shots/link_report_dialog.png')
    with pg.expect_download() as dl:
        pg.click('#lrXlsx')
    os.makedirs('tdb', exist_ok=True); path = os.path.abspath('tdb/link_report_download.xlsx'); dl.value.save_as(path)
    wsx = openpyxl.load_workbook(path).active
    vals = [[c.value for c in r] for r in wsx.iter_rows()]
    check(vals[3][0] == 'Årsag' and len(vals) == 7 and {v[0] for v in vals[4:]} == {'Ny dækning (NEW)', 'Ikke fundet i Fornyelsesoverblikket'},
          f'Excel-filen har overskrifter og alle 3 linjer med årsag ({dl.value.suggested_filename})')
    check(dl.value.suggested_filename.startswith('Koblingsresultat_KL-UI-80'), 'Filnavnet indeholder tilbuddets reference')
    pg.click('#lrOk'); pg.wait_for_timeout(500)
    check(not pg.locator('#lrDlg[open]').count() and not any('ikke fundet i Fornyelsesoverblikket' in a for a in alerts), 'OK lukker vinduet – ingen gammel pop-up')
    # Booking: vinduet før bekræftelse
    pg.wait_for_timeout(800)
    pg.click('#bookQuote'); pg.wait_for_selector('#lrDlg[open]', timeout=20000)
    body = pg.inner_text('#lrBody')
    check('Book tilbuddet' in pg.inner_text('#lrTitle') and '3 tilvalgte linjer får status "Booket"' in body and 'Ny dækning (NEW) (2)' in body,
          'Før booking: samme vindue med det, der bookes, og de linjer, der ikke bookes')
    pg.click('#lrNo'); pg.wait_for_timeout(800)
    check(not any(x.get('booked_at') for x in call('GET', '/api/quotes', profile=REN)[1] if x['draft'] == 'KL-UI-80'), 'Annullér i vinduet: intet er booket')
    pg.click('#bookQuote'); pg.wait_for_selector('#lrDlg[open]', timeout=20000); pg.click('#lrYes'); pg.wait_for_timeout(2500)
    q2 = max((x for x in call('GET', '/api/quotes', profile=REN)[1] if x['draft'] == 'KL-UI-80'), key=lambda x: x['version'])   # "Gem som ny version" gav v2
    st, qq = call('GET', f"/api/quotes/{q2['id']}", profile=REN)
    O = {r['instance']: r for r in call('GET', '/api/renewal?' + urllib.parse.urlencode({'q': 'TESTKUNDE CHI'}), profile=REN)[1]['rows']}
    check(qq.get('booked_at') and all(O[INST(n)]['customer_status'] == 'Booket' for n in (1, 2, 3)), '"Book tilbuddet" i vinduet booker de tre RENEW-linjer')

    print('3) Låste linjer (gennemgang af PR #81): samme vindue med "Allerede booket" og Excel – og bookingen er stadig blokeret:')
    # Linje 1 er booket af KL-UI-80. Et andet tilbud med linje 1 (RENEW) + linje 1 som NEW + en ukendt linje 9.
    st, q3 = call('POST', '/api/save', {'kind': 'renewal', 'save_mode': 'new_version', 'lines': [line(1, 'RENEW'), line(1, 'NEW'), line(9, 'RENEW')],
                                        'name': 'TESTKUNDE CHI A/S', 'draft': 'KL-UI-81', 'owner': REN, 'status': 'Sendt til kunden', 'dg': '20', 'fx': '6.9',
                                        'fx_date': T.isoformat(), 'fx_meta': {'mode': 'manual', 'reason': 'Test'}, 'currency': 'DKK', 'language': 'da'}, REN)
    qid3 = q3['id']
    alerts.clear()
    pg.reload(); pg.wait_for_timeout(1500)
    pg.click('a.nav-item[href="#managePanel"][data-qkind="renewal"]'); pg.wait_for_timeout(900)
    pg.click(f'#history [data-book="{qid3}"]'); pg.wait_for_selector('#lrDlg[open]', timeout=20000)
    body = pg.inner_text('#lrBody'); title = pg.inner_text('#lrTitle')
    check('kan ikke bookes' in title and '1 linje(r) er allerede booket' in title, f'Titel: tilbuddet kan ikke bookes ({title})')
    check(pg.locator('#lrDlg details[data-lr="locked"][open]').count() == 1 and 'Allerede booket (låst) (1)' in body and 'Booket i KL-UI-80' in body,
          'Sektionen "Allerede booket (låst)" med den låste linje og den anden booking')
    check('Ikke fundet i Fornyelsesoverblikket (1)' in body and 'Ny dækning (NEW) (1)' in body, 'Øvrige årsager står i samme vindue')
    lt_lock = pg.locator('#lrDlg details[data-lr="locked"] tbody tr td').nth(4).inner_text().strip()
    lt_new = (pg.locator('#lrDlg details[data-lr="new_coverage"] tbody tr td').nth(4).text_content() or '').strip()   # sektionen er foldet sammen
    check(lt_lock == 'RENEW' and lt_new == 'NEW', f'Samme nummer: den låste linje vises som RENEW og ny dækning som NEW ({lt_lock}/{lt_new})')
    check(pg.locator('#lrYes').count() == 0 and pg.locator('#lrOk').count() == 1, 'Ingen knap til at booke – kun OK (blokeringen bevares)')
    check(not alerts, f'Ingen gammel pop-up med låste linjer ({alerts[:1]})')
    with pg.expect_download() as dl3:
        pg.click('#lrXlsx')
    path3 = os.path.abspath('tdb/link_report_locked.xlsx'); dl3.value.save_as(path3)
    v3 = [[c.value for c in r] for r in openpyxl.load_workbook(path3).active.iter_rows()]
    secs3 = [v[0] for v in v3[4:]]
    check(secs3.count('Allerede booket (låst)') == 1 and 'Ikke fundet i Fornyelsesoverblikket' in secs3 and 'Ny dækning (NEW)' in secs3 and len(v3) == 7,
          f'Excel: alle linjer inkl. den låste ({secs3})')
    pg.click('#lrOk'); pg.wait_for_timeout(800)
    st, qq3 = call('GET', f'/api/quotes/{qid3}', profile=REN)
    O = {r['instance']: r for r in call('GET', '/api/renewal?' + urllib.parse.urlencode({'q': 'TESTKUNDE CHI'}), profile=REN)[1]['rows']}
    check(not qq3.get('booked_at') and O[INST(1)]['customer_status'] == 'Booket', 'Intet er booket af KL-UI-81; den oprindelige booking er uændret')
    st, rb = call('POST', '/api/quote-action', {'id': qid3, 'action': 'book', 'confirm': True, 'ack_overlap': True}, REN)
    check(st == 409 and (rb.get('locked') or []), f'Serveren afviser stadig booking med låste linjer ({st})')
    check(not errs, f'Ingen JS-fejl ({errs[:2]})')
    br.close()
st, v = call('GET', '/api/activity/verify', profile=ADMIN)
check(st == 200 and v['ok'], f'Aktivitetsloggen er intakt ({v.get("message")})')
print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
