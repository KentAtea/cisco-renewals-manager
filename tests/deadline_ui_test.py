"""Leverance 4 (#64): frister og notifikationer i brugerfladen – klokken på Min side (tæller, læs/ulæst/slet, genindlæsning,
link til kurv/tilbud), kurvens frist og "Forlæng frist…", tilbuddets frist (og hvilken dato den regnes fra) og rettigheder på
serveren.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Testen genstarter selv serveren
med en simuleret dato (miljøvariablen CRM_TEST_TODAY – kun til test) og stopper den til sidst.
Kun opdigtede data (TESTKUNDE MY, Anna = administrator, Bo = Renewal, Carl = EA). Kør fra repo-roden: python tests/deadline_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import sys, os, io, json, re, time, datetime, subprocess, urllib.request, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import deadlines

B = 'http://127.0.0.1:8765'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
op = crm_login.opener()
TOKEN = ''
def token():
    global TOKEN
    TOKEN = re.search(r"const T='([^']+)'", op.open(B + '/').read().decode()).group(1)
token()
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
TD = T.isoformat()
D = deadlines.add_months(TD)                 # frist for kurv og tilbud oprettet i dag
S = deadlines.add_days(D, -10)               # simuleret dag: 10 dage før fristen (inden for 21-dagesvarslet)
PP = deadlines.add_days(S, 10)               # prisbeskyttelse 10 dage efter den simulerede dag (inden for 14 dage)
INST = lambda n: str(880100 + n)
def DK(v): return '-'.join(reversed(v.split('-')))

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'reset': True}, ADMIN)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def svc(n):
    return {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '8%07d' % n, 'Status': 'ACTIVE',
            'End Date': (T + datetime.timedelta(days=200 + n)).strftime('%d-%b-%Y'), 'PAK/Serial Number': 'FOCM%04d' % n, 'Instance Number': INST(n),
            'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '997', 'End Customer Name': 'TESTKUNDE MY A/S',
            'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(range(1, 5)): ws.write_row(5 + i, 0, [svc(n).get(h, '') for h in HDR])
wb.close()
st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
st2, cf = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'category': 'service', 'force_category': 'service'}, ADMIN)
check(st == 200 and st2 == 200, f'CCW-R-eksport indlæst ({st}/{st2})')
def overview(): return {r['instance']: r for r in call('GET', '/api/renewal?' + urllib.parse.urlencode({'q': 'TESTKUNDE MY'}), profile=REN)[1]['rows']}
O = overview()
build = call('GET', '/api/renewal?q=TESTKUNDE+MY', profile=REN)[1]['build']
st, r = call('POST', '/api/baskets/move', {'source': 'overview', 'rids': [O[INST(n)]['rid'] for n in (1, 2)], 'build': build,
                                           'target': {'new': {'name': 'My – frist'}}, 'confirm': True}, REN)
check(st == 200 and r.get('target') == 'GK-00001', f'Kurv GK-00001 oprettet af Bo med 2 linjer ({st})')
bid = r['target_id']
def line(n):
    return {'product': 'C9300-24P', 'serial': 'FOCM%04d' % n, 'instance': INST(n), 'qty': '1', 'net_usd': '100', 'service': 'C4P', 'major_minor': 'Major',
            'start': '46000', 'end': '46365', 'excluded': False}
def save(draft, lines, owner, **kw):
    body = {'kind': 'renewal', 'save_mode': 'new_version', 'lines': lines, 'name': 'TESTKUNDE MY A/S', 'draft': draft, 'owner': owner, 'status': 'Sendt til kunden',
            'dg': '20', 'fx': '6.9', 'fx_date': TD, 'fx_meta': {'mode': 'manual', 'reason': 'Test'}, 'currency': 'DKK', 'language': 'da', **kw}
    return call('POST', '/api/save', body, REN)
st, q1 = save('KL-DL-1', [line(3)], REN, price_protection=PP)
st2, q2 = save('KL-DL-2', [line(4)], 'Tidligere medarbejder')   # ikke en aktiv medarbejder -> "Uden ansvarlig"
check(st == 200 and st2 == 200, 'To tilbud gemt (KL-DL-1: Bo ansvarlig og prisbeskyttelse; KL-DL-2 med en ansvarlig, der ikke er aktiv medarbejder)')
st, q = call('GET', f"/api/quotes/{q1['id']}", profile=REN)
check(q.get('deadline', {}).get('deadline') == D and 'oprettelsesdatoen' in q['deadline']['text'] and q['deadline']['start_source'] == 'oprettet',
      f"Nyt tilbud: frist {DK(D)} – det står entydigt, at den regnes fra oprettelsesdatoen ({q.get('deadline', {}).get('text')})")
st, d = call('GET', f'/api/baskets/detail?id={bid}', profile=REN)
check(d['deadline']['current'] == D and all(x['deadline'] == D for x in d['lines']), f'Kurven: frist {DK(D)} (tre kalendermåneder fra lagt-i-datoen)')

print('1) Rettigheder på serveren:')
st, x = call('POST', '/api/baskets/extend', {'basket_id': bid, 'deadline': deadlines.add_months(D), 'reason': 'x'}, EA)
check(st == 403 and x.get('forbidden'), 'Forlæng kurv uden redigeringsret til overblikket: afvist (403)')
st, x = call('POST', '/api/quotes/extend', {'quote_id': q1['id'], 'deadline': deadlines.add_months(D), 'reason': 'x'}, EA)
check(st == 403 and x.get('forbidden'), 'Forlæng Renewal-tilbud uden adgang til Renewal-tilbud: afvist (403)')
st, x = call('POST', '/api/baskets/extend', {'basket_id': bid, 'deadline': deadlines.add_months(D), 'reason': ''}, REN)
check(st == 400 and 'årsag' in x.get('error', ''), 'Uden årsag: afvist (400)')

print(f'2) Genstart med simuleret dato {S} (10 dage før fristen):')
subprocess.run([sys.executable, 'tests/stop_server.py'], check=False)
env = dict(os.environ, CRM_TEST_TODAY=S)
srv = subprocess.Popen([sys.executable, 'app.py'], env=env, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
for _ in range(120):
    try:
        token(); break
    except Exception:
        time.sleep(0.5)
st, n = call('GET', '/api/notifications', profile=REN)
mine = sorted(i['kind'] for i in n['mine'])
check(st == 200 and mine == ['basket_deadline', 'price_protection', 'quote_deadline'], f'Bo har tre beskeder ved start: kurvfrist, tilbudsfrist og prisbeskyttelse ({mine})')
check([i['kind'] for i in n['unowned']] == ['quote_deadline'] and n['unowned'][0]['ref'].startswith('KL-DL-2'), 'KL-DL-2 (uden ansvarlig) står i "Uden ansvarlig"')
st, nc = call('GET', '/api/notifications', profile=EA)
check(not [i for i in nc['mine'] + nc['unowned'] if i['obj_type'] == 'basket' or i['ref'].startswith('KL-DL-1')], 'Carl (EA) ser ingen kurvbeskeder og ingen af Bos beskeder')
cu = [i for i in nc['unowned'] if i['ref'].startswith('KL-DL-2')]
check(cu and not cu[0]['can_mark'], 'Carl har kun se-ret til Renewal-tilbud: ser den fælles besked, men kan ikke markere den')
st, x = call('POST', '/api/notifications/mark', {'id': cu[0]['id'] if cu else 0, 'action': 'delete'}, EA)
check(st == 400 and call('GET', '/api/notifications', profile=REN)[1]['unowned'], 'Se-ret: sletning af en fælles besked afvises – den står stadig for Renewal-teamet')
bnote = [i for i in n['mine'] if i['kind'] == 'basket_deadline'][0]
st, x = call('POST', '/api/notifications/mark', {'id': bnote['id'], 'action': 'read'}, ADMIN)
check(st == 400, 'Anna kan ikke markere Bos besked')

from playwright.sync_api import sync_playwright
print('3) Brugerflade:')
os.makedirs('shots', exist_ok=True)
with sync_playwright() as p:
    br = p.chromium.launch(); pg = crm_login.browser_page(br, viewport={'width': 1500, 'height': 1000})
    errs = []
    pg.on('pageerror', lambda e: errs.append(str(e)))
    def use(profile):
        pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(profile)})"); pg.reload(); pg.wait_for_timeout(1800)
    def home():
        pg.click('a.nav-item[href="#homePanel"]'); pg.wait_for_selector('#crmBell', state='visible'); pg.wait_for_timeout(600)
    def bell(): return int(pg.inner_text('#crmBellN') or 0) if pg.locator('#crmBellN').is_visible() else 0
    pg.goto(B + '/'); use(REN); home()
    check(pg.locator('#crmBell').is_visible() and bell() == 4, f'Min side: klokken viser 4 ulæste (3 egne + 1 uden ansvarlig) ({bell()})')
    pg.click('#crmBell'); pg.wait_for_selector('#ntBody .nt-list')
    txt = pg.inner_text('#ntBody')
    check('Mine (3)' in txt and 'Uden ansvarlig (1)' in txt and 'TESTKUNDE MY' in txt and 'GK-00001' in txt and DK(PP) in txt, 'Listen viser kunde, reference og frist – egne og "Uden ansvarlig"')
    pg.screenshot(path='shots/deadline_bell.png')
    pid = [i for i in n['mine'] if i['kind'] == 'price_protection'][0]['id']
    pg.click(f'[data-nt-act="read"][data-id="{pid}"]'); pg.wait_for_timeout(600)
    check(bell() == 3, 'Markér læst: tælleren falder til 3')
    pg.click(f'[data-nt-act="unread"][data-id="{pid}"]'); pg.wait_for_timeout(600)
    check(bell() == 4, 'Markér ulæst: tælleren stiger til 4')
    pg.click(f'[data-nt-act="delete"][data-id="{pid}"]'); pg.wait_for_timeout(600)
    check(bell() == 3 and pg.locator(f'li[data-nt="{pid}"]').count() == 0, 'Slet: beskeden forsvinder, og tælleren falder til 3')
    pg.click('#ntClose'); use(REN); home()
    check(bell() == 3, 'Genindlæsning: den slettede besked kommer ikke igen')
    st, qx = call('GET', f"/api/quotes/{q1['id']}", profile=REN)
    check(qx.get('price_protection') == PP and qx['status'] == 'Sendt til kunden', 'Læs/ulæst/slet har ikke ændret tilbuddet (prisbeskyttelse og status)')
    # Link til kurven, frist og forlængelse
    home(); pg.click('#crmBell'); pg.wait_for_selector('#ntBody .nt-list')
    pg.click(f'[data-nt-open="{bnote["id"]}"]'); pg.wait_for_selector('#bkDetail h3')
    check('GK-00001' in pg.inner_text('#bkDetail h3') and call('GET', '/api/notifications', profile=REN)[1]['unread'] == 2, 'Åbn kurv fra beskeden: kurvsiden åbnes, og beskeden er læst')
    dl = pg.inner_text('#bkDetail .bk-dl')
    check(f'Behandlingsfrist {DK(D)}' in dl and '2 uafsluttede' in dl, f'Kurvsiden viser fristen ({dl[:90]})')
    check(pg.locator('#bkDetail td >> text=' + DK(D)).count() >= 2, 'Hver linje viser sin frist')
    pg.click('#bkExtend'); pg.wait_for_selector('#bkEXGo')
    prop = deadlines.add_months(D)
    check(pg.input_value('#bkEXDate') == prop, f'"Forlæng frist…": forslaget er tre måneder oven i den nuværende frist ({prop})')
    pg.click('#bkEXGo'); pg.wait_for_timeout(400)
    check('årsag' in pg.inner_text('#bkEXMsg'), 'Uden årsag: besked – intet gemt')
    pg.fill('#bkEXText', 'Kunden afventer budget'); pg.click('#bkEXGo'); pg.wait_for_timeout(1500)
    check(f'Behandlingsfrist {DK(prop)}' in pg.inner_text('#bkDetail .bk-dl'), 'Fristen er forlænget og vises på kurvsiden')
    pg.click('#bkDetail [data-hist-type="basket"]'); pg.wait_for_timeout(900)
    h = pg.inner_text('#histBody')
    check('Behandlingsfrist forlænget' in h and 'Kunden afventer budget' in h and 'Bo' in h, 'Historikken viser forlængelsen med årsag og person')
    pg.click('#histClose')
    pg.locator('#basketPanel').screenshot(path='shots/deadline_basket.png')
    st, n2 = call('GET', '/api/notifications', profile=REN)
    check(not [i for i in n2['mine'] if i['kind'] == 'basket_deadline'], 'Det gamle kurvvarsel er forældet efter forlængelsen (nyt varsel kommer 21 dage før den nye frist)')
    # Tilbuddet: frist og forlængelse fra tilbudssiden
    home()
    qn = [i for i in n2['mine'] if i['kind'] == 'quote_deadline'][0]
    pg.click('#crmBell'); pg.wait_for_selector('#ntBody .nt-list')
    pg.click(f'[data-nt-open="{qn["id"]}"]'); pg.wait_for_selector('#qDeadlineBox:not([hidden])')
    t = pg.inner_text('#qDeadlineBox')
    check(f'Frist {DK(D)}' in t and 'oprettelsesdatoen' in t, f'Tilbudssiden viser fristen og hvilken dato den regnes fra ({t[:100]!r})')
    pg.click('#qDeadlineBox summary'); pg.fill('#qDlReason', 'Kunden har bedt om mere tid'); pg.click('#qDlGo'); pg.wait_for_timeout(1500)
    t = pg.inner_text('#qDeadlineBox')
    check('forlænget' in t and DK(deadlines.add_months(D)) in t, 'Tilbuddets frist er forlænget fra tilbudssiden')
    pg.locator('#qDeadlineBox').screenshot(path='shots/deadline_quote.png')
    st, qx = call('GET', f"/api/quotes/{q1['id']}", profile=REN)
    check(qx.get('price_protection') == PP and qx['deadline']['deadline'] == deadlines.add_months(D), 'Prisbeskyttelsen er uændret efter intern forlængelse')
    check(not errs, f'Ingen JS-fejl ({errs[:2]})')
    br.close()
st, v = call('GET', '/api/activity/verify', profile=ADMIN)
check(st == 200 and v['ok'], f'Aktivitetsloggen er intakt ({v.get("message")})')
subprocess.run([sys.executable, 'tests/stop_server.py'], check=False)
print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
