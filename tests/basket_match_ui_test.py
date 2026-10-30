"""#75 PR C (v1.38.0): tilbud oprettet direkte fra CCW-R (uden gentegningskladde) vises på kladden, når de entydigt har de samme
linjer (instans/serie, aldrig kundenavn). Tilbuddet ændres ikke.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db. Kun opdigtede data. Kør fra repo-roden: python tests/basket_match_ui_test.py"""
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
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def svc(n):
    return {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '7%07d' % n, 'Status': 'ACTIVE', 'End Date': END[n].strftime('%d-%b-%Y'),
            'PAK/Serial Number': 'FOCM%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
            'End Customer ID': '997', 'End Customer Name': 'TESTKUNDE MZ A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(sorted(END)): ws.write_row(5 + i, 0, [svc(n).get(h, '') for h in HDR])
wb.close()
st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
st2, cf = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'category': 'service', 'force_category': 'service'}, ADMIN)
check(st == 200 and st2 == 200, f'CCW-R-eksport indlæst ({st}/{st2})')
def ov(): return call('GET', '/api/renewal?' + urllib.parse.urlencode({'q': 'TESTKUNDE MZ'}), profile=REN)[1]
O = {r['instance']: r for r in ov()['rows']}
st, r = call('POST', '/api/baskets/move', {'source': 'overview', 'rids': [O[INST(n)]['rid'] for n in (1, 2, 3)], 'build': ov()['build'],
                                           'target': {'new': {'name': 'Mz – kladde (opdigtet)'}}, 'confirm': True}, REN)
bid = r['target_id']
def line(inst, excluded=False):
    return {'product': 'C9300-24P', 'serial': 'FOCM%04d' % (int(inst) - 663300), 'instance': inst, 'qty': '1', 'net_usd': '100', 'service': 'C4P',
            'major_minor': 'Major', 'start': '46000', 'end': '46365', 'excluded': excluded, 'line_type': 'RENEW', 'description': 'Opdigtet'}
def save(draft, name, lines):
    st, q = call('POST', '/api/save', {'kind': 'renewal', 'save_mode': 'new_version', 'lines': lines, 'name': name, 'draft': draft, 'owner': REN,
                                       'status': 'Sendt til kunden', 'dg': '20', 'fx': '6.9', 'fx_date': T.isoformat(),
                                       'fx_meta': {'mode': 'manual', 'reason': 'Test'}, 'currency': 'DKK', 'language': 'da'}, REN)
    return q['id']
qa = save('KL-MZ-751', 'ET HELT ANDET NAVN A/S', [line(INST(1)), line(INST(2), True)])
qb = save('KL-MZ-752', 'TESTKUNDE MZ A/S', [line(INST(4)), line(INST(5))])
def quote(i): return call('GET', f'/api/quotes/{i}', profile=REN)[1]
before = json.dumps(quote(qa), sort_keys=True)

print('1) Serveren:')
st, d = call('GET', f'/api/baskets/detail?id={bid}', profile=REN)
ids = [q['id'] for q in d.get('matched_quotes', [])]
check(st == 200 and ids == [qa], f'Kun tilbuddet med kladdens linjer kobles – ikke på kundenavn ({ids})')
check(json.dumps(quote(qa), sort_keys=True) == before and not quote(qa).get('basket_id'), 'Tilbuddet er uændret og har ingen henvisning til kladden')

print('2) Brugerflade:')
from playwright.sync_api import sync_playwright
os.makedirs('shots', exist_ok=True)
with sync_playwright() as pw:
    br = pw.chromium.launch(); pg = crm_login.browser_page(br, viewport={'width': 1500, 'height': 1000})
    errs = []
    pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.on('dialog', lambda d: d.accept())
    pg.goto(B + '/'); pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(REN)})"); pg.reload(); pg.wait_for_timeout(1500)
    pg.click('a.nav-item[href="#basketPanel"]'); pg.wait_for_timeout(1200)
    pg.click('#bkList tr[data-bk] >> text=GK-00001'); pg.wait_for_selector('#bkDetail h3 >> text=GK-00001')
    pg.wait_for_selector('#bkMatched', timeout=5000)
    txt = pg.inner_text('#bkMatched')
    check('Tilbud uden gentegningskladde med de samme linjer (1)' in txt, 'Overskriften viser 1 tilbud')
    check('KL-MZ-751' in txt and 'KL-MZ-752' not in txt, 'Tilbuddet med de samme linjer vises – det andet ikke')
    check('2 af 3' in txt and 'fravalgt' in txt, f'Antal linjer og fravalg vises ({txt[:200]!r})')
    pg.screenshot(path='shots/basket_match.png')
    pg.click('#bkMatched [data-bk-quote]'); pg.wait_for_timeout(1500)
    check(not errs, f'Ingen JavaScript-fejl ({errs[:2]})')
    br.close()
check(json.dumps(quote(qa), sort_keys=True) == before, 'Tilbuddet er stadig uændret efter visning')

print()
print('ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
