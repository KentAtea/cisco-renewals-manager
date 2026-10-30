"""#64 (gennemgang af PR #71, 7d32670): browserregression for fristoverførsel i flyttedialogen.
Planen viser gammel og ny frist, Bekræft er aktiv – også når KUN fristen overføres – og resultatet efter klik er korrekt
(ingen dublet, ingen ny tremånedersfrist, hændelse i aktivitetsloggen).
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE SIGMA, Anna = administrator, Bo = Renewal). Kør fra repo-roden: python tests/deadline_move_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import sys, os, io, json, re, datetime, urllib.request, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import deadlines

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
ADMIN, REN = 'Anna', 'Bo'
T = datetime.date.today()
D = deadlines.add_months(T.isoformat())   # frist for linjer lagt i i dag
D2 = deadlines.add_months(D)               # aktiv forlængelse
INST = lambda n: str(990100 + n)
def DK(v): return '-'.join(reversed(v.split('-')))

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def svc(n):
    return {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '9%07d' % n, 'Status': 'ACTIVE',
            'End Date': (T + datetime.timedelta(days=200 + n)).strftime('%d-%b-%Y'), 'PAK/Serial Number': 'FOCS%04d' % n, 'Instance Number': INST(n),
            'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '998', 'End Customer Name': 'TESTKUNDE SIGMA A/S',
            'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(range(1, 3)): ws.write_row(5 + i, 0, [svc(n).get(h, '') for h in HDR])
wb.close()
st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
st2, cf = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'category': 'service', 'force_category': 'service'}, ADMIN)
check(st == 200 and st2 == 200, f'CCW-R-eksport indlæst ({st}/{st2})')
def overview(): return {r['instance']: r for r in call('GET', '/api/renewal?' + urllib.parse.urlencode({'q': 'TESTKUNDE SIGMA'}), profile=REN)[1]['rows']}
def build(): return call('GET', '/api/renewal?q=TESTKUNDE+SIGMA', profile=REN)[1]['build']
def new_basket(n, name):
    st, r = call('POST', '/api/baskets/move', {'source': 'overview', 'rids': [overview()[INST(n)]['rid']], 'build': build(),
                                               'target': {'new': {'name': name}}, 'confirm': True}, REN)
    return r['target_id'], r['target']
def members(bid, n):
    return [x for x in call('GET', f'/api/baskets/detail?id={bid}', profile=REN)[1]['lines'] if x['instance'] == INST(n)]
def removed(bid, n):
    return [x for x in call('GET', f'/api/baskets/detail?id={bid}', profile=REN)[1]['removed'] if x['instance'] == INST(n)]
def nlog(action):
    st, x = call('GET', '/api/activity/log?' + urllib.parse.urlencode({'action': action, 'limit': 500}), profile=ADMIN)
    return len(x.get('rows', [])) if st == 200 else -1
# Linje 1: i X (forlænget) og Y. Linje 2: i P (forlænget) og Q.
X, XN = new_basket(1, 'Sigma – X'); Y, YN = new_basket(1, 'Sigma – Y')
P, PN = new_basket(2, 'Sigma – P'); Q, QN = new_basket(2, 'Sigma – Q')
for bid in (X, P):
    st, r = call('POST', '/api/baskets/extend', {'basket_id': bid, 'deadline': D2, 'reason': 'Kunden afventer budget (opdigtet)'}, REN)
    check(st == 200 and r['deadline'] == D2, f'Kurv {bid}: forlænget aktivt {DK(D)} → {DK(D2)}')
check(members(Y, 1)[0]['deadline'] == D and members(Q, 2)[0]['deadline'] == D, f'Y og Q har stadig {DK(D)}')
n_carry0 = nlog('deadline_carried')

from playwright.sync_api import sync_playwright
print('1) Brugerflade:')
os.makedirs('shots', exist_ok=True)
with sync_playwright() as p:
    br = p.chromium.launch(); pg = crm_login.browser_page(br, viewport={'width': 1500, 'height': 1000})
    errs = []
    pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.on('dialog', lambda d: d.dismiss())   # "Åbn kurven nu?" efter flytning fra overblikket
    pg.goto(B + '/'); pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(REN)})"); pg.reload(); pg.wait_for_timeout(1500)
    def plan_text():
        pg.wait_for_function("document.querySelector('#bkDlgPlan') && document.querySelector('#bkDlgPlan').innerText.trim() && !document.querySelector('#bkDlgPlan').innerText.includes('Beregner')", timeout=15000)
        pg.wait_for_timeout(300)
        return pg.inner_text('#bkDlgPlan')

    print('  a) Fra en kurv til en kurv, hvor linjen allerede ligger (X → Y):')
    pg.click('a.nav-item[href="#basketPanel"]'); pg.wait_for_timeout(1200)
    pg.click(f'#bkList tr[data-bk="{X}"]'); pg.wait_for_selector('#bkDetail h3')
    pg.check(f'#bkDetail [data-bkm="{members(X, 1)[0]["id"]}"]')
    pg.click('#bkMove'); pg.wait_for_selector('#bkDialog[open]')
    pg.select_option('#bkDlgOpen', str(Y))
    t = plan_text()
    check('Behandlingsfrist overføres til ' + YN in t and f'{DK(D)} → {DK(D2)}' in t, f'Planen viser gammel og ny frist ({t!r})')
    check(f'Fjernes fra {XN}' in t and 'Ligger allerede i ' + YN in t and 'ingen ændring' not in t, 'Planen viser fjernelse fra X og at linjen allerede ligger i Y (ikke "ingen ændring")')
    check(pg.is_enabled('#bkDlgGo'), 'Bekræft er aktiv')
    pg.locator('#bkDialog').screenshot(path='shots/deadline_carry_basket.png')
    pg.click('#bkDlgGo'); pg.wait_for_timeout(2000)
    ym = members(Y, 1)
    check(not pg.locator('#bkDialog[open]').count() and len(ym) == 1 and ym[0]['deadline'] == D2 and not members(X, 1) and removed(X, 1),
          f'Efter klik: Y har én tilknytning med {DK(D2)}; X-tilknytningen er fjernet ({[m["deadline"] for m in ym]})')
    check(overview()[INST(1)]['status_cat_key'] == 'in_progress', 'Linje 1 er stadig I gang')

    print('  b) Kun fristen overføres (fra overblikket til Q, hvor linjen allerede ligger – intet tilføjes eller fjernes):')
    pg.click('a.nav-item[href="#renewalPanel"]'); pg.wait_for_timeout(800)
    pg.fill('#rnQ', 'TESTKUNDE SIGMA'); pg.wait_for_timeout(1500)
    pg.check(f'#rnRows [data-sel="{overview()[INST(2)]["rid"]}"]')
    pg.click('#rnBasket'); pg.wait_for_selector('#bkDialog[open]')
    pg.check('input[name="bkTarget"][value="open"]'); pg.select_option('#bkDlgOpen', str(Q))
    t = plan_text()
    check('Tilføjes til ' + QN + ': 0 linjer' in t and 'Fjernes fra' not in t and 'Behandlingsfrist overføres til ' + QN in t and f'{DK(D)} → {DK(D2)}' in t,
          f'Planen: intet tilføjes eller fjernes – kun fristen {DK(D)} → {DK(D2)} overføres ({t!r})')
    check(not pg.locator('#bkDlgSrc [data-bk-rm]:checked').count(), 'P er ikke valgt som kilde (linjen bliver i P)')
    check(pg.is_enabled('#bkDlgGo'), 'Bekræft er aktiv, selv om kun fristen overføres')
    pg.locator('#bkDialog').screenshot(path='shots/deadline_carry_only.png')
    pg.click('#bkDlgGo'); pg.wait_for_timeout(2000)
    qm, pm = members(Q, 2), members(P, 2)
    check(not pg.locator('#bkDialog[open]').count() and len(qm) == 1 and qm[0]['deadline'] == D2 and len(pm) == 1 and pm[0]['deadline'] == D2,
          f'Efter klik: Q har én tilknytning med {DK(D2)}; P er uændret ({[m["deadline"] for m in qm]})')
    check(nlog('deadline_carried') == n_carry0 + 2, 'To hændelser "Behandlingsfrist overført ved flytning" i aktivitetsloggen')

    print('  c) Gentaget – intet at ændre:')
    pg.check(f'#rnRows [data-sel="{overview()[INST(2)]["rid"]}"]') if not pg.is_checked(f'#rnRows [data-sel="{overview()[INST(2)]["rid"]}"]') else None
    pg.click('#rnBasket'); pg.wait_for_selector('#bkDialog[open]')
    pg.check('input[name="bkTarget"][value="open"]'); pg.select_option('#bkDlgOpen', str(Q))
    t = plan_text()
    check('Behandlingsfrist overføres' not in t and 'ingen ændring' in t and pg.is_disabled('#bkDlgGo'), f'Planen viser ingen ændring, og Bekræft er inaktiv ({t!r})')
    pg.click('#bkDlgCancel')
    check(nlog('deadline_carried') == n_carry0 + 2, 'Ingen nye hændelser')
    check(not errs, f'Ingen JS-fejl ({errs[:2]})')
    br.close()
st, v = call('GET', '/api/activity/verify', profile=ADMIN)
check(st == 200 and v['ok'], f'Aktivitetsloggen er intakt ({v.get("message")})')
print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
