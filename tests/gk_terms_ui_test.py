"""#73 (ejerens beslutninger 23-10-2026): brugerfladen bruger "Gentegningskladde" – menu, knap, dialog ("Opret
gentegningskladde"), siden "Gentegningskladder", behandlingen "I gentegningskladde", nye GK-numre og feltet
"Navision-kladdenummer" på Renewal-tilbuddet. Ingen synlig "fornyelseskurv" eller "kurv" (undtagen Papirkurv).
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE GKU, Anna = administrator, Bo = Renewal). Kør fra repo-roden: python tests/gk_terms_ui_test.py"""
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
ADMIN, REN = 'Anna', 'Bo'
T = datetime.date.today()
INST = lambda n: str(774400 + n)
OLD = re.compile(r'(?<!papir)kurv', re.I)   # "Papirkurv" (tilbud i papirkurven) er noget andet og bevares

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def svc(n):
    return {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '8%07d' % n, 'Status': 'ACTIVE',
            'End Date': (T + datetime.timedelta(days=50 + n)).strftime('%d-%b-%Y'), 'PAK/Serial Number': 'FOCU%04d' % n, 'Instance Number': INST(n),
            'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '996', 'End Customer Name': 'TESTKUNDE GKU A/S',
            'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(range(1, 4)): ws.write_row(5 + i, 0, [svc(n).get(h, '') for h in HDR])
wb.close()
st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
st2, cf = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'category': 'service', 'force_category': 'service'}, ADMIN)
check(st == 200 and st2 == 200, f'CCW-R-eksport indlæst ({st}/{st2})')
def overview(): return {r['instance']: r for r in call('GET', '/api/renewal?' + urllib.parse.urlencode({'q': 'TESTKUNDE GKU'}), profile=REN)[1]['rows']}

with sync_playwright() as p:
    br = p.chromium.launch(); pg = crm_login.browser_page(br, viewport={'width': 1500, 'height': 1000})
    errs, dialogs = [], []
    pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.on('dialog', lambda d: (dialogs.append(d.message), d.accept()))
    pg.goto(B); pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(REN)})"); pg.reload(); pg.wait_for_timeout(1500)

    print('1) Menu og Fornyelsesoverblikket:')
    nav = pg.locator('a.nav-item[href="#basketPanel"]').first.inner_text()
    check('Gentegningskladder' in nav and not OLD.search(nav), f'Menupunktet hedder "Gentegningskladder" ({nav.strip()!r})')
    pg.click('a.nav-item[href="#renewalPanel"]'); pg.wait_for_timeout(800)
    pg.fill('#rnQ', 'TESTKUNDE GKU'); pg.wait_for_timeout(1200)
    btn = pg.inner_text('#rnBasket')
    check('Flyt til gentegningskladde' in btn, f'Knappen hedder "Flyt til gentegningskladde" ({btn.strip()!r})')
    for n in (1, 2):
        pg.check(f'#rnRows [data-sel="{overview()[INST(n)]["rid"]}"]')
    pg.click('#rnBasket'); pg.wait_for_selector('#bkDialog[open]')
    pg.wait_for_function("document.querySelector('#bkDlgPlan') && !document.querySelector('#bkDlgPlan').innerText.includes('Beregner')", timeout=15000)
    dlg = pg.inner_text('#bkDialog')
    check('Flyt til gentegningskladde' in pg.inner_text('#bkDlgTitle') and 'Opret gentegningskladde' in dlg and 'Åben gentegningskladde' in dlg,
          'Dialogen: titel, "Opret gentegningskladde" og "Åben gentegningskladde"')
    check(not OLD.search(dlg), f'Ingen "kurv" i dialogen ({OLD.findall(dlg)[:3]})')
    pg.fill('#bkDlgName', 'TESTKUNDE GKU – første'); pg.wait_for_timeout(700)
    pg.click('#bkDlgGo'); pg.wait_for_timeout(2500)
    check(any('GK-00001' in d for d in dialogs), f'Den nye kladde får nummeret GK-00001 ({[d[:70] for d in dialogs]})')
    O = overview()
    check(O[INST(1)]['treatment'] == 'I gentegningskladde' and O[INST(1)]['status_cat'] == 'I gang', 'Linjen er I gang med behandlingen "I gentegningskladde"')

    print('2) Siden Gentegningskladder:')
    pg.click('a.nav-item[href="#basketPanel"]'); pg.wait_for_timeout(1200)
    panel = pg.inner_text('#basketPanel')
    opts = pg.locator('#bkState option').all_inner_texts()
    check('Gentegningskladder' in pg.inner_text('#basketPanel h2') and opts == ['Åbne gentegningskladder', 'Afsluttede gentegningskladder',
          'Annullerede gentegningskladder', 'Alle gentegningskladder'], f'Overskrift og filtre ({opts})')
    check('GK-00001' in panel and not OLD.search(panel), f'Listen viser GK-00001 og intet "kurv" ({OLD.findall(panel)[:3]})')
    pg.wait_for_selector('#bkDetail h3', timeout=15000)
    det = pg.inner_text('#bkDetail')
    check('Afslut gentegningskladde' in det and 'Fjern fra gentegningskladde' in det and 'Flyt til anden gentegningskladde' in det,
          'Knapperne i kladden bruger det nye ord')
    check(not OLD.search(det), f'Ingen "kurv" i den åbne kladde ({OLD.findall(det)[:3]})')

    print('3) Renewal-tilbuddet: Navision-kladdenummer:')
    pg.click('a.nav-item[href="#managePanel"][data-qkind="renewal"]'); pg.wait_for_timeout(600)
    lbl = pg.locator('label:has(#draft)').first.inner_text()
    check('Navision-kladdenummer' in lbl and 'Gentegningskladde' not in lbl, f'Feltet hedder "Navision-kladdenummer" ({lbl.strip()!r})')
    body = pg.inner_text('body')
    check('Navision Gentegningskladde nummer' not in body, 'Den gamle feltbetegnelse vises ingen steder')
    check(not errs, f'Ingen JS-fejl ({errs[:2]})')
    br.close()

st, a = call('GET', '/api/activity/log?' + urllib.parse.urlencode({'limit': 20}), profile=ADMIN)
labels = json.dumps(a, ensure_ascii=False) if st == 200 else ''
check(st == 200 and 'Gentegningskladde oprettet' in labels, f'Aktivitetsloggen viser "Gentegningskladde oprettet" ({st})')
print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
