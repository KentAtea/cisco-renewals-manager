"""#256 (v1.53.1): små rettelser efter systemgennemgangen – i brugerfladen og aktivitetsloggen.

Krav 1 (beslutning 7): Min uge (Kritisk, Haster, Kommende udløb, Kunder at tage fat i, prognose, kvartalsmål) og PMC-arkets
dashboard viser valutaen fra indstillingen "Valuta for PMC-priser" (USD / DKK / Ikke bekræftet) – aldrig "kr." – med de samme
beløb. Krav 2 (N1): aktivitetsloggen skriver antal rækker i Subscriptions-filen. Krav 3: Subscriptions-overblikket viser seneste
import i stedet for "Ingen fil importeret endnu" (og kvitteringen efter en import bliver stående). Krav 4: Flere
serviceansvarlige uden kundekort siger, at kontrollen kræver kundekort fra QS. Krav 5: Kritisk-kortet nævner ikke PMC.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE … A/S; Anna = administrator). Kør fra repo-roden: python tests/smaa_256_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import sys, os, io, json, re, datetime, urllib.request, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import qs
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
ADMIN = 'Anna'
if call('GET', '/api/subscriptions?window=all&show_inactive=1&show_declined=1')[1].get('total'):
    sys.exit('Testen kræver en tom database (start serveren i en mappe uden renewals.db).')
T = datetime.date.today()
D = lambda n: T + datetime.timedelta(days=n)
INST = lambda n: str(782560 + n)
# n: (kunde, udløb om dage, ansvarlig, listepris i PMC-arket)
L = {1: ('TESTKUNDE ALFA 256 A/S', -10, 'Anna', 1000), 2: ('TESTKUNDE ALFA 256 A/S', 20, 'Anna', 2000),
     3: ('TESTKUNDE BRAVO 256 A/S', 45, 'Bo', 3000), 4: ('TESTKUNDE BRAVO 256 A/S', 75, 'Bo', 4000)}
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
xd = lambda d: (d - datetime.date(1899, 12, 30)).days
def book(sheet, rows, hdr, start):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet(sheet)
    if start: ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')])
    ws.write_row(start, 0, hdr)
    for i, r in enumerate(rows):
        for j, h in enumerate(hdr):
            v = r.get(h, ''); ws.write_number(start + 1 + i, j, v) if isinstance(v, (int, float)) else ws.write_string(start + 1 + i, j, str(v))
    wb.close(); return b.getvalue()
SH = [c.value for c in openpyxl.load_workbook('testdata/synth_internt_subscriptions.xlsx').worksheets[0][1]]
def sheet(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Subscription Details-Header'); ws.write_row(0, 0, SH)
    for n, (sid, cust, days) in enumerate(rows):
        v = [''] * len(SH); v[0], v[1], v[2], v[3], v[12], v[13], v[17] = cust, 'E3-N-AIR', sid, 'Anna', sid, 'ACTIVE', D(days).strftime('%d %b %Y')
        ws.write_row(1 + n, 0, v)
    wb.close(); return b.getvalue()

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
svc = book('LineDetails', [{'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '7%07d' % n, 'Status': 'ACTIVE', 'End Date': D(v[1]).strftime('%d-%b-%Y'),
                            'PAK/Serial Number': 'FOCZ%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
                            'End Customer ID': '85%02d' % n, 'End Customer Name': v[0], 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'} for n, v in L.items()], HDR, 4)
st1, pv = call('POST', '/api/ccwr/preview', raw=svc, profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
st2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'}, ADMIN)
PH = list(qs.HEADERS.values()) + ['Kommentar', 'Status på kunden', 'Tilbuds nr.']
pmcx = book('Data', [{'TableName': 'Service', '[D Item Name]': 'C9300-24P', 'SerieNummer': 'FOCZ%04d' % n, 'InstansId': INST(n), 'D Service Level': 'SNT',
                      '[D Item End Date]': xd(D(v[1])), 'Debitor Navn': v[0], 'Service Ansvarlig': v[2], 'KAM': '', 'Servicetilstand': 'Tilvalgt',
                      '[Adjusted Opportunity]': v[3], 'Status på kunden': '', 'Tilbuds nr.': ''} for n, v in L.items()], PH, 0)
st3, _ = call('POST', '/api/pmc/import', raw=pmcx, profile=ADMIN, headers={'X-Filename': 'PMC%20test.xlsx'})
st4, _ = call('POST', '/api/subscriptions/import', raw=sheet([('Sub256U01', 'TESTKUNDE SUB 256 A/S', 40), ('Sub256U02', 'TESTKUNDE SUB 256 A/S', 70)]),
              profile=ADMIN, headers={'X-Filename': 'ark256.xlsx'})
check({st1, st2, st3, st4} == {200}, f'CCW-R Service, PMC-arket og teamets subscriptions-ark indlæst ({st1}/{st2}/{st3}/{st4})')
H0 = call('GET', '/api/home?' + urllib.parse.urlencode({'me': '', 'focus': ''}), profile=ADMIN)[1]
check(H0.get('currency') == 'USD' and H0['kpi']['overdue']['value'] == 1000 and H0['kpi']['d30']['value'] == 2000,
      f"Min uge: USD, Kritisk 1.000 og Haster 2.000 ({H0.get('currency')}, {H0['kpi']['overdue']}, {H0['kpi']['d30']})")

print('1) Krav 2 (N1): aktivitetsloggen ved Subscriptions-import')
st, lg = call('GET', '/api/activity/log?action=import_subs', profile=ADMIN)
ev = (lg.get('rows') or [{}])[0]
check(st == 200 and ev.get('details', {}).get('rækker') == 2 and ev['details'].get('subscriptions') == 2,
      f"rækker: 2 og subscriptions: 2 – ikke altid 3 ({st}, {ev.get('details')})")

def set_cur(cur):
    s, _ = call('POST', '/api/renewal/threshold', {'currency': cur}, ADMIN)
    return s

with sync_playwright() as p:
    br = p.chromium.launch()
    ctx = crm_login.browser_context(br, viewport={'width': 1400, 'height': 900})
    ctx.add_init_script("if(!sessionStorage.getItem('t')){sessionStorage.setItem('t','1');localStorage.setItem('crm_show_collection_modules','1');localStorage.setItem('crm_me',%s);localStorage.setItem('crm_home_scope','team')}" % json.dumps(ADMIN))
    pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    def go_home():
        crm_login.nav(pg, '#homePanel'); pg.wait_for_function("document.querySelectorAll('#homeKpis [data-go]').length==4", timeout=30000); pg.wait_for_timeout(500)
    def money_texts():
        return pg.evaluate("""()=>({cards:[...document.querySelectorAll('#homeKpis [data-go]')].map(b=>b.querySelector('.crm-card-h').textContent),
          chips:[...document.querySelectorAll('#homeChips [data-go]')].map(b=>b.textContent),
          vals:[...document.querySelectorAll('#homeCustomers td.c-val')].map(t=>t.textContent),
          note:document.getElementById('homeKpiNote').textContent,
          targets:document.getElementById('homeTargets').textContent,
          chart:document.getElementById('homeChartTable').textContent,
          chartNote:document.getElementById('homeChartNote').textContent,
          all:document.getElementById('homePanel').innerText})""")
    pg.goto(B + '/#homePanel'); pg.wait_for_timeout(800); go_home()

    print('2) Krav 1 og 5: Min uge med USD (standard)')
    m = money_texts()
    check(m['cards'][0] == '1.000 USD*' and m['cards'][1] == '2.000 USD*', f"Kritisk og Haster: beløb + USD ({m['cards'][:2]})")
    check(len(m['chips']) == 2 and all('USD*' in c for c in m['chips']) and '3.000 USD*' in m['chips'][0] and '4.000 USD*' in m['chips'][1],
          f"Kommende udløb (31–60 og 61–90 dage): USD ({m['chips']})")
    check(m['vals'] and all(v.endswith(' USD') for v in m['vals']) and '3.000 USD' in m['vals'], f"Kunder at tage fat i: Værdi i USD ({m['vals']})")
    check('USD' in m['targets'] and 'USD' in m['chart'], 'Kvartalsmål og prognosetabellen: USD')
    check('i USD' in m['note'] and 'i USD' in m['chartNote'], f"Noterne siger USD ({m['note']!r})")
    check(' kr.' not in m['all'] and 'kr.' not in m['targets'] + m['chart'], 'Ingen "kr." nogen steder på Min uge')
    desc = pg.get_attribute('#homeKpis [data-go="overdue"]', 'aria-description')
    vis = pg.inner_text('#homeKpis [data-go="overdue"] .home-task-desc')
    check('PMC' not in desc and 'PMC' not in vis and desc == 'Åbne linjer med udløbsdato før i dag, som hverken er booket eller fravalgt',
          f'Kritisk-kortet nævner ikke PMC ({vis!r})')

    print('3) Krav 1: valutaen følger indstillingen – samme beløb')
    check(set_cur('DKK') == 200, 'Valuta for PMC-priser = DKK gemt')
    go_home(); m = money_texts()
    check(m['cards'][0] == '1.000 DKK*' and m['cards'][1] == '2.000 DKK*' and all('DKK*' in c for c in m['chips'])
          and all(v.endswith(' DKK') for v in m['vals']) and 'i DKK' in m['note'] and 'USD' not in m['note'] + ''.join(m['cards']),
          f"DKK på kort, chips, kunder og note – beløbene er de samme ({m['cards'][:2]}, {m['chips']})")
    check(set_cur('') == 200, 'Valuta for PMC-priser = Ikke bekræftet gemt')
    go_home(); m = money_texts()
    check(m['cards'][0] == '1.000*' and m['cards'][1] == '2.000*' and all(not re.search(r'(USD|DKK|EUR|kr\.)', v) for v in m['vals']),
          f"Ikke bekræftet: beløbet uden valuta ({m['cards'][:2]}, {m['vals']})")
    check('valuta ikke bekræftet' in m['note'] and 'Data og import' in m['note'], f"Noten siger, at valutaen ikke er bekræftet ({m['note']!r})")
    check(set_cur('USD') == 200, 'Tilbage til USD')

    print('4) Krav 1: PMC-arkets dashboard')
    crm_login.nav(pg, '#pmcPanel'); pg.wait_for_function("document.querySelector('#pmcDashboard .pmc-dash-kpi')", timeout=30000); pg.wait_for_timeout(300)
    dash = pg.inner_text('#pmcDashboard')
    check('10.000 USD*' in dash and 'kr.' not in dash and 'i USD' in dash and 'kildevaluta ikke verificeret' not in dash,
          f'Til fornyelse 10.000 USD, ingen "kr.", noten nævner valutaen ({dash[:160]!r})')

    print('5) Krav 3: Subscriptions-overblikket viser seneste import')
    crm_login.nav(pg, '#subPanel'); pg.wait_for_function("document.querySelector('#subRows tr')", timeout=30000)
    pg.wait_for_function("document.getElementById('subImportStatus').textContent.startsWith('Seneste import')", timeout=10000)
    t = pg.inner_text('#subImportStatus')
    check(t.startswith('Seneste import ' + T.strftime('%d-%m-%Y') + ' kl. ') and '2 subscriptions (Atea Header)' in t and t.endswith('ark256.xlsx')
          and 'Ingen fil importeret endnu' not in t, f'Dato, antal, kilde og filnavn ({t!r})')
    pg.set_input_files('#subFile', files=[{'name': 'ark256b.xlsx', 'mimeType': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                                           'buffer': sheet([('Sub256U01', 'TESTKUNDE SUB 256 A/S', 40), ('Sub256U02', 'TESTKUNDE SUB 256 A/S', 70), ('Sub256U03', 'TESTKUNDE SUB 256 A/S', 90)])}])
    pg.wait_for_function("document.getElementById('subImportStatus').textContent.startsWith('3 subscriptions')", timeout=30000); pg.wait_for_timeout(1500)
    t2 = pg.inner_text('#subImportStatus')
    check(t2.startswith('3 subscriptions (Atea Header)') and t2.endswith('ark256b.xlsx'), f'Kvitteringen efter importen bliver stående, når listen hentes igen ({t2!r})')
    st, lg = call('GET', '/api/activity/log?action=import_subs', profile=ADMIN)
    ev = (lg.get('rows') or [{}])[0]
    check(ev.get('ref') == 'ark256b.xlsx' and ev.get('details', {}).get('rækker') == 3, f"Aktivitetsloggen: rækker: 3 for filen med tre rækker ({ev.get('ref')}, {ev.get('details')})")
    pg.reload(); pg.wait_for_timeout(800); crm_login.nav(pg, '#subPanel')
    pg.wait_for_function("document.getElementById('subImportStatus').textContent.startsWith('Seneste import')", timeout=30000)
    t3 = pg.inner_text('#subImportStatus')
    check('3 subscriptions' in t3 and t3.endswith('ark256b.xlsx'), f'Efter genindlæsning: den nyeste import ({t3!r})')

    print('5b) Review AFL-264-2: en anden importerer en nyere fil, før listen efter min import er hentet')
    raced = {'n': 0, 'st': None}
    def race(route):   # den første hentning af listen efter min import: en anden bruger når at importere ark256c.xlsx først
        if not raced['n']:
            raced['n'] = 1
            raced['st'] = call('POST', '/api/subscriptions/import', raw=sheet([('Sub256U0%d' % i, 'TESTKUNDE SUB 256 A/S', 40 + 10 * i) for i in range(1, 6)]),
                               profile=ADMIN, headers={'X-Filename': 'ark256c.xlsx'})[0]
        route.continue_()
    pg.route(re.compile(r'.*/api/subscriptions\?.*'), race)
    pg.set_input_files('#subFile', files=[{'name': 'ark256d.xlsx', 'mimeType': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                                           'buffer': sheet([('Sub256U01', 'TESTKUNDE SUB 256 A/S', 40), ('Sub256U02', 'TESTKUNDE SUB 256 A/S', 70), ('Sub256U03', 'TESTKUNDE SUB 256 A/S', 90),
                                                            ('Sub256U04', 'TESTKUNDE SUB 256 A/S', 100)])}])
    try: pg.wait_for_function("document.getElementById('subImportStatus').textContent.endsWith('ark256c.xlsx')", timeout=15000)
    except Exception: pass   # fejlen meldes af kontrollen herunder
    pg.wait_for_timeout(800)
    pg.unroute(re.compile(r'.*/api/subscriptions\?.*'))
    t4 = pg.inner_text('#subImportStatus')
    check(raced['n'] == 1 and raced['st'] == 200 and t4.startswith('Seneste import ') and '5 subscriptions (Atea Header)' in t4 and 'ark256d.xlsx' not in t4,
          f'Den nyere import (ark256c.xlsx) vises – ikke kvitteringen for min ældre import (ark256d.xlsx) ({t4!r})')
    crm_login.nav(pg, '#homePanel'); pg.wait_for_timeout(600); crm_login.nav(pg, '#subPanel'); pg.wait_for_function("document.querySelector('#subRows tr')", timeout=30000); pg.wait_for_timeout(800)
    t5 = pg.inner_text('#subImportStatus')
    check(t5 == t4 and t5.endswith('ark256c.xlsx'), f'Listen hentet igen uden genindlæsning: stadig den nyeste import ({t5!r})')
    pg.set_input_files('#subFile', files=[{'name': 'ark256e.xlsx', 'mimeType': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                                           'buffer': sheet([('Sub256U01', 'TESTKUNDE SUB 256 A/S', 40), ('Sub256U02', 'TESTKUNDE SUB 256 A/S', 70)])}])
    pg.wait_for_function("document.getElementById('subImportStatus').textContent.startsWith('2 subscriptions')", timeout=30000); pg.wait_for_timeout(1500)
    t6 = pg.inner_text('#subImportStatus')
    check(t6.startswith('2 subscriptions (Atea Header)') and t6.endswith('ark256e.xlsx'), f'Uden en anden import imens: kvitteringen for min import bliver stående ({t6!r})')

    print('6) Krav 4: Flere serviceansvarlige uden kundekort (ingen QS gemt)')
    st, fa = call('GET', '/api/flere-ansvarlige', profile=ADMIN)
    check(st == 200 and fa['has_data'] and fa['has_cards'] is False and fa['qs_saved'] is False and fa['count'] == 0,
          f"Serveren: linjer, men ingen kundekort og ingen QS ({st}, {fa.get('has_data')}/{fa.get('has_cards')}/{fa.get('qs_saved')})")
    crm_login.nav(pg, '#settingsPanel'); pg.click('#settingsTabs [data-tab="data"]')
    pg.wait_for_function("document.querySelector('#msBlock .km-item,#msBlock .km-empty,#msBlock .crm-update-bad')", timeout=20000); pg.wait_for_timeout(300)
    body = pg.inner_text('#msBody')
    check('Kontrollen kræver kundekort fra QS' in body and 'Ingen kunder har flere serviceansvarlige' not in body and 'ikke gemt en QS-fil' in body,
          f'Teksten siger, at kontrollen kræver kundekort fra QS ({body!r})')
    check(pg.inner_text('#msBadge') == 'Kræver kundekort' and pg.get_attribute('#msNoCards', 'role') == 'status', f"Mærket: Kræver kundekort ({pg.inner_text('#msBadge')!r})")
    pg.click('#msRefresh'); pg.wait_for_timeout(1200)
    ann = pg.evaluate("(document.getElementById('crmAnnounce')||{}).textContent||''")
    check('Kontrollen kræver kundekort fra QS' in ann and 'Ingen kunder har flere' not in ann, f'Opdatér læser det samme op ({ann!r})')
    os.makedirs('shots', exist_ok=True); pg.locator('#msBlock').screenshot(path='shots/smaa_256_flere_ansvarlige.png')
    check(not errs, f'Ingen JavaScript-fejl ({errs[:3]})')
    br.close()

print()
if fails:
    print(f'{len(fails)} FEJL'); sys.exit(1)
print('Alle tests bestået')
