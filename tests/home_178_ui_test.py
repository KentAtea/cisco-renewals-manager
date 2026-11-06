"""#178 (forslag A): Min side – "Kunder at tage fat i" for Fornyelser og Subscriptions i brugerfladen. To kasser side om side,
statusvalg Ikke behandlet / I gang (begge valgt som standard, uafhængige pr. kasse, rigtige knapper med aria-pressed), tal =
/api/home for valget, mærkerne "N Ikke behandlet" / "N I gang" i stedet for "Uden status", orange "udløbet", opfordring når
begge er slået fra, tom tilstand, ingen nye datakald ved skift, klik åbner Fornyelsesoverblikket / Subscriptions-overblikket
med samme kunde, status og datoafgrænsning (samme antal), Mine tal / Teamets tal, kassen skjules uden adgang, tastatur og
375 px uden vandret rulning.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE … A/S; Anna = administrator, Bo = Renewal). Kør fra repo-roden: python tests/home_178_ui_test.py"""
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
ADMIN, REN = 'Anna', 'Bo'
if call('GET', '/api/subscriptions?window=all&show_inactive=1&show_declined=1')[1].get('total'):
    sys.exit('Testen kræver en tom database (start serveren i en mappe uden renewals.db).')
T = datetime.date.today()
D = lambda n: T + datetime.timedelta(days=n)
INST = lambda n: str(781900 + n)
# n: (kunde, udløb om dage, ansvarlig, Status på kunden, Tilbuds nr.)
L = {1: ('TESTKUNDE ALFA UI A/S', -10, 'Anna', '', ''), 2: ('TESTKUNDE ALFA UI A/S', 30, 'Anna', 'Afventer kunden', ''),
     3: ('TESTKUNDE BRAVO UI A/S', 5, 'Bo', '', 'KL-90002'), 4: ('TESTKUNDE CHARLIE UI A/S', 60, 'Anna', '', ''),
     5: ('TESTKUNDE CHARLIE UI A/S', 91, 'Anna', '', ''), 6: ('TESTKUNDE DELTA UI A/S', 20, 'Bo', 'Booket', '')}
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

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
svc = book('LineDetails', [{'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '7%07d' % n, 'Status': 'ACTIVE', 'End Date': D(v[1]).strftime('%d-%b-%Y'),
                            'PAK/Serial Number': 'FOCU%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
                            'End Customer ID': '8%03d' % n, 'End Customer Name': v[0], 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'} for n, v in L.items()], HDR, 4)
st1, pv = call('POST', '/api/ccwr/preview', raw=svc, profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
st2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'}, ADMIN)
PH = list(qs.HEADERS.values()) + ['Kommentar', 'Status på kunden', 'Tilbuds nr.']
pmc = book('Data', [{'TableName': 'Service', '[D Item Name]': 'C9300-24P', 'SerieNummer': 'FOCU%04d' % n, 'InstansId': INST(n), 'D Service Level': 'SNT',
                     '[D Item End Date]': xd(D(v[1])), 'Debitor Navn': v[0], 'Service Ansvarlig': v[2], 'KAM': '', 'Servicetilstand': 'Tilvalgt',
                     '[Adjusted Opportunity]': 1000 * n, 'Status på kunden': v[3], 'Tilbuds nr.': v[4]} for n, v in L.items()], PH, 0)
st3, _ = call('POST', '/api/pmc/import', raw=pmc, profile=ADMIN, headers={'X-Filename': 'PMC%20test.xlsx'})
SUBS = [('SubU178A01', 'TESTKUNDE SUB ALFA UI A/S', -5), ('SubU178A02', 'TESTKUNDE SUB ALFA UI A/S', 40), ('SubU178B01', 'TESTKUNDE SUB BRAVO UI A/S', 95)]
sub = book('LineDetails', [{'Product /Offer Name': 'E3-N-AIR', 'Subscription ID/Contract Number': sid, 'Status': 'ACTIVE', 'Renewal Date': D(days).strftime('%d-%b-%Y'),
                            'End Date': D(days).strftime('%d-%b-%Y'), 'End Customer ID': str(920000 + i), 'End Customer Name': cust, 'Item Type': 'Software',
                            'Major/Minor': 'Major', 'Quantity': '1', 'Currency': 'USD'} for i, (sid, cust, days) in enumerate(SUBS)], HDR, 4)
st4, pv = call('POST', '/api/ccwr/preview', raw=sub, profile=ADMIN, headers={'X-Filename': 'subs.xlsx'})
st5, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'force_category': 'subscription'}, ADMIN)
SH = [c.value for c in openpyxl.load_workbook('testdata/synth_internt_subscriptions.xlsx').worksheets[0][1]]
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Subscription Details-Header'); ws.write_row(0, 0, SH)
for n, (sid, cust, agent, st, days) in enumerate([('SubU178A02', 'TESTKUNDE SUB ALFA UI A/S', 'Anna', 'I gang', 40), ('SubU178A01', 'TESTKUNDE SUB ALFA UI A/S', 'Anna', '', -5)]):
    v = [''] * len(SH); v[0], v[1], v[2], v[3], v[4], v[12], v[13], v[17] = cust, 'E3-N-AIR', sid, agent, st, sid, 'ACTIVE', D(days).strftime('%d %b %Y')
    ws.write_row(1 + n, 0, v)
wb.close()
st6, _ = call('POST', '/api/subscriptions/import', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'ark.xlsx'})
check({st1, st2, st3, st4, st5, st6} == {200}, f'CCW-R (service og subscriptions), PMC-ark og teamets ark indlæst ({st1}/{st2}/{st3}/{st4}/{st5}/{st6})')
home = lambda me: call('GET', '/api/home?' + urllib.parse.urlencode({'me': me, 'focus': ''}), profile=ADMIN)[1]
H_TEAM, H_ME = home(''), home(ADMIN)
names = lambda h, box, pick: [g['customer'] for g in h['act'][box][pick]['customers']]
check(names(H_TEAM, 'renewal', 'both')[:1] == ['TESTKUNDE ALFA UI A/S'] and 'TESTKUNDE BRAVO UI A/S' in names(H_TEAM, 'renewal', 'in_progress')
      and names(H_TEAM, 'subs', 'both') == ['TESTKUNDE SUB ALFA UI A/S'], f"Testdata giver kunder i begge kasser ({names(H_TEAM, 'renewal', 'both')} / {names(H_TEAM, 'subs', 'both')})")

with sync_playwright() as p:
    br = p.chromium.launch()
    ctx = crm_login.browser_context(br, viewport={'width': 1400, 'height': 900})
    ctx.add_init_script("if(!sessionStorage.getItem('t')){sessionStorage.setItem('t','1');localStorage.setItem('crm_show_collection_modules','1');localStorage.setItem('crm_me',%s);localStorage.setItem('crm_home_scope','team')}" % json.dumps(ADMIN))
    pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    calls = []; pg.on('request', lambda r: calls.append(r.url) if '/api/home?' in r.url else None)
    def go_home():
        pg.click('a.nav-item[href="#homePanel"]'); pg.wait_for_function("document.querySelectorAll('#homeKpis [data-go]').length==4", timeout=30000); pg.wait_for_timeout(500)
    pg.goto(B + '/#homePanel'); pg.wait_for_timeout(800); go_home()
    rows = lambda box: pg.eval_on_selector_all(f'#{box} tbody tr', 'x=>x.map(r=>r.querySelector("[data-act-kind]").dataset.customer)')
    chip = lambda box, k: f'[data-act-box="{box}"] [data-act-pick="{k}"]'

    print('1) To kasser side om side med statusvalg:')
    bx = [pg.eval_on_selector(s, 'e=>{const r=e.getBoundingClientRect();return [Math.round(r.top),Math.round(r.left)]}') for s in ('#homeActR', '#homeActS')]
    check(pg.inner_text('#homeActRH') == 'Kunder at tage fat i · Fornyelser' and pg.inner_text('#homeActSH') == 'Kunder at tage fat i · Subscriptions'
          and abs(bx[0][0] - bx[1][0]) < 4 and bx[1][1] > bx[0][1], f'Overskrifter, og kasserne står side om side ({bx})')
    for box in ('renewal', 'subs'):
        st = pg.eval_on_selector_all(f'[data-act-box="{box}"] [data-act-pick]', 'x=>x.map(e=>e.tagName+"|"+e.textContent+"|"+e.getAttribute("aria-pressed"))')
        check(st == ['BUTTON|Ikke behandlet|true', 'BUTTON|I gang|true'] and pg.get_attribute(f'[data-act-box="{box}"]', 'role') == 'group',
              f'{box}: to knapper, begge valgt som standard ({st})')
    check(rows('homeCustomers') == names(H_TEAM, 'renewal', 'both') and rows('homeSubsCustomers') == names(H_TEAM, 'subs', 'both'), 'Listerne = /api/home (begge valgt)')
    head = pg.eval_on_selector_all('#homeCustomers th', 'x=>x.map(e=>e.textContent)')
    check(head == ['Kunde', 'Linjer', 'Status', 'Første udløb', 'Værdi*'] and 'Uden status' not in pg.inner_text('#homeActR'), f'Kolonner uden "Uden status" ({head})')
    check(pg.eval_on_selector_all('#homeSubsCustomers th', 'x=>x.map(e=>e.textContent)') == ['Kunde', 'Aftaler', 'Status', 'Første fornyelse'], 'Subscriptions: aftaler og første fornyelse, intet beløb')
    a = pg.inner_text('#homeCustomers tbody tr:first-child')
    check('1 Ikke behandlet' in a and '1 I gang' in a and '1 udløbet' in a and 'for 10 dage siden' in a, f'ALFA: mærker og "for 10 dage siden" ({a!r})')
    cls = pg.eval_on_selector_all('#homeCustomers tbody tr:first-child .crm-status', 'x=>x.map(e=>e.textContent+"|"+e.className)')
    check(any('udløbet|' in c and 'status--risk' in c for c in cls) and any('Ikke behandlet|' in c and 'status--neutral' in c for c in cls)
          and any('I gang|' in c and 'status--pending' in c for c in cls), f'Farver: udløbet orange (risiko), Ikke behandlet grå, I gang gul ({cls})')
    check(pg.inner_text('#homeActRFoot').startswith('Viser %d af %d kunder' % (len(names(H_TEAM, 'renewal', 'both')), H_TEAM['act']['renewal']['both']['total']))
          and pg.get_attribute('#homeActRFoot', 'aria-live') == 'polite', 'Linjen "Viser x af y kunder" (læses op)')

    print('2) Statusvalg – ingen nye datakald, uafhængige kasser:')
    n0 = len(calls)
    pg.click(chip('renewal', 'none'))
    check(pg.get_attribute(chip('renewal', 'none'), 'aria-pressed') == 'false' and rows('homeCustomers') == names(H_TEAM, 'renewal', 'in_progress'),
          f"Kun I gang: {rows('homeCustomers')}")
    check('TESTKUNDE BRAVO UI A/S' in rows('homeCustomers') and 'TESTKUNDE CHARLIE UI A/S' not in rows('homeCustomers'), 'Afledt I gang (tom status + tilbudsnr.) er med; Ikke behandlet-kunden ikke')
    a = pg.inner_text('#homeCustomers tbody tr:has([data-customer="TESTKUNDE ALFA UI A/S"])')
    check(rows('homeCustomers')[0] == 'TESTKUNDE BRAVO UI A/S', 'Sorteringen følger valget: ALFA er ikke længere udløbet, BRAVO (om 5 dage) står først')
    check('Ikke behandlet' not in a and 'udløbet' not in a and 'om 30 dage' in a, f'ALFA følger valget: kun I gang-linjen ({a!r})')
    check(rows('homeSubsCustomers') == names(H_TEAM, 'subs', 'both') and pg.get_attribute(chip('subs', 'none'), 'aria-pressed') == 'true', 'Subscriptions-kassen er uændret')
    check(pg.evaluate('document.activeElement.dataset.actPick') == 'none', 'Fokus bliver på knappen')
    pg.click(chip('renewal', 'in_progress'))
    check(pg.locator('#homeCustomers .crm-note').count() == 1 and 'Vælg mindst én status' in pg.inner_text('#homeCustomers') and pg.locator('#homeCustomers table').count() == 0,
          'Begge slået fra: opfordring, ingen liste')
    pg.focus(chip('renewal', 'none')); pg.keyboard.press('Space')
    check(rows('homeCustomers') == names(H_TEAM, 'renewal', 'none'), 'Tastatur (mellemrum): kun Ikke behandlet')
    pg.keyboard.press('Tab'); pg.keyboard.press('Enter')
    check(rows('homeCustomers') == names(H_TEAM, 'renewal', 'both'), 'Tab + Enter: begge valgt igen')
    pg.click(chip('subs', 'none'))
    check(rows('homeSubsCustomers') == names(H_TEAM, 'subs', 'in_progress') and 'Ikke behandlet' not in pg.inner_text('#homeSubsCustomers tbody'), 'Subscriptions: kun I gang')
    check(len(calls) == n0, f'Ingen nye datakald ved skift af statusvalg ({len(calls) - n0})')

    print('3) Klik åbner overblikket med samme afgrænsning:')
    pg.click(chip('renewal', 'none'))   # Fornyelser: kun I gang
    pg.click('#homeCustomers [data-act-kind][data-customer="TESTKUNDE ALFA UI A/S"]'); pg.wait_for_timeout(2000)
    check(pg.evaluate('document.body.dataset.view') == 'renewal', 'Kunden åbner Fornyelsesoverblikket')
    cats = pg.eval_on_selector_all('#rnFilters input[name=rnCat]:checked', 'x=>x.map(e=>e.value)')
    cnt = pg.inner_text('#rnShowing')   # #241: kunden står som kundemærket og i antal-linjen ("kun <navn> · fra Min uge")
    check(cats == ['in_progress'] and 'kun TESTKUNDE ALFA UI A/S' in cnt and 'fra Min uge' in cnt and re.search(r'\b1 linjer', cnt), f'Samme kunde, kun I gang, 1 linje ({cats}, {cnt!r})')
    go_home()
    check(pg.get_attribute(chip('renewal', 'none'), 'aria-pressed') == 'false', 'Statusvalget huskes, når man vender tilbage til Min side')
    pg.click(chip('renewal', 'none'))
    pg.click('#homeCustomers [data-act-kind][data-customer="TESTKUNDE CHARLIE UI A/S"]'); pg.wait_for_timeout(2000)
    cnt = pg.inner_text('#rnShowing')
    check(re.search(r'\b1 linjer', cnt) is not None, f'CHARLIE: kun linjen inden 90 dage (dag 91 er ikke med) ({cnt!r})')
    go_home()
    pg.focus('#homeSubsCustomers [data-act-kind]'); pg.keyboard.press('Enter'); pg.wait_for_timeout(2000)
    check(pg.evaluate('document.body.dataset.view') == 'subscriptions', 'Enter på kunden åbner Subscriptions-overblikket')
    sh = pg.inner_text('#subShowing')
    vis = pg.eval_on_selector_all('#subRows tr[data-sid]', 'x=>x.map(e=>e.dataset.sid)')
    check('Fra Min side' in sh and 'TESTKUNDE SUB ALFA UI A/S' in sh and 'I gang' in sh and 'Ikke behandlet' not in sh and vis == ['SubU178A02'],
          f'Samme kunde, kun I gang: 1 aftale ({sh!r}, {vis})')
    pg.click('#subReset') if pg.locator('#subReset').count() else pg.evaluate('subResetAll()')
    pg.wait_for_timeout(1500)
    check('Fra Min side' not in pg.inner_text('#subShowing'), 'Nulstil fjerner afgrænsningen fra Min side')
    go_home()

    print('4) Mine tal, adgang og tom tilstand:')
    pg.click('#homeTabs [data-tab=me]'); pg.wait_for_timeout(1500)
    check(rows('homeCustomers') == names(H_ME, 'renewal', 'in_progress') or rows('homeCustomers') == names(H_ME, 'renewal', 'both'), 'Mine tal: Annas kunder')
    check('TESTKUNDE BRAVO UI A/S' not in rows('homeCustomers'), 'Bos kunde er ikke med under Mine tal')
    def patched(mod):
        def h(route):
            r = route.fetch(); d = r.json(); mod(d); route.fulfill(response=r, body=json.dumps(d))
        return h
    pg.route('**/api/home?*', patched(lambda d: d['access'].update(subs=False) or d['act'].update(subs=None)))
    pg.click('#homeRefresh'); pg.wait_for_timeout(1500)
    check(not pg.is_visible('#homeActS') and pg.is_visible('#homeActR'), 'Uden adgang til Subscriptions: kassen vises ikke')
    pg.unroute('**/api/home?*')
    pg.route('**/api/home?*', patched(lambda d: d['act'].update(renewal={k: {'customers': [], 'total': 0} for k in ('none', 'in_progress', 'both')})))
    pg.click('#homeRefresh'); pg.wait_for_timeout(1500)
    check('Ingen kunder med de valgte statusser har linjer' in pg.inner_text('#homeCustomers') and pg.inner_text('#homeActRFoot').startswith('Viser 0 af 0'), 'Tom tilstand')
    pg.unroute('**/api/home?*'); pg.click('#homeRefresh'); pg.wait_for_timeout(1500)

    print('4b) Den gamle PMC-tilstand (review AFL-180-2): klik bevarer statusvalg og datogrænse:')
    sw = call('POST', '/api/renewal/threshold', {'switch_date': D(30).isoformat()}, ADMIN)[0]
    HP = home('')
    pg.click('#homeTabs [data-tab=team]'); pg.wait_for_timeout(1500)
    check(sw == 200 and HP['source'] == 'PMC-ark' and rows('homeCustomers') == names(HP, 'renewal', 'both'), f"Min side læser PMC-arket ({HP['source']})")
    if pg.get_attribute(chip('renewal', 'none'), 'aria-pressed') == 'true': pg.click(chip('renewal', 'none'))
    if pg.get_attribute(chip('renewal', 'in_progress'), 'aria-pressed') != 'true': pg.click(chip('renewal', 'in_progress'))
    want = {g['customer']: g['n'] for g in HP['act']['renewal']['in_progress']['customers']}
    pg.click('#homeCustomers [data-act-kind][data-customer="TESTKUNDE ALFA UI A/S"]'); pg.wait_for_timeout(2500)
    cnt = pg.inner_text('#pmcCount')
    pr = pg.eval_on_selector_all('#pmcRows tr[data-customer]', 'x=>x.length')
    check(pg.evaluate('document.body.dataset.view') == 'pmc' and 'Fra Min side' in cnt and 'I gang' in cnt and pr == want.get('TESTKUNDE ALFA UI A/S') == 1,
          f'Kun I gang: PMC-arket viser samme antal som Min side ({pr} / {want.get("TESTKUNDE ALFA UI A/S")}, {cnt!r})')
    go_home()
    pg.click(chip('renewal', 'none'))
    pg.click('#homeCustomers [data-act-kind][data-customer="TESTKUNDE CHARLIE UI A/S"]'); pg.wait_for_timeout(2500)
    pr = pg.eval_on_selector_all('#pmcRows tr[data-customer]', 'x=>x.length')
    check(pr == 1, f'CHARLIE (begge valgt): kun linjen inden 90 dage – dag 91 er ikke med ({pr})')
    pg.click('#pmcReset'); pg.wait_for_timeout(1500)
    check('Fra Min side' not in pg.inner_text('#pmcCount') and pg.eval_on_selector_all('#pmcRows tr[data-customer]', 'x=>x.length') >= 6, 'Nulstil fjerner afgrænsningen')
    call('POST', '/api/renewal/threshold', {'switch_date': T.isoformat()}, ADMIN)
    go_home()

    print('5) 375 px:')
    pg.set_viewport_size({'width': 375, 'height': 800}); pg.wait_for_timeout(600)
    bx = [pg.eval_on_selector(s, 'e=>{const r=e.getBoundingClientRect();return [Math.round(r.top),Math.round(r.bottom)]}') for s in ('#homeActR', '#homeActS')]
    check(bx[1][0] >= bx[0][1], f'Kasserne stables (Fornyelser øverst) ({bx})')
    check(pg.evaluate('document.documentElement.scrollWidth<=window.innerWidth') and pg.evaluate("[...document.querySelectorAll('.home-act')].every(e=>e.scrollWidth<=e.clientWidth+1)"),
          'Ingen vandret rulning')
    check(not pg.is_visible('#homeCustomers thead') and pg.is_visible('#homeCustomers .home-act-arr'), 'Listen: navn + ›, ingen tabeloverskrift')
    t = pg.inner_text('#homeCustomers tbody tr:first-child')
    check('Første udløb' in t and 'linje' in t and 'USD' in t and 'kr.' not in t, f'Linjen "Første udløb … · n linjer · værdi" – værdien i USD, ikke "kr." (#256) ({t!r})')
    h44 = pg.eval_on_selector_all('.home-act-chips .crm-chip, #homeCustomers .home-act-cust', 'x=>x.every(e=>e.getBoundingClientRect().height>=43.5)')
    check(h44, 'Klikflader mindst 44 px')
    check(not errs, f'Ingen JavaScript-fejl ({errs[:2]})')
    br.close()

print()
print('FEJL:' if fails else 'Alle tests bestået.', *fails, sep='\n  ')
sys.exit(1 if fails else 0)
