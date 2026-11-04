"""#222 del 1 (A + C) i brugerfladen: "Kunder at tage fat i · Fornyelser" viser højst 12 kunder; Vis alle kunder (nederst til
højre, kun ved flere end 12) folder samme kasse ud på siden med alle kunder i listens afgrænsning, og Fold sammen giver 12
igen. "Viser x af y kunder", aria-expanded, fokus på knappen, ingen nye datakald, gentagen udfoldning, statusvalg i udfoldet
visning, kundeklik fra den udfoldede del (samme antal i overblikket), Mine tal / Teamets tal, præcis 12 / færre / ingen,
tastatur og 375 px. Prognosen starter på Antal linjer (aria-pressed, aksen i linjer), og Værdi kan vælges manuelt.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE … A/S; Anna = administrator, Bo = Renewal). Kør fra repo-roden: python tests/home_222_del1_ui_test.py"""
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
INST = lambda n: str(782200 + n)
# 15 kunder med én åben linje hver (Anna 13, Bo 2) + én Booket-linje og én linje efter 90 dage (tæller ikke)
L = {n: ('TESTKUNDE %02d UI222 A/S' % n, n * 5 - 8, 'Bo' if n in (3, 9) else 'Anna', 'Afventer kunden' if n % 3 == 0 else '', '') for n in range(1, 16)}
L[16] = ('TESTKUNDE BOOKET UI222 A/S', 10, 'Anna', 'Booket', '')
L[17] = ('TESTKUNDE SENT UI222 A/S', 95, 'Anna', '', '')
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
svc = book('LineDetails', [{'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '7%07d' % (2200 + n), 'Status': 'ACTIVE', 'End Date': D(v[1]).strftime('%d-%b-%Y'),
                            'PAK/Serial Number': 'FOCV%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
                            'End Customer ID': '82%02d' % n, 'End Customer Name': v[0], 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'} for n, v in L.items()], HDR, 4)
st1, pv = call('POST', '/api/ccwr/preview', raw=svc, profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
st2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'}, ADMIN)
PH = list(qs.HEADERS.values()) + ['Kommentar', 'Status på kunden', 'Tilbuds nr.']
pmcx = book('Data', [{'TableName': 'Service', '[D Item Name]': 'C9300-24P', 'SerieNummer': 'FOCV%04d' % n, 'InstansId': INST(n), 'D Service Level': 'SNT',
                      '[D Item End Date]': xd(D(v[1])), 'Debitor Navn': v[0], 'Service Ansvarlig': v[2], 'KAM': '', 'Servicetilstand': 'Tilvalgt',
                      '[Adjusted Opportunity]': 1000 * n, 'Status på kunden': v[3], 'Tilbuds nr.': v[4]} for n, v in L.items()], PH, 0)
st3, _ = call('POST', '/api/pmc/import', raw=pmcx, profile=ADMIN, headers={'X-Filename': 'PMC%20test.xlsx'})
check({st1, st2, st3} == {200}, f'CCW-R og PMC-ark indlæst ({st1}/{st2}/{st3})')
home = lambda me: call('GET', '/api/home?' + urllib.parse.urlencode({'me': me, 'focus': ''}), profile=ADMIN)[1]
H_TEAM, H_ME = home(''), home(ADMIN)
# Review AFL-223-2: alle kunder sendes én gang i kompakt form (act.renewal.all); den fulde liste for et statusvalg regnes som
# på siden (samme sortering som home._act: udløbne først, tidligste dato, højeste værdi, så grundlagets rækkefølge)
def allnames(h, pick):
    A = h['act']['renewal']; ix = {f: i for i, f in enumerate(A['all']['fields'])}; cats = {'both': ('none', 'in_progress')}.get(pick, (pick,))
    out = []
    for r in A['all']['rows']:
        n = sum(r[ix[c]] for c in cats)
        if n:
            out.append((-(sum(r[ix['overdue_' + c]] for c in cats) > 0), min(r[ix['first_' + c]] for c in cats if r[ix[c]]),
                        -(r[ix['value_both']] if len(cats) > 1 else r[ix['value_' + cats[0]]]), min(r[ix['pos_' + c]] for c in cats if r[ix[c]]), r[ix['customer']]))
    return [x[-1] for x in sorted(out)]
top = lambda h, pick: [g['customer'] for g in h['act']['renewal'][pick]['customers']]
R = H_TEAM['act']['renewal']['both']
check(R['total'] == 15 and len(R['customers']) == 12 and 'rest' not in R and len(H_TEAM['act']['renewal']['all']['rows']) == 15
      and allnames(H_TEAM, 'both')[:12] == [g['customer'] for g in R['customers']] and 'TESTKUNDE BOOKET UI222 A/S' not in allnames(H_TEAM, 'both')
      and 'TESTKUNDE SENT UI222 A/S' not in allnames(H_TEAM, 'both'), f"/api/home: 15 kunder én gang i kompakt form; top 12 som før; Booket og dag 95 er ikke med ({R['total']})")
check('all' not in H_TEAM['act']['subs'] and 'rest' not in H_TEAM['act']['subs']['both'], 'Subscriptions-kassen sender ingen ekstra kunder (uændret)')

with sync_playwright() as p:
    br = p.chromium.launch()
    ctx = crm_login.browser_context(br, viewport={'width': 1400, 'height': 900})
    ctx.add_init_script("if(!sessionStorage.getItem('t')){sessionStorage.setItem('t','1');localStorage.setItem('crm_show_collection_modules','1');localStorage.setItem('crm_me',%s);localStorage.setItem('crm_home_scope','team')}" % json.dumps(ADMIN))
    pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    calls = []; pg.on('request', lambda r: calls.append(r.url) if '/api/home?' in r.url else None)
    def go_home():
        pg.click('a.nav-item[href="#homePanel"]'); pg.wait_for_function("document.querySelectorAll('#homeKpis [data-go]').length==4", timeout=30000); pg.wait_for_timeout(500)
    pg.goto(B + '/#homePanel'); pg.wait_for_timeout(800); go_home()
    rows = lambda: pg.eval_on_selector_all('#homeCustomers tbody tr', 'x=>x.map(r=>r.querySelector("[data-act-kind]").dataset.customer)')
    chip = lambda k: f'[data-act-box="renewal"] [data-act-pick="{k}"]'
    MORE = '#homeActRMore'
    state = lambda: (pg.is_visible(MORE), pg.get_attribute(MORE, 'aria-expanded'), pg.inner_text(MORE).replace('\n', ' ').strip())

    print('1) Kompakt visning (standard):')
    check(rows() == top(H_TEAM, 'both') and len(rows()) == 12, f'Højst 12 kunder, samme rækkefølge som før ({len(rows())})')
    check(state() == (True, 'false', 'Vis alle kunder ▾') and pg.get_attribute(MORE, 'aria-controls') == 'homeCustomers', f'Knappen Vis alle kunder ({state()})')
    check(pg.inner_text('#homeActRFoot').startswith('Viser 12 af 15 kunder'), f"Viser 12 af 15 kunder ({pg.inner_text('#homeActRFoot')!r})")
    mb, cb = [pg.eval_on_selector(s, 'e=>{const r=e.getBoundingClientRect();return [r.right,r.bottom]}') for s in (MORE, '#homeActR')]
    lb = pg.eval_on_selector('#homeCustomers', 'e=>e.getBoundingClientRect().bottom')
    check(cb[0] - mb[0] < 30 and mb[1] > lb, f'Knappen står nederst til højre i kassen ({mb}, {cb})')
    check(not pg.locator('#homeActS .home-act-more').count(), 'Ingen knap i Subscriptions-kassen')

    print('2) Fold ud og sammen – ingen nye datakald:')
    n0 = len(calls)
    pg.click(MORE)
    check(rows() == allnames(H_TEAM, 'both') and len(rows()) == 15, f'Alle 15 kunder i samme rækkefølge ({len(rows())})')
    check(state() == (True, 'true', 'Fold sammen ▴') and pg.evaluate("document.activeElement.id") == 'homeActRMore', f'Fold sammen, aria-expanded=true, fokus på knappen ({state()})')
    check(pg.inner_text('#homeActRFoot').startswith('Viser 15 af 15 kunder'), 'Viser 15 af 15 kunder')
    check(pg.locator('dialog[open], .crm-modal:visible').count() == 0 and pg.is_visible('#homeActR'), 'Ingen dialog – kassen foldes ud på siden')
    pg.click(MORE)
    check(rows() == top(H_TEAM, 'both') and state()[1:] == ('false', 'Vis alle kunder ▾') and pg.inner_text('#homeActRFoot').startswith('Viser 12 af 15'), 'Fold sammen: 12 igen')
    for i in range(3): pg.click(MORE)
    check(len(rows()) == 15 and state()[1] == 'true', 'Gentagen udfoldning og sammenfoldning')
    check(len(calls) == n0, f'Ingen nye datakald ({len(calls) - n0})')

    print('3) Statusvalg i udfoldet visning:')
    pg.click(chip('none'))
    check(rows() == allnames(H_TEAM, 'in_progress') and not pg.is_visible(MORE), f'Kun I gang ({len(rows())} kunder ≤ 12): alle vises, ingen knap')
    pg.click(chip('none')); pg.click(chip('in_progress'))
    check(rows() == allnames(H_TEAM, 'none') and pg.inner_text('#homeActRFoot').startswith('Viser %d af %d' % (len(allnames(H_TEAM, 'none')), H_TEAM['act']['renewal']['none']['total'])),
          f"Kun Ikke behandlet: alle {len(allnames(H_TEAM, 'none'))} (udfoldet bevares)")
    pg.click(chip('none'))
    check(pg.locator('#homeCustomers .crm-note').count() == 1 and not pg.is_visible(MORE), 'Ingen status valgt: opfordring, ingen knap')
    pg.click(chip('none')); pg.click(chip('in_progress'))
    check(rows() == allnames(H_TEAM, 'both') and state()[1] == 'true', 'Begge igen: stadig udfoldet med alle 15')
    check(len(calls) == n0, 'Stadig ingen nye datakald')

    print('4) Kundeklik fra den udfoldede del:')
    last = allnames(H_TEAM, 'both')[-1]
    pg.click(f'#homeCustomers [data-act-kind][data-customer="{last}"]'); pg.wait_for_timeout(2000)
    cnt = pg.inner_text('#rnShowing')   # #241: "kun <navn> · fra Min uge" står i antal-linjen
    check(pg.evaluate('document.body.dataset.view') == 'renewal' and last in cnt and re.search(r'\b1 linjer', cnt), f'Kunde nr. 15 åbner overblikket med samme afgrænsning ({cnt!r})')
    go_home()

    print('5) Tastatur og Mine tal / Teamets tal:')
    pg.focus(MORE); pg.keyboard.press('Enter')
    check(state()[1] == 'false' and len(rows()) == 12, 'Enter folder sammen')
    pg.keyboard.press('Space')
    check(state()[1] == 'true' and len(rows()) == 15, 'Mellemrum folder ud')
    pg.click('#homeTabs [data-tab=me]'); pg.wait_for_timeout(1500)
    check(rows() == allnames(H_ME, 'both') and len(rows()) == 13 and not {'TESTKUNDE 03 UI222 A/S', 'TESTKUNDE 09 UI222 A/S'} & set(rows())
          and pg.inner_text('#homeActRFoot').startswith('Viser 13 af 13'), f'Mine tal: Annas 13 kunder, Bos er ikke med ({len(rows())})')
    pg.click(MORE)
    check(len(rows()) == 12 and pg.inner_text('#homeActRFoot').startswith('Viser 12 af 13'), 'Mine tal: Fold sammen giver 12 af 13')
    pg.click('#homeTabs [data-tab=team]'); pg.wait_for_timeout(1500)

    print('6) Præcis 12, færre og ingen kunder:')
    def patched(mod):
        def h(route):
            r = route.fetch(); d = r.json(); mod(d); route.fulfill(response=r, body=json.dumps(d))
        return h
    def cut(n):
        def m(d):
            for k in ('none', 'in_progress', 'both'):
                X = d['act']['renewal'][k]; X.update(customers=X['customers'][:n], total=min(n, X['total']))
            A = d['act']['renewal']; A['all']['rows'] = A['all']['rows'][:n]
        return m
    for n in (12, 5, 0):
        pg.route('**/api/home?*', patched(cut(n))); pg.click('#homeRefresh'); pg.wait_for_timeout(1500)
        check(len(rows()) == n and not pg.is_visible(MORE) and pg.inner_text('#homeActRFoot').startswith('Viser %d af %d' % (n, n)), f'{n} kunder: alle vises, ingen knap')
        pg.unroute('**/api/home?*')
    pg.click('#homeRefresh'); pg.wait_for_timeout(1500)

    print('7) Prognosen starter på Antal linjer (del C):')
    pg.reload(); pg.wait_for_timeout(800); go_home()
    seg = pg.eval_on_selector_all('#homeForecastCard .home-seg button', 'x=>x.map(e=>e.textContent+"|"+e.getAttribute("aria-pressed"))')
    check(seg == ['Værdi|false', 'Antal linjer|true'], f'Antal linjer er valgt som standard ({seg})')
    ax = lambda: pg.eval_on_selector_all('#homeChart .grid text', 'x=>x.map(e=>e.textContent)')
    a0 = ax()
    check(a0 and all(re.fullmatch(r'[\d.]+', t) for t in a0) and int(a0[-1].replace('.', '')) < 100, f'Aksen viser antal linjer ({a0})')
    pg.click('#homeForecastCard .home-seg [data-mode=value]')
    a1 = ax()
    check(pg.get_attribute('#homeForecastCard [data-mode=value]', 'aria-pressed') == 'true' and a1 != a0 and any('t.' in t for t in a1), f'Værdi kan vælges manuelt ({a1})')
    pg.click('#homeForecastCard .home-seg [data-mode=count]')
    check(ax() == a0 and pg.get_attribute('#homeForecastCard [data-mode=count]', 'aria-pressed') == 'true', 'Tilbage til Antal linjer')

    print('8) 375 px:')
    pg.set_viewport_size({'width': 375, 'height': 800}); pg.wait_for_timeout(600)
    if state()[1] != 'true': pg.click(MORE)
    check(pg.evaluate('document.documentElement.scrollWidth<=window.innerWidth') and pg.evaluate("[...document.querySelectorAll('.home-act')].every(e=>e.scrollWidth<=e.clientWidth+1)"),
          'Ingen vandret rulning (udfoldet)')
    h = pg.eval_on_selector(MORE, 'e=>{const r=e.getBoundingClientRect();return [r.height,r.width]}')
    check(h[0] >= 43.5 and len(rows()) == 15, f'Knappen mindst 44 px høj, alle 15 vises ({h})')
    pg.click(MORE)
    check(len(rows()) == 12 and pg.evaluate("(()=>{const r=document.getElementById('homeActRMore').getBoundingClientRect();return r.top>=0&&r.bottom<=innerHeight})()"),
          'Fold sammen: 12 igen, knappen er stadig i synsfeltet')
    check(not errs, f'Ingen JavaScript-fejl ({errs[:2]})')
    br.close()

print()
print('FEJL:' if fails else 'Alle tests bestået.', *fails, sep='\n  ')
sys.exit(1 if fails else 0)
