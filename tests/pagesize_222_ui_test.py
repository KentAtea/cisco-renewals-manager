"""#222 del 2 i brugerfladen: Linjer pr. side (100 · 500 · 1.000 · Alle) over og under listerne med sideskift.
Kontrollerer med 1.230 opdigtede linjer: standard 100 på alle lister (bjælke over og under, rigtige <select> med label),
"Viser a–b af N", Side x af y, Næste/Forrige med den valgte størrelse, synkrone valg (over = under), nyt valg går til side 1
og bevarer søgning, Alle henter i bidder à 1.000 mens man ruller ("Viser 1.000 af 1.230" → "Viser alle 1.230"), Forrige/Næste
skjult ved Alle, Stop og Hent flere, valget gemt pr. profil og liste (også efter genindlæsning; andre lister og andre profiler
urørte), "Markér alle" i Fornyelsesoverblikket rammer kun de viste linjer, PMC-arket og Subscriptions-arket, tastatur og 375 px.
Review AFL-224-2 (P2): ændres det filtrerede datasæt mellem to bidder ved Alle (ny CCW-R-import, der fjerner linjer og
tilføjer nye foran i sorteringen), hentes listen forfra, så ingen linje springes over eller står to gange (X-CRM-Rev).
Review AFL-224-5 (P2): ved Alle kasseres også et første (og eneste) svar, hvis X-CRM-Rev er 'x' eller mangler; listen hentes
igen inden for loftet på 3 genstarter i træk, og bliver det ved, stopper hentningen uden at vise svaret.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE … A/S; Anna = administrator, Bo = Renewal). Kør fra repo-roden: python tests/pagesize_222_ui_test.py"""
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
NL = 1230
INST = lambda n: str(7900000 + n)
L = {n: ('TESTKUNDE %03d PG A/S' % (n // 10), 20 + n % 300, 'Anna' if n % 2 else 'Bo') for n in range(NL)}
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
def svc_line(n, cust, days, serial=None, inst=None, contract=None):
    return {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': contract or '9%07d' % n, 'Status': 'ACTIVE', 'End Date': D(days).strftime('%d-%b-%Y'),
            'PAK/Serial Number': serial or 'FPGS%05d' % n, 'Instance Number': inst or INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
            'End Customer ID': '9%04d' % (n // 10), 'End Customer Name': cust, 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
svc = book('LineDetails', [svc_line(n, v[0], v[1]) for n, v in L.items()], HDR, 4)
def ccwr_import(data, name):
    a, pv = call('POST', '/api/ccwr/preview', raw=data, profile=ADMIN, headers={'X-Filename': name})
    b, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': name, 'force_category': 'service'}, ADMIN)
    return a, b
st1, st2 = ccwr_import(svc, 'svc.xlsx')
PH = list(qs.HEADERS.values()) + ['Kommentar', 'Status på kunden', 'Tilbuds nr.']
pmcx = book('Data', [{'TableName': 'Service', '[D Item Name]': 'C9300-24P', 'SerieNummer': 'FPGS%05d' % n, 'InstansId': INST(n), 'D Service Level': 'SNT',
                      '[D Item End Date]': xd(D(v[1])), 'Debitor Navn': v[0], 'Service Ansvarlig': v[2], 'KAM': '', 'Servicetilstand': 'Tilvalgt',
                      '[Adjusted Opportunity]': 100 + n, 'Status på kunden': '', 'Tilbuds nr.': ''} for n, v in L.items()], PH, 0)
st3, _ = call('POST', '/api/pmc/import', raw=pmcx, profile=ADMIN, headers={'X-Filename': 'PMC%20test.xlsx'})
SH = [c.value for c in openpyxl.load_workbook('testdata/synth_internt_subscriptions.xlsx').worksheets[0][1]]
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Subscription Details-Header'); ws.write_row(0, 0, SH)
for n in range(240):
    v = [''] * len(SH); v[0], v[1], v[2], v[3], v[4], v[12], v[13], v[17] = 'TESTKUNDE %03d PG A/S' % (n // 4), 'E3-N-AIR', 'SubPG%04d' % n, 'Anna', '', 'SubPG%04d' % n, 'ACTIVE', D(10 + n).strftime('%d %b %Y')
    ws.write_row(1 + n, 0, v)
wb.close()
st4, _ = call('POST', '/api/subscriptions/import', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'ark.xlsx'})
check({st1, st2, st3, st4} == {200}, f'CCW-R ({NL} servicelinjer), PMC-ark og teamets subscription-ark indlæst ({st1}/{st2}/{st3}/{st4})')
check(call('GET', '/api/me/pagesize', profile=ADMIN)[1].get('sizes') == {}, 'Intet gemt endnu: standard 100')
api = call('GET', '/api/ccwr?' + urllib.parse.urlencode({'category': 'service', 'offset': 0, 'limit': 500}), profile=ADMIN)[1]
api_bad = call('GET', '/api/ccwr?' + urllib.parse.urlencode({'category': 'service', 'offset': 0, 'limit': 5000}), profile=ADMIN)[1]
check(len(api['rows']) == 500 and api['total'] == NL and len(api_bad['rows']) == 50, f"Serveren: limit 500 giver 500; et ukendt antal giver den gamle side på 50 ({len(api['rows'])}/{len(api_bad['rows'])})")
def rev_of(path):
    req = urllib.request.Request(B + path, headers={'X-CRM-Token': TOKEN})
    with op.open(req, timeout=300) as r: return r.headers.get('X-CRM-Rev')
Q1000 = '/api/ccwr?' + urllib.parse.urlencode({'category': 'service', 'offset': 0, 'limit': 1000})
import time
def quiet(u):
    # Et POST-svar kan nå frem, før ruten har afsluttet sin gemning (svaret sendes inde i with-blokken). En hentning, der falder
    # sammen med gemningen, får da korrekt 'x'. Vent derfor på et roligt nummer (to ens svar uden 'x'), før der sammenlignes.
    for _ in range(40):
        a, b = rev_of(u), rev_of(u)
        if a == b and a not in (None, 'x'): return a
        time.sleep(0.25)
    return None
r1 = quiet(Q1000); r2 = rev_of(Q1000.replace('offset=0', 'offset=1000'))
call('POST', '/api/me/pagesize', {'list': 'qs', 'size': 500}, ADMIN); r3 = quiet(Q1000); call('POST', '/api/me/pagesize', {'list': 'qs', 'size': 100}, ADMIN)
check(r1 and r1 != 'x' and r1 == r2 and r3 not in (None, 'x', r1), f'Serveren: ændringsnummeret (X-CRM-Rev) er ens for to bidder uden ændring og skifter efter en gemt ændring ({r1}/{r2}/{r3})')
LISTS = {'Fornyelsesoverblik': '/api/renewal?limit=1000', 'PMC-ark': '/api/pmc?offset=0&limit=1000', 'Cisco Service': Q1000,
         'Subscriptions-overblik': '/api/subscriptions?window=all&offset=0&limit=1000', 'Subscriptions-ark': '/api/subscriptions/sheet?offset=0&limit=1000',
         'QS-listen': '/api/qs/lines?offset=0&limit=1000', 'EA-listen': '/api/ea2?offset=0&limit=1000'}
stable = {}
quiet(Q1000)   # gemningen fra kontrollen ovenfor er færdig
for nm, u in LISTS.items():
    rev_of(u)   # første kald må gerne bygge listen (fx overblikket efter import)
    stable[nm] = (rev_of(u), rev_of(u))
check(all(a == b and a not in (None, 'x') for a, b in stable.values()),
      f'Hentning af en liste ændrer ikke selv databasen – ændringsnummeret er stabilt på alle listernes ruter (de ni lister bruger disse) ({stable})')

with sync_playwright() as p:
    br = p.chromium.launch()
    ctx = crm_login.browser_context(br, viewport={'width': 1400, 'height': 900})
    ctx.add_init_script("if(!sessionStorage.getItem('t')){sessionStorage.setItem('t','1');localStorage.setItem('crm_show_collection_modules','1');localStorage.setItem('crm_me',%s)}" % json.dumps(ADMIN))
    pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    reqs = []; pg.on('request', lambda r: reqs.append(r.url) if '/api/ccwr?' in r.url else None)
    pg.goto(B + '/'); pg.wait_for_timeout(1000)
    def open_panel(href, ready):
        pg.click(f'a.nav-item[href="{href}"]'); pg.wait_for_function(ready, timeout=60000); pg.wait_for_timeout(400)
    def bar(lst):
        return pg.evaluate("""l=>{const t=document.querySelector('.crm-pagebar[data-pagebar="'+l+'"]');if(!t)return null;const s=[...document.querySelectorAll('select[data-pagesize="'+l+'"]')];
          const b=s[1]&&s[1].closest('.pmc-pager'),btn=b?[...b.querySelectorAll(':scope>div>button')]:[];const pgEl=b&&b.querySelector('.crm-pager-page');
          return {top:t.querySelector('.crm-pagebar-n').textContent,sel:s.map(x=>x.value),labels:s.map(x=>x.closest('label').querySelector('.crm-pager-l').textContent.trim()),opts:[...s[0].options].map(o=>o.textContent),
           page:pgEl&&!pgEl.hidden?pgEl.textContent:'',prevHidden:btn.length?btn[0].hidden:null,nextHidden:btn.length?btn[btn.length-1].hidden:null,
           stop:!t.querySelector('.crm-pagebar-stop').hidden,more:!t.querySelector('.crm-pagebar-more').hidden,above:t.compareDocumentPosition(b)&4?true:false}}""", lst)
    def pick(lst, where, v):
        pg.select_option(f'select[data-pagesize="{lst}"][data-where="{where}"]', v); pg.wait_for_timeout(300)
    SVC = '#ccwr_service_rows tr'
    svc_ready = "document.querySelectorAll('#ccwr_service_rows tr').length>1"
    wait_n = lambda sel, n: pg.wait_for_function(f"document.querySelectorAll({json.dumps(sel)}).length=={n}", timeout=60000)

    print('1) Cisco Service – standard 100, bjælke over og under:')
    open_panel('#ciscoServicePanel', svc_ready)
    b0 = bar('ccwr_service')
    check(b0 and b0['sel'] == ['100', '100'] and b0['opts'] == ['100', '500', '1.000', 'Alle'] and b0['labels'] == ['Linjer pr. side', 'Linjer pr. side'],
          f'To synkrone valg "Linjer pr. side" med 100 · 500 · 1.000 · Alle ({b0 and b0["sel"]}, {b0 and b0["opts"]})')
    wraps = pg.evaluate("[...document.querySelectorAll('.crm-pagebar')].map(t=>t.dataset.pagebar+':'+(()=>{let n=t.nextElementSibling;if(n&&n.classList.contains('cf-bar'))n=n.nextElementSibling;return n&&n.querySelector('table')?'tabel':n&&n.className})())")
    print('     bjælker over listerne:', wraps)
    check(all(w.endswith(':tabel') or w.startswith('ea:') for w in wraps), f'Bjælken over hver liste står lige over listens tabel (evt. med kolonnefiltrenes mærker imellem) ({wraps})')
    check(b0['top'] == 'Viser 1–100 af 1.230 linjer' and b0['page'] == 'Side 1 af 13' and pg.locator(SVC).count() == 100 and b0['above'],
          f"Viser 1–100 af 1.230 linjer · Side 1 af 13 · 100 rækker · bjælken står over listen ({b0['top']!r}, {b0['page']!r})")
    first = pg.inner_text(SVC + ':first-child')
    pg.click('#ccwr_service_next'); wait_n(SVC, 100); pg.wait_for_timeout(300)
    b1 = bar('ccwr_service')
    check(b1['top'] == 'Viser 101–200 af 1.230 linjer' and b1['page'] == 'Side 2 af 13' and pg.inner_text(SVC + ':first-child') != first, f'Næste: side 2 ({b1["top"]!r})')

    print('2) Nyt antal går til side 1 og bevarer søgningen – valgene er synkrone:')
    pick('ccwr_service', 'bottom', '500'); wait_n(SVC, 500)
    b2 = bar('ccwr_service')
    check(b2['sel'] == ['500', '500'] and b2['top'] == 'Viser 1–500 af 1.230 linjer' and b2['page'] == 'Side 1 af 3', f'500 valgt under listen: begge valg 500, side 1 af 3 ({b2["top"]!r})')
    check(pg.inner_text(SVC + ':first-child') == first, 'Første side igen (samme første linje)')
    sizes = call('GET', '/api/me/pagesize', profile=ADMIN)[1]['sizes']
    check(sizes == {'ccwr_service': 500}, f'Valget er gemt på profilen for netop denne liste ({sizes})')
    pg.fill('#ccwr_service_q', 'TESTKUNDE 01'); pg.wait_for_timeout(1200)
    n_q = pg.locator(SVC).count()
    pick('ccwr_service', 'top', '100'); pg.wait_for_timeout(1200)
    check(pg.input_value('#ccwr_service_q') == 'TESTKUNDE 01' and bar('ccwr_service')['top'].endswith('af %s linjer' % n_q) and bar('ccwr_service')['sel'] == ['100', '100'],
          f'Valg over listen: søgningen bevares ({bar("ccwr_service")["top"]!r})')
    pg.fill('#ccwr_service_q', ''); pg.wait_for_timeout(1200)

    print('3) Alle – bidder à 1.000, mens man ruller:')
    reqs.clear()
    pick('ccwr_service', 'top', 'all'); wait_n(SVC, 1000); pg.wait_for_timeout(300)
    b3 = bar('ccwr_service')
    check(b3['top'].startswith('Viser 1.000 af 1.230 linjer') and b3['prevHidden'] and b3['nextHidden'] and b3['page'] == '' and b3['sel'] == ['all', 'all'],
          f'Første bid: "Viser 1.000 af 1.230 linjer", Forrige/Næste og sidetal skjult ({b3["top"]!r})')
    check(any('limit=1000' in u and 'offset=0' in u for u in reqs), 'Første bid hentes med limit=1000')
    pg.eval_on_selector('#ccwr_service_next', 'e=>{const b=e.closest(".pmc-pager"),w=b.previousElementSibling;b.scrollIntoView();w.scrollTop=w.scrollHeight}'); wait_n(SVC, NL); pg.wait_for_timeout(400)
    b4 = bar('ccwr_service')
    check(b4['top'] == 'Viser alle 1.230 linjer' and not b4['stop'] and not b4['more'], f'Rul til bunden: resten hentes – "Viser alle 1.230 linjer" ({b4["top"]!r})')
    check(any('offset=1000' in u and 'limit=1000' in u for u in reqs), 'Næste bid hentes fra linje 1.000')
    rows_txt = pg.eval_on_selector_all(SVC, 'x=>x.map(r=>r.textContent)')
    check(len(set(rows_txt)) == NL, f'Ingen dobbelte linjer ({len(set(rows_txt))})')

    print('4) Stop og Hent flere:')
    pg.evaluate('window.scrollTo(0,0)')
    pick('ccwr_service', 'top', '500'); wait_n(SVC, 500); pick('ccwr_service', 'top', 'all'); wait_n(SVC, 1000)
    check(bar('ccwr_service')['stop'], 'Stop vises, mens der er flere at hente')
    pg.click('.crm-pagebar[data-pagebar="ccwr_service"] .crm-pagebar-stop')
    check(bar('ccwr_service')['more'] and pg.evaluate("document.activeElement.classList.contains('crm-pagebar-more')"), 'Stop: Hent flere vises og får fokus')
    pg.eval_on_selector('#ccwr_service_next', 'e=>{const b=e.closest(".pmc-pager"),w=b.previousElementSibling;b.scrollIntoView();w.scrollTop=w.scrollHeight}'); pg.wait_for_timeout(1500)
    check(pg.locator(SVC).count() == 1000, 'Efter Stop hentes der ikke flere ved rulning')
    pg.click('.crm-pagebar[data-pagebar="ccwr_service"] .crm-pagebar-more'); wait_n(SVC, NL)
    check(bar('ccwr_service')['top'] == 'Viser alle 1.230 linjer', 'Hent flere henter resten')

    print('4b) Alle – datasættet ændres mellem to bidder (review AFL-224-2):')
    SER = re.compile(r'FPG[SN]\d{5}')
    shown = lambda: [(SER.search(t) or [None])[0] for t in pg.eval_on_selector_all(SVC, 'x=>x.map(r=>r.textContent)')]
    def api_all():
        out, off = [], 0
        while True:
            d = call('GET', '/api/ccwr?' + urllib.parse.urlencode({'category': 'service', 'offset': off, 'limit': 1000}), profile=ADMIN)[1]
            out += d['rows']; off += 1000
            if off >= d['total']: return out, d['total']
    key = lambda r: (SER.search(json.dumps(r)) or [None])[0]
    pg.evaluate('window.scrollTo(0,0)')
    pick('ccwr_service', 'top', '500'); wait_n(SVC, 500); pick('ccwr_service', 'top', 'all'); wait_n(SVC, 1000)
    pg.click('.crm-pagebar[data-pagebar="ccwr_service"] .crm-pagebar-stop')
    before = shown()
    # Ny import: 10 af de viste linjer forsvinder, og 30 nye linjer med tidligere slutdato kommer FORAN i sorteringen (netto +20)
    gone = set(range(0, 200, 20))
    NEW = 30
    changed = [svc_line(n, v[0], v[1]) for n, v in L.items() if n not in gone] + \
              [svc_line(5000 + k, 'TESTKUNDE NY %02d PG A/S' % k, 3, serial='FPGN%05d' % k, inst=str(7950000 + k), contract='8%07d' % k) for k in range(NEW)]
    c1, c2 = ccwr_import(book('LineDetails', changed, HDR, 4), 'svc2.xlsx')
    full, tot2 = api_all()
    exp = [key(r) for r in full]
    naive = before + [key(r) for r in call('GET', '/api/ccwr?' + urllib.parse.urlencode({'category': 'service', 'offset': 1000, 'limit': 1000}), profile=ADMIN)[1]['rows']]
    check((c1, c2) == (200, 200) and tot2 == NL - len(gone) + NEW and len(set(exp)) == tot2,
          f'Ændret datasæt indlæst mellem bidderne: {tot2} linjer ({c1}/{c2})')
    check(len(naive) != len(set(naive)) or set(naive) != set(exp),
          f'Uden beskyttelse ville offset-hentningen give dobbelte/manglende linjer ({len(naive) - len(set(naive))} dobbelte, {len(set(exp) - set(naive))} mangler)')
    reqs.clear()
    pg.click('.crm-pagebar[data-pagebar="ccwr_service"] .crm-pagebar-more')
    pg.wait_for_function("document.querySelectorAll(%s).length>=1000" % json.dumps(SVC), timeout=60000); pg.wait_for_timeout(800)
    pg.eval_on_selector('#ccwr_service_next', 'e=>{const b=e.closest(".pmc-pager"),w=b.previousElementSibling;b.scrollIntoView();w.scrollTop=w.scrollHeight}')
    wait_n(SVC, tot2); pg.wait_for_timeout(600)
    got = shown()
    check(any('offset=0' in u and 'limit=1000' in u for u in reqs), 'Ændringen opdages, og listen hentes forfra fra første bid')
    check(len(got) == tot2 and len(set(got)) == tot2, f'Ingen dobbelte linjer efter ændringen ({len(got)} rækker, {len(set(got))} forskellige)')
    check(set(got) == set(exp) and got == exp, f'Ingen linjer sprunget over: præcis serverens {tot2} linjer i samme rækkefølge ({len(set(exp) - set(got))} mangler)')
    check(not any(k in got for k in ('FPGS%05d' % n for n in gone)) and all('FPGN%05d' % k in got for k in range(NEW)), 'Fjernede linjer er væk, og de nye linjer står i listen')
    check(bar('ccwr_service')['top'] == 'Viser alle %s linjer' % f'{tot2:,}'.replace(',', '.'), f"Tælleren: {bar('ccwr_service')['top']!r}")
    r1, r2 = ccwr_import(svc, 'svc.xlsx')
    check((r1, r2) == (200, 200) and api_all()[1] == NL, f'De oprindelige {NL} linjer er indlæst igen til resten af testen')

    print('5) Gemt pr. liste – også efter genindlæsning:')
    pg.reload(); pg.wait_for_timeout(1000); open_panel('#ciscoServicePanel', svc_ready); pg.wait_for_timeout(800)
    check(bar('ccwr_service')['sel'] == ['all', 'all'] and pg.locator(SVC).count() >= 1000, f'Cisco Service åbner med Alle ({bar("ccwr_service")["sel"]})')
    check(call('GET', '/api/me/pagesize', profile=REN)[1]['sizes'] == {}, 'Bo har ikke fået Annas valg')

    print('5b) Alle – et enkelt sidesvar med X-CRM-Rev = x eller uden headeren kasseres (review AFL-224-5):')
    QS_ = 'TESTKUNDE 01'
    hits = {'n': 0}
    def tamper(mode, times):
        def h(route):
            u = route.request.url
            if 'q=TESTKUNDE' not in u:
                route.continue_(); return
            hits['n'] += 1
            resp = route.fetch()
            hd = {k: v for k, v in resp.headers.items() if k.lower() != 'x-crm-rev'}
            if hits['n'] > times: hd['X-CRM-Rev'] = resp.headers.get('x-crm-rev', '')
            elif mode == 'x': hd['X-CRM-Rev'] = 'x'
            route.fulfill(response=resp, headers=hd)
        return h
    def run(mode, times):
        hits['n'] = 0
        h = tamper(mode, times); pg.route('**/api/ccwr?*', h)
        pg.fill('#ccwr_service_q', QS_); pg.wait_for_timeout(2500)
        return h
    check(bar('ccwr_service')['sel'] == ['all', 'all'], 'Cisco Service står på Alle')
    for mode, label in (('x', 'X-CRM-Rev = x'), ('none', 'uden X-CRM-Rev')):
        h = run(mode, 1)
        wait_n(SVC, 100); pg.wait_for_timeout(400)
        got = shown()
        check(hits['n'] == 2 and len(got) == 100 and len(set(got)) == 100 and bar('ccwr_service')['top'] == 'Viser alle 100 linjer',
              f"Ét sidesvar {label}: kasseret og hentet igen – {hits['n']} kald, {len(got)} linjer, {bar('ccwr_service')['top']!r}")
        pg.unroute('**/api/ccwr?*', h)
        pg.fill('#ccwr_service_q', ''); pg.wait_for_function("document.querySelectorAll(%s).length>=1000" % json.dumps(SVC), timeout=60000); pg.wait_for_timeout(500)
    h = run('x', 99)
    pg.wait_for_function("(document.querySelector('.crm-pagebar[data-pagebar=\"ccwr_service\"] .crm-pagebar-n').textContent||'').includes('ændret under hentningen')", timeout=60000)
    pg.wait_for_timeout(1500)
    b5 = bar('ccwr_service')
    check(hits['n'] == 4 and not SER.search(' '.join(pg.eval_on_selector_all(SVC, 'x=>x.map(r=>r.textContent)'))) and b5['more'] and not b5['stop'],
          f"Bliver ved med x: stop efter 1 + 3 genstarter ({hits['n']} kald), intet af svaret vises, Hent flere vises ({b5['top']!r})")
    pg.unroute('**/api/ccwr?*', h)
    pg.click('.crm-pagebar[data-pagebar="ccwr_service"] .crm-pagebar-more'); wait_n(SVC, 100); pg.wait_for_timeout(400)
    check(len(set(shown())) == 100 and bar('ccwr_service')['top'] == 'Viser alle 100 linjer', f"Hent flere henter forfra, når svaret er gyldigt ({bar('ccwr_service')['top']!r})")
    pg.fill('#ccwr_service_q', ''); pg.wait_for_timeout(1500)

    print('6) Fornyelsesoverblikket – Markér alle rammer kun de viste linjer:')
    open_panel('#renewalPanel', "document.querySelectorAll('#rnRows tr [data-sel]').length>1")
    RN = '#rnRows tr:has([data-sel])'
    br_ = bar('renewal')
    check(br_['sel'] == ['100', '100'] and pg.locator(RN).count() == 100, f'Anden liste: stadig standard 100 ({br_["sel"]}, {pg.locator(RN).count()})')
    tot = int(re.search(r'af ([\d.]+) linjer', br_['top']).group(1).replace('.', ''))
    pick('renewal', 'top', '500'); wait_n(RN, min(500, tot))
    pg.check('#rnAllPage'); pg.wait_for_timeout(300)
    sel_txt = pg.inner_text('#rnSel')
    check(sel_txt.startswith('%s af' % '500') and pg.locator('#rnRows [data-sel]:checked').count() == 500, f'Markér alle: kun de 500 viste ({sel_txt!r})')
    pg.uncheck('#rnAllPage'); pg.wait_for_timeout(200)
    check(bar('renewal')['top'] == 'Viser 1–500 af %s linjer' % f'{tot:,}'.replace(',', '.'), f'Fornyelsesoverblikket: {bar("renewal")["top"]!r}')

    print('7) PMC-arket og Subscriptions-arket:')
    open_panel('#pmcPanel', "document.querySelectorAll('#pmcRows tr[data-customer]').length>1")
    PM = '#pmcRows tr[data-customer]'
    check(bar('pmc')['sel'] == ['100', '100'] and pg.locator(PM).count() == 100 and bar('pmc')['top'] == 'Viser 1–100 af 1.230 linjer', f'PMC-arket: 100 ({bar("pmc")["top"]!r})')
    pick('pmc', 'bottom', '1000'); wait_n(PM, 1000)
    pg.click('#pmcNext'); wait_n(PM, 230)
    check(bar('pmc')['top'] == 'Viser 1.001–1.230 af 1.230 linjer' and bar('pmc')['page'] == 'Side 2 af 2', f'PMC-arket 1.000: side 2 med 230 ({bar("pmc")["top"]!r})')
    open_panel('#subSheetPanel', "document.querySelectorAll('#ssRows tr').length>1")
    check(bar('subsheet')['sel'] == ['100', '100'] and pg.locator('#ssRows tr').count() == 100 and bar('subsheet')['top'] == 'Viser 1–100 af 240 rækker',
          f'Subscriptions-arket: 100 af 240 rækker ({bar("subsheet")["top"]!r})')
    pick('subsheet', 'top', 'all'); wait_n('#ssRows tr', 240)
    check(bar('subsheet')['top'] == 'Viser alle 240 rækker' and bar('subsheet')['prevHidden'], 'Alle: 240 rækker på én side')

    print('7b) Subscriptions-overblikket, QS-listen og EA-listen:')
    open_panel('#subPanel', "document.querySelectorAll('#subRows tr[data-sid]').length>0")
    SB = '#subRows tr[data-sid]'
    m = re.search(r'Viser 1–([\d.]+) af ([\d.]+) aftaler', bar('subs')['top'] or '')
    tot_s = int(m.group(2).replace('.', '')) if m else -1
    check(m and bar('subs')['sel'] == ['100', '100'] and pg.locator(SB).count() == min(100, tot_s) and int(m.group(1)) == min(100, tot_s),
          f"Subscriptions-overblikket: standard 100 aftaler ({bar('subs')['top']!r}, {pg.locator(SB).count()})")
    pick('subs', 'bottom', 'all'); wait_n(SB, tot_s)
    check(bar('subs')['top'] == 'Viser alle %d aftaler' % tot_s and bar('subs')['sel'] == ['all', 'all'], f"Alle: {bar('subs')['top']!r}")
    open_panel('#qsPanel', "!!document.querySelector('.crm-pagebar[data-pagebar=\"qs\"]')")
    check(bar('qs')['sel'] == ['100', '100'], 'QS-listen har bjælken med standard 100')
    open_panel('#eaPanel', "!!document.querySelector('.crm-pagebar[data-pagebar=\"ea\"]')")
    pg.wait_for_timeout(1500)
    check(bar('ea')['sel'] == ['100', '100'] and (bar('ea')['top'].startswith('Viser') or bar('ea')['top'] == ''), f"EA-listen har bjælken med standard 100 ({bar('ea')['top']!r})")
    sizes = call('GET', '/api/me/pagesize', profile=ADMIN)[1]['sizes']
    check(sizes == {'ccwr_service': 'all', 'renewal': 500, 'pmc': 1000, 'subsheet': 'all', 'subs': 'all'}, f'Hver liste har sit eget gemte valg ({sizes})')

    print('8) Tastatur og 375 px:')
    open_panel('#ciscoServicePanel', svc_ready)
    pick('ccwr_service', 'top', '100'); wait_n(SVC, 100)
    pg.focus('select[data-pagesize="ccwr_service"][data-where="top"]')
    check(pg.evaluate("document.activeElement.matches('select[data-pagesize]')"), 'Valget kan nås med tastaturet (fokus)')
    name = pg.evaluate("(()=>{const s=document.querySelector('select[data-pagesize=\"ccwr_service\"][data-where=\"top\"]');const l=document.getElementById(s.getAttribute('aria-labelledby'));return l?l.textContent.trim():''})()")
    check(name == 'Linjer pr. side', f'Valget har label "Linjer pr. side" ({name!r})')
    pg.set_viewport_size({'width': 375, 'height': 800}); pg.wait_for_timeout(600)
    check(pg.evaluate('document.documentElement.scrollWidth<=window.innerWidth+1'), 'Ingen vandret rulning på siden ved 375 px')
    hs = pg.evaluate("""[...document.querySelectorAll('select[data-pagesize="ccwr_service"]'),document.getElementById('ccwr_service_prev'),document.getElementById('ccwr_service_next')].map(e=>Math.round(e.getBoundingClientRect().height))""")
    check(all(h >= 44 for h in hs), f'Valg og knapper mindst 44 px ({hs})')
    tb = pg.evaluate("""(()=>{const t=document.querySelector('.crm-pagebar[data-pagebar="ccwr_service"]');const r=t.getBoundingClientRect();return [r.right<=innerWidth+1, getComputedStyle(t.querySelector('.crm-pager-l')).position]})()""")
    check(tb[0] and tb[1] == 'absolute', f'Over listen: kun antal og valg (label skjult visuelt, men læses op) ({tb})')
    check(not errs, f'Ingen JavaScript-fejl ({errs[:2]})')
    br.close()

print()
print('FEJL:' if fails else 'Alle tests bestået.', *fails, sep='\n  ')
sys.exit(1 if fails else 0)
