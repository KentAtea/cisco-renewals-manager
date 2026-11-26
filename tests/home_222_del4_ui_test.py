"""#222 del 4 i brugerfladen: kortene Kvartalets fremdrift, Hvad mangler jeg? og Mine største åbne kunder på Min uge.
Kontrollerer med opdigtede linjer: kort 1 = Status i kvartalet (samme procent og antal), kort 2's intervaller og kort 3's top 5 =
/api/home, tryk på et tal åbner listen med præcis de linjer, tallet bygger på (antal i listen = tallet), "‹ Tilbage til Min uge"
giver fokus tilbage på tallet, landingen fra tillæg 1 B (mærket "Fra Min uge: <kort> · <udsnit> ✕" og knapperne Alle · Booket ·
Åbne · Fravalgt med samme antal som listen, fokus og ✕ – review AFL-226-2), landing på teamets tal, mens overblikket står på
Min arbejdsliste, og at et menupunkt rydder Min uge-afgrænsningen i Fornyelsesoverblikket og Subscriptions (review AFL-226-4), kilde-skifteren Fornyelser | Subscriptions og tomme tilstande, standardplaceringen i Tilpas siden,
tastatur og 375 px. Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE … A/S; Anna = administrator). Kør fra repo-roden: python tests/home_222_del4_ui_test.py"""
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
INST = lambda n: str(7224000 + n)
# (kunde, udløb om dage, Status på kunden[, ansvarlig]) – Annas, undtagen to af Bos (kun i teamets tal)
PLAN = [('TESTKUNDE X A/S', -10, ''), ('TESTKUNDE X A/S', 5, ''), ('TESTKUNDE X A/S', 12, 'Afventer kunden'), ('TESTKUNDE X A/S', 45, ''),
        ('TESTKUNDE Y A/S', -3, 'Afventer kunden'), ('TESTKUNDE Y A/S', 20, ''), ('TESTKUNDE Y A/S', 60, ''),
        ('TESTKUNDE Z A/S', 8, ''), ('TESTKUNDE Z A/S', 70, 'Afventer kunden'),
        ('TESTKUNDE W A/S', 25, ''), ('TESTKUNDE V A/S', 35, ''), ('TESTKUNDE U A/S', 50, ''),
        ('TESTKUNDE BOOKET A/S', 15, 'Booket'), ('TESTKUNDE FRAVALGT A/S', 18, 'Kunden har fravalgt'), ('TESTKUNDE SENT A/S', 120, ''),
        ('TESTKUNDE BO A/S', 6, '', 'Bo'), ('TESTKUNDE BO A/S', 22, '', 'Bo')]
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
svc = book('LineDetails', [{'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '94%06d' % n, 'Status': 'ACTIVE', 'End Date': D(dd).strftime('%d-%b-%Y'),
                            'PAK/Serial Number': 'FKRT%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
                            'End Customer ID': '94%03d' % n, 'End Customer Name': cu, 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'} for n, (cu, dd, *_x) in enumerate(PLAN)], HDR, 4)
st1, pv = call('POST', '/api/ccwr/preview', raw=svc, profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
st2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'}, ADMIN)
PH = list(qs.HEADERS.values()) + ['Kommentar', 'Status på kunden', 'Tilbuds nr.']
pmcx = book('Data', [{'TableName': 'Service', '[D Item Name]': 'C9300-24P', 'SerieNummer': 'FKRT%04d' % n, 'InstansId': INST(n), 'D Service Level': 'SNT',
                      '[D Item End Date]': xd(D(dd)), 'Debitor Navn': cu, 'Service Ansvarlig': (x or ['Anna'])[0], 'KAM': '', 'Servicetilstand': 'Tilvalgt',
                      '[Adjusted Opportunity]': 1000 + n, 'Status på kunden': stt, 'Tilbuds nr.': ''} for n, (cu, dd, stt, *x) in enumerate(PLAN)], PH, 0)
st3, _ = call('POST', '/api/pmc/import', raw=pmcx, profile=ADMIN, headers={'X-Filename': 'PMC%20test.xlsx'})
check({st1, st2, st3} == {200}, f'CCW-R og PMC-ark indlæst ({st1}/{st2}/{st3})')
H = call('GET', '/api/home?' + urllib.parse.urlencode({'me': ADMIN, 'focus': ''}), profile=ADMIN)[1]
OC = H['open_cards']['renewal']
check(OC['buckets'] == {'overdue': {'none': 1, 'in_progress': 1}, 'd30': {'none': 4, 'in_progress': 1}, 'd90': {'none': 4, 'in_progress': 1}} and OC['total'] == 12,
      f"/api/home: intervallerne ({OC['buckets']}, {OC['total']})")
check([(g['customer'], g['n']) for g in OC['top']] == [('TESTKUNDE X A/S', 4), ('TESTKUNDE Y A/S', 3), ('TESTKUNDE Z A/S', 2), ('TESTKUNDE W A/S', 1), ('TESTKUNDE V A/S', 1)],
      f"/api/home: top 5 ({[(g['customer'], g['n']) for g in OC['top']]})")
check(OC['total'] == sum(g['n'] for g in H['act']['renewal']['both']['customers'] + H['act']['renewal']['both'].get('rest', [])) or OC['customers'] == H['act']['renewal']['both']['total'],
      'Samme grundlag som "Kunder at tage fat i"')
Q = H['quarters'][0]; M = Q['measure_lines']

with sync_playwright() as p:
    br = p.chromium.launch()
    ctx = crm_login.browser_context(br, viewport={'width': 1400, 'height': 1000})
    ctx.add_init_script("if(!sessionStorage.getItem('t')){sessionStorage.setItem('t','1');localStorage.setItem('crm_show_collection_modules','1');localStorage.setItem('crm_me',%s);localStorage.setItem('crm_home_scope','me')}" % json.dumps(ADMIN))
    pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    def go_home():
        pg.click('a.nav-item[href="#homePanel"]'); pg.wait_for_function("document.querySelectorAll('#homeMiss .home-num').length>0", timeout=30000); pg.wait_for_timeout(400)
    def rn_count():
        pg.wait_for_function("document.body.dataset.view==='renewal'&&/\\d/.test(document.getElementById('rnCount').textContent)", timeout=30000); pg.wait_for_timeout(1500)
        t = pg.inner_text('#rnCount'); m = re.search(r'([\d.]+) linjer', t); return int(m.group(1).replace('.', '')) if m else -1
    def bar():
        return pg.evaluate("""(()=>{const b=document.querySelector('#renewalPanel > .n222-scope');if(!b||b.offsetParent===null)return null;
          return {chip:b.querySelector('[data-n222-chip]').textContent,btn:[...b.querySelectorAll('[data-n222-set]')].map(x=>[x.dataset.n222Set,x.textContent,x.getAttribute('aria-pressed')]),
                  count:b.querySelector('[data-n222-count]').textContent,first:b.previousElementSibling&&b.previousElementSibling.classList.contains('crm-back222')}})()""")
    def bar_ready(want=None):
        pg.wait_for_function("""w=>{const b=document.querySelector('#renewalPanel > .n222-scope');if(!b)return false;const c=b.querySelector('[data-n222-count]').textContent;
          return /\\d/.test(c)&&[...b.querySelectorAll('[data-n222-set]')].every(x=>/\\d/.test(x.textContent))&&(!w||c===w)}""", arg=want, timeout=30000); pg.wait_for_timeout(300)
        return bar()
    lines = lambda n: f'Viser {n} ' + ('linje' if n == 1 else 'linjer')
    def buttons_match(tag):
        b = bar_ready(); counts = {k: int(re.search(r'(\d+)$', t).group(1)) for k, t, _ in b['btn']}
        for k, n in counts.items():
            pg.click(f'#renewalPanel > .n222-scope [data-n222-set="{k}"]'); b2 = bar_ready(lines(n)); n_list = rn_count()
            pressed = [x[0] for x in b2['btn'] if x[2] == 'true']; foc = pg.evaluate("document.activeElement&&(document.activeElement.dataset.n222Set||document.activeElement.id||document.activeElement.tagName)")
            check(n_list == n and pressed == [k] and foc == k, f'{tag}: {k} = {n} – listen viser {n_list}, valgt {pressed}, fokus på {foc!r}')
        return counts
    def back():
        pg.click('#renewalPanel .crm-back222'); pg.wait_for_function("document.activeElement&&document.activeElement.matches('.home-num')", timeout=15000); pg.wait_for_timeout(200)
        return pg.evaluate("document.activeElement.getAttribute('aria-label')")
    pg.goto(B + '/#homePanel'); pg.wait_for_timeout(800); go_home()

    print('1) Placering i Tilpas siden:')
    order = pg.eval_on_selector_all('#homeLayout [data-hcard]', 'x=>x.filter(e=>!e.hidden&&e.offsetParent!==null).map(e=>e.dataset.hcard)')
    check([k for k in order if k != 'noowner'][:4] == ['period', 'progress', 'missing', 'topcust'],   # #244 testes i noowner_244_ui_test; #339: Dine opgaver står i toppen
          f'Standard: lige efter Status i kvartalet ({order[:6]})')

    print('2) Kvartalets fremdrift = Status i kvartalet:')
    pct = f"{M['booked_percent']:.1f}".rstrip('0').rstrip('.').replace('.', ',') + ' %'
    nums = pg.eval_on_selector_all('#homeProg .home-num', 'x=>x.map(e=>e.textContent)')
    check(nums[:3] == [pct, str(M['booked']), str(M['basis'])] and ('svg' in pg.inner_html('#homeProg')), f'Procent og "x af y" som Status i kvartalet ({nums[:3]} / {pct})')
    check(pg.get_attribute('#homeProg svg', 'role') == 'img' and 'procent' in pg.get_attribute('#homeProg svg', 'aria-label'), 'Måleren har en tekst til skærmlæsere')
    lbl = pg.get_attribute('#homeProg .home-num >> nth=0', 'aria-label')
    pg.click('#homeProg .home-num >> nth=0')
    n = rn_count()
    check(n == M['booked'], f'Tryk på procenten: listen viser de {M["booked"]} bookede linjer ({n})')
    print('2b) Landingen (tillæg 1 B, review AFL-226-2):')
    b = bar_ready(lines(M['booked']))
    check(b['chip'] == f"Fra Min uge: Kvartalets fremdrift · {Q['label']}" and b['first'], f"Mærket under \"‹ Tilbage til Min uge\" ({b['chip']!r})")
    check([x[1] for x in b['btn']] == [f"Alle {M['basis']}", f"Booket {M['booked']}", f"Åbne {M['missing']}", f"Fravalgt {M['declined']}"]
          and [x[0] for x in b['btn'] if x[2] == 'true'] == ['booked'] and b['count'] == lines(M['booked']),
          f"Knapperne = kortets tal, Booket valgt, \"{lines(M['booked'])}\" ({[x[1] for x in b['btn']]}, {b['count']!r})")
    buttons_match('Kvartalets fremdrift')
    pg.click('#renewalPanel > .n222-scope [data-n222-clear]'); pg.wait_for_timeout(1500)
    check(bar() is None and pg.locator('#renewalPanel .crm-back222').count() == 0 and pg.evaluate("document.activeElement.id") == 'rnCount',
          '✕ fjerner afgrænsningen (mærke og Tilbage) og sætter fokus på antallet')
    go_home()
    pg.click('#homeProg .home-num >> nth=0'); rn_count()
    check(back() == lbl, '"‹ Tilbage til Min uge": fokus tilbage på tallet')
    check(pg.locator('.n222-scope').count() == 0, 'Tilbage til Min uge fjerner mærket')
    pg.click(f'#homeProg .home-num[aria-label^="Vis de {M["missing"]} åbne"]'); n = rn_count()
    check(n == M['missing'], f'Åbne: {M["missing"]} linjer ({n})')
    back()

    print('3) Hvad mangler jeg?:')
    rows = pg.eval_on_selector_all('#homeMiss .home-nbar-row', 'x=>x.map(r=>[r.querySelector(".home-nbar-l").childNodes[0].textContent,[...r.querySelectorAll(".home-nbar .home-num")].map(e=>e.textContent),r.querySelector(".home-nbar-t").textContent])')
    check(rows == [['Allerede udløbet', ['1', '1'], '2'], ['Næste 30 dage', ['4', '1'], '5'], ['31–90 dage', ['4', '1'], '5']], f'Søjlerne ({rows})')
    check('12' in pg.inner_text('#homeMiss .crm-basis'), '12 åbne linjer i alt')
    pg.click('#homeMiss .home-nbar-row >> nth=1 >> .seg-none .home-num'); n = rn_count()
    check(n == 4, f'Næste 30 dage · Ikke behandlet: 4 linjer i listen ({n})')
    b = bar_ready(lines(4))
    check(b['chip'] == 'Fra Min uge: Hvad mangler jeg? · Næste 30 dage · Ikke behandlet' and not [x for x in b['btn'] if x[2] == 'true'],
          f"Mærket med interval og status; ingen af de fire knapper er valgt ({b['chip']!r})")
    c2 = buttons_match('Næste 30 dage')
    check(c2 == {'all': 7, 'booked': 1, 'open': 5, 'declined': 1}, f'Intervallets grundlag: 7 = 1 booket + 5 åbne + 1 fravalgt ({c2})')
    back()
    pg.click('#homeMiss .home-nbar-row >> nth=0 >> .home-nbar-t .home-num'); n = rn_count()
    check(n == 2, f'Allerede udløbet: 2 linjer ({n})')
    back()

    print('4) Mine største åbne kunder:')
    names = pg.eval_on_selector_all('#homeTop .home-nbar-l > .home-num', 'x=>x.map(e=>e.textContent)')
    check(names == ['TESTKUNDE X A/S', 'TESTKUNDE Y A/S', 'TESTKUNDE Z A/S', 'TESTKUNDE W A/S', 'TESTKUNDE V A/S'], f'Top 5 ({names})')
    check('Top 5 efter antal åbne linjer · 11 af 12' in pg.inner_text('#homeTop'), 'Fod: Top 5 · 11 af 12')
    pg.click('#homeTop .home-nbar-l > .home-num >> nth=0'); n = rn_count()
    b = bar_ready(lines(4))
    check(n == 4 and b['chip'] == 'Fra Min uge: Mine største åbne kunder · TESTKUNDE X A/S' and [x[0] for x in b['btn'] if x[2] == 'true'] == ['open'],
          f"Kundeklik: kundens 4 åbne linjer, mærket med kunden og Åbne valgt ({n}, {b['chip']!r})")
    back()

    print('5) Kilde Fornyelser | Subscriptions og tomme tilstande:')
    seg = '[data-n-src="missing"]'
    check(pg.is_visible(seg) and pg.get_attribute(seg + ' [data-src="renewal"]', 'aria-pressed') == 'true', 'Skifteren vises med adgang til begge')
    pg.click(seg + ' [data-src="subs"]'); pg.wait_for_timeout(300)
    check('Intet åbent.' in pg.inner_text('#homeMiss') and pg.get_attribute(seg + ' [data-src="subs"]', 'aria-pressed') == 'true'
          and pg.evaluate("document.activeElement.dataset.src") == 'subs', 'Subscriptions uden åbne aftaler: "Intet åbent."; fokus bliver på knappen')
    pg.click('[data-n-src="topcust"] [data-src="subs"]'); pg.wait_for_timeout(300)
    check('Ingen åbne kunder.' in pg.inner_text('#homeTop'), 'Ingen åbne kunder (Subscriptions)')
    pg.click(seg + ' [data-src="renewal"]'); pg.click('[data-n-src="topcust"] [data-src="renewal"]'); pg.wait_for_timeout(300)

    print('5b) Subscriptions: landingen med mærket og knapperne (aftaler):')
    SH = [c.value for c in openpyxl.load_workbook('testdata/synth_internt_subscriptions.xlsx').worksheets[0][1]]
    bx = io.BytesIO(); wb = xlsxwriter.Workbook(bx, {'in_memory': True}); ws = wb.add_worksheet('Subscription Details-Header'); ws.write_row(0, 0, SH)
    for i, dd in enumerate((10, 15, 40)):
        v = [''] * len(SH); v[0], v[1], v[2], v[3], v[12], v[13], v[17] = 'TESTKUNDE SUB A/S', 'E3-N-AIR', 'SubN%03d' % i, 'Anna', 'SubN%03d' % i, 'ACTIVE', D(dd).strftime('%d %b %Y')
        ws.write_row(1 + i, 0, v)
    wb.close()
    st4, _ = call('POST', '/api/subscriptions/import', raw=bx.getvalue(), profile=ADMIN, headers={'X-Filename': 'ark.xlsx'})
    pg.reload(); pg.wait_for_timeout(800); go_home()
    pg.click(seg + ' [data-src="subs"]'); pg.wait_for_timeout(400)
    sb = pg.eval_on_selector_all('#homeMiss .home-nbar-row', 'x=>x.map(r=>r.querySelector(".home-nbar-t").textContent)')
    check(st4 == 200 and sb == ['0', '2', '1'], f'Tre opdigtede aftaler: 0 udløbet · 2 inden 30 dage · 1 i 31–90 dage ({st4}, {sb})')
    pg.click('#homeMiss .home-nbar-row >> nth=1 >> .home-nbar-t .home-num')
    pg.wait_for_function("""(()=>{const b=document.querySelector('#subPanel > .n222-scope');return b&&/\\d/.test(b.querySelector('[data-n222-count]').textContent)&&
      [...b.querySelectorAll('[data-n222-set]')].every(x=>/\\d/.test(x.textContent))})()""", timeout=30000); pg.wait_for_timeout(500)
    sbar = pg.evaluate("""(()=>{const b=document.querySelector('#subPanel > .n222-scope');return {chip:b.querySelector('[data-n222-chip]').textContent,
      btn:[...b.querySelectorAll('[data-n222-set]')].map(x=>[x.dataset.n222Set,x.textContent,x.getAttribute('aria-pressed')]),count:b.querySelector('[data-n222-count]').textContent}})()""")
    check(sbar['chip'] == 'Fra Min uge: Hvad mangler jeg? · Næste 30 dage' and [x[1] for x in sbar['btn']] == ['Alle 2', 'Booket 0', 'Åbne 2', 'Fravalgt 0']
          and [x[0] for x in sbar['btn'] if x[2] == 'true'] == ['open'] and sbar['count'] == 'Viser 2 aftaler',
          f"Subscriptions: mærket, knapperne med aftaler og \"Viser 2 aftaler\" ({sbar})")
    check('Fra Min side' not in pg.inner_text('#subShowing'), 'Den gamle tekst "Fra Min side …" er erstattet af mærket')
    pg.click('#subPanel > .n222-scope [data-n222-set="booked"]')
    pg.wait_for_function("document.querySelector('#subPanel > .n222-scope [data-n222-count]').textContent==='Viser 0 aftaler'", timeout=30000)
    check(pg.get_attribute('#subPanel > .n222-scope [data-n222-set="booked"]', 'aria-pressed') == 'true', 'Booket 0: listen viser 0 aftaler')
    pg.click('#subPanel > .n222-scope [data-n222-clear]'); pg.wait_for_timeout(1200)
    check(pg.locator('#subPanel > .n222-scope').count() == 0 and pg.locator('.crm-back222').count() == 0, '✕ fjerner afgrænsningen i Subscriptions')
    go_home(); pg.click(seg + ' [data-src="renewal"]'); pg.wait_for_timeout(300)

    print('5c) Fanen ved landing og menupunkt (review AFL-226-4):')
    nav = lambda h: pg.evaluate("h=>document.querySelector('a.nav-item[href=\"'+h+'\"]').click()", h)
    def rn_open(tab):
        nav('#renewalPanel'); pg.wait_for_selector('#rnTabs-' + tab, timeout=30000); pg.click('#rnTabs-' + tab); return rn_count()
    base = rn_open('team')   # teamets arbejdsliste uden afgrænsning
    rn_open('me')            # overblikket står nu på Min arbejdsliste
    nav('#homePanel'); pg.wait_for_selector('#homeTabs-team', timeout=30000); pg.click('#homeTabs-team')
    pg.wait_for_function("document.querySelector('#homeMiss .home-nbar-row:nth-child(2) .home-nbar-t')&&document.querySelector('#homeMiss .home-nbar-row:nth-child(2) .home-nbar-t').textContent==='7'", timeout=30000)
    pg.click('#homeMiss .home-nbar-row >> nth=1 >> .home-nbar-t .home-num'); n = rn_count()
    sel = pg.evaluate("(document.querySelector('#rnTabs [aria-selected=\"true\"]')||{}).id")
    check(n == 7 and sel == 'rnTabs-team', f'Teamets "Næste 30 dage" (7, også Bos linjer), mens overblikket stod på Min arbejdsliste: listen viser {n} på fanen {sel}')
    nav('#homePanel'); pg.wait_for_timeout(800)
    n2 = rn_open('team')
    check(n2 == base and pg.locator('.n222-scope').count() == 0 and pg.locator('.crm-back222').count() == 0 and 'Fra Min uge' not in pg.inner_text('#rnCount'),
          f'Menupunkt og tilbage til listen: ingen skjult Min uge-afgrænsning ({n2} = {base} linjer uden afgrænsning)')
    nav('#homePanel'); pg.wait_for_selector('[data-n-src="missing"] [data-src="subs"]', state='visible', timeout=30000); pg.click('[data-n-src="missing"] [data-src="subs"]'); pg.wait_for_timeout(400)
    pg.click('#homeMiss .home-nbar-row >> nth=1 >> .home-nbar-t .home-num')
    pg.wait_for_function("!!document.querySelector('#subPanel > .n222-scope')", timeout=30000); pg.wait_for_timeout(500)
    check(pg.evaluate("!!(subGo&&subGo.args&&subGo.args.cats)"), 'Subscriptions: landingen afgrænser med Min uges statusvalg og interval')
    nav('#homePanel'); pg.wait_for_timeout(800); nav('#subPanel'); pg.wait_for_timeout(1500)
    st = pg.evaluate("({go:subGo,n:window.subN222,cats:subArgs().get('cats'),to:subArgs().get('to'),bar:!!document.querySelector('#subPanel > .n222-scope')})")
    check(st['go'] is None and st['n'] is None and not st['cats'] and not st['to'] and not st['bar'] and 'Fra Min' not in pg.inner_text('#subShowing'),
          f'Subscriptions: menupunkt og tilbage til listen – ingen skjult Min uge-afgrænsning ({st})')
    nav('#homePanel'); pg.wait_for_selector('#homeTabs-me', timeout=30000); pg.click('#homeTabs-me'); pg.wait_for_timeout(300)
    pg.click('[data-n-src="missing"] [data-src="renewal"]'); pg.wait_for_timeout(300)
    pg.wait_for_function("document.querySelectorAll('#homeMiss .home-num').length>0", timeout=30000)

    print('6) Tastatur og 375 px:')
    pg.focus('#homeTop .home-nbar-l > .home-num >> nth=1'); pg.keyboard.press('Enter'); n = rn_count()
    check(n == 3, f'Enter på en kunde åbner listen ({n})')
    back()
    pg.set_viewport_size({'width': 375, 'height': 800}); pg.wait_for_timeout(600)
    check(pg.evaluate('document.documentElement.scrollWidth<=window.innerWidth+1'), 'Ingen vandret rulning')
    hs = pg.evaluate("[...document.querySelectorAll('#homeProg .home-num,#homeMiss .home-num,#homeTop .home-num')].filter(e=>e.offsetParent!==null).map(e=>Math.round(e.getBoundingClientRect().height))")
    check(hs and min(hs) >= 44, f'Tal mindst 44 px høje ({min(hs) if hs else None})')
    pg.click('#homeProg .home-num >> nth=0'); rn_count(); b = bar_ready()
    check(pg.evaluate('document.documentElement.scrollWidth<=window.innerWidth+1'), 'Landingen: ingen vandret rulning ved 375 px')
    hb = pg.evaluate("[...document.querySelectorAll('#renewalPanel > .n222-scope button')].map(e=>Math.round(e.getBoundingClientRect().height))")
    check(hb and min(hb) >= 44, f'Landingen: knapper og ✕ mindst 44 px ({hb})')
    pg.evaluate("document.querySelector('a.nav-item[href=\"#homePanel\"]').click()"); pg.wait_for_timeout(800)   # menuen er en skuffe ved 375 px
    check(pg.locator('.n222-scope').count() == 0 and pg.locator('.crm-back222').count() == 0, 'Et menupunkt fjerner mærket og Tilbage')
    check(not errs, f'Ingen JavaScript-fejl ({errs[:2]})')
    br.close()

print()
print('FEJL:' if fails else 'Alle tests bestået.', *fails, sep='\n  ')
sys.exit(1 if fails else 0)
