"""v1.39.5 (#146 Del C): Min side i B1-stil i brugerfladen. Tallene på de fire opgavekort, de to chips (31–60 og 61–90 dage)
og antallet ved "Tilbud der afventer kunden" er præcis de samme som /api/home (de tidligere syv KPI'er) – både for
"Mine tal" og "Teamets tal". Fanerne erstatter vælgeren (samme indstilling), klik åbner de samme sider, tilstandene
(indlæser, fejl med Prøv igen, ingen PMC-data, tom liste, ingen adgang, tal på 0 dæmpet), tastatur og 375 px uden vandret
rulning. Ingen nye datakald: én hentning af /api/home pr. visning.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE … B1 A/S; Anna = administrator, Bo = Renewal). Kør fra repo-roden: python tests/home_b1_ui_test.py"""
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
ADMIN, REN, EA = 'Anna', 'Bo', 'Carl'
T = datetime.date.today()
INST = lambda n: str(881100 + n)
# n: (udløb om dage, ansvarlig, Status på kunden) – dækker udløbet, ≤ 30, 31–60, 61–90 og senere
CASES = {1: (-20, 'Anna', ''), 2: (10, 'Anna', ''), 3: (25, 'Bo', 'Afventer kunden'), 4: (45, 'Anna', ''), 5: (50, 'Bo', ''),
         6: (75, 'Anna', 'Afventer kunden'), 7: (80, 'Bo', ''), 8: (200, 'Anna', ''), 9: (-5, 'Bo', 'Booket')}
END = {n: T + datetime.timedelta(days=c[0]) for n, c in CASES.items()}
def xlsx(sheet, headers, rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet(sheet); ws.write_row(0, 0, headers)
    for i, r in enumerate(rows):
        for j, h in enumerate(headers):
            v = r.get(h, '')
            ws.write_number(1 + i, j, v) if isinstance(v, (int, float)) else ws.write_string(1 + i, j, str(v))
    wb.close(); return b.getvalue()
xd = lambda d: (d - datetime.date(1899, 12, 30)).days

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(sorted(CASES)):
    row = {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '8%07d' % n, 'Status': 'ACTIVE', 'End Date': END[n].strftime('%d-%b-%Y'),
           'PAK/Serial Number': 'FOCH%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
           'End Customer ID': '996', 'End Customer Name': 'TESTKUNDE HOTEL B1 A/S' if n % 2 else 'TESTKUNDE INDIA B1 A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
    ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
wb.close()
st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
st2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'}, ADMIN)
PMC = xlsx('Data', list(qs.HEADERS.values()) + ['Kommentar', 'Status på kunden'], [
    {'TableName': 'Service', '[D Item Name]': 'C9300-24P', 'SerieNummer': 'FOCH%04d' % n, 'InstansId': INST(n), 'D Service Level': 'SNT',
     '[D Item End Date]': xd(END[n]), 'Debitor Navn': 'TESTKUNDE HOTEL B1 A/S' if n % 2 else 'TESTKUNDE INDIA B1 A/S', 'Service Ansvarlig': c[1], 'KAM': '',
     'Servicetilstand': 'Tilvalgt', '[Adjusted Opportunity]': 1000 * n, 'Status på kunden': c[2]} for n, c in CASES.items()])
st3, _ = call('POST', '/api/pmc/import', raw=PMC, profile=ADMIN, headers={'X-Filename': 'PMC%20test.xlsx'})
check(st == st2 == st3 == 200, f'CCW-R-eksport og PMC-ark indlæst ({st}/{st2}/{st3})')
home = lambda me: call('GET', '/api/home?' + urllib.parse.urlencode({'me': me, 'focus': ''}), profile=ADMIN)[1]
H_ME, H_TEAM = home(ADMIN), home('')
check(H_TEAM['kpi']['overdue']['count'] >= 1 and H_TEAM['kpi']['d60']['count'] >= 1 and H_TEAM['kpi']['d90']['count'] >= 1 and H_ME['kpi']['d30']['count'] >= 1,
      f"Testdata giver tal i alle grupper (team: {[(k, v['count']) for k, v in H_TEAM['kpi'].items()]})")
def expected(h):
    k = h['kpi']
    return {'overdue': k['overdue']['count'], 'd30': k['d30']['count'], 'nostatus': k['no_status']['count'], 'subs': h['subscriptions']['total'],
            'd60': k['d60']['count'], 'd90': k['d90']['count'], 'quotes': h['quotes']['waiting_total']}

with sync_playwright() as p:
    br = p.chromium.launch()
    ctx = crm_login.browser_context(br, viewport={'width': 1400, 'height': 900})
    ctx.add_init_script("if(!sessionStorage.getItem('t')){sessionStorage.setItem('t','1');localStorage.setItem('crm_show_collection_modules','1');localStorage.setItem('crm_me',%s);localStorage.setItem('crm_home_scope','me')}" % json.dumps(ADMIN))
    pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    calls = []; pg.on('request', lambda r: calls.append(r.url) if '/api/home?' in r.url else None)
    def go_home():
        pg.click('a.nav-item[href="#homePanel"]'); pg.wait_for_function("document.querySelectorAll('#homeKpis [data-go]').length==4", timeout=30000); pg.wait_for_timeout(500)
    pg.goto(B + '/#homePanel'); pg.wait_for_timeout(800); go_home()
    def shown():
        n = lambda sel: int(re.sub(r'\D', '', pg.inner_text(sel)) or 0)
        r = {g: n(f'#homeKpis [data-go="{g}"] .crm-card-n') for g in ('overdue', 'd30', 'nostatus', 'subs')}
        r.update({g: n(f'#homeChips [data-go="{g}"] .crm-count') for g in ('d60', 'd90')}); r['quotes'] = n('#homeQuotesN'); return r

    print('1) Opgavekort og chips = de tidligere syv tal:')
    titles = pg.eval_on_selector_all('#homeKpis [data-go] .crm-card-t', 'x=>x.map(e=>e.textContent)')
    check(titles == ['Udløbet uden booking', 'Udløber inden 30 dage', 'Mangler status (≤ 90 dage)', 'Subscriptions kræver handling'], f'De fire kort ({titles})')
    tags = pg.eval_on_selector_all('#homeKpis [data-go] .crm-tag', 'x=>x.map(e=>e.textContent+"|"+e.className)')
    check([t.split('|')[0] for t in tags] == ['Kritisk', 'Haster', 'Ikke startet', 'Subscriptions'] and all('status--' in t for t in tags), f'Mærker med tekst og statusfarve ({tags})')
    check(shown() == expected(H_ME), f'"Mine tal": kort og chips = /api/home ({shown()} / {expected(H_ME)})')
    check('Kommende udløb' in pg.inner_text('#homeChips') and '31–60 dage' in pg.inner_text('#homeChips') and '61–90 dage' in pg.inner_text('#homeChips'), 'Chips 31–60 og 61–90 dage under kortene')
    check(all(pg.get_attribute(f'#homeKpis [data-go="{g}"]', 'aria-description') for g in ('overdue', 'd30', 'nostatus', 'subs')) and 'hverken er booket eller fravalgt' in pg.inner_text('#homeKpis'),
          'Forklaringen (før kun som title) står synligt og som aria-description')
    check('USD*' in pg.inner_text('#homeKpis [data-go="overdue"]') and 'kr.' not in pg.inner_text('#homeKpis') and pg.inner_text('#homeKpiNote').startswith('*'), 'Værdi med * og fodnote – i USD fra "Valuta for PMC-priser", ikke "kr." (#256)')
    check(pg.get_attribute('#homeQuotesN', 'class').count('k-zero') == 1 and pg.inner_text('#homeDrafts').endswith('kladder'), 'Tilbud: antal ved overskriften (0 vises dæmpet) og "x kladder" under listen')
    check(pg.get_attribute('#homeKpis [data-go="subs"]', 'class').count('k-zero') == 1 and pg.inner_text('#homeKpis [data-go="subs"] .crm-card-n') == '0', 'Kort med 0 er dæmpet, men har stadig tal og tekst')
    check(pg.eval_on_selector_all('#homeKpis [data-go], #homeChips [data-go], #homeQuotesN', 'x=>x.every(e=>e.tagName==="BUTTON")'), 'Kort, chips og antal er rigtige knapper')

    print('2) Faner Mine tal / Teamets tal = den tidligere vælger:')
    check(pg.get_attribute('#homeTabs', 'role') == 'tablist' and pg.eval_on_selector_all('#homeTabs [role=tab]', 'x=>x.map(e=>e.textContent)') == ['Mine tal', 'Teamets tal']
          and pg.get_attribute('#homeTabs [aria-selected=true]', 'data-tab') == 'me', 'To faner; "Mine tal" er valgt')
    check(not pg.is_visible('#homeScope'), 'Den gamle vælger er ikke synlig')
    n0 = len(calls); pg.focus('#homeTabs [data-tab=me]'); pg.keyboard.press('ArrowRight'); pg.wait_for_timeout(1500)
    check(pg.get_attribute('#homeTabs [aria-selected=true]', 'data-tab') == 'team' and pg.evaluate('document.activeElement.dataset.tab') == 'team', 'Piletast skifter til "Teamets tal", og fokus følger med')
    check(pg.evaluate("localStorage.getItem('crm_home_scope')") == 'team' and pg.input_value('#homeScope') == 'team' and 'Teamets fornyelser' in pg.inner_text('#homeDate'),
          'Samme indstilling som før (crm_home_scope = team)')
    check(shown() == expected(H_TEAM), f'"Teamets tal": kort og chips = /api/home ({shown()} / {expected(H_TEAM)})')
    check(len(calls) - n0 == 1 and 'me=&' in calls[-1], f'Ingen nye datakald: én hentning af /api/home pr. skift ({len(calls) - n0})')
    pg.keyboard.press('ArrowLeft'); pg.wait_for_timeout(1500)
    check(pg.get_attribute('#homeTabs [aria-selected=true]', 'data-tab') == 'me' and shown() == expected(H_ME), 'Tilbage til "Mine tal"')

    print('3) Klik åbner de samme sider som før:')
    for g, sel, view in (('overdue', '#homeKpis', 'renewal'), ('d30', '#homeKpis', 'renewal'), ('nostatus', '#homeKpis', 'renewal'), ('d60', '#homeChips', 'renewal'),
                         ('d90', '#homeChips', 'renewal'), ('subs', '#homeKpis', 'subscriptions'), ('quotes', '#homePanel', 'quotes')):
        pg.click(f'{sel} [data-go="{g}"]'); pg.wait_for_timeout(900)
        check(pg.evaluate('document.body.dataset.view') == view, f'"{g}" åbner {view}')
        go_home()

    print('4) Tilstande:')
    def patched(mod):
        def h(route):
            r = route.fetch(); d = r.json(); mod(d); route.fulfill(response=r, body=json.dumps(d))
        return h
    pg.route('**/api/home?*', patched(lambda d: d.update(pmc_loaded=False)))
    pg.click('#homeRefresh'); pg.wait_for_timeout(1500)
    check('Importér PMC-arket under Indstillinger' in pg.inner_text('#homeCustomers'), 'Ingen PMC-data: samme tekst som før')
    # #178: kassen tegnes af act (statusvalg); tom liste = tydelig tom tilstand
    pg.unroute('**/api/home?*'); pg.route('**/api/home?*', patched(lambda d: d.update(customers=[]) or d['act'].update(renewal={k: {'customers': [], 'total': 0} for k in ('none', 'in_progress', 'both')})))
    pg.click('#homeRefresh'); pg.wait_for_timeout(1500)
    check('Ingen kunder med de valgte statusser' in pg.inner_text('#homeCustomers'), 'Tom liste: tydelig tom tilstand (#178)')
    pg.unroute('**/api/home?*'); pg.route('**/api/home?*', patched(lambda d: d.update(access={'renewal': False, 'subs': False, 'quotes': False, 'quotes_renewal': False})))
    pg.click('#homeRefresh'); pg.wait_for_timeout(1500)
    check(pg.is_visible('#homeNoAccess') and 'ikke adgang' in pg.inner_text('#homeNoAccess') and not pg.is_visible('#homeTasks'), 'Ingen adgang: fælles besked, ingen kort')
    pg.unroute('**/api/home?*'); pg.route('**/api/home?*', lambda route: route.fulfill(status=500, body=json.dumps({'error': 'Opdigtet fejl'}), content_type='application/json'))
    pg.click('#homeRefresh'); pg.wait_for_timeout(1200)
    check('Opdigtet fejl' in pg.inner_text('#homeKpis') and pg.is_visible('#homeRetry'), 'Fejl: forklaring og "Prøv igen"')
    pg.unroute('**/api/home?*'); pg.click('#homeRetry'); pg.wait_for_timeout(1500)
    check(shown() == expected(H_ME) and not pg.is_visible('#homeNoAccess'), '"Prøv igen" henter siden igen')
    held = []
    pg.route('**/api/home?*', lambda route: held.append(route))
    pg.evaluate("document.getElementById('homeKpis').innerHTML=''"); pg.click('#homeRefresh'); pg.wait_for_timeout(500)
    check(pg.locator('#homeKpis .home-ph').count() == 4 and pg.get_attribute('#homeKpis', 'aria-busy') == 'true', 'Indlæser: fire pladsholdere i kortenes form')
    while held: held.pop().continue_()
    pg.unroute('**/api/home?*'); pg.wait_for_timeout(1500)
    check(shown() == expected(H_ME) and pg.get_attribute('#homeKpis', 'aria-busy') is None, 'Efter indlæsning: tallene vises')
    os.makedirs('shots', exist_ok=True); pg.screenshot(path='shots/home_b1_desktop.png', full_page=True)

    print('5) Toplinje og Ugens postmand er uændrede:')
    check(pg.locator('#homePanel .home-head #homeHello').count() == 1 and not pg.is_visible('#homeMe') and pg.is_visible('#homeRefresh'),
          'Sidehoved med Min uge og Opdatér (#183: testprofilen er fjernet)')
    check('TESTSIMULERING' not in pg.inner_text('body') and 'Log ud' in pg.inner_text('#crmProfileBar'), '#183: toplinjen viser login (Log ud) – ingen testsimulering')

    print('6) Smal skærm (375 px):')
    m = crm_login.browser_context(br, viewport={'width': 375, 'height': 800}, is_mobile=True, has_touch=True)
    m.add_init_script("localStorage.setItem('crm_show_collection_modules','1');localStorage.setItem('crm_me',%s)" % json.dumps(ADMIN))
    mp = m.new_page(); mp.on('pageerror', lambda e: errs.append(str(e))); mp.goto(B + '/#homePanel')
    mp.wait_for_function("document.querySelectorAll('#homeKpis [data-go]').length==4", timeout=30000); mp.wait_for_timeout(800)
    sw = mp.evaluate('document.documentElement.scrollWidth')
    check(sw <= 376, f'Ingen vandret rulning af siden ({sw} px) – tabellerne ruller i egen boks')
    cols = mp.evaluate("getComputedStyle(document.getElementById('homeKpis')).gridTemplateColumns.split(' ').length")
    check(cols == 2, f'Opgavekortene står to og to ({cols} kolonner)')
    tgt = mp.eval_on_selector_all('#homeTabs [role=tab], #homeKpis [data-go]', 'x=>Math.min(...x.map(e=>e.getBoundingClientRect().height))')
    check(tgt >= 44, f'Berøringsflader mindst 44 px ({tgt:.0f})')
    # review AFL-150-2: også de nye genveje – chips og antallet ved tilbuddene – i både bredde og højde
    sz = mp.eval_on_selector_all('#homeChips [data-go], #homeQuotesN', 'x=>x.map(e=>{const r=e.getBoundingClientRect();return [e.dataset.go,Math.round(r.width),Math.round(r.height)]})')
    check(len(sz) == 3 and all(w >= 44 and h >= 44 for _, w, h in sz), f'Chips og tilbudsmærke: klikflade mindst 44×44 px ({sz})')
    mp.screenshot(path='shots/home_b1_375.png', full_page=True); m.close()

    print('7) EA-forsiden har også fanerne (review AFL-150-2):')
    stc, _ = call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'reset': True}, ADMIN)
    check(stc == 200, f'Carl er i EA-teamet ({stc})')
    e = crm_login.browser_context(br, viewport={'width': 1400, 'height': 900})
    e.add_init_script("if(!sessionStorage.getItem('t')){sessionStorage.setItem('t','1');localStorage.setItem('crm_show_collection_modules','1');localStorage.setItem('crm_me',%s);localStorage.setItem('crm_home_scope','team')}" % json.dumps(EA))
    ep = e.new_page(); ep.on('pageerror', lambda x: errs.append(str(x)))
    ep.goto(B + '/#managePanel'); ep.wait_for_timeout(1800)
    ep.click('a.nav-item[href="#homePanel"]'); ep.wait_for_timeout(1800)
    sel = lambda q: q.get_attribute('#homeTabs [aria-selected=true]', 'data-tab')
    check(ep.is_visible('#crmEaHome') and ep.locator('#homeTabs [role=tab]').count() == 2 and ep.is_visible('#homeTabs') and sel(ep) == 'team',
          f'Frisk EA-start fra en anden side: EA-forsiden med fanerne, "Teamets tal" valgt som gemt ({sel(ep)})')
    ep.click('#homeTabs [data-tab=me]'); ep.wait_for_timeout(1500)
    check(sel(ep) == 'me' and ep.evaluate("localStorage.getItem('crm_home_scope')") == 'me' and ep.is_visible('#crmEaHome'), 'EA: klik på "Mine tal" skifter markering og gemt indstilling')
    e.close()
    pg.set_viewport_size({'width': 1400, 'height': 900}); go_home()
    check(sel(pg) == 'me' and pg.is_visible('#homeKpis'), 'Renewal (Anna): fanerne og kortene vises')
    pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(EA)})"); pg.reload(); pg.wait_for_timeout(2000); go_home()   # #183: en anden bruger = nyt login (profilskifteren er fjernet)
    check(pg.is_visible('#crmEaHome') and not pg.is_visible('#homeKpis') and pg.is_visible('#homeTabs'), 'Skift til EA-profil: EA-forsiden med fanerne')
    pg.click('#homeTabs [data-tab=team]'); pg.wait_for_timeout(1500)
    check(sel(pg) == 'team' and pg.evaluate("localStorage.getItem('crm_home_scope')") == 'team' and pg.is_visible('#crmEaHome'),
          'Renewal → EA → klik "Teamets tal": markering og gemt indstilling følges ad')
    pg.focus('#homeTabs [data-tab=team]'); pg.keyboard.press('ArrowLeft'); pg.wait_for_timeout(1500)
    check(sel(pg) == 'me' and pg.evaluate('document.activeElement.dataset.tab') == 'me' and pg.evaluate("localStorage.getItem('crm_home_scope')") == 'me',
          'Piletast på EA-forsiden: markering, fokus og gemt indstilling følges ad')
    pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(ADMIN)})"); pg.reload(); pg.wait_for_timeout(2000); go_home()   # #183: en anden bruger = nyt login (profilskifteren er fjernet)
    check(pg.is_visible('#homeKpis') and not pg.is_visible('#crmEaHome') and sel(pg) == 'me' and shown() == expected(H_ME), 'Tilbage til Renewal: kortene og tallene vises igen')
    check(not errs, f'Ingen JavaScript-fejl ({errs[:2]})')
    br.close()
print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
