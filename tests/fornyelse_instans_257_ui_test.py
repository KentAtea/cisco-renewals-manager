"""#257 del 2: Booket (Cisco) · ny instans i Fornyelsesoverblikket – brugerfladen (designspec del 2 afsnit 1–6, godkendt af ejeren
09-11-2026). Hjælpeteksten "Ny instans · fornyet til …", Ciscos række med det nye instansnummer og aria-label, Fravalgt vinder
med "på en ny instans", søgning på det nye instansnummer, efter periodeskiftet "↺ Tidligere (… · instans …)" og I PMC "via …",
boksen "Fornyelse hos Cisco" i historikken (før og efter, tastatur), "Sådan regnes tallene", rettigheder og 375 px.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE ALFA UI A/S; Anna = administrator, Carl uden adgang). Kør fra repo-roden: python tests/fornyelse_instans_257_ui_test.py"""
import crm_login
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
def call(method, path, data=None, profile='Anna', raw=None, headers=None):
    h = {'X-CRM-Token': TOKEN, **(headers or {})}
    if profile: h['X-CRM-Profile'] = urllib.parse.quote(profile)
    body = raw if raw is not None else (json.dumps(data).encode() if data is not None else None)
    req = urllib.request.Request(B + path, data=body, headers=h, method=method)
    try:
        with op.open(req, timeout=300) as r: return r.status, json.loads(r.read())
    except urllib.error.HTTPError as e: return e.code, json.loads(e.read() or b'{}')
api = lambda **a: call('GET', '/api/renewal?' + urllib.parse.urlencode(a))[1]
if api(view='all').get('total'):
    sys.exit('Testen kræver en tom database (start serveren i en mappe uden renewals.db).')
T = datetime.date.today()
D = datetime.timedelta
DK = lambda d: d.strftime('%d-%m-%Y')
F = lambda d: d.strftime('%d-%b-%Y')
INST = lambda n: str(991000 + n)
END = T + D(40)
NEXT = END + D(365)
NAME = 'TESTKUNDE ALFA UI A/S'
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_licenses.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]


def lic(n, status='ACTIVE', end=END, start=None, **kw):
    d = {'Product /Offer Name': 'C9300-DNA-A-24-3Y', 'Subscription ID/Contract Number': '209000111', 'Status': status, 'End Date': F(end),
         'Start Date': F(start or end - D(364)), 'PAK/Serial Number': 'PAKU%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'C9300-DNA-A-24-3Y',
         'Service Level/Offer Type': 'SSTC', 'End Customer ID': '2571', 'End Customer Name': NAME, 'Item Type': 'Software', 'Major/Minor': 'Major', 'Quantity': '1'}
    d.update(kw)
    return d


def new(n, old, status='SIGNED'):
    return lic(n, status=status, end=NEXT, start=END + D(1), **{'Renewed From Instance': INST(old)})


def ccwr(rows, name):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, r in enumerate(rows):
        ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
    wb.close()
    st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), headers={'X-Filename': name})
    st2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': name, 'force_category': 'license'})
    return st == st2 == 200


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
call('POST', '/api/users/access', {'id': emps['Anna'], 'teams': ['renewal'], 'is_admin': True})
call('POST', '/api/users/access', {'id': emps['Carl'], 'teams': [], 'is_admin': False, 'reset': True})
ok1 = ccwr([lic(1), new(2, 1), lic(3), new(4, 3), lic(5), new(6, 5)], 'lic.xlsx')
PMC = xlsx('Data', list(qs.HEADERS.values()) + ['Kommentar', 'Status på kunden'], [
    {'TableName': 'Service', '[D Item Name]': 'C9300-DNA-A-24-3Y', 'SerieNummer': 'PAKU%04d' % 5, 'InstansId': INST(5), 'D Service Level': '',
     '[D Item End Date]': xd(END), 'Debitor Navn': NAME, 'Service Ansvarlig': 'Bo', 'KAM': '', 'Servicetilstand': 'Tilvalgt',
     '[Adjusted Opportunity]': 100, 'Status på kunden': 'Afventer kunden', 'Kommentar': 'Gammel PMC-note'}])
st3, _ = call('POST', '/api/pmc/import', raw=PMC, headers={'X-Filename': 'PMC%20test.xlsx'})
rid = {r['instance']: r['rid'] for r in api(view='all', q=NAME)['rows']}
st, _ = call('POST', '/api/renewal/edit', {'rids': [rid[INST(3)]], 'field': 'customer_status', 'value': 'Kunden har fravalgt', 'build': api(view='all')['build']})
by = {r['instance']: r for r in api(view='all', q=NAME)['rows']}
check(ok1 and st3 == 200 and st == 200 and sorted(by) == [INST(1), INST(3), INST(5)] and by[INST(1)].get('cisco_booked')
      and by[INST(3)].get('cisco_conflict') and by[INST(5)].get('cisco_booked') and by[INST(5)]['in_pmc'] == 'instance',
      f'L1 Booket (Cisco) · ny instans, L3 Fravalgt med konflikt, L5 Booket (Cisco) med PMC-række – tre linjer ({sorted(by)})')
st4, k = call('GET', '/api/renewal/cisco-link?ident=I:' + INST(1), profile='Carl')
check(st4 == 403, f'Linjeoplysningerne kræver Se på Fornyelsesoverblik ({st4})')

with sync_playwright() as p:
    br = p.chromium.launch()
    def browser(width=1600, q=NAME):
        ctx = crm_login.browser_context(br, viewport={'width': width, 'height': 900})
        ctx.add_init_script("if(!sessionStorage.getItem('crm257b')){localStorage.setItem('crm_show_collection_modules','1');localStorage.setItem('crm.renewal.tab',JSON.stringify('team'));localStorage.setItem('crm_me','Anna');sessionStorage.setItem('crm257b','1')}")
        pg = ctx.new_page(); pg.errs = []; pg.on('pageerror', lambda e: pg.errs.append(str(e)))
        pg.goto(B); pg.wait_for_timeout(1200)
        crm_login.nav(pg, '#renewalPanel')
        pg.wait_for_function("document.querySelectorAll('#rnTabs [data-tab=team]').length>0", timeout=30000)
        if pg.get_attribute('#rnTabs [aria-selected=true]', 'data-tab') != 'team': pg.click('#rnTabs [data-tab=team]')
        pg.wait_for_function("document.querySelectorAll('#rnRows tr[data-rid]').length>0", timeout=30000)
        pg.fill('#rnQ', q); pg.wait_for_timeout(1500)
        return ctx, pg
    ctx, pg = browser()
    tr = lambda n: f'#rnRows tr[data-rid="{rid[INST(n)]}"]'
    print('1) Booket (Cisco) · ny instans:')
    s1 = pg.inner_text(tr(1) + ' td:nth-child(16)')
    check('Booket (Cisco)' in s1 and f'Ny instans · fornyet til {DK(NEXT)} – ses i Ciscos eksport' in s1 and 'Ny kontrakt' not in s1,
          f'Samme mærke + "Ny instans ·" i hjælpeteksten ({s1!r})')
    check(pg.locator(tr(1) + ' td:nth-child(16) .crm-status.status--booked').count() == 1, 'Det grønne Booket-mærke (.status--booked)')
    nxt = pg.eval_on_selector(tr(1), "e=>{const t=e.nextElementSibling;return t?{cls:t.className,text:t.innerText,aria:t.getAttribute('aria-label'),"
                              "inputs:t.querySelectorAll('input,select,button,textarea,[tabindex]').length}:null}")
    want = f'Ny periode hos Cisco {DK(END + D(1))} – {DK(NEXT)} · ny instans {INST(2)} · SIGNED · tæller ikke for sig selv'
    check(nxt and 'rn-signed' in nxt['cls'] and want in nxt['text'], f'Ciscos række med det nye instansnummer ({nxt and nxt["text"][:180]!r})')
    check(nxt and nxt['aria'] == f'Ciscos nye periode {DK(END + D(1))} til {DK(NEXT)}, på ny instans {INST(2)}, SIGNED, tæller ikke for sig selv, kan ikke rettes',
          f'aria-label ({nxt and nxt["aria"]!r})')
    check(nxt and nxt['inputs'] == 0, 'Ingen nye fokuspladser på Ciscos række')
    check('Cisco viser fornyet' not in pg.inner_text(tr(1)), 'Intet "Cisco viser fornyet" på den koblede linje')
    print('2) Fravalgt vinder:')
    s3 = pg.inner_text(tr(3) + ' td:nth-child(16)')
    check('Fravalgt' in s3 and f'Cisco: fornyet til {DK(NEXT)}' in s3
          and 'Linjen er Fravalgt, men Cisco har en ny periode på en ny instans. Tjek, om fravalget eller Ciscos ordre er forkert.' in s3,
          f'Orange mærke og teksten "på en ny instans" ({s3!r})')
    print('3) Historikken før skiftet (Escape lukker):')
    # 🕘 står i kolonnen Mærker (skjult som standard) – samme funktion som knappen
    pg.evaluate("k=>window.crmHistoryOpen('line',k,'','Test')", 'I:' + INST(1))
    pg.wait_for_selector('#histCisco', timeout=15000)
    hc = pg.inner_text('#histCisco')
    check('Fornyelse hos Cisco' in hc and f'Cisco har fornyet instans {INST(1)} til ny instans {INST(2)}' in hc and 'Samme kontrakt 209000111' in hc
          and f'Ny periode {DK(END + D(1))} – {DK(NEXT)} · SIGNED' in hc and 'Status og kommentar overføres ikke til den nye periode' in hc,
          f'Boksen "Fornyelse hos Cisco" ({hc!r})')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(300)
    check(not pg.evaluate("document.getElementById('histDialog').open"), 'Escape lukker historikken')
    print('4) "Sådan regnes tallene":')
    howto = pg.evaluate("document.body.innerHTML")
    check('eller har Cisco selv fornyet linjen til en ny instans, der starter dagen efter, tæller linjen som Booket (Cisco)' in howto
          and 'Den nye periode tæller ikke for sig selv.' in howto, 'Den rettede sætning fra designspec afsnit 1')
    print('5) Søgning på det nye instansnummer:')
    pg.fill('#rnQ', INST(2)); pg.wait_for_timeout(1500)
    shown = pg.eval_on_selector_all('#rnRows tr[data-rid]', 'x=>x.map(e=>e.dataset.rid)')
    check(shown == [str(rid[INST(1)])] and pg.locator('#rnRows tr.rn-signed').count() == 1,
          f'{INST(2)} finder den gamle linje {INST(1)} med Ciscos række under ({shown})')
    check(not pg.errs, f'Ingen JavaScript-fejl ({pg.errs[:2]})')
    ctx.close()

    print('6) Efter periodeskiftet:')
    ok2 = ccwr([lic(1), new(2, 1), lic(3), new(4, 3), new(6, 5, status='ACTIVE')], 'lic-skift.xlsx')
    by = {r['instance']: r for r in api(view='all', q=NAME)['rows']}
    rid = {i: r['rid'] for i, r in by.items()}
    check(ok2 and INST(6) in by and INST(5) not in by and by[INST(6)]['in_pmc'] == 'renewed', f'Den nye instans er en linje med PMC-rækken via den gamle ({sorted(by)})')
    ctx, pg = browser()
    s6 = pg.inner_text(tr(6) + ' td:nth-child(16)')
    check(f'↺ Tidligere ({DK(END)} · instans {INST(5)}): Booket (Cisco) · fra Ciscos eksport' in s6,
          f'"↺ Tidligere" med det gamle instansnummer ({s6!r})')
    tip = pg.get_attribute(tr(6) + ' .prev-tag', 'title') or ''
    check(f'{DK(END)} · instans {INST(5)}: Booket (Cisco) · fra Ciscos eksport' in tip and 'Gammel PMC-note' in tip and '(fra PMC-arket)' in tip,
          f'Værktøjstippet: den gamle periode og PMC-rækkens værdier ({tip!r})')
    sel = pg.eval_on_selector(tr(6) + ' select', 'e=>e.value')
    com = pg.eval_on_selector(tr(6) + ' .rn-comment', 'e=>e.value')
    check(sel == '' and com == '', f'Status og kommentar starter tomme ({sel!r}, {com!r})')
    pm = pg.inner_text(tr(6) + ' td:nth-child(13)')
    via = pg.eval_on_selector(tr(6) + ' td:nth-child(13) .rn-cisco-help', 'e=>{const c=getComputedStyle(e);return [c.fontSize,c.color]}')
    gray = pg.evaluate("()=>{const s=document.createElement('span');s.style.color=getComputedStyle(document.documentElement).getPropertyValue('--color-grey-600').trim();document.body.append(s);const c=getComputedStyle(s).color;s.remove();return c}")
    check('Ja' in pm and f'via {INST(5)}' in pm and via == ['12px', gray], f'I PMC: "Ja" + "via {INST(5)}" i 12 px grå 600 ({pm!r}, {via})')
    pg.evaluate("k=>window.crmHistoryOpen('line',k,'','Test')", 'I:' + INST(6)); pg.wait_for_selector('#histCisco', timeout=15000)
    hc = pg.inner_text('#histCisco')
    check(f'Instansen er fornyet fra {INST(5)}' in hc and f'Den gamle periode til {DK(END)} står under ↺ Tidligere' in hc
          and f'PMC-rækken for {INST(5)} følger linjen via Ciscos kobling' in hc, f'Boksen efter skiftet ({hc!r})')
    pg.keyboard.press('Escape')
    check(not pg.errs, f'Ingen JavaScript-fejl ({pg.errs[:2]})')
    ctx.close()

    print('7) 375 px:')
    ctx, pg = browser(375)
    sw = pg.evaluate('document.documentElement.scrollWidth')
    check(sw <= 376, f'Siden ruller ikke vandret ({sw})')
    fs = pg.eval_on_selector_all('#rnRows tr.rn-signed td, .rn-cisco-help, .prev-tag', 'x=>Math.min(...x.map(e=>parseFloat(getComputedStyle(e).fontSize)))')
    check(pg.locator('#rnRows tr.rn-signed').count() == 2 and fs >= 12, f'Ciscos rækker vises, tekster mindst 12 px ({fs})')
    check(not pg.errs, f'Ingen JavaScript-fejl ({pg.errs[:2]})')
    ctx.close(); br.close()

print()
print('FEJL: ' + str(len(fails)) if fails else 'Alle kontroller bestået')
sys.exit(1 if fails else 0)
