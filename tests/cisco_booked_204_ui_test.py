"""#204 (v1.45.0): Booket (Cisco) i Fornyelsesoverblikket – brugerfladen (designspec 01-11-2026, godkendt af ejeren).
Mærket "Booket (Cisco)" + hjælpetekst, kategori Booket uden "(Cisco)", Ciscos SIGNED-række lige under hovedlinjen (også med
lukket ＋, før minorlinjerne), ikke valgbar/redigerbar, Fravalgt vinder med orange mærke, ingen 🔒, "Sådan regnes tallene" og 375 px.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE SIGNAL UI A/S; Anna = administrator). Kør fra repo-roden: python tests/cisco_booked_204_ui_test.py"""
import crm_login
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
INST = lambda n: str(2049000 + n)
END = {n: T + D(40 + n) for n in range(1, 4)}
NEXT = {n: END[n] + D(365) for n in END}
NAME = 'TESTKUNDE SIGNAL UI A/S'
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]


def row(n, **kw):
    d = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9249%04d' % n, 'Status': 'ACTIVE', 'End Date': F(END[n]),
         'Start Date': F(END[n] - D(364)), 'PAK/Serial Number': 'FOCU%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300',
         'Service Level/Offer Type': 'SNT', 'End Customer ID': '2049', 'End Customer Name': NAME, 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
    d.update(kw)
    return d


def ccwr(rows, name):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, r in enumerate(rows):
        ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
    wb.close()
    st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), headers={'X-Filename': name})
    st2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': name, 'force_category': 'service'})
    return st == st2 == 200


signed = lambda n: row(n, Status='SIGNED', **{'Start Date': F(END[n] + D(1)), 'End Date': F(NEXT[n])})
minor = row(1, **{'Product /Offer Name': 'PWR-C1-715WAC', 'Instance Number': '2049901', 'PAK/Serial Number': 'FOCM0001', 'Major/Minor': 'Minor',
                  'Parent Instance Number': INST(1), 'Item Type': 'POWER SUPPLY'})

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps['Anna'], 'teams': ['renewal'], 'is_admin': True})
ok = ccwr([row(1), row(2), row(3), minor, signed(1), signed(2)], 'svc.xlsx')
rid = {r['instance']: r['rid'] for r in api(view='all', q=NAME)['rows']}
st, _ = call('POST', '/api/renewal/edit', {'rids': [rid[INST(2)]], 'field': 'customer_status', 'value': 'Kunden har fravalgt', 'build': api(view='all')['build']})
by = {r['instance']: r for r in api(view='all', q=NAME)['rows']}
check(ok and st == 200 and by[INST(1)].get('cisco_booked') and by[INST(2)].get('cisco_conflict') and not by[INST(3)].get('cisco_signed'),
      'CCW-R-eksport med SIGNED-rækker indlæst; L1 Booket (Cisco), L2 Fravalgt med Cisco-konflikt, L3 uden SIGNED')

with sync_playwright() as p:
    br = p.chromium.launch()
    def browser(width=1600):
        ctx = crm_login.browser_context(br, viewport={'width': width, 'height': 900})
        ctx.add_init_script("if(!sessionStorage.getItem('crm204')){localStorage.setItem('crm_show_collection_modules','1');localStorage.setItem('crm.renewal.tab',JSON.stringify('team'));localStorage.setItem('crm_me','Anna');sessionStorage.setItem('crm204','1')}")
        pg = ctx.new_page(); pg.errs = []; pg.on('pageerror', lambda e: pg.errs.append(str(e))); pg.on('dialog', lambda dl: dl.accept('Testårsag (opdigtet)') if dl.type == 'prompt' else dl.accept())
        pg.goto(B); pg.wait_for_timeout(1200)
        crm_login.nav(pg, '#renewalPanel')
        pg.wait_for_function("document.querySelectorAll('#rnTabs [data-tab=team]').length>0", timeout=30000)
        if pg.get_attribute('#rnTabs [aria-selected=true]', 'data-tab') != 'team': pg.click('#rnTabs [data-tab=team]')
        pg.wait_for_function("document.querySelectorAll('#rnRows tr[data-rid]').length>0", timeout=30000)
        pg.fill('#rnQ', NAME); pg.wait_for_timeout(1500)
        return ctx, pg
    ctx, pg = browser()
    tr1 = f'#rnRows tr[data-rid="{rid[INST(1)]}"]'
    print('1) Booket (Cisco) på hovedlinjen:')
    status = pg.inner_text(tr1 + ' td:nth-child(16)')
    check('Booket (Cisco)' in status and f'Fornyet til {DK(NEXT[1])} – ses i Ciscos eksport' in status, f'Statusmærke og hjælpetekst ({status!r})')
    check(pg.locator(tr1 + ' td:nth-child(16) .crm-status.status--booked').count() == 1, 'Mærket er det grønne Booket-mærke (.status--booked)')
    cat = pg.inner_text(tr1 + ' td:nth-child(18)')
    check(cat.strip() == 'Booket', f'Kategori-kolonnen viser kun "Booket" – "(Cisco)" står kun i statuscellen ({cat!r})')
    check(pg.locator(tr1 + ' select.rn-status').count() == 1 and pg.eval_on_selector(tr1 + ' select.rn-status', 'e=>e.value') == '',
          'Rullelisten Status på kunden står uændret (tom) – den overskrives ikke')
    check('🔒' not in status and 'Kræver handling' not in pg.inner_text(tr1) and 'Cisco viser fornyet' not in pg.inner_text(tr1),
          'Ingen 🔒 og intet "Kræver handling" på Booket (Cisco)')
    print('2) Ciscos SIGNED-række under hovedlinjen:')
    nxt = pg.eval_on_selector(tr1, "e=>{const t=e.nextElementSibling;return t?{cls:t.className,text:t.innerText,aria:t.getAttribute('aria-label'),"
                              "inputs:t.querySelectorAll('input,select,button,textarea,[tabindex]').length,cells:t.children.length}:null}")
    want = f'Ny periode hos Cisco {DK(END[1] + D(1))} – {DK(NEXT[1])} · SIGNED · tæller ikke for sig selv'
    check(nxt and 'rn-signed' in nxt['cls'] and want in nxt['text'] and 'Cisco' in nxt['text'] and 'Kan ikke rettes' in nxt['text'],
          f'Rækken står lige under hovedlinjen med den aftalte tekst ({nxt and nxt["text"][:160]!r})')
    check(nxt and nxt['inputs'] == 0, 'SIGNED-rækken har intet, der kan vælges, rettes eller fokuseres')
    check(nxt and nxt['aria'] == f'Ciscos nye periode {DK(END[1] + D(1))} til {DK(NEXT[1])}, SIGNED, tæller ikke for sig selv, kan ikke rettes', f'aria-label ({nxt and nxt["aria"]!r})')
    hcount = pg.eval_on_selector_all('#rnTable thead th', 'x=>x.length')
    check(nxt and nxt['cells'] == hcount, f'Samme antal celler som overskrifterne ({nxt and nxt["cells"]} / {hcount})')
    fs = pg.eval_on_selector_all('#rnRows tr.rn-signed td, #rnRows tr.rn-signed .rn-cisco-mark, .rn-cisco-help', 'x=>Math.min(...x.map(e=>parseFloat(getComputedStyle(e).fontSize)))')
    check(fs >= 12, f'Teksterne er mindst 12 px ({fs})')
    check(pg.locator('#rnRows tr.rn-signed').count() == 2, 'SIGNED-rækken vises for L1 (Booket (Cisco)) og L2 (Fravalgt vinder) – ikke for L3')
    check(not pg.is_checked('#rnAllPage') and pg.locator('#rnRows tr.rn-signed input').count() == 0, 'SIGNED-rækken kan ikke markeres')
    print('3) Minorlinjer kommer efter SIGNED-rækken:')
    pg.click(tr1 + ' [data-fold]'); pg.wait_for_timeout(1200)
    order = pg.eval_on_selector(tr1, "e=>{const a=[];let t=e;for(let i=0;i<3&&t;i++){t=t.nextElementSibling;if(t)a.push(t.className)}return a}")
    check(len(order) >= 2 and 'rn-signed' in order[0] and 'rn-minor' in order[1], f'＋ åbner minorlinjerne under SIGNED-rækken ({order})')
    pg.click(tr1 + ' [data-fold]'); pg.wait_for_timeout(500)
    # #308 (krav 1): listen er søgt frem på kundenavnet, så minorlinjen er fundet ved søgningen og bliver stående under hovedlinjen,
    # når ＋/－ lukkes – efter SIGNED-rækken. Kun minorlinjer, der ikke er fundet ved søgningen, forsvinder.
    check(pg.locator('#rnRows tr.rn-minor:not([data-found])').count() == 0 and 'rn-signed' in pg.eval_on_selector(tr1, 'e=>e.nextElementSibling.className'),
          'Med lukket ＋ står SIGNED-rækken der stadig')
    print('4) Fravalgt vinder:')
    tr2 = f'#rnRows tr[data-rid="{rid[INST(2)]}"]'
    s2 = pg.inner_text(tr2 + ' td:nth-child(16)')
    check('Fravalgt' in s2 and f'Cisco: fornyet til {DK(NEXT[2])}' in s2 and 'Linjen er Fravalgt, men Cisco har en ny periode. Tjek, om fravalget eller Ciscos ordre er forkert.' in s2,
          f'Fravalgt + orange mærke og tekst ({s2!r})')
    check(pg.locator(tr2 + ' td:nth-child(16) .status--risk').count() == 1 and pg.locator(tr2 + ' td:nth-child(16) .status--lost').count() == 1,
          'Fravalgt er rødt (.status--lost), Cisco-mærket orange (.status--risk)')
    print('5) Brugeren vælger Booket på en Booket (Cisco)-linje:')
    pg.select_option(tr1 + ' select.rn-status', 'Booket'); pg.wait_for_timeout(1800)
    pg.fill('#rnQ', ''); pg.wait_for_timeout(800); pg.fill('#rnQ', NAME); pg.wait_for_timeout(1500)   # listen hentes igen
    s1 = pg.inner_text(tr1 + ' td:nth-child(16)')
    check('Booket (Cisco)' not in s1 and 'Booket' in s1, f'"(Cisco)" forsvinder, når brugeren vælger Booket ({s1[:80]!r})')
    print('6) Sådan regnes tallene:')
    pg.click('#rnTabs [data-tab=dash]'); pg.wait_for_timeout(1500)
    dash = pg.inner_text('#rnDash')
    check('Har Ciscos eksport en ny periode (SIGNED) for samme instans, der starter højst 30 dage efter slutdatoen – på samme eller en ny kontrakt – eller har Cisco selv fornyet linjen til en ny instans, der starter dagen efter, '
          'tæller linjen som Booket (Cisco), uden at Status på kunden ændres. Den nye periode tæller ikke for sig selv. '   # #257 del 2 (designspec afsnit 1)
          'Er linjen Fravalgt, forbliver den Fravalgt. Booket (Cisco) er ikke bookingomsætning.' in dash, 'Forklaringen har den aftalte sætning')
    check(not pg.errs, f'Ingen JavaScript-fejl ({pg.errs[:2]})')
    ctx.close()
    print('7) 375 px:')
    ctx, pg = browser(375)
    sw = pg.evaluate('document.documentElement.scrollWidth')
    check(sw <= 376, f'Siden ruller ikke vandret ({sw})')
    check(pg.locator('#rnRows tr.rn-signed').count() >= 1, 'SIGNED-rækken vises også på smal skærm')
    check(not pg.errs, f'Ingen JavaScript-fejl ({pg.errs[:2]})')
    ctx.close(); br.close()

print()
print('FEJL: ' + str(len(fails)) if fails else 'Alle kontroller bestået')
sys.exit(1 if fails else 0)
