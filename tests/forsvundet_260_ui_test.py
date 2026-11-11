"""#260: "Forsvundet hos Cisco" i brugerfladen (designspec issuecomment-6760626609 med ejerens svar 10-11-2026).
Mærket "Forsvundet hos Cisco – afklar" (orange) med "Sidst med i Ciscos eksport …", den grå linje efter Booket, Cisco-status
"sidst set …", Kategori "Forsvundet hos Cisco" (antal = listen), boksen i historikken, "Sådan regnes tallene", forhåndsvisningens
kolonne "Slutdatoer i filen" og advarsel (følger Line Category, importen kan gennemføres), fast tekst, Datakilder med filer og
dækningsmærke, Datakontrol kontrol 4-linket (tal = listen), ét udtryk i Cisco-visningerne, tastatur og 375 px.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE ALFA/BETA/GAMMA UI A/S; Anna = administrator). Kør fra repo-roden: python tests/forsvundet_260_ui_test.py"""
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
NEED = datetime.date(T.year - 1, T.month, min(T.day, 28)) if (T.month, T.day) == (2, 29) else T.replace(year=T.year - 1)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
CUST = {'2961': 'TESTKUNDE ALFA UI A/S', '2962': 'TESTKUNDE BETA UI A/S', '2963': 'TESTKUNDE GAMMA UI A/S'}


def svc(inst, end, **kw):
    cust = inst[:4]
    d = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '929' + inst[3:], 'Status': 'ACTIVE', 'End Date': F(end),
         'Start Date': F(end - D(364)), 'PAK/Serial Number': 'FOCU' + inst, 'Instance Number': inst, 'Service SKU': 'CON-SNT-C9300',
         'Service Level/Offer Type': 'SNT', 'End Customer ID': cust, 'End Customer Name': CUST[cust], 'Item Type': 'CHASSIS',
         'Major/Minor': 'Major', 'Quantity': '1'}
    d.update(kw)
    return d


A1 = svc('296101', T - D(60)); K1 = svc('296102', T - D(100))
B1 = svc('296201', T + D(60)); K2 = svc('296202', T + D(100))
G1 = svc('296301', T + D(200))


def blob(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, r in enumerate(rows):
        ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
    wb.close(); return b.getvalue()


def ccwr(rows, name):
    st, pv = call('POST', '/api/ccwr/preview', raw=blob(rows), headers={'X-Filename': name})
    st2, cf = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': name, 'force_category': 'service'})
    return st == st2 == 200


print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps['Anna'], 'teams': ['renewal'], 'is_admin': True})
ok = ccwr([A1, K1, B1, K2, G1], 'CCWR_Service_foer.xlsx') and ccwr([K1, K2, G1], 'CCWR_Service_efter.xlsx')
by = {r['instance']: r for r in api(view='all')['rows']}
check(ok and by.get('296101', {}).get('gone') and by.get('296201', {}).get('gone'), f'A1 og B1 er forsvundet ({sorted(k for k, v in by.items() if v.get("gone"))})')
rid = {i: r['rid'] for i, r in by.items()}
os.makedirs('tdb', exist_ok=True); os.makedirs('shots', exist_ok=True)
FILE = os.path.abspath('tdb/CCWR_Service_kort_260.xlsx')
open(FILE, 'wb').write(blob([K2, G1]))

with sync_playwright() as p:
    br = p.chromium.launch()
    def browser(width=1600):
        ctx = crm_login.browser_context(br, viewport={'width': width, 'height': 900})
        ctx.add_init_script("if(!sessionStorage.getItem('crm260')){localStorage.setItem('crm_show_collection_modules','1');localStorage.setItem('crm.renewal.tab',JSON.stringify('all'));localStorage.setItem('crm_me','Anna');sessionStorage.setItem('crm260','1')}")
        pg = ctx.new_page(); pg.errs = []; pg.on('pageerror', lambda e: pg.errs.append(str(e)))
        pg.goto(B); pg.wait_for_timeout(1200)
        return ctx, pg
    def overview(pg):
        crm_login.nav(pg, '#renewalPanel')
        pg.wait_for_function("document.querySelectorAll('#rnTabs [data-tab=all]').length>0", timeout=30000)
        if pg.get_attribute('#rnTabs [aria-selected=true]', 'data-tab') != 'all': pg.click('#rnTabs [data-tab=all]')
        pg.wait_for_function("document.querySelectorAll('#rnRows tr[data-rid]').length>0", timeout=30000)
        pg.wait_for_timeout(600)
    tr = lambda i: f'#rnRows tr[data-rid="{rid[i]}"]'
    ctx, pg = browser(); overview(pg)

    print('1) Mærket i "Status på kunden":')
    cell = pg.locator(tr('296101') + ' td:has(.rn-gone)')
    txt = cell.inner_text() if cell.count() else ''
    check(cell.count() == 1 and 'Ikke behandlet' in txt and 'Forsvundet hos Cisco – afklar' in txt
          and f'Sidst med i Ciscos eksport {DK(T)}. Sæt Booket eller Fravalgt.' in txt, f'A1: orange mærke og hjælpetekst ({txt!r})')
    check(pg.locator(tr('296101') + ' .rn-gone.crm-status.status--risk').count() == 1, 'Mærket bruger .status--risk (orange)')
    check(pg.locator(tr('296201') + ' .rn-gone').count() == 1, 'B1 (slutdato i fremtiden, FYRR) har samme mærke')
    check(pg.locator(tr('296102') + ' .rn-gone').count() == 0, 'K1 (med i eksporten) har intet mærke')
    order = pg.eval_on_selector(tr('296101') + ' td:has(.rn-gone)', "e=>{const t=e.innerText;return [t.indexOf('Ikke behandlet'),t.indexOf('Forsvundet'),t.indexOf('Sidst med')]}")
    check(order[0] < order[1] < order[2], f'Oplæsningsrækkefølge: status, mærke, hjælpetekst ({order})')
    fs = pg.eval_on_selector(tr('296101') + ' .rn-gone + .rn-cisco-help', 'e=>parseFloat(getComputedStyle(e).fontSize)')
    check(fs >= 12, f'Hjælpeteksten er mindst 12 px ({fs})')

    print('2) Kategori "Forsvundet hos Cisco" (antal = listen):')
    opt = pg.eval_on_selector('#rnView', "s=>{const o=[...s.options].find(x=>x.value==='gone');return o?o.textContent:''}")
    check('Forsvundet hos Cisco' in opt and '2' in opt, f'Valget findes med antal ({opt!r})')
    setv = "v=>{const s=document.getElementById('rnView');s.value=v;s.dispatchEvent(new Event('change',{bubbles:true}))}"   # Kategori står i filterpanelet (Mere)
    pg.evaluate(setv, 'gone'); pg.wait_for_timeout(1500)
    shown = pg.eval_on_selector_all('#rnRows tr[data-rid]', 'x=>x.map(e=>e.dataset.rid)')
    check(sorted(shown) == sorted([str(rid['296101']), str(rid['296201'])]), f'Listen viser de 2 linjer ({shown})')
    pg.evaluate(setv, ''); pg.wait_for_timeout(1200)

    print('3) Historikboksen:')
    pg.evaluate("k=>window.crmHistoryOpen('line',k,'','Test')", 'I:296101')
    pg.wait_for_selector('#histGone', timeout=15000)
    hg = pg.inner_text('#histGone')
    check('Forsvundet hos Cisco' in hg and f'Linjen var ikke med i Ciscos komplette eksport {DK(T)} (CCWR_Service_efter.xlsx).' in hg
          and f'Sidst med {DK(T)}.' in hg and 'Kommer linjen igen i en eksport, forsvinder mærket af sig selv.' in hg, f'Boksen ({hg!r})')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(300)

    print('4) "Sådan regnes tallene":')
    check('står som "Forsvundet hos Cisco – afklar" og tæller som åben, til I sætter Booket eller Fravalgt – højst 12 måneder efter slutdatoen'
          in pg.evaluate('document.getElementById("rnHowto").innerText'), 'Den nye sætning')
    check(not pg.errs, f'Ingen JavaScript-fejl ({pg.errs[:2]})')
    ctx.close()

    print('5) Afklaret – Booket:')
    st, _ = call('POST', '/api/renewal/edit', {'rids': [rid['296101']], 'field': 'customer_status', 'value': 'Booket', 'reason': 'Testårsag (opdigtet)',
                                                 'build': api(view='all')['build']})
    ctx, pg = browser(); overview(pg)
    by = {r['instance']: r for r in api(view='all')['rows']}; rid.update({i: r['rid'] for i, r in by.items()})
    t5 = pg.inner_text(tr('296101') + ' td:has(.rn-cisco-help)') if pg.locator(tr('296101') + ' td:has(.rn-cisco-help)').count() else ''
    check(st == 200 and pg.locator(tr('296101') + ' .rn-gone').count() == 0 and f'Forsvundet hos Cisco · sidst med {DK(T)}' in t5,
          f'Intet orange mærke, grå linje tilbage ({st}, {t5!r})')
    check(not pg.errs, f'Ingen JavaScript-fejl ({pg.errs[:2]})')

    print('6) Datakontrol kontrol 4 → Fornyelsesoverblikket:')
    crm_login.nav(pg, '#settingsPanel'); pg.click('#settingsTabs [data-tab="data"]')
    pg.wait_for_selector('#dkBlock .dk-item[data-dk="4"]', timeout=30000)
    link = pg.locator('#dkBlock .dk-item[data-dk="4"] a[data-dk-go]', has_text='Forsvundet hos Cisco – afklar')
    lt = link.inner_text() if link.count() else ''
    check(link.count() == 1 and lt.strip().endswith('1'), f'Linket "Vis \\"Forsvundet hos Cisco – afklar\\" i Fornyelsesoverblikket · 1" ({lt!r})')
    t4 = pg.inner_text('#dkBlock .dk-item[data-dk="4"]')
    check('"Forsvundet hos Cisco"' in t4 and 'Ikke i seneste eksport' not in t4, 'Ét udtryk i kontrol 4')
    link.focus(); pg.keyboard.press('Enter')
    pg.wait_for_function("document.querySelectorAll('#rnRows tr[data-rid]').length===1", timeout=20000)
    shown = pg.eval_on_selector_all('#rnRows tr[data-rid]', 'x=>x.map(e=>e.dataset.rid)')
    check(shown == [str(rid['296201'])], f'Tallet = listen (B1) ({shown})')
    check(not pg.errs, f'Ingen JavaScript-fejl ({pg.errs[:2]})')

    print('7) Datakilder:')
    crm_login.nav(pg, '#settingsPanel'); pg.click('#settingsTabs [data-tab="data"]')
    pg.wait_for_selector('#ccwrSources .ccwr-files', timeout=30000)
    src = pg.inner_text('#ccwrSources')
    check('3 linjer fra 1 fil' in src and 'CCWR_Service_efter.xlsx' in src and f'slutdatoer {DK(T - D(100))} – {DK(T + D(200))}' in src
          and f'Går ikke 12 måneder tilbage – tidligste slutdato {DK(T - D(100))}' in src, f'Service: filer, antal, slutdatoer og dækningsmærke ({src[:400]!r})')

    print('8) Forhåndsvisningen:')
    pg.set_input_files('#ccwrFile', FILE); pg.wait_for_selector('#ccwrConfirm', timeout=30000)
    pg.check('input[name="ccwrCat"][value="service"]'); pg.wait_for_timeout(200)
    tbl = pg.inner_text('#ccwrCatTbl')
    check('Slutdatoer i filen' in tbl and f'{DK(T + D(100))} – {DK(T + D(200))}' in tbl, f'Kolonnen "Slutdatoer i filen" ({tbl!r})')
    w = pg.inner_text('#ccwrCover')
    check('Filen går ikke 12 måneder tilbage (Service).' in w and f'Den tidligste slutdato i filen er {DK(T + D(100))}.' in w
          and f'skal filen gå tilbage til {DK(NEED)}' in w and '1 gemt linje med slutdato mellem' in w
          and 'De bliver vist som "Forsvundet hos Cisco – afklar" i Fornyelsesoverblikket.' in w
          and 'Du kan godt importere filen alligevel.' in w, f'Advarslen ({w!r})')
    check(pg.get_attribute('#ccwrCover .notice', 'role') == 'note', 'Advarslen har role="note"')
    pg.check('input[name="ccwrCat"][value="subscription"]'); pg.wait_for_timeout(200)
    check(pg.inner_text('#ccwrCover').strip() == '', 'Følger Line Category: ingen advarsel for Subscriptions')
    pg.check('input[name="ccwrCat"][value="service"]'); pg.wait_for_timeout(200)
    fixed = pg.inner_text('#ccwrPreview')
    check('De markeres "Forsvundet hos Cisco". Udløbne linjer fra de seneste 12 måneder bliver i Fornyelsesoverblikket, til de er afklaret.' in fixed,
          'Den faste tekst nederst')
    check(pg.is_enabled('#ccwrConfirm'), 'Importen standses ikke (knappen kan bruges)')
    pg.click('#ccwrCancel'); pg.wait_for_timeout(500)
    check(not pg.errs, f'Ingen JavaScript-fejl ({pg.errs[:2]})')

    print('9) Cisco Service – ét udtryk:')
    crm_login.nav(pg, '#ciscoServicePanel'); pg.wait_for_selector('#ccwr_service_stale', timeout=30000)
    opts = pg.eval_on_selector('#ccwr_service_stale', 's=>[...s.options].map(o=>o.textContent)')
    check('Forsvundet hos Cisco' in opts and not any('Ikke i seneste eksport' in o for o in opts), f'Filteret ({opts})')
    check('Ikke i seneste eksport' not in pg.inner_text('#ciscoServicePanel'), 'Ingen "Ikke i seneste eksport" på siden')
    ctx.close()

    print('10) 375 px:')
    ctx, pg = browser(375); overview(pg)
    sw = pg.evaluate('document.documentElement.scrollWidth')
    check(sw <= 376, f'Siden ruller ikke vandret ({sw})')
    fs = pg.eval_on_selector_all('.rn-gone, .rn-gone + .rn-cisco-help', 'x=>x.length?Math.min(...x.map(e=>parseFloat(getComputedStyle(e).fontSize))):0')
    check(fs >= 12, f'Mærke og hjælpetekst vises, mindst 12 px ({fs})')
    pg.screenshot(path='shots/forsvundet_260_375.png')
    check(not pg.errs, f'Ingen JavaScript-fejl ({pg.errs[:2]})')
    ctx.close(); br.close()

print()
print('FEJL: ' + str(len(fails)) if fails else 'Alle kontroller bestået')
sys.exit(1 if fails else 0)
