"""#329 (v1.62.2): kortet "Cisco-prisstigning" på Min uge og importen af Ciscos prisliste i brugerfladen.
Tom tilstand "Ingen prisliste" (administrator får "Gå til Prisliste"), importkassen under Indstillinger → Prisliste (#347) (forhåndsvisning med antal,
Gem slået fra uden ikrafttrædelsesdato, Gem, aktiv prisliste), kortet (overskrift med datoen, undertekst, fem kolonner, "før <dato>",
ingen beløb), de fire sorteringsknapper (tastatur, aria-pressed, ens tal), klik på kunde -> "Grundlaget for <kunde>" (Escape, fokus
tilbage), "n linjer kunne ikke vurderes", "Vis kundens fornyelser i Fornyelsesoverblikket", Tilpas siden, tom tilstand "Ingen kunder får
en prisstigning", rettigheder (importen kun administrator) og 375 px uden vandret rulning.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data (TESTKUNDE … A/S,
opdigtede SKU'er og priser; Anna = administrator, Bo). Kør fra repo-roden: python tests/prisstigning_329_ui_test.py"""
import crm_login   # #183: testene logger ind som de opdigtede brugere
import sys, os, io, json, re, datetime, urllib.request, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import recon   # #336: standardperioden (i dag + 6 måneder)
from playwright.sync_api import sync_playwright

B = 'http://127.0.0.1:8765'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
op = crm_login.opener()
TOKEN = re.search(r"const T='([^']+)'", op.open(B + '/').read().decode()).group(1)
def call(method, path, data=None, profile='', raw=None, headers=None, opener=None):
    h = {'X-CRM-Token': TOKEN, **(headers or {})}
    if profile: h['X-CRM-Profile'] = urllib.parse.quote(profile)
    body = raw if raw is not None else (json.dumps(data).encode() if data is not None else None)
    req = urllib.request.Request(B + path, data=body, headers=h, method=method)
    try:
        with (opener or op).open(req, timeout=300) as r: return r.status, json.loads(r.read())
    except urllib.error.HTTPError as e: return e.code, json.loads(e.read() or b'{}')
ADMIN, BO = 'Anna', 'Bo'
if call('GET', '/api/renewal?view=all', profile=ADMIN)[1].get('total'):
    sys.exit('Testen kræver en tom database (start serveren i en mappe uden renewals.db).')
T = datetime.date.today()
D = lambda n: T + datetime.timedelta(days=n)
EFF = D(30)
dk = lambda d: d.strftime('%d-%m-%Y')
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
K = lambda s: 'TESTKUNDE %s 329 UI A/S' % s
# kunde, SKU, antal, udløb om dage
SVC = [(K('ALFA'), 'CON-UI-A', 2, 40), (K('BETA'), 'CON-UI-B', 1, 20), (K('GAMMA'), 'CON-UI-C', 10, 100), (K('UKENDT'), 'CON-UI-UKENDT', 1, 50)]
PRICES = [('CON-UI-A', 100, 125), ('CON-UI-B', 1000, 1100), ('CON-UI-C', 10, 12), ('CON-UI-SAME', 5, 5), ('', 1, 2)]
# Facit: total B (+100), A (+50), C (+20) · enheder C (10), A (2), B (1) · % A (25), C (20), B (10) · først B (+20), A (+40), C (+100)


def book(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, r in enumerate(rows):
        ws.write_row(5 + i, 0, [str(r.get(h, '')) for h in HDR])
    wb.close(); return b.getvalue()


def pricefile(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True})
    wb.add_worksheet('Products').write_row(0, 0, ['Product SKU'])
    ws = wb.add_worksheet('Services'); ws.write_row(0, 0, ['Published – blank cells mean change is not applicable'])
    ws.write_row(1, 0, [' Service SKU', ' EMEA Current GPL', ' EMEA Future GPL ', 'Prisstigning i %'])
    for i, r in enumerate(rows):
        ws.write_row(2 + i, 0, list(r))
    wb.close(); return b.getvalue()


print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
stc, _ = call('POST', '/api/users/access', {'id': emps[BO], 'teams': ['renewal'], 'is_admin': False, 'perms': {'home': 'view', 'renewal': 'view'}}, ADMIN)
rows = [{'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '83290%02d' % i, 'Status': 'ACTIVE', 'End Date': D(d).strftime('%d-%b-%Y'),
         'Start Date': D(d - 364).strftime('%d-%b-%Y'), 'PAK/Serial Number': 'FPUI%04d' % i, 'Instance Number': str(8329000 + i), 'Service SKU': sku,
         'Service Level/Offer Type': 'SNT', 'End Customer ID': str(83290 + i), 'End Customer Name': cust, 'Item Type': 'CHASSIS', 'Major/Minor': 'Major',
         'Quantity': str(q)} for i, (cust, sku, q, d) in enumerate(SVC)]
s1, pv = call('POST', '/api/ccwr/preview', raw=book(rows), profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
s2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'}, ADMIN)
check((s1, s2, stc) == (200, 200, 200), f'CCW-R Services indlæst ({s1}, {s2}, {stc})')
PF = pricefile(PRICES)
os.makedirs('tdb', exist_ok=True)
PATH = os.path.abspath('tdb/prisliste_329_ui.xlsx')
open(PATH, 'wb').write(PF)
H = call('GET', '/api/home?' + urllib.parse.urlencode({'me': '', 'focus': ''}), profile=ADMIN)[1]
check((H.get('pricerise') or {}).get('state') == 'nolist', '/api/home: kortet siger "nolist" uden prisliste')

print('1) Rettigheder: importen kun for administrator')
st, _ = call('POST', '/api/prisliste/kontrol', raw=PF, profile=BO)
check(st == 403, f'Bo (ikke administrator) får 403 på kontrollen ({st})')
st, _ = call('POST', '/api/prisliste/gem', raw=PF, profile=BO)
check(st == 403, f'Bo (ikke administrator) får 403 på Gem ({st})')
check(call('GET', '/api/home/prisstigning?key=x', profile=BO)[0] in (200, 404), 'Bo med Se på Fornyelsesoverblik må se grundlaget')

with sync_playwright() as p:
    br = p.chromium.launch()
    ctx = crm_login.browser_context(br, viewport={'width': 1400, 'height': 900})
    ctx.add_init_script("if(!sessionStorage.getItem('t')){sessionStorage.setItem('t','1');localStorage.setItem('crm_me',%s);localStorage.setItem('crm_home_scope','team')}" % json.dumps(ADMIN))
    pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    def go_home():
        crm_login.nav(pg, '#homePanel'); pg.wait_for_function("document.querySelector('#homePriceCard') && !document.querySelector('#homePriceCard').hidden && document.querySelector('#homePriceBody').innerHTML.trim()", timeout=30000); pg.wait_for_timeout(400)
    pg.goto(B + '/#homePanel'); pg.wait_for_timeout(800); go_home()

    print('2) Min uge uden prisliste:')
    body = pg.inner_text('#homePriceBody')
    check('Ingen prisliste' in body and pg.is_visible('[data-pr-goimport]'), f'Tom tilstand "Ingen prisliste" med "Gå til Prisliste" (#347) ({body!r})')
    seq = pg.eval_on_selector_all('#homeLayout>[data-hcard]', 'x=>x.filter(e=>!e.hidden&&!e.hasAttribute("data-uhidden")).map(e=>e.dataset.hcard)')
    check('pricerise' in seq and seq.index('pricerise') == seq.index('topcust') + 1, f'Kortet står lige efter Mine største åbne kunder ({seq})')
    pg.click('[data-pr-goimport]'); pg.wait_for_timeout(1200)
    check(pg.is_visible('#prBlock') and pg.evaluate("document.activeElement&&document.activeElement.id") == 'prDrop'
          and pg.get_attribute('#settingsTabs [data-tab="pris"]', 'aria-selected') == 'true', 'Knappen fører til importkassen i fanen Prisliste (#347, fokus på feltet)')
    check(pg.inner_text('#prBlockH') == 'Cisco-prisstigning · varslede prisændringer', 'Kassens overskrift er "Cisco-prisstigning · varslede prisændringer" (#347)')

    print('3) Import af prislisten:')
    pg.set_input_files('#prFile', PATH); pg.wait_for_selector('#prSave', timeout=30000)
    prev = pg.inner_text('#prPrev')
    check('Forhåndsvisning' in prev and '5 rækker' in prev and '4 Service SKU' in prev and '3 stiger' in prev and '1 uændret' in prev and '1 ugyldige' in prev,
          f'Forhåndsvisningen med antal ({prev!r})')
    check(pg.is_disabled('#prSave') and 'mangler' in prev, 'Gem er slået fra uden ikrafttrædelsesdato')
    pg.fill('#prDate', dk(EFF)); pg.press('#prDate', 'Tab'); pg.wait_for_function("document.querySelector('#prSave')&&!document.querySelector('#prSave').disabled", timeout=30000)
    check(dk(EFF) in pg.inner_text('#prPrev'), 'Datoen står i forhåndsvisningen, og Gem kan trykkes')
    pg.click('#prSave'); pg.wait_for_function("document.querySelector('#prMsg').textContent.includes('gemt')", timeout=30000)
    check('Prislisten er gemt' in pg.inner_text('#prMsg') and 'Aktiv prisliste' in pg.inner_text('#prActive') and dk(EFF) in pg.inner_text('#prActive'), 'Gemt – aktiv prisliste vises')
    check('125' not in pg.inner_text('#prBlock') and '1.100' not in pg.inner_text('#prBlock'), 'Ingen priser i importkassen')

    print('4) Kortet:')
    pg.goto(B + '/#homePanel'); pg.wait_for_timeout(500); go_home()
    MON = ['januar', 'februar', 'marts', 'april', 'maj', 'juni', 'juli', 'august', 'september', 'oktober', 'november', 'december']
    check(pg.inner_text('#homePriceH') == f'Cisco-prisstigning {EFF.day}. {MON[EFF.month - 1]} {EFF.year}', f"Overskrift med ikrafttrædelsesdatoen ({pg.inner_text('#homePriceH')!r})")
    sub = pg.inner_text('#homePriceSub')
    check('Åbne servicefornyelser med udløb ' + dk(T) + ' – ' + dk(recon.add_months(T, 6)) + ' (i dag + 6 måneder)' in sub and 'Prisliste indlæst ' + dk(T) in sub and 'Services-filen' in sub, f'Undertekst ({sub!r})')
    heads = pg.eval_on_selector_all('#homePriceBody thead th', 'x=>x.map(e=>e.textContent)')
    check(heads == ['Kunde', 'Næste udløb', 'Berørte enheder', 'Stigning', 'Serviceansvarlig'], f'Kolonner ({heads})')
    names = lambda: [x.replace('TESTKUNDE ', '').replace(' 329 UI A/S', '') for x in pg.eval_on_selector_all('#homePriceBody .pr329-cust', 'x=>x.map(e=>e.textContent)')]
    check(names() == ['BETA', 'ALFA', 'GAMMA'], f'Standard: størst samlet stigning ({names()})')
    btns = pg.eval_on_selector_all('#homePriceSort button', 'x=>x.map(e=>[e.textContent,e.getAttribute("aria-pressed")])')
    check(btns == [['Størst samlet stigning', 'true'], ['Flest berørte enheder', 'false'], ['Højeste stigning i %', 'false'], ['Udløber først', 'false']], f'Fire sorteringsknapper ({btns})')
    txt = pg.inner_text('#homePriceBody')
    check('+25,0 %' in txt and '+10,0 %' in txt and '+20,0 %' in txt and 'før ' in txt, 'Stigning i % og mærket "før <dato>" (BETA udløber før prisændringen)')
    check(not re.search(r'\b(125|1\.100|1100|USD|DKK|kr\.)\b', txt), 'Ingen beløb eller priser på kortet')
    rows_before = pg.eval_on_selector_all('#homePriceBody tbody tr', 'x=>x.map(e=>e.innerText).sort()')
    pg.focus('#homePriceSort [data-pr-sort="units"]'); pg.keyboard.press('Enter'); pg.wait_for_timeout(200)
    check(names() == ['GAMMA', 'ALFA', 'BETA'] and pg.get_attribute('#homePriceSort [data-pr-sort="units"]', 'aria-pressed') == 'true'
          and pg.evaluate("document.activeElement.dataset.prSort") == 'units', f'Tastatur: Flest berørte enheder ({names()}), fokus bliver på knappen')
    pg.keyboard.press('Tab'); pg.keyboard.press('Enter'); pg.wait_for_timeout(200)
    check(names() == ['ALFA', 'GAMMA', 'BETA'], f'Højeste stigning i % ({names()})')
    pg.click('#homePriceSort [data-pr-sort="first"]'); pg.wait_for_timeout(200)
    check(names() == ['BETA', 'ALFA', 'GAMMA'], f'Udløber først ({names()})')
    check(pg.eval_on_selector_all('#homePriceBody tbody tr', 'x=>x.map(e=>e.innerText).sort()') == rows_before, 'Tallene er ens uanset sortering')
    check('Sorteret efter' in pg.inner_text('#homePriceLive'), 'Skiftet læses op')
    foot = pg.inner_text('#homePriceFoot')
    check('1 linje kunne ikke vurderes' in foot, f'Under listen: "1 linje kunne ikke vurderes" ({foot!r})')
    os.makedirs('shots', exist_ok=True); pg.locator('#homePriceCard').screenshot(path='shots/prisstigning_329_kort.png')

    print('5) Grundlaget for en kunde:')
    pg.click('#homePriceBody .pr329-cust >> text=' + K('ALFA')); pg.wait_for_selector('#prBasisDlg[open] table', timeout=30000)
    check(pg.inner_text('#prBasisTitle') == 'Grundlaget for ' + K('ALFA'), 'Vinduets overskrift')
    dh = pg.eval_on_selector_all('#prBasisDlg thead th', 'x=>x.map(e=>e.textContent)')
    check(dh == ['Instans', 'Serienummer', 'Produkt', 'Service SKU', 'Antal', 'Slutdato', 'Stigning i %', 'Før/efter prisændringen', 'Kendt quoteudløb'], f'Kolonner ({dh})')
    dt = pg.inner_text('#prBasisDlg')
    check('CON-UI-A' in dt and '+25,0 %' in dt and 'Efter ' in dt and not re.search(r'\b(125|USD)\b', dt), 'Linjen med SKU, % og "efter" – ingen priser')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(300)
    check(not pg.is_visible('#prBasisDlg') and 'ALFA' in pg.evaluate("document.activeElement.textContent"), 'Escape lukker, fokus tilbage på kunden')

    print('6) Ikke vurderet:')
    pg.click('#homePriceFoot [data-pr-key]'); pg.wait_for_selector('#prBasisDlg[open] table', timeout=30000)
    dt = pg.inner_text('#prBasisDlg')
    check(pg.inner_text('#prBasisTitle') == 'Linjer, der ikke kunne vurderes' and 'CON-UI-UKENDT' in dt and 'findes ikke i prislisten' in dt, 'Linjen med årsag')
    pg.click('#prBasisDlg .fun-dlg-foot [data-pr-close]'); pg.wait_for_timeout(300)

    print('7) Vis kundens fornyelser:')
    pg.click('#homePriceBody .pr329-cust >> text=' + K('GAMMA')); pg.wait_for_selector('#prBasisDlg[open] [data-pr-go]', timeout=30000)
    pg.click('#prBasisDlg [data-pr-go]'); pg.wait_for_timeout(2500)
    rn = pg.eval_on_selector_all('#rnRows tr[data-rid]:not(.rn-minor)', 'x=>x.map(e=>e.innerText)')
    check(pg.is_visible('#renewalPanel') and len(rn) == 1 and K('GAMMA') in rn[0], f'Fornyelsesoverblikket viser kundens linje ({len(rn)})')

    print('8) Tilpas siden og 375 px:')
    L = call('GET', '/api/me/layout?page=home', profile=ADMIN)[1]
    lab = {c.get('key'): c.get('label') for c in L.get('cards', [])} if isinstance(L.get('cards'), list) else {}
    check(lab.get('pricerise') == 'Cisco-prisstigning' or 'pricerise' in json.dumps(L), 'Kortet kan flyttes/skjules i Tilpas siden')
    pg.set_viewport_size({'width': 375, 'height': 800}); pg.goto(B + '/#homePanel'); pg.wait_for_timeout(500); go_home()
    sw = pg.evaluate('document.documentElement.scrollWidth')
    check(sw <= 375, f'375 px: ingen vandret rulning ({sw})')
    hb = pg.evaluate("Math.round(document.querySelector('#homePriceSort button').getBoundingClientRect().height)")
    check(hb >= 44 and pg.is_visible('#homePriceBody .pr329-cust'), f'375 px: knapperne er mindst 44 px høje ({hb})')
    pg.locator('#homePriceCard').screenshot(path='shots/prisstigning_329_375.png')
    pg.set_viewport_size({'width': 1400, 'height': 900})

    print('9) Ingen kunder får en prisstigning:')
    PF2 = pricefile([('CON-UI-ANDEN', 10, 11)])
    s, pr = call('POST', '/api/prisliste/kontrol', raw=PF2, profile=ADMIN, headers={'X-Price-Effective': dk(EFF)})
    s2, _ = call('POST', '/api/prisliste/gem', raw=PF2, profile=ADMIN, headers={'X-Price-Effective': dk(EFF), 'X-Price-Check': pr.get('token', '')})
    s3, r409 = call('POST', '/api/prisliste/gem', raw=PF2, profile=ADMIN, headers={'X-Price-Effective': dk(EFF), 'X-Price-Check': pr.get('token', '')})
    check((s, s2, s3) == (200, 200, 409) and r409.get('preview', {}).get('token'), f'API: kontrol, gem og 409 ved forældet forhåndsvisning ({s}, {s2}, {s3})')
    pg.goto(B + '/#homePanel'); pg.wait_for_timeout(500); go_home()
    check('Ingen kunder får en prisstigning i perioden' in pg.inner_text('#homePriceBody'), 'Tom tilstand "Ingen kunder får en prisstigning i perioden"')
    check('4 linjer kunne ikke vurderes' in pg.inner_text('#homePriceFoot'), 'Linjerne med ukendt SKU tælles som ikke vurderet')
    check(not errs, f'Ingen JavaScript-fejl ({errs[:2]})')
    br.close()

print()
print('ALT OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
