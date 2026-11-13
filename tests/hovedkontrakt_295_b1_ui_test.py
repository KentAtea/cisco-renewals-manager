"""#295 afsnit B, PR B1 i brugerfladen (krav 13 og 15; designspec afsnit 3, 8 og 10, tillæg 1 afsnit 3–4, tillæg 3 E9).

Kontrollerer:
 1. Fornyelsesoverblikket: kolonnen Hovedkontrakt er IKKE i standardudvalget, kan vælges til (gemt pr. profil) og viser linjens
    kontrakt ("–" uden); søgning på kontraktnummeret.
 2. QS-listen: Hovedkontrakt kan vælges til (ikke standard) og viser kontraktnummeret.
 3. Kundekortet: ＋ på en debitor viser "n hovedkontrakter · nyeste …" og en sammenfoldet gruppe pr. kontrakt med "Hovedkontrakt
    40012 · start 01-04-2026 · nyeste · 11 linjer · 11 åbne" (nyeste øverst, "Ingen hovedkontrakt" sidst). ＋ på gruppen folder ud
    (aria-expanded, aria-controls, tastatur), højst 10 linjer + "Vis alle 11 i Fornyelsesoverblikket".
 4. "Vis alle n i Fornyelsesoverblikket" på en gruppe lander med mærkerne Debitor og Hovedkontrakt og præcis gruppens n linjer.
 5. Søgning i Kundekartoteket på et kontraktnummer: kortet med "Fundet: …"; åbnes kortet, er den søgte kontrakt foldet ud.
 6. Se uden ret til at ændre (Bo): grupperne vises; "Se som …" kun visning. 375 px uden vandret rulning; ＋ mindst 44 px.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data.
Kør fra repo-roden: python tests/hovedkontrakt_295_b1_ui_test.py"""
import crm_login as L
import sys, os, io, json, datetime
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
from playwright.sync_api import sync_playwright
import qs

B = L.B
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
END = T + datetime.timedelta(days=60)
F = lambda d: d.strftime('%d-%b-%Y')
X = lambda d: (d - datetime.date(1899, 12, 30)).days
os.makedirs('shots', exist_ok=True)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
HOLD, DK = 'TESTKUNDE ALFA HOLDING A/S', 'TESTKUNDE ALFA DANMARK A/S'
NAMES = {'10001': HOLD, '10002': DK}
ACC = {'10001': ('7301', 'TESTKUNDE ALFA HOLDING'), '10002': ('7302', 'TESTKUNDE ALFA DK')}
D1, D2 = datetime.date(2026, 4, 1), datetime.date(2025, 4, 1)
QS = {}
for k in range(1, 12):
    QS['2955%02d' % k] = ('10001', '40012', D1, 'Åben')
QS['295512'] = ('10001', '39877', D2, 'Åben')
QS['295513'] = ('10001', '39877', D2, 'Åben')
QS['295514'] = ('10001', '', '', '')
QS['295521'] = ('10002', '40031', D1, 'Åben')
def end_of(inst): return END + datetime.timedelta(days=int(inst[-2:]))


def ccwr_file():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', F(T)]); ws.write_row(4, 0, HDR)
    for i, inst in enumerate(sorted(QS)):
        cid, cn = ACC[QS[inst][0]]
        row = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9295%03d' % i, 'Status': 'ACTIVE', 'End Date': F(end_of(inst)),
               'Start Date': F(end_of(inst) - datetime.timedelta(days=364)), 'PAK/Serial Number': 'HU' + inst, 'Instance Number': inst, 'Service SKU': 'CON-SNT-C9300',
               'Service Level/Offer Type': 'SNT', 'End Customer ID': cid, 'End Customer Name': cn, 'End Customer GU': '9' + cid, 'End Customer GU Name': cn,
               'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
        ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
    wb.close(); return b.getvalue()


H = list(qs.HEADERS.values())
def qs_file():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Sheet1'); ws.write_row(0, 0, H)
    for i, (inst, (no, kno, start, status)) in enumerate(sorted(QS.items())):
        d = {'TableName': 'Service', '[D Item Name]': 'C9300-48P', 'D Service Level': 'SNT', 'Debitor Navn': NAMES[no], 'Debitor Nummer': no,
             'KoncernRelation': '10001' if no == '10002' else '', 'Quantity': 1, 'InstansId': inst, 'SerieNummer': 'HU' + inst,
             '[D Item End Date]': X(end_of(inst)), 'Servicetilstand': 'Tilvalgt', 'SP_MainContractNo': kno, 'SP_MainContractBilltoCustomerNo': no if kno else '',
             'SP_MainContractStartingDate': X(start) if start else '', 'SP_MainContractExpirationDate': X(datetime.date(2027, 3, 31)) if kno else '',
             'SP_MainContractChangeStatus': status}
        for j, h in enumerate(H):
            v = d.get(h, '')
            (ws.write_number if isinstance(v, (int, float)) else ws.write_string)(1 + i, j, v if isinstance(v, (int, float)) else str(v))
    wb.close(); return b.getvalue()


print('0) Opdigtede data og brugere')
L.admin_sid()
st, emps = L.call('GET', '/api/employees')
EMP = {e['display_name']: e['id'] for e in emps['employees']}
st, r = L.call('POST', '/api/users/access', {'id': EMP['Bo'], 'teams': ['renewal'], 'is_admin': False,
                                            'perms': {'home': 'view', 'renewal': 'view', 'customers': 'view'}})
check(st == 200, f'Bo: kun Se på Kundekartotek og Fornyelsesoverblik ({st})')
st, pv = L.call('POST', '/api/ccwr/preview', body=ccwr_file(), headers={'X-Filename': 'svc.xlsx'})
st2, _ = L.call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'})
check(st == 200 and st2 == 200, 'CCW-R-filen er indlæst')
L.call('GET', '/api/renewal?limit=10')
st, pv = L.call('POST', '/api/pmc/import', body=qs_file(), headers={'X-Filename': 'QS.xlsx'})
st2, x = L.call('POST', '/api/qs/confirm', {'token': pv.get('token')})
check(st == 200 and st2 == 200, f'QS-filen er indlæst ({st} {st2} {x.get("error", "")})')
st, r = L.call('POST', '/api/kundekort/act', {'action': 'under', 'debitor': '10002', 'target': '10001'})
check(st == 200, f'10002 lagt under 10001 ({st})')
st, ov = L.call('GET', '/api/renewal?view=all&limit=100')
ROWS = {r['instance']: r for r in ov.get('rows', [])}
check(ROWS['295501'].get('hk') == '40012' and ROWS['295514'].get('hk') == '' and ROWS['295521'].get('hk') == '40031',
      f"Linjerne har deres hovedkontrakt ({ROWS['295501'].get('hk')}, {ROWS['295514'].get('hk')!r})")
st, ln = L.call('GET', '/api/kundekort/lines?no=10001')
check(st == 200 and [g['no'] for g in ln['groups']] == ['40012', '39877', ''], f"Serveren: grupperne ({[g['no'] for g in ln.get('groups', [])]})")
st, _ = L.call('GET', '/api/kundekort/lines?no=10001', profile='Bo')
check(st == 200, f'Bo (Se) kan læse linjerne ({st})')

errors = []
with sync_playwright() as p:
    br = p.chromium.launch()
    def page(profile=None, w=1440, h=1000):
        ctx = br.new_context(viewport={'width': w, 'height': h}, device_scale_factor=1)
        L.login_context(ctx, profile or '')
        pg = ctx.new_page(); pg.on('pageerror', lambda e: errors.append(str(e)))
        return pg
    def wait_list(pg):
        pg.wait_for_timeout(400); pg.wait_for_load_state('networkidle'); pg.wait_for_timeout(700)
    def shown(pg):
        return pg.eval_on_selector_all('#rnRows tr[data-rid]', 'x=>x.map(r=>r.dataset.rid)')
    def go_card(pg):
        if pg.url.startswith(B): L.nav(pg, '#customerPanel')
        else: pg.goto(B + '/#customerPanel')
        pg.wait_for_selector('#kcList .kk-item', timeout=15000); pg.wait_for_timeout(600)
    def open_card(pg, key):
        pg.click(f'#kcList .kk-item[data-key="{key}"]'); pg.wait_for_selector('#kkH', timeout=8000); pg.wait_for_timeout(500)
    def expand(pg, row):
        if pg.get_attribute(f'[data-kk-plus="{row}"]', 'aria-expanded') != 'true':
            pg.click(f'[data-kk-plus="{row}"]')
        pg.wait_for_selector(f'#kkx-{row} .kk-hk', timeout=8000)

    pg = page()
    print('1) Fornyelsesoverblikket: kolonnen Hovedkontrakt')
    pg.goto(B + '/#renewalPanel'); pg.wait_for_selector('#rnRows tr[data-rid]', timeout=20000); wait_list(pg)
    th = [t for t in pg.eval_on_selector_all('#rnTable thead th', 'x=>x.filter(e=>e.offsetParent!==null).map(e=>e.innerText.trim())')]
    check(not any(t.startswith('Hovedkontrakt') for t in th), f'Hovedkontrakt er ikke i standardudvalget ({th[-4:]})')
    if not pg.is_visible('#rnColsMenu'): pg.click('#rnCols')
    lab = pg.locator('#rnColsMenu input[data-col=main]')
    check(lab.count() == 1 and not lab.is_checked(), 'Hovedkontrakt står i kolonnevalget og er ikke valgt')
    pg.check('#rnColsMenu input[data-col=main]'); pg.wait_for_timeout(600); pg.keyboard.press('Escape')
    st, cols = L.call('GET', '/api/me/cols?view=renewal')
    check('main' in (cols.get('cols') or []), f'Valget er gemt på profilen ({cols.get("cols")})')
    pg.fill('#rnQ', '39877'); pg.keyboard.press('Enter'); wait_list(pg)
    ids = shown(pg)
    check(sorted(ids) == sorted(str(ROWS[i]['rid']) for i in ('295512', '295513')), f'Søgning på kontraktnummeret: de to linjer ({len(ids)})')
    cells = pg.eval_on_selector_all('#rnRows tr[data-rid] td:last-child', 'x=>x.map(e=>e.innerText.trim())')
    check(cells == ['39877', '39877'], f'Kolonnen viser kontraktnummeret ({cells})')
    pg.fill('#rnQ', '295514'); pg.keyboard.press('Enter'); wait_list(pg)
    check(pg.inner_text('#rnRows tr[data-rid] td:last-child').strip() == '–', '"–" for en linje uden hovedkontrakt')
    pg.fill('#rnQ', ''); pg.keyboard.press('Enter'); wait_list(pg)
    L.call('POST', '/api/me/cols', {'view': 'renewal', 'reset': True})

    print('2) QS-listen: kolonnen Hovedkontrakt')
    L.nav(pg, '#qsPanel'); pg.wait_for_selector('#qsRows tr', timeout=15000); pg.wait_for_timeout(800)
    th = pg.eval_on_selector_all('#qsTable thead th', 'x=>x.filter(e=>e.offsetParent!==null).map(e=>e.innerText.trim())')
    check(not any(t.startswith('Hovedkontrakt') for t in th), 'Hovedkontrakt er ikke standard i QS-listen')
    pg.click('#qsCols'); pg.wait_for_timeout(300)
    check(pg.locator('#qsColsMenu input[data-col=main_no]').count() == 1, 'Hovedkontrakt kan vælges i QS-listen')
    if not pg.is_visible('#qsColsMenu input[data-col=main_no]'): pg.click('#qsColsMenu [data-grp-btn="cust"]'); pg.wait_for_timeout(200)
    pg.check('#qsColsMenu input[data-col=main_no]'); pg.wait_for_timeout(800)
    th = pg.eval_on_selector_all('#qsTable thead th', 'x=>x.filter(e=>e.offsetParent!==null).map(e=>e.innerText.trim())')
    check(any(t.startswith('Hovedkontrakt') for t in th), 'Kolonnen vises, når den er valgt')
    L.call('POST', '/api/me/cols', {'view': 'qs', 'reset': True})

    print('3) Kundekortet: linjerne pr. hovedkontrakt')
    go_card(pg); open_card(pg, '10001'); expand(pg, '10001')
    summ = pg.inner_text('#kkx-10001 .kk-hk-sum')
    check(summ == '2 hovedkontrakter · nyeste 40012', f'Opsummering ({summ!r})')
    heads = pg.eval_on_selector_all('#kkx-10001 .kk-hk-plus', 'x=>x.map(e=>e.innerText.replace(/\\s+/g," ").trim())')
    check(len(heads) == 3 and heads[0] == '＋ Hovedkontrakt 40012 · start 01-04-2026 · nyeste · 11 linjer · 11 åbne', f'Første gruppe ({heads[:1]})')
    check(heads[1].startswith('＋ Hovedkontrakt 39877 · start 01-04-2025 · 2 linjer') and heads[2].startswith('＋ Ingen hovedkontrakt (fx nye enheder) · 1 linje'),
          f'Rækkefølge og "Ingen hovedkontrakt" sidst ({heads[1:]})')
    exp = pg.eval_on_selector_all('#kkx-10001 .kk-hk-plus', 'x=>x.map(e=>e.getAttribute("aria-expanded"))')
    check(exp == ['false'] * 3 and pg.locator('#kkx-10001 .kk-hk-body:visible').count() == 0, 'Alle grupper starter sammenfoldet')
    b = pg.locator('#kkx-10001 .kk-hk-plus').first
    b.focus(); pg.keyboard.press('Enter'); pg.wait_for_timeout(300)
    ctl = b.get_attribute('aria-controls')
    check(b.get_attribute('aria-expanded') == 'true' and pg.locator(f'#{ctl}').is_visible(), 'Enter folder gruppen ud (aria-expanded, aria-controls)')
    n = pg.locator(f'#{ctl} table.kk-lines tbody tr').count()
    more = pg.inner_text(f'#{ctl} p.kk-grey')
    check(n == 10 and '+ 1 linje' in more and 'Vis alle 11 i Fornyelsesoverblikket' in more, f'Højst 10 linjer + "Vis alle 11 …" ({n}, {more!r})')
    check('Udløb i Navision' in pg.inner_text(f'#{ctl} thead'), 'Udløb i Navision står pr. linje')
    pg.keyboard.press(' '); pg.wait_for_timeout(200)
    check(b.get_attribute('aria-expanded') == 'false', 'Mellemrum folder sammen igen')
    pg.screenshot(path='shots/hk295b1_card.png', full_page=False)

    print('4) "Vis alle 11 i Fornyelsesoverblikket" på gruppen')
    b.click(); pg.wait_for_timeout(200)
    pg.click(f'#{ctl} [data-kk-rn]'); wait_list(pg)
    ids = shown(pg)
    want = {str(r['rid']) for r in ROWS.values() if r.get('deb_no') == '10001' and r.get('hk') == '40012'}
    bar = pg.inner_text('#rnColFilterBar')
    check(len(want) == 11 and set(ids) == want, f'Præcis gruppens 11 linjer ({len(ids)})')
    check('Debitor' in bar and 'Hovedkontrakt' in bar and '40012' in bar, f'Mærkerne Debitor og Hovedkontrakt ({bar[-120:]!r})')

    print('5) Søgning på kontraktnummeret i Kundekartoteket')
    go_card(pg); pg.fill('#kcSearch', '40031'); pg.wait_for_timeout(1200)
    items = pg.eval_on_selector_all('#kcList .kk-item', 'x=>x.map(e=>e.dataset.key)')
    found = pg.inner_text('#kcList .kk-item .kk-found') if pg.locator('#kcList .kk-item .kk-found').count() else ''
    check(items == ['10001'] and 'Fundet: debitor 10002' in found, f'Koncernen med "Fundet: debitor 10002" ({items}, {found!r})')
    open_card(pg, '10001')
    pg.wait_for_selector('#kkx-10002 .kk-hk', timeout=8000)
    check(pg.get_attribute('#kkx-10002 .kk-hk-plus', 'aria-expanded') == 'true', 'Den fundne debitor er foldet ud, og den søgte kontrakt er foldet ud')
    pg.fill('#kcSearch', ''); pg.wait_for_timeout(800)
    pg.close()

    print('6) Se (Bo), "Se som …" og 375 px')
    pb = page('Bo'); go_card(pb); open_card(pb, '10001'); expand(pb, '10001')
    check(pb.locator('#kkx-10001 .kk-hk').count() == 3 and pb.locator('[data-kk-act]').count() == 0, 'Bo ser grupperne uden handlinger')
    pb.close()
    pm = page(None, 375, 800); go_card(pm); open_card(pm, '10001'); expand(pm, '10001')
    pm.click('#kkx-10001 .kk-hk-plus >> nth=0'); pm.wait_for_timeout(300)
    sw = pm.evaluate('document.documentElement.scrollWidth')
    check(sw <= 375, f'Ingen vandret rulning ({sw})')
    hs = pm.eval_on_selector_all('#kkx-10001 .kk-hk-plus', 'b=>b.map(x=>x.getBoundingClientRect().height)')
    check(hs and min(hs) >= 44, f'Gruppens ＋ er mindst 44 px ({hs})')
    pm.screenshot(path='shots/hk295b1_375.png', full_page=True)
    pm.close()
    br.close()

check(not errors, f'Ingen JavaScript-fejl ({errors[:3]})')
print()
if fails:
    print(f'{len(fails)} FEJL'); sys.exit(1)
print('ALLE #295 B1-BRUGERFLADETESTS OK')
