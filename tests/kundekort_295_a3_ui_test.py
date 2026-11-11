"""#295 (v1.58.0, PR A3) i brugerfladen: Min uge pr. koncern, kolonnerne Koncern/Debitor og debitorer i kladde og tilbud.

Designspec issuecomment-6763125372 afsnit 6, 10 og 11 og tillæg 3 (-6768136848) afsnit 6 og 9 (krav 28–30, E6, E9).
Kontrollerer:
 1. Fornyelsesoverblikket: Koncern og Debitor er standardkolonner lige efter Kunde; "uden debitor" for linjer uden debitor;
    kolonnefiltrene; et klik på koncernen åbner kundekortet.
 2. Kundekortets "Vis fornyelser": Teamets arbejdsliste med mærket for koncernen = præcis koncernens linjer.
 3. Min uge · Kunder at tage fat i · Fornyelser: én række pr. koncern (tal = summen af debitorerne = /api/home), ＋ viser
    debitorerne, rækken "Uden debitor" med Cisco-konti, klik lander med mærket og "fra Min uge" og samme antal som tallet.
 4. Mine største åbne kunder pr. koncern (＋ med debitorer).
 5. Gentegningskladden: kolonnen Debitor, boksen "Linjerne ligger på n debitorer", Markér debitor og "Saml alt på én debitor".
 6. Renewal-tilbuddet: advarslen under Debitor nr. (Navision) – med og uden udfyldt felt – og ingen advarsel på EA-tilbud.
 7. Uden debitorer overhovedet (ingen QS-fil) vises Min uge som før pr. kunde (tjekkes i home_178_ui_test m.fl.).
 8. 375 px: ingen vandret rulning; ingen JavaScript-fejl.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data.
Kør fra repo-roden: python tests/kundekort_295_a3_ui_test.py"""
import crm_login as L
import sys, os, io, datetime, sqlite3
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
from playwright.sync_api import sync_playwright
import qs

B = L.B
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
END = T + datetime.timedelta(days=60)   # alle linjer (også dem uden debitor) udløber inden 90 dage
F = lambda d: d.strftime('%d-%b-%Y')
os.makedirs('shots', exist_ok=True)
DB = os.path.abspath('renewals.db')
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
HOLD, DK, SE, SE2, FI, NO, EPS, GAM = ('TESTKUNDE ALFA HOLDING A/S', 'TESTKUNDE ALFA DANMARK A/S', 'TESTKUNDE ALFA SVERIGE AB', 'TESTKUNDE ALFA SVERIGE AB',
                                       'TESTKUNDE ALFA FINLAND OY', 'TESTKUNDE ALFA NORGE AS', 'TESTKUNDE EPSILON A/S', 'TESTKUNDE GAMMA ApS')
# Debitorer i QS: nummer -> (navn, KoncernRelation, Spærret, Look-Up Customer Name)
DEBS = {'10001': (HOLD, '', '', ''), '10002': (DK, '10001', '', ''), '10003': (SE, '10001', '', ''), '10013': (SE2, '10001', '', ''),
        '10005': (FI, '10001', 'Ja', ''), '10006': (NO, '10007', '', ''), '10007': ('TESTKUNDE ALFA NORGE HOLDING AS', '10008', '', ''),
        '10008': ('TESTKUNDE ALFA NORDEN AS', '', '', ''), '10021': (EPS, '', '', '')}
# Cisco-linjer: (instans, serie, GU, konto-ID, kontonavn, debitornummer i QS ('' = ingen QS-linje), QS-ansvarlig)
CISCO = [('295001', 'KK01', '900100', '7001', 'TESTKUNDE ALFA DK', '10002', 'Bo'), ('295002', 'KK02', '900100', '7001', 'TESTKUNDE ALFA DK', '10002', 'Bo'),
         ('295003', 'KK03', '900100', '7001', 'TESTKUNDE ALFA DK', '10002', ''), ('295004', 'KK04', '900100', '7001', 'TESTKUNDE ALFA DK', '10003', 'Carl'),
         ('295011', 'KK11', '900100', '7002', 'TESTKUNDE ALFA NORDIC', '10003', 'Carl'), ('295012', 'KK12', '900100', '7002', 'TESTKUNDE ALFA NORDIC', '10013', ''),
         ('295021', 'KK21', '900100', '7003', 'TESTKUNDE ALFA HOLDING', '10001', 'Anna'), ('295022', 'KK22', '900100', '7003', 'TESTKUNDE ALFA HOLDING', '10001', ''),
         ('295031', 'KK31', '900100', '7004', 'TESTKUNDE ALFA FINLAND', '10005', ''), ('295041', 'KK41', '900200', '7005', 'TESTKUNDE ALFA NORGE', '10006', ''),
         ('295051', 'KK51', '900500', '7051', 'TESTKONTO EPSILON', '10021', 'Anna'), ('295052', 'KK52', '900500', '7051', 'TESTKONTO EPSILON', '', ''),
         ('295053', 'KK53', '900500', '7051', 'TESTKONTO EPSILON', '', ''), ('295061', 'KK61', '900600', '7061', GAM, '', ''),
         ('295062', 'KK62', '900600', '7061', GAM, '', '')]


def ccwr_file():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, (inst, ser, gu, ec, ecn, *_) in enumerate(CISCO):
        row = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9295%03d' % i, 'Status': 'ACTIVE', 'End Date': F(END + datetime.timedelta(days=i)),
               'Start Date': F(END - datetime.timedelta(days=364)), 'PAK/Serial Number': ser, 'Instance Number': inst, 'Service SKU': 'CON-SNT-C9300',
               'Service Level/Offer Type': 'SNT', 'End Customer ID': ec, 'End Customer Name': ecn, 'End Customer GU': gu, 'End Customer GU Name': ecn,
               'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
        ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
    wb.close(); return b.getvalue()


H = list(qs.HEADERS.values())
def qs_file():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Sheet1'); ws.write_row(0, 0, H)
    rows = [c for c in CISCO if c[5]]
    for i, (inst, ser, gu, ec, ecn, no, owner) in enumerate(rows):
        name, rel, blocked, lookup = DEBS[no]
        d = {h: '' for h in H}
        d.update({'TableName': 'Service', '[D Item Name]': 'C9300-48P', 'D Service Level': 'SNT', 'Debitor Navn': name, 'Debitor Nummer': no,
                  'KoncernRelation': rel, 'Spærret': blocked, 'Look-Up Customer Name': lookup, 'Quantity': 1, 'InstansId': inst, 'SerieNummer': ser,
                  '[D Item End Date]': (END + datetime.timedelta(days=CISCO.index((inst, ser, gu, ec, ecn, no, owner))) - datetime.date(1899, 12, 30)).days,
                  'Service Ansvarlig': owner, 'KAM': '', 'Servicetilstand': 'Tilvalgt'})
        for j, h in enumerate(H):
            v = d.get(h, '')
            (ws.write_number if isinstance(v, (int, float)) else ws.write_string)(1 + i, j, v if isinstance(v, (int, float)) else str(v))
    # Debitorer uden egne Cisco-linjer (Norge-holding og Norden) står også i QS-filen – på en linje uden match
    for k, no in enumerate(('10007', '10008')):
        name, rel, blocked, lookup = DEBS[no]
        d = {h: '' for h in H}
        d.update({'TableName': 'Service', '[D Item Name]': 'C9300-24T', 'D Service Level': 'SNT', 'Debitor Navn': name, 'Debitor Nummer': no,
                  'KoncernRelation': rel, 'Quantity': 1, 'InstansId': '29599%d' % k, 'SerieNummer': 'KKX%d' % k,
                  '[D Item End Date]': (END - datetime.date(1899, 12, 30)).days, 'Servicetilstand': 'Tilvalgt'})
        for j, h in enumerate(H):
            v = d.get(h, '')
            (ws.write_number if isinstance(v, (int, float)) else ws.write_string)(1 + len(rows) + k, j, v if isinstance(v, (int, float)) else str(v))
    wb.close(); return b.getvalue()


def events(prefix='kk_'):
    with sqlite3.connect(DB, timeout=30) as c:
        return c.execute("SELECT action,entity_key,actor FROM activity_log WHERE action LIKE ? ORDER BY id", (prefix + '%',)).fetchall()


def links():
    with sqlite3.connect(DB, timeout=30) as c:
        return {r[0]: (r[1], r[2]) for r in c.execute('SELECT debitor_no,kind,target_no FROM kk_links WHERE removed IS NULL')}



print('0) Opdigtede data og koncernen')
L.admin_sid()
st, emps = L.call('GET', '/api/employees')
EMP = {e['display_name']: e['id'] for e in emps['employees']}
st, pv = L.call('POST', '/api/ccwr/preview', body=ccwr_file(), headers={'X-Filename': 'svc.xlsx'})
st2, _ = L.call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'})
check(st == 200 and st2 == 200, 'CCW-R-filen er indlæst')
L.call('GET', '/api/renewal?limit=10')
st, pv = L.call('POST', '/api/pmc/import', body=qs_file(), headers={'X-Filename': 'QS.xlsx'})
st2, x = L.call('POST', '/api/qs/confirm', {'token': pv.get('token')})
check(st == 200 and st2 == 200, f'QS-filen er indlæst ({st} {st2})')
for no in ('10002', '10003', '10013', '10005'):
    st, r = L.call('POST', '/api/kundekort/act', {'action': 'under', 'debitor': no, 'target': '10001'})
    check(st == 200, f'{no} lagt under 10001 ({st} {r.get("error", "")})')
st, ov = L.call('GET', '/api/renewal?tab=team&limit=100')
ROWS = {r['instance']: r for r in ov.get('rows', [])}
KON = HOLD + ' (10001)'
check(ROWS['295001'].get('kon_label') == HOLD and ROWS['295001'].get('deb_label') == '10002 ' + DK, f"Linjen kender koncern og debitor ({ROWS['295001'].get('kon_label')!r}, {ROWS['295001'].get('deb_label')!r})")
check(not ROWS['295061'].get('deb_no') and not ROWS['295061'].get('card_key'), 'Linje uden QS-linje og uden placeret konto har ingen debitor')
HOLD_N = sum(1 for r in ROWS.values() if r.get('card_key') == '10001')
check(HOLD_N == 9, f'Koncernen 10001 har 9 linjer ({HOLD_N})')
st, H = L.call('GET', '/api/home?me=&focus=')
A = (H.get('act') or {}).get('renewal') or {}
check(A.get('grouped') is True, 'Min uge: "Kunder at tage fat i" er grupperet pr. koncern')
BOTH = A.get('both') or {}
KR = {c['key']: c for c in BOTH.get('customers', [])}
check('10001' in KR and KR['10001']['customer'] == HOLD and KR['10001']['n_debs'] >= 3, f"Koncernen står som én række med flere debitorer ({KR.get('10001')})")
U = BOTH.get('uden') or {}
check(U.get('n', 0) >= 1 and any(a['name'] == GAM for a in U.get('accounts', [])), f'"Uden debitor" med Cisco-kontoen ({U})')
st, q = L.call('POST', '/api/kundekort/quote-debitors', {'lines': [{'instance': '295001', 'serial': 'KK01'}, {'instance': '295002', 'serial': 'KK02'},
                                                                  {'instance': '295004', 'serial': 'KK04'}, {'instance': '', 'serial': 'KK61'}]})
D = {x['no']: x['n'] for x in q.get('debitors', [])}
check(st == 200 and D == {'10002': 2, '10003': 1} and q.get('none') == 1 and q.get('lines') == 4, f'Tilbuddets debitorer: instans, ellers serie; ukendt = uden debitor ({q})')

errors = []
with sync_playwright() as p:
    br = p.chromium.launch()
    def page(w=1440, h=1000):
        ctx = br.new_context(viewport={'width': w, 'height': h}, device_scale_factor=1)
        ctx.add_init_script("try{localStorage.setItem('crm_home_scope','team')}catch(e){}")
        L.login_context(ctx, '')
        pg = ctx.new_page(); pg.on('pageerror', lambda e: errors.append(str(e)))
        return pg
    def no_hscroll(pg):
        return pg.evaluate('document.documentElement.scrollWidth<=document.documentElement.clientWidth+1')
    def go_home(pg):
        pg.click('a.nav-item[href="#homePanel"]'); pg.wait_for_selector('#homeCustomers .home-kon', timeout=20000); pg.wait_for_timeout(600)
    def shown(pg):
        return pg.eval_on_selector_all('#rnRows tr[data-rid]', 'x=>x.map(r=>r.dataset.rid)')
    def wait_list(pg):
        pg.wait_for_timeout(400); pg.wait_for_load_state('networkidle'); pg.wait_for_timeout(700)

    pg = page()
    print('1) Fornyelsesoverblikket: kolonnerne Koncern og Debitor')
    pg.goto(B + '/#renewalPanel'); pg.wait_for_selector('#rnRows tr[data-rid]', timeout=20000); wait_list(pg)
    th = pg.eval_on_selector_all('#rnTable thead th', 'x=>x.map(e=>e.innerText.trim())')
    i = next((k for k, t in enumerate(th) if t.startswith('Kunde')), -1)
    check(i >= 0 and th[i + 1].startswith('Koncern') and th[i + 2].startswith('Debitor'), f'Koncern og Debitor står lige efter Kunde ({th[:6]})')
    pg.fill('#rnQ', '295001'); pg.keyboard.press('Enter'); wait_list(pg)
    row = pg.inner_text('#rnRows tr[data-rid]')
    check(HOLD in row and '10002 ' + DK in row, f'Rækken viser koncern og debitor ({row[:160]!r})')
    check(pg.locator('#rnRows tr[data-rid] [data-kk-go]').count() == 1, 'Koncernen er et link til kundekortet')
    pg.fill('#rnQ', '295061'); pg.keyboard.press('Enter'); wait_list(pg)
    check('uden debitor' in pg.inner_text('#rnRows tr[data-rid]'), '"uden debitor" for en linje uden debitor')
    pg.fill('#rnQ', '295001'); pg.keyboard.press('Enter'); wait_list(pg)
    pg.click('#rnRows tr[data-rid] [data-kk-go]'); pg.wait_for_selector('#kkH', timeout=10000); pg.wait_for_timeout(500)
    check(pg.inner_text('#kkH') == HOLD, 'Klik på koncernen åbner kundekortet')

    print('2) Kundekortets "Vis fornyelser"')
    pg.click('#kcToPmc'); wait_list(pg)
    ids = shown(pg)
    want = {str(r['rid']) for r in ROWS.values() if r.get('card_key') == '10001'}
    check(set(ids) == want, f'Kun koncernens linjer ({len(ids)} af {len(want)})')
    bar = pg.inner_text('#rnColFilterBar') if pg.locator('#rnColFilterBar').count() else ''
    check('Koncern' in bar and HOLD in bar, f'Mærket for koncernen ({bar[:120]!r})')
    pg.screenshot(path='shots/kk295a3_renewal.png', full_page=False)
    pg.click('a.nav-item[href="#customerPanel"]'); pg.wait_for_selector('#kcList .kk-item', timeout=15000); pg.wait_for_timeout(600)
    pg.click('#kcList .kk-item[data-key="10001"]'); pg.wait_for_selector('#kkH', timeout=8000); pg.wait_for_timeout(500)
    if pg.get_attribute('[data-kk-plus="10002"]', 'aria-expanded') != 'true':
        pg.click('[data-kk-plus="10002"]')
    pg.wait_for_selector('#kkx-10002 [data-kk-rn]', timeout=8000)
    t = pg.inner_text('#kkx-10002 [data-kk-rn]')
    check(t == 'Vis alle 3 i Fornyelsesoverblikket', f'＋ på en debitor: "Vis alle n i Fornyelsesoverblikket" ({t!r})')
    pg.click('#kkx-10002 [data-kk-rn]'); wait_list(pg)
    ids = shown(pg)
    want = {str(r['rid']) for r in ROWS.values() if r.get('deb_no') == '10002'}
    bar = pg.inner_text('#rnColFilterBar')
    check(set(ids) == want and 'Debitor: 10002 ' + DK in bar, f'Lander med mærket "Debitor: …" og debitorens linjer ({len(ids)}, {bar[-80:]!r})')

    print('3) Min uge · Kunder at tage fat i · Fornyelser')
    go_home(pg)
    head = pg.eval_on_selector_all('#homeCustomers th', 'x=>x.map(e=>e.textContent)')
    check(head[0] == 'Koncern / debitor', f'Kolonnen hedder Koncern / debitor ({head})')
    kr = pg.locator('#homeCustomers tr.home-kon-row:has([data-act-kon="10001"])')
    txt = kr.inner_text()
    check(HOLD in txt and str(KR['10001']['n']) in txt and 'debitorer' in txt, f'Koncernrækken med tal = /api/home ({txt!r})')
    pg.click('#homeCustomers [data-act-exp="10001"]'); pg.wait_for_timeout(300)
    debs = pg.eval_on_selector_all('#homeCustomers tr.home-deb-row', 'x=>x.map(r=>r.innerText)')
    check(len(debs) == KR['10001']['n_debs'] and any(DK in d for d in debs), f'＋ viser debitorerne ({len(debs)})')
    check(pg.get_attribute('#homeCustomers [data-act-exp="10001"]', 'aria-expanded') == 'true', '＋ har aria-expanded')
    check(pg.locator('#homeCustomers tr.home-uden-row').count() == 1 and 'Uden debitor' in pg.inner_text('#homeCustomers tr.home-uden-row'), 'Rækken "Uden debitor"')
    pg.click('#homeCustomers [data-act-exp="__uden"]'); pg.wait_for_timeout(300)
    check(GAM in pg.inner_text('#homeCustomers'), '＋ under "Uden debitor" viser Cisco-kontiene')
    foot = pg.inner_text('#homeActRFoot')
    check('koncerner' in foot and 'uden debitor' in foot, f'Linjen under kassen ({foot!r})')
    pg.screenshot(path='shots/kk295a3_home.png', full_page=False)
    pg.click('#homeCustomers [data-act-kon="10001"]'); wait_list(pg)
    ids = shown(pg)
    check(len(ids) == KR['10001']['n'], f'Landingen viser samme antal linjer som tallet ({len(ids)} / {KR["10001"]["n"]})')
    check('fra Min uge' in pg.inner_text('#renewalPanel'), '"fra Min uge" i antal-linjen')
    check(all(ROWS.get(next((k for k, v in ROWS.items() if str(v['rid']) == x), ''), {}).get('card_key') == '10001' for x in ids), 'Alle viste linjer hører til koncernen')
    go_home(pg)
    pg.click('#homeCustomers [data-act-uden]'); wait_list(pg)
    ids = shown(pg)
    check(len(ids) == U['n'], f'"Uden debitor" lander med samme antal ({len(ids)} / {U["n"]})')

    print('4) Mine største åbne kunder pr. koncern')
    go_home(pg)
    tc = pg.locator('[data-hcard="topcust"]')
    if tc.count() and tc.is_visible():
        t = tc.inner_text()
        check(HOLD in t, f'Koncernen står i "Mine største åbne kunder" ({t[:120]!r})')
        if tc.locator('[data-top-exp="10001"]').count():
            tc.locator('[data-top-exp="10001"]').click(); pg.wait_for_timeout(300)
            check(DK in tc.inner_text(), '＋ viser debitorerne i "Mine største åbne kunder"')
    else:
        check(False, 'Kortet "Mine største åbne kunder" er synligt')

    print('5) Gentegningskladden')
    st, ov2 = L.call('GET', '/api/renewal?tab=team&limit=100')
    O = {r['instance']: r for r in ov2['rows']}
    st, r = L.call('POST', '/api/baskets/move', {'source': 'overview', 'rids': [O[n]['rid'] for n in ('295001', '295002', '295004', '295061')], 'build': ov2['build'],
                                                'target': {'new': {'name': 'ALFA – A3'}}, 'confirm': True})
    check(st == 200, f'Gentegningskladde med linjer fra 2 debitorer + 1 uden debitor ({st} {r.get("error", "")})')
    pg.click('a.nav-item[href="#basketPanel"]'); pg.wait_for_timeout(1500)
    pg.click('#bkList tr[data-bk] >> text=' + r.get('target', 'GK-00001')); pg.wait_for_selector('#bkDetail h3'); pg.wait_for_timeout(500)
    box = pg.inner_text('#bkDetail .bk-debbox')
    check('Linjerne ligger på 2 debitorer' in box and 'uden debitor' in box, f'Boksen om debitorer ({box[:160]!r})')
    th = pg.eval_on_selector_all('#bkDetail thead th', 'x=>x.map(e=>e.innerText.trim())')
    check('Debitor' in th, f'Kolonnen Debitor ({th})')
    pg.click('#bkDetail [data-bk-markdeb="10002"]'); pg.wait_for_timeout(300)
    n = pg.eval_on_selector_all('#bkDetail [data-bkm]:checked', 'x=>x.length')
    check(n == 2, f'"Markér debitor 10002" markerer debitorens 2 linjer ({n})')
    pg.select_option('#bkDebSel', '10003'); pg.wait_for_timeout(300)
    check(pg.eval_on_selector_all('#bkDetail [data-bkm]:checked', 'x=>x.length') == 1, '"Markér debitor…" vælger debitorens linjer')
    pg.check('#bkDetail input[name=bkBill][value=one]'); pg.wait_for_timeout(300)
    box = pg.inner_text('#bkDetail .bk-debbox')
    check('overtager 10001 alle 4 linjer' in box, f'"Saml alt på én debitor" nævner den øverste debitor og alle linjer ({box[-260:]!r})')
    pg.screenshot(path='shots/kk295a3_basket.png', full_page=False)

    print('6) Renewal-tilbuddet')
    pg.click('a.nav-item[href="#createPanel"][data-qkind="renewal"]'); pg.wait_for_timeout(800)
    pg.evaluate("""async()=>{source=[{instance:'295001',serial:'KK01'},{instance:'295002',serial:'KK02'},{instance:'295004',serial:'KK04'},{instance:'',serial:'KK61'}];await qDebCheck()}""")
    pg.wait_for_timeout(300)
    w = pg.inner_text('#debWarn') if pg.is_visible('#debWarn') else ''
    check('Linjerne ligger på 2 debitorer: 10002 (2), 10003 (1) og 1 uden debitor' in w, f'Tomt debitorfelt: liste over debitorer ({w!r})')
    pg.fill('#debtor_number', '10002'); pg.wait_for_timeout(200)
    w = pg.inner_text('#debWarn')
    check('Tilbuddet har linjer fra 2 debitorer' in w and 'overtager 10002 alle 4 linjer – også 1 fra 10003 og 1 uden debitor' in w and 'Kun oplysning' in w, f'Udfyldt felt: hvad Navision gør ({w!r})')
    check(pg.get_attribute('#debWarn', 'role') == 'note', 'Advarslen har role="note"')
    pg.evaluate("""async()=>{source=[{instance:'295001',serial:'KK01'}];await qDebCheck()}"""); pg.wait_for_timeout(200)
    check(not pg.is_visible('#debWarn'), 'Én debitor: ingen advarsel')
    pg.evaluate("async()=>{source=[];await qDebCheck()}")   # tomt tilbud, så skiftet ikke spørger om at forlade det
    pg.click('a.nav-item[href="#createPanel"][data-qkind="ea"]'); pg.wait_for_timeout(800)
    pg.evaluate("""async()=>{source=[{instance:'295001',serial:'KK01'},{instance:'295004',serial:'KK04'}];await qDebCheck()}"""); pg.wait_for_timeout(200)
    check(not pg.is_visible('#debWarn'), 'EA-tilbud: ingen advarsel')

    print('8) 375 px')
    m = page(375, 800)
    m.goto(B + '/#homePanel'); m.wait_for_selector('#homeCustomers .home-kon', state='attached', timeout=20000); m.wait_for_timeout(600)
    check(no_hscroll(m), 'Min uge: ingen vandret rulning')
    bb = m.eval_on_selector('#homeCustomers [data-act-exp="10001"]', 'e=>{const r=e.getBoundingClientRect();return [r.width,r.height]}')
    check(bb[0] >= 44 and bb[1] >= 44, f'＋ er mindst 44 px ({bb})')
    m = page(375, 800)   # ny side: et skift af kun #-delen åbner ikke en anden side
    m.goto(B + '/#renewalPanel'); m.wait_for_selector('#rnRows tr[data-rid]', state='attached', timeout=20000); m.wait_for_timeout(800)
    check(no_hscroll(m), 'Fornyelsesoverblikket: ingen vandret rulning på siden')
    m.screenshot(path='shots/kk295a3_375.png', full_page=False)
    br.close()

check(not errors, f'Ingen JavaScript-fejl ({errors[:3]})')
print('\nResultat:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
