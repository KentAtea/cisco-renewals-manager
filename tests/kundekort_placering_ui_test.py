"""#324 (v1.62.1) i brugerfladen: linjerne og grundlaget, før en Cisco-konto placeres på en debitor.

Ejerens beslutning 16-11-2026 (krav 1–6). Kontrollerer i browseren:
 1. Fanen Uden debitor: grundlaget "x af y linjer har debitor …", "Kontoens linjer ligger også på … (n)", "Intet forslag"
    for en konto kun med linjer uden debitor; "Vis linjerne" (aria-expanded) viser instans, serienummer, produkt og slutdato,
    højst 20 + "og n mere".
 2. Kundekortets forslag "Placér Cisco-konto …": samme grundlag og "Vis linjerne".
 3. Vinduet "Placér på …": linjerne står i vinduet, og "Vis de n linjer i Fornyelsesoverblikket" lukker vinduet og lander på
    præcis de n linjer med mærkerne "Cisco-konto: <ID>" og "Debitor: uden debitor" – også for en konto med samme navn som en anden.
 4. Kun visning: intet gemmes (placeringer, aktivitetslog), når linjerne vises, eller når man lander i overblikket.
 5. 375 px: ingen vandret rulning i fanen og i vinduet. Ingen JavaScript-fejl.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data (TESTKUNDE …,
debitor 100xx, instans 9xxxxx). Kør fra repo-roden: python tests/kundekort_placering_ui_test.py"""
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
END = T + datetime.timedelta(days=80)
os.makedirs('shots', exist_ok=True)
DB = os.path.abspath('renewals.db')
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
A, BB, G, D, A2, E = '1000001', '1000002', '1000003', '1000004', '1000005', '1000006'
# (instans, konto, kontonavn, debitor i QS)
CISCO = [(i, A, 'TESTKUNDE ALFA A/S', '') for i in ('900001', '900002', '900003')]
CISCO += [('9000%02d' % n, A, 'TESTKUNDE ALFA A/S', '10002') for n in range(11, 17)]
CISCO += [('900%03d' % n, BB, 'TESTKUNDE BETA A/S', '') for n in range(101, 123)] + [('900130', BB, 'TESTKUNDE BETA A/S', '10002')]
CISCO += [(i, G, 'TESTKUNDE GAMMA A/S', d) for i, d in (('900201', ''), ('900202', ''), ('900211', '10002'), ('900212', '10002'),
                                                         ('900213', '10002'), ('900221', '10003'), ('900222', '10003'))]
CISCO += [(i, D, 'TESTKUNDE DELTA A/S', '') for i in ('900301', '900302')]
CISCO += [('900401', A2, 'TESTKUNDE ALFA A/S', ''), ('900411', A2, 'TESTKUNDE ALFA A/S', '10002')]
# review AFL-325-2: lige mange linjer på to debitorer (2 og 2) – intet forslag
CISCO += [(i, E, 'TESTKUNDE EPSILON A/S', d) for i, d in (('900501', ''), ('900502', ''), ('900511', '10002'), ('900512', '10002'),
                                                           ('900521', '10003'), ('900522', '10003'))]
DEBS = {'10002': 'TESTKUNDE DEBITOR B', '10003': 'TESTKUNDE DEBITOR C'}


def ccwr_file():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, (inst, ec, ecn, _) in enumerate(CISCO):
        row = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9%07d' % int(inst), 'Status': 'ACTIVE',
               'Start Date': (END - datetime.timedelta(days=364)).strftime('%d-%b-%Y'), 'End Date': END.strftime('%d-%b-%Y'),
               'PAK/Serial Number': 'FOC' + inst, 'Instance Number': inst, 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
               'End Customer ID': ec, 'End Customer Name': ecn, 'End Customer GU': 'G' + ec, 'End Customer GU Name': 'GU ' + ecn,
               'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
        ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
    wb.close(); return b.getvalue()


H = list(qs.HEADERS.values())
def qs_file():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Sheet1'); ws.write_row(0, 0, H)
    for i, (inst, ec, ecn, no) in enumerate(x for x in CISCO if x[3]):
        d = {h: '' for h in H}
        d.update({'TableName': 'Service', '[D Item Name]': 'C9300-48P', 'D Service Level': 'SNT', 'Debitor Navn': DEBS[no], 'Debitor Nummer': no,
                  'Quantity': 1, 'InstansId': inst, 'SerieNummer': 'FOC' + inst, '[D Item End Date]': (END - datetime.date(1899, 12, 30)).days,
                  'Service Ansvarlig': 'Anna', 'Servicetilstand': 'Tilvalgt'})
        for j, h in enumerate(H):
            v = d.get(h, '')
            (ws.write_number if isinstance(v, (int, float)) else ws.write_string)(1 + i, j, v if isinstance(v, (int, float)) else str(v))
    wb.close(); return b.getvalue()


def state():
    with sqlite3.connect(DB, timeout=30) as c:
        return (c.execute('SELECT COUNT(*) FROM kk_acc_places').fetchone()[0], c.execute('SELECT COUNT(*) FROM activity_log').fetchone()[0])


print('0) Opdigtede data')
L.admin_sid()
st, pv = L.call('POST', '/api/ccwr/preview', body=ccwr_file(), headers={'X-Filename': 'svc.xlsx'})
st2, _ = L.call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'})
check(st == 200 and st2 == 200, 'CCW-R-filen er indlæst')
L.call('GET', '/api/renewal?limit=10')
st, pv = L.call('POST', '/api/pmc/import', body=qs_file(), headers={'X-Filename': 'QS.xlsx'})
st2, x = L.call('POST', '/api/qs/confirm', {'token': pv.get('token')})
check(st == 200 and st2 == 200, f'QS-filen er indlæst ({st} {st2} {x.get("error", "")})')
L.call('GET', '/api/renewal?limit=10')
st, u = L.call('GET', '/api/kundekort/uden')
acc = {a['customer_id']: a for a in u.get('accounts', [])}
check(st == 200 and set(acc) == {A, BB, G, D, A2, E}, f'Seks Cisco-konti uden debitor ({sorted(acc)})')

errors = []
with sync_playwright() as p:
    br = p.chromium.launch()
    def page(w=1440, h=1000):
        ctx = br.new_context(viewport={'width': w, 'height': h}, device_scale_factor=1)
        L.login_context(ctx, '')
        pg = ctx.new_page(); pg.on('pageerror', lambda e: errors.append(str(e)))
        return pg
    def uden(pg):
        if '#' in pg.url: L.nav(pg, '#customerPanel')   # allerede på siden: brug menupunktet som en bruger
        else: pg.goto(B + '/#customerPanel')
        pg.wait_for_selector('#customerPanel .kc-tabs [data-tab="uden"]', timeout=15000); pg.wait_for_timeout(600)
        pg.click('#customerPanel .kc-tabs [data-tab="uden"]'); pg.wait_for_selector('#kcDetail tr[data-uacc]', timeout=8000); pg.wait_for_timeout(400)
    def row(pg, cid): return pg.locator(f'#kcDetail tr[data-uacc="{cid}"]')
    def items(loc): return loc.locator('.kk-olines li').all_inner_texts()
    def shown(pg): return pg.eval_on_selector_all('#rnRows tr[data-rid]', 'x=>x.map(r=>r.innerText)')
    def wait_list(pg): pg.wait_for_timeout(400); pg.wait_for_load_state('networkidle'); pg.wait_for_timeout(800)
    def no_hscroll(pg): return pg.evaluate('document.documentElement.scrollWidth<=document.documentElement.clientWidth+1')

    s0 = state()
    pg = page()
    uden(pg)
    print('1) Fanen Uden debitor')
    t = row(pg, A).inner_text()
    check('6 af 9 linjer har debitor 10002.' in t, f'Grundlaget "6 af 9 linjer har debitor 10002." ({t[:160]!r})')
    t = row(pg, BB).inner_text()
    check('1 af 23 linjer har debitor 10002.' in t, 'Konto med 22 linjer uden debitor: "1 af 23 linjer"')
    t = row(pg, G).inner_text()
    check('3 af 7 linjer har debitor 10002.' in t and 'Kontoens linjer ligger også på 10003 (2).' in t, 'Andre debitorer med antal: "10003 (2)"')
    t = row(pg, D).inner_text()
    check('Intet forslag – ingen af kontoens linjer har en debitor.' in t and 'Vis linjerne' in t, 'Konto kun med linjer uden debitor: Intet forslag, men linjerne kan ses')
    t = row(pg, E).inner_text()   # review AFL-325-2: lige mange linjer på to debitorer
    check('Intet forslag.' in t and 'Kontoens linjer ligger på 10002 (2), 10003 (2) – ingen debitor har flest.' in t
          and 'ingen af kontoens linjer har en debitor' not in t and 'Forslag' not in t.replace('Intet forslag', ''),
          f'Lige mange linjer: "Intet forslag." og begge debitorer med antal – ikke "ingen af kontoens linjer har en debitor" ({t[:200]!r})')
    check(row(pg, E).locator('[data-kk-to]').count() == 0, 'Lige mange linjer: ingen "Placér på …"-knap, kun "Vælg debitor…"')
    row(pg, E).locator(f'[data-kk-uplace="{E}"]').click(); pg.wait_for_selector('#kkDlg[open]'); pg.wait_for_timeout(300)
    body = pg.inner_text('#kkDlg')
    check('Kontoens linjer ligger på 10002 (2), 10003 (2) – ingen debitor har flest.' in body and 'Instans 900501' in body
          and 'ingen af kontoens linjer har en debitor' not in body, 'Vinduet "Vælg debitor…": linjerne og begge debitorer med antal')
    pg.click('#kkDlg [data-x]'); pg.wait_for_timeout(300)
    btn = row(pg, A).locator('[data-kk-alines]')
    check(btn.get_attribute('aria-expanded') == 'false' and not row(pg, A).locator('.kk-olines').is_visible(), '"Vis linjerne" er foldet sammen')
    btn.click(); pg.wait_for_timeout(200)
    li = items(row(pg, A))
    check(btn.get_attribute('aria-expanded') == 'true' and btn.inner_text() == 'Skjul linjerne' and len(li) == 3, f'"Vis linjerne" viser 3 linjer ({li})')
    check(li[0].startswith('Instans 900001 · Serienummer FOC900001 · C9300-48P · Slut ') and END.strftime('%d-%m-%Y') in li[0], f'Instans, serienummer, produkt og slutdato ({li[0]!r})')
    rb = row(pg, BB).locator('[data-kk-alines]'); rb.click(); pg.wait_for_timeout(200)
    li = items(row(pg, BB))
    check(len(li) == 21 and li[-1] == 'og 2 mere', f'Højst 20 + "og 2 mere" ({len(li)}, {li[-1] if li else ""!r})')
    check(row(pg, BB).locator('[data-kk-accrn]').inner_text() == 'Vis de 22 linjer i Fornyelsesoverblikket', '"Vis de 22 linjer i Fornyelsesoverblikket"')
    rb.focus(); pg.keyboard.press('Enter'); pg.wait_for_timeout(200)
    check(rb.get_attribute('aria-expanded') == 'false', 'Tastatur: Enter folder sammen igen')
    pg.screenshot(path='shots/kk324_uden.png', full_page=True)

    print('2) Kundekortets forslag')
    pg.click('#customerPanel .kc-tabs [data-tab="cards"]'); pg.wait_for_timeout(900)
    pg.click('#kcList .kk-item[data-key="10002"]'); pg.wait_for_selector('#kkH', timeout=8000); pg.wait_for_timeout(500)
    check(pg.locator(f'[data-kk-place="{E}"]').count() == 0 and 'TESTKUNDE EPSILON' not in pg.inner_text('#kkSug'),
          f'Lige mange linjer: kortet for 10002 foreslår ikke konto {E}')
    box = pg.locator('#kkSug .kk-sbox:has([data-kk-place="%s"])' % G)
    t = box.inner_text()
    check('2 linjer uden debitor får debitoren.' in t and '3 af 7 linjer har debitor 10002.' in t and 'Kontoens linjer ligger også på 10003 (2).' in t,
          f'Forslaget viser grundlaget og de andre debitorer ({t[:220]!r})')
    box.locator('[data-kk-alines]').click(); pg.wait_for_timeout(200)
    check([x.split(' · ')[0] for x in items(box)] == ['Instans 900201', 'Instans 900202'], f'Forslaget viser linjerne ({items(box)})')

    print('3) Vinduet "Placér på …" og landingen')
    pg.click(f'[data-kk-place="{A}"]'); pg.wait_for_selector('#kkDlg[open]'); pg.wait_for_timeout(400)
    body = pg.inner_text('#kkDlg')
    check('Linjerne, der får debitoren' in body and 'Instans 900003 · Serienummer FOC900003' in body and '6 af 9 linjer har debitor 10002.' in body,
          'Vinduet viser linjerne og grundlaget')
    check(len(pg.locator('#kkDlg .kk-olines li').all()) == 3, 'Vinduet viser alle 3 linjer')
    pg.click('#kkDlg [data-kk-accrn]'); wait_list(pg)
    check(not pg.is_visible('#kkDlg[open]'), 'Vinduet lukkes')
    rows = shown(pg)
    bar = pg.inner_text('#rnColFilterBar')
    check(len(rows) == 3 and all(any(i in r for i in ('900001', '900002', '900003')) for r in rows), f'Landingen viser præcis de 3 linjer ({len(rows)})')
    check(f'Cisco-konto: {A}' in bar and 'Debitor: uden debitor' in bar, f'Mærkerne "Cisco-konto: {A}" og "Debitor: uden debitor" ({bar[-120:]!r})')
    for cid, n in ((A2, 1), (BB, 22), (E, 2), (D, 2)):
        uden(pg)
        r = row(pg, cid); r.locator('[data-kk-alines]').click(); pg.wait_for_timeout(200)
        r.locator('[data-kk-accrn]').click(); wait_list(pg)
        rows = shown(pg)
        check(len(rows) == n and f'Cisco-konto: {cid}' in pg.inner_text('#rnColFilterBar'), f'Konto {cid}: landingen viser præcis {n} linjer ({len(rows)})')
    check(len(rows) == 2 and all('TESTKUNDE DELTA' in x for x in rows), 'Kun den valgte kontos linjer')

    print('4) Kun visning')
    check(state() == s0, f'Intet gemt (placeringer, aktivitetslog) ({s0} → {state()})')

    print('5) 375 px')
    m = page(375, 800)
    uden(m)
    row(m, BB).locator('[data-kk-alines]').click(); m.wait_for_timeout(200)
    check(no_hscroll(m), 'Fanen Uden debitor: ingen vandret rulning')
    row(m, A).locator(f'[data-kk-uplace="{A}"][data-kk-to="10002"]').click(); m.wait_for_selector('#kkDlg[open]'); m.wait_for_timeout(300)
    check(no_hscroll(m) and m.evaluate("(()=>{const d=document.querySelector('#kkDlg');return d.scrollWidth<=d.clientWidth+1})()"), 'Vinduet: ingen vandret rulning')
    m.screenshot(path='shots/kk324_dlg_375.png', full_page=True)
    br.close()

check(not errors, f'Ingen JavaScript-fejl ({errors[:3]})')
print()
print('ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
