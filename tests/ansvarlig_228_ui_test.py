"""#228 (v1.51.0) i brugerfladen: Cisco-konto med flere debitornumre i Kundematch (review AFL-240-5).

Kontrollerer i browseren (Playwright):
 1. Kontorækken: "Cisco-konto <nr>", årsagen, begge debitornumre med kunde og antal QS-linjer, en knap "✓ Knyt til <kunde>"
    pr. kunde og "Lad stå".
 2. Knyt til: rækken forsvinder fra Kræver afklaring, står under Afgjort med kunden, og serveren har gemt netop den afgørelse;
    overblikket giver nu den tomme linje kundens ansvarlige (Samme kunde (andre Cisco-konti)).
 3. Fortryd (bekræftelsesdialog): rækken er tilbage i Kræver afklaring, og linjen er tom igen.
 4. Lad stå: rækken står under Afvist.
 5. Rettigheder: Bo (kun Se på Kundekartotek) ser rækken uden knapper.
 6. Overblikket ikke opdateret (ny CCW-R-import uden ombygning): noten med "Åbn Fornyelsesoverblikket" vises; knappen åbner
    Fornyelsesoverblikket, og bagefter er noten væk.
 7. 375 px uden vandret rulning, ingen JavaScript-fejl.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data:
Anna = administrator, Bo = kun Se på Kundekartotek. Kør fra repo-roden: python tests/ansvarlig_228_ui_test.py"""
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
END = T + datetime.timedelta(days=80)
F = lambda d: d.strftime('%d-%b-%Y')
os.makedirs('shots', exist_ok=True)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
# (instans, serie, GU, konto-ID, kontonavn, debitornummer i QS)
CISCO = [('228901', 'FOCU1', '9901', '7901', 'TESTKUNDE ALFA A/S', '10001'),
         ('228911', 'FOCU11', '9911', '7911', 'TESTKUNDE GAMMA A/S', '10003'),
         ('228921', 'FOCU21', '9921', '7921', 'TESTKUNDE ZETA A/S', '10001'),   # konto 7921 har to debitornumre
         ('228922', 'FOCU22', '9921', '7921', 'TESTKUNDE ZETA A/S', '10003')]
QS_NAME = {'10001': 'TESTKUNDE ALFA A/S', '10003': 'TESTKUNDE GAMMA A/S'}
CARD = {'10001': 'GU:9901', '10003': 'GU:9911'}


def ccwr_file():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, (inst, ser, gu, ec, ecn, _) in enumerate(CISCO):
        row = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9228%03d' % i, 'Status': 'ACTIVE', 'End Date': F(END),
               'Start Date': F(END - datetime.timedelta(days=364)), 'PAK/Serial Number': ser, 'Instance Number': inst, 'Service SKU': 'CON-SNT-C9300',
               'Service Level/Offer Type': 'SNT', 'End Customer ID': ec, 'End Customer Name': ecn, 'End Customer GU': gu, 'End Customer GU Name': ecn,
               'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
        ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
    wb.close(); return b.getvalue()


H = list(qs.HEADERS.values())
def qs_file():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Sheet1'); ws.write_row(0, 0, H)
    for i, (inst, ser, *_, no) in enumerate(CISCO):
        d = {h: '' for h in H}
        # Kun konto 7901 (ALFA) har en ansvarlig i QS; konto 7911 (GAMMA) har Carl. Kontoen 7921 har ingen.
        owner = {'228901': 'Bo', '228911': 'Carl'}.get(inst, '')
        d.update({'TableName': 'Service', '[D Item Name]': 'C9300-48P', 'D Service Level': 'SNT', 'Debitor Navn': QS_NAME[no], 'Debitor Nummer': no,
                  'Quantity': 1, 'InstansId': inst, 'SerieNummer': ser, '[D Item End Date]': (END - datetime.date(1899, 12, 30)).days,
                  'Service Ansvarlig': owner, 'KAM': '', 'Servicetilstand': 'Tilvalgt'})
        for j, h in enumerate(H):
            v = d.get(h, '')
            (ws.write_number if isinstance(v, (int, float)) else ws.write_string)(1 + i, j, v if isinstance(v, (int, float)) else str(v))
    wb.close(); return b.getvalue()


def import_ccwr():
    st, pv = L.call('POST', '/api/ccwr/preview', body=ccwr_file(), headers={'X-Filename': 'svc.xlsx'})
    st2, _ = L.call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'})
    assert st == 200 and st2 == 200, (st, st2)


def owner_of(inst):
    st, d = L.call('GET', '/api/renewal?limit=100&q=' + inst)
    r = next((x for x in d.get('rows', []) if x.get('instance') == inst), {})
    return r.get('owner') or '', r.get('owner_src') or ''


def km(tab='pending'):
    st, d = L.call('GET', '/api/kundematch?tab=' + tab)
    return d


def acc_row(tab='pending'):
    return next((r for r in km(tab)['rows'] if r['key'] == 'A:7921'), None)


print('0) Opdigtede data og brugere')
L.admin_sid()
st, emps = L.call('GET', '/api/employees')
EMP = {e['display_name']: e['id'] for e in emps['employees']}
st, r = L.call('POST', '/api/users/access', {'id': EMP['Bo'], 'teams': ['ea'], 'is_admin': False, 'perms': {'home': 'view', 'customers': 'view'}})
assert st == 200, r
import_ccwr()
L.call('GET', '/api/renewal?limit=100')
st, pv = L.call('POST', '/api/pmc/import', body=qs_file(), headers={'X-Filename': 'QS.xlsx'})
st2, _ = L.call('POST', '/api/qs/confirm', {'token': pv.get('token')})
check(st == 200 and st2 == 200, f'QS-filen er indlæst ({st}, {st2})')
for no, g in CARD.items():   # debitornumrene knyttes til kundekortene i Kundematch (rigtige ruter)
    st, r = L.call('POST', '/api/kundematch/decide', {'key': 'D:' + no, 'action': 'link', 'group_key': g})
    check(st == 200, f'Debitor {no} knyttet til {g} ({st} {r.get("error", "")})')
a = acc_row()
check(a is not None and [x['no'] for x in a['debitors']] == ['10001', '10003'], 'Serveren: konto 7921 står i Kundematch med begge debitornumre')
check(owner_of('228922') == ('', ''), f'Før afgørelsen har kontoens linje ingen ansvarlig ({owner_of("228922")})')

with sync_playwright() as p:
    br = p.chromium.launch()
    errs = []

    def page(profile, **kw):
        pg = L.browser_page(br, profile, viewport=kw.get('viewport', {'width': 1440, 'height': 1000}))
        pg.on('pageerror', lambda e: errs.append(str(e)))
        pg.goto(B); pg.wait_for_timeout(1200)
        return pg

    def data_tab(pg):
        L.nav(pg, '#settingsPanel'); pg.click('#settingsTabs [data-tab="data"]')
        pg.wait_for_selector('#kmList .km-item, #kmBody .km-empty', timeout=20000); pg.wait_for_timeout(300)

    def tab(pg, name):
        pg.click(f'#kmBlock [data-km-tab="{name}"]'); pg.wait_for_timeout(900)

    ROW = '#kmList [data-km-row="A:7921"]'

    print('1) Kontorækken i Kundematch')
    pg = page('')
    data_tab(pg)
    check(pg.locator(ROW).count() == 1 and pg.is_visible(ROW), 'Kontoen står som én række under Kræver afklaring')
    txt = pg.inner_text(ROW)
    check('Cisco-konto 7921' in txt and 'TESTKUNDE ZETA A/S' in txt, 'Rækken viser kontonavn og "Cisco-konto 7921"')
    check('Cisco-konto med flere debitornumre' in txt, 'Årsagen "Cisco-konto med flere debitornumre"')
    check('10001 (TESTKUNDE ALFA A/S)' in txt and '10003 (TESTKUNDE GAMMA A/S)' in txt and '1 QS-linje' in txt,
          'Begge debitornumre med kunde og antal QS-linjer')
    btns = pg.locator(ROW + ' [data-km-act]').all_inner_texts()
    check(btns == ['✓ Knyt til TESTKUNDE ALFA A/S', '✓ Knyt til TESTKUNDE GAMMA A/S', 'Lad stå'], f'Knapperne: én pr. kunde og Lad stå ({btns})')
    check(pg.get_attribute(ROW + ' [data-km-act="leave"]', 'aria-label') == 'Lad Cisco-konto 7921 stå uden kunde', 'Lad stå har en beskrivende etiket')
    pend0 = int(pg.inner_text('#kmBlock [data-km-n="pending"]'))
    pg.screenshot(path='shots/ansvarlig_228_km.png', full_page=False)

    print('2) Knyt til en af kontoens kunder')
    pg.click(ROW + ' [data-km-act="link"][data-km-g="GU:9911"]')
    pg.wait_for_selector(ROW, state='hidden', timeout=10000); pg.wait_for_timeout(300)
    check(not pg.is_visible(ROW) and int(pg.inner_text('#kmBlock [data-km-n="pending"]')) == pend0 - 1,
          'Rækken er væk fra Kræver afklaring, og antallet er én mindre')
    d = acc_row('done')
    check(d is not None and d['decision']['action'] == 'link' and (d['decision']['group'] or {}).get('key') == 'GU:9911',
          'Serveren har gemt "Knyt til TESTKUNDE GAMMA A/S" for kontoen')
    check(owner_of('228922') == ('Carl', 'Samme kunde (andre Cisco-konti)'), f'Den tomme linje får nu Carl via samme kunde ({owner_of("228922")})')
    tab(pg, 'done')
    t2 = pg.inner_text(ROW) if pg.is_visible(ROW) else ''
    check('Knyttet til' in t2 and 'TESTKUNDE GAMMA A/S' in t2 and 'Cisco-konto 7921' in t2, f'Under Afgjort: "Knyttet til TESTKUNDE GAMMA A/S" ({t2[:120]!r})')

    print('3) Fortryd')
    opener = pg.locator(ROW + ' [data-km-act="undo"]')
    opener.click(); pg.wait_for_selector('#kmConfirm[open]', timeout=5000)
    check('Cisco-konto 7921' in pg.inner_text('#kmConfirm'), 'Bekræftelsen nævner kontoen')
    pg.click('#kmConfirm button[type=submit]'); pg.wait_for_timeout(1500)
    check(acc_row() is not None and acc_row('done') is None, 'Serveren: rækken er tilbage i Kræver afklaring')
    check(owner_of('228922') == ('', ''), f'Linjen er tom igen ({owner_of("228922")})')
    tab(pg, 'pending')
    check(pg.is_visible(ROW), 'Rækken vises igen under Kræver afklaring')

    print('4) Lad stå')
    pg.click(ROW + ' [data-km-act="leave"]')
    pg.wait_for_selector(ROW, state='hidden', timeout=10000); pg.wait_for_timeout(300)
    check(not pg.is_visible(ROW) and acc_row('rejected') is not None and acc_row('rejected')['decision']['action'] == 'leave',
          'Rækken står under Afvist (serveren: "leave")')
    tab(pg, 'rejected')
    check(pg.is_visible(ROW) and 'Lad stå' in pg.inner_text(ROW), 'Under Afvist: "Lad stå"')
    pg.locator(ROW + ' [data-km-act="undo"]').click(); pg.wait_for_selector('#kmConfirm[open]', timeout=5000)
    pg.click('#kmConfirm button[type=submit]'); pg.wait_for_timeout(1500)
    check(acc_row() is not None, 'Fortryd afvisning: rækken er tilbage i Kræver afklaring')
    pg.close()

    print('5) Bo (kun Se på Kundekartotek): rækken uden knapper')
    pb = page('Bo')
    data_tab(pb)
    check(pb.is_visible(ROW) and pb.locator(ROW + ' [data-km-act]').count() == 0, 'Bo ser kontorækken, men ingen knapper')
    pb.close()

    print('6) Overblikket ikke opdateret efter en ny CCW-R-import')
    pg = page('')   # Min uge bygger overblikket ved sidestart – derfor importeres der, mens siden allerede står på Data og import
    data_tab(pg)
    check(pg.locator('#kmBody [data-km-stale]').count() == 0, 'Før importen: ingen note')
    import_ccwr()   # intet åbner Fornyelsesoverblikket herefter
    check(km().get('stale') is True, 'Serveren melder "ikke opdateret" (uden selv at bygge)')
    pg.evaluate('window.crmKmLoad(true)')
    pg.wait_for_selector('#kmBody [data-km-stale]', timeout=10000)
    check('Fornyelsesoverblikket er ikke opdateret efter den seneste import' in pg.inner_text('#kmBody [data-km-stale]'), 'Noten vises i Kundematch')
    check(pg.locator('#kmBody [data-km-stale] [data-km-renewal]').inner_text() == 'Åbn Fornyelsesoverblikket', 'Noten har knappen "Åbn Fornyelsesoverblikket"')
    pg.click('#kmBody [data-km-renewal]'); pg.wait_for_timeout(2500)
    check(pg.evaluate('document.body.dataset.view') == 'renewal', 'Knappen åbner Fornyelsesoverblikket')
    ok_rebuilt = False
    for _ in range(20):
        if km().get('stale') is False:
            ok_rebuilt = True; break
        pg.wait_for_timeout(500)
    check(ok_rebuilt, 'Når overblikket er åbnet, er det opdateret')
    data_tab(pg)
    check(pg.locator('#kmBody [data-km-stale]').count() == 0, 'Noten er væk igen')
    check(pg.is_visible(ROW), 'Kontorækken står stadig i køen')
    pg.close()

    print('7) 375 px')
    pm = page('', viewport={'width': 375, 'height': 800})
    data_tab(pm)
    pm.locator(ROW).scroll_into_view_if_needed()
    check(pm.evaluate('document.documentElement.scrollWidth') <= 375, f'Ingen vandret rulning ({pm.evaluate("document.documentElement.scrollWidth")})')
    hs = pm.eval_on_selector_all(ROW + ' [data-km-act]', 'b=>b.map(x=>Math.round(x.getBoundingClientRect().height))')
    check(hs and min(hs) >= 44, f'Knapperne er mindst 44 px høje ({hs})')
    pm.screenshot(path='shots/ansvarlig_228_km_375.png', full_page=False)
    pm.close()
    check(not errs, f'Ingen JavaScript-fejl ({errs[:3]})')
    br.close()

print()
print('ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
