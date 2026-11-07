"""#259 (v1.55.0): Kundekortets navn i brugerfladen – Look-Up Customer Name som visningsnavn.
Kontrollerer: QS-forhåndsvisningens række "Kundekort, der får nyt visningsnavn" (kun når tallet er over 0) = tallet efter
gemning og i statuslinjen, Kundekartotekets liste og kort (overskrift, "Look-Up Customer Name fra QS", mærket på hovednavnet,
Debitor Navn som alias "Debitor Navn (QS)"), Kundematch med kortets visningsnavn som forslag, og 375 px uden vandret rulning.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data.
Kør fra repo-roden: python tests/kundekort_259_ui_test.py"""
import crm_login as L
import sys, os, io, json, datetime
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import xlsxwriter
from playwright.sync_api import sync_playwright
import qs

B = L.B
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
END = T + datetime.timedelta(days=80)
os.makedirs('tdb', exist_ok=True); os.makedirs('shots', exist_ok=True)
H = list(qs.HEADERS.values())
def qrow(inst, ser, debno, name, lookup=''):
    d = {h: '' for h in H}
    d.update({'TableName': 'Service', '[D Item Name]': 'C9300-48P', 'D Service Level': 'SNT', 'Debitor Navn': name, 'Debitor Nummer': debno,
              'Look-Up Customer Name': lookup, 'Quantity': 1, 'InstansId': inst, 'SerieNummer': ser,
              '[D Item End Date]': (END - datetime.date(1899, 12, 30)).days, 'Service Ansvarlig': 'Anna', 'KAM': 'Carl', 'Servicetilstand': 'Tilvalgt'})
    return d
def qs_file(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Sheet1'); ws.write_row(0, 0, H)
    for i, r in enumerate(rows):
        for j, h in enumerate(H):
            v = r.get(h, '')
            (ws.write_number if isinstance(v, (int, float)) else ws.write_string)(1 + i, j, v if isinstance(v, (int, float)) else str(v))
    wb.close(); return b.getvalue()
F1 = [qrow('259001', 'FOCL1', '25901', 'TESTKUNDE OMEGA ApS', 'Omega (visningsnavn)'),
      qrow('259002', 'FOCL2', '25902', 'TESTKUNDE SIGMA ApS', '')]
F2 = [qrow('259001', 'FOCL1', '25901', 'TESTKUNDE OMEGA ApS', 'Omega Gruppen'),
      qrow('259002', 'FOCL2', '25902', 'TESTKUNDE SIGMA ApS', 'N/A'),
      qrow('259003', 'FOCL3', '25903', 'TESTKUNDE OMEGA ApS', 'Omega Nord')]   # præcis kortets Debitor Navn -> Kundematch
L.admin_sid()
open('tdb/kk259_qs1.xlsx', 'wb').write(qs_file(F1)); open('tdb/kk259_qs2.xlsx', 'wb').write(qs_file(F2))

with sync_playwright() as p:
    br = p.chromium.launch()
    errs = []
    def page(**kw):
        pg = L.browser_page(br, '', viewport=kw.get('viewport', {'width': 1440, 'height': 1000}))
        pg.on('pageerror', lambda e: errs.append(str(e)))
        pg.goto(B); pg.wait_for_timeout(1200)
        return pg
    def data_tab(pg):
        L.nav(pg, '#settingsPanel'); pg.click('#settingsTabs [data-tab="data"]'); pg.wait_for_timeout(300)
    def open_card(pg, q):
        L.nav(pg, '#customerPanel'); pg.wait_for_selector('#kcList .kc-item', timeout=20000)
        pg.fill('#kcSearch', q); pg.wait_for_timeout(900); pg.locator('#kcList .kc-item').first.click(); pg.wait_for_timeout(1500)

    print('1) Første QS-fil: nye kort tælles ikke som nyt visningsnavn')
    pg = page()
    data_tab(pg)
    pg.set_input_files('#pmcFile', 'tdb/kk259_qs1.xlsx'); pg.wait_for_selector('#qsConfirm', timeout=30000)
    check(pg.locator('#qsPreview [data-qs-deb="display"]').count() == 0, 'Rækken "nyt visningsnavn" vises kun, når tallet er over 0')
    pg.click('#qsConfirm'); pg.wait_for_function("document.querySelector('#settingsPmcStatus').innerText.includes('QS-data gemt')", timeout=30000)

    print('2) Kundekartoteket viser Look-Up Customer Name')
    open_card(pg, '25901')
    check('Omega (visningsnavn)' in pg.inner_text('#kcList'), 'Listen viser visningsnavnet')
    det = pg.inner_text('#kcDetail')
    check(pg.inner_text('#kcDetail h3') == 'Omega (visningsnavn)', 'Kortets overskrift er Look-Up Customer Name')
    check('Look-Up Customer Name fra QS (debitor 25901)' in det and 'Fra QS · Look-Up Customer Name' in det, 'Kortet siger, hvor navnet kommer fra')
    check('TESTKUNDE OMEGA ApS' in pg.inner_text('#kcDetail .km-alias') and 'Debitor Navn (QS)' in pg.inner_text('#kcDetail .km-alias'),
          'Debitor Navn står som alias "Debitor Navn (QS)"')
    pg.locator('#kcDetail').screenshot(path='shots/kundekort_259_kort.png')
    open_card(pg, '25902')
    det = pg.inner_text('#kcDetail')
    check(pg.inner_text('#kcDetail h3') == 'TESTKUNDE SIGMA ApS' and 'Hovednavn fra QS (debitor 25902)' in det and 'Look-Up' not in det,
          'Uden Look-Up Customer Name: Debitor Navn som før')

    print('3) Ny QS-fil: forhåndsvisning = gemt')
    data_tab(pg); pg.set_input_files('#pmcFile', 'tdb/kk259_qs2.xlsx'); pg.wait_for_selector('#qsConfirm', timeout=30000)
    row = pg.locator('#qsPreview [data-qs-deb="display"]')
    check(row.count() == 1 and pg.inner_text('#qsPreview [data-qs-deb="display"] td:last-child') == '1' and 'nyt visningsnavn' in row.inner_text(),
          'Forhåndsvisning: 1 kundekort får nyt visningsnavn ("N/A" er tomt)')
    pg.click('#qsConfirm'); pg.wait_for_function("document.querySelector('#settingsPmcStatus').innerText.includes('QS-data gemt')", timeout=30000)
    stt = pg.inner_text('#settingsPmcStatus')
    check('1 kundekort med nyt visningsnavn' in stt, f'Statuslinjen efter gemning: samme tal ({stt!r})')
    open_card(pg, '25901')
    check(pg.inner_text('#kcDetail h3') == 'Omega Gruppen', 'Kortet viser det nye visningsnavn')
    check('Kunden hed før' not in pg.inner_text('#kcDetail'), 'Ingen navneskift-boks – kun visningsnavnet er ændret')
    check(pg.input_value('#kcName') == 'TESTKUNDE OMEGA ApS', 'Feltet Kundenavn (manuel kunde) viser kortets gemte navn – ikke visningsnavnet')
    pg.fill('#kcNotes', 'Opdigtet note'); pg.click('#kcSave'); pg.wait_for_timeout(1200)
    st, kl = L.call('GET', '/api/koncern?q=25901')
    gk = (kl.get('groups') or [{}])[0].get('key', '') if st == 200 else ''
    st, kd = L.call('GET', '/api/koncern/detail?key=' + gk)
    check(st == 200 and kd['name'] == 'Omega Gruppen' and kd['kundematch']['base_name'] == 'TESTKUNDE OMEGA ApS' and kd['notes'] == 'Opdigtet note',
          'Gem på kortet: noten gemmes, og Look-Up Customer Name skrives ikke ind som kortets navn (krav 4)')
    open_card(pg, '25902')
    check(pg.inner_text('#kcDetail h3') == 'TESTKUNDE SIGMA ApS', '"N/A" giver intet visningsnavn')
    st, km = L.call('GET', '/api/kundematch?tab=pending')
    it = next((r for r in km.get('rows', []) if r.get('debitor_no') == '25903'), None) if st == 200 else None
    check(it is not None and any(c['name'] == 'Omega Gruppen' for c in it['candidates']),
          'Kundematch: forslaget fundet på Debitor Navn vises med kortets visningsnavn')

    print('4) 375 px')
    pm = page(viewport={'width': 375, 'height': 800})
    open_card(pm, '25901')
    w = pm.evaluate('[document.documentElement.scrollWidth, window.innerWidth]')
    check(w[0] <= w[1], f'Ingen vandret rulning på 375 px ({w})')
    pm.close(); pg.close()
    check(not errs, f'Ingen JavaScript-fejl ({errs[:3]})')
    br.close()

print()
print('ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
