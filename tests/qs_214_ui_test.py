"""#214 (v1.46.0): QS-listen under Fornyelsesoverblik – server og brugerflade.
Kontrollerer: rettigheder (uden Se på Fornyelsesoverblik intet menupunkt og 403 på liste, værdier, antal og kolonnevalg), tom
tilstand uden QS-fil (administrator: Gå til import), menupunktet efter Cisco Licenser, nøgletal, mærker og forklaringer,
søgning, Matchtilstand, kolonnefilter med aktive filtermærker, Nulstil, kolonnevalg gemt pr. profil + Gendan standard,
firmaklik (kun QS-listens eget filter) med antal-linjen "· kun <navn>", Find enheden, Data og import → links med samme antal,
Min menu kan skjule punktet, "Se som …" kun visning, tastatur (Escape i Kolonner …) og 375 px uden vandret rulning.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE …, Anna = administrator, Bo = Renewal, Carl = EA). Kør fra repo-roden: python tests/qs_214_ui_test.py"""
import crm_login as L
import sys, os, io, json, datetime, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
from playwright.sync_api import sync_playwright
import qs

B = L.B
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
ADMIN, REN, EA = 'Anna', 'Bo', 'Carl'
call = L.call
T = datetime.date.today()
INST = lambda n: str(214500 + n)
SER = lambda n: 'FOCU%04d' % (2140 + n)
END = {n: T + datetime.timedelta(days=30 + 7 * n) for n in range(1, 5)}
C1, C2 = 'TESTKUNDE ALFA A/S', 'TESTKUNDE BETA A/S'

def xlsx(sheet, headers, rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet(sheet); ws.write_row(0, 0, headers)
    for i, r in enumerate(rows):
        for j, h in enumerate(headers):
            v = r.get(h, '')
            ws.write_number(1 + i, j, v) if isinstance(v, (int, float)) else ws.write_string(1 + i, j, str(v))
    wb.close(); return b.getvalue()
def xd(d): return (d - datetime.date(1899, 12, 30)).days

print('0) Opdigtede brugere:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'reset': True}, ADMIN)

print('1) Rettigheder på serveren:')
for path in ('/api/qs/lines', '/api/qs/values?col=customer'):
    st, x = call('GET', path, profile=EA)
    check(st == 403 and not x.get('rows') and not x.get('stats') and not x.get('values'), f'{path} uden Se på Fornyelsesoverblik: 403 uden tal eller navne ({st})')
st, x = call('POST', '/api/me/cols', {'view': 'qs', 'cols': ['customer']}, EA)
check(st == 403, f'Kolonnevalg for QS-listen uden Se på Fornyelsesoverblik: afvist ({st})')
st, x = call('GET', '/api/qs/lines', profile=REN)
check(st == 200 and x.get('import') is None, 'Renewal-profil kan hente QS-listen (tom endnu)')

with sync_playwright() as p:
    br = p.chromium.launch()
    errs = []
    def page(profile, **kw):
        pg = L.browser_page(br, profile, viewport=kw.pop('viewport', {'width': 1500, 'height': 1000}))
        pg.on('pageerror', lambda e: errs.append(str(e))); pg.goto(B); pg.wait_for_timeout(1200); return pg
    print('2) Menupunkt og tom tilstand:')
    pg = page(ADMIN)
    hrefs = pg.eval_on_selector_all('.sidebar .nav-children[data-group="renewal"] a.nav-item', 'as=>as.map(a=>a.getAttribute("href"))')
    check(hrefs[-2:] == ['#ciscoLicensePanel', '#qsPanel'], f'QS-liste står efter Cisco Licenser under Fornyelsesoverblik ({hrefs})')
    check('QS-filen · Kilde' in (pg.get_attribute('.sidebar a.nav-item[href="#qsPanel"]', 'title') or pg.inner_text('.sidebar a.nav-item[href="#qsPanel"]')),
          'Værktøjstip/undertekst "QS-filen · Kilde"')
    L.nav(pg, '#qsPanel'); pg.wait_for_selector('#qsMsg .qs-empty', timeout=15000)
    check('Der er ingen QS-data endnu' in pg.inner_text('#qsMsg') and pg.locator('#qsMsg [data-qs-act="import"]').count() == 1,
          'Uden QS-fil: tom tilstand med "Gå til import" for administrator')
    check(pg.locator('#qsBody').is_hidden(), 'Nøgletal og filterlinje vises ikke uden QS-fil')
    pg.close()
    pb = page(REN); L.nav(pb, '#qsPanel'); pb.wait_for_selector('#qsMsg .qs-empty', timeout=15000)
    check('Bed en administrator om at importere QS-filen' in pb.inner_text('#qsMsg'), 'Uden QS-fil: andre ser "Bed en administrator …"')
    pb.close()
    pc = page(EA)
    check(pc.locator('.sidebar a.nav-item[href="#qsPanel"]').is_hidden(), 'EA-profil uden Se på Fornyelsesoverblik ser intet menupunkt')
    qs_calls = []
    pc.on('response', lambda r: qs_calls.append(r.status) if '/api/qs/' in r.url else None)
    L.nav(pc, '#settingsPanel'); pc.wait_for_timeout(1200)
    if pc.locator('#settingsTabs [data-tab="data"]').count():
        pc.click('#settingsTabs [data-tab="data"]'); pc.wait_for_timeout(800)
    check(pc.locator('#qsBlock').is_hidden() and not qs_calls, f'Uden Se på Fornyelsesoverblik: ingen QS-boks og intet QS-kald i Indstillinger ({qs_calls})')
    pc.close()

    print('3) Data: CCW-R, PMC-ark og QS-fil:')
    HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                           if r and 'Product /Offer Name' in r) if h]
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, n in enumerate(sorted(END)):
        row = {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '6%07d' % n, 'Status': 'ACTIVE', 'End Date': END[n].strftime('%d-%b-%Y'),
               'PAK/Serial Number': SER(n), 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
               'End Customer ID': '214', 'End Customer Name': C1, 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
        ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
    wb.close()
    st, pv = call('POST', '/api/ccwr/preview', body=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
    st2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'}, ADMIN)
    check(st == 200 and st2 == 200, f'CCW-R-eksport indlæst ({st}/{st2})')
    QS_H = list(qs.HEADERS.values())
    def line(n, **kw):
        d = {'TableName': 'Service', '[D Item Name]': 'C9300-24P', 'SerieNummer': SER(n), 'InstansId': INST(n), 'D Service Level': 'SNT',
             '[D Item End Date]': xd(END.get(n, T + datetime.timedelta(days=60))), 'Debitor Navn': C1, 'Service Ansvarlig': 'Bo', 'KAM': 'Carl',
             'Servicetilstand': 'Tilvalgt', 'Debitor Nummer': '00%d' % (4400 + n)}
        d.update(kw); return d
    PMC = xlsx('Data', QS_H + ['Kommentar', 'Status på kunden'], [line(n) for n in (1, 2, 3, 4)])
    st, r = call('POST', '/api/pmc/import', body=PMC, profile=ADMIN, headers={'X-Filename': 'PMC.xlsx'})
    check(st == 200, f'PMC-arket importeret ({st})')
    QS1 = xlsx('Sheet1', QS_H, [line(1, Servicetilstand='Fravalgt'), line(2), line(3, **{'[D Item End Date]': xd(END[3] + datetime.timedelta(days=200))}),
                                line(4), line(9, InstansId='214999', SerieNummer='FOCUNEW9', **{'Debitor Navn': C2})])
    st, pv = call('POST', '/api/pmc/import', body=QS1, profile=ADMIN, headers={'X-Filename': 'QS.xlsx'})
    st2, x = call('POST', '/api/qs/confirm', {'token': pv.get('token')}, ADMIN)
    check(st == 200 and st2 == 200, f'QS-fil importeret ({st}/{st2})')
    st, d = call('GET', '/api/qs/lines', profile=REN)
    check(d['stats'] == {'conflict': 1, 'review': 1, 'unmatched': 1, 'matched': 2, 'lines': 5}, f'Nøgletal fra serveren ({d["stats"]})')

    print('4) QS-listen i browseren (Renewal-profil):')
    pg = page(REN)
    L.nav(pg, '#qsPanel'); pg.wait_for_function("document.getElementById('qsRows').dataset.state==='ready'&&document.querySelectorAll('#qsRows tr').length===5", timeout=15000)
    stats = pg.inner_text('#qsStats')
    check(all(x in stats for x in ('QS-linjer', 'Sikkert matchet', 'Kun i QS', 'Kræver afklaring', 'Uenig med PMC')), 'Fem nøgletal med navne')
    check(pg.inner_text('#qsStats [data-qs-stat="matched"] b') == '2' and 'Uenig med PMC' in pg.inner_text('#qsStats [data-qs-stat="conflict"]'), 'Nøgletal har tal og statusmærke')
    check('Viser 1–5 af 5 QS-linjer' in pg.inner_text('#qsCount'), 'Antal-linjen: "Viser 1–5 af 5 QS-linjer"')
    check('Seneste QS-import' in pg.inner_text('#qsImpMeta') and '5 linjer' in pg.inner_text('#qsImpMeta'), 'Importlinjen viser seneste QS-import og antal linjer')
    first = pg.inner_text('#qsRows tr:first-child')
    check('Uenig med PMC' in first and 'PMC-arket gælder' in first, 'Uenig med PMC står øverst med forklaring')
    rows_txt = pg.inner_text('#qsRows')
    check('Kun i QS' in rows_txt and 'Tæller ikke med.' in rows_txt and '004401' in rows_txt, 'Mærker, "Tæller ikke med." og Debitor Nummer med nuller vises')
    check(pg.locator('#qsRows .crm-status.status--risk').count() == 1 and pg.locator('#qsRows .crm-status.status--neutral').count() == 1
          and pg.locator('#qsRows .crm-status.status--info').count() == 2 and pg.locator('#qsRows .crm-status.status--pending').count() == 1, 'Farver: orange/grå/teal/gul – ingen grøn eller rød')
    heads = pg.eval_on_selector_all('#qsTable thead th', 'ths=>ths.filter(t=>getComputedStyle(t).display!=="none").map(t=>(t.querySelector(".cf-head span")||t).innerText.trim())')
    check(heads == ['Kunde', 'Matchtilstand', 'Debitor Nummer', 'Produkt', 'Serienummer', 'Instans', 'Slut', 'Servicetilstand', 'Serviceansvarlig', 'KAM', 'QS-tilbudsnr.'],
          f'Standardkolonnerne i designspec\'ens rækkefølge ({heads})')
    pg.fill('#qsQ2', '004409'); pg.wait_for_function("document.getElementById('qsRows').dataset.state==='ready'&&document.querySelectorAll('#qsRows tr').length===1", timeout=10000)
    check('214999' in pg.inner_text('#qsRows'), 'Søgning på debitornummer med nuller')
    pg.fill('#qsQ2', ''); pg.select_option('#qsMatch', 'matched'); pg.wait_for_function("document.getElementById('qsRows').dataset.state==='ready'&&document.querySelectorAll('#qsRows tr').length===2", timeout=10000)
    check(pg.inner_text('#qsStats [data-qs-stat="matched"] b') == '2' and 'af 2 QS-linjer' in pg.inner_text('#qsCount'), 'Matchtilstand afgrænser listen; nøgletallene er uændrede')
    pg.click('#qsReset'); pg.wait_for_function("document.getElementById('qsRows').dataset.state==='ready'&&document.querySelectorAll('#qsRows tr').length===5", timeout=10000)
    print('5) Kolonnefilter, filtermærker og firmaklik:')
    pg.click('#qsTable th[data-col="debitor_no"] .cf-btn'); pg.wait_for_selector('.cf-pop:not([hidden]) .cf-list label', timeout=10000)
    vals = pg.inner_text('.cf-pop .cf-list')
    check('004401' in vals and '004409' in vals, 'Kolonnefilterets værdier for Debitor Nummer (tekst med nuller)')
    pg.click('.cf-pop [data-act="desc"]'); pg.wait_for_timeout(700)
    check(pg.inner_text('#qsRows tr:first-child td:nth-child(3)').strip() == '004409', 'Sortering på Debitor Nummer (Å → A)')
    check('Sorteret: Debitor Nummer' in pg.inner_text('#qsColFilterBar'), 'Aktive filtermærker viser sorteringen')
    pg.click('#qsRows button.qs-cust[data-qs-cust="%s"]' % C2); pg.wait_for_function("document.getElementById('qsRows').dataset.state==='ready'&&document.querySelectorAll('#qsRows tr').length===1", timeout=10000)
    check('· kun ' + C2 in pg.inner_text('#qsCount') and 'Kunde: ' + C2 in pg.inner_text('#qsColFilterBar'), 'Firmaklik sætter QS-listens eget Kunde-filter ("· kun <navn>")')
    check(pg.evaluate("document.body.dataset.view") == 'qslist' and pg.evaluate('location.hash') == '#qsPanel', 'Firmaklik bliver i QS-listen (springer ikke til Fornyelsesoverblikket)')
    pg.select_option('#qsMatch', 'matched'); pg.wait_for_selector('#qsRows [data-qs-act="firm"]', timeout=10000)
    check('Ingen QS-linjer for ' + C2 + ' passer til de øvrige filtre' in pg.inner_text('#qsRows'), 'Tom tilstand med firmafilter')
    pg.click('#qsRows [data-qs-act="firm"]'); pg.wait_for_function("document.getElementById('qsRows').dataset.state==='ready'&&document.querySelectorAll('#qsRows tr').length===2", timeout=10000)
    check('· kun' not in pg.inner_text('#qsCount'), '"Fjern firmafilteret" fjerner kun firmafilteret')
    pg.click('#qsReset'); pg.wait_for_function("document.getElementById('qsRows').dataset.state==='ready'&&document.querySelectorAll('#qsRows tr').length===5", timeout=10000)
    check(pg.locator('#qsColFilterBar').is_hidden() and pg.input_value('#qsMatch') == '', 'Nulstil fjerner søgning, Matchtilstand, kolonnefiltre og sortering')
    print('6) Kolonnevalg pr. profil:')
    pg.click('#qsCols'); pg.wait_for_timeout(300)
    menu = pg.inner_text('#qsColsMenu')
    check(all(g in menu for g in ('Standardkolonner', 'Kunde og sted', 'Enhed og service', 'Datoer', 'QS-beregning', 'Øvrige QS-kolonner')), 'Kolonner … viser designspec\'ens grupper')
    pg.click('#qsColsMenu [data-grp-btn="calc"]'); pg.click('#qsColsMenu [data-grp-btn="cust"]'); pg.wait_for_timeout(200)
    menu = pg.inner_text('#qsColsMenu')
    check('Adjusted Opportunity (USD)' in menu and 'Look-Up Customer Name' in menu and '[Adjusted Opportunity]' in menu, 'Grupperne viser QS-felterne med QS-filens overskrift')
    pg.locator('#qsColsMenu label', has_text='Adjusted Opportunity (USD)').first.click(); pg.wait_for_timeout(300)
    ap = pg.locator('#qsColsMenu button', has_text='Anvend')
    if ap.count(): ap.first.click()
    pg.wait_for_timeout(800)
    st, sv = call('GET', '/api/me/cols?view=qs', profile=REN)
    check(sv.get('saved') and 'adj_opportunity' in (sv.get('cols') or []), f'Valget er gemt på profilen ({sv.get("cols")})')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(200)
    pg.reload(); pg.wait_for_timeout(1200); L.nav(pg, '#qsPanel'); pg.wait_for_function("document.getElementById('qsRows').dataset.state==='ready'&&document.querySelectorAll('#qsRows tr').length===5", timeout=15000); pg.wait_for_timeout(600)
    heads = pg.eval_on_selector_all('#qsTable thead th', 'ths=>ths.filter(t=>getComputedStyle(t).display!=="none").map(t=>(t.querySelector(".cf-head span")||t).innerText.trim())')
    check('Adjusted Opportunity (USD)' in heads, 'Kolonnevalget huskes efter genindlæsning')
    pg.click('#qsCols'); pg.wait_for_timeout(300)
    check(pg.evaluate("document.getElementById('qsColsPop').open"), 'Kolonner … åbner')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(200)
    check(not pg.evaluate("document.getElementById('qsColsPop').open") and pg.evaluate("document.activeElement&&document.activeElement.id") == 'qsCols', 'Escape lukker Kolonner … og sender fokus tilbage')
    call('POST', '/api/me/cols', {'view': 'qs', 'reset': True}, REN)
    st, sv = call('GET', '/api/me/cols?view=qs', profile=REN)
    check(not sv.get('saved'), 'Gendan standard fjerner det gemte valg')
    print('7) Find enheden:')
    pg.reload(); pg.wait_for_timeout(1200); L.nav(pg, '#qsPanel'); pg.wait_for_function("document.getElementById('qsRows').dataset.state==='ready'&&document.querySelectorAll('#qsRows tr').length===5", timeout=15000)
    btn = pg.locator('#qsRows [data-qs-find="%s"]' % INST(2))
    check(btn.get_attribute('aria-label') == 'Find enheden ' + INST(2), 'Find enheden har aria-label med nummeret')
    btn.click(); pg.wait_for_timeout(1500)
    check(pg.input_value('#findInput') == INST(2), 'Find enheden udfylder toplinjens Find enhed med instansnummeret')
    pg.screenshot(path='shots/qs_214_liste.png', full_page=False)
    pg.close()

    print('8) Data og import → QS-listen:')
    pa = page(ADMIN)
    L.nav(pa, '#settingsPanel'); pa.click('#settingsTabs [data-tab="data"]'); pa.wait_for_selector('#qsLinks a', timeout=15000)
    lk = pa.inner_text('#qsLinks')
    check(all(x in lk for x in ('Uenig med PMC · 1', 'Kræver afklaring · 1', 'Kun i QS · 1', 'Sikkert matchet · 2', 'Åbn QS-listen')), f'Fire links med antal og "Åbn QS-listen" ({lk})')
    check(pa.locator('#qsState').count() == 0 and pa.locator('#qsList').count() == 0, 'Den lille QS-liste er erstattet (én QS-liste)')
    # Samspil med Datakontrol (#208): begge kasser står i fanen Data og import, hver med sine egne tal
    check(pa.locator('#dkBlock').is_visible() and pa.locator('#qsBlock').is_visible(), 'Data og import viser både Datakontrol og QS-boksen (administrator)')
    check('Kun i PMC' not in lk, 'QS-boksens links blander ikke Datakontrollens "Kun i PMC" sammen med "Kun i QS"')
    pa.click('#qsLinks [data-qs-match="review"]'); pa.wait_for_function("document.getElementById('qsRows').dataset.state==='ready'&&document.querySelectorAll('#qsRows tr').length===1", timeout=15000)
    check(pa.input_value('#qsMatch') == 'review' and 'Kræver afklaring' in pa.inner_text('#qsRows'), 'Linket åbner QS-listen med Matchtilstand valgt og samme antal')
    # Samspil med firmaklik (#213): QS-listens firmafilter følger ikke med til Fornyelsesoverblikket og omvendt
    pa.click('#qsReset'); pa.wait_for_function("document.getElementById('qsRows').dataset.state==='ready'&&document.querySelectorAll('#qsRows tr').length===5", timeout=15000)
    pa.click('#qsRows button.qs-cust[data-qs-cust="%s"]' % C2); pa.wait_for_function("document.getElementById('qsRows').dataset.state==='ready'&&document.querySelectorAll('#qsRows tr').length===1", timeout=10000)
    check(pa.get_attribute('#qsRows button.qs-cust', 'title') == 'Vis kun linjer for ' + C2, 'Kundenavnet har samme værktøjstip som firmaklik i Fornyelsesoverblikket')
    L.nav(pa, '#renewalPanel'); pa.wait_for_timeout(2500)
    check(('Kunde: ' + C2) not in (pa.inner_text('#renewalPanel') if pa.locator('#renewalPanel').count() else ''), 'QS-listens firmafilter følger ikke med til Fornyelsesoverblikket')
    L.nav(pa, '#qsPanel'); pa.wait_for_function("document.getElementById('qsRows').dataset.state==='ready'", timeout=15000)
    print('9) "Se som …" og Min menu:')
    st, x = call('POST', '/api/me/menu', {'hidden': ['qsPanel']}, REN)
    check(st == 200, f'Min menu kan skjule QS-liste ({st})')
    pm = page(REN)
    check(pm.locator('.sidebar a.nav-item[href="#qsPanel"]').is_hidden() and pm.locator('.sidebar a.nav-item[href="#ciscoLicensePanel"]').is_visible(), 'Skjult i Min menu: kun QS-liste forsvinder')
    pm.close(); call('POST', '/api/me/menu', {'reset': True}, REN)
    pa.close()
    print('9b) Ny CCW-R-import, før Fornyelsesoverblikket er opdateret (review AFL-216-5):')
    st, pv = call('POST', '/api/ccwr/preview', body=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'svc2.xlsx'})
    st2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc2.xlsx', 'force_category': 'service'}, ADMIN)
    st3, d = call('GET', '/api/qs/lines', profile=REN)   # før noget andet har opdateret overblikket
    check(st == 200 and st2 == 200 and st3 == 200 and d.get('stale') is True, f'Serveren markerer QS-listen som forældet efter importen uden selv at opdatere ({d.get("stale")})')
    pn = L.browser_page(br, REN, viewport={'width': 1500, 'height': 1000}); pn.on('pageerror', lambda e: errs.append(str(e)))
    def stale_reply(route):   # fast svar: programmets øvrige kald ved sidestart opdaterer ellers overblikket med det samme
        r = route.fetch(); x = r.json(); x['stale'] = True; route.fulfill(response=r, json=x)
    pn.route('**/api/qs/lines*', stale_reply)
    pn.goto(B + '/#qsPanel'); pn.wait_for_function("document.getElementById('qsRows')&&document.getElementById('qsRows').dataset.state==='ready'", timeout=15000)
    check('ikke opdateret efter den seneste CCW-R-import' in pn.inner_text('#qsMsg'), 'Brugerfladen viser noten, når serveren melder forældet')
    # Route'en fjernes først på Fornyelsesoverblikket: siden henter QS-listen flere gange ved start, og fjernes route'en, mens
    # et svar stadig behandles, tegnes noten om under klikket ("Route is already handled" – ustabil, set sammen med PR #352)
    pn.click('#qsMsg [data-qs-act="renewal"]'); pn.wait_for_timeout(2500)
    check(pn.evaluate('document.body.dataset.view') == 'renewal', '"Åbn Fornyelsesoverblikket" åbner overblikket')
    pn.unroute_all(behavior='wait')
    st3, d = call('GET', '/api/qs/lines', profile=REN)
    check(d.get('stale') is False, 'Når overblikket er opdateret, er QS-listen ikke længere forældet')
    L.nav(pn, '#qsPanel'); pn.wait_for_function("document.getElementById('qsRows').dataset.state==='ready'", timeout=15000)
    check(pn.locator('#qsMsg [data-qs-stale]').count() == 0, 'Noten er væk igen')
    pn.close()
    print('10) 375 px:')
    ps = page(REN, viewport={'width': 375, 'height': 800})
    L.nav(ps, '#qsPanel'); ps.wait_for_function("document.getElementById('qsRows').dataset.state==='ready'&&document.querySelectorAll('#qsRows tr').length===5", timeout=15000)
    check(ps.evaluate('document.documentElement.scrollWidth<=window.innerWidth+1'), 'Ingen vandret rulning på siden ved 375 px')
    h = ps.evaluate("Math.round(document.getElementById('qsReset').getBoundingClientRect().height)")
    check(h >= 44, f'Knapper mindst 44 px høje ({h})')
    ps.screenshot(path='shots/qs_214_375.png', full_page=False)
    ps.close()
    check(not errs, 'Ingen JavaScript-fejl: ' + '; '.join(errs[:3]))
    br.close()
print('\n' + ('ALLE #214-UI-TESTS OK' if not fails else f'{len(fails)} FEJL'))
sys.exit(1 if fails else 0)
