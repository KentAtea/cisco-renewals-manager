"""#348 (v1.66.0) PR B: Service til produkt i brugerfladen – kassen i Indstillinger → Prisliste og "Vis serviceforslag" i Find enhed.
Designspec #347 afsnit 4 og 6 (issuecomment-7202354322), tillægget på #348 (issuecomment-7394241615) med Project Managers afgørelser
(issuecomment-7394770616) og testplanen (issuecomment-7393910757, tabel D og tillæggets punkt 4).

Dækker: kassens placering (efter GPL-kassen, før Cisco-prisstigning), tom tilstand ("Sådan henter du filen" foldet ud), afviste filer
(ikke .xlsx, GPL-filen i den forkerte kasse, intet programnavn), upload med fremdrift, forhåndsvisningens seks tekster ("Første
serviceprogram.", "Nyt serviceprogram – …", "Erstatter den aktive fil for …", navnet lidt anderledes, samme fil = Gem grå, ældre dato),
dækning med "(før: n)", Annullér (intet gemt, fokus på trækfeltet), Gem (ok-besked, fokus på overskriften), tabellen "Indlæste
serviceprogrammer" (én række pr. program, alfabetisk, navnet fra den første fil), alder og advarslen for ét og for flere gamle
programmer, "Tidligere filer" for to programmer (Aktiv/Erstattet). Find enhed: tom tilstand uden fil med "Gå til Prisliste" (kun
administrator, åbner fanen med fokus på trækfeltet), intet produkt-SKU, intet forslag (med programmernes navne), "Vis serviceforslag (n)"
med aria-expanded/aria-controls, ét program (programmet i overskriften, ingen programkolonne) og to programmer (programliste med antal
og "ingen forslag", kolonnen Serviceprogram først, sortering program → niveau → pris), de tre pris-tilstande og oplæsningen
(aria-label), "× n enheder" kun ved antal > 1, forklaringen med og uden GPL, højst 20 + "Vis alle n"/"Vis færre" (fokus bliver),
søgning på SKU, niveau og programnavn med oplæsning og "Ryd søgning", intet skrives i databasen, uden Se på Fornyelsesoverblik ingen
priser, Bo uden fanen Prisliste, 375 px uden vandret rulning (programmerne som kort, forslagene med etiketter).

Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data (TESTKUNDE … A/S, opdigtede
SKU'er, programnavne og priser; Anna = administrator, Bo, Dorthe). Kør fra repo-roden: python tests/stp_348_ui_test.py"""
import crm_login as L   # #183: testene logger ind som de opdigtede brugere
import sys, os, io, json, sqlite3, datetime, tempfile
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('tests'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import gpl_files as G
import stp_files as SF
from playwright.sync_api import sync_playwright

B = 'http://127.0.0.1:8765'
DB = os.path.abspath('renewals.db')
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

ADMIN = 'Anna'
if L.call('GET', '/api/renewal?view=all')[1].get('total'):
    sys.exit('Testen kræver en tom database (start serveren i en mappe uden renewals.db).')
T = datetime.date.today()
D = lambda n: T + datetime.timedelta(days=n)
cisco = lambda d: d.strftime('%d-%b-%Y').upper()
dk = lambda d: d.strftime('%d-%m-%Y')
TMP = tempfile.mkdtemp(prefix='crm_stp_ui_')
CSS, PB = 'CISCO SERVICES & SUPPORT', 'TEST-PROGRAM B'

print('0) Opdigtede brugere og udækkede enheder')
st, emps = L.call('GET', '/api/employees')
EMP = {e['display_name']: e['id'] for e in emps['employees']}
for nm, perms in (('Bo', {'home': 'view', 'renewal': 'view'}), ('Dorthe', {'home': 'view', 'customers': 'view'})):
    st, r = L.call('POST', '/api/users/access', {'id': EMP[nm], 'teams': ['renewal'], 'is_admin': False, 'perms': perms})
    check(st == 200, f'{nm}: {perms} ({st})')
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def unit(i, product, qty):
    return {'Product /Offer Name': product, 'Subscription ID/Contract Number': '', 'Status': 'NOT COVERED', 'End Date': '',
            'PAK/Serial Number': 'FUISTP%d' % i, 'Instance Number': str(3489000 + i), 'End Customer ID': '834890',
            'End Customer Name': 'TESTKUNDE STP UI A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': str(qty)}
UNITS = [unit(1, 'TEST-P1', 3), unit(2, 'TEST-P2', 1), unit(3, 'TEST-P3', 1), unit(9, 'TEST-P9', 1)]
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, r in enumerate(UNITS):
    ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
wb.close()
st, pv = L.call('POST', '/api/ccwr/preview', headers={'X-Filename': 'unc.xlsx', 'Content-Type': 'application/octet-stream'}, body=b.getvalue())
st2, cf = L.call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'unc.xlsx', 'force_category': 'service'})
check(st == 200 and st2 == 200, f'Fire udækkede enheder indlæst ({st}, {st2})')

P9 = [SF.m('TEST-P9' if j == 0 else '', 'TEST-S9-%02d' % j, 'Niveau %02d' % (j // 5), '$%d' % (100 + j)) for j in range(25)]
F_A = SF.write(os.path.join(TMP, 'Service_to_Product_CSS.xlsx'),
               [[SF.m('TEST-P1', 'TEST-S1', 'Basis', '$110'), SF.m('', 'TEST-S2', 'Udvidet', 'N/A'), *P9]], program=CSS, date=cisco(D(-7)))
F_B = SF.write(os.path.join(TMP, 'program_b.xlsx'),
               [[SF.m('TEST-P1', 'TEST-S5', 'Udvidet', '$30'), SF.m('TEST-P2', 'TEST-S6', 'Basis', '$20')]], program=PB, date=cisco(D(-40)))
F_B2 = SF.write(os.path.join(TMP, 'cisco_services.xlsx'),   # samme program (navnet lidt anderledes), ældre dato – filnavnet siger intet
                [[SF.m('TEST-P1', 'TEST-S5', 'Udvidet', '$32'), SF.m('TEST-P2', 'TEST-S6', 'Basis', '$20')]], program='test-program b', date=cisco(D(-45)))
F_A2 = SF.write(os.path.join(TMP, 'Service_to_Product_CSS_ny.xlsx'),
                [[SF.m('TEST-P1', 'TEST-S1', 'Basis', '$110'), SF.m('', 'TEST-S2', 'Udvidet', 'N/A'), *P9]], program=CSS, date=cisco(D(-35)))
F_NOPROG = SF.write(os.path.join(TMP, 'uden_program.xlsx'), [[SF.m('TEST-P1', 'TEST-S1', 'Basis', '$110')]], program=None)
F_GPL = G.write(os.path.join(TMP, 'Products_Services_EMEA.xlsx'), [[G.item('TEST-S1', '$120')]], title='Global Price List - EMEA - Effective : ' + cisco(D(-2)))


def db_state():
    with sqlite3.connect(DB) as c:
        return tuple(c.execute(q).fetchone()[0] for q in (
            'SELECT COUNT(*) FROM ccwr_lines', "SELECT COUNT(*) FROM ccwr_lines WHERE category='uncovered'", 'SELECT COUNT(*) FROM activity_log',
            'SELECT COUNT(*) FROM gpl_service_map', 'SELECT COUNT(*) FROM gpl_stp_files', 'SELECT COUNT(*) FROM renewal_edits'))


with sync_playwright() as p:
    br = p.chromium.launch()
    ctx = L.browser_context(br, viewport={'width': 1400, 'height': 900})
    pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.goto(B + '/#homePanel'); pg.wait_for_timeout(800)

    def find(q):
        pg.evaluate('q=>window.findDevice(q)', q)
        pg.wait_for_function("document.getElementById('findBody') && !/Søger i alle data/.test(document.getElementById('findBody').textContent)", timeout=30000)
        pg.wait_for_timeout(200)

    def close_find():
        pg.evaluate("()=>{const d=document.getElementById('findDialog');if(d&&d.open)d.close()}")

    def row_of(serial):
        return pg.locator('#findBody .find-row', has_text=serial)

    def expand(serial):
        btn = row_of(serial).locator('[data-stp-toggle]')
        btn.click()
        pg.wait_for_function("id=>{const e=document.getElementById(id);return e&&!e.hidden&&!/Henter/.test(e.textContent)}", arg=btn.get_attribute('aria-controls'), timeout=30000)
        return btn, pg.locator('#' + btn.get_attribute('aria-controls'))

    def settings_pris():
        L.nav(pg, '#settingsPanel'); pg.wait_for_timeout(400); pg.click('#settingsTabs [data-tab="pris"]')
        pg.wait_for_function("document.querySelector('#stpActive') && !/Henter/.test(document.querySelector('#stpActive').textContent)", timeout=30000)

    def upload(path):
        pg.set_input_files('#stpFile', path)
        pg.wait_for_function("document.getElementById('stpPrevH') || /Intet er gemt/.test(document.getElementById('stpMsg').textContent)", timeout=60000)

    def save_ok():
        pg.click('#stpSave')
        pg.wait_for_function("document.querySelector('#stpMsg .crm-note--ok')", timeout=60000); pg.wait_for_timeout(400)

    print('1) Find enhed uden fil (afsnit 6, tomme tilstande):')
    find('FUISTP1')
    t = row_of('FUISTP1').inner_text()
    check('Ingen serviceforslag – Ciscos liste Service til produkt er ikke indlæst.' in t and row_of('FUISTP1').locator('[data-stp-toggle]').count() == 0,
          'Uden fil: "Ingen serviceforslag – Ciscos liste Service til produkt er ikke indlæst." og ingen knap')
    go = row_of('FUISTP1').locator('[data-stp-go]')
    check(go.count() == 1 and go.inner_text() == 'Gå til Prisliste', 'Administratoren får linket "Gå til Prisliste"')
    go.click(); pg.wait_for_timeout(1500)
    check(pg.get_attribute('#settingsTabs [data-tab="pris"]', 'aria-selected') == 'true' and not pg.evaluate("document.getElementById('findDialog').open")
          and pg.evaluate("document.activeElement&&document.activeElement.id") == 'stpDrop', 'Linket lukker Find enhed og åbner Prisliste med fokus på trækfeltet')

    print('2) Kassen "Service til produkt" – placering og tom tilstand (afsnit 4):')
    settings_pris()
    order = pg.eval_on_selector_all('#settingsPanel [data-stab="pris"]', 'x=>x.filter(e=>!e.hidden).map(e=>e.id)')
    check(order == ['gplNote', 'gplBlock', 'stpBlock', 'prBlock'], f'Rækkefølge: fortrolighed, GPL, Service til produkt, Cisco-prisstigning ({order})')
    check(pg.inner_text('#stpH') == 'Service til produkt' and 'Én fil pr. serviceprogram. Bruges til forslag til service på udækkede enheder i Find enhed.' in pg.inner_text('#stpBlock'),
          'Overskrift og hjælpetekst')
    check('Ingen filer indlæst endnu. Uden filen vises ingen serviceforslag på udækkede enheder.' in pg.inner_text('#stpActive'), 'Tom tilstand')
    check(pg.evaluate("document.getElementById('stpHowGet').open"), '"Sådan henter du filen hos Cisco" er foldet ud i tom tilstand')
    check(pg.get_attribute('#stpDrop', 'role') == 'button' and pg.get_attribute('#stpDrop', 'tabindex') == '0'
          and 'Træk Service til produkt-filen hertil' in pg.inner_text('#stpDrop')
          and 'én fil pr. serviceprogram · op til 200 MB · tager et par minutter' in pg.inner_text('#stpDrop'), 'Trækfeltet (tekst, knap, tastatur)')
    check(not pg.is_visible('#stpHist'), 'Ingen "Tidligere filer" uden filer')

    print('3) Afviste filer (afsnit 4, tillæg 3.3):')
    txt = os.path.join(TMP, 'service.csv'); open(txt, 'w').write('x')
    pg.set_input_files('#stpFile', txt); pg.wait_for_timeout(300)
    check('Vælg Ciscos fil Service til produkt som .xlsx-fil. Intet er gemt.' in pg.inner_text('#stpMsg') and pg.get_attribute('#stpMsg [role]', 'role') == 'alert',
          'Ikke .xlsx: fejltekst med role=alert')
    upload(F_GPL)
    check('Det ligner Ciscos prisliste (Products & Services). Træk den i kassen Ciscos listepriser (GPL) ovenfor.' in pg.inner_text('#stpMsg')
          and 'Intet er gemt.' in pg.inner_text('#stpMsg') and pg.is_visible('#stpDrop'), 'GPL-filen i denne kasse: henvisning til GPL-kassen, trækfeltet igen')
    upload(F_NOPROG)
    check('Serviceprogrammets navn blev ikke fundet i filens første rækker. Hent filen igen i Ciscos Service to Product.' in pg.inner_text('#stpMsg')
          and 'Intet er gemt.' in pg.inner_text('#stpMsg'), 'Intet programnavn: tillæggets tekst + "Intet er gemt."')

    print('4) Første program: forhåndsvisning, Annullér og Gem:')
    pg.evaluate("""()=>{window.__stp=[];const o=document.getElementById('stpWork');new MutationObserver(()=>{const p=document.getElementById('stpBar'),s=document.getElementById('stpSteps');
     if(p&&s)window.__stp.push(p.tagName)}).observe(o,{childList:true,subtree:true,attributes:true})}""")
    upload(F_A)
    check('PROGRESS' in pg.evaluate('window.__stp'), 'Fremdriftsboks med <progress> og trinliste')
    check(pg.evaluate('document.activeElement.id') == 'stpPrevH' and not pg.is_visible('#stpDrop'), 'Fokus på "Forhåndsvisning – intet er gemt endnu."; trækfeltet skjult')
    pv = pg.inner_text('#stpPrev')
    check(f'Serviceprogram: {CSS} · Ciscos dato {dk(D(-7))} (7 dage gammel)' in pv, f'Første linje med program og Ciscos dato ({pv[:160]!r})')
    check(pg.inner_text('#stpSit') == 'Første serviceprogram.', 'Tekst: "Første serviceprogram."')
    check("27 koblinger" in pv and "2 produkt-SKU'er · 27 service-SKU'er" in pv, 'Antal koblinger, produkter og service-SKU\'er')
    check('Ciscos markører (Not Mapped, NONORD, N/A, Not Present, Not Available) læst som tomme felter:' in pv and 'Rækker uden service-SKU (sprunget over): 0' in pv,
          'Markører og rækker uden service-SKU')
    check('2 af 4 udækkede enheder får mindst ét serviceforslag.' in pv and '(før:' not in pv, 'Dækning efter Gem (uden "før" ved første program)')
    check(pg.eval_on_selector_all('#stpWork button.primary', 'x=>x.filter(b=>b.offsetParent).map(b=>[b.textContent,b.disabled])') == [['Gem serviceliste', False]],
          '"Gem serviceliste" er den eneste primære knap')
    pg.click('#stpCancel'); pg.wait_for_timeout(600)
    check('Annulleret – intet er gemt.' in pg.inner_text('#stpMsg') and pg.evaluate('document.activeElement.id') == 'stpDrop', 'Annullér: besked og fokus på trækfeltet')
    check(L.call('GET', '/api/stp')[1]['programs'] == [], 'Intet gemt efter Annullér')
    upload(F_A); save_ok()
    check(f'Servicelisten er gemt for {CSS}' in pg.inner_text('#stpMsg') and pg.evaluate('document.activeElement.id') == 'stpH', 'Gem: ok-besked og fokus på overskriften')
    check(pg.inner_text('#stpCount') == '1 serviceprogram indlæst.', '"1 serviceprogram indlæst."')
    rows = pg.eval_on_selector_all('#stpProgs tbody tr', 'x=>x.map(r=>[...r.children].map(c=>c.textContent))')
    check(len(rows) == 1 and rows[0][0] == CSS and rows[0][1] == 'Service_to_Product_CSS.xlsx' and rows[0][2] == dk(D(-7)) and rows[0][4:7] == ['2', '27', '7']
          and rows[0][7] == '7 dage gammel', f'Tabellen: program, fil, Ciscos dato, produkter, service-SKU\'er, niveauer, alder ({rows})')
    check(pg.locator('#stpProgs .status--neutral').count() == 1 and not pg.is_visible('#stpOld'), '7 dage = neutralt mærke, ingen advarsel')
    check(not pg.evaluate("document.getElementById('stpHowGet').open"), '"Sådan henter du filen" er foldet sammen, når der er filer')

    print('5) Find enhed med ét program (afsnit 6, tillæg 1.1):')
    before = db_state()
    find('FUISTP')
    btn, panel = expand('FUISTP1')
    check(btn.inner_text() == 'Vis serviceforslag (2)' and btn.get_attribute('aria-expanded') == 'true', '"Vis serviceforslag (2)" med aria-expanded')
    h = panel.locator('.stp-h').inner_text()
    check(h.startswith('Serviceforslag til TEST-P1') and f'(fra Service til produkt, {CSS}, {dk(D(-7))})' in h, f'Ét program: programmet står i overskriften ({h!r})')
    ths = panel.locator('thead th').all_inner_texts()
    check(ths == ['Serviceniveau', 'Service SKU', 'Listepris pr. enhed (12 mdr.)', '× 3 enheder'], f'Ingen programkolonne ved ét program ({ths})')
    btn.click(); pg.wait_for_timeout(200)
    check(btn.get_attribute('aria-expanded') == 'false' and not panel.is_visible(), 'Knappen folder sammen igen')
    close_find()
    check(db_state() == before, f'Intet er skrevet i databasen af Find enhed og forslagene ({before} → {db_state()})')

    print('6) Samme fil igen: Gem er grå (tillæg 3.2, PM-afgørelse 3):')
    settings_pris(); upload(F_A)
    check(pg.inner_text('#stpSit') == f'Filen er den samme som den aktive fil for {CSS} – der er ingen ændringer.', 'Tekst for samme fil')
    check(pg.is_disabled('#stpSave'), '"Gem serviceliste" er grå')
    pg.click('#stpCancel'); pg.wait_for_timeout(500)

    print('7) Nyt program ved siden af (AFL-I348-1):')
    upload(F_B)
    check(pg.inner_text('#stpSit') == f'Nyt serviceprogram – de andre indlæste programmer bevares (1: {CSS}).', 'Tekst for nyt program')
    check(pg.is_visible('#stpPrevOld') and '40 dage gammel' in pg.inner_text('#stpPrevOld'), 'Gul advarsel: filen er 40 dage gammel')
    check('(før: 2)' in pg.inner_text('#stpPrevCov') and '3 af 4 udækkede enheder' in pg.inner_text('#stpPrevCov'), f'Dækning med "(før: 2)" ({pg.inner_text("#stpPrevCov")!r})')
    save_ok()
    check(pg.inner_text('#stpCount') == '2 serviceprogrammer indlæst.', '"2 serviceprogrammer indlæst."')
    names = pg.eval_on_selector_all('#stpProgs tbody th', 'x=>x.map(e=>e.textContent)')
    check(names == [CSS, PB], f'Én række pr. program, alfabetisk ({names})')
    check(pg.inner_text('#stpOld') == f'Filen for {PB} er mere end 30 dage gammel. Hent en ny fil i Ciscos Service to Product og træk den ind her.', 'Advarsel for ét gammelt program')
    check(pg.locator('#stpProgs tr[data-stp-prog="TEST-PROGRAM B"] .status--pending').inner_text() == '40 dage gammel', 'Gult mærke på programmet')

    print('8) Ny fil for samme program – navnet lidt anderledes og ældre dato (tillæg 3.2):')
    upload(F_B2)
    sit = pg.inner_text('#stpSit')
    check(sit.startswith(f'Erstatter den aktive fil for {PB} (Ciscos dato {dk(D(-40))}). Den bevares til sporbarhed. De andre programmer ændres ikke.')
          and f'Navnet står som »test-program b« i filen – det er samme program som {PB}.' in sit, f'Erstatter + navnet lidt anderledes ({sit!r})')
    check(f'Filen har en ældre dato ({dk(D(-45))}) end den aktive fil for {PB} ({dk(D(-40))}). Du kan godt gemme den alligevel.' in pg.inner_text('#stpPrevOlder'),
          'Gul advarsel om ældre dato')
    check(not pg.is_disabled('#stpSave'), 'Gem kan bruges')
    save_ok()
    names = pg.eval_on_selector_all('#stpProgs tbody th', 'x=>x.map(e=>e.textContent)')
    check(names == [CSS, PB], f'Stadig to programmer; navnet fra programmets første fil ({names})')
    upload(F_A2); save_ok()
    check(pg.inner_text('#stpOld') == f'Filerne for {CSS} og {PB} er mere end 30 dage gamle. Hent en ny fil i Ciscos Service to Product og træk den ind her.',
          'Én advarsel, der nævner begge gamle programmer')
    check(pg.inner_text('#stpHist summary') == 'Tidligere filer (4)', '"Tidligere filer (4)"')
    pg.click('#stpHist summary')
    hist = pg.eval_on_selector_all('#stpHistBody tbody tr', 'x=>x.map(r=>[r.children[0].textContent,r.children[2].textContent,r.children[4].textContent])')
    check(hist == [[CSS, 'Service_to_Product_CSS_ny.xlsx', 'Aktiv'], [CSS, 'Service_to_Product_CSS.xlsx', 'Erstattet'],
                   [PB, 'cisco_services.xlsx', 'Aktiv'], [PB, 'program_b.xlsx', 'Erstattet']], f'Historik pr. program, nyeste først ({hist})')

    print('9) Find enhed med to programmer (tillæg 1–2):')
    before = db_state()
    find('FUISTP')
    btn, panel = expand('FUISTP1')
    check(btn.inner_text() == 'Vis serviceforslag (3)' and btn.get_attribute('aria-controls') == panel.get_attribute('id'), '"Vis serviceforslag (3)" med aria-controls')
    pt = panel.inner_text()
    check('Søgt i 2 serviceprogrammer fra Service til produkt:' in pt, 'Overskriften nævner 2 programmer')
    li = panel.locator('.stp-plist li').all_inner_texts()
    check(len(li) == 2 and li[0].startswith(f'{CSS} · Ciscos dato {dk(D(-35))} · 2 forslag') and li[1].startswith(f'{PB} · Ciscos dato {dk(D(-45))} · 1 forslag')
          and all('dage gammel' in x for x in li), f'Programlisten med dato, antal og alder ({li})')
    check("3 service-SKU'er i 2 serviceniveauer · 32,00 – 110,00 USD pr. enhed (12 mdr.)" in pt, 'Sammendrag med prisspænd')
    ths = panel.locator('thead th').all_inner_texts()
    check(ths == ['Serviceprogram', 'Serviceniveau', 'Service SKU', 'Listepris pr. enhed (12 mdr.)', '× 3 enheder'], f'Kolonnen Serviceprogram først ({ths})')
    rws = panel.locator('tbody tr').evaluate_all('x=>x.map(r=>[...r.children].map(c=>c.innerText.replace(/\\n/g," | ")))')
    check([r[:3] for r in rws] == [[CSS, 'Basis', 'TEST-S1'], [CSS, 'Udvidet', 'TEST-S2'], [PB, 'Udvidet', 'TEST-S5']], f'Sortering program → niveau ({[r[:3] for r in rws]})')
    check(rws[0][3] == '110,00 USD | Pris fra Service til produkt' and rws[0][4] == '330,00 USD | 3 × 110,00 · Pris fra Service til produkt',
          f'Pris fra Service til produkt, også ved × 3 ({rws[0][3:]})')
    check(rws[1][3] == 'Pris ikke oplyst af Cisco' and rws[1][4].startswith('–'), f'Uden pris: "Pris ikke oplyst af Cisco" og "–" ({rws[1][3:]})')
    labels = panel.locator('tbody tr').first.locator('td.stp-price').evaluate_all('x=>x.map(e=>e.getAttribute("aria-label"))')
    check(labels == ['110,00 USD, pris fra Service til produkt', '330,00 USD, 3 gange 110,00, pris fra Service til produkt'], f'Oplæsning af cellerne ({labels})')
    check('ingen pris' in panel.locator('tbody tr').nth(1).locator('td').nth(4).evaluate('e=>e.querySelector(".crm-sr").textContent'), '"–" har skjult tekst "ingen pris"')
    check(not panel.locator('[data-stp-all]').is_visible() and panel.locator('[data-stp-shown]').inner_text() == '', 'Højst 20 forslag: ingen "Vis alle"')
    check('Der er ingen aktiv GPL-liste, så priserne kommer fra serviceprogrammernes egne filer.' in pt and 'Kun visning – intet gemmes på enheden.' in pt,
          'Forklaring uden GPL og "Kun visning"')
    check(panel.locator('[data-stp-q]').get_attribute('placeholder') == 'SKU, serviceniveau eller serviceprogram'
          and panel.locator('label').inner_text() == 'Søg i forslagene', 'Søgefelt med synlig etiket og pladsholder')
    q = panel.locator('[data-stp-q]')
    q.fill('program b'); pg.wait_for_timeout(500)
    check(panel.locator('tbody tr').count() == 1 and panel.locator('[data-stp-live]').inner_text() == '1 forslag passer.', 'Søgning på programnavn: 1 forslag, læst op')
    q.fill('basis'); pg.wait_for_timeout(500)
    check(panel.locator('tbody tr').count() == 1, 'Søgning på serviceniveau')
    q.fill('program c'); pg.wait_for_timeout(500)
    check('Ingen forslag passer til »program c«.' in panel.inner_text() and not panel.locator('table').is_visible(), 'Ingen træffere: besked og ingen tabel')
    panel.locator('[data-stp-clear]').click(); pg.wait_for_timeout(200)
    check(panel.locator('tbody tr').count() == 3 and pg.evaluate('document.activeElement.hasAttribute("data-stp-q")') and q.input_value() == '', '"Ryd søgning": alle forslag og fokus i søgefeltet')
    t2 = row_of('FUISTP2').locator('[data-stp-toggle]')
    check(t2.inner_text() == 'Vis serviceforslag (1)', 'TEST-P2 har ét forslag (fra TEST-PROGRAM B)')
    b2, p2 = expand('FUISTP2')
    check(p2.locator('thead th').all_inner_texts() == ['Serviceprogram', 'Serviceniveau', 'Service SKU', 'Listepris pr. enhed (12 mdr.)'], 'Antal 1: ingen "× n"-kolonne')
    li2 = p2.locator('.stp-plist li').all_inner_texts()
    check(any(x.startswith(f'{CSS} · Ciscos dato') and '· ingen forslag' in x for x in li2), f'Et program uden forslag står med "ingen forslag" ({li2})')
    nf = row_of('FUISTP3').locator('[data-stp-empty]')
    pg.wait_for_timeout(500)
    check(nf.inner_text() == f'Cisco har ingen service til produktet TEST-P3 i de 2 indlæste serviceprogrammer ({CSS}, {PB}).', f'Intet forslag: programmernes navne ({nf.inner_text()!r})')
    b9, p9 = expand('FUISTP9')
    check(b9.inner_text() == 'Vis serviceforslag (25)' and p9.locator('tbody tr').count() == 20 and 'Viser 20 af 25.' in p9.inner_text(), 'Højst 20 rækker: "Viser 20 af 25."')
    lv = p9.locator('.stp-tbl tbody tr').evaluate_all('x=>x.map(r=>r.children[1].textContent)')
    check(lv == sorted(lv), 'Sorteret efter serviceniveau')
    al = p9.locator('[data-stp-all]')
    check(al.inner_text() == 'Vis alle 25', '"Vis alle 25"')
    al.click(); pg.wait_for_timeout(200)
    check(p9.locator('tbody tr').count() == 25 and al.inner_text() == 'Vis færre' and pg.evaluate('document.activeElement.hasAttribute("data-stp-all")'),
          '"Vis alle": 25 rækker, knappen hedder "Vis færre" og beholder fokus')
    al.click(); pg.wait_for_timeout(200)
    check(p9.locator('tbody tr').count() == 20, '"Vis færre": 20 rækker igen')
    close_find()
    check(db_state() == before, f'Intet er skrevet i databasen af Find enhed og forslagene ({before} → {db_state()})')

    print('10) Med GPL-liste: GPL-prisen uden ekstra tekst (ejerens prisregel):')
    st, gp = L.call('POST', '/api/gpl/kontrol', headers={'X-Filename': 'Products_Services_EMEA.xlsx', 'Content-Type': 'application/octet-stream'}, body=open(F_GPL, 'rb').read())
    st2, r = L.call('POST', '/api/gpl/gem', {'token': gp.get('token')})
    check(st == 200 and st2 == 200, f'GPL-liste med TEST-S1 = 120 USD gemt ({st}, {st2})')
    find('FUISTP1'); btn, panel = expand('FUISTP1')
    r0 = panel.locator('tbody tr').first.evaluate('r=>[...r.children].map(c=>c.innerText.replace(/\\n/g," | "))')
    check(r0[2] == 'TEST-S1' and r0[3] == '120,00 USD' and r0[4] == '360,00 USD | 3 × 120,00', f'TEST-S1: 120,00 USD fra GPL uden tekst ({r0})')
    check(f'Beløb uden ekstra tekst er Ciscos listepris (GPL) fra prislisten med dato {dk(D(-2))}.' in panel.inner_text(), 'Forklaringen nævner GPL-listens dato')
    close_find()

    print('11) Rettigheder: Bo og Dorthe (K7):')
    ctx2 = L.browser_context(br, 'Bo', viewport={'width': 1400, 'height': 900})
    pb = ctx2.new_page(); pb.on('pageerror', lambda e: errs.append(str(e))); pb.goto(B + '/#settingsPanel'); pb.wait_for_timeout(1500)
    check(pb.locator('#settingsTabs [data-tab="pris"]').count() == 0 and not pb.is_visible('#stpBlock'), 'Bo: ingen fane Prisliste og ingen kasse')
    check(L.call('GET', '/api/stp', profile='Bo')[0] == 403, 'Serveren afviser /api/stp for Bo')
    pb.evaluate("q=>window.findDevice(q)", 'FUISTP1'); pb.wait_for_function("!/Søger/.test(document.getElementById('findBody').textContent)", timeout=30000)
    pb.locator('[data-stp-toggle]').click(); pb.wait_for_selector('.stp-sug table', timeout=30000)
    check('120,00 USD' in pb.inner_text('.stp-sug'), 'Bo (Se på Fornyelsesoverblik) ser priserne')
    ctx2.close()
    ctx3 = L.browser_context(br, 'Dorthe', viewport={'width': 1400, 'height': 900})
    pd = ctx3.new_page(); pd.on('pageerror', lambda e: errs.append(str(e))); pd.goto(B + '/#homePanel'); pd.wait_for_timeout(1200)
    pd.evaluate("q=>window.findDevice(q)", 'FUISTP1'); pd.wait_for_function("!/Søger/.test(document.getElementById('findBody').textContent)", timeout=30000)
    pd.locator('[data-stp-toggle]').click(); pd.wait_for_selector('.stp-sug table', timeout=30000)
    st_ = pd.inner_text('.stp-sug')
    check(pd.locator('.stp-sug thead th').all_inner_texts() == ['Serviceprogram', 'Serviceniveau', 'Service SKU'] and 'USD' not in st_
          and 'Pris fra Service til produkt' not in st_ and 'GPL' not in st_, 'Dorthe (uden Se på Fornyelsesoverblik): SKU og niveau, ingen priser, prisspænd eller forklaring')
    ctx3.close()

    print('12) 375 px:')
    ctx4 = L.browser_context(br, viewport={'width': 375, 'height': 800})
    pm = ctx4.new_page(); pm.on('pageerror', lambda e: errs.append(str(e))); pm.goto(B + '/#settingsPanel'); pm.wait_for_timeout(1200)
    if pm.locator('#settingsTabs [data-tab="pris"]').count():
        pm.click('#settingsTabs [data-tab="pris"]')
    pm.wait_for_selector('#stpProgs', timeout=30000); pm.wait_for_timeout(400)
    check(pm.evaluate('document.documentElement.scrollWidth') <= 376, f'Kassen: ingen vandret rulning ({pm.evaluate("document.documentElement.scrollWidth")} px)')
    check(pm.evaluate("getComputedStyle(document.querySelector('#stpProgs thead')).display") == 'none'
          and pm.evaluate("getComputedStyle(document.querySelector('#stpProgs tbody tr')).display") == 'block', 'Programmerne som kort')
    pm.screenshot(path='shots/stp_348_375_box.png', full_page=False) if os.path.isdir('shots') else None
    pm.evaluate("q=>window.findDevice(q)", 'FUISTP1'); pm.wait_for_function("!/Søger/.test(document.getElementById('findBody').textContent)", timeout=30000)
    pm.locator('[data-stp-toggle]').click(); pm.wait_for_selector('.stp-sug table', timeout=30000); pm.wait_for_timeout(300)
    check(pm.evaluate("getComputedStyle(document.querySelector('.stp-tbl thead')).display") == 'none'
          and pm.evaluate("getComputedStyle(document.querySelector('.stp-tbl td'),'::before').content") == '"Serviceprogram"', 'Forslagene som rækker med etiket; Serviceprogram først')
    wide = pm.evaluate("(()=>{const d=document.getElementById('findDialog');return [d.scrollWidth,d.clientWidth,document.documentElement.scrollWidth]})()")
    check(wide[0] <= wide[1] + 1 and wide[2] <= 376, f'Find enhed: ingen vandret rulning ({wide})')
    hgt = pm.evaluate("Math.round(document.querySelector('.stp-sug [data-stp-q]').getBoundingClientRect().height)")
    check(pm.evaluate("Math.round(document.querySelector('[data-stp-toggle]').getBoundingClientRect().height)") >= 44, 'Knappen er mindst 44 px høj')
    pm.screenshot(path='shots/stp_348_375_find.png', full_page=False) if os.path.isdir('shots') else None
    ctx4.close()
    check(not errs, f'Ingen JavaScript-fejl ({errs[:2]})')
    br.close()

import shutil
shutil.rmtree(TMP, ignore_errors=True)
print('\nFEJL: %d' % len(fails) if fails else '\nAlle tjek bestået.')
sys.exit(1 if fails else 0)
