"""#229 (v1.52.0) i brugerfladen: Ret serviceansvarlig for kunden i Fornyelsesoverblikket.

Designspec issuecomment-6639214565 med ejerens valg A (usikkert kundematch -> kun den ene Cisco-konto). Kontrollerer i browseren:
 1. Ansvarlig-cellen: navn, kilde, knappen Ret (Vælg uden ansvarlig) med beskrivende navn.
 2. Vinduet: kunde med debitor og antal Cisco-konti, "Nu", vælgeren har fokus, forhåndsvisning pr. konto med I alt, "Vis de N
    linjer", "N af dem vises ikke i listen lige nu", info-linjen og "Gem for hele koncernen (N linjer)".
 3. Gem: alle kundens linjer – også på den anden Cisco-konto, som ikke vises i listen – får den nye ansvarlige ("sat manuelt"),
    beskeden over listen, fokus tilbage på knappen, aktivitetsloggen.
 4. Samme person igen: Gem er grå med teksten "… er allerede ansvarlig på alle N linjer".
 5. Usikker konto: gul advarsel, "Gem for kontoen (N linjer)", kun kontoens linjer ændres (konto med lignende navn urørt).
 6. Ændret imens: gul besked og ny forhåndsvisning i vinduet; intet gemt.
 7. "Brug automatisk ansvarlig …": bekræftelsesvindue med "Forventet bagefter"; resultatet = forhåndsvisningen.
 8. Tastatur: Escape lukker uden at gemme, fokus tilbage på Ret.
 9. Rettigheder: Bo (kun Se) ser ingen knap og serveren afviser (403); "Se som …" Carl: ingen knap, serveren afviser.
10. 375 px: vinduet fylder skærmen, knapper mindst 44 px, ingen vandret rulning. Ingen JavaScript-fejl.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data:
Anna = administrator, Bo = kun Se på Fornyelsesoverblik, Carl = Se og rette. Kør fra repo-roden: python tests/serviceansvarlig_229_ui_test.py"""
import crm_login as L
import sys, os, io, datetime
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
ALFA, ALFA2, BETA, BETA2 = 'TESTKUNDE ALFA A/S', 'TESTKUNDE ALFA NORD A/S', 'TESTKUNDE BETA ApS', 'TESTKUNDE BETA APS DANMARK'
# (instans, serie, GU, konto-ID, kontonavn, debitornummer i QS)
CISCO = [('229901', 'FOCW1', '9901', '7901', ALFA, '10001'), ('229902', 'FOCW2', '9901', '7901', ALFA, ''), ('229903', 'FOCW3', '9901', '7901', ALFA, ''),
         ('229911', 'FOCW11', '9902', '7902', ALFA2, '10001'), ('229912', 'FOCW12', '9902', '7902', ALFA2, ''),
         ('229951', 'FOCW51', '9951', '7951', BETA, ''), ('229952', 'FOCW52', '9951', '7951', BETA, ''),
         ('229961', 'FOCW61', '9961', '7961', BETA2, '')]
QS_OWNER = {'229901': 'Bo', '229911': 'Anna', '229951': 'Bo', '229961': 'Anna'}


def ccwr_file():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, (inst, ser, gu, ec, ecn, _) in enumerate(CISCO):
        row = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9229%03d' % i, 'Status': 'ACTIVE', 'End Date': F(END),
               'Start Date': F(END - datetime.timedelta(days=364)), 'PAK/Serial Number': ser, 'Instance Number': inst, 'Service SKU': 'CON-SNT-C9300',
               'Service Level/Offer Type': 'SNT', 'End Customer ID': ec, 'End Customer Name': ecn, 'End Customer GU': gu, 'End Customer GU Name': ecn,
               'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
        ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
    wb.close(); return b.getvalue()


H = list(qs.HEADERS.values())
def qs_file():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Sheet1'); ws.write_row(0, 0, H)
    for i, (inst, ser, *_, no) in enumerate([c for c in CISCO if c[0] in QS_OWNER]):
        d = {h: '' for h in H}
        d.update({'TableName': 'Service', '[D Item Name]': 'C9300-48P', 'D Service Level': 'SNT', 'Debitor Navn': ALFA if no else '', 'Debitor Nummer': no,
                  'Quantity': 1, 'InstansId': inst, 'SerieNummer': ser, '[D Item End Date]': (END - datetime.date(1899, 12, 30)).days,
                  'Service Ansvarlig': QS_OWNER[inst], 'KAM': '', 'Servicetilstand': 'Tilvalgt'})
        for j, h in enumerate(H):
            v = d.get(h, '')
            (ws.write_number if isinstance(v, (int, float)) else ws.write_string)(1 + i, j, v if isinstance(v, (int, float)) else str(v))
    wb.close(); return b.getvalue()


def owners():
    st, d = L.call('GET', '/api/renewal?limit=500&tab=all&q=TESTKUNDE')
    return {x['instance']: (x.get('owner') or '', x.get('owner_src') or '') for x in d.get('rows', []) if x.get('src') == 'cisco'}


print('0) Opdigtede data og brugere')
L.admin_sid()
st, emps = L.call('GET', '/api/employees')
EMP = {e['display_name']: e['id'] for e in emps['employees']}
st, r = L.call('POST', '/api/users/access', {'id': EMP['Bo'], 'teams': ['renewal'], 'is_admin': False, 'perms': {'home': 'view', 'renewal': 'view'}})
check(st == 200, f'Bo: kun Se på Fornyelsesoverblik ({st})')
st, r = L.call('POST', '/api/users/access', {'id': EMP['Carl'], 'teams': ['renewal'], 'is_admin': False, 'perms': {'home': 'view', 'renewal': 'edit'}})
check(st == 200, f'Carl: Se og rette på Fornyelsesoverblik ({st})')
st, pv = L.call('POST', '/api/ccwr/preview', body=ccwr_file(), headers={'X-Filename': 'svc.xlsx'})
st2, _ = L.call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'})
check(st == 200 and st2 == 200, 'CCW-R-filen er indlæst')
L.call('GET', '/api/renewal?limit=10')
st, pv = L.call('POST', '/api/pmc/import', body=qs_file(), headers={'X-Filename': 'QS.xlsx'})
st2, _ = L.call('POST', '/api/qs/confirm', {'token': pv.get('token')})
check(st == 200 and st2 == 200, 'QS-filen er indlæst')
for acc in ('7901', '7902'):   # #295 (E7): kontiens linjer uden QS-debitor placeres på debitor 10001 (afløser Kundematch)
    st, r = L.call('POST', '/api/kundekort/act', {'action': 'place_account', 'customer_id': acc, 'debitor': '10001'})
    check(st == 200, f'Cisco-konto {acc} placeret på debitor 10001 ({st} {r.get("error", "")})')
O0 = owners()
check(O0.get('229901') == ('Bo', 'QS') and O0.get('229911') == ('Anna', 'QS'), f'Forudsætning: ansvarlige fra QS ({O0})')

with sync_playwright() as p:
    br = p.chromium.launch()
    errs = []

    def page(profile, **kw):
        pg = L.browser_page(br, profile, viewport=kw.get('viewport', {'width': 1440, 'height': 1000}))
        pg.on('pageerror', lambda e: errs.append(str(e)))
        pg.goto(B); pg.wait_for_timeout(1200)
        return pg

    def renewal(pg, q):
        L.nav(pg, '#renewalPanel')
        pg.wait_for_selector('#rnTabs', timeout=30000)
        if pg.get_attribute('#rnTabs [aria-selected=true]', 'data-tab') != 'all':
            pg.click('#rnTabs [data-tab=all]'); pg.wait_for_timeout(800)
        pg.fill('#rnQ', q); pg.wait_for_timeout(1400)
        pg.wait_for_function("document.querySelectorAll('#rnRows tr[data-rid]').length>0", timeout=30000)

    def row(pg, inst):
        return pg.locator('#rnRows tr[data-rid]', has=pg.locator(f'td:text-is("{inst}")'))

    def btn(pg, inst):
        return row(pg, inst).locator('[data-owner-cid]')

    def open_dlg(pg, inst):
        btn(pg, inst).click()
        pg.wait_for_selector('#owDlg[open]', timeout=5000)
        pg.wait_for_function("!document.querySelector('#owSel').disabled", timeout=10000)

    def pick(pg, name):
        pg.select_option('#owSel', name)
        pg.wait_for_function("document.querySelector('#owPrev h4,#owPrev .crm-note')", timeout=10000); pg.wait_for_timeout(200)

    print('1) Ansvarlig-cellen')
    pg = page('')
    renewal(pg, ALFA + ' ')   # kun konto 7901 vises (ALFA NORD er ikke med i søgningen)
    pg.fill('#rnQ', 'TESTKUNDE ALFA A/S'); pg.wait_for_timeout(1400)
    vis = pg.eval_on_selector_all('#rnRows tr[data-rid]', 'r=>r.length')
    b = btn(pg, '229901')
    check(b.count() == 1 and b.inner_text().strip().endswith('Ret'), 'Knappen Ret står i Ansvarlig-cellen')
    check(b.get_attribute('aria-label') == 'Ret serviceansvarlig for ' + ALFA, 'Knappen har navnet "Ret serviceansvarlig for <kunde>"')
    check('via qs' in row(pg, '229901').inner_text(), 'Kilden vises som før ("via qs")')

    print('2) Vinduet')
    open_dlg(pg, '229901')
    check(pg.evaluate("document.activeElement.id") == 'owSel', 'Fokus står på vælgeren')
    who = pg.inner_text('#owWho')
    check(ALFA in who and 'Debitor 10001' in who and '2 Cisco-konti' in who, f'Kunden med debitor og 2 Cisco-konti ({who!r})')
    now = pg.inner_text('#owNow')
    check('Bo på' in now and 'Anna på' in now, f'"Nu" viser ansvarlige med antal ({now!r})')
    check(pg.inner_text('#owSrc').strip() == 'Automatisk' and pg.is_hidden('#owAuto'), 'Kilde: Automatisk; ingen "Brug automatisk ansvarlig"')
    check(pg.is_disabled('#owOk'), 'Gem er grå, før en person er valgt')
    opts = pg.eval_on_selector_all('#owSel option', 'o=>o.map(x=>x.textContent)')
    check('Carl' in opts and '(ingen)' not in opts, 'Vælgeren har medarbejderne og ingen "(ingen)"')
    pick(pg, 'Carl')
    prev = pg.inner_text('#owPrev')
    check('Det her ændres, når du gemmer' in prev and 'I alt 5 · Service 5 · Licenser 0' in prev, f'Forhåndsvisningen med I alt ({prev[-120:]!r})')
    check('7902' in prev and '7901' in prev, 'Én række pr. Cisco-konto – også kontoen, der ikke er i listen')
    check('Vis de 5 linjer' in prev and '2 af dem vises ikke i listen lige nu (filter eller anden side)' in prev, '"Vis de 5 linjer" og "2 af dem vises ikke i listen lige nu"')
    pg.click('#owLinesBtn'); pg.wait_for_timeout(200)
    check(pg.is_visible('#owLines') and pg.locator('#owLines tbody tr').count() == 5, '"Vis de 5 linjer" folder linjerne ud')
    check('også nye linjer ved senere import' in pg.inner_text('#owInfo') and 'Subscriptions ændres ikke' in pg.inner_text('#owInfo'), 'Info-linjen')
    check(pg.inner_text('#owOk').strip() == 'Gem for hele koncernen (5 linjer)' and not pg.is_disabled('#owOk'), '"Gem for hele koncernen (5 linjer)"')
    pg.screenshot(path='shots/serviceansvarlig_229_dlg.png')

    print('3) Gem')
    pg.click('#owOk')
    pg.wait_for_function("!document.querySelector('#owDlg').open", timeout=10000)
    pg.wait_for_selector('.ow-msg', timeout=10000); pg.wait_for_timeout(600)
    O1 = owners()
    check(all(O1[i] == ('Carl', 'Sat manuelt') for i in ('229901', '229902', '229903', '229911', '229912')), f'Alle 5 linjer på begge konti har Carl ({O1})')
    check(all(O1[i] == O0[i] for i in ('229951', '229952', '229961')), 'Andre kunders linjer er urørte')
    msg = pg.inner_text('.ow-msg')
    check('Carl er nu serviceansvarlig for ' + ALFA + '. 5 linjer er ændret. Gemt i aktivitetsloggen.' in msg, f'Beskeden over listen ({msg!r})')
    check('sat manuelt' in row(pg, '229901').inner_text() and 'Carl' in row(pg, '229901').inner_text(), 'Listen viser Carl · sat manuelt')
    check(pg.evaluate("document.activeElement.dataset.ownerRid") == row(pg, '229901').get_attribute('data-rid'), 'Fokus er tilbage på rækkens knap')
    st, lg = L.call('GET', '/api/activity/log?action=owner_rule_set')
    ev = [x for x in (lg.get('rows') or []) if x.get('action') == 'owner_rule_set'] if isinstance(lg, dict) else []
    check(len(ev) == 1 and ev[0].get('new_value') == 'Carl' and ev[0].get('actor') == 'Anna', f'Aktivitetsloggen har rettelsen ({ev[:1]})')

    print('4) Samme person igen')
    open_dlg(pg, '229901')
    check('Sat manuelt' in pg.inner_text('#owSrc') and 'af Anna' in pg.inner_text('#owSrc') and pg.is_visible('#owAuto'), 'Mærket "Sat manuelt af Anna" og "Brug automatisk ansvarlig …"')
    pick(pg, 'Carl')
    check('Carl er allerede ansvarlig på alle 5 linjer.' in pg.inner_text('#owPrev') and pg.is_disabled('#owOk'), 'Gem er grå: "Carl er allerede ansvarlig på alle 5 linjer."')

    print('5) Escape lukker uden at gemme')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(300)
    check(not pg.evaluate("document.querySelector('#owDlg').open") and pg.evaluate("document.activeElement.dataset.ownerRid") == row(pg, '229901').get_attribute('data-rid'),
          'Vinduet er lukket, og fokus er på Ret')
    check(owners() == O1, 'Intet er ændret')

    print('6) Ændret imens')
    open_dlg(pg, '229902'); pick(pg, 'Dorthe')
    st, pl = L.call('POST', '/api/renewal/owner/preview', {'customer_id': '7901', 'action': 'set', 'owner': 'Erik'})
    st, sv = L.call('POST', '/api/renewal/owner/save', {'customer_id': '7901', 'action': 'set', 'owner': 'Erik', 'key_check': pl['key_check']})
    check(st == 200, 'En anden har imens sat Erik')
    pg.click('#owOk'); pg.wait_for_timeout(1200)
    check(pg.evaluate("document.querySelector('#owDlg').open") and 'mens du havde vinduet åbent' in pg.inner_text('#owWarn'), 'Gul besked i vinduet, vinduet står åbent')
    check('Erik' in pg.inner_text('#owSrc') or 'Erik' in pg.inner_text('#owNow'), 'Den nye situation (Erik) vises')
    check(all(v[0] == 'Erik' for k, v in owners().items() if k.startswith('22990') or k.startswith('22991')), 'Dorthe er ikke gemt')
    pg.click('#owDlg [data-x]:not(.ow-x)'); pg.wait_for_timeout(300)

    print('7) Brug automatisk ansvarlig')
    pg.fill('#rnQ', 'TESTKUNDE ALFA A/S'); pg.wait_for_timeout(1400)
    open_dlg(pg, '229901')
    pg.click('#owAuto'); pg.wait_for_selector('#owAutoDlg[open]', timeout=5000)
    pg.wait_for_function("!document.querySelector('#owAOk').disabled", timeout=10000)
    at = pg.inner_text('#owAutoDlg')
    check('Kundens manuelle valg (Erik) fjernes.' in at and 'Forventet bagefter' in at and 'Kunden får ikke længere én fælles ansvarlig.' in at, 'Bekræftelsen med "Forventet bagefter" og note')
    exp = pg.eval_on_selector_all('#owAT tbody tr', 'r=>r.map(x=>[x.cells[0].innerText.trim(),Number(x.cells[1].innerText.replace(/\\D/g,""))])')
    pg.click('#owAOk'); pg.wait_for_selector('.ow-msg', timeout=10000); pg.wait_for_timeout(800)
    O2 = owners()
    got = {}
    for i in ('229901', '229902', '229903', '229911', '229912'):
        got[O2[i][0] or 'ingen'] = got.get(O2[i][0] or 'ingen', 0) + 1
    check(got == {k: v for k, v in exp}, f'Resultatet = "Forventet bagefter" ({exp} / {got})')
    check(O2['229901'] == ('Bo', 'QS') and O2['229911'] == ('Anna', 'QS'), 'De automatiske regler gælder igen')
    check('følger nu de automatiske regler' in pg.inner_text('.ow-msg'), 'Beskeden efter fjernelsen')

    print('8) Usikker konto (valg A)')
    pg.fill('#rnQ', 'TESTKUNDE BETA'); pg.wait_for_timeout(1400)
    b = btn(pg, '229952')
    check(b.inner_text().strip().endswith('Ret') and 'via samme cisco-konto' in row(pg, '229952').inner_text(), 'Linjen uden egen ansvarlig viser kilden og Ret')
    open_dlg(pg, '229951')
    w = pg.inner_text('#owWarn')
    check('kun de 2 linjer på Cisco-konto 7951' in w and 'Andre konti – også med et lignende navn – ændres ikke.' in w, f'Gul advarsel ({w!r})')
    check(pg.locator('#owKm').count() == 1 and pg.inner_text('#owKm') == 'Placér kontoen på en debitor i Kundekartoteket', 'Link til Kundekartoteket (Uden debitor) – #295 afløser Kundematch')
    check('Cisco-konto 7951 · ikke koblet sikkert til en kunde' in pg.inner_text('#owWho'), 'Overskriften: "Cisco-konto 7951 · ikke koblet sikkert til en kunde"')
    pick(pg, 'Dorthe')
    check(pg.inner_text('#owOk').strip() == 'Gem for kontoen (2 linjer)', '"Gem for kontoen (2 linjer)"')
    pg.click('#owOk'); pg.wait_for_selector('.ow-msg', timeout=10000); pg.wait_for_timeout(600)
    O3 = owners()
    check(O3['229951'] == O3['229952'] == ('Dorthe', 'Sat manuelt') and O3['229961'] == O0['229961'], 'Kun konto 7951 ændret – BETA APS DANMARK er urørt')

    print('8b) Kontoen placeres senere på en debitor: kontoreglen kan fjernes (review AFL-247-2)')
    st, r = L.call('POST', '/api/kundekort/act', {'action': 'place_account', 'customer_id': '7951', 'debitor': '10001'})
    check(st == 200, f'Cisco-kontoen er placeret på en debitor ({st} {r.get("error", "")})')
    pg.fill('#rnQ', 'TESTKUNDE BETA'); pg.wait_for_timeout(300); pg.fill('#rnQ', 'TESTKUNDE BETA ApS'); pg.wait_for_timeout(1600)
    open_dlg(pg, '229951')
    src = pg.inner_text('#owSrc')
    check(pg.locator('#owWarn .ow-warn').count() == 0 and 'Debitor 10001' in pg.inner_text('#owWho'), 'Linjen har nu en debitor (ingen gul advarsel)')
    check('Sat manuelt' in src and 'Cisco-konto 7951: Dorthe' in src, f'Vinduet viser kontoreglen, der stadig gælder ({src!r})')
    check(pg.is_visible('#owAuto'), '"Brug automatisk ansvarlig …" vises')
    pg.click('#owAuto'); pg.wait_for_selector('#owAutoDlg[open]', timeout=5000)
    pg.wait_for_function("!document.querySelector('#owAOk').disabled", timeout=10000)
    check('Dorthe på Cisco-konto 7951' in pg.inner_text('#owAutoDlg'), 'Bekræftelsen nævner kontoreglen')
    pg.click('#owAOk'); pg.wait_for_selector('.ow-msg', timeout=10000); pg.wait_for_timeout(800)
    O4 = owners()
    check(O4['229951'] == ('Bo', 'QS') and O4['229952'] == ('Bo', 'Samme Cisco-konto'), f'Automatisk ansvarlig igen ({O4["229951"]}, {O4["229952"]})')
    check(O4['229961'] == O0['229961'], 'Konto med lignende navn er urørt')
    st, lg = L.call('GET', '/api/activity/log?action=owner_rule_removed')
    check(any('Dorthe (sat manuelt for Cisco-konto 7951)' in (x.get('old_value') or '') for x in lg.get('rows', [])), 'Fjernelsen er logget')
    st, r = L.call('POST', '/api/kundekort/act', {'action': 'release_account', 'customer_id': '7951'})
    check(st == 200, 'Placeringen af konto 7951 er løsnet igen (resten af testen bruger kun ALFA)')
    pg.close()

    print('9) Rettigheder og "Se som …"')
    pb = page('Bo')
    renewal(pb, 'TESTKUNDE ALFA')
    check(pb.locator('#rnRows [data-owner-cid]').count() == 0, 'Bo (kun Se): ingen Ret/Vælg-knap')
    st, r = L.call('POST', '/api/renewal/owner/preview', {'customer_id': '7901', 'action': 'set', 'owner': 'Bo'}, profile='Bo')
    st2, r2 = L.call('POST', '/api/renewal/owner/save', {'customer_id': '7901', 'action': 'set', 'owner': 'Bo', 'key_check': 'x'}, profile='Bo')
    check(st == 403 and st2 == 403, f'Serveren afviser Bo ({st}, {st2})')
    pb.close()
    pc = page('Carl')
    renewal(pc, 'TESTKUNDE ALFA')
    check(pc.locator('#rnRows [data-owner-cid]').count() > 0, 'Carl (Se og rette, ikke administrator): knappen vises')
    st, pl = L.call('POST', '/api/renewal/owner/preview', {'customer_id': '7902', 'action': 'set', 'owner': 'Frida'}, profile='Carl')
    st2, r2 = L.call('POST', '/api/renewal/owner/save', {'customer_id': '7902', 'action': 'set', 'owner': 'Frida', 'key_check': pl.get('key_check')}, profile='Carl')
    check(st == 200 and st2 == 200 and r2.get('changed') == 5, f'Carl kan gemme for kunden ({st}, {st2}, {r2.get("changed")})')
    pc.close()
    st, r = L.call('POST', '/api/auth/view-as', {'employee_id': EMP['Carl']})
    check(st == 200, 'Administratoren ser programmet som Carl')
    pv = page('')
    renewal(pv, 'TESTKUNDE ALFA')
    check(pv.locator('#rnRows [data-owner-cid]').count() == 0, '"Se som …": ingen Ret/Vælg-knap')
    st, r = L.call('POST', '/api/renewal/owner/preview', {'customer_id': '7901', 'action': 'set', 'owner': 'Bo'})
    check(st == 403 and r.get('read_only'), f'"Se som …": serveren afviser ({st})')
    pv.close()
    L.call('POST', '/api/auth/view-as/stop')

    print('10) 375 px')
    pm = page('', viewport={'width': 375, 'height': 800})
    renewal(pm, 'TESTKUNDE ALFA')
    bb = btn(pm, '229901')
    bb.scroll_into_view_if_needed()
    check(round(bb.bounding_box()['height']) >= 44, f'Ret er mindst 44 px høj ({bb.bounding_box()["height"]})')
    open_dlg(pm, '229901'); pick(pm, 'Gustav')
    box = pm.eval_on_selector('#owDlg', 'd=>{const r=d.getBoundingClientRect();return [r.width,r.height]}')
    check(box[0] >= 374 and box[1] >= 790, f'Vinduet fylder skærmen ({box})')
    check(pm.evaluate("document.querySelector('#owDlg').scrollWidth<=document.querySelector('#owDlg').clientWidth+1"), 'Ingen vandret rulning i vinduet')
    check(pm.is_visible('#owPrev .ow-list') and not pm.is_visible('#owPrev .ow-tbl'), 'Forhåndsvisningen er en liste')
    hs = pm.eval_on_selector_all('#owDlg .km-df button:not([hidden])', 'b=>b.map(x=>[x.textContent.trim(),Math.round(x.getBoundingClientRect().height),Math.round(x.getBoundingClientRect().top)])')
    check(all(h >= 44 for _, h, _ in hs) and hs[-1][0].startswith('Gem') and hs[-1][2] < hs[-2][2], f'Knapperne er 44 px, Gem øverst ({hs})')
    xb = pm.eval_on_selector('#owDlg .ow-x', 'b=>[b.offsetWidth,b.offsetHeight]')
    check(xb[0] >= 44 and xb[1] >= 44, f'Krydset er 44 × 44 ({xb})')
    pm.screenshot(path='shots/serviceansvarlig_229_375.png')
    pm.keyboard.press('Escape')
    check(pm.evaluate('document.documentElement.scrollWidth') <= 375, f'Ingen vandret rulning på siden ({pm.evaluate("document.documentElement.scrollWidth")})')
    pm.close()
    check(not errs, f'Ingen JavaScript-fejl ({errs[:3]})')
    br.close()

print()
print('ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
