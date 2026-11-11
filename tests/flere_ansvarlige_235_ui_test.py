"""#235 (v1.53.0) i brugerfladen: kassen "Flere serviceansvarlige" i Data og import.

Designspec issuecomment-6641808414 (godkendt 04-11-2026). Kontrollerer i browseren:
 1. Placering lige under Kundematch, overskrift, mærket "N kunde(r) · Tjek", metalinjen "Tæller alle kundens aktuelle Service- og
    Licenslinjer · Subscriptions er ikke med", Opdatér, søgefelt, kolonner og fod.
 2. Rækken: kundekortets navn, "Debitor … · N Cisco-konti", én brik pr. navngiven ansvarlig med antal, grå brik "Uden ansvarlig",
    "N forskellige ansvarlige", Linjer med "Service N / Licenser N". Kun sikkert koblede kunder med mindst to navngivne.
 3. Søgning og "Ingen kunder passer til …" + Ryd søgning.
 4. Ret serviceansvarlig … åbner #229's vindue for hele kunden (samme "Nu"); Escape lukker uden at gemme, fokus tilbage.
 5. Gem: kunden forsvinder, mærket tælles ned, beskeden "… Kunden er taget ud af listen – N kunder tilbage.", tom tilstand med fokus.
 6. Opdatér efter "Brug automatisk ansvarlig" (API): kunden er tilbage.
 7. Vis i Fornyelsesoverblik: overblikket viser kun kundens linjer.
 8. Rettigheder: Bo (kun Se) ser listen med info-besked og uden knap; "Se som …" Carl: ingen knap; uden Se på Fornyelsesoverblik:
    ingen kasse og 403 fra serveren.
 9. 375 px: Ret i fuld bredde og mindst 44 px, ingen vandret rulning. Ingen JavaScript-fejl.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data:
Anna = administrator, Bo = kun Se på Fornyelsesoverblik, Carl = Se og rette, Dorthe = ingen adgang til Fornyelsesoverblik.
Kør fra repo-roden: python tests/flere_ansvarlige_235_ui_test.py"""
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
ALFA, ALFA2, GAMMA, BETA = 'TESTKUNDE ALFA A/S', 'TESTKUNDE ALFA NORD A/S', 'TESTKUNDE GAMMA A/S', 'TESTKUNDE BETA ApS'
# (instans, serie, GU, konto-ID, kontonavn, debitornummer i QS)
CISCO = [('235901', 'FOCV1', '9901', '7901', ALFA, '10001'), ('235902', 'FOCV2', '9901', '7901', ALFA, ''),
         ('235911', 'FOCV11', '9902', '7902', ALFA2, '10001'), ('235912', 'FOCV12', '9902', '7902', ALFA2, ''),
         ('235921', 'FOCV21', '9903', '7903', ALFA, ''),      # samme kunde via Debitor Navn; uafgjort Bo 2 = Anna 2 -> uden ansvarlig
         ('235931', 'FOCV31', '9931', '7931', GAMMA, '10003'), ('235932', 'FOCV32', '9931', '7931', GAMMA, ''),
         ('235951', 'FOCV51', '9951', '7951', BETA, ''), ('235952', 'FOCV52', '9951', '7951', BETA, '')]   # usikker konto
QS_OWNER = {'235901': 'Bo', '235911': 'Anna', '235931': 'Anna', '235951': 'Bo', '235952': 'Anna'}
QS_NAME = {'10001': ALFA, '10003': GAMMA}


def ccwr_file():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, (inst, ser, gu, ec, ecn, _) in enumerate(CISCO):
        row = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9235%03d' % i, 'Status': 'ACTIVE', 'End Date': F(END),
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
        d.update({'TableName': 'Service', '[D Item Name]': 'C9300-48P', 'D Service Level': 'SNT', 'Debitor Navn': QS_NAME.get(no, ''), 'Debitor Nummer': no,
                  'Quantity': 1, 'InstansId': inst, 'SerieNummer': ser, '[D Item End Date]': (END - datetime.date(1899, 12, 30)).days,
                  'Service Ansvarlig': QS_OWNER[inst], 'KAM': '', 'Servicetilstand': 'Tilvalgt'})
        for j, h in enumerate(H):
            v = d.get(h, '')
            (ws.write_number if isinstance(v, (int, float)) else ws.write_string)(1 + i, j, v if isinstance(v, (int, float)) else str(v))
    wb.close(); return b.getvalue()


print('0) Opdigtede data og brugere')
L.admin_sid()
st, emps = L.call('GET', '/api/employees')
EMP = {e['display_name']: e['id'] for e in emps['employees']}
for nm, perms in (('Bo', {'home': 'view', 'renewal': 'view'}), ('Carl', {'home': 'view', 'renewal': 'edit'}), ('Dorthe', {'home': 'view', 'customers': 'view'})):
    st, r = L.call('POST', '/api/users/access', {'id': EMP[nm], 'teams': ['renewal'], 'is_admin': False, 'perms': perms})
    check(st == 200, f'{nm}: {perms} ({st})')
st, pv = L.call('POST', '/api/ccwr/preview', body=ccwr_file(), headers={'X-Filename': 'svc.xlsx'})
st2, _ = L.call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'})
check(st == 200 and st2 == 200, 'CCW-R-filen er indlæst')
L.call('GET', '/api/renewal?limit=10')
st, pv = L.call('POST', '/api/pmc/import', body=qs_file(), headers={'X-Filename': 'QS.xlsx'})
st2, _ = L.call('POST', '/api/qs/confirm', {'token': pv.get('token')})
check(st == 200 and st2 == 200, 'QS-filen er indlæst')
for acc, no in (('7901', '10001'), ('7902', '10001'), ('7903', '10001'), ('7931', '10003')):   # #295 (E7): afløser Kundematch
    st, r = L.call('POST', '/api/kundekort/act', {'action': 'place_account', 'customer_id': acc, 'debitor': no})
    check(st == 200, f'Cisco-konto {acc} placeret på debitor {no} ({st} {r.get("error", "")})')
L.call('GET', '/api/renewal?limit=10')   # overblikket bygges med kundekortene
st, R = L.call('GET', '/api/flere-ansvarlige')
check(st == 200 and [r['name'] for r in R['rows']] == [ALFA], f'Forudsætning: kun ALFA er et fund ({st} {[(r["name"], r["owners"], r["none"]) for r in R.get("rows", [])]})')
alfa = (R.get('rows') or [{}])[0]
check(alfa.get('none') == 1 and {o['owner']: o['n'] for o in alfa.get('owners', [])} == {'Anna': 2, 'Bo': 2}, f'Forudsætning: Anna 2, Bo 2 og 1 uden ansvarlig ({alfa})')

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
        pg.wait_for_function("document.querySelector('#msBlock .km-item,#msBlock .km-empty,#msBlock .crm-update-bad')", timeout=20000)
        pg.wait_for_timeout(300)

    print('1) Kassen')
    pg = page('')
    data_tab(pg)
    order = pg.evaluate("[...document.querySelectorAll('#settingsPanel [data-stab=data]')].filter(x=>!x.hidden).slice(0,3).map(x=>x.id)")
    check(order == ['dkBlock', 'kmBlock', 'msBlock'], f'Kassen står lige under Kundematch ({order})')
    check(pg.inner_text('#msTitle') == 'Flere serviceansvarlige', 'Overskriften')
    check(pg.inner_text('#msBadge') == '1 kunde · Tjek' and 'status--pending' in pg.get_attribute('#msBadge', 'class'), f'Mærket ({pg.inner_text("#msBadge")!r})')
    meta = pg.inner_text('#msMeta')
    check(meta.startswith('Kontrolleret ') and 'Tæller alle kundens aktuelle Service- og Licenslinjer · Subscriptions er ikke med' in meta, f'Metalinjen ({meta!r})')
    check(pg.is_visible('#msRefresh') and pg.is_visible('#msQ'), 'Opdatér og søgefeltet')
    check(pg.inner_text('#msBlock .km-hdr').split() == 'Kunde Serviceansvarlige i dag Linjer Hvad vil du gøre?'.split(), 'Kolonnerne')
    foot = pg.inner_text('#msFoot')
    check('Viser 1 af 1 kunde' in foot and 'Linjer uden ansvarlig tæller ikke som en ekstra ansvarlig' in foot, f'Foden ({foot!r})')
    check(pg.is_hidden('#msRo'), 'Administratoren ser ingen info-besked om rettigheder')

    print('2) Rækken')
    it = pg.locator('#msList .km-item')
    check(it.count() == 1, 'Én række – GAMMA (kun Anna) og BETA (usikker konto) er ikke med')
    txt = it.first.inner_text()
    check(ALFA in txt and 'Debitor 10001 · 3 Cisco-konti' in txt, f'Kunde og "Debitor … · 3 Cisco-konti" ({txt[:80]!r})')
    chips = pg.eval_on_selector_all('#msList .ms-chip', 'c=>c.map(x=>[x.innerText.replace(/\\s+/g," ").trim(),x.classList.contains("status--neutral")])')
    check(chips == [['Anna 2 linjer', False], ['Bo 2 linjer', False], ['Uden ansvarlig 1 linje', True]], f'Brikker – flest først, "Uden ansvarlig" grå for sig ({chips})')
    check('2 forskellige ansvarlige' in txt and 'Service 5 / Licenser 0' in txt, '"2 forskellige ansvarlige" og "Service 5 / Licenser 0"')
    rb = pg.locator('#msList [data-ms-ret]')
    check(rb.count() == 1 and rb.get_attribute('aria-label') == 'Ret serviceansvarlig for ' + ALFA + ' – i dag Anna, Bo og 1 linje uden ansvarlig',
          f'Knappens navn ({rb.get_attribute("aria-label")!r})')
    check(pg.locator('#msList .km-act .primary').count() == 0, 'Ingen grøn knap i rækkerne')
    pg.locator('#msBlock').screenshot(path='shots/flere_ansvarlige_235_liste.png')

    print('3) Søgning')
    pg.fill('#msQ', 'gustav'); pg.wait_for_timeout(900)
    check('Ingen kunder passer til ’gustav’.' in pg.inner_text('#msBody') and pg.is_hidden('#msWrap'), 'Ingen søgeresultater')
    check(pg.inner_text('#msBadge') == '1 kunde · Tjek', 'Mærket er uændret under søgning')
    pg.click('[data-ms-clear]'); pg.wait_for_timeout(900)
    check(pg.locator('#msList .km-item').count() == 1 and pg.input_value('#msQ') == '', 'Ryd søgning')
    pg.fill('#msQ', '10001'); pg.wait_for_timeout(900)
    check(pg.locator('#msList .km-item').count() == 1, 'Søgning på debitornummer')
    pg.fill('#msQ', ''); pg.wait_for_timeout(900)

    print('4) #229\'s vindue')
    pg.click('#msList [data-ms-ret]')
    pg.wait_for_selector('#owDlg[open]', timeout=5000)
    pg.wait_for_function("!document.querySelector('#owSel').disabled", timeout=10000)
    now = pg.inner_text('#owNow')
    check('Anna på 2 linjer' in now and 'Bo på 2 linjer' in now and 'ingen på 1 linje' in now, f'"Nu" i vinduet = kontrollens tal ({now!r})')
    check('Debitor 10001 · 3 Cisco-konti' in pg.inner_text('#owWho'), 'Vinduet gælder hele kunden')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(300)
    check(not pg.evaluate("document.querySelector('#owDlg').open") and pg.evaluate("document.activeElement.dataset.msRet") == '10001',
          'Escape lukker uden at gemme, fokus tilbage på Ret')

    print('5) Gem for hele kunden')
    pg.click('#msList [data-ms-ret]')
    pg.wait_for_function("!document.querySelector('#owSel').disabled", timeout=10000)
    pg.select_option('#owSel', 'Carl')
    pg.wait_for_function("document.querySelector('#owPrev h4')", timeout=10000)
    check(pg.inner_text('#owOk').strip() == 'Gem for hele koncernen (5 linjer)', f'Gem-knappen ({pg.inner_text("#owOk")!r})')
    pg.click('#owOk')
    pg.wait_for_function("!document.querySelector('#owDlg').open", timeout=10000)
    pg.wait_for_selector('#msBlock .ow-msg', timeout=10000); pg.wait_for_timeout(400)
    msg = pg.inner_text('#msBlock .ow-msg')
    check(msg == 'Carl er nu serviceansvarlig for ' + ALFA + '. 5 linjer er ændret. Kunden er taget ud af listen – 0 kunder tilbage.', f'Beskeden ({msg!r})')
    check(pg.get_attribute('#msBlock .ow-msg', 'role') == 'status', 'Beskeden læses op (role=status)')
    check(pg.inner_text('#msBadge') == 'Intet fundet' and 'status--neutral' in pg.get_attribute('#msBadge', 'class'), 'Mærket er talt ned: "Intet fundet"')
    check('Ingen kunder har flere serviceansvarlige.' in pg.inner_text('#msBody') and '"Uden serviceansvarlig"' in pg.inner_text('#msBody'), 'Tom tilstand')
    check(pg.evaluate("document.activeElement.id") == 'msOk', 'Fokus står på den tomme tilstand')
    st, lg = L.call('GET', '/api/activity/log?action=owner_rule_set')
    check(any(x.get('new_value') == 'Carl' for x in lg.get('rows', [])), 'Rettelsen er logget af #229')

    print('6) Opdatér')
    st, pl = L.call('POST', '/api/renewal/owner/preview', {'customer_id': '7901', 'action': 'auto'})
    st2, _ = L.call('POST', '/api/renewal/owner/save', {'customer_id': '7901', 'action': 'auto', 'key_check': pl.get('key_check')})
    check(st == 200 and st2 == 200, '"Brug automatisk ansvarlig" via #229')
    pg.click('#msRefresh'); pg.wait_for_selector('#msList .km-item', timeout=10000)
    check(pg.locator('#msList .km-item').count() == 1 and pg.inner_text('#msBadge') == '1 kunde · Tjek' and not pg.locator('#msBlock .ow-msg').count(),
          'Opdatér: kunden er tilbage, den gamle besked er væk')

    print('7) Vis i Fornyelsesoverblik')
    pg.click('#msList [data-ms-go]')
    pg.wait_for_function("document.body.dataset.view==='renewal'", timeout=10000)
    pg.wait_for_function("document.querySelectorAll('#rnRows tr[data-rid]').length>0", timeout=30000); pg.wait_for_timeout(800)
    custs = set(pg.eval_on_selector_all('#rnRows tr[data-rid] .rn-cust', 'b=>b.map(x=>x.dataset.cust)'))
    check(custs == {ALFA, ALFA2}, f'Overblikket viser kun kundens Cisco-konti ({custs})')
    check(pg.get_attribute('#rnTabs [aria-selected=true]', 'data-tab') == 'team', 'Teamets arbejdsliste')
    pg.close()

    print('8) Rettigheder og "Se som …"')
    pb = page('Bo')
    data_tab(pb)
    check(pb.locator('#msList .km-item').count() == 1 and pb.locator('#msList [data-ms-ret]').count() == 0, 'Bo (kun Se): listen uden Ret-knap')
    check(pb.is_visible('#msRo') and 'Fornyelsesoverblik (se og rette)' in pb.inner_text('#msRo'), 'Bo: info-beskeden')
    check(pb.locator('#msList [data-ms-go]').count() == 1, 'Bo: linket Vis i Fornyelsesoverblik bliver')
    st, r = L.call('GET', '/api/flere-ansvarlige', profile='Bo')
    check(st == 200 and r.get('can_edit') is False, f'Serveren: Bo må se, ikke rette ({st})')
    pb.close()
    st, r = L.call('GET', '/api/flere-ansvarlige', profile='Carl')
    check(st == 200 and r.get('can_edit') is True, 'Carl (Se og rette, ikke administrator): må rette')
    st, r = L.call('GET', '/api/flere-ansvarlige', profile='Dorthe')
    check(st == 403, f'Dorthe (uden Se på Fornyelsesoverblik): serveren afviser ({st})')
    pd = page('Dorthe')
    L.nav(pd, '#settingsPanel'); pd.click('#settingsTabs [data-tab="data"]'); pd.wait_for_timeout(800)
    check(pd.is_hidden('#msBlock') and pd.is_visible('#kmBlock'), 'Dorthe ser Kundematch, men ikke kassen')
    pd.close()
    st, r = L.call('POST', '/api/auth/view-as', {'employee_id': EMP['Carl']})
    check(st == 200, 'Administratoren ser programmet som Carl')
    pv = page('')
    data_tab(pv)
    check(pv.locator('#msList .km-item').count() == 1 and pv.locator('#msList [data-ms-ret]').count() == 0, '"Se som …": listen uden Ret-knap')
    st, r = L.call('GET', '/api/flere-ansvarlige')
    check(st == 200 and r.get('can_edit') is False, '"Se som …": serveren siger ikke rette')
    pv.close()
    L.call('POST', '/api/auth/view-as/stop')

    print('8b) "Alle": Opdatér henter fra første kunde igen (review PR #249, Codex P1)')
    import json as _json
    from urllib.parse import urlparse as _up, parse_qs as _pq
    seen = []
    def fake(route):
        q = {k: v[0] for k, v in _pq(_up(route.request.url).query).items()}
        off, lim, tot = int(q.get('offset') or 0), int(q.get('limit') or 100), 1500
        seen.append(off)
        rows = [{'key': f'GU:X{i}', 'name': f'TESTKUNDE {i:04d} A/S', 'debitors': [], 'accounts': [{'id': f'8{i}', 'name': f'TESTKUNDE {i:04d} A/S'}],
                 'n_accounts': 1, 'customer_id': f'8{i}', 'owners': [{'owner': 'Anna', 'n': 1}, {'owner': 'Bo', 'n': 1}], 'none': 0,
                 'total': 2, 'service': 2, 'license': 0} for i in range(off, min(off + lim, tot))]
        route.fulfill(status=200, headers={'Content-Type': 'application/json', 'X-CRM-Rev': '1'},
                      body=_json.dumps({'count': tot, 'total': tot, 'offset': off, 'rows': rows, 'q': '', 'has_data': True, 'stale': False,
                                        'checked': '2026-11-05T08:00:00', 'can_edit': False}))
    pa = page('')
    pa.route('**/api/flere-ansvarlige*', fake)
    data_tab(pa)
    pa.select_option('select[data-pagesize="flere_ansvarlige"][data-where="top"]', 'all'); pa.wait_for_timeout(1200)
    if pa.locator('#msBlock ~ * .crm-pagebar-more:visible, [data-pagebar="flere_ansvarlige"] .crm-pagebar-more:visible').count():
        pa.click('[data-pagebar="flere_ansvarlige"] .crm-pagebar-more')
    else:
        pa.locator('#msList .km-item').last.scroll_into_view_if_needed()
    pa.wait_for_function("document.querySelectorAll('#msList .km-item').length>=1500", timeout=15000)
    check(seen[-2:] == [0, 1000], f'"Alle" henter bid 1 og 2 (offset {seen})')
    n0 = len(seen)
    pa.locator('#msRefresh').scroll_into_view_if_needed(); pa.click('#msRefresh')
    pa.wait_for_function("document.querySelectorAll('#msList .km-item').length>=1000", timeout=15000); pa.wait_for_timeout(600)
    names = pa.eval_on_selector_all('#msList .km-item h4', 'h=>h.map(x=>x.textContent)')
    check(seen[n0] == 0 and names[0] == 'TESTKUNDE 0000 A/S' and len(names) == len(set(names)), f'Opdatér starter fra første kunde, ingen gentagelser (offset {seen[n0:]}, første {names[:1]}, {len(names)}/{len(set(names))})')
    pa.select_option('select[data-pagesize="flere_ansvarlige"][data-where="top"]', '100'); pa.wait_for_timeout(600)   # standard igen
    pa.close()

    print('9) 375 px')
    pm = page('', viewport={'width': 375, 'height': 800})
    data_tab(pm)
    bb = pm.locator('#msList [data-ms-ret]'); bb.scroll_into_view_if_needed()
    box = bb.bounding_box()
    col = pm.eval_on_selector('#msList .km-act', 'e=>e.clientWidth')
    check(round(box['height']) >= 44 and abs(box['width'] - col) <= 1, f'Ret i fuld bredde og mindst 44 px ({box}, kolonne {col})')
    check(pm.is_hidden('#msBlock .km-hdr'), 'Kolonneoverskrifterne er skjult; hver kunde er et kort')
    chips = pm.eval_on_selector_all('#msList .ms-chip', 'c=>c.map(x=>x.innerText.replace(/\\s+/g," ").trim())')
    check(chips == ['Anna 2', 'Bo 2', 'Uden ansvarlig 1'], f'Brikkerne viser kun tal ({chips})')
    check(round(pm.locator('#msRefresh').bounding_box()['height']) >= 44, 'Opdatér er mindst 44 px')
    pm.locator('#msBlock').screenshot(path='shots/flere_ansvarlige_235_375.png')
    check(pm.evaluate('document.documentElement.scrollWidth') <= 375, f'Ingen vandret rulning ({pm.evaluate("document.documentElement.scrollWidth")})')
    pm.close()
    check(not errs, f'Ingen JavaScript-fejl ({errs[:3]})')
    br.close()

print()
print('ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
