"""#347 (v1.65.0) PR B: Ciscos listepriser (GPL) i brugerfladen – fanen Indstillinger → Prisliste og kolonnen "Listepris (GPL, 12 mdr.)".
Designspec issuecomment-7202354322 afsnit 1–3, 5 og 7–9 og testplanen (issuecomment-7202454594).

Dækker: fanen Prisliste kun for administratoren (efter Data og import, hjælpeteksten for andre, fanen huskes), info-boksen om fortrolighed,
prisstigningskassen flyttet uændret med ny overskrift (ikke længere under Data og import), Min uge-kortets "Gå til Prisliste" (fokus på
trækfeltet), tom tilstand (vejledningen foldet ud, eksport slået fra), afviste filer (ikke .xlsx, for stor, prisstigningsfilen i den
forkerte kasse – og GPL-filen i prisstigningskassen), upload med fremdrift (trin 1–3, <progress>), Annullér i forhåndsvisningen
("Annulleret – intet er gemt.", fokus på trækfeltet, intet gemt), forhåndsvisningen (antal, dubletter, konflikter med "Vis de n",
ugyldige rækker med "Vis dem", dækning, Gem som eneste primære knap), Gem (ok-besked, fokus på overskriften, aktiv prisliste, alder
30 dage = neutralt mærke), en ny liste 31 dage gammel (gul advarsel i forhåndsvisningen og bagefter, gult mærke), historik (Aktiv/Erstattet),
dækning og vinduet "SKU'er uden listepris" (årsager, ingen kundenavne, Escape og fokus tilbage), det interne Excel-udtræk (download,
filnavn uden kundenavn), kolonnen i Fornyelsesoverblikket (ikke standard, hjælpelinjen i kolonnevalget, alle situationer i 5.2, gemt
pr. profil) og i Cisco Service (gruppen Pris), "Sådan regnes tallene", Bo (Se på Fornyelsesoverblik, ikke administrator) ser kolonnen
men ikke fanen, 375 px uden vandret rulning.

Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data (TESTKUNDE … A/S, opdigtede
SKU'er og priser; Anna = administrator, Bo). Kør fra repo-roden: python tests/gpl_347_ui_test.py"""
import crm_login   # #183: testene logger ind som de opdigtede brugere
import sys, os, io, json, re, datetime, tempfile, urllib.request, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('tests'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import gpl_files as GF
from playwright.sync_api import sync_playwright

B = 'http://127.0.0.1:8765'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
op = crm_login.opener()
TOKEN = re.search(r"const T='([^']+)'", op.open(B + '/').read().decode()).group(1)
def call(method, path, data=None, profile='', raw=None, headers=None):
    h = {'X-CRM-Token': TOKEN, **(headers or {})}
    if profile: h['X-CRM-Profile'] = urllib.parse.quote(profile)
    body = raw if raw is not None else (json.dumps(data).encode() if data is not None else None)
    req = urllib.request.Request(B + path, data=body, headers=h, method=method)
    try:
        with op.open(req, timeout=300) as r:
            b = r.read()
            try: return r.status, json.loads(b)
            except ValueError: return r.status, {}
    except urllib.error.HTTPError as e: return e.code, json.loads(e.read() or b'{}')
ADMIN, BO = 'Anna', 'Bo'
if call('GET', '/api/renewal?view=all', profile=ADMIN)[1].get('total'):
    sys.exit('Testen kræver en tom database (start serveren i en mappe uden renewals.db).')
T = datetime.date.today()
D = lambda n: T + datetime.timedelta(days=n)
cisco = lambda d: d.strftime('%d-%b-%Y').upper()
dk = lambda d: d.strftime('%d-%m-%Y')
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
CUST = 'TESTKUNDE GPL 347 UI A/S'
TMP = tempfile.mkdtemp(prefix='crm_gpl_ui_')


def book(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, r in enumerate(rows):
        ws.write_row(5 + i, 0, [str(r.get(h, '')) for h in HDR])
    wb.close(); return b.getvalue()


def line(i, sku, qty, minor=False, parent=''):
    return {'Product /Offer Name': 'C9300-24P-TEST', 'Subscription ID/Contract Number': '93470%02d' % i, 'Status': 'ACTIVE',
            'End Date': D(40 + i).strftime('%d-%b-%Y'), 'Start Date': D(40 + i - 364).strftime('%d-%b-%Y'), 'PAK/Serial Number': 'FGPL%04d' % i,
            'Instance Number': str(9347000 + i), 'Service SKU': sku, 'Service Level/Offer Type': 'SNT', 'End Customer ID': '93470',
            'End Customer Name': CUST, 'Item Type': 'CHASSIS', 'Major/Minor': 'Minor' if minor else 'Major', 'Parent Instance Number': parent,
            'Quantity': str(qty)}

# Servicelinjer (designspec 5.2): pris × antal, $.95 × 3, ukendt, konflikt, ingen SKU, antal 0, minor med egen SKU
LINES = [line(1, 'CON-GPL-A', 1), line(2, 'CON-GPL-A', 2), line(3, 'CON-GPL-B', 3), line(4, 'CON-GPL-X', 1), line(5, 'CON-GPL-C', 1),
         line(6, '', 1), line(7, 'CON-GPL-A', 0), line(8, 'CON-GPL-B', 1, True, '9347001')]   # en minor-linje uden Service SKU indlæses ikke (#200)


def gplfile(name, title_date, extra=()):
    rows1 = [GF.group('TESTFAMILIE 1'), GF.item('CON-GPL-A', '$1537.68'), GF.item('CON-GPL-B', '$.95'), GF.item('CON-GPL-C', '$100'),
             GF.item('CON-GPL-D', '$50'), GF.item('CON-GPL-E', ''), GF.item('TST-PRD-1', '$10'), *extra]
    rows2 = [GF.group('TESTFAMILIE 2'), GF.item('CON-GPL-C', '$120'), GF.item('CON-GPL-D', '$50')]
    title = 'Global Price List - EMEA - Effective : ' + cisco(title_date)
    return GF.write(os.path.join(TMP, name), [rows1, rows2], title=title)


def pricefile():   # Ciscos fil med varslede prisændringer (#329) – hører i den anden kasse
    p = os.path.join(TMP, 'Price_Change_Services.xlsx'); wb = xlsxwriter.Workbook(p)
    ws = wb.add_worksheet('Services'); ws.write_row(0, 0, ['Published'])
    ws.write_row(1, 0, [' Service SKU', ' EMEA Current GPL', ' EMEA Future GPL ']); ws.write_row(2, 0, ['CON-GPL-A', 100, 110]); wb.close(); return p


print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
stb, _ = call('POST', '/api/users/access', {'id': emps[BO], 'teams': ['renewal'], 'is_admin': False, 'perms': {'home': 'view', 'renewal': 'view'}}, ADMIN)
s1, pv = call('POST', '/api/ccwr/preview', raw=book(LINES), profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
s2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'}, ADMIN)
check((s1, s2, stb) == (200, 200, 200), f'CCW-R Services med 9 opdigtede servicelinjer indlæst ({s1}, {s2}, {stb})')
F30 = gplfile('Products_Services_EMEA.xlsx', D(-30))
F31 = gplfile('Products_Services_EMEA_gammel.xlsx', D(-31), extra=[GF.item('CON-GPL-F', 'abc'), GF.item('CON-GPL-G', '$12.341'), GF.item('CON-GPL-G', '$12.344')])   # review AFL-352-2 fund 2: to priser, der afrundes ens
BIGNAME = os.path.join(TMP, 'for_stor.xlsx')

with sync_playwright() as p:
    br = p.chromium.launch()
    ctx = crm_login.browser_context(br, viewport={'width': 1400, 'height': 900}, accept_downloads=True)
    pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.goto(B + '/#homePanel'); pg.wait_for_timeout(800)

    def settings_pris():
        crm_login.nav(pg, '#settingsPanel'); pg.wait_for_timeout(400); pg.click('#settingsTabs [data-tab="pris"]')
        pg.wait_for_function("document.querySelector('#gplActive') && !/Henter/.test(document.querySelector('#gplActive').textContent)", timeout=30000)

    print('1) Min uge-kortet fører til fanen Prisliste:')
    crm_login.nav(pg, '#homePanel')
    pg.wait_for_function("document.querySelector('#homePriceBody') && document.querySelector('#homePriceBody').innerHTML.trim()", timeout=30000)
    check('Indstillinger → Prisliste' in pg.inner_text('#homePriceBody') and pg.inner_text('[data-pr-goimport]') == 'Gå til Prisliste',
          'Kortet uden prisstigningsfil siger "Indstillinger → Prisliste" med knappen "Gå til Prisliste"')
    pg.click('[data-pr-goimport]'); pg.wait_for_timeout(1200)
    check(pg.get_attribute('#settingsTabs [data-tab="pris"]', 'aria-selected') == 'true' and pg.is_visible('#prBlock')
          and pg.evaluate("document.activeElement&&document.activeElement.id") == 'prDrop', 'Knappen åbner fanen Prisliste med fokus på prisstigningens trækfelt')

    print('2) Fanen Prisliste (K1):')
    tabs = pg.eval_on_selector_all('#settingsTabs [data-tab]', 'x=>x.map(b=>b.textContent)')
    check(tabs == ['Min profil', 'Brugere og adgang', 'Data og import', 'Prisliste', 'Aktivitetslog', 'System og opdatering'], f'Fanen står lige efter Data og import ({tabs})')
    order = pg.eval_on_selector_all('#settingsPanel [data-stab="pris"]', 'x=>x.filter(e=>!e.hidden).map(e=>e.id)')
    check(order == ['gplNote', 'gplBlock', 'stpBlock', 'prBlock'], f'Rækkefølge: fortrolighed, Ciscos listepriser (GPL), Service til produkt (#348), Cisco-prisstigning ({order})')
    check('kommer aldrig i kundeportalen, kundetilbud eller andet til kunder' in pg.inner_text('#gplNote') and 'USD' in pg.inner_text('#gplNote'), 'Info-boksen om fortrolighed og USD')
    check(pg.inner_text('#prBlockH') == 'Cisco-prisstigning · varslede prisændringer', 'Prisstigningskassen har den nye overskrift')
    pg.click('#settingsTabs [data-tab="data"]'); pg.wait_for_timeout(300)
    check(not pg.is_visible('#prBlock') and not pg.is_visible('#gplBlock'), 'Under Data og import står hverken prisstigningen eller listepriserne')
    pg.click('#settingsTabs [data-tab="pris"]'); pg.wait_for_timeout(300)
    pg.reload(); pg.wait_for_timeout(800); crm_login.nav(pg, '#settingsPanel'); pg.wait_for_timeout(400)
    check(pg.get_attribute('#settingsTabs [data-tab="pris"]', 'aria-selected') == 'true', 'Fanen huskes (crm_settings_tab)')
    # review AFL-352-2 fund 3: ét statusopslag pr. åbning af fanen
    reqs = []
    on_req = lambda r: reqs.append(r.url) if r.url.split('?')[0].endswith('/api/gpl') else None
    pg.on('request', on_req)
    pg.click('#settingsTabs [data-tab="data"]'); pg.wait_for_timeout(300); reqs.clear()
    pg.click('#settingsTabs [data-tab="pris"]'); pg.wait_for_timeout(1500)
    check(len(reqs) == 1, f'Ét opslag af /api/gpl, når fanen Prisliste åbnes ({len(reqs)})')
    pg.remove_listener('request', on_req)

    print('3) Tom tilstand:')
    settings_pris()
    check('Ingen prisliste indlæst endnu.' in pg.inner_text('#gplActive'), 'Tom tilstand: "Ingen prisliste indlæst endnu."')
    check(pg.evaluate("document.getElementById('gplHowGet').open") and 'Global Price List EMEA Availability' in pg.inner_text('#gplHowGet'), '"Sådan henter du filen hos Cisco" er foldet ud')
    check(pg.is_disabled('#gplExportBtn') and 'Indlæs Ciscos prisliste først' in pg.inner_text('#gplExportMsg'), 'Excel-udtrækket er slået fra: "Indlæs Ciscos prisliste først"')
    check(pg.get_attribute('#gplDrop', 'role') == 'button' and pg.get_attribute('#gplDrop', 'tabindex') == '0'
          and 'op til 200 MB' in pg.inner_text('#gplDrop'), 'Trækfeltet er en knap med tastatur og "op til 200 MB"')

    print('4) Afviste filer (2.4):')
    txt = os.path.join(TMP, 'prisliste.csv'); open(txt, 'w').write('x')
    pg.set_input_files('#gplFile', txt); pg.wait_for_timeout(300)
    check('Vælg Ciscos prisliste som .xlsx-fil. Intet er gemt.' in pg.inner_text('#gplMsg') and pg.get_attribute('#gplMsg [role]', 'role') == 'alert', 'Ikke .xlsx: fejltekst med role=alert')
    pg.evaluate("""()=>{const dt=new DataTransfer();const f=new File([new Uint8Array(10)],'stor.xlsx');Object.defineProperty(f,'size',{value:240e6});
     dt.items.add(new File([''],'x'));document.getElementById('gplDrop').dispatchEvent(Object.assign(new Event('drop',{bubbles:true}),{dataTransfer:{files:[f]}}))}""")
    pg.wait_for_timeout(300)
    check('Filen fylder 240 MB – maks. 200 MB' in pg.inner_text('#gplMsg') and 'Intet er gemt.' in pg.inner_text('#gplMsg'), 'For stor fil: "Filen fylder 240 MB – maks. 200 MB …"')
    pg.set_input_files('#gplFile', pricefile())
    pg.wait_for_function("/Intet er gemt/.test(document.getElementById('gplMsg').textContent)", timeout=30000)
    check('Det ligner Ciscos fil med varslede prisændringer. Træk den i kassen Cisco-prisstigning herunder.' in pg.inner_text('#gplMsg')
          and pg.is_visible('#gplDrop') and not pg.inner_text('#gplWork').strip(), 'Prisstigningsfilen i GPL-kassen: henvisning til den anden kasse, trækfeltet igen')

    print('5) Upload, fremdrift og Annullér (2.3):')
    pg.evaluate("""()=>{window.__steps=[];const o=document.getElementById('gplWork');new MutationObserver(()=>{const p=document.getElementById('gplBar'),s=document.getElementById('gplSteps');
     if(p&&s)window.__steps.push({bar:p.tagName,now:[...s.querySelectorAll('li')].map(l=>l.className).join(',')})}).observe(o,{childList:true,subtree:true,attributes:true})}""")
    pg.set_input_files('#gplFile', F30)
    pg.wait_for_selector('#gplPrevH', timeout=60000)
    steps = pg.evaluate('window.__steps')
    check(any(x['bar'] == 'PROGRESS' for x in steps) and any('gpl-now' in x['now'] for x in steps), f'Fremdriftsboks med <progress> og trinliste ({len(steps)} skift)')
    check(not pg.is_visible('#gplDrop'), 'Trækfeltet er skjult, mens forhåndsvisningen står')
    check(pg.evaluate("document.activeElement.id") == 'gplPrevH', 'Fokus på "Forhåndsvisning – intet er gemt endnu."')
    pv = pg.inner_text('#gplPrev')
    check('Forhåndsvisning – intet er gemt endnu.' in pv and 'Ciscos dato ' + dk(D(-30)) in pv and '30 dage gammel' in pv, 'Fil, Ciscos dato og alder')
    check('2 faner læst · 8 varerækker · 2 grupperingsrækker sprunget over' in pv, f'Faner, varerækker og grupperingsrækker ({pv[:300]!r})')
    check("5 SKU'er · heraf 4 service-SKU'er (CON-)" in pv, "Antal SKU'er og service-SKU'er")
    check('1 rækker er den samme SKU igen med samme pris' in pv and "1 SKU'er står flere gange med forskellige priser" in pv, 'Dublet og konflikt')
    check('1 ugyldige rækker: Tom pris: 1' in pv, 'Ugyldig række: tom pris')
    check('Dækning i programmet: 4 af 8 Service-linjer får en pris' in pv, f'Dækning som om listen var gemt (minor med egen SKU tæller)')
    check('Der er ingen aktiv prisliste – denne bliver den første.' in pv and not pg.is_visible('#gplPrevOld'), 'Ingen aktiv liste; 30 dage = ingen gul advarsel')
    pg.click('[data-gpl-conf] summary')
    check('100,00 og 120,00' in pg.inner_text('[data-gpl-conf]') and 'Price List 1' in pg.inner_text('[data-gpl-conf]'), '"Vis de 1": priserne i filen og fane/række')
    pg.click('[data-gpl-inv] summary')
    check('CON-GPL-E' in pg.inner_text('[data-gpl-inv]') and 'Tom pris' in pg.inner_text('[data-gpl-inv]'), '"Vis dem": den ugyldige række')
    check(pg.eval_on_selector_all('#gplWork button.primary', 'x=>x.filter(b=>b.offsetParent).map(b=>b.textContent)') == ['Gem prisliste'], 'Gem prisliste er den eneste primære knap, mens forhåndsvisningen står')
    pg.click('#gplCancel'); pg.wait_for_timeout(500)
    check('Annulleret – intet er gemt.' in pg.inner_text('#gplMsg') and pg.evaluate("document.activeElement.id") == 'gplDrop' and pg.is_visible('#gplDrop'),
          'Annullér: "Annulleret – intet er gemt." og fokus på trækfeltet')
    st, d = call('GET', '/api/gpl', profile=ADMIN)
    check(st == 200 and d['active'] is None, 'Intet er gemt efter Annullér')

    print('5b) Annullér med forsinket, afvist og afbrudt svar (review AFL-352-2 fund 1):')
    calls = {'annuller': 0, 'gem': 0}
    def count(r):
        for k in calls:
            if r.url.endswith('/api/gpl/' + k): calls[k] += 1
    pg.on('request', count)
    def fresh():
        pg.set_input_files('#gplFile', F30); pg.wait_for_selector('#gplSave', timeout=60000)
    def delayed(route):
        pg.wait_for_timeout(1500); route.continue_()
    fresh(); pg.route('**/api/gpl/annuller', delayed); calls.update(annuller=0, gem=0)
    pg.click('#gplCancel'); pg.wait_for_timeout(150)
    check(pg.is_disabled('#gplSave') and pg.is_disabled('#gplCancel') and pg.inner_text('#gplCancel') == 'Annullerer …', 'Mens annulleringen afventer svar, er Gem og Annullér slået fra')
    pg.evaluate("()=>{document.getElementById('gplSave').click();document.getElementById('gplCancel').click()}")   # gentagne klik
    check('Annulleret' not in pg.inner_text('#gplMsg'), 'Ingen besked om annullering, før serveren har svaret')
    pg.wait_for_function("/Annulleret – intet er gemt/.test(document.getElementById('gplMsg').textContent)", timeout=15000)
    check(calls == {'annuller': 1, 'gem': 0}, f'Kun én annullering sendt og intet Gem ({calls})')
    check(call('GET', '/api/gpl', profile=ADMIN)[1]['active'] is None, 'Intet er gemt efter Annullér + Gem med forsinket svar')
    pg.unroute('**/api/gpl/annuller')
    fresh(); pg.route('**/api/gpl/annuller', lambda r: r.fulfill(status=400, json={'error': 'Prislisten gemmes lige nu og kan ikke annulleres. Vent, til den er gemt.'}))
    pg.click('#gplCancel'); pg.wait_for_function("/ikke gennemført/.test(document.getElementById('gplMsg').textContent)", timeout=15000)
    m = pg.inner_text('#gplMsg')
    check('kan ikke annulleres' in m and 'Annulleringen er ikke gennemført.' in m and 'intet er gemt' not in m and pg.evaluate("document.activeElement.id") == 'gplH',
          'Afvist annullering: serverens besked og "Annulleringen er ikke gennemført." – ikke "intet er gemt"')
    pg.unroute('**/api/gpl/annuller')
    fresh(); pg.route('**/api/gpl/annuller', lambda r: r.fulfill(status=200, json={'ok': True, 'cancelled': False}))
    pg.click('#gplCancel'); pg.wait_for_function("/findes ikke længere/.test(document.getElementById('gplMsg').textContent)", timeout=15000)
    check('intet er gemt' not in pg.inner_text('#gplMsg'), 'Forhåndsvisningen fandtes ikke længere: siger det og viser den aktive liste – ikke "intet er gemt"')
    pg.unroute('**/api/gpl/annuller')
    fresh(); pg.route('**/api/gpl/annuller', lambda r: r.abort())
    pg.click('#gplCancel'); pg.wait_for_function("/kunne ikke bekræftes/.test(document.getElementById('gplMsg').textContent)", timeout=15000)
    check(pg.is_visible('#gplPrev') and pg.is_enabled('#gplCancel') and pg.is_enabled('#gplSave') and 'intet er gemt' not in pg.inner_text('#gplMsg'),
          'Ingen forbindelse: udfaldet er ukendt – forhåndsvisningen bliver stående, og Annullér kan prøves igen')
    pg.unroute('**/api/gpl/annuller')
    pg.click('#gplCancel'); pg.wait_for_function("/Annulleret – intet er gemt/.test(document.getElementById('gplMsg').textContent)", timeout=15000)
    check(call('GET', '/api/gpl', profile=ADMIN)[1]['active'] is None, 'Anden annullering lykkes – intet er gemt')
    # Review AFL-352-4: HTTP 200 når frem, men forbindelsen afbrydes, før svaret er læst (og et ufuldstændigt JSON-svar) = ukendt udfald
    for how, body in (('afbrudt efter HTTP-headerne', 'stream'), ('ufuldstændigt JSON-svar', '{"ok":true,"cance')):
        fresh()
        pg.evaluate('''(body)=>{const f=window.fetch;window.__gplCancelHits=0;window.fetch=(u,o)=>{const s=typeof u==='string'?u:'';
          if(s.startsWith('/api/gpl/annuller')){window.__gplCancelHits++;window.fetch=f;
            const rb=body==='stream'?new ReadableStream({start(c){c.enqueue(new TextEncoder().encode('{"ok":tr'));c.error(new TypeError('Forbindelsen blev afbrudt'))}}):body;
            return Promise.resolve(new Response(rb,{status:200,headers:{'Content-Type':'application/json'}}))}
          return f(u,o)}}''', body)
        pg.click('#gplCancel'); pg.wait_for_function("/kunne ikke bekræftes/.test(document.getElementById('gplMsg').textContent)", timeout=15000)
        m = pg.inner_text('#gplMsg')
        check(pg.evaluate('window.__gplCancelHits') == 1 and 'findes ikke længere' not in m and 'intet er gemt' not in m and 'prøv Annullér igen' in m,
              f'{how}: "Annulleringen kunne ikke bekræftes … prøv Annullér igen" – ikke "findes ikke længere"')
        check(pg.is_visible('#gplPrev') and pg.is_enabled('#gplCancel') and pg.is_enabled('#gplSave') and pg.inner_text('#gplCancel') == 'Annullér',
              f'{how}: forhåndsvisningen og knapperne bevares')
        pg.wait_for_timeout(300)
        check('Aktiv prisliste' in pg.inner_text('#gplActive') or 'Ingen prisliste indlæst endnu.' in pg.inner_text('#gplActive'), f'{how}: den aktive prisliste er hentet igen')
        pg.click('#gplCancel'); pg.wait_for_function("/Annulleret – intet er gemt/.test(document.getElementById('gplMsg').textContent)", timeout=15000)
        check(call('GET', '/api/gpl', profile=ADMIN)[1]['active'] is None, f'{how}: Annullér igen med samme token lykkes – intet er gemt')
    pg.remove_listener('request', count)

    print('6) Gem (2.5–2.6):')
    pg.set_input_files('#gplFile', F30); pg.wait_for_selector('#gplSave', timeout=60000)
    pg.click('#gplSave')
    pg.wait_for_function("/Prislisten er gemt/.test(document.getElementById('gplMsg').textContent)", timeout=60000); pg.wait_for_timeout(400)
    check("Prislisten er gemt: 5 SKU'er med Ciscos dato " + dk(D(-30)) + '. Kolonnen "Listepris (GPL, 12 mdr.)" bruger den nu.' in pg.inner_text('#gplMsg'), 'Ok-besked med antal og Ciscos dato')
    check(pg.evaluate("document.activeElement.id") == 'gplH', 'Fokus på kassens overskrift')
    ac = pg.inner_text('#gplActive')
    check('Products_Services_EMEA.xlsx' in ac and dk(D(-30)) in ac and '30 dage gammel' in ac and pg.locator('#gplActive .gpl-age.status--neutral').count() == 1
          and not pg.is_visible('#gplOld'), 'Aktiv prisliste: fil, Ciscos dato, 30 dage = neutralt mærke, ingen advarsel')
    check("1 SKU'er med forskellige priser i filen" in ac, 'Uden pris: konflikten')
    cov = pg.inner_text('[data-gpl-cov="service"]')
    check("4 SKU'er · 8 linjer" in cov and "2 SKU'er · 4 linjer (50 %)" in cov and "2 SKU'er · 4 linjer Vis" in cov, f'Dækning: Service-linjer ({cov!r})')
    check(not pg.evaluate("document.getElementById('gplHowGet').open") and pg.is_enabled('#gplExportBtn'), 'Vejledningen foldet sammen; Excel-knappen virker')

    print('7) Vinduet "SKU\'er uden listepris" (2.7):')
    pg.click('[data-gpl-miss]'); pg.wait_for_function("document.querySelector('#gplMissBody table')", timeout=15000)
    mt = pg.inner_text('#gplMissBody')
    check(all(t in mt for t in ('CON-GPL-X', 'Service SKU findes ikke i prislisten', 'CON-GPL-C', 'forskellige priser', '(ingen Service SKU)', 'Linjen har ingen Service SKU',
                                'Antal mangler eller er 0')) and CUST not in mt, 'Alle årsager, ingen kundenavne')
    check(pg.evaluate("document.activeElement.id") == 'gplMissX', 'Fokus på ✕ ved åbning')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(300)
    check(not pg.evaluate("document.getElementById('gplMissDlg').open") and pg.evaluate("document.activeElement.hasAttribute('data-gpl-miss')"), 'Escape lukker; fokus tilbage på "Vis"')

    print('8) Excel-udtræk (2.10):')
    with pg.expect_download() as dl:
        pg.click('#gplExportBtn')
    name = dl.value.suggested_filename
    check(name.startswith('Cisco-listepriser') and name.endswith('.xlsx') and 'TESTKUNDE' not in name, f'Download uden kundenavn i filnavnet ({name})')
    pg.wait_for_timeout(300)
    check('Excel-filen er dannet: ' + name in pg.inner_text('#gplExportMsg'), 'Besked efter download')

    print('9) En ældre liste (31 dage) og historik (2.6, 2.8):')
    pg.set_input_files('#gplFile', F31); pg.wait_for_selector('#gplSave', timeout=60000)
    check(pg.is_visible('#gplPrevOld') and '31 dage gammel' in pg.inner_text('#gplPrevOld') and 'Du kan godt gemme den alligevel.' in pg.inner_text('#gplPrevOld'), '31 dage: gul advarsel i forhåndsvisningen')
    check('Den aktive prisliste (Ciscos dato ' + dk(D(-30)) + ') bliver erstattet.' in pg.inner_text('#gplPrev') and 'Ulæselig pris: 1' in pg.inner_text('#gplPrev'), 'Erstatter den aktive; ulæselig pris')
    pg.click('[data-gpl-conf] summary')
    check('12,341 og 12,344' in pg.inner_text('[data-gpl-conf]'), 'Konfliktens priser med alle decimaler (12,341 og 12,344 – ikke 12,34 og 12,34)')
    pg.click('#gplSave'); pg.wait_for_function("/Prislisten er gemt/.test(document.getElementById('gplMsg').textContent)", timeout=60000); pg.wait_for_timeout(400)
    check(pg.is_visible('#gplOld') and 'mere end 30 dage gammel' in pg.inner_text('#gplOld') and pg.locator('#gplActive .gpl-age.status--pending').count() == 1, 'Over 30 dage: gult mærke og advarsel')
    pg.click('#gplHist summary'); pg.wait_for_timeout(200)
    hs = pg.inner_text('#gplHist')
    check('Tidligere prislister (2)' in hs and 'Aktiv' in hs and 'Erstattet' in hs, 'Tidligere prislister (2) med Aktiv og Erstattet')

    print('10) Kolonnen i Fornyelsesoverblikket (5.1–5.2):')
    crm_login.nav(pg, '#renewalPanel'); pg.wait_for_function("document.querySelectorAll('#rnTabs [data-tab=all]').length>0", timeout=60000)
    pg.click('#rnTabs [data-tab=all]')
    pg.wait_for_function("document.querySelectorAll('#rnRows tr[data-rid]').length>=7", timeout=60000); pg.wait_for_timeout(500)
    idx = pg.evaluate("[...document.querySelectorAll('#rnTable thead th')].findIndex(t=>t.textContent==='Listepris (GPL, 12 mdr.)')")
    prev = pg.evaluate("[...document.querySelectorAll('#rnTable thead th')].findIndex(t=>t.textContent.startsWith('Listepris (PMC'))")
    check(idx == prev + 1 and idx > 0, f'Kolonnen står lige efter Listepris (PMC) ({prev}, {idx})')
    check(not pg.evaluate(f"document.querySelector('#rnTable thead th:nth-child({idx + 1})').offsetParent"), 'Ikke valgt som standard')
    pg.click('#rnCols'); pg.wait_for_timeout(200)
    opt = pg.locator('#rnColsMenu label:has(input[data-col="gpl"])')
    check('Ciscos listepris i USD – fortrolig, kun internt.' in opt.inner_text(), 'Hjælpelinjen i kolonnevalget')
    opt.locator('input').check(); pg.wait_for_timeout(800); pg.keyboard.press('Escape')
    cells = pg.evaluate(f"""Object.fromEntries([...document.querySelectorAll('#rnRows tr[data-rid]')].map(tr=>[tr.querySelector('td:nth-child(6)').textContent,
      tr.querySelector('td:nth-child({idx + 1})').innerText.replace(/\\s+/g,' ').trim()]))""")
    print('     ', cells)
    check(cells.get('FGPL0001') == '1.537,68 USD', 'Pris × 1 = 1.537,68 USD')
    check(cells.get('FGPL0002') == '3.075,36 USD 2 × 1.537,68', 'Antal 2: 3.075,36 USD · 2 × 1.537,68')
    check(cells.get('FGPL0003') == '2,85 USD 3 × 0,95', '$.95 × 3 = 2,85 USD')
    check(cells.get('FGPL0004') == 'Ikke i prislisten Service SKU findes ikke i prislisten', 'Ukendt SKU')
    check(cells.get('FGPL0005') == 'Ikke i prislisten Service SKU står flere gange i prislisten med forskellige priser', 'Konflikt')
    check(cells.get('FGPL0006') == 'Ikke i prislisten Linjen har ingen Service SKU', 'Ingen Service SKU')
    check(cells.get('FGPL0007') == 'Ikke i prislisten Antal mangler eller er 0', 'Antal 0')
    lbl = pg.evaluate(f"[...document.querySelectorAll('#rnRows tr[data-rid]')].find(tr=>tr.querySelector('td:nth-child(6)').textContent==='FGPL0002').querySelector('td:nth-child({idx + 1})').getAttribute('aria-label')")
    check(lbl == '3.075,36 USD, 2 gange 1.537,68', f'Oplæsning: "{lbl}"')
    st, c = call('GET', '/api/me/cols?view=renewal', profile=ADMIN)
    check(st == 200 and 'gpl' in (c.get('cols') or []), 'Valget er gemt på Annas profil')
    st, r = call('GET', '/api/renewal?view=all&q=FGPL0008', profile=ADMIN)
    mn = [x for x in r.get('rows', []) + [m for x in r.get('rows', []) for m in x.get('minors', [])] if x.get('serial') == 'FGPL0008']
    st9, r9 = call('GET', '/api/renewal?parent=9347001&view=all', profile=ADMIN)
    kids = {x.get('serial'): x.get('gpl') for x in r9.get('rows', [])}
    check(kids.get('FGPL0008', {}).get('total') == '0.95', f'Minor med egen SKU har sin egen pris – ikke lagt sammen med hovedlinjen ({kids})')

    print('11) "Sådan regnes tallene" (5.3):')
    pg.evaluate("document.getElementById('rnDashWrap').hidden=false"); pg.click('#rnHowto summary'); pg.wait_for_timeout(800)
    how = pg.inner_text('#rnGplHow')
    check('Ciscos listepris i USD for linjens Service SKU × antal' in how and 'med dato ' + dk(D(-31)) in how and 'Prislisten er 31 dage gammel.' in how
          and 'Licenslinjer har ingen listepris endnu.' in how, 'Forklaringen med Ciscos dato og alderen over 30 dage')

    print('12) Cisco Service (5.1):')
    crm_login.nav(pg, '#ciscoServicePanel')
    pg.wait_for_selector('#ccwr_service_colsMenu', state='attached', timeout=30000); pg.wait_for_timeout(800)
    pg.click('#ccwr_service_cols'); pg.wait_for_timeout(300)
    pg.click('#ccwr_service_colsMenu [data-grp-btn="price"]'); pg.wait_for_timeout(200)
    so = pg.locator('#ccwr_service_colsMenu label:has(input[data-col="gpl"])')
    check(so.count() == 1 and 'Ciscos listepris i USD – fortrolig, kun internt.' in so.inner_text(), 'Kolonnen kan vælges i Cisco Service med hjælpelinjen')
    grp = pg.evaluate("(()=>{const i=document.querySelector('#ccwr_service_colsMenu input[data-col=\"gpl\"]');let g=i.closest('[data-grp],fieldset,details,.crm-colgrp');return g?g.textContent.slice(0,40):''})()")
    check('Pris' in grp, f'I gruppen Pris ({grp!r})')
    check(not so.locator('input').is_checked(), 'Ikke valgt som standard')
    so.locator('input').check(); pg.wait_for_timeout(1200); pg.keyboard.press('Escape')
    svc = pg.inner_text('#ccwr_service_table')
    check('1.537,68 USD' in svc and '2,85 USD' in svc and 'Ikke i prislisten' in svc, 'Cisco Service viser listeprisen')

    print('13) Bo (Se på Fornyelsesoverblik, ikke administrator):')
    ctx2 = crm_login.browser_context(br, BO, viewport={'width': 1400, 'height': 900})
    pb = ctx2.new_page(); pb.goto(B + '/#settingsPanel'); pb.wait_for_timeout(1500)
    check(pb.locator('#settingsTabs [data-tab="pris"]').count() == 0 and 'Prisliste' in pb.inner_text('#settingsTabs'), 'Ingen fane Prisliste; hjælpeteksten nævner Prisliste')
    check(not pb.is_visible('#gplBlock') and not pb.is_visible('#prBlock'), 'Bo ser hverken GPL-kassen eller prisstigningskassen')
    st, d = call('GET', '/api/gpl', profile=BO)
    check(st == 403, f'Serveren afviser /api/gpl for Bo ({st})')
    st, r = call('GET', '/api/renewal?view=all&q=FGPL0001', profile=BO)
    check(st == 200 and any((x.get('gpl') or {}).get('total') == '1537.68' for x in r.get('rows', [])), 'Bo ser listeprisen på linjen (Se på Fornyelsesoverblik)')
    ctx2.close()

    print('14) 375 px:')
    ctx3 = crm_login.browser_context(br, viewport={'width': 375, 'height': 800})
    pm = ctx3.new_page(); pm.goto(B + '/#settingsPanel'); pm.wait_for_timeout(1200)
    if pm.locator('#settingsTabs [data-tab="pris"]').count():
        pm.click('#settingsTabs [data-tab="pris"]'); pm.wait_for_function("document.querySelector('#gplDl')", timeout=30000); pm.wait_for_timeout(400)
    sw = pm.evaluate('document.documentElement.scrollWidth')
    check(sw <= 376, f'Ingen vandret rulning ({sw} px)')
    check(pm.evaluate("getComputedStyle(document.querySelector('.gpl-dl')).gridTemplateColumns.split(' ').length") == 1, 'Aktiv prisliste i én kolonne')
    check(pm.evaluate("getComputedStyle(document.querySelector('table.gpl-cov thead')).display") == 'none', 'Dækningstabellen som kort')
    pm.screenshot(path='shots/gpl_347_375.png', full_page=False) if os.path.isdir('shots') else None
    ctx3.close()
    check(not errs, f'Ingen JavaScript-fejl ({errs[:2]})')
    br.close()

print('\nFEJL: %d' % len(fails) if fails else '\nAlle tjek bestået.')
sys.exit(1 if fails else 0)
