"""#213 (v1.46.0): klik på firmanavn i Fornyelsesoverblikket – i brugerfladen.
Klik sætter kolonnefilteret Kunde til præcis det viste navn: side 1, markering nulstilles, øvrige filtre/fane/sortering bevares,
mærket "Kunde: <navn> ✕" fjerner kun firmafilteret, tom tilstand med "Fjern firmafilteret", ＋/markering påvirkes ikke,
tastatur, oplæsning, samspil med Datakontrol (#208, "Kun i PMC") og 375 px. Designspec 6563253169 + tillæg 1 (navnet som almindelig tekst, understreget ved mus over).
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE ALFA A/S, TESTKUNDE ALFA ApS, TESTKUNDE Ø&'S ÆBLE A/S, TESTKUNDE FYLD A/S, TESTKUNDE DELTA A/S, TESTKUNDE EPSILON A/S; Anna = administrator).
Kør fra repo-roden: python tests/firmaklik_213_ui_test.py"""
import crm_login   # #183: testene logger ind som de opdigtede brugere
import sys, os, io, json, re, datetime, urllib.request, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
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
        with op.open(req, timeout=300) as r: return r.status, json.loads(r.read())
    except urllib.error.HTTPError as e: return e.code, json.loads(e.read() or b'{}')
ADMIN = 'Anna'
T = datetime.date.today()
ALFA, ALFA2, OE, FYLD = 'TESTKUNDE ALFA A/S', 'TESTKUNDE ALFA ApS', "TESTKUNDE Ø&'S ÆBLE A/S", 'TESTKUNDE FYLD A/S'
# (kunde, udløb om dage): 105 fyldlinjer først, så firmaerne står på side 2 (sortering efter slutdato)
# #222 del 2: standard er nu 100 linjer pr. side (før 50)
PAGE = 100
LINES = [(FYLD, 10 + i) for i in range(105)] + [(ALFA, 300), (ALFA, 301), (ALFA, 302), (ALFA2, 303), (OE, 304), (OE, 305)]
TOTAL = len(LINES)
INST = lambda n: str(213000 + n)

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
rows = []
for n, (cust, days) in enumerate(LINES):
    rows.append({'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '92%06d' % n, 'Status': 'ACTIVE',
                 'End Date': (T + datetime.timedelta(days=days)).strftime('%d-%b-%Y'), 'PAK/Serial Number': 'FOCF%04d' % n, 'Instance Number': INST(n),
                 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '9%03d' % len(cust),
                 'End Customer Name': cust, 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'})
FIRST_ALFA = 105   # første ALFA-linje efter fyldlinjerne
rows.append({'Product /Offer Name': 'CAB-STACK', 'Subscription ID/Contract Number': '92%06d' % FIRST_ALFA, 'Status': 'ACTIVE',
             'End Date': (T + datetime.timedelta(days=300)).strftime('%d-%b-%Y'), 'PAK/Serial Number': 'FOCFM001', 'Instance Number': '213999',
             'Service SKU': 'CON-SNT-CAB', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '9018', 'End Customer Name': ALFA,
             'Item Type': 'CABLE', 'Major/Minor': 'Minor', 'Parent Instance Number': INST(FIRST_ALFA), 'Quantity': '1'})
for i, row in enumerate(rows):
    ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
wb.close()
st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'svc213.xlsx'})
st2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc213.xlsx', 'force_category': 'service'}, ADMIN)
check(st == 200 and st2 == 200, f'CCW-R-eksport indlæst ({st}/{st2})')
api = lambda **a: call('GET', '/api/renewal?' + urllib.parse.urlencode(a), profile=ADMIN)[1]
d = api(scope='team', cf=json.dumps({'customer': {'in': [ALFA]}}))
check(d.get('total') == 3 and all(r['customer'] == ALFA for r in d['rows']), f'Serveren: kolonnefilteret Kunde = præcis ALFA A/S giver 3 linjer ({d.get("total")})')

with sync_playwright() as p:
    br = p.chromium.launch()
    ctx = crm_login.browser_context(br, viewport={'width': 1400, 'height': 900})
    ctx.add_init_script("localStorage.setItem('crm_me',%s);localStorage.setItem('crm.renewal.tab','\"team\"')" % json.dumps(ADMIN))
    pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e))); pg.on('dialog', lambda dl: dl.accept())
    pg.goto(B); pg.wait_for_timeout(1500)
    pg.click('a.nav-item[href="#renewalPanel"]')
    pg.wait_for_function("document.querySelectorAll('#rnRows tr[data-rid]').length>0", timeout=30000); pg.wait_for_timeout(900)
    if pg.get_attribute('#rnTabs [aria-selected=true]', 'data-tab') != 'team':
        pg.click('#rnTabs [data-tab=team]')
    nrows = lambda: pg.locator('#rnRows tr[data-rid]:not(.rn-minor)').count()
    def wait_rows(n, t=10000):
        try: pg.wait_for_function(f"document.querySelectorAll('#rnRows tr[data-rid]:not(.rn-minor)').length=={n}", timeout=t)
        except Exception: pass
        pg.wait_for_timeout(500)
    said = lambda: pg.evaluate("(document.getElementById('crmAnnounce')||{}).textContent||''")
    custs = lambda: pg.eval_on_selector_all('#rnRows tr[data-rid]:not(.rn-minor) .rn-cust', 'x=>x.map(e=>e.textContent)')
    chip = lambda: pg.inner_text('#rnColFilterBar') if pg.is_visible('#rnColFilterBar') else ''
    wait_rows(PAGE)
    check(nrows() == PAGE, f'Teamets arbejdsliste: side 1 med {PAGE} linjer ({nrows()})')

    print('1) Firmanavnet ser ud som almindelig tekst (tillæg 1):')
    btn = pg.locator('#rnRows .rn-cust').first
    sty = btn.evaluate("e=>{const s=getComputedStyle(e),td=getComputedStyle(e.closest('td'));return [e.tagName,e.type,s.color===td.color,s.textDecorationLine,s.cursor,s.backgroundColor]}")
    check(sty[0] == 'BUTTON' and sty[1] == 'button' and sty[2] and sty[3] == 'none' and sty[4] == 'pointer' and sty[5] in ('rgba(0, 0, 0, 0)', 'transparent'),
          f'Knap med tabeltekstens farve, uden understregning og baggrund, hånd-markør ({sty})')
    btn.hover(); pg.wait_for_timeout(150)
    check(btn.evaluate("e=>getComputedStyle(e).textDecorationLine") == 'underline', 'Mus over: understreget')
    check(btn.get_attribute('title') == 'Vis kun linjer for ' + FYLD and btn.get_attribute('aria-label') == FYLD + ' – vis kun linjer for dette firma',
          'Værktøjstip og aria-label')

    print('2) Klik fra side 2 med en valgt linje:')
    pg.click('#rnNext'); wait_rows(TOTAL - PAGE)
    check(nrows() == TOTAL - PAGE and ALFA in custs(), f'Side 2 viser firmaerne ({nrows()} linjer)')
    pg.locator('#rnRows tr[data-rid] input[data-sel]').first.check(); pg.wait_for_timeout(200)
    check(pg.inner_text('#rnSel').startswith('1 af'), 'Én linje er valgt')
    a = pg.locator('#rnRows tr[data-rid] .rn-cust', has_text=re.compile('^' + re.escape(ALFA) + '$')).first
    a.click(); wait_rows(3)
    check(nrows() == 3 and set(custs()) == {ALFA}, f'Kun præcis {ALFA} – ikke {ALFA2} ({custs()})')
    check('viser 1–3' in pg.inner_text('#rnCount'), f'Side 1 ({pg.inner_text("#rnCount")})')
    check(pg.is_hidden('#rnBulk') and pg.locator('#rnRows input[data-sel]:checked').count() == 0, 'Markeringen er nulstillet')
    check('Kunde: ' + ALFA in chip() and pg.get_attribute('#rnTable th[data-col=customer]', 'class').count('cf-on') == 1, f'Mærket og Kunde-overskriften viser filteret ({chip()!r})')
    x = pg.locator('#rnColFilterBar [data-remove=customer]')
    check(x.get_attribute('aria-label') == 'Fjern firmafilteret ' + ALFA and pg.get_attribute('#rnColFilterBar .rn-firmchip', 'title') == 'Kunde: ' + ALFA,
          'Mærkets ✕: "Fjern firmafilteret <navn>", hele navnet i title')
    shw = pg.inner_text('#rnShowing')
    check('kun ' + ALFA in shw and 'kolonnefilter' not in shw, f'Antal-linjen: "kun <navn>" ({shw!r})')
    check(said() == f'Viser kun {ALFA}. 3 linjer. Markeringen er nulstillet.', f'Oplæsning ({said()!r})')
    check(pg.evaluate("document.activeElement.id") == 'rnMain', 'Fokus går til listen')
    check(pg.locator('#rnRows tr.rn-minor').count() == 0, 'Klik på navnet folder ikke minor-linjer ud')

    print('3) Samme firma igen, ＋ og minor-linjen:')
    pg.locator('#rnRows tr[data-rid] .rn-cust').first.click(); pg.wait_for_timeout(400)
    check(said() == f'Listen viser allerede kun {ALFA}.' and nrows() == 3, 'Samme firma: intet sker, og det læses op')
    pg.locator('#rnRows .rn-fold').first.click()
    pg.wait_for_function("document.querySelectorAll('#rnRows tr.rn-minor').length==1", timeout=8000)
    check(pg.locator('#rnRows tr.rn-minor').count() == 1 and pg.locator('#rnRows tr.rn-minor .rn-cust').count() == 1 and nrows() == 3,
          'Klik på ＋ folder minor-linjen ud uden at filtrere; minor-linjen har også navneknappen')
    check(pg.locator('#rnRows input[data-sel]:checked').count() == 0, '＋ markerer ikke rækken')
    pg.locator('#rnRows tr[data-rid] input[data-sel]').first.check(); pg.wait_for_timeout(200)
    check(pg.inner_text('#rnSel').startswith('1 af') and pg.locator('#rnRows tr.rn-minor').count() == 1 and nrows() == 3,
          'Afkrydsning virker selvstændigt (ingen filtrering)')
    pg.click('#rnClearSel')

    print('4) ✕ fjerner kun firmafilteret:')
    pg.click('#rnColFilterBar [data-remove=customer]'); wait_rows(PAGE)
    check(nrows() == PAGE and 'Kunde:' not in chip(), f'Firmafilteret er væk – side 1 med {PAGE} linjer ({nrows()})')
    pg.wait_for_timeout(300)
    check(said() == f'Firmafilteret er fjernet. Viser {TOTAL} linjer.' and pg.evaluate("document.activeElement.id") == 'rnMain', f'Oplæsning og fokus ({said()!r})')

    print('5) Kombination med sortering, filterpanel og søgning:')
    pg.click('#rnTable th[data-col=end] .cf-btn'); pg.wait_for_timeout(300); pg.click('.cf-pop [data-act=desc]'); wait_rows(PAGE)
    pg.check('#rnFilters input[name=rnType][value=service]'); wait_rows(PAGE)
    pg.fill('#rnQ', 'TESTKUNDE'); pg.wait_for_timeout(1200)
    tab_before = pg.get_attribute('#rnTabs [aria-selected=true]', 'data-tab')
    o = pg.locator('#rnRows tr[data-rid] .rn-cust', has_text=OE).first
    o.click(); wait_rows(2)
    check(nrows() == 2 and set(custs()) == {OE}, f'Specialtegn (&, apostrof, æøå): {custs()}')
    check('Sorteret: Slutdato ↓' in chip() and pg.is_checked('#rnFilters input[name=rnType][value=service]') and pg.input_value('#rnQ') == 'TESTKUNDE'
          and pg.get_attribute('#rnTabs [aria-selected=true]', 'data-tab') == tab_before, 'Sortering, filterpanel, søgning og fane bevares')
    shw = pg.inner_text('#rnShowing')
    check('kun ' + OE in shw and 'kolonnefilter' in shw, f'Antal-linjen med sortering: "kun <navn> · kolonnefilter" ({shw!r})')
    pg.click('#rnColFilterBar [data-remove=customer]'); wait_rows(PAGE)
    check('Sorteret: Slutdato ↓' in chip() and 'Kunde:' not in chip() and pg.is_checked('#rnFilters input[name=rnType][value=service]')
          and pg.input_value('#rnQ') == 'TESTKUNDE', 'Fjern firmafilteret: sortering, filterpanel og søgning er uændrede')

    print('6) Tomt resultat:')
    pg.locator('#rnRows tr[data-rid] .rn-cust', has_text=OE).first.click(); wait_rows(2)
    pg.check('#rnFilters input[name=rnCat][value=booked]'); wait_rows(0)
    st_txt = pg.inner_text('#rnRows')
    check(f'Ingen linjer for {OE} passer til de øvrige filtre.' in st_txt and pg.locator('#rnEmptyFirm').count() == 1, f'Tom tilstand nævner firmaet ({st_txt!r})')
    pg.click('#rnEmptyFirm'); pg.wait_for_timeout(1200)
    check('Kunde:' not in chip() and pg.is_checked('#rnFilters input[name=rnCat][value=booked]') and 'Ingen linjer passer til filtrene.' in pg.inner_text('#rnRows'),
          '"Fjern firmafilteret" fjerner kun firmafilteret (Booket-filteret står stadig)')

    print('6b) Sammen med "Fra Min uge":')
    pg.evaluate("window.rnGo({customer:%s})" % json.dumps(ALFA)); wait_rows(3)
    pg.locator('#rnRows tr[data-rid] .rn-cust').first.click(); wait_rows(3)
    shw = pg.inner_text('#rnShowing')
    check('Fra Min uge' in shw and 'kun ' + ALFA in shw and 'Fra Min uge' in pg.inner_text('#rnCount') and nrows() == 3,
          f'"Fra Min uge"-afgrænsningen bevares ved firmaklik ({shw!r})')
    pg.click('#rnColFilterBar [data-remove=customer]'); wait_rows(3)
    check('Fra Min uge' in pg.inner_text('#rnShowing') and 'Kunde:' not in chip(), '✕ fjerner kun firmafilteret – "Fra Min uge" står')
    print('7) Nulstil og tastatur:')
    pg.click('#rnReset'); wait_rows(PAGE)
    pg.locator('#rnRows tr[data-rid] .rn-cust', has_text=FYLD).first.click(); pg.wait_for_timeout(1500)
    pg.click('#rnReset'); wait_rows(PAGE)
    check('Kunde:' not in chip() and pg.is_hidden('#rnColFilterBar'), 'Nulstil fjerner også firmafilteret')
    pg.click('#rnNext'); wait_rows(TOTAL - PAGE)
    first = pg.locator('#rnRows tr[data-rid]', has=pg.locator('.rn-fold')).first
    first.locator('input[data-sel]').focus(); pg.keyboard.press('Tab')
    f1 = pg.evaluate("document.activeElement.className"); pg.keyboard.press('Tab')
    f2 = pg.evaluate("[document.activeElement.className,document.activeElement.textContent]")
    check(f1 == 'rn-fold' and f2[0] == 'rn-cust' and f2[1] == ALFA, f'Tab-rækkefølge: afkrydsning → ＋ → navn ({f1}, {f2})')
    ow = pg.evaluate("getComputedStyle(document.activeElement).outlineStyle+' '+getComputedStyle(document.activeElement).outlineWidth")
    check(ow.startswith('solid') and float(ow.split()[1][:-2]) >= 2, f'Tydelig fokusramme – --focus-outline 2,5 px (Chromium runder til hele px) ({ow})')
    pg.keyboard.press('Enter'); wait_rows(3)
    check(nrows() == 3 and set(custs()) == {ALFA}, 'Enter på navnet = klik')
    pg.click('#rnReset'); wait_rows(PAGE)

    print('7b) Sammen med Datakontrol (#208): afgrænsning "Kun i PMC" + firmaklik')
    # PMC-rækker uden Cisco-linje (opdigtede, udløb sidst, så side 2 i afsnit 8 er uændret): 2 for DELTA, 1 for EPSILON
    import pmc
    DELTA, EPS = 'TESTKUNDE DELTA A/S', 'TESTKUNDE EPSILON A/S'
    pend = (T + datetime.timedelta(days=400)).strftime('%d-%m-%Y')
    pmc.save_import('renewals.db', 'pmc213.xlsx', [
        {'row_number': i + 1, 'customer': c, 'product': 'C9300-48P', 'serial': 'FOCP%03d' % i, 'instance': str(2139000 + i), 'service': 'SNT',
         'expiry': pend, 'owner': '', 'customer_status': '', 'comment': '', 'opportunity': '100', 'selection': 'Tilvalgt', 'offer': ''}
        for i, c in enumerate((DELTA, DELTA, EPS))], {}, {})
    dkchip = lambda: pg.inner_text('#renewalPanel .dk-scope') if pg.locator('#renewalPanel .dk-scope').count() else ''
    def to_dk():
        pg.click('a.nav-item[href="#settingsPanel"]'); pg.wait_for_timeout(400)
        pg.click('#settingsTabs [data-tab="data"]'); pg.wait_for_selector('#dkBlock .dk-item', timeout=30000)
        if pg.locator('#dkRefresh').count(): pg.click('#dkRefresh'); pg.wait_for_timeout(1500)
        pg.locator('#dkBlock .dk-item[data-dk="4"] a[data-dk-go]', has_text='Kun i PMC').click()
        pg.wait_for_selector('#renewalPanel .dk-scope', timeout=30000); wait_rows(3)
    to_dk()
    check(nrows() == 3 and pg.input_value('#rnView') == 'pmc_only' and 'Viser 3 linjer' in dkchip(), f'Datakontrol → Kun i PMC: 3 linjer ({nrows()}, {dkchip()!r})')
    pg.locator('#rnRows tr[data-rid] .rn-cust', has_text=DELTA).first.click(); wait_rows(2)
    check(nrows() == 2 and set(custs()) == {DELTA}, f'Firmaklik inden for afgrænsningen: kun {DELTA} ({custs()})')
    check(pg.input_value('#rnView') == 'pmc_only' and 'Datakontrol:' in dkchip() and 'Viser 2 linjer' in dkchip() and 'Kunde: ' + DELTA in chip(),
          f'Begge mærker står; Datakontrol-mærkets tal = listen ({dkchip()!r})')
    check(pg.locator('#rnRows tr.rn-prev, #rnRows tr[data-prev]').count() == 0, 'Ingen tidligere-periode-rækker i Datakontrol-afgrænsningen')
    pg.locator('#rnRows tr[data-rid] .rn-cust', has_text=DELTA).first.click(); pg.wait_for_timeout(400)
    check(nrows() == 2 and 'Datakontrol:' in dkchip(), 'Samme firma igen: afgrænsningen fra Datakontrol står')
    pg.click('#rnColFilterBar [data-remove=customer]'); wait_rows(3)
    check(nrows() == 3 and 'Datakontrol:' in dkchip() and 'Viser 3 linjer' in dkchip() and 'Kunde:' not in chip(),
          f'✕ på firmamærket fjerner kun firmaet – Datakontrol-afgrænsningen står ({dkchip()!r})')
    pg.locator('#rnRows tr[data-rid] .rn-cust', has_text=DELTA).first.click(); wait_rows(2)
    pg.click('#renewalPanel [data-dk-clear]'); pg.wait_for_timeout(1500)
    check(not dkchip() and pg.input_value('#rnView') == '' and 'Kunde: ' + DELTA in chip() and nrows() == 2 and set(custs()) == {DELTA},
          f'✕ på Datakontrol-mærket fjerner kun afgrænsningen – firmafilteret står ({nrows()} linjer)')
    to_dk()
    check(nrows() == 3 and 'Kunde:' not in chip() and 'Viser 3 linjer' in dkchip(), 'Nyt klik i Datakontrol: firmafilteret fjernes, så tallet = listen')
    pg.locator('#rnRows tr[data-rid] .rn-cust', has_text=EPS).first.click(); wait_rows(1)
    pg.click('#renewalPanel [data-dk-back]'); pg.wait_for_timeout(800)
    check(pg.is_visible('#dkBlock'), '"‹ Tilbage til Datakontrol" virker efter firmaklik')
    pg.click('a.nav-item[href="#renewalPanel"]'); pg.wait_for_timeout(1500)
    check(not dkchip() and pg.input_value('#rnView') == '' and 'Kunde: ' + EPS in chip() and nrows() == 1,
          'Menupunktet: Datakontrol-afgrænsningen huskes ikke; firmafilteret følger de øvrige kolonnefiltre')
    pg.locator('#rnRows tr[data-rid] .rn-cust', has_text=EPS).first.click(); pg.wait_for_timeout(300)
    to_dk(); pg.locator('#rnRows tr[data-rid] .rn-cust', has_text=EPS).first.click(); wait_rows(1)
    pg.click('#rnReset'); pg.wait_for_timeout(1500)
    check(not dkchip() and 'Kunde:' not in chip() and pg.input_value('#rnView') == '', 'Nulstil fjerner både Datakontrol-afgrænsningen og firmafilteret')
    check(errs == [], f'Ingen JavaScript-fejl ({errs[:3]})')

    print('8) Smal skærm (375 px):')
    m = crm_login.browser_context(br, viewport={'width': 375, 'height': 800}); m.add_init_script("localStorage.setItem('crm_me','Anna');localStorage.setItem('crm.renewal.tab','\"team\"')")
    mp = m.new_page(); merr = []; mp.on('pageerror', lambda e: merr.append(str(e)))
    mp.goto(B + '/#renewalPanel'); mp.wait_for_timeout(1500)
    mp.evaluate("document.querySelector('a.nav-item[href=\"#renewalPanel\"]').click()")
    mp.wait_for_function("document.querySelectorAll('#rnRows tr[data-rid]').length>0", timeout=30000); mp.wait_for_timeout(800)
    mp.evaluate("document.getElementById('rnNext').click()"); mp.wait_for_timeout(1500)
    hs = mp.evaluate("[...document.querySelectorAll('#rnRows .rn-cust, #rnRows .rn-fold')].map(e=>Math.round(e.getBoundingClientRect().height))")
    check(hs and min(hs) >= 44, f'Navn og ＋ er mindst 44 px høje (mindst {min(hs) if hs else None})')
    mp.locator('#rnRows .rn-cust', has_text=re.compile('^' + re.escape(ALFA) + '$')).first.click()
    try: mp.wait_for_function("document.querySelectorAll('#rnRows tr[data-rid]:not(.rn-minor)').length==3", timeout=8000)
    except Exception: pass
    mp.wait_for_timeout(400)
    xb = mp.evaluate("(()=>{const b=document.querySelector('#rnColFilterBar [data-remove=customer]').getBoundingClientRect();return [Math.round(b.width),Math.round(b.height)]})()")
    check(xb[0] >= 44 and xb[1] >= 44, f'Mærkets ✕ er 44 × 44 px ({xb})')
    sw = mp.evaluate("document.documentElement.scrollWidth")
    check(sw <= 375, f'Ingen vandret rulning af siden ({sw} px)')
    check(merr == [], f'Ingen JavaScript-fejl på smal skærm ({merr[:3]})')
    br.close()

print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
