"""#244 (designspec issuecomment-6638214378): kortet "Uden serviceansvarlig" på Min uge i brugerfladen.
Kortet med tre felter (Service · Licenser · Subscriptions), enheder (linjer/aftaler), mærkerne "N udløbet" og "N uden udløbsdato",
fluebenet "Medtag udløbne" (til som standard; fra = nye tal uden nyt datakald, oplæsning og bundlinjen "N udløbne er skjult"),
tryk på et felt → Fornyelsesoverblikket/Subscriptions med mærket "Fra Min uge: Uden serviceansvarlig · <kilde> · med/uden udløbne",
info-linjen, Teamets arbejdsliste, "Viser n" = feltets tal, "ukendt udløbsdato", "‹ Tilbage til Min uge" med fokus på feltet, ✕,
tastatur (Enter), Mine tal = Teamets tal, adgang pr. kilde (kun Subscriptions), tom tilstand ("Alle fordelt"), 375 px uden vandret
rulning og "Mangler ansvarlig"s nye hjælpetekst. Kort i Tilpas siden (#186) under navnet "Uden serviceansvarlig".
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE … A/S; Anna = administrator, Bo). Kør fra repo-roden: python tests/noowner_244_ui_test.py"""
import crm_login   # #183: testene logger ind som de opdigtede brugere
import sys, os, io, json, re, datetime, urllib.request, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import qs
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
ADMIN, BO = 'Anna', 'Bo'
if call('GET', '/api/renewal?view=all', profile=ADMIN)[1].get('total'):
    sys.exit('Testen kræver en tom database (start serveren i en mappe uden renewals.db).')
T = datetime.date.today()
D = lambda n: T + datetime.timedelta(days=n)
INST = lambda n: str(824450 + n)
N, A = 'TESTKUNDE NORD 244 UI A/S', 'TESTKUNDE ALFA 244 UI A/S'
# Service: n -> (kunde, udløb om dage (None = ingen slutdato), ansvarlig i PMC-arket)
SVC = {1: (N, -40, ''), 2: (N, 10, ''), 3: (N, 500, ''), 4: (N, None, ''), 5: (A, 20, 'Anna')}
LIC = {11: (N, 100, '')}
SUBS = [('SUB244U1', N, -20), ('SUB244U2', N, 30), ('SUB244U3', A, 30)]   # U3 får ansvarlig fra teamets ark
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
SH = [c.value for c in openpyxl.load_workbook('testdata/synth_internt_subscriptions.xlsx').worksheets[0][1]]
xd = lambda d: (d - datetime.date(1899, 12, 30)).days
def book(sheet, rows, hdr, start):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet(sheet)
    if start: ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')])
    ws.write_row(start, 0, hdr)
    for i, r in enumerate(rows):
        for j, h in enumerate(hdr):
            v = r.get(h, ''); ws.write_number(start + 1 + i, j, v) if isinstance(v, (int, float)) else ws.write_string(start + 1 + i, j, str(v))
    wb.close(); return b.getvalue()
def line(n, v, lic=False):
    return {'Product /Offer Name': 'C9300-DNA-A-24' if lic else 'C9300-24P', 'Subscription ID/Contract Number': '7%07d' % n, 'Status': 'ACTIVE',
            'End Date': D(v[1]).strftime('%d-%b-%Y') if v[1] is not None else '', 'PAK/Serial Number': 'FOCU%04d' % n, 'Instance Number': INST(n),
            'Service SKU': '' if lic else 'CON-SNT-C9300', 'Service Level/Offer Type': 'SSTC' if lic else 'SNT',
            'End Customer ID': '2443' if v[0] == A else '2444', 'End Customer Name': v[0], 'Item Type': 'Software' if lic else 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
def ccwr(rows, cat, name):
    st1, pv = call('POST', '/api/ccwr/preview', raw=book('LineDetails', rows, HDR, 4), profile=ADMIN, headers={'X-Filename': name})
    st2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': name, 'force_category': cat}, ADMIN)
    return st1, st2

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
stc, _ = call('POST', '/api/users/access', {'id': emps[BO], 'teams': ['renewal'], 'is_admin': False, 'perms': {'home': 'view', 'subs': 'view'}}, ADMIN)
s = ccwr([line(n, v) for n, v in SVC.items()], 'service', 'svc.xlsx') + ccwr([line(n, v, True) for n, v in LIC.items()], 'license', 'lic.xlsx')
s += ccwr([{'Product /Offer Name': 'E3-N-AIR', 'Subscription ID/Contract Number': sid, 'Status': 'ACTIVE', 'Renewal Date': D(d).strftime('%d-%b-%Y'),
            'End Date': D(d).strftime('%d-%b-%Y'), 'End Customer ID': '2445', 'End Customer Name': cust, 'Item Type': 'Software', 'Major/Minor': 'Major',
            'Quantity': '1', 'Currency': 'USD'} for sid, cust, d in SUBS], 'subscription', 'subs.xlsx')
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Subscription Details-Header'); ws.write_row(0, 0, SH)
v = [''] * len(SH); v[0], v[1], v[2], v[3], v[12], v[13], v[17] = A, 'E3-N-AIR', 'SUB244U3', 'Anna', 'SUB244U3', 'ACTIVE', D(30).strftime('%d %b %Y'); ws.write_row(1, 0, v)
wb.close()
st3, _ = call('POST', '/api/subscriptions/import', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'ark.xlsx'})
PH = list(qs.HEADERS.values()) + ['Kommentar', 'Status på kunden', 'Tilbuds nr.']
pmc = book('Data', [{'TableName': 'Service', '[D Item Name]': 'C9300-24P', 'SerieNummer': 'FOCU%04d' % n, 'InstansId': INST(n), 'D Service Level': 'SNT',
                     '[D Item End Date]': xd(D(v[1])), 'Debitor Navn': v[0], 'Service Ansvarlig': v[2], 'KAM': '', 'Servicetilstand': 'Tilvalgt',
                     '[Adjusted Opportunity]': 1000, 'Status på kunden': '', 'Tilbuds nr.': ''} for n, v in SVC.items() if v[2]], PH, 0)
st4, _ = call('POST', '/api/pmc/import', raw=pmc, profile=ADMIN, headers={'X-Filename': 'PMC%20test.xlsx'})
check(set(s) == {200} and st3 == st4 == stc == 200, f'CCW-R (Service, Licenser, Subscriptions), teamets ark og PMC-ark indlæst ({s}, {st3}, {st4}, {stc})')
home = lambda me='', prof=ADMIN: call('GET', '/api/home?' + urllib.parse.urlencode({'me': me, 'focus': ''}), profile=prof)[1]
H = home()
NO = H.get('noowner') or {}
check(NO.get('service') == {'with': 4, 'without': 3, 'expired': 1, 'nodate': 1} and NO.get('license') == {'with': 1, 'without': 1, 'expired': 0, 'nodate': 0}
      and NO.get('subs') == {'with': 2, 'without': 1, 'expired': 1, 'nodate': 0}, f'/api/home: Service 4 (1 udløbet, 1 uden dato), Licenser 1, Subscriptions 2 aftaler ({NO})')
check(home('1')['noowner'] == NO, 'Mine tal giver samme tal som Teamets tal')

with sync_playwright() as p:
    br = p.chromium.launch()
    ctx = crm_login.browser_context(br, viewport={'width': 1400, 'height': 900})
    ctx.add_init_script("if(!sessionStorage.getItem('t')){sessionStorage.setItem('t','1');localStorage.setItem('crm_me',%s);localStorage.setItem('crm_home_scope','team')}" % json.dumps(ADMIN))
    pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    def go_home():
        crm_login.nav(pg, '#homePanel'); pg.wait_for_function("document.querySelector('#homeNoBody [data-n222], #homeNoBody .no244-all0')", timeout=30000); pg.wait_for_timeout(500)
    field = lambda k: f'#homeNoBody [data-n222="n222-no-{k}"]'
    big = lambda k: pg.inner_text(field(k) + ' .no244-num b').strip()
    nrows = lambda: pg.locator('#rnRows tr[data-rid]:not(.rn-minor)').count()
    def settle(): pg.wait_for_timeout(1500)
    pg.goto(B + '/#homePanel'); pg.wait_for_timeout(800); go_home()

    print('1) Kortet på Min uge:')
    check(pg.is_visible('#homeNoOwnerCard') and pg.inner_text('#homeNoH') == 'Uden serviceansvarlig', 'Kortet vises som standard')
    check(pg.is_checked('#homeNoExp'), '"Medtag udløbne" er slået til som standard')
    seq = pg.eval_on_selector_all('#homeLayout>[data-hcard]', 'x=>x.filter(e=>!e.hidden&&!e.hasAttribute("data-uhidden")).map(e=>e.dataset.hcard)')
    check(seq.index('noowner') == seq.index('progress') + 1, f'Kortet står umiddelbart efter Kvartalets fremdrift (designspec afsnit 2) ({seq[:6]})')
    w = pg.evaluate("[...['homeProgCard','homeNoOwnerCard','homeMissCard']].map(i=>Math.round(document.getElementById(i).getBoundingClientRect().width))")
    check(w[1] >= w[0] and w[1] >= w[2] and min(w) > 0, f'Siden er hel: kortet i fuld bredde, de to halve kort står hver for sig ({w})')
    check([big('service'), big('license'), big('subs')] == ['4', '1', '2'], f"Tallene = serverens tal ({[big('service'), big('license'), big('subs')]})")
    u = pg.inner_text(field('service'))
    check('linjer' in u and 'Vis linjer ›' in u and 'aftaler' in pg.inner_text(field('subs')) and 'Vis aftaler ›' in pg.inner_text(field('subs')), 'Enhederne linjer/aftaler og linkteksten står i felterne')
    check('1 udløbet' in u and '1 uden udløbsdato' in u, f'Mærkerne "1 udløbet" og "1 uden udløbsdato" (Service) ({u!r})')
    lbl = pg.get_attribute(field('service'), 'aria-label')
    check(lbl == 'Service: 4 linjer uden serviceansvarlig, heraf 1 udløbet og 1 uden udløbsdato. Vis linjerne.', f'Feltets navn for skærmlæser ({lbl})')
    f = pg.inner_text('#homeNoFoot')
    check('Gælder hele teamet' in f and 'tælles altid med' in f, 'Bundlinjen forklarer hele teamet og poster uden udløbsdato')
    os.makedirs('shots', exist_ok=True); pg.locator('#homeNoOwnerCard').screenshot(path='shots/noowner_244_kort.png')

    print('2) Medtag udløbne slået fra:')
    calls = []
    pg.on('request', lambda r: calls.append(r.url) if '/api/home' in r.url else None)
    pg.click('#homeNoExp'); pg.wait_for_timeout(400)
    check([big('service'), big('license'), big('subs')] == ['3', '1', '1'], f"Nye tal uden udløbne ({[big('service'), big('license'), big('subs')]})")
    check(not calls, 'Skiftet henter ikke data igen (begge valg er i samme svar)')
    check('udløbet' not in pg.inner_text(field('service')) and 'uden udløbsdato' in pg.inner_text(field('service')), 'Mærket "udløbet" forsvinder; "uden udløbsdato" bliver (tælles altid med)')
    check('2 udløbne er skjult' in pg.inner_text('#homeNoFoot') and 'Viser kun poster med udløb i dag eller senere' in pg.inner_text('#homeNoFoot'), 'Bundlinjen: "2 udløbne er skjult"')
    check(pg.inner_text('#homeNoLive') == 'Viser nu 3 linjer, 1 linje og 1 aftale uden serviceansvarlig.', f"Oplæsning efter skiftet ({pg.inner_text('#homeNoLive')!r})")

    print('3) Tryk på Service (uden udløbne) → Fornyelsesoverblikket:')
    pg.click(field('service')); settle()
    chip = pg.inner_text('#renewalPanel .n222-scope [data-n222-chip]')
    check(chip == 'Fra Min uge: Uden serviceansvarlig · Service · uden udløbne', f'Mærket øverst ({chip!r})')
    check(nrows() == 3 and 'Viser 3 linjer' in pg.inner_text('#renewalPanel .n222-scope'), f'Listen = feltets tal (3) ({nrows()})')
    check(pg.is_checked('#rnFilters input[name=rnType][value=service]') and not pg.is_checked('#rnFilters input[name=rnType][value=license]'), 'Type: Service (synligt filter)')
    check('Teamets arbejdsliste' in pg.inner_text('#rnShowing') and 'uden serviceansvarlig' in pg.inner_text('#rnShowing') and 'fra Min uge' in pg.inner_text('#rnShowing'),
          f"Antal-linjen ({pg.inner_text('#rnShowing')!r})")
    info = pg.inner_text('#renewalPanel .no244-info')
    check('Alle aktuelle Service-linjer uden ansvarlig' in info and 'Mangler ansvarlig under Skal rettes' in info, 'Info-linjen forklarer forholdet til "Mangler ansvarlig"')
    check('ukendt udløbsdato' in pg.inner_text('#rnRows'), 'Linjen uden slutdato står med "ukendt udløbsdato"')
    check(pg.inner_text('#renewalPanel .n222-scope [data-n222-set="all"]') == 'Alle 3', 'Knappen Alle har samme tal')

    print('4) Tilbage til Min uge og fokus:')
    pg.click('#renewalPanel .crm-back222'); pg.wait_for_timeout(2500)
    check(pg.evaluate("document.activeElement&&document.activeElement.dataset.n222") == 'n222-no-service', 'Fokus står på Service-feltet igen')
    check(not pg.is_checked('#homeNoExp') and big('service') == '3', 'Valget "Medtag udløbne" er husket på siden')
    pg.click('#homeNoExp'); pg.wait_for_timeout(300)

    print('5) Tastatur: Enter på Service (med udløbne), ✕ fjerner afgrænsningen:')
    pg.focus(field('service')); pg.keyboard.press('Enter'); settle()
    check(pg.inner_text('#renewalPanel .n222-scope [data-n222-chip]') == 'Fra Min uge: Uden serviceansvarlig · Service · med udløbne' and nrows() == 4, f'Enter åbner listen med 4 linjer ({nrows()})')
    pg.click('#renewalPanel [data-n222-clear]'); settle()
    check(pg.locator('#renewalPanel .n222-scope').count() == 0 and pg.locator('#renewalPanel .no244-info').count() == 0, '✕ fjerner mærket og info-linjen')
    check(not pg.is_checked('#rnFilters input[name=rnType][value=service]'), 'Type-filteret er fjernet igen')
    go_home()

    print('6) Licenser og Subscriptions:')
    pg.click(field('license')); settle()
    check(nrows() == 1 and 'Licens-linjer' in pg.inner_text('#renewalPanel .no244-info'), f'Licenser: 1 linje ({nrows()})')
    go_home()
    pg.click(field('subs')); pg.wait_for_function("document.querySelectorAll('#subRows tr[data-sid]').length>0", timeout=30000); settle()
    sids = pg.eval_on_selector_all('#subRows tr[data-sid]', 'els=>els.map(e=>e.dataset.sid)')
    check(sorted(sids) == ['SUB244U1', 'SUB244U2'], f'Subscriptions: de 2 aftaler uden ansvarlig ({sids})')
    check(pg.inner_text('#subPanel .n222-scope [data-n222-chip]') == 'Fra Min uge: Uden serviceansvarlig · Subscriptions · med udløbne', 'Mærket i Subscriptions')
    check(pg.eval_on_selector('#subAgent', 'e=>e.value') == '__unassigned__', 'Ansvarlig = Ikke tildelt (synligt filter)')
    check('Hver aftale tælles én gang' in pg.inner_text('#subPanel .no244-info'), 'Info-linjen i Subscriptions')
    go_home()

    print('7) Mangler ansvarlig – ny hjælpetekst:')
    crm_login.nav(pg, '#renewalPanel'); settle()
    opt = pg.eval_on_selector_all('#rnView option', "els=>els.map(e=>e.textContent).filter(t=>t.startsWith('Mangler ansvarlig'))")
    check(opt and 'Kun linjer i 12-månedersvinduet. Alle linjer uden ansvarlig: se Min uge.' in opt[0], f'Kategorien har den nye tekst ({opt})')

    print('8) 375 px:')
    pg.set_viewport_size({'width': 375, 'height': 800}); pg.wait_for_timeout(800); go_home()
    check(pg.evaluate('document.documentElement.scrollWidth<=window.innerWidth+1'), 'Ingen vandret rulning')
    bx = [pg.locator(field(k)).bounding_box() for k in ('service', 'license', 'subs')]
    check(bx[0]['y'] < bx[1]['y'] < bx[2]['y'] and all(b['height'] >= 44 for b in bx), 'Felterne står under hinanden og er mindst 44 px høje')
    ov = pg.eval_on_selector_all('#homeNoBody .no244-f', 'els=>els.map(e=>e.scrollHeight-e.clientHeight)')
    check(all(x <= 1 for x in ov) and bx[0]['y'] + bx[0]['height'] <= bx[1]['y'], f'Indholdet (tal og mærker) står inde i feltet – intet løber over ({ov})')
    num_y = pg.locator(field('service') + ' .no244-num').bounding_box()['y']; tag_y = pg.locator(field('service') + ' .no244-tags').bounding_box()['y']
    check(abs(num_y - tag_y) < 20, 'Tal og mærker står på én linje')
    check(pg.locator('#homeNoBody .no244-short').first.is_visible() and not pg.locator('#homeNoBody .no244-long').first.is_visible(), '"uden dato" i stedet for "uden udløbsdato"')
    check(pg.locator('label.no244-exp').bounding_box()['height'] >= 44, 'Fluebenet er mindst 44 px højt')
    pg.locator('#homeNoOwnerCard').screenshot(path='shots/noowner_244_375.png')
    pg.set_viewport_size({'width': 1400, 'height': 900})
    check(not errs, f'Ingen JavaScript-fejl ({errs[:2]})')
    ctx.close()

    print('9) Adgang: Bo har kun Min side og Se på Subscriptions:')
    HB = home(prof=BO)
    check(HB['noowner']['service'] is None and HB['noowner']['license'] is None and HB['noowner']['subs'] == NO['subs'], 'Serveren sender kun Subscriptions-tallet')
    ctx = crm_login.browser_context(br, BO, viewport={'width': 1400, 'height': 900})
    pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.goto(B + '/#homePanel'); pg.wait_for_timeout(800); go_home()
    check(pg.locator('#homeNoBody .no244-f').count() == 1 and pg.locator(field('subs')).count() == 1, 'Kun Subscriptions-feltet vises')
    check(not errs, f'Ingen JavaScript-fejl ({errs[:2]})')
    ctx.close()

    print('10) Tom tilstand: alle har en ansvarlig:')
    # Den udledte ansvarlig (#229) for kunden NORD: Service og Licenser bliver 0 – Subscriptions er uændret (#229 gælder ikke dem)
    st, pv = call('POST', '/api/renewal/owner/preview', {'customer_id': '2444', 'action': 'set', 'owner': 'Bo'}, ADMIN)
    st2, _ = call('POST', '/api/renewal/owner/save', {'customer_id': '2444', 'action': 'set', 'owner': 'Bo', 'key_check': pv.get('key_check')}, ADMIN)
    H2 = home()['noowner']
    check(st == st2 == 200 and H2['service']['with'] == 0 and H2['license']['with'] == 0 and H2['subs'] == NO['subs'], f'Efter rettelsen: Service og Licenser 0 ({st}/{st2}, {H2})')
    ctx = crm_login.browser_context(br, viewport={'width': 1400, 'height': 900})
    pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.goto(B + '/#homePanel'); pg.wait_for_timeout(800); go_home()
    z = pg.inner_text('#homeNoBody')
    check(pg.locator('#homeNoBody div.no244-f').count() == 2 and z.count('Alle fordelt') == 2 and pg.locator(field('service')).count() == 0,
          'Kilder med 0: feltet står med "Alle fordelt" og kan ikke trykkes')
    check(not errs, f'Ingen JavaScript-fejl ({errs[:2]})')
    br.close()

print()
print('ALT OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
