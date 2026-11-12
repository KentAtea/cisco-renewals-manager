"""#308 (v1.59.2): minor-linjer vises kun ét sted ved søgning – i brugerfladen (ejerens krav 1–6, designspec afsnit 2–11 og 13).
Søgning + ＋/－ viser aldrig samme rid to gange; mærkerne "Fundet ved søgningen" og "Minor-linje under instans <nr>"; gruppen
"Minor-linjer, hvor hovedlinjen ikke er i resultatet (n)"; ingen udløbsmarkering på minor-linjer; antal-teksterne; filterpanelets
note; markering ("heraf m minor-linje"); "Linjer pr. side = Alle"; "Vis minor-linjer" uden søgning; tastatur/oplæsning; 375 px.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE SIGMA A/S; Anna = administrator).
Kør fra repo-roden: python tests/minor_search_308_ui_test.py"""
import crm_login   # #183: testene logger ind som de opdigtede brugere
import sys, os, io, json, re, datetime, urllib.request, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
from playwright.sync_api import sync_playwright

B = 'http://127.0.0.1:8765'
fails = []


def check(ok, msg):
    print(('  OK   ' if ok else '  FEJL ') + msg, flush=True)
    if not ok:
        fails.append(msg)


op = crm_login.opener()
TOKEN = re.search(r"const T='([^']+)'", op.open(B + '/').read().decode()).group(1)


def call(method, path, data=None, profile='', raw=None, headers=None):
    h = {'X-CRM-Token': TOKEN, **(headers or {})}
    if profile:
        h['X-CRM-Profile'] = urllib.parse.quote(profile)
    body = raw if raw is not None else (json.dumps(data).encode() if data is not None else None)
    req = urllib.request.Request(B + path, data=body, headers=h, method=method)
    try:
        with op.open(req, timeout=300) as r:
            return r.status, json.loads(r.read())
    except urllib.error.HTTPError as e:
        return e.code, json.loads(e.read() or b'{}')


ADMIN = 'Anna'
T = datetime.date.today()
CUST = 'TESTKUNDE SIGMA A/S'
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]


def d(days):
    return (T + datetime.timedelta(days=days)).strftime('%d-%b-%Y')


def major(i, days, product='C9300-24H-A'):
    return {'Product /Offer Name': product, 'Subscription ID/Contract Number': '9300%d' % i, 'Status': 'ACTIVE', 'End Date': d(days),
            'PAK/Serial Number': 'FOCS%04d' % i, 'Instance Number': str(80000 + i), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
            'End Customer ID': '777', 'End Customer GU': '700', 'End Customer Name': CUST, 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}


def minor(i, parent, product, days=-700):
    return {'Product /Offer Name': product, 'Subscription ID/Contract Number': '', 'Status': 'ACTIVE', 'End Date': d(days),
            'PAK/Serial Number': '', 'Instance Number': str(90000 + i), 'Service SKU': 'CON-SNT-INCL', 'Service Level/Offer Type': '',
            'End Customer ID': '777', 'End Customer GU': '700', 'End Customer Name': CUST, 'Item Type': 'MODULE', 'Major/Minor': 'Minor',
            'Parent Instance Number': parent, 'Quantity': '1'}


print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
# To hovedlinjer med hver én minor-linje (designspec: TESTKUNDE SIGMA A/S), en tredje med to minor-linjer, og en minor-linje
# med "NM-8X" under hovedlinje 80003 (til gruppen "hovedlinjen er ikke i resultatet").
ROWS = [major(1, 30), minor(1, '80001', 'PWR-C1-1100WAC-P'),
        major(2, 60), minor(2, '80002', 'CAB-TA-EU'),
        major(3, 90, 'ISR4331-ZETA'), minor(3, '80003', 'C9300-NM-8X'), minor(4, '80003', 'STACK-T1-50CM')]
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for n, r in enumerate(ROWS):
    ws.write_row(5 + n, 0, [r.get(h, '') for h in HDR])
wb.close()
st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'svc308.xlsx'})
st2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc308.xlsx', 'force_category': 'service'}, ADMIN)
check(st == 200 and st2 == 200, f'CCW-R-eksport indlæst ({st}/{st2})')
api = lambda **a: call('GET', '/api/renewal?' + urllib.parse.urlencode(a), profile=ADMIN)[1]
s = api(scope='team', q='sigma')
check(s.get('total') == 3 and s.get('minor_found') == 4, f"Serveren: søgning = 3 hovedlinjer · 4 minor-linjer fundet ({s.get('total')}/{s.get('minor_found')})")

with sync_playwright() as p:
    br = p.chromium.launch()
    ctx = crm_login.browser_context(br, viewport={'width': 1400, 'height': 900})
    ctx.add_init_script("localStorage.setItem('crm_me',%s);localStorage.setItem('crm.renewal.tab','\"team\"')" % json.dumps(ADMIN))
    pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e))); pg.on('dialog', lambda dl: dl.accept())
    pg.goto(B); pg.wait_for_timeout(1500)
    pg.click('a.nav-item[href="#renewalPanel"]')
    pg.wait_for_function("document.querySelectorAll('#rnRows tr[data-rid]').length>0", timeout=30000); pg.wait_for_timeout(900)
    if pg.get_attribute('#rnTabs [aria-selected=true]', 'data-tab') != 'team':
        pg.click('#rnTabs [data-tab=team]'); pg.wait_for_timeout(900)
    said = lambda: pg.evaluate("(document.getElementById('crmAnnounce')||{}).textContent||''")
    rids = lambda: pg.eval_on_selector_all('#rnRows tr[data-rid]', 'x=>x.map(e=>e.dataset.rid)')

    def search(q):
        pg.fill('#rnQ', q); pg.press('#rnQ', 'Enter')
        try:
            pg.wait_for_function("document.getElementById('rnShowing').textContent.includes('søgning i alle linjer')", timeout=10000)
        except Exception:
            pass
        pg.wait_for_timeout(1200)

    def clear_search():
        pg.fill('#rnQ', ''); pg.press('#rnQ', 'Enter'); pg.wait_for_timeout(1200)

    def no_dupes(label):
        r = rids()
        check(len(r) == len(set(r)), f'{label}: samme rid står aldrig to gange ({len(r)} rækker, {len(set(r))} forskellige)')

    check(pg.locator('#rnRows tr[data-rid]').count() == 3, 'Uden søgning: tre hovedlinjer')

    print('1) Søgning på kunden: minor-linjen står kun under hovedlinjen med mærket (krav 1, afsnit 3):')
    search('sigma')
    no_dupes('Efter søgning')
    check(pg.locator('#rnRows tr[data-rid]:not([data-minor])').count() == 3 and pg.locator('#rnRows tr[data-minor]').count() == 4,
          '3 hovedlinjer og 4 minor-linjer på skærmen (7 rækker – ikke 7 + 4)')
    check(pg.locator('#rnRows tr.rn-minor[data-found]').count() == 4, 'Alle fire står indrykket under hovedlinjen')
    tag = pg.locator('#rnRows tr.rn-minor[data-found] .rn-mtag').first
    check(tag.inner_text() == 'Fundet ved søgningen' and 'status--neutral' in tag.get_attribute('class'), 'Mærket "Fundet ved søgningen" (neutralt, ingen statusfarve)')
    fs = tag.evaluate("e=>[getComputedStyle(e).fontSize,e.getBoundingClientRect().top<e.closest('td').querySelector('.rn-cust').getBoundingClientRect().top]")
    check(fs[0] == '12px' and fs[1], f'12 px og på egen linje over kundenavnet ({fs})')
    first_child = pg.locator('#rnRows tr.rn-minor').first
    check(first_child.locator('.crm-sr').first.inner_text().startswith('Minor-linje under instans 8000'), 'Skjult oplæsningstekst "Minor-linje under instans …."')
    ends = pg.eval_on_selector_all('#rnRows tr[data-minor]', "x=>x.map(e=>e.innerText)")
    check(not any(re.search(r'\bdage\b|Udløbet', t) for t in ends), 'Ingen "x dage" eller "Udløbet" på minor-linjer')
    showing = pg.inner_text('#rnShowing')
    check('Viser 3 linjer' in showing and '4 minor-linjer fundet – de tæller ikke med' in showing, f'Antal over listen ({showing!r})')
    cnt = pg.inner_text('#rnCount')
    check(cnt.startswith('3 linjer · 4 minor-linjer fundet') and 'viser 1–3' in cnt, f'Antal-linjen ved sideskift ({cnt!r})')
    check(pg.is_visible('#rnMinorNote') and pg.inner_text('#rnMinorNote') == 'Ved søgning vises fundne minor-linjer altid', 'Filterpanelet: noten under "Vis minor-linjer"')
    check(pg.inner_text('#rnFilters [data-fc="minor"]') == '4', f"Filterpanelet: tallet ved Vis minor-linjer = fundne ({pg.inner_text('#rnFilters [data-fc=\"minor\"]')})")
    check(pg.inner_text('#rnFilters [data-fc="udl:exp90"]') == '3', f"Filterpanelet: 'Udløbet eller inden 90 dage' tæller kun hovedlinjer ({pg.inner_text('#rnFilters [data-fc=\"udl:exp90\"]')})")

    print('2) ＋/－ (krav 3, afsnit 5):')
    fold = pg.locator('#rnRows button[data-fold="80003"]')
    check(fold.get_attribute('aria-expanded') == 'true' and fold.inner_text() == '－', f"Alle minor-linjer er fundet: － ({fold.get_attribute('aria-label')})")
    fold1 = pg.locator('#rnRows button[data-fold="80001"]')
    bx = fold1.bounding_box()
    check(bx and bx['width'] >= 24 and bx['height'] >= 24, f'＋/－ er mindst 24 × 24 px ({bx})')
    clear_search()
    check(pg.locator('#rnRows tr[data-minor]').count() == 0, 'Uden søgning: ingen minor-linjer')
    search('NM-8X')   # minor-linje uden hovedlinje i resultatet

    print('3) Hovedlinjen er ikke i resultatet (krav 2, afsnit 4):')
    head = pg.locator('#rnRows tr.rn-orph-head th')
    check(head.count() == 1 and head.inner_text() == 'Minor-linjer, hvor hovedlinjen ikke er i resultatet (1)' and head.get_attribute('scope') == 'colgroup',
          f"Gruppeoverskriften ({head.inner_text() if head.count() else None})")
    orow = pg.locator('#rnRows tr.rn-orphan')
    check(orow.count() == 1 and 'rn-minor' not in (orow.get_attribute('class') or ''), 'Minor-linjen står ikke indrykket')
    check(orow.locator('.rn-mtag').inner_text() == 'Minor-linje under instans 80003', 'Mærket "Minor-linje under instans 80003"')
    check('Hovedlinjens serienummer FOCS0003' in orow.inner_text() and 'Følger hovedlinjen' in orow.inner_text(), 'Hovedlinjens serienummer og "Følger hovedlinjen"')
    check(orow.locator('.rn-fold').count() == 0 and not re.search(r'\bdage\b|Udløbet', orow.inner_text()), 'Ingen ＋ og ingen udløbsmarkering')
    showing = pg.inner_text('#rnShowing')
    check('Viser 0 linjer' in showing and '1 minor-linje fundet – den tæller ikke med' in showing, f'Kun minor-linjer fundet: "Viser 0 linjer" ({showing!r})')
    check(pg.locator('#rnRows .crm-state').count() == 0, 'Ingen tom-tilstand, fordi der er rækker')

    print('4) Markering (afsnit 6):')
    pg.check('#rnAllPage'); pg.wait_for_timeout(300)
    check(pg.inner_text('#rnSel') == '1 valgt · heraf 1 minor-linje', f"Markér alle tager gruppens minor-linje med ({pg.inner_text('#rnSel')!r})")
    pg.uncheck('#rnAllPage'); pg.wait_for_timeout(300)

    print('5) Hovedlinje delvist udfoldet og ＋ uden dubletter:')
    search('FOCS0003')   # kun hovedlinje 80003 (serienummer) – ingen minor-linje fundet
    check(pg.locator('#rnRows tr[data-minor]').count() == 0, 'Hovedlinje uden fundne minor-linjer: lukket')
    f3 = pg.locator('#rnRows button[data-fold="80003"]')
    check(f3.get_attribute('aria-label') == 'Vis 2 minor-linjer under 80003' and f3.get_attribute('aria-expanded') == 'false', f"Lukket: {f3.get_attribute('aria-label')!r}")
    f3.focus(); pg.keyboard.press('Enter'); pg.wait_for_timeout(1200)
    check(pg.locator('#rnRows tr[data-child-of]').count() == 2 and f3.inner_text() == '－' and f3.get_attribute('aria-expanded') == 'true', 'Enter på ＋: begge minor-linjer vist, －')
    check(pg.evaluate("document.activeElement&&document.activeElement.dataset.fold") == '80003', 'Fokus bliver på knappen')
    check('2 minor-linjer vist' in said(), f'Oplæsning: "2 minor-linjer vist" ({said()!r})')
    no_dupes('Efter ＋')
    pg.keyboard.press('Enter'); pg.wait_for_timeout(600)
    check(pg.locator('#rnRows tr[data-child-of]').count() == 0 and said().startswith('Minor-linjer skjult'), f'－ skjuler dem igen ({said()!r})')

    st, s2 = call('GET', '/api/renewal?' + urllib.parse.urlencode({'scope': 'team', 'q': 'C9300-NM'}), profile=ADMIN)
    check(st == 200 and s2['total'] == 0 and len(s2['orphans']) == 1, 'Serveren: "C9300-NM" finder kun minor-linjen (gruppen)')

    print('6) Delvist udfoldet hovedlinje (kun den fundne vises) og ＋ tilføjer kun de øvrige:')
    # Indsatte numre (som fra Excel): hovedlinje 80003 og kun den ene af dens to minor-linjer
    search('80003 90003')
    check(pg.locator('#rnRows tr[data-rid]:not([data-minor])').count() == 1 and pg.locator('#rnRows tr.rn-minor[data-found]').count() == 1,
          'Hovedlinje 80003 med kun den fundne minor-linje under sig')
    f3 = pg.locator('#rnRows button[data-fold="80003"]')
    check(f3.get_attribute('aria-label') == 'Vis alle 2 minor-linjer under 80003 (1 vises)' and f3.inner_text() == '＋', f"Delvist: {f3.get_attribute('aria-label')!r}")
    f3.click(); pg.wait_for_timeout(1200)
    no_dupes('Delvist + ＋')
    check(pg.locator('#rnRows tr[data-child-of]').count() == 2 and f3.get_attribute('aria-expanded') == 'true', '＋ tilføjede kun den manglende minor-linje')
    f3.click(); pg.wait_for_timeout(600)
    check(pg.locator('#rnRows tr[data-child-of]').count() == 1 and pg.locator('#rnRows tr.rn-minor[data-found]').count() == 1,
          '－ ved søgning: den fundne bliver stående')
    check('1 fundet ved søgningen står fortsat' in said(), f'Oplæsning ved －: ({said()!r})')
    check(f3.get_attribute('aria-label') == 'Vis alle 2 minor-linjer under 80003 (1 vises)', 'Tilbage til "Delvist"')

    print('7) Linjer pr. side = Alle (bidder) og "Vis minor-linjer" uden søgning (afsnit 13):')
    search('sigma')
    pg.select_option('#renewalPanel select[data-pagesize][data-where=top]', 'all'); pg.wait_for_timeout(1500)
    no_dupes('Alle')
    check(pg.locator('#rnRows tr[data-minor]').count() == 4, 'Alle: de 4 minor-linjer står én gang')
    pg.select_option('#renewalPanel select[data-pagesize][data-where=top]', '100'); pg.wait_for_timeout(1200)
    clear_search()
    pg.click('#rnTabs [data-tab=all]'); pg.wait_for_timeout(1200)
    pg.check('#rnMinor'); pg.wait_for_timeout(1500)
    no_dupes('Vis minor-linjer')
    check(pg.locator('#rnRows tr.rn-minor').count() == 4 and pg.locator('#rnRows tr[data-found]').count() == 0 and pg.locator('#rnRows .rn-mtag').count() == 0,
          'Uden søgning: minor-linjerne står under hovedlinjen uden søgemærke')
    check(pg.is_hidden('#rnMinorNote'), 'Noten vises kun ved søgning')
    f1 = pg.locator('#rnRows button[data-fold="80001"]')
    check(f1.get_attribute('aria-expanded') == 'true', 'Hovedlinjen står helt udfoldet (－)')
    f1.click(); pg.wait_for_timeout(500)
    check(pg.locator('#rnRows tr[data-child-of]').count() == 3, '－ uden søgning fjerner minor-linjerne')
    f1.click(); pg.wait_for_timeout(1200)
    no_dupes('Vis minor-linjer + ＋')
    pg.uncheck('#rnMinor'); pg.wait_for_timeout(1200)
    check(errs == [], f'Ingen JavaScript-fejl ({errs[:3]})')

    print('8) 375 px:')
    m = crm_login.browser_context(br, viewport={'width': 375, 'height': 800})
    m.add_init_script("localStorage.setItem('crm_me',%s);localStorage.setItem('crm.renewal.tab','\"team\"')" % json.dumps(ADMIN))
    mp = m.new_page(); merr = []; mp.on('pageerror', lambda e: merr.append(str(e)))
    mp.goto(B + '/#renewalPanel'); mp.wait_for_timeout(1500)
    mp.evaluate("document.querySelector('a.nav-item[href=\"#renewalPanel\"]').click()")
    mp.wait_for_function("document.querySelectorAll('#rnRows tr[data-rid]').length>0", timeout=30000); mp.wait_for_timeout(800)
    mp.fill('#rnQ', 'NM-8X'); mp.press('#rnQ', 'Enter'); mp.wait_for_timeout(1500)
    tg = mp.locator('#rnRows tr.rn-orphan .rn-mtag')
    check(tg.count() == 1 and tg.inner_text() == 'Minor-linje under instans 80003', 'Mærket står helt – instansnummeret afkortes ikke')
    mp.fill('#rnQ', 'sigma'); mp.press('#rnQ', 'Enter'); mp.wait_for_timeout(1500)
    hs = mp.evaluate("[...document.querySelectorAll('#rnRows .rn-fold')].map(e=>Math.round(e.getBoundingClientRect().height))")
    check(hs and min(hs) >= 44, f'＋/－ er 44 px høje ({hs})')
    sw = mp.evaluate("document.documentElement.scrollWidth")
    check(sw <= 375, f'Ingen vandret rulning af siden ({sw} px)')
    check(merr == [], f'Ingen JavaScript-fejl på smal skærm ({merr[:3]})')
    br.close()

print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
