"""#294 (v1.65.1): kvitteringen efter en CCW-R-import bruger de samme kategorinavne som Datakilder (ccwr_lines.LABELS) – K1.
Kun navnet ændres; tal, rækkefølge og resten af kvitteringen er uændrede – K2.

Importerer de opdigtede filer synth_ccwr_subscriptions/licenses/services/mixed.xlsx gennem brugerfladen (Indstillinger → Data og
import) og to små filer, testen selv laver: én med en udækket enhed ("Udækkede enheder") og én med en linje uden genkendt kategori
("Ukendt kategori"). For hver fil sammenlignes "Importeret: …" med serverens antal pr. kategori i præcis serverens rækkefølge.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data (Anna = administrator).
Kør fra repo-roden: python tests/kvittering_294_ui_test.py"""
import crm_login   # #183: testene logger ind som de opdigtede brugere
import sys, os, io, json, datetime
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
from playwright.sync_api import sync_playwright

B = 'http://127.0.0.1:8765'
ADMIN = 'Anna'
fails = []


def check(ok, msg):
    print(('  OK   ' if ok else '  FEJL ') + msg, flush=True)
    if not ok:
        fails.append(msg)


# K1: navnene i Datakilder (ccwr_lines.LABELS). Skrevet her, så testen opdager det, hvis navnene ændres ét sted.
K1 = {'service': 'Service', 'license': 'Licenser', 'subscription': 'Subscriptions', 'uncovered': 'Udækkede enheder', 'unknown': 'Ukendt kategori'}
import ccwr_lines
check(ccwr_lines.LABELS == K1, 'Datakilders navne (ccwr_lines.LABELS) er K1-navnene')

T = datetime.date.today()
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]


def xlsx(path, rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for n, r in enumerate(rows):
        ws.write_row(5 + n, 0, [r.get(h, '') for h in HDR])
    wb.close()
    open(path, 'wb').write(b.getvalue())
    return path


END = (T + datetime.timedelta(days=200)).strftime('%d-%b-%Y')
os.makedirs('tdb', exist_ok=True)
# Udækket enhed: ingen kontrakt og status NOT COVERED (ccwr_lines.is_uncovered)
UNC = xlsx('tdb/kvit294_udaekket.xlsx', [
    {'Product /Offer Name': 'C9200-24T', 'Subscription ID/Contract Number': '', 'Status': 'NOT COVERED', 'End Date': '', 'PAK/Serial Number': 'FOCK%04d' % i,
     'Instance Number': str(429400 + i), 'Service SKU': '', 'End Customer ID': '294', 'End Customer Name': 'TESTKUNDE KAPPA A/S', 'Item Type': 'CHASSIS',
     'Major/Minor': 'Major', 'Quantity': '1'} for i in range(1, 6)])
# Ukendt kategori: ingen CON-SKU, ingen Item Type, kontrakt der hverken er et tal, SUB eller SR, ingen hovedlinje (ccwr_lines.classify)
UNK = xlsx('tdb/kvit294_ukendt.xlsx', [
    {'Product /Offer Name': 'UKENDT-VARE', 'Subscription ID/Contract Number': 'ABC-294', 'Status': 'ACTIVE', 'End Date': END, 'PAK/Serial Number': 'UKN0001',
     'Instance Number': '429499', 'Service SKU': '', 'End Customer ID': '294', 'End Customer Name': 'TESTKUNDE KAPPA A/S', 'Item Type': '',
     'Major/Minor': 'Major', 'Quantity': '1'}])

# (fil, valg af Line Category – None = forslaget, som siden selv vælger, og de forventede kategorier)
CASES = [
    ('testdata/synth_ccwr_subscriptions.xlsx', None, {'subscription'}),
    ('testdata/synth_ccwr_licenses.xlsx', None, {'license'}),
    ('testdata/synth_ccwr_services.xlsx', None, {'service'}),
    ('testdata/synth_ccwr_mixed.xlsx', 'auto', {'service', 'license', 'subscription', 'unknown'}),
    (UNC, 'auto', {'uncovered'}),
    (UNK, 'auto', {'unknown'}),
]

with sync_playwright() as p:
    br = p.chromium.launch()
    pg = crm_login.browser_page(br, viewport={'width': 1400, 'height': 1000})
    errs = []
    pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.on('dialog', lambda dl: dl.accept())
    pg.goto(B); pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(ADMIN)})"); pg.reload(); pg.wait_for_timeout(1300)
    pg.click('a.nav-item[href="#settingsPanel"]'); pg.click('#settingsTabs [data-tab="data"]'); pg.wait_for_timeout(500)

    for i, (path, cat, want) in enumerate(CASES, 1):
        name = os.path.basename(path)
        print(f'{i}) {name}:')
        pg.set_input_files('#ccwrFile', path); pg.wait_for_selector('#ccwrConfirm', timeout=30000)
        if cat:
            pg.check(f'input[name="ccwrCat"][value="{cat}"]'); pg.wait_for_timeout(150)
        with pg.expect_response(lambda r: r.url.endswith('/api/ccwr/confirm')) as resp:
            pg.click('#ccwrConfirm')
        x = resp.value.json()
        pg.wait_for_function("document.getElementById('ccwrStatus').textContent.includes('Importeret')", timeout=30000)
        txt = pg.inner_text('#ccwrStatus')
        counts = x.get('counts') or {}
        check(set(counts) == want, f'Serverens kategorier er {sorted(want)} ({counts})')
        # K1 + K2: samme rækkefølge og tal som serveren, kun med Datakilders navne
        expected = 'Importeret: ' + ' · '.join(f'{K1[k]} {v:,}'.replace(',', '.') for k, v in counts.items())
        check(expected in txt, f'Kvitteringen siger {expected!r} ({txt!r})')
        if 'subscription' in counts and 'service' not in counts:
            check('Service' not in txt.split('Importeret:')[1], 'Subscriptions kaldes ikke "Service"')
        if x.get('subscriptions_synced'):
            check(txt.startswith(f"{x['subscriptions_synced']:,} subscriptions vises nu under Subscriptions · ".replace(',', '.')),
                  'Resten af kvitteringen er uændret ("N subscriptions vises nu under Subscriptions")')
        if 'unknown' in counts:
            check(f"Ukendt kategori {counts['unknown']}" in txt, 'Ukendte linjer hedder "Ukendt kategori" (ikke "Ukendt")')

    print('7) Ny fil under importen (review AFL-356, Codex P2): kvitteringen kommer stadig, uden JavaScript-fejl:')
    # Importen når serveren og gennemføres, men svaret holdes tilbage, mens brugeren vælger en ny fil. Den nye fil nulstiller
    # forhåndsvisningen (annulleringen afvises, fordi den gamle er importeret). Den nye forhåndsvisning holdes også tilbage, så
    # dens statustekst ikke dækker kvitteringen.
    held, held_prev = [], []
    pg.set_input_files('#ccwrFile', 'testdata/synth_ccwr_subscriptions.xlsx'); pg.wait_for_selector('#ccwrConfirm', timeout=30000)
    pg.route('**/api/ccwr/confirm', lambda r: held.append((r, r.fetch())))
    pg.click('#ccwrConfirm')
    for _ in range(100):
        if held:
            break
        pg.wait_for_timeout(100)
    check(len(held) == 1 and held[0][1].status == 200, 'Importen er gennemført på serveren, men svaret er holdt tilbage')
    pg.route('**/api/ccwr/preview', lambda r: held_prev.append(r))
    pg.set_input_files('#ccwrFile', 'testdata/synth_ccwr_licenses.xlsx')
    for _ in range(100):
        if held_prev:
            break
        pg.wait_for_timeout(100)
    check(len(held_prev) == 1, 'Den nye fil er sendt til forhåndsvisning (forhåndsvisningen fra før er nulstillet)')
    n_err = len(errs)
    held[0][0].fulfill(response=held[0][1])
    try:
        pg.wait_for_function("document.getElementById('ccwrStatus').textContent.includes('Importeret')", timeout=15000)
    except Exception:
        pass
    txt = pg.inner_text('#ccwrStatus')
    check(len(errs) == n_err, f'Ingen JavaScript-fejl, når svaret kommer ({errs[n_err:][:2]})')
    check('Importeret: Subscriptions 40' in txt, f'Kvitteringen vises med Datakilders navn ({txt!r})')
    for r in held_prev:
        r.abort()
    pg.unroute('**/api/ccwr/preview'); pg.unroute('**/api/ccwr/confirm')
    pg.wait_for_timeout(500)

    print('8) Datakilder bruger de samme navne:')
    pg.wait_for_timeout(800)
    src = pg.inner_text('#settingsPanel')
    for k in ('service', 'license', 'subscription'):   # Datakilder viser kun de tre kategorier med eksport fra Cisco
        check('CCW-R · ' + K1[k] in src, f'Datakilder: "CCW-R · {K1[k]}"')
    check(not errs, f'Ingen JavaScript-fejl ({errs[:3]})')
    br.close()

print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
