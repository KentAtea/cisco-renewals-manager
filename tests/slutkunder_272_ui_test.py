"""#272 (ejerens beslutning 06-11-2026): slutkundevalget ved import af en CCW-R-tilbudsfil – server og brugerflade.
* /api/preview-import sender antal linjer pr. slutkunde og den fælles koncern (GU);
* /api/import: koncernvalget (X-End-Customer-Group) giver alle linjer med hver sin slutkunde; én slutkunde giver kun dens
  linjer; en forkert koncern, en fil med flere GU'er og et valg af både navn og koncern afvises (400); uden valg som før;
* siden: "Alle slutkunder i koncernen <GU> (N linjer)" øverst og antal ved hvert navn; valget udfylder kundefeltet med
  GU-navnet og Price Protection med den tidligste dato; Opret tilbud henter alle linjer; kvitteringen nævner koncernen;
* en fil med flere GU'er: intet koncernvalg, og ét navn giver kun dets linjer (som før);
* en ny fil nulstiller valget.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE …, TESTKONCERN …, Anna = administrator). Kør fra repo-roden: python tests/slutkunder_272_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import json, os, sys, urllib.parse
sys.path.insert(0, os.path.abspath('tests'))
from playwright.sync_api import sync_playwright
from ccwr_quote_272 import ccwr, A, B_, C, G, SAME   # samme opdigtede filer som kernetesten

B = 'http://127.0.0.1:8765'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
def imp(raw, name='', group=''):
    return crm_login.call('POST', '/api/import', body=raw, headers={'Content-Type': 'application/octet-stream',
                          'X-End-Customer': urllib.parse.quote(name), 'X-End-Customer-Group': urllib.parse.quote(group)})

os.makedirs('tdb', exist_ok=True)
F_SAME, F_DIFF = os.path.abspath('tdb/slutkunder_272_same.xlsx'), os.path.abspath('tdb/slutkunder_272_diff.xlsx')
RAW_SAME = ccwr(SAME)
RAW_DIFF = ccwr([(A, '700001', G, 1, '05-Mar-2030'), (B_, '700009', 'TESTKONCERN ANDEN A/S', 1, '05-Mar-2030'),
                 (B_, '700009', 'TESTKONCERN ANDEN A/S', 1, '05-Mar-2030')])
open(F_SAME, 'wb').write(RAW_SAME); open(F_DIFF, 'wb').write(RAW_DIFF)
# AFL-273-2: topfelt senere end en linje (P1) og et navn kun på en linje med antal 0 (P2)
F_TOP = os.path.abspath('tdb/slutkunder_272_top.xlsx')
RAW_TOP = ccwr(SAME + [('TESTKUNDE NUL', '700001', G, 0, '')], pp_top='10-Mar-2030')
open(F_TOP, 'wb').write(RAW_TOP)

print('1) Serveren:')
st, pv = crm_login.call('POST', '/api/preview-import', body=RAW_SAME, headers={'Content-Type': 'application/octet-stream'})
check(st == 200 and pv.get('customer_counts') == {A: 2, B_: 2, C: 1} and (pv.get('customer_group') or {}).get('key') == 'id:700001',
      f'Forhåndsvisning: antal pr. slutkunde og fælles koncern ({st}, {pv.get("customer_counts")}, {pv.get("customer_group")})')
st, x = imp(RAW_SAME, group='id:700001')
check(st == 200 and len(x.get('lines', [])) == 5 and x.get('end_customer_scope') == 'group' and x.get('end_customer') == G
      and x.get('end_customer_count') == 3 and sorted({l['end_customer'] for l in x['lines']}) == sorted([A, B_, C]),
      f'Koncernvalget: alle 5 linjer med hver sin slutkunde ({st}, {x.get("end_customer")}, {len(x.get("lines", []))})')
check((x.get('list_price') or {}).get('lines') == 5, 'Listepris-oplysningen tæller de linjer, der kommer med')
st, x = imp(RAW_SAME, name=B_)
check(st == 200 and len(x.get('lines', [])) == 2 and x.get('end_customer') == B_ and 'end_customer_scope' not in x,
      f'Én slutkunde: kun dens 2 linjer ({st}, {len(x.get("lines", []))})')
for args, label in (((RAW_SAME, '', 'id:700002'), 'forkert koncern'), ((RAW_DIFF, '', 'id:700001'), 'fil med flere GU\'er'),
                    ((RAW_SAME, A, 'id:700001'), 'både navn og koncern'), ((RAW_SAME, '', ''), 'intet valg ved flere slutkunder')):
    st, x = imp(*args)
    check(st == 400 and x.get('error'), f'Afvises: {label} ({st}, {x.get("error")})')
st, pd = crm_login.call('POST', '/api/preview-import', body=RAW_DIFF, headers={'Content-Type': 'application/octet-stream'})
check(st == 200 and pd.get('customer_group') is None and pd.get('customer_counts') == {A: 1, B_: 2}, 'Fil med flere GU\'er: intet koncernvalg, men antal')

print('2) Brugerfladen:')
PICK = 'select[aria-label="Vælg slutkunde fra Cisco-filen"]'
with sync_playwright() as p:
    br = p.chromium.launch()
    ctx = crm_login.browser_context(br, viewport={'width': 1400, 'height': 1000})
    ctx.add_init_script("try{localStorage.setItem('crm_me','Anna')}catch(e){}")
    pg = ctx.new_page(); errs = []
    # Fast, opdigtet ECB-kurs: testen skal gå samme vej med og uden internet (kørsel 42226417491 fejlede kun,
    # fordi GitHub kunne hente den rigtige kurs og testen derfor sprang den manuelle kurs over).
    pg.route('**/api/fx/latest', lambda r: r.fulfill(status=200, content_type='application/json',
             body=json.dumps({'usd_dkk': '6.9', 'date': '2026-11-06', 'source': 'ECB', 'rates': {'DKK': '6.9'}})))
    pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.on('dialog', lambda dl: dl.accept())
    pg.goto(B + '/'); pg.wait_for_timeout(1200)
    crm_login.nav(pg, '#createPanel', 'renewal'); pg.wait_for_timeout(500)
    pg.set_input_files('#file', F_SAME); pg.wait_for_selector(PICK, timeout=15000)
    opts = pg.eval_on_selector_all(PICK + ' option', 'o=>o.map(e=>[e.value,e.textContent])')
    check(opts[0] == ['', 'Vælg slutkunde…'] and opts[1] == ['gu:id:700001', f'Alle slutkunder i koncernen {G} (5 linjer)'],
          f'Koncernvalget står øverst med antal linjer ({opts[:2]})')
    check(opts[2:] == [['ec:' + A, f'{A} (2 linjer)'], ['ec:' + B_, f'{B_} (2 linjer)'], ['ec:' + C, f'{C} (1 linje)']],
          f'Antal ved hvert navn ({opts[2:]})')
    check('eller vælg alle slutkunder i koncernen' in pg.inner_text('#customerMatchNotice'), 'Teksten nævner koncernvalget')
    check(pg.is_disabled('#createQuote'), 'Opret tilbud kræver stadig et valg')
    pg.select_option(PICK, 'gu:id:700001'); pg.wait_for_timeout(300)
    check(pg.input_value('#name') == G and pg.input_value('#price_protection') == '2030-01-20',
          f'Kundefeltet = GU-navnet, Price Protection = tidligste ({pg.input_value("#name")}, {pg.input_value("#price_protection")})')
    check('Alle slutkunder i koncernen valgt' in pg.inner_text('#customerMatchNotice'), 'Bekræftelse: alle slutkunder i koncernen valgt')
    pg.fill('#draft', 'KL-27201')
    owner = pg.evaluate("[...document.querySelectorAll('#owner option')].map(o=>o.value).find(v=>v)")
    pg.select_option('#owner', owner)   # som en bruger: udløser input + change, så knappen opdateres
    pg.wait_for_function("()=>!!document.getElementById('fx').value", timeout=10000)
    pg.wait_for_timeout(300)
    check(pg.evaluate('validateOffer()') == [] and not pg.is_disabled('#createQuote'), f'Tilbuddet kan oprettes ({pg.evaluate("validateOffer()")})')
    pg.click('#createQuote', timeout=10000)
    pg.wait_for_function("()=>/servicelinjer importeret/.test(document.getElementById('importMessage').textContent)", timeout=20000)
    msg = pg.inner_text('#importMessage')
    check(f'5 servicelinjer importeret for alle 3 slutkunder i koncernen {G}' in msg, f'Kvitteringen ({msg[:120]})')
    src = pg.evaluate('source.map(x=>x.end_customer)')
    check(len(src) == 5 and sorted(set(src)) == sorted([A, B_, C]), f'Tilbuddet har alle linjer med hver sin slutkunde ({src})')
    # AFL-273-2: topfelt 10.03.2030 og en linje 20.01.2030 – koncernvalget foreslår den tidligste; enkeltkunde som før.
    # Et navn kun på en linje med antal 0 står ikke i valglisten.
    pg.evaluate('newQuote()'); pg.wait_for_timeout(500)
    pg.set_input_files('#file', F_TOP); pg.wait_for_selector(PICK, timeout=15000)
    vals = pg.eval_on_selector_all(PICK + ' option', 'o=>o.map(e=>e.value)')
    check(vals == ['', 'gu:id:700001', 'ec:' + A, 'ec:' + B_, 'ec:' + C], f'Kun navne med importerbare linjer i valglisten ({vals})')
    pg.select_option(PICK, 'gu:id:700001'); pg.wait_for_timeout(300)
    check(pg.input_value('#price_protection') == '2030-01-20',
          f'Koncernvalget med topfelt: tidligste dato ({pg.input_value("#price_protection")})')
    pg.select_option(PICK, 'ec:' + A); pg.wait_for_timeout(300)
    check(pg.input_value('#price_protection') == '2030-03-05', f'Enkeltkunde: dato som før ({pg.input_value("#price_protection")})')
    # Ny fil: valget nulstilles; flere GU'er = intet koncernvalg, ét navn = kun dets linjer
    pg.evaluate('newQuote()'); pg.wait_for_timeout(500)
    check(pg.evaluate('chosenEndGroup') == '', 'Nyt tilbud nulstiller koncernvalget')
    pg.set_input_files('#file', F_DIFF); pg.wait_for_selector(PICK, timeout=15000)
    opts = pg.eval_on_selector_all(PICK + ' option', 'o=>o.map(e=>e.textContent)')
    check(opts == ['Vælg slutkunde…', f'{A} (1 linje)', f'{B_} (2 linjer)'], f'Flere GU\'er: intet koncernvalg ({opts})')
    check('eller vælg alle' not in pg.inner_text('#customerMatchNotice'), 'Teksten nævner ikke koncernvalget')
    pg.select_option(PICK, 'ec:' + B_); pg.wait_for_timeout(200)
    check(pg.input_value('#name') == B_ and pg.evaluate('chosenEndGroup') == '' and pg.evaluate('chosenEndCustomer') == B_, 'Ét navn vælges som før')
    pg.fill('#draft', 'KL-27202')
    pg.select_option('#owner', owner)
    pg.wait_for_function("()=>!!document.getElementById('fx').value", timeout=10000)
    pg.wait_for_timeout(300)
    check(pg.evaluate('validateOffer()') == [] and not pg.is_disabled('#createQuote'), 'Opret tilbud kan klikkes (anden fil)')
    pg.click('#createQuote', timeout=10000)
    pg.wait_for_function("()=>/servicelinjer importeret/.test(document.getElementById('importMessage').textContent)", timeout=20000)
    check(pg.evaluate('source.length') == 2 and f'2 servicelinjer importeret for {B_}' in pg.inner_text('#importMessage'),
          f'Kun den valgte slutkundes linjer ({pg.inner_text("#importMessage")[:100]})')
    pg.screenshot(path='shots/slutkunder_272.png', full_page=False) if os.path.isdir('shots') else None
    check(not errs, f'Ingen fejl i siden ({errs[:2]})')
    br.close()

print('\nALLE OK' if not fails else f'\n{len(fails)} FEJL')
sys.exit(1 if fails else 0)
