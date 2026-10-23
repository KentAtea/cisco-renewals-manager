"""#82 (v1.35.2): Søgning i Subscriptions-overblikket i brugerfladen finder subscriptions i alle tidsvinduer og mærker dem,
der ligger uden for standardvinduet. Tal og statuskort følger søgningen (præcise tal pr. kort).
Kræver en kørende server med TOM database (python app.py). Rækkefølge: python tests/subs_search_ui_test.py [cisco|ark]
(standard: cisco = Cisco-eksport før teamets ark; ark = teamets ark først). Kør hver rækkefølge mod sin egen tomme database.
Kun opdigtede data."""
import os, sys, io, re, json, datetime, urllib.request
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
from playwright.sync_api import sync_playwright

ORDER = (sys.argv[1] if len(sys.argv) > 1 else 'cisco').lower()
if ORDER not in ('cisco', 'ark'): sys.exit('Brug: python tests/subs_search_ui_test.py [cisco|ark]')
B = 'http://127.0.0.1:8765'
op = urllib.request.build_opener(urllib.request.ProxyHandler({}))
tok = re.search(r"'X-CRM-Token',\s*'([^']+)'|const T='([^']+)'", op.open(B + '/').read().decode())
op.addheaders = [('X-CRM-Token', [g for g in tok.groups() if g][0])]
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg); fails.append(msg) if not ok else None
def post(path, data, h=None, raw=False):
    r = urllib.request.Request(B + path, data=data if raw else json.dumps(data).encode(), headers=h or {}, method='POST')
    with op.open(r, timeout=300) as x: return json.loads(x.read())
get = lambda p: json.loads(op.open(B + p).read())

if get('/api/subscriptions?window=all&show_inactive=1&show_declined=1')['total']:
    sys.exit('Testen kræver en tom database (start serveren i en mappe uden renewals.db).')

T = datetime.date.today()
def d(days, fmt='%d-%b-%Y'): return (T + datetime.timedelta(days=days)).strftime(fmt) if days is not None else ''
# Samme opdigtede data som tests/subs_search_test.py
CISCO = [('SubB0000001', 'TESTKUNDE BRAVO A/S', 120, 'ACTIVE'), ('SubC0000001', 'TESTKUNDE CHARLIE A/S', 200, 'ACTIVE'),
         ('SubD0000001', 'TESTKUNDE DELTA A/S', 900, 'ACTIVE'), ('SubE0000001', 'TESTKUNDE ECHO A/S', None, 'ACTIVE'),
         ('SubF0000001', 'TESTKUNDE FOXTROT A/S', -60, 'EXPIRED'), ('SubG0000001', 'TESTKUNDE GOLF A/S', -800, 'ACTIVE'),
         ('SubH0000001', 'TESTKUNDE HOTEL A/S', 900, 'ACTIVE'), ('SubI0000001', 'TESTKUNDE INDIA A/S', 400, 'CANCELLED')]
SHEET = [('SubA0000001', 'TESTKUNDE ALFA A/S', 'Anna', 'I gang', 'Kun i arket', 90),
         ('SubC0000001', 'TESTKUNDE CHARLIE A/S', 'Bo', 'Booket', 'I begge', 200),
         ('SubH0000001', 'TESTKUNDE HOTEL A/S', 'Carl', 'Fravalgt', 'Kunden har fravalgt', 900)]
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
SH = [c.value for c in openpyxl.load_workbook('testdata/synth_internt_subscriptions.xlsx').worksheets[0][1]]
def import_cisco():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for n, (sid, cust, days, st) in enumerate(CISCO):
        r = {'Product /Offer Name': 'E3-N-AIR', 'Subscription ID/Contract Number': sid, 'Status': st, 'Renewal Date': d(days), 'End Date': d(days),
             'End Customer ID': str(910000 + n), 'End Customer Name': cust, 'Item Type': 'Software', 'Major/Minor': 'Major', 'Quantity': '1', 'Currency': 'USD'}
        ws.write_row(5 + n, 0, [r.get(h, '') for h in HDR])
    wb.close()
    p = post('/api/ccwr/preview', b.getvalue(), {'X-Filename': 'subs.xlsx'}, raw=True)
    post('/api/ccwr/confirm', {'token': p['token'], 'force_category': 'subscription'})
def import_sheet():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Subscription Details-Header'); ws.write_row(0, 0, SH)
    for n, (sid, cust, agent, st, note, days) in enumerate(SHEET):
        v = [''] * len(SH); v[0], v[1], v[2], v[3], v[4], v[5], v[12], v[13], v[17] = cust, 'E3-N-AIR', sid, agent, st, note, sid, 'ACTIVE', d(days, '%d %b %Y')
        ws.write_row(1 + n, 0, v)
    wb.close()
    post('/api/subscriptions/import', b.getvalue(), {'X-Filename': 'ark.xlsx'}, raw=True)
print(f'Rækkefølge: {"Cisco-eksport, derefter teamets ark" if ORDER == "cisco" else "teamets ark, derefter Cisco-eksport"}')
if ORDER == 'cisco': import_cisco(); import_sheet()
else: import_sheet(); import_cisco()

with sync_playwright() as pw:
    br = pw.chromium.launch(); pg = br.new_page(viewport={'width': 1500, 'height': 900})
    errors = []; pg.on('pageerror', lambda e: errors.append(str(e)))
    pg.goto(B + '/'); pg.evaluate("localStorage.setItem('crm_show_collection_modules','1')"); pg.reload(); pg.wait_for_timeout(800)
    pg.click('a.nav-item[href="#subPanel"]'); pg.wait_for_timeout(1200)
    rows = lambda: pg.inner_text('#subRows')
    def cards():
        return {k: int(pg.inner_text(f'#subStats [data-card="{k}"] b')) for k in ('total', 'booked', 'in_progress', 'declined', 'unhandled', 'cancelled', 'expired', 'focus')}
    def win(k): return int(pg.inner_text(f'#subWindow [data-win="{k}"] b'))
    def search(q): pg.fill('#subSearch', q); pg.wait_for_timeout(900)

    print('Uden søgning:')
    check(all(s in rows() for s in ('SubA0000001', 'SubB0000001', 'SubC0000001')) and not any(s in rows() for s in ('SubD0000001', 'SubG0000001')), 'Standardvinduet: A, B og C – ikke D og G')
    check(cards() == {'total': 3, 'booked': 1, 'in_progress': 1, 'declined': 0, 'unhandled': 1, 'cancelled': 0, 'expired': 0, 'focus': 0}, f'Kort: {cards()}')
    check('søgningen gælder' not in pg.inner_text('#subCount') and pg.get_attribute('#subWindow [aria-pressed=true]', 'data-win') == 'counts', 'Ingen tekst om alle tidsvinduer; "I tidsvinduet" er markeret')

    print('Søgning efter enkelte poster uden for tidsvinduet:')
    for q, sid, tag, want in [('DELTA', 'SubD0000001', 'Senere end 12 mdr.', {'total': 1, 'unhandled': 1, 'focus': 0}),
                              ('SubE0000001', 'SubE0000001', 'Uden dato', {'total': 1, 'unhandled': 1, 'focus': 0}),
                              ('GOLF', 'SubG0000001', 'Historik', {'total': 1, 'unhandled': 1, 'focus': 1}),
                              ('INDIA', 'SubI0000001', 'Senere end 12 mdr.', {'total': 1, 'cancelled': 1, 'focus': 0})]:
        search(q)
        c = cards(); exp = {k: 0 for k in c}; exp.update(want)
        check(sid in rows() and 'Ingen subscriptions' not in rows(), f'Søg "{q}" finder {sid}')
        check(pg.locator('#subRows .sub-win-tag').count() == 1 and tag in pg.inner_text('#subRows .sub-win-tag'), f'Mærket "{tag}" vises')
        check(c == exp, f'Kort for "{q}": {c}')
        check('søgningen gælder alle tidsvinduer' in pg.inner_text('#subCount') and pg.get_attribute('#subWindow [aria-pressed=true]', 'data-win') == 'all',
              'Tælleren nævner alle tidsvinduer, og "Alle" er markeret')
    os.makedirs('shots', exist_ok=True); pg.locator('#subRows tr').first.scroll_into_view_if_needed(); pg.screenshot(path=f'shots/subs_search_82_{ORDER}.png')

    print('Bred søgning ("TESTKUNDE"):')
    search('TESTKUNDE')
    check(cards() == {'total': 9, 'booked': 1, 'in_progress': 1, 'declined': 1, 'unhandled': 4, 'cancelled': 1, 'expired': 1, 'focus': 1}, f'Kort: {cards()}')
    check((win('counts'), win('fyrr'), win('later'), win('history'), win('nodate'), win('pyrr_done'), win('all')) == (3, 3, 3, 1, 1, 1, 9),
          'Tidsvinduer: I tidsvinduet 3 · Næste 12 mdr. 3 · Senere 3 · Historik 1 · Uden dato 1 · Udløbet booket/fravalgt 1 · Alle 9')
    check(pg.inner_text('#subCount').startswith('8 subscriptions') and 'SubH0000001' not in rows(), 'Tabellen: 8 rækker – Fravalgt (H) skjult uden "Vis fravalgte"')
    check(pg.locator('#subRows .sub-win-tag').count() == 5, f'5 rækker uden for tidsvinduet har mærke ({pg.locator("#subRows .sub-win-tag").count()})')
    pg.check('#subShowDeclined'); pg.wait_for_timeout(900)
    check(pg.inner_text('#subCount').startswith('9 subscriptions') and 'SubH0000001' in rows(), 'Med "Vis fravalgte": 9 rækker inkl. H')
    pg.uncheck('#subShowDeclined'); pg.wait_for_timeout(600)
    pg.click('#subFocusCard'); pg.wait_for_timeout(900)
    check('SubG0000001' in rows() and pg.inner_text('#subCount').startswith('1 subscriptions'), 'Fokus under søgning viser kun G (historisk ACTIVE, ikke booket)')
    pg.click('#subFocusCard'); pg.wait_for_timeout(600)

    print('Bevidst valgt vindue og tom søgning:')
    search('BRAVO')
    check('SubB0000001' in rows() and pg.locator('#subRows .sub-win-tag').count() == 0, 'Træffer i tidsvinduet: intet mærke')
    search('DELTA'); pg.click('#subWindow [data-win="fyrr"]'); pg.wait_for_timeout(900)
    check('SubD0000001' not in rows() and 'søgningen gælder' not in pg.inner_text('#subCount') and cards()['total'] == 0, 'Vindue "Næste 12 mdr." respekteres (0 i kortet)')
    check(pg.get_attribute('#subWindow [aria-pressed=true]', 'data-win') == 'fyrr', 'Det valgte vindue forbliver markeret')
    pg.click('#subWindow [data-win="counts"]'); search('')
    check('SubD0000001' not in rows() and 'SubA0000001' in rows() and cards()['total'] == 3, 'Tom søgning: tilbage til standardvinduet (3)')
    check(not errors, f'Ingen JavaScript-fejl ({errors[:2]})')
    br.close()
print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
