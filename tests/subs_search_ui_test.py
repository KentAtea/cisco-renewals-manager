"""#82 (v1.35.2): Søgning i Subscriptions-overblikket i brugerfladen finder subscriptions i alle tidsvinduer og mærker dem,
der ligger uden for standardvinduet. Kræver en kørende server med TOM database (python app.py).
Kun opdigtede data. Kør fra repo-roden: python tests/subs_search_ui_test.py"""
import os, sys, io, re, json, datetime, urllib.request
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
from playwright.sync_api import sync_playwright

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
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for n, (sid, cust, days) in enumerate([('SubB0000001', 'TESTKUNDE BRAVO A/S', 120), ('SubD0000001', 'TESTKUNDE DELTA A/S', 900),
                                       ('SubE0000001', 'TESTKUNDE ECHO A/S', None)]):
    r = {'Product /Offer Name': 'E3-N-AIR', 'Subscription ID/Contract Number': sid, 'Status': 'ACTIVE', 'Renewal Date': d(days), 'End Date': d(days),
         'End Customer ID': str(910000 + n), 'End Customer Name': cust, 'Item Type': 'Software', 'Major/Minor': 'Major', 'Quantity': '1', 'Currency': 'USD'}
    ws.write_row(5 + n, 0, [r.get(h, '') for h in HDR])
wb.close()
p = post('/api/ccwr/preview', b.getvalue(), {'X-Filename': 'subs.xlsx'}, raw=True)
post('/api/ccwr/confirm', {'token': p['token'], 'force_category': 'subscription'})
SH = [c.value for c in openpyxl.load_workbook('testdata/synth_internt_subscriptions.xlsx').worksheets[0][1]]
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Subscription Details-Header'); ws.write_row(0, 0, SH)
v = [''] * len(SH); v[0], v[1], v[2], v[3], v[4], v[5], v[12], v[13], v[17] = 'TESTKUNDE ALFA A/S', 'E3-N-AIR', 'SubA0000001', 'Anna', 'I gang', 'Kun i arket', 'SubA0000001', 'ACTIVE', d(90, '%d %b %Y')
ws.write_row(1, 0, v); wb.close()
post('/api/subscriptions/import', b.getvalue(), {'X-Filename': 'ark.xlsx'}, raw=True)

with sync_playwright() as pw:
    br = pw.chromium.launch(); pg = br.new_page(viewport={'width': 1500, 'height': 900})
    pg.goto(B + '/'); pg.evaluate("localStorage.setItem('crm_show_collection_modules','1')"); pg.reload(); pg.wait_for_timeout(800)
    pg.click('a.nav-item[href="#subPanel"]'); pg.wait_for_timeout(1200)
    rows = lambda: pg.inner_text('#subRows')
    check('SubA0000001' in rows() and 'SubB0000001' in rows() and 'SubD0000001' not in rows(), 'Uden søgning: standardvinduet (A og B, ikke D)')
    check('søgningen gælder' not in pg.inner_text('#subCount'), 'Uden søgning: ingen tekst om alle tidsvinduer')
    for q, sid, tag in [('DELTA', 'SubD0000001', 'Senere end 12 mdr.'), ('SubE0000001', 'SubE0000001', 'Uden dato')]:
        pg.fill('#subSearch', q); pg.wait_for_timeout(900)
        check(sid in rows(), f'Søg "{q}" finder {sid} i brugerfladen')
        check(pg.locator('#subRows .sub-win-tag').count() == 1 and tag in pg.inner_text('#subRows .sub-win-tag'), f'Mærket "{tag}" vises')
        check('søgningen gælder alle tidsvinduer' in pg.inner_text('#subCount'), 'Tælleren siger, at søgningen gælder alle tidsvinduer')
        check(pg.get_attribute('#subWindow [aria-pressed=true]', 'data-win') == 'all', 'Knappen "Alle" er markeret, så tallet passer til tabellen')
        check(pg.inner_text('#subStats').count('1') >= 1 and 'Ingen subscriptions' not in rows(), 'Statuskort og tabel viser trafferen')
    pg.fill('#subSearch', 'DELTA'); pg.wait_for_timeout(900)
    os.makedirs('shots', exist_ok=True); pg.locator('#subRows tr').first.scroll_into_view_if_needed(); pg.screenshot(path='shots/subs_search_82.png')
    pg.fill('#subSearch', 'BRAVO'); pg.wait_for_timeout(900)
    check('SubB0000001' in rows() and pg.locator('#subRows .sub-win-tag').count() == 0, 'Træffer i tidsvinduet: intet mærke')
    pg.fill('#subSearch', 'DELTA'); pg.wait_for_timeout(600)
    pg.click('#subWindow [data-win="fyrr"]'); pg.wait_for_timeout(900)
    check('SubD0000001' not in rows() and 'søgningen gælder' not in pg.inner_text('#subCount'), 'Bevidst valgt vindue "Næste 12 mdr." respekteres')
    check(pg.get_attribute('#subWindow [aria-pressed=true]', 'data-win') == 'fyrr', 'Det valgte vindue forbliver markeret')
    pg.click('#subWindow [data-win="counts"]'); pg.fill('#subSearch', ''); pg.wait_for_timeout(900)
    check('SubD0000001' not in rows() and 'SubA0000001' in rows(), 'Tom søgning: tilbage til standardvinduet')
    br.close()
print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
