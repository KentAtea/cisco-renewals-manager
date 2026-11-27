"""#347 (v1.65.0, del 1 · PR A – serveren): Ciscos listepriser (GPL). Uden server, isoleret testdatabase, kun opdigtede data
(TEST-…-SKU'er, TESTKUNDE … A/S). Facit er skrevet i hånden – det regnes ikke med de funktioner, der testes.

Eksemplerne fra #347 (issuecomment-7202219129) og designspec'en (issuecomment-7202354322):
  K2  tom/forkert fil (Service til produkt, prisstigningsfil, anden fil, manglende kolonner, ingen varer) · to faner med en
      grupperingsrække · "$.95" og "$0.95" = samme pris (dublet) · "$12.345" uden afrunding · TEST-X $8 og $9 = konflikt · "abc" =
      ulæselig · felterne efter gem · Annullér/Bekræft og historik · dækning · alder 30/31 dage og uden Ciscos dato
  K4  TEST-S1 0,95 × 3 = 2,85 (kontrakt på 36 mdr. ændrer intet, PMC-beløbet uændret) · licens = ingen celle · minor med egen SKU ·
      minor uden SKU = ingen celle · ingen SKU / ukendt / konflikt / antal 0, tomt og "abc" · ingen prisliste
  K6  TEST-S1 14 USD på 2 linjer · TEST-S9 mangler (1 linje) · TEST-S8 kun i filen og TEST-L1 kun på en licens udelades ·
      uden liste = ingen fil · nul servicelinjer = overskrifter og nul rækker
  K7  ruterne kun for administrator og spærret under "Se som …" · listeprisen kun med Se på Fornyelsesoverblik · aldrig i
      kundeportalen, Fornyelsesoverblikkets/Cisco Services Excel-eksport, KAM-pakken, kundetilbud eller Navision
  Ejerens valg 26-11-2026: kun SKU'er i brug gemmes; en SKU, der kommer til senere, får årsagen "indlæs prislisten igen".
Stor fil (mindst 150 MB, måler tid og hukommelse): python tests/gpl_347_test.py stor
Kør fra repo-roden: python tests/gpl_347_test.py
"""
import os, sys, io, json, sqlite3, datetime, decimal, subprocess, tempfile, time
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('tests'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, activity, gpl, hwcalc
import gpl_files as G
import hwcalc_291_data as HW

os.makedirs('tdb', exist_ok=True)
DB = os.path.abspath('tdb/gpl_347.db')
TMP = tempfile.mkdtemp(prefix='gpl347_')
fails = []
Dec = decimal.Decimal


def check(ok, msg):
    print(('  OK   ' if ok else '  FEJL ') + msg, flush=True)
    if not ok:
        fails.append(msg)


def f(name, sheets, **kw):
    return G.write(os.path.join(TMP, name), sheets, **kw)


def refused(path, part, name='prisliste.xlsx'):
    try:
        gpl.preview(DB, path, name)
    except ValueError as e:
        return part in str(e), str(e)
    return False, 'ingen fejl'


T = datetime.date.today()
D = datetime.timedelta
FD = lambda d: d.strftime('%d-%b-%Y')
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]

for s in ('', '-wal', '-shm', '-journal'):
    if os.path.exists(DB + s):
        os.remove(DB + s)
app.DB = Path(DB)
app.init()
activity.set_context('Anna', 'testprofil')

print('1  Felter: pris, dato og SKU')
for v, want in (('$15376.8', ('ok', '15376.8')), ('$.95', ('ok', '0.95')), ('$0.95', ('ok', '0.95')), ('$12.345', ('ok', '12.345')),
                ('$1,234.50', ('ok', '1234.5')), ('12', ('ok', '12')), ('$0', ('ok', '0')), (' $ 7.10 ', ('ok', '7.1')), ('USD 3', ('ok', '3')),
                ('', ('empty', None)), ('N/A', ('empty', None)), ('-', ('empty', None)), ('$', ('empty', None)),
                ('abc', ('bad', None)), ('$-5', ('bad', None)), ('1e3', ('bad', None)), ('1,2', ('bad', None))):
    check(gpl.parse_price(v) == want, f'parse_price({v!r}) = {want} ({gpl.parse_price(v)})')
check(Dec(gpl.parse_price('$.95')[1]) * 3 == Dec('2.85'), 'Ingen afrunding: 0,95 × 3 = 2,85 præcist')
for v, want in (('Global Price List - EMEA - Effective : 20-NOV-2026', '2026-11-20'), ('Global Price List - EMEA - Effective : 2026-11-20', '2026-11-20'),
                ('Global Price List - EMEA - Effective : November 20, 2026', '2026-11-20'), ('Global Price List - EMEA', ''),
                ('Global Price List - EMEA - Effective : 05/06/2026', ''), ('Global Price List - EMEA - Effective : 11/20/2026', '2026-11-20')):
    check(gpl.title_date(v) == want, f'Ciscos dato fra titlen {v[-22:]!r} = {want!r} ({gpl.title_date(v)!r})')
check(gpl.norm_sku(' con-snt-c 9300 ') == 'CON-SNT-C9300', 'SKU uden mellemrum og med store bogstaver')

print('2  Afviste filer – intet gemmes (designspec 2.4)')
ok, t = refused(f('stp.xlsx', [[('TEST-P1', 'Basis', 'TEST-S1', '800', '14')]], title='CISCO SERVICES & SUPPORT',
                  head=('Product SKU', 'Product Description', 'Service SKU', 'Global Price List - EMEA', 'Global Price List - EMEA')), 'Service til produkt')
check(ok, f'Service til produkt-filen genkendes ({t})')
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); wb.add_worksheet('Products').write_row(0, 0, ['Product SKU'])
ws = wb.add_worksheet('Services'); ws.write_row(0, 0, ['Published']); ws.write_row(1, 0, [' Service SKU', ' EMEA Current GPL', ' EMEA Future GPL ']); ws.write_row(2, 0, ['CON-A', 1, 2]); wb.close()
pc = os.path.join(TMP, 'pc.xlsx'); open(pc, 'wb').write(b.getvalue())
ok, t = refused(pc, 'varslede prisændringer')
check(ok, f'Prisstigningsfilen (#329) genkendes og henvises til kassen Cisco-prisstigning ({t})')
ok, t = refused(f('other.xlsx', [[('A', 'B')]], title='Noget andet', head=('Navn', 'Adresse')), 'ligner ikke Ciscos prisliste')
check(ok, f'Anden fil: forklaring med titel og overskrifter ({t})')
ok, t = refused(f('miss.xlsx', [[G.item('TEST-S1', '$1')[:4]]], head=('Product', 'Product Description', 'Service Category', 'Price in USD')),
                'Disse kolonner mangler i række 2: Service Program, Orderability, End Of Sale Date')
check(ok, f'Manglende kolonner nævnes ved navn ({t})')
ok, t = refused(f('miss2.xlsx', [[('TEST-S1', 'x')]], head=('Product', 'Product Description', 'Service Category', 'Duration', 'Service Program')),
                'Price in USD')
check(ok, f'Mangler Price in USD: nævnes ({t})')
ok, t = refused(f('noitems.xlsx', [[G.group('FAMILIE UDEN VARER')]]), 'ingen varer med SKU')
check(ok, f'Kun titel, overskrifter og grupperingsrækker = "ingen varer" ({t})')
junk = os.path.join(TMP, 'junk.xlsx'); open(junk, 'wb').write(b'ikke en zip-fil')
ok, t = refused(junk, 'Filen kunne ikke læses')
check(ok, f'Ødelagt fil: "Filen kunne ikke læses" ({t})')
with sqlite3.connect(DB) as c:
    check(gpl.active(c) is None and c.execute('SELECT COUNT(*) FROM gpl_items').fetchone()[0] == 0, 'Intet er gemt efter afviste filer')

print('3  CCW-R-linjer (opdigtede)')
LINES = []
_n = [0]


def svc(cust, sku, qty='1', cat='service', mm='Major', parent='', product='C9300-48P', end=T + D(100), **kw):
    _n[0] += 1
    n = _n[0]
    d = {'Product /Offer Name': product, 'Subscription ID/Contract Number': '9347%04d' % n, 'Status': 'ACTIVE', 'End Date': FD(end),
         'Start Date': FD(end - D(364 * 3)), 'PAK/Serial Number': 'FGPL%04d' % n, 'Instance Number': str(3470000 + n), 'Service SKU': sku,
         'Service Level/Offer Type': 'SNT', 'End Customer ID': '8347%02d' % n, 'End Customer Name': cust, 'Item Type': 'CHASSIS',
         'Major/Minor': mm, 'Quantity': qty, 'Parent Instance Number': parent}
    d.update(kw)
    LINES.append(d)
    return d


K = lambda s: f'TESTKUNDE {s} 347 A/S'
a1 = svc(K('ALFA'), 'TEST-S1', '3')                               # 0,95 × 3 = 2,85
svc(K('BETA'), 'TEST-S1', '1')
m1 = svc(K('GAMMA'), 'TEST-S2', '1')                              # hovedlinje uden pris (ikke i listen)
svc(K('GAMMA'), 'TEST-M1', '2', mm='Minor', parent=m1['Instance Number'], product='C9300-NM')   # minor med egen SKU: 4 × 2 = 8
svc(K('DELTA'), '', '1')                                          # ingen Service SKU
svc(K('EPS'), 'TEST-X', '1')                                      # konflikt
svc(K('ZETA'), 'TEST-S1', '0')                                    # antal 0
svc(K('ETA'), 'TEST-S1', '')                                      # antal tomt
svc(K('THETA'), 'TEST-S1', 'abc')                                 # antal ulæseligt
svc(K('IOTA'), 'TEST-S10', '1')                                   # TEST-S10 findes ikke (kun TEST-S1)


def xlsx(rows, sheet='LineDetails'):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet(sheet)
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, r in enumerate(rows):
        ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
    wb.close()
    return b.getvalue()


UNC = {'Product /Offer Name': 'TEST-P1', 'Subscription ID/Contract Number': '', 'Status': 'NOT COVERED', 'End Date': '', 'PAK/Serial Number': 'FUNC0001',
       'Instance Number': '3479101', 'End Customer ID': '834798', 'End Customer Name': K('UDAEKKET'), 'Item Type': 'CHASSIS', 'Major/Minor': 'Major',
       'Quantity': '1'}
pv = ccwr_lines.preview(DB, xlsx(LINES + [UNC]), 'svc.xlsx')
ccwr_lines.confirm(DB, pv['token'], 'svc.xlsx', '', 'service')
LIC = [{'Product /Offer Name': 'TEST-L1', 'Subscription ID/Contract Number': '93479001', 'Status': 'ACTIVE', 'End Date': FD(T + D(200)),
        'Start Date': FD(T - D(165)), 'PAK/Serial Number': 'PAKGPL1', 'Instance Number': '3479001', 'Service SKU': '',
        'End Customer ID': '834799', 'End Customer Name': K('LICENS'), 'Item Type': 'LICENSE', 'Major/Minor': 'Major', 'Quantity': '2',
        'Product Sub Type': 'Perpetual'}]
pv = ccwr_lines.preview(DB, xlsx(LIC), 'lic.xlsx')
ccwr_lines.confirm(DB, pv['token'], 'lic.xlsx', '', 'license')
pmc.save_import(DB, 'pmc.xlsx', [{'row_number': 1, 'customer': K('ALFA'), 'product': 'C9300-48P', 'serial': a1['PAK/Serial Number'],
                                  'instance': a1['Instance Number'], 'service': 'SNT', 'expiry': (T + D(100)).strftime('%d-%m-%Y'), 'owner': 'Anna',
                                  'customer_status': '', 'comment': '', 'opportunity': '77', 'selection': 'Tilvalgt', 'offer': ''}], {}, {})
renewal.rebuild(DB, force=True)
with sqlite3.connect(DB) as c:
    cats = dict(c.execute("SELECT category,COUNT(*) FROM ccwr_lines WHERE in_latest=1 GROUP BY category").fetchall())
check(cats.get('service') == 10 and cats.get('license') == 1 and cats.get('uncovered') == 1, f'Opdigtede linjer indlæst ({cats})')


def rsearch(**kw):
    a = {'tab': 'all', 'view': 'all', 'limit': '1000', 'declined': 'show', '_gpl': True}
    a.update(kw)
    return renewal.search(DB, a)


try:
    gpl.export_data(DB); check(False, 'Udtræk uden prisliste afvises')
except LookupError as e:
    check(str(e) == 'Indlæs Ciscos prisliste først.', f'Udtræk uden aktiv prisliste: "{e}" – ingen fil')
before = rsearch()
check(all('gpl' not in r or r['gpl'].get('reason') == 'nolist' for r in before['rows']), 'Uden prisliste: kun "Ingen prisliste"')
by_inst = lambda res: {r.get('instance'): r for r in res['rows']}
check(by_inst(before)[a1['Instance Number']]['gpl'] == {'reason': 'nolist', 'text': 'Ingen prisliste'}, 'Servicelinje uden prisliste: "Ingen prisliste"')

print('4  Forhåndsvisning af liste A (PA\'s eksempel med to faner)')
FILE_A = f('A.xlsx', [[G.group('TESTFAMILIE 1'), G.item('TEST-S1', '$.95', descr='Testservice'), G.item('TEST-X', '$8'), G.item('TEST-Y', 'abc'),
                       G.item('TEST-M1', '$4'), G.item('TEST-E', '')],
                      [G.item('TEST-S1', '$0.95'), G.item('TEST-P1', '$12.345', descr='Testprodukt', program='TEST-PROG', orderability='BOTH', eos='30-JUN-2030'),
                       G.item('TEST-X', '$9'), G.item('CON-TEST-SW24', '$1200'), G.item('TEST-S8', '$1')]])
pa = gpl.preview(DB, FILE_A, 'A.xlsx')
cn = pa['counts']
check(cn['sheets'] == 2 and cn['groups'] == 1, f'2 faner læst, 1 grupperingsrække sprunget over ({cn})')
check(cn['skus'] == 6 and cn['dups'] == 1 and cn['conflicts'] == 1 and cn['priced'] == 5,
      'SKU\'er: TEST-S1 ("$.95" og "$0.95" = én, 1 dublet), TEST-X konflikt, TEST-M1, TEST-P1, CON-TEST-SW24, TEST-S8')
check(cn['invalid'] == 2 and cn['invalid_by'] == {'empty': 1, 'bad': 1, 'form': 0}, f'Ugyldige rækker: Tom pris 1 · Ulæselig pris 1 ({cn["invalid_by"]})')
check(cn['service_skus'] == 1, 'Service-SKU\'er (CON-) tælles for sig')
check([r['sku'] for r in pa['conflict_rows']] == ['TEST-X'] and pa['conflict_rows'][0]['prices'] == ['8', '9'] and 'række' in pa['conflict_rows'][0]['loc'],
      f'Konflikten vises med priserne i filen og fane/række ({pa["conflict_rows"]})')
check({(r['sku'], r['reason']) for r in pa['invalid_rows']} == {('TEST-Y', 'bad'), ('TEST-E', 'empty')}, 'De ugyldige rækker vises med årsag')
check(pa['cisco_date'] == '2026-11-20' and pa['active'] is None and pa['token'], 'Ciscos dato fra titlen; ingen aktiv liste endnu; kontrolnøgle')
cov = pa['coverage']
check((cov['lines'], cov['lines_priced']) == (10, 3) and (cov['skus'], cov['skus_priced']) == (5, 2),
      f'Dækning som om listen var gemt: 3 af 10 servicelinjer (ALFA, BETA og minor-linjen) og 2 af 5 SKU\'er (TEST-S1, TEST-M1) ({cov["lines_priced"]}/{cov["lines"]}, {cov["skus_priced"]}/{cov["skus"]})')
check(cov['products'] == {'skus': 1, 'skus_priced': 1, 'units': 1, 'units_priced': 1}, f'Udækkede enheder: 1 af 1 produkt-SKU (TEST-P1) ({cov["products"]})')
check(cov['missing_by'] == {'nosku': 1, 'unknown': 2, 'conflict': 1, 'qty': 3, 'later': 0}, f'Mangler pr. årsag ({cov["missing_by"]})')
with sqlite3.connect(DB) as c:
    check(c.execute('SELECT COUNT(*) FROM gpl_items').fetchone()[0] == 0 and gpl.active(c) is None, 'Forhåndsvisningen gemmer intet i programmets database')
check(all(r.get('gpl', {}).get('reason') in (None, 'nolist') for r in rsearch()['rows']), 'Linjerne bruger stadig ingen liste, før der er gemt')

print('5  Annullér og Gem')
r = gpl.cancel(pa['token'])
check(r['cancelled'] is True and not os.path.exists(gpl._stages.get(pa['token'], {}).get('path', '/x')), 'Annullér fjerner mellemlageret')
try:
    gpl.save(DB, pa['token'], 'Anna', activity); check(False, 'Annulleret forhåndsvisning kan ikke gemmes')
except gpl.Gone as e:
    check('findes ikke længere' in str(e), f'Annulleret forhåndsvisning kan ikke gemmes ({e})')
pa = gpl.preview(DB, FILE_A, 'A.xlsx')
sa = gpl.save(DB, pa['token'], 'Anna', activity)
check(sa['ok'] and sa['id'] == 1 and sa['active']['filename'] == 'A.xlsx' and sa['active']['cisco_date'] == '2026-11-20', 'Liste A er gemt og aktiv')
with sqlite3.connect(DB) as c:
    stored = {r[0]: r[1:] for r in c.execute('SELECT sku,removed,price,conflict FROM gpl_items')}
    p1 = gpl.item(c, 'TEST-P1', 1)
    ev = c.execute("SELECT action,entity_key,ref,details,actor FROM activity_log WHERE action='gpl_list_imported'").fetchall()
check(set(stored) == {'TEST-S1', 'TEST-S2', 'TEST-M1', 'TEST-X', 'TEST-S10', 'TEST-P1'},
      f'Ejerens valg: kun SKU\'er i brug er gemt (servicelinjer + udækkede enheder) – ikke TEST-S8, CON-TEST-SW24 eller licensen ({sorted(stored)})')
check(stored['TEST-S2'][0] == gpl.REMOVED_MISSING and stored['TEST-X'][1] is None and stored['TEST-X'][2] == 1 and stored['TEST-S1'][1] == '0.95',
      'TEST-S2 "stod ikke i filen", TEST-X konflikt uden pris, TEST-S1 0,95')
check(p1 == {'descr': 'Testprodukt', 'price': Dec('12.345'), 'conflict': False, 'program': 'TEST-PROG', 'orderability': 'BOTH', 'eos': '2030-06-30'},
      f'Felterne efter gem: SKU, beskrivelse, USD-pris uden afrunding, program, Orderability og End Of Sale Date ({p1})')
dt = json.loads(ev[0][3]) if ev else {}
check(len(ev) == 1 and ev[0][1] == 'gpl-1' and ev[0][2] == 'A.xlsx' and ev[0][4] == 'Anna' and '0.95' not in ev[0][3] and '12.345' not in ev[0][3]
      and dt.get('skus_i_brug') == 6, f'Én hændelse med antal og dato – ingen priser ({ev})')

print('6  Listepris på linjerne (K4)')
res = rsearch()
bi = by_inst(res)
g = lambda inst: bi[inst].get('gpl')
check(g(a1['Instance Number']) == {'total': '2.85', 'unit': '0.95', 'qty': '3'}, f'TEST-S1 0,95 × 3 = 2,85 USD ({g(a1["Instance Number"])})')
check(str(bi[a1['Instance Number']].get('value')) in ('77', '77.0'), f'PMC-beløbet bevares uændret (77) ved siden af ({bi[a1["Instance Number"]].get("value")})')
mi = [r for r in res['rows'] if r.get('minor')]
minor = rsearch(parent=m1['Instance Number'])['rows'] if not mi else mi
mrow = next((r for r in minor if r.get('instance') != m1['Instance Number'] and r.get('minor')), None)
check(mrow is not None and mrow.get('gpl') == {'total': '8', 'unit': '4', 'qty': '2'}, f'Minor-linjen bruger sin egen SKU og sit eget antal: 4 × 2 = 8 ({mrow and mrow.get("gpl")})')
rows_by_serial = {r.get('serial'): r for r in res['rows']}
for ser, why in (('FGPL0003', 'unknown'), ('FGPL0005', 'nosku'), ('FGPL0006', 'conflict'), ('FGPL0007', 'qty'), ('FGPL0008', 'qty'), ('FGPL0009', 'qty'),
                 ('FGPL0010', 'unknown')):
    x = rows_by_serial.get(ser, {}).get('gpl') or {}
    check(x.get('reason') == why and x.get('text') == 'Ikke i prislisten' and x.get('why') == gpl.REASON_LABELS[why] and 'total' not in x,
          f'{ser}: "Ikke i prislisten · {gpl.REASON_LABELS[why]}" – intet beløb ({x})')
lic = [r for r in res['rows'] if r.get('category') == 'license']
check(lic and all('gpl' not in r for r in lic), 'Licenslinjen: ingen listepris og ingen årsag (valg A) – selv om TEST-L1 kunne stå i listen')
check(res['total'] == before['total'] and res.get('value') == before.get('value') and res.get('value_est') == before.get('value_est')
      and res.get('dash') == before.get('dash'), 'Ingen optælling, beløb eller nøgletal ændres af listen (value/value_est_amt)')
no = rsearch(_gpl=False)
check(all('gpl' not in r for r in no['rows']), 'Uden Se på Fornyelsesoverblik (flaget fra serveren): ingen listepris i svaret')
no2 = rsearch(_gpl='1')
check(all('gpl' not in r for r in no2['rows']), 'Flaget kan ikke sættes fra adressen (kun True fra serveren)')
cs = ccwr_lines.search(DB, {'category': 'service', 'limit': '1000', '_gpl': True})
cb = {r['serial']: r.get('gpl') for r in cs['rows']}
check(cb['FGPL0001'] == {'total': '2.85', 'unit': '0.95', 'qty': '3'} and cb['FGPL0006']['reason'] == 'conflict', 'Cisco Service: samme listepris og årsager')
check(ccwr_lines.search(DB, {'category': 'license', 'limit': '1000', '_gpl': True})['rows'][0].get('gpl') is None, 'Cisco Licenser: ingen listepris')
check(all('gpl' not in r for r in ccwr_lines.search(DB, {'category': 'service', 'limit': '1000'})['rows']), 'Cisco Service uden flaget: ingen listepris')
check('gpl' not in ccwr_lines.VIEW_COLS['license'], 'Cisco Licenser har ingen GPL-kolonne (kolonnenøglen til kolonnevalget kommer med brugerfladen i PR B)')

print('7  Dækning, mangler og alder (K2)')
st = gpl.status(DB)
cv = st['coverage']
check((cv['lines'], cv['lines_priced'], cv['lines_missing']) == (10, 3, 7) and cv['pct'] == 30.0,
      f'Dækning efter gem: 3 af 10 linjer = antallet af linjer med pris i kolonnen ({cv["lines_priced"]}/{cv["lines"]})')
check(cv['lines_priced'] == sum(1 for r in ccwr_lines.search(DB, {'category': 'service', 'limit': '1000', '_gpl': True})['rows'] if r.get('in_latest') and (r.get('gpl') or {}).get('total')),
      'Dækningen = linjerne med et beløb i kolonnen (Cisco Service, også minor-linjen)')
check(pa['coverage'] == cv, 'Dækningen i forhåndsvisningen = dækningen efter gem')
ms = gpl.missing(DB)
mm = {r['sku']: r for r in ms['rows']}
check(set(mm) == {'TEST-S2', 'TEST-X', 'TEST-S10', gpl.NOSKU_ROW, 'TEST-S1'} and mm['TEST-S1']['lines'] == 3 and mm['TEST-S1']['reason'] == 'qty'
      and mm[gpl.NOSKU_ROW]['reason'] == 'nosku' and mm['TEST-X']['text'] == gpl.REASON_LABELS['conflict'], f'Vinduet "SKU\'er uden listepris" ({ms["rows"]})')
check(not any('TESTKUNDE' in json.dumps(r) for r in ms['rows']), 'Ingen kundenavne i vinduet – kun SKU\'er og produkter')
check(ms['rows'][0]['lines'] >= ms['rows'][-1]['lines'], 'Sorteret efter flest linjer')
check(st['history'][0]['active'] and st['history'][0]['filename'] == 'A.xlsx' and st['active']['age_from'] == 'cisco', 'Aktiv liste og historik')
check(gpl.age_days('2026-11-01', '', datetime.date(2026, 12, 1)) == 30 and not gpl.public({'id': 1, 'imported': '2026-11-02T10:00', 'filename': '',
      'cisco_date': '2026-11-01', 'counts': {}}, datetime.date(2026, 12, 1))['old'], 'Ciscos dato 1. november: ingen aldersadvarsel 1. december (30 dage)')
check(gpl.public({'id': 1, 'imported': '2026-11-02T10:00', 'filename': '', 'cisco_date': '2026-11-01', 'counts': {}}, datetime.date(2026, 12, 2))['old'],
      'Advarsel 2. december (31 dage)')
u = gpl.public({'id': 1, 'imported': '2026-11-02T10:00', 'filename': '', 'cisco_date': '', 'counts': {}}, datetime.date(2026, 12, 3))
check(u['age'] == 31 and u['old'] and u['age_from'] == 'imported', 'Uden Ciscos dato: alderen regnes fra indlæst dato')
nf = gpl.info(DB)
check(nf['has'] and nf['cisco_date'] == '2026-11-20' and set(nf) == {'has', 'cisco_date', 'imported', 'age', 'old', 'age_limit'},
      'Oplysningen til "Sådan regnes tallene": dato og alder – ingen priser')
check('0.95' not in json.dumps(st) and '12.345' not in json.dumps(st), 'Fanens status indeholder ingen priser')

print('8  Liste B – kun ændringer gemmes; A bevares i historikken')
FILE_B = f('B.xlsx', [[G.item('TEST-S1', '$14'), G.item('TEST-M1', '$4'), G.item('TEST-P1', '$12.345', descr='Testprodukt', program='TEST-PROG',
                                                                                     orderability='BOTH', eos='30-JUN-2030'), G.item('TEST-X', '$8')]],
          title='Global Price List - EMEA - Effective : 25-NOV-2026')
pb = gpl.preview(DB, FILE_B, 'B.xlsx')
check(pb['active']['id'] == 1 and pb['active']['filename'] == 'A.xlsx', 'Forhåndsvisningen siger, hvilken liste der bliver erstattet')
sb = gpl.save(DB, pb['token'], 'Anna', activity)
with sqlite3.connect(DB) as c:
    l2 = {r[0]: r[1:] for r in c.execute('SELECT sku,removed,price,conflict FROM gpl_items WHERE list_id=2')}
    old = gpl.item(c, 'TEST-S1', 1)['price']
    new = gpl.item(c, 'TEST-S1', 2)['price']
check(set(l2) == {'TEST-S1', 'TEST-X'} and l2['TEST-X'] == (0, '8', 0) and sb['counts']['stored'] == 2,
      f'Liste B gemmer kun de 2 ændrede SKU\'er (TEST-S1 ny pris, TEST-X ikke længere konflikt) ({l2})')
check(old == Dec('0.95') and new == Dec('14'), 'Liste A kan stadig læses (0,95); B er aktiv (14)')
hist = gpl.status(DB)['history']
check([(h['filename'], h['active']) for h in hist] == [('B.xlsx', True), ('A.xlsx', False)], f'Historik: B aktiv, A erstattet ({hist})')
pb2 = gpl.preview(DB, FILE_B, 'B.xlsx')
sb2 = gpl.save(DB, pb2['token'], 'Anna', activity)
check(sb2['counts']['stored'] == 0, 'Samme fil igen: ingen nye rækker (kun en ny listerække)')

print('9  Forældet forhåndsvisning (409) og triggere')
p1_ = gpl.preview(DB, FILE_A, 'A.xlsx')
p2_ = gpl.preview(DB, FILE_B, 'B.xlsx')
try:
    gpl.save(DB, p1_['token'], 'Anna', activity); check(False, 'Kun den nyeste forhåndsvisning gemmes')
except gpl.Gone:
    check(True, 'En ny forhåndsvisning erstatter den forrige (én ad gangen)')
gpl._stages[p2_['token']]['base'] = 1   # som om en anden havde gemt en liste efter forhåndsvisningen
try:
    gpl.save(DB, p2_['token'], 'Anna', activity); check(False, 'Forældet forhåndsvisning afvises')
except gpl.Conflict as e:
    check(str(e) == gpl.STALE_TEXT, f'Forældet forhåndsvisning: "{e}"')
with sqlite3.connect(DB) as c:
    top = gpl.active_id(c)
    for sql in ('DELETE FROM gpl_lists', 'UPDATE gpl_lists SET filename=1', 'DELETE FROM gpl_items', "UPDATE gpl_items SET price='1'",
                f"INSERT INTO gpl_items(sku,list_id,price) VALUES('NY',{top},'1')"):
        try:
            c.execute(sql); check(False, f'Trigger: {sql}')
        except sqlite3.DatabaseError:
            check(True, f'Triggeren afviser: {sql}')
    c.execute(f"INSERT INTO gpl_items(sku,list_id,price) VALUES('HALV',{top + 1},'1')")   # en gemning, der aldrig blev færdig
    c.commit()
    check(gpl.item(c, 'HALV', top) == gpl.LATER, 'En halvt gemt liste bliver aldrig aktiv (rækker over den aktive liste bruges ikke)')
pc_ = gpl.preview(DB, FILE_B, 'B.xlsx')
gpl.save(DB, pc_['token'], 'Anna', activity)
with sqlite3.connect(DB) as c:
    check(c.execute("SELECT COUNT(*) FROM gpl_items WHERE sku='HALV'").fetchone()[0] == 0, 'Rester af en ufærdig gemning ryddes ved næste gemning')

print('10 Ny SKU i CCW-R efter indlæsningen (ejerens valg)')
svc(K('KAPPA'), 'TEST-S8', '1')
LINES2 = LINES + [UNC]
pv = ccwr_lines.preview(DB, xlsx(LINES2), 'svc2.xlsx')
ccwr_lines.confirm(DB, pv['token'], 'svc2.xlsx', '', 'service')
renewal.rebuild(DB, force=True)
k = next(r for r in rsearch()['rows'] if r.get('customer') == K('KAPPA'))
check(k['gpl']['reason'] == 'later' and 'indlæs prislisten igen' in k['gpl']['why'], f'TEST-S8 (i filen, men ikke i brug ved gem): "{k["gpl"].get("why")}"')
pk = gpl.preview(DB, FILE_A, 'A.xlsx')
gpl.save(DB, pk['token'], 'Anna', activity)
k = next(r for r in rsearch()['rows'] if r.get('customer') == K('KAPPA'))
check(k['gpl'] == {'total': '1', 'unit': '1', 'qty': '1'}, 'Efter ny indlæsning får TEST-S8 sin pris')

print('11 Internt Excel-udtræk (K6)')
FILE_K6 = f('K6.xlsx', [[G.item('TEST-S1', '$14', descr='Testservice', program='TEST-PROG', orderability='BOTH', eos='30-JUN-2030'),
                          G.item('TEST-S8', '$1'), G.item('TEST-L1', '$25')]])
p6 = gpl.preview(DB, FILE_K6, 'K6.xlsx')
gpl.save(DB, p6['token'], 'Anna', activity)
data, fname, counts = gpl.export_xlsx(DB)
wb = openpyxl.load_workbook(io.BytesIO(data))
check(wb.sheetnames == ["SKU'er med pris", 'Uden pris', 'Om udtrækket'], f'Fanerne ({wb.sheetnames})')
pr = [list(r) for r in wb["SKU'er med pris"].iter_rows(values_only=True)]
up = [list(r) for r in wb['Uden pris'].iter_rows(values_only=True)]
check(tuple(pr[0]) == gpl.PRICED_COLS and tuple(up[0]) == gpl.UNPRICED_COLS, 'Kolonnerne med og uden pris')
prs = {r[0]: r for r in pr[1:]}
check(prs.get('TEST-S1', [None] * 7)[2] == 14 and prs['TEST-S1'][6] == 5 and prs['TEST-S1'][1] == 'Testservice' and prs['TEST-S1'][3] == 'TEST-PROG'
      and prs['TEST-S1'][4] == 'BOTH' and isinstance(prs['TEST-S1'][5], datetime.datetime), f'TEST-S1: 14 USD, linjerne med SKU\'en, felterne ({prs.get("TEST-S1")})')
check('TEST-L1' not in prs and 'TEST-L1' not in {r[0] for r in up[1:]}, 'TEST-L1 (kun licens) udelades')
check(prs.get('TEST-S8', [0] * 7)[6] == 1 and 'CON-TEST-SW24' not in prs, 'TEST-S8 er med, fordi den nu bruges; SKU\'er kun i filen udelades')
ups = {r[0]: r for r in up[1:]}
check(ups['TEST-S10'][1] == 1 and ups['TEST-S10'][2] == 'Service SKU findes ikke i prislisten' and ups[gpl.NOSKU_ROW][2] == gpl.REASON_LABELS['nosku'],
      f'Uden pris: SKU, linjer og årsag ({up[1:]})')
om = {r[0]: r[1] for r in wb['Om udtrækket'].iter_rows(values_only=True) if r[0]}
check(om['Kildefil'] == 'K6.xlsx' and om['Ciscos dato'].date() == datetime.date(2026, 11, 20) and isinstance(om['Indlæst'], datetime.datetime)
      and isinstance(om['Udtrukket'], datetime.datetime), 'Om udtrækket: Ciscos dato, kildefil, indlæst og udtrukket')
txt = ' '.join(str(v) for ws in wb for r in ws.iter_rows(values_only=True) for v in r if v)
check('Fortroligt – kun til internt brug' in txt and 'TESTKUNDE' not in txt and 'TESTKUNDE' not in fname, 'Fortroligt; ingen kundenavne i filen eller filnavnet')
check(fname == f'Cisco-listepriser_2026-11-20_udtraek_{T.isoformat()}.xlsx', f'Filnavn ({fname})')
check(set(counts) == {'skus_med_pris', 'skus_uden_pris', 'cisco_dato'} and '14' not in json.dumps(counts), 'Loggen får antal – ingen priser')

DB0 = os.path.join(TMP, 'tom.db')
sqlite3.connect(DB0).close()
p0 = gpl.preview(DB0, FILE_K6, 'K6.xlsx')
gpl.save(DB0, p0['token'], 'Anna', None)
w0 = openpyxl.load_workbook(io.BytesIO(gpl.export_xlsx(DB0)[0]))
check(w0["SKU'er med pris"].max_row == 1 and w0['Uden pris'].max_row == 1 and w0['Om udtrækket']['A1'].value, 'Nul servicelinjer: filen har overskrifter, nul rækker og kildedata')

print('12 Aldrig til kunder (K7)')
rx = renewal.export_xlsx(DB, {'tab': 'all', 'view': 'all', 'declined': 'show', '_gpl': True})
xtxt = ' '.join(str(v) for ws in openpyxl.load_workbook(io.BytesIO(rx)) for r in ws.iter_rows(values_only=True) for v in r if v is not None)
check('Listepris (GPL' not in xtxt and '42' not in [str(v) for ws in openpyxl.load_workbook(io.BytesIO(rx)) for r in ws.iter_rows(values_only=True) for v in r],
      'Fornyelsesoverblikkets Excel-eksport har ingen GPL-kolonne eller -værdi (TEST-S1 × 3 = 42)')
src = {n: open(n, encoding='utf-8').read() for n in ('portal.py', 'kam.py', 'quote_sync.py', 'baskets.py', 'ccwr_lines.py', 'renewal.py')}
check(all('import gpl' not in s and 'gpl.' not in s for n, s in src.items() if n in ('portal.py', 'kam.py', 'quote_sync.py', 'baskets.py')),
      'Kundeportalen, KAM-pakken, tilbud/booking og gentegningskladder bruger ikke listepriserne')
check(src['renewal.py'].count('gpl.annotate_renewal') == 1 and src['ccwr_lines.py'].count('gpl.annotate_ccwr') == 1,
      'Listeprisen lægges kun på de to visningers svar (ét sted hver)')
appsrc = open('app.py', encoding='utf-8').read()

print('13 Rettigheder i serveren (K7)')
admin = appsrc.split('ADMIN_POST={')[1].split('}')[0]
view_ok = appsrc.split('VIEW_POST_OK={')[1].split('}')[0]
check(all(f"'{p}'" in admin for p in ('/api/gpl/kontrol', '/api/gpl/gem', '/api/gpl/annuller', '/api/gpl/eksport'))
      and '/api/gpl' not in view_ok, 'Import, gem, annullér og udtræk kun for administrator og spærret under "Se som …"')
check("elif p in ('/api/gpl','/api/gpl/fremdrift','/api/gpl/mangler'):" in appsrc and 'self.need_admin()' in appsrc.split("'/api/gpl/mangler'):")[1][:200],
      'Fanens oplysninger (status, fremdrift, mangler) kun for administrator')
check("args['_gpl']=self.gpl_ok()" in appsrc and appsrc.count("args['_gpl']=self.gpl_ok()") == 2, 'Listeprisen på linjerne kun med Se på Fornyelsesoverblik (sat af serveren)')
check('gpl_list_imported' in activity.CATALOG, 'Hændelsen findes i aktivitetsloggens katalog')

print('14 Kontrolpunkt: CCW-R-tilbudslinje (Unit List Price, Price UOM = Annual) = samme pris som i prislisten')
hb = HW.ib_file([('CON-TEST-SW24', 'Major', 'Annual', 1200.0, 70, 6000.0, (0, 0, 0), 1800.0, datetime.date(2031, 12, 31))])
an = hwcalc.analyze(hb)
row = an['lines'][0]
cell = lambda n: an['cells'].get((row, an['cols'][n]))
ulp = hwcalc._num(cell('Unit List Price'))
uom = hwcalc._cell_text(cell('Price UOM'))
p_ = gpl.preview(DB, FILE_A, 'A.xlsx')
look = gpl._StageLookup(gpl._stages[p_['token']]['path'])(['CON-TEST-SW24'])['CON-TEST-SW24']
gpl.cancel(p_['token'])
check(uom == 'Annual' and Dec(str(ulp)) == look['price'] == Dec('1200'), f'Unit List Price (Annual) {ulp} = listeprisen {look["price"]} for samme SKU')

print('15 Strømlæsning af en mellemstor fil (alle faner, grupperinger, dubletter)')
mid = G.big(os.path.join(TMP, 'mid.xlsx'), 30_000, sheets=2)
t0 = time.time()
pm = gpl.preview(DB, mid, 'mid.xlsx')
gpl.cancel(pm['token'])
check(pm['counts']['skus'] == 30_000 and pm['counts']['dups'] == 3_000 and pm['counts']['groups'] == 750 and pm['counts']['sheets'] == 2,
      f'30.000 SKU\'er, 3.000 dubletter, 750 grupperingsrækker på 2 faner ({pm["counts"]}, {time.time() - t0:.1f} s)')
check(gpl.progress() == {}, 'Fremdriften er nulstillet, når forhåndsvisningen er færdig')

print('16 Én ad gangen (#292-mønstret) og stop, når browseren ikke venter')
import threading
hold, go = threading.Event(), threading.Event()


def holder(kind, alive):
    with gpl.slot(kind, 'x', alive):
        hold.set(); go.wait(10)


th = threading.Thread(target=holder, args=('save', None)); th.start(); hold.wait(5)
try:
    gpl.preview(DB, FILE_A, 'A.xlsx'); check(False, 'Forhåndsvisning under gemning afvises')
except gpl.Busy as e:
    check(str(e) == gpl.SAVING_TEXT, f'Under en gemning: "{e}"')
go.set(); th.join(); hold.clear(); go.clear()
th = threading.Thread(target=holder, args=('preview', lambda: True)); th.start(); hold.wait(5)
try:
    gpl.preview(DB, FILE_A, 'A.xlsx'); check(False, 'To forhåndsvisninger samtidig afvises')
except gpl.Busy as e:
    check(str(e) == gpl.BUSY_TEXT, f'En anden forhåndsvisning i gang: "{e}"')
go.set(); th.join()
before_files = set(os.listdir(tempfile.gettempdir()))
try:
    with gpl.slot('preview', 'mid.xlsx', lambda: False) as sl:
        gpl.preview(DB, mid, 'mid.xlsx', sl)
    check(False, 'Opgivet forhåndsvisning stopper')
except gpl.Stopped:
    new = {x for x in set(os.listdir(tempfile.gettempdir())) - before_files if x.startswith('crm_gpl_')}
    check(not new, 'Browseren venter ikke længere: læsningen stopper, og mellemlageret fjernes')
with sqlite3.connect(DB) as c:
    n_before = c.execute('SELECT COUNT(*) FROM gpl_lists').fetchone()[0]
check(n_before == gpl.status(DB)['history'].__len__(), 'Intet er gemt af de afviste forsøg')

print('17 Review AFL-350-2')
import threading
# Fund 1: Annullér og Gem overlapper aldrig – begge rækkefølger med styret synkronisering
real_save, inside, release = gpl._save, threading.Event(), threading.Event()


def slow_save(*a, **k):
    inside.set(); release.wait(10)
    return real_save(*a, **k)


gpl._save = slow_save
pf1 = gpl.preview(DB, FILE_B, 'B.xlsx')
n_lists = len(gpl.status(DB)['history'])
out = {}
th = threading.Thread(target=lambda: out.update(r=gpl.save(DB, pf1['token'], 'Anna', activity))); th.start(); inside.wait(5)
try:
    gpl.cancel(pf1['token']); check(False, 'Fund 1: Annullér efter Gem har overtaget afvises')
except ValueError as e:
    check(str(e) == gpl.SAVING_CANCEL_TEXT and os.path.exists(gpl._stages[pf1['token']]['path']),
          f'Fund 1: Gem først – Annullér afvises, og mellemlageret bliver stående ("{e}")')
release.set(); th.join()
check(out.get('r', {}).get('ok') and len(gpl.status(DB)['history']) == n_lists + 1, 'Fund 1: Gem gennemføres og listen bliver aktiv')
gpl._save = real_save
pf2 = gpl.preview(DB, FILE_B, 'B.xlsx')
check(gpl.cancel(pf2['token'])['cancelled'], 'Fund 1: Annullér først')
try:
    gpl.save(DB, pf2['token'], 'Anna', activity); check(False, 'Fund 1: Gem efter Annullér afvises')
except gpl.Gone:
    check(len(gpl.status(DB)['history']) == n_lists + 1, 'Fund 1: Annullér først – Gem svarer "findes ikke længere", og intet gemmes')
check(gpl.cancel(pf2['token'])['cancelled'] is False, 'Fund 1: Annullér af en fjernet forhåndsvisning melder ikke succes')
# Fund 2: titlen kræves
ok, t2 = refused(f('notitle.xlsx', [[G.item('TEST-S1', '$1')]], title=None), 'ligner ikke Ciscos prisliste')
check(ok, f'Fund 2: alle seks overskrifter, men ingen titel = afvist ({t2})')
pnd = gpl.preview(DB, f('nodate.xlsx', [[G.item('TEST-S1', '$1')]], title='Global Price List - EMEA'), 'nodate.xlsx')
check(pnd['cisco_date'] == '' and pnd['counts']['skus'] == 1, 'Fund 2: titel uden læsbar dato kan stadig bruges (alder fra indlæst dato)')
gpl.cancel(pnd['token'])
# Fund 3: senere fane med egne overskrifter
bad_head = tuple(h for h in G.HEAD if h != 'End Of Sale Date')
ok, t3 = refused(f('sheet2bad.xlsx', [[G.item('TEST-S1', '$1')], [G.item('TEST-S2', '$2')[:11]]], heads=[G.HEAD, bad_head]),
                 'Fanen Price List 2 har overskrifter i række 2, men disse kolonner mangler: End Of Sale Date')
check(ok, f'Fund 3: senere fane med egne, ufuldstændige overskrifter afvises ({t3})')
swap = ('Product Description', 'Product') + G.HEAD[2:]
it = G.item('TEST-SWAP', '$3', descr='Byttet beskrivelse')
psw = gpl.preview(DB, f('sheet2ok.xlsx', [[G.item('TEST-S1', '$1')], [(it[1], it[0]) + it[2:]]], heads=[G.HEAD, swap]), 'sheet2ok.xlsx')
look = gpl._StageLookup(gpl._stages[psw['token']]['path'])(['TEST-SWAP', 'BYTTETBESKRIVELSE'])
gpl.cancel(psw['token'])
check(look['TEST-SWAP'] is not None and look['TEST-SWAP']['descr'] == 'Byttet beskrivelse' and look['TEST-SWAP']['price'] == Dec('3')
      and look['BYTTETBESKRIVELSE'] is None, 'Fund 3: gyldig fortsættelsesfane med byttede kolonner læses efter sine egne overskrifter')
ok, t3b = refused(f('sheet2nohead.xlsx', [[G.item('TEST-S1', '$1')], [('Product Description', 'Service Category', 'Orderability')]], heads=[G.HEAD, None]),
                  'disse kolonner mangler')
check(ok, f'Fund 3: en overskriftsrække uden Product/Price in USD midt i filen afvises ({t3b})')
# Review AFL-350-4: en gyldig vare, hvis tekster ligner overskrifter, er stadig en vare – i første og i en senere fane
odd1 = G.item('TEST-S1', '$14', descr='Product', program='Service Program')
odd2 = G.item('TEST-S2', '$15', descr='Price in USD', program='Orderability')   # AFL-350-4-testens oprindelige vare (gendannet efter AFL-350-12)
pod = gpl.preview(DB, f('odd.xlsx', [[odd1, G.item('TEST-M1', '$4')], [odd2]]), 'odd.xlsx')
lk = gpl._StageLookup(gpl._stages[pod['token']]['path'])(['TEST-S1', 'TEST-S2', 'TEST-M1'])
gpl.cancel(pod['token'])
check(pod['counts']['skus'] == 3 and lk['TEST-S1']['price'] == Dec('14') and lk['TEST-S1']['descr'] == 'Product'
      and lk['TEST-S1']['program'] == 'Service Program' and lk['TEST-S2']['price'] == Dec('15') and lk['TEST-S2']['descr'] == 'Price in USD'
      and lk['TEST-S2']['program'] == 'Orderability' and pod['counts']['invalid'] == 0,
      f'AFL-350-4: varer med beskrivelsen "Product"/"Price in USD" og programmet "Service Program"/"Orderability" kommer med i forhåndsvisningen ({pod["counts"]["skus"]})')
# Review AFL-350-6: samme vare med tom og ulæselig pris er en ugyldig varerække – ikke en overskrift – og de øvrige varer kommer med
for label, bad_price, why in (('tom pris', '', 'empty'), ('abc', 'abc', 'bad')):
    oddb = G.item('TEST-S1', bad_price, descr='Product', program='Service Program')
    pbad = gpl.preview(DB, f(f'odd_{why}.xlsx', [[G.item('TEST-OK1', '$5'), oddb, G.item('TEST-OK2', '$7.25')], [G.item('TEST-OK3', '$.95'), oddb]]), 'odd.xlsx')
    lkb = gpl._StageLookup(gpl._stages[pbad['token']]['path'])(['TEST-OK1', 'TEST-OK2', 'TEST-OK3', 'TEST-S1'])
    gpl.cancel(pbad['token'])
    inv = [(r['sku'], r['reason'], r['text']) for r in pbad['invalid_rows']]
    check(pbad['counts']['invalid_by'] == {'empty': 2 if why == 'empty' else 0, 'bad': 2 if why == 'bad' else 0, 'form': 0}
          and inv == [('TEST-S1', why, gpl.INVALID_LABELS[why])] * 2 and lkb['TEST-S1'] is None,
          f'AFL-350-6 ({label}): varen med beskrivelsen "Product" er en ugyldig varerække med årsagen "{gpl.INVALID_LABELS[why]}" i begge faner ({inv})')
    check(pbad['counts']['skus'] == 3 and lkb['TEST-OK1']['price'] == Dec('5') and lkb['TEST-OK2']['price'] == Dec('7.25')
          and lkb['TEST-OK3']['price'] == Dec('0.95'), f'AFL-350-6 ({label}): de øvrige varer kommer med til korrekt pris (5, 7,25 og 0,95)')
extra = ('Ny valgfri kolonne',) + swap
itx = ('X',) + (it[1], it[0]) + it[2:]
psx = gpl.preview(DB, f('sheet2extra.xlsx', [[G.item('TEST-S1', '$1')], [itx]], heads=[G.HEAD, extra]), 'sheet2extra.xlsx')
lkx = gpl._StageLookup(gpl._stages[psx['token']]['path'])(['TEST-SWAP'])
gpl.cancel(psx['token'])
check(lkx['TEST-SWAP'] is not None and lkx['TEST-SWAP']['price'] == Dec('3') and psx['counts']['invalid'] == 0,
      'AFL-350-6: omordnet overskrift med en ukendt kolonne forrest genkendes stadig som overskrift (rigtig pris, ingen ugyldige rækker)')
# Review AFL-350-8: ufuldstændig, omordnet fane med en ukendt kolonne forrest – afvises med de manglende kolonner (intet på GRUPPE-A)
gr_head = ('Ny valgfri kolonne', 'Product', 'Price in USD', 'Product Description')
ok, t8 = refused(f('sheet2gruppe.xlsx', [[G.item('TEST-OK1', '$5')], [('GRUPPE-A', 'TEST-S1', '$14', 'Vare')]], heads=[G.HEAD, gr_head], titles=[G.TITLE, None]),
                 'disse kolonner mangler: Service Program, Orderability, End Of Sale Date')
check(ok, f'AFL-350-8: anden fane "Ny valgfri kolonne | Product | Price in USD | Product Description" afvises med de manglende kolonner ({t8})')
ok, t8b = refused(f('sheet2gruppe_t.xlsx', [[G.item('TEST-OK1', '$5')], [('GRUPPE-A', 'TEST-S1', '$14', 'Vare')]], heads=[G.HEAD, gr_head]),
                  'disse kolonner mangler: Service Program, Orderability, End Of Sale Date')
check(ok, f'AFL-350-8: også når fanen har sin egen titel først ({t8b})')
full_gr = ('Ny valgfri kolonne', 'Product', 'Price in USD', 'Product Description', 'Service Program', 'Orderability', 'End Of Sale Date')
pg = gpl.preview(DB, f('sheet2gruppe_ok.xlsx', [[G.item('TEST-OK1', '$5')], [('GRUPPE-A', 'TEST-S1', '$14', 'Vare', 'TEST-PROG', 'BOTH', '')]],
                       heads=[G.HEAD, full_gr], titles=[G.TITLE, None]), 'g.xlsx')
lg = gpl._StageLookup(gpl._stages[pg['token']]['path'])(['TEST-S1', 'GRUPPE-A', 'TEST-OK1'])
gpl.cancel(pg['token'])
check(lg['TEST-S1'] is not None and lg['TEST-S1']['price'] == Dec('14') and lg['TEST-S1']['descr'] == 'Vare' and lg['GRUPPE-A'] is None
      and lg['TEST-OK1']['price'] == Dec('5') and pg['counts']['invalid'] == 0,
      'AFL-350-8: komplet, omordnet fane (samme layout med alle kolonner) knytter 14 USD til TEST-S1 – ikke GRUPPE-A')
# Review AFL-350-10 (ejerens beslutning 27-11-2026): fortsættelsesfane uden egne overskrifter – den ugyldige pris på første vare og
# længere nede behandles ens: én ugyldig vare med årsagen, og de øvrige varer beholder deres priser
OK1, OK2, OK3 = G.item('TEST-OK1', '$5'), G.item('TEST-OK2', '$7.25'), G.item('TEST-OK3', '$.95')
for label, bad_price, why in (('tom pris', '', 'empty'), ('abc', 'abc', 'bad')):
    oddb = G.item('TEST-S1', bad_price, descr='Product', program='Service Program')
    cases = (('første vare på fortsættelsesfanen', [[OK1], [oddb, OK2, OK3]]),
             ('længere nede på fortsættelsesfanen', [[OK1], [OK2, oddb, OK3]]),
             ('første vare på første fane', [[oddb, OK1], [OK2, OK3]]))
    for where, sheets in cases:
        heads = [G.HEAD, None] ; titles = [G.TITLE, None]
        try:
            pc = gpl.preview(DB, f(f'cont_{why}_{len(where)}.xlsx', sheets, heads=heads, titles=titles), 'cont.xlsx')
        except ValueError as e:
            check(False, f'AFL-350-10 ({label}, {where}): filen blev afvist, men skulle læses ({e})'); continue
        lc = gpl._StageLookup(gpl._stages[pc['token']]['path'])(['TEST-OK1', 'TEST-OK2', 'TEST-OK3', 'TEST-S1'])
        gpl.cancel(pc['token'])
        inv = [(r['sku'], r['reason']) for r in pc['invalid_rows']]
        check(inv == [('TEST-S1', why)] and pc['counts']['invalid'] == 1 and lc['TEST-S1'] is None
              and pc['invalid_rows'][0]['text'] == gpl.INVALID_LABELS[why],
              f'AFL-350-10 ({label}, {where}): én ugyldig vare TEST-S1 med årsagen "{gpl.INVALID_LABELS[why]}" ({inv})')
        check(pc['counts']['skus'] == 3 and lc['TEST-OK1']['price'] == Dec('5') and lc['TEST-OK2']['price'] == Dec('7.25')
              and lc['TEST-OK3']['price'] == Dec('0.95'), f'AFL-350-10 ({label}, {where}): de øvrige varer 5, 7,25 og 0,95 USD')
# Review AFL-350-12 (tilfælde 7): TEST-S2 med beskrivelsen "Price in USD" og programmet "Orderability" importeres til 15 USD – også som
# første vare på en fortsættelsesfane uden egne overskrifter
for where, sheets in (('efter overskrifterne på første fane', [[odd2, OK1], [OK2]]), ('første vare på fortsættelsesfanen', [[OK1], [odd2, OK2]])):
    try:
        p7 = gpl.preview(DB, f(f's2_{len(where)}.xlsx', sheets, heads=[G.HEAD, None], titles=[G.TITLE, None]), 's2.xlsx')
    except ValueError as e:
        check(False, f'AFL-350-12 ({where}): filen blev afvist, men skulle læses ({e})'); continue
    l7 = gpl._StageLookup(gpl._stages[p7['token']]['path'])(['TEST-S2', 'TEST-OK1', 'TEST-OK2'])
    gpl.cancel(p7['token'])
    check(l7['TEST-S2'] is not None and l7['TEST-S2']['price'] == Dec('15') and l7['TEST-S2']['descr'] == 'Price in USD'
          and l7['TEST-S2']['program'] == 'Orderability' and l7['TEST-OK1']['price'] == Dec('5') and l7['TEST-OK2']['price'] == Dec('7.25')
          and p7['counts']['invalid'] == 0, f'AFL-350-12 ({where}): TEST-S2 "Price in USD"/"Orderability" = 15 USD, de øvrige 5 og 7,25 USD')
# Review AFL-350-14 – ejerens valg A: tilfælde 8 og prisformen. Første fane med prisen i tredje kolonne, så den gamle priskolonne på
# anden fane rammer "Antal" (som i reviewerens eksempel)
H8 = ('Product', 'Product Description', 'Price in USD', 'Service Program', 'Orderability', 'End Of Sale Date')
it8 = lambda sku, price, descr='Testvare': (sku, descr, price, 'TEST-PROG', 'BOTH', '')
h8b = ('Gruppe', 'Product', 'Antal', 'Price in USD', 'Product Description')
ok, t8c = refused(f('t8_head.xlsx', [[it8('TEST-OK1', '$5'), it8('TEST-OK2', '$7.25')], [('GRUPPE-A', 'TEST-S1', '3', '$14', 'Vare')]],
                    head=H8, heads=[H8, h8b], titles=[G.TITLE, None]), 'disse kolonner mangler: Service Program, Orderability, End Of Sale Date')
check(ok, f'Tilfælde 8: "Gruppe | Product | Antal | Price in USD | Product Description" genkendes på indholdet og afvises med de manglende kolonner ({t8c})')
p8 = gpl.preview(DB, f('t8_nohead.xlsx', [[it8('TEST-OK1', '$5'), it8('TEST-OK2', '$7.25')], [('GRUPPE-A', 'TEST-S1', '3', '$14', 'Vare'), it8('TEST-OK3', '$.95')]],
                       head=H8, heads=[H8, None], titles=[G.TITLE, None]), 't8.xlsx')
l8 = gpl._StageLookup(gpl._stages[p8['token']]['path'])(['GRUPPE-A', 'TEST-S1', 'TEST-OK1', 'TEST-OK2', 'TEST-OK3'])
gpl.cancel(p8['token'])
check(l8['GRUPPE-A'] is None and l8['TEST-S1'] is None and [(r['sku'], r['reason']) for r in p8['invalid_rows']] == [('GRUPPE-A', 'form')]
      and l8['TEST-OK1']['price'] == Dec('5') and l8['TEST-OK2']['price'] == Dec('7.25') and l8['TEST-OK3']['price'] == Dec('0.95'),
      f'Tilfælde 8 uden overskriftsrækken: "3" (antal) har ikke Ciscos prisform og bruges aldrig som pris – GRUPPE-A uden pris; de øvrige 5, 7,25 og 0,95 ({p8["invalid_rows"]})')
ok, tf = refused(f('form_many.xlsx', [[it8('TEST-OK1', '$5')], [it8('TEST-N1', '3'), it8('TEST-N2', '4'), it8('TEST-N3', '$6')]],
                   head=H8, heads=[H8, None], titles=[G.TITLE, None]), 'ser ud til at stå i en anden rækkefølge end på første fane: 2 varer')
check(ok, f'Prisform: flere varer end tilladt med en pris i en anden form på en fortsættelsesfane = filen afvises ({tf})')
pn = gpl.preview(DB, f('form_plain.xlsx', [[it8('TEST-P1', '12.5'), it8('TEST-P2', '7')], [it8('TEST-P3', '0.95')]],
                       head=H8, heads=[H8, None], titles=[G.TITLE, None]), 'plain.xlsx')
ln = gpl._StageLookup(gpl._stages[pn['token']]['path'])(['TEST-P1', 'TEST-P2', 'TEST-P3'])
gpl.cancel(pn['token'])
check(ln['TEST-P1']['price'] == Dec('12.5') and ln['TEST-P2']['price'] == Dec('7') and ln['TEST-P3']['price'] == Dec('0.95') and pn['counts']['invalid'] == 0,
      'Prisform: rene tal på alle faner virker (programmet lærer formen af første fane)')
ok, t4 = refused(f('sheet2bad2.xlsx', [[G.item('TEST-S1', '$1')], [G.item('TEST-S2', '$2')[:11]]], heads=[G.HEAD, bad_head]), 'disse kolonner mangler: End Of Sale Date')
check(ok, f'AFL-350-4: en senere fane med ufuldstændige overskrifter afvises stadig ({t4})')
psw2 = gpl.preview(DB, f('sheet2ok2.xlsx', [[G.item('TEST-S1', '$1')], [(it[1], it[0]) + it[2:]]], heads=[G.HEAD, swap]), 'sheet2ok2.xlsx')
lk2 = gpl._StageLookup(gpl._stages[psw2['token']]['path'])(['TEST-SWAP'])
gpl.cancel(psw2['token'])
check(lk2['TEST-SWAP'] is not None and lk2['TEST-SWAP']['price'] == Dec('3'), 'AFL-350-4: ændret kolonnerækkefølge på en senere fane håndteres stadig')
# Fund 4: anden gemning med mange brugte SKU'er
DB4 = os.path.join(TMP, 'mange.db')
sqlite3.connect(DB4).close()
many = [f'CON-TST-{k:08d}' for k in range(20_000)]
real_used = gpl.used_skus
gpl.used_skus = lambda c: set(many)
p4 = gpl.preview(DB4, G.big(os.path.join(TMP, 'm.xlsx'), 20_000, dup_every=0, group_every=10**9, sheets=1), 'm.xlsx')
gpl.save(DB4, p4['token'], 'Anna', None)
gpl.used_skus = lambda c: set(many[:10_000]) | {f'CON-NY-{k:05d}' for k in range(10_000)}
p4b = gpl.preview(DB4, os.path.join(TMP, 'm.xlsx'), 'm.xlsx')
t0 = time.time()
s4 = gpl.save(DB4, p4b['token'], 'Anna', None)
dt4 = time.time() - t0
gpl.used_skus = real_used
check(s4['counts']['stored'] == 20_000 and dt4 < 10, f'Fund 4: anden gemning med 20.000 tidligere og 20.000 brugte SKU\'er: {dt4:.1f} s, 20.000 ændringer')
# Fund 5: minor-linje med tommarkør i Service SKU vises ens i begge visninger og tælles ikke
cov0 = gpl.status(DB)['coverage']
mn = dict(svc(K('LAMBDA'), 'N/A', '1', mm='Minor', parent=a1['Instance Number'], product='C9300-NM'))
pv = ccwr_lines.preview(DB, xlsx(LINES + [UNC]), 'svc3.xlsx')
ccwr_lines.confirm(DB, pv['token'], 'svc3.xlsx', '', 'service')
renewal.rebuild(DB, force=True)
cs5 = [r for r in ccwr_lines.search(DB, {'category': 'service', 'limit': '1000', '_gpl': True})['rows'] if r.get('serial') == mn['PAK/Serial Number']]
rr5 = [r for r in rsearch(parent=a1['Instance Number'])['rows'] if r.get('serial') == mn['PAK/Serial Number']]
cov5 = gpl.status(DB)['coverage']
check(cs5 and rr5 and 'gpl' not in cs5[0] and 'gpl' not in rr5[0], 'Fund 5: minor med "N/A" i Service SKU har ingen celle i Cisco Service og Fornyelsesoverblikket')
check(cov5['lines'] == cov0['lines'] and cov5['missing_by'] == cov0['missing_by'], f'Fund 5: og tælles ikke i dækningen ({cov0["lines"]} -> {cov5["lines"]})')
check(gpl.line_sku('N/A') == '' and gpl.line_sku(' -- ') == '' and gpl.line_sku(' con-x ') == 'CON-X', 'Fund 5: én normalisering (line_sku)')

if 'stor' in sys.argv:
    print('18 Stor fil (mindst 150 MB): tid, hukommelse og database')
    big = G.big(os.path.join(TMP, 'big.xlsx'), 1_800_000)
    mb = os.path.getsize(big) / 1e6
    code = ("import sys,time,resource,os,sqlite3;sys.path.insert(0,'.');import gpl;db=sys.argv[2];t=time.time();"
            "r=gpl.preview(db,sys.argv[1],'big.xlsx');t1=time.time()-t;t=time.time();s=gpl.save(db,r['token'],'t',None);"
            "print(round(t1,1),round(time.time()-t,1),resource.getrusage(resource.RUSAGE_SELF).ru_maxrss//1024,r['counts']['skus'],s['counts']['stored'])")
    bdb = os.path.join(TMP, 'big.db')
    import shutil
    shutil.copy(DB, bdb)
    size0 = os.path.getsize(bdb)
    out = subprocess.run([sys.executable, '-c', code, big, bdb], capture_output=True, text=True, timeout=1200)
    print('   ', out.stdout.strip(), out.stderr[-400:])
    t1, t2, rss, skus, stored = out.stdout.split()
    grow = (os.path.getsize(bdb) - size0) / 1e6
    print(f'    Fil {mb:.0f} MB · forhåndsvisning {t1} s · gem {t2} s · hukommelse højst {rss} MB · {skus} SKU\'er · gemt {stored} · database +{grow:.1f} MB')
    check(mb >= 150 and int(skus) == 1_800_000 and int(rss) < 400 and grow < 5, 'Stor fil læses strømmende; databasen vokser kun med SKU\'erne i brug')

import shutil
shutil.rmtree(TMP, ignore_errors=True)
print()
print('RESULTAT:', 'ALT OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
