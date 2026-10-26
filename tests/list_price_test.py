"""#89 (ejerens korrektion 26-10-2026): "Vis listepris og rabat" i stedet for kostpris – kernetest uden server.
* CCW-R-tilbudsfilen: Prorated List Price findes på overskriften (ikke placering) og gemmes som list_usd; mangler kolonnen,
  har linjen ingen listepris.
* Beregning: kunderabat pr. linje – salgspris = Prorated List Price × (1 − rabat %). Ejerens eksempel: 498,31 / 60 % → 199,32,
  intern kostpris 144,51 og DG 27,50 %. Uden rabat: uændret DG-beregning (samme salgspris som før). Rabat kræver listepris.
* Kundefiler (Excel og PDF): ALDRIG kostpris, Ciscos rabat, DB, DG eller rabatbeløb – heller ikke i skjulte kolonner, faner,
  formler, definerede navne eller metadata. Listepris og rabat KUN med show_list på et Renewal-tilbud.
* Sikker overgang: et tilbud med det gamle include_cost=1 viser intet ekstra.
Kun opdigtede data. Kør: python tests/list_price_test.py"""
import io, json, os, re, sys, zipfile
sys.path.insert(0, os.path.abspath('.'))
import app
import xlsxwriter, openpyxl
from decimal import Decimal as D

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

print('1) CCW-R-tilbudsfil: Prorated List Price findes på overskriften:')
def quote_file(with_list=True, list_col=27):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet()
    ws.write(1, 1, 'Quote Number'); ws.write(1, 2, 'Q-SYN-89')
    head = {0: 'Product Number', 1: 'Product Description', 3: 'PAK/Serial Number', 4: 'Instance Number', 5: 'Major/Minor', 9: 'Service Level',
            16: 'Start Date', 17: 'End Date', 18: 'Quantity', 25: 'Extended Net Price', 30: 'End Customer Name', 35: 'Line Type'}
    if with_list: head[list_col] = 'Prorated List Price'
    for col, t in head.items(): ws.write(26, col, t)
    rows = [('FOCP0001', '889001', '1', '144.51', '498.31'), ('FOCP0002', '889002', '2', '200', 'ikke et tal'), ('FOCP0003', '889003', '1', '50', ''),
            ('FOCP0004', '889004', '3', '433.53', '1494.93')]   # antal 3: Prorated List Price som linjetotal (3 × 498,31)
    for i, (ser, inst, qty, net, lp) in enumerate(rows):
        r = 27 + i
        ws.write(r, 0, 'C9300-48P'); ws.write(r, 1, 'Switch (opdigtet)'); ws.write(r, 3, ser); ws.write(r, 4, inst); ws.write(r, 5, 'Major')
        ws.write(r, 9, 'C4P'); ws.write(r, 16, '2026-11-01'); ws.write(r, 17, '2027-10-31'); ws.write(r, 18, qty); ws.write(r, 25, net)
        ws.write(r, 30, 'TESTKUNDE LISTE A/S'); ws.write(r, 35, 'RENEW')
        if with_list and lp: ws.write(r, list_col, lp)
    wb.close(); return b.getvalue()
L = app.parse_xlsx(quote_file())
check([x['list_usd'] for x in L] == ['498.31', '', '', '1494.93'] and L[3]['qty'] == '3', f'list_usd fra overskriften; ugyldig/tom = ingen listepris ({[x["list_usd"] for x in L]})')
check([x['list_usd'] for x in app.parse_xlsx(quote_file(list_col=40))] == ['498.31', '', '', '1494.93'], 'Kolonnen findes, uanset placering')
check(all(x['list_usd'] == '' for x in app.parse_xlsx(quote_file(with_list=False))), 'Uden kolonnen: ingen listepris')
print('1b) Talformater og overskrifter fra rigtige CCW-R-eksporter (AFL-I89-7):')
for v, want in (('498.31', '498.31'), (498.31, '498.31'), ('744.0700000000001', '744.07'), ('498,31', '498.31'), ('1,498.31', '1498.31'),
                ('1.498,31', '1498.31'), ('USD 498.31', '498.31'), ('498.31 USD', '498.31'), ('$498.31', '498.31'), ('\u00a0498.31 ', '498.31'),
                ('1,498', '1498'), ('abc', ''), ('-5', ''), ('1,2,3', ''), ('', ''), (None, ''),
                ('1 498,31', '1498.31'), ('US$ 498.31', '498.31'), ('1,498,000.5', '1498000.5'),
                ('1000.0000001', '1000'), ('100.00000001', '100'), ('1000.00', '1000'), (1000.0, '1000'), (1e16, '10000000000000000'),
                ('1,49.83', ''), ('1.49,83', ''), ('1USD2', ''), ('1E+3', ''), ('5e2', ''), ('498.31USD9', '')):
    check(app.list_price(v) == want, f'list_price({v!r}) = {want!r} ({app.list_price(v)!r})')
for v in ('498.31', '1000.0000001', '100.00000001', 1000.0, '1,498.31', '498,31', '744.0700000000001', 0.5):
    once = app.list_price(v)
    check(app.list_price(once) == once and 'E' not in once.upper(), f'Idempotent og uden eksponent: {v!r} → {once!r} → {app.list_price(once)!r}')
for h, ok in (('Prorated List Price', True), ('Prorated\u00a0List Price', True), ('Prorated List\nPrice', True), (' prorated  list price ', True),
              ('Prorated List Price (USD)', True), ('Prorated\u200bList Price', True), ('Prorated List Price Per Unit', False), ('Unit List Price', False)):
    check((app.list_price_column({'X': h})[0] == 'X') == ok, f'Overskrift {h!r} {"genkendes" if ok else "afvises"}')

print('1c) Formatvalg: CCW-R-tilbudsfil med "End Customer GU Name" er IKKE en EA-fil (review AFL-136-2, P1):')
def minimal(gu=True, meta=False):
    """Reviewerens minimumsfil: række 27 A/S/X/Z/AC/AE; række 28 med værdier."""
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet()
    if meta: ws.write_string(3, 1, 'IB Assessment Number'); ws.write_string(3, 2, '9001')
    for c, t in ((0, 'Product Number'), (18, 'Quantity'), (23, 'Prorated List Price'), (25, 'Extended Net Price'), (30, 'End Customer Name')) + (((28, 'End Customer GU Name'),) if gu else ()):
        ws.write_string(26, c, t)
    ws.write_string(27, 0, 'TEST-PRODUCT'); ws.write_number(27, 18, 1); ws.write_number(27, 23, 500); ws.write_number(27, 25, 150); ws.write_string(27, 30, 'TEST CUSTOMER')
    if gu: ws.write_string(27, 28, 'TEST GROUP')
    wb.close(); return b.getvalue()
m = app.parse_xlsx(minimal())
check(len(m) == 1 and m[0].get('fmt') != 'ea' and m[0]['list_usd'] == '500' and getattr(m, 'list_info', {}).get('column') == 'X' and m[0]['end_customer'] == 'TEST CUSTOMER',
      f"Minimumsfil med GU-kolonne: CCW-R, list_usd 500, list_info, slutkunde fra End Customer Name ({m[0].get('fmt')}, {m[0].get('list_usd')!r}, {getattr(m, 'list_info', None)})")
cl, _ = app.compare_file(minimal())
check(cl[0]['list_usd'] == '500', '"Sammenhold med CCWR-eksport" afviser ikke længere filen som EA-fil')
check(app.parse_xlsx(minimal(meta=True))[0].get('fmt') == 'ea', 'En fil med EA-oplysninger (IB Assessment) øverst læses stadig som EA')
for v in ('1000.0000001', '100.00000001'):
    ln = dict(app.parse_xlsx(quote_file())[0], list_usd=app.list_price(v), discount='60')
    x = app.calculate([ln], '20', '6.5', 'USD')[0]
    check(x['list_usd'] == app.list_price(v) and x['discount'] == '60.00' and x['sales_usd'] == str(app.money(app.D(app.list_price(v)) * app.D('0.4'))),
          f'Import → beregning med rabat: listepris {v!r} bevares ({x["list_usd"]}, salgspris {x["sales_usd"]})')
    again = app.calculate([dict(x)], '20', '6.5', 'USD')[0]
    check(again['list_usd'] == x['list_usd'] and again['sales_usd'] == x['sales_usd'], 'Gem → genindlæs → ny beregning giver samme listepris og salgspris')

print('2) Beregning: rabat pr. linje og uændret DG uden rabat:')
base = [{'product': 'C9300-48P', 'serial': 'FOCP0001', 'instance': '889001', 'qty': '1', 'service': 'C4P', 'major_minor': 'Major',
         'net_usd': '144.51', 'list_usd': '498.31'},
        {'product': 'C9200-24T', 'serial': 'FOCP0002', 'instance': '889002', 'qty': '2', 'service': 'C4P', 'major_minor': 'Major',
         'net_usd': '100.00', 'list_usd': ''}]
r = app.calculate([dict(base[0], discount='60'), base[1]], '20', '6.5', 'USD')
check(r[0]['sales_usd'] == '199.32' and r[0]['sales_currency'] == '199.32', f"498,31 × (1 − 60 %) = 199,32 ({r[0]['sales_usd']})")
check(r[0]['dg_calc'] == '27.50' and r[0]['discount_pct'] == '60.00', f"Intern DG ud fra kostpris 144,51 og salgspris ({r[0]['dg_calc']})")
old = app.calculate([dict(base[0], list_usd=''), base[1]], '20', '6.5', 'USD')
check(r[1]['sales_usd'] == old[1]['sales_usd'] == '125.00' and r[1]['discount_pct'] == '' and r[1]['list_currency'] == '',
      'Linje uden rabat og listepris: DG-beregning som hidtil (100 / 0,8 = 125)')
dg = app.calculate([base[0]], '20', '6.5', 'DKK')[0]
check(dg['sales_usd'] == '180.64' and dg['discount_pct'] == '63.75' and dg['list_currency'] == '3239.02',
      f"Med listepris men uden rabat: DG gælder, rabatten vises afledt ({dg['sales_usd']}, {dg['discount_pct']} %)")
dk = app.calculate([dict(base[0], discount='60')], '20', '6.5', 'DKK')[0]
check(dk['list_currency'] == '3239.02' and dk['sales_currency'] == '1295.61', 'Listepris og salgspris omregnes med samme kurs')
for bad, txt in ((dict(base[0], discount='100'), 'mellem 0 og 99,99'), (dict(base[0], discount='-1'), 'mellem 0 og 99,99'),
                 (dict(base[0], discount='x'), 'tal'), (dict(base[1], discount='10'), 'listepris')):
    try: app.calculate([bad], '20', '6.5'); ok = False
    except ValueError as e: ok = txt in str(e)
    check(ok, f'Afvises: rabat {bad["discount"]!r} {"uden listepris" if not bad["list_usd"] else ""}')
check('discount' not in app.calculate([dict(base[0], discount='')], '20', '6.5')[0], 'Tom rabat = DG-beregning')

print('2b) Rabatten valideres på den værdi, der gemmes (review AFL-135-2):')
for d, want in (('99.99', ('99.99', '0.05')), ('60.000', ('60.00', '199.32')), ('0', ('0.00', '498.31'))):
    x = app.calculate([dict(base[0], discount=d)], '20', '6.5', 'USD')[0]
    check((x['discount'], x['sales_currency']) == want, f'Rabat {d!r} godkendes ({x["discount"]}, {x["sales_currency"]})')
for d in ('99.994', '99.995', '99.999', '100.00', '1e3', 'NaN', 'Infinity'):
    try: app.calculate([dict(base[0], discount=d)], '20', '6.5'); ok = False
    except ValueError as e: ok = 'Rabat' in str(e)
    check(ok, f'Rabat {d!r} afvises (aldrig afrundet til 100 % og salgspris 0)')

print('2c) Antal > 1: Prorated List Price er linjens samlede listepris (bekræftet 26-10-2026 på en rigtig fil):')
q3 = {'product': 'C9300-48P', 'serial': 'FOCP0004', 'instance': '889004', 'qty': '3', 'service': 'C4P', 'major_minor': 'Major',
      'net_usd': '433.53', 'list_usd': '1494.93', 'discount': '60'}
x = app.calculate([q3], '20', '6.5', 'USD')[0]
check(x['sales_usd'] == '597.97' and x['list_currency'] == '1494.93' and x['dg_calc'] == '27.50',
      f"1494,93 × (1 − 60 %) = 597,97 for hele linjen – listeprisen ganges ikke med antal; DG som ved antal 1 ({x['sales_usd']}, {x['dg_calc']} %)")
check(app.money(D(x['sales_usd']) / 3) == D('199.32'), 'Enhedspris i kundetilbuddet = linjetotal / antal (199,32)')

print('3) Kundefiler: aldrig kostpris, DG, Ciscos rabat eller rabatbeløb:')
lines = [dict(x, excluded=False) for x in app.calculate([dict(base[0], discount='60'), base[1]], '20', '6.5', 'DKK')]
def quote(**kw):
    q = {'id': 1, 'kind': 'renewal', 'name': 'TESTKUNDE LISTE A/S', 'draft': 'KL-8989', 'version': 1, 'debtor_number': '99001', 'created': '2026-10-26T10:00:00',
         'currency': 'DKK', 'language': 'da', 'fx': '6.5', 'fx_date': '2026-10-26', 'price_protection': '', 'lines': json.dumps(lines),
         'include_cost': 0, 'show_list': 0}
    q.update(kw); return q
COST = ['144.51', '144,51', '939.32', '939,32', '100.00', '650.00', 'Kostpris', 'Cost price', 'Cost/unit', 'net_usd', 'DG', 'Dækningsgrad',
        '27.5', '27,5', '1943.41', '1943,41', '1943.4', 'Cisco-rabat', 'Rabatbeløb', 'Discount amount', '71']
def xlsx_check(q, label, want_list):
    b = app.make_customer_xlsx(q); z = zipfile.ZipFile(io.BytesIO(b))
    names = z.namelist(); raw = b''.join(z.read(n) for n in names).decode('utf-8', 'replace')
    wb = openpyxl.load_workbook(io.BytesIO(b)); sh = wb.worksheets[0]
    head = [c.value for c in sh[11]]; cells = [c.value for row in sh.iter_rows() for c in row if c.value is not None]
    text = ' '.join(str(v) for v in cells)
    leaks = [w for w in COST if w in text or (len(w) > 4 and w in raw)]
    check(not leaks, f'{label}: ingen kostpris/DG/rabatbeløb i celler eller filens XML ({leaks})')
    check(len(wb.worksheets) == 1 and not wb.defined_names and not any(sh.column_dimensions[k].hidden for k in sh.column_dimensions)
          and not any(sh.row_dimensions[k].hidden for k in sh.row_dimensions), f'{label}: én fane, ingen skjulte kolonner/rækker eller navne')
    check(not any(isinstance(v, str) and v.startswith('=') for v in cells) and '<f>' not in raw, f'{label}: ingen formler')
    has = 'Prorated List Price (DKK)' in head and ('Rabat %' in head or 'Discount %' in head)
    check(has == want_list, f'{label}: listepris/rabat {"med" if want_list else "ikke med"} ({head[8:]})')
    return sh, head
sh, head = xlsx_check(quote(), 'Standard (fra)', False)
check(len(head) == 11, f'Standard: 11 kolonner som før ({len(head)})')
sh, head = xlsx_check(quote(include_cost=1), 'Gammelt "Medtag kostpriser" (include_cost=1)', False)
check(len(head) == 11, 'include_cost=1 giver ingen ekstra kolonner efter opdateringen')
sh, head = xlsx_check(quote(show_list=1), 'Vis listepris og rabat', True)
row = [c.value for c in sh[12]]; row2 = [c.value for c in sh[13]]
check(head[8:] == ['Antal', 'Prorated List Price (DKK)', 'Rabat %', 'Enhedspris (DKK)', 'Linjetotal (DKK)'], f'Kolonnerækkefølge ({head[8:]})')
check(row[9:13] == [3239.02, 60.0, 1295.61, 1295.61], f'Linje 1: listepris, rabat og salgspris ({row[9:13]})')
check(row2[9:11] == [None, None] and row2[12] == 812.5, f'Linje uden listepris: tomme felter, salgspris som hidtil ({row2[9:13]})')
check([c.value for c in sh[15]][12] == 2108.11, 'Total i sidste kolonne')
xlsx_check(quote(show_list=1, include_cost=1), 'Begge felter sat', True)
sh, head = xlsx_check(quote(show_list=1, kind='ea'), 'EA-tilbud med show_list i databasen', False)
en = xlsx_check(quote(show_list=1, language='en'), 'Engelsk', True)[1]
check('Discount %' in en, 'Engelsk overskrift "Discount %"')

print('4) PDF:')
h, v = app.list_columns(quote(show_list=1), lines)
check(h == ['Prorated List Price (DKK)', 'Rabat %'] and [[str(a) if a is not None else None, str(b) if b is not None else None] for a, b in v] == [['3239.02', '60.00'], [None, None]],
      f'PDF-kolonner (samme funktion som make_pdf) ({h}, {v})')
check(app.list_columns(quote(include_cost=1), lines)[0] == [] and app.list_columns(quote(show_list=1, kind='ea'), lines)[0] == [], 'PDF: intet ekstra for include_cost=1 eller EA')
try:
    import reportlab, pypdf  # noqa: F401
    for q, label, want in ((quote(), 'standard', False), (quote(include_cost=1), 'include_cost=1', False), (quote(show_list=1), 'med valget', True)):
        b = app.make_pdf(q); rd = pypdf.PdfReader(io.BytesIO(b))
        t = re.sub(r'\s+', ' ', '\n'.join(p.extract_text() or '' for p in rd.pages)); meta = json.dumps({k: str(x) for k, x in (rd.metadata or {}).items()})
        leaks = [w for w in COST if w in t or w in meta]
        check(not leaks, f'PDF {label}: ingen kostpris/DG/rabatbeløb i tekst eller metadata ({leaks})')
        check(('Prorated List Price' in t and '3.239,02' in t and '60,00 %' in t and '1.295,61' in t) == want, f'PDF {label}: listepris og rabat {"med" if want else "ikke med"}')
except ImportError:
    print('  (reportlab/pypdf mangler – PDF-teksten kontrolleres kun via list_columns)')

print('5) Log: feltet hedder "vis listepris og rabat" – intet om kostpris:')
sm = app.quote_summary(quote(show_list=1, include_cost=1))
check(sm.get('vis listepris og rabat') == 'ja' and not any('kost' in k for k in sm), f'quote_summary ({sorted(sm)})')

print('RESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
