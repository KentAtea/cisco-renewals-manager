"""#291 (v1.57.0): Beregning HW Support – Step 1 (uden server).

Kontrollerer på den opdigtede fil testdata/ib_assessment_291.xlsx (issuets eksempel) og varianter af den:
* fanerne Beregning · <Ciscos fane> · Parameter i den rækkefølge; Ciscos fane med samme navn og uændret indhold
  (værdier, typer, talformater, flettede celler);
* fanen Beregning: Ciscos overskrifter i række 1 med filter og låst række, alle linjer med uændrede værdier og typer,
  de tre gule kolonner med teamets navne lige efter Extended Net Price og rigtige Excel-formler med linjens egen rabat;
* Parameter: den navngivne celle Uplift (Parameter!B3) = 10 %, datavalidering 0–99 % med beskeden, "Intern – indeholder kostpriser";
* tallene (acceptkriterie 3–5): TEST-SW-24 = 30,00 / 33,33 / 2.000,00, TEST-SW-8 = 40 md / 133,33, pris 0 = 0 uden fejlværdi,
  anden Price UOM og pris uden UOM = "kan ikke beregnes" (og antallet til siden);
* kontrolsummen (acceptkriterie 6): kostpris for perioden − kreditter = Extended Net Price = IB Assessment Net Amount (3.220,00);
* uplift 5 % i Excel: TEST-SW-24 = 31,58 / 1.894,74 – genberegnet med LibreOffice, når det findes (ellers springes kun dét over);
* afvisninger uden fil: forkert filtype, flere faner, overskrifter ikke fundet, én/flere manglende kolonner (navngivet),
  intet IB Assessment Number, ingen linjer; filnavnet med dagens dato og IB Assessment Number.
Kun opdigtede data. Kør fra repo-roden: python tests/hwcalc_291_test.py"""
import datetime
import io
import os
import shutil
import subprocess
import sys
import tempfile

sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
sys.path.insert(0, os.path.abspath('tests'))
import openpyxl   # noqa: E402
import hwcalc   # noqa: E402
from hwcalc_291_data import ib_file, EXAMPLE, HEAD, NET_AMOUNT, CREDITS   # noqa: E402

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
TODAY = datetime.date(2026, 11, 10)
RAW = open('testdata/ib_assessment_291.xlsx', 'rb').read()
_cells = lambda raw: [[c.value for c in row] for row in openpyxl.load_workbook(io.BytesIO(raw)).worksheets[0].iter_rows()]
check(_cells(RAW) == _cells(ib_file()), 'testdata/ib_assessment_291.xlsx er den opdigtede fil fra tests/hwcalc_291_data.py')

print('1) Filen laves:')
name, blob, info = hwcalc.build(RAW, TODAY)
check(name == 'Beregning HW Support 10.11.2026_123456789.xlsx', f'Filnavn med dagens dato og IB Assessment Number ({name})')
check(info == {'lines': 4, 'cannot': 0}, f'4 linjer, ingen "kan ikke beregnes" ({info})')
wb = openpyxl.load_workbook(io.BytesIO(blob))
wv = openpyxl.load_workbook(io.BytesIO(blob), data_only=True)
src = openpyxl.load_workbook(io.BytesIO(RAW))
check(wb.sheetnames == ['Beregning', '123456789', 'Parameter'], f'Fanerne i rækkefølgen Beregning · Ciscos fane · Parameter ({wb.sheetnames})')
check(wb.active.title == 'Beregning', 'Filen åbner på Beregning')

print('2) Ciscos originale fane er uændret:')
so, co = src.worksheets[0], wb['123456789']
same = all((so.cell(r, c).value, so.cell(r, c).data_type, so.cell(r, c).number_format) ==
           (co.cell(r, c).value, co.cell(r, c).data_type, co.cell(r, c).number_format)
           for r in range(1, so.max_row + 1) for c in range(1, so.max_column + 1))
check(same and (so.max_row, so.max_column) == (co.max_row, co.max_column), 'Alle celler med samme værdi, type og talformat')
check(sorted(map(str, so.merged_cells.ranges)) == sorted(map(str, co.merged_cells.ranges)) == ['B1:F1'], 'Flettede celler bevaret')
check(co['B4'].font.bold and co['B4'].fill.fgColor.rgb.endswith('DDEBF7'), 'Ciscos skrift og fyldfarve bevaret i infoblokken')
check(abs((co.column_dimensions['B'].width or 0) - 34) < 1, 'Kolonnebredde bevaret')

print('3) Fanen Beregning:')
ws, wvs = wb['Beregning'], wv['Beregning']
heads = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
i = HEAD.index('Extended Net Price')
check(heads == HEAD[:i + 1] + list(hwcalc.NEW_COLS) + HEAD[i + 1:], 'Ciscos overskrifter i række 1 og de tre nye lige efter Extended Net Price')
check(all(ws.cell(1, c).font.bold for c in range(1, ws.max_column + 1)), 'Overskrifterne er fede')
check(ws.auto_filter.ref == f'A1:{hwcalc.col_letter(ws.max_column - 1)}5', f'Filter på hele overskriftsrækken ({ws.auto_filter.ref})')
check(ws.freeze_panes == 'A2', 'Første række er låst')
K = i + 2   # 1-baseret kolonne for Kost pris pr måned
check(all(ws.cell(1, K + k).fill.fgColor.rgb.endswith('F6BD18') for k in range(3)), 'De tre overskrifter er gule (Ateas gul)')
check(all(ws.cell(r, K + k).fill.fgColor.rgb.endswith('FEF5DC') and ws.cell(r, K + k).number_format == '#,##0.00'
          for r in range(2, 6) for k in range(3)), 'Cellerne er lysegule med talformat #,##0.00')
hr = 30
ok = True
for r in range(2, 6):
    for c, h in enumerate(HEAD, 1):
        a, b = so.cell(hr + r - 1, c), ws.cell(r, c if c <= i + 1 else c + 3)
        if (a.value, a.data_type) != (b.value, b.data_type) or (a.is_date != b.is_date):
            ok = False
            print('     forskel', r, h, a.value, b.value)
check(ok and ws.max_row == 5, 'Alle 4 linjer med uændrede værdier og typer (også datoer som datoer)')
f24 = [ws.cell(2, K + k).value for k in range(3)]
L = lambda h: hwcalc.col_letter(HEAD.index(h) + (0 if HEAD.index(h) <= i else 3))
check(f24[0] == f'=IF(IFERROR({L("Unit List Price")}2*1,0)=0,0,IF(TRIM({L("Price UOM")}2)="Annual",'
      f'{L("Unit List Price")}2*(1-{L("Total Discounts")}2/100)/12,"kan ikke beregnes"))',
      f'Kost pris pr måned er en formel med linjens egen rabat ({f24[0]})')
check('Uplift' in f24[1] and f24[1].startswith('='), f'Salgspris pr. måned henviser til den navngivne celle Uplift ({f24[1]})')
check(L('Prorated List Price') + '2' in f24[2] and L('Quantity') + '2' in f24[2], f'Salgspris for perioden bruger linjens periode og antal ({f24[2]})')
vals = [[wvs.cell(r, K + k).value for k in range(3)] for r in range(2, 6)]
R2 = lambda v: round(v, 2) if isinstance(v, float) else v
check([R2(x) for x in vals[0]] == [30.0, 33.33, 2000.0], f'TEST-SW-24 = 30,00 · 33,33 · 2.000,00 ({vals[0]})')
check([R2(x) for x in vals[1]] == [3.0, 3.33, 133.33], f'TEST-SW-8 (40 md) = 3,00 · 3,33 · 133,33 ({vals[1]})')
check([R2(x) for x in vals[2]] == [30.0, 33.33, 2000.0], f'TEST-SW-48: kreditten trækkes ikke fra månedsprisen ({vals[2]})')
check(vals[3] == [0, 0, 0], f'TEST-SW-0: pris 0 giver 0 uden fejlværdi ({vals[3]})')

print('4) Kontrolsum (acceptkriterie 6):')
cost_period, credits, net = 0.0, 0.0, 0.0
for r in range(2, 6):
    g = lambda h: ws.cell(r, HEAD.index(h) + 1 + (0 if HEAD.index(h) <= i else 3)).value or 0
    months = g('Prorated List Price') / (g('Unit List Price') * g('Quantity')) * 12 if g('Unit List Price') else 0
    cost_period += (wvs.cell(r, K).value or 0) * months * g('Quantity')
    credits += sum(g(h) for h in CREDITS)
    net += g('Extended Net Price')
check(abs(cost_period - credits - net) < 0.005 and abs(net - NET_AMOUNT) < 0.005,
      f'Kostpris for perioden − kreditter = Extended Net Price = IB Assessment Net Amount ({cost_period:.2f} − {credits:.2f} = {net:.2f} = {NET_AMOUNT:.2f})')

print('5) Parameter:')
wp = wb['Parameter']
check(wp['A1'].value == 'Intern – indeholder kostpriser' and wp['A3'].value == 'Uplift (dækningsgrad) %' and wp['B3'].value == 0.1,
      'Intern-mærket, etiketten og uplift-cellen = 10 %')
dn = wb.defined_names.get('Uplift')
check(dn is not None and dn.attr_text.replace("'", '') == 'Parameter!$B$3', 'Navngivet celle Uplift = Parameter!B3')
dv = wp.data_validations.dataValidation
check(len(dv) == 1 and str(dv[0].sqref) == 'B3' and dv[0].type == 'decimal' and dv[0].operator in (None, 'between')
      and float(dv[0].formula1) == 0 and float(dv[0].formula2) == 0.99 and dv[0].error == 'Skriv en dækningsgrad mellem 0 og 99 %.',
      'Uplift-cellen tager kun imod 0–99 % med Excels egen besked')
check('kostpris ÷ (1 − dækningsgrad)' in (wp['A4'].value or ''), 'Kort forklaring står under cellen')

print('6) Uplift ændres i Excel (genberegning):')
soffice = shutil.which('soffice') or shutil.which('libreoffice')
if not soffice:
    print('  (springes over: LibreOffice findes ikke på denne maskine – formlernes tekst er kontrolleret i afsnit 3)')
else:
    tmp = tempfile.mkdtemp()
    try:
        for up, want24 in ((0.10, [30.0, 33.33, 2000.0]), (0.05, [30.0, 31.58, 1894.74])):
            w2 = openpyxl.load_workbook(io.BytesIO(blob))
            w2['Parameter']['B3'] = up
            pin = os.path.join(tmp, f'in{int(up * 100)}.xlsx')
            w2.save(pin)
            subprocess.run([soffice, '--headless', '--calc', '--convert-to', 'xlsx:Calc MS Excel 2007 XML', '--outdir',
                            os.path.join(tmp, 'out'), pin], capture_output=True, timeout=180)
            res = openpyxl.load_workbook(os.path.join(tmp, 'out', os.path.basename(pin)), data_only=True)['Beregning']
            got = [[R2(float(res.cell(r, K + k).value)) for k in range(3)] for r in range(2, 6)]
            check(got[0] == want24, f'Uplift {int(up * 100)} %: TEST-SW-24 = {want24} ({got[0]})')
            if up == 0.10:
                check(got[1] == [3.0, 3.33, 133.33] and got[3] == [0.0, 0.0, 0.0], f'Uplift 10 %: TEST-SW-8 og TEST-SW-0 ({got[1]}, {got[3]})')
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

print('7) "kan ikke beregnes" og andre linjer:')
lines = EXAMPLE + [('TEST-SW-M', 'Major', 'Monthly', 50.0, 10, 600.0, (0, 0, 0), 50.0, datetime.date(2028, 12, 31)),
                   ('TEST-SW-U', 'Major', '', 100.0, 10, 100.0, (0, 0, 0), 90.0, datetime.date(2027, 12, 31)),
                   ('TEST-SW-Z', 'Minor', '', 0.0, 0, 0.0, (0, 0, 0), 0.0, datetime.date(2027, 12, 31)),
                   ('TEST-SW-MIN', 'Minor', 'annual', 240.0, 50, 240.0, (0, 0, 0), 120.0, datetime.date(2027, 12, 31))]
n2, b2, info2 = hwcalc.build(ib_file(lines), TODAY)
check(info2 == {'lines': 8, 'cannot': 2}, f'2 linjer kan ikke beregnes (Monthly og pris uden UOM) ({info2})')
w2 = openpyxl.load_workbook(io.BytesIO(b2), data_only=True)['Beregning']
check([w2.cell(6, K + k).value for k in range(3)] == [hwcalc.CANNOT] * 3, 'Monthly: "kan ikke beregnes" i alle tre kolonner')
check([w2.cell(7, K + k).value for k in range(3)] == [hwcalc.CANNOT] * 3, 'Pris uden UOM: "kan ikke beregnes"')
check([w2.cell(8, K + k).value for k in range(3)] == [0, 0, 0], 'Pris 0 uden UOM: 0 (ingen fejlværdi)')
check([R2(w2.cell(9, K + k).value) for k in range(3)] == [10.0, 11.11, 133.33], 'Minor-linje med pris regnes med (rabat 50 %, 12 md)')
n3, b3, _ = hwcalc.build(ib_file(EXAMPLE, qty=2, discount_text=True), TODAY)
w3 = openpyxl.load_workbook(io.BytesIO(b3), data_only=True)['Beregning']
check([R2(w3.cell(2, K + k).value) for k in range(3)] == [30.0, 33.33, 2000.0],
      'Antal 2 og rabat som tekst: Prorated List Price gælder hele linjen (60 md, 2.000,00)')

print('8) Afvisninger – ingen fil:')
def rejects(raw, want, label):
    try:
        hwcalc.build(raw, TODAY)
        check(False, f'{label}: blev ikke afvist')
    except hwcalc.HwError as e:
        check(str(e).startswith(want), f'{label}: "{e.title}"')
rejects(b'Product Number;Extended Net Price\n', 'Filen kan ikke bruges.', 'CSV-fil')
rejects(b'', 'Filen kan ikke bruges.', 'Tom fil')
rejects(b'%PDF-1.4 opdigtet', 'Filen kan ikke bruges.', 'PDF-fil')
rejects(ib_file(extra_sheet=True), 'Filen har flere faner.', 'Fil med flere faner')
rejects(ib_file(head=['Product Number', 'Product Description', 'Service Level', 'End Customer Name']),
        'Det ligner ikke en IB Assessment-fil fra Cisco.', 'Overskriftsrækken findes ikke (ingen af beregningens kolonner)')
# review AFL-296-2, P2: en manglende Extended Net Price nævnes ved navn – også sammen med en anden påkrævet kolonne
rejects(ib_file(head=[h if h != 'Extended Net Price' else 'Net' for h in HEAD]), 'Filen mangler kolonnen "Extended Net Price".',
        'Manglende Extended Net Price (P2)')
rejects(ib_file(head=[h for h in HEAD if h not in ('Extended Net Price', 'Quantity')]),
        'Filen mangler kolonnerne "Quantity" og "Extended Net Price".', 'Manglende Extended Net Price og Quantity (P2)')
rejects(ib_file(head=[h for h in HEAD if h != 'Unit List Price']), 'Filen mangler kolonnen "Unit List Price".', 'Én manglende kolonne')
rejects(ib_file(head=[h for h in HEAD if h not in ('Total Discounts', 'Price UOM')]),
        'Filen mangler kolonnerne "Total Discounts" og "Price UOM".', 'To manglende kolonner')
rejects(ib_file(ib=''), 'Filen mangler IB Assessment Number øverst.', 'Intet IB Assessment Number')
rejects(ib_file([]), 'Filen har ingen linjer.', 'Ingen linjer')
try:
    hwcalc.build(ib_file(head=[h for h in HEAD if h != 'Quantity']), TODAY)
except hwcalc.HwError as e:
    check(e.hint.startswith('Den skal bruges til beregningen.'), 'Beskedens anden linje siger, hvad man gør')

print('9) Andre placeringer og navne:')
n4, b4, i4 = hwcalc.build(ib_file(header_row=12, sheet='987654321', ib='987654321',
                                  head=['Product Number', 'Extended Net Price', 'Quantity', 'Unit List Price', 'Prorated List Price (USD)',
                                        'Total Discounts', 'Price UOM']), TODAY)
w4 = openpyxl.load_workbook(io.BytesIO(b4))
check(n4.endswith('_987654321.xlsx') and w4.sheetnames == ['Beregning', '987654321', 'Parameter'] and i4['lines'] == 4,
      'Overskrifter findes på navn (anden række og rækkefølge, "Prorated List Price (USD)")')
check([w4['Beregning'].cell(1, c).value for c in range(2, 6)] == ['Extended Net Price', *hwcalc.NEW_COLS],
      'De nye kolonner står lige efter Extended Net Price, også når den er kolonne B')

print('10) Ciscos fane er uændret – også formler, datosystem 1904, kanter og skjulte rækker (review AFL-296-2, P1):')
import zipfile, re as _re
from openpyxl.styles import Border, Side
from openpyxl.utils.datetime import CALENDAR_MAC_1904
zs, zo = zipfile.ZipFile(io.BytesIO(RAW)), zipfile.ZipFile(io.BytesIO(blob))
strip = lambda x: _re.sub(rb'\s+tabSelected="(1|true)"', b'', x)
same_parts = [n for n in zs.namelist() if n not in ('[Content_Types].xml', 'xl/workbook.xml', 'xl/_rels/workbook.xml.rels', 'xl/styles.xml')]
check(all((strip(zs.read(n)) if n.startswith('xl/worksheets/') else zs.read(n)) ==
          (strip(zo.read(n)) if n.startswith('xl/worksheets/') else zo.read(n)) for n in same_parts),
      f'Alle Ciscos dele (fanen, delte tekster, egenskaber …) er byte for byte uændrede – fanen kun uden "valgt fane" ({len(same_parts)} dele)')
st_src, st_out = zs.read('xl/styles.xml').decode(), zo.read('xl/styles.xml').decode()
xfs = lambda x: _re.findall(r'<xf\b[^>]*?(?:/>|>.*?</xf>)', _re.search(r'<cellXfs[^>]*>(.*?)</cellXfs>', x, _re.S).group(1), _re.S)
check(xfs(st_out)[:len(xfs(st_src))] == xfs(st_src), "Ciscos celleformater står uændret først i styles.xml (nye formater tilføjes sidst)")

def via_openpyxl(change, epoch=None):
    w = openpyxl.load_workbook(io.BytesIO(RAW))
    change(w.worksheets[0])
    if epoch:
        w.epoch = epoch
    b = io.BytesIO(); w.save(b); return b.getvalue()
def lo_values(raw, cells):
    """Genberegn med LibreOffice og læs (fane, celle)-værdier; None, hvis LibreOffice ikke findes."""
    if not soffice:
        return None
    tmp = tempfile.mkdtemp()
    try:
        pin = os.path.join(tmp, 'x.xlsx'); open(pin, 'wb').write(raw)
        subprocess.run([soffice, '--headless', '--calc', '--convert-to', 'xlsx:Calc MS Excel 2007 XML', '--outdir', os.path.join(tmp, 'o'), pin],
                       capture_output=True, timeout=180)
        w = openpyxl.load_workbook(os.path.join(tmp, 'o', 'x.xlsx'), data_only=True)
        return [w[sh][c].value for sh, c in cells]
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
KC = [hwcalc.col_letter(K - 1 + k) for k in range(3)]   # kolonnerne R, S, T i Beregning

# a) Unit List Price som formel UDEN beregnet værdi (openpyxl gemmer ingen værdi)
def f_nocache(ws): ws['K31'] = '=600*2'
raw_a = via_openpyxl(f_nocache)
na, ba, ia = hwcalc.build(raw_a, TODAY)
wa, wav = openpyxl.load_workbook(io.BytesIO(ba)), openpyxl.load_workbook(io.BytesIO(ba), data_only=True)
check(wa['123456789']['K31'].value == '=600*2', f"Formel uden værdi: formlen står uændret i Ciscos fane ({wa['123456789']['K31'].value})")
check(wa['Beregning']['K2'].value == "='123456789'!K31", f"Beregning: cellen henviser til Ciscos celle – intet fast tal ({wa['Beregning']['K2'].value})")
check([wav['Beregning'][c + '2'].value for c in KC] == [None, None, None] and wa['Beregning'][KC[0] + '2'].value.startswith('=IF('),
      'De tre nye kolonner har formler uden gemt tal – ingen tavse 0-priser (Excel regner dem ved åbning)')
check(_re.search(rb'fullCalcOnLoad="1"', zipfile.ZipFile(io.BytesIO(ba)).read('xl/workbook.xml')) is not None,
      'Projektmappen beder Excel regne alle formler igen ved åbning')
got = lo_values(ba, [('Beregning', 'K2')] + [('Beregning', c + '2') for c in KC])
if got is None:
    print('  (genberegning med LibreOffice springes over – LibreOffice findes ikke)')
else:
    check([R2(float(x)) for x in got] == [1200.0, 30.0, 33.33, 2000.0], f'Genberegnet: 1.200 → 30,00 · 33,33 · 2.000,00 ({got})')

# b) formel MED beregnet værdi (som Excel gemmer den)
def ib_with_cached():
    import xlsxwriter
    b = io.BytesIO(); w = xlsxwriter.Workbook(b, {'in_memory': True}); s_ = w.add_worksheet('123456789')
    s_.write_string(3, 1, 'IB Assessment Number'); s_.write_number(3, 2, 123456789)
    for c, h in enumerate(HEAD): s_.write_string(29, c, h)
    row = {'Product Number': 'TEST-SW-24', 'Quantity': 1, 'Price UOM': 'Annual', 'Total Discounts': 70, 'Prorated List Price': 6000,
           'Extended Net Price': 1800}
    for c, h in enumerate(HEAD):
        if h == 'Unit List Price': s_.write_formula(30, c, '=600*2', None, 1200)
        elif h in row: (s_.write_number if isinstance(row[h], (int, float)) else s_.write_string)(30, c, row[h])
    w.close(); return b.getvalue()
nb, bb, ib_ = hwcalc.build(ib_with_cached(), TODAY)
wb_, wbv = openpyxl.load_workbook(io.BytesIO(bb)), openpyxl.load_workbook(io.BytesIO(bb), data_only=True)
check(wb_['123456789']['K31'].value == '=600*2' and wbv['123456789']['K31'].value == 1200, 'Formel med værdi: formel og værdi bevaret i Ciscos fane')
check(wb_['Beregning']['K2'].value == "='123456789'!K31" and wbv['Beregning']['K2'].value == 1200
      and [R2(wbv['Beregning'][c + '2'].value) for c in KC] == [30.0, 33.33, 2000.0],
      'Beregning: henvisning med samme værdi (1.200) og de rigtige tal 30,00 · 33,33 · 2.000,00 – ikke et fast tal')

# c) datosystem 1904
raw_c = via_openpyxl(lambda ws: None, epoch=CALENDAR_MAC_1904)
nc, bc, ic = hwcalc.build(raw_c, TODAY)
wc_ = openpyxl.load_workbook(io.BytesIO(bc))
check(b'date1904="1"' in zipfile.ZipFile(io.BytesIO(bc)).read('xl/workbook.xml') or b"date1904='1'" in zipfile.ZipFile(io.BytesIO(bc)).read('xl/workbook.xml')
      or b'date1904="true"' in zipfile.ZipFile(io.BytesIO(bc)).read('xl/workbook.xml'), 'Datosystemet 1904 er bevaret i projektmappen')
check(wc_['123456789']['G31'].value == datetime.datetime(2027, 1, 1) and wc_['Beregning']['G2'].value == datetime.datetime(2027, 1, 1),
      f"1904: Start Date er 01-01-2027 i både Ciscos fane og Beregning ({wc_['123456789']['G31'].value}, {wc_['Beregning']['G2'].value})")
got = lo_values(bc, [('Beregning', 'G2'), ('123456789', 'G31')])
if got is not None:
    check(got == [datetime.datetime(2027, 1, 1)] * 2, f'1904 genberegnet i LibreOffice: samme dato ({got})')

# d) tynd kant og skjult række
def f_border(ws):
    ws['K31'].border = Border(left=Side(style='thin'), bottom=Side(style='thin'))
    ws.row_dimensions[32].hidden = True
nd, bd, idd = hwcalc.build(via_openpyxl(f_border), TODAY)
wd = openpyxl.load_workbook(io.BytesIO(bd))['123456789']
check(wd['K31'].border.left.style == 'thin' and wd['K31'].border.bottom.style == 'thin' and wd.row_dimensions[32].hidden,
      'Tynd cellekant og skjult række er bevaret i Ciscos fane')
check(idd['lines'] == 4, 'Den skjulte række er stadig en linje i Beregning')

print('11) Gyldige XML-varianter: tomme selvlukkende elementer og præfiks (review AFL-296-4):')
import xml.etree.ElementTree as _ET
def rezip(raw, fix):
    """Kopi af pakken, hvor fix(navn, tekst) må ændre XML-delene."""
    zi, out = zipfile.ZipFile(io.BytesIO(raw)), io.BytesIO()
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zw:
        for n in zi.namelist():
            d = zi.read(n)
            if n.endswith(('.xml', '.rels')):
                d = fix(n, d.decode('utf-8')).encode('utf-8')
            zw.writestr(n, d)
    return out.getvalue()
def no_numfmts(n, x):
    """Kun indbyggede talformater: <numFmts count="0"/> og cellernes egne formater erstattet af indbyggede (14 = dato, 4 = beløb)."""
    if n != 'xl/styles.xml':
        return x
    ids = _re.findall(r'<numFmt [^>]*numFmtId="(\d+)"[^>]*formatCode="([^"]*)"', x)
    for i, code in ids:
        x = x.replace(f'numFmtId="{i}"', 'numFmtId="14"' if 'yy' in code else 'numFmtId="4"')
    return _re.sub(r'<numFmts\b[^>]*>.*?</numFmts>', '<numFmts count="0"/>', x, flags=_re.S)
prefixed = lambda n, x: _ET.tostring(_ET.fromstring(x), encoding='unicode')   # samme XML, men med ns0:/ns1:-præfiks
def check_out(raw, label):
    try:
        nm, b, inf = hwcalc.build(raw, TODAY)
    except Exception as e:
        check(False, f'{label}: filen kunne ikke laves ({type(e).__name__}: {e})'); return
    try:
        w = openpyxl.load_workbook(io.BytesIO(b)); wv = openpyxl.load_workbook(io.BytesIO(b), data_only=True)
    except Exception as e:
        check(False, f'{label}: filen kan ikke åbnes igen ({type(e).__name__}: {e})'); return
    zo_ = zipfile.ZipFile(io.BytesIO(b))
    rels_ = zo_.read('xl/_rels/workbook.xml.rels').decode(); ct_ = zo_.read('[Content_Types].xml').decode()
    ok = (w.sheetnames == ['Beregning', '123456789', 'Parameter'] and 'hwcalc_beregning.xml' in rels_ and 'hwcalc_parameter.xml' in rels_
          and '/xl/worksheets/hwcalc_beregning.xml' in ct_ and '/xl/worksheets/hwcalc_parameter.xml' in ct_
          and [R2(wv['Beregning'][c + '2'].value) for c in KC] == [30.0, 33.33, 2000.0] and wv['Parameter']['B3'].value == 0.1
          and w['Parameter']['B3'].number_format == '0 %' and wv['123456789']['A31'].value == 'TEST-SW-24')
    check(ok, f'{label}: alle tre faner åbnes, relationer og indholdstyper findes, tallene og 0 %-formatet er rigtige')
    got = lo_values(b, [('Beregning', c + '2') for c in KC] + [('Beregning', 'G2')])
    if got is not None:
        check([R2(float(x)) for x in got[:3]] == [30.0, 33.33, 2000.0] and got[3] == datetime.datetime(2027, 1, 1),
              f'{label}: genberegnet i LibreOffice ({got})')
raw_nf = rezip(RAW, no_numfmts)
check(b'<numFmts count="0"/>' in zipfile.ZipFile(io.BytesIO(raw_nf)).read('xl/styles.xml') and openpyxl.load_workbook(io.BytesIO(raw_nf)) is not None,
      'Testfil: styles.xml med <numFmts count="0"/> (kun indbyggede formater) kan åbnes')
check_out(raw_nf, 'Tomt <numFmts count="0"/>')
check_out(rezip(raw_nf, prefixed), 'Tomt <ns0:numFmts count="0"/> med præfiks')
raw_pr = rezip(RAW, lambda n, x: prefixed(n, x) if n in ('xl/_rels/workbook.xml.rels', '[Content_Types].xml') else x)
check(b'ns0:Relationships' in zipfile.ZipFile(io.BytesIO(raw_pr)).read('xl/_rels/workbook.xml.rels'), 'Testfil: relationer og indholdstyper med ns0-præfiks')
check_out(raw_pr, 'Præfikserede relationer og indholdstyper')
check_out(rezip(RAW, prefixed), 'Alle XML-dele med præfiks')
def with_calcchain(n, x):
    if n == 'xl/_rels/workbook.xml.rels':
        x = x.replace('</ns0:Relationships>', '<ns0:Relationship Id="rIdCc" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                      'relationships/calcChain" Target="calcChain.xml"></ns0:Relationship></ns0:Relationships>')
    if n == '[Content_Types].xml':
        x = x.replace('</ns0:Types>', '<ns0:Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-'
                      'officedocument.spreadsheetml.calcChain+xml"/></ns0:Types>')
    return x
raw_cc = rezip(raw_pr, with_calcchain)
_zc = zipfile.ZipFile(io.BytesIO(hwcalc.build(raw_cc, TODAY)[1]))
check('calcChain' not in _zc.read('xl/_rels/workbook.xml.rels').decode() and 'calcChain' not in _zc.read('[Content_Types].xml').decode(),
      'Præfikseret henvisning til Excels beregningskæde (også som tomt par) fjernes')

print('12) Excels beregningskæde fjernes i alle skrivemåder (review AFL-296-6):')
def with_real_calcchain(prefixed_xml, pair):
    """Inputfil med formel i K31 og en rigtig xl/calcChain.xml; relation og indholdstype som selvlukkende eller tomt par,
    med eller uden præfiks."""
    base = via_openpyxl(f_nocache)
    if prefixed_xml:
        base = rezip(base, lambda n, x: prefixed(n, x) if n in ('xl/_rels/workbook.xml.rels', '[Content_Types].xml') else x)
    zi, out = zipfile.ZipFile(io.BytesIO(base)), io.BytesIO()
    q = 'ns0:' if prefixed_xml else ''
    rel = (f'<{q}Relationship Id="rIdCc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" '
           f'Target="calcChain.xml"' + (f'></{q}Relationship>' if pair else '/>'))
    ov = (f'<{q}Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"'
          + (f'></{q}Override>' if pair else '/>'))
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zw:
        for n in zi.namelist():
            d = zi.read(n).decode('utf-8') if n.endswith(('.xml', '.rels')) else zi.read(n)
            if n == 'xl/_rels/workbook.xml.rels':
                d = d.replace(f'</{q}Relationships>', rel + f'</{q}Relationships>')
            if n == '[Content_Types].xml':
                d = d.replace(f'</{q}Types>', ov + f'</{q}Types>')
            zw.writestr(n, d.encode('utf-8') if isinstance(d, str) else d)
        zw.writestr('xl/calcChain.xml', f'<?xml version="1.0" encoding="UTF-8"?><calcChain xmlns="{hwcalc.NS_MAIN}"><c r="K31" i="1"/></calcChain>')
    return out.getvalue()
for pre in (False, True):
    for pair in (False, True):
        label = f"{'med' if pre else 'uden'} præfiks, {'tomt par' if pair else 'selvlukkende'}"
        raw_x = with_real_calcchain(pre, pair)
        zx = zipfile.ZipFile(io.BytesIO(raw_x))
        ok_in = ('calcChain' in zx.read('xl/_rels/workbook.xml.rels').decode() and 'calcChain' in zx.read('[Content_Types].xml').decode()
                 and 'xl/calcChain.xml' in zx.namelist() and openpyxl.load_workbook(io.BytesIO(raw_x))['123456789']['K31'].value == '=600*2')
        bx = hwcalc.build(raw_x, TODAY)[1]
        zy = zipfile.ZipFile(io.BytesIO(bx))
        check(ok_in and 'calcChain' not in zy.read('xl/_rels/workbook.xml.rels').decode() and 'calcChain' not in zy.read('[Content_Types].xml').decode()
              and 'xl/calcChain.xml' not in zy.namelist() and openpyxl.load_workbook(io.BytesIO(bx)).sheetnames == ['Beregning', '123456789', 'Parameter'],
              f'Beregningskæde ({label}): relation, indholdstype og ZIP-del er væk, og filen kan åbnes')

print()
if fails:
    print(f'{len(fails)} FEJL'); sys.exit(1)
print('Alle tests bestået')
