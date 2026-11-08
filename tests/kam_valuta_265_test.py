"""#265 (v1.55.1): KAM-pakkens Excel viser valutaen fra "Valuta for PMC-priser" i stedet for "kr." – ingen omregning.

Krav 1–4 og 6: de tre PMC-kolonner (Overblik → "EA-typer i koncernen" · PMC-værdi, Udløbskalender · PMC-værdi (Adj. Opportunity),
Data og hver EA-typefane · PMC Adj. Opportunity) har talformatet med USD, DKK eller EUR – eller uden valuta ved "Ikke bekræftet".
Beløbene er de samme rigtige tal for hver valuta. Krav 5: intet andet i pakken ændres (faner, kolonner og alle andre celler er ens
for alle valg). Uden server. Kun opdigtede data (TESTKUNDE …, Anna, Bo). Kør fra repo-roden: python tests/kam_valuta_265_test.py"""
import os, sys, io, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import fixed_today
T = fixed_today.install('2026-11-16')
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, kam

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/kam_valuta_265_test.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

D = lambda n: T + datetime.timedelta(days=n)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
GU = '9265'
# (instans, serie, kontonavn, ansvarlig i PMC-arket, udløb om dage, listepris i PMC-arket)
SVC = [('265001', 'FOC265001', 'TESTKUNDE ALFA 265 A/S', 'Anna', 20, 1234.5),
       ('265002', 'FOC265002', 'TESTKUNDE ALFA 265 A/S', 'Anna', 50, 2000),
       ('265003', 'FOC265003', 'TESTKUNDE ALFA 265 A/S', 'Bo', 80, 3456)]
TOTAL = sum(v for *_, v in SVC)


def ccwr(lines):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, (inst, ser, ecn, _, days, _) in enumerate(lines):
        row = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '8265%04d' % i, 'Status': 'ACTIVE',
               'Start Date': D(-300).strftime('%d-%b-%Y'), 'End Date': D(days).strftime('%d-%b-%Y'), 'PAK/Serial Number': ser,
               'Instance Number': inst, 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '7265',
               'End Customer Name': ecn, 'End Customer GU': GU, 'End Customer GU Name': ecn, 'Item Type': 'CHASSIS',
               'Major/Minor': 'Major', 'Quantity': '1'}
        ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), 'service.xlsx'); ccwr_lines.confirm(db, p['token'], 'service.xlsx', '', 'service')


def package():
    name, payload = kam.package(db, 'GU:' + GU, 'Anna')
    return openpyxl.load_workbook(io.BytesIO(payload))


def pmc_cells(wb):
    """Alle celler i de tre PMC-kolonner med et beløb: (fane, celle, værdi, talformat)."""
    out = []
    ws = wb['Overblik']
    for row in ws.iter_rows():
        for cell in row:
            if cell.value == 'PMC-værdi':   # overskriften i tabellen "EA-typer i koncernen"
                for r in range(cell.row + 1, ws.max_row + 1):
                    v = ws.cell(r, cell.column)
                    if ws.cell(r, 1).value in (None, ''): break
                    if v.value is not None: out.append(('Overblik', v.coordinate, v.value, v.number_format))
    for sh in wb.worksheets:
        for row in sh.iter_rows(max_row=5):
            for cell in row:
                if cell.value in ('PMC-værdi (Adj. Opportunity)', 'PMC Adj. Opportunity'):
                    for r in range(cell.row + 1, sh.max_row + 1):
                        v = sh.cell(r, cell.column)
                        if v.value is not None: out.append((sh.title, v.coordinate, v.value, v.number_format))
    return out


def everything_else(wb, skip):
    """Alle andre celler (værdi + talformat) og fanernes navne – til kontrol af, at intet andet ændres."""
    cells = {}
    for sh in wb.worksheets:
        for row in sh.iter_rows():
            for c in row:
                if (sh.title, c.coordinate) in skip: continue
                if c.value is not None:
                    cells[(sh.title, c.coordinate)] = (c.value, c.number_format)
    return [s.title for s in wb.worksheets], cells


print('0) Opsætning (Cisco Service + PMC-arket med listepris)')
ccwr(SVC)
pmc.save_import(db, 'pmc.xlsx', [
    {'row_number': i + 1, 'customer': ecn, 'product': 'C9300-48P', 'serial': ser, 'instance': inst, 'service': 'SNT',
     'expiry': D(days).strftime('%d-%m-%Y'), 'owner': own, 'customer_status': '', 'comment': '', 'opportunity': str(val),
     'selection': 'Tilvalgt', 'offer': ''} for i, (inst, ser, ecn, own, days, val) in enumerate(SVC)], {}, {})
renewal.rebuild(db, force=True)

src = Path('kam.py').read_text(encoding='utf-8')
check('"kr."' not in src and "'kr.'" not in src, 'kam.py har intet fast "kr." i et talformat')

results = {}
for cur in ('USD', 'DKK', 'EUR', ''):
    renewal.set_currency(db, cur)
    label = cur or 'Ikke bekræftet'
    print(f'1) Valuta {label}')
    wb = package()
    cells = pmc_cells(wb)
    results[cur] = (cells, everything_else(wb, {(s, c) for s, c, _, _ in cells}))
    sheets = {s for s, *_ in cells}
    check('Overblik' in sheets and 'Udløbskalender' in sheets and 'Data' in sheets and 'Services EA' in sheets,
          f'{label}: beløb i alle tre kolonner – Overblik, Udløbskalender, Data og EA-typefanen (fik {sorted(sheets)})')
    want = f'#,##0 "{cur}"' if cur else '#,##0'
    bad = [(s, c, f) for s, c, _, f in cells if f != want]
    check(not bad, f'{label}: talformatet er {want!r} i alle {len(cells)} celler (afvigelser: {bad[:3]})')
    check(all('kr' not in f for *_, f in cells), f'{label}: ingen "kr." i talformatet')
    check(all(isinstance(v, (int, float)) and not isinstance(v, bool) for _, _, v, _ in cells), f'{label}: beløbene er tal i Excel (ikke tekst)')
    data = sorted(v for s, _, v, _ in cells if s == 'Data')
    check(data == sorted(v for *_, v in SVC), f'{label}: Data-fanen har PMC-arkets beløb uændrede (fik {data})')
    ov = [v for s, _, v, _ in cells if s == 'Overblik']
    cal = [v for s, _, v, _ in cells if s == 'Udløbskalender']
    check(ov == [TOTAL] and abs(sum(cal) - TOTAL) < 1e-9, f'{label}: Overblik og Udløbskalender summerer til {TOTAL} (fik {ov}/{sum(cal)})')

print('2) Ingen omregning, og intet andet ændres (krav 4 og 5)')
base_cells, (base_sheets, base_rest) = results['USD']
for cur in ('DKK', 'EUR', ''):
    cells, (sheets, rest) = results[cur]
    label = cur or 'Ikke bekræftet'
    check([(s, c, v) for s, c, v, _ in cells] == [(s, c, v) for s, c, v, _ in base_cells], f'{label}: samme celler og beløb som med USD')
    check(sheets == base_sheets, f'{label}: samme faner som med USD')
    # "Udarbejdet"-cellen har dagens dato og navnet – den er ens, fordi datoen er fast i testen.
    check(rest == base_rest, f'{label}: alle andre celler (værdi og talformat) er de samme som med USD ({len(rest)} celler)')

with sqlite3.connect(db) as c:
    c.execute("DELETE FROM renewal_meta WHERE k='pmc_currency'")
cells = pmc_cells(package())
check(cells and all(f == '#,##0 "USD"' for *_, f in cells), 'Aldrig gemt indstilling: USD som på Min uge (ejerens bekræftelse H-5)')

print()
if fails:
    print(f'{len(fails)} FEJL'); sys.exit(1)
print('Alle tests bestået')
