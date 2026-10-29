"""#175: det smalle indeks ccwr_slim_idx i Cisco-visningerne – oprettes ved opstart (kun tilføjelse), bruges af Cisco-visningernes
forespørgsler, men ikke af andre modulers forespørgsler uden kategori (samme læserækkefølge som før), bygges forfra ved en stor
import og findes stadig, hvis en import fejler. Uden server, egen database i tdb/. Kun opdigtede data.
Kør fra repo-roden: python tests/ccwr_index_175_test.py"""
import os, sys, io, sqlite3
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import ccwr_lines

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/index_175.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def xlsx(n, tag=''):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', '29-Oct-2026']); ws.write_row(4, 0, HDR)
    for i in range(n):
        r = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': str(90_000_000 + i // 10), 'Status': 'ACTIVE' + tag,
             'End Date': '15-Jun-2027', 'PAK/Serial Number': 'FOCX%06d' % i, 'Instance Number': str(700_000 + i), 'End Customer ID': str(100 + i % 7),
             'End Customer Name': 'TESTKUNDE %d A/S' % (i % 7), 'Major/Minor': 'Major', 'Quantity': '1'}
        ws.write_row(5 + n * 0 + i, 0, [r.get(h, '') for h in HDR])
    wb.close(); return b.getvalue()
def imp(blob):
    p = ccwr_lines.preview(db, blob, 'svc.xlsx')
    return ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
has = lambda: sqlite3.connect(db).execute("SELECT sql FROM sqlite_master WHERE name='ccwr_slim_idx'").fetchone()

print('1) Opstart:')
ccwr_lines.setup(db)
idx = has()
check(idx is not None and 'WHERE category IS NOT NULL' in idx[0] and 'raw' not in idx[0].split('(', 1)[1], 'Det smalle indeks oprettes – uden originalrækken raw, kun for forespørgsler med kategori')
ccwr_lines.setup(db)
check(has() == idx, 'En ny opstart opretter det ikke igen (kun tilføjelse)')

print('2) Hvem bruger indekset:')
imp(xlsx(300))
with sqlite3.connect(db) as c:
    ccwr_lines._register(c)
    plan = lambda q, a=(): ' '.join(str(r[-1]) for r in c.execute('EXPLAIN QUERY PLAN ' + q, a))
    cl, pa = ccwr_lines._where({'category': 'service'}, 'service')
    check('ccwr_slim_idx' in plan(f"SELECT COALESCE(TRIM(end_customer_name),'') FROM ccwr_lines WHERE {cl}", pa), 'Kolonnefiltrets værdier læser det smalle indeks')
    check('ccwr_slim_idx' in plan(f'SELECT rowid FROM ccwr_lines WHERE {cl} ORDER BY end_date_iso, end_customer_name, product, rowid LIMIT 50', pa),
          'Siden (rækkefølge og sideskift) læser det smalle indeks')
    for name, q in (('koncern', 'SELECT end_customer_gu,end_customer_gu_name,end_customer_id,end_customer_name,instance,serial,contract_id,category FROM ccwr_lines WHERE in_latest=1'),
                    ('ea_engine', "SELECT category,end_customer_gu,product,major_minor FROM ccwr_lines WHERE in_latest=1 AND NOT (category IN ('service','license','uncovered') AND lower(COALESCE(major_minor,'')) LIKE 'minor%')")):
        check('ccwr_slim_idx' not in plan(q), f'{name}: læser ikke det smalle indeks (samme læserækkefølge som før)')

print('3) Import:')
old = ccwr_lines.SLIM_REBUILD
ccwr_lines.SLIM_REBUILD = 100   # en "stor" import i testen
r = imp(xlsx(400))
check(r['ok'] and has() == idx, 'Efter en stor import findes indekset igen (bygget forfra i samme transaktion)')
with sqlite3.connect(db) as c:
    check(c.execute('PRAGMA integrity_check').fetchone()[0] == 'ok', 'Databasen er hel')
    n_idx = c.execute("SELECT COUNT(*) FROM ccwr_lines INDEXED BY ccwr_slim_idx WHERE category IS NOT NULL AND category='service' AND in_latest=1").fetchone()[0]
    n_tab = c.execute("SELECT COUNT(*) FROM ccwr_lines NOT INDEXED WHERE category='service' AND in_latest=1").fetchone()[0]
check(n_idx == n_tab == 400, f'Indekset og tabellen har de samme linjer ({n_idx}/{n_tab})')
p = ccwr_lines.preview(db, xlsx(450, ' X'), 'fejl.xlsx')
real = ccwr_lines.iso_date
ccwr_lines.iso_date = lambda v: (_ for _ in ()).throw(RuntimeError('opdigtet fejl midt i importen'))
try:
    ccwr_lines.confirm(db, p['token'], 'fejl.xlsx', '', 'service'); check(False, 'Den opdigtede fejl stopper importen')
except RuntimeError:
    check(True, 'Den opdigtede fejl stopper importen')
ccwr_lines.iso_date = real
ccwr_lines.SLIM_REBUILD = old
with sqlite3.connect(db) as c:
    st = {r[0] for r in c.execute("SELECT DISTINCT status FROM ccwr_lines WHERE category='service'")}
check(has() == idx and st == {'ACTIVE'}, f'Fejler importen, er data og indeks som før ({st})')
r = imp(xlsx(10))
check(r['ok'] and has() == idx, 'En lille import retter indekset linje for linje (bygges ikke forfra)')

print()
if fails: print(f'{len(fails)} FEJL'); sys.exit(1)
print('Alle kontroller bestået.')
