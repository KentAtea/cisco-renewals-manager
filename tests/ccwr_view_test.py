"""v1.20.2: hurtigere Cisco-visninger – indeks, huskede tal og at tallene opdateres efter ny import. Kun opdigtede data.
Kør fra repo-roden: python tests/ccwr_view_test.py"""
import os, sys, io, sqlite3, time
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import ccwr_lines, pmc, history

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/view.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
ccwr_lines.setup(db); pmc.setup(db)
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg); fails.append(msg) if not ok else None
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def line(i, **kw):
    d = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': str(90_000_000 + i // 10), 'Status': 'ACTIVE',
         'End Date': '15-Jun-2027', 'PAK/Serial Number': 'FOCX%06d' % i, 'Instance Number': str(700_000 + i), 'Service SKU': 'CON-SNT-C9300',
         'Service Level/Offer Type': 'SNT', 'End Customer ID': str(100 + i % 7), 'End Customer Name': 'TESTKUNDE %d A/S' % (i % 7),
         'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1', 'Renewed To Instance': ''}
    d.update(kw); return d
def imp(rows, name):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', '20-Oct-2026']); ws.write_row(4, 0, HDR)
    for n, r in enumerate(rows): ws.write_row(5 + n, 0, [r.get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), name)
    return ccwr_lines.confirm(db, p['token'], name, '', 'service')

print('1) Indeks og opstart:')
with sqlite3.connect(db) as c:
    check(c.execute("SELECT 1 FROM sqlite_master WHERE name='ccwr_view_idx'").fetchone() is not None, 'Nyt indeks til Cisco-visningerne oprettes')
imp([line(i) for i in range(300)], 'a.xlsx')
with sqlite3.connect(db) as c:
    ccwr_lines._register(c)
    cl, pa = ccwr_lines._where({'category': 'service'}, 'service')
    plan = ' '.join(str(r[-1]) for r in c.execute(f'EXPLAIN QUERY PLAN SELECT COUNT(*),COUNT(DISTINCT end_customer_id) FROM ccwr_lines WHERE {cl}', pa))
check('COVERING INDEX ccwr_view_idx' in plan, 'Optællingen læser kun indekset (ikke hele rækkerne)')
with sqlite3.connect(db) as c:  # gamle nøgler fra før v1.10.3/v1.10.4 omdøbes stadig ved opstart
    c.execute("INSERT INTO ccwr_lines(line_key,category,in_latest) VALUES('K|service|GAMMEL1','service',0)")
    c.execute("INSERT INTO ccwr_lines(line_key,category,in_latest) VALUES('I|1|GAMMEL2','service',0)")
ccwr_lines.setup(db)
with sqlite3.connect(db) as c:
    keys = {r[0] for r in c.execute("SELECT line_key FROM ccwr_lines WHERE line_key LIKE '%GAMMEL%'")}
check(keys == {'service|K|GAMMEL1', 'service|I|1|GAMMEL2'}, f'Gamle nøgleformater omdøbes stadig korrekt ved opstart ({sorted(keys)})')
with sqlite3.connect(db) as c:
    c.execute("DELETE FROM ccwr_lines WHERE line_key LIKE '%GAMMEL%'")
ccwr_lines._STATS.clear()

print('2) Tal huskes og opdateres:')
r1 = ccwr_lines.search(db, {'category': 'service'})
t = time.time(); r2 = ccwr_lines.search(db, {'category': 'service', 'offset': '50'})
check(r1['total'] == 300 and r1['stats']['lines'] == 300 and r1['stats']['customers'] == 7, 'Første visning: 300 linjer, 7 kunder')
check(r2['stats'] == r1['stats'] and r2['statuses'] == r1['statuses'] and len(r2['rows']) == 50 and r2['rows'][0] != r1['rows'][0],
      'Side 2: samme tal (husket), nye linjer')
r3 = ccwr_lines.search(db, {'category': 'service', 'status': 'ACTIVE'})
check(r3['total'] == 300, 'Filter på status giver korrekt antal')
imp([line(i, **({'Status': 'OVERDUE'} if i < 40 else {})) for i in range(320)], 'b.xlsx')  # 20 nye, 40 med ny status
r4 = ccwr_lines.search(db, {'category': 'service'})
check(r4['stats']['lines'] == 320 and r4['total'] == 320, 'Efter ny Cisco-import: tallene opdateres (320 linjer)')
check(r4['statuses'][:2] == ['ACTIVE', 'OVERDUE'], 'Efter ny Cisco-import: ny status vises i listen')
check(ccwr_lines.search(db, {'category': 'service', 'status': 'OVERDUE'})['total'] == 40, 'Filter på den nye status: 40 linjer')
with sqlite3.connect(db) as c:  # #174: ny PMC-import med en linje fravalgt i Navision -> Cisco-visningen er uændret
    cols = {x[1] for x in c.execute('PRAGMA table_info(pmc_rows)')}
    iid = c.execute("INSERT INTO pmc_imports(filename,imported,row_count,mapping) VALUES('pmc.xlsx','2026-10-20',1,'{}')").lastrowid
    v = {k: x for k, x in {'import_id': iid, 'instance': '700001', 'serial': 'FOCX000001', 'selection': 'Fravalgt', 'customer': 'TESTKUNDE 1 A/S'}.items() if k in cols}
    c.execute(f'INSERT INTO pmc_rows({",".join(v)}) VALUES({",".join("?" for _ in v)})', list(v.values()))
r5 = ccwr_lines.search(db, {'category': 'service'})
check('optout' not in r5['stats'] and r5['total'] == 320 and r5['stats']['lines'] == 320,
      '#174: efter ny PMC-import med et fravalg viser Cisco-visningen stadig alle Ciscos 320 linjer (intet fravalgt-tal)')

print('3) Historik ved import (læser linje for linje):')
with sqlite3.connect(db) as c:
    ch = dict(c.execute("SELECT field,COUNT(*) FROM ccwr_history GROUP BY field").fetchall())
check(ch.get('status') == 40 and ch.get('new') == 20, f'Historik efter ny import: 40 statusændringer, 20 nye ({ch})')
imp([line(i, **({'Renewed To Instance': '999%03d' % i} if i < 5 else {})) for i in range(320)], 'c.xlsx')
with sqlite3.connect(db) as c:
    rt = c.execute("SELECT COUNT(*) FROM ccwr_history WHERE field='renewed_to'").fetchone()[0]
check(rt == 5, f'"Renewed To" registreres stadig (5 linjer, fundet {rt})')

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
