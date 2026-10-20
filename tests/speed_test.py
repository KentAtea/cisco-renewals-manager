"""v1.21.3: hastighed, massesøgning og sikre skrivninger i Fornyelsesoverblikket. Kun opdigtede data.
Kør fra repo-roden: python tests/speed_test.py            (ca. 60.000 Cisco-linjer, et par minutter)
                     python tests/speed_test.py 830000     (fuld størrelse som teamets data – tager længere tid)
Tidsgrænsen (1 sek.) måles på den valgte størrelse."""
import os, sys, io, time, json, random, sqlite3, threading, datetime
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import ccwr_lines, pmc, renewal, home

N = int(sys.argv[1]) if len(sys.argv) > 1 else 60000
os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/speed.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
ccwr_lines.setup(db); pmc.setup(db); renewal.setup(db); home.setup(db)
with sqlite3.connect(db) as c:  # som programmet gør ved opstart (app.db_wal)
    c.execute('PRAGMA journal_mode=WAL')
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
def timed(fn, n=3):
    best = 1e9
    for _ in range(n):
        a = time.perf_counter(); r = fn(); best = min(best, time.perf_counter() - a)
    return r, best
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
T = datetime.date.today()
def d(days): return (T + datetime.timedelta(days=days)).strftime('%d-%b-%Y')
SER = lambda i: 'FOCX%08d' % i
INST = lambda i: str(10_000_000 + i)
def line(i):
    major = i % 3 == 0
    # hovedlinjer: de fleste udløber inden for 12 mdr. (tæller), hver 10. senere (tæller ikke), hver 25. under EA
    days = 500 if (i // 3) % 10 == 9 else (60 + i % 200)
    r = {'Product /Offer Name': 'C9300-48P' if major else 'PWR-C1-715WAC', 'Subscription ID/Contract Number': str(90_000_000 + i // 60),
         'Status': 'ACTIVE', 'End Date': d(days), 'PAK/Serial Number': SER(i), 'Instance Number': INST(i), 'Service SKU': 'CON-SNT-C9300',
         'Service Level/Offer Type': 'EAEMB' if major and (i // 3) % 25 == 7 else 'SNT', 'End Customer ID': str(1000 + (i // 3) % 400),
         'End Customer GU': str(500 + (i // 3) % 150), 'End Customer Name': 'TESTKUNDE %d A/S' % ((i // 3) % 400), 'Item Type': 'CHASSIS' if major else 'POWER SUPPLY',
         'Major/Minor': 'Major' if major else 'Minor', 'Parent Instance Number': '' if major else INST(i - i % 3), 'Quantity': '1'}
    return r
def imp(rows, name, cat):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True, 'constant_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for n, r in enumerate(rows): ws.write_row(5 + n, 0, [r.get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), name)
    return ccwr_lines.confirm(db, p['token'], name, '', cat)

print(f'Opbygning: {N:,} opdigtede Cisco-linjer'.replace(',', '.'), flush=True)
a = time.time()
imp((line(i) for i in range(N)), 'svc.xlsx', 'service')
# samme serienummer på en licenslinje (ét nummer -> flere linjer)
imp([dict(line(3), **{'Product /Offer Name': 'C9300-DNA-A-48', 'Item Type': 'Software', 'Instance Number': '77000003', 'Service Level/Offer Type': 'SSTC'})], 'lic.xlsx', 'license')
with sqlite3.connect(db) as c:
    cols = {x[1] for x in c.execute('PRAGMA table_info(pmc_rows)')}
    iid = c.execute("INSERT INTO pmc_imports(filename,imported,row_count,mapping) VALUES('pmc.xlsx',?,0,'{}')", (T.isoformat(),)).lastrowid
    rs = []
    for k in range(0, N, 15):  # hver 5. hovedlinje står i PMC
        v = {'import_id': iid, 'customer': 'TESTKUNDE %d A/S' % ((k // 3) % 400), 'product': 'C9300-48P', 'serial': SER(k), 'instance': INST(k),
             'expiry': d(60 + k % 200), 'owner': ['ANDA', 'Bo', 'Carl'][k % 3], 'opportunity': '667', 'selection': 'Tilvalgt', 'service': 'SNT', 'quantity': '1'}
        rs.append([v[x] for x in v if x in cols]); keys = [x for x in v if x in cols]
    c.executemany(f'INSERT INTO pmc_rows({",".join(keys)}) VALUES({",".join("?" * len(keys))})', rs)
renewal.rebuild(db, force=True)
print(f'  bygget på {time.time() - a:.0f} sek.', flush=True)
with sqlite3.connect(db) as c:
    c.row_factory = sqlite3.Row
    R = lambda inst: dict(c.execute('SELECT * FROM renewal_rows WHERE instance=? AND category=?', (inst, 'service')).fetchone() or {})
    free = [r[0] for r in c.execute("SELECT rid FROM renewal_rows WHERE minor=0 AND counts=1 AND pmc_id IS NULL ORDER BY rid LIMIT 700")]
    inpmc = [r[0] for r in c.execute("SELECT rid FROM renewal_rows WHERE minor=0 AND pmc_id IS NOT NULL ORDER BY rid LIMIT 50")]
    ea_inst = (c.execute("SELECT instance FROM renewal_rows WHERE rule='ea' AND minor=0 LIMIT 1").fetchone() or [''])[0]
    later_major = c.execute("SELECT instance FROM renewal_rows WHERE rule='later' AND minor=0 LIMIT 1").fetchone()[0]

print('1) Tid (mål: under 1 sekund):')
for label, args in [('Overblikket, første side', {'view': 'counts'}), ('Overblikket, side 50', {'view': 'counts', 'offset': '2500'}),
                    ('Ét helt serienummer', {'q': SER(3003)}), ('Ét helt instansnummer', {'q': INST(3003)}),
                    ('Kundenavn', {'q': 'TESTKUNDE 77 '}), ('Del af et nummer', {'q': SER(3003)[:-2]})]:
    _, s = timed(lambda: renewal.search(db, args))
    check(s < 1.0, f'{label}: {s * 1000:.0f} ms')
paste = '\n'.join(SER(i * 3) if i % 2 else INST(i * 3) for i in range(1000))
r, s = timed(lambda: renewal.search(db, {'q': paste}), 2)
check(s < 1.0 and r['multi']['found'] == 1000, f"1.000 indsatte numre: {s * 1000:.0f} ms, {r['multi']['found']} fundet")
_, s = timed(lambda: renewal.update(db, {'rids': [free[0]], 'field': 'customer_status', 'value': 'Tilbud sendt'}))
check(s < 1.0, f'Gem status på én linje: {s * 1000:.0f} ms')
_, s = timed(lambda: renewal.update(db, {'rids': [inpmc[0]], 'field': 'comment', 'value': 'Ring tirsdag'}))
check(s < 1.0, f'Gem kommentar på en PMC-linje: {s * 1000:.0f} ms')
_, s = timed(lambda: renewal.update(db, {'rids': free[:500], 'field': 'customer_status', 'value': 'Afventer kunden'}), 1)
check(s < 3.0, f'Massestatus på 500 linjer: {s * 1000:.0f} ms (grænse 3 sek.)')

print('2) Massesøgning:')
q = ' '.join([SER(9), SER(9).lower(), 'FOCX-' + SER(12)[4:], INST(15), 'XX99999999', SER(3)])  # dublet, små bogstaver, bindestreg
m = renewal.search(db, {'q': q})['multi']
check(m['asked'] == 5 and m['dupes'] == 1, f"Dubletter fjernes (også små bogstaver): {m['asked']} unikke, {m['dupes']} dublet")
check(m['found'] == 4 and m['not_found'] == ['XX99999999'], f"Fundet/ikke fundet: {m['found']} fundet, ikke fundet {m['not_found']}")
check(SER(3) in m['several'], 'Et nummer på flere linjer (service + licens) vises under "på flere linjer"')
check(bool(ea_inst), 'Testdata har en linje under EA')
m = renewal.search(db, {'q': f'{ea_inst} {SER(9)}'})['multi']
check(m['found'] == 2 and m['hidden'] >= 1, 'Skjulte linjer (fx under EA) findes og tælles som skjulte')
minor_hidden = str(int(later_major) + 1)  # del under en linje, der ikke tæller -> kun i Ciscos data
m = renewal.search(db, {'q': f'{minor_hidden} {SER(9)}'})['multi']
check(m['only_cisco'] == [minor_hidden] and not m['not_found'], 'Del under en linje, der ikke tæller: "kun i Ciscos data" (ikke "ikke fundet")')
r = renewal.search(db, {'q': paste})
check(len(r['multi']['rids']) == r['total'] and r['total'] >= 1000, f"Vælg alle fundne: {len(r['multi']['rids'])} linjer kan vælges på én gang")
xl = openpyxl.load_workbook(io.BytesIO(renewal.export_xlsx(db, {'q': paste})), read_only=True).active
check(xl.max_row - 1 == r['total'], f'Eksport til Excel har de samme {r["total"]} linjer')
check(renewal.search(db, {'q': 'TESTKUNDE 77 A/S'})['multi'] is None, 'Kundenavn med mellemrum er stadig almindelig søgning')
try:
    renewal.search(db, {'q': ' '.join(SER(i) for i in range(1001))}); check(False, 'Over 1.000 numre afvises med besked')
except ValueError as e:
    check('1.000' in str(e), f'Over 1.000 numre afvises med besked ("{e}")')
check(renewal.search(db, {'q': SER(3003)})['total'] == 1 and renewal.search(db, {'q': SER(3003)[:-1]})['total'] >= 1,
      'Ét helt nummer giver præcist hit; et halvt nummer søger stadig bredt')

print('3) Ingen delvise skrivninger:')
with sqlite3.connect(db) as c:
    before = (c.execute('SELECT COUNT(*) FROM pmc_status_events').fetchone()[0], c.execute('SELECT customer_status FROM renewal_rows WHERE rid=?', (inpmc[1],)).fetchone()[0])
orig, calls = pmc.update_line_c, [0]
def boom(*a):
    calls[0] += 1
    if calls[0] == 3: raise RuntimeError('simuleret fejl midt i')
    return orig(*a)
pmc.update_line_c = boom
try:
    renewal.update(db, {'rids': inpmc[1:6], 'field': 'customer_status', 'value': 'Booket'})
except RuntimeError:
    pass
pmc.update_line_c = orig
with sqlite3.connect(db) as c:
    after = (c.execute('SELECT COUNT(*) FROM pmc_status_events').fetchone()[0], c.execute('SELECT customer_status FROM renewal_rows WHERE rid=?', (inpmc[1],)).fetchone()[0])
    pmc_after = c.execute(f"SELECT COUNT(*) FROM pmc_rows WHERE customer_status='Booket'").fetchone()[0]
check(after == before and pmc_after == 0, 'Fejl midt i en massestatus: intet gemt (hverken status eller hændelser)')

print('4) Samtidig søgning og gem:')
stop, errs, worst = [False], [], [0.0]
def searcher(k):
    n = 0
    while not stop[0]:
        try:
            renewal.search(db, {'q': 'FOCX000' + str((n * 7 + k) % 9000)}); n += 1
        except Exception as e:
            errs.append(f'søg: {e}')
ths = [threading.Thread(target=searcher, args=(k,)) for k in range(3)]
[x.start() for x in ths]
want = {}
for i in range(60):
    rid, val = free[100 + i % 40], ['Tilbud sendt', 'Afventer kunden', 'Booket'][i % 3]
    a = time.perf_counter()
    try:
        renewal.update(db, {'rids': [rid], 'field': 'customer_status', 'value': val}); want[rid] = val
    except Exception as e:
        errs.append(f'gem: {e}')
    worst[0] = max(worst[0], time.perf_counter() - a)
stop[0] = True; [x.join() for x in ths]
check(not errs, f'60 gem mens 3 søgninger kører: ingen fejl ({errs[:2]})')
check(worst[0] < 1.0, f'Langsomste gem under søgning: {worst[0] * 1000:.0f} ms')
with sqlite3.connect(db) as c:
    got = dict(c.execute(f'SELECT rid,customer_status FROM renewal_rows WHERE rid IN ({",".join(map(str, want))})').fetchall())
    idents = c.execute(f'SELECT ident FROM renewal_rows WHERE rid IN ({",".join(map(str, want))})').fetchall()
    edits = dict(c.execute(f'SELECT ident,customer_status FROM renewal_edits WHERE ident IN ({",".join("?" * len(idents))})', [x[0] for x in idents]).fetchall())
    dup = c.execute('SELECT COUNT(*) FROM (SELECT ident FROM renewal_edits GROUP BY ident HAVING COUNT(*)>1)').fetchone()[0]
check(got == want and all(edits.get(i[0]) for i in idents), 'Alle 60 ændringer er gemt (sidste værdi vinder), også i programmets egne rettelser')
check(dup == 0, 'Ingen dobbelte rettelser')

print('5) Gem mens overblikket bygges om:')
done, berr = [], []
th = threading.Thread(target=lambda: (renewal.rebuild(db, force=True), done.append(1)))
th.start(); time.sleep(0.3)
vals = {}
for i, rid in enumerate(free[200:230]):
    try:
        renewal.update(db, {'rids': [rid], 'field': 'comment', 'value': f'under ombygning {i}'}); vals[rid] = f'under ombygning {i}'
    except Exception as e:
        berr.append(str(e))
    try:
        if not renewal.search(db, {'view': 'counts'})['rows']: berr.append('tom liste under ombygning')
    except Exception as e:
        berr.append(f'søg: {e}')
th.join()
with sqlite3.connect(db) as c:  # rid ændres ved ombygning – slå op på ident
    got = {r[0]: r[1] for r in c.execute("SELECT comment,1 FROM renewal_rows WHERE comment LIKE 'under ombygning %'")}
check(done and not berr, f'Søgning og gem virker, mens overblikket bygges om ({berr[:2]})')
check(len(got) == len(vals), f'Ændringer gemt under ombygningen er med i det nye overblik ({len(got)}/{len(vals)})')

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
