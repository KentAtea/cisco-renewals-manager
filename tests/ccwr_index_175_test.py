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
             'End Customer Name': 'TESTKUNDE %d A/S' % (i % 7), 'Major/Minor': 'Major', 'Quantity': '1',
             'Site URL': 'https://example.com/%d' % i}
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

# Fejl midt i en stor import (#175, review AFL-179-2): fejlen skal ske EFTER, at indekset er droppet – under upsert og under
# genopbygningen – og både data, indeks og forhåndsvisningen skal være som før. Hvilke SQL-sætninger importen nåede at køre,
# følges med sqlite's trace på importens egen forbindelse (kun i testen).
SLIM = ccwr_lines.SLIM_LEAD + [k for k in ccwr_lines.COLS + [f + '_iso' for f in ccwr_lines.DATE_FIELDS] if k not in ccwr_lines.SLIM_LEAD]
def snapshot():
    with sqlite3.connect(db) as c:
        data = c.execute('SELECT * FROM ccwr_lines ORDER BY line_key').fetchall()
        in_idx = c.execute(f"SELECT rowid,{','.join(SLIM)} FROM ccwr_lines INDEXED BY ccwr_slim_idx WHERE category IS NOT NULL ORDER BY rowid").fetchall()
        in_tab = c.execute(f"SELECT rowid,{','.join(SLIM)} FROM ccwr_lines NOT INDEXED WHERE category IS NOT NULL ORDER BY rowid").fetchall()
        ok = c.execute('PRAGMA integrity_check').fetchone()[0] == 'ok'
    return data, in_idx, in_tab, ok
def failing_import(name, token, arm):
    """Kører confirm med en opdigtet fejl, som arm() sætter op. Returnerer de SQL-sætninger, importen nåede at køre."""
    seen, real_connect, undo = [], sqlite3.connect, arm()
    def connect(*k, **kw):
        con = real_connect(*k, **kw); con.set_trace_callback(seen.append); return con
    ccwr_lines.sqlite3.connect = connect
    try:
        ccwr_lines.confirm(db, token, 'fejl.xlsx', '', 'service'); check(False, f'{name}: den opdigtede fejl stopper importen')
    except RuntimeError as e:
        check('opdigtet' in str(e), f'{name}: den opdigtede fejl stopper importen')
    finally:
        ccwr_lines.sqlite3.connect = real_connect; undo()
    return seen
def after_drop(seen, what):
    drop = next((i for i, q in enumerate(seen) if q.startswith('DROP INDEX IF EXISTS ccwr_slim_idx')), None)
    return drop is not None and any(what(q) for q in seen[drop + 1:])

before = snapshot()
check(before[1] == before[2] and len(before[1]) == 400 and before[3], 'Udgangspunkt: indekset og tabellen har de samme 400 linjer')
p = ccwr_lines.preview(db, xlsx(450, ' X'), 'fejl.xlsx')

def arm_upsert():
    # iso_date fejler først, når importen er nået til upsert (efter history.record) og har skrevet første portion af linjerne
    real_iso, real_rec, real_batch, st = ccwr_lines.iso_date, ccwr_lines.history.record, ccwr_lines.BATCH, {'armed': False, 'n': 0}
    def rec(*k, **kw):
        out = real_rec(*k, **kw); st['armed'] = True; return out
    def iso(v):
        if st['armed']:
            st['n'] += 1
            if st['n'] > 100 * len(ccwr_lines.DATE_FIELDS):   # efter første portion på 100 linjer
                raise RuntimeError('opdigtet fejl under upsert')
        return real_iso(v)
    ccwr_lines.iso_date, ccwr_lines.history.record, ccwr_lines.BATCH = iso, rec, 100
    def undo():
        ccwr_lines.iso_date, ccwr_lines.history.record, ccwr_lines.BATCH = real_iso, real_rec, real_batch
    return undo
seen = failing_import('Fejl under upsert', p['token'], arm_upsert)
check(after_drop(seen, lambda q: q.startswith('INSERT INTO ccwr_lines')), 'Fejl under upsert: indekset var droppet, og linjer var skrevet, da fejlen kom')
check(not after_drop(seen, lambda q: 'ccwr_slim_idx ON' in q), 'Fejl under upsert: indekset nåede ikke at blive bygget igen')
check(snapshot() == before and has() == idx, 'Fejl under upsert: data og indeks er som før (alle linjer og felter, indeks = tabel, databasen hel)')

def arm_rebuild():
    # genopbygningen fejler, efter at alle linjer er skrevet (indekset er droppet)
    real = ccwr_lines._slim_index
    def boom(c):
        raise RuntimeError('opdigtet fejl under genopbygning af indekset')
    ccwr_lines._slim_index = boom
    def undo():
        ccwr_lines._slim_index = real
    return undo
seen = failing_import('Fejl under genopbygning', p['token'], arm_rebuild)
check(after_drop(seen, lambda q: q.startswith('UPDATE ccwr_lines SET in_latest=1 WHERE last_import_id')),
      'Fejl under genopbygning: indekset var droppet, og alle linjer var skrevet, da fejlen kom')
check(snapshot() == before and has() == idx, 'Fejl under genopbygning: data og indeks er som før (alle linjer og felter, indeks = tabel, databasen hel)')

r = ccwr_lines.confirm(db, p['token'], 'fejl.xlsx', '', 'service')
after = snapshot()
with sqlite3.connect(db) as c:
    st = {r[0] for r in c.execute("SELECT DISTINCT status FROM ccwr_lines WHERE category='service' AND in_latest=1")}
check(r['ok'] and has() == idx and after[1] == after[2] and len(after[1]) == 450 and after[3] and st == {'ACTIVE X'},
      'Forhåndsvisningen er bevaret: samme import lykkes bagefter, og indekset = tabellen (450 linjer)')
ccwr_lines.SLIM_REBUILD = old
r = imp(xlsx(10))
check(r['ok'] and has() == idx, 'En lille import retter indekset linje for linje (bygges ikke forfra)')

print('4) Listen over ekstra Cisco-kolonner, mens den beregnes (review AFL-179-5, P1):')
import time
imp(xlsx(30, ''))   # ny import: listen skal beregnes igen
ccwr_lines._RAW.clear()
with ccwr_lines._RAW_CALC:   # som lige efter opstart: beregningen er i gang i baggrunden
    t = time.perf_counter(); d = ccwr_lines.search(db, {'category': 'service'}); s = time.perf_counter() - t
    check(d['raw_pending'] is True and d['raw_cols'] == [] and s < 2, f'Visningen venter ikke ({s:.2f} s) og siger, at listen ikke er færdig')
    check(d['total'] == 30, 'Linjerne vises alligevel')
for _ in range(100):
    if ccwr_lines.raw_ready(db, 'service'):
        break
    time.sleep(0.05)
d = ccwr_lines.search(db, {'category': 'service'})
check(d['raw_pending'] is False, 'Når baggrundsberegningen er færdig, siger visningen det (siden henter så kolonnerne igen)')
full = ccwr_lines.raw_headings(db, 'service')
check(d['raw_cols'] == full, f'... og listen er med i samme svar ({len(full)} ekstra kolonner)')

print('4b) Beregningen bliver færdig midt i opslaget (review AFL-179-7, P2):')
# Før rettelsen hentede search() listen og "færdig" i to opslag. Testen lader baggrundsberegningen blive færdig lige efter det
# første opslag af databasens importnummer (_raw_key) – præcis dér, hvor den gamle kode kunne svare "færdig" uden listen.
real_key = ccwr_lines._raw_key
calls = {'n': 0}
def key_then_finish(db_, cat_):
    calls['n'] += 1
    k = real_key(db_, cat_)
    if calls['n'] == 2:   # andet opslag i samme svar: vent, til baggrundsberegningen er færdig
        for _ in range(200):
            with ccwr_lines._RAW_LOCK:
                if k in ccwr_lines._RAW:
                    break
            time.sleep(0.02)
    return k
ccwr_lines._raw_key = key_then_finish
try:
    ccwr_lines._RAW.clear()
    d = ccwr_lines.search(db, {'category': 'service'})
    with ccwr_lines._RAW_CALC:   # vent på en igangværende baggrundsberegning, før den rigtige funktion sættes tilbage
        pass
finally:
    ccwr_lines._raw_key = real_key
check(d['raw_pending'] or d['raw_cols'] == full,
      f'Svaret siger kun "færdig", når listen er med (pending={d["raw_pending"]}, {len(d["raw_cols"])} af {len(full)} kolonner)')
for _ in range(100):
    if ccwr_lines.raw_ready(db, 'service'):
        break
    time.sleep(0.05)
d2 = ccwr_lines.search(db, {'category': 'service'})
check(d2['raw_pending'] is False and d2['raw_cols'] == full, 'Næste hentning (som siden laver, når svaret siger "ikke færdig") har hele listen')
checked = []
for i in range(30):   # mange skiftende kald: hvert svar er sammenhængende
    if i % 3 == 0:
        ccwr_lines._RAW.clear()
    r = ccwr_lines.search(db, {'category': 'service'})
    checked.append(r['raw_pending'] or r['raw_cols'] == full)
check(all(checked), f'30 kald med beregning i baggrunden: hvert svar har enten hele listen eller siger "ikke færdig" ({sum(checked)}/30)')

print()
if fails: print(f'{len(fails)} FEJL'); sys.exit(1)
print('Alle kontroller bestået.')
