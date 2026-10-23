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
B0 = renewal.current_build(db)  # udgaven af listen, som linje-ID'erne ovenfor hører til

print('1) Tid (mål: under 1 sekund):')
for label, args in [('Overblikket, første side', {'view': 'counts'}), ('Overblikket, side 50', {'view': 'counts', 'offset': '2500'}),
                    ('Ét helt serienummer', {'q': SER(3003)}), ('Ét helt instansnummer', {'q': INST(3003)}),
                    ('Kundenavn', {'q': 'TESTKUNDE 77 '}), ('Del af et nummer', {'q': SER(3003)[:-2]})]:
    _, s = timed(lambda: renewal.search(db, args))
    check(s < 1.0, f'{label}: {s * 1000:.0f} ms')
paste = '\n'.join(SER(i * 3) if i % 2 else INST(i * 3) for i in range(1000))
r, s = timed(lambda: renewal.search(db, {'q': paste}), 2)
check(s < 1.0 and r['multi']['found'] == 1000, f"1.000 indsatte numre: {s * 1000:.0f} ms, {r['multi']['found']} fundet")
_, s = timed(lambda: renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'build': B0, 'rids': [free[0]], 'field': 'customer_status', 'value': 'Tilbud sendt'}))
check(s < 1.0, f'Gem status på én linje: {s * 1000:.0f} ms')
_, s = timed(lambda: renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'build': B0, 'rids': [inpmc[0]], 'field': 'comment', 'value': 'Ring tirsdag'}))
check(s < 1.0, f'Gem kommentar på en PMC-linje: {s * 1000:.0f} ms')
_, s = timed(lambda: renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'build': B0, 'rids': free[:500], 'field': 'customer_status', 'value': 'Afventer kunden'}), 1)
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
    renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'build': B0, 'rids': inpmc[1:6], 'field': 'customer_status', 'value': 'Booket'})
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
    rid, val = free[100 + i % 40], ['Tilbud sendt', 'Afventer kunden', 'Afventer salg'][i % 3]   # #63: Booket låser nu linjen – testen handler om noget andet, så en åben status bruges
    a = time.perf_counter()
    try:
        renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'build': B0, 'rids': [rid], 'field': 'customer_status', 'value': val}); want[rid] = val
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
b5 = renewal.current_build(db)  # markeringer vist før ombygningen
th = threading.Thread(target=lambda: (renewal.rebuild(db, force=True), done.append(1)))
th.start(); time.sleep(0.3)
vals, stale = {}, 0
for i, rid in enumerate(free[200:230]):
    try:
        renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'build': b5, 'rids': [rid], 'field': 'comment', 'value': f'under ombygning {i}'}); vals[rid] = f'under ombygning {i}'
    except renewal.Stale:
        stale += 1  # listen blev skiftet ud undervejs: gem afvises (intet gemt) – brugeren henter listen igen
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
check(len(vals) >= 1 and len(got) == len(vals), f'Ændringer gemt under ombygningen er med i det nye overblik ({len(got)}/{len(vals)}; {stale} afvist efter skiftet)')

print('6) Fejl midt i en ombygning:')
import recon
orig_cls, n_cls = recon.classify, [0]
def bad_cls(*a, **k):
    n_cls[0] += 1
    if n_cls[0] == 5000: raise RuntimeError('simuleret fejl under ombygning')
    return orig_cls(*a, **k)
recon.classify = bad_cls
try:
    renewal.rebuild(db, force=True); check(False, 'Fejlen i ombygningen blev opdaget')
except RuntimeError:
    check(True, 'Fejl i ombygningen før tabelskiftet stopper ombygningen')
recon.classify = orig_cls
r = renewal.search(db, {'view': 'counts'})
check(r['total'] > 0, 'Den gamle liste bruges fortsat efter fejlen')
rid = free[300]
renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'rids': [rid], 'field': 'customer_status', 'value': 'Tilbud sendt', 'build': r['build']})
with sqlite3.connect(db) as c:
    ident = c.execute('SELECT ident FROM renewal_rows WHERE rid=?', (rid,)).fetchone()[0]
renewal.rebuild(db, force=True)
with sqlite3.connect(db) as c:
    st = c.execute('SELECT customer_status FROM renewal_rows WHERE ident=?', (ident,)).fetchone()[0]
    left = c.execute("SELECT COUNT(*) FROM sqlite_master WHERE name='renewal_rows_new'").fetchone()[0]
check(st == 'Tilbud sendt' and left == 0, 'Gem efter en fejlet ombygning er med i næste ombygning; ingen rester')
orig_re = renewal._reapply
renewal._reapply = lambda *a: (_ for _ in ()).throw(RuntimeError('fejl i tabelskiftet'))
try:
    renewal.rebuild(db, force=True)
except RuntimeError:
    pass
renewal._reapply = orig_re
with sqlite3.connect(db) as c:
    ok = c.execute('SELECT COUNT(*) FROM renewal_rows').fetchone()[0] > 0 and c.execute('SELECT customer_status FROM renewal_rows WHERE ident=?', (ident,)).fetchone()[0] == 'Tilbud sendt'
check(ok, 'Fejl i selve tabelskiftet: den gamle, komplette liste er uændret')

print('7) Gem præcis midt i ombygningen (styret):')
with sqlite3.connect(db) as c:
    pick = c.execute('SELECT rid,ident FROM renewal_rows WHERE minor=0 AND pmc_id IS NULL AND counts=1 ORDER BY rid DESC LIMIT 1').fetchone()
    ppick = c.execute('SELECT rid,pmc_id FROM renewal_rows WHERE pmc_id IS NOT NULL ORDER BY rid DESC LIMIT 1').fetchone()
b0 = renewal.search(db, {})['build']
fired = []
def mid(*a, **k):
    if len(fired) == 0 and n_mid[0] == 3000:  # efter at data er læst ind, før den nye liste er skiftet ind
        renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'rids': [pick[0]], 'field': 'comment', 'value': 'gemt midt i', 'build': b0})
        renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'rids': [ppick[0]], 'field': 'customer_status', 'value': 'Afventer salg', 'build': b0})
        fired.append(1)
    n_mid[0] += 1
    return orig_cls(*a, **k)
n_mid = [0]
recon.classify = mid
renewal.rebuild(db, force=True)
recon.classify = orig_cls
with sqlite3.connect(db) as c:
    cm = c.execute('SELECT comment FROM renewal_rows WHERE ident=?', (pick[1],)).fetchone()[0]
    ps = c.execute('SELECT customer_status FROM renewal_rows WHERE pmc_id=?', (ppick[1],)).fetchone()[0]
    rest = c.execute('SELECT COUNT(*) FROM renewal_dirty WHERE seq<=(SELECT MAX(seq) FROM renewal_dirty)-2').fetchone()[0]
check(fired and cm == 'gemt midt i' and ps == 'Afventer salg', 'Kommentar og PMC-status gemt midt i ombygningen er med i den nye liste')
check(rest == 0, 'Ændringsloggen ryddes for ændringer, der allerede er med')

print('8) Gamle markeringer efter ombygning:')
r1 = renewal.search(db, {'q': 'TESTKUNDE 5 '})
sel = [x['rid'] for x in r1['rows'][:3]]
with sqlite3.connect(db) as c:
    before = c.execute(f'SELECT ident,customer_status FROM renewal_rows WHERE rid IN ({",".join(map(str, sel))})').fetchall()
renewal.rebuild(db, force=True)
r2 = renewal.search(db, {'q': 'TESTKUNDE 5 '})
check(r2['build'] != r1['build'], 'Ombygningen giver listen et nyt udgavenummer')
try:
    renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'rids': sel, 'field': 'customer_status', 'value': 'Booket', 'build': r1['build']}); check(False, 'Gamle markeringer afvises')
except renewal.Stale as e:
    check('Intet er gemt' in str(e), 'Gamle markeringer afvises med en tydelig besked')
with sqlite3.connect(db) as c:
    after = c.execute(f"SELECT COUNT(*) FROM renewal_rows WHERE customer_status='Booket' AND ident IN ({','.join('?' * len(before))})", [b[0] for b in before]).fetchone()[0]
    wrong = c.execute(f"SELECT COUNT(*) FROM renewal_rows WHERE customer_status='Booket' AND rid IN ({','.join(map(str, sel))})").fetchone()[0]
check(after == 0 and wrong == 0, 'Ingen linjer (hverken de gamle eller dem med samme nummer nu) har fået status')
renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'rids': [x['rid'] for x in r2['rows'][:3]], 'field': 'customer_status', 'value': 'Tilbud sendt', 'build': r2['build']})
check(True, 'Med det nye udgavenummer gemmes markeringen')

print('8b) Gem uden udgavenummer:')
r3 = renewal.search(db, {'q': 'TESTKUNDE 6 '})
sel3 = [x['rid'] for x in r3['rows'][:3]]
with sqlite3.connect(db) as c:
    snap = lambda: (c.execute(f"SELECT rid,customer_status,comment FROM renewal_rows WHERE rid IN ({','.join(map(str, sel3))}) ORDER BY rid").fetchall(),
                    c.execute('SELECT COUNT(*) FROM pmc_status_events').fetchone()[0], c.execute('SELECT COUNT(*),MAX(changed) FROM renewal_edits').fetchone(),
                    c.execute('SELECT COUNT(*) FROM renewal_dirty').fetchone()[0])
    s0 = snap()
for label, extra in [('mangler', {}), ('tom', {'build': ''}), ('kun mellemrum', {'build': '  '}), ('forkert', {'build': 'gammel-udgave'})]:
    for field, value in (('customer_status', 'Booket'), ('comment', 'må ikke gemmes')):
        try:
            renewal.update(db, dict(extra, rids=sel3, field=field, value=value)); check(False, f'Udgavenummer {label}: afvist ({field})')
        except renewal.Stale as e:
            pass
    for action in ('confirm', 'dismiss'):
        try:
            renewal.update(db, dict(extra, rids=sel3, action=action)); check(False, f'Udgavenummer {label}: afvist ({action})')
        except renewal.Stale:
            pass
with sqlite3.connect(db) as c:
    s1 = snap()
check(s0 == s1, 'Uden gyldigt udgavenummer (mangler, tomt, forkert) ændres ingen linjer – hverken status, kommentar, hændelser eller log')
try:
    renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'rids': sel3, 'field': 'comment', 'value': 'x'})
except renewal.Stale as e:
    check('Intet er gemt' in str(e) and 'Genindlæs' in str(e), f'Tydelig dansk besked ved manglende udgavenummer')

print('9) Ens regler for numre:')
k = INST(3)
variants = [SER(9).lower(), SER(12)[:4] + '-' + SER(12)[4:], '"' + SER(15) + '"', k + '.0', '\u00a0' + INST(18), '\t' + INST(21)]
m = renewal.search(db, {'q': ' '.join(variants)})['multi']
check(m['asked'] == 6 and m['found'] == 6 and not m['not_found'], f"Små bogstaver, bindestreg, anførselstegn, '.0', hårdt mellemrum og tabulator: {m['found']}/6")
dotted = '{:,}'.format(int(INST(27))).replace(',', '.')
m = renewal.search(db, {'q': dotted + ' ' + SER(9)})['multi']
check(m['found'] == 2, f'Tusindtalspunktum fra Excel ({dotted}) genkendes')
m = renewal.search(db, {'q': '1,00000E+07 ' + SER(9)})['multi']
check(m['rounded'] == ['1.00000E+07'] and not m['not_found'], 'Tal afrundet af Excel (1,00000E+07) vises for sig med forklaring')
hid = str(int(later_major) + 2)
m = renewal.search(db, {'q': f'{hid}.0 ' + SER(9)})['multi']
check(m['only_cisco'] == [hid], "Samme regel i Ciscos rå data ('.0' på en del under en linje, der ikke tæller)")
with sqlite3.connect(db) as c:
    plan = ' '.join(str(x[-1]) for x in c.execute('EXPLAIN QUERY PLAN SELECT 1 FROM ccwr_lines WHERE ' + renewal.SQL_NUM.format('serial') + '=?', ('X',)))
check('ccwr_sern_idx' in plan, 'Opslag i Ciscos rå data bruger indeks')

print('10) Sikker opdatering (checkpoint):')
import tempfile
sys.argv = sys.argv[:1]
import app
tdb = os.path.join(tempfile.mkdtemp(), 'x.db')
c1 = sqlite3.connect(tdb); c1.execute('PRAGMA journal_mode=WAL'); c1.execute('CREATE TABLE t(a)'); c1.execute('INSERT INTO t VALUES(1)'); c1.commit()
reader = sqlite3.connect(tdb, isolation_level=None); reader.execute('BEGIN'); reader.execute('SELECT * FROM t').fetchall()
c1.execute('INSERT INTO t VALUES(2)'); c1.commit()
check(app.db_checkpoint(tdb, tries=2) is False, 'Checkpoint, der ikke kan gennemføres (samtidig læsning), meldes som fejl')
reader.execute('COMMIT'); reader.close()
check(app.db_checkpoint(tdb) is True, 'Checkpoint lykkes, når databasen er ledig')
c1.close()

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
