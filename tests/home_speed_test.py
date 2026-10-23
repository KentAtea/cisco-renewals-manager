"""#84 (v1.35.3): Forsiden (Min side / Min uge) laver ikke unødvendigt arbejde – og giver præcis samme resultat som før.
1) Genvejen i renewal.classify_row (linjer uden tilbud og uden kurv) giver samme tilbudsbehandling som pmc.link_for_row
   for alle kombinationer af instans, serie, kurvnøgle og dato – også med tilbud og kurve, der rammer linjen.
2) Med Fornyelsesoverblikket indlæser forsiden hverken PMC-rækker eller EA-opslaget over alle Cisco-linjer (de bruges ikke).
   Med det gamle PMC-grundlag (skiftedato frem i tiden) er gennemløbet uændret.
3) Hastighed med kontrol af tal: forsiden på syntetiske data.
Kun opdigtede data. Kør fra repo-roden: python tests/home_speed_test.py   (stor test: python tests/home_speed_test.py 300000)"""
import os, sys, io, time, sqlite3, datetime, itertools
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import ccwr_lines, pmc, renewal, home, subscriptions, eastate

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

print('1) Genvejen giver samme tilbudsbehandling som den fulde kobling:')
T = datetime.date.today().isoformat()
OLD = (datetime.date.today() - datetime.timedelta(days=400)).isoformat()
def q(i, **kw):   # én tilbudspost i koblingstabellen
    m = {'id': i, 'draft': f'KL-{i}', 'kind': 'renewal', 'status': 'Sendt til kunden', 'latest': True, 'period': '', 'excluded': False, 'booked': False}
    m.update(kw); return m
links = pmc.Links({('I', '1000001'): [q(1)], ('I', '1000002'): [q(2, excluded=True)], ('I', '1000003'): [q(3, unsafe=True)],
                   ('S', 'FOCX0001'): [q(4, status='Kladde')], ('S', 'FOCX0002'): [q(5, period=OLD)], ('I', '1000004'): [q(6, status='Godkendt', ident='IDENT-X')]})
links.baskets = {'ident': {'IDENT-B': [{'id': 9, 'number': 'GK-00001', 'name': 'Kurv', 'period': '', 'ident': 'IDENT-B'}]},
                 'I': {'1000005': [{'id': 9, 'number': 'GK-00001', 'name': 'Kurv', 'period': '', 'ident': ''}]},
                 'S': {'FOCX0005': [{'id': 9, 'number': 'GK-00001', 'name': 'Kurv', 'period': '', 'ident': ''}]}, 'P': {}, 'known': {}}
INSTANCES = ['', '1000001', '1000001.0', '1000002', '1000003', '1000004', '1000005', '1000099']
SERIALS = ['', 'FOCX0001', 'focx0001', ' FOCX0002 ', 'FOCX0005', 'FOCX0099']
IDENTS = ['', 'IDENT-B', 'IDENT-X', 'IDENT-Z']
DATES = ['', T]
def reference(r, lk):   # den fulde beregning, som classify_row brugte før #84
    return pmc.link_for_row({'instance': r.get('instance'), 'serial': r.get('serial'), 'end_iso': r.get('end_iso'), 'basket_ident': r.get('ident')}, lk)['treatment']
for label, lk in [('med tilbud og kurve', links), ('med tilbud, uden kurve', pmc.Links(dict(links))), ('uden tilbud og kurve', pmc.Links())]:
    diff, fast, n = [], 0, 0
    for inst, ser, ident, end in itertools.product(INSTANCES, SERIALS, IDENTS, DATES):
        r = {'instance': inst, 'serial': ser, 'ident': ident, 'end_iso': end, 'customer_status': '', 'nav': '', 'pmc_id': None}
        n += 1
        got = renewal.classify_row(r, {}, lk)[3]
        if got != reference(r, lk): diff.append((inst, ser, ident, end, got, reference(r, lk)))
        fast += renewal._unlinked(r, lk)
    check(not diff, f'{label}: {n} kombinationer giver samme behandling som før ({len(diff)} afvigelser {diff[:2]})')
    print(f'       genvejen brugt i {fast} af {n}')
check(renewal._unlinked({'instance': '1000099', 'serial': 'FOCX0099', 'ident': 'IDENT-Z'}, links), 'En linje uden tilbud og uden kurv bruger genvejen')
check(not renewal._unlinked({'instance': '1000001.0', 'serial': '', 'ident': ''}, links), 'Instansnummer "1000001.0" genkendes som 1000001 (fuld kobling)')
check(not renewal._unlinked({'instance': '', 'serial': 'focx0001', 'ident': ''}, links), 'Serienummer med små bogstaver genkendes (fuld kobling)')
check(not renewal._unlinked({'instance': '1000099', 'serial': '', 'ident': 'IDENT-B'}, links), 'Linje i en kurv (kurvnøgle) bruger den fulde kobling')
check(not renewal._unlinked({'instance': '1000005', 'serial': '', 'ident': ''}, links), 'Linje i en kurv (instans, uden kurvnøgle) bruger den fulde kobling')
check(renewal.classify_row({'instance': '1000001'}, {}, None)[3] == '', 'Uden koblingstabel: ingen behandling (uændret)')

# ---------------------------------------------------------------- syntetisk datasæt
N = int(sys.argv[1]) if len(sys.argv) > 1 else 30000
os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/home_speed.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
ccwr_lines.setup(db); pmc.setup(db); renewal.setup(db); home.setup(db); subscriptions.setup(db)
with sqlite3.connect(db) as c: c.execute('PRAGMA journal_mode=WAL')
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
TD = datetime.date.today()
def d(days): return (TD + datetime.timedelta(days=days)).strftime('%d-%b-%Y')
SER = lambda i: 'FOCX%08d' % i
INST = lambda i: str(10_000_000 + i)
def line(i):   # 1 hovedlinje pr. 3 linjer; spredt over seneste og næste 12 mdr. og senere; hver 25. hovedlinje under EA
    major = i % 3 == 0
    days = 500 if (i // 3) % 10 == 9 else (-200 + i % 560)
    return {'Product /Offer Name': 'C9300-48P' if major else 'PWR-C1-715WAC', 'Subscription ID/Contract Number': str(90_000_000 + i // 60),
            'Status': 'ACTIVE', 'End Date': d(days), 'PAK/Serial Number': SER(i), 'Instance Number': INST(i), 'Service SKU': 'CON-SNT-C9300',
            'Service Level/Offer Type': 'EAEMB' if major and (i // 3) % 25 == 7 else 'SNT', 'End Customer ID': str(1000 + (i // 3) % 400),
            'End Customer GU': str(500 + (i // 3) % 150), 'End Customer Name': 'TESTKUNDE %d A/S' % ((i // 3) % 400), 'Item Type': 'CHASSIS' if major else 'POWER SUPPLY',
            'Major/Minor': 'Major' if major else 'Minor', 'Parent Instance Number': '' if major else INST(i - i % 3), 'Quantity': '1'}
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True, 'constant_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', TD.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for n, r in enumerate(line(i) for i in range(N)): ws.write_row(5 + n, 0, [r.get(h, '') for h in HDR])
wb.close()
p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
STAT = ['', '', '', 'Booket', 'I gang', 'Fravalgt', '']
with sqlite3.connect(db) as c:
    cols = {x[1] for x in c.execute('PRAGMA table_info(pmc_rows)')}
    iid = c.execute("INSERT INTO pmc_imports(filename,imported,row_count,mapping) VALUES('pmc.xlsx',?,0,'{}')", (TD.isoformat(),)).lastrowid
    rs, keys = [], None
    for k in range(0, N, 15):   # hver 5. hovedlinje står i PMC-arket, med status, fravalg og tilbudsnr.
        v = {'import_id': iid, 'customer': 'TESTKUNDE %d A/S' % ((k // 3) % 400), 'product': 'C9300-48P', 'serial': SER(k), 'instance': INST(k),
             'expiry': d(-200 + k % 560), 'owner': ['ANDA', 'Bo', 'Carl'][k % 3], 'opportunity': '667', 'selection': 'Fravalgt' if k % 45 == 0 else 'Tilvalgt',
             'service': 'SNT', 'quantity': '1', 'customer_status': STAT[k % len(STAT)], 'offer': ('TB%06d' % k) if k % 7 == 0 else ''}
        keys = [x for x in v if x in cols]; rs.append([v[x] for x in keys])
    c.executemany(f'INSERT INTO pmc_rows({",".join(keys)}) VALUES({",".join("?" * len(keys))})', rs)
renewal.rebuild(db, force=True)

print('2) Forsiden henter ikke data, den ikke bruger:')
calls = {'eastate': 0}
_orig = eastate.load
def counted(c):
    calls['eastate'] += 1; return _orig(c)
eastate.load = counted
ov = home.overview(db, {})
check(ov['source'] == 'Fornyelsesoverblik' and calls['eastate'] == 0, f"Fornyelsesoverblikket: intet EA-opslag over alle Cisco-linjer ({calls['eastate']} kald)")
wl = renewal.work_lines(db)
check(ov['lines'] == len(wl) and ov['lines'] > 0, f"Forsiden tæller de samme linjer som Fornyelsesoverblikket ({ov['lines']} / {len(wl)})")
ea_new = renewal.ea_hidden(db, '')
check(ov['ea_hidden'] == ea_new and ea_new > 0, f"Linjer under EA tælles fortsat (fra Fornyelsesoverblikket: {ov['ea_hidden']})")
with sqlite3.connect(db) as c:   # det gamle grundlag: skiftedato frem i tiden -> PMC-arket bruges som før
    c.execute("INSERT INTO renewal_meta(k,v) VALUES('switch_date','2099-01-01') ON CONFLICT(k) DO UPDATE SET v=excluded.v")
calls['eastate'] = 0
old = home.overview(db, {})
with sqlite3.connect(db) as c:
    pmc_n = c.execute('SELECT COUNT(*) FROM pmc_rows').fetchone()[0]
check(old['source'] == 'PMC-ark' and calls['eastate'] == 1 and old['lines'] + old['ea_hidden'] == pmc_n,
      f"PMC-grundlaget: uændret gennemløb ({old['lines']} linjer + {old['ea_hidden']} under EA = {pmc_n} PMC-rækker)")
with sqlite3.connect(db) as c:
    c.execute("DELETE FROM renewal_meta WHERE k='switch_date'")
eastate.load = _orig

print('3) Hastighed (forsiden, samme tal hver gang):')
times, sigs = [], set()
for _ in range(5):
    a = time.perf_counter(); r = home.overview(db, {}); times.append(time.perf_counter() - a)
    sigs.add((r['lines'], r['ea_hidden'], repr(r['kpi']), repr(r['quarters'])))
best, worst = min(times), max(times)
print(f'       {len(wl):,} linjer i Fornyelsesoverblikket · bedste {best:.2f} sek. · langsomste {worst:.2f} sek.'.replace(',', '.'))
check(len(sigs) == 1, 'Samme tal i alle fem kørsler')
limit = 2.0 * max(1, len(wl) / 25000)
check(best < limit, f'Forsiden under {limit:.1f} sek. ved {len(wl):,} linjer ({best:.2f} sek.)'.replace(',', '.'))

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
