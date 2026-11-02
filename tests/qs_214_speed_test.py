"""#214 (v1.46.0): hastighed i QS-listen og Fornyelsesoverblikket med en stor QS-fil.
QS-linjerne lægges direkte i QS-lageret (som efter en import), så testen måler listen og ikke selve importen. Måler: første
åbning (matchtilstanden regnes ud for alle linjer), åbning igen, søgning, Matchtilstand, Slutdato, kolonnefilter, sortering
(også Debitor Nummer som tekst), sideskift og filterværdier – og at Fornyelsesoverblikkets søgning ikke bliver langsommere,
når QS-listen er åbnet (overblikket henter intet fra QS-listen).
Kør fra repo-roden: python tests/qs_214_speed_test.py            (50.000 QS-linjer, egen database i tdb/)
                     python tests/qs_214_speed_test.py 300000     (programmets loft, qs.MAX_ROWS)
Kun opdigtede data (TESTKUNDE …)."""
import os, sys, io, json, time, sqlite3, datetime, statistics
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, renewal, qs

N = int(sys.argv[1]) if len(sys.argv) > 1 else 50000
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/qs_214_speed.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db); app.init()
T = datetime.date.today()
NC = 3000   # Cisco-linjer, som en del af QS-linjerne matcher
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
end = lambda n: T + datetime.timedelta(days=n % 400 - 30)
for n in range(NC):
    row = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '7%07d' % n, 'Status': 'ACTIVE', 'End Date': end(n).strftime('%d-%b-%Y'),
           'PAK/Serial Number': 'FOCS%06d' % n, 'Instance Number': str(3000000 + n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
           'End Customer ID': str(n % 97), 'End Customer Name': 'TESTKUNDE %03d A/S' % (n % 97), 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
    ws.write_row(5 + n, 0, [row.get(h, '') for h in HDR])
wb.close()
p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
renewal.rebuild(db, force=True)
print(f'Database: {NC:,} Cisco-linjer · {N:,} QS-linjer'.replace(',', '.'))
with sqlite3.connect(db) as c:
    iid = c.execute("INSERT INTO qs_imports(filename,sha256,imported,actor,sheet,row_count,counts,columns) VALUES('qs.xlsx','x',?, 'Anna','Sheet1',?,'{}','[]')",
                    (datetime.datetime.now().isoformat(timespec='seconds'), N)).lastrowid
    cols = ['uid', 'ident', 'end_iso'] + qs.FIELDS + ['row_number', 'first_import', 'last_import']
    def rec(i):
        inst = str(3000000 + i) if i < NC else str(5000000 + i)
        e = end(i).isoformat()
        d = {f: '' for f in qs.FIELDS}
        d.update(instance=inst, serial='FOCS%06d' % i, product='C9300-48P', d_item_end=e, debitor_name='TESTKUNDE %03d A/S' % (i % 97),
                 debitor_no='%07d' % (i % 5000), owner='Bo', kam='Carl', offer='QS-%d' % i, selection='Tilvalgt', service='SNT', quantity='1')
        return ['I:' + inst + '#' + e, 'I:' + inst, e] + [d[f] for f in qs.FIELDS] + [i + 2, iid, iid]
    c.executemany(f'INSERT INTO qs_lines({",".join(cols)}) VALUES({",".join("?" for _ in cols)})', (rec(i) for i in range(N)))

def timed(label, f, limit):
    t0 = time.perf_counter(); r = f(); dt = time.perf_counter() - t0
    check(dt <= limit, f'{label}: {dt:.2f} s (grænse {limit} s)'); return r
LIM = 2.0 if N <= 60000 else 5.0
renewal.search(db, {})   # varm op (samme forudsætninger før og efter)
def ov():
    ts = []
    for _ in range(5):
        t0 = time.perf_counter(); renewal.search(db, {'q': 'TESTKUNDE 01'}); ts.append(time.perf_counter() - t0)
    return statistics.median(ts)
before = ov()
d = timed('Første åbning af QS-listen (matchtilstand for alle linjer)', lambda: qs.list_lines(db, {}), 60.0 if N > 60000 else 20.0)
check(d['stats']['lines'] == N and d['stats']['matched'] == NC and d['stats']['unmatched'] == N - NC, f'Nøgletal passer ({d["stats"]})')
timed('Åbning igen', lambda: qs.list_lines(db, {}), LIM)
timed('Søgning (kunde)', lambda: qs.list_lines(db, {'q': 'testkunde 042'}), LIM)
r = timed('Søgning (debitornummer med nuller)', lambda: qs.list_lines(db, {'q': '0004999'}), LIM)
check(r['total'] == len(range(4999, N, 5000)), f'Søgningen finder de rigtige linjer ({r["total"]})')
timed('Matchtilstand Kun i QS', lambda: qs.list_lines(db, {'match': 'unmatched'}), LIM)
timed('Slutdato inden 90 dage', lambda: qs.list_lines(db, {'expiry': '90'}), LIM)
timed('Kolonnefilter Kunde', lambda: qs.list_lines(db, {'cf': json.dumps({'customer': {'in': ['TESTKUNDE 007 A/S']}})}), LIM)
r = timed('Sortering Debitor Nummer (tekst)', lambda: qs.list_lines(db, {'sort': 'debitor_no', 'dir': 'desc'}), LIM)
check(r['rows'][0]['debitor_no'] == '0004999', 'Højeste debitornummer (tekst) står først')
timed('Sortering Slut', lambda: qs.list_lines(db, {'sort': 'd_item_end'}), LIM)
timed('Sidste side', lambda: qs.list_lines(db, {'offset': str(N - 10)}), LIM)
timed('Filterværdier Debitor Nummer', lambda: qs.list_values(db, {'col': 'debitor_no'}), LIM)
timed('Filterværdier Matchtilstand', lambda: qs.list_values(db, {'col': 'match'}), LIM)
after = ov()
check(after <= before * 1.5 + 0.05, f'Fornyelsesoverblikkets søgning er ikke langsommere med QS-listen åbnet ({before:.3f} s → {after:.3f} s)')
print('\n' + ('ALLE #214-HASTIGHEDSTESTS OK' if not fails else f'{len(fails)} FEJL'))
sys.exit(1 if fails else 0)
