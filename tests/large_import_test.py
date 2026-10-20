"""v1.20.1: store CCW-R-eksporter, software-minor-linjer og sikker import. Kun opdigtede data.

Kør fra repo-roden:
  python tests/large_import_test.py            (standard: 120.003 linjer, ca. 1-2 minutter)
  python tests/large_import_test.py 600000     (flere linjer, tager længere tid)
Del 5 (upload gennem programmet) køres kun, hvis programmet kører (python app.py) – ellers springes den over.
"""
import os, sys, io, re, json, time, socket, sqlite3, hashlib, tempfile, glob
import urllib.request as U, urllib.error
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import ccwr_lines

N = int(sys.argv[1]) if len(sys.argv) > 1 else 120_003
os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/large.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
ccwr_lines.setup(db)
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg); fails.append(msg) if not ok else None

HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]

def line(i, **kw):
    d = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': str(90_000_000 + i // 40), 'Status': 'ACTIVE',
         'End Date': '15-Jun-2027', 'PAK/Serial Number': 'FOCX%08d' % i, 'Instance Number': str(10_000_000 + i),
         'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': str(1000 + i % 700),
         'End Customer GU': str(500 + i % 200), 'End Customer Name': 'TESTKUNDE %d A/S' % (i % 700), 'Item Type': 'CHASSIS',
         'Major/Minor': 'Major', 'Quantity': '1'}
    d.update(kw)
    return d

def xlsx(rows, path=None):
    """Write a CCW-R-like file (header block + LineDetails). rows: iterable of dicts. Returns bytes or writes path."""
    target = path or io.BytesIO()
    wb = xlsxwriter.Workbook(target, {'constant_memory': True, 'in_memory': path is None})
    ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', '20-Oct-2026']); ws.write_row(4, 0, HDR)
    for n, r in enumerate(rows):
        ws.write_row(5 + n, 0, [r.get(h, '') for h in HDR])
    wb.close()
    return None if path else target.getvalue()

def snapshot():
    with sqlite3.connect(db) as c:
        h = hashlib.sha256()
        for r in c.execute('SELECT line_key,category,end_date_iso,status,in_latest,last_import_id FROM ccwr_lines ORDER BY line_key'):
            h.update(repr(r).encode())
        return (h.hexdigest(), c.execute('SELECT COUNT(*) FROM ccwr_lines').fetchone()[0],
                c.execute('SELECT COUNT(*) FROM ccwr_imports').fetchone()[0],
                c.execute("SELECT COUNT(*) FROM sqlite_master WHERE name='ccwr_history'").fetchone()[0] and
                c.execute('SELECT COUNT(*) FROM ccwr_history').fetchone()[0])

# ------------------------------------------------------------------ 1) software-minor-linjer
print('1) Klassificering af software-minor-linjer:')
nc = {'Subscription ID/Contract Number': '', 'Status': 'NEVER COVERED', 'End Date': '', 'Service SKU': '', 'Service Level/Offer Type': ''}
rows = [line(1, **{'Item Type': 'Software', 'Service SKU': 'L-LIC-TEST', 'Service Level/Offer Type': ''}),            # licens (hovedlinje)
        line(2, **dict(nc, **{'Item Type': 'SOFTWARE', 'Major/Minor': 'Minor', 'Parent Instance Number': '10000001'})),  # software-minor uden aftale
        line(3, **dict(nc, **{'Item Type': 'SOFTWARE', 'Major/Minor': 'Minor', 'Parent Instance Number': '10000001'})),
        line(4, **nc),                                                                                                   # hardware uden service
        line(5, **dict(nc, **{'Item Type': 'SOFTWARE', 'Major/Minor': 'Major'}))]                                        # software-hovedlinje uden aftale
p = ccwr_lines.preview(db, xlsx(rows), 'CCWR_Licenser_test.xlsx')
check(p['counts']['license'] == 3 and p['counts']['uncovered'] == 2, f"Forhåndsvisning: 3 licens, 2 udækkede ({p['counts']})")
ccwr_lines.confirm(db, p['token'], 'CCWR_Licenser_test.xlsx', '', 'license')
with sqlite3.connect(db) as c:
    cat = dict(c.execute("SELECT instance,category FROM ccwr_lines").fetchall())
check(cat['10000002'] == cat['10000003'] == 'license', 'Software-minor uden aftale (NEVER COVERED) -> licens, ikke udækket enhed')
check(cat['10000004'] == 'uncovered', 'Fysisk enhed uden service (CHASSIS) -> stadig udækket enhed')
check(cat['10000005'] == 'uncovered', 'Software-hovedlinje uden aftale -> uændret (udækket)')
check(cat['10000001'] == 'license', 'Licens-hovedlinje -> licens')
with sqlite3.connect(db) as c:
    c.execute('DELETE FROM ccwr_lines'); c.execute('DELETE FROM ccwr_imports'); c.execute('DELETE FROM ccwr_history')

# ------------------------------------------------------------------ 2) grænsen for antal linjer
print('2) Grænse for antal linjer (tæt på grænsen):')
check(ccwr_lines.MAX_ROWS == 2_500_000 and ccwr_lines.MAX_BYTES == 600_000_000, 'Grænser: 2.500.000 linjer og 600 MB')
saved = ccwr_lines.MAX_ROWS
ccwr_lines.MAX_ROWS = 1000  # samme kode, lavere grænse, så testen er hurtig
try:
    p = ccwr_lines.preview(db, xlsx(line(i) for i in range(1000)), 'graense.xlsx')
    check(p['rows'] == 1000, 'Præcis på grænsen (1.000 af 1.000) accepteres')
    ccwr_lines.cancel(db, p['token'])
    try:
        ccwr_lines.preview(db, xlsx(line(i) for i in range(1001)), 'over.xlsx')
        check(False, 'Én linje over grænsen afvises')
    except ValueError as e:
        check('maks. 1.000' in str(e) and '400.000' not in str(e), f'Én linje over grænsen afvises med korrekt tal: "{e}"')
    with sqlite3.connect(db) as c:
        check(c.execute('SELECT COUNT(*) FROM ccwr_stage').fetchone()[0] == 0, 'Afvist fil efterlader intet i mellemlageret')
finally:
    ccwr_lines.MAX_ROWS = saved
src = open('ccwr_lines.py', encoding='utf-8').read()
check('400.000' not in src and 'maks. 90 MB' not in src, 'Ingen gamle grænser (400.000 / 90 MB) i fejlbeskederne')

# ------------------------------------------------------------------ 3) stor import: ingen tab, ingen dubletter
print('3) Stor import (' + f'{N:,}'.replace(',', '.') + ' linjer, batch á ' + f'{ccwr_lines.BATCH:,}'.replace(',', '.') + '):')
big = os.path.abspath('tdb/large_ccwr.xlsx')
dups = {N - 3, N - 2, N - 1}  # tre linjer med samme kontrakt og instans som linje 0 -> får egne nøgler (#2, #3, #4)
def big_rows(end='15-Jun-2027', extra=0):
    for i in range(N + extra):
        yield line(0, **{'End Date': end, 'PAK/Serial Number': 'FOCX%08d' % i}) if i in dups else line(i, **{'End Date': end})
t = time.time(); xlsx(big_rows(), big); print(f'     testfil skrevet: {os.path.getsize(big) / 1e6:.0f} MB på {time.time() - t:.0f} s')
t = time.time(); p = ccwr_lines.preview(db, big, os.path.basename(big)); tp = time.time() - t
t = time.time(); r = ccwr_lines.confirm(db, p['token'], 'large.xlsx', '', 'service'); tc = time.time() - t
print(f'     forhåndsvisning {tp:.0f} s · import {tc:.0f} s')
with sqlite3.connect(db) as c:
    n_lines, n_keys, n_latest = c.execute("SELECT COUNT(*),COUNT(DISTINCT line_key),SUM(in_latest) FROM ccwr_lines WHERE category='service'").fetchone()
    first = dict(c.execute("SELECT line_key,first_seen FROM ccwr_lines WHERE line_key LIKE '%|10000017'").fetchall())
check(p['rows'] == N and r['rows'] == N, f'Alle {N} linjer læst og importeret')
check(n_lines == n_keys == n_latest == N, f'I databasen: {n_lines} linjer, {n_keys} unikke nøgler, {n_latest} i seneste eksport (ingen tab, ingen dubletter)')
time.sleep(1.1)
p = ccwr_lines.preview(db, big, 'large.xlsx'); ccwr_lines.confirm(db, p['token'], 'large2.xlsx', '', 'service')
with sqlite3.connect(db) as c:
    n2 = c.execute("SELECT COUNT(*),SUM(in_latest) FROM ccwr_lines WHERE category='service'").fetchone()
    first2 = dict(c.execute("SELECT line_key,first_seen FROM ccwr_lines WHERE line_key LIKE '%|10000017'").fetchall())
check(tuple(n2) == (N, N), 'Samme fil importeret igen: stadig præcis samme antal linjer (ingen dubletter)')
check(first == first2 and first, '"Først set" bevares ved ny import')

# ------------------------------------------------------------------ 4) fejl under bekræftelse
print('4) Fejl midt i importen (efter flere batches er skrevet):')
xlsx(big_rows(end='15-Dec-2027', extra=500), big)  # ny slutdato på alle + 500 nye linjer
p = ccwr_lines.preview(db, big, 'large3.xlsx')
before = snapshot()
real_iso, calls = ccwr_lines.iso_date, [0]
stop_at = p['rows'] + 7 * ccwr_lines.BATCH * len(ccwr_lines.DATE_FIELDS) + 1  # efter historik-sammenligning + 7 hele batches
def failing_iso(v):
    calls[0] += 1
    if calls[0] >= stop_at:
        raise RuntimeError('Simuleret fejl (fx disk fuld) midt i importen')
    return real_iso(v)
ccwr_lines.iso_date = failing_iso
try:
    ccwr_lines.confirm(db, p['token'], 'large3.xlsx', '', 'service')
    check(False, 'Fejlen stopper importen')
except RuntimeError:
    check(True, f'Fejlen stopper importen (i batch {((calls[0] - p["rows"]) // len(ccwr_lines.DATE_FIELDS)) // ccwr_lines.BATCH + 1})')
finally:
    ccwr_lines.iso_date = real_iso
after = snapshot()
check(after == before, 'Eksisterende data er uændret: samme linjer, slutdatoer, status, "i seneste eksport", importliste og historik')
with sqlite3.connect(db) as c:
    check(c.execute("SELECT COUNT(*) FROM ccwr_lines WHERE end_date_iso='2027-12-15'").fetchone()[0] == 0, 'Ingen halvt opdaterede linjer (ingen nye slutdatoer gemt)')
    check(c.execute('SELECT COUNT(*) FROM ccwr_stage WHERE token=?', (p['token'],)).fetchone()[0] == N + 500, 'Forhåndsvisningen er bevaret, så importen kan prøves igen')
r = ccwr_lines.confirm(db, p['token'], 'large3.xlsx', '', 'service')
with sqlite3.connect(db) as c:
    n3 = c.execute("SELECT COUNT(*),SUM(in_latest),SUM(end_date_iso='2027-12-15') FROM ccwr_lines WHERE category='service'").fetchone()
check(tuple(n3) == (N + 500, N + 500, N + 500), 'Nyt forsøg lykkes: alle linjer opdateret + 500 nye, ingen dubletter')
os.remove(big)

# ------------------------------------------------------------------ 5) upload gennem programmet (kræver kørende program)
print('5) Upload gennem programmet:')
try:
    page = U.urlopen('http://127.0.0.1:8765/', timeout=3).read().decode()
except OSError:
    page = None
    print('     SPRUNGET OVER – programmet kører ikke (start python app.py i en mappe uden rigtig database)')
if page:
    tok = re.search(r"'X-CRM-Token',\s*'([^']+)'|const T='([^']+)'", page)
    TOKEN = [g for g in tok.groups() if g][0]
    tmpdir = tempfile.gettempdir()
    temps = lambda: set(glob.glob(os.path.join(tmpdir, 'ccwr_*.xlsx')))
    start = temps()
    def post(body, length=None, name='CCWR_test.xlsx'):
        req = U.Request('http://127.0.0.1:8765/api/ccwr/preview', data=body, method='POST',
                        headers={'X-CRM-Token': TOKEN, 'X-Filename': name, 'Content-Length': str(length if length is not None else len(body))})
        try:
            r = U.urlopen(req, timeout=120); return r.status, json.loads(r.read())
        except urllib.error.HTTPError as e:
            return e.code, json.loads(e.read())
    # a) afbrudt upload: lover 5 MB, sender 200 KB og lukker forbindelsen
    s = socket.create_connection(('127.0.0.1', 8765))
    s.sendall((f'POST /api/ccwr/preview HTTP/1.1\r\nHost: 127.0.0.1:8765\r\nX-CRM-Token: {TOKEN}\r\nX-Filename: afbrudt.xlsx\r\n'
               f'Content-Length: 5000000\r\n\r\n').encode() + b'x' * 200_000)
    time.sleep(0.5); s.close(); time.sleep(2)  # forbindelsen lukkes midt i filen
    check(temps() <= start, 'Afbrudt upload: den midlertidige fil er slettet')
    check(U.urlopen('http://127.0.0.1:8765/', timeout=5).status == 200, 'Afbrudt upload: programmet kører videre')
    # b) ødelagt fil
    st, d = post(b'PK\x03\x04 det her er ikke en excel-fil' * 1000)
    check(st == 400 and 'gyldig Excel' in d.get('error', ''), f'Ødelagt fil afvises med forklaring ("{d.get("error", "")}")')
    check(temps() <= start, 'Ødelagt fil: den midlertidige fil er slettet')
    # c) for stor fil: afvises med det samme (uden at modtage den)
    s = socket.create_connection(('127.0.0.1', 8765))
    s.sendall((f'POST /api/ccwr/preview HTTP/1.1\r\nHost: 127.0.0.1:8765\r\nX-CRM-Token: {TOKEN}\r\nX-Filename: stor.xlsx\r\n'
               f'Content-Length: {600_000_001}\r\n\r\n').encode())
    s.settimeout(10); buf = b''
    try:
        while b'maks.' not in buf:  # svaret kan komme i flere bidder
            part = s.recv(4096)
            if not part: break
            buf += part
    except socket.timeout:
        pass
    resp = buf.decode('utf-8', 'replace'); s.close()
    check(' 400 ' in resp.split('\r\n')[0] and 'maks. 600 MB' in resp, 'Fil over 600 MB afvises med forklaring')
    check(temps() <= start, 'For stor fil: ingen midlertidig fil efterladt')
    # d) gyldig fil
    st, d = post(xlsx(line(i) for i in range(50)))
    check(st == 200 and d['rows'] == 50, 'Gyldig fil gennem programmet: 50 linjer i forhåndsvisningen')
    check(temps() <= start, 'Gyldig fil: den midlertidige fil er slettet efter læsning')
    U.urlopen(U.Request('http://127.0.0.1:8765/api/ccwr/cancel', data=json.dumps({'token': d['token']}).encode(),
                        headers={'X-CRM-Token': TOKEN}), timeout=10)

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
