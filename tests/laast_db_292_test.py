"""#292: CCW-R-forhåndsvisningen må ikke låse databasen. Kun opdigtede data (TESTKUNDE …).

Kør fra repo-roden:
  python tests/laast_db_292_test.py                 standard: fil med 8.000 linjer (ca. 1 minut)
  python tests/laast_db_292_test.py 800000          teamets størrelse (tager længere tid – testfilen skrives først)
  python tests/laast_db_292_test.py 800000 --speeddb 800000
                                                    som ovenfor, men mod en database med 800.000 gemte Cisco-linjer
                                                    (tests/ccwr_speed_data.py – samme data som ccwr_speed_test.py 800000)
Kontrollerer:
 1) kort lås: en anden, der gemmer (som status, kolonnevalg, login-hændelser), venter højst kort under hele forhåndsvisningen
 2) Annullér rydder i små bidder (kort lås)
 3) kun én forhåndsvisning ad gangen – en ny afvises med en dansk besked, mens browseren bag den første venter
 4) en opgivet forhåndsvisning stopper på serveren, og det, den nåede at skrive, fjernes
 5) en ny forhåndsvisning overtager, når den forrige er opgivet (ny fil i samme fane)
 6) de lange aflæsninger afbrydes, når forhåndsvisningen er opgivet
 7) fejl i filen frigiver pladsen og efterlader intet i mellemlageret
 8) resultatet og importen er som før
 9) Annullér og Importér af samme forhåndsvisning overlapper aldrig (review AFL-306-2) – ingen delmængde importeres; kapløbet
    mellem Annullérs kontrol og Importérs registrering har altid præcis én vinder (review AFL-306-5)
10) "database is locked" oversættes til en dansk besked
"""
import os, sys, io, time, json, sqlite3, threading, argparse, shutil
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import ccwr_lines, datakontrol

ap = argparse.ArgumentParser()
ap.add_argument('n', nargs='?', type=int, default=8000)
ap.add_argument('--speeddb', type=int, default=0)
ap.add_argument('--limit', type=float, default=3.0, help='længste tilladte ventetid for en anden skrivning (sek.)')
a = ap.parse_args()
N = a.n
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/laast_db_292.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
if a.speeddb:
    import ccwr_speed_data
    sys.path.insert(0, os.path.abspath('tests'))
    t = time.time(); ccwr_speed_data.build(db, a.speeddb); print(f'     database med {a.speeddb:,}'.replace(',', '.') + f' gemte Cisco-linjer bygget på {time.time() - t:.0f} s')
ccwr_lines.setup(db)
with sqlite3.connect(db) as c:   # som programmet (app.db_wal): læsning og skrivning blokerer ikke hinanden
    c.execute('PRAGMA journal_mode=WAL')
    c.execute('CREATE TABLE IF NOT EXISTS gem_292 (id INTEGER PRIMARY KEY, status TEXT, t REAL)')

HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]

KEYCOLS = {'Product /Offer Name', 'Subscription ID/Contract Number', 'Status', 'End Date', 'Start Date', 'PAK/Serial Number', 'Instance Number',
           'Service SKU', 'Service Level/Offer Type', 'End Customer ID', 'End Customer GU', 'End Customer Name', 'Item Type', 'Major/Minor',
           'Quantity', 'Renewed From Instance', 'Renewed To Instance', 'Potential Takeover', 'Parent Instance Number', 'Parent Serial Number',
           'Line Cancelled', 'Termination Date'}
# Alle Ciscos øvrige kolonner udfyldt med opdigtede værdier – samme bredde som en Custom Report med alle kolonner
FILL = [h for h in HDR if h not in KEYCOLS and 'Date' not in h]

def line(i, **kw):
    d = {h: 'TESTVÆRDI %d' % (i % 997) for h in FILL}
    d.update({'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': str(90_000_000 + i // 40), 'Status': 'ACTIVE',
         'End Date': '15-Jun-2027', 'Start Date': '16-Jun-2026', 'PAK/Serial Number': 'FOCX%08d' % i, 'Instance Number': str(10_000_000 + i),
         'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': str(1000 + i % 700),
         'End Customer GU': str(500 + i % 200), 'End Customer Name': 'TESTKUNDE %d A/S' % (i % 700), 'Item Type': 'CHASSIS',
         'Major/Minor': 'Major', 'Quantity': '1'})
    d.update(kw)
    return d

def xlsx(rows, path=None):
    target = path or io.BytesIO()
    wb = xlsxwriter.Workbook(target, {'constant_memory': True, 'in_memory': path is None})
    if path:
        wb.use_zip64()   # en meget stor fil (som teamets eksport) fylder over 4 GB uden komprimering
    ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', '20-Oct-2026']); ws.write_row(4, 0, HDR)
    for n, r in enumerate(rows):
        ws.write_row(5 + n, 0, [r.get(h, '') for h in HDR])
    wb.close()
    return path if path else target.getvalue()

def q(sql, *args):
    with sqlite3.connect(db) as c:
        return c.execute(sql, args).fetchall()

def stage_tokens():
    return dict(q('SELECT token,COUNT(*) FROM ccwr_stage GROUP BY token'))

class Saver:
    """En anden, der gemmer imens (som en status, et kolonnevalg eller en login-hændelse): én lille skrivning hvert 50. ms
    med programmets ventetid (30 sek.). Måler den længste ventetid og fejl som "database is locked"."""
    def __init__(self):
        self.stop = threading.Event(); self.waits = []; self.errors = []
        self.t = threading.Thread(target=self.run, daemon=True)
    def run(self):
        c = sqlite3.connect(db, timeout=30)
        while not self.stop.is_set():
            t0 = time.monotonic()
            try:
                with c:
                    c.execute('INSERT INTO gem_292(status,t) VALUES(?,?)', ('I gang', time.time()))
            except sqlite3.Error as e:
                self.errors.append(str(e))
            self.waits.append(time.monotonic() - t0)
            time.sleep(0.05)
        c.close()
    def __enter__(self): self.t.start(); return self
    def __exit__(self, *exc): self.stop.set(); self.t.join()
    @property
    def worst(self): return max(self.waits or [0])

class Run(threading.Thread):
    """En forhåndsvisning i sin egen tråd (som en forespørgsel i programmet) med sin egen "browser" (alive)."""
    def __init__(self, blob, name, alive=True, wait=None):
        super().__init__(daemon=True)
        self.blob, self.name, self.alive, self.wait = blob, name, alive, wait
        self.result = self.error = None; self.started = threading.Event(); self.t = None
    def run(self):
        t0 = time.monotonic()
        try:
            with ccwr_lines.preview_slot(self.name, lambda: self.alive, self.wait) as slot:
                self.started.set()
                self.result = ccwr_lines.preview(db, self.blob, self.name, slot=slot)
                self.result['datakontrol'] = datakontrol.preview(db, self.result['token'], slot=slot)
        except BaseException as e:
            self.error = e
        finally:
            self.started.set(); self.t = time.monotonic() - t0

def wait_rows(minimum, timeout=120):
    end = time.time() + timeout
    while time.time() < end:
        if sum(stage_tokens().values()) >= minimum:
            return True
        time.sleep(0.05)
    return False

big = os.path.abspath(f'tdb/laast_db_292_{N}.xlsx')
t = time.time(); xlsx((line(i) for i in range(N)), big)
print(f'     testfil: {N:,}'.replace(',', '.') + f' linjer, {os.path.getsize(big) / 1e6:.0f} MB, skrevet på {time.time() - t:.0f} s')
# Afsnit 2–4 og 6 behøver kun en forhåndsvisning, der tager nogle sekunder – ved en stor kørsel bruges en mindre fil dér
M = min(N, 8000)
mid = big if M == N else os.path.abspath(f'tdb/laast_db_292_{M}.xlsx')
if mid != big:
    xlsx((line(i) for i in range(M)), mid)

# ------------------------------------------------------------------ 1) kort lås
print('1) Kort lås – en anden gemmer hvert 50. ms under hele forhåndsvisningen:')
with Saver() as s:
    time.sleep(0.2)
    t = time.time(); r = Run(big, 'stor.xlsx'); r.start(); r.join(); tp = time.time() - t
check(r.error is None and r.result and r.result['rows'] == N, f'Forhåndsvisningen lykkes: {N} linjer ({tp:.1f} s)' + (f' – {r.error!r}' if r.error else ''))
check(not s.errors, 'Ingen fejl hos den, der gemmer imens (ingen "database is locked")' + (f': {s.errors[:2]}' if s.errors else ''))
check(len(s.waits) > 10 and s.worst < a.limit, f'Længste ventetid for en anden skrivning: {s.worst:.2f} s (grænse {a.limit} s, {len(s.waits)} skrivninger)')
check(stage_tokens() == {r.result['token']: N}, 'Mellemlageret har præcis forhåndsvisningens linjer')
tok1 = r.result['token']

# ------------------------------------------------------------------ 2) Annullér i små bidder
print('2) Annullér rydder i små bidder (kort lås):')
with Saver() as s:
    time.sleep(0.2); t = time.time(); ccwr_lines.cancel(db, tok1); tc = time.time() - t; time.sleep(0.2)
check(stage_tokens() == {}, f'Mellemlageret er tomt efter Annullér ({tc:.1f} s)')
check(not s.errors and s.worst < a.limit, f'Længste ventetid for en anden skrivning under Annullér: {s.worst:.2f} s')


# ------------------------------------------------------------------ 3) én ad gangen
print('3) Kun én forhåndsvisning ad gangen:')
A = Run(mid, 'første.xlsx'); A.start(); A.started.wait(); wait_rows(ccwr_lines.STAGE_BATCH)
check(ccwr_lines.running() and ccwr_lines.running()['filename'] == 'første.xlsx', 'Den igangværende kan ses (filnavn og starttid)')
t = time.monotonic()
try:
    with ccwr_lines.preview_slot('anden.xlsx', lambda: True):
        busy = None
except ccwr_lines.Busy as e:
    busy = str(e)
check(busy and busy.startswith('En anden forhåndsvisning af en CCW-R-fil er i gang (startet kl. ') and 'Vent' in busy and 'annullér' in busy
      and 'Intet er ændret' in busy and 'locked' not in busy, f'En ny afvises med en dansk besked: "{busy}"')
check(time.monotonic() - t < 1.5, 'Afvisningen kommer med det samme (venter ikke på den første)')
try:
    ccwr_lines.preview(db, mid, 'uden-plads.xlsx'); busy2 = None
except ccwr_lines.Busy as e:
    busy2 = str(e)
check(busy2 and busy2.startswith('En anden forhåndsvisning'), 'Også et direkte kald uden plads afvises')
check(isinstance(ccwr_lines.Busy('x'), ValueError), 'Afvisningen er en almindelig brugerbesked (ValueError) – ingen teknisk fejl')
A.join()
check(A.error is None and A.result['rows'] == M, 'Den første fortsætter uforstyrret og bliver færdig')
check(stage_tokens() == {A.result['token']: M}, 'Mellemlageret har kun den første (afviste har intet skrevet; ældre forhåndsvisning fjernet)')
check(ccwr_lines.running() is None, 'Pladsen er fri bagefter')

# ------------------------------------------------------------------ 4) opgivet forhåndsvisning stopper
print('4) En opgivet forhåndsvisning (annulleret eller browseren lukket) stopper på serveren:')
with Saver() as s:
    A = Run(mid, 'opgivet.xlsx'); A.start(); A.started.wait(); wait_rows(ccwr_lines.STAGE_BATCH)
    t = time.monotonic(); A.alive = False; A.join(30); stop_s = time.monotonic() - t
check(not A.is_alive() and isinstance(A.error, ccwr_lines.Stopped), f'Den stopper ({stop_s:.2f} s efter, at browseren opgav)')
check(stop_s < 3, 'Den stopper hurtigt (under 3 s)')
check(stage_tokens() == {}, 'Det, den nåede at skrive, er fjernet fra mellemlageret')
check(not s.errors and s.worst < a.limit, f'Ingen låsefejl imens (længste ventetid {s.worst:.2f} s)')
check(ccwr_lines.running() is None, 'Pladsen er fri')

# ------------------------------------------------------------------ 5) ny fil i samme fane overtager
print('5) En ny forhåndsvisning overtager, når den forrige er opgivet:')
A = Run(mid, 'gammel.xlsx'); A.start(); A.started.wait(); wait_rows(ccwr_lines.STAGE_BATCH)
A.alive = False   # browseren afbryder den gamle (ny fil valgt) …
B = Run(mid, 'ny.xlsx'); B.start(); B.join(); A.join()   # … og sender den nye med det samme
check(isinstance(A.error, ccwr_lines.Stopped), 'Den gamle stopper')
check(B.error is None and B.result and B.result['rows'] == M, 'Den nye venter kort og lykkes' + (f' – {B.error!r}' if B.error else ''))
check(stage_tokens() == {B.result['token']: M}, 'Mellemlageret har kun den nye')
A = Run(mid, 'gammel2.xlsx'); A.start(); A.started.wait(); wait_rows(ccwr_lines.STAGE_BATCH)
A.alive = False
try:
    with ccwr_lines.preview_slot('for-tidlig.xlsx', lambda: True, wait=0):
        msg = None
except ccwr_lines.Busy as e:
    msg = str(e)
A.join()
check(msg == ccwr_lines.STOPPING_TEXT, f'Når den gamle ikke er nået at stoppe inden for ventetiden: "{msg}"')

# ------------------------------------------------------------------ 6) lange aflæsninger afbrydes
print('6) De lange aflæsninger afbrydes, når forhåndsvisningen er opgivet:')
slot = {'stop': threading.Event(), 'alive': lambda: False, 'asked': 0}
c = sqlite3.connect(db); ccwr_lines.watch(c, slot); t = time.monotonic()
try:
    c.execute('WITH RECURSIVE n(x) AS (SELECT 1 UNION ALL SELECT x+1 FROM n WHERE x<50000000) SELECT COUNT(*) FROM n').fetchone(); err = None
except sqlite3.OperationalError as e:
    err = str(e)
c.close()
check(err == 'interrupted' and time.monotonic() - t < 2, f'En lang forespørgsel afbrydes ({err})')
slot = {'stop': threading.Event(), 'alive': lambda: True, 'asked': 0}
c = sqlite3.connect(db); ccwr_lines.watch(c, slot)
n = c.execute('WITH RECURSIVE n(x) AS (SELECT 1 UNION ALL SELECT x+1 FROM n WHERE x<300000) SELECT COUNT(*) FROM n').fetchone()[0]; c.close()
check(n == 300000, 'Mens browseren venter, kører den færdig')
calls = []
slot = {'stop': threading.Event(), 'alive': lambda: calls.append(1) or True, 'asked': 0}
for _ in range(2000):
    ccwr_lines.check(slot)
check(len(calls) <= 2, f'Browseren spørges højst hvert {ccwr_lines.ALIVE_SECONDS} sekund ({len(calls)} gange ved 2.000 kontroller)')
slot = {'stop': threading.Event(), 'alive': lambda: 1 / 0, 'asked': 0}
check(ccwr_lines.abandoned(slot) and slot['stop'].is_set(), 'En fejl i spørgsmålet til browseren tæller som "opgivet"')
check(not ccwr_lines.abandoned(None) and ccwr_lines.check(None) is None, 'Uden plads (fx et direkte kald) stoppes intet')

# ------------------------------------------------------------------ 7) fejl i filen
print('7) Fejl i filen frigiver pladsen og efterlader intet:')
small = xlsx(line(i) for i in range(30))
bad_hdr = io.BytesIO(); wb = xlsxwriter.Workbook(bad_hdr, {'in_memory': True}); ws = wb.add_worksheet('LineDetails'); ws.write_row(0, 0, ['Noget', 'Andet']); ws.write_row(1, 0, ['a', 'b']); wb.close()
empty = xlsx([])
saved = ccwr_lines.MAX_ROWS
for label, blob, cap, want in (('ukendt format', bad_hdr.getvalue(), None, 'Ukendt CCW-R-format'), ('ingen linjer', empty, None, 'Ingen linjer'),
                               ('for mange linjer (efter flere skrivninger)', mid, ccwr_lines.STAGE_BATCH * 2 + 7, 'for mange rækker')):
    if cap: ccwr_lines.MAX_ROWS = cap
    try:
        ccwr_lines.preview(db, blob, 'fejl.xlsx'); err = ''
    except ValueError as e:
        err = str(e)
    finally:
        ccwr_lines.MAX_ROWS = saved
    check(want in err and stage_tokens() == {} and ccwr_lines.running() is None, f'{label}: "{err[:60]}" – intet i mellemlageret, pladsen fri')
p = ccwr_lines.preview(db, small, 'efter-fejl.xlsx')
check(p['rows'] == 30, 'En ny forhåndsvisning virker bagefter')

# ------------------------------------------------------------------ 8) resultat og import som før
print('8) Resultat og import er som før:')
p = ccwr_lines.preview(db, big, 'import.xlsx')
check(p['rows'] == N and p['counts']['service'] == N and p['statuses'] == {'ACTIVE': N} and p['suggested'] == 'service',
      'Forhåndsvisningens tal: linjer, kategori, status, forslag')
check(set(p) >= {'token', 'partial', 'minor_no_sku', 'coverage', 'diagnostics', 'missing_columns', 'report_date'}, 'Alle felter i svaret')
before = q("SELECT COUNT(*) FROM ccwr_lines WHERE category='service' AND in_latest=1")[0][0]
res = ccwr_lines.confirm(db, p['token'], 'import.xlsx', p['report_date'], 'service')
n_latest = q("SELECT COUNT(*) FROM ccwr_lines WHERE category='service' AND in_latest=1 AND last_import_id=?", res['import_id'])[0][0]
check(res['rows'] == N and n_latest == N, f'Importen af forhåndsvisningen giver alle {N} linjer')
check(stage_tokens() == {}, 'Mellemlageret er tomt efter importen')
if N == M:   # (ved en stor kørsel springes denne over – den tager lige så lang tid som den første)
    p2 = ccwr_lines.preview(db, big, 'igen.xlsx')
    check(p2['partial'] == {} and p2['rows'] == N, 'Samme fil igen: komplet fil (som før)')
    ccwr_lines.cancel(db, p2['token'])

# ------------------------------------------------------------------ 9) Annullér + Importér (review AFL-306-2)
print('9) Annullér og Importér af samme forhåndsvisning – ingen delmængde importeres:')
def snapshot():
    return (q('SELECT COUNT(*), SUM(in_latest) FROM ccwr_lines')[0], q('SELECT COUNT(*) FROM ccwr_imports')[0][0],
            q("SELECT COUNT(*) FROM ccwr_history")[0][0] if q("SELECT name FROM sqlite_master WHERE name='ccwr_history'") else 0)

class Hooked:
    """sqlite3 for ccwr_lines, hvor en funktion kaldes lige efter den første gemte slettebid i Annullér."""
    def __init__(self, after_first):
        self.after_first, self.fired = after_first, False
    def connect(self, *a, **kw):
        hook = self
        real = sqlite3.connect(*a, **kw)
        class Conn:
            deleted = False
            def __getattr__(self, k): return getattr(real, k)
            def __setattr__(self, k, v): setattr(real, k, v)
            def execute(self, sql, *args):
                cur = real.execute(sql, *args)
                if sql.startswith('DELETE FROM ccwr_stage WHERE rowid IN'): Conn.deleted = True
                return cur
            def __enter__(self): real.__enter__(); return self
            def __exit__(self, *exc):
                r = real.__exit__(*exc)
                if Conn.deleted and not hook.fired and not exc[0]:
                    hook.fired = True; hook.after_first()   # første bid er gemt – resten ligger stadig i mellemlageret
                return r
        return Conn()
    def __getattr__(self, k): return getattr(sqlite3, k)

saved_batch = ccwr_lines.DROP_BATCH
ccwr_lines.DROP_BATCH = 100
pv = ccwr_lines.preview(db, xlsx(line(i) for i in range(300)), 'kapløb.xlsx')
before = snapshot(); seen = {}
def confirm_now():
    seen['left'] = stage_tokens().get(pv['token'], 0)
    try:
        seen['res'] = ccwr_lines.confirm(db, pv['token'], 'kapløb.xlsx', pv['report_date'], 'service')
    except ValueError as e:
        seen['err'] = str(e)
real_sqlite = ccwr_lines.sqlite3
ccwr_lines.sqlite3 = Hooked(confirm_now)
try:
    ccwr_lines.cancel(db, pv['token'])
finally:
    ccwr_lines.sqlite3 = real_sqlite; ccwr_lines.DROP_BATCH = saved_batch
check(seen.get('left') == 200, f'Importér kom efter første slettebid (300 linjer, {seen.get("left")} tilbage i mellemlageret)')
check('res' not in seen and seen.get('err') == ccwr_lines.CANCELLED_TEXT, f'Importen afvises: "{seen.get("err")}"' + (f' – importerede {seen["res"]["rows"]}' if 'res' in seen else ''))
check(snapshot() == before, 'Intet er importeret: samme linjer, "i seneste eksport", importliste og historik (ingen "Forsvundet hos Cisco")')
check(stage_tokens() == {}, 'Annullér gør rydningen færdig')

# programmet stopper midt i en annullering: markeringen og første bid er gemt, resten ligger tilbage
pv = ccwr_lines.preview(db, xlsx(line(i) for i in range(300)), 'nedbrud.xlsx')
with sqlite3.connect(db) as c:
    c.execute('INSERT INTO ccwr_stage_void(token,at) VALUES(?,?)', (pv['token'], 'nu'))
with sqlite3.connect(db) as c:
    c.execute('DELETE FROM ccwr_stage WHERE rowid IN (SELECT rowid FROM ccwr_stage WHERE token=? LIMIT 100)', (pv['token'],))
before = snapshot()
try:
    ccwr_lines.confirm(db, pv['token'], 'nedbrud.xlsx', pv['report_date'], 'service'); err = None
except ValueError as e:
    err = str(e)
check(err == ccwr_lines.CANCELLED_TEXT and snapshot() == before, 'Efter et stop midt i en annullering kan resten heller ikke importeres')
p3 = ccwr_lines.preview(db, xlsx(line(i) for i in range(30)), 'ny.xlsx')
check(q('SELECT COUNT(*) FROM ccwr_stage_void')[0][0] == 0 and stage_tokens() == {p3['token']: 30}, 'Næste forhåndsvisning rydder rester og markeringer')
ccwr_lines.cancel(db, p3['token'])

# omvendt: Annullér, mens importen kører
pv = ccwr_lines.preview(db, mid, 'import_først.xlsx')
box = {}
T = threading.Thread(target=lambda: box.update(res=ccwr_lines.confirm(db, pv['token'], 'import_først.xlsx', pv['report_date'], 'service')))
T.start()
end = time.time() + 30
while ccwr_lines.operation(pv['token']) != 'confirm' and T.is_alive() and time.time() < end: time.sleep(0.001)
try:
    ccwr_lines.cancel(db, pv['token']); err = None
except ValueError as e:
    err = str(e)
T.join()
check(err == ccwr_lines.CONFIRMING_TEXT, f'Annullér under importen afvises: "{err}"')
check(box.get('res', {}).get('rows') == M and stage_tokens() == {}, f'Importen gør hele filen færdig ({box.get("res", {}).get("rows")} af {M} linjer)')
check(ccwr_lines.operation(pv['token']) is None and not ccwr_lines._ops, 'Ingen import står som i gang bagefter')
try:
    ccwr_lines.confirm(db, 'findes-ikke'); err = ''
except ValueError as e:
    err = str(e)
check('udløbet' in err and not ccwr_lines._ops, 'Ukendt forhåndsvisning: "udløbet" som før')

# ---- review AFL-306-5: kapløbet mellem Annullérs kontrol og Importérs registrering
print('9b) Kapløbet mellem Annullér og Importér – kun én af dem lykkes (review AFL-306-5):')
def imports(): return q('SELECT COUNT(*) FROM ccwr_imports')[0][0]
def attempt(fn, *a):
    try: return ('ok', fn(*a))
    except ValueError as e: return ('afvist', str(e))

# a) Annullér er registreret, men har endnu ikke rørt databasen – Importér kommer ind i netop det vindue
pv = ccwr_lines.preview(db, xlsx(line(i) for i in range(60)), 'vindue_a.xlsx'); n0 = imports(); seen = {}
real_drop = ccwr_lines._drop_stage
def drop_after_confirm(*a, **kw):
    seen['confirm'] = attempt(ccwr_lines.confirm, db, pv['token'], 'vindue_a.xlsx', pv['report_date'], 'service')
    return real_drop(*a, **kw)
ccwr_lines._drop_stage = drop_after_confirm
try: res = attempt(ccwr_lines.cancel, db, pv['token'])
finally: ccwr_lines._drop_stage = real_drop
check(seen['confirm'] == ('afvist', ccwr_lines.CANCELLED_TEXT) and res[0] == 'ok' and imports() == n0 and stage_tokens() == {},
      f'Annullér først: Importér afvises straks, Annullér lykkes, intet importeret ({seen["confirm"][0]}, {res[0]})')

# b) Importér er registreret, men har endnu ikke taget skrivelåsen – Annullér kommer ind i netop det vindue
pv = ccwr_lines.preview(db, xlsx(line(i) for i in range(60)), 'vindue_b.xlsx'); n0 = imports(); seen = {}
real_confirm = ccwr_lines._confirm
def confirm_after_cancel(*a, **kw):
    seen['cancel'] = attempt(ccwr_lines.cancel, db, pv['token'])
    return real_confirm(*a, **kw)
ccwr_lines._confirm = confirm_after_cancel
try: res = attempt(ccwr_lines.confirm, db, pv['token'], 'vindue_b.xlsx', pv['report_date'], 'service')
finally: ccwr_lines._confirm = real_confirm
check(seen['cancel'] == ('afvist', ccwr_lines.CONFIRMING_TEXT) and res[0] == 'ok' and res[1]['rows'] == 60 and imports() == n0 + 1,
      f'Importér først: Annullér afvises straks, importen gennemføres med alle 60 linjer ({seen["cancel"][0]}, {res[0]})')
check(attempt(ccwr_lines.confirm, db, 'x', '', '', '')[0] == 'afvist' and not ccwr_lines._ops, 'Ingen handling hænger efter')

# c) Databasen afgør også alene (fx et andet program uden fælles hukommelse): Importér har skrivelåsen, Annullér venter og må
#    bagefter IKKE sige "annulleret"
pv = ccwr_lines.preview(db, mid, 'db_vinder.xlsx'); n0 = imports()
locked, box = threading.Event(), {}
class LockSpy:
    def connect(self, *a, **kw):
        real = sqlite3.connect(*a, **kw); me = threading.current_thread()
        class C:
            def __getattr__(self, k): return getattr(real, k)
            def __setattr__(self, k, v): setattr(real, k, v)
            def execute(self, sql, *args):
                cur = real.execute(sql, *args)
                if sql == 'BEGIN IMMEDIATE' and me is Tc: locked.set()
                return cur
            def __enter__(self): real.__enter__(); return self
            def __exit__(self, *exc): return real.__exit__(*exc)
        return C()
    def __getattr__(self, k): return getattr(sqlite3, k)
ccwr_lines.sqlite3 = LockSpy()
try:
    Tc = threading.Thread(target=lambda: box.update(r=attempt(ccwr_lines._confirm, db, pv['token'], 'db_vinder.xlsx', pv['report_date'], 'service')))
    Tc.start(); locked.wait(30)
    res = attempt(ccwr_lines._drop_stage, db, pv['token'], None, True)   # uden om registret – kun databasen afgør
    Tc.join()
finally:
    ccwr_lines.sqlite3 = real_sqlite
check(box['r'][0] == 'ok' and box['r'][1]['rows'] == M and imports() == n0 + 1, f'Importen havde skrivelåsen og gennemføres ({M} linjer)')
check(res == ('afvist', ccwr_lines.GONE_TEXT), f'Annullér bagefter afvises: "{res[1] if res[0] == "afvist" else "lykkedes"}"')
check(attempt(ccwr_lines.cancel, db, pv['token']) == ('afvist', ccwr_lines.GONE_TEXT), 'Også en senere/gentaget Annullér af en importeret forhåndsvisning afvises')

# d) samtidige forsøg: kun én lykkes, og resultatet passer altid til svaret
outcomes = []
for i in range(25):
    pv = ccwr_lines.preview(db, xlsx(line(j) for j in range(40)), f'samtidig_{i}.xlsx'); n0 = imports()
    bar, got = threading.Barrier(2), {}
    def go(name, fn, *a):
        bar.wait(); got[name] = attempt(fn, *a)
    ts = [threading.Thread(target=go, args=('cancel', ccwr_lines.cancel, db, pv['token'])),
          threading.Thread(target=go, args=('confirm', ccwr_lines.confirm, db, pv['token'], f'samtidig_{i}.xlsx', pv['report_date'], 'service'))]
    if i % 2: ts.reverse()
    [t.start() for t in ts]; [t.join() for t in ts]
    oks = [k for k, v in got.items() if v[0] == 'ok']
    imported = imports() - n0
    good = len(oks) == 1 and stage_tokens() == {} and (
        (oks == ['confirm'] and imported == 1 and got['confirm'][1]['rows'] == 40 and got['cancel'][1] in (ccwr_lines.CONFIRMING_TEXT, ccwr_lines.GONE_TEXT)) or
        (oks == ['cancel'] and imported == 0 and got['confirm'][1] == ccwr_lines.CANCELLED_TEXT))
    outcomes.append((oks[0] if len(oks) == 1 else '+'.join(oks) or 'ingen', good))
bad = [o for o in outcomes if not o[1]]
check(not bad, f'25 samtidige Annullér + Importér: altid præcis én, der lykkes, og intet importeret ved annullering ({sum(o[0] == "confirm" for o in outcomes)} Importér, {sum(o[0] == "cancel" for o in outcomes)} Annullér)' + (f' – fejl: {bad[:3]}' if bad else ''))
check(not ccwr_lines._ops, 'Ingen handling hænger efter')

# ------------------------------------------------------------------ 10) "database is locked" på dansk
print('10) "database is locked" vises aldrig rå:')
import app
check(app.db_busy(sqlite3.OperationalError('database is locked')) and app.db_busy(sqlite3.OperationalError('database table is locked'))
      and not app.db_busy(sqlite3.OperationalError('no such table: x')) and not app.db_busy(ValueError('database is locked')),
      'Genkender en optaget database (kun sqlite-fejlen)')
check('locked' not in app.DB_BUSY_TEXT and 'Intet er gemt' in app.DB_BUSY_TEXT and 'prøv igen' in app.DB_BUSY_TEXT, f'Beskeden: "{app.DB_BUSY_TEXT}"')
src = open('app.py', encoding='utf-8').read()
check("if db_busy(e):self.respond(503,{'error':DB_BUSY_TEXT,'busy':True})" in src, 'Serverens fælles fejlbehandling bruger beskeden (503)')

print()
print('ALLE TESTS BESTÅET' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
