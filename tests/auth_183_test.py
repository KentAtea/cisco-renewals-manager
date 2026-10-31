"""#183 (v1.40.0): lokal login uden server – adgangskoder, regler, startkoder, låsning, sessioner og udløb, identitet på id,
skrivebeskyttet brugerskift og tools/nulstil_admin.py.
Kun opdigtede medarbejdere (Anna/ANDA, Bo/BOHE …) og opdigtede adgangskoder. Kør fra repo-roden: python tests/auth_183_test.py"""
import io, os, sys, sqlite3, contextlib, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import app, auth, users, activity

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
os.makedirs('tdb', exist_ok=True)
PW = 'en lang opdigtet sætning til test'
db = os.path.abspath('tdb/auth_183.db')
for x in (db, db + '-wal', db + '-shm'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db); app.init()
c = sqlite3.connect(db, isolation_level=None)
ids = {r[1]: r[0] for r in c.execute('SELECT id,display_name FROM employees')}
def denied(fn, *a):
    try:
        fn(*a)
    except auth.Denied as e:
        return e
    return None
clock = [1_000_000.0]
auth.now = lambda: clock[0]

print('1) Adgangskoder gemmes kun som langsom hash med salt:')
check(not auth.has_accounts(c), 'Ny installation: ingen konti (førstegangsopsætning)')
e = denied(auth.setup_first_admin, c, ids['Anna'], 'kort')
check(e and e.status == 400 and any('Mindst 15 tegn' in r for r in e.extra['rules']), 'For kort kode afvises (mindst 15 tegn)')
auth.setup_first_admin(c, ids['Anna'], PW)
row = auth._row(c, ids['Anna'])
check(PW not in str(row) and row['method'] == 'pbkdf2_sha256' and row['iterations'] == 600_000 and len(row['salt']) == 32, 'Hash + unik salt, PBKDF2 600.000, ingen klar tekst')
check(c.execute('SELECT is_admin FROM employees WHERE id=?', (ids['Anna'],)).fetchone()[0] == 1, 'Første konto er administrator')
check(denied(auth.setup_first_admin, c, ids['Bo'], PW).status == 409, 'Førstegangsopsætning kun uden konti')
dump = '\n'.join(c.iterdump())
check(PW not in dump, 'Adgangskoden findes ingen steder i databasen')

print('2) Regler for ny adgangskode:')
check(auth.check_rules('a' * 15) != [], 'Ét gentaget tegn afvises')
check(auth.check_rules('123456789012345') != [], 'Almindelig kode afvises')
check(auth.check_rules('bohebohebohebohe', 'BOHE') != [], 'Kode af initialerne afvises')
check(auth.check_rules('x' * 129 + 'y') == ['Højst 128 tegn.'], 'Højst 128 tegn')
check(auth.check_rules('min hund hedder fido 7') == [], 'Lang sætning uden krav om tal/tegn godkendes')

print('3) Startkode til en ny bruger:')
_, code = auth.create_login(c, ids['Bo'], 'Anna')
check(len(code) == 19 and code.count('-') == 3 and not set(code) & set('0O1lI'), f'Startkode i grupper á 4 uden forvekslelige tegn ({len(code)} tegn)')
check(code.replace('-', '') not in '\n'.join(c.iterdump()), 'Startkoden gemmes kun som hash')
check(denied(auth.create_login, c, ids['Bo'], 'Anna').status == 409, 'Opret login to gange: 409')
eb, r = auth.login(c, 'bohe', code.lower())
check(eb['id'] == ids['Bo'] and r['temporary'] == 1, 'Login med startkode (store/små bogstaver og bindestreger ligegyldige) → midlertidig')
check(denied(auth.change_password, c, ids['Bo'], '', 'bohebohebohebohe', True).status == 400, 'Ny kode = initialer afvises')
gen = auth.change_password(c, ids['Bo'], '', 'Bos egen lange opdigtede kode', True)
check(auth._row(c, ids['Bo'])['temporary'] == 0 and gen == 2, 'Egen kode valgt: ikke længere midlertidig, ny generation')
check(denied(auth.login, c, 'BOHE', code).status == 401, 'Startkoden virker ikke længere')

print('4) Udløbet startkode (7 dage):')
_, code_c = auth.create_login(c, ids['Carl'], 'Anna')
clock[0] += 7 * 86400 + 5
e = denied(auth.login, c, 'CAMO', code_c)
check(e and e.status == 403 and e.extra.get('code_expired') and 'udløbet' in str(e), 'Korrekt, men udløbet startkode: "Startkoden er udløbet"')
e2 = denied(auth.login, c, 'CAMO', 'AAAA-BBBB-CCCC-DDDD')
check(e2 and e2.status == 401 and 'udløbet' not in str(e2), 'Forkert startkode: almindelig fejltekst (afslører intet)')

print('5) Samme fejltekst og ventetid for kendte og ukendte initialer:')
c.execute('UPDATE login_accounts SET failed=0')   # forsøget i afsnit 3 tæller ikke med her
texts = set()
for ini in ('BOHE', 'XXXX'):
    for i in range(4):
        texts.add(str(denied(auth.login, c, ini, 'forkert kode nummer %d' % i)))
check(texts == {auth.LOGIN_ERROR}, 'Ukendte initialer og forkert kode: samme tekst')
w = [denied(auth.login, c, ini, 'forkert igen igen igen') for ini in ('BOHE', 'XXXX')]
check(all(x.status == 429 and x.extra['wait'] == 60 for x in w), '5. forkerte forsøg: vent 1 minut (begge)')
e = denied(auth.login, c, 'BOHE', 'Bos egen lange opdigtede kode')
check(e and e.status == 429, 'Under ventetiden afvises også den rigtige kode')
clock[0] += 61
w = denied(auth.login, c, 'BOHE', 'forkert igen igen igen')
check(w.status == 429 and w.extra['wait'] == 120, '6. forkerte forsøg: 2 minutter (stigende)')
check(auth._lock_for(30) == 900, 'Højst 15 minutter')
clock[0] += 121
eb, r = auth.login(c, 'BOHE', 'Bos egen lange opdigtede kode')
check(eb['id'] == ids['Bo'] and auth._row(c, ids['Bo'])['failed'] == 0, 'Rigtig kode efter ventetiden: logget ind, tælleren nulstillet')
c.execute('UPDATE employees SET active=0 WHERE id=?', (ids['Bo'],))
check(str(denied(auth.login, c, 'BOHE', 'Bos egen lange opdigtede kode')) == auth.LOGIN_ERROR, 'Deaktiveret medarbejder: samme fejltekst')
c.execute('UPDATE employees SET active=1 WHERE id=?', (ids['Bo'],))

print('6) Sessioner: 1 time uden brug, højst 8 timer, generation:')
sb = auth.create_session(ids['Bo'], auth._row(c, ids['Bo'])['gen'])
clock[0] += 3599
check(auth.lookup(c, sb) is not None, 'Efter 59:59 uden brug: stadig logget ind')
auth.touch(sb)
for _ in range(7):
    clock[0] += 3500
    auth.touch(sb)
check(auth.lookup(c, sb) is not None, 'Aktivitet holder sessionen i live (7 t 50 min.)')
clock[0] += 3000
check(auth.lookup(c, sb) is None and auth.expired_reason(sb) == 'absolute', 'Efter 8 timer: logget ud ("absolute") – aktivitet nulstiller ikke de 8 timer')
sb = auth.create_session(ids['Bo'], auth._row(c, ids['Bo'])['gen'])
clock[0] += 3600
check(auth.lookup(c, sb) is None and auth.expired_reason(sb) == 'idle', 'Efter 1 time uden brug: logget ud ("idle")')
sb = auth.create_session(ids['Bo'], auth._row(c, ids['Bo'])['gen'])
sb2 = auth.create_session(ids['Bo'], auth._row(c, ids['Bo'])['gen'])
gen = auth.change_password(c, ids['Bo'], 'Bos egen lange opdigtede kode', 'Bos anden lange opdigtede kode', False)
new = auth.rotate(sb, gen)
auth.drop_employee(ids['Bo'], keep=new)
check(auth.lookup(c, sb) is None and auth.lookup(c, new) and auth.lookup(c, sb2) is None, 'Kodeskift: nyt sessions-id her, andre sessioner lukket')
check(denied(auth.change_password, c, ids['Bo'], 'forkert nuværende kode', 'endnu en lang opdigtet kode', False).extra.get('field') == 'current',
      'Kodeskift kræver den nuværende kode')
sd = auth.create_session(ids['Bo'], gen)
c.execute('UPDATE login_accounts SET gen=gen+1 WHERE employee_id=?', (ids['Bo'],))
check(auth.lookup(c, sd) is None, 'Ny generation i databasen (fx nulstilling med værktøjet) lukker sessionen')
gen = auth._row(c, ids['Bo'])['gen']
sd = auth.create_session(ids['Bo'], gen)
c.execute('UPDATE employees SET active=0 WHERE id=?', (ids['Bo'],))
check(auth.lookup(c, sd) is None, 'Deaktiveret medarbejder: åben session lukkes med det samme')
c.execute('UPDATE employees SET active=1 WHERE id=?', (ids['Bo'],))

print('7) Nulstilling:')
sd = auth.create_session(ids['Bo'], auth._row(c, ids['Bo'])['gen'])
_, code2, _ = auth.reset_login(c, ids['Bo'], 'Anna')
check(auth.lookup(c, sd) is None and auth._row(c, ids['Bo'])['temporary'] == 1, 'Ny startkode: gammel session lukket, midlertidig kode')
check(denied(auth.login, c, 'BOHE', 'Bos anden lange opdigtede kode').status == 401, 'Den gamle kode virker ikke mere')
check(auth.verify_own(c, ids['Anna'], PW) and not auth.verify_own(c, ids['Anna'], 'forkert'), 'Administratorens egen kode kan bekræftes')

print('8) Dublerede initialer:')
c.execute("UPDATE employees SET initials='DOLU' WHERE id=?", (ids['Erik'],))
e = denied(auth.create_login, c, ids['Dorthe'], 'Anna')
check(e and e.extra.get('duplicate') and 'to gange' in str(e), 'Login kan ikke oprettes for dublerede initialer')
st = {a['id']: a['status'] for a in auth.account_status(c)}
check(st[ids['Dorthe']] == st[ids['Erik']] == 'duplicate' and st[ids['Anna']] == 'active' and st[ids['Bo']] == 'waiting', 'Login-status: duplicate/active/waiting')
c.execute("UPDATE employees SET initials='ERMA' WHERE id=?", (ids['Erik'],))

print('9) Identitet slås op på id – aldrig en anden med samme navn:')
c.execute("UPDATE employees SET aliases='[\"Bo\"]' WHERE id=?", (ids['Frida'],))   # Frida har (opdigtet) alias "Bo"
users.bind(ids['Bo'], 'Bo')
check(users.profile(c, 'Bo')['id'] == ids['Bo'], 'Bundet til Bos id')
users.bind(ids['Frida'], 'Bo')
check(users.profile(c, 'Bo')['id'] == ids['Frida'], 'Bundet til Fridas id – samme navn giver Frida')
users.bind(None)
c.execute("UPDATE employees SET aliases='[]' WHERE id=?", (ids['Frida'],))

print('10) "Se som …" – kun for administrator:')
sa = auth.create_session(ids['Anna'], auth._row(c, ids['Anna'])['gen'])
auth.set_view(sa, ids['Carl'])
s = auth.lookup(c, sa)
check(s['view'] and s['view']['id'] == ids['Carl'] and s['eid'] == ids['Anna'], 'Administratoren ser som Carl og er stadig logget ind som sig selv')
opts = auth.view_options(c, ids['Anna'])
check(ids['Anna'] not in [o['id'] for o in opts] and [o['initials'] for o in opts] == sorted(o['initials'] for o in opts), 'Valgmuligheder: aktive undtagen en selv, sorteret efter initialer')
c.execute('UPDATE employees SET is_admin=0 WHERE id=?', (ids['Anna'],))
s = auth.lookup(c, sa)
check(s and s['view'] is None, 'Mister administratorretten: tilbage til sig selv')
c.execute('UPDATE employees SET is_admin=1 WHERE id=?', (ids['Anna'],))

print('10b) Samtidige loginforsøg kan ikke omgå forsøgsgrænsen (review AFL-191-2, fund 1):')
import threading
def burst(ini, pw, k=12):
    bar = threading.Barrier(k); res = []
    def one():
        cc = sqlite3.connect(db, isolation_level=None, timeout=30)
        bar.wait()
        try:
            auth.login(cc, ini, pw); res.append(200)
        except auth.Denied as x:
            res.append(x.status)
        cc.close()
    th = [threading.Thread(target=one) for _ in range(k)]
    [t.start() for t in th]; [t.join() for t in th]
    return sorted(res)
c.execute('UPDATE login_accounts SET failed=0, locked_until=0'); auth._unknown.clear()
_, codeE = auth.create_login(c, ids['Erik'], 'Anna')
r = burst('ERMA', 'forkert forkert forkert')
row = auth._row(c, ids['Erik'])
check(r.count(401) == 4 and r.count(429) == 8 and row['failed'] == 5 and row['locked_until'] > clock[0],
      f'12 samtidige forkerte forsøg: højst 5 kodekontroller, kontoen låst ({r}, failed={row["failed"]})')
r = burst('QQQQ', 'forkert forkert forkert')
check(r.count(401) == 4 and r.count(429) == 8, f'Samme grænse for ukendte initialer ({r})')
c.execute('UPDATE login_accounts SET failed=0, locked_until=0 WHERE employee_id=?', (ids['Erik'],))
r = burst('ERMA', codeE, k=3)
check(r == [200, 200, 200] and auth._row(c, ids['Erik'])['failed'] == 0, f'Samtidige rigtige forsøg: alle lykkes, tælleren er 0 ({r})')
c.execute('UPDATE login_accounts SET failed=3 WHERE employee_id=?', (ids['Erik'],))
auth.login(c, 'ERMA', codeE)
check(auth._row(c, ids['Erik'])['failed'] == 0, 'Et lykket login nulstiller tælleren')

print('11) tools/nulstil_admin.py:')
c.close()
import importlib.util
spec = importlib.util.spec_from_file_location('nulstil_admin', 'tools/nulstil_admin.py'); na = importlib.util.module_from_spec(spec); spec.loader.exec_module(na)
out = io.StringIO()
with contextlib.redirect_stdout(out):
    rc_bo = na.main(['BOHE', '--db', db])
check(rc_bo == 1 and 'ikke administrator' in out.getvalue(), 'Kun administratorer kan nulstilles med værktøjet')
out = io.StringIO()
with contextlib.redirect_stdout(out):
    rc = na.main(['anda', '--db', db])
c = sqlite3.connect(db, isolation_level=None)
code3 = out.getvalue().split(': ')[1].split()[0]
check(rc == 0 and auth._row(c, ids['Anna'])['temporary'] == 1 and auth.lookup(c, sa) is None, 'Ny startkode til administratoren; den åbne session er lukket')
check(auth.login(c, 'ANDA', code3)[1]['temporary'] == 1, 'Administratoren logger ind med den nye startkode')
log = [r[0] for r in c.execute("SELECT action FROM activity_log WHERE entity_type='user'")]
check('login_reset' in log and code3.replace('-', '') not in '\n'.join(c.iterdump()), 'Aktivitetsloggen har nulstillingen – aldrig koden')

c.close()
print('\nRESULTAT:', 'ALT OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
