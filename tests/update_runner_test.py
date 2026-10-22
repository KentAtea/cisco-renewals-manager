"""Fejlrettelse 22-10-2026: ZIP-opdateringen med fremprovokerede adgangsfejl ("WinError 5 Adgang nægtet") under både
installation og gendannelse. Kun syntetiske filer. Kør fra repo-roden: python tests/update_runner_test.py"""
import os, sys, json, shutil, tempfile, subprocess, time, errno
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
import update_runner as ur, updater

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
ur.RETRY_DELAYS = (0, 0, 0)   # hurtige gentagelser i testen
ur._platform = lambda: 'windows'   # v1.28.0: testen gælder Windows-fejlen "Adgang nægtet" – Mac-teksterne testes i mac_compat_test.py
REAL_COPY = shutil.copy2
REAL_RMTREE = shutil.rmtree
clean = lambda p: REAL_RMTREE(p, ignore_errors=True)
started = []

def setup():
    base = Path(tempfile.mkdtemp(prefix='upd_test_'))
    app, folder = base / 'Cisco_Renewals_Manager', base / 'tmp_update'
    old = {'app.py': 'print("gammel")', 'assets/fonts/Inter.woff2': 'gammel font', 'assets/logo.svg': '<svg>gammel</svg>', 'README.md': 'gammel'}
    new = {'app.py': 'print("ny")', 'assets/fonts/Inter.woff2': 'ny font', 'assets/fonts/Ny.woff2': 'helt ny font', 'assets/logo.svg': '<svg>ny</svg>',
           'README.md': 'ny', 'ny_modul.py': 'x = 1', 'manifest.json': '{}'}
    for rel, txt in old.items():
        (app / rel).parent.mkdir(parents=True, exist_ok=True); (app / rel).write_text(txt, encoding='utf-8')
    (app / 'renewals.db').write_bytes(b'SQLITE-DATA'); (app / 'renewals.db-wal').write_bytes(b'WAL')
    (app / 'backups').mkdir(); (app / 'backups' / 'renewals_2026.db').write_bytes(b'BACKUP')
    for rel, txt in new.items():
        (folder / 'new' / rel).parent.mkdir(parents=True, exist_ok=True); (folder / 'new' / rel).write_text(txt, encoding='utf-8')
    return base, app, folder, old, new

def snapshot(app):
    return {str(p.relative_to(app)).replace(os.sep, '/'): p.read_bytes() for p in sorted(app.rglob('*')) if p.is_file()
            and p.name not in (ur.STATUS_FILE, ur.HELP_FILE)}

def data_intact(app):
    return (app / 'renewals.db').read_bytes() == b'SQLITE-DATA' and (app / 'renewals.db-wal').read_bytes() == b'WAL' \
        and (app / 'backups' / 'renewals_2026.db').read_bytes() == b'BACKUP'

def locked(match, phase=None, times=None):
    """Erstat shutil.copy2 med en, der giver PermissionError (WinError 5) for stier, der ender på `match`.
    phase='install' rammer kun kopiering fra pakken, 'rollback' kun kopiering fra sikkerhedskopien.
    times=None: altid; ellers kun de første n gange."""
    count = [0]
    def fake(src, dst, *a, **k):
        src, dst = str(src).replace(os.sep, '/'), str(dst).replace(os.sep, '/')
        hit = dst.endswith(match) and (phase is None or (phase == 'install' and '/new/' in src) or (phase == 'rollback' and '_backup_' in src))
        if hit and (times is None or count[0] < times):
            count[0] += 1
            e = PermissionError(errno.EACCES, '[WinError 5] Adgang nægtet'); e.winerror = 5
            raise e
        return REAL_COPY(src, dst, *a, **k)
    return fake, count

def no_rmtree(*a, **k):
    raise AssertionError('Mapper må aldrig slettes under opdateringen')
ur.shutil.rmtree = no_rmtree

print('1) Normal opdatering:')
base, app, folder, old, new = setup()
st = ur.run(folder, app, '1.26.2', '1.26.0', start=started.append, now='T1')
s = snapshot(app)
check(st['state'] == 'ok' and s['app.py'] == b'print("ny")' and s['assets/fonts/Ny.woff2'] == b'helt ny font' and s['ny_modul.py'] == b'x = 1', 'Alle programfiler er udskiftet/tilføjet')
check(data_intact(app), 'renewals.db, -wal og backups/ er urørte')
bk = Path(st['backup'])
check((bk / 'app.py').read_text() == 'print("gammel")' and (bk / 'assets/fonts/Inter.woff2').read_text() == 'gammel font',
      'Sikkerhedskopi af de gamle programfiler')
check(not any(p.name in ur.PROTECTED or 'backups' in p.relative_to(bk).parts for p in bk.rglob('*')) and (bk / ur.BACKUP_NOTE).exists(),
      'Programbackuppen indeholder ingen database, WAL/SHM eller backups – og en forklaring')
check(json.loads((app / ur.STATUS_FILE).read_text(encoding='utf-8'))['state'] == 'ok' and started == [app], 'Status gemt i programmappen, og programmet startes')
clean(base)

print('2) Kortvarig lås (fx OneDrive) – klares med gentagne forsøg:')
base, app, folder, old, new = setup()
fake, n = locked('assets/fonts/Inter.woff2', 'install', times=2); ur.shutil.copy2 = fake
st = ur.run(folder, app, '1.26.2', '1.26.0', start=lambda a: None, now='T2')
ur.shutil.copy2 = REAL_COPY
check(st['state'] == 'ok' and n[0] == 2 and (app / 'assets/fonts/Inter.woff2').read_text() == 'ny font', 'To afvisninger, derefter lykkes skrivningen – opdateringen gennemføres')
clean(base)

print('3) Vedvarende adgangsfejl under installationen – den tidligere version lægges tilbage:')
base, app, folder, old, new = setup()
before = snapshot(app)
fake, _ = locked('assets/fonts/Inter.woff2', 'install'); ur.shutil.copy2 = fake
started.clear()
st = ur.run(folder, app, '1.26.2', '1.26.0', start=started.append, now='T3')
ur.shutil.copy2 = REAL_COPY
check(st['state'] == 'rolled_back' and snapshot(app) == before, 'Programmappen er præcis som før (app.py tilbage, ny fil fjernet)')
check('Windows nægtede adgang' in st['message'] and 'Inter.woff2' in st['message'] and 'OneDrive' in st['message'], f'Forståelig besked: {st["message"][:110]}…')
check(data_intact(app) and started == [app] and not (app / ur.HELP_FILE).exists(), 'Data urørte, programmet startes igen, ingen nødvejledning nødvendig')
clean(base)

print('4) Adgangsfejl under både installation og gendannelse:')
base, app, folder, old, new = setup()
calls = []
def fake2(src, dst, *a, **k):
    s_, d_ = str(src).replace(os.sep, '/'), str(dst).replace(os.sep, '/')
    if d_.endswith('assets/fonts/Inter.woff2') and ('/new/' in s_ or '_backup_' in s_):
        e = PermissionError(errno.EACCES, '[WinError 5] Adgang nægtet'); e.winerror = 5; raise e
    return REAL_COPY(src, dst, *a, **k)
ur.shutil.copy2 = fake2
started.clear()
st = ur.run(folder, app, '1.26.2', '1.26.0', start=started.append, now='T4')
ur.shutil.copy2 = REAL_COPY
s = snapshot(app)
check(st['state'] == 'rollback_incomplete' and st['failed_files'] == [str(Path('assets/fonts/Inter.woff2'))], f'Gendannelsen giver ikke op ved første fejl – den låste fil nævnes ({st["failed_files"]})')
check(s['app.py'] == b'print("gammel")' and s['README.md'] == b'gammel' and 'assets/fonts/Ny.woff2' not in s, 'Alle andre filer er lagt tilbage')
help_ = (app / ur.HELP_FILE).read_text(encoding='utf-8')
check(str(Path(st['backup'])) in help_ and 'Dine data er IKKE rørt' in help_ and 'OneDrive' in help_, 'OPDATERING_FEJLEDE_LÆS_MIG.txt viser vejen tilbage (sikkerhedskopiens sti)')
check(data_intact(app) and started == [app] and json.loads((app / ur.STATUS_FILE).read_text(encoding='utf-8'))['state'] == 'rollback_incomplete',
      'Data urørte; status gemt; programmet forsøges startet')
clean(base)

print('5) Låst fil opdages før noget ændres:')
base, app, folder, old, new = setup()
before = snapshot(app)
real_open = open
def fake_open(f, mode='r', *a, **k):
    if 'r+' in mode and str(f).replace(os.sep, '/').endswith('assets/fonts/Inter.woff2'):
        e = PermissionError(errno.EACCES, '[WinError 32] Filen bruges af en anden proces'); e.winerror = 32; raise e
    return real_open(f, mode, *a, **k)
ur.open = fake_open
st = ur.run(folder, app, '1.26.2', '1.26.0', start=lambda a: None, now='T5')
del ur.open
check(st['state'] == 'stopped' and snapshot(app) == before and not Path(st['backup']).exists(), 'Stoppet før ændringer – intet ændret, ingen halv sikkerhedskopi')
check('før noget blev ændret' in st['message'] and 'Windows nægtede adgang' in st['message'], 'Forståelig besked')
clean(base)

print('6) Sikkerhedskopien kan ikke laves:')
base, app, folder, old, new = setup()
before = snapshot(app)
def fake3(src, dst, *a, **k):
    if '_backup_' in str(dst):
        e = PermissionError(errno.EACCES, 'Adgang nægtet'); e.winerror = 5; raise e
    return REAL_COPY(src, dst, *a, **k)
ur.shutil.copy2 = fake3
st = ur.run(folder, app, '1.26.2', '1.26.0', start=lambda a: None, now='T6')
ur.shutil.copy2 = REAL_COPY
check(st['state'] == 'stopped' and snapshot(app) == before and 'sikkerhedskopien' in st['message'], 'Stoppet uden ændringer, når sikkerhedskopien fejler')
clean(base)

print('7) Pakken via updater.stage_update kører det nye forløb (som selvstændigt script):')
base, app, folder, old, new = setup()
(app / 'app.py').write_text('print("gammel")', encoding='utf-8')
import io, zipfile, hashlib
b = io.BytesIO()
files = {'app.py': 'from pathlib import Path\nPath(__file__).with_name("startet.txt").write_text("ja")\n', 'assets/fonts/Inter.woff2': 'ny font'}
with zipfile.ZipFile(b, 'w') as z:
    for rel, txt in files.items(): z.writestr('Cisco_Renewals_Manager_v9.9.9/' + rel, txt)
    z.writestr('Cisco_Renewals_Manager_v9.9.9/manifest.json', json.dumps({'version': '9.9.9', 'files': {k: hashlib.sha256(v.encode()).hexdigest() for k, v in files.items()}}))
data = b.getvalue()
check(updater.validate_package(data, '1.26.0') == '9.9.9', 'Pakken valideres som før')
runner = updater.stage_update(data, app, '9.9.9')
check(runner.read_text(encoding='utf-8') == Path('update_runner.py').read_text(encoding='utf-8'), 'run_update.py er det nye forløb')
r = subprocess.run([sys.executable, str(runner), str(app), '9.9.9', '1.26.0'], capture_output=True, text=True, timeout=60)
for _ in range(50):
    if (app / 'startet.txt').exists(): break
    time.sleep(0.2)
stj = json.loads((app / ur.STATUS_FILE).read_text(encoding='utf-8'))
check(r.returncode == 0 and stj['state'] == 'ok' and stj['to'] == '9.9.9' and (app / 'startet.txt').exists() and data_intact(app),
      'Scriptet opdaterer, gemmer status og starter den nye version; data urørte')
clean(base)
clean(runner.parent)

print('8) Nødvejledningen må aldrig lægge en ældre database tilbage (2. gennemgang af PR #49):')
base, app, folder, old, new = setup()
ur.shutil.copy2 = fake2
st = ur.run(folder, app, '1.26.2', '1.26.0', start=lambda a: None, now='T8')
ur.shutil.copy2 = REAL_COPY
check(st['state'] == 'rollback_incomplete', 'Udgangspunkt: gendannelsen blev ikke færdig, og vejledningen er skrevet')
# programmet genstartes, og der registreres noget nyt i databasen
(app / 'renewals.db').write_bytes(b'SQLITE-DATA + NY REGISTRERING'); (app / 'renewals.db-wal').write_bytes(b'NY WAL')
(app / 'renewals.db-shm').write_bytes(b'NY SHM'); (app / 'backups' / 'renewals_ny.db').write_bytes(b'NY BACKUP')
help_ = (app / ur.HELP_FILE).read_text(encoding='utf-8')
check('ALT indhold' not in help_ and 'Kopiér ALDRIG renewals.db' in help_ and 'kun programfiler' in help_, 'Vejledningen siger kun programfiler og advarer mod at kopiere databasen')
# følg vejledningen bogstaveligt: kopiér hele sikkerhedskopiens indhold ind i programmappen ("Erstat")
bk = Path(st['backup'])
for p in bk.rglob('*'):
    if p.is_file() and p.name != ur.BACKUP_NOTE:
        dst = app / p.relative_to(bk); dst.parent.mkdir(parents=True, exist_ok=True); REAL_COPY(p, dst)
s = snapshot(app)
check(s['renewals.db'] == b'SQLITE-DATA + NY REGISTRERING' and s['renewals.db-wal'] == b'NY WAL' and s['renewals.db-shm'] == b'NY SHM'
      and s['backups/renewals_ny.db'] == b'NY BACKUP' and s['backups/renewals_2026.db'] == b'BACKUP', 'Efter gendannelsen efter vejledningen: den nyeste database, WAL/SHM og backups er bevaret')
check(s['app.py'] == b'print("gammel")' and s['assets/fonts/Inter.woff2'] == b'gammel font', 'Programfilerne er lagt tilbage')
clean(base)

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
