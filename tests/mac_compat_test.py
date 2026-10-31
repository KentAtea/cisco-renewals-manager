"""v1.29.0 (#52): Mac-kompatibilitet – uden server og uden Mac. Kører på Linux/Mac (POSIX), springer Mac-startfilerne over på Windows.
Dækker: pakken (eksekverbare .command-filer med Unix-linjeskift), opdateringen (rettigheder bevares, database og .venv røres
ikke), genstart på Mac via START_MAC.command, uændret Windows-start, og startfilens valg af Python (3.10+).
Kun opdigtede data. Kør fra repo-roden: python tests/mac_compat_test.py [sti-til-python3.9] [sti-til-python3.10]"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import os, sys, io, json, shutil, sqlite3, subprocess, tempfile, zipfile, importlib, time, urllib.request
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
REPO = Path('.').resolve()
WORK = Path(tempfile.mkdtemp(prefix='crm_mac_'))
POSIX = os.name != 'nt'

def export_repo(dst, crlf_command=False):
    """Programfilerne som i git (uden tests/testdata) – til pakke og opdatering."""
    files = subprocess.run(['git', 'ls-files'], capture_output=True, text=True, cwd=REPO).stdout.split()
    for f in files:
        if f.split('/')[0] in ('tests', 'testdata', '.github'):
            continue
        t = dst / f
        t.parent.mkdir(parents=True, exist_ok=True)
        b = (REPO / f).read_bytes()
        if crlf_command and f.endswith('.command'):
            b = b.replace(b'\n', b'\r\n')
        t.write_bytes(b)
    return dst

def build(src, ver):
    out = subprocess.run([sys.executable, str(REPO / 'tools/package.py'), str(src), ver], capture_output=True, text=True, cwd=WORK)
    assert out.returncode == 0, out.stderr
    return WORK / 'release' / f'Cisco_Renewals_Manager_v{ver}.zip'

print('1) Én fælles pakke til Windows og Mac:')
src = export_repo(WORK / 'src', crlf_command=True)       # som hvis pakken bygges på Windows med Windows-linjeskift
z = zipfile.ZipFile(build(src, '9.0.0'))
root = 'Cisco_Renewals_Manager_v9.0.0/'
names = {i.filename[len(root):]: i for i in z.infolist()}
check({'START_MAC.command', 'INSTALL_PDF_MAC.command', 'START_WINDOWS.bat', 'INSTALL_PDF.bat', 'app.py'} <= set(names), 'Pakken har både Windows- og Mac-startfiler')
check(all((names[f].external_attr >> 16) == 0o100755 for f in ('START_MAC.command', 'INSTALL_PDF_MAC.command')),
      'Mac-startfilerne er pakket som eksekverbare (rwxr-xr-x)')
check((names['app.py'].external_attr >> 16) == 0o100644, 'Øvrige filer er pakket som almindelige filer')
check(all(b'\r\n' not in z.read(root + f) for f in ('START_MAC.command', 'INSTALL_PDF_MAC.command')) and z.read(root + 'START_MAC.command').startswith(b'#!/bin/bash\n'),
      'Mac-startfilerne har Unix-linjeskift – også når kildefilerne har Windows-linjeskift')
check(not any(n.endswith(('.db', '.db-wal', '.db-shm', '.log')) or n.split('/')[0] in ('tests', 'testdata', 'backups', '.venv') for n in names),
      'Ingen database, log, backups, .venv eller tests i pakken')
import updater
blob = (WORK / 'release' / 'Cisco_Renewals_Manager_v9.0.0.zip').read_bytes()
check(updater.validate_package(blob, '1.0.0') == '9.0.0', 'Pakkekontrollen (SHA-256) godkender pakken med de normaliserede linjeskift')

print('2) Opdatering på Mac/Linux:')
if POSIX:
    app = export_repo(WORK / 'app')
    (app / 'START_MAC.command').chmod(0o644)                   # fx udpakket med et værktøj, der mistede rettigheden
    with sqlite3.connect(app / 'renewals.db') as c:
        c.execute('CREATE TABLE t(x TEXT)'); c.execute("INSERT INTO t VALUES('TESTDATA – må ikke røres')")
    (app / 'backups').mkdir(); (app / 'backups' / 'renewals_test.db').write_bytes(b'backup')
    (app / '.venv' / 'bin').mkdir(parents=True); (app / '.venv' / 'bin' / 'python3').write_text('venv')
    db_before = (app / 'renewals.db').read_bytes()
    runner = updater.stage_update(blob, app, '9.0.0')
    staged = runner.parent / 'new' / 'START_MAC.command'
    check(os.access(staged, os.X_OK), 'Udpakningen af opdateringen bevarer rettigheden (eksekverbar startfil)')
    import update_runner
    st = update_runner.run(runner.parent, app, '9.0.0', '1.0.0', start=False)
    check(st['state'] == 'ok', f'Opdateringen gennemføres ({st["state"]}: {st["message"][:80]})')
    check(os.access(app / 'START_MAC.command', os.X_OK) and os.access(app / 'INSTALL_PDF_MAC.command', os.X_OK), 'Startfilerne er eksekverbare efter opdateringen')
    check((app / 'renewals.db').read_bytes() == db_before and (app / 'backups' / 'renewals_test.db').read_bytes() == b'backup'
          and (app / '.venv' / 'bin' / 'python3').read_text() == 'venv', 'Databasen, backups og det lokale Python-miljø (.venv) røres ikke')
    check(Path(st['backup']).exists() and (Path(st['backup']) / 'app.py').exists(), 'De gamle programfiler er sikkerhedskopieret først')
else:
    print('  (springes over på Windows)')

print('3) Genstart og hjælpeprocesser – Mac, Windows uændret:')
import update_runner
calls = []
class FakePopen:
    def __init__(self, args, **kw): calls.append((args, kw))
real_popen, real_platform = update_runner.subprocess.Popen, sys.platform
try:
    update_runner.subprocess.Popen = FakePopen
    fake = WORK / 'fakeapp'; fake.mkdir(); (fake / 'START_MAC.command').write_text('#!/bin/bash\n'); (fake / 'START_MAC.command').chmod(0o644)
    sys.platform = 'darwin'
    if POSIX:
        update_runner._start_app(fake)
        a, kw = calls[-1]
        check(a == ['open', str(fake / 'START_MAC.command')] and kw.get('start_new_session') is True and os.access(fake / 'START_MAC.command', os.X_OK),
              f'Mac: programmet genstartes via START_MAC.command i et nyt Terminal-vindue ({a})')
    sys.platform = 'linux'
    if POSIX:
        update_runner._start_app(fake)
        a, kw = calls[-1]
        check(a[1].endswith('app.py') and kw.get('start_new_session') is True, 'Linux: genstart i egen session (uafhængig af terminalen)')
    class WinOs:                       # kun opdateringsmodulet "ser" Windows – pathlib i testen er uændret
        name = 'nt'
        def __getattr__(self, k): return getattr(os, k)
    update_runner.os = WinOs()
    try:
        update_runner._start_app(fake)
    finally:
        update_runner.os = os
    a, kw = calls[-1]
    check(a[1].endswith('app.py') and 'start_new_session' not in kw and 'creationflags' in kw, 'Windows: genstarten er uændret (ny procesgruppe)')
finally:
    update_runner.subprocess.Popen, sys.platform = real_popen, real_platform
src_app = (REPO / 'app.py').read_text(encoding='utf-8')
check('spawn_detached([sys.executable,str(staged)' in src_app and "start_new_session=True" in src_app
      and "creationflags=getattr(subprocess,'CREATE_NEW_PROCESS_GROUP',0)" in src_app,
      'Opdateringen startes adskilt fra Terminal på Mac (egen session) og uændret på Windows')
check("PDF_INSTALLER='INSTALL_PDF_MAC.command' if IS_MAC else 'INSTALL_PDF.bat'" in src_app and 'Kør INSTALL_PDF.bat' not in src_app,
      'Beskeden ved manglende PDF-modul nævner den rigtige installationsfil pr. styresystem')

print('4) START_MAC.command vælger en Python, der kan køre programmet:')
if POSIX:
    py39 = sys.argv[1] if len(sys.argv) > 1 else shutil.which('python3.9')
    py310 = sys.argv[2] if len(sys.argv) > 2 else shutil.which('python3.10')
    def find(cands, folder=REPO):
        # startfilen skifter selv til sin egen mappe – derfor køres kopien i den mappe, der testes
        env = {**os.environ, 'CRM_FIND_PYTHON_ONLY': '1', 'CRM_PYTHON_CANDIDATES': ' '.join(cands)}
        return subprocess.run(['bash', str(folder / 'START_MAC.command')], capture_output=True, text=True, env=env).stdout.strip()
    if py39:
        check(find([py39]) == 'INGEN', 'Python 3.9 (fx macOS\' egen) afvises – programmet kræver 3.10+')
    if py310:
        check(find([py39, py310] if py39 else [py310]) == py310, 'Python 3.10 vælges, når den findes')
        venv_app = WORK / 'venvapp'; venv_app.mkdir()
        shutil.copy(REPO / 'START_MAC.command', venv_app)
        (venv_app / '.venv' / 'bin').mkdir(parents=True); os.symlink(py310, venv_app / '.venv' / 'bin' / 'python3')
        check(find([sys.executable], venv_app) == './.venv/bin/python3', 'Programmets eget miljø (.venv med PDF-modulet) bruges først')
    check(find(['/findes/ikke/python3']) == 'INGEN', 'Ingen Python: startfilen melder det i stedet for at fejle uforståeligt')
    r = subprocess.run(['bash', str(REPO / 'START_MAC.command')], capture_output=True, text=True, stdin=subprocess.DEVNULL,
                       env={**os.environ, 'CRM_PYTHON_CANDIDATES': '/findes/ikke/python3'})
    check(r.returncode == 1 and 'python.org' in r.stdout and 'universal2' in r.stdout, 'Uden Python vises en dansk vejledning med python.org (universal2)')
    if py310:
        run_app = export_repo(WORK / 'runapp')
        log = open(WORK / 'start.log', 'w')
        p = subprocess.Popen(['bash', str(run_app / 'START_MAC.command')], stdout=log, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL,
                             env={**os.environ, 'CRM_PYTHON_CANDIDATES': py310}, start_new_session=True)
        up = False
        for _ in range(40):
            try:
                up = crm_login.opener().open('http://127.0.0.1:8765/', timeout=2).status == 200
                break
            except Exception:
                time.sleep(0.5)
        check(up, 'Programmet starter via START_MAC.command med Python 3.10 og svarer på 127.0.0.1:8765')
        bindir = WORK / 'bin'; bindir.mkdir(); (bindir / 'open').write_text(f'#!/bin/bash\necho "$@" > {WORK}/open.txt\n'); (bindir / 'open').chmod(0o755)
        r2 = subprocess.run(['bash', str(run_app / 'START_MAC.command')], capture_output=True, text=True, stdin=subprocess.DEVNULL,
                            env={**os.environ, 'PATH': f'{bindir}:{os.environ["PATH"]}', 'CRM_PYTHON_CANDIDATES': py310}, timeout=20)
        check('kører allerede' in r2.stdout and (WORK / 'open.txt').read_text().strip() == 'http://127.0.0.1:8765',
              'Dobbeltklik igen, mens programmet kører: browseren åbnes – ingen ny server, ingen fejl')
        check(os.access(run_app / 'START_MAC.command', os.X_OK), 'Programmet gør selv startfilerne eksekverbare ved start')
        subprocess.run([sys.executable, str(REPO / 'tests/stop_server.py')], capture_output=True)
        p.wait(timeout=20)
        log.close()
    else:
        print('  (Python 3.10 ikke fundet – start med 3.10 springes over)')
else:
    print('  (springes over på Windows)')

print('5) Pakke bygget på Windows (review af PR #53): rettighederne skal kunne læses på Mac:')
wsrc = export_repo(WORK / 'winsrc', crlf_command=True)
code = ("import sys, runpy, zipfile, shutil, hashlib, json, os, time; sys.platform = 'win32'; "      # zipfile sætter så selv oprindelsessystem 0 (MS-DOS) – som på Windows
        f"sys.argv = ['package.py', {str(wsrc)!r}, '9.0.1']; runpy.run_path({str(REPO / 'tools/package.py')!r}, run_name='__main__')")
r = subprocess.run([sys.executable, '-c', code], capture_output=True, text=True, cwd=WORK)
wz = WORK / 'release' / 'Cisco_Renewals_Manager_v9.0.1.zip'
check(r.returncode == 0 and wz.exists(), f'Pakken kan bygges som på Windows ({r.stderr[-200:]})')
zi = zipfile.ZipFile(wz).infolist()
check(all(i.create_system == 3 for i in zi), f'Alle filer er markeret som Unix-filer (oprindelsessystem 3), også når pakken bygges på Windows '
      f'({sorted({i.create_system for i in zi})})')
check(all((i.external_attr >> 16) == (0o100755 if i.filename.endswith('.command') else 0o100644) for i in zi), 'Rettighederne er sat på alle filer')
unzip = shutil.which('unzip')
if unzip and POSIX:
    out = WORK / 'unz'; subprocess.run([unzip, '-q', str(wz), '-d', str(out)], check=True)
    sm = out / 'Cisco_Renewals_Manager_v9.0.1' / 'START_MAC.command'
    check(os.access(sm, os.X_OK) and b'\r\n' not in sm.read_bytes(), 'Udpakket med et Unix-udpakningsværktøj (unzip): startfilen er eksekverbar og har Unix-linjeskift')
    # kontrol af selve testen: uden Unix-markering ignorerer udpakningen rettighederne (den oprindelige fejl)
    bad = WORK / 'bad.zip'
    with zipfile.ZipFile(bad, 'w') as zb:
        i = zipfile.ZipInfo('START_MAC.command'); i.create_system = 0; i.external_attr = 0o100755 << 16
        zb.writestr(i, '#!/bin/bash\n')
    subprocess.run([unzip, '-q', str(bad), '-d', str(WORK / 'badout')], check=True)
    check(not os.access(WORK / 'badout' / 'START_MAC.command', os.X_OK), 'Kontrol: med MS-DOS-markering (fejlen før rettelsen) mister startfilen rettigheden')
else:
    print('  (unzip findes ikke – udpakningstesten springes over)')

print('6) Nødvejledningen ved ufærdig gendannelse – Mac og Windows, begge forløb (review af PR #53):')
import errno
REAL_COPY = shutil.copy2
update_runner.RETRY_DELAYS = (0, 0, 0)
def help_after(platform, kind):
    """kind='install': adgangsfejl under installationen; 'uventet': uventet fejl. I begge tilfælde fejler gendannelsen af app.py."""
    base = Path(tempfile.mkdtemp(prefix='crm_help_', dir=WORK))
    app, folder = base / 'app', base / 'tmp'
    for d, txt in ((app, 'gammel'), (folder / 'new', 'ny')):
        d.mkdir(parents=True); (d / 'app.py').write_text(txt); (d / 'README.md').write_text(txt)
    (app / 'renewals.db').write_bytes(b'DATA')
    def fake(src, dst, *a, **k):
        s_, d_ = str(src).replace(os.sep, '/'), str(dst).replace(os.sep, '/')
        if d_.endswith('/app.py') and '/new/' in s_:
            if kind == 'install':
                raise PermissionError(errno.EACCES, 'Adgang nægtet')
            raise RuntimeError('uventet testfejl')
        if d_.endswith('/app.py') and '_backup_' in s_:
            raise PermissionError(errno.EACCES, 'Adgang nægtet')
        return REAL_COPY(src, dst, *a, **k)
    update_runner._platform = lambda: platform
    update_runner.shutil.copy2 = fake
    try:
        st = update_runner.run(folder, app, '9.0.1', '9.0.0', start=False, now=kind + platform)
    finally:
        update_runner.shutil.copy2 = REAL_COPY
        update_runner._platform = real_platform_fn
    raw = (app / update_runner.HELP_FILE).read_bytes() if (app / update_runner.HELP_FILE).exists() else b''
    return st, raw.decode('utf-8'), raw, (app / 'renewals.db').read_bytes() == b'DATA'
real_platform_fn = update_runner._platform
for kind in ('install', 'uventet'):
    st, txt, raw, data_ok = help_after('mac', kind)
    check(st['state'] == 'rollback_incomplete' and 'START_MAC.command' in txt and 'Terminal-vinduet' in txt and 'Finder' in txt
          and 'START_WINDOWS' not in txt and 'sorte vindue' not in txt and 'OneDrive' not in txt and b'\r\n' not in raw and data_ok,
          f'Mac, {kind}: vejledningen nævner START_MAC.command, Terminal-vinduet og Finder – intet om Windows ({st["state"]})')
    st, txt, raw, data_ok = help_after('windows', kind)
    check(st['state'] == 'rollback_incomplete' and 'START_WINDOWS.bat' in txt and 'sorte vindue' in txt and 'OneDrive' in txt
          and 'START_MAC' not in txt and b'\r\n' in raw and b'\r\r\n' not in raw and data_ok,
          f'Windows, {kind}: vejledningen er som før (START_WINDOWS.bat, det sorte vindue, OneDrive, Windows-linjeskift)')
e = update_runner.StepError(WORK / 'x' / 'app.py', 'skrive', PermissionError(errno.EACCES, 'låst'))
update_runner._platform = lambda: 'mac'
mac_msg = update_runner.friendly(e, WORK / 'x')
update_runner._platform = lambda: 'windows'
win_msg = update_runner.friendly(e, WORK / 'x')
update_runner._platform = real_platform_fn
check(mac_msg.startswith('macOS nægtede adgang') and 'iCloud Drive' in mac_msg and 'Windows' not in mac_msg, f'Mac: beskeden ved en låst fil nævner macOS og iCloud Drive ({mac_msg[:60]} …)')
check(win_msg.startswith('Windows nægtede adgang') and 'OneDrive' in win_msg, 'Windows: beskeden ved en låst fil er uændret')

print('8) Gennemgang af PR #53: opdatering på Mac er markeret som "kun test" (ikke understøttet til almindelig brug):')
import app as _app
check(_app.mac_update_allowed({}, is_mac=False) and _app.mac_update_allowed({}, is_mac=True) is False
      and _app.mac_update_allowed({_app.MAC_UPDATE_TEST_HEADER: 'ja'}, is_mac=True), 'Reglen: Windows/Linux uændret; Mac kun med testbekræftelsen')
# En rigtig server i "Mac-tilstand" (egen tom database i en midlertidig mappe – rører ikke programmappen)
import threading
from http.server import ThreadingHTTPServer
mroot = WORK / 'macsrv'; mroot.mkdir()
_app.IS_MAC, _app.DB = True, mroot / 'renewals.db'
_app.init()
try:
    srv = ThreadingHTTPServer(('127.0.0.1', 8765), _app.Handler)
except OSError:
    srv = None
    check(False, 'Port 8765 er optaget – stop andre servere og kør testen igen')
if srv:
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    opn = crm_login.opener()
    def call(path, data=None, headers=None):
        req = urllib.request.Request('http://127.0.0.1:8765' + path, data=data, method='POST' if data is not None else 'GET',
                                     headers={'X-CRM-Token': _app.API_TOKEN, **(headers or {})})
        try:
            with opn.open(req, timeout=20) as r: return r.status, json.loads(r.read())
        except urllib.error.HTTPError as e: return e.code, json.loads(e.read() or b'{}')
    st, d = call('/api/update/status')
    check(st == 200 and d.get('mac_update_untested') is True, 'Indstillinger får besked om at vise Mac-markeringen')
    before = sorted(x.name for x in mroot.parent.iterdir())
    st, d = call('/api/update', b'PK-ikke-en-rigtig-pakke')
    check(st == 400 and 'ikke afprøvet på en rigtig Mac' in d.get('error', '') and 'Intet er ændret' in d.get('error', ''),
          'Mac uden testbekræftelse: opdateringen afvises med tydelig besked')
    check(sorted(x.name for x in mroot.parent.iterdir()) == before and not (mroot / 'backups').exists(), '... og intet er ændret (ingen backup, ingen nye mapper)')
    st, d = call('/api/update', b'PK-ikke-en-rigtig-pakke', {_app.MAC_UPDATE_TEST_HEADER: 'ja'})
    check(st == 400 and 'ikke afprøvet' not in d.get('error', ''), 'Mac med testbekræftelse: går videre til den almindelige pakkekontrol (testvejen er bevaret)')
    _app.IS_MAC = False
    st, d = call('/api/update/status')
    st2, d2 = call('/api/update', b'PK-ikke-en-rigtig-pakke')
    check(d.get('mac_update_untested') is False and 'ikke afprøvet' not in d2.get('error', ''), 'Windows/Linux: ingen markering og ingen ekstra bekræftelse (uændret)')
    srv.shutdown(); srv.server_close()
html = open('index.html', encoding='utf-8').read()
check('id="updateMacNote"' in html and "'X-CRM-Mac-Update-Test':'ja'" in html and 'IKKE UNDERSTØTTET TIL ALMINDELIG BRUG' in html,
      'Brugerfladen har markeringen, den ekstra bekræftelse og sender testbekræftelsen kun efter den')
guide = open('MAC_INSTALLATION.md', encoding='utf-8').read()
check('endnu ikke understøttet til almindelig brug' in guide and 'kun bruges som test med testdata' in guide and 'Testvej' in guide,
      'MAC_INSTALLATION.md siger tydeligt, at opdatering på Mac kun er til test, og beskriver testvejen')

shutil.rmtree(WORK, ignore_errors=True)
print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
