"""Fælles testkørsel (#70) – samme kommando lokalt og i GitHub Actions.

Brug (fra repo-roden):
    python tools/run_tests.py                 # standard = "ci" (det, GitHub kører på hver PR)
    python tools/run_tests.py --suite core    # kun hurtige tests uden server
    python tools/run_tests.py --list          # vis indhold og rækkefølge uden at køre
    python tools/run_tests.py --only http_test,renewal_v127_ui_test
    python tools/run_tests.py --inject-fail   # bevis: en bevidst fejl skal give exitkode 1

Sikkerhed og isolation:
- Testene kører i en NY midlertidig mappe. Kun filer, git kender og ikke ignorerer, kopieres (git ls-files).
  Databaser, backups, logs, eksporter og hemmeligheder er ignoreret i .gitignore og kopieres derfor aldrig.
  Kopien kontrolleres desuden for forbudte filtyper (*.db, *.log, backups/ ...) før kørslen.
- Runneren starter selv programmet i den midlertidige mappe og stopper KUN den proces, den selv har startet –
  også ved fejl, timeout og Ctrl+C. tests/stop_server.py bruges ikke (den stopper alle app.py-processer).
- Er port 8765 optaget (fx af det rigtige program), stopper runneren med det samme uden at røre noget.
- Den midlertidige mappe slettes til sidst (behold den med --keep).

Exitkoder: 0 = alt bestået · 1 = mindst én test fejlede eller manglede · 2 = kunne ikke starte (fx port optaget).
"""
import argparse, os, shutil, signal, socket, subprocess, sys, tempfile, time, urllib.request
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
PORT = 8765
URL = f'http://127.0.0.1:{PORT}/'

# ---------------------------------------------------------------------------------------------
# Suiter. Hver test: (navn, argumenter, krav). Krav:
#   'server'  – kræver kørende program (runneren starter det)
#   'fresh'   – kræver tom database: programmet stoppes, databasen slettes, programmet startes igen
#   'browser' – kræver Playwright + Chromium
#   'after:X' – skal køre efter X i samme database (fx renewal_v127_ui_test efter http_test)
# Rækkefølgen er den, testene køres i.
# ---------------------------------------------------------------------------------------------
CORE = [  # hurtige tests uden server
    ('history_test', [], ()),
    ('uncovered_test', [], ()),
    ('fx_parse_test', [], ()),
]
SERVER = []   # udfyldes nedenfor
BROWSER = []
SLOW = []      # kun lokalt/manuelt – ikke i ci

SUITES = {}


def build_suites():
    SUITES['core'] = CORE
    SUITES['server'] = SERVER
    SUITES['browser'] = BROWSER
    SUITES['ci'] = CORE + SERVER + BROWSER
    SUITES['all'] = CORE + SERVER + BROWSER + SLOW


# ------------------------------------------- hjælpere -------------------------------------------
FORBIDDEN_SUFFIX = ('.db', '.db-wal', '.db-shm', '.db-journal', '.sqlite', '.sqlite3', '.log', '.env',
                    '.pem', '.key', '.pfx', '.p12', '.csv', '.xls', '.xlsm', '.pdf')
FORBIDDEN_DIRS = {'backups', 'logs', 'exports', 'uploads', 'files_in', 'kamtest', 'mail_bilag', 'release', '.git'}


def tracked_files():
    """Filer git kender + nye filer, der ikke er ignoreret. Ignorerede filer (databaser, logs, eksporter) kommer aldrig med."""
    out = subprocess.run(['git', '-C', str(REPO), 'ls-files', '-z', '--cached', '--others', '--exclude-standard'],
                         capture_output=True, check=True).stdout
    return sorted({p for p in out.decode('utf-8').split('\0') if p and (REPO / p).is_file()})


def make_workdir(keep):
    work = Path(tempfile.mkdtemp(prefix='crm-test-'))
    files = tracked_files()
    for rel in files:
        parts = Path(rel).parts
        if any(p in FORBIDDEN_DIRS for p in parts[:-1]) or rel.lower().endswith(FORBIDDEN_SUFFIX):
            continue  # dobbelt sikring – .gitignore dækker det allerede
        if rel.lower().endswith('.xlsx') and parts[0] != 'testdata':
            continue  # kun syntetiske testfiler
        dst = work / rel
        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(REPO / rel, dst)
    bad = [str(p.relative_to(work)) for p in work.rglob('*') if p.is_file() and p.name.lower().endswith(FORBIDDEN_SUFFIX)]
    if bad:
        raise SystemExit(f'STOP: forbudte filer i testmappen: {bad}')
    return work, len(files)


def port_busy():
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.settimeout(0.5)
        return s.connect_ex(('127.0.0.1', PORT)) == 0


def child_env():
    env = dict(os.environ)
    env['PYTHONDONTWRITEBYTECODE'] = '1'
    env['PYTHONIOENCODING'] = 'utf-8'
    env['PYTHONUTF8'] = '1'
    # app.py åbner en browserfane ved start – peg den på en kommando, der intet gør
    env['BROWSER'] = f'"{sys.executable}" -c "pass"'
    return env


def _popen_kwargs():
    if os.name == 'nt':
        return {'creationflags': subprocess.CREATE_NEW_PROCESS_GROUP}
    return {'start_new_session': True}


def _kill_tree(proc, grace=5):
    """Stop netop denne proces (og dens egne underprocesser). Rører ikke andre programmer."""
    if proc is None or proc.poll() is not None:
        return
    try:
        if os.name == 'nt':
            proc.terminate()
        else:
            os.killpg(proc.pid, signal.SIGTERM)
    except (ProcessLookupError, PermissionError):
        pass
    try:
        proc.wait(grace)
    except subprocess.TimeoutExpired:
        try:
            if os.name == 'nt':
                proc.kill()
            else:
                os.killpg(proc.pid, signal.SIGKILL)
        except (ProcessLookupError, PermissionError):
            pass
        proc.wait(grace)


class Server:
    def __init__(self, work, logdir):
        self.work, self.logdir, self.proc, self.n = work, logdir, None, 0

    def start(self, fresh):
        self.stop()
        if fresh:
            for p in self.work.glob('renewals.db*'):
                p.unlink()
        if port_busy():
            raise RuntimeError(f'port {PORT} er optaget af et andet program – runneren rører det ikke')
        self.n += 1
        log = open(self.logdir / f'server_{self.n}.log', 'wb')
        self.proc = subprocess.Popen([sys.executable, 'app.py'], cwd=self.work, stdout=log, stderr=subprocess.STDOUT,
                                     stdin=subprocess.DEVNULL, env=child_env(), **_popen_kwargs())
        deadline = time.time() + 60
        while time.time() < deadline:
            if self.proc.poll() is not None:
                raise RuntimeError(f'programmet stoppede ved start (exitkode {self.proc.returncode}) – se server_{self.n}.log')
            try:
                with urllib.request.urlopen(URL, timeout=2) as r:
                    if r.status == 200:
                        return
            except OSError:
                time.sleep(0.3)
        raise RuntimeError('programmet svarede ikke inden for 60 sek.')

    def running(self):
        return self.proc is not None and self.proc.poll() is None

    def stop(self):
        _kill_tree(self.proc)
        self.proc = None


def have_playwright():
    r = subprocess.run([sys.executable, '-c', 'from playwright.sync_api import sync_playwright as s\n'
                        'with s() as p: p.chromium.launch().close()'], capture_output=True, timeout=120)
    return r.returncode == 0


def run_one(work, logdir, name, args, timeout):
    script = work / 'tests' / f'{name}.py'
    log = logdir / f'{name}.log'
    t0 = time.time()
    with open(log, 'wb') as fh:
        proc = subprocess.Popen([sys.executable, str(script.relative_to(work)), *args], cwd=work, stdout=fh,
                                stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL, env=child_env(), **_popen_kwargs())
        try:
            rc = proc.wait(timeout)
            status = 'BESTÅET' if rc == 0 else 'FEJLET'
            detail = '' if rc == 0 else f'exitkode {rc}'
        except subprocess.TimeoutExpired:
            _kill_tree(proc)
            status, detail = 'FEJLET', f'timeout efter {timeout} sek.'
        finally:
            _kill_tree(proc)
    return status, detail, time.time() - t0, log


def tail(path, n=30):
    try:
        lines = path.read_text(encoding='utf-8', errors='replace').splitlines()
    except OSError:
        return ''
    return '\n'.join('      ' + line for line in lines[-n:])


# --------------------------------------------- main ---------------------------------------------
def main():
    build_suites()
    ap = argparse.ArgumentParser(description='Fælles testkørsel for Cisco Renewals Manager (#70)')
    ap.add_argument('--suite', default='ci', choices=sorted(SUITES))
    ap.add_argument('--only', default='', help='kommasepareret liste af testnavne (rækkefølge og krav fra suiten bevares)')
    ap.add_argument('--list', action='store_true', help='vis suitens indhold og rækkefølge')
    ap.add_argument('--timeout', type=int, default=300, help='maks. sekunder pr. test (standard 300)')
    ap.add_argument('--keep', action='store_true', help='behold den midlertidige mappe til fejlsøgning')
    ap.add_argument('--report', default='', help='skriv en kort rapport (Markdown) til denne fil')
    ap.add_argument('--logs', default='', help='kopiér logs for fejlede tests til denne mappe')
    ap.add_argument('--inject-fail', action='store_true', help='tilføj en bevidst fejlende test (bevis for at fejl opdages)')
    ap.add_argument('--inject-hang', action='store_true', help='tilføj en test, der hænger (bevis for timeout og oprydning)')
    a = ap.parse_args()

    plan = list(SUITES[a.suite])
    if a.only:
        want = {x.strip() for x in a.only.split(',') if x.strip()}
        unknown = want - {t[0] for t in SUITES['all']}
        if unknown:
            print('Ukendte testnavne:', ', '.join(sorted(unknown))); return 2
        plan = [t for t in SUITES['all'] if t[0] in want]
    if a.inject_fail:
        plan.append(('_injiceret_fejl', [], ('server',)))
    if a.inject_hang:
        plan.append(('_injiceret_haeng', [], ('server',)))

    if a.list:
        print(f'Suite "{a.suite}" – {len(plan)} tests i denne rækkefølge:')
        for i, (n, args, req) in enumerate(plan, 1):
            print(f'  {i:2}. {n} {" ".join(args)}'.rstrip() + (f'   [{", ".join(req)}]' if req else ''))
        return 0

    print(f'Python {sys.version.split()[0]} · suite "{a.suite}" · {len(plan)} tests · timeout {a.timeout} sek./test')
    needs_server = any('server' in r or 'fresh' in r for _, _, r in plan)
    if needs_server and port_busy():
        print(f'STOP: port {PORT} er optaget (kører programmet allerede?). Luk det, eller kør --suite core. Intet er ændret.')
        return 2
    browser_ok = None
    if any('browser' in r for _, _, r in plan):
        browser_ok = have_playwright()
        print('Playwright/Chromium:', 'fundet' if browser_ok else 'MANGLER – browsertests markeres som fejlet (ikke sprunget stille over)')

    work, nfiles = make_workdir(a.keep)
    logdir = work / '_testlogs'
    logdir.mkdir()
    print(f'Midlertidig testmappe: {work} ({nfiles} filer kopieret, ingen databaser/logs/eksporter)')
    if a.inject_fail:
        (work / 'tests' / '_injiceret_fejl.py').write_text(
            'import sys\nprint("  FEJL bevidst injiceret fejl (--inject-fail)")\nsys.exit(1)\n', encoding='utf-8')
    if a.inject_hang:
        (work / 'tests' / '_injiceret_haeng.py').write_text('import time\nprint("hænger bevidst")\ntime.sleep(10**6)\n', encoding='utf-8')

    server = Server(work, logdir)
    results = []
    interrupted = False

    def on_signal(signum, frame):
        raise KeyboardInterrupt

    for sig in (signal.SIGTERM, getattr(signal, 'SIGHUP', None)):
        if sig is not None:
            signal.signal(sig, on_signal)
    try:
        for name, args, req in plan:
            if 'browser' in req and not browser_ok:
                results.append((name, 'FEJLET', 'Playwright/Chromium mangler', 0.0, None))
                print(f'  FEJLET   {name:28} Playwright/Chromium mangler'); continue
            try:
                if 'fresh' in req:
                    server.start(fresh=True)
                elif 'server' in req and not server.running():
                    server.start(fresh=False)
                elif not ('server' in req) and server.running():
                    pass  # tests uden server påvirkes ikke af en kørende server i testmappen
            except RuntimeError as e:
                results.append((name, 'FEJLET', 'server: ' + str(e), 0.0, None))
                print(f'  FEJLET   {name:28} server: {e}'); server.stop(); continue
            status, detail, secs, log = run_one(work, logdir, name, args, a.timeout)
            results.append((name, status, detail, secs, log))
            print(f'  {status:8} {name:28} {secs:6.1f} s  {detail}', flush=True)
            if status != 'BESTÅET':
                print(tail(log))
            if 'server' in req and not server.running():
                print('           (programmet stoppede under testen – startes igen ved næste servertest)')
    except KeyboardInterrupt:
        interrupted = True
        print('\nAfbrudt – rydder op.')
    finally:
        server.stop()

    done = {r[0] for r in results}
    not_run = [n for n, _, _ in plan if n not in done]
    failed = [r for r in results if r[1] != 'BESTÅET']
    passed = [r for r in results if r[1] == 'BESTÅET']
    print()
    print(f'OVERSIGT: {len(passed)} bestået · {len(failed)} fejlet · {len(not_run)} ikke kørt (af {len(plan)})')
    for r in failed:
        print(f'  FEJLET: {r[0]} – {r[2]}')
    for n in not_run:
        print(f'  IKKE KØRT: {n}')

    if a.logs:
        dst = Path(a.logs); dst.mkdir(parents=True, exist_ok=True)
        for r in failed:
            if r[4] and r[4].exists():
                shutil.copy2(r[4], dst / r[4].name)
        if failed:
            for p in logdir.glob('server_*.log'):
                shutil.copy2(p, dst / p.name)
    if a.report:
        lines = [f'### Testkørsel – suite `{a.suite}`', '',
                 f'**{len(passed)} bestået · {len(failed)} fejlet · {len(not_run)} ikke kørt** (Python {sys.version.split()[0]})', '',
                 '| Test | Resultat | Tid | Bemærkning |', '|---|---|---|---|']
        lines += [f'| {r[0]} | {r[1]} | {r[3]:.1f} s | {r[2]} |' for r in results]
        lines += [f'| {n} | IKKE KØRT | – | afbrudt |' for n in not_run]
        Path(a.report).write_text('\n'.join(lines) + '\n', encoding='utf-8')

    if a.keep:
        print(f'Testmappen er bevaret: {work}')
    else:
        shutil.rmtree(work, ignore_errors=True)
        print('Midlertidig testmappe slettet.' if not work.exists() else f'ADVARSEL: kunne ikke slette {work}')
    if port_busy() and needs_server:
        print(f'ADVARSEL: port {PORT} er stadig optaget efter kørslen.')
    return 1 if (failed or not_run or interrupted) else 0


if __name__ == '__main__':
    sys.exit(main())
