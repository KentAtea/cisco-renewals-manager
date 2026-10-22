"""Fælles testkørsel (#70) – samme kommando lokalt og i GitHub Actions.

Brug (fra repo-roden):
    python tools/run_tests.py                 # standard = suite "ci" (det, GitHub kører på hver PR)
    python tools/run_tests.py --suite core    # kun hurtige tests uden server (~45 sek.)
    python tools/run_tests.py --suite full    # alle tests undtagen de store hastighedstests
    python tools/run_tests.py --list          # vis indhold og rækkefølge uden at køre noget
    python tools/run_tests.py --only http_test,fx_test   # udvalgte tests (afhængigheder tages automatisk med)
    python tools/run_tests.py --inject-fail   # bevis: en bevidst fejl skal give exitkode 1
Se TESTING.md for suiternes indhold, afhængigheder og hvad der ikke er dækket.

Sikkerhed og isolation:
- Testene kører i en NY midlertidig mappe. Kun filer, git kender og ikke ignorerer, kopieres (git ls-files).
  Databaser, backups, logs, eksporter og hemmeligheder er ignoreret i .gitignore og kopieres derfor aldrig.
  Kopien kontrolleres desuden for forbudte filtyper (*.db, *.log, backups/ …), før noget køres.
- Runneren starter selv programmet i den midlertidige mappe og stopper KUN den proces, den selv har startet –
  også ved fejl, timeout og afbrydelse. tests/stop_server.py bruges ikke (den stopper alle app.py-processer).
- Er port 8765 optaget (fx af det rigtige program), stopper runneren med det samme uden at røre noget.
- Den midlertidige mappe slettes til sidst (behold den med --keep).

Exitkoder: 0 = alt bestået · 1 = mindst én test fejlede eller blev ikke kørt · 2 = kunne ikke starte (fx port optaget).
"""
import argparse, os, re, shutil, signal, socket, subprocess, sys, tempfile, time, urllib.request
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
PORT = 8765
URL = f'http://127.0.0.1:{PORT}/'
FEJL_LINE = re.compile(r'^\s*FEJL\b', re.M)   # testenes faste format: "  FEJL <tekst>"

# ---------------------------------------------------------------------------------------------
# Suiter. Hver test: (navn, argumenter, krav). Rækkefølgen er den, testene køres i.
# Krav:
#   'server'   – kræver kørende program (runneren starter det i testmappen)
#   'fresh'    – kræver tom database: runnerens program stoppes, databasen slettes, programmet startes igen
#   'browser'  – kræver Playwright + Chromium
#   'after:X'  – skal køre efter X i samme database. Er X ikke bestået, køres testen ikke ("ikke kørt" = fejlet kørsel).
#   'kunfejl'  – testen kontrollerer ikke selv resultater; kun programfejl/undtagelser opdages (markeres i rapporten)
# Ikke i runneren: tests/stop_server.py (stopper ALLE app.py-processer på maskinen) og tests/mac_compat_test.py
# (kan starte START_MAC.command og kalde stop_server.py, når python3.10 findes) – se TESTING.md.
# ---------------------------------------------------------------------------------------------
S, F, B = 'server', 'fresh', 'browser'
CORE = [  # hurtige tests uden server (~45 sek.). Hver bruger sin egen database i tdb/.
    ('history_test', [], ()), ('uncovered_test', [], ()), ('fx_parse_test', [], ()),
    ('users_test', [], ()), ('home_subs_access_test', [], ()), ('override_test', [], ()),
    ('subs_window_test', [], ()), ('period_test', [], ()), ('status_category_test', [], ()),
    ('journal_optout_test', [], ()), ('renewal_v127_test', [], ()), ('jokes_postman_test', [], ()),
    ('ea_accounts_test', [], ()), ('ea_fy27_import_test', [], ()), ('quote_booking_test', [], ()),
    ('activity_test', [], ()), ('activity_quote_test', [], ()), ('basket_test', [], ()),
    ('basket_close_test', [], ()), ('ccwr_view_test', [], ()), ('minor_rules_test', [], ()),
    ('modules_switch_test', [], ()), ('renewal_rules_test', [], ()), ('update_runner_test', [], ()),
]
CI_SERVER = [  # afgrænset udvalg til GitHub (~2-3 min.): import/PMC/subscriptions/tilbud, rettigheder, kurve, kurs
    ('http_test', [], (S, F)),
    ('renewal_v127_ui_test', [], (S, B, 'after:http_test')),
    ('ea_test', [], (S, F)),
    ('v1105_test', ['fresh'], (S, F)),
    ('access_test', [], (S, F)),
    ('quote_booking_ui_test', [], (S, F, B)),
    ('basket_close_ui_test', [], (S, F, B)),
    # Fælles gruppe fra tom database: testene herunder tåler hinandens data, men ikke rettighedsændringer fra
    # access_test/teams-testene (de giver 403 "Uden valgt profil …"). Derfor starter gruppen altid med frisk database.
    ('fx_test', [], (S, F, B)),
    ('export_test', [], (S,)),
    ('period_ui_test', [], (S, B)),
    ('status_category_ui_test', [], (S, B)),
    ('journal_error_ui_test', [], (S, B)),
    ('update_ui_test', [], (S, B)),
]
REST_SERVER = [  # resten af servertestene (~6-7 min.) – kun lokalt/manuelt (suite "full")
    # Ustabil (#70-fund): fejler ca. 1 af 3 gange, fordi historikvinduet ikke når at åbne inden for testens faste
    # ventetid på 0,7 sek. Ikke i ci, indtil testen er gjort stabil i en særskilt opgave. Kører stadig i "full".
    ('activity_ui_test', [], (S, F, B)),
    ('renewal_ui', [], (S, B, 'after:renewal_v127_ui_test', 'kunfejl')),
    ('recon_ui', [], (S, B, 'after:renewal_ui', 'kunfejl')),
    ('kam_ui_test', [], (S, B, 'after:ea_test', 'kunfejl')),
    ('teams_ui_test', [], (S, F, B)),
    ('home_access_test', [], (S, F, B)),
    ('ea_accounts_ui_test', [], (S, F, B)),
    ('ea_fy27_ui_test', [], (S, F, B)),
    ('basket_ui_test', [], (S, F, B)),
    ('postman_ui_test', [], (S, F, B)),
    # Fælles gruppe fra tom database (ellers skjuler rettigheder fra testene ovenfor menupunkterne → timeout)
    ('speed_ui_test', [], (S, F, B)),
    ('wait_ui_test', [], (S, B)),
    ('ui_test', [], (S, B, 'kunfejl')),
    ('sidebar_test', [], (S, B, 'kunfejl')),
    ('cf_ui_test2', [], (S, B, 'kunfejl')),
]
SLOW = [  # store datamængder (~5-6 min.) – kun lokalt/manuelt
    ('speed_test', [], ()),
    ('large_import_test', [], (S,)),
]
SUITES = {}


def dep_of(test):
    return next((r[6:] for r in test[2] if r.startswith('after:')), None)


def ordered(tests):
    """Kæder (X → testen efter X → …) placeres samlet lige efter X, så de kører i samme database."""
    deps = {t[0]: dep_of(t) for t in tests}
    children = {}
    for t in tests:
        if deps[t[0]]:
            children.setdefault(deps[t[0]], []).append(t)
    out = []

    def add(t):
        out.append(t)
        for c in children.get(t[0], []):
            add(c)
    for t in tests:
        if not deps[t[0]] or deps[t[0]] not in deps:
            add(t)
    return out


def build_suites():
    SUITES['core'] = CORE
    SUITES['ci'] = CORE + ordered(CI_SERVER)
    SUITES['full'] = CORE + ordered(CI_SERVER + REST_SERVER)
    SUITES['slow'] = SLOW
    SUITES['all'] = SUITES['full'] + SLOW


# ------------------------------------------- hjælpere -------------------------------------------
FORBIDDEN_SUFFIX = ('.db', '.db-wal', '.db-shm', '.db-journal', '.sqlite', '.sqlite3', '.log', '.env',
                    '.pem', '.key', '.pfx', '.p12', '.csv', '.xls', '.xlsm', '.pdf')
FORBIDDEN_DIRS = {'backups', 'logs', 'exports', 'uploads', 'files_in', 'kamtest', 'mail_bilag', 'release', '.git'}


def tracked_files():
    """Filer git kender + nye filer, der ikke er ignoreret. Ignorerede filer (databaser, logs, eksporter) kommer aldrig med."""
    try:
        out = subprocess.run(['git', '-C', str(REPO), 'ls-files', '-z', '--cached', '--others', '--exclude-standard'],
                             capture_output=True, check=True).stdout
    except (OSError, subprocess.CalledProcessError):
        raise SystemExit('STOP: runneren skal køres fra en git-checkout (git ls-files bruges til at vælge sikre filer).')
    return sorted({p for p in out.decode('utf-8').split('\0') if p and (REPO / p).is_file()})


def make_workdir():
    work = Path(tempfile.mkdtemp(prefix='crm-test-'))
    n = 0
    for rel in tracked_files():
        parts = Path(rel).parts
        if any(p in FORBIDDEN_DIRS for p in parts[:-1]) or rel.lower().endswith(FORBIDDEN_SUFFIX):
            continue  # dobbelt sikring – .gitignore dækker det allerede
        if rel.lower().endswith('.xlsx') and parts[0] != 'testdata':
            continue  # kun syntetiske testfiler
        dst = work / rel
        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(REPO / rel, dst)
        n += 1
    bad = [str(p.relative_to(work)) for p in work.rglob('*')
           if p.is_file() and (p.name.lower().endswith(FORBIDDEN_SUFFIX) or p.name.startswith('renewals.db'))]
    if bad:
        shutil.rmtree(work, ignore_errors=True)
        raise SystemExit(f'STOP: forbudte filer ville komme med i testmappen: {bad}')
    return work, n


def port_busy():
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.settimeout(0.5)
        return s.connect_ex(('127.0.0.1', PORT)) == 0


def child_env(work=None):
    env = dict(os.environ)
    if work is not None:
        # Samme som app.py's første linjer: den medfølgende xlsxwriter_vendor.zip på stien. Tests, der importerer
        # moduler uden app.py (fx renewal_rules_test), må ikke afhænge af en globalt installeret xlsxwriter.
        env['PYTHONPATH'] = os.pathsep.join(x for x in (str(work / 'xlsxwriter_vendor.zip'), env.get('PYTHONPATH', '')) if x)
    env['PYTHONDONTWRITEBYTECODE'] = '1'
    env['PYTHONIOENCODING'] = 'utf-8'
    env['PYTHONUTF8'] = '1'
    # Forbindelser til det lokale program må aldrig gå via en proxy
    for k in ('NO_PROXY', 'no_proxy'):
        env[k] = ','.join(x for x in (env.get(k, ''), '127.0.0.1', 'localhost') if x)
    # app.py åbner en browserfane ved start – peg den på en kommando, der intet gør
    env['BROWSER'] = f'"{sys.executable}" -c "pass"'
    return env


LOCAL = urllib.request.build_opener(urllib.request.ProxyHandler({}))


def _popen_kwargs():
    if os.name == 'nt':
        return {'creationflags': subprocess.CREATE_NEW_PROCESS_GROUP}
    return {'start_new_session': True}


def kill_tree(proc, grace=5):
    """Stop netop denne proces (og dens egne underprocesser i samme gruppe). Rører ikke andre programmer."""
    if proc is None or proc.poll() is not None:
        return
    try:
        if os.name == 'nt':
            subprocess.run(['taskkill', '/PID', str(proc.pid), '/T', '/F'], capture_output=True)
        else:
            os.killpg(proc.pid, signal.SIGTERM)
    except (ProcessLookupError, PermissionError, OSError):
        pass
    try:
        proc.wait(grace)
    except subprocess.TimeoutExpired:
        try:
            if os.name == 'nt':
                proc.kill()
            else:
                os.killpg(proc.pid, signal.SIGKILL)
        except (ProcessLookupError, PermissionError, OSError):
            pass
        proc.wait(grace)


class Server:
    """Programmet i testmappen. Kun den proces, runneren selv har startet, stoppes."""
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
                                     stdin=subprocess.DEVNULL, env=child_env(self.work), **_popen_kwargs())
        log.close()
        deadline = time.time() + 60
        while time.time() < deadline:
            if self.proc.poll() is not None:
                raise RuntimeError(f'programmet stoppede ved start (exitkode {self.proc.returncode}) – se server_{self.n}.log')
            try:
                with LOCAL.open(URL, timeout=2) as r:
                    if r.status == 200:
                        return
            except OSError:
                time.sleep(0.3)
        raise RuntimeError('programmet svarede ikke inden for 60 sek.')

    def running(self):
        return self.proc is not None and self.proc.poll() is None

    def stop(self):
        kill_tree(self.proc)
        self.proc = None


def have_playwright():
    try:
        r = subprocess.run([sys.executable, '-c', 'from playwright.sync_api import sync_playwright as s\n'
                            'with s() as p: p.chromium.launch().close()'], capture_output=True, timeout=120)
        return r.returncode == 0
    except (OSError, subprocess.TimeoutExpired):
        return False


def run_one(work, logdir, name, args, timeout):
    log = logdir / f'{name}.log'
    t0 = time.time()
    with open(log, 'wb') as fh:
        proc = subprocess.Popen([sys.executable, f'tests/{name}.py', *args], cwd=work, stdout=fh,
                                stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL, env=child_env(work), **_popen_kwargs())
        try:
            rc = proc.wait(timeout)
            status, detail = ('BESTÅET', '') if rc == 0 else ('FEJLET', f'exitkode {rc}')
        except subprocess.TimeoutExpired:
            status, detail = 'FEJLET', f'timeout efter {timeout} sek. (testen er stoppet)'
        finally:
            kill_tree(proc)
    text = log.read_text(encoding='utf-8', errors='replace')
    n = len(FEJL_LINE.findall(text))
    if status == 'BESTÅET' and n:   # ekstra sikring: en test, der skriver FEJL, er fejlet – også med exitkode 0
        status, detail = 'FEJLET', f'exitkode 0, men {n} FEJL i output'
    elif n:
        detail += f' · {n} FEJL i output'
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
    ap.add_argument('--only', default='', help='kommasepareret liste af testnavne (afhængigheder tages automatisk med)')
    ap.add_argument('--list', action='store_true', help='vis suitens indhold og rækkefølge')
    ap.add_argument('--timeout', type=int, default=300, help='maks. sekunder pr. test (standard 300)')
    ap.add_argument('--keep', action='store_true', help='behold den midlertidige mappe til fejlsøgning')
    ap.add_argument('--report', default='', help='skriv en kort rapport (Markdown) til denne fil')
    ap.add_argument('--logs', default='', help='kopiér logs for fejlede tests (kun syntetiske data) til denne mappe')
    ap.add_argument('--inject-fail', action='store_true', help='tilføj en bevidst fejlende test (bevis for at fejl opdages)')
    ap.add_argument('--inject-hang', action='store_true', help='tilføj en test, der hænger (bevis for timeout og oprydning)')
    a = ap.parse_args()

    plan = list(SUITES[a.suite])
    if a.only:
        every = {t[0]: t for t in SUITES['all']}
        want = {x.strip() for x in a.only.split(',') if x.strip()}
        unknown = want - set(every)
        if unknown:
            print('Ukendte testnavne:', ', '.join(sorted(unknown))); return 2
        for name in list(want):   # tag afhængigheder med (fx renewal_v127_ui_test kræver http_test)
            d = dep_of(every[name])
            while d:
                want.add(d); d = dep_of(every[d])
        plan = [t for t in SUITES['all'] if t[0] in want]
    if a.inject_fail:
        plan.append(('_injiceret_fejl', [], (S,)))
    if a.inject_hang:
        plan.append(('_injiceret_haeng', [], (S,)))

    if a.list:
        print(f'Suite "{a.suite}" – {len(plan)} tests i denne rækkefølge:')
        for i, (n, args, req) in enumerate(plan, 1):
            print(f'  {i:2}. {n} {" ".join(args)}'.rstrip() + (f'   [{", ".join(req)}]' if req else ''))
        return 0

    print(f'Python {sys.version.split()[0]} · {sys.platform} · ' + (f'udvalg (--only)' if a.only else f'suite "{a.suite}"') + f' · {len(plan)} tests · timeout {a.timeout} sek./test')
    needs_server = any(S in r for _, _, r in plan)
    if needs_server and port_busy():
        print(f'STOP: port {PORT} er optaget (kører programmet allerede?). Luk det, eller kør --suite core. Intet er ændret.')
        return 2
    browser_ok = None
    if any(B in r for _, _, r in plan):
        browser_ok = have_playwright()
        print('Playwright/Chromium:', 'fundet' if browser_ok else 'MANGLER – browsertests markeres som fejlet (springes ikke stille over)')

    work, nfiles = make_workdir()
    logdir = work / '_testlogs'
    logdir.mkdir()
    print(f'Midlertidig testmappe: {work} ({nfiles} filer, ingen databaser/logs/eksporter)', flush=True)
    if a.inject_fail:
        (work / 'tests' / '_injiceret_fejl.py').write_text(
            'import sys\nprint("  FEJL bevidst injiceret fejl (--inject-fail)")\nsys.exit(1)\n', encoding='utf-8')
    if a.inject_hang:
        (work / 'tests' / '_injiceret_haeng.py').write_text(
            'import time\nprint("hænger bevidst (--inject-hang)", flush=True)\ntime.sleep(10**6)\n', encoding='utf-8')

    server = Server(work, logdir)
    results = {}   # navn -> (status, detalje, sek., log, krav)
    interrupted = False

    def on_signal(signum, frame):
        raise KeyboardInterrupt
    for sig in (getattr(signal, 'SIGTERM', None), getattr(signal, 'SIGHUP', None)):
        if sig is not None:
            signal.signal(sig, on_signal)
    try:
        for name, args, req in plan:
            dep = next((r[6:] for r in req if r.startswith('after:')), None)
            if dep and results.get(dep, ('',))[0] != 'BESTÅET':
                results[name] = ('IKKE KØRT', f'afhænger af {dep}, som ikke bestod', 0.0, None, req)
                print(f'  IKKE KØRT {name:27} afhænger af {dep}'); continue
            if B in req and not browser_ok:
                results[name] = ('FEJLET', 'Playwright/Chromium mangler', 0.0, None, req)
                print(f'  FEJLET   {name:28} Playwright/Chromium mangler'); continue
            try:
                if F in req:
                    server.start(fresh=True)
                elif S in req and not server.running():
                    server.start(fresh=False)
            except RuntimeError as e:
                server.stop()
                results[name] = ('FEJLET', 'server: ' + str(e), 0.0, None, req)
                print(f'  FEJLET   {name:28} server: {e}'); continue
            status, detail, secs, log = run_one(work, logdir, name, args, a.timeout)
            if 'kunfejl' in req and status == 'BESTÅET':
                detail = 'kun programfejl kontrolleres'
            results[name] = (status, detail, secs, log, req)
            print(f'  {status:8} {name:28} {secs:6.1f} s  {detail}', flush=True)
            if status != 'BESTÅET':
                print(tail(log), flush=True)
            if S in req and not server.running():
                print('           (programmet stoppede under testen – startes igen ved næste servertest)')
    except KeyboardInterrupt:
        interrupted = True
        print('\nAfbrudt – rydder op.', flush=True)
    finally:
        server.stop()

    not_run = [n for n, _, _ in plan if n not in results or results[n][0] == 'IKKE KØRT']
    failed = [(n, r) for n, r in results.items() if r[0] == 'FEJLET']
    passed = [(n, r) for n, r in results.items() if r[0] == 'BESTÅET']
    print()
    print(f'OVERSIGT: {len(passed)} bestået · {len(failed)} fejlet · {len(not_run)} ikke kørt (af {len(plan)})')
    for n, r in failed:
        print(f'  FEJLET: {n} – {r[1]}')
    for n in not_run:
        print(f'  IKKE KØRT: {n}' + (f' – {results[n][1]}' if n in results else ' – afbrudt'))

    if a.logs:
        dst = Path(a.logs); dst.mkdir(parents=True, exist_ok=True)
        for n, r in failed:
            if r[3] and r[3].exists():
                shutil.copy2(r[3], dst / r[3].name)
        if failed:
            for p in logdir.glob('server_*.log'):
                shutil.copy2(p, dst / p.name)
    if a.report:
        lines = [f'### Testkørsel – suite `{a.suite}`', '',
                 f'**{len(passed)} bestået · {len(failed)} fejlet · {len(not_run)} ikke kørt** '
                 f'(Python {sys.version.split()[0]}, {sys.platform})', '',
                 '| # | Test | Resultat | Tid | Bemærkning |', '|---|---|---|---|---|']
        for i, (n, _, _) in enumerate(plan, 1):
            r = results.get(n, ('IKKE KØRT', 'afbrudt', 0.0, None, ()))
            lines.append(f'| {i} | {n} | {r[0]} | {r[2]:.1f} s | {r[1]} |')
        Path(a.report).write_text('\n'.join(lines) + '\n', encoding='utf-8')

    if a.keep:
        print(f'Testmappen er bevaret: {work}')
    else:
        shutil.rmtree(work, ignore_errors=True)
        print('Midlertidig testmappe slettet.' if not work.exists() else f'ADVARSEL: kunne ikke slette {work}')
    if needs_server:
        print(f'Port {PORT} efter kørslen:', 'STADIG OPTAGET – undersøg!' if port_busy() else 'fri (runnerens program er stoppet)')
    return 1 if (failed or not_run or interrupted) else 0


if __name__ == '__main__':
    sys.exit(main())
