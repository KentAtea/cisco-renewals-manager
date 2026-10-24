"""Regression for testkørslen (#70, review af PR #72): sikker filudvælgelse og oprydning af procesgrupper.

Kør fra repo-roden: python tests/run_tests_tool_test.py   (uden server, kun opdigtede filer i en midlertidig mappe)
1. Kun versionsstyrede filer kopieres: en lokal, ikke-versionsstyret eksport (JSON/tekst), ignorerede filer og links
   (lokale og versionsstyrede, også til filer uden for repoet) kommer aldrig med i testmappen.
2. Procesgruppen ryddes op, også når hovedprocessen allerede er afsluttet, og et barn, der ignorerer SIGTERM, stoppes
   med SIGKILL. Kun runnerens egen gruppe rammes (en proces i en anden gruppe lever videre).
"""
import importlib.util, os, shutil, signal, subprocess, sys, tempfile, time
from pathlib import Path

HERE = Path(__file__).resolve().parent.parent
spec = importlib.util.spec_from_file_location('run_tests', HERE / 'tools' / 'run_tests.py')
rt = importlib.util.module_from_spec(spec)
spec.loader.exec_module(rt)

fails = 0


def check(ok, text):
    global fails
    print(('  OK   ' if ok else '  FEJL ') + text, flush=True)
    if not ok:
        fails += 1


def git(repo, *args):
    subprocess.run(['git', '-C', str(repo), *args], check=True, capture_output=True)


# ------------------------------------------------ 1. filudvælgelse ------------------------------------------------
print('1. Kun versionsstyrede filer kommer med i testmappen')
base = Path(tempfile.mkdtemp(prefix='crm-rt-test-'))
repo, outside = base / 'repo', base / 'udenfor'
repo.mkdir(); outside.mkdir()
(outside / 'hemmelig.txt').write_text('OPDIGTET HEMMELIGHED', encoding='utf-8')
(repo / 'app.py').write_text('print("TESTKUNDE ALFA A/S")\n', encoding='utf-8')
(repo / 'tests').mkdir(); (repo / 'tests' / 'a_test.py').write_text('pass\n', encoding='utf-8')
(repo / 'testdata').mkdir(); (repo / 'testdata' / 'synth.xlsx').write_bytes(b'PK-opdigtet')
(repo / '.gitignore').write_text('*.db\nignoreret/\n', encoding='utf-8')
link_ok = True
try:
    os.symlink(outside / 'hemmelig.txt', repo / 'versioneret_link.txt')     # versionsstyret link ud af repoet
except (OSError, NotImplementedError):
    link_ok = False
git(repo, 'init', '-q'); git(repo, 'config', 'user.email', 'test@example.com'); git(repo, 'config', 'user.name', 'Test')
git(repo, 'add', '-A'); git(repo, 'commit', '-q', '-m', 'opdigtet')
# Lokale filer EFTER commit – må aldrig komme med
(repo / 'customer-export.json').write_text('{"kunde": "TESTKUNDE BETA ApS"}', encoding='utf-8')
(repo / 'eksport.txt').write_text('opdigtet eksport', encoding='utf-8')
(repo / 'tests' / 'ny_lokal_test.py').write_text('pass\n', encoding='utf-8')
(repo / 'renewals.db').write_bytes(b'x')
(repo / 'ignoreret').mkdir(); (repo / 'ignoreret' / 'data.json').write_text('{}', encoding='utf-8')
if link_ok:
    os.symlink(outside / 'hemmelig.txt', repo / 'lokalt_link.txt')
    os.symlink(outside, repo / 'lokal_mappe_link')

old_repo = rt.REPO
rt.REPO = repo
try:
    files, rejected = rt.tracked_files()
    work, n = rt.make_workdir()
finally:
    rt.REPO = old_repo
copied = sorted(str(p.relative_to(work)).replace(os.sep, '/') for p in work.rglob('*') if p.is_file() or p.is_symlink())
check(copied == ['.gitignore', 'app.py', 'testdata/synth.xlsx', 'tests/a_test.py'],
      f'testmappen indeholder kun versionsstyrede, almindelige filer: {copied}')
for bad in ('customer-export.json', 'eksport.txt', 'tests/ny_lokal_test.py', 'renewals.db', 'ignoreret/data.json',
            'lokalt_link.txt', 'versioneret_link.txt'):
    check(bad not in copied, f'{bad} er ikke kopieret')
if link_ok:
    check(rejected == ['versioneret_link.txt'], f'det versionsstyrede link meldes som afvist: {rejected}')
    check(not any(p.is_symlink() for p in work.rglob('*')), 'ingen links i testmappen')
    check('OPDIGTET HEMMELIGHED' not in ''.join(p.read_text(errors='replace') for p in work.rglob('*') if p.is_file()),
          'indholdet uden for repoet er ikke kopieret')
else:
    print('  (links kan ikke oprettes her – linktrinnene er sprunget over)')
check(not rt._inside_repo('../udenfor/hemmelig.txt'), 'en sti med .. uden for repoet afvises')
shutil.rmtree(work, ignore_errors=True)
shutil.rmtree(base, ignore_errors=True)

# -------------------------------------------- 2. oprydning af procesgrupper --------------------------------------------
print('2. Procesgruppen ryddes op, også efter at hovedprocessen er afsluttet')


def alive(pid):
    try:
        os.kill(pid, 0)
    except (ProcessLookupError, PermissionError, OSError):
        return False
    stat = Path(f'/proc/{pid}/stat')
    if stat.exists():
        try:
            return stat.read_text().rsplit(')', 1)[1].split()[0] != 'Z'
        except (OSError, IndexError):
            return False
    r = subprocess.run(['ps', '-o', 'stat=', '-p', str(pid)], capture_output=True, text=True)
    return r.returncode == 0 and not r.stdout.strip().startswith('Z')


if os.name == 'nt':
    print('  (Windows: procesgrupper findes ikke – se kill_tree for den kendte begrænsning; trinnet springes over)')
else:
    # Hovedproces starter to børn i SAMME gruppe (ét normalt, ét der ignorerer SIGTERM) og ét i en ANDEN gruppe,
    # skriver deres pid og afslutter med det samme.
    parent_code = r'''
import subprocess, sys
kid = "import time\ntime.sleep(120)"
stubborn = "import signal, time\nsignal.signal(signal.SIGTERM, signal.SIG_IGN)\nprint('klar', flush=True)\ntime.sleep(120)"
a = subprocess.Popen([sys.executable, "-c", kid])
b = subprocess.Popen([sys.executable, "-c", stubborn], stdout=subprocess.PIPE)
b.stdout.readline()
c = subprocess.Popen([sys.executable, "-c", kid], start_new_session=True)
print(a.pid, b.pid, c.pid, flush=True)
'''
    proc = subprocess.Popen([sys.executable, '-c', parent_code], stdout=subprocess.PIPE, text=True,
                            **rt._popen_kwargs())
    pids = [int(x) for x in proc.stdout.readline().split()]
    proc.wait(10)
    a, b, other = pids
    check(proc.poll() is not None and alive(a) and alive(b), 'hovedprocessen er afsluttet, begge børn lever')
    t0 = time.time()
    rt.kill_tree(proc, grace=1)
    dt = time.time() - t0
    check(not alive(a), 'normalt barn er stoppet (SIGTERM)')
    check(not alive(b), 'barn, der ignorerer SIGTERM, er stoppet (SIGKILL efter fristen)')
    check(alive(other), 'proces i en anden procesgruppe er IKKE rørt')
    check(dt < 6, f'oprydningen tog {dt:.1f} sek.')
    try:
        os.kill(other, signal.SIGKILL)
    except OSError:
        pass

    # Hovedprocessen lever og har et barn: begge stoppes
    proc2 = subprocess.Popen([sys.executable, '-c', 'import subprocess,sys,time\n'
                              'k=subprocess.Popen([sys.executable,"-c","import time\\ntime.sleep(120)"])\n'
                              'print(k.pid,flush=True)\ntime.sleep(120)'],
                             stdout=subprocess.PIPE, text=True, **rt._popen_kwargs())
    kid = int(proc2.stdout.readline())
    rt.kill_tree(proc2, grace=1)
    check(proc2.poll() is not None and not alive(kid), 'levende hovedproces og barn er stoppet')
    rt.kill_tree(proc2, grace=1)   # kald igen: ingen fejl
    check(True, 'gentaget oprydning giver ingen fejl')

print()
print('ALLE OK' if not fails else f'{fails} FEJL')
sys.exit(1 if fails else 0)
