"""Selve udskiftningen af programfiler ved en ZIP-opdatering (fejlrettelse 22-10-2026).

Kopieres af updater.stage_update() til en midlertidig mappe uden for programmappen og køres derfra, så app.py kan
udskiftes. Kan også importeres i tests.

Forløb – databasen (renewals.db, -wal, -shm) og mappen backups/ røres aldrig:
1. Forhåndskontrol: findes alle filer, der skal udskiftes, og kan de åbnes til skrivning? Ellers stoppes UDEN ændringer.
2. Sikkerhedskopi af præcis de filer, der udskiftes, til <programmappe>_backup_<tid>. Fejler det, stoppes UDEN ændringer.
3. Installation fil for fil. Mapper slettes aldrig (det var årsagen til "Adgang nægtet" på assets\\fonts, når OneDrive,
   antivirus eller Stifinder holdt mappen åben); filer overskrives i stedet.
4. Fejler installationen, lægges de gamle filer tilbage fra sikkerhedskopien. Gendannelsen stopper aldrig ved første
   fejl: den forsøger alle filer og skriver præcis, hvilke der ikke kunne gendannes.
Alle skrivninger forsøges igen et par gange (OneDrive/antivirus låser ofte kun et øjeblik), og en skrivebeskyttet fil
gøres skrivbar først. Resultatet skrives til update_status.json i programmappen (vises i programmet), og ved en
ufuldstændig gendannelse også til OPDATERING_FEJLEDE_LÆS_MIG.txt med en vejledning på dansk.
"""
import errno
import json
import os
import shutil
import stat
import subprocess
import sys
import time
import traceback
from pathlib import Path

PROTECTED = {'renewals.db', 'renewals.db-wal', 'renewals.db-shm'}
KEEP_DIRS = {'backups', '.venv'}   # .venv: Mac-brugerens lokale Python-miljø til PDF (v1.28.0) – aldrig en del af pakken
STATUS_FILE = 'update_status.json'
HELP_FILE = 'OPDATERING_FEJLEDE_LÆS_MIG.txt'
RETRY_DELAYS = (0.3, 0.7, 1.5, 3.0, 5.0)        # ca. 10 sekunder i alt
_LOCK_WINERRORS = {5, 32, 33}                    # adgang nægtet, fil i brug, del af fil låst
_LOCK_ERRNOS = {errno.EACCES, errno.EPERM, errno.EBUSY}


class StepError(Exception):
    def __init__(self, path, action, original):
        self.path, self.action, self.original = Path(path), action, original
        super().__init__(f'{action}: {path}: {original}')


def _is_lock(e):
    return isinstance(e, PermissionError) or getattr(e, 'winerror', None) in _LOCK_WINERRORS or getattr(e, 'errno', None) in _LOCK_ERRNOS


def _make_writable(p):
    try:
        if p.exists():
            os.chmod(p, os.stat(p).st_mode | stat.S_IWRITE)
    except OSError:
        pass


def _retry(fn, path, action):
    last = None
    for delay in (0,) + tuple(RETRY_DELAYS):
        if delay:
            time.sleep(delay)
        try:
            return fn()
        except OSError as e:
            if not _is_lock(e):
                raise StepError(path, action, e)
            last = e
            _make_writable(Path(path))
    raise StepError(path, action, last)


def _copy(src, dst):
    """Skriv én fil (opretter mapper efter behov). Forsøges igen ved midlertidig lås. copy2 bevarer filrettighederne, så en
    eksekverbar Mac-startfil forbliver eksekverbar; en .command-fil gøres eksekverbar under alle omstændigheder (v1.28.0)."""
    def go():
        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src, dst)
        if dst.suffix == '.command':
            _ensure_exec(dst)
    _retry(go, dst, 'skrive')


def _check_writable(dst):
    def go():
        with open(dst, 'r+b'):
            pass
    _retry(go, dst, 'åbne til skrivning')


def _remove(dst):
    _retry(lambda: os.remove(dst), dst, 'fjerne')


def _files(new_root):
    """Relative stier (Path) for alle programfiler i pakken – aldrig database eller backups."""
    out = []
    for p in sorted(new_root.rglob('*')):
        if not p.is_file():
            continue
        rel = p.relative_to(new_root)
        if rel.name == 'manifest.json' and len(rel.parts) == 1:
            continue
        if rel.name in PROTECTED or rel.parts[0] in KEEP_DIRS:
            continue
        out.append(rel)
    return out


def _platform():
    """'windows', 'mac' eller 'andet' (v1.28.0, #52) – teksterne til brugeren følger styresystemet."""
    if os.name == 'nt':
        return 'windows'
    return 'mac' if sys.platform == 'darwin' else 'andet'


# Brugerrettede tekster pr. styresystem (v1.28.0, #52 – review af PR #53)
TEXTS = {
    'windows': {'system': 'Windows', 'sync': 'OneDrive',
                'close': 'Luk programmet (det sorte vindue), og sæt OneDrive på pause (OneDrive-ikonet -> Indstillinger -> Sæt synkronisering på pause).',
                'replace': 'vælg "Erstat filerne i destinationen"', 'start': 'START_WINDOWS.bat', 'start_how': 'Start programmet igen med START_WINDOWS.bat.',
                'nl': '\r\n'},
    'mac': {'system': 'macOS', 'sync': 'iCloud Drive',
            'close': 'Luk programmet (luk Terminal-vinduet med programmet). Ligger programmappen i iCloud Drive, så vent, til synkroniseringen er færdig.',
            'replace': 'vælg "Erstat", når Finder spørger', 'start': 'START_MAC.command',
            'start_how': 'Start programmet igen ved at dobbeltklikke på START_MAC.command.', 'nl': '\n'},
    'andet': {'system': 'Styresystemet', 'sync': 'synkroniseringsprogrammer',
              'close': 'Luk programmet (luk vinduet, det kører i).', 'replace': 'erstat de eksisterende filer', 'start': 'python3 app.py',
              'start_how': 'Start programmet igen med python3 app.py i programmappen.', 'nl': '\n'},
}


def friendly(e, app):
    """Forståelig dansk forklaring af en fejl."""
    if isinstance(e, StepError):
        try:
            where = e.path.relative_to(app)
        except ValueError:
            where = e.path
        if _is_lock(e.original):
            t = TEXTS[_platform()]
            if _platform() == 'windows':     # uændret tekst på Windows
                return (f'Windows nægtede adgang til "{where}" (kunne ikke {e.action}). Det skyldes typisk, at OneDrive '
                        f'synkroniserer programmappen, at et antivirusprogram scanner den, eller at filen er åben i et andet '
                        f'program. Sæt OneDrive på pause, luk andre vinduer med programmappen, og prøv igen.')
            return (f'{t["system"]} nægtede adgang til "{where}" (kunne ikke {e.action}). Det skyldes typisk, at {t["sync"]} '
                    f'synkroniserer programmappen, eller at filen er åben i et andet program. Vent på synkroniseringen, luk andre '
                    f'vinduer med programmappen, og prøv igen.')
        return f'Filen "{where}" kunne ikke {e.action}: {e.original}'
    return f'Uventet fejl: {e}'


def _write_status(app, folder, status):
    text = json.dumps(status, ensure_ascii=False, indent=2)
    for target in (Path(app) / STATUS_FILE, Path(folder) / STATUS_FILE):
        try:
            _retry(lambda t=target: t.write_text(text, encoding='utf-8'), target, 'skrive')
        except Exception:
            pass
    try:   # bagudkompatibelt: den gamle resultatfil i den midlertidige mappe
        (Path(folder) / 'update_result.txt').write_text(status.get('message', ''), encoding='utf-8')
    except OSError:
        pass


BACKUP_NOTE = 'HVAD_ER_DENNE_MAPPE.txt'


def _write_backup_note(backup):
    text = ('Sikkerhedskopi af PROGRAMFILERNE fra før en opdatering af Cisco Renewals Manager.\r\n'
            'Mappen indeholder KUN programfiler – ingen database (renewals.db) og ingen mappe backups.\r\n'
            'Databasens sikkerhedskopier ligger i mappen backups inde i programmappen. Kopiér aldrig en database herfra\r\n'
            'eller fra en ældre sikkerhedskopi ind i programmappen – så forsvinder alt, der er registreret siden.\r\n')
    _retry(lambda: (backup / BACKUP_NOTE).write_text(text, encoding='utf-8'), backup / BACKUP_NOTE, 'skrive')


def _write_help(app, backup, failed, folder):
    """Nødvejledning, når gendannelsen ikke blev færdig. Teksten følger styresystemet (v1.28.0, #52): Windows uændret,
    Mac med Terminal-vindue, Finder og START_MAC.command."""
    t = TEXTS[_platform()]
    lines = [
        'OPDATERINGEN AF CISCO RENEWALS MANAGER FEJLEDE – OG GENDANNELSEN BLEV IKKE FÆRDIG',
        '',
        'Dine data er IKKE rørt: renewals.db og mappen backups er ikke ændret af opdateringen.',
        '',
        'Disse programfiler kunne ikke lægges tilbage:',
        *[f'  - {f}' for f in failed],
        '',
        'Sådan kommer du tilbage:',
        f'  1. {t["close"]}',
        f'  2. Åbn sikkerhedskopien af de gamle PROGRAMFILER: {backup}',
        '     Den indeholder kun programfiler – ingen database. (Filen HVAD_ER_DENNE_MAPPE.txt kopieres ikke.)',
        f'  3. Kopiér programfilerne derfra ind i programmappen: {app}  – {t["replace"]}.',
        f'  4. {t["start_how"]}',
        '',
        'VIGTIGT – databasen:',
        '  Kopiér ALDRIG renewals.db, renewals.db-wal, renewals.db-shm eller mappen backups ind i programmappen fra en',
        '  sikkerhedskopi (heller ikke fra ældre mapper med "_backup_" i navnet). Databasen i programmappen er den nyeste;',
        '  en ældre kopi ville slette alt, der er registreret siden. Databasens sikkerhedskopier ligger i mappen backups og',
        '  bruges kun, hvis selve databasen er beskadiget – spørg i så fald først.',
        '',
        f'Alternativt: pak den nye ZIP ud i en ny mappe (gerne uden for {t["sync"]}). Luk programmet, og kopiér derefter',
        'renewals.db (og -wal/-shm, hvis de findes) samt mappen backups fra DEN NUVÆRENDE PROGRAMMAPPE – ikke fra en',
        f'sikkerhedskopi – ind i den nye mappe. Start {t["start"]} dér.',
        '',
        f'Den nye versions filer ligger også udpakket her (midlertidigt): {Path(folder) / "new"}',
    ]
    try:
        (Path(app) / HELP_FILE).write_text(t['nl'].join(lines) + t['nl'], encoding='utf-8', newline='')
    except OSError:
        pass


def run(folder, app, version_to='', version_from='', start=None, now=None):
    """Udfør opdateringen. Returnerer status (dict) og skriver den til update_status.json.
    state: ok | stopped (intet ændret) | rolled_back (gamle filer lagt tilbage) | rollback_incomplete."""
    folder, app = Path(folder), Path(app)
    stamp = now or time.strftime('%Y%m%d_%H%M%S')
    backup = app.parent / (app.name + '_backup_' + stamp)
    new_root = folder / 'new'
    status = {'time': time.strftime('%Y-%m-%d %H:%M:%S'), 'from': version_from, 'to': version_to, 'backup': str(backup),
              'state': '', 'message': '', 'detail': '', 'failed_files': []}
    files = _files(new_root)
    existed = [rel for rel in files if (app / rel).exists()]
    installed = []
    try:
        # 1) forhåndskontrol – intet er ændret endnu
        try:
            for rel in existed:
                _check_writable(app / rel)
        except StepError as e:
            status.update(state='stopped', message='Opdateringen blev stoppet, før noget blev ændret. ' + friendly(e, app),
                          detail=str(e))
            return _finish(app, folder, status, start)
        # 2) sikkerhedskopi af de filer, der udskiftes – intet er ændret endnu
        try:
            backup.mkdir(exist_ok=False)
            for rel in existed:
                _copy(app / rel, backup / rel)
            # Kun programfiler (2. gennemgang af PR #49): databasen kopieres ALDRIG hertil, så en gendannelse af
            # programfiler aldrig kan lægge en ældre database tilbage. Databasens sikkerhedskopi laver programmet selv i
            # mappen backups/ før opdateringen.
            _write_backup_note(backup)
        except (StepError, OSError) as e:
            status.update(state='stopped', message='Opdateringen blev stoppet, før noget blev ændret: sikkerhedskopien af de gamle '
                          'programfiler kunne ikke laves. ' + friendly(e, app), detail=str(e))
            return _finish(app, folder, status, start)
        # 3) installation fil for fil – mapper slettes aldrig
        try:
            for rel in files:
                installed.append(rel)
                _copy(new_root / rel, app / rel)
        except (StepError, OSError) as e:
            rb_failed = _rollback(app, backup, installed, set(existed))
            if rb_failed:
                status.update(state='rollback_incomplete', failed_files=[str(f) for f in rb_failed], detail=str(e),
                              message=('Opdateringen fejlede, og de gamle programfiler kunne ikke alle lægges tilbage. Dine data er '
                                       'ikke rørt. Følg vejledningen i ' + HELP_FILE + ' i programmappen. Årsag: ' + friendly(e, app)))
                _write_help(app, backup, status['failed_files'], folder)
            else:
                status.update(state='rolled_back', detail=str(e),
                              message='Opdateringen fejlede, og den tidligere version er lagt tilbage. Dine data er ikke rørt. ' + friendly(e, app))
            return _finish(app, folder, status, start)
        status.update(state='ok', message=f'Opdateret til v{version_to}. Sikkerhedskopi af de gamle programfiler: {backup}')
        try:
            (app / HELP_FILE).unlink()
        except OSError:
            pass
        return _finish(app, folder, status, start)
    except Exception as e:   # sidste sikkerhedsnet – må aldrig efterlade uden besked
        status.update(state='stopped', message='Uventet fejl under opdateringen. ' + friendly(e, app), detail=traceback.format_exc())
        if installed:
            failed = _rollback(app, backup, installed, set(existed))
            status['failed_files'] = [str(f) for f in failed]
            status['state'] = 'rollback_incomplete' if failed else 'rolled_back'
            if failed:
                _write_help(app, backup, status['failed_files'], folder)
        return _finish(app, folder, status, start)


def _rollback(app, backup, installed, existed):
    """Læg de gamle filer tilbage. Stopper aldrig ved første fejl. Returnerer de filer, der ikke kunne gendannes."""
    failed = []
    for rel in reversed(installed):
        try:
            if rel in existed:
                _copy(backup / rel, app / rel)
            elif (app / rel).exists():
                _remove(app / rel)         # en ny fil, der ikke fandtes før
        except Exception:
            failed.append(rel)
    return [f for f in reversed(failed)]


def _finish(app, folder, status, start):
    _write_status(app, folder, status)
    if start is None:
        start = _start_app
    if start:
        try:
            start(app)
        except Exception:
            pass
    return status


def _start_app(app):
    """Start programmet igen efter opdateringen. Windows: uændret. Mac (v1.28.0, #52): via START_MAC.command i et nyt
    Terminal-vindue, så brugeren kan se og lukke programmet som normalt. Andre (fx Linux i tests): i egen session."""
    app = Path(app)
    if os.name == 'nt':
        subprocess.Popen([sys.executable, str(app / 'app.py')], cwd=str(app),
                         creationflags=getattr(subprocess, 'CREATE_NEW_PROCESS_GROUP', 0))
        return
    launcher = app / 'START_MAC.command'
    if sys.platform == 'darwin' and launcher.exists():
        _ensure_exec(launcher)
        subprocess.Popen(['open', str(launcher)], cwd=str(app), start_new_session=True)
        return
    subprocess.Popen([sys.executable, str(app / 'app.py')], cwd=str(app), start_new_session=True)


def _ensure_exec(p):
    """Mac/Linux: en startfil (.command) skal være eksekverbar – også efter at være skrevet af opdateringen."""
    try:
        if os.name != 'nt' and p.exists() and not os.access(p, os.X_OK):
            p.chmod(p.stat().st_mode | 0o755)
    except OSError:
        pass


if __name__ == '__main__':
    # run_update.py <programmappe> [ny version] [nuværende version]
    time.sleep(2)   # giv den gamle server tid til at lukke
    run(Path(__file__).parent, sys.argv[1], *(sys.argv[2:4]))
