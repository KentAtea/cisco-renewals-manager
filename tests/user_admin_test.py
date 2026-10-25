"""v1.36.1 (#99) – gennemgang AFL-103-2: Opret bruger og åbne ansvar uden server.
P1: en NY bruger har ingen teams og ingen adgang – i den nye model OG i de gamle kolonner (tilbagevej) – også efter næste
    opstart (afstemning), via en ældre version (ny → gammel → ny) og når den nye model er sat på reserve (afstemning fejlet).
    Eksisterende brugeres adgang ændres ikke.
P2: åbne ansvar findes med samme Unicode-regel som overdragelsen (æ/ø/å i navn, initialer og aliaser, forskellig versalisering).
Kun opdigtede data. Kør fra repo-roden: python tests/user_admin_test.py"""
import os, sys, json, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import app, users

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
os.makedirs('tdb', exist_ok=True)
def fresh(name):
    db = os.path.abspath(f'tdb/{name}.db')
    for x in (db, db + '-wal', db + '-shm'):
        if os.path.exists(x): os.remove(x)
    app.DB = Path(db); app.init()
    with sqlite3.connect(db) as c:
        ids = {r[1]: r[0] for r in c.execute('SELECT id,display_name FROM employees')}
        users.set_access(c, '', ids['Anna'], ['renewal'], True)
        users.set_access(c, 'Anna', ids['Bo'], ['renewal'], False)
    return db, ids
def legacy(db, eid):
    with sqlite3.connect(db) as c:
        return c.execute('SELECT teams,perms,is_admin FROM employees WHERE id=?', (eid,)).fetchone()
def perms(db, name):
    with sqlite3.connect(db) as c:
        p = users.profile(c, name)
    return p and {k: v for k, v in p['perms'].items() if v}
def restart():   # som en ny opstart af programmet (samme kode som app.init: opsætning, flytning og afstemning)
    app.init()

print('1) [P1] Opret bruger → ingen adgang, også efter genstart:')
db, ids = fresh('user_admin_p1')
bo_before = perms(db, 'Bo')
eid = app.save_employee({'display_name': 'Hanne', 'initials': 'HAN', 'aliases': [], 'active': True})
check(legacy(db, eid) == ('[]', None, 0), f'Gamle kolonner: ingen teams, ingen flueben, ikke administrator ({legacy(db, eid)})')
check(perms(db, 'Hanne') == {}, 'Ny model: ingen adgang')
restart()
check(perms(db, 'Hanne') == {} and legacy(db, eid) == ('[]', None, 0), f'Efter genstart (afstemning): stadig ingen adgang ({perms(db, "Hanne")})')
with sqlite3.connect(db) as c:
    rec = users.reconcile(c)
check(not any(int(x.get('employee_id', x) if isinstance(x, dict) else x) == eid for x in rec.get('reconciled', [])), 'Afstemningen ser ingen ændring på den nye bruger')
check(perms(db, 'Bo') == bo_before, 'Eksisterende brugeres adgang er uændret')

print('2) [P1] Ny → gammel → ny version:')
with sqlite3.connect(db) as c:   # en ældre version læser kun de gamle kolonner
    old = users._legacy_profile(c, 'Hanne')
check(old is not None and not any((old.get('perms') or {}).values()), f'Ældre version (gamle kolonner): ingen adgang ({old and old.get("perms")})')
restart()
check(perms(db, 'Hanne') == {}, 'Tilbage i ny version: ingen adgang')

print('3) [P1] Oprettelse, mens den nye model er på reserve (afstemning fejlet):')
with sqlite3.connect(db) as c:
    users._put(c, users.RECONCILE_FAIL_KEY, 'test: afstemning fejlet (opdigtet)')
eid2 = app.save_employee({'display_name': 'Ida', 'initials': 'IDA', 'aliases': [], 'active': True})
with sqlite3.connect(db) as c:
    reg = c.execute('SELECT 1 FROM access_users WHERE employee_id=?', (eid2,)).fetchone()
check(reg is None and legacy(db, eid2) == ('[]', None, 0) and perms(db, 'Ida') == {}, 'Under reserve: ikke i den nye model, men heller ingen adgang i de gamle kolonner')
with sqlite3.connect(db) as c:
    c.execute('DELETE FROM app_settings WHERE key=?', (users.RECONCILE_FAIL_KEY,))
restart()
check(perms(db, 'Ida') == {} and perms(db, 'Hanne') == {}, 'Efter en vellykket opstart: stadig ingen adgang')

print('4) [P2] Åbne ansvar med æ/ø/å (samme regel som overdragelsen):')
eid3 = app.save_employee({'display_name': 'Testprofil Æble', 'initials': 'ØÅ', 'aliases': ['TEST ÆBLE', 'Åse Ørn'], 'active': True})
with sqlite3.connect(db) as c:
    for i, owner in enumerate(('test æble', 'TEST ÆBLE', 'testprofil æble', 'øå', 'ÅSE ØRN')):
        c.execute("INSERT INTO quotes(kind,name,draft,version,created,lines,owner,status) VALUES('renewal','TESTKUNDE ÆØÅ A/S',?,1,?,'[]',?,'Kladde')",
                  (f'KL-ÆØ{i}', datetime.datetime.now().isoformat(timespec='seconds'), owner))
    c.execute("INSERT INTO quotes(kind,name,draft,version,created,lines,owner,status) VALUES('renewal','TESTKUNDE ÆØÅ A/S','KL-ANDEN',1,?,'[]','Anden Æble','Kladde')",
              (datetime.datetime.now().isoformat(timespec='seconds'),))
r = app.employee_responsibilities(eid3)
q = next((x['count'] for x in r['items'] if x['label'].startswith('Tilbud')), 0)
check(q == 5, f'Alle fem tilbud findes (navn, initialer og aliaser i forskellig versalisering) – ikke et andet navn ({r["items"]})')
with sqlite3.connect(db) as c:
    try:
        c.execute("INSERT INTO sub_rows(sub_id,agent) VALUES('SUB-ÆØ1','åSE ørn')")
        has_subs = True
    except sqlite3.OperationalError:
        has_subs = False
if has_subs:
    r = app.employee_responsibilities(eid3)
    check(any(x['label'].startswith('Subscriptions') and x['count'] == 1 for x in r['items']), 'Subscription med alias i anden versalisering findes')

print('RESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
