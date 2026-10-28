"""#158: Fornyelsesoverblikkets kolonnevalg pr. medarbejderprofil (users.get_cols/set_cols) og de nye kolonners
datakilder (renewal.line_extras: Startdato fra netop Ciscos linje, KAM = QS ved sikkert match, ellers PMC-arket).
Uden server, egen database i tdb/. Kun opdigtede data (Anna, Bo, Carl; TESTKUNDE ALFA A/S). Kør fra repo-roden:
python tests/cols_158_test.py"""
import sys, os, json, sqlite3
sys.path.insert(0, os.path.abspath('.'))
import users, renewal

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

os.makedirs('tdb', exist_ok=True)
DB = os.path.join('tdb', 'cols_158.db')
for x in (DB, DB + '-wal', DB + '-shm'):
    if os.path.exists(x): os.remove(x)
c = sqlite3.connect(DB)
c.execute('CREATE TABLE employees (id INTEGER PRIMARY KEY, display_name TEXT, initials TEXT, aliases TEXT, active INTEGER DEFAULT 1)')
c.executemany('INSERT INTO employees(id,display_name,initials,aliases) VALUES(?,?,?,?)',
              [(1, 'Anna', 'ANDA', '[]'), (2, 'Bo', 'BO', '[]'), (3, 'Carl', 'CA', '[]')])
users.setup(c)
c.commit()
ALLOWED = renewal.VIEW_COLS

print('1) Gem og hent pr. profil:')
r = users.get_cols(c, 'Anna', 'renewal')
check(r == {'profile': 'Anna', 'saved': False, 'cols': None}, f'Intet gemt: standarden gælder ({r})')
r = users.set_cols(c, 'Anna', 'renewal', ['sel', 'customer', 'owner', 'kam'], ALLOWED)
check(r['saved'] and r['cols'] == ['sel', 'customer', 'owner', 'kam'], f'Annas valg gemmes ({r})')
check(users.get_cols(c, 'ANDA', 'renewal')['cols'] == ['sel', 'customer', 'owner', 'kam'], 'Samme profil via initialer får samme valg')
check(users.get_cols(c, 'Bo', 'renewal') == {'profile': 'Bo', 'saved': False, 'cols': None}, 'Bo overtager ikke Annas valg')
users.set_cols(c, 'Bo', 'renewal', ['product'], ALLOWED)
check(users.get_cols(c, 'Anna', 'renewal')['cols'] == ['sel', 'customer', 'owner', 'kam'] and users.get_cols(c, 'Bo', 'renewal')['cols'] == ['product'],
      'To profiler har hver sit valg')

print('2) Kun kendte kolonner, ingen dubletter, tom liste er et gyldigt valg:')
r = users.set_cols(c, 'Anna', 'renewal', ['kam', 'kam', 'ukendt', 7, '<script>', 'start'], ALLOWED)
check(r['cols'] == ['kam', 'start'], f'Ukendte nøgler og dubletter fjernes ({r["cols"]})')
r = users.set_cols(c, 'Anna', 'renewal', [], ALLOWED)
check(r['saved'] and r['cols'] == [], 'Et tomt valg (alt fravalgt) gemmes og bevares – det er ikke det samme som standarden')
for bad in ('owner', None, {'a': 1}, ['x'] * 61):
    try:
        users.set_cols(c, 'Anna', 'renewal', bad, ALLOWED); check(False, f'Ugyldigt valg afvises ({bad!r:.30})')
    except ValueError:
        check(True, f'Ugyldigt valg afvises ({bad!r:.30})')
check(users.get_cols(c, 'Anna', 'renewal')['cols'] == [], 'Et afvist kald ændrer intet')

print('3) Gendan standard og uden profil:')
r = users.set_cols(c, 'Anna', 'renewal', None, ALLOWED, reset=True)
check(r == {'profile': 'Anna', 'saved': False, 'cols': None}, 'Gendan standard fjerner det gemte valg')
check(users.get_cols(c, 'Bo', 'renewal')['cols'] == ['product'], 'Gendan standard for Anna rører ikke Bo')
try:
    users.set_cols(c, '', 'renewal', ['kam'], ALLOWED); check(False, 'Uden profil kan intet gemmes')
except users.Forbidden:
    check(True, 'Uden profil kan intet gemmes (Forbidden)')
try:
    users.set_cols(c, 'Ukendt Person', 'renewal', ['kam'], ALLOWED); check(False, 'En ukendt profil kan intet gemme')
except users.Forbidden:
    check(True, 'En ukendt profil kan intet gemme')
check(users.get_cols(c, '', 'renewal') == {'profile': '', 'saved': False, 'cols': None}, 'Uden profil: standarden')
c.execute('UPDATE employees SET active=0 WHERE id=2')
check(users.get_cols(c, 'Bo', 'renewal')['profile'] == '', 'En deaktiveret profil får ikke sit valg')
c.execute('UPDATE employees SET active=1 WHERE id=2')
try:   # #161: Subscriptions ('subs') har nu sin egen visning; ukendte visninger afvises stadig
    users.get_cols(c, 'Anna', 'ukendt'); check(False, 'Kun kendte visninger kan gemmes')
except ValueError:
    check(True, 'Kun kendte visninger kan gemmes (ukendte visninger afvises)')
c.execute("INSERT OR REPLACE INTO user_prefs(employee_id,key,value) VALUES(3,'cols.renewal','{ikke json')")
check(users.get_cols(c, 'Carl', 'renewal') == {'profile': 'Carl', 'saved': False, 'cols': None}, 'En ødelagt værdi giver standarden (ingen fejl)')
check(c.execute("SELECT value FROM user_prefs WHERE employee_id=1 AND key='team'").fetchone() is None, 'Teamvalget (samme tabel) er uberørt')

print('4) Datakilder for Startdato og KAM (kun aflæsning):')
c.execute('CREATE TABLE ccwr_lines (line_key TEXT PRIMARY KEY, start_date_iso TEXT)')
c.executemany('INSERT INTO ccwr_lines VALUES(?,?)', [('L1', '2025-11-01'), ('L2', ''), ('L3', '01-11-2025')])
c.execute('CREATE TABLE qs_lines (id INTEGER PRIMARY KEY, kam TEXT)')
c.executemany('INSERT INTO qs_lines VALUES(?,?)', [(10, ' Carl '), (11, '')])
c.execute('CREATE TABLE pmc_rows (id INTEGER PRIMARY KEY, kam TEXT)')
c.executemany('INSERT INTO pmc_rows VALUES(?,?)', [(20, 'Bo'), (21, 'Anna')])
before = c.execute('SELECT * FROM ccwr_lines ORDER BY 1').fetchall()
rows = [{'line_key': 'L1', 'qs_id': 10, 'pmc_id': 20},     # QS vinder over PMC
        {'line_key': 'L2', 'qs_id': 11, 'pmc_id': 21},     # tom QS-celle -> PMC-arket
        {'line_key': 'L3', 'qs_id': None, 'pmc_id': None},  # ulæselig dato -> tom (ingen gæt)
        {'line_key': '', 'qs_id': None, 'pmc_id': 21, 'src': 'pmc'},   # Kun i PMC: ingen Cisco-linje
        {'line_key': 'MANGLER', 'start_iso': '2025-01-02'}]  # minor-linje med egen startdato
renewal.line_extras(c, rows)
check([r['start_iso'] for r in rows] == ['2025-11-01', '', '', '', '2025-01-02'], f'Startdato kun fra linjens egen Cisco-række ({[r["start_iso"] for r in rows]})')
check([r['kam'] for r in rows] == ['Carl', 'Anna', '', 'Anna', ''], f'KAM: QS ved sikkert match, ellers PMC-arket ({[r["kam"] for r in rows]})')
check(c.execute('SELECT * FROM ccwr_lines ORDER BY 1').fetchall() == before, 'Intet er skrevet')
check(renewal.line_extras(sqlite3.connect(':memory:'), [{'line_key': 'L1'}])[0] == {'line_key': 'L1', 'start_iso': '', 'kam': ''},
      'Uden tabeller (ny installation): tomme felter, ingen fejl')
c.close()

print('\nALLE OK' if not fails else f'\n{len(fails)} FEJL')
sys.exit(1 if fails else 0)
