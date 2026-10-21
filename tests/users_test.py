"""v1.25.0 (issue #6): teams og administrator. Kun opdigtede data. Kør fra repo-roden: python tests/users_test.py"""
import os, sys, json, sqlite3
sys.path.insert(0, os.path.abspath('.'))
import users

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
def raises(fn, exc):
    try:
        fn(); return ''
    except exc as e:
        return str(e)

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/users.db')
for x in (db, db + '-wal', db + '-shm'):
    if os.path.exists(x): os.remove(x)
c = sqlite3.connect(db, isolation_level=None)
c.execute('CREATE TABLE employees (id INTEGER PRIMARY KEY, display_name TEXT NOT NULL, initials TEXT DEFAULT "", aliases TEXT DEFAULT "[]", active INTEGER DEFAULT 1)')
for n, i in (('Anna', 'ANDA'), ('Bo', 'BOHE'), ('Carl', 'CAMO'), ('Dorthe', 'DOLU')):
    c.execute('INSERT INTO employees(display_name,initials) VALUES(?,?)', (n, i))

print('1) Migrering:')
users.setup(c); users.setup(c)
check(all(json.loads(r[0]) == ['renewal'] and r[1] == 0 for r in c.execute('SELECT teams,is_admin FROM employees')),
      'Eksisterende medarbejdere bliver Renewal-teamet og er ikke administratorer')
check(users.me(c, 'Anna')['admin_missing'] is True, 'Ny installation: der mangler en administrator')

print('2) Første administrator og teams:')
ids = {r[1]: r[0] for r in c.execute('SELECT id,display_name FROM employees')}
users.set_access(c, '', ids['Dorthe'], ['renewal', 'ea'], True); c.execute('COMMIT')
check(users.profile(c, 'DOLU')['is_admin'], 'Opstart: den første administrator kan sættes, når ingen findes')
check(raises(lambda: users.set_access(c, 'Anna', ids['Bo'], ['ea'], False), users.Forbidden) != '', 'Herefter må en almindelig profil ikke ændre teams')
c.execute('ROLLBACK') if c.in_transaction else None
users.set_access(c, 'Dorthe', ids['Bo'], ['ea'], False); c.execute('COMMIT')
users.set_access(c, 'Dorthe', ids['Carl'], ['renewal', 'ea'], False); c.execute('COMMIT')
check(users.profile(c, 'Bo')['teams'] == ['ea'] and users.profile(c, 'Carl')['teams'] == ['renewal', 'ea'], 'Administrator sætter teams: Bo = EA, Carl = begge')
check(users.profile(c, 'Carl')['is_admin'] is False, 'Begge teams giver ikke administratorret')

print('3) Den sidste administrator:')
msg = raises(lambda: users.set_access(c, 'Dorthe', ids['Dorthe'], ['renewal'], False), ValueError)
c.execute('ROLLBACK') if c.in_transaction else None
check('sidste aktive administrator' in msg, 'Den sidste aktive administrator kan ikke fjernes')
check('sidste aktive administrator' in raises(lambda: users.guard_deactivate(c, ids['Dorthe']), ValueError), '... og kan ikke deaktiveres')
users.set_access(c, 'Dorthe', ids['Anna'], ['renewal'], True); c.execute('COMMIT')
users.set_access(c, 'Anna', ids['Dorthe'], ['renewal', 'ea'], False); c.execute('COMMIT')
check(not users.profile(c, 'Dorthe')['is_admin'] and users.profile(c, 'Anna')['is_admin'], 'Med en stedfortræder kan den tidligere administrator fjernes')

print('4) Teamskifter husker seneste valg:')
check(users.profile(c, 'Carl')['team'] == 'renewal', 'Første gang: Renewal')
users.set_team(c, 'Carl', 'ea')
check(users.profile(c, 'Carl')['team'] == 'ea', 'Seneste valg (EA) huskes')
check('ikke i det team' in raises(lambda: users.set_team(c, 'Bo', 'renewal'), ValueError), 'En profil kan ikke skifte til et team, den ikke er i')

print('5) Rettighedskontrol:')
check(users.require_team(c, 'Bo', 'ea')['name'] == 'Bo', 'EA-profil må EA-handlinger')
check('Kun Renewal-teamet' in raises(lambda: users.require_team(c, 'Bo', 'renewal', 'rette status'), users.Forbidden), 'EA-profil må ikke Renewal-handlinger')
check(users.require_team(c, 'Anna', 'ea')['name'] == 'Anna', 'Administrator må alt')
check('Vælg en administratorprofil' in raises(lambda: users.require_admin(c, 'Carl'), users.Forbidden), 'Kun administrator må administrere')
check(raises(lambda: users.require_team(c, '', 'renewal'), users.Forbidden) != '', 'Uden valgt profil afvises handlingen')
c.execute("UPDATE employees SET active=0 WHERE display_name='Bo'")
check(users.profile(c, 'Bo') is None, 'En deaktiveret medarbejder kan ikke vælges som profil')
check(users.me(c, 'Anna')['simulation'] is True, 'Svaret markerer tydeligt, at profilen er en testsimulering')

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
