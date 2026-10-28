"""#167: Min menu – profilens egne skjulte menupunkter (users.get_menu/set_menu, /api/me svarer med menu_hidden).
Kun kendte punkter gemmes, hver profil har sit eget valg, Gendan standard fjerner valget, uden profil gemmes intet, og
valget ændrer aldrig adgang (users.effective/can er uændrede, også for administrator). Kontrollerer også, at nøglerne er
de samme som venstremenuens punkter i index.html, og at Indstillinger ikke kan skjules.
Uden server, egen database i tdb/. Kun opdigtede data (Anna, Bo). Kør fra repo-roden: python tests/menu_167_test.py"""
import sys, os, re, sqlite3
sys.path.insert(0, os.path.abspath('.'))
import users

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

os.makedirs('tdb', exist_ok=True)
DB = os.path.join('tdb', 'menu_167.db')
for x in (DB, DB + '-wal', DB + '-shm'):
    if os.path.exists(x): os.remove(x)
c = sqlite3.connect(DB)
c.execute('CREATE TABLE employees (id INTEGER PRIMARY KEY, display_name TEXT, initials TEXT, aliases TEXT, active INTEGER DEFAULT 1)')
c.executemany('INSERT INTO employees(id,display_name,initials,aliases) VALUES(?,?,?,?)', [(1, 'Anna', 'ANDA', '[]'), (2, 'Bo', 'BO', '[]')])
users.setup(c)
c.commit()

print('1) Gem og hent pr. profil:')
check(users.get_menu(c, 'Anna') == {'profile': 'Anna', 'hidden': []}, 'Intet gemt: standardmenuen (intet skjult)')
EA = ['eaaPanel', 'createPanel@ea', 'servicePanel@ea', 'managePanel@ea']
r = users.set_menu(c, 'Anna', EA + ['ukendt', 'settingsPanel', 'eaaPanel', 7])
check(r['hidden'] == EA, f'Annas valg gemmes; ukendte punkter, Indstillinger og dubletter fjernes ({r["hidden"]})')
check(users.get_menu(c, 'ANDA')['hidden'] == EA, 'Samme profil via initialer får samme valg')
check(users.get_menu(c, 'Bo')['hidden'] == [], 'Bo overtager ikke Annas valg')
users.set_menu(c, 'Bo', ['pmcPanel'])
check(users.get_menu(c, 'Anna')['hidden'] == EA and users.get_menu(c, 'Bo')['hidden'] == ['pmcPanel'], 'To profiler har hver sit valg')
check(users.me(c, 'Anna')['menu_hidden'] == EA and users.me(c, '')['menu_hidden'] == [], '/api/me (users.me) svarer med profilens skjulte punkter; uden profil intet')

print('2) Ugyldige kald, uden profil og Gendan standard:')
for bad in ('pmcPanel', None, {'a': 1}, ['x'] * 61):
    try:
        users.set_menu(c, 'Anna', bad); check(False, f'Ugyldigt valg afvises ({bad!r:.30})')
    except ValueError:
        check(True, f'Ugyldigt valg afvises ({bad!r:.30})')
check(users.get_menu(c, 'Anna')['hidden'] == EA, 'Et afvist kald ændrer intet')
for who in ('', 'Ukendt Person'):
    try:
        users.set_menu(c, who, ['pmcPanel']); check(False, f'Uden gyldig profil kan intet gemmes ({who!r})')
    except users.Forbidden:
        check(True, f'Uden gyldig profil kan intet gemmes ({who!r})')
r = users.set_menu(c, 'Anna', None, reset=True)
check(r['hidden'] == [] and users.get_menu(c, 'Bo')['hidden'] == ['pmcPanel'], 'Gendan standard fjerner kun Annas valg')
users.set_cols(c, 'Anna', 'pmc', ['kam'], ('sel', 'customer', 'kam'))
users.set_menu(c, 'Anna', ['pmcPanel']); users.set_menu(c, 'Anna', None, reset=True)
check(users.get_cols(c, 'Anna', 'pmc')['cols'] == ['kam'], 'Gendan standard for menuen rører ikke kolonnevalget (#165)')

print('3) Menuvalget ændrer aldrig adgang:')
before = {n: users.profile(c, n) for n in ('Anna', 'Bo')}
users.set_menu(c, 'Anna', list(users.MENU_KEYS)); users.set_menu(c, 'Bo', list(users.MENU_KEYS))
after = {n: users.profile(c, n) for n in ('Anna', 'Bo')}
check(before == after, 'Profil, teams, administratorstatus og rettigheder er uændrede, når alt er skjult')
users.set_menu(c, 'Anna', None, reset=True); users.set_menu(c, 'Bo', None, reset=True)
c.commit()

print('4) Nøglerne = venstremenuens punkter i index.html:')
H = open('index.html', encoding='utf-8').read()
nav = re.search(r'<nav class="sidebar".*?</nav>', H, re.S).group(0)
keys = []
for m in re.finditer(r'<a href="(#\w+)"([^>]*)>', nav):
    q = re.search(r'data-qkind="(\w+)"', m.group(2))
    keys.append(m.group(1)[1:] + ('@' + q.group(1) if q else ''))
check([k for k in keys if k != 'settingsPanel'] == list(users.MENU_KEYS), f'Ét gemt punkt pr. menupunkt i samme rækkefølge ({len(users.MENU_KEYS)})')
check('settingsPanel' in keys and 'settingsPanel' not in users.MENU_KEYS, 'Indstillinger findes i menuen, men kan ikke skjules')
check("const mmKey=a=>a.getAttribute('href').slice(1)+(a.dataset.qkind?'@'+a.dataset.qkind:'')" in H, 'Brugerfladen danner nøglerne på samme måde')
check('localStorage.setItem(\'crm_menu' not in H, 'Menuvalget gemmes ikke i browseren')

c.close()
print()
if fails: print(f'{len(fails)} FEJL'); sys.exit(1)
print('Alle kontroller bestået.')
