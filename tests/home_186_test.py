"""#186: Min side – personligt layout (users.get_layout/set_layout/note_new_cards).
Rækkefølge og skjulte kort gemmes pr. profil og side (Min uge / EA – Min side), kun kendte kort med adgang tages fra
browseren, kort uden adgang hverken vises eller tæller (men beholder deres gemte plads), nye kort kommer nederst og
synligt med "Nyt" (besked én gang, mærket i 14 dage), Gendan standard fjerner valget, og layoutet ændrer aldrig adgang.
Kontrollerer også, at kortnøglerne findes som data-hcard i index.html, og at /api/me/layout er spærret under "Se som …".
Uden server, egen database i tdb/. Kun opdigtede data (Anna, Bo, Carl). Kør fra repo-roden: python tests/home_186_test.py"""
import sys, os, re, sqlite3, datetime
sys.path.insert(0, os.path.abspath('.'))
import users

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

os.makedirs('tdb', exist_ok=True)
DB = os.path.join('tdb', 'home_186.db')
for x in (DB, DB + '-wal', DB + '-shm'):
    if os.path.exists(x): os.remove(x)
c = sqlite3.connect(DB)
c.execute('CREATE TABLE employees (id INTEGER PRIMARY KEY, display_name TEXT, initials TEXT, aliases TEXT, active INTEGER DEFAULT 1)')
c.executemany('INSERT INTO employees(id,display_name,initials,aliases) VALUES(?,?,?,?)',
              [(1, 'Anna', 'ANDA', '[]'), (2, 'Bo', 'BO', '[]'), (3, 'Carl', 'CA', '[]')])
users.setup(c)
c.commit()
# #222 del 4: tre nye kort (progress, missing, topcust). Mekanikken testes her med de oprindelige 8 kort; de nye kort (standardplads,
# adgang og "Nyt" hos brugere med eget layout) testes i tests/home_222_del4_test.py
NEW222 = ('progress', 'missing', 'topcust')
ALL_HOME = users.LAYOUT_CARDS['home']
users.LAYOUT_CARDS['home'] = tuple(x for x in ALL_HOME if x[0] not in NEW222)
# #227: kortet Snart fredag (skjult som standard, uden "Nyt") testes i tests/home_227_test.py – mekanikken her uden det
NEW227 = ('friday', 'ea_friday')
users.LAYOUT_CARDS['home'] = tuple(x for x in users.LAYOUT_CARDS['home'] if x[0] not in NEW227)
users.LAYOUT_CARDS['ea'] = tuple(x for x in users.LAYOUT_CARDS['ea'] if x[0] not in NEW227)
# #244: kortet Uden serviceansvarlig testes i tests/noowner_244_test.py – mekanikken her uden det
# #329: kortet Cisco-prisstigning testes i tests/prisstigning_329_test.py – mekanikken her uden det
users.LAYOUT_CARDS['home'] = tuple(x for x in users.LAYOUT_CARDS['home'] if x[0] not in ('noowner', 'pricerise'))
HOME = [k for k, *_x in users.LAYOUT_CARDS['home']]
EA = [k for k, *_x in users.LAYOUT_CARDS['ea']]

print('1) Standard, gem og hent pr. profil og side:')
L = users.get_layout(c, 'Anna', 'home')
check(L['order'] == HOME and L['hidden'] == [] and not L['saved'] and L['new'] == [] and L['default'] == HOME,
      f'Intet gemt: standardrækkefølgen, intet skjult, intet "Nyt" ({L["order"]})')
check(HOME == ['tasks', 'period', 'act_r', 'act_s', 'quotes', 'forecast', 'targets', 'fun'], 'Min uge: kort 1–8 i specens rækkefølge')
check(EA == ['ea_quotes', 'ea_finder', 'ea_joke'] and [f['key'] for f in L['fixed']] == ['postman'] and users.get_layout(c, 'Anna', 'ea')['fixed'] == [],
      'EA – Min side: tre kort; Ugens postmand har fast plads kun på Min uge')
W = {k: w for k, _l, w, _f in users.LAYOUT_CARDS['home']} | {k: w for k, _l, w, _f in users.LAYOUT_CARDS['ea']}
check([k for k, w in W.items() if w == 'half'] == ['act_r', 'act_s', 'forecast', 'targets', 'ea_quotes', 'ea_finder'], 'Halve kort som specens afsnit 2')
mine = ['fun', 'tasks', 'act_s', 'act_r', 'period', 'quotes', 'forecast', 'targets']
r = users.set_layout(c, 'Anna', 'home', mine + ['ukendt', 7, 'fun', 'postman'], ['targets', 'postman', 'ukendt', 'ea_joke'])
check(r['order'] == mine and r['hidden'] == ['targets', 'postman'] and r['saved'],
      f'Annas layout gemmes; ukendte kort, dubletter og kort fra en anden side fjernes ({r["order"]}, {r["hidden"]})')
check(users.get_layout(c, 'ANDA', 'home')['order'] == mine, 'Samme profil via initialer får samme layout')
check(users.get_layout(c, 'Bo', 'home')['order'] == HOME and not users.get_layout(c, 'Bo', 'home')['saved'], 'Bo overtager ikke Annas layout')
check(users.get_layout(c, 'Anna', 'ea')['order'] == EA and not users.get_layout(c, 'Anna', 'ea')['saved'], 'Min uge og EA – Min side har hvert sit layout')
r = users.set_layout(c, 'Anna', 'ea', ['ea_joke', 'ea_quotes'], ['ea_finder'])
check(r['order'] == ['ea_joke', 'ea_quotes', 'ea_finder'] and r['hidden'] == ['ea_finder'], 'Et kort, browseren ikke sendte, står nederst (EA)')
check(users.get_layout(c, 'Anna', 'home')['order'] == mine, 'EA-layoutet rører ikke Min uge')
r = users.set_layout(c, 'Bo', 'home', ['quotes', 'tasks'], [])
check(r['order'][:2] == ['quotes', 'tasks'] and r['order'][2:] == [k for k in HOME if k not in ('quotes', 'tasks')], 'Manglende kort lægges nederst i standardrækkefølge')

print('2) Ugyldige kald, uden profil og Gendan standard:')
for bad in (('tasks', []), (None, []), (['tasks'], None), ({'a': 1}, []), (['tasks'] * 51, [])):
    try:
        users.set_layout(c, 'Anna', 'home', *bad); check(False, f'Ugyldigt layout afvises ({bad!r:.40})')
    except ValueError:
        check(True, f'Ugyldigt layout afvises ({bad!r:.40})')
for page in ('', 'renewal', None):
    try:
        users.get_layout(c, 'Anna', page); check(False, f'Ukendt side afvises ({page!r})')
    except ValueError:
        check(True, f'Ukendt side afvises ({page!r})')
check(users.get_layout(c, 'Anna', 'home')['order'] == mine, 'Et afvist kald ændrer intet')
for who in ('', 'Ukendt Person'):
    try:
        users.set_layout(c, who, 'home', HOME, []); check(False, f'Uden gyldig profil kan intet gemmes ({who!r})')
    except users.Forbidden:
        check(True, f'Uden gyldig profil kan intet gemmes ({who!r})')
check(users.get_layout(c, '', 'home')['order'] == HOME, 'Uden profil: standardlayoutet')
users.set_cols(c, 'Anna', 'pmc', ['kam'], ('sel', 'customer', 'kam')); users.set_menu(c, 'Anna', ['pmcPanel'])
r = users.set_layout(c, 'Anna', 'home', HOME, [])
check(not r['saved'] and r['order'] == HOME, 'Gendan standard + Færdig (= standard) fjerner det gemte valg')
check(users.get_cols(c, 'Anna', 'pmc')['cols'] == ['kam'] and users.get_menu(c, 'Anna')['hidden'] == ['pmcPanel'],
      'Layoutet rører hverken kolonnevalg (#165) eller Min menu (#167)')
check(users.get_layout(c, 'Anna', 'ea')['saved'], 'Gendan standard på Min uge rører ikke EA-layoutet')
users.set_layout(c, 'Anna', 'home', mine, ['targets'])
r = users.set_layout(c, 'Anna', 'home', None, None, reset=True)
check(not r['saved'] and r['order'] == HOME, 'reset fjerner det gemte valg')
check(users.get_layout(c, 'Bo', 'home')['saved'], 'Gendan standard fjerner kun Annas valg')

print('3) Kort uden adgang og adgang ændres aldrig:')
ids = {r[1]: r[0] for r in c.execute('SELECT id, display_name FROM employees')}
users.set_access(c, '', ids['Anna'], ['renewal'], True)        # Anna administrator (rettighederne slås til)
users.set_access(c, 'Anna', ids['Carl'], ['renewal'], False, perms={'home': 'view', 'renewal': 'edit'})   # Carl: ikke Subscriptions/tilbud
c.commit()
check(users.can(c, 'Carl', 'renewal') and not users.can(c, 'Carl', 'subs'), 'Opsætning: Carl har Fornyelser, ikke Subscriptions')
L = users.get_layout(c, 'Carl', 'home')
carl = [k for k in HOME if k not in ('act_s', 'quotes')]
check(L['order'] == carl and 'act_s' not in [x['key'] for x in L['cards']], f'Kort uden adgang findes ikke i svaret og tæller ikke med ({L["order"]})')
L = users.get_layout(c, 'Carl', 'ea')
check(L['order'] == ['ea_joke'], 'EA – Min side uden EA-rettigheder: kun Dagens joke')
# Gemt layout fra før adgangen blev fjernet: act_s stod på plads 2 og var skjult
c.execute("INSERT INTO user_prefs(employee_id,key,value) VALUES(?,?,?)",
          (ids['Carl'], 'layout.home', '{"order":["fun","act_s","tasks","period","act_r","quotes","forecast","targets"],"hidden":["act_s"],"new_since":{}}'))
L = users.get_layout(c, 'Carl', 'home')
check(L['order'] == ['fun', 'tasks', 'period', 'act_r', 'forecast', 'targets'] and L['hidden'] == [] and L['new'] == [],
      'Mistet adgang: kortet forsvinder fra rækkefølge og skjulte kort')
users.set_layout(c, 'Carl', 'home', ['tasks', 'fun', 'act_r', 'period', 'forecast', 'targets', 'act_s'], ['forecast', 'act_s'])
raw = c.execute("SELECT value FROM user_prefs WHERE employee_id=? AND key='layout.home'", (ids['Carl'],)).fetchone()[0]
check('"act_s"' in raw and '"quotes"' in raw, 'Kort uden adgang beholder deres gemte plads (browseren kan ikke fjerne dem)')
users.set_access(c, 'Anna', ids['Carl'], ['renewal'], False, perms={'home': 'view', 'renewal': 'edit', 'subs': 'view', 'quotes_renewal': 'view'})
c.commit()
L = users.get_layout(c, 'Carl', 'home')
check(L['order'] == ['tasks', 'fun', 'act_s', 'act_r', 'quotes', 'period', 'forecast', 'targets'] and sorted(L['hidden']) == ['act_s', 'forecast'] and L['new'] == [],
      f'Adgang igen: kortet kommer tilbage på sin gemte plads, også skjult ({L["order"]}, {L["hidden"]})')
# Review AFL-197-2 (P2): personlig plads for et kort uden adgang må ikke gå tabt, når de synlige kort står som standard
FULL = {'home': 'view', 'renewal': 'edit', 'subs': 'view', 'quotes_renewal': 'view'}
NOSUBS = {'home': 'view', 'renewal': 'edit', 'quotes_renewal': 'view'}
users.set_access(c, 'Anna', ids['Carl'], ['renewal'], False, perms=FULL); c.commit()
mine_c = ['act_s'] + [k for k in HOME if k != 'act_s']
users.set_layout(c, 'Carl', 'home', mine_c, [])
check(users.get_layout(c, 'Carl', 'home')['order'] == mine_c, 'P2-forløb: Subscriptions-kortet gemt øverst')
users.set_access(c, 'Anna', ids['Carl'], ['renewal'], False, perms=NOSUBS); c.commit()
vis_c = [k for k in HOME if k != 'act_s']
L = users.get_layout(c, 'Carl', 'home')
check(L['order'] == vis_c and L['saved'], 'Adgang mistet: de synlige kort står i standardrækkefølge')
L = users.set_layout(c, 'Carl', 'home', L['order'], [])   # Tilpas siden → Færdig uden ændringer
raw = c.execute("SELECT value FROM user_prefs WHERE employee_id=? AND key='layout.home'", (ids['Carl'],)).fetchone()
check(L['saved'] and raw and raw[0].startswith('{"order": ["act_s"'), f'Færdig sletter ikke layoutet, når et kort uden adgang har en personlig plads ({raw})')
users.set_layout(c, 'Carl', 'home', list(reversed(vis_c)), ['fun'])
users.set_layout(c, 'Carl', 'home', vis_c, [])
check(users.get_layout(c, 'Carl', 'home')['saved'], 'Også efter flere gemninger uden adgang')
users.set_access(c, 'Anna', ids['Carl'], ['renewal'], False, perms=FULL); c.commit()
L = users.get_layout(c, 'Carl', 'home')
check(L['order'] == mine_c and L['hidden'] == [] and L['new'] == [], f'Adgang igen: Subscriptions-kortet står på sin gemte plads øverst ({L["order"]})')
users.set_layout(c, 'Carl', 'home', HOME, [])
check(not users.get_layout(c, 'Carl', 'home')['saved'], 'Står alt (også med adgang) som standard, fjernes det gemte valg stadig')
users.set_layout(c, 'Carl', 'home', HOME, ['act_r'])
users.set_access(c, 'Anna', ids['Carl'], ['renewal'], False, perms=NOSUBS); c.commit()
users.set_layout(c, 'Carl', 'home', vis_c, [])
check(not users.get_layout(c, 'Carl', 'home')['saved'], 'Kort uden adgang på standardpladsen: et layout = standard fjernes som før')
users.set_access(c, 'Anna', ids['Carl'], ['renewal'], False, perms=FULL); c.commit()   # tilbage til Carls layout fra før (bruges i 4)
users.set_layout(c, 'Carl', 'home', ['tasks', 'fun', 'act_s', 'act_r', 'quotes', 'period', 'forecast', 'targets'], ['act_s', 'forecast'])
before = {n: users.profile(c, n) for n in ('Anna', 'Bo', 'Carl')}
users.set_layout(c, 'Anna', 'home', list(reversed(HOME)), HOME + ['postman'])
users.set_layout(c, 'Bo', 'ea', EA, EA)
after = {n: users.profile(c, n) for n in ('Anna', 'Bo', 'Carl')}
check(before == after, 'Profil, teams, administratorstatus og rettigheder er uændrede, når alle kort er skjult')
L = users.get_layout(c, 'Anna', 'home')
check(L['hidden'] == HOME + ['postman'] and L['order'] == list(reversed(HOME)), 'Alle kort kan skjules (tom tilstand i brugerfladen)')

print('4) Nye kort hos en bruger med eget layout:')
users.set_layout(c, 'Bo', 'home', ['quotes', 'tasks', 'period', 'act_r', 'act_s', 'forecast', 'targets', 'fun'], ['fun'])
# Et nyt kort = et kort, der ikke står i den gemte rækkefølge. Simuleres ved at tilføje et kort til kataloget.
orig = users.LAYOUT_CARDS['home']
users.LAYOUT_CARDS['home'] = orig[:2] + (('nyt_maal', 'Nyt målepunkt', 'half', ()),) + orig[2:]
try:
    D0 = datetime.date(2026, 11, 2)
    L = users.get_layout(c, 'Bo', 'home', today=D0)
    check(L['order'][-1] == 'nyt_maal' and 'nyt_maal' not in L['hidden'] and L['new'] == ['nyt_maal'] and L['notice'] == ['nyt_maal'],
          'Med eget layout: nyt kort nederst og synligt, med "Nyt" og besked')
    check(L['order'][:-1] == ['quotes', 'tasks', 'period', 'act_r', 'act_s', 'forecast', 'targets', 'fun'] and L['hidden'] == ['fun'],
          'Brugerens egen rækkefølge og skjulte kort er uændrede')
    L = users.get_layout(c, 'Carl', 'home', today=D0)
    check(L['order'] == ['tasks', 'fun', 'act_s', 'act_r', 'quotes', 'period', 'forecast', 'targets', 'nyt_maal'], 'Også hos Carl nederst')
    L = users.get_layout(c, 'Anna', 'ea', today=D0)
    check(L['new'] == [], 'EA – Min side påvirkes ikke af et nyt kort på Min uge')
    users.set_layout(c, 'Anna', 'home', None, None, reset=True)
    L = users.get_layout(c, 'Anna', 'home', today=D0)
    check(L['order'].index('nyt_maal') == 2 and L['new'] == [] and L['notice'] == [], 'Uden eget layout: nyt kort på sin standardplads uden "Nyt"')
    L = users.note_new_cards(c, 'Bo', 'home', today=D0)
    check(L['new'] == ['nyt_maal'] and L['notice'] == [], 'Beskeden vises én gang; mærket "Nyt" bliver')
    check(users.get_layout(c, 'Bo', 'home', today=D0 + datetime.timedelta(days=13))['new'] == ['nyt_maal'], 'Mærket står stadig efter 13 dage')
    L = users.get_layout(c, 'Bo', 'home', today=D0 + datetime.timedelta(days=14))
    check(L['new'] == [] and L['order'][-1] == 'nyt_maal', 'Efter 14 dage forsvinder mærket; kortet bliver nederst')
    order = users.get_layout(c, 'Bo', 'home', today=D0)['order']
    L = users.set_layout(c, 'Bo', 'home', order, ['fun'])
    check(L['new'] == [] and L['notice'] == [] and L['order'] == order, 'Færdig i tilpasning fjerner mærket; kortet står, hvor brugeren lod det stå')
    raw = c.execute("SELECT value FROM user_prefs WHERE employee_id=? AND key='layout.home'", (ids['Bo'],)).fetchone()[0]
    check('nyt_maal' not in raw.split('new_since')[1], 'Datoen for "Nyt" ryddes, når kortet er med i det gemte layout')
    users.set_layout(c, 'Bo', 'home', None, None, reset=True)
    check(users.note_new_cards(c, 'Bo', 'home', today=D0)['saved'] is False, 'Beskeden gemmer intet uden eget layout')
finally:
    users.LAYOUT_CARDS['home'] = orig
L = users.get_layout(c, 'Carl', 'home')
check('nyt_maal' not in L['order'], 'Et kort, der ikke længere findes, ignoreres i det gemte layout')

print('5) Brugerfladen og serveren hænger sammen:')
html = open('index.html', encoding='utf-8').read()
app = open('app.py', encoding='utf-8').read()
for k in HOME + EA + ['postman']:
    check(f'data-hcard="{k}"' in html or f"data-hcard=\"{k}\"" in html or f"'{k}'" in html, f'Kortet "{k}" findes i index.html')
check("p=='/api/me/layout'" in app and app.count("/api/me/layout") >= 2, 'GET og POST /api/me/layout findes')
vp = re.search(r"VIEW_POST_OK=\{([^}]*)\}", app).group(1)
check('/api/me/layout' not in vp, '/api/me/layout er spærret under "Se som …" (ikke i VIEW_POST_OK)')
check('Vis konkurrence og dagens joke' not in html, 'Knappen "Vis konkurrence og dagens joke" er fjernet')

c.close()
print('\nResultat:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
