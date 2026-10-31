"""#187 (ejerens beslutninger 31-10-2026, designspec 6542981705): sortering, kolonnefiltre og kolonnevalg i tilbudslisten
(tilbudsgeneratorens arbejdsliste) – serverdelen og den faste opbygning af siden.
* kolonnevalget gemmes pr. profil på visningen "quote" (users.VIEW_PREFS / QUOTE_COLS) – egen nøgle, kun kendte kolonner,
  Gendan standard kun for tilbudslisten, andre visninger og profiler urørte;
* kolonnenøglerne i index.html (QCOLS) svarer til serverens liste og til tabellens kolonner i samme rækkefølge;
  standard = alle nuværende kolonner undtagen Rabat %; ✓ står fast;
* "Alle servicetyper" og "Alle linjer / Kun aktive / Kun fravalgte" er erstattet af kolonnefiltre;
* kolonnevalget når aldrig kundetilbud, PDF, Excel eller Navision (eksporten læser ikke profilens valg).
Uden server, egen database i tdb/. Kun opdigtede data (Anna, Bo). Kør fra repo-roden: python tests/quote_187_test.py"""
import sys, os, re, sqlite3
sys.path.insert(0, os.path.abspath('.'))
import users, renewal, pmc

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

os.makedirs('tdb', exist_ok=True)
DB = os.path.join('tdb', 'quote_187.db')
for x in (DB, DB + '-wal', DB + '-shm'):
    if os.path.exists(x): os.remove(x)
c = sqlite3.connect(DB)
c.execute('CREATE TABLE employees (id INTEGER PRIMARY KEY, display_name TEXT, initials TEXT, aliases TEXT, active INTEGER DEFAULT 1)')
c.executemany('INSERT INTO employees(id,display_name,initials,aliases) VALUES(?,?,?,?)', [(1, 'Anna', 'ANDA', '[]'), (2, 'Bo', 'BO', '[]')])
users.setup(c)
c.commit()
Q = users.QUOTE_COLS

print('1) Visningen "quote" med egen nøgle:')
check(users.VIEW_PREFS.get('quote') == 'cols.quote', 'Tilbudslisten har nøglen cols.quote')
check(len(set(users.VIEW_PREFS.values())) == len(users.VIEW_PREFS), 'Hver visning har sin egen nøgle')
check(len(Q) == 19 and len(set(Q)) == 19 and 'pick' not in Q, f'19 datakolonner kan vælges; ✓ gemmes ikke ({len(Q)})')
check(users.get_cols(c, 'Anna', 'quote') == {'profile': 'Anna', 'saved': False, 'cols': None}, 'Intet gemt = standarden')

print('2) Gem pr. profil, kun kendte kolonner, Gendan standard:')
r = users.set_cols(c, 'Anna', 'quote', ['product', 'disc', 'ukendt', 'product', 'kam', 5], Q)
check(r['saved'] and r['cols'] == ['product', 'disc'], f'Kun tilbudslistens kolonner gemmes – ukendte, andre visningers og dubletter fjernes ({r["cols"]})')
check(users.get_cols(c, 'Bo', 'quote')['saved'] is False, 'Bo overtager ikke Annas valg')
users.set_cols(c, 'Anna', 'renewal', ['kam'], renewal.VIEW_COLS)
users.set_cols(c, 'Anna', 'pmc', ['serial'], pmc.VIEW_COLS)
r = users.set_cols(c, 'Anna', 'quote', [], Q)
check(r['saved'] and r['cols'] == [], 'Alle kolonner kan skjules (tomt valg gemmes)')
r = users.set_cols(c, 'Anna', 'quote', None, Q, reset=True)
check(r == {'profile': 'Anna', 'saved': False, 'cols': None}, 'Gendan standard fjerner kun tilbudslistens valg')
check(users.get_cols(c, 'Anna', 'renewal')['cols'] == ['kam'] and users.get_cols(c, 'Anna', 'pmc')['cols'] == ['serial'], 'Andre visninger er urørte')
try:
    users.set_cols(c, '', 'quote', ['product'], Q); check(False, 'Uden profil gemmes intet')
except users.Forbidden:
    check(True, 'Uden profil gemmes intet (Forbidden)')

print('3) Siden: kolonnerne i index.html = serverens liste og tabellens rækkefølge:')
html = open('index.html', encoding='utf-8').read()
m = re.search(r'const QCOLS=\[(.*?)\];', html, re.S)
check(bool(m), 'QCOLS findes i index.html')
qc = re.findall(r"\{key:'(\w+)',label:'([^']*)',n:(\d+)(?:,def:(true|false))?(?:,fixed:true)?\}", m.group(1) if m else '')
keys = [k for k, _, _, _ in qc if k != 'pick']
check(tuple(keys) == Q, f'QCOLS-nøglerne er serverens QUOTE_COLS i samme rækkefølge ({keys[:4]} …)')
check([int(n) for _, _, n, _ in qc] == list(range(1, 21)), 'Hver kolonne har sin plads i tabellen (1–20)')
check([k for k, _, _, d in qc if d == 'false'] == ['disc'], 'Kun Rabat % er skjult som standard (ejerens beslutning)')
check(qc and qc[0][0] == 'pick' and "fixed:true}" in m.group(1).split('},')[0] + '}', '✓ står fast og først')
head = re.search(r'<table id="lineTable"><thead><tr>(.*?)</tr></thead>', html, re.S).group(1)
ths = re.findall(r'<th[^>]*>(.*?)</th>', head, re.S)
check(len(ths) == 20, f'Tabellen har ✓ + 19 datakolonner ({len(ths)})')
plain = [re.sub(r'<[^>]+>', '', t).strip() for t in ths]
check(all(plain[int(n) - 1].startswith(lbl.split(' ')[0]) for k, lbl, n, _ in qc if k not in ('pick',)), f'Overskrifterne står på de pladser, QCOLS angiver ({plain[1:4]} …)')
check('id="selectAll"' in ths[0] and 'Markér alle viste linjer' in ths[0], '✓-overskriften er "Markér alle viste linjer"')

print('4) De to faste valg er erstattet af kolonnefiltre:')
check('filterTier' not in html and 'filterStatus' not in html and 'Alle servicetyper' not in html and 'Kun fravalgte' not in html,
      '"Alle servicetyper" og "Alle linjer / Kun aktive / Kun fravalgte" findes ikke længere')
check('id="search"' in html and 'Søg produkt, serie, instans, beskrivelse' in html, 'Søgefeltet er bevaret')
check("profileCols('quote'" in html and 'unsort:true' in html and 'refocus:true' in html, 'Kolonner … og overskriftsmenuen genbruger de fælles byggeklodser')
check('Fravælg valgte' in html and 'Markér alle filtrerede' not in html, 'Handlingsbjælken: "Fravælg valgte"; "Markér alle filtrerede" er flyttet til ✓-overskriften')

print('5) Kolonnevalget når aldrig kundetilbud eller eksport:')
app = open('app.py', encoding='utf-8').read()
check(app.count('get_cols(') == 1 and app.count('cols.quote') == 0, 'Programmet læser kun profilens kolonnevalg i /api/me/cols – eksporten bruger det ikke')
check('QUOTE_COLS' in app and "users.can(c,self.profile_name(),'quotes_renewal')" in app, 'Gem kræver Se på Renewal tilbud eller EA-team-tilbud')

c.close()
print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
