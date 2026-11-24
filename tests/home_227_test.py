"""#227: kortet Snart fredag på Min uge og EA – Min side (serverdelen og sidens opbygning).
Kortet findes i det personlige layout (#186) på begge sider, er skjult som standard hos alle profiler – både uden gemt layout og
hos profiler med et gemt layout fra før kortet – og får hverken mærket "Nyt" eller besked øverst. Vis/Skjul/flyt gemmes på
profilen som de andre kort, Gendan standard skjuler det igen, og et layout = standard (kortet skjult) fjerner det gemte valg.
Kontrollerer også sidens opbygning: kortet starter skjult, teksterne fra oplæg A, ingen oplæsning, kun Atea-tokens og
skrifterne lokalt (Caveat med OFL-licens, ingen hentning fra nettet). Dagsskift og billedet testes i tests/home_227_ui_test.py.
Uden server, egen database i tdb/. Kun opdigtede data (Anna, Bo, Carl). Kør fra repo-roden: python tests/home_227_test.py"""
import sys, os, re, json, sqlite3, datetime
sys.path.insert(0, os.path.abspath('.'))
import users

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

os.makedirs('tdb', exist_ok=True)
DB = os.path.join('tdb', 'home_227.db')
for x in (DB, DB + '-wal', DB + '-shm'):
    if os.path.exists(x): os.remove(x)
c = sqlite3.connect(DB)
c.execute('CREATE TABLE employees (id INTEGER PRIMARY KEY, display_name TEXT, initials TEXT, aliases TEXT, active INTEGER DEFAULT 1)')
c.executemany('INSERT INTO employees(id,display_name,initials,aliases) VALUES(?,?,?,?)',
              [(1, 'Anna', 'ANDA', '[]'), (2, 'Bo', 'BO', '[]'), (3, 'Carl', 'CA', '[]')])
users.setup(c)
c.commit()
T = datetime.date(2026, 11, 3)
KEY = {'home': 'friday', 'ea': 'ea_friday'}
HOME = [k for k, *_x in users.LAYOUT_CARDS['home']]
EA = [k for k, *_x in users.LAYOUT_CARDS['ea']]
pref = lambda emp, page: c.execute('SELECT value FROM user_prefs WHERE employee_id=? AND key=?', (emp, 'layout.' + page)).fetchone()

print('1) Kortet i layoutet (krav 1–2):')
for page, k in KEY.items():
    row = [x for x in users.LAYOUT_CARDS[page] if x[0] == k]
    check(len(row) == 1 and row[0][1] == 'Snart fredag' and row[0][2] == 'half' and row[0][3] == (),
          f'{users.LAYOUT_PAGE_NAMES[page]}: kortet hedder "Snart fredag", halvt kort, ingen ekstra rettighed ({row})')
    check(users.LAYOUT_CARDS[page][-1][0] == k, f'{users.LAYOUT_PAGE_NAMES[page]}: står nederst i standardrækkefølgen (Vis sætter det nederst)')
    check(users.LAYOUT_HIDDEN[page] == (k,), f'{users.LAYOUT_PAGE_NAMES[page]}: skjult som standard')
# #244: kortet Uden serviceansvarlig testes i tests/noowner_244_test.py
check([k for k, *_x in users.LAYOUT_CARDS['home'][:-1] if k not in ('noowner', 'pricerise')]   # #329: Cisco-prisstigning testes i tests/prisstigning_329_test.py
 == ['tasks', 'period', 'progress', 'missing', 'topcust', 'act_r', 'act_s', 'quotes', 'forecast', 'targets', 'fun']
      and [k for k, *_x in users.LAYOUT_CARDS['ea'][:-1]] == ['ea_quotes', 'ea_finder', 'ea_joke'], 'De øvrige kort og deres rækkefølge er uændrede (krav 24)')

print('2) Skjult som standard – ny profil og uden profil (krav 4 og 6):')
for page, k in KEY.items():
    L = users.get_layout(c, 'Anna', page, today=T)
    lab = {x['key']: x['label'] for x in L['cards']}
    check(not L['saved'] and L['hidden'] == [k] and L['default_hidden'] == [k] and L['order'][-1] == k and L['order'] == L['default'],
          f'{L["page_name"]}: intet gemt – kortet står nederst og er skjult ({L["hidden"]})')
    check(L['new'] == [] and L['notice'] == [] and lab.get(k) == 'Snart fredag', f'{L["page_name"]}: intet "Nyt" og ingen besked; navnet i Skjulte kort er "Snart fredag"')
    L0 = users.get_layout(c, '', page, today=T)
    check(L0['hidden'] == [k] and L0['new'] == [], f'{L0["page_name"]}: uden profil også skjult')

print('3) Skjult hos profiler med et gemt layout fra før kortet (krav 4 og 6):')
OLD_H = [k for k in HOME if k != 'friday']
c.execute("INSERT INTO user_prefs(employee_id,key,value) VALUES(2,'layout.home',?)", (json.dumps({'order': ['fun'] + OLD_H[:-1], 'hidden': ['quotes'], 'new_since': {}}),))
c.execute("INSERT INTO user_prefs(employee_id,key,value) VALUES(2,'layout.ea',?)", (json.dumps({'order': ['ea_joke', 'ea_quotes', 'ea_finder'], 'hidden': [], 'new_since': {}}),))
c.commit()
L = users.get_layout(c, 'Bo', 'home', today=T)
check(L['saved'] and L['order'] == ['fun'] + OLD_H[:-1] + ['friday'] and L['hidden'] == ['quotes', 'friday'],
      f'Min uge: brugerens layout er uændret, kortet står nederst og skjult ({L["order"][-2:]}, {L["hidden"]})')
check('friday' not in L['new'] and 'friday' not in L['notice'] and L['new'] == [] and L['notice'] == [], 'Min uge: intet "Nyt" og ingen besked øverst')
E2 = users.get_layout(c, 'Bo', 'ea', today=T)
check(E2['order'] == ['ea_joke', 'ea_quotes', 'ea_finder', 'ea_friday'] and E2['hidden'] == ['ea_friday'] and E2['new'] == [] and E2['notice'] == [],
      f'EA – Min side: samme regel ({E2["order"]}, {E2["hidden"]})')
before = pref(2, 'home')[0]
users.note_new_cards(c, 'Bo', 'home', today=T)
check(pref(2, 'home')[0] == before, '"Beskeden er vist" gemmer intet for kortet')
check(users.get_layout(c, 'Bo', 'home', today=T + datetime.timedelta(days=30))['new'] == [], 'Heller ikke "Nyt" senere')
# Et andet nyt kort (fx i en senere version) får stadig "Nyt" – undtagelsen gælder kun Snart fredag
orig = users.LAYOUT_CARDS['home']
users.LAYOUT_CARDS['home'] = orig[:2] + (('nyt_maal', 'Nyt målepunkt', 'half', ()),) + orig[2:]
L = users.get_layout(c, 'Bo', 'home', today=T)
check(L['new'] == ['nyt_maal'] and L['notice'] == ['nyt_maal'] and 'friday' in L['hidden'] and 'nyt_maal' not in L['hidden'],
      f'Andre nye kort følger #186 ("Nyt" og besked) – kun Snart fredag er undtaget ({L["new"]}, {L["notice"]})')
users.LAYOUT_CARDS['home'] = orig

print('4) Vis, Skjul og flyt gemmes på profilen (krav 5 og 7):')
for page, k in KEY.items():
    L = users.get_layout(c, 'Anna', page)
    order = [x for x in L['order'] if x != k] + [k]
    r = users.set_layout(c, 'Anna', page, order, [])
    check(r['saved'] and r['order'][-1] == k and k not in r['hidden'], f'{r["page_name"]}: Vis + Færdig gemmes (kortet vises nederst)')
    check(users.get_layout(c, 'ANDA', page)['hidden'] == [] and not users.get_layout(c, 'Carl', page)['saved'], f'{r["page_name"]}: kun på Annas profil')
    moved = [k] + [x for x in order if x != k]
    r = users.set_layout(c, 'Anna', page, moved, [])
    check(r['order'][0] == k and k not in r['hidden'], f'{r["page_name"]}: flyttet øverst og gemt')
    r = users.set_layout(c, 'Anna', page, moved, [k])
    check(r['saved'] and k in r['hidden'] and r['order'][0] == k, f'{r["page_name"]}: Skjul + Færdig gemmes (pladsen bevares)')
    r = users.set_layout(c, 'Anna', page, L['default'], [k])
    check(not r['saved'] and r['hidden'] == [k], f'{r["page_name"]}: et layout = standard (kortet skjult) fjerner det gemte valg')
    users.set_layout(c, 'Anna', page, order, [])
    r = users.set_layout(c, 'Anna', page, None, None, reset=True)
    check(not r['saved'] and r['hidden'] == [k], f'{r["page_name"]}: Gendan standard skjuler kortet igen')
    r = users.set_layout(c, 'Anna', page, L['default'], [])
    check(r['saved'] and r['hidden'] == [], f'{r["page_name"]}: standardrækkefølge med kortet vist er et eget valg (gemmes)')
    users.set_layout(c, 'Anna', page, None, None, reset=True)
for who in ('', 'Ukendt Person'):
    try:
        users.set_layout(c, who, 'home', HOME, []); check(False, f'Uden gyldig profil kan kortet ikke slås til ({who!r})')
    except users.Forbidden:
        check(True, f'Uden gyldig profil kan kortet ikke slås til ({who!r})')

print('5) Uændret (krav 24):')
before = {r[0]: r[1] for r in c.execute("SELECT key,value FROM user_prefs WHERE employee_id=3")}
users.set_layout(c, 'Carl', 'home', HOME, [])
after = {r[0]: r[1] for r in c.execute("SELECT key,value FROM user_prefs WHERE employee_id=3")}
check(set(after) - set(before) == {'layout.home'} and json.loads(after['layout.home'])['hidden'] == [], 'Kun det gemte kortvalg (layout.home) skrives')
users.set_layout(c, 'Carl', 'home', None, None, reset=True)
src = open('users.py', encoding='utf-8').read()
check('LAYOUT_HIDDEN' in src and not re.search(r'CREATE TABLE[^;]*friday', src), 'Ingen ny tabel')

print('6) Siden (index.html), serveren og skrifterne:')
html = open('index.html', encoding='utf-8').read()
check('data-hcard="friday" data-w="half" id="homeFridayCard" data-uhidden' in html, 'Min uge: kortet findes og starter skjult (vises først, når layoutet siger det)')
check('data-hcard="ea_friday" data-w="half" id="crmEaFridayCard" data-uhidden' in html, 'EA – Min side: kortet findes og starter skjult')
check("hidden:new Set(L.default_hidden||[])" in html, 'Gendan standard i brugerfladen bruger standardens skjulte kort')
m = re.search(r'<style id="snart-fredag-227">(.*?)</style>\s*<script>(.*?)</script>', html, re.S)
check(bool(m), 'Kortets eget stil- og scriptafsnit (#227) findes')
css, js = (m.group(1), m.group(2)) if m else ('', '')
for t in ('Velkommen tilbage efter weekenden! Glasset er tomt, og ugen er helt ny.', 'Godt i gang. Der er så småt kommet noget i glasset.',
          'Halvvejs! Herfra går det kun mod weekend.', 'Hold ud. Der er ikke længe til fredag.', 'Så er det fredag!', 'Godt arbejde i denne uge.',
          'Out of office', 'Nyd weekenden, vi ses mandag.', '<h3>Snart fredag</h3>', 'Fyldt ølglas med skum på kontorbord'):
    check(t in js, f'Teksten "{t}" (oplæg A)')
check('aria-live' not in js and 'announce' not in js and 'role="status"' not in js, 'Ingen oplæsning ved dagsskift (krav 21)')
check('tabindex' not in js.lower() and 'addEventListener(\'click\'' not in js and 'fetch(' not in js, 'Intet klik, ingen fokusplads og ingen datakald (krav 3)')
check("timeZone:'Europe/Copenhagen'" in js, 'Dagen følger dansk tid (krav 15)')
check('animation' not in css and 'transition' not in css and '<animate' not in js, 'Ingen animation (krav 16)')
hexes = [h for h in re.findall(r'#([0-9A-Fa-f]{3,8})\b', css + js) if not h.isdigit() or len(h) == 6]   # #186/#227 er sagsnumre
check(not hexes, f'Ingen egne farvekoder – kun Atea-tokens (krav 14) {hexes}')
toks = set(re.findall(r"'((?:grey|white|yellow|orange|blue|green)(?:-\d+)?)'", js))
tokcss = open('assets/atea-tokens.css', encoding='utf-8').read()
check(toks and all(('--color-' + t + ':') in tokcss for t in toks), f'Alle {len(toks)} farver findes i assets/atea-tokens.css')
check("font-family:'Caveat'" in css and "url('/assets/fonts/Caveat-Bold.woff2')" in css and 'googleapis' not in html and 'gstatic' not in html,
      'Caveat ligger lokalt – ingen hentning fra nettet (krav 17)')
check(js.count('Caveat') == 3 and all('font-family="Caveat,cursive"' in x for x in re.findall(r'<text[^>]*>', js)), 'Caveat bruges kun i billedets tekst (sedlen og fredagslabelen)')
check('Caveat' not in re.sub(r'@font-face\{[^}]*\}', '', css).split('*/', 1)[1] and 'font-family:var(--font-family)' in css and "--font-family: 'Inter'" in tokcss,
      'Kortets overskrift og linje er Inter (krav 18)')
app = open('app.py', encoding='utf-8').read()
check("'/assets/fonts/Caveat-Bold.woff2':'font/woff2'" in app, 'Serveren udleverer skriftfilen (fast liste i ASSETS)')
fb = open('assets/fonts/Caveat-Bold.woff2', 'rb').read()
lic = open('assets/fonts/Caveat-LICENSE.txt', encoding='utf-8').read()
check(fb[:4] == b'wOF2' and 20000 < len(fb) < 400000, f'Skriftfilen er en WOFF2-fil ({len(fb)} bytes)')
check('SIL Open Font License' in lic and 'Caveat Project Authors' in lic, 'Licensfilen (OFL) ligger ved siden af')
check(os.path.exists('assets/fonts/Inter-LICENSE.txt'), 'Inter og dens licens er uændrede')

c.close()
print('\nResultat:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
