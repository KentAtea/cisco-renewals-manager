"""Fejlretning (ustabil qs_214_ui_test, PR #352): en POST-rute må ikke sende sit svar, før dens ændring er gemt i databasen.

Årsagen til den ustabile kontrol "Gendan standard fjerner det gemte valg": POST /api/me/cols svarede inde i
`with sqlite3.connect(DB) as c:` – altså før commit. Kom den næste forespørgsel (GET) ind, før tråden nåede at forlade
blokken, læste den det gamle kolonnevalg. Rettelsen (app.Handler.respond/_send og do_POST) holder svaret tilbage, til ruten er
færdig. Testen gør vinduet mellem svar og commit stort (0,4 sek.) og kontrollerer, at en forespørgsel lige efter svaret altid
ser ændringen – for hele typen af ruter, ikke kun kolonnevalget:
  1) /api/me/cols: gem og gendan standard (reset) – den næste GET ser ændringen
  2) /api/me/layout og /api/me/menu: samme mønster (svar inde i with-blokken)
  3) en fejl efter svaret giver kun ét svar (fejlbeskeden), og ændringen er rullet tilbage
  4) GET-svar sendes som før (ikke tilbageholdt)
Uden server: programmet startes i testprocessen på en ledig port med egen tom database. Kun opdigtede brugere (Anna/Bo).
Kør fra repo-roden: python tests/post_commit_test.py"""
import os, sys, socket, threading, time, sqlite3
from pathlib import Path
from http.server import ThreadingHTTPServer
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('tests'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import app, users
import crm_login as L

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/post_commit_test.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
app.Handler.log_message = lambda *a: None   # ingen forespørgselslog i testens output

s = socket.socket(); s.bind(('127.0.0.1', 0)); port = s.getsockname()[1]; s.close()
host = f'127.0.0.1:{port}'
app.ALLOWED_HOSTS = app.ALLOWED_HOSTS | {host}
app.ALLOWED_ORIGINS = app.ALLOWED_ORIGINS | {'http://' + host}
L.B = 'http://' + host; L.reset()
srv = ThreadingHTTPServer(('127.0.0.1', port), app.Handler)
threading.Thread(target=srv.serve_forever, daemon=True).start()

# Langsom tråd efter svaret: hvert svar på de udvalgte POST-ruter efterfølges af 0,4 sek., før ruten fortsætter (og dermed
# før en `with`-blok gemmer). Før rettelsen var svaret da allerede sendt; efter rettelsen er det kun registreret.
SLOW = {'/api/me/cols', '/api/me/layout', '/api/me/menu', '/__test_fail'}
orig = app.Handler.respond
def slow_respond(self, code, obj):
    orig(self, code, obj)
    if self.command == 'POST' and self.path.split('?')[0] in SLOW:
        time.sleep(0.4)
app.Handler.respond = slow_respond

REN = 'Bo'
print('0) Login:')
emps = {e['display_name']: e['id'] for e in L.call('GET', '/api/employees')[1]['employees']}
st, _ = L.call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True})
check(st == 200, f'Bo får Renewal-adgang ({st})')
check(L.call('GET', '/api/me', profile=REN)[0] == 200, 'Bo er logget ind')

print('1) /api/me/cols – den næste forespørgsel ser ændringen:')
for i in range(3):
    st, x = L.call('POST', '/api/me/cols', {'view': 'qs', 'cols': ['customer', 'match', 'adj_opportunity']}, REN)
    st2, y = L.call('GET', '/api/me/cols?view=qs', profile=REN)
    check(st == 200 and y.get('saved') and 'adj_opportunity' in (y.get('cols') or []), f'Gem → GET straks efter ser valget (runde {i + 1})')
    st, x = L.call('POST', '/api/me/cols', {'view': 'qs', 'reset': True}, REN)
    st2, y = L.call('GET', '/api/me/cols?view=qs', profile=REN)
    check(st == 200 and not x.get('saved') and not y.get('saved'), f'Gendan standard → GET straks efter ser intet gemt valg (runde {i + 1})')

print('2) Samme mønster på andre ruter:')
st, x = L.call('POST', '/api/me/menu', {'hidden': ['qsPanel']}, REN)
st2, y = L.call('GET', '/api/me', profile=REN)
check(st == 200 and 'qsPanel' in (y.get('menu_hidden') or []), f'/api/me/menu: GET straks efter ser det skjulte punkt ({st}, {y.get("menu_hidden")})')
st, x = L.call('POST', '/api/me/menu', {'reset': True}, REN)
st2, y = L.call('GET', '/api/me', profile=REN)
check(st == 200 and 'qsPanel' not in (y.get('menu_hidden') or []), f'/api/me/menu Gendan standard: GET straks efter ser ingen skjulte punkter ({y.get("menu_hidden")})')
st, lay = L.call('GET', '/api/me/layout?page=home', profile=REN)
if st == 200 and isinstance(lay.get('order'), list) and lay['order']:
    order = list(reversed(lay['order']))
    st, x = L.call('POST', '/api/me/layout', {'page': 'home', 'order': order, 'hidden': []}, REN)
    st2, y = L.call('GET', '/api/me/layout?page=home', profile=REN)
    check(st == 200 and y.get('saved') and (y.get('order') or [])[:3] == order[:3], f'/api/me/layout: GET straks efter ser den nye rækkefølge ({st})')
else:
    check(False, f'/api/me/layout kunne hentes ({st}, {lay})')

print('3) En fejl efter svaret: kun fejlbeskeden sendes, og ændringen er rullet tilbage:')
SENT = []
orig_send = app.Handler._send
def counting_send(self, code, obj):
    if self.path == '/__test_fail': SENT.append(code)
    orig_send(self, code, obj)
app.Handler._send = counting_send
orig_post = app.Handler._post
def failing_post(self):
    if self.path != '/__test_fail':
        return orig_post(self)
    try:
        with sqlite3.connect(app.DB) as c:
            c.execute("INSERT INTO app_settings(key,value) VALUES('post_commit_test','1')")
            self.respond(200, {'ok': True})
            raise ValueError('opdigtet fejl efter svaret')
    except ValueError as e:
        self.respond(400, {'error': str(e)})
app.Handler._post = failing_post
st, x = L.call('POST', '/__test_fail', {}, REN)
with sqlite3.connect(app.DB) as c:
    row = c.execute("SELECT value FROM app_settings WHERE key='post_commit_test'").fetchone()
check(st == 400 and 'opdigtet' in (x.get('error') or ''), f'Svaret er fejlbeskeden, ikke det tidlige "ok" ({st}, {x})')
check(SENT == [400], f'Der er sendt præcis ét svar ({SENT})')
check(row is None, 'Ændringen er rullet tilbage')
app.Handler._post = orig_post
app.Handler._send = orig_send

print('4) GET sendes som før:')
check(not app.Handler._hold, 'Ingen tilbageholdelse uden for en POST')
st, y = L.call('GET', '/api/me/cols?view=qs', profile=REN)
check(st == 200 and 'profile' in y, f'GET /api/me/cols svarer ({st})')

srv.shutdown()
print('\n' + (f'{len(fails)} FEJL' if fails else 'Alle kontroller bestået'))
sys.exit(1 if fails else 0)
