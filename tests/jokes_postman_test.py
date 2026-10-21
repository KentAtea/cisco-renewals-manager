"""v1.25.1 (issue #24 og #26): dagens joke og Ugens postmand – uden server. Kun opdigtede personer.
Kør fra repo-roden: python tests/jokes_postman_test.py"""
import os, sys, sqlite3, datetime, base64, struct, zlib
sys.path.insert(0, os.path.abspath('.'))
import dktime, jokes, postman

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
UTC = datetime.timezone.utc
def u(*a): return datetime.datetime(*a, tzinfo=UTC)

print('1) Dansk tid (Europe/Copenhagen) uden ekstra pakker:')
check(dktime.now(u(2026, 3, 29, 0, 59)).hour == 1 and dktime.now(u(2026, 3, 29, 1, 0)).hour == 3, 'Sommertid starter sidste søndag i marts kl. 02:00 dansk tid')
check(dktime.now(u(2026, 10, 25, 0, 59)).hour == 2 and dktime.now(u(2026, 10, 25, 1, 0)).hour == 2, 'Vintertid starter sidste søndag i oktober (kl. 03:00 → 02:00)')
check(dktime.today(u(2026, 12, 31, 22, 59)) == datetime.date(2026, 12, 31) and dktime.today(u(2026, 12, 31, 23, 0)) == datetime.date(2027, 1, 1),
      'Ny dag ved midnat dansk tid (vinter: 23:00 UTC)')
check(dktime.today(u(2026, 7, 1, 21, 59)) == datetime.date(2026, 7, 1) and dktime.today(u(2026, 7, 1, 22, 0)) == datetime.date(2026, 7, 2),
      'Ny dag ved midnat dansk tid (sommer: 22:00 UTC)')

print('2) Dagens joke:')
J = jokes.JOKES
check(len(J) >= 120, f'Mindst 120 jokes i samlingen ({len(J)})')
check(len({t for _, t in J}) == len(J), 'Ingen dubletter')
check(all(J[i][0] != J[(i + 1) % len(J)][0] for i in range(len(J))), 'Emnet skifter fra dag til dag (også når rækken starter forfra)')
check(len({t for t, _ in J}) >= 10, f'Varierede emner ({len({t for t, _ in J})})')
start = datetime.date(2026, 10, 1)
seq = [jokes.for_day(start + datetime.timedelta(days=i)) for i in range(800)]
gaps = [i - max(j for j in range(i) if seq[j] == seq[i]) for i in range(len(seq)) if seq[i] in seq[:i]]
check(min(gaps) >= 90, f'Ingen gentagelse inden for 90 dage over 800 dage (mindste afstand {min(gaps)} dage)')
check(jokes.today(u(2026, 10, 21, 5, 0)) == jokes.today(u(2026, 10, 21, 21, 59)), 'Samme joke hele dagen (morgen og 23:59 dansk tid)')
check(jokes.today(u(2026, 10, 21, 21, 59)) != jokes.today(u(2026, 10, 21, 22, 0)), 'Ny joke ved midnat dansk tid')
check(jokes.today(u(2026, 12, 31, 22, 0)) == jokes.for_day(datetime.date(2026, 12, 31)) and jokes.today(u(2026, 12, 31, 23, 0)) == jokes.for_day(datetime.date(2027, 1, 1)),
      'Årsskifte følger dansk dato')
check(all(len(t) < 200 for _, t in J), 'Korte jokes, der passer i feltet')

print('3) Ugens postmand – rotation (opdigtede personer):')
os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/postman.db')
for x in (db, db + '-wal', db + '-shm'):
    if os.path.exists(x): os.remove(x)
c = sqlite3.connect(db, isolation_level=None)
c.execute('CREATE TABLE employees (id INTEGER PRIMARY KEY, display_name TEXT NOT NULL, initials TEXT DEFAULT "", aliases TEXT DEFAULT "[]", active INTEGER DEFAULT 1)')
names = ['Anna', 'Bo', 'Carl', 'Dorthe', 'Erik']
ids = {}
for n in names:
    ids[n] = c.execute('INSERT INTO employees(display_name) VALUES(?)', (n,)).lastrowid
postman.setup(c)
check(postman.current(db)['configured'] is False and postman.current(db)['person'] is None, 'Uden opsætning: ingen postmand')
postman.save_config(c, {'order': [ids[n] for n in names], 'anchor': '2026-10-19'})
def who(utc): return postman.current(db, utc)['person']['name']
def week(utc): return postman.current(db, utc)['week']
# mandag kl. 12 dansk tid i ugerne 43–48 (vintertid fra 25-10: +1)
plan = [(u(2026, 10, 19, 10), 43, 'Anna'), (u(2026, 10, 26, 11), 44, 'Bo'), (u(2026, 11, 2, 11), 45, 'Carl'), (u(2026, 11, 9, 11), 46, 'Dorthe'),
        (u(2026, 11, 16, 11), 47, 'Erik'), (u(2026, 11, 23, 11), 48, 'Anna')]
got = [(week(t), who(t)) for t, _, _ in plan]
check(got == [(w, n) for _, w, n in plan], f'Uge 43–47 følger rækkefølgen, og uge 48 starter forfra ({got})')
check(who(u(2026, 10, 25, 22, 59)) == 'Anna' and who(u(2026, 10, 25, 23, 0)) == 'Bo',
      'Skifter mandag kl. 00:00 dansk tid (søndag 23:59 → mandag 00:00, lige efter skift til vintertid)')
check(who(u(2026, 10, 21, 9)) == 'Anna' and who(u(2026, 10, 24, 21)) == 'Anna', 'Samme person hele ugen')
# årsskifte og uge 53: 2026 har 53 ISO-uger. 28-12-2026 er 10 uger efter startugen → plads 0 (Anna), uge 1 2027 → Bo
check(week(u(2026, 12, 28, 11)) == 53 and who(u(2026, 12, 28, 11)) == 'Anna', 'Uge 53 (2026) beregnes ud fra startugen')
check(week(u(2027, 1, 4, 11)) == 1 and who(u(2027, 1, 4, 11)) == 'Bo', 'Uge 1 (2027) fortsætter rotationen – ingen nulstilling ved nyt år')
check(who(u(2027, 1, 3, 22, 59)) == 'Anna' and who(u(2027, 1, 3, 23, 0)) == 'Bo', 'Skift mandag 00:00 dansk tid hen over årsskiftet')
far = [who(u(2027, 1, 4, 11) + datetime.timedelta(weeks=k)) for k in range(10)]
check(far == ['Bo', 'Carl', 'Dorthe', 'Erik', 'Anna'] * 2, f'Rotationen fortsætter uge for uge i 2027 ({far})')
check(postman.current(db, u(2026, 10, 19, 10))['next']['name'] == 'Bo', 'Næste uges postmand vises')
check(who(u(2026, 10, 12, 10)) == 'Erik', 'Før startugen regnes baglæns i samme rækkefølge')
postman.save_config(c, {'order': [ids['Carl'], ids['Anna']], 'anchor': '2026-10-21'})
check(postman.config(db)['anchor'] == '2026-10-19', 'Startugen gemmes som ugens mandag')
check(who(u(2026, 10, 19, 10)) == 'Carl' and who(u(2026, 10, 26, 11)) == 'Anna', 'Ny rækkefølge gælder med det samme')
for bad, msg in (({'order': [999]}, 'Medarbejder findes ikke'), ({'order': ['x']}, 'Ugyldig medarbejder'), ({'order': [], 'anchor': 'ikke-dato'}, 'Ugyldig startuge')):
    try:
        postman.save_config(c, bad); check(False, f'Afvises: {msg}')
    except ValueError as e:
        check(msg in str(e), f'Afvises: {msg}')

print('4) Billeder gemmes lokalt og kontrolleres:')
def png(w=2, h=2):
    raw = b''.join(b'\x00' + b'\x00\x8a\x00' * w for _ in range(h))
    ch = lambda t, d: struct.pack('>I', len(d)) + t + d + struct.pack('>I', zlib.crc32(t + d) & 0xffffffff)
    return b'\x89PNG\r\n\x1a\n' + ch(b'IHDR', struct.pack('>IIBBBBB', w, h, 8, 2, 0, 0, 0)) + ch(b'IDAT', zlib.compress(raw)) + ch(b'IEND', b'')
data = 'data:image/png;base64,' + base64.b64encode(png()).decode()
postman.save_photo(c, {'id': ids['Carl'], 'data': data})
p = postman.current(db, u(2026, 10, 19, 10))['person']
check(p['name'] == 'Carl' and p['photo'].startswith('data:image/png;base64,'), 'Billedet vises sammen med navnet')
check(c.execute('SELECT COUNT(*) FROM employee_photos').fetchone()[0] == 1, 'Billedet ligger i den lokale database')
for bad, msg in (({'id': ids['Anna'], 'data': 'data:text/html;base64,' + base64.b64encode(b'<script>alert(1)</script>').decode()}, 'Kun JPEG'),
                 ({'id': ids['Anna'], 'data': 'data:image/png;base64,' + base64.b64encode(b'\x89PNG\r\n\x1a\n' + b'0' * 500_000).decode()}, 'mindre end 400 kB'),
                 ({'id': ids['Anna'], 'data': '%%%'}, 'kunne ikke læses'), ({'id': 9999, 'data': data}, 'findes ikke')):
    try:
        postman.save_photo(c, bad); check(False, f'Afvises: {msg}')
    except ValueError as e:
        check(msg in str(e), f'Afvises: {msg}')
postman.save_photo(c, {'id': ids['Carl'], 'remove': True})
check(postman.current(db, u(2026, 10, 19, 10))['person']['photo'] == '', 'Billedet kan fjernes – navnet vises fortsat')

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
