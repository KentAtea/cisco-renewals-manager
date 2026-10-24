"""v1.36.1 (#102): Ugens postmand – rotation fra brugerprofiler, regler 1–7 (ejerens beslutning 24-10-2026, planen på #102):
1 kun aktive deltagere · 2 ændringer gælder fra næste mandag, denne uges postmand ændres aldrig · 3 næste uge = personen efter
denne uges postmand i den nye rækkefølge (fjernet: første efter den gamle plads) · 4 nye deltagere nederst · 5 visning før Gem
skriver intet · 6 log · 7 ingen/én deltager. Eksemplet fra planen: Anna, Bo, Carl, Dan; uge 44 = Bo; onsdag fjernes Carl og
Eva tilføjes → uge 44 Bo, 45 Dan, 46 Eva, 47 Anna. Desuden: deaktivering, ugegrænse (søndag/mandag), årsskifte, forældet
kladde (409/Stale) og flere ændringer i samme uge. Uden server. Kun opdigtede personer. Kør: python tests/postman_rotation_test.py"""
import os, sys, json, sqlite3, datetime
sys.path.insert(0, os.path.abspath('.'))
import postman, activity

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/postman_rotation.db')
for x in (db, db + '-wal', db + '-shm'):
    if os.path.exists(x): os.remove(x)
c = sqlite3.connect(db, isolation_level=None)
c.execute('CREATE TABLE employees(id INTEGER PRIMARY KEY, display_name TEXT, initials TEXT, aliases TEXT, active INTEGER, is_admin INTEGER DEFAULT 0)')
N = ['Anna', 'Bo', 'Carl', 'Dan', 'Eva', 'Frida']
for i, n in enumerate(N, 1): c.execute('INSERT INTO employees(id,display_name,initials,aliases,active) VALUES(?,?,?,?,1)', (i, n, n[:2].upper(), '[]'))
ID = {n: i for i, n in enumerate(N, 1)}
postman.setup(c); activity.setup(c) if hasattr(activity, 'setup') else None
activity.set_context('Anna', 'testprofil')
D = datetime.date
def names(st, day, n=5): return [w['name'] for w in postman.schedule(c, st, day, n)]
def now(day, n=5): return names(postman._state(c), day, n)
def save(data, day): return postman.save(c, dict(data, rev=postman.rev(c)), 'Anna', day)

print('1) Udgangspunkt: Anna, Bo, Carl, Dan – uge 44 (2026) er Bo:')
postman.save_config(c, {'order': [ID[n] for n in ('Anna', 'Bo', 'Carl', 'Dan')], 'anchor': '2026-10-19'})
WED44 = D(2026, 10, 28)
check(now(WED44, 4) == ['Bo', 'Carl', 'Dan', 'Anna'], f'Uge 44–47 før ændringen ({now(WED44, 4)})')

print('2) Eksemplet: onsdag i uge 44 fjernes Carl, og Eva tilføjes (nederst):')
r0 = postman.rev(c)
pv = postman.preview(c, {'participant': ID['Carl'], 'on': False}, WED44)
check(postman.rev(c) == r0 and postman.order(c) == [1, 2, 3, 4], 'Visning før Gem skriver intet (regel 5)')
save({'participant': ID['Carl'], 'on': False}, WED44)
pv = postman.preview(c, {'participant': ID['Eva'], 'on': True}, WED44)
check([w['name'] for w in pv['after'][:4]] == ['Bo', 'Dan', 'Eva', 'Anna'] and pv['order'][-1] == ID['Eva'], f"Forhåndsvisning: Eva nederst ({[w['name'] for w in pv['after'][:4]]})")
save({'participant': ID['Eva'], 'on': True}, WED44)
check(now(WED44, 4) == ['Bo', 'Dan', 'Eva', 'Anna'], f'Uge 44 Bo (uændret), 45 Dan, 46 Eva, 47 Anna ({now(WED44, 4)})')
check(now(D(2026, 11, 1), 1) == ['Bo'] and now(D(2026, 11, 2), 1) == ['Dan'], 'Ugegrænse: søndag stadig Bo, mandag Dan')
ev = c.execute("SELECT old_value,new_value,reason FROM activity_log WHERE action='postman_changed' ORDER BY id").fetchall()
check(len(ev) == 2 and 'Carl' in ev[0][0] and 'Carl' not in ev[0][1] and 'Eva' in ev[1][1] and ev[1][2] == 'Deltager tilføjet', 'Hver gemning logges med før/efter og årsag (regel 6)')

print('3) Denne uges postmand fjernes selv: næste uge = første efter den gamle plads:')
save({'participant': ID['Bo'], 'on': False}, WED44)
check(now(WED44, 3) == ['Bo', 'Dan', 'Eva'], f'Uge 44 stadig Bo; 45 Dan (efter Bos gamle plads) ({now(WED44, 3)})')

print('4) Omrokering gælder fra næste mandag:')
o = postman.order(c)   # Anna, Dan, Eva
new = [ID['Eva'], ID['Anna'], ID['Dan']]
save({'order': new}, WED44)
# Gennemgang AFL-105-6 (P2): Bo (denne uge) er fjernet i afsnit 3, så næste uge er stadig den første efter Bos gamle plads
# (Dan) – også efter en omrokering i samme uge. Derefter følger den nye rækkefølge efter Dan. (Tidligere forventede testen
# fejlagtigt den første i den nye liste.)
check(now(WED44, 4) == ['Bo', 'Dan', 'Eva', 'Anna'], f'Uge 44 Bo, 45 Dan (efter Bos gamle plads), derefter den nye rækkefølge ({now(WED44, 4)})')
try:
    postman.save(c, {'order': [ID['Eva'], ID['Anna']], 'rev': postman.rev(c)}, 'Anna', WED44); check(False, 'Rækkefølge med andre deltagere afvises')
except ValueError as e:
    check('præcis de nuværende deltagere' in str(e), 'Rækkefølgen kan ikke tilføje eller fjerne deltagere (det sker på profilen)')

print('5) Forældet kladde (409):')
old_rev = postman.rev(c)
save({'order': [ID['Anna'], ID['Eva'], ID['Dan']]}, WED44)
try:
    postman.save(c, {'order': [ID['Dan'], ID['Eva'], ID['Anna']], 'rev': old_rev}, 'Anna', WED44); check(False, 'Forældet rev afvises')
except postman.Stale:
    check(postman.order(c) == [ID['Anna'], ID['Eva'], ID['Dan']], 'Gem med forældet rev afvises (Stale → 409) – intet ændret')

print('6) Næste uge: ændringer gælder igen fra næste mandag:')
WED45 = D(2026, 11, 4)
cur45 = now(WED45, 1)[0]
save({'participant': ID['Frida'], 'on': True}, WED45)
check(now(WED45, 1) == [cur45], f'Uge 45 uændret ({cur45})')
s45 = now(WED45, 5)
check(s45[1] == N[postman.order(c)[(postman.order(c).index(ID[cur45]) + 1) % 4] - 1] and 'Frida' in s45, f'Uge 46 = efter {cur45} i den nye rækkefølge, Frida med ({s45})')

print('7) Deaktivering (fra næste mandag) og genaktivering:')
st0 = postman._state(c); p = postman.person_for(st0, WED45)
c.execute('UPDATE employees SET active=0 WHERE id=?', (p,))
postman.active_change(c, p, False, p, day=WED45)
check(now(WED45, 1) == [N[p - 1]] and N[p - 1] not in now(WED45, 6)[1:], f'Deaktiveret postmand beholder denne uge, springes over derefter ({now(WED45, 6)})')
check(p in postman.order(c), 'Deltagelsen bevares (genaktivering tager personen med igen)')
try:
    postman.preview(c, {'participant': p, 'on': False}, WED45)
    check(True, 'En deaktiveret deltager kan tages ud af rotationen')
except ValueError:
    check(False, 'En deaktiveret deltager kan tages ud af rotationen')
c.execute('UPDATE employees SET active=1 WHERE id=?', (p,))
postman.active_change(c, p, True, p, day=WED45)
check(N[p - 1] in now(WED45, 6)[1:], 'Genaktiveret deltager er med igen fra næste mandag')

print('8) Årsskifte (uge 53/1) – rotationen fortsætter:')
c.execute('DELETE FROM postman_settings'); postman.save_config(c, {'order': [ID['Anna'], ID['Bo'], ID['Carl']], 'anchor': '2026-10-19'})
s = names(postman._state(c), D(2026, 12, 21), 4)
check(s == ['Anna', 'Bo', 'Carl', 'Anna'], f'Uge 52 → 53 → 1 → 2 uden nulstilling ({s})')
save({'participant': ID['Dan'], 'on': True}, D(2026, 12, 30))
s = names(postman._state(c), D(2026, 12, 30), 3)
check(s == ['Bo', 'Carl', 'Dan'], f'Ændring i uge 53: uge 53 uændret (Bo), 2027 fortsætter efter Bo ({s})')

print('9) Ingen og én deltager (regel 7):')
c.execute('DELETE FROM postman_rotation'); c.execute('DELETE FROM postman_settings')
check(postman.current(db)['person'] is None and not postman.current(db)['configured'], 'Ingen deltagere: ingen postmand')
save({'participant': ID['Bo'], 'on': True}, WED44)
check(now(WED44, 3) == ['', 'Bo', 'Bo'], f'Første deltager: ikke denne uge (regel 2), Bo fra næste mandag og hver uge ({now(WED44, 3)})')
try:
    postman.preview(c, {'participant': ID['Bo'], 'on': True}, WED44); check(False, 'Dobbelt deltagelse afvises')
except ValueError:
    check(True, 'Samme person kan ikke tilføjes to gange')
c.execute('UPDATE employees SET active=0 WHERE id=?', (ID['Frida'],))
try:
    postman.preview(c, {'participant': ID['Frida'], 'on': True}, WED44); check(False, 'Deaktiveret kan ikke tilføjes')
except ValueError:
    check(True, 'En deaktiveret bruger kan ikke tilføjes (regel 1)')

print('10) [AFL-105-6 P2] Flere ændringer i samme uge, efter at denne uges postmand er fjernet:')
def reset(names_):
    c.execute('DELETE FROM postman_rotation'); c.execute('DELETE FROM postman_settings')
    c.execute('UPDATE employees SET active=1')
    postman.save_config(c, {'order': [ID[n] for n in names_], 'anchor': '2026-10-19'})
reset(('Anna', 'Bo', 'Carl', 'Dan'))
check(now(WED44, 2) == ['Bo', 'Carl'], 'Udgangspunkt: uge 44 Bo, 45 Carl')
save({'participant': ID['Bo'], 'on': False}, WED44)
check(now(WED44, 2) == ['Bo', 'Carl'], f'Bo fjernet: uge 44 Bo, 45 Carl ({now(WED44, 2)})')
pv = postman.preview(c, {'participant': ID['Eva'], 'on': True}, WED44)
check([w['name'] for w in pv['after'][:5]] == ['Bo', 'Carl', 'Dan', 'Eva', 'Anna'], f"Forhåndsvisning af Eva: 45 stadig Carl ({[w['name'] for w in pv['after'][:5]]})")
save({'participant': ID['Eva'], 'on': True}, WED44)
check(now(WED44, 5) == ['Bo', 'Carl', 'Dan', 'Eva', 'Anna'], f'Eva tilføjet nederst: 45 stadig Carl, gemt = forhåndsvisning ({now(WED44, 5)})')
save({'participant': ID['Anna'], 'on': False}, WED44)
check(now(WED44, 4) == ['Bo', 'Carl', 'Dan', 'Eva'], f'Anna fjernet: 45 stadig Carl ({now(WED44, 4)})')
save({'participant': ID['Carl'], 'on': False}, WED44)
check(now(WED44, 3) == ['Bo', 'Dan', 'Eva'], f'Carl (næste uges) fjernet: 45 = næste efter Bos gamle plads, som stadig deltager (Dan) ({now(WED44, 3)})')
save({'order': [ID['Eva'], ID['Dan']]}, WED44)
check(now(WED44, 3) == ['Bo', 'Dan', 'Eva'], f'Omrokering: 45 stadig Dan, derefter den nye rækkefølge ({now(WED44, 3)})')

print('11) [AFL-105-6 P2] Kombination med deaktivering:')
reset(('Anna', 'Bo', 'Carl', 'Dan'))
c.execute('UPDATE employees SET active=0 WHERE id=?', (ID['Bo'],))
postman.active_change(c, ID['Bo'], False, ID['Bo'], day=WED44)
check(now(WED44, 3) == ['Bo', 'Carl', 'Dan'], f'Denne uges postmand deaktiveret: uge 44 Bo, 45 Carl ({now(WED44, 3)})')
save({'participant': ID['Eva'], 'on': True}, WED44)
check(now(WED44, 5) == ['Bo', 'Carl', 'Dan', 'Eva', 'Anna'], f'Eva tilføjet bagefter: 45 stadig Carl ({now(WED44, 5)})')
c.execute('UPDATE employees SET active=0 WHERE id=?', (ID['Carl'],))
postman.active_change(c, ID['Carl'], False, ID['Bo'], day=WED44)
check(now(WED44, 3) == ['Bo', 'Dan', 'Eva'], f'Også Carl deaktiveret: 45 Dan ({now(WED44, 3)})')
reset(('Anna', 'Bo', 'Carl', 'Dan'))
save({'participant': ID['Bo'], 'on': False}, WED44)
c.execute('UPDATE employees SET active=0 WHERE id=?', (ID['Anna'],))
postman.active_change(c, ID['Anna'], False, ID['Bo'], day=WED44)
check(now(WED44, 3) == ['Bo', 'Carl', 'Dan'], f'Bo fjernet, derefter Anna deaktiveret: 45 stadig Carl ({now(WED44, 3)})')

print('12) [AFL-105-6 P2] En fejl i aktivitetsloggen ruller hele gemningen tilbage:')
reset(('Anna', 'Bo', 'Carl', 'Dan'))
save({'participant': ID['Eva'], 'on': True}, WED44)   # så pin og rev er sat
def snap():
    return (postman.order(c), postman._get(c, 'anchor'), postman._get(c, 'pin_week'), postman._get(c, 'pin_id'), postman.rev(c),
            c.execute("SELECT COUNT(*) FROM activity_log WHERE action='postman_changed'").fetchone()[0],
            [r[0] for r in c.execute('SELECT id FROM employees WHERE active=1 ORDER BY id')])
real_log = activity.log
def broken(*a, **k): raise sqlite3.OperationalError('test: logfejl (opdigtet)')
for label, act in (('Gem (deltager fjernet)', lambda: save({'participant': ID['Carl'], 'on': False}, WED44)),
                   ('Gem (ny rækkefølge)', lambda: save({'order': list(reversed(postman.order(c)))}, WED44)),
                   ('Deaktivering', lambda: (c.execute('UPDATE employees SET active=0 WHERE id=?', (ID['Dan'],)),
                                             postman.active_change(c, ID['Dan'], False, ID['Bo'], day=WED44)))):
    before = snap()
    c.execute('BEGIN')
    activity.log = broken
    try:
        act(); c.execute('COMMIT'); check(False, f'{label}: logfejl afbryder handlingen')
    except sqlite3.OperationalError:
        c.execute('ROLLBACK')
        check(snap() == before, f'{label}: logfejl afbryder, og rækkefølge, startuge, pin, rev, log og aktiv-status er uændrede')
    finally:
        activity.log = real_log
# En meget gammel database uden aktivitetslog gemmer stadig rotationen
db2 = os.path.abspath('tdb/postman_rotation_old.db')
for x in (db2, db2 + '-wal', db2 + '-shm'):
    if os.path.exists(x): os.remove(x)
c2 = sqlite3.connect(db2, isolation_level=None)
c2.execute('CREATE TABLE employees(id INTEGER PRIMARY KEY, display_name TEXT, initials TEXT, aliases TEXT, active INTEGER, is_admin INTEGER DEFAULT 0)')
c2.execute("INSERT INTO employees VALUES(1,'Anna','AN','[]',1,0),(2,'Bo','BO','[]',1,0)")
postman.setup(c2)
postman.save(c2, {'participant': 1, 'on': True, 'rev': postman.rev(c2)}, 'Anna', WED44)
check(postman.order(c2) == [1], 'Database helt uden aktivitetslog: rotationen gemmes uden hændelse')
c2.close()

print('13) [#115] Opdatering fra v1.36.0: rotationen bevares, også med en deaktiveret deltager:')
def old_style(names_, inactive=()):
    c.execute('DELETE FROM postman_rotation'); c.execute('DELETE FROM postman_settings'); c.execute('UPDATE employees SET active=1')
    for n in inactive: c.execute('UPDATE employees SET active=0 WHERE id=?', (ID[n],))
    postman.save_config(c, {'order': [ID[n] for n in names_], 'anchor': '2026-10-19'})   # som v1.36.0 gemte den (ingen pin, ingen rev)
def old_schedule(day, n=4):   # sådan regnede v1.36.0: ALLE i rækkefølgen tæller med
    ids, a = postman.order(c), postman.anchor(c)
    return [N[ids[postman.index_for(day + datetime.timedelta(days=7 * k), a, len(ids))] - 1] for k in range(n)]
old_style(('Anna', 'Bo', 'Carl', 'Dan'))
before = old_schedule(WED44)
check(postman.migrate_from_old(c, WED44) and now(WED44, 4) == before, f'Alle aktive: planen er uændret efter opdateringen ({before} → {now(WED44, 4)})')
nlog = c.execute("SELECT COUNT(*) FROM activity_log WHERE action='postman_changed'").fetchone()[0]
old_style(('Anna', 'Bo', 'Carl', 'Dan'), inactive=('Anna',))
before = old_schedule(WED44)
check(before[0] == 'Bo' and now(WED44, 1) == ['Carl'], f'Udgangspunkt: v1.36.0 viser Bo i uge 44 – uden overførsel ville v1.36.1 vise Carl ({before}, {now(WED44, 1)})')
check(postman.migrate_from_old(c, WED44), 'Overførslen kører én gang for data fra før v1.36.1')
check(now(WED44, 4) == ['Bo', 'Carl', 'Dan', 'Bo'], f'Uge 44 stadig Bo (regel 2); fra næste mandag kun aktive: 45 Carl, 46 Dan, 47 Bo ({now(WED44, 4)})')
ev = c.execute("SELECT reason,actor_kind,old_value,new_value FROM activity_log WHERE action='postman_changed' ORDER BY id DESC LIMIT 1").fetchone()
check(c.execute("SELECT COUNT(*) FROM activity_log WHERE action='postman_changed'").fetchone()[0] == nlog + 1 and 'v1.36.1' in ev[0] and ev[1] == 'system',
      'Ændringen af de kommende uger logges én gang som systemhændelse med årsag')
# Gennemgang AFL-116-2 (P2): loggens før = den plan, v1.36.0 faktisk viste (alle tæller med); efter = v1.36.1-planen
check(json.loads(ev[2]) == ['Bo', 'Carl', 'Dan', 'Anna', 'Bo', 'Carl', 'Dan', 'Anna'], f'Loggens før-plan er v1.36.0-planen for uge 44–51 ({ev[2]})')
check(json.loads(ev[3]) == ['Bo', 'Carl', 'Dan', 'Bo', 'Carl', 'Dan', 'Bo', 'Carl'], f'Loggens efter-plan er v1.36.1-planen for uge 44–51 ({ev[3]})')
s1 = now(WED44, 6); n1 = c.execute("SELECT COUNT(*) FROM activity_log WHERE action='postman_changed'").fetchone()[0]
check(not postman.migrate_from_old(c, WED44) and now(WED44, 6) == s1 and
      c.execute("SELECT COUNT(*) FROM activity_log WHERE action='postman_changed'").fetchone()[0] == n1, 'Anden opstart ændrer intet og logger intet')
old_style(('Anna', 'Bo', 'Carl', 'Dan'), inactive=('Anna',))   # logfejl: hele overførslen og markeringen rulles tilbage
snap = lambda: (postman.order(c), [postman._get(c, k) for k in ('anchor', 'pin_week', 'pin_id', 'rev', postman.MIGRATED_KEY)],
                c.execute("SELECT COUNT(*) FROM activity_log").fetchone()[0])
b0 = snap(); real_log = activity.log
def broken(*a, **k): raise sqlite3.OperationalError('test: logfejl (opdigtet)')
c.execute('BEGIN'); activity.log = broken
try:
    postman.migrate_from_old(c, WED44); c.execute('COMMIT'); check(False, 'Logfejl afbryder overførslen')
except sqlite3.OperationalError:
    c.execute('ROLLBACK'); check(snap() == b0, 'Logfejl: overførsel, markering og log rulles tilbage (næste opstart prøver igen)')
finally:
    activity.log = real_log
check(postman.migrate_from_old(c, WED44) and now(WED44, 1) == ['Bo'], 'Næste opstart gennemfører overførslen')
c.execute('DELETE FROM postman_rotation'); c.execute('DELETE FROM postman_settings'); c.execute('UPDATE employees SET active=1')
save({'participant': ID['Carl'], 'on': True}, WED44)          # v1.36.1-data (pin sat) uden markering: røres ikke
c.execute("DELETE FROM postman_settings WHERE key=?", (postman.MIGRATED_KEY,))
s1 = (postman.order(c), postman._get(c, 'anchor'), postman._get(c, 'pin_week'), postman._get(c, 'pin_id'))
postman.migrate_from_old(c, WED44)
check((postman.order(c), postman._get(c, 'anchor'), postman._get(c, 'pin_week'), postman._get(c, 'pin_id')) == s1, 'Data, der allerede følger v1.36.1 (med pin), røres ikke')
c.execute('DELETE FROM postman_rotation'); c.execute('DELETE FROM postman_settings')
check(not postman.migrate_from_old(c, WED44) and postman.current(db)['person'] is None, 'Ny installation uden deltagere: intet ændres')

print('RESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
