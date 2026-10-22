"""v1.22.0 (TODO 28): status og kommentar ændret i programmet vinder over PMC-arket. Kun opdigtede data.
Kør fra repo-roden: python tests/override_test.py"""
import os, sys, sqlite3, datetime
sys.path.insert(0, os.path.abspath('.'))
import pmc, renewal, ccwr_lines, home

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/override.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
pmc.setup(db); ccwr_lines.setup(db); renewal.setup(db); home.setup(db)
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg); fails.append(msg) if not ok else None
EXP = (datetime.date.today() + datetime.timedelta(days=40)).strftime('%d-%m-%Y')

def item(n, status='', comment='', customer='TESTKUNDE ALFA A/S'):
    return {'row_number': n, 'customer': customer, 'product': 'C9300-48P', 'serial': 'FOCT%04d' % n, 'instance': str(7000 + n), 'service': 'SNT',
            'expiry': EXP, 'owner': 'ANDA', 'customer_status': status, 'comment': comment, 'opportunity': '667', 'selection': 'Tilvalgt'}
def imp(items):
    st = {}
    pmc.save_import(db, 'pmc.xlsx', items, {}, st)
    return st
def row(n):
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        return dict(c.execute('SELECT * FROM pmc_rows WHERE instance=?', (str(7000 + n),)).fetchone())

print('1) Udgangspunkt:')
imp([item(1, 'Tilbud sendt'), item(2), item(3, 'Afventer kunden'), item(4, 'Tilbud sendt'), item(5), item(6, '', 'Ring i maj')])
# en rettelse fra før v1.22.0 (ingen forrang): ligger kun i pmc_edits
with sqlite3.connect(db) as c:
    k4 = pmc._line_key(c, row(4)['id'])
    c.execute("INSERT INTO pmc_edits(line_key,customer_status,changed) VALUES(?,?,?)", (k4, 'Afventer salg', '2026-10-01T10:00:00'))
    c.execute("UPDATE pmc_rows SET customer_status='Afventer salg' WHERE id=?", (row(4)['id'],))
pmc.update_line(db, row(1)['id'], 'customer_status', 'Booket')
pmc.update_line(db, row(1)['id'], 'comment', 'Aftalt med kunden')
pmc.update_line(db, row(2)['id'], 'customer_status', 'Afventer salg')
pmc.update_line(db, row(5)['id'], 'customer_status', 'Tilbud sendt')
pmc.update_line(db, row(6)['id'], 'comment', 'Ring i juni')
with sqlite3.connect(db) as c:
    n_ov = c.execute('SELECT COUNT(*) FROM field_overrides').fetchone()[0]
    ev0 = c.execute('SELECT COUNT(*) FROM pmc_status_events').fetchone()[0]
    edits0 = c.execute('SELECT COUNT(*) FROM pmc_edits').fetchone()[0]
check(n_ov == 5, f'Hver ændring i programmet registreres pr. felt ({n_ov})')

print('2) Nyt PMC-ark:')
st = imp([item(1, 'Afventer kunden', 'Excel-kommentar', customer='TESTKUNDE ALFA ApS'),  # kundenavn ændret i arket
          item(2, ''), item(3, 'Kunden har fravalgt'), item(4, 'Booket til EOS'), item(5, 'Tilbud sendt'), item(6, 'Udbud', '')])
r1, r2, r3, r4, r5, r6 = (row(n) for n in range(1, 7))
check(r1['customer_status'] == 'Booket' and r1['comment'] == 'Aftalt med kunden', 'Status og kommentar ændret i programmet beholdes, selv om arket siger noget andet')
check(r1['xl_status'] == 'Afventer kunden' and r1['xl_comment'] == 'Excel-kommentar', 'Arkets egne værdier gemmes til visning')
check(r2['customer_status'] == 'Afventer salg', 'Tom celle i arket overskriver ikke programmets værdi')
check(r3['customer_status'] == 'Kunden har fravalgt', 'Felt, der ikke er ændret i programmet, følger stadig PMC-arket')
check(r4['customer_status'] == 'Booket til EOS', 'Ældre rettelse (før v1.22.0) får IKKE forrang – udfyldt felt i arket vinder som hidtil')
check(r5['customer_status'] == 'Tilbud sendt', 'Samme værdi i arket og programmet: værdien står')
check(r6['customer_status'] == 'Udbud' and r6['comment'] == 'Ring i juni', 'Kun kommentaren har forrang – status følger arket')
check(st.get('local_kept') == 5 and st.get('local_differs') == 2, f"Import-opgørelse: {st.get('local_kept')} beholdt, {st.get('local_differs')} med anden værdi i arket")
with sqlite3.connect(db) as c:
    ok_key = c.execute('SELECT COUNT(*) FROM field_overrides WHERE line_key LIKE ?', ('TESTKUNDE ALFA ApS|%',)).fetchone()[0]
    ev1 = c.execute("SELECT COUNT(*) FROM pmc_status_events WHERE source='import' AND line_key LIKE ?", ('%|' + str(7001),)).fetchone()[0]
check(ok_key == 2, 'Ændret kundenavn i arket: forrangen følger med linjen (instansnummer)')
check(ev1 == 0, 'Ingen falsk statusændring for linjer, hvor programmet har forrang')

print('3) Visning:')
with sqlite3.connect(db) as c:
    info = pmc.override_info(c, [r1['id'], r2['id'], r3['id'], r5['id'], r6['id']])
check(info[r1['id']]['customer_status'] == {'local': True, 'pmc': 'Afventer kunden', 'differs': True}, 'Mærke: programmets status har forrang og arket siger "Afventer kunden"')
check(info[r2['id']]['customer_status']['differs'] is False and info[r5['id']]['customer_status']['differs'] is False, 'Intet "Excel: …"-mærke, når arket er tomt eller ens')
check(r3['id'] not in info and 'customer_status' not in info[r6['id']], 'Felter uden forrang har intet mærke')

print('4) Ophæves aldrig automatisk:')
imp([item(1, 'Booket', 'Aftalt med kunden', customer='TESTKUNDE ALFA ApS'), item(2), item(3), item(4), item(5), item(6)])
with sqlite3.connect(db) as c:
    still = c.execute("SELECT COUNT(*) FROM field_overrides WHERE line_key LIKE ?", ('%|7001',)).fetchone()[0]
    info = pmc.override_info(c, [row(1)['id']])
check(still == 2 and info[row(1)['id']]['customer_status']['differs'] is False, 'Arket viser nu samme værdi: mærket forsvinder, men forrangen bevares')
imp([item(1, 'Tilbud sendt', '', customer='TESTKUNDE ALFA ApS'), item(2), item(3), item(4), item(5), item(6)])
check(row(1)['customer_status'] == 'Booket', 'Næste ark med en anden værdi: programmets værdi står stadig')

print('5) Følg PMC-arket igen:')
r = row(1)
done = pmc.follow_pmc(db, r['id'], 'customer_status')
r = row(1)
check(done == ['customer_status'] and r['customer_status'] == 'Tilbud sendt' and r['comment'] == 'Aftalt med kunden', 'Status følger arket igen; kommentaren beholder forrang')
with sqlite3.connect(db) as c:
    fev = c.execute("SELECT COUNT(*) FROM pmc_status_events WHERE source='follow_pmc'").fetchone()[0]
check(fev == 1, 'Skiftet registreres i statushistorikken')
imp([item(1, 'Afventer kunden', 'Ny Excel-kommentar', customer='TESTKUNDE ALFA ApS'), item(2), item(3), item(4), item(5), item(6)])
check(row(1)['customer_status'] == 'Afventer kunden' and row(1)['comment'] == 'Aftalt med kunden', 'Efter "Følg PMC": arket vinder igen for status; kommentar har stadig forrang')
pmc.follow_pmc(db, row(2)['id'])  # arket er tomt for linje 2
check(row(2)['customer_status'] == 'Afventer salg', 'Følg PMC, hvor arket er tomt: værdien beholdes (tom celle overskriver aldrig)')
imp([item(1, 'Afventer kunden', 'x', customer='TESTKUNDE ALFA ApS'), item(2, 'Udbud'), item(3), item(4), item(5), item(6)])
check(row(2)['customer_status'] == 'Udbud', '… og næste udfyldte værdi i arket vinder')

print('6) Fornyelsesoverblikket:')
renewal.rebuild(db, force=True)
res = renewal.search(db, {'view': 'all'})
rows = {x['instance']: x for x in res['rows']}
check(rows['7001'].get('ov', {}).get('comment', {}).get('local') is True, 'Overblikket viser mærket for felter med programmets forrang')
renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'build': res['build'], 'rids': [rows['7003']['rid']], 'field': 'customer_status', 'value': 'Afventer salg'})   # #63: Booket låser nu linjen – testen handler om noget andet, så en åben status bruges
imp([item(1, 'Afventer kunden', 'x', customer='TESTKUNDE ALFA ApS'), item(2, 'Udbud'), item(3, 'Tilbud sendt'), item(4), item(5), item(6)])
check(row(3)['customer_status'] == 'Afventer salg', 'Status sat i Fornyelsesoverblikket har også forrang ved nyt PMC-ark')
res = renewal.search(db, {'view': 'all'})
rows = {x['instance']: x for x in res['rows']}
check(rows['7003']['customer_status'] == 'Afventer salg' and rows['7003']['ov']['customer_status']['differs'] is True, 'Overblikket viser "Excel: Tilbud sendt" ved linjen')
out = renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'build': res['build'], 'rids': [rows['7003']['rid'], rows['7001']['rid']], 'action': 'follow_pmc', 'field': ''})
res = renewal.search(db, {'view': 'all'})
rows = {x['instance']: x for x in res['rows']}
check(out['updated'] == 2 and rows['7003']['customer_status'] == 'Tilbud sendt' and 'ov' not in rows['7003'] and 'ov' not in rows['7001'],
      'Massehandling "Følg PMC-arket igen" i overblikket ophæver forrangen og viser arkets værdi')
try:
    renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'rids': [rows['7003']['rid']], 'action': 'follow_pmc'}); check(False, 'Følg PMC kræver udgavenummer')
except renewal.Stale:
    check(True, 'Følg PMC kræver også udgavenummer')

print('7) Intet slettes:')
with sqlite3.connect(db) as c:
    edits1 = c.execute('SELECT COUNT(*) FROM pmc_edits').fetchone()[0]
check(edits1 == edits0 + 1, f'Programmets egne rettelser er bevaret ({edits0} -> {edits1}, +1 for linje 3)')

print('8) Tvetydige og kolliderende nøgler:')
def items_with(extra):
    return [item(1, 'Afventer kunden', 'x', customer='TESTKUNDE ALFA ApS'), item(2, 'Udbud'), item(3, 'Tilbud sendt'), item(4), item(5), item(6)] + extra
imp(items_with([item(11, customer='TESTKUNDE BETA A/S')]))
pmc.update_line(db, row(11)['id'], 'customer_status', 'Booket')
with sqlite3.connect(db) as c:
    k11 = pmc._line_key(c, row(11)['id'])
# samme instansnummer på to nye linjer med nye kundenavne -> rettelsen må ikke lægges på nogen af dem
dup = [item(11, 'Tilbud sendt', customer='TESTKUNDE GAMMA A/S'), dict(item(11, 'Afventer kunden', customer='TESTKUNDE DELTA A/S'), serial='FOCX9999')]
st = imp(items_with(dup))
with sqlite3.connect(db) as c:
    vals = sorted(r[0] for r in c.execute("SELECT customer_status FROM pmc_rows WHERE instance='7011'"))
    kept_edit = c.execute('SELECT customer_status FROM pmc_edits WHERE line_key=?', (k11,)).fetchone()
    kept_ov = c.execute('SELECT value FROM field_overrides WHERE line_key=? AND field=?', (k11, 'customer_status')).fetchone()
check(vals == ['Afventer kunden', 'Tilbud sendt'], f'Samme instansnummer på to linjer: programmets status lægges ikke på nogen af dem ({vals})')
check(st.get('edits_ambiguous') == 1, f"Importen melder 1 rettelse, der kræver afklaring ({st.get('edits_ambiguous')})")
check(kept_edit and kept_edit[0] == 'Booket' and kept_ov and kept_ov[0] == 'Booket', 'Rettelse og forrang bevares uændret til senere')
st = imp(items_with([item(11, 'Tilbud sendt', customer='TESTKUNDE GAMMA A/S')]))
check(row(11)['customer_status'] == 'Booket' and st.get('edits_ambiguous') == 0, 'Når nummeret igen er entydigt, lægges rettelsen på igen')
# kollision: to linjer med samme instans og hver sin rettelse; næste ark har kun den ene
imp(items_with([item(12, customer='TESTKUNDE BETA A/S'), dict(item(12, customer='TESTKUNDE EPSILON A/S'), serial='FOCX8888')]))
with sqlite3.connect(db) as c:
    c.row_factory = sqlite3.Row
    r12 = [dict(x) for x in c.execute("SELECT * FROM pmc_rows WHERE instance='7012' ORDER BY customer")]
pmc.update_line(db, r12[0]['id'], 'customer_status', 'Booket')        # BETA
pmc.update_line(db, r12[1]['id'], 'customer_status', 'Afventer salg')  # EPSILON
with sqlite3.connect(db) as c:
    kb, ke = pmc._line_key(c, r12[0]['id']), pmc._line_key(c, r12[1]['id'])
st = imp(items_with([dict(item(12, 'Udbud', customer='TESTKUNDE EPSILON A/S'), serial='FOCX8888')]))
with sqlite3.connect(db) as c:
    now = c.execute("SELECT customer_status FROM pmc_rows WHERE instance='7012'").fetchone()[0]
    both = {k: c.execute('SELECT value FROM field_overrides WHERE line_key=?', (k,)).fetchone() for k in (kb, ke)}
check(now == 'Afventer salg', 'Præcis nøgle vinder: linjen får sin egen lokale status (ikke den anden linjes)')
check(both[kb] and both[kb][0] == 'Booket' and both[ke][0] == 'Afventer salg', 'Den anden linjes lokale ændring er bevaret – intet overskrevet')
with sqlite3.connect(db) as c:
    c.execute("INSERT INTO pmc_edits(line_key,customer_status,changed) VALUES('TESTKUNDE ZETA A/S|C9300-48P|FOCT0013|7013','Booket','x')")
    c.execute("INSERT INTO field_overrides(line_key,field,value,changed) VALUES('TESTKUNDE ZETA A/S|C9300-48P|FOCT0013|7013','customer_status','Booket','x')")
    c.execute("INSERT INTO field_overrides(line_key,field,value,changed) VALUES('TESTKUNDE ETA A/S|C9300-48P|FOCT0013|7013','comment','Ny note','x')")
st = imp(items_with([item(13, 'Udbud', customer='TESTKUNDE ETA A/S')]))
with sqlite3.connect(db) as c:
    old = c.execute("SELECT COUNT(*) FROM field_overrides WHERE line_key LIKE 'TESTKUNDE ZETA%'").fetchone()[0]
    new = c.execute("SELECT field,value FROM field_overrides WHERE line_key LIKE 'TESTKUNDE ETA%'").fetchall()
check(old == 1 and new == [('comment', 'Ny note')] and st.get('edits_rekey_blocked') == 1,
      'Ny nøgle har allerede en lokal ændring: den gamle flyttes ikke ind over den (begge bevares, meldes)')

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
