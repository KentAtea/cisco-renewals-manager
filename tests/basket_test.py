"""v1.31.0 (#59, første kodeleverance): fornyelseskurve – oprettelse, numre, I gang med statusforrang, flere kurve, flytning,
gentagne kald, rollback ved logfejl, nye perioder og historisk resultat, aktivitetslog og ens kategorisering.
Uden server. Kun opdigtede data (TESTKUNDE, Anna/Bo/Carl). Kør fra repo-roden: python tests/basket_test.py"""
import os, sys, io, json, re, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, statuses, ccwr_lines, pmc, renewal, users, quote_sync, periods, activity, baskets

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/basket_test.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
INST = lambda n: str(880100 + n)

HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def dmy(d): return d.strftime('%d-%b-%Y')
def svc(n, end, acct='992', name='TESTKUNDE TAU A/S', mm='Major'):
    return {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '7%07d' % n, 'Status': 'ACTIVE', 'End Date': dmy(end) if end else '',
            'PAK/Serial Number': 'FOCT%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
            'End Customer ID': acct, 'End Customer Name': name, 'Item Type': 'CHASSIS', 'Major/Minor': mm, 'Quantity': '1'}
END = {n: T + datetime.timedelta(days=60 + n) for n in range(1, 13)}
def ccwr(ends):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, n in enumerate(sorted(ends)):
        ws.write_row(5 + i, 0, [svc(n, ends[n], acct='993' if n in (11, 12) else '992', name='TESTKUNDE TAU DRIFT ApS' if n in (11, 12) else 'TESTKUNDE TAU A/S').get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
ccwr(END)
# PMC-arket: linje 1-6. Linje 6 er fravalgt i Navision (Servicetilstand). Linje 2 har status Booket, linje 3 Kunden har
# fravalgt, linje 5 en skreven åben status (Afventer kunden). 7-12 er ikke i PMC.
ST = {2: 'Booket', 3: 'Kunden har fravalgt', 5: 'Afventer kunden'}
pmc.save_import(db, 'pmc.xlsx', [{'row_number': n, 'customer': 'TESTKUNDE TAU A/S', 'product': 'C9300-48P', 'serial': 'FOCT%04d' % n, 'instance': INST(n),
                                  'service': 'SNT', 'expiry': END[n].strftime('%d-%m-%Y'), 'owner': 'Bo', 'customer_status': ST.get(n, ''), 'comment': '',
                                  'opportunity': str(100 * n), 'selection': 'Fravalgt' if n == 6 else 'Tilvalgt', 'offer': ''} for n in range(1, 7)], {}, {})
renewal.rebuild(db, force=True)

def search(**kw):
    a = {'q': 'TESTKUNDE TAU'}; a.update(kw)
    return renewal.search(db, a)
def rows():
    return {r['instance']: r for r in search()['rows']}
def rids(*ns):
    R = rows(); return [R[INST(n)]['rid'] for n in ns]
def build():
    return search()['build']
def move(ns, target, remove_from=(), confirm=True, actor='Anna', token=None):
    d = {'source': 'overview', 'rids': rids(*ns), 'build': build(), 'target': target, 'remove_from': list(remove_from), 'confirm': confirm}
    if token: d['token'] = token
    return baskets.move(db, d, actor)
def nlog():
    with sqlite3.connect(db) as c: return c.execute('SELECT COUNT(*) FROM activity_log').fetchone()[0]
def ncount(sql, *a):
    with sqlite3.connect(db) as c: return c.execute(sql, a).fetchone()[0]
def bid(number):
    with sqlite3.connect(db) as c: return c.execute('SELECT id FROM baskets WHERE number=?', (number,)).fetchone()[0]
def members(number):
    with sqlite3.connect(db) as c:
        return {r[0]: r[1] for r in c.execute("SELECT l.instance,l.id FROM basket_lines l JOIN baskets b ON b.id=l.basket_id WHERE b.number=? AND l.removed_at=''", (number,))}
def status_of(n):
    return rows()[INST(n)]['customer_status']


def age_gone(inst):
    """#260: en forsvundet linje bliver i overblikket i 12 måneder efter slutdatoen. Testen simulerer, at slutdatoen er over 12
    måneder gammel, så linjen forlader overblikket (og kurven viser "Findes ikke længere i overblikket" som før #260)."""
    old = (datetime.date.today() - datetime.timedelta(days=400)).isoformat()
    renewal.rebuild(db)
    with sqlite3.connect(db) as c:
        gone = c.execute("SELECT COUNT(*) FROM renewal_rows WHERE instance=? AND COALESCE(gone,'')<>''", (inst,)).fetchone()[0]
        c.execute('UPDATE ccwr_lines SET end_date_iso=? WHERE instance=? AND in_latest=0', (old, inst))
    renewal.rebuild(db, force=True)
    return gone

print('1) Opret kurv fra markerede linjer – plan først, intet gemmes før bekræftelse:')
before = nlog()
p = move([1, 4, 7], {'new': {'name': 'TESTKUNDE TAU – switche'}}, confirm=False)
check(p.get('dry_run') and p['plan']['add'] == 3 and p['plan']['target'] == '(ny gentegningskladde)', 'Planen viser 3 linjer, der tilføjes til en ny kurv')
check(ncount('SELECT COUNT(*) FROM baskets') == 0 and nlog() == before, 'Planen gemmer intet (ingen kurv, ingen hændelser)')
r1 = move([1, 4, 7], {'new': {'name': 'TESTKUNDE TAU – switche'}}, token='tok-1')
check(r1['target'] == 'GK-00001' and r1['created'] and r1['added_now'] == 3, 'Første kurv får nummeret GK-00001 og 3 linjer')
R = rows()
check(all(R[INST(n)]['status_cat_key'] == 'in_progress' and R[INST(n)]['treatment'] == 'I gentegningskladde' for n in (1, 4, 7)),
      'Linjerne er I gang med behandlingen "I gentegningskladde"')
check(all(R[INST(n)]['customer_status'] == '' and R[INST(n)]['derived_status'] == '' for n in (1, 4, 7)), 'Ingen status skrives, og intet afledt "Tilbud sendt"')
check([b['number'] for b in R[INST(1)]['baskets']] == ['GK-00001'], 'Linjen viser sin kurvreference')
check(ncount("SELECT COUNT(*) FROM renewal_edits WHERE customer_status IS NOT NULL AND customer_status<>''") == 0 and
      ncount("SELECT COUNT(*) FROM field_overrides") == 0, 'Ingen statusrettelse eller forrang over PMC-arket registreret')

print('2) Nummerering: GK- + fem cifre, fortløbende, aldrig genbrug, kan ikke slettes:')
r2 = move([8], {'new': {'name': 'Anden kurv'}})
check(r2['target'] == 'GK-00002' and re.fullmatch(r'GK-\d{5}', r2['target']), 'Næste kurv er GK-00002')
try:
    with sqlite3.connect(db) as c: c.execute("DELETE FROM baskets WHERE number='GK-00002'")
    deleted = True
except sqlite3.DatabaseError:
    deleted = False
check(not deleted and ncount("SELECT COUNT(*) FROM baskets WHERE number='GK-00002'") == 1, 'En kurv kan ikke slettes (databasen afviser det)')
try:
    with sqlite3.connect(db) as c: c.execute("DELETE FROM basket_lines")
    deleted = True
except sqlite3.DatabaseError:
    deleted = False
check(not deleted, 'Kurvtilknytninger kan ikke slettes')
try:
    with sqlite3.connect(db) as c: c.execute("UPDATE baskets SET number='GK-00009' WHERE number='GK-00002'")
    changed = True
except sqlite3.DatabaseError:
    changed = False
check(not changed, 'Et kurvnummer kan ikke ændres bagefter')
again = move([9], {'new': {'name': 'TESTKUNDE TAU – switche'}}, token='tok-1')
check(again['target'] == 'GK-00001' and not again['created'], 'Gentaget oprettelse (dobbeltklik, samme token) giver ikke en ny kurv')
check(INST(9) in members('GK-00001'), 'Linjerne fra det gentagne kald lægges i den samme kurv')
check(baskets.fmt(42) == 'GK-00042' and baskets.fmt(99999) == 'GK-99999', 'Formatet er altid fem cifre')

print('3) Statusforrang – kurven giver kun I gang, når der ikke er en stærkere status:')
move([2, 3, 5, 6], {'basket_id': bid('GK-00001')})
R = rows()
check(R[INST(2)]['status_cat_key'] == 'booked', 'Booket (skreven status) vinder over kurven')
check(R[INST(3)]['status_cat_key'] == 'declined', 'Kunden har fravalgt vinder over kurven')
check(R[INST(6)]['status_cat_key'] == 'declined', 'Servicetilstand Fravalgt (Navision) vinder over kurven')
check(R[INST(5)]['status_cat_key'] == 'in_progress' and R[INST(5)]['customer_status'] == 'Afventer kunden', 'En skreven åben status bevares (I gang)')
check(all(status_of(n) == ST[n] for n in ST), 'Kurven har ikke ændret nogen status')

print('4) Flere kurve – ⚠ og øvrige numre:')
move([1], {'basket_id': bid('GK-00002')})
R = rows()
check([b['number'] for b in R[INST(1)]['baskets']] == ['GK-00001', 'GK-00002'], 'Linjen ligger i to kurve og viser begge numre')
d1 = baskets.detail(db, bid('GK-00001'))
l1 = next(x for x in d1['lines'] if x['instance'] == INST(1))
check(l1['other_baskets'] == ['GK-00002'], 'Kurvsiden viser de øvrige kurve for linjen (til ⚠ og musen over)')

print('5) Flytning fra overblikket – ingen kilde valgt på forhånd, opsummering før bekræftelse:')
move([1], {'basket_id': bid('GK-00002')})   # allerede der
r3 = move([10], {'new': {'name': 'Tredje kurv'}})   # GK-00003
p = move([1], {'basket_id': bid('GK-00003')}, confirm=False)['plan']
check(sorted(e['number'] for e in p['existing']) == ['GK-00001', 'GK-00002'], 'Planen viser de kurve, linjen allerede ligger i')
check(p['remove'] == {} and p['keep'] == {'GK-00001': 1, 'GK-00002': 1} and p['add'] == 1, 'Uden aktivt valg fjernes ingenting (alt bevares)')
p = move([1], {'basket_id': bid('GK-00003')}, remove_from=[bid('GK-00001')], confirm=False)['plan']
check(p['remove'] == {'GK-00001': 1} and p['keep'] == {'GK-00002': 1} and p['add'] == 1, 'Med valgt kilde: fjernes fra GK-00001, bevares i GK-00002, tilføjes til GK-00003')
n0 = nlog()
r = move([1], {'basket_id': bid('GK-00003')}, remove_from=[bid('GK-00001')])
check(r['added_now'] == 1 and r['removed_now'] == 1, 'Flytningen udføres')
check(INST(1) not in members('GK-00001') and INST(1) in members('GK-00002') and INST(1) in members('GK-00003'),
      'Linjen er fjernet fra GK-00001, bevaret i GK-00002 og lagt i GK-00003')
check(status_of(1) == '' and rows()[INST(1)]['status_cat_key'] == 'in_progress', 'Flytning er ikke et kundefravalg (ingen status)')
check(nlog() - n0 == 3, 'Flytningen er logget: fjernet (GK-00001), lagt i (GK-00003) og flyttet (linjen)')

print('6) Målet har allerede linjen + gentagne kald:')
n0 = nlog()
r = move([1], {'basket_id': bid('GK-00003')}, remove_from=[bid('GK-00001')])
check(r['added_now'] == 0 and r['removed_now'] == 0 and r['already'] == 1, 'Gentaget flytning ændrer intet (linjen ligger allerede i målet)')
check(nlog() == n0, 'Gentaget kald skriver ingen falske hændelser i loggen')
check(ncount("SELECT COUNT(*) FROM basket_lines WHERE instance=? AND basket_id=? AND removed_at=''", INST(1), bid('GK-00003')) == 1,
      'Ingen dobbelt tilknytning i samme kurv')

print('7) Flytning fra en bestemt kurv fjerner kun fra den kurv:')
m = members('GK-00002')
r = baskets.move(db, {'source': 'basket', 'basket_id': bid('GK-00002'), 'member_ids': [m[INST(1)]], 'target': {'basket_id': bid('GK-00001')}, 'confirm': True}, 'Bo')
check(INST(1) not in members('GK-00002') and INST(1) in members('GK-00001') and INST(1) in members('GK-00003'),
      'Fjernet fra GK-00002, lagt i GK-00001 – GK-00003 er urørt')
try:
    baskets.move(db, {'source': 'basket', 'basket_id': bid('GK-00001'), 'member_ids': [members('GK-00001')[INST(1)]], 'target': {'basket_id': bid('GK-00001')}, 'confirm': True}, 'Bo')
    same = False
except ValueError:
    same = True
check(same, 'Flytning til samme kurv afvises')

print('8) Rollback ved fejl i aktivitetsloggen:')
nb, nl, nlg = ncount('SELECT COUNT(*) FROM baskets'), ncount('SELECT COUNT(*) FROM basket_lines'), nlog()
orig = activity.log
calls = {'n': 0}
def boom(*a, **k):
    calls['n'] += 1
    if calls['n'] == 3: raise RuntimeError('logfejl (test)')
    return orig(*a, **k)
activity.log = boom
try:
    move([11, 12], {'new': {'name': 'Skal rulles tilbage'}}, remove_from=[])
    raised = False
except RuntimeError:
    raised = True
finally:
    activity.log = orig
check(raised, 'Fejlen i loggen stopper handlingen')
check(ncount('SELECT COUNT(*) FROM baskets') == nb and ncount('SELECT COUNT(*) FROM basket_lines') == nl and nlog() == nlg,
      'Alt er rullet tilbage: ingen kurv, ingen tilknytninger, ingen hændelser')
r = move([11, 12], {'new': {'name': 'TESTKUNDE TAU DRIFT'}})
check(r['target'] == 'GK-00004', 'Nummeret fra den mislykkede handling blev ikke brugt – næste kurv er GK-00004')
calls['n'] = 0
activity.log = boom
try:
    move([11], {'basket_id': bid('GK-00003')}, remove_from=[bid('GK-00004')])
except RuntimeError:
    pass
finally:
    activity.log = orig
check(INST(11) in members('GK-00004') and INST(11) not in members('GK-00003'), 'En flytning, der fejler i loggen, efterlader linjen uændret')

print('9) Fjern fra kurv – aldrig et kundefravalg:')
before_st = status_of(7)
m = members('GK-00001')
r = baskets.remove(db, {'basket_id': bid('GK-00001'), 'member_ids': [m[INST(7)]], 'confirm': True}, 'Anna')
R = rows()
check(r['removed_now'] == 1 and R[INST(7)]['customer_status'] == before_st == '' and R[INST(7)]['status_cat_key'] == 'none',
      'Linjen er fjernet, ingen status skrevet, og den falder tilbage til Ikke behandlet')
check(R[INST(7)]['baskets'] == [], 'Linjen viser ikke længere kurven')
check(ncount("SELECT COUNT(*) FROM basket_lines WHERE instance=? AND removed_at<>'' AND removed_by='Anna'", INST(7)) == 1,
      'Tilknytningen er bevaret som fjernet (tid, person og årsag) – intet slettet')
r = baskets.remove(db, {'basket_id': bid('GK-00001'), 'member_ids': [m[INST(7)]], 'confirm': True}, 'Anna')
check(r['removed_now'] == 0, 'Gentaget fjernelse ændrer intet')

print('10) Ny Cisco-periode – gamle tilknytninger aktiveres ikke, og deres resultat bevares:')
# Linje 4: sæt Booket i den nuværende periode. Linje 8 (GK-00002): ingen status. Linje 10 (GK-00003): lille datoændring.
renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'rids': rids(4), 'field': 'customer_status', 'value': 'Booket', 'build': build()})
check(status_of(4) == 'Booket', 'Linje 4 er Booket i den nuværende periode')
NEW = dict(END); NEW[4] = END[4] + datetime.timedelta(days=365); NEW[8] = END[8] + datetime.timedelta(days=365); NEW[10] = END[10] + datetime.timedelta(days=10)
ccwr(NEW)
renewal.rebuild(db, force=True)
R = rows()
check(R[INST(4)]['customer_status'] == '' and R[INST(4)]['status_cat_key'] == 'none' and R[INST(4)]['baskets'] == [],
      'Ny periode: linje 4 er åben igen og tæller ikke som I gang via den gamle kurv')
check(R[INST(8)]['status_cat_key'] == 'none' and R[INST(8)]['baskets'] == [], 'Ny periode: linje 8 er ikke I gang via den gamle kurv')
check(R[INST(10)]['status_cat_key'] == 'in_progress' and [b['number'] for b in R[INST(10)]['baskets']] == ['GK-00003'],
      'En ændring på 10 dage er samme periode – linje 10 er stadig i kurven')
d1 = baskets.detail(db, bid('GK-00001'))
l4 = next(x for x in d1['lines'] if x['instance'] == INST(4))
check(l4['state'] == 'history' and l4['history_status'] == 'Booket' and l4['period'] == END[4].isoformat(),
      'Kurven viser den tidligere periode med det tidligere resultat (Booket fra periodehistorikken)')
check(str(NEW[4]) in l4['note'], 'Aktuel slutdato hos Cisco vises adskilt fra kurvens periode')
d2 = baskets.detail(db, bid('GK-00002'))
l8 = next(x for x in d2['lines'] if x['instance'] == INST(8))
check(l8['state'] == 'history' and not l8['history_known'] and l8['history_source'].startswith('Ukendt'),
      'Uden registreret resultat vises "Ukendt – ikke registreret" (næste periodes status bruges ikke)')
check(d1['counts']['history'] >= 1, 'Kurvens optælling tæller tidligere fornyelser for sig')
renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'rids': rids(4), 'field': 'customer_status', 'value': 'Kunden har fravalgt', 'build': build()})
d1 = baskets.detail(db, bid('GK-00001'))
l4 = next(x for x in d1['lines'] if x['instance'] == INST(4))
check(l4['history_status'] == 'Booket', 'En ny status i den nye periode ændrer ikke den gamle periodes resultat')
renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'rids': rids(4), 'field': 'customer_status', 'value': '', 'build': build()})
r = move([4], {'basket_id': bid('GK-00001')})
check(r['added_now'] == 1, 'Linjen kan lægges i kurven igen for den nye periode')
R = rows()
check(R[INST(4)]['status_cat_key'] == 'in_progress', 'Den nye tilknytning giver I gang i den nye periode')
d1 = baskets.detail(db, bid('GK-00001'))
check(sorted(x['state'] for x in d1['lines'] if x['instance'] == INST(4)) == ['current', 'history'], 'Den gamle periode bevares ved siden af den nye')
m_old = next(x['id'] for x in d1['lines'] if x['instance'] == INST(4) and x['state'] == 'history')
r = baskets.move(db, {'source': 'basket', 'basket_id': bid('GK-00001'), 'member_ids': [m_old], 'target': {'basket_id': bid('GK-00002')}, 'confirm': False}, 'Anna')
check(r['plan']['add'] == 0 and r['plan']['skipped'], 'En tidligere fornyelse kan ikke flyttes – den bevares som historik')

print('11) Forældet udgave af overblikket – intet gemmes:')
nb = ncount('SELECT COUNT(*) FROM basket_lines')
try:
    baskets.move(db, {'source': 'overview', 'rids': rids(9), 'build': 'gammel', 'target': {'basket_id': bid('GK-00002')}, 'confirm': True}, 'Anna')
    stale = False
except renewal.Stale:
    stale = True
check(stale and ncount('SELECT COUNT(*) FROM basket_lines') == nb, 'Forældet udgave afvises (409), og intet gemmes')
try:
    baskets.move(db, {'source': 'overview', 'rids': rids(9), 'build': '', 'target': {'basket_id': bid('GK-00002')}, 'confirm': True}, 'Anna')
    stale = False
except renewal.Stale:
    stale = True
check(stale, 'Manglende udgave afvises')

print('12) Ret navn, ansvarlig og note – logget med før/efter:')
n0 = nlog()
baskets.update(db, {'id': bid('GK-00002'), 'name': 'TESTKUNDE TAU – WLAN', 'owner': 'Bo', 'note': 'Fælles udløb i CCWR'}, 'Anna')
check(nlog() - n0 == 3, 'Tre ændringer giver tre hændelser')
baskets.update(db, {'id': bid('GK-00002'), 'name': 'TESTKUNDE TAU – WLAN', 'owner': 'Bo'}, 'Anna')
check(nlog() - n0 == 3, 'Uændrede værdier giver ingen hændelse')
try:
    baskets.update(db, {'id': bid('GK-00002'), 'name': '  '}, 'Anna'); bad = False
except ValueError:
    bad = True
check(bad, 'En kurv skal have et navn')

print('13) Aktivitetslog på kurv og linje + kontrol af kæden:')
activity.set_context('Bo', 'testprofil')
baskets.update(db, {'id': bid('GK-00003'), 'note': 'Sat af Bo'}, 'Bo')
activity.clear_context()
with sqlite3.connect(db) as c:
    c.row_factory = sqlite3.Row
    ev = {(r['entity_type'], r['action']) for r in c.execute("SELECT entity_type,action FROM activity_log WHERE action LIKE 'basket_%'")}
    check({('basket', 'basket_created'), ('basket', 'basket_line_added'), ('basket', 'basket_line_removed'), ('basket', 'basket_updated'),
           ('line', 'basket_line_added'), ('line', 'basket_line_removed'), ('line', 'basket_line_moved')} <= ev, 'Hændelserne står på både kurv og linje')
    check(c.execute("SELECT actor FROM activity_log WHERE action='basket_updated' ORDER BY id DESC LIMIT 1").fetchone()[0] == 'Bo',
          'Aktøren er den profil, serveren har sat (ikke data fra browseren)')
    check(activity.verify(c)['ok'], 'Logkæden er intakt')
    h = activity.entity(c, [('line', rows()[INST(1)]['ident'])])
    check(any(x['action'] == 'basket_line_moved' for x in h), '🕘-historikken på linjen viser flytningen')

print('14) Ens kategorisering – dashboard, Min uge, eksport og PMC-ark:')
dash = search()['dashboard']
R = rows()
cnt = {}
for r in R.values(): cnt[r['status_cat_key']] = cnt.get(r['status_cat_key'], 0) + 1
check(dash['categories']['I gang']['count'] == cnt.get('in_progress', 0), 'Dashboardet tæller kurvlinjer som I gang (samme tal som listen)')
wl = {x['instance']: x for x in renewal.work_lines(db) if x['instance'].startswith('8801')}
check(wl[INST(10)]['cat'] == 'in_progress' and wl[INST(7)]['cat'] == 'none', 'Min uge/prognose bruger samme regel (kurv = I gang)')
ps = {r['instance']: r for r in pmc.search(db, {'q': 'TESTKUNDE TAU'})['rows']}
check(ps[INST(1)]['treatment'] == 'in_basket' and [b['number'] for b in ps[INST(1)]['baskets']] == ['GK-00001', 'GK-00003'],
      'PMC-arket viser "I gentegningskladde" og kurvnumrene')
xl = renewal.export_xlsx(db, {'q': 'TESTKUNDE TAU'})
ws = openpyxl.load_workbook(io.BytesIO(xl)).active
hdr = [c.value for c in ws[1]]
col = hdr.index('Gentegningskladde'); tcol = hdr.index('Tilbudsbehandling'); icol = hdr.index('Instansnummer')
exp = {str(r[icol].value): (r[col].value, r[tcol].value) for r in ws.iter_rows(min_row=2)}
check(exp[INST(1)] == ('GK-00001, GK-00003', 'I gentegningskladde'), 'Excel-eksporten har kurvnumre og behandlingen')

print('15) Tilbud går forud for kurven i behandlingen (kategorien er I gang i begge tilfælde):')
with sqlite3.connect(db) as c:
    c.execute("INSERT INTO quotes(kind,name,draft,version,created,lines,owner,status,dg,fx) VALUES('renewal','TESTKUNDE TAU A/S','KL-7001',1,?,?,'Bo','Sendt til kunden','20','6.9')",
              (datetime.datetime.now().isoformat(timespec='seconds'), json.dumps([{'product': 'C9300-48P', 'serial': 'FOCT0010', 'instance': INST(10), 'qty': '1', 'major_minor': 'Major', 'excluded': False}])))
R = rows()
check(R[INST(10)]['treatment'] == 'Sendt til kunde' and R[INST(10)]['status_cat_key'] == 'in_progress' and R[INST(10)]['baskets'],
      'Et sendt tilbud vises før kurven; kurvreferencen vises stadig')

print('16) Kurveliste og kurvside:')
L = {b['number']: b for b in baskets.listing(db, {'state': 'open'})['baskets']}
check(sorted(L) == ['GK-00001', 'GK-00002', 'GK-00003', 'GK-00004'], 'Listen viser alle åbne kurve')
check(L['GK-00002']['owner'] == 'Bo' and L['GK-00002']['note'] == 'Fælles udløb i CCWR' and L['GK-00004']['counts']['in_progress'] == 2,
      'Listen har ansvarlig, note og optælling pr. kategori')
check('create_token' not in L['GK-00001'], 'Den interne gentagelsesnøgle sendes ikke til siden')
check([b['number'] for b in baskets.listing(db, {'q': 'DRIFT'})['baskets']] == ['GK-00004'], 'Søgning på kunde finder kurven')

print('17) Linjer, der ikke kan lægges i en kurv:')
try:
    baskets.move(db, {'source': 'overview', 'rids': [], 'build': build(), 'target': {'basket_id': bid('GK-00001')}, 'confirm': True}, 'Anna'); empty = False
except ValueError:
    empty = True
check(empty, 'Ingen valgte linjer afvises')

print('18) Rettigheder (serveren):')
check(all(app.Handler.FUNC_POST.get(p) == 'renewal' for p in ('/api/baskets/move', '/api/baskets/remove', '/api/baskets/update')),
      'Ændringer kræver redigeringsret til Fornyelsesoverblikket')
with sqlite3.connect(db) as c:
    ids = {r[1]: r[0] for r in c.execute('SELECT id,display_name FROM employees')}
    users.set_access(c, '', ids['Anna'], ['renewal'], True)
    users.set_access(c, 'Anna', ids['Carl'], ['ea'], False)
    check(not users.can(c, 'Carl', 'renewal', 'edit') and users.can(c, 'Anna', 'renewal', 'edit'), 'En profil uden redigeringsret kan ikke ændre kurve')
check(activity.ENTITY_FUNC['basket'] == 'renewal', 'Historikken på en kurv følger se-retten til Fornyelsesoverblikket')

print('19) Gennemgang af PR #65: kurven læser aktuelle Cisco-data direkte efter import (uden anden visning imellem):')
NEW2 = dict(NEW); NEW2[9] = END[9] + datetime.timedelta(days=400); del NEW2[12]
ccwr(NEW2)   # ingen search/rebuild herefter – kurven skal selv sikre aktuelle data
d1 = baskets.detail(db, bid('GK-00001'))
l9 = next(x for x in d1['lines'] if x['instance'] == INST(9))
check(l9['state'] == 'history' and l9.get('current_end') == NEW2[9].isoformat(),
      f"Kurvsiden viser straks den nye Cisco-periode som tidligere fornyelse ({l9['state']}, {l9.get('current_end')})")
check(next(x for x in baskets.detail(db, bid('GK-00004'))['lines'] if x['instance'] == INST(12))['state'] != 'missing' and age_gone(INST(12)) == 1,
      '#260: den forsvundne linje bliver i overblikket som "Forsvundet hos Cisco" (slutdato inden for 12 mdr.)')
d4 = baskets.detail(db, bid('GK-00004'))
l12 = next(x for x in d4['lines'] if x['instance'] == INST(12))
check(l12['state'] == 'missing', 'En linje, der er forsvundet fra Ciscos data, vises som "Findes ikke længere i overblikket"')
L = {b['number']: b for b in baskets.listing(db, {'state': 'open'})['baskets']}
check(L['GK-00004']['counts']['missing'] == 1, 'Kurvelisten tæller den forsvundne linje for sig')

print('20) Gennemgang af PR #65: for mange valgte linjer afvises helt – ingen lydløs afkortning:')
with sqlite3.connect(db) as c:
    c.execute("INSERT INTO baskets(number,name,created_at) VALUES('FK-00099','Stor syntetisk kurv',?)", (datetime.datetime.now().isoformat(),))
    big = c.execute("SELECT id FROM baskets WHERE number='FK-00099'").fetchone()[0]
    c.executemany("INSERT INTO basket_lines(basket_id,ident,period,instance,added_at) VALUES(?,?,?,?,?)",
                  [(big, f'I:SYN{i:05d}', T.isoformat(), f'SYN{i:05d}', datetime.datetime.now().isoformat()) for i in range(2001)])
    ids = [r[0] for r in c.execute('SELECT id FROM basket_lines WHERE basket_id=?', (big,))]
n_act, n_log = ncount("SELECT COUNT(*) FROM basket_lines WHERE basket_id=? AND removed_at=''", big), nlog()
for label, fn in (('Fjern', lambda: baskets.remove(db, {'basket_id': big, 'member_ids': ids, 'confirm': True}, 'Anna')),
                  ('Flyt (bekræft)', lambda: baskets.move(db, {'source': 'basket', 'basket_id': big, 'member_ids': ids, 'target': {'new': {'name': 'x'}}, 'confirm': True}, 'Anna')),
                  ('Flyt (plan)', lambda: baskets.move(db, {'source': 'basket', 'basket_id': big, 'member_ids': ids, 'target': {'new': {'name': 'x'}}, 'confirm': False}, 'Anna')),
                  ('Overblik', lambda: baskets.move(db, {'source': 'overview', 'rids': list(range(1, 2002)), 'build': build(), 'target': {'new': {'name': 'x'}}, 'confirm': False}, 'Anna'))):
    try:
        fn(); msg = ''
    except ValueError as e:
        msg = str(e)
    check('2.001 linjer' in msg and 'Højst 2.000' in msg and 'Intet er ændret' in msg, f'{label}: 2.001 valgte afvises med en forståelig besked ({msg[:70]!r})')
check(ncount("SELECT COUNT(*) FROM basket_lines WHERE basket_id=? AND removed_at=''", big) == n_act and nlog() == n_log and
      ncount("SELECT COUNT(*) FROM baskets WHERE name='x'") == 0, 'Ingen ændringer og ingen hændelser ved afvisning')
r = baskets.remove(db, {'basket_id': big, 'member_ids': ids[:2000], 'confirm': True}, 'Anna')
check(r['removed_now'] == 2000 and ncount("SELECT COUNT(*) FROM basket_lines WHERE basket_id=? AND removed_at=''", big) == 1, 'Præcis 2.000 valgte kan fjernes')

print('21) Gennemgang af PR #65: ét periodeanker pr. linje og fornyelse – en flytning flytter ikke ankeret (faktiske importer):')
D = NEW2[7]
def anchor_in(number, n):
    with sqlite3.connect(db) as c:
        return [r[0] for r in c.execute("SELECT l.period FROM basket_lines l JOIN baskets b ON b.id=l.basket_id WHERE b.number=? AND l.instance=? AND l.removed_at=''", (number, INST(n)))]
ra = move([7], {'new': {'name': 'Anker A'}})['target']
rc = move([7], {'new': {'name': 'Anker C'}})['target']
check(anchor_in(ra, 7) == [D.isoformat()] and anchor_in(rc, 7) == [D.isoformat()], f'Linjen ligger i {ra} og {rc} med anker D')
I1 = dict(NEW2); I1[7] = D + datetime.timedelta(days=20); ccwr(I1)   # lille datoændring: samme fornyelse
m = members(ra)
rb = baskets.move(db, {'source': 'basket', 'basket_id': bid(ra), 'member_ids': [m[INST(7)]], 'target': {'new': {'name': 'Anker B'}}, 'confirm': True}, 'Anna')['target']
check(anchor_in(rb, 7) == [D.isoformat()], f'Flyttet fra {ra} til {rb} ved D+20: den nye tilknytning arver ankeret D (ikke D+20)')
re_ = move([7], {'new': {'name': 'Anker E'}})['target']
check(anchor_in(re_, 7) == [D.isoformat()], f'Lagt i {re_} fra overblikket ved D+20: arver også ankeret D')
check([b['number'] for b in rows()[INST(7)]['baskets']] == sorted([rb, rc, re_]), 'Ved D+20 er linjen I gang via alle tre kurve')
I2 = dict(NEW2); I2[7] = D + datetime.timedelta(days=40); ccwr(I2)   # samlet mere end 30 dage efter ankeret
states = {n: next(x for x in baskets.detail(db, bid(n))['lines'] if x['instance'] == INST(7))['state'] for n in (rb, rc, re_)}
check(set(states.values()) == {'history'}, f'Ved D+40 vurderer alle kurve samme fornyelse ens – tidligere fornyelse ({states})')
R = rows()
check(R[INST(7)]['baskets'] == [] and R[INST(7)]['status_cat_key'] == 'none', 'Overblikket: linjen er ikke længere I gang via de gamle tilknytninger')
r = move([7], {'basket_id': bid(rb)})
check(r['added_now'] == 1 and sorted(anchor_in(rb, 7)) == sorted([D.isoformat(), (D + datetime.timedelta(days=40)).isoformat()]),
      'Den nye fornyelse får sit eget anker (D+40); den gamle tilknytning bevares som historik ved siden af')
check([b['number'] for b in rows()[INST(7)]['baskets']] == [rb], 'Kun den nye tilknytning giver I gang')
r = move([7], {'basket_id': bid(rb)})
check(r['added_now'] == 0 and r['already'] == 1, 'Gentagelse i den nye fornyelse opretter ingen dublet')

print('22) Gennemgang af PR #65: ukendt Cisco-dato må ikke blande to fornyelser sammen:')
P1, P2 = '2026-12-25', '2027-12-25'
def mk(name, members):
    """Syntetisk kurv med tilknytninger [(ident, periode, instans)] – til forløb, der ikke kan skabes via overblikket."""
    with sqlite3.connect(db) as c:
        num = baskets._next_number(c)
        c.execute('INSERT INTO baskets(number,name,created_at) VALUES(?,?,?)', (num, name, datetime.datetime.now().isoformat()))
        b = c.execute('SELECT id FROM baskets WHERE number=?', (num,)).fetchone()[0]
        for ident, per, inst in members:
            # #64: lagt-i-datoen er i dag (en fast gammel dato ville give en udløbet behandlingsfrist og skjule periodereglen)
            c.execute('INSERT INTO basket_lines(basket_id,ident,period,instance,added_at) VALUES(?,?,?,?,?)', (b, ident, per, inst, datetime.datetime.now().isoformat(timespec='seconds')))
    return num
def periods_in(number, inst):
    with sqlite3.connect(db) as c:
        return sorted(r[0] for r in c.execute("SELECT l.period FROM basket_lines l JOIN baskets b ON b.id=l.basket_id WHERE b.number=? AND l.instance=? AND l.removed_at=''", (number, inst)))
def mid(number, inst, per):
    with sqlite3.connect(db) as c:
        return c.execute("SELECT l.id FROM basket_lines l JOIN baskets b ON b.id=l.basket_id WHERE b.number=? AND l.instance=? AND l.period=? AND l.removed_at=''", (number, inst, per)).fetchone()[0]
for case, n in (('manglende Cisco-række', 13), ('tom slutdato', 14)):
    if n == 14:
        I3 = dict(I2); I3[14] = None; ccwr(I3)   # linje 14 findes hos Cisco, men uden slutdato
        R = rows()
        check(INST(14) in R and R[INST(14)]['end_iso'] == '', 'Linje 14 står i overblikket uden slutdato')
    else:
        check(INST(13) not in rows(), 'Linje 13 findes ikke i overblikket')
    ident = 'I:' + INST(n)
    OLD = mk(f'Gammel ({case})', [(ident, P1, INST(n))])
    SRC = mk(f'Kilde ({case})', [(ident, P2, INST(n))])
    T1 = mk(f'Tom ({case})', [])
    T2 = mk(f'Kun ældre ({case})', [(ident, P1, INST(n))])
    r = baskets.move(db, {'source': 'basket', 'basket_id': bid(SRC), 'member_ids': [mid(SRC, INST(n), P2)], 'target': {'basket_id': bid(T1)}, 'confirm': True}, 'Anna')
    check(r['added_now'] == 1 and periods_in(T1, INST(n)) == [P2], f'{case}: den nyere periode flyttet til en tom kurv beholder sit anker {P2} (ikke {P1})')
    n_log = nlog()
    r = baskets.move(db, {'source': 'basket', 'basket_id': bid(T1), 'member_ids': [mid(T1, INST(n), P2)], 'target': {'basket_id': bid(T2)}, 'confirm': True}, 'Anna')
    check(r['added_now'] == 1 and r['already'] == 0 and periods_in(T2, INST(n)) == [P1, P2],
          f'{case}: flyttet til en kurv med kun den ældre periode – lægges ved siden af (ikke forvekslet med {P1})')
    check(periods_in(OLD, INST(n)) == [P1] and periods_in(SRC, INST(n)) == [] and periods_in(T1, INST(n)) == [], f'{case}: historikken bevares (den ældre tilknytning er urørt)')
    gone_id = ncount("SELECT MAX(l.id) FROM basket_lines l JOIN baskets b ON b.id=l.basket_id WHERE b.number=? AND l.removed_at<>''", T1)
    n_log = nlog()
    try:
        r = baskets.move(db, {'source': 'basket', 'basket_id': bid(T1), 'member_ids': [gone_id], 'target': {'basket_id': bid(T2)}, 'confirm': True}, 'Anna')
        repeat_ok = r['added_now'] == 0 and r['removed_now'] == 0
    except ValueError:
        repeat_ok = True   # "Ingen af de valgte linjer kan lægges i en kurv" – intet ændret
    check(repeat_ok and nlog() == n_log and periods_in(T2, INST(n)) == [P1, P2], f'{case}: gentaget kald ændrer intet og skriver ingen hændelser')
    if n == 14:
        r = move([14], {'new': {'name': 'Fra overblikket uden dato'}})
        check(periods_in(r['target'], INST(14)) == [''], 'Tom slutdato fra overblikket: intet anker arves fra en anden fornyelse (ukendt periode)')
        shown = [b['id'] for b in rows()[INST(14)]['baskets']]
        check(bid(T2) in shown and bid(OLD) not in shown, 'Uden Cisco-dato vurderes linjen mod den nyeste kendte fornyelse – den ældre kurv giver ikke I gang')
        d2 = baskets.detail(db, bid(T2))
        st = {x['period']: x['state'] for x in d2['lines'] if x['instance'] == INST(14)}
        check(st == {P1: 'history', P2: 'current'}, f'Kurvsiden uden Cisco-dato: den ældre periode er historik ({st})')
    # Genimport: linjen kommer med en kendt dato i den NYE fornyelse
    I4 = dict(I2); I4[n] = datetime.date.fromisoformat(P2) + datetime.timedelta(days=10)
    if n == 13:
        I4.pop(14, None)
    else:
        I4[13] = datetime.date.fromisoformat(P2) + datetime.timedelta(days=10)
    ccwr(I4)
    d2 = baskets.detail(db, bid(T2))
    st = {x['period']: x['state'] for x in d2['lines'] if x['instance'] == INST(n)}
    check(st == {P1: 'history', P2: 'current'}, f'{case}: efter genimport er {P1} tidligere fornyelse og {P2} aktuel ({st})')
    R = rows()
    check(INST(n) in R and R[INST(n)]['status_cat_key'] == 'in_progress' and bid(T2) in [b['id'] for b in R[INST(n)]['baskets']] and
          bid(OLD) not in [b['id'] for b in R[INST(n)]['baskets']], f'{case}: overblikket er I gang via den nye fornyelse – ikke via den gamle')

print('23) Gennemgang af PR #65 (aa3eb0d): en fjernelse eller lukning genaktiverer aldrig en kendt tidligere fornyelse:')
# Grundlaget for den senest kendte fornyelse er ALLE linjens tilknytninger (også fjernede og i lukkede kurve) – adskilt fra,
# hvilke kurve der aktuelt giver I gang (kun aktive tilknytninger i åbne kurve).
E23 = dict(I4); E23[17] = None; E23[18] = None   # linje 17 og 18 findes hos Cisco, men uden slutdato
ccwr(E23)
check(rows()[INST(17)]['end_iso'] == '' and rows()[INST(18)]['end_iso'] == '', 'Linje 17 og 18 står i overblikket uden slutdato (rigtig import)')
def st23(number, n):
    return {x['period']: x for x in baskets.detail(db, bid(number))['lines'] if x['instance'] == INST(n)}
def in_overview(n):
    r = rows()[INST(n)]
    return [b['number'] for b in r['baskets']], r['status_cat_key']
def in_pmc(n):
    lf = pmc.link_for_row({'instance': INST(n), 'serial': 'FOCT%04d' % n, 'expiry': ''}, pmc.quote_links(db))
    return [b['number'] for b in lf.get('baskets') or []], lf['treatment']
def listed(number):
    return next(b for b in baskets.listing(db, {'state': 'all'})['baskets'] if b['number'] == number)['counts']
# a) Fjernelse af den nyere periodes sidste aktive tilknytning
OLD17 = mk('Gammel fornyelse 17', [('I:' + INST(17), P1, INST(17))])
NEW17 = mk('Ny fornyelse 17', [('I:' + INST(17), P2, INST(17))])
a, n_ = st23(OLD17, 17)[P1], st23(NEW17, 17)[P2]
check(a['state'] == 'history' and n_['state'] == 'current', f'Før fjernelse: {P1} er historik, {P2} er aktuel')
check(n_.get('period_uncertain') and 'Ciscos aktuelle dato er ukendt' in n_.get('note', '') and P2 in n_['note'] and listed(NEW17)['uncertain'] == 1,
      f'Usikkerheden vises på kurvsiden og i listen ({n_.get("note")})')
check(in_overview(17) == ([NEW17], 'in_progress') and in_pmc(17) == ([NEW17], 'in_basket'), 'Overblik og PMC-visning: kun den nye kurv giver I gang')
baskets.remove(db, {'basket_id': bid(NEW17), 'member_ids': [mid(NEW17, INST(17), P2)], 'confirm': True}, 'Anna')
a = st23(OLD17, 17)[P1]
check(a['state'] == 'history', f'Efter fjernelse af {P2}: {P1} er STADIG tidligere fornyelse – ikke aktuel igen ({a["state"]})')
check(listed(OLD17)['history'] == 1 and listed(OLD17)['in_progress'] == 0, 'Kurvelisten tæller den gamle kurv som tidligere fornyelse')
check(in_overview(17) == ([], 'none') and in_pmc(17)[0] == [] and in_pmc(17)[1] != 'in_basket',
      f'Overblik og PMC-visning: den gamle kurv kommer ikke igen som aktiv reference ({in_overview(17)}, {in_pmc(17)})')
n_log = nlog()
try:
    r = baskets.move(db, {'source': 'basket', 'basket_id': bid(OLD17), 'member_ids': [mid(OLD17, INST(17), P1)], 'target': {'new': {'name': 'x23'}}, 'confirm': True}, 'Anna')
    moved = r.get('added_now', 0)
except ValueError:
    moved = 0
check(moved == 0 and nlog() == n_log and ncount("SELECT COUNT(*) FROM baskets WHERE name='x23'") == 0,
      'Den tidligere fornyelse kan heller ikke flyttes som aktuel uden Cisco-dato (samme grundlag som visningen) – intet ændret')
# b) Den nyere tilknytning ligger i en lukket kurv
OLD18 = mk('Gammel fornyelse 18', [('I:' + INST(18), P1, INST(18))])
NEW18 = mk('Ny fornyelse 18 (lukkes)', [('I:' + INST(18), P2, INST(18))])
with sqlite3.connect(db) as c:
    c.execute("UPDATE baskets SET state='closed' WHERE number=?", (NEW18,))
check(st23(OLD18, 18)[P1]['state'] == 'history', f'Nyere tilknytning i en lukket kurv: {P1} er tidligere fornyelse – ikke aktuel')
check(in_overview(18) == ([], 'none') and in_pmc(18)[0] == [], 'Overblik og PMC-visning: hverken den lukkede eller den gamle kurv giver I gang')
check(listed(OLD18)['history'] == 1, 'Kurvelisten er enig')
# c) Genimport med kendt dato
E23[17] = datetime.date.fromisoformat(P1) + datetime.timedelta(days=5); E23[18] = datetime.date.fromisoformat(P2) + datetime.timedelta(days=5)
ccwr(E23)
check(st23(OLD17, 17)[P1]['state'] == 'current' and not st23(OLD17, 17)[P1].get('period_uncertain') and in_overview(17) == ([OLD17], 'in_progress'),
      'Genimport: Cisco viser igen den gamle fornyelse (P1+5) – med kendt dato er den aktuel igen, uden usikkerhed (Ciscos dato vinder)')
check(st23(OLD18, 18)[P1]['state'] == 'history' and listed(NEW18)['in_progress'] == 0 and in_overview(18)[0] == [],
      'Genimport med dato i den nye fornyelse: den gamle er historik; den lukkede kurv giver fortsat ikke I gang')
with sqlite3.connect(db) as c:
    check(activity.verify(c)['ok'], 'Aktivitetsloggen er intakt efter forløbet')

print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
