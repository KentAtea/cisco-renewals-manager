"""v1.28.0 (issue #50): Renewal-tilbud → Fornyelsesoverblik – I gang, Fravalgt, Booket, Genåbn, genvalg, flere tilbud,
perioder, rettigheder og ny PMC-import. Uden server. Kun opdigtede data (TESTKUNDE, Anna/Bo/Carl).
v1.37.0 (#74): et fravalg ved gem er foreløbigt (I gang) og bliver Fravalgt ved booking. Den bevarede tilbagerulning af
fravalg fra før v1.37.0 afprøves med testhjælperen legacy_decline (gem som før v1.37.0).
Kør fra repo-roden: python tests/quote_booking_test.py"""
import os, sys, io, json, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, statuses, ccwr_lines, pmc, renewal, users, quote_sync, periods
import legacy_decline

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/quote_booking.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
INST = lambda n: str(770100 + n)

with sqlite3.connect(db) as c:
    ids = {r[1]: r[0] for r in c.execute('SELECT id,display_name FROM employees')}
    users.set_access(c, '', ids['Anna'], ['renewal'], True)           # første administrator (før der findes en)
    users.set_access(c, 'Anna', ids['Bo'], ['renewal'], False)
    users.set_access(c, 'Anna', ids['Carl'], ['ea'], False)            # EA: kun se Renewal-tilbud, ikke rette overblikket

HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def dmy(d): return d.strftime('%d-%b-%Y')
def svc(n, end):
    return {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '6%07d' % n, 'Status': 'ACTIVE', 'End Date': dmy(end),
            'PAK/Serial Number': 'FOCQ%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
            'End Customer ID': '991', 'End Customer Name': 'TESTKUNDE SIGMA A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
END = {n: T + datetime.timedelta(days=60 + n) for n in range(1, 11)}
def ccwr(ends):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, n in enumerate(sorted(ends)): ws.write_row(5 + i, 0, [svc(n, ends[n]).get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
ccwr(END)
# PMC-arket: linje 1-6 (1-3 med Service Ansvarlig Bo, 4-6 uden). 6 er fravalgt i Navision. 7-10 er ikke i PMC.
def pmc_items(status1='', status2=''):
    return [{'row_number': n, 'customer': 'TESTKUNDE SIGMA A/S', 'product': 'C9300-48P', 'serial': 'FOCQ%04d' % n, 'instance': INST(n), 'service': 'SNT',
             'expiry': END[n].strftime('%d-%m-%Y'), 'owner': 'Bo' if n <= 3 else '', 'customer_status': status1 if n == 1 else status2 if n == 2 else '', 'comment': '',
             'opportunity': str(100 * n), 'selection': 'Fravalgt' if n == 6 else 'Tilvalgt', 'offer': ''} for n in range(1, 7)]
pmc.save_import(db, 'pmc.xlsx', pmc_items(), {}, {})
renewal.rebuild(db, force=True)

def line(n, excluded=False, mm='Major', inst=None):
    return {'product': 'C9300-48P', 'serial': 'FOCQ%04d' % n, 'instance': INST(n) if inst is None else inst, 'qty': '1', 'service': 'C4P',
            'major_minor': mm, 'start': '46000', 'end': '46365', 'net_usd': '100', 'excluded': excluded}
def save(draft, lines, owner, version=None, actor='Bo', qid=None):
    """Gem som /api/save (ny version eller opdatering) og kør samme synkronisering."""
    with sqlite3.connect(db) as c:
        if qid is None:
            v = (c.execute("SELECT MAX(version) FROM quotes WHERE draft=?", (draft,)).fetchone()[0] or 0) + 1
            c.execute("INSERT INTO quotes(kind,name,draft,version,created,lines,owner,status,dg,fx) VALUES('renewal','TESTKUNDE SIGMA A/S',?,?,?,?,?,'Kladde','20','6.9')",
                      (draft, v, datetime.datetime.now().isoformat(timespec='seconds'), json.dumps(lines), owner))
            qid = c.execute('SELECT last_insert_rowid()').fetchone()[0]
        else:
            c.execute('UPDATE quotes SET lines=? WHERE id=?', (json.dumps(lines), qid))
    return qid, quote_sync.sync_saved(db, qid, actor)
def lsave(draft, lines, owner, version=None, actor='Bo', qid=None):
    """Gem som FØR v1.37.0 (fravalg skrives straks, action 'declined') – til de bevarede gamle fravalg."""
    qid, s = save(draft, lines, owner, version, actor, qid)
    s['declined_now'] = legacy_decline.apply(db, qid, actor)
    return qid, s
def rows():
    return {r['instance']: r for r in renewal.search(db, {'q': 'TESTKUNDE SIGMA', 'minor': 'show'})['rows']}
def nsync():
    with sqlite3.connect(db) as c: return c.execute('SELECT COUNT(*) FROM quote_line_sync').fetchone()[0]

print('1) Gem tilbud: tilvalgte I gang, fravalgte foreløbigt fravalgt (I gang), ansvarlig og tilbudsreference:')
A = [line(1), line(2, True), line(3), line(4), line(6), line(9, inst='779999'), line(5, mm='Minor')]
qa, s = save('KL-1001', A, 'Carl')
R = rows()
check(R[INST(2)]['customer_status'] == '' and R[INST(2)]['status_cat_key'] == 'in_progress' and R[INST(2)]['treatment'] == 'Foreløbigt fravalgt i tilbud KL-1001 v1',
      f"v1.37.0: fravalgt linje er foreløbigt fravalgt – I gang med markering, ingen status skrevet ({R[INST(2)]['treatment']})")
check(all(R[INST(n)]['status_cat_key'] == 'in_progress' and R[INST(n)]['customer_status'] == '' for n in (1, 3, 4)),
      'Tilvalgte linjer er I gang – uden at skrive en status (ingen falsk "Tilbud sendt")')
check(all(R[INST(n)]['derived_status'] == '' for n in (1, 3, 4)), 'Ingen afledt "Tilbud sendt" på en kladde')
check([q['draft'] for q in R[INST(2)]['quotes']] == ['KL-1001'] and R[INST(2)]['quotes'][0]['excluded'] and R[INST(1)]['quotes'][0]['id'] == qa,
      'Tilbudsreferencen ses på både tilvalgte og fravalgte linjer (og kan åbnes med tilbuddets id)')
check(R[INST(1)]['owner'] == 'Bo' and R[INST(1)]['owner_src'] == 'PMC', 'Eksisterende Service Ansvarlig (PMC) bevares')
check(R[INST(4)]['owner'] == 'Bo' and R[INST(4)]['owner_src'] == 'Samme Cisco-konto',
      'Ansvarlig fundet via samme Cisco-konto bevares – tilbuddets ansvarlige bruges kun som sidste udvej (ejerens beslutning)')
check(R[INST(6)]['status_cat_key'] == 'declined' and any('Navision' in x['reason'] for x in s['conflicts']), 'Navision-fravalgt + tilvalgt i tilbud: Fravalgt og vist som konflikt')
check(s['unmatched'] == ['779999'] and s['declined_now'] == 0 and s['pending'] == 1 and s['lines'] == 6, f"Manglende kobling vises – minor-linjer tæller ikke ({s['unmatched']}, {s['lines']} linjer)")
with sqlite3.connect(db) as c:
    ov = c.execute("SELECT o.value,o.period FROM field_overrides o WHERE o.line_key LIKE ? AND field='customer_status'", ('%|' + INST(2),)).fetchone()
check(ov is None and nsync() == 0, 'v1.37.0: gem skriver hverken status, forrang eller fravalgsregistrering')
n0 = nsync(); _, s2 = save('KL-1001', A, 'Carl', qid=qa)
check(nsync() == n0 and s2['declined_now'] == 0 and s2['pending'] == 1 and rows()[INST(2)]['customer_status'] == '', 'Gentaget gem: intet skrives')

print('2) Flere tilbud på samme linje:')
qb, sb = save('KL-2002', [line(3, True), line(5)], 'Anna')
R = rows()
check(R[INST(3)]['customer_status'] == '' and any('KL-1001' in x['reason'] for x in sb['conflicts']),
      'Fravalg i ét tilbud overføres ikke, når linjen er tilvalgt i et andet aktivt tilbud – konflikten vises')
check(R[INST(3)]['quote_conflict'] and {q['draft'] for q in R[INST(3)]['quotes']} == {'KL-1001', 'KL-2002'}, '⚠ og begge tilbud vises på linjen')
with sqlite3.connect(db) as c:
    info = quote_sync.overview_info(c)
check([o['draft'] for o in info[qa]['overlaps']] == ['KL-2002'] and info[qa]['overlaps'][0]['lines'] == 1, 'Tilbudsoversigten viser overlap med det andet tilbud')

print('3) Booket – plan, bekræftelse af overlap, kun sikre tilvalgte linjer:')
plan = quote_sync.book(db, qa, 'Bo')['plan']
check(sorted(plan['to_book']) == sorted([INST(1), INST(3), INST(4)]), f"Planen: kun sikkert koblede, tilvalgte linjer ({plan['to_book']})")
check({b['line'] for b in plan['blocked']} == {INST(6), '779999'}, 'Navision-fravalgt og ukoblede linjer blokeres og vises')
check(rows()[INST(1)]['customer_status'] == '' and rows()[INST(2)]['customer_status'] == '', 'Planen (uden bekræftelse) ændrer intet')
check(plan['to_decline'] == [INST(2)], f"v1.37.0: planen viser, hvilke fravalgte linjer bliver Fravalgt ved bookingen ({plan['to_decline']})")
try:
    quote_sync.book(db, qa, 'Bo', confirm=True); check(False, 'Overlap kræver bekræftelse')
except quote_sync.Conflict as e:
    check(e.data.get('need_ack'), 'Overlap med andet tilbud kræver aktiv bekræftelse')
try:
    quote_sync.book(db, qa, 'Carl', confirm=True, ack_overlap=True); check(False, 'EA-profil uden rettighed må ikke booke')
except users.Forbidden:
    check(True, 'Profil uden Renewal-redigeringsadgang kan ikke booke (serveren afviser)')
res = quote_sync.book(db, qa, 'Bo', confirm=True, ack_overlap=True)
R = rows()
check(res['booked_now'] == 3 and all(R[INST(n)]['customer_status'] == 'Booket' and R[INST(n)]['status_cat_key'] == 'booked' for n in (1, 3, 4)),
      'Tilbud booket: tilvalgte linjer får status Booket')
check(R[INST(2)]['customer_status'] == 'Kunden har fravalgt' and R[INST(2)]['status_cat_key'] == 'declined' and res['declined_now'] == 1 and R[INST(6)]['status_cat_key'] == 'declined',
      'v1.37.0: bookingen gør fravalget endeligt – linjen får "Kunden har fravalgt" i samme handling')
with sqlite3.connect(db) as c:
    ov = c.execute("SELECT o.value,o.period FROM field_overrides o WHERE o.line_key LIKE ? AND field='customer_status'", ('%|' + INST(2),)).fetchone()
    act = [x[0] for x in c.execute("SELECT action FROM quote_line_sync WHERE ident LIKE ? ORDER BY id", ('%' + INST(2) + '%',))]
check(ov and ov[0] == 'Kunden har fravalgt' and ov[1] == END[2].isoformat(), 'Fravalget gemmes med programmets forrang og hører til linjens periode')
check(act == ['declined_booking'], f"Bookingens fravalg registreres med eget handlingsnavn ({act})")
with sqlite3.connect(db) as c:
    q = c.execute('SELECT booked_at,booked_by,status FROM quotes WHERE id=?', (qa,)).fetchone()
check(q[0] and q[1] == 'Bo' and q[2] == 'Godkendt', 'Tilbuddet registreres som booket (hvem og hvornår) og har status Godkendt')
try:
    quote_sync.book(db, qa, 'Bo', confirm=True, ack_overlap=True); check(False, 'Dobbeltbooking afvises')
except quote_sync.Conflict as e:
    check(e.data.get('already'), 'Gentaget klik: ingen dobbeltbooking')
check(nsync() == n0 + 4, 'Hver booket (og fravalgt) linje registreres én gang')
wl = {x['instance']: x for x in renewal.work_lines(db) if x['instance'].startswith('7701')}
check(wl[INST(1)]['state'] == 'booked' and wl[INST(2)]['state'] == 'lost' and wl[INST(5)]['cat'] == 'in_progress',
      'Min side/prognose/konkurrence bruger samme kategorier (Booket, Fravalgt, I gang)')

print('4) Ny PMC-import bevarer programmets ændringer:')
pmc.save_import(db, 'pmc2.xlsx', pmc_items('Afventer kunden'), {}, {})
renewal.rebuild(db, force=True)
R = rows()
check(R[INST(1)]['customer_status'] == 'Booket' and R[INST(2)]['customer_status'] == 'Kunden har fravalgt',
      'Booket og Fravalgt fra tilbuddet overlever en ny PMC-import (også når arket har en anden status)')

print('5) Genåbn:')
try:
    quote_sync.reopen(db, qb, 'Bo'); check(False, 'Ikke-booket tilbud kan ikke genåbnes')
except quote_sync.Conflict:
    check(True, 'Et ikke-booket tilbud kan ikke genåbnes (intet ændres)')
r = quote_sync.reopen(db, qa, 'Anna')
R = rows()
with sqlite3.connect(db) as c:
    q = c.execute('SELECT booked_at,reopened_at,reopened_by FROM quotes WHERE id=?', (qa,)).fetchone()
    ev = [x[0] for x in c.execute('SELECT action FROM quote_events WHERE quote_id=? ORDER BY id', (qa,))]
check(q[0] == '' and q[1] and q[2] == 'Anna', 'Genåbnet af en anden medarbejder end den, der bookede (hvem og hvornår)')
check(all(R[INST(n)]['customer_status'] == 'Booket' for n in (1, 3, 4)), 'Genåbning fjerner IKKE Booket fra linjerne')
check(ev[-2:] == ['booked', 'reopened'] and ev.count('saved') == 2, f'Historikken bevares ({ev})')
try:
    with sqlite3.connect(db) as c: c.execute("UPDATE quote_events SET actor='x'")
    check(False, 'Historikken kan ikke ændres')
except sqlite3.DatabaseError:
    check(True, 'Tilbudshistorikken kan kun tilføjes til')

print('6) Ny version, genvalg og fravalg af booket linje:')
qa2, s3 = save('KL-1001', [line(1, True), line(2), line(3), line(4), line(7, True), line(8, True)], 'Carl')
R = rows()
check(R[INST(2)]['customer_status'] == 'Kunden har fravalgt' and s3['reverted'] == 0 and any('Fravalgt' in x['reason'] for x in s3['conflicts'] if x['line'] == INST(2)),
      'v1.37.0: genvalg efter Genåbn ruller IKKE bookingens fravalg tilbage – status bevares, og konflikten vises')
check(R[INST(7)]['customer_status'] == '' and R[INST(7)]['treatment'].startswith('Foreløbigt fravalgt i tilbud KL-1001 v2') and R[INST(7)]['pmc_id'] is None,
      'Foreløbigt fravalg virker også for linjer uden for PMC-arket')
check(legacy_decline.apply(db, qa2, 'Bo') == 2, '(testhjælper: fravalg som før v1.37.0 på linje 7 og 8)')
R = rows()
check(R[INST(1)]['customer_status'] == 'Booket' and any('Booket' in x['reason'] for x in s3['conflicts']),
      'Fravalg af en booket linje ændrer ikke Booket – konflikten vises')
check(R[INST(7)]['customer_status'] == 'Kunden har fravalgt' and R[INST(7)].get('legacy_decline') == 'KL-1001 v2', 'Fravalg fra før v1.37.0 bevares og mærkes "Fravalgt ved gem (før v1.37.0)"')
try:
    quote_sync.book(db, qa, 'Bo', confirm=True, ack_overlap=True); check(False, 'Ældre version kan ikke bookes')
except ValueError as e:
    check('nyeste version' in str(e), 'Kun tilbuddets nyeste version kan bookes')
renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'rids': [R[INST(8)]['rid']], 'field': 'customer_status', 'value': 'Afventer kunden', 'build': renewal.current_build(db)})
_, s4 = save('KL-1001', [line(1, True), line(2), line(3), line(4), line(7), line(8)], 'Carl', qid=qa2)
R = rows()
check(R[INST(7)]['customer_status'] == '' and R[INST(8)]['customer_status'] == 'Afventer kunden' and s4['reverted'] == 1,
      'Genvalg uden for PMC (fravalg fra før v1.37.0): tilbuddets fravalg rulles tilbage – men en manuel ændring efter fravalget bevares')

pmc.save_import(db, 'pmc3.xlsx', pmc_items('Afventer kunden', 'Afventer salg'), {}, {})
renewal.rebuild(db, force=True)
check(rows()[INST(2)]['customer_status'] == 'Kunden har fravalgt', 'Bookingens fravalg har programmets forrang og overlever en ny PMC-import')

print('7) Ny fornyelsesperiode og papirkurv:')
END2 = dict(END); END2[3] = END[3] + datetime.timedelta(days=365)
ccwr(END2)
renewal.rebuild(db, force=True)
R = rows()
check(R[INST(3)]['customer_status'] == '' and R[INST(3)]['quotes'] == [] and R[INST(3)]['status_cat_key'] == 'none',
      'Ny periode hos Cisco: linjen arver ikke den gamle booking eller tilbuddenes I gang')
wl = [x for x in renewal.work_lines(db) if x['instance'] == INST(3)]
check(any(x.get('period') == 'tidligere' and x['state'] == 'booked' for x in wl), 'Den tidligere periodes booking tæller fortsat på sin egen dato')
with sqlite3.connect(db) as c:
    c.execute('UPDATE quotes SET deleted=1 WHERE draft=?', ('KL-1001',))
renewal.quotes_changed(db)
R = rows()
check(R[INST(4)]['owner'] == 'Bo' and R[INST(4)]['owner_src'] == 'Samme Cisco-konto', 'Tilbud i papirkurven: ansvarlig falder tilbage til den tidligere regel')
check(R[INST(4)]['customer_status'] == 'Booket', 'Papirkurven fjerner ikke Booket fra linjerne')

print('8) Rettigheder ved gem:')
_, s5 = save('KL-3003', [line(10, True)], 'Bo', actor='Carl')
check(s5['no_access'] == 0 and s5['pending'] == 1 and rows()[INST(10)]['customer_status'] == '', 'v1.37.0: gem skriver ingen status – heller ikke uden Renewal-redigeringsadgang (bookingen kræver adgangen)')

print('9) Gennemgang af PR #56 (ChatGPT) – egen database:')
db = os.path.abspath('tdb/quote_booking_review.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db); app.init()
with sqlite3.connect(db) as c:
    ids = {r[1]: r[0] for r in c.execute('SELECT id,display_name FROM employees')}
    users.set_access(c, '', ids['Anna'], ['renewal'], True); users.set_access(c, 'Anna', ids['Bo'], ['renewal'], False)
# n -> (instans, serie). 12 og 13 deler serienummer (to hovedlinjer, forskellige instanser).
DEV = {11: ('771111', 'FOCR0011'), 12: ('771112', 'FOCRDUP1'), 13: ('771113', 'FOCRDUP1'), 14: ('771114', 'FOCR0014'),
       15: ('771115', 'FOCR0015'), 16: ('771116', 'FOCR0016'), 17: ('771117', 'FOCR0017'), 18: ('771118', 'FOCR0018'),
       19: ('771119', 'FOCR0019'), 20: ('771120', 'FOCR0020')}
END3 = {n: T + datetime.timedelta(days=70 + n) for n in DEV}
def ccwr3(ends):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, n in enumerate(sorted(ends)):
        r = svc(n, ends[n]); r.update({'Instance Number': DEV[n][0], 'PAK/Serial Number': DEV[n][1]})
        ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
ccwr3(END3)
def pmc3(st14='', cust17='TESTKUNDE SIGMA A/S'):
    return [{'row_number': n, 'customer': cust17 if n in (17, 18) else 'TESTKUNDE SIGMA A/S', 'product': 'C9300-48P', 'serial': DEV[n][1], 'instance': DEV[n][0], 'service': 'SNT',
             'expiry': END3[n].strftime('%d-%m-%Y'), 'owner': '', 'customer_status': st14 if n == 14 else '', 'comment': 'Note fra arket' if n == 14 else '',
             'opportunity': '100', 'selection': 'Tilvalgt', 'offer': ''} for n in (14, 17, 18)]
pmc.save_import(db, 'pmc.xlsx', pmc3('Afventer kunden'), {}, {})
renewal.rebuild(db, force=True)
def dl(n, excluded=False, inst=True):
    return {'product': 'C9300-48P', 'serial': DEV[n][1], 'instance': DEV[n][0] if inst else '', 'qty': '1', 'major_minor': 'Major', 'net_usd': '100', 'excluded': excluded}
def rows3():
    return {r['instance']: r for r in renewal.search(db, {'q': 'TESTKUNDE SIGMA', 'minor': 'show'})['rows']}

print('   Ansvarlig fra tilbud kun som sidste udvej (ejerens beslutning 22-10-2026):')
with sqlite3.connect(db) as c:   # et tilbud gemt FØR opdateringen (ingen synkronisering) – som ved opdatering fra v1.27.0
    c.execute("INSERT INTO quotes(kind,name,draft,version,created,lines,owner,status) VALUES('renewal','TESTKUNDE SIGMA A/S','KL-OLD2',1,'2026-10-01',?,'Carl','Kladde')",
              (json.dumps([dl(20, True)]),))
renewal.rebuild(db, force=True); R = rows3()
check(R['771120']['owner'] == 'Carl' and R['771120']['owner_src'] == 'Tilbud KL-OLD2' and R['771120']['customer_status'] == '',
      'Ved opdatering uden nyt gem: tom ansvarlig udfyldes fra et eksisterende, sikkert koblet tilbud – ingen status skrives')
check(all(not R[DEV[n][0]]['owner'] for n in DEV if n != 20), 'Ingen andre linjer får ansvarlig fra tilbuddet')
q19, _ = save('KL-R10', [dl(19)], 'Carl')
check(rows3()['771119']['owner_src'] == 'Tilbud KL-R10', 'Tom ansvarlig udfyldes også ved gem')
pmc.save_import(db, 'pmc-owner.xlsx', [dict(x, owner='Bo' if x['instance'] == '771119' else x['owner']) for x in pmc3('Afventer kunden')] +
                [{'row_number': 9, 'customer': 'TESTKUNDE SIGMA A/S', 'product': 'C9300-48P', 'serial': DEV[19][1], 'instance': DEV[19][0], 'service': 'SNT',
                  'expiry': END3[19].strftime('%d-%m-%Y'), 'owner': 'Bo', 'customer_status': '', 'comment': '', 'opportunity': '100', 'selection': 'Tilvalgt', 'offer': ''}], {}, {})
renewal.rebuild(db, force=True); R = rows3()
check(R['771119']['owner'] == 'Bo' and R['771119']['owner_src'] == 'PMC', 'Får linjen Service Ansvarlig i PMC-arket, går PMC forrest')
check(R['771120']['owner'] == 'Bo' and R['771120']['owner_src'] == 'Samme Cisco-konto', 'Findes en ansvarlig via samme Cisco-konto, går den forrest for tilbuddets')
pmc.save_import(db, 'pmc-reset.xlsx', pmc3('Afventer kunden'), {}, {}); renewal.rebuild(db, force=True)
with sqlite3.connect(db) as c: c.execute("UPDATE quotes SET deleted=1 WHERE draft IN ('KL-OLD2','KL-R10')")

print('   Fund 1 – samme enhed med instans i ét tilbud og kun serie i et andet:')
qx, sx = save('KL-R1', [dl(11)], 'Bo')
qy, sy = save('KL-R2', [dl(11, True, inst=False)], 'Anna')
R = rows3()
check(R['771111']['customer_status'] == '' and any('KL-R1' in x['reason'] for x in sy['conflicts']), 'Fravalg overføres ikke, når samme enhed er tilvalgt i et andet tilbud (instans vs. serie) – konflikten vises')
check({q['draft'] for q in R['771111']['quotes']} == {'KL-R1', 'KL-R2'} and R['771111']['quote_conflict'], 'Begge tilbud vises på linjen med ⚠')
try:
    quote_sync.book(db, qx, 'Bo', confirm=True); check(False, 'Overlap (instans vs. serie) kræver bekræftelse')
except quote_sync.Conflict as e:
    check(e.data.get('need_ack'), 'Booking kræver bekræftelse af overlap (instans vs. serie)')
with sqlite3.connect(db) as c:
    info = quote_sync.overview_info(c)
check([o['draft'] for o in info[qx]['overlaps']] == ['KL-R2'], 'Tilbudsoversigten viser overlappet')

print('   Fund 2 – usikker kobling (samme serienummer på to hovedlinjer):')
qz, sz = save('KL-R3', [dl(12, inst=False)], 'Anna')
R = rows3()
check(sz['ambiguous'] == ['FOCRDUP1'], 'Koblingen meldes som usikker')
check(R['771112']['status_cat_key'] == 'none' and R['771113']['status_cat_key'] == 'none', 'Usikker kobling giver ikke I gang på nogen af linjerne')
check(R['771112']['owner_src'] != 'Tilbud KL-R3' and R['771113']['owner_src'] != 'Tilbud KL-R3', 'Usikker kobling giver ikke tilbuddets ansvarlige')
renewal.rebuild(db, force=True); R = rows3()
check(R['771112']['owner_src'] != 'Tilbud KL-R3' and R['771112']['status_cat_key'] == 'none', '... heller ikke efter fuld ombygning')

print('   Fund 3 – genvalg efter manuelle ændringer (også samme tekst igen):')
qm, _ = lsave('KL-R4', [dl(15, True)], 'Bo')
def setst(n, v): renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'rids': [rows3()[DEV[n][0]]['rid']], 'field': 'customer_status', 'value': v, 'build': renewal.current_build(db)})
setst(15, 'Afventer kunden'); setst(15, 'Kunden har fravalgt')
_, sm = save('KL-R4', [dl(15)], 'Bo', qid=qm)
check(rows3()['771115']['customer_status'] == 'Kunden har fravalgt' and sm['reverted'] == 0, 'Manuel ændring bevares, selv om teksten senere er den samme som tilbuddets')

print('   Fund 4 – genvalg følger det aktuelle PMC-ark:')
qp, _ = lsave('KL-R5', [dl(14, True)], 'Bo')
pmc.save_import(db, 'pmc2.xlsx', pmc3('Afventer salg'), {}, {}); renewal.rebuild(db, force=True)
check(rows3()['771114']['customer_status'] == 'Kunden har fravalgt', 'Tilbuddets fravalg bevares ved nyt PMC-ark')
with sqlite3.connect(db) as c:
    c.execute("INSERT OR REPLACE INTO field_overrides(line_key,field,value,changed,period) SELECT customer||'|'||product||'|'||serial||'|'||instance,'comment','Egen note',?,'' FROM pmc_rows WHERE instance='771114'", (datetime.datetime.now().isoformat(),))
    c.execute("UPDATE pmc_rows SET comment='Egen note' WHERE instance='771114'")
renewal.rebuild(db, force=True)
_, sp = save('KL-R5', [dl(14)], 'Bo', qid=qp)
R = rows3()
check(R['771114']['customer_status'] == 'Afventer salg' and sp['reverted'] == 1, f"Genvalg: linjen følger det aktuelle PMC-ark ({R['771114']['customer_status']})")
check(R['771114']['comment'] == 'Egen note', 'Programmets forrang for kommentaren bevares')
renewal.rebuild(db, force=True)
check(rows3()['771114']['customer_status'] == 'Afventer salg', '... også efter fuld ombygning')

print('   Opfølgning (ChatGPT) – ændret PMC-nøgle (nyt kundenavn i arket) efter manuelle ændringer:')
q17, _ = lsave('KL-R7', [dl(17, True)], 'Bo')
q18, _ = lsave('KL-R8', [dl(18, True)], 'Bo')
setst(17, 'Afventer kunden'); setst(17, 'Kunden har fravalgt')
with sqlite3.connect(db) as c:
    ev_before = c.execute('SELECT COUNT(*) FROM pmc_status_events').fetchone()[0]
pmc.save_import(db, 'pmc3.xlsx', pmc3('Afventer salg', 'TESTKUNDE SIGMA HOLDING A/S'), {}, {}); renewal.rebuild(db, force=True)
check(rows3()['771117']['customer_status'] == 'Kunden har fravalgt', 'Nyt kundenavn i arket: forrangen følger linjen (samme instans)')
renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'rids': [rows3()['771117']['rid']], 'field': 'comment', 'value': 'Kunden vil tænke over det', 'build': renewal.current_build(db)})
_, s17 = save('KL-R7', [dl(17)], 'Bo', qid=q17)
R = rows3()
check(R['771117']['customer_status'] == 'Kunden har fravalgt' and s17['reverted'] == 0 and s17['kept'] == 1,
      'Manuel status og forrang bevares, når lognøglen er ændret (ingen sikker forbindelse) – og det meldes')
check(R['771117']['comment'] == 'Kunden vil tænke over det', 'Kommentaren er uændret')
with sqlite3.connect(db) as c:
    ov17 = c.execute("SELECT value FROM field_overrides WHERE field='customer_status' AND line_key LIKE '%|771117'").fetchone()
    ev_after = c.execute('SELECT COUNT(*) FROM pmc_status_events').fetchone()[0]
check(ov17 and ov17[0] == 'Kunden har fravalgt' and ev_after >= ev_before, 'Forrangen og statushistorikken bevares')
_, s18 = save('KL-R8', [dl(18)], 'Bo', qid=q18)
check(rows3()['771118']['customer_status'] == 'Kunden har fravalgt' and s18['reverted'] == 0,
      'Uden sikker forbindelse til tilbuddets egen ændring (ny lognøgle) rulles heller ikke et uberørt fravalg tilbage – det sikre valg')
_, sd2 = lsave('KL-R5', [dl(14, True)], 'Bo', qid=qp)
check(sd2['declined_now'] == 1 and rows3()['771114']['customer_status'] == 'Kunden har fravalgt', 'Fravalgt igen i samme tilbud')
_, sn2 = save('KL-R5', [dl(14)], 'Bo', qid=qp)
check(rows3()['771114']['customer_status'] == 'Afventer salg' and sn2['reverted'] == 1 and rows3()['771114']['comment'] == 'Egen note',
      'Normalt genvalg uden manuel ændring virker fortsat (følger arket, kommentaren bevares)')

print('   Tilbagerulning kun i samme periode:')
qn, _ = lsave('KL-R6', [dl(16, True)], 'Bo')
E4 = dict(END3); E4[16] = END3[16] + datetime.timedelta(days=365)
ccwr3(E4); renewal.rebuild(db, force=True)
setst(16, 'Afventer kunden')
_, sn = save('KL-R6', [dl(16)], 'Bo', qid=qn)
check(rows3()['771116']['customer_status'] == 'Afventer kunden' and sn['reverted'] == 0, 'Fravalg fra en tidligere periode rulles ikke tilbage i den nye periode')

print('RESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
