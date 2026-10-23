"""#77 (v1.35.0): "Annullér booking…" – fejlbooket tilbud eller annulleret Cisco-ordre.
Plan uden ændringer, årsag og valg pr. linje (Fravælg med årsag / Tilbage til ikke behandlet), delvis og fuld annullering,
bookinglåsen forsvinder kun for de annullerede linjer, tilbuddet kan bookes igen, kun nuværende fornyelse, gentaget kald,
kontrolnøgle, rettigheder, samtidige forsøg, rollback ved logfejl og annullerede bookinger i Min uges highlights.
Uden server. Kun opdigtede data (TESTKUNDE RHO, Anna/Bo/Carl). Kør fra repo-roden: python tests/cancel_booking_test.py"""
import os, sys, io, json, sqlite3, datetime, threading
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, users, quote_sync, activity, locks, fun

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/cancel_booking.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
INST = lambda n: str(660200 + n)
with sqlite3.connect(db) as c:
    ids = {r[1]: r[0] for r in c.execute('SELECT id,display_name FROM employees')}
    users.set_access(c, '', ids['Anna'], ['renewal'], True)
    users.set_access(c, 'Anna', ids['Bo'], ['renewal'], False)
    users.set_access(c, 'Anna', ids['Carl'], ['ea'], False)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def svc(n, end):
    return {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '6%07d' % n, 'Status': 'ACTIVE', 'End Date': end.strftime('%d-%b-%Y'),
            'PAK/Serial Number': 'FOCR%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
            'End Customer ID': '882', 'End Customer Name': 'TESTKUNDE RHO A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
END = {n: T + datetime.timedelta(days=60 + n) for n in range(1, 11)}
def ccwr(ends):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, n in enumerate(sorted(ends)): ws.write_row(5 + i, 0, [svc(n, ends[n]).get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
ccwr(END)
# PMC-arket: linje 1–3 (linje 3 står "Afventer kunden" i arket)
pmc.save_import(db, 'pmc.xlsx', [{'row_number': n, 'customer': 'TESTKUNDE RHO A/S', 'product': 'C9300-48P', 'serial': 'FOCR%04d' % n, 'instance': INST(n),
                                  'service': 'SNT', 'expiry': END[n].strftime('%d-%m-%Y'), 'owner': 'Bo', 'customer_status': {3: 'Afventer kunden'}.get(n, ''),
                                  'comment': '', 'opportunity': str(100 * n), 'selection': 'Tilvalgt', 'offer': ''} for n in range(1, 4)], {}, {})
renewal.rebuild(db, force=True)

def qline(n, excluded=False):
    return {'product': 'C9300-48P', 'serial': 'FOCR%04d' % n, 'instance': INST(n), 'qty': '1', 'service': 'C4P', 'major_minor': 'Major',
            'start': '46000', 'end': '46365', 'net_usd': '100', 'excluded': excluded}
def save(draft, lines, status='Sendt til kunden'):
    with sqlite3.connect(db) as c:
        v = (c.execute("SELECT MAX(version) FROM quotes WHERE draft=?", (draft,)).fetchone()[0] or 0) + 1
        c.execute("INSERT INTO quotes(kind,name,draft,version,created,lines,owner,status,dg,fx) VALUES('renewal','TESTKUNDE RHO A/S',?,?,?,?,'Bo',?,'20','6.9')",
                  (draft, v, datetime.datetime.now().isoformat(timespec='seconds'), json.dumps(lines), status))
        qid = c.execute('SELECT last_insert_rowid()').fetchone()[0]
    quote_sync.sync_saved(db, qid, 'Bo')
    return qid
def rows(): return {r['instance']: r for r in renewal.search(db, {'q': 'TESTKUNDE RHO'})['rows']}
def st(n): return rows()[INST(n)]['customer_status']
def cat(n): return rows()[INST(n)]['status_cat_key']
def lock(n): return rows()[INST(n)].get('lock')
def book(qid, actor='Bo'):
    activity.set_context(actor, 'testprofil')
    return quote_sync.book(db, qid, actor, True, True)
def cancel(qid, actor='Bo', **data):
    activity.set_context(actor, 'testprofil')
    return quote_sync.cancel(db, qid, data, actor)
def plan(qid, actor='Bo', **kw): return cancel(qid, actor, **kw)['plan']
def q1(sql, *a):
    with sqlite3.connect(db) as c: return c.execute(sql, a).fetchone()
def nlog(**kw):
    w = ' AND '.join(f'{k}=?' for k in kw) or '1'
    return q1(f'SELECT COUNT(*) FROM activity_log WHERE {w}', *kw.values())[0]
def err(fn, cls=ValueError):
    try:
        fn(); return None
    except cls as e:
        return e
def ident(n): return 'I:' + INST(n)
def snap():
    with sqlite3.connect(db) as c:
        return (c.execute('SELECT id,undone_at,cancel_reason FROM quote_line_sync ORDER BY id').fetchall(),
                c.execute('SELECT id,status,booked_at,booking_cancelled_at FROM quotes ORDER BY id').fetchall(),
                [r['customer_status'] for r in rows().values()], nlog())

print('1) Udgangspunkt – tilbud KL-7001 booket (linje 1–4):')
QA = save('KL-7001', [qline(1), qline(2), qline(3), qline(4)])
r = book(QA)
check(r['booked_now'] == 4 and all(st(n) == 'Booket' and lock(n)['kind'] == 'quote' for n in (1, 2, 3, 4)), 'Fire linjer er Booket og låst af KL-7001')
check(q1('SELECT status FROM quotes WHERE id=?', QA)[0] == 'Godkendt', 'Bookingen satte tilbuddet til Godkendt')

print('2) Plan uden ændringer:')
s0 = snap()
p = plan(QA)
check(len(p['lines']) == 4 and p['key'] and set(p['reasons']) == {'Fejlbooket', 'Cisco-ordre annulleret', 'Andet'} and 'Kunden har fravalgt' in p['decline_statuses'],
      'Planen viser fire linjer, årsager og fravalgsårsager fra statuses.py')
check(snap() == s0, 'Planen gemmer intet og skriver ingen hændelse')

print('3) Validering – intet gemmes:')
for label, kw, cls in (('Uden årsag', {'lines': [ident(1)], 'action': 'reset'}, ValueError),
                       ('"Andet" uden tekst', {'lines': [ident(1)], 'reason': 'Andet', 'action': 'reset'}, ValueError),
                       ('Uden valg for linjerne', {'lines': [ident(1)], 'reason': 'Fejlbooket'}, ValueError),
                       ('Fravælg uden fravalgsårsag', {'lines': [ident(1)], 'reason': 'Fejlbooket', 'action': 'decline'}, ValueError),
                       ('Fravalgsårsag uden for listen', {'lines': [ident(1)], 'reason': 'Fejlbooket', 'action': 'decline', 'decline_status': 'Booket'}, ValueError)):
    k = plan(QA, lines=kw['lines'])['key']
    e = err(lambda: cancel(QA, confirm=True, key=k, **kw), cls)
    check(e is not None and snap() == s0, f'{label}: afvist – intet ændret')
e = err(lambda: cancel(QA, confirm=True, key='forkert', lines=[ident(1)], reason='Fejlbooket', action='reset'), quote_sync.Conflict)
check(e is not None and e.data.get('plan') and snap() == s0, 'Forkert kontrolnøgle: afvist med den aktuelle plan')

print('4) Rettigheder:')
k = plan(QA, lines=[ident(1)])['key']
e = err(lambda: cancel(QA, 'Carl', confirm=True, key=k, lines=[ident(1)], reason='Fejlbooket', action='reset'), users.Forbidden)
check(e is not None and snap() == s0, 'Profil uden ret til at rette i Fornyelsesoverblikket (EA): afvist (403) – intet ændret')

print('5) Delvis annullering – linje 1 fravælges (Cisco-ordre annulleret):')
n_ev = nlog(action='quote_booking_cancelled')
k = plan(QA, lines=[ident(1)])['key']
r = cancel(QA, confirm=True, key=k, lines=[ident(1)], reason='Cisco-ordre annulleret', text='Kunden trak ordren (opdigtet)', action='decline',
           decline_status='Kunden har fravalgt')
check(r['ok'] and r['cancelled'] == 1 and r['declined'] == 1 and not r['all'] and r['remaining'] == 3, f"Én linje annulleret, tre stadig booket ({r['message']})")
check(st(1) == 'Kunden har fravalgt' and cat(1) == 'declined' and not lock(1), 'Linje 1: Fravalgt med den valgte årsag – ingen bookinglås')
check(all(st(n) == 'Booket' and lock(n)['kind'] == 'quote' for n in (2, 3, 4)), 'Linje 2–4 er uændret Booket og låst')
check(q1('SELECT booked_at FROM quotes WHERE id=?', QA)[0] != '', 'Tilbuddet er stadig booket (delvis annullering)')
rec = q1("SELECT undone_at,undone_by,cancel_reason FROM quote_line_sync WHERE ident=? AND action='booked'", ident(1))
check(rec[0] and rec[1] == 'Bo' and rec[2] == 'Cisco-ordre annulleret: Kunden trak ordren (opdigtet)', 'Bookingposten er bevaret og markeret annulleret med person og årsag')
ev = q1("SELECT entity_key,actor,details FROM activity_log WHERE action='quote_booking_cancelled' ORDER BY id DESC LIMIT 1")
lv = q1("SELECT old_value,new_value,reason,ref FROM activity_log WHERE action='line_status' AND entity_key=? ORDER BY id DESC LIMIT 1", ident(1))
check(nlog(action='quote_booking_cancelled') == n_ev + 1 and ev[0] == 'renewal:KL-7001' and ev[1] == 'Bo' and json.loads(ev[2])['cancelled'] == 1,
      'Aktivitetsloggen: "Booking annulleret" på tilbuddet med person og antal')
check(lv == ('Booket', 'Kunden har fravalgt', 'Booking annulleret – Cisco-ordre annulleret: Kunden trak ordren (opdigtet)', 'KL-7001 v1'),
      f'Aktivitetsloggen: linjens statusskift med årsag og tilbudsreference ({lv})')

print('6) Fuld annullering – fælles valg og valg pr. linje:')
k = plan(QA)['key']
r = cancel(QA, confirm=True, key=k, reason='Fejlbooket', action='reset', per_line={ident(4): {'action': 'decline', 'status': 'Anden partner'}})
check(r['cancelled'] == 3 and r['reset'] == 2 and r['declined'] == 1 and r['all'] and r['remaining'] == 0, f"Tre linjer annulleret ({r['message']})")
check(st(2) == '' and st(4) == 'Anden partner' and not lock(2) and not lock(4), 'Linje 2: tilbage til ikke behandlet (tom status); linje 4: Fravalgt (Anden partner)')
check(st(3) == '' and rows()[INST(3)]['ov']['customer_status']['local'], 'Linje 3 (PMC-arket har "Afventer kunden"): tom status med programmets forrang – arket sætter ikke status tilbage')
check(cat(2) == 'in_progress', 'Linje 2 tæller efter de almindelige regler: I gang via tilbuddet, der stadig findes (ikke Booket)')
qa = q1('SELECT booked_at,booking_cancelled_at,booking_cancelled_by,booking_cancel_reason,status FROM quotes WHERE id=?', QA)
check(qa[0] == '' and qa[1] and qa[2] == 'Bo' and qa[3] == 'Fejlbooket' and qa[4] == 'Sendt til kunden',
      f'Tilbuddet er ikke længere booket, er mærket "Booking annulleret", og status er tilbage fra Godkendt ({qa})')

print('7) Gentaget kald ændrer intet:')
s1 = snap()
r = cancel(QA, confirm=True, key=plan(QA)['key'], reason='Fejlbooket', action='reset')
check(r.get('unchanged') and snap() == s1, 'Ingen aktiv booking tilbage: intet ændret og ingen hændelse')

print('8) Tilbuddet kan bookes igen; låsen forsvinder kun for de annullerede linjer:')
r = book(QA)
check(r['booked_now'] == 2 and st(2) == 'Booket' and st(3) == 'Booket' and lock(2)['ref'] == 'KL-7001 v1' and st(1) == 'Kunden har fravalgt' and st(4) == 'Anden partner',
      'KL-7001 er booket igen: linje 2 og 3 bliver Booket; de fravalgte linjer forbliver Fravalgt')
QB = save('KL-7002', [qline(2)])
e = err(lambda: book(QB), quote_sync.Conflict)
check(e is not None and st(2) == 'Booket' and lock(2)['ref'] == 'KL-7001 v1', 'Et andet tilbud kan ikke booke linje 2, så længe KL-7001s booking gælder')
cancel(QA, confirm=True, key=plan(QA, lines=[ident(2)])['key'], lines=[ident(2)], reason='Fejlbooket', text='Skulle have været KL-7002 (opdigtet)', action='reset')
check(not lock(2) and lock(3)['ref'] == 'KL-7001 v1', 'Efter annullering af linje 2 er kun dens lås væk – linje 3 er stadig låst af KL-7001')
r = book(QB)
check(r['booked_now'] == 1 and lock(2)['ref'] == 'KL-7002 v1', 'Nu kan linje 2 bookes i KL-7002')

print('9) Kun bookinger i den nuværende fornyelse:')
QC = save('KL-7003', [qline(5), qline(6)])
book(QC)
E2 = dict(END); E2[5] = END[5] + datetime.timedelta(days=365)
ccwr(E2); renewal.rebuild(db)
p = plan(QC)
check([l['line'] for l in p['lines']] == [INST(6)] and any(x['line'] == INST(5) for x in p['skipped']),
      'Linje 5 har fået en ny Cisco-periode: den gamle periodes booking kan ikke annulleres (vises som sprunget over)')
hist5 = q1("SELECT status FROM period_history WHERE kind='line' AND key=?", ident(5))
check(hist5 == ('Booket',), 'Den tidligere periodes Booket står uændret i periodehistorikken')

print('10) Rollback ved logfejl:')
real = activity.log
def boom(c, action, *a, **kw):
    if action == 'quote_booking_cancelled': raise RuntimeError('logfejl (test)')
    return real(c, action, *a, **kw)
s2 = snap()
activity.log = boom
k = plan(QC)['key']
e = err(lambda: cancel(QC, confirm=True, key=k, reason='Fejlbooket', action='reset'), RuntimeError)
activity.log = real
check(e is not None and snap() == s2 and st(6) == 'Booket' and lock(6)['kind'] == 'quote', 'Logfejl: intet ændret (status, bookingpost, tilbud og log)')

print('11) Samtidige forsøg – kun ét gennemføres:')
k = plan(QC)['key']
out = []
def go():
    try: out.append('ok' if cancel(QC, confirm=True, key=k, reason='Fejlbooket', action='reset').get('cancelled') else 'uændret')
    except quote_sync.Conflict: out.append('konflikt')
th = [threading.Thread(target=go) for _ in range(2)]
[t.start() for t in th]; [t.join() for t in th]
check(sorted(out) in (['konflikt', 'ok'], ['ok', 'uændret']) and st(6) == '' and nlog(action='quote_booking_cancelled') == n_ev + 4,
      f'To samtidige forsøg: ét annullerer, det andet ændrer intet ({out})')

print('12) Annullerede bookinger tæller ikke i Min uges highlights:')
with sqlite3.connect(db) as c:
    gone = quote_sync.cancelled_booking_events(c)
    evs = fun._canon_events(c, lambda v: str(v or '').strip(), '0000')
ref1 = q1("SELECT ref_event FROM quote_line_sync WHERE ident=? AND action='booked'", ident(1))[0]
check(ref1 in gone, 'Bookinghændelsen for linje 1 er registreret som annulleret')
booked_evs = [e for e in evs if e['new'] in locks.BOOKED and e['old'] not in locks.BOOKED]
check(any(e['cancelled'] for e in booked_evs) and any(not e['cancelled'] for e in booked_evs),
      'Highlights skelner annullerede bookinger (tælles ikke) fra gyldige (tælles)')

print('13) Gennemgang af PR #78: ny import mellem genopbygning og skrivelås – afvises uden ændringer:')
QD = save('KL-7004', [qline(7), qline(8)])
book(QD)
k7 = plan(QD, lines=[ident(7)])['key']
s3 = snap()
real_rebuild = quote_sync.renewal.rebuild
E3 = dict(E2); E3[7] = END[7] + datetime.timedelta(days=365); E3[8] = END[8] + datetime.timedelta(days=365)
def rebuild_then_import(dbp, force=False):
    real_rebuild(dbp, force)
    quote_sync.renewal.rebuild = real_rebuild
    ccwr(E3)   # en Cisco-import committer netop mellem genopbygningen og skrivelåsen
quote_sync.renewal.rebuild = rebuild_then_import
e = err(lambda: cancel(QD, confirm=True, key=k7, lines=[ident(7)], reason='Fejlbooket', action='reset'), quote_sync.Conflict)
quote_sync.renewal.rebuild = real_rebuild
check(e is not None and e.data.get('stale') and 'ændret' in str(e), f'Annulleringen afvises (data ændret) ({e})')
s4 = snap()
check(s4[0] == s3[0] and s4[1] == s3[1] and s4[3] == s3[3], 'Ingen bookingposter, tilbud eller hændelser er ændret')
renewal.rebuild(db)
h7 = q1("SELECT status FROM period_history WHERE kind='line' AND key=?", ident(7))
h8 = q1("SELECT status FROM period_history WHERE kind='line' AND key=?", ident(8))
check(h7 == ('Booket',) and h8 == ('Booket',), f'Den tidligere fornyelses Booket er bevaret i periodehistorikken for begge linjer ({h7}, {h8})')
check(plan(QD)['lines'] == [], 'Efter den nye Cisco-periode er der intet at annullere i den nuværende fornyelse')

print('14) Gennemgang af PR #78: delvis annullering – kun valgte linjer; tom liste annullerer ikke alt:')
QE = save('KL-7005', [qline(9), qline(10)])
book(QE)
e = err(lambda: cancel(QE, confirm=True, key=plan(QE)['key'], lines=[], reason='Fejlbooket', action='reset'))
check(e is not None and st(9) == st(10) == 'Booket', 'En tom linjeliste afvises – intet annulleres')
k9 = plan(QE, lines=[ident(9)])['key']
e = err(lambda: cancel(QE, confirm=True, key=k9, lines=[ident(9), 'I:FINDES-IKKE'], reason='Fejlbooket', action='reset'), quote_sync.Conflict)
check(e is not None and st(9) == 'Booket', 'En valgt linje, der ikke (længere) kan annulleres: afvist med ny oversigt – intet ændret')
r = cancel(QE, confirm=True, key=k9, lines=[ident(9)], reason='Fejlbooket', action='reset')
check(r['cancelled'] == 1 and st(9) == '' and not lock(9) and st(10) == 'Booket' and lock(10)['ref'] == 'KL-7005 v1',
      'Kun linje 9 er annulleret; linje 10 er stadig Booket og låst')
check(q1("SELECT undone_at FROM quote_line_sync WHERE ident=? AND action='booked'", ident(10))[0] == '', 'Linje 10s bookingpost er urørt')

print('15) Gennemgang af PR #78: tilbudsversioner – kun nyeste version; log og status følger den version, der bookede:')
QF1 = save('KL-7006', [qline(4)], status='Sendt til kunden')
# linje 4 er Fravalgt (afsnit 6) – sæt den tilbage til tom, så v1 kan booke
renewal.update(db, {'reason': 'Test (opdigtet)', 'rids': [rows()[INST(4)]['rid']], 'field': 'customer_status', 'value': '', 'build': renewal.search(db, {'q': 'TESTKUNDE RHO'})['build']})
book(QF1)
quote_sync.reopen(db, QF1, 'Bo')
QF2 = save('KL-7006', [qline(4), qline(1)], status='Sendt til kunden')
renewal.update(db, {'reason': 'Test (opdigtet)', 'rids': [rows()[INST(1)]['rid']], 'field': 'customer_status', 'value': '', 'build': renewal.search(db, {'q': 'TESTKUNDE RHO'})['build']})
book(QF2)
check(st(4) == 'Booket' and st(1) == 'Booket' and lock(4)['ref'].startswith('KL-7006') and lock(1)['ref'].startswith('KL-7006'), 'v1 bookede linje 4; v2 bookede linje 1')
with sqlite3.connect(db) as c:
    c.row_factory = sqlite3.Row
    check(quote_sync.cancellable(c, quote_sync._quote(c, QF1)) == 0 and quote_sync.cancellable(c, quote_sync._quote(c, QF2)) == 2,
          'Knappen findes kun på den nyeste version (v1: 0, v2: 2 linjer)')
e = err(lambda: plan(QF1))
check(e is not None and 'nyeste version' in str(e), 'Annullering fra v1 afvises – åbn den nyeste version')
p2 = plan(QF2)
bi = {l['ident']: l['booked_in'] for l in p2['lines']}
check(bi == {ident(4): ['KL-7006 v1'], ident(1): ['KL-7006 v2']}, f'Planen viser, hvilken version der bookede hver linje ({bi})')
r = cancel(QF2, confirm=True, key=p2['key'], reason='Fejlbooket', action='reset')
v = {qid: q1('SELECT status,booked_at FROM quotes WHERE id=?', qid) for qid in (QF1, QF2)}
check(r['all'] and v[QF2] == ('Sendt til kunden', '') and v[QF1][1] == '' and v[QF1][0] != 'Godkendt',
      f'Begge versioner: ingen forældreløs Godkendt og ingen booked_at ({v})')
lg = {k: q1("SELECT ref FROM activity_log WHERE action='line_status' AND entity_key=? ORDER BY id DESC LIMIT 1", k)[0] for k in (ident(4), ident(1))}
check(lg == {ident(4): 'KL-7006 v1', ident(1): 'KL-7006 v2'}, f'Linjernes annulleringslog peger på den version, der bookede ({lg})')

print('16) Gennemgang af PR #78 (ad1a139): bekræftelsen er bundet til den viste bookingrevision:')
kA = plan(QE, lines=[ident(10)])['key']   # bruger A ser oversigten (linje 10 booket i KL-7005)
# bruger B annullerer og genbooker samme tilbud/linje imens
cancel(QE, 'Anna', confirm=True, key=plan(QE)['key'], reason='Fejlbooket', action='reset')
book(QE, 'Anna')
rec_new = q1("SELECT id FROM quote_line_sync WHERE ident=? AND action='booked' AND undone_at='' ORDER BY id DESC LIMIT 1", ident(10))
check(st(10) == 'Booket' and lock(10)['ref'] == 'KL-7005 v1' and rec_new, 'B har annulleret og booket linje 10 igen (ny bookingpost)')
s5 = snap()
e = err(lambda: cancel(QE, confirm=True, key=kA, lines=[ident(10)], reason='Fejlbooket', action='reset'), quote_sync.Conflict)
check(e is not None and e.data.get('plan') and e.data['plan']['key'] != kA and {l['ident'] for l in e.data['plan']['lines']} == {ident(9), ident(10)},
      'A bekræfter med den gamle oversigts nøgle: afvist (409) med den nye, fulde oversigt')
check(snap() == s5 and st(10) == 'Booket' and q1("SELECT undone_at FROM quote_line_sync WHERE id=?", rec_new[0])[0] == '',
      'Den nye booking er urørt – intet ændret og ingen hændelse')
r = cancel(QE, confirm=True, key=e.data['plan']['key'], lines=[ident(10)], reason='Fejlbooket', action='reset')
check(r['cancelled'] == 1 and st(10) == '' and st(9) == 'Booket', 'Efter aktiv bekræftelse af den nye oversigt annulleres kun den valgte linje')

with sqlite3.connect(db) as c:
    check(activity.verify(c)['ok'], 'Aktivitetsloggen er intakt')
print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
