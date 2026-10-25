"""Leverance 3 (#63): første booking låser – to tilbud på samme linje, samtidige bookinger, manuel Booket med årsag,
eksisterende manuelle markeringer, Ophæv manuel Booket, fjernelse/kurv rører ikke bookingen, ny periode og alle linjer
fravalgt. Uden server. Kun opdigtede data (TESTKUNDE, Anna/Bo/Carl). Kør fra repo-roden: python tests/booking_lock_test.py"""
import os, sys, io, json, sqlite3, datetime, threading
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, users, quote_sync, periods, activity, baskets, locks

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/booking_lock.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
INST = lambda n: str(550100 + n)
with sqlite3.connect(db) as c:
    ids = {r[1]: r[0] for r in c.execute('SELECT id,display_name FROM employees')}
    users.set_access(c, '', ids['Anna'], ['renewal'], True)
    users.set_access(c, 'Anna', ids['Bo'], ['renewal'], False)
    users.set_access(c, 'Anna', ids['Carl'], ['ea'], False)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def svc(n, end):
    return {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '5%07d' % n, 'Status': 'ACTIVE', 'End Date': end.strftime('%d-%b-%Y'),
            'PAK/Serial Number': 'FOCL%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
            'End Customer ID': '881', 'End Customer Name': 'TESTKUNDE LAMBDA A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
END = {n: T + datetime.timedelta(days=60 + n) for n in range(1, 17)}
def ccwr(ends):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, n in enumerate(sorted(ends)): ws.write_row(5 + i, 0, [svc(n, ends[n]).get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
ccwr(END)
# PMC-arket: linje 1-6. Linje 5 står "Booket" i arket (eksisterende manuel markering uden årsag); linje 6 "Afventer kunden".
pmc.save_import(db, 'pmc.xlsx', [{'row_number': n, 'customer': 'TESTKUNDE LAMBDA A/S', 'product': 'C9300-48P', 'serial': 'FOCL%04d' % n, 'instance': INST(n),
                                  'service': 'SNT', 'expiry': END[n].strftime('%d-%m-%Y'), 'owner': 'Bo', 'customer_status': {5: 'Booket', 6: 'Afventer kunden'}.get(n, ''),
                                  'comment': '', 'opportunity': str(100 * n), 'selection': 'Tilvalgt', 'offer': ''} for n in range(1, 7)], {}, {})
renewal.rebuild(db, force=True)

def qline(n, excluded=False):
    return {'product': 'C9300-48P', 'serial': 'FOCL%04d' % n, 'instance': INST(n), 'qty': '1', 'service': 'C4P', 'major_minor': 'Major',
            'start': '46000', 'end': '46365', 'net_usd': '100', 'excluded': excluded}
def save(draft, lines, actor='Bo', qid=None):
    with sqlite3.connect(db) as c:
        if qid is None:
            v = (c.execute("SELECT MAX(version) FROM quotes WHERE draft=?", (draft,)).fetchone()[0] or 0) + 1
            c.execute("INSERT INTO quotes(kind,name,draft,version,created,lines,owner,status,dg,fx) VALUES('renewal','TESTKUNDE LAMBDA A/S',?,?,?,?,'Bo','Kladde','20','6.9')",
                      (draft, v, datetime.datetime.now().isoformat(timespec='seconds'), json.dumps(lines)))
            qid = c.execute('SELECT last_insert_rowid()').fetchone()[0]
        else:
            c.execute('UPDATE quotes SET lines=? WHERE id=?', (json.dumps(lines), qid))
    quote_sync.sync_saved(db, qid, actor)
    return qid
def rows():
    return {r['instance']: r for r in renewal.search(db, {'q': 'TESTKUNDE LAMBDA'})['rows']}
def st(n): return rows()[INST(n)]['customer_status']
def build(): return renewal.search(db, {'q': 'TESTKUNDE LAMBDA'})['build']
def set_status(ns, value, reason='', actor='Bo'):
    activity.set_context(actor, 'testprofil')
    R = rows()
    return renewal.update(db, {'rids': [R[INST(n)]['rid'] for n in ns], 'field': 'customer_status', 'value': value, 'reason': reason, 'build': build()})
def book(qid, actor='Bo', ack=True):
    activity.set_context(actor, 'testprofil')
    return quote_sync.book(db, qid, actor, True, ack)
def err(fn):
    try:
        fn(); return None
    except (ValueError, quote_sync.Conflict) as e:
        return e
def q1(sql, *a):
    with sqlite3.connect(db) as c: return c.execute(sql, a).fetchone()
def nlog(**kw):
    w = ' AND '.join(f'{k}=?' for k in kw) or '1'
    return q1(f'SELECT COUNT(*) FROM activity_log WHERE {w}', *kw.values())[0]
def lock(n):
    return rows()[INST(n)].get('lock')

print('1) Første booking låser – en anden booking af samme linje/periode afvises, også med overlap-bekræftelse:')
QA = save('KL-5001', [qline(1), qline(2)])
QB = save('KL-5002', [qline(1), qline(3)])
r = book(QA)
check(r['booked_now'] == 2 and st(1) == st(2) == 'Booket', 'Tilbud A booket: linje 1 og 2 er Booket')
check(lock(1) and lock(1)['kind'] == 'quote' and lock(1)['label'] == 'Booket i KL-5001 v1', f"Låsen viser referencen til den oprindelige booking ({lock(1)})")
n0, s3 = nlog(), st(3)
e = err(lambda: book(QB, ack=True))
check(isinstance(e, quote_sync.Conflict) and e.data.get('locked') and e.data['locked'][0]['line'] == INST(1) and 'KL-5001' in e.data['locked'][0]['label'],
      'Tilbud B afvises – selv med overlap-bekræftelse – og låsen peger på KL-5001')
check(st(3) == s3 and not q1('SELECT booked_at FROM quotes WHERE id=?', QB)[0] and nlog() == n0, 'Intet er ændret i tilbud B eller på linje 3, og intet er logget')
p = quote_sync.book(db, QB, 'Bo', False, False)['plan']
check(p['locked'] and 'fjern linjen fra dette tilbud' in p['locked'][0]['reason'], 'Planen før booking forklarer, at linjen skal fjernes fra tilbud B')
with sqlite3.connect(db) as c:
    c.row_factory = sqlite3.Row
    ql = locks.quote_locks(c, dict(c.execute('SELECT * FROM quotes WHERE id=?', (QB,)).fetchone()))
check([x['instance'] for x in ql if not x['own']] == [INST(1)], 'Tilbudsredigeringen får linje 1 som låst (gråtones) i tilbud B')

print('2) Fjernelse/fravalg i det andet tilbud ændrer ikke den oprindelige booking:')
save('KL-5002', [qline(1, True), qline(3)], qid=QB)
check(st(1) == 'Booket' and lock(1)['kind'] == 'quote', 'Linje 1 fravalgt i tilbud B: forbliver Booket og låst af KL-5001')
r = book(QB)
check(r['booked_now'] == 1 and st(3) == 'Booket' and st(1) == 'Booket', 'Efter fravalg af linje 1 kan tilbud B bookes (kun linje 3)')
e = err(lambda: book(QB))
check(isinstance(e, quote_sync.Conflict) and e.data.get('already'), 'Gentaget booking af samme tilbud: "allerede booket" – ingen dublet')
check(q1("SELECT COUNT(*) FROM quote_line_sync WHERE ident=? AND action='booked' AND undone_at=''", 'I:' + INST(1))[0] == 1, 'Kun én bookingpost på linje 1')

print('3) Genåbn tilbud frigiver ikke låsen; samme tilbud kan bookes igen:')
quote_sync.reopen(db, QA, 'Bo')
check(st(1) == 'Booket' and lock(1)['kind'] == 'quote', 'Genåbnet tilbud A: linje 1 er stadig Booket og låst')
e = err(lambda: set_status([1], 'Afventer kunden', actor='Bo'))
check(e and 'booket i KL-5001' in str(e) and st(1) == 'Booket', 'En almindelig statusændring kan ikke frigive en tilbudsbooking')
r = book(QA)
check(r.get('booked_now') == 0 and len(r['already']) == 2, 'Tilbud A kan bookes igen efter Genåbn (egen booking – "allerede Booket")')

print('4) Samtidige bookingforsøg – kun én vinder:')
QC = save('KL-5003', [qline(4)])
QD = save('KL-5004', [qline(4)])
res = {}
def go(q):
    try:
        res[q] = ('ok', book(q, ack=True))
    except Exception as ex:
        res[q] = ('fejl', ex)
ts = [threading.Thread(target=go, args=(q,)) for q in (QC, QD)]
[t.start() for t in ts]; [t.join() for t in ts]
wins = [q for q, v in res.items() if v[0] == 'ok']
loss = [v[1] for q, v in res.items() if v[0] != 'ok']
check(len(wins) == 1 and len(loss) == 1 and isinstance(loss[0], quote_sync.Conflict) and loss[0].data.get('locked'),
      f'To samtidige bookinger af linje 4: én lykkes, den anden afvises med låsen ({[type(x).__name__ for x in loss]})')
check(q1("SELECT COUNT(*) FROM quote_line_sync WHERE ident=? AND action='booked'", 'I:' + INST(4))[0] == 1, 'Kun én bookingpost på linje 4')

print('5) Manuel Booket kræver årsag og låser:')
n1 = nlog()
e = err(lambda: set_status([7], 'Booket', reason='   '))
check(e and 'årsag' in str(e).lower() and st(7) == '' and nlog() == n1, 'Blank årsag afvises – intet ændret og intet logget')
set_status([7], 'Booket', reason='Kunden har bekræftet pr. telefon (opdigtet)', actor='Anna')
ev = q1("SELECT actor,reason,new_value FROM activity_log WHERE entity_key=? AND action='line_status' ORDER BY id DESC LIMIT 1", 'I:' + INST(7))
check(ev == ('Anna', 'Kunden har bekræftet pr. telefon (opdigtet)', 'Booket'), f'Person (sat af serveren), årsag og ny status står i aktivitetsloggen ({ev})')
check(lock(7)['kind'] == 'manual' and 'Manuelt markeret Booket' in lock(7)['label'] and 'Kunden har bekræftet' in lock(7)['label'] and 'KL-' not in lock(7)['label'],
      f"Låsen vises som \"Manuelt markeret Booket\" med årsag – uden opfundet tilbudsreference ({lock(7)['label']})")
QE = save('KL-5005', [qline(7)])
e = err(lambda: book(QE, ack=True))
check(isinstance(e, quote_sync.Conflict) and 'Manuelt markeret Booket' in e.data['locked'][0]['label'], 'Et tilbud med den manuelt bookede linje kan ikke bookes')
e = err(lambda: set_status([7], '', actor='Bo'))
check(e and 'Ophæv manuel Booket' in str(e) and st(7) == 'Booket', 'En almindelig statusændring kan ikke fjerne den manuelle markering')
set_status([7], 'Booket til EOS', reason='Rettet til EOS (opdigtet)')
check(st(7) == 'Booket til EOS' and lock(7)['kind'] == 'manual', 'Skift mellem Booket-statusser er tilladt (linjen forbliver låst)')

print('6) Eksisterende manuel Booket (fra PMC-arket, uden årsag) låser – årsagen opfindes ikke:')
check(st(5) == 'Booket' and lock(5)['kind'] == 'manual' and lock(5)['reason'] == locks.UNKNOWN_REASON and lock(5)['by'] == '',
      f"Linje 5: \"{lock(5)['label']}\" – ingen opdigtet årsag eller person")
QF = save('KL-5006', [qline(5)])
e = err(lambda: book(QF, ack=True))
check(isinstance(e, quote_sync.Conflict), 'Linje 5 kan ikke bookes i et tilbud')
R = rows()
r = renewal.update(db, {'rids': [R[INST(5)]['rid']], 'action': 'follow_pmc', 'field': '', 'build': build()})
check(st(5) == 'Booket', '"Følg PMC-arket igen" ændrer ikke en låst linje')

print('7) Ophæv manuel Booket – årsag, kun manuelle markeringer, status genberegnes:')
R = rows()
try:
    locks.release_manual(db, {'rids': [R[INST(7)]['rid']], 'build': build(), 'reason': ''}); ok = False
except ValueError:
    ok = st(7) == 'Booket til EOS'
check(ok, 'Uden årsag: afvist, intet ændret')
try:
    locks.release_manual(db, {'rids': [R[INST(1)]['rid']], 'build': build(), 'reason': 'Forkert'}); ok = False
except ValueError as ex:
    ok = 'tilbudsbooking kan ikke ophæves' in str(ex) and st(1) == 'Booket'
check(ok, 'En tilbudsbooking kan ikke ophæves med handlingen – intet ændret')
activity.set_context('Bo', 'testprofil')
n2 = nlog(action='manual_booked_released')
r = locks.release_manual(db, {'rids': [R[INST(7)]['rid'], R[INST(1)]['rid'], R[INST(6)]['rid']], 'build': build(), 'reason': 'Fejlregistrering – kunden har ikke bestilt (opdigtet)'})
check(r['released'] == 1 and {s['line'] for s in r['skipped']} == {INST(1), INST(6)}, 'Kun den manuelle markering ophæves; tilbudsbookingen og den ubookede linje springes over')
check(st(7) == '' and not lock(7) and rows()[INST(7)]['status_cat_key'] == 'in_progress',
      'Linje 7: status genberegnet efter øvrige kilder – I gang via det ubookede tilbud KL-5005, ikke længere låst')
ev = q1("SELECT actor,reason,old_value,new_value,details FROM activity_log WHERE action='manual_booked_released' ORDER BY id DESC LIMIT 1")
check(nlog(action='manual_booked_released') == n2 + 1 and ev[0] == 'Bo' and 'Fejlregistrering' in ev[1] and ev[2:4] == ('Booket til EOS', '')
      and json.loads(ev[4])['tidligere årsag'] == 'Rettet til EOS (opdigtet)', 'Ophævelsen er logget med person, årsag, før/efter og den tidligere årsag')
r = book(QE, ack=True)
check(r['booked_now'] == 1 and lock(7)['kind'] == 'quote', 'Nu kan tilbuddet med linje 7 bookes')
locks.release_manual(db, {'rids': [rows()[INST(5)]['rid']], 'build': build(), 'reason': 'Arkets Booket var forkert (opdigtet)'})
check(st(5) == '' and rows()[INST(5)]['ov']['customer_status']['local'], 'Linje 5 (arkets Booket): status tom med programmets forrang – arket sætter ikke Booket tilbage')
pmc.save_import(db, 'pmc2.xlsx', [{'row_number': n, 'customer': 'TESTKUNDE LAMBDA A/S', 'product': 'C9300-48P', 'serial': 'FOCL%04d' % n, 'instance': INST(n),
                                   'service': 'SNT', 'expiry': END[n].strftime('%d-%m-%Y'), 'owner': 'Bo', 'customer_status': {5: 'Booket', 6: 'Afventer kunden'}.get(n, ''),
                                   'comment': '', 'opportunity': str(100 * n), 'selection': 'Tilvalgt', 'offer': ''} for n in range(1, 7)], {}, {})
renewal.rebuild(db, force=True)
check(st(5) == '', 'Ny PMC-import med "Booket" genopliver ikke den ophævede markering')
set_status([6], 'Booket', reason='Ordre modtaget (opdigtet)')
locks.release_manual(db, {'rids': [rows()[INST(6)]['rid']], 'build': build(), 'reason': 'Forkert linje (opdigtet)'})
check(st(6) == 'Afventer kunden', 'PMC-linje med en anden arkstatus: følger arket igen ("Afventer kunden") efter ophævelse')

print('8) Kurve rører ikke bookingen:')
bk = baskets.move(db, {'source': 'overview', 'rids': [rows()[INST(1)]['rid'], rows()[INST(8)]['rid']], 'build': build(), 'target': {'new': {'name': 'Lambda'}}, 'confirm': True}, 'Bo')
pl = baskets.close(db, {'basket_id': bk['target_id'], 'action': 'close'}, 'Bo')['plan']
baskets.close(db, {'basket_id': bk['target_id'], 'action': 'close', 'confirm': True, 'key': pl['key'], 'reason': 'Færdig', 'ack_unfinished': True}, 'Bo')
baskets.reopen(db, {'basket_id': bk['target_id'], 'reason': 'igen'}, 'Bo')
check(st(1) == 'Booket' and lock(1)['kind'] == 'quote', 'Afslut og genåbn kurv: den oprindelige booking og låsen er uændrede')
d = baskets.detail(db, bk['target_id'])
check(next(x for x in d['lines'] if x['instance'] == INST(1))['lock']['label'] == 'Booket i KL-5001 v1', 'Kurvsiden viser låsen med reference')

print('9) Ny fornyelsesperiode – den gamle lås blokerer ikke den nye:')
E2 = dict(END); E2[2] = END[2] + datetime.timedelta(days=400)
ccwr(E2)
renewal.rebuild(db)
check(st(2) == '' and not lock(2), 'Cisco viser en ny periode for linje 2: ingen status og ingen lås i den nye periode')
check(q1("SELECT status FROM period_history WHERE kind='line' AND key=?", 'I:' + INST(2)) == ('Booket',), 'Den gamle periodes Booket er bevaret i periodehistorikken')
QG = save('KL-5007', [qline(2)])
r = book(QG, ack=True)
check(r['booked_now'] == 1 and lock(2)['label'] == 'Booket i KL-5007 v1', 'Linje 2 kan bookes i et nyt tilbud i den nye periode')

print('10) Alle linjer aktivt fravalgt – handlingen gennemføres som Fravalgt uden booking:')
QH = save('KL-5008', [qline(9, True), qline(10, True)])
p = quote_sync.book(db, QH, 'Bo', False, False)['plan']
check(p['all_declined'] and p['excluded'] == 2, 'Planen viser, at alle linjer er fravalgt')
n3, nb = nlog(), q1("SELECT COUNT(*) FROM quote_line_sync WHERE action='booked'")[0]
r = book(QH)
q = q1('SELECT status,booked_at FROM quotes WHERE id=?', QH)
check(r['all_declined'] and r['booked_now'] == 0 and q == ('Fravalgt', ''), f"Tilbuddet har status Fravalgt og er ikke booket ({q})")
check('Ingen linjer er booket' in r['message'] and 'Fravalgt' in r['message'], f"Kvitteringen siger tydeligt, at intet er booket ({r['message']})")
check(st(9) == st(10) == 'Kunden har fravalgt' and not lock(9) and not lock(10), 'Linjerne forbliver Fravalgt – ingen bookinglås')
check(q1("SELECT COUNT(*) FROM quote_line_sync WHERE action='booked'")[0] == nb and nlog(action='quote_all_declined') == 1, 'Ingen bookingposter; én hændelse i aktivitetsloggen')
r = book(QH)
# v1.37.0 (#74): handlingen skriver nu også de to linjers endelige fravalg (2 linjehændelser + 1 tilbudshændelse)
check(r.get('unchanged') and nlog() == n3 + 3, 'Gentaget handling: intet ændret og ingen ny hændelse')

print('11) Fejl i loggen ruller alt tilbage:')
real = activity.log
def boom(c, action, *a, **kw):
    if action in ('manual_booked_released', 'quote_booked', 'line_status'): raise RuntimeError('testfejl')
    return real(c, action, *a, **kw)
set_status([11], 'Booket', reason='Test (opdigtet)')
QI = save('KL-5009', [qline(12)])
activity.log = boom
for label, fn in (('Ophæv', lambda: locks.release_manual(db, {'rids': [rows()[INST(11)]['rid']], 'build': build(), 'reason': 'x'})),
                  ('Booking', lambda: book(QI)), ('Manuel Booket', lambda: set_status([13], 'Booket', reason='x'))):
    try:
        fn(); ok = False
    except RuntimeError:
        ok = True
    check(ok, f'{label}: logfejl afbryder handlingen')
activity.log = real
check(st(11) == 'Booket' and st(12) == '' and st(13) == '' and not q1('SELECT booked_at FROM quotes WHERE id=?', QI)[0], 'Intet er ændret efter logfejl')
print('12) Gennemgang af PR #68: skift mellem Booket-statusser bevarer tilbudsbookingens oprindelse:')
QJ = save('KL-5010', [qline(14)])
book(QJ)
check(lock(14)['kind'] == 'quote' and lock(14)['label'] == 'Booket i KL-5010 v1', 'Linje 14 er booket gennem et tilbud')
set_status([14], 'Booket til EOS', reason='Rettet til EOS (opdigtet)')
lk = lock(14)
check(st(14) == 'Booket til EOS' and lk['kind'] == 'quote' and lk['ref'] == 'KL-5010 v1' and lk['label'] == 'Booket i KL-5010 v1',
      f"Efter skift til Booket til EOS er låsen stadig tilbudsbookingen med reference ({lk['kind']}, {lk['label']})")
n4 = nlog(action='manual_booked_released')
try:
    locks.release_manual(db, {'rids': [rows()[INST(14)]['rid']], 'build': build(), 'reason': 'Forsøg (opdigtet)'}); ok = False
except ValueError as ex:
    ok = 'tilbudsbooking kan ikke ophæves' in str(ex)
check(ok and st(14) == 'Booket til EOS' and nlog(action='manual_booked_released') == n4, '"Ophæv manuel Booket" afviser tilbudsbookingen – intet ændret, intet logget')
e = err(lambda: set_status([14], '', actor='Bo'))
check(e and 'KL-5010' in str(e) and st(14) == 'Booket til EOS', 'En almindelig statusændring afvises med tilbudsreferencen')
set_status([14], 'Booket', reason='Tilbage til Booket (opdigtet)')
check(lock(14)['kind'] == 'quote' and lock(14)['ref'] == 'KL-5010 v1', 'Skift tilbage til Booket: stadig tilbudsbookingen')
QK = save('KL-5011', [qline(14)])
e = err(lambda: book(QK, ack=True))
check(isinstance(e, quote_sync.Conflict) and 'KL-5010' in e.data['locked'][0]['label'], 'Et andet tilbud kan stadig ikke booke linjen (låsen peger på KL-5010)')

print('13) Gennemgang af PR #68: en årsag fra en tidligere fornyelse vises ikke på en ny:')
set_status([16], 'Booket', reason='Gammel årsag i periode 1 (opdigtet)', actor='Anna')
check(lock(16)['kind'] == 'manual' and lock(16)['reason'] == 'Gammel årsag i periode 1 (opdigtet)' and lock(16)['by'] == 'Anna', 'Periode 1: manuel Booket med årsag og person')
E3 = dict(E2); E3[16] = END[16] + datetime.timedelta(days=365)
ccwr(E3)
renewal.rebuild(db)
check(st(16) == '' and not lock(16), 'Ny Cisco-periode (+365 dage): ingen status og ingen lås')
pmc.save_import(db, 'pmc3.xlsx', [{'row_number': n, 'customer': 'TESTKUNDE LAMBDA A/S', 'product': 'C9300-48P', 'serial': 'FOCL%04d' % n, 'instance': INST(n),
                                   'service': 'SNT', 'expiry': (E3[n] if n == 16 else END[n]).strftime('%d-%m-%Y'), 'owner': 'Bo',
                                   'customer_status': {16: 'Booket', 6: 'Afventer kunden'}.get(n, ''), 'comment': '', 'opportunity': str(100 * n),
                                   'selection': 'Tilvalgt', 'offer': ''} for n in list(range(1, 7)) + [16]], {}, {})
renewal.rebuild(db, force=True)
lk = lock(16)
check(st(16) == 'Booket' and lk and lk['kind'] == 'manual', f'PMC-arket med Booket i den nye periode låser linjen ({st(16)})')
check(lk['reason'] == locks.UNKNOWN_REASON and lk['by'] == '' and lk['at'] == '' and 'Gammel årsag' not in lk['label'],
      f"Den gamle årsag og person vises ikke – årsagen står som ikke registreret ({lk['label']})")
set_status([15], 'Booket', reason='Første fornyelse (opdigtet)', actor='Anna')
E4 = dict(E3); E4[15] = END[15] + datetime.timedelta(days=365)
ccwr(E4)
renewal.rebuild(db)
set_status([15], 'Booket', reason='Ny fornyelse bekræftet (opdigtet)', actor='Bo')
check(lock(15)['reason'] == 'Ny fornyelse bekræftet (opdigtet)' and lock(15)['by'] == 'Bo', 'Ny registrering i den nye fornyelse: dens egen årsag og person vises')

print('13b) Ejerens beslutning 23-10-2026: Booket og bookinglås bevares, mens Cisco stadig viser den gamle udløbsdato:')
before14 = (st(14), lock(14)['kind'], lock(14)['ref'])
ccwr(E4)   # ny Cisco-import med UÆNDRET slutdato for linje 14 (Cisco har endnu ikke registreret fornyelsen)
renewal.rebuild(db)
check((st(14), lock(14)['kind'], lock(14)['ref']) == before14, f'Linje 14 er stadig {before14[0]} og låst af {before14[2]} efter genimport med samme dato')
print('14) Gennemgang af PR #68 (8a83412): manglende periodedato giver ikke en dokumenteret årsag:')
check(locks._period_ok('', '') is False and locks._period_ok('', '2027-01-01') is False and locks._period_ok('2027-01-01', '') is False
      and locks._period_ok('2027-01-01', '2027-01-10') is True, 'Periodekontrollen: én eller begge datoer mangler = ikke dokumenteret')
activity.set_context('Anna', 'testprofil')
for ident, ev_per, line_end, label in (('I:SYN-NODATE-1', '', '', 'begge datoer mangler'),
                                        ('I:SYN-NODATE-2', '', '2027-01-01', 'kun hændelsens periode mangler'),
                                        ('I:SYN-NODATE-3', '2027-01-01', '', 'kun linjens dato mangler')):
    activity.log_db(db, 'line_status', 'line', ident, field='customer_status', old='', new='Booket', period=ev_per,
                    reason='Årsag uden dokumenteret periode (opdigtet)')
    r = {'ident': ident, 'customer_status': 'Booket', 'end_iso': line_end, 'pmc_id': None, 'instance': ident[2:]}
    with sqlite3.connect(db) as c:
        lk = locks.lock_for(c, r)
        msg = locks.guard_status_change(c, r, '')
    check(lk and lk['kind'] == 'manual' and lk['status'] == 'Booket' and lk['reason'] == locks.UNKNOWN_REASON and not lk['reason_known']
          and lk['by'] == '' and 'Årsag uden' not in lk['label'] and msg,
          f"{label}: Booket og låsen bevares, men årsagen står som ikke registreret ({lk and lk['label']})")
r = {'ident': 'I:SYN-NODATE-4', 'customer_status': 'Booket', 'end_iso': '2027-01-05', 'pmc_id': None}
activity.log_db(db, 'line_status', 'line', 'I:SYN-NODATE-4', field='customer_status', old='', new='Booket', period='2027-01-05', reason='Dokumenteret (opdigtet)')
with sqlite3.connect(db) as c:
    lk = locks.lock_for(c, r)
check(lk['reason'] == 'Dokumenteret (opdigtet)' and lk['by'] == 'Anna', 'Kontrol: med begge datoer i samme periode vises årsag og person')

with sqlite3.connect(db) as c:
    check(activity.verify(c)['ok'], 'Aktivitetsloggen er intakt')

print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
