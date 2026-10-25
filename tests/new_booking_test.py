"""#75 PR A (v1.38.0): booking med ny dækning (NEW). Ejerens beslutning 25-10-2026 (#75, kommentar 6395128191):
* et tilbud må bestå af kun Renewal, kun NEW eller begge;
* et tilbud med tilvalgte NEW-linjer kan bookes – også uden tilvalgte fornyelseslinjer – og er ikke "alle fravalgt";
* NEW kræver ingen kobling og skrives aldrig som Booket i Fornyelsesoverblikket (heller ikke ved samme nummer som en
  fornyelseslinje) – ingen bookinglås;
* et blandet tilbud gør de foreløbigt fravalgte fornyelseslinjer endeligt fravalgt (eksemplet: 3 fravalgte Renewal + 1 NEW);
* NEW kommer med i Navision-udtrækket;
* "Annullér booking…" kan annullere en booking uden fornyelseslinjer på selve tilbuddet, så det kan bookes igen.
Uden server. Kun opdigtede data (TESTKUNDE NYDÆK, Anna/Bo/Carl). Kør fra repo-roden: python tests/new_booking_test.py"""
import os, sys, io, json, sqlite3, datetime, warnings
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
os.environ.pop('CRM_TEST_TODAY', None)
warnings.filterwarnings('ignore', category=UserWarning)
import openpyxl, xlsxwriter
import app, activity, ccwr_lines, pmc, renewal, users, quote_sync, locks

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/new_booking.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
INST = lambda n: str(775500 + n)
activity.set_context('Bo', 'testprofil')
with sqlite3.connect(db) as c:
    ids = {r[1]: r[0] for r in c.execute('SELECT id,display_name FROM employees')}
    users.set_access(c, '', ids['Anna'], ['renewal'], True)
    users.set_access(c, 'Anna', ids['Bo'], ['renewal'], False)

HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
NS = range(1, 13)
END = {n: T + datetime.timedelta(days=60 + n) for n in NS}
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(NS):
    r = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '8%07d' % n, 'Status': 'ACTIVE', 'End Date': END[n].strftime('%d-%b-%Y'),
         'PAK/Serial Number': 'FOCN%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
         'End Customer ID': '993', 'End Customer Name': 'TESTKUNDE NYDÆK A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
    ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
wb.close()
p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
renewal.rebuild(db, force=True)

def line(n, excluded=False, new=False, inst=None):
    s = END.get(n, T + datetime.timedelta(days=90)) + datetime.timedelta(days=1)
    return {'product': 'C9300-48P', 'serial': 'FOCN%04d' % n, 'instance': inst or INST(n), 'qty': '1', 'major_minor': 'Major', 'net_usd': '100',
            'service': 'C4P', 'start': s.strftime('%d-%b-%Y'), 'end': (s + datetime.timedelta(days=364)).strftime('%d-%b-%Y'),
            'sales_dkk': '850', 'sales_currency': '850', 'description': 'Opdigtet', 'excluded': excluded, 'line_type': 'NEW' if new else 'RENEW'}
def newl(k, excluded=False):   # ny enhed: findes ikke i Fornyelsesoverblikket
    return line(100 + k, excluded, True, inst=str(775900 + k))
def save(draft, lines, status='Sendt til kunden'):
    with sqlite3.connect(db) as c:
        c.execute("INSERT INTO quotes(kind,name,draft,version,created,lines,owner,status,dg,fx,currency,language) "
                  "VALUES('renewal','TESTKUNDE NYDÆK A/S',?,1,?,?,'Bo',?,'20','6.9','DKK','da')",
                  (draft, datetime.datetime.now().isoformat(timespec='seconds'), json.dumps(lines), status))
        qid = c.execute('SELECT last_insert_rowid()').fetchone()[0]
    quote_sync.sync_saved(db, qid, 'Bo')
    return qid
def rows():
    return {r['instance']: r for r in renewal.search(db, {'q': 'TESTKUNDE NYDÆK'})['rows']}
def st(n): return rows()[INST(n)]['customer_status']
def q1(sql, *a):
    with sqlite3.connect(db) as c: return c.execute(sql, a).fetchone()
def quote(qid):
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        return dict(c.execute('SELECT * FROM quotes WHERE id=?', (qid,)).fetchone())
def nsync(draft): return q1('SELECT COUNT(*) FROM quote_line_sync WHERE draft=?', draft)[0]
def cancellable(qid):
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        return quote_sync.cancellable(c, dict(c.execute('SELECT * FROM quotes WHERE id=?', (qid,)).fetchone()))

print('1) Kun NEW: kan bookes, er ikke "alle fravalgt", intet i Fornyelsesoverblikket:')
before = {i: (r['customer_status'], r['status_cat_key']) for i, r in rows().items()}
qa = save('KL-7501', [newl(1), newl(2)])
d = quote_sync.book(db, qa, 'Bo')
check(d['dry_run'] and not d['plan']['all_declined'] and len(d['plan']['new_coverage']) == 2 and not d['plan']['to_book'],
      f"Planen: 2 NEW, ikke alle fravalgt ({d['plan'].get('new_coverage')})")
r = quote_sync.book(db, qa, 'Bo', confirm=True)
qa_ = quote(qa)
check(r['booked_now'] == 0 and r['new_booked'] == 2 and not r.get('all_declined') and qa_['booked_at'] and qa_['status'] == 'Godkendt',
      f"Booket: 0 fornyelseslinjer, 2 NEW, status Godkendt ({r.get('booked_now')}, {r.get('new_booked')}, {qa_['status']})")
check(nsync('KL-7501') == 0, 'Ingen bookingposter (ingen bookinglås) for NEW')
after = {i: (r['customer_status'], r['status_cat_key']) for i, r in rows().items()}
check(after == before, 'Fornyelsesoverblikket er uændret')
with sqlite3.connect(db) as c:
    ev = json.loads(c.execute("SELECT details FROM quote_events WHERE quote_id=? AND action='booked'", (qa,)).fetchone()[0])
check(ev.get('new_coverage') == 2, 'Bookinghændelsen registrerer antallet af NEW-linjer')
try:
    quote_sync.book(db, qa, 'Bo', confirm=True); check(False, 'Dobbeltbooking skulle afvises')
except quote_sync.Conflict:
    check(True, 'Tilbuddet kan ikke bookes to gange')

print('2) NEW med samme nummer som en fornyelseslinje bliver ikke Booket:')
qb = save('KL-7502', [line(5, new=True)])
quote_sync.book(db, qb, 'Bo', confirm=True)
check(st(5) == '' and rows()[INST(5)]['status_cat_key'] == 'none' and nsync('KL-7502') == 0,
      f"Linje 5 har ingen status og ingen lås ({st(5)!r})")
with sqlite3.connect(db) as c:
    c.row_factory = sqlite3.Row
    rr = dict(c.execute('SELECT * FROM renewal_rows WHERE instance=?', (INST(5),)).fetchone())
    check(locks.lock_for(c, rr) is None, 'Ingen bookinglås på linje 5')

print('3) Kun Renewal – uændret:')
qc = save('KL-7503', [line(1), line(2)])
r = quote_sync.book(db, qc, 'Bo', confirm=True)
check(r['booked_now'] == 2 and st(1) == 'Booket' and st(2) == 'Booket' and r['new_booked'] == 0, 'To fornyelseslinjer Booket')

print('4) Blandet: 3 fravalgte Renewal + 1 NEW (ejerens eksempel):')
qd = save('KL-7504', [line(6, True), line(7, True), line(8, True), newl(3)])
check(rows()[INST(6)]['status_cat_key'] == 'in_progress' and st(6) == '', 'Før booking: foreløbigt fravalgt (I gang, ingen status)')
d = quote_sync.book(db, qd, 'Bo')
check(not d['plan']['all_declined'] and len(d['plan']['to_decline']) == 3, f"Planen: ikke alle fravalgt, 3 endelige fravalg ({d['plan']['to_decline']})")
r = quote_sync.book(db, qd, 'Bo', confirm=True)
check(r['declined_now'] == 3 and all(st(n) == 'Kunden har fravalgt' for n in (6, 7, 8)) and quote(qd)['status'] == 'Godkendt' and quote(qd)['booked_at'],
      'Bookingen gør de 3 fravalg endelige; tilbuddet er booket (Godkendt)')
check(r['new_booked'] == 1 and r['booked_now'] == 0, 'NEW-linjen indgår uden Booket-linje i overblikket')

print('5) Alle linjer fravalgt (også NEW) er fortsat "alle fravalgt":')
qe = save('KL-7505', [line(9, True), newl(4, True)])
d = quote_sync.book(db, qe, 'Bo')
check(d['plan']['all_declined'], 'Alle fravalgt')
r = quote_sync.book(db, qe, 'Bo', confirm=True)
check(r.get('all_declined') and quote(qe)['status'] == 'Fravalgt' and not quote(qe)['booked_at'] and st(9) == 'Kunden har fravalgt', 'Afsluttet som Fravalgt, intet booket')

print('6) Navision-udtrækket indeholder NEW:')
with sqlite3.connect(db) as c:
    c.row_factory = sqlite3.Row
    blob = app.make_xlsx(c.execute('SELECT * FROM quotes WHERE id=?', (qd,)).fetchone(), 'journal')
ws = openpyxl.load_workbook(io.BytesIO(blob), read_only=True).active
body = [list(x) for x in ws.iter_rows(values_only=True)][1:]
inst = {str(x[3]): (x[16] if len(x) > 16 else None) for x in body}
check(set(inst) == {INST(6), INST(7), INST(8), '775903'} and not inst['775903'] and inst[INST(6)] == 'Fravalgt',
      f'NEW med tom kolonne Q, fravalgte med "Fravalgt" ({inst})')

print('7) Annullér booking af et rent NEW-tilbud:')
check(cancellable(qa) == 1, 'Knappen "Annullér booking…" vises (1)')
pl = quote_sync.cancel(db, qa, {}, 'Bo')['plan']
check(pl['new_only'] and pl['new_lines'] == ['775901', '775902'] and not pl['lines'], f"Planen viser NEW-linjerne ({pl.get('new_lines')})")
try:
    quote_sync.cancel(db, qa, {'confirm': True, 'key': pl['key'], 'lines': [], 'reason': 'Fejlbooket'}, 'Bo'); check(False, 'Uden valg skulle afvises')
except ValueError:
    check(quote(qa)['booked_at'] != '', 'Uden aktivt valg: afvist, intet ændret')
r = quote_sync.cancel(db, qa, {'confirm': True, 'key': pl['key'], 'lines': [], 'new': True, 'reason': 'Fejlbooket'}, 'Bo')
qa_ = quote(qa)
check(r['new_cancelled'] == 2 and not qa_['booked_at'] and qa_['booking_cancelled_at'] and qa_['status'] == 'Sendt til kunden',
      f"Bookingen annulleret; status tilbage til Sendt til kunden ({qa_['status']})")
check(cancellable(qa) == 0, 'Intet tilbage at annullere')
r = quote_sync.book(db, qa, 'Bo', confirm=True)
check(r['new_booked'] == 2 and quote(qa)['booked_at'], 'Tilbuddet kan bookes igen')

print('8) Annullér et blandet tilbud: fravalg beholdes, bookingen annulleres:')
check(cancellable(qd) == 3 + 1, f'3 fravalg + bookingen af NEW ({cancellable(qd)})')
pl = quote_sync.cancel(db, qd, {}, 'Bo')['plan']
r = quote_sync.cancel(db, qd, {'confirm': True, 'key': pl['key'], 'lines': [], 'new': True, 'reason': 'Andet', 'text': 'Testårsag (opdigtet)'}, 'Bo')
check(not quote(qd)['booked_at'] and all(st(n) == 'Kunden har fravalgt' for n in (6, 7, 8)) and r['kept'] == 3,
      'Bookingen annulleret; de 3 fravalg beholder Fravalgt (standard)')

print('9) Blandet med tilvalgt fornyelseslinje: fornyelseslinjen er låst – NEW alene annullerer ikke:')
qf = save('KL-7506', [line(10), newl(5)])
quote_sync.book(db, qf, 'Bo', confirm=True)
pl = quote_sync.cancel(db, qf, {}, 'Bo')['plan']
check(not pl['new_only'] and [x['line'] for x in pl['lines']] == [INST(10)], 'Planen viser fornyelseslinjen (NEW følger den)')
r = quote_sync.cancel(db, qf, {'confirm': True, 'key': pl['key'], 'action': 'reset', 'reason': 'Fejlbooket'}, 'Bo')
check(not quote(qf)['booked_at'] and st(10) == '', 'Når fornyelseslinjen annulleres, er hele tilbuddet ikke længere booket')

print()
print('ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
