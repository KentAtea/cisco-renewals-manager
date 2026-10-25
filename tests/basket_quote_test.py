"""#75 PR B (v1.38.0): "Opret tilbud fra gentegningskladde". Ejerens beslutninger 23-10, 24-10 (punkt 3) og 25-10-2026:
* tilbuddets linjer kommer fra Cisco-filen i kladdens NYESTE sammenholdning (gemt ved sammenholdning) – kun kladdens
  linjer og NEW; ikke låste (bookede) linjer, ikke linjer der mangler i filen; Minor følger hovedlinjen;
* en sammenholdning uden gemte fillinjer (fra før v1.38.0) kan ikke bruges – sammenhold igen; en ændret kladde kræver
  ny sammenholdning;
* gem: henvisning til kladden og sammenholdningen (kun nyeste sammenholdning, kun åben kladde); nye versioner arver den;
* booking: kladdelinjer, der er foreløbigt fravalgt i kladdens nyeste sammenholdning, bliver endeligt fravalgt med den
  valgte årsag og de almindelige værn; de kommer ikke i Navision-udtrækket; "Annullér booking…" kan fortryde dem;
* forslag om at afslutte kladden, når alle dens fornyelseslinjer er Booket eller Fravalgt.
Uden server. Kun opdigtede data (TESTKUNDE LAMBDA, Anna/Bo). Kør fra repo-roden: python tests/basket_quote_test.py"""
import os, sys, io, json, sqlite3, datetime, warnings
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
os.environ.pop('CRM_TEST_TODAY', None)
warnings.filterwarnings('ignore', category=UserWarning)
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, activity, baskets, basket_compare, quote_sync, users

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/basket_quote_test.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
D = datetime.timedelta
INST = lambda n: str(992800 + n)
activity.set_context('Bo', 'testprofil')
with sqlite3.connect(db) as c:
    ids = {r[1]: r[0] for r in c.execute('SELECT id,display_name FROM employees')}
    users.set_access(c, '', ids['Anna'], ['renewal'], True)
    users.set_access(c, 'Anna', ids['Bo'], ['renewal'], False)

HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
END = {n: T + D(60 + n) for n in range(1, 10)}
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(sorted(END)):
    r = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '5%07d' % n, 'Status': 'ACTIVE', 'End Date': END[n].strftime('%d-%b-%Y'),
         'PAK/Serial Number': 'FOCL%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
         'End Customer ID': '772', 'End Customer Name': 'TESTKUNDE LAMBDA A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
    ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
wb.close()
p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
pmc.save_import(db, 'pmc.xlsx', [{'row_number': n, 'customer': 'TESTKUNDE LAMBDA A/S', 'product': 'C9300-48P', 'serial': 'FOCL%04d' % n, 'instance': INST(n),
                                  'service': 'SNT', 'expiry': END[n].strftime('%d-%m-%Y'), 'owner': 'Bo', 'customer_status': 'Booket' if n == 3 else '', 'comment': '',
                                  'opportunity': '100', 'selection': 'Tilvalgt', 'offer': ''} for n in range(1, 10)], {}, {})
renewal.rebuild(db, force=True)

def search(): return renewal.search(db, {'q': 'TESTKUNDE LAMBDA'})
def rows(): return {r['instance']: r for r in search()['rows']}
def st(n): return rows()[INST(n)]['customer_status']
def move(ns, target):
    R = rows()
    return baskets.move(db, {'source': 'overview', 'rids': [R[INST(n)]['rid'] for n in ns], 'build': search()['build'], 'target': target, 'confirm': True}, 'Bo')
def quote_file(spec):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet()
    ws.write(1, 1, 'Quote Number'); ws.write(1, 2, 'Q-SYN-75B')
    head = {0: 'Product Number', 1: 'Product Description', 3: 'PAK/Serial Number', 4: 'Instance Number', 5: 'Major/Minor', 9: 'Service Level',
            16: 'Start Date', 17: 'End Date', 18: 'Quantity', 25: 'Extended Net Price', 30: 'End Customer Name', 35: 'Line Type'}
    for col, t in head.items(): ws.write(26, col, t)
    for i, l in enumerate(spec):
        r = 27 + i
        ws.write(r, 0, l.get('product', 'C9300-48P')); ws.write(r, 1, 'Switch (opdigtet)'); ws.write(r, 3, l['serial']); ws.write(r, 4, l['instance'])
        ws.write(r, 5, l.get('mm', 'Major')); ws.write(r, 9, 'C4P'); ws.write(r, 16, l['start']); ws.write(r, 17, l['end'])
        ws.write(r, 18, '1'); ws.write(r, 25, l.get('net', '100')); ws.write(r, 30, 'TESTKUNDE LAMBDA A/S'); ws.write(r, 35, l.get('type', 'RENEW'))
    wb.close()
    return b.getvalue()
def L(n, shift=0, **kw):
    s = END.get(n, T + D(90)) + D(1 + shift)
    return dict({'serial': 'FOCL%04d' % n, 'instance': INST(n), 'start': s.isoformat(), 'end': (s + D(364)).isoformat()}, **kw)
def preview(bid, spec, name='ccwr.xlsx'):
    lines, qn = app.compare_file(quote_file(spec))
    return basket_compare.preview(db, bid, lines, name, 'sha-test', qn)
def confirm(p, missing=None, extra=None):
    return basket_compare.confirm(db, {'token': p['token'], 'key': p['key'], 'missing': missing or {}, 'extra': extra or {}}, 'Bo')
def mid(p, n): return str({x['instance']: x for x in p['groups']['missing']}[INST(n)]['member_id'])
def conflict(fn, txt):
    try:
        fn(); return False
    except baskets.Conflict as e:
        return txt in str(e)
def save_quote(draft, lines, src=None, status='Sendt til kunden'):
    """Som /api/save (nyt tilbud): kladdens henvisning via basket_compare.link_for_save i samme transaktion."""
    with sqlite3.connect(db) as c:
        c.execute("INSERT INTO quotes(kind,name,draft,version,created,lines,owner,status,dg,fx,currency,language) "
                  "VALUES('renewal','TESTKUNDE LAMBDA A/S',?,1,?,?,'Bo',?,'20','6.9','DKK','da')",
                  (draft, datetime.datetime.now().isoformat(timespec='seconds'), json.dumps(lines), status))
        qid = c.execute('SELECT last_insert_rowid()').fetchone()[0]
        if src:
            bid, cid = basket_compare.link_for_save(c, src['compare_id'])
            c.execute('UPDATE quotes SET basket_id=?,basket_compare_id=? WHERE id=?', (bid, cid, qid))
    quote_sync.sync_saved(db, qid, 'Bo')
    return qid
def calc(lines): return [dict(x, excluded=False) for x in app.calculate(lines, '20', '6.9')]

print('1) Uden sammenholdning – og med en sammenholdning fra før v1.38.0:')
A = move([1, 2, 3, 4, 5, 6], {'new': {'name': 'Lambda (opdigtet)'}}); AID = A['target_id']
check(conflict(lambda: basket_compare.quote_source(db, AID), 'Sammenhold gentegningskladden med en CCW-R-eksport'), 'Ingen sammenholdning: besked om at sammenholde')
B2 = move([8], {'new': {'name': 'Lambda gammel (opdigtet)'}}); B2ID = B2['target_id']
with sqlite3.connect(db) as c:   # sammenholdning som før v1.38.0: ingen gemte fillinjer
    c.execute("INSERT INTO basket_compares(basket_id,run_no,file_name,created_at,counts) VALUES(?,1,'gammel.xlsx',?,'{}')", (B2ID, T.isoformat()))
check(conflict(lambda: basket_compare.quote_source(db, B2ID), 'fra før v1.38.0'), 'Sammenholdning fra før v1.38.0: besked om at sammenholde igen')
check(not baskets.detail(db, B2ID)['quote_ready'] and not baskets.detail(db, AID)['quote_ready'], 'Kladdesiden: knappen er ikke klar uden fillinjer')

print('2) Sammenholdning gemmer fillinjerne; tilbuddets linjer:')
spec = [L(1), L(1, mm='Minor', instance='992891', serial='FOCLM001'), L(2), L(3), L(4, shift=20), L(7), L(9), {'serial': 'NEWL0001', 'instance': '992899', 'start': (T + D(10)).isoformat(),
        'end': (T + D(375)).isoformat(), 'type': 'NEW'}, L(9, instance='992898', serial='FOCLX', product='UNKNOWN-1')]
p1 = preview(AID, spec)
r1 = confirm(p1, {mid(p1, 5): {'action': 'decline', 'reason': 'Anden partner'}, mid(p1, 6): {'action': 'keep'}}, {'I:' + INST(9): {'add': False}})
with sqlite3.connect(db) as c:
    nfl = c.execute('SELECT COUNT(*) FROM basket_compare_file_lines WHERE compare_id=(SELECT MAX(id) FROM basket_compares WHERE basket_id=?)', (AID,)).fetchone()[0]
check(nfl == len(spec), f'Alle {len(spec)} fillinjer er gemt på sammenholdningen ({nfl})')
check(baskets.detail(db, AID)['quote_ready'], 'Kladdesiden: "Opret tilbud" er klar')
src = basket_compare.quote_source(db, AID)
inst = [x['instance'] for x in src['lines']]
check(inst == [INST(1), '992891', INST(2), INST(4), INST(7), '992899'], f'Linjer: 1 + minor, 2, 4, 7 (lagt i) og NEW ({inst})')
why = {x['line']: x['reason'] for x in src['skipped']}
check('Booket (låst)' in why.get(INST(3), '') and 'Ikke i gentegningskladden' in why.get(INST(9), ''), f'Låst linje 3 og fravalgt linje 9 kommer ikke med ({why})')
check(INST(5) not in inst and INST(6) not in inst, 'Kladdelinjer, der mangler i filen (5 foreløbigt fravalgt, 6 beholdt), kommer ikke med')
check(src['end_customers'] == ['TESTKUNDE LAMBDA A/S'] and src['quote_number'] == 'Q-SYN-75B' and src['run_no'] == 1, 'Slutkunde, Cisco-tilbud og runde')
check(all(float(x['net_usd']) == 100 and x.get('start') for x in src['lines']), 'Ciscos priser og datoer følger med fra filen')

print('3) Ændret kladde kræver ny sammenholdning; gem kræver nyeste sammenholdning og åben kladde:')
move([8], {'basket_id': AID})
check(conflict(lambda: basket_compare.quote_source(db, AID), 'ændret siden sammenholdning 1'), 'Kladden er ændret: besked om at sammenholde igen')
p2 = preview(AID, spec)
r2 = confirm(p2, {mid(p2, 5): {'action': 'decline', 'reason': 'Anden partner'}, mid(p2, 6): {'action': 'decline', 'reason': 'Kunden har fravalgt'},
                  mid(p2, 8): {'action': 'keep'}}, {'I:' + INST(9): {'add': False}})
with sqlite3.connect(db) as c:
    check(conflict(lambda: basket_compare.link_for_save(c, src['compare_id']), 'sammenholdt igen'), 'Gem med en ældre sammenholdning afvises')
src = basket_compare.quote_source(db, AID)
check(src['run_no'] == 2, 'Ny sammenholdning: tilbuddet bygges af runde 2')
# Review PR #124 (P2): kladden ændres EFTER hentningen, men før gem -> gem afvises, og intet gemmes (heller ikke delvist)
move([9], {'basket_id': AID})
with sqlite3.connect(db) as c:
    nq0 = c.execute('SELECT COUNT(*) FROM quotes').fetchone()[0]; nl0 = c.execute('SELECT COUNT(*) FROM activity_log').fetchone()[0]
check(conflict(lambda: save_quote('KL-75B-CHG', calc(src['lines']), src), 'ændret siden sammenholdning 2'), 'Linje lagt i efter hentning: gem afvises')
with sqlite3.connect(db) as c:
    nq1 = c.execute('SELECT COUNT(*) FROM quotes').fetchone()[0]; nl1 = c.execute('SELECT COUNT(*) FROM activity_log').fetchone()[0]
    m9 = c.execute("SELECT id FROM basket_lines WHERE basket_id=? AND ident LIKE ? AND removed_at=''", (AID, '%' + INST(9) + '%')).fetchone()
check((nq1, nl1) == (nq0, nl0), f'Intet er gemt – hverken tilbud eller log ({nq0}->{nq1}, {nl0}->{nl1})')
baskets.remove(db, {'basket_id': AID, 'member_ids': [m9[0]], 'confirm': True}, 'Bo')   # tilbage som ved runde 2
p3 = preview(AID, spec)
confirm(p3, {mid(p3, 5): {'action': 'decline', 'reason': 'Anden partner'}, mid(p3, 6): {'action': 'decline', 'reason': 'Kunden har fravalgt'},
             mid(p3, 8): {'action': 'keep'}}, {'I:' + INST(9): {'add': False}})
src = basket_compare.quote_source(db, AID)
check(src['run_no'] == 3, 'Efter ny sammenholdning kan tilbuddet oprettes igen (runde 3)')

print('4) Gem og booking af tilbud fra kladden:')
other = save_quote('KL-OTHER-75', calc([L(6, product='C9300-48P') | {'qty': '1', 'net_usd': '100', 'service': 'C4P', 'major_minor': 'Major'}]))
q1 = save_quote('KL-75B-1', calc(src['lines']), src)
with sqlite3.connect(db) as c:
    link = c.execute('SELECT basket_id,basket_compare_id FROM quotes WHERE id=?', (q1,)).fetchone()
check(link == (AID, src['compare_id']), f'Tilbuddet henviser til kladden og sammenholdningen ({link})')
check([x['draft'] for x in baskets.detail(db, AID)['quotes']] == ['KL-75B-1'], 'Kladdesiden viser tilbuddet')
d = quote_sync.book(db, q1, 'Bo')
dec = {x: None for x in d['plan']['to_decline']}
skip = {x['line']: x['reason'] for x in d['plan']['decline_skipped']}
check(list(dec) == [INST(5)] and 'Tilvalgt i et andet tilbud (KL-OTHER-75)' in skip.get(INST(6), ''),
      f"Planen: linje 5 fravælges endeligt; linje 6 er tilvalgt i et andet tilbud og fravælges ikke ({list(dec)}, {skip})")
r = quote_sync.book(db, q1, 'Bo', confirm=True)
check(r['booked_now'] == 4 and r['declined_now'] == 1 and r['new_booked'] == 1, f"Booket 1, 2, 4, 7 + NEW; 1 endeligt fravalg ({r['booked_now']}, {r['declined_now']})")
check(st(5) == 'Anden partner' and st(6) == '' and st(8) == '' and all(st(n) == 'Booket' for n in (1, 2, 4, 7)),
      f'Linje 5 får den valgte årsag "Anden partner"; 6 og 8 uændrede ({st(5)!r})')
with sqlite3.connect(db) as c:
    c.row_factory = sqlite3.Row
    blob = app.make_xlsx(c.execute('SELECT * FROM quotes WHERE id=?', (q1,)).fetchone(), 'journal')
body = [list(x) for x in openpyxl.load_workbook(io.BytesIO(blob), read_only=True).active.iter_rows(values_only=True)][1:]
jinst = {str(x[3]) for x in body}
check(INST(5) not in jinst and {INST(1), INST(7), '992899'} <= jinst, f'Navision-udtrækket: NEW med, den foreløbigt fravalgte linje 5 ikke ({sorted(jinst)})')

print('5) Annullér booking kan fortryde kladdens fravalg; forslag om at afslutte kladden:')
pl = quote_sync.cancel(db, q1, {}, 'Bo')['plan']
check([x['line'] for x in pl['declined_lines']] == [INST(5)], 'Annulleringen viser kladdens fravalg')
check(basket_compare.close_suggestion(db, AID) is None, 'Ingen forslag endnu (linje 6 og 8 er åbne)')
for n in (6, 8):
    renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'rids': [rows()[INST(n)]['rid']], 'field': 'customer_status', 'value': 'Kunden har fravalgt',
                        'build': renewal.current_build(db)})
sug = basket_compare.close_suggestion(db, AID)
check(sug and sug['number'] == A['target'], f'Alle fornyelseslinjer er Booket eller Fravalgt: forslag om at afslutte {A["target"]} ({sug})')
with sqlite3.connect(db) as c:
    c.execute("UPDATE baskets SET state='closed' WHERE id=?", (AID,))
    newest = c.execute('SELECT MAX(id) FROM basket_compares WHERE basket_id=?', (AID,)).fetchone()[0]
    check(conflict(lambda: basket_compare.link_for_save(c, newest), 'ikke åben'), 'Lukket kladde: nyt tilbud fra kladden kan ikke gemmes')
check(basket_compare.close_suggestion(db, AID) is None, 'Ingen forslag for en lukket kladde')

print()
print('ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
