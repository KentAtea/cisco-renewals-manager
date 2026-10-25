"""v1.37.0 (#74, PR 2): "Sammenhold med CCWR-eksport" – de fire grupper, valg pr. linje, foreløbigt fravalg (ingen status),
flyt/læg også, låste og ukendte linjer, flere runder (nyeste gælder), alt eller intet og aktivitetslog.
Uden server. Kun opdigtede data (TESTKUNDE KAPPA, Anna/Bo). Kør fra repo-roden: python tests/basket_compare_test.py"""
import os, sys, io, json, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, activity, baskets, basket_compare, statuses

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/basket_compare_test.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
INST = lambda n: str(990700 + n)
activity.set_context('Anna', 'testprofil')

HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
END = {n: T + datetime.timedelta(days=60 + n) for n in range(1, 11)}
def svc(n):
    return {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '6%07d' % n, 'Status': 'ACTIVE', 'End Date': END[n].strftime('%d-%b-%Y'),
            'PAK/Serial Number': 'FOCK%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
            'End Customer ID': '771', 'End Customer Name': 'TESTKUNDE KAPPA A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(sorted(END)): ws.write_row(5 + i, 0, [svc(n).get(h, '') for h in HDR])
wb.close()
p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
# Linje 2 og 9 er Booket (PMC-arket) – bookinglås. Øvrige uden status.
ST = {2: 'Booket', 9: 'Booket'}
pmc.save_import(db, 'pmc.xlsx', [{'row_number': n, 'customer': 'TESTKUNDE KAPPA A/S', 'product': 'C9300-48P', 'serial': 'FOCK%04d' % n, 'instance': INST(n),
                                  'service': 'SNT', 'expiry': END[n].strftime('%d-%m-%Y'), 'owner': 'Bo', 'customer_status': ST.get(n, ''), 'comment': '',
                                  'opportunity': str(100 * n), 'selection': 'Tilvalgt', 'offer': ''} for n in range(1, 11)], {}, {})
renewal.rebuild(db, force=True)

def search():
    return renewal.search(db, {'q': 'TESTKUNDE KAPPA'})
def rows():
    return {r['instance']: r for r in search()['rows']}
def rids(*ns):
    R = rows(); return [R[INST(n)]['rid'] for n in ns]
def move(ns, target):
    return baskets.move(db, {'source': 'overview', 'rids': rids(*ns), 'build': search()['build'], 'target': target, 'confirm': True}, 'Anna')
def nlog():
    with sqlite3.connect(db) as c: return c.execute('SELECT COUNT(*) FROM activity_log').fetchone()[0]
def ncomp():
    with sqlite3.connect(db) as c: return c.execute('SELECT COUNT(*) FROM basket_compares').fetchone()[0], c.execute('SELECT COUNT(*) FROM basket_compare_lines').fetchone()[0]
def members(bid):
    with sqlite3.connect(db) as c:
        return {r[0]: r[1] for r in c.execute("SELECT instance,id FROM basket_lines WHERE basket_id=? AND removed_at=''", (bid,))}
def statuses_now():
    with sqlite3.connect(db) as c: return sorted(c.execute('SELECT ident,customer_status FROM renewal_rows'))

def quote_file(spec):
    """Syntetisk CCWR-tilbudseksport: metadata øverst, overskrifter på række 27 (Start/End Date i Q/R, Line Type)."""
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet()
    ws.write(1, 1, 'Quote Number'); ws.write(1, 2, 'Q-SYN-74')
    head = {0: 'Product Number', 1: 'Product Description', 3: 'PAK/Serial Number', 4: 'Instance Number', 5: 'Major/Minor', 16: 'Start Date', 17: 'End Date',
            18: 'Quantity', 25: 'Extended Net Price', 30: 'End Customer Name', 35: 'Line Type'}
    for col, t in head.items(): ws.write(26, col, t)
    for i, l in enumerate(spec):
        r = 27 + i
        ws.write(r, 0, l.get('product', 'C9300-48P')); ws.write(r, 1, 'Switch (opdigtet)'); ws.write(r, 3, l.get('serial', '')); ws.write(r, 4, l.get('instance', ''))
        ws.write(r, 5, l.get('mm', 'Major')); ws.write(r, 16, l.get('start', '')); ws.write(r, 17, l.get('end', ''))
        ws.write(r, 18, '1'); ws.write(r, 25, '100'); ws.write(r, 30, 'TESTKUNDE KAPPA A/S'); ws.write(r, 35, l.get('type', 'RENEW'))
    wb.close()
    return b.getvalue()
def L(n, shift=0, **kw):
    s = END[n] + datetime.timedelta(days=1 + shift)
    return dict({'serial': 'FOCK%04d' % n, 'instance': INST(n), 'start': s.isoformat(), 'end': (s + datetime.timedelta(days=364)).isoformat()}, **kw)
def preview(bid, spec, name='ccwr.xlsx'):
    lines, qn = app.compare_file(quote_file(spec))
    return basket_compare.preview(db, bid, lines, name, 'sha-test', qn)
def grp(p, g):
    return {x.get('instance') or x.get('serial'): x for x in p['groups'][g]}

print('1) Opsætning: GK-00001 med linje 1-5, GK-00002 med linje 6:')
A = move([1, 2, 3, 4, 5], {'new': {'name': 'TESTKUNDE KAPPA – kladde (opdigtet)'}})
B = move([6], {'new': {'name': 'TESTKUNDE KAPPA – anden kladde (opdigtet)'}})
check(A['target'] == 'GK-00001' and B['target'] == 'GK-00002', f"To gentegningskladder ({A['target']}, {B['target']})")
AID, BID = A['target_id'], B['target_id']

print('2) Forhåndsvisning – de fire grupper, intet gemmes:')
st0, log0, comp0 = statuses_now(), nlog(), ncomp()
spec = [L(1), L(3, shift=20), L(6), L(7), L(9), L(1, mm='Minor'), L(8, type='NEW'), {'serial': 'FOCK9999', 'instance': '990799', 'start': '', 'end': ''}, L(7)]
p = preview(AID, spec)
m, d, x, mi = grp(p, 'match'), grp(p, 'date'), grp(p, 'extra'), grp(p, 'missing')
check(set(m) == {INST(1)}, f"Stemmer: linje 1 ({sorted(m)})")
check(set(d) == {INST(3)} and d[INST(3)]['cisco_end'] == END[3].isoformat(), f"Ændret dato: linje 3 starter 20 dage senere end Ciscos slutdato + 1 ({sorted(d)})")
check(set(mi) == {INST(2), INST(4), INST(5)}, f"I kladden, men ikke i filen: linje 2, 4 og 5 ({sorted(mi)})")
check(mi[INST(2)]['state'] == 'locked' and mi[INST(4)]['state'] == 'choice', 'Booket linje 2 er låst (intet valg); linje 4 kræver et valg')
check(set(x) == {INST(6), INST(7), INST(8), INST(9), '990799'}, f"I filen, men ikke i kladden ({sorted(x)})")
check(x[INST(6)]['state'] == 'selectable' and [o['number'] for o in x[INST(6)]['others']] == ['GK-00002'], 'Linje 6 ligger i GK-00002 – kræver Flyt hertil / Læg også her')
check(x[INST(7)]['state'] == 'selectable' and not x[INST(7)]['others'], 'Linje 7 kan lægges i (flueben på forhånd)')
check(x[INST(9)]['state'] == 'locked', 'Booket linje 9 er gråtonet (låst) – kan ikke vælges')
check(x[INST(8)]['state'] == 'new_coverage', 'NEW-linje 8 er ny dækning – kan ikke vælges')
check(x['990799']['state'] == 'unknown' and 'hent ny Cisco-import' in x['990799']['note'], 'Ukendt linje: "hent ny Cisco-import"')
check(any('Minor' in s['reason'] for s in p['skipped']) and any('flere gange' in s['reason'] for s in p['skipped']),
      'Minor-linjen og dubletten springes over med årsag')
check(p['quote_number'] == 'Q-SYN-74' and p['counts']['match'] == 1 and p['counts']['missing'] == 3, f"Tilbudsnummer og optælling ({p['quote_number']}, {p['counts']})")
check(statuses_now() == st0 and nlog() == log0 and ncomp() == comp0, 'Forhåndsvisningen gemmer intet (status, log og sammenholdninger uændret)')
check(set(p['reasons']) == set(statuses.DECLINED_STATUSES), 'Fravalgsårsager er den faste liste fra statuses.py')

print('3) Valideringsfejl – intet gemmes:')
ma = {str(mi[INST(4)]['member_id']): {'action': 'decline', 'reason': 'Kunden har fravalgt'}}
def must_fail(data, txt, exc=ValueError):
    try:
        basket_compare.confirm(db, dict({'token': p['token'], 'key': p['key'], 'basket_id': AID}, **data), 'Anna'); return False
    except exc as e:
        return txt in str(e)
check(must_fail({'missing': ma, 'extra': {'I:' + INST(6): {'add': True, 'mode': 'move'}}}, 'vælg Fravælg, Fjern eller Behold'), 'Manglende valg for linje 5 afvises')
ma[str(mi[INST(5)]['member_id'])] = {'action': 'decline', 'reason': 'Opdigtet årsag'}
check(must_fail({'missing': ma, 'extra': {'I:' + INST(6): {'add': True, 'mode': 'move'}}}, 'fravalgsårsag'), 'Fravælg uden årsag fra listen afvises')
ma[str(mi[INST(5)]['member_id'])] = {'action': 'remove'}
check(must_fail({'missing': ma}, 'Flyt hertil eller Læg også her'), 'Linje 6 i en anden kladde uden Flyt/Læg også afvises')
check(must_fail({'missing': ma, 'extra': {'I:' + INST(9): {'add': True}, 'I:' + INST(6): {'add': True, 'mode': 'also'}}}, 'kan ikke vælges'), 'En låst linje kan ikke vælges')
check(must_fail({'missing': ma, 'key': 'forkert'}, 'ændret siden forhåndsvisningen', baskets.Conflict), 'Forkert kontrolnøgle giver konflikt (409)')
check(must_fail({'missing': ma, 'token': 'ukendt'}, 'udløbet', baskets.Conflict), 'Ukendt/udløbet forhåndsvisning giver konflikt')
check(statuses_now() == st0 and nlog() == log0 and ncomp() == comp0, 'Ingen af fejlene har gemt noget')

print('4) Logfejl midt i gemningen – alt rulles tilbage:')
orig = activity.log
calls = {'n': 0}
def bad(*a, **k):
    calls['n'] += 1
    if calls['n'] == 4: raise RuntimeError('simuleret logfejl')
    return orig(*a, **k)
activity.log = bad
try:
    basket_compare.confirm(db, {'token': p['token'], 'key': p['key'], 'missing': ma, 'extra': {'I:' + INST(6): {'add': True, 'mode': 'move'}}}, 'Anna')
    check(False, 'Logfejl skulle afbryde')
except RuntimeError:
    pass
activity.log = orig
check(statuses_now() == st0 and nlog() == log0 and ncomp() == comp0 and members(AID).keys() == {INST(n) for n in (1, 2, 3, 4, 5)} and members(BID).keys() == {INST(6)},
      'Intet er gemt efter logfejlen (kladder, log og sammenholdning uændret)')

print('5) Bekræft: Fravælg 4 (foreløbigt), Fjern 5, Flyt 6 hertil, læg 7 i (forvalgt):')
r = basket_compare.confirm(db, {'token': p['token'], 'key': p['key'], 'basket_id': AID, 'missing': ma, 'extra': {'I:' + INST(6): {'add': True, 'mode': 'move'}}}, 'Anna')
check(r['ok'] and r['run_no'] == 1 and r['counts']['added'] == 2 and r['counts']['moved'] == 1 and r['counts']['removed'] == 1 and r['counts']['declined_pending'] == 1,
      f"Resultat ({r['counts']})")
check(members(AID).keys() == {INST(n) for n in (1, 2, 3, 4, 6, 7)}, f"GK-00001: 1,2,3,4,6,7 – linje 5 fjernet ({sorted(members(AID))})")
check(not members(BID), 'Linje 6 er flyttet fra GK-00002')
with sqlite3.connect(db) as c:
    rr = c.execute("SELECT removed_reason FROM basket_lines WHERE basket_id=? AND instance=?", (AID, INST(5))).fetchone()[0]
    acts = [a for (a,) in c.execute('SELECT action FROM activity_log ORDER BY id')]
check(rr == basket_compare.REMOVE_REASON, f"Fjernet med årsag \"{rr}\"")
check(statuses_now() == st0, 'Ingen status er skrevet (heller ikke for det foreløbige fravalg)')
check({'basket_compared', 'basket_line_pending_decline', 'basket_line_moved', 'basket_line_removed', 'basket_line_added'} <= set(acts), 'Aktivitetslog for alle handlinger')
R = rows()
check(R[INST(4)]['status_cat_key'] == 'in_progress' and R[INST(4)]['treatment'].startswith('Foreløbigt fravalgt i gentegningskladde GK-00001 (Kunden har fravalgt)'),
      f"Linje 4: I gang · \"{R[INST(4)]['treatment']}\"")
check(R[INST(7)]['status_cat_key'] == 'in_progress' and R[INST(7)]['treatment'] == 'I gentegningskladde', 'Linje 7 er I gang (I gentegningskladde)')
check(R[INST(5)]['status_cat_key'] == 'none', 'Linje 5 er ikke længere i en kladde (Ikke behandlet)')
det = baskets.detail(db, AID)
dl = {l['instance']: l for l in det['lines']}
check(dl[INST(4)].get('compare', {}).get('decision') == 'decline' and 'Kunden har fravalgt' in dl[INST(4)]['compare']['label'], 'Kladdesiden viser det foreløbige fravalg')
check(dl[INST(3)].get('compare', {}).get('label') == 'Ændret dato', 'Kladdesiden viser Ændret dato på linje 3')
check(len(det['compares']) == 1 and det['compares'][0]['current'] and det['compares'][0]['quote_number'] == 'Q-SYN-74', 'Historikken har én sammenholdning')
try:
    with sqlite3.connect(db) as c: c.execute('DELETE FROM basket_compare_lines')
    check(False, 'Sammenholdninger skal ikke kunne slettes')
except sqlite3.DatabaseError:
    check(True, 'Sammenholdninger kan hverken slettes eller ændres (kun tilføjelse)')

print('6) Runde 2 – den nyeste sammenholdning gælder:')
p2 = preview(AID, [L(1), L(3), L(4), L(6), L(7)], 'ccwr2.xlsx')
g2 = grp(p2, 'missing')
check(set(g2) == {INST(2)} and g2[INST(2)]['state'] == 'locked', f"Kun den låste linje 2 mangler ({sorted(g2)})")
check(set(grp(p2, 'match')) == {INST(n) for n in (1, 3, 4, 6, 7)}, 'Linje 4 er nu med i filen (Stemmer)')
r2 = basket_compare.confirm(db, {'token': p2['token'], 'key': p2['key']}, 'Bo')
check(r2['run_no'] == 2, 'Anden runde gemt')
R = rows()
check(R[INST(4)]['treatment'] == 'I gentegningskladde', f"Det foreløbige fravalg gælder ikke længere ({R[INST(4)]['treatment']})")
det = baskets.detail(db, AID)
check([x['run_no'] for x in det['compares']] == [2, 1] and det['compares'][0]['current'] and not det['compares'][1]['current'], 'Begge runder i historikken; nyeste markeret')
check(statuses_now() == st0, 'Stadig ingen status skrevet')

print('7) Behold og Læg også her:')
B2 = move([8], {'new': {'name': 'TESTKUNDE KAPPA – tredje kladde (opdigtet)'}})
p3 = preview(AID, [L(1), L(3), L(6), L(7), L(8)], 'ccwr3.xlsx')
g3 = grp(p3, 'missing')
r3 = basket_compare.confirm(db, {'token': p3['token'], 'key': p3['key'], 'missing': {str(g3[INST(4)]['member_id']): {'action': 'keep'}},
                                 'extra': {'I:' + INST(8): {'add': True, 'mode': 'also'}}}, 'Anna')
check(r3['counts']['kept'] == 1 and INST(8) in members(AID) and INST(8) in members(B2['target_id']), 'Linje 4 beholdt; linje 8 ligger nu i begge kladder')
dl = {l['instance']: l for l in baskets.detail(db, AID)['lines']}
check(dl[INST(4)]['compare']['label'] == basket_compare.KEEP_LABEL, 'Linje 4 markeret "Mangler i Cisco-eksporten"')
with sqlite3.connect(db) as c:
    d8 = [x for (x,) in c.execute("SELECT deadline FROM basket_lines WHERE instance=? AND removed_at=''", (INST(8),))]
check(len(set(d8)) == 1, f"Samme frist i begge kladder (TODO 47) ({d8})")

print('8) Lukket kladde kan ikke sammenholdes:')
with sqlite3.connect(db) as c: c.execute("UPDATE baskets SET state='closed' WHERE id=?", (B2['target_id'],))
try:
    preview(B2['target_id'], [L(8)]); check(False, 'Lukket kladde skulle afvises')
except baskets.Conflict as e:
    check('ikke åben' in str(e), 'Lukket kladde afvises')

print('9) NEW holdes adskilt fra fornyelsesmatch (gennemgang af PR #119):')
# Kladden GK-00001 har nu linje 1, 2 (låst), 3, 4, 6, 7, 8.
pn = preview(AID, [L(1), L(3), L(4, type='NEW'), L(6), L(7), L(8)])
check(INST(4) in grp(pn, 'missing') and grp(pn, 'missing')[INST(4)]['state'] == 'choice' and INST(4) not in grp(pn, 'match'),
      'NEW alene for en kladdelinje giver ikke "Stemmer" – fornyelsen mangler og kræver fortsat et valg')
check([x['state'] for x in pn['groups']['extra'] if x['instance'] == INST(4)] == ['new_coverage'], 'NEW-linjen vises som ny dækning (kan ikke vælges)')
def tenth(spec):
    q = preview(AID, [L(1), L(3), L(4), L(6), L(7), L(8)] + spec)
    return sorted(x['state'] for x in q['groups']['extra'] if x['instance'] == INST(10)), [s for s in q['skipped'] if INST(10) in s['line']], q
a1, s1, q1 = tenth([L(10, type='NEW'), L(10)])
a2, s2, q2 = tenth([L(10), L(10, type='NEW')])
check(a1 == a2 == ['new_coverage', 'selectable'] and not s1 and not s2,
      f"[NEW, RENEW] og [RENEW, NEW] med samme nummer giver samme resultat ({a1} / {a2})")
log9, comp9 = nlog(), ncomp()
r9 = basket_compare.confirm(db, {'token': q1['token'], 'key': q1['key'], 'missing': {}, 'extra': {'I:' + INST(10): {'add': True}}}, 'Anna')
check(r9['counts']['added'] == 1 and INST(10) in members(AID), 'Fornyelseslinjen kan lægges i, selv om NEW med samme nummer står først')
with sqlite3.connect(db) as c:
    dec = dict(c.execute("SELECT state,decision FROM basket_compare_lines WHERE compare_id=(SELECT MAX(id) FROM basket_compares) AND instance=?", (INST(10),)).fetchall())
check(dec == {'selectable': 'add', 'new_coverage': ''}, f'Kun fornyelseslinjen får beslutningen "lagt i" ({dec})')

print('10) En nyere sammenholdning gør ældre forhåndsvisninger forældede (gennemgang af PR #119):')
spec10 = [L(1), L(3), L(6), L(7), L(8), L(10)]   # linje 4 mangler; linje 2 er låst
pa, pb = preview(AID, spec10), preview(AID, spec10)
mid4 = grp(pa, 'missing')[INST(4)]['member_id']
check(pa['key'] == pb['key'], 'To samtidige forhåndsvisninger har samme kontrolnøgle')
rb = basket_compare.confirm(db, {'token': pb['token'], 'key': pb['key'], 'missing': {str(mid4): {'action': 'decline', 'reason': 'Kunden har fravalgt'}}}, 'Bo')
log10, comp10 = nlog(), ncomp()
try:
    basket_compare.confirm(db, {'token': pa['token'], 'key': pa['key'], 'missing': {str(mid4): {'action': 'keep'}}}, 'Anna')
    check(False, 'A skulle afvises')
except baskets.Conflict as e:
    check('ændret siden forhåndsvisningen' in str(e) and e.data.get('plan', {}).get('key') != pa['key'], 'A (forældet) afvises med 409 og den nye forhåndsvisning')
check(nlog() == log10 and ncomp() == comp10, 'Ingen ekstra runde og ingen hændelser fra A')
with sqlite3.connect(db) as c:
    cur_marks = basket_compare.latest_marks(c, AID)
check(cur_marks[mid4]['decision'] == 'decline' and cur_marks[mid4]['run_no'] == rb['run_no'], 'B\'s foreløbige fravalg gælder stadig')
import threading
pc, pd = preview(AID, spec10), preview(AID, spec10)
res, gate = [], threading.Barrier(2)
def run(p, who, act):
    gate.wait()
    try:
        res.append(('ok', basket_compare.confirm(db, {'token': p['token'], 'key': p['key'], 'missing': {str(mid4): {'action': act}}}, who)['run_no']))
    except baskets.Conflict:
        res.append(('409', None))
ts = [threading.Thread(target=run, args=(pc, 'Anna', 'keep')), threading.Thread(target=run, args=(pd, 'Bo', 'remove'))]
[t.start() for t in ts]; [t.join() for t in ts]
check(sorted(r[0] for r in res) == ['409', 'ok'] and ncomp()[0] == comp10[0] + 1, f'To samtidige bekræftelser: præcis én gemmes, den anden får 409 ({res})')

print('11) "Ændret dato" – grænsen (ejerens beslutning 25-10-2026, ±1 dag):')
cases = {'2026-12-30': True, '2026-12-31': False, '2027-01-01': False, '2027-01-02': False, '2027-01-03': True}
got = {d: basket_compare._date_changed(d, '2026-12-31') for d in cases}
check(got == cases, f'Ciscos slutdato 31-12: 31-12, 01-01 og 02-01 = Stemmer; 30-12 og 03-01 = Ændret dato ({got})')
check(basket_compare._date_changed('', '2026-12-31') is False and basket_compare._date_changed('2027-01-05', '') is False, 'Manglende dato = Stemmer (kan ikke afgøres)')

print()
print('ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
