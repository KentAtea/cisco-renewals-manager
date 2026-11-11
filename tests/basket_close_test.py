"""v1.31.0 leverance 2 (#62): afslut, annullér og genåbn fornyelseskurve – efter-optælling med hele statusforrangen,
kontrolnøgle, bekræftelse, ingen status/fravalg, ingen genaktivering af fjernede tilknytninger eller tidligere fornyelser,
gentagne kald, lukkede kurve kan ikke ændres, rollback ved logfejl og aktivitetslog.
Uden server. Kun opdigtede data (TESTKUNDE, Anna/Bo/Carl). Kør fra repo-roden: python tests/basket_close_test.py"""
import os, sys, io, json, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, periods, activity, baskets

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/basket_close_test.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
INST = lambda n: str(660100 + n)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def svc(n, end):
    return {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '6%07d' % n, 'Status': 'ACTIVE', 'End Date': end.strftime('%d-%b-%Y') if end else '',
            'PAK/Serial Number': 'FOCK%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
            'End Customer ID': '771', 'End Customer Name': 'TESTKUNDE KAPPA A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
END = {n: T + datetime.timedelta(days=60 + n) for n in range(1, 16)}
def ccwr(ends):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, n in enumerate(sorted(ends)): ws.write_row(5 + i, 0, [svc(n, ends[n]).get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
ccwr(END)
# PMC-arket: 2 Booket, 3 Kunden har fravalgt, 5 skreven åben status, 6 fravalgt i Navision (Servicetilstand Fravalgt).
ST = {2: 'Booket', 3: 'Kunden har fravalgt', 5: 'Afventer kunden'}
pmc.save_import(db, 'pmc.xlsx', [{'row_number': n, 'customer': 'TESTKUNDE KAPPA A/S', 'product': 'C9300-48P', 'serial': 'FOCK%04d' % n, 'instance': INST(n),
                                  'service': 'SNT', 'expiry': END[n].strftime('%d-%m-%Y'), 'owner': 'Bo', 'customer_status': ST.get(n, ''), 'comment': '',
                                  'opportunity': str(100 * n), 'selection': 'Fravalgt' if n == 6 else 'Tilvalgt', 'offer': ''} for n in range(1, 7)], {}, {})
renewal.rebuild(db, force=True)
# Linje 10 ligger i et aktivt tilbud (sendt til kunden).
with sqlite3.connect(db) as c:
    c.execute("INSERT INTO quotes(kind,name,draft,version,created,lines,owner,status,dg,fx) VALUES('renewal','TESTKUNDE KAPPA A/S','KL-6201',1,?,?,'Bo','Sendt til kunden','20','6.9')",
              (datetime.datetime.now().isoformat(timespec='seconds'), json.dumps([{'product': 'C9300-48P', 'serial': 'FOCK0010', 'instance': INST(10), 'qty': '1', 'major_minor': 'Major', 'excluded': False}])))

def rows():
    return {r['instance']: r for r in renewal.search(db, {'q': 'TESTKUNDE KAPPA'})['rows']}
def cat(n):
    return rows()[INST(n)]['status_cat_key']
def status(n):
    return rows()[INST(n)]['customer_status']
def build():
    return renewal.search(db, {'q': 'TESTKUNDE KAPPA'})['build']
def move(ns, target, actor='Anna'):
    R = rows()
    return baskets.move(db, {'source': 'overview', 'rids': [R[INST(n)]['rid'] for n in ns], 'build': build(), 'target': target, 'confirm': True}, actor)
def bid(number):
    with sqlite3.connect(db) as c: return c.execute('SELECT id FROM baskets WHERE number=?', (number,)).fetchone()[0]
def basket(number):
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        return dict(c.execute('SELECT * FROM baskets WHERE number=?', (number,)).fetchone())
def nlog(**kw):
    w = ' AND '.join(f'{k}=?' for k in kw) or '1'
    with sqlite3.connect(db) as c: return c.execute(f'SELECT COUNT(*) FROM activity_log WHERE {w}', tuple(kw.values())).fetchone()[0]
def nlines(number, active=True):
    with sqlite3.connect(db) as c:
        return c.execute("SELECT COUNT(*) FROM basket_lines l JOIN baskets b ON b.id=l.basket_id WHERE b.number=?" + (" AND l.removed_at=''" if active else ''), (number,)).fetchone()[0]
def plan(number, action='close'):
    return baskets.close(db, {'basket_id': bid(number), 'action': action}, 'Anna')['plan']
def close(number, action='close', **kw):
    d = {'basket_id': bid(number), 'action': action, 'confirm': True}
    d.update(kw)
    return baskets.close(db, d, 'Anna')
def conflict(fn):
    try:
        fn(); return None
    except baskets.Conflict as e:
        return e
def statuses_now(ns):
    R = rows(); return {n: (R[INST(n)]['customer_status'], R[INST(n)]['nav'] or '') for n in ns}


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

print('1) Plan før afslutning – faktiske antal efter handlingen med hele statusforrangen (intet gemmes):')
A = move([1, 2, 3, 5, 6, 8, 10], {'new': {'name': 'Kappa – afslut'}})['target']
B = move([8], {'new': {'name': 'Kappa – anden åben kurv'}})['target']
check({n: cat(n) for n in (1, 2, 3, 5, 6, 8, 10)} == {1: 'in_progress', 2: 'booked', 3: 'declined', 5: 'in_progress', 6: 'declined', 8: 'in_progress', 10: 'in_progress'},
      'Udgangspunkt: 1 (kun kurven), 5 (skreven status), 8 (to kurve) og 10 (tilbud) er I gang; 2 Booket; 3 og 6 Fravalgt')
before_st = statuses_now([1, 2, 3, 5, 6, 8, 10])
n0 = nlog()
p = plan(A)
check(p['before'] == {'none': 0, 'in_progress': 4, 'booked': 1, 'declined': 2} and p['after'] == {'none': 1, 'in_progress': 3, 'booked': 1, 'declined': 2},
      f"Efter afslutning: kun linje 1 bliver Ikke behandlet – skreven status, tilbud og anden åben kurv giver fortsat I gang ({p['after']})")
check(p['unfinished'] == 4 and p['history'] == 0 and p['missing'] == 0, f"Uafsluttede = linjer, der hverken er Booket eller Fravalgt ({p['unfinished']})")
check(basket(A)['state'] == 'open' and nlog() == n0, 'Planen gemmer intet og skriver ingen hændelse')

print('2) Bekræftelse: årsag, flueben og kontrolnøgle:')
e = conflict(lambda: close(A, reason='Færdig', key=p['key']))
check(e and e.data.get('need_ack') and basket(A)['state'] == 'open' and nlog() == n0, 'Uafsluttede linjer uden flueben: afvist (409) – intet ændret')
try:
    close(A, reason='Andet', text='', key=p['key'], ack_unfinished=True); ok = False
except ValueError as ex:
    ok = 'årsag' in str(ex).lower() and not isinstance(ex, baskets.Conflict)
check(ok and basket(A)['state'] == 'open', '"Andet" uden tekst afvises')
e = conflict(lambda: close(A, reason='Færdig', key='forkert', ack_unfinished=True))
check(e and e.data.get('plan', {}).get('key') == p['key'] and basket(A)['state'] == 'open' and nlog() == n0, 'Forkert kontrolnøgle: afvist med den aktuelle optælling – intet ændret')

print('3) Forældet optælling opdages, også når totalerne er uændrede:')
renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'rids': [rows()[INST(1)]['rid']], 'field': 'customer_status', 'value': 'Afventer kunden', 'build': build()})
renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'rids': [rows()[INST(5)]['rid']], 'field': 'customer_status', 'value': '', 'build': build()})
p2 = plan(A)
check(p2['before'] == p['before'] and p2['after'] == p['after'] and p2['key'] != p['key'], 'To linjer har byttet kategori (totaler uændrede) – kontrolnøglen er ny')
n1 = nlog()
e = conflict(lambda: close(A, reason='Færdig', key=p['key'], ack_unfinished=True))
check(e and e.data.get('plan', {}).get('key') == p2['key'] and basket(A)['state'] == 'open' and nlog() == n1, 'Bekræftelse med den gamle nøgle: afvist (409) med den nye optælling – intet gemt')
renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'rids': [rows()[INST(1)]['rid']], 'field': 'customer_status', 'value': '', 'build': build()})
renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'rids': [rows()[INST(5)]['rid']], 'field': 'customer_status', 'value': 'Afventer kunden', 'build': build()})
p3 = plan(A)
move([7], {'basket_id': bid(A)})   # linje 7 (tom) lægges i ...
with sqlite3.connect(db) as c:
    m1 = c.execute("SELECT l.id FROM basket_lines l WHERE l.basket_id=? AND l.instance=?", (bid(A), INST(1))).fetchone()[0]
baskets.remove(db, {'basket_id': bid(A), 'member_ids': [m1], 'confirm': True}, 'Anna')   # ... og linje 1 (tom) fjernes
p4 = plan(A)
check(p4['before'] == p3['before'] and p4['after'] == p3['after'] and p4['key'] != p3['key'],
      'Én tilknytning fjernet og en anden tilføjet (totaler uændrede) – kontrolnøglen er ny')
e = conflict(lambda: close(A, reason='Færdig', key=p3['key'], ack_unfinished=True))
check(e and basket(A)['state'] == 'open', 'Bekræftelse med den gamle nøgle afvises')

print('4) Afslut – status og fravalg røres aldrig; kurven holder op med at give I gang:')
activity.set_context('Anna', 'testprofil')   # som serveren
n2 = nlog()
r = close(A, reason='Færdig', key=p4['key'], ack_unfinished=True)
b = basket(A)
check(statuses_now([1]) == {1: before_st[1]} and cat(1) == 'none', 'Linje 1 (fjernet før afslutning) er uændret Ikke behandlet')
check(r['ok'] and b['state'] == 'closed' and b['closed_by'] == 'Anna' and b['close_reason'] == 'Færdig' and b['closed_at'], 'Kurven er afsluttet med tid, person og årsag')
check(statuses_now([1, 2, 3, 5, 6, 8, 10]) == before_st, 'Ingen status på kunden og ingen Servicetilstand er ændret (aldrig et kundefravalg)')
now = {n: cat(n) for n in (7, 2, 3, 5, 6, 8, 10)}
check(now == {7: 'none', 2: 'booked', 3: 'declined', 5: 'in_progress', 6: 'declined', 8: 'in_progress', 10: 'in_progress'},
      f'Overblikket efter afslutning svarer til planens "efter" ({now})')
check(sum(1 for v in now.values() if v == 'none') == p4['after']['none'] and sum(1 for v in now.values() if v == 'in_progress') == p4['after']['in_progress'],
      'Planens tal stemmer med overblikket')
check([b2['number'] for b2 in rows()[INST(8)]['baskets']] == [B], 'Linje 8 vises nu kun i den åbne kurv')
check(nlines(A) == 7 and nlines(A, active=False) == 8, 'Alle tilknytninger er bevaret (intet fjernet ved afslutning)')
with sqlite3.connect(db) as c:
    ev = c.execute("SELECT action,old_value,new_value,reason,details,actor FROM activity_log WHERE id>? ORDER BY id", (n2,)).fetchall()
check(len(ev) == 1 and ev[0][0] == 'basket_closed' and ev[0][1:4] == ('Åben', 'Afsluttet', 'Færdig') and ev[0][5] == 'Anna'
      and json.loads(ev[0][4])['efter'] == p4['after'], 'Én hændelse på kurven (før/efter-tilstand, årsag og optælling) – ingen linjehændelser')

with sqlite3.connect(db) as c:
    added7 = c.execute("SELECT added_at,period FROM basket_lines WHERE basket_id=? AND instance=? AND removed_at=''", (bid(A), INST(7))).fetchone()
print('5) Gentagne kald og lukket kurv kan ikke ændres:')
n3 = nlog()
r = close(A, reason='Færdig', key='x', ack_unfinished=True)
check(r.get('unchanged') and 'allerede afsluttet' in r['message'] and nlog() == n3, 'Afslut igen (dobbeltklik): "allerede afsluttet" – ingen hændelse')
for label, fn in (('Tilføj', lambda: move([9], {'basket_id': bid(A)})),
                  ('Fjern', lambda: baskets.remove(db, {'basket_id': bid(A), 'member_ids': [1], 'confirm': True}, 'Anna')),
                  ('Flyt fra', lambda: baskets.move(db, {'source': 'basket', 'basket_id': bid(A), 'member_ids': [1], 'target': {'basket_id': bid(B)}, 'confirm': True}, 'Anna')),
                  ('Ret', lambda: baskets.update(db, {'id': bid(A), 'name': 'nyt navn'}, 'Anna'))):
    e = conflict(fn)
    check(e is not None and 'ikke åben' in str(e), f'{label} i en afsluttet kurv afvises (409)')
check(nlog() == n3 and basket(A)['name'] == 'Kappa – afslut' and nlines(A) == 7, 'Intet ændret og ingen hændelser')
e = conflict(lambda: close(A, action='cancel', ack_unfinished=True))
check(e and 'Genåbn den først' in str(e) and basket(A)['state'] == 'closed', 'Afsluttet → annulleret direkte afvises (genåbn først)')
p9 = move([1], {'new': {'name': 'Kappa – ny kurv til linje 1'}})['target']
check(cat(1) == 'in_progress' and basket(A)['state'] == 'closed' and nlines(A) == 7, 'En linje i en afsluttet kurv kan lægges i en ny åben kurv; den afsluttede bevarer sin tilknytning')
with sqlite3.connect(db) as c:
    pa = c.execute("SELECT period FROM basket_lines WHERE basket_id=? AND instance=?", (bid(A), INST(1))).fetchone()[0]
    pn = c.execute("SELECT period FROM basket_lines WHERE basket_id=? AND instance=?", (bid(p9), INST(1))).fetchone()[0]
check(pa == pn, 'Den nye tilknytning arver ankeret fra den afsluttede kurv (samme fornyelse)')
baskets.remove(db, {'basket_id': bid(p9), 'member_ids': [baskets.detail(db, bid(p9))['lines'][0]['id']], 'confirm': True}, 'Anna')

print('6) Genåbn – fjernede tilknytninger genoplives aldrig:')
try:
    baskets.reopen(db, {'basket_id': bid(A), 'reason': ''}, 'Bo'); ok = False
except ValueError:
    ok = basket(A)['state'] == 'closed'
check(ok, 'Genåbning kræver en årsag')
activity.set_context('Bo', 'testprofil')
n4 = nlog()
r = baskets.reopen(db, {'basket_id': bid(A), 'reason': 'Kunden har spurgt igen'}, 'Bo')
b = basket(A)
check(r['ok'] and b['state'] == 'open' and b['closed_at'] == '' and b['closed_by'] == '' and b['close_reason'] == '', 'Kurven er åben igen; afslutningsfelterne er nulstillet')
with sqlite3.connect(db) as c:
    ev = c.execute("SELECT action,old_value,new_value,reason,details,actor FROM activity_log WHERE id>?", (n4,)).fetchall()
check(len(ev) == 1 and ev[0][0] == 'basket_reopened' and ev[0][1:4] == ('Afsluttet', 'Åben', 'Kunden har spurgt igen') and json.loads(ev[0][4])['tidligere årsag'] == 'Færdig'
      and ev[0][5] == 'Bo', 'Genåbning logget med årsag og den tidligere afslutning (den findes i loggen)')
with sqlite3.connect(db) as c:
    a7 = c.execute("SELECT added_at,period FROM basket_lines WHERE basket_id=? AND instance=? AND removed_at=''", (bid(A), INST(7))).fetchone()
check(cat(7) == 'in_progress' and nlines(A) == 7 and a7 == added7, 'De aktive tilknytninger giver igen I gang – med oprindelig lagt-i-dato og periode')
with sqlite3.connect(db) as c:
    m1r = c.execute("SELECT removed_at FROM basket_lines WHERE id=?", (m1,)).fetchone()[0]
check(m1r != '' and cat(1) == 'none' and [x for x in baskets.detail(db, bid(A))['lines'] if x['instance'] == INST(1)] == [],
      'Den fjernede tilknytning (linje 1) forbliver fjernet og giver ikke I gang')
n5 = nlog()
r = baskets.reopen(db, {'basket_id': bid(A), 'reason': 'igen'}, 'Bo')
check(r.get('unchanged') and nlog() == n5, 'Genåbn en åben kurv: "allerede åben" – ingen hændelse')

print('7) Annullér – fejloprettet kurv; intet slettes:')
C = move([11, 13], {'new': {'name': 'Kappa – fejl'}})['target']
pc = plan(C, 'cancel')
r = close(C, action='cancel', note='Forkert kunde', key=pc['key'], ack_unfinished=True)
b = basket(C)
check(b['state'] == 'cancelled' and b['close_reason'] == 'Oprettet ved en fejl – Forkert kunde', f"Annulleret med årsagen \"Oprettet ved en fejl\" ({b['close_reason']})")
check(nlines(C) == 2 and cat(11) == 'none' and cat(13) == 'none', 'Kurv og tilknytninger bevares; linjerne giver ikke længere I gang')
check(nlog(action='basket_cancelled', entity_key=C) == 1, 'Annullering logget')
e = conflict(lambda: close(C, ack_unfinished=True, reason='Færdig'))
check(e and 'Genåbn den først' in str(e), 'Annulleret → afsluttet direkte afvises')
L = lambda st: sorted(x['number'] for x in baskets.listing(db, {'state': st})['baskets'])
check(C in L('cancelled') and C not in L('open') and A in L('open') and C in L('all') and A in L('all'), 'Kurvelisten: Åbne / Annullerede / Alle (state=all) viser de rigtige kurve')

print('8) Ny Cisco-periode – historikken bevares, og den gamle periode bliver ikke aktiv:')
D = move([9, 14], {'new': {'name': 'Kappa – periode'}})['target']
pd = plan(D)
close(D, reason='Færdig', key=pd['key'], ack_unfinished=True)
E2 = dict(END); E2[9] = END[9] + datetime.timedelta(days=400)
ccwr(E2)   # Cisco forlænger linje 9 (ny fornyelse); ingen søgning imellem
baskets.reopen(db, {'basket_id': bid(D), 'reason': 'Genåbnet efter ny periode'}, 'Anna')
st = {x['instance']: x['state'] for x in baskets.detail(db, bid(D))['lines']}
check(st == {INST(9): 'history', INST(14): 'current'}, f'Efter genåbning: linje 9 er tidligere fornyelse (historik), linje 14 aktuel ({st})')
check(cat(9) == 'none' and not rows()[INST(9)]['baskets'], 'Overblikket: den gamle periode giver ikke I gang efter genåbning')
pd2 = plan(D)
check(pd2['history'] == 1 and pd2['unfinished'] == 1 and pd2['lines'] == 2, 'Afslutningsplan: tidligere fornyelse tælles for sig og kræver ingen bekræftelse')
close(D, reason='Andet', text='Overgår til ny kurv', key=pd2['key'], ack_unfinished=True)
check(basket(D)['close_reason'] == 'Andet: Overgår til ny kurv', 'Afsluttet med årsagen "Andet" + tekst')
check(next(x for x in baskets.detail(db, bid(D))['lines'] if x['instance'] == INST(9))['state'] == 'history', 'Historikken er bevaret i den afsluttede kurv')

print('9) Manglende linjer vises særskilt og kræver bekræftelse:')
F = move([12, 15], {'new': {'name': 'Kappa – mangler'}})['target']
E3 = dict(E2); del E3[12]; E3[15] = END[15]
ccwr(E3)
check(age_gone(INST(12)) == 1, '#260: den forsvundne linje står først som "Forsvundet hos Cisco" (slutdato inden for 12 mdr.)')
pf = plan(F)
check(pf['missing'] == 1 and pf['unfinished'] == 2, f"1 linje findes ikke længere – tælles særskilt og som uafsluttet ({pf['missing']}, {pf['unfinished']})")
e = conflict(lambda: close(F, reason='Færdig', key=pf['key']))
check(e and e.data.get('need_ack'), 'Kræver flueben-bekræftelse')

print('10) Logfejl giver fuld tilbagerulning:')
real = activity.log
def boom(c, action, *a, **kw):
    if action in ('basket_closed', 'basket_reopened'): raise RuntimeError('testfejl i loggen')
    return real(c, action, *a, **kw)
activity.log = boom
n6 = nlog()
try:
    close(F, reason='Færdig', key=pf['key'], ack_unfinished=True); ok = False
except RuntimeError:
    ok = True
check(ok and basket(F)['state'] == 'open' and nlog() == n6, 'Afslutning: logfejl → kurven er stadig åben, ingen hændelse')
try:
    baskets.reopen(db, {'basket_id': bid(D), 'reason': 'x'}, 'Anna'); ok = False
except RuntimeError:
    ok = True
check(ok and basket(D)['state'] == 'closed' and nlog() == n6, 'Genåbning: logfejl → kurven er stadig afsluttet, ingen hændelse')
activity.log = real

print('11) Aktivitetslog intakt:')
with sqlite3.connect(db) as c:
    v = activity.verify(c)
check(v['ok'], v['message'])
check(periods.NEW_PERIOD_DAYS == 30, 'Den fælles 30-dagesregel er uændret')

print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
