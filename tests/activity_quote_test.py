"""v1.30.0 efter v1.28.0: aktivitetsloggen via de fælles skrivefunktioner – flueben, masseændring, Følg PMC, afvisning af
Ciscos signal, fravalg fra tilbud, genvalg, booking og genåbning. Korrekt aktør og ingen dobbeltregistrering.
Uden server. Kun opdigtede data (TESTKUNDE, Anna/Bo/Carl/Dorthe). Kør fra repo-roden: python tests/activity_quote_test.py"""
import os, sys, io, json, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, activity, ccwr_lines, pmc, renewal, users, quote_sync
import legacy_decline   # v1.37.0 (#74): fravalg som før v1.37.0 (bevarede gamle fravalg)

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/activity_quote.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db); app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
with sqlite3.connect(db) as c:
    ids = {r[1]: r[0] for r in c.execute('SELECT id,display_name FROM employees')}
    users.set_access(c, '', ids['Anna'], ['renewal'], True)
    for n in ('Bo', 'Dorthe'): users.set_access(c, 'Anna', ids[n], ['renewal'], False)
def as_(who): activity.set_context(who, 'testprofil')   # som serveren gør pr. forespørgsel (profilskifteren)

HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
INST = lambda n: str(661200 + n)
END = {n: T + datetime.timedelta(days=60 + n) for n in range(1, 9)}
def ccwr(ends):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, n in enumerate(sorted(ends)):
        r = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '6%07d' % n, 'Status': 'ACTIVE', 'End Date': ends[n].strftime('%d-%b-%Y'),
             'PAK/Serial Number': 'FOCA%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT', 'Service Level/Offer Type': 'SNT',
             'End Customer ID': '995', 'End Customer Name': 'TESTKUNDE KAPPA A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
        ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
ccwr(END)
def pmc_items(st5=''):   # linje 1-5 i PMC-arket (ansvarlig Bo); 6-8 kun hos Cisco
    return [{'row_number': n, 'customer': 'TESTKUNDE KAPPA A/S', 'product': 'C9300-48P', 'serial': 'FOCA%04d' % n, 'instance': INST(n), 'service': 'SNT',
             'expiry': END[n].strftime('%d-%m-%Y'), 'owner': 'Bo', 'customer_status': st5 if n == 5 else '', 'comment': '', 'opportunity': '100',
             'selection': 'Tilvalgt', 'offer': ''} for n in range(1, 6)]
pmc.save_import(db, 'pmc.xlsx', pmc_items('Afventer kunden'), {}, {})
renewal.rebuild(db, force=True)
def rows(): return {r['instance']: r for r in renewal.search(db, {'q': 'TESTKUNDE KAPPA', 'minor': 'show'})['rows']}
def ev(**kw):
    w = ' AND '.join(f'{k}=?' for k in kw) or '1'
    with sqlite3.connect(db) as c:
        return c.execute(f'SELECT id,action,entity_type,entity_key,field,old_value,new_value,actor,actor_kind,ref,reason FROM activity_log WHERE {w} ORDER BY id',
                         list(kw.values())).fetchall()
def n_ev():
    with sqlite3.connect(db) as c: return c.execute('SELECT COUNT(*) FROM activity_log').fetchone()[0]
def key(n): return 'I:' + INST(n)
def upd(body): return renewal.update(db, {'reason': 'Testårsag (opdigtet)', **body, 'build': renewal.current_build(db)})
def line(n, excluded=False):
    return {'product': 'C9300-48P', 'serial': 'FOCA%04d' % n, 'instance': INST(n), 'qty': '1', 'major_minor': 'Major', 'net_usd': '100', 'excluded': excluded}
def save(draft, lines, owner, qid=None):
    with sqlite3.connect(db) as c:
        if qid is None:
            c.execute("INSERT INTO quotes(kind,name,draft,version,created,lines,owner,status) VALUES('renewal','TESTKUNDE KAPPA A/S',?,1,?,?,?,'Kladde')",
                      (draft, datetime.datetime.now().isoformat(timespec='seconds'), json.dumps(lines), owner))
            qid = c.execute('SELECT last_insert_rowid()').fetchone()[0]
        else:
            c.execute('UPDATE quotes SET lines=? WHERE id=?', (json.dumps(lines), qid))
    return qid, quote_sync.sync_saved(db, qid, activity.current()[0])

print('1) Flueben og masseændring – én hændelse pr. linje og ændring, aktør fra serveren:')
R = rows()
as_('Bo'); n0 = n_ev()
upd({'rids': [R[INST(1)]['rid'], R[INST(1)]['rid'], R[INST(6)]['rid']], 'field': 'customer_status', 'value': 'Afventer salg'})
e = [x for x in ev() if x[0] > 0][n0:]
check(len(e) == 2 and {x[3] for x in e} == {key(1), key(6)} and all(x[1] == 'line_status' and x[7] == 'Bo' and x[8] == 'testprofil' for x in e),
      f'Samme linje to gange i én handling + en linje uden for PMC: præcis 2 hændelser med aktøren Bo ({len(e)})')
n1 = n_ev(); upd({'rids': [R[INST(1)]['rid']], 'field': 'customer_status', 'value': 'Afventer salg'})
check(n_ev() == n1, 'Samme værdi igen: ingen hændelse')
upd({'rids': [R[INST(2)]['rid']], 'field': 'comment', 'value': 'Ringer i næste uge'})
e = ev(entity_key=key(2))
check(len(e) == 1 and e[0][1] == 'line_comment' and e[0][6] == 'Ringer i næste uge', 'Kommentar: én hændelse med før/efter')

print('2) Følg PMC-arket igen og afvisning af Ciscos signal:')
pmc.save_import(db, 'pmc2.xlsx', [dict(x, customer_status='Afventer kunden') if x['instance'] == INST(1) else x for x in pmc_items('Afventer kunden')], {}, {})
renewal.rebuild(db, force=True); R = rows()
as_('Dorthe'); n2 = n_ev()
upd({'rids': [R[INST(1)]['rid']], 'action': 'follow_pmc', 'field': 'customer_status'})
e = ev(action='line_follow_pmc')
check(n_ev() == n2 + 1 and len(e) == 1 and e[0][5] == 'Afventer salg' and e[0][6] == 'Afventer kunden' and e[0][7] == 'Dorthe',
      'Følg PMC-arket igen: én hændelse (før/efter) med aktøren Dorthe')
E2 = dict(END); E2[3] = END[3] + datetime.timedelta(days=10)   # Cisco flytter slutdatoen (ikke ny periode) -> "Cisco viser fornyet"
ccwr(E2); renewal.rebuild(db, force=True); R = rows()
check(bool(R[INST(3)]['signal']), 'Ciscos signal vises')
upd({'rids': [R[INST(3)]['rid']], 'action': 'dismiss'})
check(len(ev(action='line_dismiss', entity_key=key(3))) == 1, 'Afvisning af signalet: én hændelse')
# Gennemgang af PR #57: gentaget afvisning, dubletter og et nyt signal
with sqlite3.connect(db) as c: dk1 = c.execute('SELECT dismissed FROM renewal_edits WHERE ident=?', (key(3),)).fetchone()[0]
n_d = n_ev(); upd({'rids': [R[INST(3)]['rid']], 'action': 'dismiss'})
with sqlite3.connect(db) as c: dk2 = c.execute('SELECT dismissed FROM renewal_edits WHERE ident=?', (key(3),)).fetchone()[0]
check(n_ev() == n_d and dk1 and dk2 == dk1, 'Gentaget afvisning uden signal: ingen ekstra hændelse, og den gemte afvisning bevares')
E3 = dict(E2); E3[2] = END[2] + datetime.timedelta(days=10); E3[3] = E2[3] + datetime.timedelta(days=10)   # nye signaler på linje 2 og 3
ccwr(E3); renewal.rebuild(db, force=True); R = rows()
check(bool(R[INST(2)]['signal']) and bool(R[INST(3)]['signal']), 'Nye signaler fra Cisco vises')
rids = [R[INST(2)]['rid']] * 3 + [R[INST(9 - 6)]['rid']] + list(range(10**6, 10**6 + 600)) + [R[INST(2)]['rid']]
n_e = n_ev(); upd({'rids': rids, 'action': 'dismiss'})
check(len(ev(action='line_dismiss', entity_key=key(2))) == 1, 'Samme linje flere gange i én handling (også på tværs af grupper á 500): én hændelse')
check(len(ev(action='line_dismiss', entity_key=key(3))) == 2 and n_ev() == n_e + 2, 'Et reelt nyt signal på en tidligere afvist linje kan afvises og logges igen')

print('3) Fravalg fra tilbud – aktøren er den, der gemmer (ikke tilbuddets ansvarlige):')
as_('Anna'); n3 = n_ev()
qa, s = save('KL-AQ1', [line(4, True), line(7, True), line(5)], 'Carl')
check(s['declined_now'] == 0 and s['pending'] == 2 and n_ev() == n3, 'v1.37.0: gem med fravalgte linjer skriver ingen hændelser (fravalget er foreløbigt)')
s['declined_now'] = legacy_decline.apply(db, qa, 'Anna')   # fravalg som før v1.37.0 – til genvalgstesten i 4)
e = [x for x in ev(action='line_status') if x[0] > 0 and x[3] in (key(4), key(7))]
check(s['declined_now'] == 2 and len(e) == 2 and all(x[6] == 'Kunden har fravalgt' and x[7] == 'Anna' and x[9] == 'KL-AQ1 v1' and x[10] == 'Fravalgt i tilbuddet' for x in e),
      'Fravalg fra før v1.37.0 (PMC-linje og linje uden for PMC): én hændelse pr. linje med tilbuddets reference og begrundelse, aktør Anna')
check(n_ev() == n3 + 2, 'Gem af tilbuddet skriver kun linjernes hændelser her (tilbuddet selv logges af /api/save)')
n4 = n_ev(); save('KL-AQ1', [line(4, True), line(7, True), line(5)], 'Carl', qid=qa)
check(n_ev() == n4, 'Gentaget gem: ingen nye hændelser')

print('4) Genvalg – én samlet hændelse, også når linjen følger PMC-arket igen:')
pmc.save_import(db, 'pmc3.xlsx', [dict(x, customer_status='Kvalificeret') if x['instance'] == INST(4) else x for x in pmc_items('Afventer kunden')], {}, {})
renewal.rebuild(db, force=True)
as_('Bo'); n5 = n_ev()
_, s = save('KL-AQ1', [line(4), line(7), line(5)], 'Carl', qid=qa)
e4, e7 = ev(entity_key=key(4))[-1], ev(entity_key=key(7))[-1]
check(s['reverted'] == 2 and n_ev() == n5 + 2, f'Genvalg af to linjer: præcis 2 hændelser ({n_ev() - n5})')
check(e4[1] == 'line_status' and e4[5] == 'Kunden har fravalgt' and e4[6] == 'Kvalificeret' and e4[10] == 'Valgt til igen i tilbuddet' and e4[7] == 'Bo',
      'PMC-linje: før "Kunden har fravalgt", efter arkets aktuelle status – én hændelse')
check(e7[5] == 'Kunden har fravalgt' and e7[6] == '' and e7[10] == 'Valgt til igen i tilbuddet', 'Linje uden for PMC: status fra før fravalget')

print('5) Booking og genåbning:')
qb, _ = save('KL-AQ2', [line(8), line(5)], 'Carl')
save('KL-AQ1', [line(4), line(7), line(5), line(6, True)], 'Carl', qid=qa)   # v1.37.0: linje 6 foreløbigt fravalgt
as_('Bo'); n6 = n_ev()
try:
    quote_sync.book(db, qa, 'Bo', confirm=True); check(False, 'Overlap kræver bekræftelse')
except quote_sync.Conflict:
    check(n_ev() == n6, 'Afvist booking (overlap ikke bekræftet): ingen hændelser')
quote_sync.book(db, qa, 'Bo', confirm=True, ack_overlap=True)
el = [x for x in ev() if x[0] > 0][n6:]
lines = [x for x in el if x[2] == 'line']; qev = [x for x in el if x[2] == 'quote']
bl = [x for x in lines if x[6] == 'Booket']; dl6 = [x for x in lines if x[6] == 'Kunden har fravalgt']
check(len(lines) == 4 and len(bl) == 3 and all(x[10] == 'Tilbud booket' and x[9] == 'KL-AQ1 v1' and x[7] == 'Bo' for x in bl),
      f'Booking: én hændelse pr. booket linje med reference og aktør Bo ({len(lines)})')
check(len(dl6) == 1 and dl6[0][3] == key(6) and dl6[0][10] == 'Fravalgt i tilbuddet' and dl6[0][9] == 'KL-AQ1 v1' and dl6[0][7] == 'Bo',
      'v1.37.0: bookingens endelige fravalg logges i samme handling – én hændelse med reference, begrundelse og aktør Bo')
check(len(qev) == 1 and qev[0][1] == 'quote_booked' and qev[0][3] == 'renewal:KL-AQ1' and qev[0][7] == 'Bo', 'Tilbuddet: én hændelse "Tilbud booket"')
with sqlite3.connect(db) as c:
    det = json.loads(c.execute("SELECT details FROM activity_log WHERE action='quote_booked'").fetchone()[0])
check(det.get('previous_status') == 'Kladde' and det.get('booked_now') == 3 and det.get('declined_now') == 1, 'Hændelsen viser tidligere tilbudsstatus (booking sætter Godkendt) og antal')
n7 = n_ev()
try:
    quote_sync.book(db, qa, 'Bo', confirm=True, ack_overlap=True)
except quote_sync.Conflict:
    pass
check(n_ev() == n7, 'Dobbeltklik på Booket: ingen nye hændelser')
as_('Dorthe')
quote_sync.reopen(db, qa, 'Dorthe')
e = ev(action='quote_reopened')
check(n_ev() == n7 + 1 and len(e) == 1 and e[0][7] == 'Dorthe', 'Genåbning: én hændelse med aktøren Dorthe – linjerne ændres ikke')
with sqlite3.connect(db) as c:
    qe = [r[0] for r in c.execute('SELECT action FROM quote_events WHERE quote_id=? ORDER BY id', (qa,))]
check(qe[-2:] == ['booked', 'reopened'], 'Tilbuddets egen historik (quote_events) bevares')

print('6) Loggen er intakt:')
with sqlite3.connect(db) as c:
    check(activity.verify(c)['ok'], 'Kontrol af kæden')
activity.clear_context()
print('RESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
