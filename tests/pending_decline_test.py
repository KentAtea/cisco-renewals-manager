"""v1.37.0 (#74, del 1): foreløbigt fravalg i Renewal-tilbud. Ejerens beslutninger 24-10-2026 (#74):
* et fravalg i et ubooket tilbud er foreløbigt – gem skriver ingen status; linjen er I gang med markeringen
  "Foreløbigt fravalgt i tilbud KL-… vN" (beslutning 1). EA-tilbud er undtaget. En udløbet frist (#64) og en manuel
  tilbudsstatus Afvist/Fravalgt/Udløbet fjerner det foreløbige I gang – uden at noget skrives (beslutning A);
* booking og "alle fravalgt" skriver det endelige fravalg i samme transaktion med de samme værn som før (eget handlingsnavn
  declined_booking); Genåbn bevarer det; genvalg ruller det ikke tilbage;
* "Annullér booking…" kan fortryde bookingens fravalg pr. linje (standard "Behold Fravalgt", kun hvis status stadig er
  handlingens egen) – også efter "alle fravalgt" (beslutning 2 og B);
* fravalg fra gem før v1.37.0 bevares, mærkes og følger den gamle sikre tilbagerulning; opgraderingen ændrer ingen status.
Uden server. Kun opdigtede data (TESTKUNDE OMEGA, Anna/Bo/Carl). Kør fra repo-roden: python tests/pending_decline_test.py"""
import os, sys, io, json, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
os.environ.pop('CRM_TEST_TODAY', None)
import openpyxl, xlsxwriter
import app, activity, statuses, ccwr_lines, pmc, renewal, users, quote_sync, deadlines
import legacy_decline

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/pending_decline.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
INST = lambda n: str(774400 + n)
activity.set_context('Bo', 'testprofil')

with sqlite3.connect(db) as c:
    ids = {r[1]: r[0] for r in c.execute('SELECT id,display_name FROM employees')}
    users.set_access(c, '', ids['Anna'], ['renewal'], True)
    users.set_access(c, 'Anna', ids['Bo'], ['renewal'], False)
    users.set_access(c, 'Anna', ids['Carl'], ['ea'], False)

HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
NS = range(1, 25)
END = {n: T + datetime.timedelta(days=60 + n) for n in NS}
def ccwr(ends):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, n in enumerate(sorted(ends)):
        r = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '7%07d' % n, 'Status': 'ACTIVE', 'End Date': ends[n].strftime('%d-%b-%Y'),
             'PAK/Serial Number': 'FOCO%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
             'End Customer ID': '992', 'End Customer Name': 'TESTKUNDE OMEGA A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
        ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
ccwr(END)
# PMC-arket: linje 1-8. Linje 6 er fravalgt i Navision (Servicetilstand). Linje 7 har status "Afventer kunden" i arket.
pmc.save_import(db, 'pmc.xlsx', [{'row_number': n, 'customer': 'TESTKUNDE OMEGA A/S', 'product': 'C9300-48P', 'serial': 'FOCO%04d' % n, 'instance': INST(n),
                                  'service': 'SNT', 'expiry': END[n].strftime('%d-%m-%Y'), 'owner': 'Bo', 'customer_status': 'Afventer kunden' if n == 7 else '',
                                  'comment': '', 'opportunity': '100', 'selection': 'Fravalgt' if n == 6 else 'Tilvalgt', 'offer': ''} for n in range(1, 9)], {}, {})
renewal.rebuild(db, force=True)

def line(n, excluded=False):
    return {'product': 'C9300-48P', 'serial': 'FOCO%04d' % n, 'instance': INST(n), 'qty': '1', 'major_minor': 'Major', 'net_usd': '100', 'excluded': excluded}
def save(draft, lines, kind='renewal', qid=None, status='Kladde', actor='Bo'):
    with sqlite3.connect(db) as c:
        if qid is None:
            v = (c.execute("SELECT MAX(version) FROM quotes WHERE draft=? AND kind=?", (draft, kind)).fetchone()[0] or 0) + 1
            c.execute("INSERT INTO quotes(kind,name,draft,version,created,lines,owner,status,dg,fx) VALUES(?,'TESTKUNDE OMEGA A/S',?,?,?,?,'Bo',?,'20','6.9')",
                      (kind, draft, v, datetime.datetime.now().isoformat(timespec='seconds'), json.dumps(lines), status))
            qid = c.execute('SELECT last_insert_rowid()').fetchone()[0]
        else:
            c.execute('UPDATE quotes SET lines=? WHERE id=?', (json.dumps(lines), qid))
    return qid, quote_sync.sync_saved(db, qid, actor)
def rows():
    return {r['instance']: r for r in renewal.search(db, {'q': 'TESTKUNDE OMEGA', 'minor': 'show'})['rows']}
def st(n): return rows()[INST(n)]['customer_status']
def cat(n): return rows()[INST(n)]['status_cat_key']
def q1(sql, *a):
    with sqlite3.connect(db) as c: return c.execute(sql, a).fetchone()
def nsync(): return q1('SELECT COUNT(*) FROM quote_line_sync')[0]
def nlog(): return q1('SELECT COUNT(*) FROM activity_log')[0]
def setst(n, v): renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'rids': [rows()[INST(n)]['rid']], 'field': 'customer_status', 'value': v, 'build': renewal.current_build(db)})
def qstatus(qid, v):
    with sqlite3.connect(db) as c: c.execute('UPDATE quotes SET status=? WHERE id=?', (v, qid))
    renewal.quotes_changed(db)
def cancel(qid, **kw): return quote_sync.cancel(db, qid, kw, 'Bo')

print('1) Gem: fravalg er foreløbigt – I gang med markering, intet skrives:')
n0, l0 = nsync(), nlog()
qa, s = save('KL-OM1', [line(1), line(2, True), line(3, True), line(6, True), line(7, True)])
R = rows()
check(s['declined_now'] == 0 and s['pending'] == 3 and s['navision'] == 1, f"Sammendrag: 3 foreløbigt fravalgt, 1 allerede Fravalgt i Navision ({s['pending']}, {s['navision']})")
check(all(R[INST(n)]['customer_status'] == '' for n in (2, 3)) and R[INST(7)]['customer_status'] == 'Afventer kunden', 'Ingen status skrevet (heller ikke over en eksisterende status)')
check(all(R[INST(n)]['status_cat_key'] == 'in_progress' for n in (1, 2, 3)), 'Foreløbigt fravalgte linjer tæller som I gang (beslutning 1)')
check(R[INST(2)]['treatment'] == 'Foreløbigt fravalgt i tilbud KL-OM1 v1' and R[INST(1)]['treatment'] == 'I tilbud', f"Markering på linjen ({R[INST(2)]['treatment']})")
check(R[INST(6)]['status_cat_key'] == 'declined', 'Navision-fravalg vinder fortsat')
check(nsync() == n0 and nlog() == l0, 'Ingen fravalgsregistrering og ingen hændelser i aktivitetsloggen')
wl = {x['instance']: x for x in renewal.work_lines(db) if x['instance'].startswith('7744')}
check(wl[INST(2)]['state'] == 'open' and wl[INST(2)]['cat'] == 'in_progress', 'Min uge/forside: linjen er åben (I gang) indtil booking')
_, s2 = save('KL-OM1', [line(1), line(2, True), line(3, True), line(6, True), line(7, True)], qid=qa)
check(nsync() == n0 and nlog() == l0 and s2['pending'] == 3, 'Gentaget gem: intet skrives')

print('2) EA-tilbud er undtaget:')
qe, _ = save('EA-OM1', [line(8, True)], kind='ea')
check(cat(8) == 'none' and rows()[INST(8)]['treatment'] in ('', 'Ikke startet') and st(8) == '', 'Fravalg i et EA-tilbud giver hverken foreløbigt fravalg eller status')

print('3) Manuel tilbudsstatus (beslutning A) og udløbet frist (#64):')
qb, _ = save('KL-OM2', [line(4, True), line(5)])
check(cat(4) == 'in_progress', 'Udgangspunkt: foreløbigt fravalgt (I gang)')
for v in ('Afvist', 'Fravalgt', 'Udløbet'):
    qstatus(qb, v)
    check(cat(4) == 'none' and st(4) == '', f'Tilbudsstatus "{v}": det foreløbige I gang forsvinder – fravalget bliver IKKE endeligt, intet skrives')
qstatus(qb, 'Sendt til kunden')
check(cat(4) == 'in_progress', 'Tilbage til "Sendt til kunden": foreløbigt fravalgt igen')
deadlines.ensure_db(db)
os.environ['CRM_TEST_TODAY'] = (T + datetime.timedelta(days=130)).isoformat()
check(cat(4) == 'none' and st(4) == '', 'Udløbet frist: det foreløbige I gang forsvinder (Ikke behandlet) – intet skrives')
os.environ.pop('CRM_TEST_TODAY', None)
check(cat(4) == 'in_progress', 'Før fristen: foreløbigt fravalgt')

print('4) Et tilvalg i et andet tilbud vinder:')
qc, sc = save('KL-OM3', [line(2)])
check(rows()[INST(2)]['treatment'] == 'I tilbud', 'Tilvalgt i et andet tilbud under behandling: I tilbud (ikke foreløbigt fravalgt)')

print('5) Booking gør fravalgene endelige – med de samme værn som før:')
setst(3, 'Kunden har fravalgt')   # allerede Fravalgt manuelt
pl = quote_sync.book(db, qa, 'Bo')['plan']
check(pl['to_decline'] == [INST(7)] and any(INST(2) == x['line'] and 'KL-OM3' in x['reason'] for x in pl['decline_skipped']) and pl['already_declined'] == 1 and pl['navision'] == 1,
      f"Planen: kun linje 7 fravælges; 2 (tilvalgt i KL-OM3) springes over; 3 er allerede Fravalgt; 6 er Navision ({pl['to_decline']})")
check(st(7) == 'Afventer kunden', 'Planen alene ændrer intet')
l1 = nlog()
try:
    quote_sync.book(db, qa, 'Carl', confirm=True, ack_overlap=True); check(False, 'EA-profil må ikke booke')
except users.Forbidden:
    check(st(7) == 'Afventer kunden' and nlog() == l1, 'Uden Renewal-redigeringsadgang: ingen booking og intet fravalg')
res = quote_sync.book(db, qa, 'Bo', confirm=True, ack_overlap=True)
check(res['booked_now'] == 1 and res['declined_now'] == 1 and st(1) == 'Booket' and st(7) == 'Kunden har fravalgt', 'Booking: linje 1 Booket, linje 7 "Kunden har fravalgt" i samme handling')
check(st(2) == '' and st(3) == 'Kunden har fravalgt' and cat(6) == 'declined', 'Værnene: linje 2 uændret (tilvalgt andetsteds), 3 og 6 uændret')
recs = [r for r in sqlite3.connect(db).execute("SELECT action,prev_status,new_status FROM quote_line_sync WHERE draft='KL-OM1' ORDER BY id")]
check(recs == [('booked', '', 'Booket'), ('declined_booking', 'Afventer kunden', 'Kunden har fravalgt')], f'Registrering med eget handlingsnavn og forrige status ({recs})')
ev = sqlite3.connect(db).execute("SELECT action,new_value,reason,ref FROM activity_log WHERE id>? ORDER BY id", (l1,)).fetchall()
check(('line_status', 'Kunden har fravalgt', 'Fravalgt i tilbuddet', 'KL-OM1 v1') in ev and any(e[0] == 'quote_booked' for e in ev), 'Aktivitetsloggen: fravalget og bookingen i samme handling')
check(rows()[INST(7)]['treatment'] != 'Foreløbigt fravalgt i tilbud KL-OM1 v1' and cat(7) == 'declined', 'Efter booking: Fravalgt (ikke længere foreløbigt)')

print('6) Genåbn bevarer – genvalg ruller ikke bookingens fravalg tilbage:')
quote_sync.reopen(db, qa, 'Anna')
check(st(7) == 'Kunden har fravalgt' and st(1) == 'Booket', 'Genåbn: Booket og Fravalgt bevares')
_, s6 = save('KL-OM1', [line(1), line(2, True), line(3, True), line(6, True), line(7)], qid=qa)
check(st(7) == 'Kunden har fravalgt' and s6['reverted'] == 0 and any(x['line'] == INST(7) for x in s6['conflicts']), 'Genvalg efter Genåbn: status bevares, konflikten vises')
p6 = quote_sync.book(db, qa, 'Bo')['plan']
check(any(b['line'] == INST(7) and 'Fravalgt' in b['reason'] for b in p6['blocked']), 'Ny booking: linjen blokeres ("ret status i Fornyelsesoverblikket først")')
_, _ = save('KL-OM1', [line(1), line(2, True), line(3, True), line(6, True), line(7, True)], qid=qa)

print('7) Annullér booking – bookingens fravalg (beslutning 2):')
pc = cancel(qa)['plan']
check([l['line'] for l in pc['lines']] == [INST(1)] and [l['line'] for l in pc['declined_lines']] == [INST(7)], 'Planen viser den bookede linje og bookingens fravalg hver for sig')
check(pc['decline_actions'] == {'keep': 'Behold Fravalgt', 'reset': 'Tilbage til ikke behandlet'}, 'Valgene for fravalg: Behold Fravalgt / Tilbage til ikke behandlet')
idB, idD = pc['lines'][0]['ident'], pc['declined_lines'][0]['ident']
r7 = cancel(qa, confirm=True, key=pc['key'], lines=[idB, idD], reason='Fejlbooket', action='reset')
check(r7['cancelled'] == 1 and r7['kept'] == 1 and r7['undeclined'] == 0 and st(1) == '' and st(7) == 'Kunden har fravalgt',
      f"Standard: fravalget beholdes – kun bookingen annulleres ({r7['message']})")
pc2 = cancel(qa)['plan']
check(not pc2['lines'] and [l['line'] for l in pc2['declined_lines']] == [INST(7)], 'Bookingens fravalg kan stadig fortrydes bagefter')
try:
    cancel(qa, confirm=True, key=pc2['key'], lines=[idD], reason='Fejlbooket'); check(False, 'Intet valg = intet at annullere')
except ValueError as e:
    check('Intet at annullere' in str(e) and st(7) == 'Kunden har fravalgt', 'Uden aktivt valg beholdes fravalget (afvises med besked, intet ændret)')
setst(7, 'Afventer kunden'); setst(7, 'Kunden har fravalgt')   # manuel ændring – samme tekst igen
pc3 = cancel(qa)['plan']
check(not pc3['declined_lines'] and any(x['line'] == INST(7) and 'ændret siden' in x['reason'] for x in pc3['skipped']),
      'Status ændret manuelt siden (også samme tekst): kan ikke fortrydes her – bevares og vises (_still_ours)')

print('8) "Alle fravalgt" skriver de endelige fravalg og kan fortrydes (beslutning B):')
qd, _ = save('KL-OM4', [line(9, True), line(10, True), line(11, True)])
setst(11, 'Afventer salg')
pd = quote_sync.book(db, qd, 'Bo')['plan']
check(pd['all_declined'] and sorted(pd['to_decline']) == [INST(9), INST(10), INST(11)], 'Planen: alle fravalgt – tre linjer fravælges')
rd = quote_sync.book(db, qd, 'Bo', confirm=True)
check(rd['all_declined'] and rd['declined_now'] == 3 and all(st(n) == 'Kunden har fravalgt' for n in (9, 10, 11)), 'Alle tre linjer får "Kunden har fravalgt"')
qrow = q1('SELECT status,booked_at FROM quotes WHERE id=?', qd)
check(qrow == ('Fravalgt', '') and not any(r[0] for r in [q1("SELECT COUNT(*) FROM quote_line_sync WHERE draft='KL-OM4' AND action='booked'")]),
      'Tilbuddet: Fravalgt, ikke booket, ingen bookingposter (ingen lås, ingen bookingomsætning)')
check(quote_sync.book(db, qd, 'Bo', confirm=True).get('unchanged'), 'Gentaget handling: intet ændret')
with sqlite3.connect(db) as c:
    check(quote_sync.cancellable(c, dict(quote_sync._quote(c, qd))) == 3, '"Annullér booking…" kan bruges på tilbuddet (3 linjer)')
pk = cancel(qd)['plan']
idents = {l['line']: l['ident'] for l in pk['declined_lines']}
r8 = cancel(qd, confirm=True, key=pk['key'], lines=[idents[INST(11)]], reason='Andet', text='Kunden fortrød (opdigtet)', per_line={idents[INST(11)]: {'action': 'reset'}})
check(r8['undeclined'] == 1 and st(11) == '' and st(9) == 'Kunden har fravalgt' and q1('SELECT status FROM quotes WHERE id=?', qd)[0] == 'Fravalgt',
      'Én linje fortrudt (Tilbage til ikke behandlet); de andre beholder Fravalgt; tilbuddet er stadig Fravalgt')
pk = cancel(qd)['plan']
r8b = cancel(qd, confirm=True, key=pk['key'], reason='Fejlbooket', per_line={l['ident']: {'action': 'reset'} for l in pk['declined_lines']})
check(r8b['undeclined'] == 2 and st(9) == '' and st(10) == '' and q1('SELECT status FROM quotes WHERE id=?', qd)[0] == 'Kladde',
      'Alle fortrudt: tilbuddets status rulles tilbage til den forrige (Kladde)')
check(cat(9) == 'in_progress', 'Linjerne er igen foreløbigt fravalgt (tilbuddet er under behandling)')
ev = [r[0] for r in sqlite3.connect(db).execute("SELECT action FROM activity_log WHERE entity_key='renewal:KL-OM4' ORDER BY id")]
check(ev == ['quote_all_declined', 'quote_booking_cancelled', 'quote_booking_cancelled'], f'Aktivitetsloggen ({ev})')

print('9) Fravalg fra gem før v1.37.0 bevares (ingen migration, ingen stiltiende nulstilling):')
qf, _ = save('KL-OM5', [line(12, True), line(13, True), line(14)])
check(legacy_decline.apply(db, qf, 'Bo') == 2, '(testhjælper: fravalg som før v1.37.0)')
before = {n: st(n) for n in NS}
app.init(); renewal.rebuild(db, force=True)   # som en opdatering til v1.37.0: genstart og fuld ombygning
check({n: st(n) for n in NS} == before, 'Opgradering (genstart + ombygning): ingen status ændret')
R = rows()
check(R[INST(12)]['legacy_decline'] == 'KL-OM5 v1' and R[INST(12)]['status_cat_key'] == 'declined', 'Mærket "Fravalgt ved gem (før v1.37.0)" vises; linjen er Fravalgt')
check(not R[INST(14)].get('legacy_decline') and not rows()[INST(7)].get('legacy_decline'), 'Kun gamle fravalg fra gem mærkes (ikke bookingens)')
_, s9 = save('KL-OM5', [line(12, True), line(13, True), line(14)], qid=qf)
check(st(12) == 'Kunden har fravalgt' and s9['already_declined'] == 2 and s9['pending'] == 0, 'Gem igen: de gamle fravalg bevares (allerede Fravalgt)')
p9 = quote_sync.book(db, qf, 'Bo')['plan']
check(p9['already_declined'] == 2 and not p9['to_decline'], 'Booking: gamle fravalg tæller som allerede Fravalgt – intet skrives')
with sqlite3.connect(db) as c:
    check(quote_sync.cancellable(c, dict(quote_sync._quote(c, qf))) == 0, 'Gamle fravalg fra gem er ikke en del af "Annullér booking…"')
_, s9b = save('KL-OM5', [line(12), line(13, True), line(14)], qid=qf)
check(st(12) == '' and s9b['reverted'] == 1 and st(13) == 'Kunden har fravalgt', 'Aktivt genvalg ruller det gamle fravalg tilbage (_still_ours) – de andre bevares')

print('10) Tilvalgt og fravalgt samme overbliks-linje i ét tilbud (instans og serie): tilvalgt vinder:')
qg, _ = save('KL-OM6', [line(15), {'product': 'C9300-48P', 'serial': 'FOCO%04d' % 15, 'instance': '', 'qty': '1', 'major_minor': 'Major', 'net_usd': '100', 'excluded': True}])
pg = quote_sync.book(db, qg, 'Bo')['plan']
check(pg['to_book'] == [INST(15)] and not pg['to_decline'], 'Samme linje både tilvalgt og fravalgt: bookes, fravælges ikke')

print('11) Fejl i loggen ruller hele bookingen tilbage (også fravalgene):')
qh, _ = save('KL-OM7', [line(16), line(17, True)])
orig = activity.log
def boom(c, action, *a, **k):
    if action == 'quote_booked': raise RuntimeError('logfejl (test)')
    return orig(c, action, *a, **k)
activity.log = boom
try:
    quote_sync.book(db, qh, 'Bo', confirm=True); check(False, 'Logfejl skal afbryde')
except RuntimeError:
    check(st(16) == '' and st(17) == '' and q1("SELECT COUNT(*) FROM quote_line_sync WHERE draft='KL-OM7'")[0] == 0, 'Logfejl: hverken Booket eller fravalg er skrevet')
finally:
    activity.log = orig

print('12) Loggen er intakt:')
with sqlite3.connect(db) as c:
    check(activity.verify(c)['ok'], 'Kontrol af kæden')

print('RESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
