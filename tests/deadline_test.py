"""Leverance 4 (#64): intern behandlingsfrist (tre kalendermåneder), forlængelse og notifikationer v1.
Aktivering (én gang), tilbud med kendt/ukendt oprettelsesdato, overgangsperiode for allerede overskredne frister, genstart,
månedsslut, forlængelse (forslag, årsag, senere/fremtidig dato, kontrol af samtidige forsøg), kurvlinjer (flyt, læg i igen,
genåbn, Booket/Fravalgt/bookinglås urørt), ens kategorisering, notifikationer (21/14 dage, ingen dubletter, læs/ulæst/slet,
ingen genskabelse, ansvarlig/"Uden ansvarlig", rettigheder) og rollback ved logfejl.
Uden server. Kun opdigtede data (TESTKUNDE, Anna/ANDA, Bo). Kør fra repo-roden: python tests/deadline_test.py"""
import os, sys, io, json, sqlite3, datetime, threading
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter

ACT = '2026-10-22'   # aktiveringsdag for fristfunktionen i testinstallationen
os.environ['CRM_TEST_TODAY'] = ACT
import app, ccwr_lines, pmc, renewal, activity, baskets, deadlines, locks, users

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/deadline_test.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
def day(d): os.environ['CRM_TEST_TODAY'] = d
T = datetime.date.today()
INST = lambda n: str(770100 + n)
def qline(n): return {'product': 'C9300-48P', 'serial': 'FOCL%04d' % n, 'instance': INST(n), 'qty': '1', 'major_minor': 'Major', 'excluded': False}

# ---- Eksisterende installation før #64: tilbud findes allerede (før fristfunktionen aktiveres)
with sqlite3.connect(db) as c:
    c.execute('CREATE TABLE quotes (id INTEGER PRIMARY KEY, name TEXT, draft TEXT, dg TEXT, fx TEXT, fx_date TEXT, version INTEGER, created TEXT, source TEXT, lines TEXT)')
    for name, draft, ver, created, n in [('TESTKUNDE LAMBDA A/S', 'QA-1', 1, '2026-09-15T10:00:00', 11),   # kendt dato, frist ikke overskredet
                                         ('TESTKUNDE LAMBDA A/S', 'QB-1', 1, '2026-05-10T09:00:00', 12),   # kendt dato, frist overskredet
                                         ('TESTKUNDE LAMBDA A/S', 'QC-1', 1, '', 13),                      # ukendt oprettelsesdato
                                         ('TESTKUNDE LAMBDA A/S', 'QD-1', 1, '2026-07-31T08:00:00', 14),   # månedsslut, to versioner
                                         ('TESTKUNDE LAMBDA A/S', 'QD-1', 2, '2026-10-01T08:00:00', 14)]:
        c.execute('INSERT INTO quotes(name,draft,dg,fx,version,created,lines) VALUES(?,?,?,?,?,?,?)', (name, draft, '20', '6.9', ver, created, json.dumps([qline(n)])))
app.DB = Path(db)
app.init()
with sqlite3.connect(db) as c:
    c.execute("UPDATE quotes SET status='Sendt til kunden'")

HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def svc(n, end):
    return {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '7%07d' % n, 'Status': 'ACTIVE', 'End Date': end.strftime('%d-%b-%Y'),
            'PAK/Serial Number': 'FOCL%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
            'End Customer ID': '772', 'End Customer Name': 'TESTKUNDE LAMBDA A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
END = {n: T + datetime.timedelta(days=60 + n) for n in range(1, 21)}
b_ = io.BytesIO(); wb = xlsxwriter.Workbook(b_, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(sorted(END)): ws.write_row(5 + i, 0, [svc(n, END[n]).get(h, '') for h in HDR])
wb.close()
p_ = ccwr_lines.preview(db, b_.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p_['token'], 'svc.xlsx', '', 'service')
# PMC-arket: 2 Booket (manuel, med årsag i loggen er ikke nødvendig her), 3 Kunden har fravalgt, 15 tilbudsnr. i arket
ST = {2: 'Booket', 3: 'Kunden har fravalgt'}
pmc.save_import(db, 'pmc.xlsx', [{'row_number': n, 'customer': 'TESTKUNDE LAMBDA A/S', 'product': 'C9300-48P', 'serial': 'FOCL%04d' % n, 'instance': INST(n),
                                  'service': 'SNT', 'expiry': END[n].strftime('%d-%m-%Y'), 'owner': 'Bo', 'customer_status': ST.get(n, ''), 'comment': '',
                                  'opportunity': str(100 * n), 'selection': 'Tilvalgt', 'offer': 'PMC-77' if n == 16 else ''} for n in (2, 3, 16)], {}, {})
renewal.rebuild(db, force=True)
# Medarbejdere: programmets opdigtede standardliste (Anna/ANDA, Bo)
with sqlite3.connect(db) as c:
    EMP = {r[1]: r[0] for r in c.execute('SELECT id,display_name FROM employees')}
activity.set_context('Anna', 'testprofil')

def rows():
    return {r['instance']: r for r in renewal.search(db, {'q': 'TESTKUNDE LAMBDA'})['rows']}
def cat(n): return rows()[INST(n)]['status_cat_key']
def build(): return renewal.search(db, {'q': 'TESTKUNDE LAMBDA'})['build']
def move(ns, target, actor='Anna'):
    R = rows()
    return baskets.move(db, {'source': 'overview', 'rids': [R[INST(n)]['rid'] for n in ns], 'build': build(), 'target': target, 'confirm': True}, actor)
def bid(number):
    with sqlite3.connect(db) as c: return c.execute('SELECT id FROM baskets WHERE number=?', (number,)).fetchone()[0]
def qd(draft):
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        r = c.execute('SELECT * FROM quote_deadlines WHERE draft=?', (draft,)).fetchone()
        return dict(r) if r else None
def qid(draft):
    with sqlite3.connect(db) as c: return c.execute('SELECT id FROM quotes WHERE draft=? ORDER BY version DESC LIMIT 1', (draft,)).fetchone()[0]
def mdl(number, n):
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        return [dict(r) for r in c.execute("SELECT l.* FROM basket_lines l JOIN baskets b ON b.id=l.basket_id WHERE b.number=? AND l.instance=? ORDER BY l.id", (number, INST(n)))]
def dump(sql):
    with sqlite3.connect(db) as c: return c.execute(sql).fetchall()
def nlog(**kw):
    w = ' AND '.join(f'{k}=?' for k in kw) or '1'
    with sqlite3.connect(db) as c: return c.execute(f'SELECT COUNT(*) FROM activity_log WHERE {w}', tuple(kw.values())).fetchone()[0]
def err(fn, cls=ValueError):
    try:
        fn(); return None
    except cls as e:
        return e
def notes(profile='Anna'): return deadlines.listing(db, profile)
def keys(lst): return sorted(i['label'] + '|' + i['ref'] + '|' + i['date'] for i in lst)

print('1) Kalendermåneder og månedsslut:')
cases = {('2026-10-22', 3): '2027-01-22', ('2026-11-30', 3): '2027-02-28', ('2027-11-30', 3): '2028-02-29', ('2026-08-31', 3): '2026-11-30',
         ('2026-12-31', 3): '2027-03-31', ('2027-01-22', 3): '2027-04-22', ('2026-07-31', 3): '2026-10-31'}
check(all(deadlines.add_months(a, n) == v for (a, n), v in cases.items()), 'Tre kalendermåneder – findes dagen ikke, bruges månedens sidste dag (også skudår)')
check(not deadlines.expired('2027-01-22', '2027-01-22') and deadlines.expired('2027-01-22', '2027-01-23'), 'Fristen gælder til og med fristdagen')

print('2) Aktivering og eksisterende tilbud (ved opgradering):')
with sqlite3.connect(db) as c: act = deadlines.activated(c)
check(act == ACT, f'Aktiveringsdatoen er gemt én gang ({act})')
a, b, cq, d = qd('QA-1'), qd('QB-1'), qd('QC-1'), qd('QD-1')
check(a['start'] == '2026-09-15' and a['start_source'] == 'oprettet' and a['deadline'] == '2026-12-15' and not a['transition_until'],
      'Kendt oprettelsesdato: fristen regnes fra den (15-09-2026 → 15-12-2026), ingen overgang')
check(b['start'] == '2026-05-10' and b['deadline'] == '2026-08-10' and b['transition_until'] == '2026-11-12' and b['created_known'] == '2026-05-10',
      'Allerede overskredet: oprindelig frist bevaret (10-08-2026) og særskilt overgangsperiode til 12-11-2026 (21 dage fra aktivering)')
check(cq['start'] == ACT and cq['start_source'] == 'aktivering' and cq['created_known'] == '' and cq['deadline'] == '2027-01-22' and not cq['transition_until'],
      'Ukendt oprettelsesdato: start = aktivering (registreret som sådan), oprettelsesdatoen forbliver ukendt, frist 22-01-2027')
check(d['start'] == '2026-07-31' and d['deadline'] == '2026-10-31', 'Flere versioner: første versions oprettelsesdato (31-07-2026 → 31-10-2026)')
with sqlite3.connect(db) as c: inf = deadlines.quote_info(c, 'renewal', 'QC-1')
check('aktivering' in inf['text'] and 'ukendt' in inf['text'], f'Visningen siger entydigt, hvilken dato fristen regnes fra ({inf["text"]})')

deadlines.sync_db(db)   # som ved programstart
n = notes('Bo')
tr = [i for i in n['unowned'] if i['kind'] == 'quote_transition']
check(len(tr) == 1 and tr[0]['ref'].startswith('QB-1') and tr[0]['date'] == '2026-11-12' and '21' not in tr[0]['label'] and 'Overgangsperiode' in tr[0]['label'],
      f'Tydelig besked om overgangsperioden til den fælles "Uden ansvarlig"-liste (tilbuddet har ingen ansvarlig) ({[i["text"] for i in tr]})')
check(not [i for i in n['unowned'] if i['ref'].startswith('QA-1')], 'QA-1 (frist 15-12) har endnu intet varsel')
print('3) Genstart og senere opdatering giver ingen nye tre måneder eller ny overgang:')
snap = dump('SELECT * FROM quote_deadlines ORDER BY kind,draft')
day('2026-11-20'); app.init(); deadlines.ensure_db(db)
check(dump('SELECT * FROM quote_deadlines ORDER BY kind,draft') == snap, 'Fristerne er uændrede efter genstart 4 uger senere')
with sqlite3.connect(db) as c: act2 = deadlines.activated(c)
check(act2 == ACT, 'Aktiveringsdatoen ændres ikke ved genstart')
e = err(lambda: dump("UPDATE quote_deadlines SET start='2026-11-20' WHERE draft='QC-1'") and None, sqlite3.DatabaseError)
check(e is not None and qd('QC-1')['start'] == ACT, 'Databasen afviser at ændre fristens start')
e = err(lambda: dump("UPDATE quote_deadlines SET deadline='2026-01-01' WHERE draft='QA-1'"), sqlite3.DatabaseError)
check(e is not None, 'Databasen afviser at gøre en frist kortere')
e = err(lambda: dump("DELETE FROM quote_deadlines WHERE draft='QA-1'"), sqlite3.DatabaseError)
check(e is not None and qd('QA-1'), 'Frister kan ikke slettes')
# Nyt tilbud efter aktivering: fristen regnes fra oprettelsesdatoen
day('2026-11-30')
with sqlite3.connect(db) as c:
    c.execute("INSERT INTO quotes(kind,name,draft,dg,fx,version,created,lines,owner,status) VALUES('renewal','TESTKUNDE LAMBDA A/S','QN-1','20','6.9',1,'2026-11-30T12:00:00',?,'Bo','Kladde')",
              (json.dumps([qline(17)]),))
    deadlines.ensure_quotes(c)
check(qd('QN-1')['deadline'] == '2027-02-28' and qd('QN-1')['start_source'] == 'oprettet', 'Nyt tilbud oprettet 30-11-2026 → frist 28-02-2027 (månedsslut)')
# Kun aktivitetsloggen kender oprettelsesdatoen
activity.log_db(db, 'quote_created', 'quote', 'renewal:QL-1', ref='QL-1 v1')
with sqlite3.connect(db) as c:
    c.execute("INSERT INTO quotes(kind,name,draft,dg,fx,version,created,lines,status) VALUES('renewal','TESTKUNDE LAMBDA A/S','QL-1','20','6.9',1,'',?,'Kladde')", (json.dumps([qline(18)]),))
    deadlines.ensure_quotes(c)
    logged = deadlines._local_date(c.execute("SELECT ts FROM activity_log WHERE entity_key='renewal:QL-1'").fetchone()[0])   # UTC -> lokal dato
check(qd('QL-1')['start'] == logged and qd('QL-1')['start_source'] == 'oprettet', 'Oprettelsesdato fundet i aktivitetsloggen bruges (dokumenteret historik)')
# Gennemgang af PR #71 (c70dd0a): v1 mangler dato, v2 har en SENERE dato – aktivitetsloggens oprindelige oprettelse vinder
activity.log_db(db, 'quote_created', 'quote', 'renewal:QM-1', ref='QM-1 v1')
LATER = (datetime.date.fromisoformat(logged) + datetime.timedelta(days=30)).isoformat()
with sqlite3.connect(db) as c:
    c.execute("INSERT INTO quotes(kind,name,draft,dg,fx,version,created,lines,status) VALUES('renewal','TESTKUNDE LAMBDA A/S','QM-1','20','6.9',1,'',?,'Kladde')", (json.dumps([qline(18)]),))
    c.execute("INSERT INTO quotes(kind,name,draft,dg,fx,version,created,lines,status) VALUES('renewal','TESTKUNDE LAMBDA A/S','QM-1','20','6.9',2,?,?,'Kladde')",
              (LATER + 'T10:00:00', json.dumps([qline(18)])))
    deadlines.ensure_quotes(c)
check(qd('QM-1')['start'] == logged and qd('QM-1')['created_known'] == logged and qd('QM-1')['deadline'] == deadlines.add_months(logged),
      f"v1 uden dato + v2 med senere dato: den dokumenterede oprindelige oprettelse ({logged}) bruges – ikke v2's dato ({LATER})")
with sqlite3.connect(db) as c:
    check(deadlines._documented_created(c, 'renewal', 'QM-1') == logged, 'Kildevalget samler versioner og aktivitetslog og tager den tidligste dato')
check(deadlines._local_date('2026-10-22T23:30:00Z') == datetime.datetime(2026, 10, 22, 23, 30, tzinfo=datetime.timezone.utc).astimezone().date().isoformat(),
      'Loggens UTC-tidspunkt omregnes til lokal dato (samme tidszone som tilbuddenes oprettelsesdato)')

deadlines.sync_db(db)
with sqlite3.connect(db) as c: ntr = c.execute("SELECT COUNT(*) FROM notifications WHERE kind='quote_transition'").fetchone()[0]
check(ntr == 1, 'Genstart opretter ikke en ny overgangsbesked')
print('4) Tilbud: I gang før/ved/efter fristen og overgangen – Booket og Fravalgt urørt:')
day(ACT)
check([cat(n) for n in (11, 12, 13, 14)] == ['in_progress'] * 4, 'Ved aktivering er alle fire tilbud I gang (QB-1 via overgangsperioden)')
day('2026-10-31'); c14a = cat(14)
day('2026-11-01'); c14b = cat(14)
check(c14a == 'in_progress' and c14b == 'none', 'QD-1: I gang på fristdagen 31-10, ikke længere dagen efter (intet skrevet som status)')
day('2026-11-12'); c12a = cat(12)
day('2026-11-13'); c12b = cat(12)
check(c12a == 'in_progress' and c12b == 'none', 'QB-1: I gang til og med overgangens sidste dag 12-11, ikke 13-11')
check(rows()[INST(12)]['customer_status'] == '' and rows()[INST(12)]['quotes'], 'Linjen og tilbudsreferencen er bevaret; status er tom (ikke skrevet)')

print('5) Forlængelse af tilbud: forslag, årsag, senere og fremtidig dato, log – overgangen ligner ikke en forlængelse:')
with sqlite3.connect(db) as c: inf = deadlines.quote_info(c, 'renewal', 'QB-1')
check(inf['effective'] == '2026-11-12' and inf['proposal'] == '2027-02-12' and inf['in_transition'] and inf['expired'],
      f"Forslag = tre måneder oven i den nuværende frist (12-11-2026 → {inf['proposal']})")
n0 = nlog(action='deadline_extended')
check(isinstance(err(lambda: deadlines.extend_quote(db, {'quote_id': qid('QB-1'), 'deadline': '2027-02-12', 'reason': ' '}, 'Anna')), ValueError), 'Tom årsag afvises')
check(isinstance(err(lambda: deadlines.extend_quote(db, {'quote_id': qid('QB-1'), 'deadline': '2026-11-12', 'reason': 'x'}, 'Anna')), ValueError), 'Ny frist = nuværende afvises (skal være senere)')
day('2027-03-01')
with sqlite3.connect(db) as c: inf2 = deadlines.quote_info(c, 'renewal', 'QB-1')
check(inf2['proposal'] == '', 'Ligger forslaget i fortiden, foreslås intet – brugeren skal vælge en fremtidig dato')
check(isinstance(err(lambda: deadlines.extend_quote(db, {'quote_id': qid('QB-1'), 'deadline': '2027-02-20', 'reason': 'x'}, 'Anna')), ValueError), 'En dato i fortiden afvises')
day('2026-11-13')
e = err(lambda: deadlines.extend_quote(db, {'quote_id': qid('QB-1'), 'deadline': '2027-02-12', 'reason': 'Kunden vender tilbage', 'expected': '2026-08-10'}, 'Anna'), deadlines.Conflict)
check(e is not None and qd('QB-1')['deadline'] == '2026-08-10', 'Forkert forventet frist (ændret i mellemtiden): afvist – intet ændret')
check(nlog(action='deadline_extended') == n0, 'Afviste forsøg skriver ingen hændelse')
res = deadlines.extend_quote(db, {'quote_id': qid('QB-1'), 'deadline': '2027-02-12', 'reason': 'Kunden vender tilbage', 'expected': '2026-11-12'}, 'Anna')
b2 = qd('QB-1')
check(res['ok'] and b2['deadline'] == '2027-02-12' and b2['start'] == '2026-05-10' and b2['transition_until'] == '2026-11-12',
      'Forlænget: ny frist gemt; oprindelig start og overgangsperiode bevaret særskilt')
check(cat(12) == 'in_progress', 'QB-1 tæller igen som I gang efter aktiv forlængelse')
with sqlite3.connect(db) as c: inf3 = deadlines.quote_info(c, 'renewal', 'QB-1')
check('forlænget' in inf3['text'] and 'Oprindelig frist 10-08-2026' in inf3['text'] and 'oprettelsesdatoen 10-05-2026' in inf3['text'] and not inf3['in_transition'],
      f"Visningen skelner forlænget frist fra den oprindelige ({inf3['text']})")
with sqlite3.connect(db) as c:
    ev = c.execute("SELECT entity_type,entity_key,old_value,new_value,reason,actor FROM activity_log WHERE action='deadline_extended' ORDER BY id DESC LIMIT 1").fetchone()
check(ev == ('quote', 'renewal:QB-1', '2026-11-12', '2027-02-12', 'Kunden vender tilbage', 'Anna'),
      f'Aktivitetsloggen: tidligere og ny frist, årsag og person (sat af serveren) ({ev})')
with sqlite3.connect(db) as c: check(activity.verify(c)['ok'], 'Aktivitetsloggens kæde er intakt')

print('6) Øvrige statuskilder og ens kategorisering:')
day(ACT)
A = move([11, 13, 2, 3, 19], {'new': {'name': 'Lambda – frist'}})['target']
check(all(mdl(A, n)[0]['deadline'] == '2027-01-22' and mdl(A, n)[0]['added_at'][:10] == T.isoformat() for n in (11, 13, 2, 3, 19)),
      'Kurvlinjer får frist = lagt-i + tre måneder (gemmes; lagt-i-datoen bevares)')
day('2026-12-16')
check(cat(11) == 'in_progress' and cat(14) == 'none', 'QA-1 er udløbet, men linje 11 er stadig I gang via den åbne kurv (anden kilde)')
check(cat(16) == 'in_progress', 'Tilbudsnr. i PMC-arket giver stadig I gang (uafhængig af tilbudsfristen)')
check(cat(2) == 'booked' and cat(3) == 'declined', 'Booket og Fravalgt er uændrede')
R = rows()
det = baskets.detail(db, bid(A))
dline = {l['instance']: l for l in det['lines']}
check(dline[INST(11)]['status_cat_key'] == R[INST(11)]['status_cat_key'] and dline[INST(2)]['status_cat_key'] == R[INST(2)]['status_cat_key'],
      'Kurvsiden og overblikket kategoriserer ens')

print('7) Kurvfrist: før/ved/efter, mærke på kurvsiden, månedsslut:')
day('2027-01-22')
check(cat(13) == 'in_progress' and cat(19) == 'in_progress', 'På fristdagen 22-01-2027 er linjerne I gang via kurven')
day('2027-01-23')
check(cat(19) == 'none' and cat(13) == 'none', 'Dagen efter fristen tæller kurven ikke længere (linje 13: tilbudsfristen er også udløbet)')
det = baskets.detail(db, bid(A)); dline = {l['instance']: l for l in det['lines']}
check(dline[INST(19)]['deadline_expired'] and 'udløbet' in dline[INST(19)].get('expired_note', '') and det['counts']['expired'] >= 2,
      'Kurvsiden viser mærket "Behandlingsfristen er udløbet" – linjen og historikken bliver i kurven')
check(det['deadline']['current'] == '2027-01-22' and det['deadline']['proposal'] == '2027-04-22' and det['deadline']['open_lines'] == 3,
      f"Kurvens frist = tidligste blandt uafsluttede linjer; forslag 22-04-2027 ({det['deadline']})")
lst = {b['number']: b for b in baskets.listing(db, {'state': 'all'})['baskets']}
check(lst[A]['deadline'] == '2027-01-22' and lst[A]['counts']['expired'] == 3, 'Kurvelisten viser næste frist og antal udløbne')
day('2026-11-30')
M = move([20], {'new': {'name': 'Lambda – månedsslut'}})['target']
check(mdl(M, 20)[0]['deadline'] == '2027-02-28', 'Lagt i 30-11-2026 → frist 28-02-2027')

print('8) Flyt og "læg i igen" giver ingen ny frist; genåbning forlænger ikke:')
day('2027-01-23')
B = move([17], {'new': {'name': 'Lambda – mål'}})['target']   # frisk kurv, frisk frist
mv = baskets.move(db, {'source': 'basket', 'basket_id': bid(A), 'member_ids': [mdl(A, 19)[0]['id']], 'target': {'basket_id': bid(B)}, 'confirm': True}, 'Anna')
check(mdl(B, 19)[-1]['deadline'] == '2027-01-22' and cat(19) == 'none', 'Flyttet linje beholder sin (udløbne) frist – en flytning forlænger ikke')
baskets.remove(db, {'basket_id': bid(B), 'member_ids': [mdl(B, 17)[0]['id']], 'confirm': True}, 'Anna')
day('2027-03-15')
move([17], {'basket_id': bid(B)})
check(mdl(B, 17)[-1]['deadline'] == '2027-04-23' and len(mdl(B, 17)) == 2, 'Lagt i samme kurv igen: den tidligere tilknytnings frist bruges (ikke ny tre måneder)')

print('8b) Ejerens beslutning 23-10-2026 (TODO 47): samme linje i samme fornyelse beholder sin frist – også i andre kurve:')
day('2027-02-01')
C = move([18], {'new': {'name': 'Lambda – C'}})['target']
check(mdl(C, 18)[0]['deadline'] == '2027-05-01', 'Linje 18 lagt i C 01-02-2027 → frist 01-05-2027')
day('2027-03-01')
D = move([18], {'new': {'name': 'Lambda – D'}})['target']   # tilføjet til en ANDEN kurv – ikke fjernet fra C
check(mdl(D, 18)[0]['deadline'] == '2027-05-01' and len(mdl(C, 18)) == 1 and not mdl(C, 18)[0]['removed_at'],
      'Flere kurve: tilføjet til D (uden at fjerne fra C) – samme frist 01-05-2027, ikke tre nye måneder')
baskets.remove(db, {'basket_id': bid(C), 'member_ids': [mdl(C, 18)[0]['id']], 'confirm': True}, 'Anna')
baskets.remove(db, {'basket_id': bid(D), 'member_ids': [mdl(D, 18)[0]['id']], 'confirm': True}, 'Anna')
day('2027-06-10')
E = move([18], {'new': {'name': 'Lambda – E'}})['target']   # fjernet overalt og genplaceret i en ny kurv efter udløb
check(mdl(E, 18)[0]['deadline'] == '2027-05-01' and cat(18) != 'in_progress',
      'Fjern og genplacér efter udløb (ny kurv): fristen er stadig 01-05-2027 og udløbet – linjen tæller ikke som I gang via kurven')
move([18], {'basket_id': bid(C)})
check(mdl(C, 18)[-1]['deadline'] == '2027-05-01', 'Genplaceret i den oprindelige kurv: samme (udløbne) frist')
F = baskets.move(db, {'source': 'basket', 'basket_id': bid(E), 'member_ids': [mdl(E, 18)[0]['id']], 'target': {'new': {'name': 'Lambda – F'}}, 'confirm': True}, 'Anna')['target']
check(mdl(F, 18)[0]['deadline'] == '2027-05-01' and cat(18) != 'in_progress', 'Flytning til en ny kurv efter udløb: samme udløbne frist')
n5 = nlog(action='deadline_extended')
baskets.extend(db, {'basket_id': bid(F), 'deadline': '2027-08-01', 'reason': 'Kunden har bedt om mere tid (opdigtet)'}, 'Anna')
check(cat(18) == 'in_progress' and nlog(action='deadline_extended') == n5 + 1, 'Kun aktiv Forlæng (årsag + aktivitetslog) giver linjen I gang igen')
G = move([18], {'new': {'name': 'Lambda – G'}})['target']
check(mdl(G, 18)[0]['deadline'] == '2027-08-01', 'En aktiv forlængelse følger linjen til en anden kurv (ingen ny frist, ingen forkortelse)')
check(rows()[INST(18)]['end_iso'] == END[18].isoformat(), 'Ciscos udløbsdato for linjen er uændret af den interne frist')
day('2027-01-23')
pl = baskets.close(db, {'basket_id': bid(A), 'action': 'close'}, 'Anna')['plan']
baskets.close(db, {'basket_id': bid(A), 'action': 'close', 'confirm': True, 'reason': 'Færdig', 'key': pl['key'], 'ack_unfinished': True}, 'Anna')
e = err(lambda: baskets.extend(db, {'basket_id': bid(A), 'deadline': '2027-04-22', 'reason': 'x'}, 'Anna'), baskets.Conflict)
check(e is not None, 'En afsluttet kurv kan ikke forlænges (genåbn først)')
baskets.reopen(db, {'basket_id': bid(A), 'reason': 'Kunden svarede alligevel'}, 'Anna')
check(cat(11) == 'none' and mdl(A, 11)[0]['deadline'] == '2027-01-22', 'Genåbnet kurv: fristen er stadig udløbet (genåbning forlænger ikke)')

print('8c) Gennemgang af PR #71 (f3d1168): flytning til en kurv, hvor linjen allerede ligger, bevarer en aktiv forlængelse:')
day('2026-10-22')
H = move([15], {'new': {'name': 'Lambda – H'}})['target']
I = move([15], {'new': {'name': 'Lambda – I'}})['target']
K = move([15], {'new': {'name': 'Lambda – K'}})['target']
check(mdl(H, 15)[0]['deadline'] == mdl(I, 15)[0]['deadline'] == mdl(K, 15)[0]['deadline'] == '2027-01-22', 'Linje 15 ligger i H, I og K med samme frist 22-01-2027')
day('2027-01-23')
check(cat(15) != 'in_progress', 'Dagen efter fristen tæller linjen ikke som I gang')
baskets.extend(db, {'basket_id': bid(H), 'deadline': '2027-04-22', 'reason': 'Kunden afventer budget (opdigtet)'}, 'Anna')
check(cat(15) == 'in_progress' and mdl(I, 15)[0]['deadline'] == '2027-01-22', 'H er forlænget aktivt til 22-04-2027 – linjen er I gang (I er uændret)')
mvd = lambda src, tgt: {'source': 'basket', 'basket_id': bid(src), 'member_ids': [[m for m in mdl(src, 15) if not m['removed_at']][0]['id']], 'target': {'basket_id': bid(tgt)}}
p8 = baskets.move(db, mvd(H, I), 'Anna')['plan']
check(p8['already'] == 1 and p8.get('deadline_carry') == 1 and p8['carry'][0]['new'] == '2027-04-22' and p8['carry'][0]['old'] == '2027-01-22' and mdl(I, 15)[0]['deadline'] == '2027-01-22',
      f"Planen viser fristoverførslen 22-01-2027 → 22-04-2027 (intet gemt endnu) ({p8.get('carry')})")
n6 = nlog(action='deadline_carried')
r8 = baskets.move(db, dict(mvd(H, I), confirm=True), 'Anna')
iact = [m for m in mdl(I, 15) if not m['removed_at']]
check(r8['already'] == 1 and r8['added_now'] == 0 and r8['removed_now'] == 1 and r8['deadline_carried_now'] == 1 and len(iact) == 1 and iact[0]['deadline'] == '2027-04-22',
      'Flyttet H → I (hvor linjen lå): I overtager den forlængede frist – ingen dublet, ingen ny tremånedersfrist')
check(cat(15) == 'in_progress' and mdl(H, 15)[0]['removed_at'], 'Linjen er stadig I gang; H-tilknytningen er fjernet')
with sqlite3.connect(db) as c:
    ev = c.execute("SELECT entity_type,entity_key,old_value,new_value,reason FROM activity_log WHERE action='deadline_carried' ORDER BY id DESC LIMIT 1").fetchone()
check(nlog(action='deadline_carried') == n6 + 1 and ev[:4] == ('basket', I, '2027-01-22', '2027-04-22') and 'Overført fra ' + H in ev[4],
      f'Overførslen står i aktivitetsloggen som del af flytningen ({ev})')
n7, snap7 = nlog(), dump('SELECT id,deadline,removed_at FROM basket_lines ORDER BY id')
r9 = baskets.move(db, {'source': 'overview', 'rids': [rows()[INST(15)]['rid']], 'build': build(), 'target': {'basket_id': bid(I)}, 'confirm': True}, 'Anna')
check(r9['already'] == 1 and r9['deadline_carried_now'] == 0 and nlog() == n7 and dump('SELECT id,deadline,removed_at FROM basket_lines ORDER BY id') == snap7,
      'Gentaget kald: ingen ændring og ingen ny hændelse')
e9 = err(lambda: baskets.move(db, {'source': 'basket', 'basket_id': bid(H), 'member_ids': [mdl(H, 15)[0]['id']], 'target': {'basket_id': bid(I)}, 'confirm': True}, 'Anna'))
check(e9 is not None and nlog() == n7, 'Samme flytning igen (H-tilknytningen er væk): afvist – intet ændret')
baskets.extend(db, {'basket_id': bid(I), 'deadline': '2027-07-22', 'reason': 'Ny runde (opdigtet)'}, 'Anna')
orig_log = activity.log
def boom2(c, action, *a, **k):
    if action == 'deadline_carried': raise RuntimeError('logfejl (test)')
    return orig_log(c, action, *a, **k)
snap8, n8 = dump('SELECT id,deadline,removed_at FROM basket_lines ORDER BY id'), nlog()
activity.log = boom2
e10 = err(lambda: baskets.move(db, dict(mvd(I, K), confirm=True), 'Anna'), RuntimeError)
activity.log = orig_log
check(e10 is not None and dump('SELECT id,deadline,removed_at FROM basket_lines ORDER BY id') == snap8 and nlog() == n8,
      'Logfejl under overførslen: alt rulles tilbage (I ikke fjernet, K-fristen uændret, ingen hændelser)')
r10 = baskets.move(db, dict(mvd(I, K), confirm=True), 'Anna')
check(r10['deadline_carried_now'] == 1 and [m for m in mdl(K, 15) if not m['removed_at']][0]['deadline'] == '2027-07-22', 'Uden logfejl: K overtager 22-07-2027')

print('9) Forlængelse af kurv: kun uafsluttede, aktuelle linjer; Booket, Fravalgt og bookinglås urørt:')
with sqlite3.connect(db) as c:
    c.row_factory = sqlite3.Row
    rr = dict(c.execute('SELECT * FROM renewal_rows WHERE instance=?', (INST(2),)).fetchone())
    lk0 = locks.lock_for(c, rr)
d0 = {n: mdl(A, n)[0]['deadline'] for n in (2, 3, 11, 13)}
check(isinstance(err(lambda: baskets.extend(db, {'basket_id': bid(A), 'deadline': '2027-04-22', 'reason': ''}, 'Anna')), ValueError), 'Tom årsag afvises')
check(isinstance(err(lambda: baskets.extend(db, {'basket_id': bid(A), 'deadline': '2027-01-20', 'reason': 'x'}, 'Anna')), ValueError), 'Tidligere dato afvises')
e = err(lambda: baskets.extend(db, {'basket_id': bid(A), 'deadline': '2027-04-22', 'reason': 'x', 'expected': '2027-01-01'}, 'Anna'), baskets.Conflict)
check(e is not None, 'Forkert forventet frist: afvist')
n1 = nlog(action='deadline_extended')
res = baskets.extend(db, {'basket_id': bid(A), 'deadline': '2027-04-22', 'reason': 'Venter på budget', 'expected': '2027-01-22'}, 'Anna')
check(res['changed'] == 2 and res['lines'] == 2, f"Kun de uafsluttede linjer (11, 13) forlænges ({res})")
check(mdl(A, 11)[0]['deadline'] == '2027-04-22' and mdl(A, 13)[0]['deadline'] == '2027-04-22' and mdl(A, 2)[0]['deadline'] == d0[2] and mdl(A, 3)[0]['deadline'] == d0[3],
      'Booket (2) og Fravalgt (3) beholder deres frist')
check(mdl(A, 11)[0]['added_at'] == mdl(A, 11)[0]['added_at'] and cat(11) == 'in_progress' and cat(2) == 'booked' and cat(3) == 'declined', 'Linje 11 er I gang igen; Booket/Fravalgt uændret')
with sqlite3.connect(db) as c:
    c.row_factory = sqlite3.Row
    rr = dict(c.execute('SELECT * FROM renewal_rows WHERE instance=?', (INST(2),)).fetchone())
    lk1 = locks.lock_for(c, rr)
check(lk0 == lk1, 'Bookinglåsen er uændret')
with sqlite3.connect(db) as c:
    ev = c.execute("SELECT entity_type,old_value,new_value,reason FROM activity_log WHERE action='deadline_extended' ORDER BY id DESC LIMIT 1").fetchone()
check(nlog(action='deadline_extended') == n1 + 1 and ev == ('basket', '2027-01-22', '2027-04-22', 'Venter på budget'), f'Én hændelse på kurven i aktivitetsloggen ({ev})')
e = err(lambda: dump(f"UPDATE basket_lines SET deadline='2027-01-01' WHERE instance='{INST(11)}'"), sqlite3.DatabaseError)
check(e is not None, 'Databasen afviser at gøre en kurvfrist kortere')

print('10) Samtidige forlængelser – kun én lykkes:')
day('2027-03-01')
out = []
def go():
    try: out.append(baskets.extend(db, {'basket_id': bid(A), 'deadline': '2027-07-22', 'reason': 'Samtidig', 'expected': '2027-04-22'}, 'Anna')['ok'])
    except baskets.Conflict: out.append('konflikt')
    except ValueError as ex: out.append('fejl:' + str(ex))
th = [threading.Thread(target=go) for _ in range(2)]
[t.start() for t in th]; [t.join() for t in th]
check(sorted(map(str, out)) == ['True', 'konflikt'] or sorted(map(str, out)) == ['True', 'fejl:Den nye frist skal ligge efter den nuværende frist (22-07-2027)'],
      f'To samtidige forsøg: ét gennemført, ét afvist ({out})')

print('11) Rollback ved fejl i aktivitetsloggen:')
orig = activity.log
def boom(*a, **k): raise RuntimeError('logfejl (test)')
activity.log = boom
before = dump('SELECT id,deadline FROM basket_lines ORDER BY id'), dump('SELECT * FROM quote_deadlines ORDER BY draft')
e1 = err(lambda: baskets.extend(db, {'basket_id': bid(A), 'deadline': '2027-12-01', 'reason': 'x'}, 'Anna'), RuntimeError)
e2 = err(lambda: deadlines.extend_quote(db, {'quote_id': qid('QB-1'), 'deadline': '2027-12-01', 'reason': 'x'}, 'Anna'), RuntimeError)
activity.log = orig
check(e1 and e2 and (dump('SELECT id,deadline FROM basket_lines ORDER BY id'), dump('SELECT * FROM quote_deadlines ORDER BY draft')) == before,
      'Logfejl: hverken kurvens eller tilbuddets frist er ændret (alt eller intet)')

print('12) Notifikationer: 21/14 dage, ansvarlig/"Uden ansvarlig", ingen dubletter:')
# Nyt tilbud med prisbeskyttelse og ansvarlig Anna (oprettet 2027-03-01 → frist 2027-06-01), prisbeskyttelse 2027-03-20
with sqlite3.connect(db) as c:
    c.execute("INSERT INTO quotes(kind,name,draft,dg,fx,version,created,lines,owner,status,price_protection) VALUES('renewal','TESTKUNDE LAMBDA A/S','QP-1','20','6.9',1,'2027-03-01T09:00:00',?,'ANDA','Sendt til kunden','2027-03-20')",
              (json.dumps([qline(5)]),))
    deadlines.ensure_quotes(c)
day('2027-03-05')
n = notes()
check(not [i for i in n['mine'] if i['ref'].startswith('QP-1')], 'Prisbeskyttelse 20-03: intet varsel 15 dage før')
day('2027-03-06')
n = notes()
pp = [i for i in n['mine'] if i['kind'] == 'price_protection' and i['ref'].startswith('QP-1')]
check(len(pp) == 1 and pp[0]['date'] == '2027-03-20' and 'TESTKUNDE' in pp[0]['customer'] and pp[0]['obj_type'] == 'quote' and pp[0]['obj_id'] == qid('QP-1'),
      'Varsel 14 dage før prisbeskyttelsen – til tilbuddets ansvarlige (initialer ANDA), med kunde, reference og link')
n2 = notes(); n3 = notes()
check(keys(n2['mine'] + n2['unowned']) == keys(n3['mine'] + n3['unowned']) and len(dump("SELECT key FROM notifications")) == len(set(dump("SELECT key FROM notifications"))),
      'Gentagen visning giver ingen dubletter')
deadlines.extend_quote(db, {'quote_id': qid('QP-1'), 'deadline': '2027-09-01', 'reason': 'Lang beslutning'}, 'Anna')
pp2 = [i for i in notes()['mine'] if i['kind'] == 'price_protection' and i['ref'].startswith('QP-1')]
check(len(pp2) == 1 and pp2[0]['date'] == '2027-03-20', 'Intern forlængelse udsætter ikke prisbeskyttelsesvarslet')
with sqlite3.connect(db) as c: ppv = c.execute("SELECT price_protection FROM quotes WHERE draft='QP-1'").fetchone()[0]
check(ppv == '2027-03-20', 'Prisbeskyttelsen på tilbuddet er uændret')
# Kurv: ansvarlig = Anna (opretteren); fristen er nu 22-07-2027 for to linjer i A (afsnit 10) → varsel fra 01-07-2027
day('2027-06-30')
check(not [i for i in notes()['mine'] if i['ref'] == A], 'Kurvfrist 22-07: intet varsel 22 dage før')
day('2027-07-01')
ba = [i for i in notes()['mine'] if i['ref'] == A]
check(len(ba) == 1 and ba[0]['date'] == '2027-07-22' and '2 linjer' in ba[0]['text'] and ba[0]['obj_type'] == 'basket' and ba[0]['obj_id'] == bid(A),
      'Varsel 21 dage før kurvens frist: én samlet besked for kurven (ikke én pr. linje)')
bo = notes('Bo')
check(not [i for i in bo['mine'] + bo['unowned'] if i['ref'] == A], 'Bo (ikke ansvarlig) ser ikke Annas kurvvarsel')
un = [i for i in bo['unowned'] if i['ref'].startswith('QC-1')]
check(un and all(i['unowned'] for i in un), '"Uden ansvarlig": tilbud uden ansvarlig vises i den fælles liste for alle')

print('13) Læs, ulæst og slet – tæller, ingen genskabelse, intet andet ændres:')
state0 = dump('SELECT * FROM quote_deadlines ORDER BY draft'), dump('SELECT id,deadline,removed_at FROM basket_lines ORDER BY id'), dump('SELECT id,state FROM baskets'), nlog()
n = notes(); u0 = n['unread']
x = ba[0]['id']
n = deadlines.mark(db, {'id': x, 'action': 'read'}, 'Anna')
check(n['unread'] == u0 - 1 and [i for i in n['mine'] if i['id'] == x][0]['read'], 'Læs: ulæst-tallet falder med 1')
n = deadlines.mark(db, {'id': x, 'action': 'unread'}, 'Anna')
check(n['unread'] == u0, 'Markér ulæst: tallet stiger igen')
n = deadlines.mark(db, {'id': x, 'action': 'delete'}, 'Anna')
check(n['unread'] == u0 - 1 and not [i for i in n['mine'] if i['id'] == x], 'Slet: beskeden forsvinder, og en ulæst besked tæller ikke længere')
n = notes(); app.init(); deadlines.sync_db(db); n = notes()
check(not [i for i in n['mine'] if i['ref'] == A], 'Genindlæsning og genstart genskaber ikke den slettede besked')
check((dump('SELECT * FROM quote_deadlines ORDER BY draft'), dump('SELECT id,deadline,removed_at FROM basket_lines ORDER BY id'), dump('SELECT id,state FROM baskets'), nlog()) == state0,
      'Læs/ulæst/slet ændrer hverken frister, kurve, tilknytninger eller aktivitetsloggen')
e = err(lambda: deadlines.mark(db, {'id': pp2[0]['id'], 'action': 'read'}, 'Bo'))
check(e is not None, 'Bo kan ikke markere Annas besked')

print('14) Ny frist gør det gamle varsel forældet; afsluttede/bookede objekter giver ingen behandlingsvarsler:')
day('2027-02-10')
qn = [i for i in notes('Bo')['mine'] if i['ref'].startswith('QN-1')]
check(len(qn) == 1 and qn[0]['date'] == '2027-02-28', 'QN-1: varsel 21 dage før 28-02 til tilbuddets ansvarlige (Bo)')
day('2027-02-12')
deadlines.extend_quote(db, {'quote_id': qid('QN-1'), 'deadline': '2027-05-28', 'reason': 'Ny runde'}, 'Bo')
qn2 = [i for i in notes('Bo')['mine'] if i['ref'].startswith('QN-1')]
check(not qn2, 'Efter forlængelse er det gamle varsel forældet (og det nye kommer først 21 dage før 28-05)')
day('2027-05-08')
qn3 = [i for i in notes('Bo')['mine'] if i['ref'].startswith('QN-1')]
check(len(qn3) == 1 and qn3[0]['date'] == '2027-05-28', 'Varsel for den nye frist 21 dage før')
with sqlite3.connect(db) as c: c.execute("UPDATE quotes SET booked_at='2027-05-09T10:00:00' WHERE draft='QN-1'")
check(not [i for i in notes('Bo')['mine'] if i['ref'].startswith('QN-1')], 'Booket tilbud: ingen behandlingsvarsler')
check(isinstance(err(lambda: deadlines.extend_quote(db, {'quote_id': qid('QN-1'), 'deadline': '2027-12-01', 'reason': 'x'}, 'Bo')), ValueError), 'Et booket tilbud kan ikke forlænges')
day('2027-04-10')
pl = baskets.close(db, {'basket_id': bid(B), 'action': 'cancel'}, 'Anna')['plan']
bb = [i for i in notes()['mine'] if i['ref'] == B]
baskets.close(db, {'basket_id': bid(B), 'action': 'cancel', 'confirm': True, 'key': pl['key'], 'ack_unfinished': True}, 'Anna')
check(not [i for i in notes()['mine'] if i['ref'] == B], 'Annulleret kurv: ingen aktive behandlingsvarsler')
# Overgangsvarsel: QB-1 fik et varsel ved aktivering; efter forlængelsen er det forældet
with sqlite3.connect(db) as c:
    tr = c.execute("SELECT obsolete_at,due FROM notifications WHERE kind='quote_transition' AND obj_key='renewal:QB-1'").fetchall()
check(len(tr) == 1 and all(t[0] for t in tr), 'Overgangsvarslet for QB-1 er forældet efter aktiv forlængelse (oprettes én gang)')

print('15) Rettigheder: beskeder vises kun for funktioner, profilen må se:')
with sqlite3.connect(db) as c:
    users.set_access(c, '', EMP['Anna'], ['renewal'], True)
    users.set_access(c, 'Anna', EMP['Bo'], ['renewal'], False, {'home': 'view', 'quotes_renewal': 'view'})
day('2027-05-08')
bo = notes('Bo')
check(all(i['obj_type'] == 'quote' for i in bo['mine'] + bo['unowned']), 'Bo uden adgang til Fornyelsesoverblikket ser ingen kurvbeskeder')
nb = notes('')
check(nb['mine'] == [], 'Uden profil: ingen personlige beskeder')

print()
print('ALLE OK' if not fails else f'{len(fails)} FEJL: ' + '; '.join(fails))
sys.exit(1 if fails else 0)
