"""#185 (v1.44.0): QS-feltet "Debitor Nummer" gemmes som særskilt QS-kildefelt pr. linje.
Kontrollerer: mapping (Debitor Navn uændret, ikke krævet, ikke match), ny fil med nummer, gammel fil uden nummer,
genimport uden dubletter/ændringer, tom celle bevarer gemt nummer, ændring logges i qs_field_log, flyttet kolonne,
ukendte kolonner ignoreres stadig, migration af en database fra før feltet og en forhåndsvisning fra før feltet.
Uden server. Kun opdigtede data (TESTKUNDE …). Kør fra repo-roden: python tests/qs_185_test.py"""
import os, sys, io, json, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, qs

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/qs_185_test.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
INST = lambda n: str(885100 + n)
SER = lambda n: 'FOCD%04d' % n
END = {n: T + datetime.timedelta(days=60 + n) for n in range(1, 5)}

HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def ccwr():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, n in enumerate(sorted(END)):
        row = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '8%07d' % n, 'Status': 'ACTIVE',
               'End Date': END[n].strftime('%d-%b-%Y'), 'PAK/Serial Number': SER(n), 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300',
               'Service Level/Offer Type': 'SNT', 'End Customer ID': '882', 'End Customer Name': 'TESTKUNDE SIGMA A/S', 'Item Type': 'CHASSIS',
               'Major/Minor': 'Major', 'Quantity': '1'}
        ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
ccwr()
renewal.rebuild(db, force=True)

NEW_HEADERS = list(qs.HEADERS.values())                      # ny QS-fil: med Debitor Nummer
OLD_HEADERS = [h for h in NEW_HEADERS if h != 'Debitor Nummer']  # gammel QS-fil: uden kolonnen
def xdate(d): return (d - datetime.date(1899, 12, 30)).days
def qrow(n, debno=None, inst=None, owner='Anna'):
    d = {h: '' for h in NEW_HEADERS}
    d.update({'TableName': 'Service', '[D Item Name]': 'C9300-48P', 'D Service Level': 'SNT', 'Debitor Navn': 'TESTKUNDE SIGMA A/S',
              'Look-Up Customer Name': 'TESTKUNDE SIGMA A/S', 'Quantity': 1, 'InstansId': inst or INST(n), 'SerieNummer': 'FOCDNEW%d' % n if inst else SER(n),
              '[D Item End Date]': xdate(END.get(n, T + datetime.timedelta(days=90))), 'Service Ansvarlig': owner, 'KAM': 'Carl',
              'Servicetilstand': 'Tilvalgt'})
    if debno is not None:
        d['Debitor Nummer'] = debno
    return d
def qs_file(rows, headers):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Sheet1')
    ws.write_row(0, 0, headers)
    for i, r in enumerate(rows):
        for j, h in enumerate(headers):
            v = r.get(h, '')
            if isinstance(v, (int, float)): ws.write_number(1 + i, j, v)
            else: ws.write_string(1 + i, j, str(v))
    wb.close()
    return b.getvalue()
def imp(blob, name='qs.xlsx'):
    p = qs.preview(db, blob, name, 'Anna')
    r = qs.confirm(db, p['token'], 'Anna')
    return p, r
def lines():
    with sqlite3.connect(db) as c:
        return {i: (d, st) for i, d, st in c.execute('SELECT instance,debitor_no,match_state FROM qs_lines')}
def ncount(sql, *a):
    with sqlite3.connect(db) as c: return c.execute(sql, a).fetchone()[0]

print('1) Mapping:')
check(qs.HEADERS.get('debitor_no') == 'Debitor Nummer', '"Debitor Nummer" er mappet til det særskilte QS-felt debitor_no')
check(qs.HEADERS.get('debitor_name') == 'Debitor Navn', '"Debitor Navn" er stadig mappet til debitor_name')
check(qs.REQUIRED == ('selection', 'product', 'serial', 'instance', 'd_item_end', 'owner', 'kam', 'offer'),
      'De krævede QS-overskrifter (kendetegn) er uændrede – Debitor Nummer kræves ikke')
check('debitor_no' not in qs.EFFECT_FIELDS, 'Debitor Nummer giver ingen virkning på Cisco-linjer (kun kildefelt)')
check(len(set(qs.HEADERS.values())) == len(qs.HEADERS), 'Ingen overskrift er mappet til to felter')

print('2) Gammel QS-fil uden Debitor Nummer:')
OLD = qs_file([qrow(1), qrow(2), qrow(3, inst='999999911')], OLD_HEADERS)
check(qs.detect(OLD) == {'kind': 'qs', 'sheet': 'Sheet1'}, 'Gammel fil genkendes stadig som QS')
p, r = imp(OLD, 'gammel.xlsx')
check('Debitor Nummer' in p['missing_columns'] and not p['extra_columns'], 'Forhåndsvisning: "Debitor Nummer" står som manglende kolonne, ingen ukendte')
L = lines()
check(len(L) == 3 and all(v[0] == '' for v in L.values()), 'Linjerne er gemt uden debitornummer (tomt felt)')
check(L[INST(1)][1] == 'matched' and L['999999911'][1] == 'unmatched', 'Match som før: kendt instans = sikkert matchet, ukendt = Kun i QS')

print('3) Ny QS-fil med Debitor Nummer:')
NEW = qs_file([qrow(1, '10045'), qrow(2, '0020077'), qrow(3, '10045', inst='999999911'), qrow(4, '30001')], NEW_HEADERS)
check(qs.detect(NEW) == {'kind': 'qs', 'sheet': 'Sheet1'}, 'Ny fil genkendes som QS')
recs, meta = qs.parse(NEW)
check('Debitor Nummer' not in meta['extra_columns'] and 'Debitor Nummer' not in meta['missing_columns'],
      'Forhåndsvisning: "Debitor Nummer" er en kendt kolonne (hverken ukendt eller manglende)')
log0 = ncount("SELECT COUNT(*) FROM qs_field_log WHERE field='debitor_no'")
p, r = imp(NEW, 'ny.xlsx')
L = lines()
check(L[INST(1)][0] == '10045' and L[INST(2)][0] == '0020077' and L['999999911'][0] == '10045' and L[INST(4)][0] == '30001',
      'Debitornummeret er gemt pr. linje som i filen (også foranstillede nuller)')
check(p['counts']['new'] == 1 and p['counts']['changed'] == 3, 'Eksisterende linjer opdateres (3 ændret), kun den nye linje oprettes (1 ny)')
check(ncount("SELECT COUNT(*) FROM qs_field_log WHERE field='debitor_no'") - log0 == 3, 'Tilføjelsen af nummeret er logget i qs_field_log (3 linjer)')
check(L['999999911'][1] == 'unmatched', 'Samme debitornummer som en matchet linje giver IKKE match (Kun i QS – ikke afstemt)')
check(L[INST(1)][1] == 'matched' and L[INST(4)][1] == 'matched', 'Matchningen er uændret (instans + periode)')
with sqlite3.connect(db) as c:
    owners = dict(c.execute("SELECT instance,owner FROM renewal_rows WHERE src='cisco'").fetchall())
check(owners.get(INST(1)) == 'Anna', 'QS-ansvarlig virker som før på sikkert matchede linjer')

print('4) Genimport af samme fil:')
n0, l0 = ncount('SELECT COUNT(*) FROM qs_lines'), ncount('SELECT COUNT(*) FROM qs_field_log')
p, r = imp(NEW, 'ny.xlsx')
check(p['counts']['unchanged'] == 4 and p['counts']['new'] == 0 and p['counts']['changed'] == 0, 'Genimport: alle 4 linjer uændrede')
check(ncount('SELECT COUNT(*) FROM qs_lines') == n0 and ncount('SELECT COUNT(*) FROM qs_field_log') == l0, 'Ingen dubletter og ingen nye feltændringer')

print('5) Tom værdi og gammel fil bevarer det gemte nummer:')
p, r = imp(qs_file([qrow(1, ''), qrow(2, '0020077')], NEW_HEADERS), 'tom.xlsx')
p, r = imp(qs_file([qrow(4)], OLD_HEADERS), 'gammel2.xlsx')
L = lines()
check(L[INST(1)][0] == '10045', 'Tom celle i Debitor Nummer sletter ikke det gemte nummer')
check(L[INST(4)][0] == '30001', 'En gammel fil uden kolonnen sletter ikke det gemte nummer')

print('6) Ændret nummer logges:')
l0 = ncount("SELECT COUNT(*) FROM qs_field_log WHERE field='debitor_no'")
p, r = imp(qs_file([qrow(1, '10046')], NEW_HEADERS), 'aendret.xlsx')
with sqlite3.connect(db) as c:
    last = c.execute("SELECT old,new FROM qs_field_log WHERE field='debitor_no' ORDER BY id DESC LIMIT 1").fetchone()
check(lines()[INST(1)][0] == '10046' and last == ('10045', '10046'), 'Nyt nummer gemt; ændringen 10045 → 10046 står i qs_field_log')
check(ncount("SELECT COUNT(*) FROM qs_field_log WHERE field='debitor_no'") - l0 == 1, 'Præcis én ny logpost')

print('7) Flyttet kolonne og ukendt kolonne:')
moved = ['Debitor Nummer', 'Ukendt Kolonne'] + [h for h in NEW_HEADERS if h != 'Debitor Nummer']
r2 = qrow(2, '0020078'); r2['Ukendt Kolonne'] = 'SKAL-IKKE-GEMMES'
recs, meta = qs.parse(qs_file([r2], moved))
check(meta['extra_columns'] == ['Ukendt Kolonne'], 'Ukendt kolonne vises stadig som "Ukendte kolonner bliver ikke læst"')
check(recs[0]['debitor_no'] == '0020078' and recs[0]['instance'] == INST(2) and recs[0]['owner'] == 'Anna',
      'Debitor Nummer som første kolonne: værdierne havner i de rigtige felter (overskrift, ikke placering)')
check('SKAL-IKKE-GEMMES' not in json.dumps(recs), 'Værdien fra den ukendte kolonne indgår ikke i linjen')
p, r = imp(qs_file([r2], moved), 'flyttet.xlsx')
with sqlite3.connect(db) as c:
    row = dict(zip(['debitor_no', 'debitor_name', 'owner'], c.execute('SELECT debitor_no,debitor_name,owner FROM qs_lines WHERE instance=?', (INST(2),)).fetchone()))
    cols = {x[1] for x in c.execute('PRAGMA table_info(qs_lines)')}
check(row == {'debitor_no': '0020078', 'debitor_name': 'TESTKUNDE SIGMA A/S', 'owner': 'Anna'}, 'Gemt korrekt efter flytning')
check(not any('ukendt' in x.lower() for x in cols), 'Ingen ny kolonne i databasen for den ukendte overskrift')

print('8) Migration af en database fra før feltet:')
old_db = os.path.abspath('tdb/qs_185_old.db')
for x in (old_db, old_db + '-wal', old_db + '-shm', old_db + '-journal'):
    if os.path.exists(x): os.remove(x)
OLD_FIELDS = [f for f in qs.FIELDS if f != 'debitor_no']
with sqlite3.connect(old_db) as c:   # skemaet som i v1.43.0 (uden debitor_no) med en gemt linje og historik
    c.execute('CREATE TABLE qs_lines (id INTEGER PRIMARY KEY, uid TEXT UNIQUE, ident TEXT, end_iso TEXT, ' + ', '.join(f'{f} TEXT' for f in OLD_FIELDS) +
              ', row_number INTEGER, first_import INTEGER, last_import INTEGER, match_state TEXT, match_ident TEXT, match_note TEXT)')
    c.execute(f'INSERT INTO qs_lines(uid,ident,end_iso,instance,owner,kam,offer,debitor_name,first_import,last_import) VALUES(?,?,?,?,?,?,?,?,1,1)',
              ('I:1#2027-01-01', 'I:1', '2027-01-01', '1', 'Bo', 'Carl', 'T-1', 'TESTKUNDE SIGMA A/S'))
    c.execute('CREATE TABLE qs_field_log (id INTEGER PRIMARY KEY, line_id INTEGER, import_id INTEGER, field TEXT, old TEXT, new TEXT, changed TEXT)')
    c.execute("INSERT INTO qs_field_log(line_id,import_id,field,old,new,changed) VALUES(1,1,'offer','T-0','T-1','2026-10-01T10:00:00')")
    before = c.execute('SELECT ' + ','.join(['id', 'uid'] + OLD_FIELDS) + ' FROM qs_lines').fetchall()
qs.setup(old_db)
qs.setup(old_db)   # to gange: ingen fejl
with sqlite3.connect(old_db) as c:
    cols = [x[1] for x in c.execute('PRAGMA table_info(qs_lines)')]
    after = c.execute('SELECT ' + ','.join(['id', 'uid'] + OLD_FIELDS) + ' FROM qs_lines').fetchall()
    newval = c.execute('SELECT debitor_no FROM qs_lines').fetchone()[0]
    logs = c.execute('SELECT COUNT(*) FROM qs_field_log').fetchone()[0]
check('debitor_no' in cols and cols.count('debitor_no') == 1, 'Kolonnen debitor_no er tilføjet én gang')
check(after == before and newval is None and logs == 1, 'Eksisterende QS-linje og historik er uændrede (nummeret er tomt)')
try:
    with sqlite3.connect(old_db) as c: c.execute('DELETE FROM qs_lines')
    check(False, 'Sletning af QS-linjer er stadig spærret efter migration')
except sqlite3.DatabaseError:
    check(True, 'Sletning af QS-linjer er stadig spærret efter migration')

print('9) Forhåndsvisning lavet før opdateringen (uden feltet) kan stadig bekræftes:')
p = qs.preview(db, qs_file([qrow(4, '30002')], NEW_HEADERS), 'stage.xlsx', 'Anna')
with sqlite3.connect(db) as c:
    pl = json.loads(c.execute('SELECT payload FROM qs_stage WHERE token=?', (p['token'],)).fetchone()[0])
    for rec in pl['records']: rec.pop('debitor_no', None)
    c.execute('UPDATE qs_stage SET payload=? WHERE token=?', (json.dumps(pl), p['token']))
r = qs.confirm(db, p['token'], 'Anna')
check(r.get('ok') and lines()[INST(4)][0] == '30001', 'Bekræftelsen lykkes, og det manglende felt overskriver ikke det gemte nummer')

print()
if fails:
    print(f'{len(fails)} FEJL:'); [print('  - ' + f) for f in fails]; sys.exit(1)
print('Alle #185-tests bestået')
