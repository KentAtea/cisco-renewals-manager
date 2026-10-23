"""v1.35.1 (#80): Ciscos "Line Type" (RENEW/NEW) læses fra CCW-R-tilbudsfilen; NEW-linjer (ny dækning) kobles ikke og
giver ingen advarsel; koblingsresultatet har oplysninger pr. linje; Excel-eksporten af resultatet.
Uden server. Kun opdigtede data (TESTKUNDE PSI). Kør fra repo-roden: python tests/link_report_test.py"""
import os, sys, io, json, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, renewal, quote_sync, activity

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/link_report.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
INST = lambda n: str(770300 + n)
activity.set_context('Bo', 'testprofil')

def quote_file(lines, line_type_col=True):
    """Syntetisk CCW-R-tilbudsfil: metadata øverst, overskrifter på række 27, linjer fra række 28."""
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet()
    ws.write(1, 1, 'Quote Number'); ws.write(1, 2, 'Q-SYN-80')
    head = {0: 'Product Number', 1: 'Product Description', 2: 'Last Date of Support', 3: 'PAK/Serial Number', 4: 'Instance Number', 5: 'Major/Minor',
            18: 'Quantity', 25: 'Extended Net Price', 30: 'End Customer Name'}
    if line_type_col:
        head[35] = 'Line Type'
    for col, t in head.items(): ws.write(26, col, t)
    for i, l in enumerate(lines):
        r = 27 + i
        ws.write(r, 0, 'C9300-24P'); ws.write(r, 1, l.get('desc', 'Switch (opdigtet)')); ws.write(r, 3, l['serial']); ws.write(r, 4, l['instance'])
        ws.write(r, 5, 'Major'); ws.write(r, 18, '1'); ws.write(r, 25, '100'); ws.write(r, 30, 'TESTKUNDE PSI A/S')
        if line_type_col: ws.write(r, 35, l['type'])
    wb.close()
    return b.getvalue()

print('1) Line Type læses fra Ciscos fil:')
spec = [{'serial': 'FOCP%04d' % n, 'instance': INST(n), 'type': 'RENEW'} for n in (1, 2, 3)] + \
       [{'serial': 'FOCP%04d' % n, 'instance': INST(n), 'type': 'NEW', 'desc': 'Ny enhed (opdigtet)'} for n in (4, 5)] + \
       [{'serial': 'FOCP0009', 'instance': INST(9), 'type': 'RENEW'}]
lines = app.parse_xlsx(quote_file(spec))
check([x['line_type'] for x in lines] == ['RENEW'] * 3 + ['NEW'] * 2 + ['RENEW'], f"Line Type pr. linje ({[x['line_type'] for x in lines]})")
old = app.parse_xlsx(quote_file(spec, line_type_col=False))
check(all(x['line_type'] == '' for x in old) and len(old) == 6, 'Fil uden kolonnen Line Type: tom værdi (som hidtil)')

print('2) Gem: NEW-linjer kobles ikke og giver ingen advarsel; RENEW-linjer kobles som før:')
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def svc(n):
    return {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '4%07d' % n, 'Status': 'ACTIVE',
            'End Date': (T + datetime.timedelta(days=90 + n)).strftime('%d-%b-%Y'), 'PAK/Serial Number': 'FOCP%04d' % n, 'Instance Number': INST(n),
            'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '880', 'End Customer Name': 'TESTKUNDE PSI A/S',
            'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate((1, 2, 3)): ws.write_row(5 + i, 0, [svc(n).get(h, '') for h in HDR])
wb.close()
p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
renewal.rebuild(db, force=True)
for x in lines: x.update(excluded=False)
with sqlite3.connect(db) as c:
    c.execute("INSERT INTO quotes(kind,name,draft,version,created,lines,owner,status,dg,fx) VALUES('renewal','TESTKUNDE PSI A/S','KL-8001',1,?,?,'Bo','Sendt til kunden','20','6.9')",
              (datetime.datetime.now().isoformat(timespec='seconds'), json.dumps(lines)))
    qid = c.execute('SELECT last_insert_rowid()').fetchone()[0]
s = quote_sync.sync_saved(db, qid, 'Bo')
check(s['selected'] == 6 and s['new_coverage'] == [INST(4), INST(5)], f"To NEW-linjer står som ny dækning ({s['new_coverage']})")
check(s['unmatched'] == [INST(9)], f"Kun RENEW-linjen, der ikke findes, er 'ikke fundet' ({s['unmatched']})")
info = s['line_info']
check(info[INST(4)] == {'instance': INST(4), 'serial': 'FOCP0004', 'product': 'C9300-24P', 'description': 'Ny enhed (opdigtet)', 'line_type': 'NEW'},
      'Linjeoplysninger til vinduet og Excel: instans, serie, produkt, beskrivelse og Line Type')
rows = {r['instance']: r for r in renewal.search(db, {'q': 'TESTKUNDE PSI'})['rows']}
check(all(rows[INST(n)]['status_cat_key'] == 'in_progress' for n in (1, 2, 3)), 'RENEW-linjerne 1–3 er I gang i Fornyelsesoverblikket')
with sqlite3.connect(db) as c:
    det = json.loads(c.execute("SELECT details FROM quote_events WHERE quote_id=? AND action='saved' ORDER BY id DESC LIMIT 1", (qid,)).fetchone()[0])
check(det.get('new_coverage') == 2 and det.get('line_info') == 6, 'Tilbudshistorikken gemmer kun antal (ikke linjeoplysningerne)')

print('3) Booking: NEW-linjer bookes ikke og blokerer ikke:')
plan = quote_sync.book(db, qid, 'Bo', False, False)['plan']
check(plan['new_coverage'] == [INST(4), INST(5)] and len(plan['to_book']) == 3 and [b_['line'] for b_ in plan['blocked']] == [INST(9)],
      f"Planen: 3 bookes, 2 ny dækning (ikke blokeret), 1 ikke fundet ({plan['blocked']})")
r = quote_sync.book(db, qid, 'Bo', True, True)
rows = {r_['instance']: r_ for r_ in renewal.search(db, {'q': 'TESTKUNDE PSI'})['rows']}
check(r['booked_now'] == 3 and all(rows[INST(n)]['customer_status'] == 'Booket' for n in (1, 2, 3)), 'RENEW-linjerne er Booket; NEW-linjerne berører ikke overblikket')

print('4) Ældre tilbud uden Line Type virker som før:')
with sqlite3.connect(db) as c:
    c.execute("INSERT INTO quotes(kind,name,draft,version,created,lines,owner,status,dg,fx) VALUES('renewal','TESTKUNDE PSI A/S','KL-8002',1,?,?,'Bo','Kladde','20','6.9')",
              (datetime.datetime.now().isoformat(timespec='seconds'), json.dumps([dict(x, excluded=False) for x in old if x['instance'] in (INST(4),)])))
    q2 = c.execute('SELECT last_insert_rowid()').fetchone()[0]
s2 = quote_sync.sync_saved(db, q2, 'Bo')
check(s2['unmatched'] == [INST(4)] and s2['new_coverage'] == [], 'Uden Line Type kan programmet ikke se, at linjen er ny – den vises som "ikke fundet" (gem tilbuddet fra en ny Cisco-fil)')

print('5) Excel-eksport af koblingsresultatet:')
xrows = [{'section': 'Ny dækning (NEW)', 'explain': 'Ikke en fornyelse', 'todo': 'Intet', 'line_type': 'NEW', 'instance': INST(4), 'serial': 'FOCP0004',
          'product': 'C9300-24P', 'description': 'Ny enhed (opdigtet)', 'detail': ''},
         {'section': 'Ikke fundet i Fornyelsesoverblikket', 'explain': 'x', 'todo': 'Hent ny CCW-R-import', 'line_type': 'RENEW', 'instance': INST(9),
          'serial': 'FOCP0009', 'product': 'C9300-24P', 'description': 'Switch (opdigtet)', 'detail': ''}]
data = app.make_link_report_xlsx({'title': 'Koblingsresultat', 'ref': 'KL-8001 v1', 'customer': 'TESTKUNDE PSI A/S', 'rows': xrows})
ws = openpyxl.load_workbook(io.BytesIO(data)).active
vals = [[c.value for c in r] for r in ws.iter_rows()]
check(vals[3][:5] == ['Årsag', 'Hvad betyder det', 'Hvad kan du gøre', 'Line Type', 'Instansnummer'] and len(vals) == 6, 'Overskrifter og én række pr. linje')
check(vals[4][0] == 'Ny dækning (NEW)' and vals[4][4] == INST(4) and vals[5][3] == 'RENEW' and 'KL-8001 v1' in vals[1][0], 'Indhold: årsag, numre, Line Type og tilbudsreference')
for bad, label in (({'rows': []}, 'Ingen linjer'), ({'rows': [{}] * 5001}, 'For mange linjer')):
    try:
        app.make_link_report_xlsx(bad); ok = False
    except ValueError:
        ok = True
    check(ok, f'{label}: afvist')

print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
