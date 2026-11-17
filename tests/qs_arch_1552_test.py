"""v1.55.2 (#253, ejerens beslutning 08-11-2026): en Architecture-opdeling, også når samme Architecture står flere gange,
og OTRR Adjusted Renewed må være forskellig (lægges ikke sammen – står kun på delrækkerne). Alle andre forskellige felter
giver fortsat en konflikt. Beregningsmarkøren qs-groups-5, genimport før/efter rettelsen (R5) og migration af
qs_line_parts. Uden server.
Kun opdigtede data (instans 9800xx, SYNTH-0…3, TESTKUNDE ALFA A/S, Anna/Bo/Carl). Kør fra repo-roden: python tests/qs_arch_1552_test.py"""
import os, sys, io, json, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, renewal, qs

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/qs_arch_1552_test.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

T = datetime.date.today()
END = T + datetime.timedelta(days=90)
PREV = END - datetime.timedelta(days=365)
INST = lambda n: str(980000 + n)
SER = lambda n: 'SYNTH-T%d' % n
PROD = 'SYNTH-P2'
N_UNITS = 20

HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(range(1, N_UNITS + 1)):
    row = {'Product /Offer Name': PROD, 'Subscription ID/Contract Number': '8%07d' % n, 'Status': 'ACTIVE', 'End Date': END.strftime('%d-%b-%Y'),
           'PAK/Serial Number': SER(n), 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-SYNTH', 'Service Level/Offer Type': 'SNT',
           'End Customer ID': '9902', 'End Customer Name': 'TESTKUNDE ALFA A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
    ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
wb.close()
pv = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, pv['token'], 'svc.xlsx', '', 'service')
renewal.rebuild(db, force=True)

QS_HEADERS = list(qs.HEADERS.values())
def xd(d): return (d - datetime.date(1899, 12, 30)).days
ALIAS = {'arch': 'Architecture', 'qty': 'Quantity', 'adj': '[Adjusted Opportunity]', 'otrr': 'OTRR Adjusted Renewed', 'table': 'TableName',
         'end': '[D Item End Date]', 'cancelled': 'Line Cancelled', 'status': 'Status', 'descr': 'Beskrivelse', 'debno': 'Debitor Nummer',
         'debname': 'Debitor Navn', 'sel': 'Servicetilstand'}
def q(n, **kw):
    d = {h: '' for h in QS_HEADERS}
    d.update({'TableName': 'FYRR', 'InstansId': INST(n), 'SerieNummer': SER(n), '[D Item Name]': PROD, 'D Service Level': 'SNT',
              '[D Item End Date]': xd(END), '[D Item Begin Date]': xd(END - datetime.timedelta(days=365)), 'Debitor Navn': 'TESTKUNDE ALFA A/S',
              'Debitor Nummer': '100200', 'Look-Up Customer Name': 'TESTKUNDE ALFA A/S', 'Service Ansvarlig': 'Bo', 'KAM': 'Carl',
              'Architecture': 'SYNTH-0', 'Quantity': 1, '[Adjusted Opportunity]': 100, 'Line Cancelled': 'No', 'Status': 'Åben',
              'Beskrivelse': 'Syntetisk'})
    for k, v in kw.items():
        d[ALIAS.get(k, k)] = v
    return d
def qs_file(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Sheet1')
    ws.write_row(0, 0, QS_HEADERS)
    for i, r in enumerate(rows):
        for j, h in enumerate(QS_HEADERS):
            v = r.get(h, '')
            if isinstance(v, (int, float)): ws.write_number(1 + i, j, v)
            else: ws.write_string(1 + i, j, str(v))
    wb.close()
    return b.getvalue()
def ncount(sql, *a):
    with sqlite3.connect(db) as c: return c.execute(sql, a).fetchone()[0]
def preview(blob, name='qs.xlsx'):
    return qs.preview(db, blob, name, 'Anna', qs.detect(blob)['sheet'])
def all_cards(p, kind):
    out, page = list(p['groups'][kind]['items']), p['groups'][kind]
    while len(out) < page['total']:
        page = qs.stage_groups(db, p['token'], kind, len(out)); out += page['items']
    return out
def card_for(cards, inst):
    return next((c for c in cards if c['key'].get('instance') == inst), None)

ROWS = [
    # 1: fire delrækker, én Architecture to gange (0,55/0,36/0,08/0,01) -> én linje med summen
    q(1, arch='SYNTH-0', qty=0.55, adj=55), q(1, arch='SYNTH-1', qty=0.36, adj=36),
    q(1, arch='SYNTH-0', qty=0.08, adj=8), q(1, arch='SYNTH-2', qty=0.01, adj=1),
    # 2: to rækker med samme Architecture (0,65/0,35) -> én linje
    q(2, arch='SYNTH-0', qty=0.65, adj=65), q(2, arch='SYNTH-0', qty=0.35, adj=35),
    # 3: PYRR-opdeling (forrige periode) med forskellig OTRR -> én linje, OTRR ikke summeret, gemt på delrækkerne
    q(3, table='PYRR', end=xd(PREV), arch='SYNTH-0', qty=0.65, adj=650, otrr=651),
    q(3, table='PYRR', end=xd(PREV), arch='SYNTH-0', qty=0.35, adj=350, otrr=348),
    # 4–7: samme Architecture to gange + et andet felt forskelligt -> konflikt (rigtige dubletter)
    q(4, arch='SYNTH-0', qty=1, cancelled='Yes'), q(4, arch='SYNTH-0', qty=1, cancelled='No'),
    # v1.63.0 (#253 B1): Status/Beskrivelse alene er nu tilbudsalternativer – enhed 5 er derfor en KAM-forskel (stadig konflikt)
    q(5, arch='SYNTH-0', qty=1, KAM='Carl'), q(5, arch='SYNTH-0', qty=1, KAM='Anna'),
    q(6, arch='SYNTH-0', qty=1, debno='100200'), q(6, arch='SYNTH-0', qty=1, debno='100300'),
    q(7, arch='SYNTH-0', qty=1, sel='A'), q(7, arch='SYNTH-0', qty=1, sel='E'),
    # 8: helt ens rækker -> ens gentagelse
    q(8), q(8),
    # 9: tom Architecture i en række -> fortsat konflikt
    q(9, arch='SYNTH-0', qty=0.5), q(9, arch='', qty=0.5),
    # 10: Quantity summerer IKKE til 1 – R3: ingen kontrol, stadig en opdeling
    q(10, arch='SYNTH-0', qty=0.5), q(10, arch='SYNTH-0', qty=0.6),
    # 11: kun OTRR forskellig (samme Architecture og antal) -> opdeling, Quantity lægges sammen
    q(11, arch='SYNTH-0', qty=0.5, adj=50, otrr=50), q(11, arch='SYNTH-0', qty=0.5, adj=50, otrr=49),
    # 12: ikke et tal -> fortsat konflikt
    q(12, arch='SYNTH-0', qty='abc'), q(12, arch='SYNTH-0', qty=1),
    q(13),   # enkeltstående
]
BLOB = qs_file(ROWS)

print('1) Grupperne efter v1.55.2-reglen:')
recs, meta = qs.parse(BLOB)
gs = qs.groups(recs)
kind_of = {}
for g in gs:
    kind_of.setdefault(g['recs'][0]['instance'], []).append(g['kind'])
exp = {1: 'split', 2: 'split', 3: 'split', 4: 'conflict', 5: 'conflict', 6: 'conflict', 7: 'conflict', 8: 'same', 9: 'conflict',
       10: 'split', 11: 'split', 12: 'conflict', 13: 'single'}
for n, k in exp.items():
    check(kind_of.get(INST(n)) == [k], f'Enhed {n}: {k} (fik {kind_of.get(INST(n))})')
check('otrr_adjusted' in qs.SPLIT_VARY and 'otrr_adjusted' not in qs.SPLIT_SUM, 'OTRR Adjusted Renewed må være forskellig, men lægges ikke sammen')
check(int(qs.CALC.rsplit('-', 1)[1]) >= 5, f'Beregningsmarkøren er talt op (qs-groups-5 eller nyere; #257: -6) ({qs.CALC})')
by = {g['recs'][0]['instance']: g for g in gs}
g1, g2, g3, g10, g11 = (by[INST(n)] for n in (1, 2, 3, 10, 11))
check((g1['rec']['quantity'], g1['rec']['adj_opportunity'], g1['rec']['architecture']) == ('1.00', '100', ''),
      f"Fire delrækker (SYNTH-0 to gange): Quantity 1,00 og beløb 100, ingen Architecture valgt ({g1['rec']['quantity']}, {g1['rec']['adj_opportunity']})")
check((g2['rec']['quantity'], g2['rec']['adj_opportunity']) == ('1.00', '100'), f"0,65 + 0,35 = 1,00 ({g2['rec']['quantity']})")
check((g3['rec']['quantity'], g3['rec']['adj_opportunity'], g3['rec']['otrr_adjusted']) == ('1.00', '1000', ''),
      f"PYRR: summen af antal og beløb, OTRR ikke lagt sammen (tom på linjen) ({g3['rec']['otrr_adjusted']!r})")
check([x['otrr_adjusted'] for x in g3['parts']] == ['651', '348'], f"PYRR: delrækkerne beholder hver sin OTRR ({[x['otrr_adjusted'] for x in g3['parts']]})")
check(g10['rec']['quantity'] == '1.1', f"R3 uændret: Quantity 0,5 + 0,6 = 1,1 er stadig en opdeling ({g10['rec']['quantity']})")
check(g11['rec']['quantity'] == '1.0' and g11['rec']['otrr_adjusted'] == '', 'Kun OTRR forskellig: opdeling, antal lagt sammen, OTRR tom på linjen')

print('2) Forhåndsvisning: tal og gruppekort:')
p = preview(BLOB)
C = p['counts']
check((C['split_rows'], C['split_groups']) == (12, 5), f"Opdelinger: 12 rækker i 5 grupper ({C['split_rows']}, {C['split_groups']})")
check((C['conflict_rows'], C['conflict_groups']) == (12, 6), f"Konflikter: 12 rækker i 6 grupper ({C['conflict_rows']}, {C['conflict_groups']})")
check((C['same_rows'], C['same_groups'], C['single_rows']) == (2, 1, 1), 'Ens gentagelse 2 rækker i 1 gruppe, 1 enkeltstående række')
check(C['new'] == 7, f"7 nye QS-linjer (5 opdelinger + 1 ens + 1 enkeltstående) ({C['new']})")
conf, split = all_cards(p, 'conflict'), all_cards(p, 'split')
allwhy = ' '.join(w for c in conf for w in c['why']) + ' '.join(w for c in split for w in c.get('why', []))
check('gange' not in allwhy, 'Årsagen "Architecture X står N gange" bruges ikke længere')
for n, txt in ((4, 'Line Cancelled er forskellig.'), (5, 'KAM er forskellig.'), (6, 'Debitor Nummer er forskellig.'),
               (7, 'Servicetilstand er forskellig.')):
    cc = card_for(conf, INST(n))
    check(cc and cc['why'] == [txt], f'Enhed {n}: konflikt – {txt} ({cc and cc["why"]})')
c9 = card_for(conf, INST(9))
check(c9 and c9['why'][0].startswith('Architecture er tom i række'), f"Tom Architecture: fortsat konflikt ({c9 and c9['why']})")
c12 = card_for(conf, INST(12))
check(c12 and 'kan ikke læses som tal' in c12['why'][0], 'Ikke et tal: fortsat konflikt')
s3 = card_for(split, INST(3))
check(s3 and [f['key'] for f in s3['fields']] == ['architecture', 'quantity', 'adj_opportunity', 'otrr_adjusted'],
      f"PYRR-kortet viser OTRR Adjusted Renewed ({s3 and [f['key'] for f in s3['fields']]})")
check(s3 and [x['v']['otrr_adjusted'] for x in s3['cells']] == ['651', '348'] and set(s3['sum']) == {'quantity', 'adj_opportunity'},
      'OTRR vises pr. række og indgår ikke i summen')
s1 = card_for(split, INST(1))
check(s1 and [f['key'] for f in s1['fields']] == ['architecture', 'quantity', 'adj_opportunity'], 'Uden OTRR i filen: kolonnen vises ikke')

print('3) Gammel forhåndsvisning (qs-groups-4) afvises – intet gemmes:')
old = preview(BLOB, 'gammel.xlsx')
with sqlite3.connect(db) as c:
    pl = json.loads(c.execute('SELECT payload FROM qs_stage WHERE token=?', (old['token'],)).fetchone()[0])
    pl['calc'] = 'qs-groups-4'
    c.execute('UPDATE qs_stage SET payload=? WHERE token=?', (json.dumps(pl), old['token']))
n0 = ncount('SELECT COUNT(*) FROM qs_lines')
try:
    qs.confirm(db, old['token'], 'Anna'); check(False, 'Gem med qs-groups-4 afvises')
except qs.Stale as e:
    check('ældre udgave' in str(e), 'Gem med qs-groups-4: afvist (409)')
try:
    qs.stage_groups(db, old['token'], 'split', 0); check(False, '"Vis 25 grupper mere" med qs-groups-4 afvises')
except qs.Gone:
    check(True, '"Vis 25 grupper mere" med qs-groups-4: afvist (410)')
check(ncount('SELECT COUNT(*) FROM qs_lines') == n0 == 0, 'Intet er gemt')
qs.cancel(db, old['token']); qs.cancel(db, p['token'])

print('4) Genimport (R5): først med v1.55.1-reglen, så samme fil efter rettelsen, så igen:')
new_judge = qs._judge
def old_judge(recs):   # v1.55.1: samme Architecture flere gange eller forskellig OTRR = konflikt
    kind, diff, why, marked = new_judge(recs)
    archs = [str(r['architecture']).strip() for r in recs]
    if kind == 'split' and (len(set(archs)) < len(archs) or 'otrr_adjusted' in diff):
        return 'conflict', diff, why + [('v1.55.1', ['architecture'])], marked | {'architecture'}
    return kind, diff, why, marked
qs._judge = old_judge
try:
    p_old = preview(BLOB, 'qs1.xlsx')
    r_old = qs.confirm(db, p_old['token'], 'Anna')
finally:
    qs._judge = new_judge
check(r_old['counts']['split_groups'] == 0 and r_old['counts']['new'] == 2, f"v1.55.1: ingen opdelinger, 2 linjer gemt ({r_old['counts']['new']})")
with sqlite3.connect(db) as c:
    before = c.execute('SELECT id,instance,quantity,adj_opportunity,last_import FROM qs_lines ORDER BY id').fetchall()
# en gemt OTRR-værdi på en linje må ikke slettes af den tomme OTRR på en samlet linje
with sqlite3.connect(db) as c:
    c.execute("UPDATE qs_lines SET otrr_adjusted='777' WHERE instance=?", (INST(13),))
p_new = preview(BLOB, 'qs1.xlsx')
check((p_new['counts']['new'], p_new['counts']['changed'], p_new['counts']['unchanged']) == (5, 0, 2),
      f"Samme fil efter rettelsen: 5 nye samlede linjer, 0 ændrede, 2 uændrede ({p_new['counts']['new']}/{p_new['counts']['changed']}/{p_new['counts']['unchanged']})")
r_new = qs.confirm(db, p_new['token'], 'Anna')
with sqlite3.connect(db) as c:
    after = {r[0]: r for r in c.execute('SELECT id,instance,quantity,adj_opportunity,last_import FROM qs_lines').fetchall()}
    l3 = c.execute('SELECT id,quantity,adj_opportunity,otrr_adjusted,last_import FROM qs_lines WHERE instance=?', (INST(3),)).fetchone()
    p3 = c.execute('SELECT row_number,architecture,quantity,adj_opportunity,otrr_adjusted,source_table FROM qs_line_parts WHERE line_id=? ORDER BY row_number',
                   (l3[0],)).fetchall()
    conf_saved = c.execute('SELECT COUNT(*) FROM qs_lines WHERE instance IN (?,?,?,?,?,?)', tuple(INST(n) for n in (4, 5, 6, 7, 9, 12))).fetchone()[0]
check(all(after[b[0]][1:4] == b[1:4] for b in before), 'De gemte linjer er uændrede (antal, beløb)')
check(ncount('SELECT otrr_adjusted FROM qs_lines WHERE instance=?', INST(13)) == '777', 'En gemt værdi overskrives ikke af en tom celle')
check(l3[1:4] == ('1.00', '1000', ''), f'PYRR-linjen gemt med summen og uden OTRR ({l3[1:4]})')
check(p3 == [(8, 'SYNTH-0', '0.65', '650', '651', 'PYRR'), (9, 'SYNTH-0', '0.35', '350', '348', 'PYRR')],
      f'Delrækkerne gemt med hver sin OTRR ({p3})')
check(conf_saved == 0, 'Konfliktgrupperne (rigtige dubletter) gemmes stadig ikke')
check(ncount('SELECT COUNT(*) FROM qs_line_parts') == 12, f"12 delrækker gemt ({ncount('SELECT COUNT(*) FROM qs_line_parts')})")
lp = qs.line_parts(db, l3[0])
check(lp['current'] and [x['otrr_adjusted'] for x in lp['current']['parts']] == ['651', '348'], 'QS-listens delrækker viser OTRR')
p_again = preview(BLOB, 'qs1.xlsx')
check((p_again['counts']['new'], p_again['counts']['changed']) == (0, 0), f"Samme fil igen: 0 nye / 0 ændrede ({p_again['counts']['new']}/{p_again['counts']['changed']})")
qs.cancel(db, p_again['token'])

print('5) Migration: qs_line_parts fra før kolonnen otrr_adjusted:')
mdb = os.path.abspath('tdb/qs_arch_1552_migr.db')
for x in (mdb, mdb + '-wal', mdb + '-shm'):
    if os.path.exists(x): os.remove(x)
with sqlite3.connect(mdb) as c:
    qs._setup(c)
    c.execute('DROP TABLE qs_line_parts')   # som i v1.55.1: uden kolonnen otrr_adjusted
    c.execute('CREATE TABLE qs_line_parts (id INTEGER PRIMARY KEY, line_id INTEGER, import_id INTEGER, row_number INTEGER, '
              'architecture TEXT, quantity TEXT, adj_opportunity TEXT, source_table TEXT)')
    c.execute("INSERT INTO qs_lines(id,last_import,quantity,adj_opportunity) VALUES (1, 1, '1', '100')")
    c.execute("INSERT INTO qs_imports(id,filename,imported) VALUES (1, 'gammel.xlsx', '2026-11-01T10:00:00')")
    c.execute("INSERT INTO qs_line_parts VALUES (1, 1, 1, 2, 'SYNTH-0', '0.5', '50', 'FYRR'), (2, 1, 1, 3, 'SYNTH-1', '0.5', '50', 'FYRR')")
lp0 = qs.line_parts(mdb, 1)
check(lp0['current'] and len(lp0['current']['parts']) == 2 and all(x['otrr_adjusted'] == '' for x in lp0['current']['parts']),
      'Før migration: delrækkerne læses (skrivebeskyttet) uden OTRR')
with sqlite3.connect(mdb) as c:
    qs._setup(c)
    cols = [r[1] for r in c.execute('PRAGMA table_info(qs_line_parts)')]
    kept = c.execute('SELECT row_number,architecture,quantity,adj_opportunity,source_table,otrr_adjusted FROM qs_line_parts ORDER BY id').fetchall()
check('otrr_adjusted' in cols, 'Kolonnen otrr_adjusted er tilføjet')
check(kept == [(2, 'SYNTH-0', '0.5', '50', 'FYRR', None), (3, 'SYNTH-1', '0.5', '50', 'FYRR', None)], 'Eksisterende delrækker er uændrede')
with sqlite3.connect(mdb) as c:
    qs._setup(c)   # kan køres igen
check(len(qs.line_parts(mdb, 1)['current']['parts']) == 2, 'Efter migration: delrækkerne læses som før')

print()
if fails:
    print(f'{len(fails)} FEJL'); sys.exit(1)
print('ALLE v1.55.2-TESTS OK')
