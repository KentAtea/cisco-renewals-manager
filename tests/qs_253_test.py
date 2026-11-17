"""#253 + #254: grupper i QS-filen (regler R1–R7) – ens gentagelser, Architecture-opdelinger (én samlet linje med summen,
delrækkerne gemmes) og konflikter med feltforskelle. Regressionsmatrixen fra #253, summer med eksakte decimaltal,
lagring/genimport (R4/R5), "Vis 25 grupper mere" fra den gemte forhåndsvisning (skriver intet), forhåndsvisning = Gem,
fil uden Architecture, flyttede kolonner og hjælpekolonnen "Dublet". Uden server.
Kun opdigtede data (instans 9900xx, SYNTH-0…3, TESTKUNDE ALFA A/S, Anna/Bo/Carl). Kør fra repo-roden: python tests/qs_253_test.py"""
import os, sys, io, json, sqlite3, datetime, decimal
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, renewal, qs

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/qs_253_test.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

T = datetime.date.today()
END = T + datetime.timedelta(days=90)          # Ciscos nuværende slutdato for alle testenheder
INST = lambda n: str(990000 + n)
SER = lambda n: 'SYNTH-S%d' % n
PROD = 'SYNTH-P1'
N_UNITS = 80

HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def ccwr():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, n in enumerate(range(1, N_UNITS + 1)):
        row = {'Product /Offer Name': PROD, 'Subscription ID/Contract Number': '7%07d' % n, 'Status': 'ACTIVE', 'End Date': END.strftime('%d-%b-%Y'),
               'PAK/Serial Number': SER(n), 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-SYNTH', 'Service Level/Offer Type': 'SNT',
               'End Customer ID': '9901', 'End Customer Name': 'TESTKUNDE ALFA A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
        ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
ccwr()
renewal.rebuild(db, force=True)

QS_HEADERS = list(qs.HEADERS.values())
def xd(d): return (d - datetime.date(1899, 12, 30)).days
def q(n, **kw):
    d = {h: '' for h in QS_HEADERS}
    d.update({'TableName': 'FYRR', 'InstansId': INST(n), 'SerieNummer': SER(n), '[D Item Name]': PROD, 'D Service Level': 'SNT',
              '[D Item End Date]': xd(END), '[D Item Begin Date]': xd(END - datetime.timedelta(days=365)), 'Debitor Navn': 'TESTKUNDE ALFA A/S',
              'Look-Up Customer Name': 'TESTKUNDE ALFA A/S', 'Service Ansvarlig': 'Bo', 'KAM': 'Carl', 'Architecture': 'SYNTH-0',
              'Quantity': 1, '[Adjusted Opportunity]': 100, '[Adjusted Renewal Status]': 'SAME_PARTNER'})
    alias = {'arch': 'Architecture', 'qty': 'Quantity', 'adj': '[Adjusted Opportunity]', 'owner': 'Service Ansvarlig', 'end': '[D Item End Date]',
             'begin': '[D Item Begin Date]', 'nend': '[N Item End Date]', 'status': '[Adjusted Renewal Status]', 'table': 'TableName'}
    for k, v in kw.items():
        d[alias.get(k, k)] = v
    return d
class XNum(str):
    """Et tal, der skal stå i en NUMERISK celle med præcis denne tekst (som Excel selv skriver, fx 0.30000000000000004).
    xlsxwriter skriver højst 16 cifre, så cellens <v> rettes bagefter."""
def qs_file(rows, headers=None):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Sheet1')
    hdr = headers or QS_HEADERS
    ws.write_row(0, 0, hdr)
    raw = {}
    for i, r in enumerate(rows):
        for j, h in enumerate(hdr):
            v = r.get(h, '')
            if isinstance(v, XNum):
                ws.write_number(1 + i, j, float(v)); raw[xlsxwriter.utility.xl_rowcol_to_cell(1 + i, j)] = str(v)
            elif isinstance(v, (int, float)): ws.write_number(1 + i, j, v)
            else: ws.write_string(1 + i, j, str(v))
    wb.close()
    if not raw:
        return b.getvalue()
    import re as _re, zipfile as _zf
    src, out = _zf.ZipFile(io.BytesIO(b.getvalue())), io.BytesIO()
    with _zf.ZipFile(out, 'w', _zf.ZIP_DEFLATED) as z:
        for it in src.infolist():
            data = src.read(it.filename)
            if it.filename == 'xl/worksheets/sheet1.xml':
                data = _re.sub(rb'<c r="([A-Z]+[0-9]+)"( s="[0-9]+")?><v>[^<]*</v>',
                               lambda m: (b'<c r="%s"%s><v>%s</v>' % (m.group(1), m.group(2) or b'', raw[m.group(1).decode()].encode()))
                               if m.group(1).decode() in raw else m.group(0), data)
            z.writestr(it, data)
    return out.getvalue()
def ncount(sql, *a):
    with sqlite3.connect(db) as c: return c.execute(sql, a).fetchone()[0]
def preview(blob, name='qs.xlsx'):
    kind = qs.detect(blob)
    return qs.preview(db, blob, name, 'Anna', kind['sheet'])
def all_cards(p, kind):
    out, page = list(p['groups'][kind]['items']), p['groups'][kind]
    while len(out) < page['total']:
        page = qs.stage_groups(db, p['token'], kind, len(out)); out += page['items']
    return out
def card_for(cards, inst):
    return next((c for c in cards if c['key'].get('instance') == inst), None)

ISO, DMY = END.isoformat(), END.strftime('%d-%m-%Y')
ROWS = [
    q(1), q(1),                                                                          # 1 helt ens -> ens gentagelse
    q(2, arch='SYNTH-0'), q(2, arch='SYNTH-1'),                                            # 2 kun Architecture -> opdeling
    q(3, qty=1), q(3, qty=2),                                                              # 3 kun Quantity (samme Architecture 2 gange) -> opdeling (v1.55.2)
    q(4, adj=100), q(4, adj=150),                                                          # 4 kun beløb (samme Architecture 2 gange) -> opdeling (v1.55.2)
    q(5, arch='SYNTH-0', qty=0.55, adj=55), q(5, arch='SYNTH-1', qty=0.36, adj=36),        # 5 fire delrækker -> summen 1,00 / 100
    q(5, arch='SYNTH-2', qty=0.08, adj=8), q(5, arch='SYNTH-3', qty=0.01, adj=1),
    q(6, begin=xd(END - datetime.timedelta(days=365))), q(6, begin=xd(END - datetime.timedelta(days=300))),   # 6 kun startdato
    q(7, status='SAME_PARTNER'), q(7, status='NOT_RENEWED'),                               # 7 fornyelsesstatus
    q(8, nend=''), q(8, nend=xd(END + datetime.timedelta(days=365))),                      # 8 tom/udfyldt N Item End Date
    q(9, owner='Anna'), q(9, owner='Bo'),                                                  # 9 forskellig ansvarlig
    q(10, end=xd(END)), q(10, end=xd(END + datetime.timedelta(days=1))),                   # 10 slut + 1 dag -> to enkeltrækker
    q(11, end=xd(END)), q(11, end=xd(END + datetime.timedelta(days=365))),                 # 11 slut + 1 år -> matchet + anden periode
    q(12, end=ISO), q(12, end=DMY),                                                        # 12 samme dato i ISO og dd-mm-åååå -> ens
    q(13, table='PYRR', arch='SYNTH-0'), q(13, table='FYRR', arch='SYNTH-0'),              # 13 PYRR og FYRR med samme slutdato -> konflikt
    q(14, table='PYRR', arch='SYNTH-0', qty=0.5, adj=50, end=xd(END - datetime.timedelta(days=365))),          # 14 PYRR (forrige) …
    q(14, table='PYRR', arch='SYNTH-1', qty=0.5, adj=50, end=xd(END - datetime.timedelta(days=365))),
    q(14, table='FYRR', arch='SYNTH-0', qty=0.25, adj=30), q(14, table='FYRR', arch='SYNTH-1', qty=0.75, adj=70),   # … og FYRR -> 2 linjer
    q(15, arch='SYNTH-0', qty='abc'), q(15, arch='SYNTH-1', qty=1),                        # 15 Quantity ikke et tal -> konflikt
    q(16, arch='', qty=1), q(16, arch='', qty=2),                                          # 16 Architecture tom i to rækker -> konflikt
    q(17, arch='SYNTH-0', qty=XNum('0.30000000000000004'), adj=0.1), q(17, arch='SYNTH-1', qty=0.7, adj=0.2),   # 17 Excel-rest (talcelle) -> 1.0 / 0.3
    q(18, owner='<b>Anna</b>'), q(18, owner='Bo'),                                          # 18 HTML i en celle (vises som tekst i UI)
    q(19), q(20, arch='SYNTH-9'),                                                          # 19/20 enkeltstående
]
BLOB = qs_file(ROWS)

print('1) Regressionsmatrixen (#253): hver gruppe står under den rigtige slags:')
recs, meta = qs.parse(BLOB)
gs = qs.groups(recs)
kind_of = {}
for g in gs:
    kind_of.setdefault(g['recs'][0]['instance'], []).append(g['kind'])
exp = {1: ['same'], 2: ['split'], 3: ['split'], 4: ['split'], 5: ['split'], 6: ['conflict'], 7: ['conflict'], 8: ['conflict'],
       9: ['conflict'], 10: ['single', 'single'], 11: ['single', 'single'], 12: ['same'], 13: ['conflict'], 14: ['split', 'split'],
       15: ['conflict'], 16: ['conflict'], 17: ['split'], 18: ['conflict'], 19: ['single'], 20: ['single']}
for n, k in exp.items():
    check(kind_of.get(INST(n)) == k, f'Enhed {n}: {k} (fik {kind_of.get(INST(n))})')

print('2) Tal for rækker og grupper – regnestykket går op:')
p = preview(BLOB)
C = p['counts']
check(C['rows'] == len(ROWS), f"Rækker i filen = {len(ROWS)} ({C['rows']})")
check((C['same_rows'], C['same_groups']) == (4, 2), f"Ens gentagelser: 4 rækker i 2 grupper ({C['same_rows']}, {C['same_groups']})")
check((C['split_rows'], C['split_groups']) == (16, 7), f"Opdelinger: 16 rækker i 7 grupper ({C['split_rows']}, {C['split_groups']})")
check((C['conflict_rows'], C['conflict_groups']) == (16, 8), f"Konflikter: 16 rækker i 8 grupper ({C['conflict_rows']}, {C['conflict_groups']})")
check(C['single_rows'] == 6, f"Enkeltstående rækker: 6 ({C['single_rows']})")
check(C['rows'] == C['single_rows'] + C['same_rows'] + C['split_rows'] + C['offers_rows'] + C['conflict_rows'], 'Rækker = enkeltstående + rækkerne i de fire slags grupper (v1.63.0: + tilbudsalternativer)')
lines = C['single_rows'] + C['same_groups'] + C['split_groups']
check(lines == C['new'] + C['changed'] + C['unchanged'] == 15, f"QS-linjer = enkeltstående + ens + opdelinger = nye + ændrede + uændrede = 15 ({lines})")
check(C['duplicate_rows'] == C['conflict_rows'] and C['duplicate_same'] == C['same_rows'] - C['same_groups'],
      'De ældre tal (duplicate_rows/duplicate_same) beregnes som før (konfliktrækker / ekstra ens rækker)')
check('duplicates' not in p and set(p['groups']) == {'same', 'split', 'offers', 'conflict'}, 'Forhåndsvisningen sender gruppekort af de fire slags (v1.63.0)')
check(p['groups']['conflict']['total'] == 8 and len(p['groups']['conflict']['items']) == 8, 'Første side har alle 8 konfliktgrupper')

print('3) Konfliktgrupper (#254): rækkenumre, nøgle, kun de forskellige felter og årsager:')
conf = all_cards(p, 'conflict')
c9 = card_for(conf, INST(9))
check(c9 and c9['rows'] == [20, 21], f"Ansvarlig: rækkenumrene i Excel (20 og 21) ({c9 and c9['rows']})")
check(c9 and [f['key'] for f in c9['fields']] == ['owner'], f"Ansvarlig: kun feltet Service Ansvarlig vises ({c9 and [f['key'] for f in c9['fields']]})")
check(c9 and c9['why'] == ['Service Ansvarlig er forskellig.'] and c9['fields'][0]['reason'], 'Ansvarlig: årsagen og mærket Årsag')
check(c9 and c9['key'] == {'instance': INST(9), 'serial': SER(9), 'product': PROD, 'end': ISO, 'table': 'FYRR'}, f"Nøglelinjen ({c9 and c9['key']})")
check(c9 and c9['customer'] == 'TESTKUNDE ALFA A/S', 'Kunde i QS (kun til genkendelse)')
check(card_for(conf, INST(3)) is None and card_for(conf, INST(4)) is None, 'v1.55.2: samme Architecture 2 gange (kun Quantity/beløb) er ikke en konflikt')
c4x = card_for(all_cards(p, 'split'), INST(3))
check(c4x and 'why' not in c4x and c4x['sum'] == {'quantity': '3', 'adj_opportunity': '200'} and not any('twice' in x for x in c4x['cells']),
      f"Kun Quantity med samme Architecture: opdeling med summen 3 og 200, ingen 'står 2 gange' ({c4x and c4x.get('sum')})")
check(c4x and c4x['cells'][0]['n']['quantity'] == '1' and c4x['cells'][1]['n']['quantity'] == '2', 'Tal sendes som decimaltal (vises med dansk komma)')
c4 = card_for(all_cards(p, 'split'), INST(4))
check(c4 and c4['sum'] == {'quantity': '2', 'adj_opportunity': '250'}, f"Kun beløb med samme Architecture: opdeling 2 og 250 ({c4 and c4.get('sum')})")
for n, fld in ((6, 'begin_date'), (7, 'renewal_status'), (8, 'n_item_end')):
    cc = card_for(conf, INST(n))
    check(cc and [f['key'] for f in cc['fields']] == [fld] and cc['why'] == [qs.HEADERS[fld] + ' er forskellig.'], f'Enhed {n}: {qs.HEADERS[fld]} er forskellig')
c13 = card_for(conf, INST(13))
check(c13 and c13['why'] == ['TableName er forskellig.', 'PYRR og FYRR har samme slutdato.'] and 'table' not in c13['key'],
      f"PYRR og FYRR med samme slutdato: konflikt med begge årsager ({c13 and c13['why']})")
c15 = card_for(conf, INST(15))
check(c15 and c15['why'] == ['Quantity kan ikke læses som tal i række 34. Rækkerne kan derfor ikke lægges sammen.'], f"Ikke et tal (R3): {c15 and c15['why']}")
check(c15 and c15['cells'][0]['n']['quantity'] is None and c15['cells'][0]['v']['quantity'] == 'abc', '"abc" sendes uændret og markeres som ikke et tal')
check(c15 and [f['key'] for f in c15['fields'] if f['reason']] == ['quantity'], 'Quantity har mærket Årsag')
c16 = card_for(conf, INST(16))
check(c16 and c16['why'][0] == 'Architecture er tom i række 36 og 37.', f"Tom Architecture: {c16 and c16['why']}")
c18 = card_for(conf, INST(18))
check(c18 and c18['cells'][0]['v']['owner'] == '<b>Anna</b>', 'Værdier sendes rå (brugerfladen sikrer dem mod HTML)')
check(sum(len(c['rows']) for c in conf) == C['conflict_rows'], 'Rækkerne i kortene = Konflikter · Rækker')

print('4) Architecture-opdelinger: summen med eksakte decimaltal og ingen sum på tværs af PYRR/FYRR:')
split = all_cards(p, 'split')
s5 = card_for(split, INST(5))
check(s5 and s5['sum'] == {'quantity': '1.00', 'adj_opportunity': '100'}, f"0,55 + 0,36 + 0,08 + 0,01 = 1,00 og 55+36+8+1 = 100 ({s5 and s5['sum']})")
check(s5 and [f['key'] for f in s5['fields']] == ['architecture', 'quantity', 'adj_opportunity'] and s5['rows'] == [10, 11, 12, 13],
      'Opdelingens tabel: Række · Architecture · Quantity · [Adjusted Opportunity]')
s2 = card_for(split, INST(2))
check(s2 and s2['sum'] == {'quantity': '2', 'adj_opportunity': '200'}, f"Kun Architecture forskellig: summen 2 og 200 ({s2 and s2['sum']})")
s14 = [c for c in split if c['key']['instance'] == INST(14)]
check(len(s14) == 2 and sorted(c['sum']['quantity'] for c in s14) == ['1.0', '1.00'] and sorted(c['key']['table'] for c in s14) == ['FYRR', 'PYRR'],
      f"PYRR og FYRR = to samlede linjer, hver med sin sum ({[c['sum'] for c in s14]})")
s17 = card_for(split, INST(17))
check(s17 and s17['sum'] == {'quantity': '1.0', 'adj_opportunity': '0.3'}, f"Excel-rest 0.30000000000000004 + 0.7 = 1,0 og 0,1 + 0,2 = 0,3 ({s17 and s17['sum']})")
check(qs._sum(['0.1', '0.2']) == '0.3' and qs._sum(['1234.5', '11111']) == '12345.5', 'Summen bruger decimaltal (ingen afrundingsfejl)')
check(qs._num('1.234,50') is None and qs._num('0,55') == decimal.Decimal('0.55') and qs._num('') is None, 'Tal: dansk komma læses; tvetydig 1.234,50 er ikke et tal')
same = all_cards(p, 'same')
check(card_for(same, INST(12)) is not None and card_for(same, INST(1))['rows'] == [2, 3], 'Samme dato i ISO og dd-mm-åååå er ens (R1); ens gentagelse med rækkenumre')

print('5) Anden fornyelsesperiode (designspec afsnit 9 – kun tekst):')
po = p['examples'].get('period_other', [])
d14 = (END - datetime.timedelta(days=365)).strftime('%d-%m-%Y'); de = END.strftime('%d-%m-%Y')
check(any(x['note'] == f'Tidligere fornyelse (PYRR): QS {d14} · Cisco {de}.' for x in po), f"PYRR-linjen: 'Tidligere fornyelse (PYRR) …' ({[x['note'] for x in po]})")
d11 = (END + datetime.timedelta(days=365)).strftime('%d-%m-%Y')
check(any(x['note'] == f'Senere fornyelse (FYRR): QS {d11} · Cisco {de}.' for x in po), "Senere slutdato: 'Senere fornyelse (FYRR) …'")
check(C['period_other'] == 2 and C['matched'] >= 1, f"Tilstanden og tallet er uændrede ({C['period_other']} i anden periode)")

print('6) "Vis 25 grupper mere" fra den gemte forhåndsvisning – skriver intet:')
MANY = [r for n in range(21, 81) for r in (q(n, owner='Anna'), q(n, owner='Bo'))]
pm = preview(qs_file(MANY), 'mange.xlsx')
check(pm['groups']['conflict']['total'] == 60 and len(pm['groups']['conflict']['items']) == 25, 'Første side: 25 af 60 konfliktgrupper')
def dump():
    with sqlite3.connect(db) as c:
        return [c.execute(f'SELECT * FROM {t} ORDER BY rowid').fetchall() for t in ('qs_stage', 'qs_lines', 'qs_imports', 'qs_field_log', 'qs_line_parts', 'activity_log')]
before = dump()
p2 = qs.stage_groups(db, pm['token'], 'conflict', 25); p3 = qs.stage_groups(db, pm['token'], 'conflict', 50)
check(len(p2['items']) == 25 and len(p3['items']) == 10 and p3['total'] == 60, f"Næste sider: 25 og 10 ({len(p2['items'])}, {len(p3['items'])})")
rows_seen = [c['rows'][0] for c in pm['groups']['conflict']['items'] + p2['items'] + p3['items']]
check(rows_seen == sorted(rows_seen) and len(set(rows_seen)) == 60, 'I filens rækkefølge, ingen gentaget eller sprunget over')
check(dump() == before, 'Intet er skrevet i databasen (heller ikke i qs_stage)')
try: qs.stage_groups(db, 'findes-ikke', 'conflict', 0); check(False, 'Ukendt forhåndsvisning afvises')
except qs.Gone: check(True, 'Ukendt forhåndsvisning: "for gammel" (410)')
with sqlite3.connect(db) as c:
    c.execute('UPDATE qs_stage SET created=? WHERE token=?', ((datetime.datetime.now() - datetime.timedelta(hours=3)).isoformat(timespec='seconds'), pm['token']))
try: qs.stage_groups(db, pm['token'], 'conflict', 25); check(False, 'Forhåndsvisning over 2 timer afvises')
except qs.Gone as e: check('over 2 timer' in str(e), 'Forhåndsvisning over 2 timer: "Indlæs filen igen … Intet er gemt."')
try: qs.stage_groups(db, p['token'], 'alt', 0); check(False, 'Ukendt slags afvises')
except qs.Gone: check(False, 'Ukendt slags afvises (ikke som for gammel)')
except ValueError: check(True, 'Ukendt slags afvises')

print('7) Gem: tal = forhåndsvisningen, samlede linjer og delrækker (R4):')
res = qs.confirm(db, p['token'], 'Anna')
check({k: res['counts'][k] for k in qs.COUNT_KEYS} == {k: C.get(k, 0) for k in qs.COUNT_KEYS}, 'Tallene efter Gem = forhåndsvisningen')
check(ncount('SELECT COUNT(*) FROM qs_lines') == 15, f"15 QS-linjer gemt ({ncount('SELECT COUNT(*) FROM qs_lines')})")
with sqlite3.connect(db) as c:
    l5 = c.execute('SELECT id,quantity,adj_opportunity,architecture,row_number,last_import FROM qs_lines WHERE instance=?', (INST(5),)).fetchall()
    parts5 = c.execute('SELECT import_id,row_number,architecture,quantity,adj_opportunity,source_table FROM qs_line_parts WHERE line_id=? ORDER BY row_number', (l5[0][0],)).fetchall()
    l14 = c.execute('SELECT end_iso,quantity,adj_opportunity,source_table,match_state FROM qs_lines WHERE instance=? ORDER BY end_iso', (INST(14),)).fetchall()
    conf_saved = c.execute('SELECT COUNT(*) FROM qs_lines WHERE instance IN (?,?,?,?)', (INST(6), INST(9), INST(13), INST(16))).fetchone()[0]
check(len(l5) == 1 and l5[0][1:5] == ('1.00', '100', '', 10), f"Én samlet linje: Quantity 1.00, beløb 100, ingen Architecture valgt ({l5})")
check(parts5 == [(l5[0][5], 10, 'SYNTH-0', '0.55', '55', 'FYRR'), (l5[0][5], 11, 'SYNTH-1', '0.36', '36', 'FYRR'),
                 (l5[0][5], 12, 'SYNTH-2', '0.08', '8', 'FYRR'), (l5[0][5], 13, 'SYNTH-3', '0.01', '1', 'FYRR')],
      f'Delrækkerne gemt uændret med import, rækkenummer, Architecture, Quantity, beløb og TableName ({parts5})')
check([x[1:4] for x in l14] == [('1.0', '100', 'PYRR'), ('1.00', '100', 'FYRR')] and [x[4] for x in l14] == ['period_other', 'matched'],
      f'PYRR og FYRR: to linjer med hver sin sum; FYRR sikkert matchet, PYRR anden fornyelsesperiode ({l14})')
check(conf_saved == 0, 'Konfliktgrupper gemmes ikke')
check(ncount('SELECT COUNT(*) FROM qs_line_parts') == 16, 'Kun opdelingernes 16 delrækker er gemt')
try:
    with sqlite3.connect(db) as c: c.execute('DELETE FROM qs_line_parts')
    check(False, 'Delrækker kan ikke slettes')
except sqlite3.DatabaseError: check(True, 'Delrækker kan ikke slettes (trigger)')
try:
    with sqlite3.connect(db) as c: c.execute("UPDATE qs_line_parts SET quantity='9'")
    check(False, 'Delrækker kan ikke ændres')
except sqlite3.DatabaseError: check(True, 'Delrækker kan ikke ændres (trigger)')
renewal.rebuild(db, force=True)
with sqlite3.connect(db) as c:
    ow = {r[0]: (r[1], r[2]) for r in c.execute("SELECT instance,owner,qs_id FROM renewal_rows WHERE src='cisco' AND instance IN (?,?,?)", (INST(5), INST(9), INST(2)))}
check(ow.get(INST(5), (0, None))[1] and ow.get(INST(2), (0, None))[1], 'Samlede linjer kobles til Cisco som andre QS-linjer (uændret match)')
check(not ow.get(INST(9), (0, None))[1], 'Konfliktgruppen giver ingen QS-kobling og ingen ansvarlig')

print('8) Genimport (R5): samme fil = 0 nye/0 ændrede; ny sum = ændret linje; summen aldrig oven i en tidligere import:')
p4 = preview(BLOB)
check((p4['counts']['new'], p4['counts']['changed']) == (0, 0), f"Samme fil igen: 0 nye og 0 ændrede ({p4['counts']['new']}, {p4['counts']['changed']})")
qs.confirm(db, p4['token'], 'Anna')
with sqlite3.connect(db) as c:
    q5 = c.execute('SELECT quantity,last_import FROM qs_lines WHERE instance=?', (INST(5),)).fetchone()
    np5 = c.execute('SELECT COUNT(*) FROM qs_line_parts WHERE line_id=? AND import_id=?', (l5[0][0], q5[1])).fetchone()[0]
check(q5[0] == '1.00' and np5 == 4, f'Summen er stadig 1.00 (ikke lagt oven i), og den nye import har sine egne 4 delrækker ({q5[0]}, {np5})')
ROWS2 = [dict(r) for r in ROWS]
ROWS2[8]['Quantity'] = 0.47   # SYNTH-0 0,55 -> 0,47: summen 0,92
p5 = preview(qs_file(ROWS2))
chg = [x for x in p5['examples'].get('changed', []) if x['instance'] == INST(5)]
check(p5['counts']['changed'] == 1 and chg and chg[0]['changes'] == [{'field': 'Quantity', 'old': '1.00', 'new': '0.92', 'sum_of': 4}],
      f"Ny sum: ændret linje 'Quantity: 1,00 → 0,92 (sum af 4 delrækker)' ({chg and chg[0]['changes']})")
qs.confirm(db, p5['token'], 'Anna')
check(ncount("SELECT COUNT(*) FROM qs_field_log WHERE field='quantity' AND old='1.00' AND new='0.92'") == 1, 'Ændringen logges som en almindelig feltændring')

print('9) Fil uden Architecture, flyttede kolonner og hjælpekolonnen "Dublet":')
no_arch = [h for h in QS_HEADERS if h != 'Architecture']
pa = preview(qs_file([q(2, qty=1), q(2, qty=2)], headers=no_arch), 'uden.xlsx')
ca = pa['groups']['conflict']['items']
check('Architecture' in pa['missing_columns'] and pa['counts']['conflict_groups'] == 1 and ca[0]['why'][0] == 'Architecture er tom i række 2 og 3.',
      f"Uden kolonnen Architecture: konflikt 'Architecture er tom i række 2 og 3.' ({ca and ca[0]['why']})")
moved = ['Dublet'] + list(reversed(QS_HEADERS))
rows_m = [dict(r, Dublet='x' if i % 2 else '') for i, r in enumerate(ROWS)]
pmv = preview(qs_file(rows_m, headers=moved), 'flyttet.xlsx')
check({k: pmv['counts'][k] for k in ('same_groups', 'split_groups', 'conflict_groups', 'single_rows')} ==
      {k: C[k] for k in ('same_groups', 'split_groups', 'conflict_groups', 'single_rows')} and 'Dublet' in pmv['extra_columns'],
      'Flyttede kolonner og "Dublet": samme grupper; "Dublet" er en ukendt kolonne, der ikke læses')
two = [q(1, owner='Anna', begin=xd(END - datetime.timedelta(days=200))), q(1, owner='Bo')]
o_std = preview(qs_file(two))['groups']['conflict']['items'][0]
o_mov = preview(qs_file(two, headers=list(reversed(QS_HEADERS))))['groups']['conflict']['items'][0]
check([f['key'] for f in o_std['fields']] == ['begin_date', 'owner'] and [f['key'] for f in o_mov['fields']] == ['owner', 'begin_date'],
      'Årsagsfelterne står i QS-filens kolonnerækkefølge')
check(o_std['why'] == ['[D Item Begin Date] og Service Ansvarlig er forskellige.'], f"Flere felter: '… og … er forskellige.' ({o_std['why']})")

print('10) Ingen grupper:')
pn = preview(qs_file([q(19), q(20)]))
check(all(pn['counts'][k] == 0 for k in ('same_groups', 'split_groups', 'conflict_groups')) and pn['counts']['single_rows'] == 2,
      'Hver enhed og slutdato står kun én gang: alle grupper = 0')

print('11) Meget store/små tal (P2-1, AFL-268-2): eksakt sum eller forståelig konflikt – resten af filen behandles:')
check(qs._sum(['1', '1e-28']) == '1.0000000000000000000000000001' and qs._sum(['1e28', '1']) == '10000000000000000000000000001',
      'Eksakt sum uden afrunding: 1 + 1e-28 og 1e28 + 1')
check(qs._num('1e400') is not None and not qs._num_ok(qs._num('1e400')) and qs._num_ok(qs._num('1e-30')) and not qs._num_ok(qs._num('1e-31')),
      f'Eksplicit grænse: højst {qs.NUM_DIGITS} cifre før og efter kommaet')
try: qs._sum(['1', '1e400']); check(False, 'Sum uden for grænsen afvises kontrolleret')
except ValueError: check(True, 'Sum uden for grænsen giver ValueError (ikke decimal.InvalidOperation)')
EXT = [q(81, arch='SYNTH-A', qty=1, adj=1), q(81, arch='SYNTH-B', qty=1e-28, adj=1),          # 81 lille tal -> eksakt opdeling
       q(82, arch='SYNTH-A', qty=1e28, adj=1), q(82, arch='SYNTH-B', qty=1, adj=1),             # 82 stort tal -> eksakt opdeling
       q(83, arch='SYNTH-A', qty=1, adj='1e400'), q(83, arch='SYNTH-B', qty=1, adj=1),          # 83 uden for grænsen -> konflikt
       q(84, arch='SYNTH-A', qty='1e-999999999', adj=1), q(84, arch='SYNTH-B', qty=1, adj=1),   # 84 ekstremt lille -> konflikt
       q(85)]                                                                                   # 85 almindelig række ved siden af
EXT += [r for n in range(86, 112) for r in (q(n, owner='Anna'), q(n, owner='Bo'))]             # 26 konflikter -> 83/84 på side 2
pe = preview(qs_file(EXT), 'ekstrem.xlsx')
ce = pe['counts']
check((ce['split_groups'], ce['conflict_groups'], ce['single_rows']) == (2, 28, 1),
      f"Forhåndsvisningen afbrydes ikke: 2 opdelinger, 28 konflikter, 1 almindelig række ({ce['split_groups']}, {ce['conflict_groups']}, {ce['single_rows']})")
spl = all_cards(pe, 'split'); cfl = all_cards(pe, 'conflict')
s81, s82 = card_for(spl, INST(81)), card_for(spl, INST(82))
check(s81 and s81['sum']['quantity'] == '1.0000000000000000000000000001' and s82 and s82['sum']['quantity'] == '10000000000000000000000000001',
      f"Summerne er eksakte ({s81 and s81['sum']}, {s82 and s82['sum']})")
c83, c84 = card_for(cfl, INST(83)), card_for(cfl, INST(84))
check(c83 and c83['why'] == [f'[Adjusted Opportunity] er for stort eller har for mange decimaler i række 6 (højst {qs.NUM_DIGITS} cifre før og '
                             f'{qs.NUM_DIGITS} efter kommaet). Rækkerne kan derfor ikke lægges sammen.'],
      f"Uden for grænsen: forståelig konflikt ({c83 and c83['why']})")
check(c84 and 'for stort eller har for mange decimaler i række 8' in c84['why'][0], f"Ekstremt lille tal: konflikt ({c84 and c84['why']})")
x83 = next((x for x in c83['cells'] if x['row'] == 6), {}) if c83 else {}
check(x83.get('n', {}).get('adj_opportunity', 1) is None and x83.get('big') == ['adj_opportunity'] and x83['v']['adj_opportunity'] == '1e400',
      'Gruppekortet viser tallet som i filen og mærker det "for stort tal" (ingen 400 nuller)')
check(pe['groups']['conflict']['total'] == 28 and c83 and c84, '"Vis 25 grupper mere" (stage_groups) giver samme konflikter uden fejl')
re_ = qs.confirm(db, pe['token'], 'Anna')
check({k: re_['counts'][k] for k in qs.COUNT_KEYS} == {k: ce.get(k, 0) for k in qs.COUNT_KEYS}, 'Gem: tallene = forhåndsvisningen')
with sqlite3.connect(db) as c:
    sv = {r[0]: r[1:] for r in c.execute('SELECT instance,quantity,adj_opportunity FROM qs_lines WHERE instance IN (?,?,?,?,?)',
                                         (INST(81), INST(82), INST(83), INST(84), INST(85)))}
check(sv.get(INST(81)) == ('1.0000000000000000000000000001', '2') and sv.get(INST(82)) == ('10000000000000000000000000001', '2')
      and INST(85) in sv and INST(83) not in sv and INST(84) not in sv,
      f'Gem: eksakte summer og den almindelige række er gemt; konflikterne er ikke ({sorted(sv)})')
pe2 = preview(qs_file(EXT), 'ekstrem.xlsx')
check((pe2['counts']['new'], pe2['counts']['changed']) == (0, 0) and pe2['counts']['conflict_groups'] == 28,
      f"Genimport af samme fil: 0 nye, 0 ændrede, samme konflikter ({pe2['counts']['new']}, {pe2['counts']['changed']})")
qs.confirm(db, pe2['token'], 'Anna')
with sqlite3.connect(db) as c:
    q81 = c.execute('SELECT quantity FROM qs_lines WHERE instance=?', (INST(81),)).fetchone()[0]
check(q81 == '1.0000000000000000000000000001', 'Genimport: summen er ikke lagt oven i den tidligere')

print('12) Tal gemt som tekst bevarer alle cifre; kun en numerisk Excel-celle afrundes til 15 cifre (review AFL-268-4):')
check(qs._num('1234567890123456') == decimal.Decimal('1234567890123456') and qs._sum(['1234567890123456', '0']) == '1234567890123456',
      f"Tekst: _sum(['1234567890123456', '0']) = 1234567890123456 ({qs._sum(['1234567890123456', '0'])})")
check(qs._num('0.30000000000000004', True) == decimal.Decimal('0.3') and qs._num('0.30000000000000004') == decimal.Decimal('0.30000000000000004'),
      'Excel-rest-afrundingen gælder kun en numerisk celle')
TXT = [q(121, arch='SYNTH-A', qty='1234567890123456', adj=1), q(121, arch='SYNTH-B', qty='0', adj=1),               # 121 16 cifre som tekst
       q(122, arch='SYNTH-A', qty=1, adj='12345678901234.56'), q(122, arch='SYNTH-B', qty=1, adj='0.01'),           # 122 beløb som tekst
       q(123, arch='SYNTH-A', qty=XNum('0.55000000000000004'), adj=XNum('0.30000000000000004')),                     # 123 Excel-rester i talceller
       q(123, arch='SYNTH-B', qty=XNum('0.45000000000000001'), adj=0.7),
       q(124, qty='1234567890123456', adj='98765432109876.54')]                                                      # 124 enkeltstående tekst
pt = preview(qs_file(TXT), 'tekst.xlsx')
ct = pt['counts']
check((ct['split_groups'], ct['conflict_groups'], ct['single_rows']) == (3, 0, 1),
      f"Forhåndsvisning: 3 opdelinger, 0 konflikter, 1 almindelig række ({ct['split_groups']}, {ct['conflict_groups']}, {ct['single_rows']})")
spt = all_cards(pt, 'split')
t121, t122, t123 = card_for(spt, INST(121)), card_for(spt, INST(122)), card_for(spt, INST(123))
check(t121 and t121['sum'] == {'quantity': '1234567890123456', 'adj_opportunity': '2'},
      f"Forhåndsvisning: 1234567890123456 + 0 = 1234567890123456 ({t121 and t121['sum']})")
check(t122 and t122['sum'] == {'quantity': '2', 'adj_opportunity': '12345678901234.57'},
      f"Forhåndsvisning: 12345678901234,56 + 0,01 = 12345678901234,57 ({t122 and t122['sum']})")
check(t123 and t123['sum'] == {'quantity': '1.00', 'adj_opportunity': '1.0'},
      f"Talceller med Excel-rest: 0,55 + 0,45 = 1,00 og 0,3 + 0,7 = 1,0 ({t123 and t123['sum']})")
x121 = next((x for x in t121['cells'] if x['row'] == 2), {}) if t121 else {}
check(x121.get('n', {}).get('quantity') == '1234567890123456' and x121['v']['quantity'] == '1234567890123456',
      'Gruppekortet viser 16-cifret teksttal uden afrunding')
pg = qs.stage_groups(db, pt['token'], 'split', 0)
check(card_for(pg['items'], INST(121))['sum'] == t121['sum'] and card_for(pg['items'], INST(122))['sum'] == t122['sum'],
      '"Vis 25 grupper mere" (stage_groups) giver de samme summer')
rt = qs.confirm(db, pt['token'], 'Anna')
check({k: rt['counts'][k] for k in qs.COUNT_KEYS} == {k: ct.get(k, 0) for k in qs.COUNT_KEYS}, 'Gem: tallene = forhåndsvisningen')
def saved_txt():
    with sqlite3.connect(db) as c:
        return {r[0]: r[1:] for r in c.execute('SELECT instance,quantity,adj_opportunity FROM qs_lines WHERE instance IN (?,?,?,?)',
                                               (INST(121), INST(122), INST(123), INST(124)))}
st = saved_txt()
check(st == {INST(121): ('1234567890123456', '2'), INST(122): ('2', '12345678901234.57'), INST(123): ('1.00', '1.0'),
             INST(124): ('1234567890123456', '98765432109876.54')}, f'Gem: præcise cifre i den samlede linje og den enkeltstående ({st})')
with sqlite3.connect(db) as c:
    parts = c.execute('SELECT p.quantity,p.adj_opportunity FROM qs_line_parts p JOIN qs_lines l ON l.id=p.line_id '
                      'WHERE l.instance=? ORDER BY p.row_number', (INST(122),)).fetchall()
check(parts == [('1', '12345678901234.56'), ('1', '0.01')], f'Delrækkerne er gemt uændret ({parts})')
pt2 = preview(qs_file(TXT), 'tekst.xlsx')
check((pt2['counts']['new'], pt2['counts']['changed']) == (0, 0), f"Genimport: 0 nye, 0 ændrede ({pt2['counts']['new']}, {pt2['counts']['changed']})")
qs.confirm(db, pt2['token'], 'Anna')
check(saved_txt() == st, 'Genimport: de præcise cifre er uændrede, og summen er ikke lagt oven i')

print('13) Forhåndsvisning fra en ældre udgave (uden beregningsmarkør/_xnum) afvises – intet gemmes (review AFL-268-5, P2):')
LEG = [q(125, arch='SYNTH-A', qty=XNum('0.55000000000000004'), adj=1), q(125, arch='SYNTH-B', qty=XNum('0.45000000000000001'), adj=1)]
def stage_payload(tok):
    with sqlite3.connect(db) as c:
        return json.loads(c.execute('SELECT payload FROM qs_stage WHERE token=?', (tok,)).fetchone()[0])
def set_payload(tok, pl):
    with sqlite3.connect(db) as c:
        c.execute('UPDATE qs_stage SET payload=? WHERE token=?', (json.dumps(pl), tok))
pl_new = preview(qs_file(LEG), 'gammel.xlsx')
shown = card_for(pl_new['groups']['split']['items'], INST(125))['sum']['quantity']
payload = stage_payload(pl_new['token'])
check(payload.get('calc') == qs.CALC and all('quantity' in r['_xnum'] for r in payload['records']),
      f"En ny forhåndsvisning gemmer beregningsmarkøren ({payload.get('calc')}) og _xnum")
legacy = json.loads(json.dumps(payload))
legacy.pop('calc', None)
for r in legacy['records']: r.pop('_xnum', None)
alt = next(g for g in qs.groups(legacy['records']) if g['kind'] == 'split')['rec']['quantity']
check(shown == '1.00' and alt != shown, f'Risikoen: uden _xnum giver den nye regel en anden sum ({alt}) end den viste ({shown})')
for name, mutate in (('uden markør og uden _xnum (ældre udgave)', lambda pl: legacy),
                     ('med _xnum, men uden markør', lambda pl: {k: v for k, v in pl.items() if k != 'calc'}),
                     ('med en anden markør', lambda pl: dict(pl, calc='qs-groups-1'))):
    pv_l = preview(qs_file(LEG), 'gammel.xlsx')
    set_payload(pv_l['token'], mutate(stage_payload(pv_l['token'])))
    before = dump()
    try:
        qs.confirm(db, pv_l['token'], 'Anna'); check(False, f'Bekræftelse {name} afvises')
    except qs.Stale as e:
        check('ældre udgave' in str(e) and 'Intet er gemt' in str(e), f'Bekræftelse {name}: afvist som forældet (409)')
    check(dump() == before, f'{name}: intet er gemt (QS-linjer, delrækker, importer, aktivitetslog og forhåndsvisning uændret)')
    try:
        qs.stage_groups(db, pv_l['token'], 'split', 0); check(False, f'"Vis 25 grupper mere" {name} afvises')
    except qs.Gone as e:
        check('ældre udgave' in str(e), f'"Vis 25 grupper mere" {name}: afvist (410)')
    qs.cancel(db, pv_l['token'])
check(ncount('SELECT COUNT(*) FROM qs_lines WHERE instance=?', INST(125)) == 0, 'Enheden er ikke gemt af en afvist forhåndsvisning')
r_ok = qs.confirm(db, pl_new['token'], 'Anna')
check(r_ok.get('ok') and ncount('SELECT COUNT(*) FROM qs_lines WHERE instance=? AND quantity=?', INST(125), shown) == 1,
      f'En ny forhåndsvisning (med markør) gemmer præcis den viste sum ({shown})')

print('14) QS-listen (PR 2, designspec afsnit 8–9): samlede linjer, delrækker, "Opdelt på flere", importlinjen, intet skrives:')
before = dump()
L = qs.list_lines(db, {'limit': '1000'})
R = {}
for r in L['rows']:
    R.setdefault(r['instance'], []).append(r)
r5, r19 = R[INST(5)][0], R[INST(19)][0]
check(r5['parts'] == 4 and r5['architecture'] == qs.SPLIT_LABEL and r5['quantity'] == '0.92' and r5['adj_opportunity'] == '100',
      f"Samlet linje: 4 delrækker, Architecture '{qs.SPLIT_LABEL}', Quantity = summen 0.92 ({r5['parts']}, {r5['architecture']}, {r5['quantity']})")
check(r19['parts'] == 1 and r19['architecture'] == 'SYNTH-0', 'Almindelig linje: 1 delrække og sin egen Architecture')
check(set(L['stats']) == set(qs.MATCH_ORDER) | {'lines'} and 'sum' not in json.dumps(L['stats']), 'Nøgletallene er uændrede (ingen nye tal eller summer)')
check(L['import']['lines'] == 1 and L['import']['split'] == 1, f"Importlinjen: QS-linjer i seneste import og heraf samlede ({L['import']})")
r14 = sorted(R[INST(14)], key=lambda r: r['d_item_end'])
d14 = (END - datetime.timedelta(days=365)).strftime('%d-%m-%Y')
check(r14[0]['state'] == 'period_other' and r14[0]['note'] == f'Tidligere fornyelse (PYRR): QS {d14} · Cisco {END.strftime("%d-%m-%Y")}. Tæller ikke med.',
      f"Forklaringen: 'Tidligere fornyelse (PYRR): QS … · Cisco …. Tæller ikke med.' ({r14[0]['note']})")
check(r14[1]['state'] == 'matched' and all(r['parts'] == 2 for r in r14), 'PYRR og FYRR: to samlede linjer med hver 2 delrækker')
vals = qs.list_values(db, {'col': 'architecture'})['values']
check(any(v['v'] == qs.SPLIT_LABEL for v in vals), f"Kolonnefilteret Architecture har værdien '{qs.SPLIT_LABEL}'")
only = qs.list_lines(db, {'cf': json.dumps({'architecture': {'in': [qs.SPLIT_LABEL]}}), 'limit': '1000'})
check(only['total'] > 0 and all(r['parts'] > 1 for r in only['rows']), f"Filteret '{qs.SPLIT_LABEL}' viser kun samlede linjer ({only['total']})")
top = qs.list_lines(db, {'sort': 'parts', 'dir': 'desc'})['rows'][0]
check(top['parts'] == 4, f"Kolonnen Delrækker kan sorteres (højeste først: {top['parts']})")
srt = [r['quantity'] for r in qs.list_lines(db, {'sort': 'quantity', 'dir': 'desc', 'cf': json.dumps({'architecture': {'in': [qs.SPLIT_LABEL]}})})['rows']]
check(srt == sorted(srt, key=lambda v: float(v or 0), reverse=True) and '0.92' == srt[-1], f'Sortering på Quantity bruger summen (fælles talsortering) ({srt})')
P = qs.line_parts(db, r5['qs_id'])
check(P['current'] and [x['row'] for x in P['current']['parts']] == [10, 11, 12, 13] and [x['quantity'] for x in P['current']['parts']] == ['0.47', '0.36', '0.08', '0.01'],
      f"Delrækker fra linjens seneste import, uændrede ({P['current'] and [x['quantity'] for x in P['current']['parts']]})")
check(P['sum'] == {'quantity': '0.92', 'adj_opportunity': '100'}, f"Sum på QS-linjen = linjens værdier ({P['sum']})")
check(len(P['earlier']) == 2 and all(len(g['parts']) == 4 for g in P['earlier']) and all(g['import']['id'] < P['current']['import']['id'] for g in P['earlier'])
      and P['earlier'][0]['parts'][0]['quantity'] == '0.55', 'Tidligere importer (kun sporbarhed): 2 imports med hver 4 delrækker, nyeste først')
check(qs.line_parts(db, r19['qs_id'])['current'] is None, 'Almindelig linje: ingen delrækker')
for bad in ('', 'x', '999999'):
    try: qs.line_parts(db, bad); check(False, f'Ugyldig linje {bad!r} afvises')
    except ValueError: pass
check(dump() == before, 'QS-listen og delrækkerne skriver intet i databasen')

for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    try: os.remove(x)
    except OSError: pass
print()
if fails:
    print(f'{len(fails)} FEJL'); sys.exit(1)
print('ALLE #253-TESTS OK')
