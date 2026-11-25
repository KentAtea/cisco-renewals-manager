"""#253 tilbudsalternativer (v1.63.0, ejerens beslutninger B1–B3 17-11-2026, krav T1–T8, afsnit 15.1, designspec afsnit 4–6):
rækker på samme enhed + [D Item End Date], hvor kun Tilbuds nr., Beskrivelse og Status (og evt. Architecture-felterne inden
for et tilbud) er forskellige, bliver ÉN QS-linje med alle alternativer bevaret som delrækker. Intet vælges, intet lægges
sammen på tværs. Andre forskelle er stadig konflikter. Forhåndsvisning = Gem, qs-groups-10, genimport, migration.
Uden server. Kun opdigtede data (instans 9900xx, SYNTH-…, TQ-…, TESTKUNDE ALFA A/S, Anna/Bo/Carl).
Kør fra repo-roden: python tests/qs_alt_253_test.py"""
import os, sys, io, json, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, renewal, qs

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/qs_alt_253_test.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

T = datetime.date.today()
END = T + datetime.timedelta(days=90)
INST = lambda n: str(990000 + n)
SER = lambda n: 'SYNTH-S%d' % n
PROD = 'SYNTH-P1'
N_UNITS = 30

# Ciscos linjer (CCW-R Service) for alle enheder, så QS-linjerne kan matches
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
         'end': '[D Item End Date]', 'cancelled': 'Line Cancelled', 'status': 'Status', 'descr': 'Beskrivelse', 'offer': 'Tilbuds nr.',
         'debno': 'Debitor Nummer', 'sel': 'Servicetilstand', 'owner': 'Service Ansvarlig'}
def q(n, **kw):
    d = {h: '' for h in QS_HEADERS}
    d.update({'TableName': 'FYRR', 'InstansId': INST(n), 'SerieNummer': SER(n), '[D Item Name]': PROD, 'D Service Level': 'SNT',
              '[D Item End Date]': xd(END), '[D Item Begin Date]': xd(END - datetime.timedelta(days=365)), 'Debitor Navn': 'TESTKUNDE ALFA A/S',
              'Debitor Nummer': '100200', 'Look-Up Customer Name': 'TESTKUNDE ALFA A/S', 'Service Ansvarlig': 'Bo', 'KAM': 'Carl',
              'Architecture': 'SYNTH-A', 'Quantity': 1, '[Adjusted Opportunity]': 100, 'Line Cancelled': 'No', 'Status': '',
              'Beskrivelse': '', 'Tilbuds nr.': 'TQ-1000'})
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
def one(sql, *a):
    with sqlite3.connect(db) as c: return c.execute(sql, a).fetchone()
def preview(blob, name='qs.xlsx'):
    return qs.preview(db, blob, name, 'Anna', qs.detect(blob)['sheet'])
def all_cards(p, kind):
    out, page = list(p['groups'][kind]['items']), p['groups'][kind]
    while len(out) < page['total']:
        page = qs.stage_groups(db, p['token'], kind, len(out)); out += page['items']
    return out
def card_for(cards, n):
    return next((c for c in cards if c['key'].get('instance') == INST(n)), None)

ROWS = [
    # E1: kun Beskrivelse forskellig -> 1 linje, 2 alternativer
    q(1, descr='Tilbud 1 år'), q(1, descr='Tilbud 3 år'),
    # E2: fire alternativer med hver sit Tilbuds nr.
    q(2, descr='Tilbud 1 år', offer='TQ-1'), q(2, descr='Tilbud 2 år', offer='TQ-2'),
    q(2, descr='Tilbud 3 år', offer='TQ-3'), q(2, descr='Tilbud 5 år', offer='TQ-4'),
    # E3: hvert alternativ er delt på Architecture A/B -> sum kun inden for alternativet (aldrig 2 / 350)
    q(3, descr='Tilbud 1 år', arch='SYNTH-A', qty=0.6, adj=60), q(3, descr='Tilbud 1 år', arch='SYNTH-B', qty=0.4, adj=40),
    q(3, descr='Tilbud 3 år', arch='SYNTH-A', qty=0.6, adj=150), q(3, descr='Tilbud 3 år', arch='SYNTH-B', qty=0.4, adj=100),
    # E4: kun Status forskellig
    q(4, status='Åben'), q(4, status=''),
    # E5: Beskrivelse + Line Cancelled -> konflikt
    q(5, descr='Tilbud 1 år', cancelled='No'), q(5, descr='Tilbud 3 år', cancelled='Yes'),
    # E6: Beskrivelse + Debitor Nummer -> konflikt
    q(6, descr='Tilbud 1 år', debno='100200'), q(6, descr='Tilbud 3 år', debno='100300'),
    # E7: som E3, men én 1 år-række har tom Architecture -> hele gruppen konflikt
    q(7, descr='Tilbud 1 år', arch='SYNTH-A', qty=0.6, adj=60), q(7, descr='Tilbud 1 år', arch='', qty=0.4, adj=40),
    q(7, descr='Tilbud 3 år', arch='SYNTH-A', qty=0.6, adj=150), q(7, descr='Tilbud 3 år', arch='SYNTH-B', qty=0.4, adj=100),
    # E8: Beskrivelse forskellig, PYRR og FYRR med samme slutdato -> konflikt
    q(8, descr='Tilbud 1 år', table='PYRR'), q(8, descr='Tilbud 3 år', table='FYRR'),
    # E9: "Tilbud 3 år" to gange (helt ens) + "Tilbud 1 år" -> 2 alternativer, den ens række tælles én gang
    q(9, descr='Tilbud 3 år'), q(9, descr='Tilbud 1 år'), q(9, descr='Tilbud 3 år'),
    # E10a: tom Beskrivelse / "Tilbud 3 år", samme Tilbuds nr. (B3)
    q(10, descr='', offer='TQ-1001'), q(10, descr='Tilbud 3 år', offer='TQ-1001'),
    # E10b: alle tre tilbudsfelter tomme / TQ-1002 "Tilbud 3 år" "Afventer Kunden" (B3)
    q(11, descr='', offer='', status=''), q(11, descr='Tilbud 3 år', offer='TQ-1002', status='Afventer Kunden'),
    # Antal/beløb forskellige mellem alternativer (én række hver) -> står kun på alternativerne (T4)
    q(12, descr='Tilbud 1 år', qty=1, adj=100), q(12, descr='Tilbud 3 år', qty=1, adj=250),
    # Tommarkør i Beskrivelse (#252) = tom -> samme alternativ som den tomme -> ens gentagelse, ingen alternativer
    q(13, descr='-'), q(13, descr=''),
    # Tilbudsfelt + ikke et tal i et delt alternativ -> konflikt (T7)
    q(14, descr='Tilbud 1 år', arch='SYNTH-A', qty='abc'), q(14, descr='Tilbud 1 år', arch='SYNTH-B', qty=0.5),
    q(14, descr='Tilbud 3 år'),
    # HTML i Beskrivelse (sikres i brugerfladen – serveren sender rå tekst)
    q(15, descr='<b>Tilbud</b> 1 år'), q(15, descr='Tilbud 3 år'),
    # 22 alternativer (designspec 5.9 – serveren sender alle)
    *[q(16, descr=f'Tilbud {i} md.', offer=f'TQ-16{i:02d}') for i in range(1, 23)],
    # Almindelige: enkeltstående, Architecture-opdeling uden tilbudsforskel, ens gentagelse
    q(17), q(18, arch='SYNTH-A', qty=0.5, adj=50), q(18, arch='SYNTH-B', qty=0.5, adj=50), q(19), q(19),
]
BLOB = qs_file(ROWS)

print('1) Reglen (qs.groups / qs._judge):')
check(qs.OFFER_VARY == ('offer', 'description', 'qs_status'), 'Tilbudsfelterne står ét sted (qs.OFFER_VARY)')
check(not set(qs.OFFER_VARY) & set(qs.SPLIT_VARY), 'Tilbudsfelterne er IKKE i SPLIT_VARY (alternativer lægges aldrig sammen)')
check(qs.CALC == 'qs-groups-10', f'Beregningsmarkøren er qs-groups-10 ({qs.CALC})')
check('offers' in qs.GROUP_KINDS and qs.GROUP_KINDS.index('offers') == 2, 'Fjerde slags gruppe "offers" mellem opdeling og konflikt')
recs, meta = qs.parse(BLOB)
gs = qs.groups(recs)
by = {}
for g in gs:
    by.setdefault(g['recs'][0]['instance'], []).append(g)
exp = {1: 'offers', 2: 'offers', 3: 'offers', 4: 'offers', 5: 'conflict', 6: 'conflict', 7: 'conflict', 8: 'conflict', 9: 'offers',
       10: 'offers', 11: 'offers', 12: 'offers', 13: 'same', 14: 'conflict', 15: 'offers', 16: 'offers', 17: 'single', 18: 'split', 19: 'same'}
for n, k in exp.items():
    got = [g['kind'] for g in by.get(INST(n), [])]
    check(got == [k], f'Enhed {n}: {k} (fik {got})')
G = lambda n: by[INST(n)][0]
check(len(G(1)['alts']) == 2 and len(G(2)['alts']) == 4 and len(G(9)['alts']) == 2 and len(G(16)['alts']) == 22,
      'E1: 2, E2: 4, E9: 2 og 22 alternativer')
check(len(G(10)['alts']) == 2 and len(G(11)['alts']) == 2, 'E10a/E10b (B3): tomme tilbudsfelter er også et alternativ')
r1 = G(1)['rec']
check(r1['offer'] == '' and r1['description'] == '' and r1['qs_status'] == '', 'E1 (T5): tilbudsfelterne er tomme på linjen – intet vælges')
check(r1['quantity'] == '1' and r1['adj_opportunity'] == '100', f"E1 (T4): fælles Quantity/beløb én gang ({r1['quantity']}/{r1['adj_opportunity']})")
r3 = G(3)['rec']
check(r3['quantity'] == '1.0' and r3['adj_opportunity'] == '', f"E3: Quantity 1 (ens i begge), beløb tomt – aldrig 2 / 350 ({r3['quantity']}/{r3['adj_opportunity']})")
check(r3['architecture'] == '', 'E3: Architecture tom på linjen (står på delrækkerne)')
r12 = G(12)['rec']
check(r12['quantity'] == '1' and r12['adj_opportunity'] == '', 'Forskelligt beløb mellem alternativer: kun på alternativerne (T4)')
check(G(9)['rec']['quantity'] == '1', 'E9: ens gentagelse i et alternativ summeres ikke')
check(len(G(3)['parts']) == 4 and [p['alt_no'] for p in G(3)['parts']] == ['1', '1', '2', '2'], 'E3 (T6): alle 4 rækker er delrækker med alternativnummer')
check(len(G(9)['parts']) == 3 and [p['alt_no'] for p in G(9)['parts']] == ['1', '1', '2'], 'E9 (T6): også den ens række gemmes (alternativ 1 = første række)')
check([p['description'] for p in G(1)['parts']] == ['Tilbud 1 år', 'Tilbud 3 år'], 'E1: delrækkerne har deres egen Beskrivelse')
why = lambda n: [t for t, _ in G(n)['why']]
check(why(5) == ['Line Cancelled er forskellig.'] and G(5)['marked'] == {'cancelled'}, f'E5: årsag kun Line Cancelled ({why(5)})')
check(why(6) == ['Debitor Nummer er forskellig.'], f'E6: årsag kun Debitor Nummer ({why(6)})')
check(any('Architecture er tom i række' in t for t in why(7)), f'E7: "Architecture er tom i række …" ({why(7)})')
check('PYRR og FYRR har samme slutdato.' in why(8), f'E8: PYRR og FYRR ({why(8)})')
check(any('kan ikke læses som tal' in t for t in why(14)), f'Ikke et tal i et delt alternativ = konflikt ({why(14)})')
cnt = qs.group_counts(gs)
check(cnt['offers_groups'] == 10 and cnt['offers_rows'] == 2 + 4 + 4 + 2 + 3 + 2 + 2 + 2 + 2 + 22,
      f"Tallene: {cnt['offers_groups']} grupper, {cnt['offers_rows']} rækker med tilbudsalternativer")
check(cnt['single_rows'] + cnt['same_rows'] + cnt['split_rows'] + cnt['offers_rows'] + cnt['conflict_rows'] == len(recs),
      'Rækker i filen = enkeltstående + rækkerne i de fire slags grupper (regnestykket går op)')

print('2) Forhåndsvisningen og gruppekortet (designspec 4–6):')
p = preview(BLOB)
c = p['counts']
check(c['offers_groups'] == cnt['offers_groups'] and c['offers_rows'] == cnt['offers_rows'], 'Forhåndsvisningens tal = reglens tal')
lines = c['single_rows'] + c['same_groups'] + c['split_groups'] + c['offers_groups']
check(c['new'] + c['changed'] + c['unchanged'] == lines, f'QS-linjer = enkeltstående + grupper (ens, opdeling, tilbud) = nye + ændrede + uændrede ({lines})')
check(set(p['groups']) == set(qs.GROUP_KINDS) and p['groups']['offers']['total'] == 10, 'Gruppekort for tilbudsalternativer i svaret')
oc = all_cards(p, 'offers')
k1 = card_for(oc, 1)
check(k1['kind'] == 'offers' and [a['no'] for a in k1['alts']] == [1, 2], 'E1: én række pr. alternativ')
check([f['key'] for f in k1['fields'] if f.get('offer')] == ['offer', 'qs_status', 'description'], 'Tilbudsfelterne vises altid (i filens kolonnerækkefølge)')
check({f['key']: f['diff'] for f in k1['fields']} == {'offer': False, 'qs_status': False, 'description': True, 'quantity': False, 'adj_opportunity': False},
      '"forskellig" kun på felter, der er forskellige')
check(k1['line']['quantity'] == {'same': True, 'v': '1', 'n': '1'}, 'Fodrækken: ens antal -> værdien én gang ("ens i alle N")')
check(k1['diff'] == ['Beskrivelse'], f"Forskelligt i gruppen: {k1['diff']}")
k3 = card_for(oc, 3)
check(k3['split'] == 2 and all(a['split'] and len(a['parts']) == 2 for a in k3['alts']), 'E3: begge alternativer er delt, delrækkerne medfølger')
check([a['n'].get('adj_opportunity') for a in k3['alts']] == ['100', '250'], 'E3: summen inden for hvert alternativ (100 og 250)')
check(k3['line']['adj_opportunity']['same'] is False and k3['line']['adj_opportunity']['v'] == '', 'E3: beløbet står kun på alternativerne')
check(k3['cross'] == {'quantity': '2.0', 'adj_opportunity': '350'}, f"E3: summen på tværs, der IKKE sker (2,0 og 350) ({k3['cross']})")
check(any(f['key'] == 'architecture' for f in k3['fields']) and not any(f['key'] == 'architecture' for f in k1['fields']),
      'Architecture vises kun, når et alternativ er delt')
k9 = card_for(oc, 9)
check(k9['alts'][0]['rows'] == [ROWS.index(q(9, descr='Tilbud 3 år')) + 2, ROWS.index(q(9, descr='Tilbud 3 år')) + 4] and k9['alts'][0]['same'],
      'E9: "Rækker i filen" = de to ens rækker, markeret helt ens')
k15 = card_for(oc, 15)
check(k15['alts'][0]['v']['description'] == '<b>Tilbud</b> 1 år', 'Rå tekst i svaret (brugerfladen sikrer mod HTML)')
check(len(card_for(oc, 16)['alts']) == 22, 'Over 20 alternativer: serveren sender alle (brugerfladen viser 20 + "Vis alle")')
k11 = card_for(oc, 11)
check(k11['alts'][0]['v'] == {'offer': '', 'qs_status': '', 'description': '', 'architecture': 'SYNTH-A', 'quantity': '1', 'adj_opportunity': '100'},
      'E10b: alternativet med tomme tilbudsfelter vises med tomme værdier')
cc = all_cards(p, 'conflict')
k5 = card_for(cc, 5)
check([f['key'] for f in k5['fields']][:2] == ['cancelled', 'description'] and [f['reason'] for f in k5['fields']][:2] == [True, False],
      'E5: årsagsfeltet først med "Årsag", tilbudsfeltet efter uden "Årsag"')
check(k5['offer_note'] is True and card_for(cc, 8)['offer_note'] is True, 'Konfliktkort med tilbudsforskel: den ekstra forklaring')
check(card_for(cc, 7)['why'] and any('Architecture er tom' in w for w in card_for(cc, 7)['why']), 'E7: konfliktkortet nævner den tomme Architecture')
p2 = qs.stage_groups(db, p['token'], 'offers', 0)
check(p2['total'] == 10 and len(p2['items']) == 10, '"Vis 25 grupper mere" kan hente tilbudsalternativer (kun læsning)')

print('3) Gem = forhåndsvisningen, lager (T3, T6) og match:')
nlines0 = one('SELECT COUNT(*) FROM qs_lines')[0]
r = qs.confirm(db, p['token'], 'Anna')
check(r['counts']['new'] == lines and r['counts']['offers_groups'] == 10, f"Gem: {r['counts']['new']} nye linjer = forhåndsvisningen")
check(one('SELECT COUNT(*) FROM qs_lines')[0] - nlines0 == lines, 'Én QS-linje pr. gruppe – ingen ekstra linjer')
for n in (5, 6, 7, 8, 14):
    check(one('SELECT COUNT(*) FROM qs_lines WHERE instance=?', INST(n))[0] == 0, f'Enhed {n} (konflikt) er ikke gemt')
l1 = one('SELECT id,offer,description,qs_status,quantity,match_state FROM qs_lines WHERE instance=?', INST(1))
check(l1[1:5] == ('', '', '', '1'), f'E1: linjen gemt med tomme tilbudsfelter og Quantity 1 ({l1[1:5]})')
check(l1[5] == 'matched', f'E1 (T3): sikkert matchet til Ciscos linje – ikke "flere mulige" ({l1[5]})')
with sqlite3.connect(db) as cx:
    cols = {x[1] for x in cx.execute('PRAGMA table_info(qs_line_parts)')}
    pr = cx.execute('SELECT p.alt_no,p.offer,p.description,p.qs_status,p.architecture,p.quantity,p.adj_opportunity FROM qs_line_parts p JOIN qs_lines q '
                    'ON q.id=p.line_id WHERE q.instance=? ORDER BY p.row_number', (INST(3),)).fetchall()
    pr11 = cx.execute('SELECT p.alt_no,p.offer,p.description,p.qs_status FROM qs_line_parts p JOIN qs_lines q ON q.id=p.line_id WHERE q.instance=? '
                      'ORDER BY p.row_number', (INST(11),)).fetchall()
    n9 = cx.execute('SELECT COUNT(*) FROM qs_line_parts p JOIN qs_lines q ON q.id=p.line_id WHERE q.instance=?', (INST(9),)).fetchone()[0]
    split18 = cx.execute('SELECT p.alt_no,p.offer FROM qs_line_parts p JOIN qs_lines q ON q.id=p.line_id WHERE q.instance=?', (INST(18),)).fetchall()
    rr = cx.execute("SELECT qs_id,ident FROM renewal_rows WHERE src='cisco' AND instance=?", (INST(1),)).fetchall()
    edits = cx.execute('SELECT COUNT(*) FROM renewal_edits').fetchone()[0]
check(set(qs.OFFER_PART_FIELDS) <= cols, 'qs_line_parts har alternativnummer og tilbudsfelterne')
check(pr == [('1', 'TQ-1000', 'Tilbud 1 år', '', 'SYNTH-A', '0.6', '60'), ('1', 'TQ-1000', 'Tilbud 1 år', '', 'SYNTH-B', '0.4', '40'),
             ('2', 'TQ-1000', 'Tilbud 3 år', '', 'SYNTH-A', '0.6', '150'), ('2', 'TQ-1000', 'Tilbud 3 år', '', 'SYNTH-B', '0.4', '100')],
      'E3: alle rækker gemt uændret med alternativ og tilbudsfelter')
check(pr11 == [('1', '', '', ''), ('2', 'TQ-1002', 'Tilbud 3 år', 'Afventer Kunden')], 'E10b: begge alternativer gemt')
check(n9 == 3, 'E9: alle tre rækker gemt')
check(split18 and all(a == '' and o == '' for a, o in split18), 'Almindelig Architecture-opdeling: intet alternativnummer (uændret)')
check(len(rr) == 1 and rr[0][0] == l1[0], 'Fornyelsesoverblikket: én Cisco-linje med QS-linjen (qs_id)')
check(edits == 0, 'Ingen status eller kommentar skrevet (renewal_edits tom)')

print('4) Genimport (T8) og ændret antal alternativer (15.1):')
p = preview(BLOB)
check(p['counts']['new'] == 0 and p['counts']['changed'] == 0, f"Samme fil igen: 0 nye / 0 ændrede ({p['counts']['new']}/{p['counts']['changed']})")
qs.confirm(db, p['token'], 'Anna')
ROWS3 = [x for x in ROWS if x['InstansId'] != INST(1)] + [q(1, descr='Tilbud 1 år'), q(1, descr='Tilbud 3 år'), q(1, descr='Tilbud 5 år', adj=400)]
p = preview(qs_file(ROWS3))
check(p['counts']['new'] == 0 and p['counts']['changed'] == 0, 'E1 med 3 alternativer (og et andet beløb): ikke "ændret"')
qs.confirm(db, p['token'], 'Anna')
l1b = one('SELECT adj_opportunity,quantity FROM qs_lines WHERE instance=?', INST(1))
check(l1b == ('100', '1'), f'Tom værdi på linjen overskriver intet gemt ({l1b})')
with sqlite3.connect(db) as cx:
    latest = cx.execute('SELECT COUNT(*) FROM qs_line_parts p JOIN qs_lines q ON q.id=p.line_id AND p.import_id=q.last_import WHERE q.instance=?',
                        (INST(1),)).fetchone()[0]
check(latest == 3, 'De 3 alternativer fra seneste import er gemt (tidligere importers alternativer bevares)')
# En gemt tilbudsværdi (fra en fil med kun én række) overskrives ikke af tilbudsalternativer
ROWS4 = [x for x in ROWS3 if x['InstansId'] != INST(17)] + [q(17, offer='TQ-OLD', descr='Gammelt tilbud')]
p = preview(qs_file(ROWS4)); qs.confirm(db, p['token'], 'Anna')
check(one('SELECT offer FROM qs_lines WHERE instance=?', INST(17))[0] == 'TQ-OLD', 'Enhed 17: TQ-OLD gemt (én række)')
ROWS5 = [x for x in ROWS4 if x['InstansId'] != INST(17)] + [q(17, offer='TQ-OLD', descr='Gammelt tilbud'), q(17, offer='TQ-NY', descr='Nyt tilbud')]
p = preview(qs_file(ROWS5))
check(p['counts']['changed'] == 0, 'Enhed 17 bliver tilbudsalternativer: ikke "ændret" (tomme tilbudsfelter)')
qs.confirm(db, p['token'], 'Anna')
check(one('SELECT offer,description FROM qs_lines WHERE instance=?', INST(17)) == ('TQ-OLD', 'Gammelt tilbud'), 'Den gemte værdi overskrives ikke')

print('5) E11: en gruppe, der var konflikt efter den gamle regel, bliver en ny linje:')
E11 = lambda: [q(20, descr='Tilbud 1 år'), q(20, descr='Tilbud 3 år')]
ROWS6 = ROWS5 + E11()
saved = qs.OFFER_VARY
qs.OFFER_VARY = ()   # den gamle regel (v1.62.1): tilbudsfelterne er ikke tilladt at være forskellige
try:
    p = preview(qs_file(ROWS6))
    check(p['counts']['offers_groups'] == 0 and p['counts']['new'] == 0, 'Gammel regel: E11 er en konflikt og gemmes ikke')
    qs.confirm(db, p['token'], 'Anna')
finally:
    qs.OFFER_VARY = saved
check(one('SELECT COUNT(*) FROM qs_lines WHERE instance=?', INST(20))[0] == 0, 'E11 ikke gemt efter den gamle regel')
p = preview(qs_file(ROWS6))
check(p['counts']['new'] == 1 and p['counts']['changed'] == 0, f"Ny regel: E11 = 1 ny linje ({p['counts']['new']}/{p['counts']['changed']})")
qs.confirm(db, p['token'], 'Anna')
p = preview(qs_file(ROWS6))
check(p['counts']['new'] == 0 and p['counts']['changed'] == 0, 'Samme fil igen: 0 / 0')
qs.cancel(db, p['token'])

print('6) Ældre forhåndsvisning afvises (qs-groups-9):')
p = preview(qs_file(ROWS6))
with sqlite3.connect(db) as cx:
    pl = json.loads(cx.execute('SELECT payload FROM qs_stage WHERE token=?', (p['token'],)).fetchone()[0]); pl['calc'] = 'qs-groups-9'
    cx.execute('UPDATE qs_stage SET payload=? WHERE token=?', (json.dumps(pl), p['token']))
try:
    qs.stage_groups(db, p['token'], 'offers', 0); check(False, '"Vis flere" med qs-groups-9 afvises')
except qs.Gone:
    check(True, '"Vis flere" med qs-groups-9 afvises (410)')
try:
    qs.confirm(db, p['token'], 'Anna'); check(False, 'Gem med qs-groups-9 afvises')
except qs.Stale:
    check(True, 'Gem med qs-groups-9 afvises (409) – intet gemt')

print('7) Migration: en database fra før kolonnerne:')
old = os.path.abspath('tdb/qs_alt_253_old.db')
for x in (old, old + '-wal', old + '-shm'):
    if os.path.exists(x): os.remove(x)
with sqlite3.connect(old) as cx:
    cx.execute('CREATE TABLE qs_line_parts (id INTEGER PRIMARY KEY, line_id INTEGER, import_id INTEGER, row_number INTEGER, '
               'architecture TEXT, quantity TEXT, adj_opportunity TEXT, source_table TEXT, otrr_adjusted TEXT)')
    cx.execute("INSERT INTO qs_line_parts(line_id,import_id,row_number,architecture,quantity,adj_opportunity,source_table,otrr_adjusted) "
               "VALUES(1,1,2,'SYNTH-A','0.5','50','FYRR','')")
qs.setup(old)
with sqlite3.connect(old) as cx:
    cols = [x[1] for x in cx.execute('PRAGMA table_info(qs_line_parts)')]
    row = cx.execute('SELECT architecture,quantity,alt_no,offer FROM qs_line_parts').fetchone()
    try:
        cx.execute("UPDATE qs_line_parts SET alt_no='1'"); upd = True
    except sqlite3.DatabaseError:
        upd = False
check(cols[-4:] == ['alt_no', 'offer', 'description', 'qs_status'], f'Kolonnerne er tilføjet ({cols[-4:]})')
check(row == ('SYNTH-A', '0.5', None, None), 'Gemte delrækker er uændrede (nye kolonner tomme)')
check(not upd, 'Delrækker kan stadig ikke ændres (trigger)')
qs.setup(old)   # anden opstart ændrer intet
check([x[1] for x in sqlite3.connect(old).execute('PRAGMA table_info(qs_line_parts)')] == cols, 'Anden opstart ændrer intet')

print('8) QS-listen indtil PR 2: en linje med tilbudsalternativer er ikke "Samlet af N delrækker":')
L = qs.list_lines(db, {'q': INST(3)})
row3 = next((x for x in L['rows'] if x['instance'] == INST(3)), None)
check(row3 is not None and int(row3['parts']) == 1 and row3['architecture'] != qs.SPLIT_LABEL, 'E3-linjen: Delrækker 1 og ikke "Opdelt på flere"')
L = qs.list_lines(db, {'q': INST(18)})
row18 = next((x for x in L['rows'] if x['instance'] == INST(18)), None)
check(row18 is not None and int(row18['parts']) == 2 and row18['architecture'] == qs.SPLIT_LABEL, 'Almindelig opdeling uændret (2 delrækker)')

print('9) Review AFL-326-2 P1: fælles antal/beløb afhænger ikke af rækkefølge eller skrivemåde:')
import decimal
def grp(recs_):
    return [g for g in qs.groups(recs_) if g['kind'] != 'single']
base, _ = qs.parse(qs_file([q(21, descr='Tilbud 1 år'), q(21, descr='Tilbud 3 år')]))
for f in ('quantity', 'adj_opportunity'):
    a1, a2 = dict(base[0]), dict(base[1])
    a1[f], a1['_xnum'] = '0.55000000000000004', [f]   # Excel-rest i en talcelle
    a2[f], a2['_xnum'] = '0.55', [f]
    v1 = grp([a1, a2])[0]['rec'][f]; v2 = grp([dict(a2, row_number=2), dict(a1, row_number=3)])[0]['rec'][f]
    check(v1 == v2 == '0.55', f'{f}: Excel-rest og 0.55 i begge rækkefølger = 0.55 ({v1}/{v2})')
    b1, b2 = dict(base[0], **{f: '1'}), dict(base[1], **{f: '1.0'})
    b1.pop('_xnum', None); b2.pop('_xnum', None)
    v1 = grp([b1, b2])[0]['rec'][f]; v2 = grp([dict(b2, row_number=2), dict(b1, row_number=3)])[0]['rec'][f]
    check(v1 == v2 == '1.0', f'{f}: 1 og 1,0 i begge rækkefølger = 1.0 ({v1}/{v2})')
    g = grp([a1, a2])[0]
    check([p_[f] for p_ in g['parts']] == ['0.55000000000000004', '0.55'], f'{f}: delrækkerne beholder råteksten')
# Genimport: ombytning og et ekstra numerisk ens alternativ giver 0 ændrede, og værdien på linjen står fast
P1 = lambda order: [x for x in ROWS6 if x['InstansId'] != INST(22)] + order
r1 = [q(22, descr='Tilbud 1 år', qty=1, adj=100), q(22, descr='Tilbud 3 år', qty='1.0', adj='100.00')]
p = preview(qs_file(P1(r1))); qs.confirm(db, p['token'], 'Anna')
first = one('SELECT quantity,adj_opportunity FROM qs_lines WHERE instance=?', INST(22))
check(first == ('1.0', '100.00'), f'Ens tal skrevet forskelligt: den mest præcise skrivemåde ({first})')
for name, rows_ in (('ombyttet', list(reversed(r1))), ('+ et numerisk ens alternativ', r1 + [q(22, descr='Tilbud 5 år', qty='1.00', adj=100)])):
    p = preview(qs_file(P1(rows_)))
    check(p['counts']['changed'] == 0 and p['counts']['new'] == 0, f'Genimport {name}: 0 nye / 0 ændrede ({p["counts"]["new"]}/{p["counts"]["changed"]})')
    qs.confirm(db, p['token'], 'Anna')
    now = one('SELECT quantity,adj_opportunity FROM qs_lines WHERE instance=?', INST(22))
    check(now == first, f'Genimport {name}: værdien på QS-linjen står fast ({now})')
with sqlite3.connect(db) as cx:
    log = cx.execute("SELECT COUNT(*) FROM qs_field_log l JOIN qs_lines q ON q.id=l.line_id WHERE q.instance=?", (INST(22),)).fetchone()[0]
check(log == 0, 'Ingen feltændringer logget for enhed 22')

print('10) Review AFL-326-2 P2: tal uden for grænsen afbryder aldrig forhåndsvisningen:')
check(not qs._num_ok(decimal.Decimal('0E-1000000')) and qs._num_ok(decimal.Decimal('0E+5')) and qs._num_ok(decimal.Decimal('0.000')),
      'Et nul med en million decimaler er uden for grænsen (0, 0E+5 og 0,000 er fine)')
import time
BIG = [q(23, descr='Tilbud 1 år', adj='1e400'), q(23, descr='Tilbud 3 år', adj=100),
       q(24, descr='Tilbud 1 år', qty='0E-1000000'), q(24, descr='Tilbud 3 år', qty='0E-1000000'),
       q(25, descr='Tilbud 1 år', arch='SYNTH-A', adj='0E-1000000'), q(25, descr='Tilbud 1 år', arch='SYNTH-B', adj=1),
       q(25, descr='Tilbud 3 år')]
t0 = time.time()
p = preview(qs_file(BIG))
oc = all_cards(p, 'offers'); cc = all_cards(p, 'conflict')
check(time.time() - t0 < 20, f'Forhåndsvisning og "Vis flere" uden at gå i stå ({time.time() - t0:.1f} sek.)')
k23, k24 = card_for(oc, 23), card_for(oc, 24)
check(k23 and k23['cross']['adj_opportunity'] is None and k23['alts'][0]['n'].get('adj_opportunity') is None,
      '1e400 i et alternativ: ingen sum på tværs og tallet vises som i filen')
check(k24 and k24['line']['quantity']['v'] == '0' and len(json.dumps(k24)) < 5000, 'Nul med ekstrem eksponent i begge: fælles værdi 0 (kort) – aldrig udvidet til en lang tekst')
check(card_for(cc, 25) is not None and any('for stort' in w for w in card_for(cc, 25)['why']), 'Delt alternativ med ekstremt nul = konflikt med årsag')
check(len(json.dumps(p)) < 200000, 'Hele svaret er lille (ingen lange talstrenge)')
p2 = qs.stage_groups(db, p['token'], 'offers', 0)
check(p2['total'] == len(oc), '"Vis 25 grupper mere" giver de samme grupper')
qs.cancel(db, p['token'])

print('11) Review AFL-326-2 P2: årsagsfeltet står før tilbudsfeltet (T7):')
T7 = [q(26, descr='Tilbud 1 år', arch='', qty=0.5), q(26, descr='Tilbud 1 år', arch='', qty=0.4), q(26, descr='Tilbud 3 år'),
      q(27, descr='Tilbud 1 år', arch='SYNTH-A', qty='abc'), q(27, descr='Tilbud 1 år', arch='SYNTH-B', qty=0.5), q(27, descr='Tilbud 3 år')]
p = preview(qs_file(T7)); cc = all_cards(p, 'conflict')
f26 = [(f['key'], f['reason']) for f in card_for(cc, 26)['fields']]
f27 = [(f['key'], f['reason']) for f in card_for(cc, 27)['fields']]
check(f26[0] == ('architecture', True) and f26[1] == ('description', False), f'Tom Architecture: Architecture (Årsag) før Beskrivelse ({f26})')
check(f27[0] == ('quantity', True) and f27[1] == ('description', False), f'Ikke et tal: Quantity (Årsag) før Beskrivelse ({f27})')
qs.cancel(db, p['token'])

print('12) Review AFL-326-4 P2: numerisk ens tal uden for grænsen (1e30 = 10e29) står én gang uden at blive udvidet:')
for f, col in (('quantity', 'qty'), ('adj_opportunity', 'adj')):
    for n, order in ((28, ('1e30', '10e29')), (29, ('10e29', '1e30'))):
        u = n if f == 'quantity' else n + 2
        rows_ = [q(u, descr='Tilbud 1 år', **{col: order[0]}), q(u, descr='Tilbud 3 år', **{col: order[1]})]
        gg = [g for g in qs.groups(qs.parse(qs_file(rows_))[0]) if g['kind'] != 'single']
        check(len(gg) == 1 and gg[0]['kind'] == 'offers' and gg[0]['rec'][f] == '1E+30',
              f'{f} {order}: tilbudsalternativer med fælles værdi 1E+30 ({gg and gg[0]["rec"][f]})')
        check([p_[f] for p_ in gg[0]['parts']] == list(order), f'{f} {order}: delrækkerne beholder råteksten')
BIGROWS = lambda rev: [x for x in ROWS6 if x['InstansId'] not in (INST(28), INST(30))] + \
    ([q(28, descr='Tilbud 1 år', qty='1e30'), q(28, descr='Tilbud 3 år', qty='10e29'),
      q(30, descr='Tilbud 1 år', adj='1e30'), q(30, descr='Tilbud 3 år', adj='10e29')] if not rev else
     [q(28, descr='Tilbud 3 år', qty='10e29'), q(28, descr='Tilbud 1 år', qty='1e30'),
      q(30, descr='Tilbud 3 år', adj='10e29'), q(30, descr='Tilbud 1 år', adj='1e30')])
p = preview(qs_file(BIGROWS(False)))
oc = all_cards(p, 'offers')
k28, k30 = card_for(oc, 28), card_for(oc, 30)
check(k28['line']['quantity'] == {'same': True, 'v': '1E+30', 'n': None} and not next(x for x in k28['fields'] if x['key'] == 'quantity')['diff'],
      'Kortet: Quantity ens i begge ("ens i alle 2", ikke "forskellig") og ikke udvidet')
check(k30['line']['adj_opportunity']['same'] and k30['line']['adj_opportunity']['v'] == '1E+30', 'Kortet: [Adjusted Opportunity] ens i begge')
check(len(json.dumps(k28)) < 5000, 'Ingen lang talstreng i svaret')
qs.confirm(db, p['token'], 'Anna')
check(one('SELECT quantity FROM qs_lines WHERE instance=?', INST(28))[0] == '1E+30' and
      one('SELECT adj_opportunity FROM qs_lines WHERE instance=?', INST(30))[0] == '1E+30', 'Gemt én gang som 1E+30 på begge linjer')
p = preview(qs_file(BIGROWS(True)))
check(p['counts']['new'] == 0 and p['counts']['changed'] == 0, f'Genimport i omvendt rækkefølge: 0 nye / 0 ændrede ({p["counts"]["new"]}/{p["counts"]["changed"]})')
qs.confirm(db, p['token'], 'Anna')
check(one('SELECT quantity FROM qs_lines WHERE instance=?', INST(28))[0] == '1E+30' and
      one('SELECT adj_opportunity FROM qs_lines WHERE instance=?', INST(30))[0] == '1E+30', 'Værdien står fast efter genimport')
gg = [g for g in qs.groups(qs.parse(qs_file([q(32, descr='Tilbud 1 år', qty='1e30'), q(32, descr='Tilbud 3 år', qty='2e30')]))[0]) if g['kind'] != 'single']
check(gg[0]['kind'] == 'offers' and gg[0]['rec']['quantity'] == '', 'Forskellige store tal: står kun på alternativerne')

print('13) Review AFL-326-6 P1: den fælles værdi er det eksakte tal (aldrig afrundet af decimalkonteksten):')
D = decimal.Decimal
EX = [('1234567890123456789012345678901', '1234567890123456789012345678901.0'), ('1e-1000030', '10e-1000031'), ('-5E+40', '-50E+39')]
saved_ctx = decimal.getcontext().prec
for prec in (saved_ctx, 5):   # også med en lav global præcision – resultatet må ikke afhænge af den
    decimal.getcontext().prec = prec
    try:
        for f, col in (('quantity', 'qty'), ('adj_opportunity', 'adj')):
            for a1, a2 in EX:
                for order in ((a1, a2), (a2, a1)):
                    gg = [g for g in qs.groups(qs.parse(qs_file([q(33, descr='Tilbud 1 år', **{col: order[0]}),
                                                                 q(33, descr='Tilbud 3 år', **{col: order[1]})]))[0]) if g['kind'] != 'single']
                    v = gg[0]['rec'][f] if gg and gg[0]['kind'] == 'offers' else None
                    check(v is not None and D(v) == D(a1) and len(v) <= len(a1) + 4,
                          f'præcision {prec}, {f} {order}: fælles værdi {v} = det eksakte tal')
    finally:
        decimal.getcontext().prec = saved_ctx
# Lagring og genimport: den gemte værdi er numerisk lig filens tal, og omvendt rækkefølge ændrer intet
EXROWS = lambda rev: [x for x in ROWS6 if x['InstansId'] not in (INST(34), INST(35))] + [
    r for r in ([q(34, descr='Tilbud 1 år', qty=EX[0][0]), q(34, descr='Tilbud 3 år', qty=EX[0][1]),
                 q(35, descr='Tilbud 1 år', adj=EX[0][0]), q(35, descr='Tilbud 3 år', adj=EX[0][1])][::(-1 if rev else 1)])]
p = preview(qs_file(EXROWS(False))); qs.confirm(db, p['token'], 'Anna')
s34 = one('SELECT quantity FROM qs_lines WHERE instance=?', INST(34))[0]; s35 = one('SELECT adj_opportunity FROM qs_lines WHERE instance=?', INST(35))[0]
check(D(s34) == D(EX[0][0]) and D(s35) == D(EX[0][0]), f'Gemt eksakt: Quantity {s34} og [Adjusted Opportunity] {s35}')
p = preview(qs_file(EXROWS(True)))
check(p['counts']['new'] == 0 and p['counts']['changed'] == 0, f'Genimport i omvendt rækkefølge: 0 nye / 0 ændrede ({p["counts"]["new"]}/{p["counts"]["changed"]})')
qs.confirm(db, p['token'], 'Anna')
check(one('SELECT quantity FROM qs_lines WHERE instance=?', INST(34))[0] == s34 and
      one('SELECT adj_opportunity FROM qs_lines WHERE instance=?', INST(35))[0] == s35, 'Den gemte værdi står fast efter genimport')

print()
print('ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
