"""#234 (ejerens beslutning 03-11-2026): "Ingen svar fra kunden" tæller som Fravalgt (før: I gang, #18). Kun opdigtede data.
Dækker: mapping, åben/lukket, fælles optælling (statuses.measure, periodevindue, Min uge), eksisterende linjer uden ny
registrering, tidligere perioder, prioriteten over Booket (Cisco) (#204) og at de andre statusser er uændrede.
Kør fra repo-roden: python tests/ingen_svar_234_test.py"""
import os, sys, io, json, sqlite3, datetime
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import statuses, ccwr_lines, pmc, renewal, home, subscriptions, periods, period_status, ea_finder

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/ingensvar234.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
ccwr_lines.setup(db); pmc.setup(db); renewal.setup(db); home.setup(db); subscriptions.setup(db)
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
def iso(days): return (T + datetime.timedelta(days=days)).isoformat()
NS = 'Ingen svar fra kunden'

print('1) Mapping i den fælles statusdefinition:')
check(statuses.category(NS) == statuses.DECLINED, f'"{NS}" har kategorien Fravalgt ({statuses.category(NS)})')
check(NS in statuses.DECLINED_STATUSES and NS in statuses.DECLINED_SET and NS in statuses.LOST and NS not in statuses.IN_PROGRESS_STATUSES,
      'Står kun i Fravalgt-listen (DECLINED_STATUSES/DECLINED_SET/LOST), ikke i I gang')
check(NS not in statuses.BOOKED and statuses.category(NS) != statuses.BOOKED_CAT, 'Tæller ikke som Booket')
check(statuses.DECLINED_STATUSES[:7] == ('Take Over', 'Tech refresh', 'Anden partner', 'AP’er fravalgt', 'Cisco Case Tabt', 'Kunden har fravalgt',
                                         'Linje annulleret'), 'De øvrige fravalgsårsager står i samme rækkefølge som før')
check(NS in pmc.CUSTOMER_STATUSES, 'Statusteksten kan stadig vælges (den detaljerede status bevares)')
EXPECT = {'Afventer kunden': 'in_progress', 'Afventer salg': 'in_progress', 'Cisco Case': 'in_progress', 'Kvalificeret': 'in_progress',
          'Sendt Til Riga': 'in_progress', 'Tilbud sendt': 'in_progress', 'Udbud': 'in_progress', 'Cisco Case Vundet': 'in_progress',
          'SFC/SEA': 'booked', 'Booket': 'booked', 'Booket til EOS': 'booked', 'Take Over': 'declined', 'Tech refresh': 'declined',
          'Anden partner': 'declined', 'AP’er fravalgt': 'declined', 'Cisco Case Tabt': 'declined', 'Kunden har fravalgt': 'declined',
          'Linje annulleret': 'declined', '': 'none'}
wrong = {s: statuses.category(s) for s, c in EXPECT.items() if statuses.category(s) != c}
check(not wrong, f'Alle andre statusser har uændret kategori ({wrong or "ingen fejl"})')
check(set(EXPECT) - {''} | {NS} == set(pmc.CUSTOMER_STATUSES), 'Ingen status er tilføjet eller fjernet')

print('2) Åben/lukket:')
check(statuses.state(NS) == 'lost' and statuses.is_closed(NS) and not statuses.is_booked(NS), 'Min uge-tilstand "lost", lukket, ikke booket')
check(statuses.classify(NS, offer='KL-1234') == (statuses.DECLINED, ''), 'Et tilbudsnr. giver ikke afledt "Tilbud sendt" – Fravalgt vinder')
check(statuses.classify(NS, treatment='in_basket') == (statuses.DECLINED, ''), 'En gentegningskladde/tilbudsbehandling gør den ikke I gang')
check(statuses.state('Afventer kunden') == 'open', 'Kontrol: "Afventer kunden" er stadig åben')

print('3) Prioritet over Booket (Cisco) (#204):')
check(statuses.classify(NS, cisco=True) == (statuses.DECLINED, ''), 'SIGNED-række for næste periode: Fravalgt vinder, ingen "Booket (Cisco)"')
check(statuses.classify('Afventer kunden', cisco=True) == (statuses.BOOKED_CAT, statuses.DERIVED_CISCO), 'Kontrol: en I gang-status giver stadig Booket (Cisco)')
check(not renewal.cisco_booked({'customer_status': NS, 'cisco_next': '2027-01-01|2028-01-01', 'nav': ''}), 'renewal.cisco_booked: ikke Booket (Cisco)')

print('4) Fælles formel (statuses.measure):')
m = statuses.measure([statuses.category(s) for s in ('Booket', NS, 'Afventer kunden', '')])
check((m['basis'], m['booked'], m['declined'], m['missing'], m['booked_percent'], m['done_percent']) == (4, 1, 1, 2, 25.0, 50.0),
      f'Bliver i grundlaget, tæller som Fravalgt og færdigbehandlet, ikke som mangler booking ({m})')

print('5) Eksisterende linjer i Fornyelsesoverblikket (uden ny registrering):')
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def dmy(days): return (T + datetime.timedelta(days=days)).strftime('%d-%b-%Y')
def svc(n, end, status='ACTIVE', start=None, contract=None):
    return {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': contract or '9%07d' % n, 'Status': status, 'End Date': dmy(end),
            'Start Date': dmy(start) if start is not None else '', 'PAK/Serial Number': 'FOCN%04d' % n, 'Instance Number': str(234100 + n),
            'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '234', 'End Customer Name': 'TESTKUNDE OMEGA A/S',
            'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
# 1 = Ingen svar (aktiv), 2 = Afventer kunden, 3 = Booket, 4 = tom, 5 = Ingen svar med udløb for 10 dage siden,
# 6 = Ingen svar + Ciscos SIGNED-række for næste periode (samme kontrakt og instans, start dagen efter slut)
rows_x = [svc(n, 20) for n in (1, 2, 3, 4)] + [svc(5, -10), svc(6, 25, contract='96000006')]
rows_x.append(svc(6, 25 + 365, status='SIGNED', start=26, contract='96000006'))
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, r in enumerate(rows_x): ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
wb.close()
p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
renewal.rebuild(db)
def line(n):
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        return dict(c.execute("SELECT * FROM renewal_rows WHERE instance=? AND src='cisco' ORDER BY end_iso LIMIT 1", (str(234100 + n),)).fetchone())
check(line(6).get('cisco_next'), 'Testdata: linje 6 har Ciscos SIGNED-række for næste periode')
STAT = {1: NS, 2: 'Afventer kunden', 3: 'Booket', 5: NS, 6: NS}
for n, st in STAT.items():
    renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'rids': [line(n)['rid']], 'field': 'customer_status', 'value': st, 'build': renewal.current_build(db)})
# Den gemte status skal blive stående som tekst – ingen genregistrering, ingen omskrivning.
with sqlite3.connect(db) as c:
    saved = {r[0]: r[1] for r in c.execute("SELECT ident, customer_status FROM renewal_edits")}
check(sorted(v for v in saved.values() if v == NS) == [NS] * 3, f'Den gemte statustekst er uændret "{NS}" ({len(saved)} rettelser)')

wl = {x['instance']: x for x in renewal.work_lines(db) if x['instance'].startswith('2341')}
check(wl['234101']['cat'] == 'declined' and wl['234101']['state'] == 'lost' and wl['234101']['status'] == NS,
      f"Min uge: Fravalgt/lost, detaljeret status vises uændret ({wl['234101']['cat']}, {wl['234101']['state']}, {wl['234101']['status']!r})")
check(wl['234102']['cat'] == 'in_progress' and wl['234104']['cat'] == 'none' and wl['234103']['cat'] == 'booked', 'De andre linjer har uændret kategori')
rows = {r['instance']: r for r in renewal.search(db, {'q': 'TESTKUNDE OMEGA'})['rows']}
check(rows['234101']['status_cat_key'] == 'declined' and rows['234101']['status_cat'] == 'Fravalgt', 'Fornyelsesoverblikket viser Statuskategori Fravalgt')
check(rows['234106']['status_cat_key'] == 'declined' and not rows['234106'].get('cisco_booked') and rows['234106'].get('cisco_conflict'),
      'Linje med SIGNED-række: Fravalgt, ikke Booket (Cisco), og konfliktmærket vises (Fravalgt vinder – Cisco siger noget andet)')
r5 = line(5)
check(r5['rule'] == 'pyrr_lost' and r5['counts'] == 0, f"Udløbet linje med denne status er ikke en åben mulighed (regel {r5['rule']}, tæller {r5['counts']})")
q_decl = {r['instance'] for r in renewal.search(db, {'q': 'TESTKUNDE OMEGA', 'cat': 'declined'})['rows']}
q_prog = {r['instance'] for r in renewal.search(db, {'q': 'TESTKUNDE OMEGA', 'cat': 'in_progress'})['rows']}
check('234101' in q_decl and '234101' not in q_prog, 'Kategorifilteret: med under Fravalgt, ikke under I gang')
hide = {r['instance'] for r in renewal.search(db, {'cf': json.dumps({'customer': {'in': ['TESTKUNDE OMEGA A/S']}}), 'declined': 'hide'})['rows']}
check('234101' not in hide and '234102' in hide, '"Vis fravalgte" fra skjuler linjen i listen (kun visning)')
exp = renewal.export_xlsx(db, {'q': 'TESTKUNDE OMEGA'})
wbx = openpyxl.load_workbook(io.BytesIO(exp if isinstance(exp, (bytes, bytearray)) else exp[0]), read_only=True)
er = list(wbx.active.iter_rows(values_only=True)); h = list(er[0])
ci, si = h.index('Statuskategori'), next(i for i, x in enumerate(h) if x and 'Instans' in str(x))
check(any(str(r[si]) == '234101' and r[ci] == 'Fravalgt' for r in er[1:]), 'Eksporten skriver Statuskategori Fravalgt')

print('6) Periodevindue og Min uge (samme grundlag og formel):')
w = period_status.window(db, period_status.ranges({'efrom': iso(15), 'eto': iso(30)}), 'line')['stats']
# I vinduet: 1 (Ingen svar), 2 (Afventer kunden), 3 (Booket), 4 (tom), 6 (Ingen svar, SIGNED næste periode)
check((w['basis'], w['booked'], w['declined'], w['missing'], w['booked_percent'], w['done_percent']) == (5, 1, 2, 2, 20.0, 60.0),
      f'Vinduet: 5 i grundlaget, 1 Booket, 2 Fravalgt, 2 mangler booking; Booket % 20, Færdigbehandlet % 60 ({w})')
ov = home.overview(db, {})
q = next(q for q in ov['quarters'] if q['start'] <= iso(20) <= q['end'])
check(q['declined'] >= 2 and q['booked'] >= 1, f"Min uge – kvartalet: linjerne tæller som Fravalgt (Fravalgt {q['declined']}, Booket {q['booked']})")

print('7) Tidligere periode med denne status:')
with sqlite3.connect(db) as c:
    periods.archive(c, 'line', 'I:234199', iso(-40), NS, 'gammel note', 'program', 'Bo', 100.0, 'service', 'TESTKUNDE OMEGA A/S', {'instance': '234199'})
hist = [x for x in renewal.work_lines(db) if x.get('period') == 'tidligere' and x['instance'] == '234199']
check(hist and hist[0]['cat'] == 'declined' and hist[0]['state'] == 'lost', f'Tidligere periode læses som Fravalgt efter den fælles regel ({hist})')
with sqlite3.connect(db) as c:
    check(c.execute("SELECT status, comment FROM period_history WHERE key='I:234199'").fetchone() == (NS, 'gammel note'),
          'Historikkens status og note er uændrede')

print('8) Overblikket bygges om én gang (regelversion):')
with sqlite3.connect(db) as c:
    fp = renewal._fingerprint(c)
check(int(fp.split('|')[0][1:]) >= 13, f'Kontrolnøglen har regelversion v13 eller nyere (#258: v14), så et overblik fra før #234 bygges om ({fp[:4]})')

print('9) PMC-arket og EA Finder følger den fælles kategori:')
with sqlite3.connect(db) as c:
    c.execute('CREATE TABLE IF NOT EXISTS quotes (id INTEGER PRIMARY KEY, name TEXT, draft TEXT, dg TEXT, fx TEXT, fx_date TEXT, version INTEGER, created TEXT, source TEXT, lines TEXT, status TEXT, deleted INTEGER DEFAULT 0)')
def prow(n, days, st):
    return {'row_number': n, 'customer': 'TESTKUNDE SIGMA A/S', 'product': 'C9300-%d' % n, 'serial': 'SG%d' % n, 'instance': str(23400 + n), 'service': 'SNT',
            'expiry': iso(days), 'owner': 'Bo', 'kam': 'Carl', 'customer_status': st, 'comment': '', 'opportunity': '100', 'selection': 'Tilvalgt'}
pmc.save_import(db, 'pmc.xlsx', [prow(1, 30, NS), prow(2, 30, 'Afventer kunden'), prow(3, -10, NS)], {})
dash = pmc.search(db, {'q': 'TESTKUNDE SIGMA'})['dashboard']
check(dash['outstanding'] == 1, f"PMC-arket: kun \"Afventer kunden\" mangler håndtering ({dash['outstanding']})")
sm = ea_finder.customer_summary(db, 'TESTKUNDE SIGMA A/S')
check(sm['unhandled'] == 1 and sm['overdue'] == 0 and sm['pending_followup'] == 1,
      f"EA Finder: 1 ikke afsluttet, 0 overskredne, 1 til opfølgning (kun Afventer kunden) ({sm['unhandled']}, {sm['overdue']}, {sm['pending_followup']})")
check(sm['status'].get(NS) == 2, 'EA Finder: optællingen pr. detaljeret status bevarer teksten')

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
