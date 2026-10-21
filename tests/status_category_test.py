"""v1.24.0 (issue #18): fire overordnede statuskategorier – Ikke behandlet / I gang / Booket / Fravalgt. Kun opdigtede data.
Kør fra repo-roden: python tests/status_category_test.py"""
import os, sys, io, sqlite3, datetime
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import statuses, ccwr_lines, pmc, renewal, home, subscriptions, periods, fun, ea_finder, pmc_assistant, koncern

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/statuscat.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
ccwr_lines.setup(db); pmc.setup(db); renewal.setup(db); home.setup(db); subscriptions.setup(db)
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
def iso(days): return (T + datetime.timedelta(days=days)).isoformat()

print('1) Den godkendte fordeling (alle 20 statusser):')
EXPECT = {'': 'Ikke behandlet',
          'Afventer kunden': 'I gang', 'Afventer salg': 'I gang', 'Cisco Case': 'I gang', 'Kvalificeret': 'I gang', 'Sendt Til Riga': 'I gang',
          'Tilbud sendt': 'I gang', 'Udbud': 'I gang', 'Ingen svar fra kunden': 'I gang', 'Cisco Case Vundet': 'I gang',
          'SFC/SEA': 'Booket', 'Booket': 'Booket', 'Booket til EOS': 'Booket',
          'Take Over': 'Fravalgt', 'Tech refresh': 'Fravalgt', 'Anden partner': 'Fravalgt', 'AP’er fravalgt': 'Fravalgt', 'Cisco Case Tabt': 'Fravalgt',
          'Kunden har fravalgt': 'Fravalgt', 'Linje annulleret': 'Fravalgt'}
wrong = {s: statuses.LABELS[statuses.category(s)] for s in EXPECT if statuses.LABELS[statuses.category(s)] != EXPECT[s]}
check(not wrong and len(EXPECT) == 20, f'Alle 20 statusser i den rigtige kategori ({wrong or "ingen fejl"})')
check(set(pmc.CUSTOMER_STATUSES) == set(EXPECT) - {''}, 'Programmets statusliste er præcis de 19 godkendte statusser')
check(statuses.LABELS[statuses.category('', nav_optout=True)] == 'Fravalgt', 'Navisions "Fravalgt" tæller i kategorien Fravalgt')
check(statuses.category('Booket', nav_optout=True) == 'booked', 'Booket går forud for Navisions fravalg (som hidtil)')
check(statuses.category('Noget fritekst fra et gammelt ark') == 'in_progress', 'Ukendt, udfyldt status tæller som I gang (som før: åben)')

print('2) Én definition overalt:')
for name, mod in (('renewal', renewal), ('home', home), ('fun', fun), ('pmc', pmc), ('ea_finder', ea_finder)):
    check(set(mod.BOOKED) == set(statuses.BOOKED), f'{name}: Booket = fælles definition')
for name, mod in (('renewal', renewal), ('home', home)):
    check(set(mod.LOST) == set(statuses.DECLINED_SET), f'{name}: Fravalgt = fælles definition')
check(set(pmc_assistant.BOOKED) == set(statuses.BOOKED) and set(pmc_assistant.CLOSED) == set(statuses.DECLINED_SET), 'PMC-assistenten bruger den fælles definition')
src = open('index.html', encoding='utf-8').read()
check("'Booket','Booket til EOS']" not in src and 'CRM_STATUS.booked' in src and '__CRM_STATUS_CATEGORIES__' in src,
      'Brugerfladen har ingen egne lister – den får definitionen fra serveren')
import re
copies = [f for f in ('home.py', 'fun.py', 'renewal.py', 'ea_finder.py', 'pmc_assistant.py', 'koncern.py', 'pmc.py')
          if any(re.search(r"'Booket',\s*'Booket til EOS'|'Kunden har fravalgt',\s*'Linje annulleret'", ln)
                 for ln in open(f, encoding='utf-8').read().splitlines() if not ln.startswith('CUSTOMER_STATUSES='))]  # den valgbare liste er ikke en kategori
check(not copies, f'Ingen moduler har deres egen kopi af statuslisterne ({copies or "ingen"})')

print('3) Fornyelsesoverblik, Min uge og kvartalskort:')
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def dmy(days): return (T + datetime.timedelta(days=days)).strftime('%d-%b-%Y')
def svc(n, end):
    return {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '8%07d' % n, 'Status': 'ACTIVE', 'End Date': dmy(end), 'PAK/Serial Number': 'FOCK%04d' % n,
            'Instance Number': str(770100 + n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '779',
            'End Customer Name': 'TESTKUNDE DELTA A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
STAT = {1: '', 2: 'Tilbud sendt', 3: 'Cisco Case Vundet', 4: 'SFC/SEA', 5: 'Booket', 6: 'Take Over', 7: 'Tech refresh', 8: 'Kunden har fravalgt', 9: 'Udbud'}
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(sorted(STAT)): ws.write_row(5 + i, 0, [svc(n, 20).get(h, '') for h in HDR])
wb.close()
p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
renewal.rebuild(db)
def line(n):
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        return dict(c.execute('SELECT * FROM renewal_rows WHERE instance=?', (str(770100 + n),)).fetchone())
for n, st in STAT.items():
    if st: renewal.update(db, {'rids': [line(n)['rid']], 'field': 'customer_status', 'value': st, 'build': renewal.current_build(db)})
wl = {x['instance']: x for x in renewal.work_lines(db) if x['instance'].startswith('7701')}
cats = {n: wl[str(770100 + n)]['cat'] for n in STAT}
check(cats == {1: 'none', 2: 'in_progress', 3: 'in_progress', 4: 'booked', 5: 'booked', 6: 'declined', 7: 'declined', 8: 'declined', 9: 'in_progress'},
      f'Min uge: hver linje får den godkendte kategori ({cats})')
check(wl['770104']['state'] == 'booked', 'SFC/SEA tæller nu som booket (før: åben)')
check(wl['770106']['state'] == 'lost' and wl['770107']['state'] == 'lost', 'Take Over og Tech refresh tæller nu som Fravalgt (før: åbne)')
ov = home.overview(db, {})
q = next(q for q in ov['quarters'] if q['start'] <= iso(20) <= q['end'])
check((q['booked'], q['open'], q['none'], q['in_progress'], q['declined']) == (2, 4, 1, 3, 3),
      f"Kvartalskort: 2 Booket, 4 udestående (1 Ikke behandlet + 3 I gang), 3 Fravalgt ({q['booked']}, {q['open']}, {q['none']}, {q['in_progress']}, {q['declined']})")
f = next(f for f in ov['forecast'] if f['month'] == iso(20)[:7])
check((f['booked'], f['open'], f['none'], f['in_progress'], f['lost']) == (2, 4, 1, 3, 3), f'Prognose for måneden: samme fordeling ({f})')
rows = {r['instance']: r for r in renewal.search(db, {'q': 'TESTKUNDE DELTA'})['rows']}
check(rows['770104']['rule'] == 'active', 'Overblikkets regel er uændret (status ændrer ikke tidsvinduet)')
exp = renewal.export_xlsx(db, {'q': 'TESTKUNDE DELTA'})
wbx = openpyxl.load_workbook(io.BytesIO(exp if isinstance(exp, (bytes, bytearray)) else exp[0]), read_only=True)
hdr = [c for c in next(wbx.active.iter_rows(values_only=True))]
check('Statuskategori' in hdr, 'Eksporten af overblikket har kolonnen Statuskategori')

print('4) Fravalgt i Navision:')
with sqlite3.connect(db) as c:
    c.execute("UPDATE renewal_rows SET rule='optout' WHERE instance='770101'")
x = next(x for x in renewal.work_lines(db) if x['instance'] == '770101')
check(x['cat'] == 'declined' and x['source'] == 'Navision', f"Navisions fravalg: kategori Fravalgt, kilde Navision ({x['cat']}, {x['source']!r})")

print('5) Tidligere perioder (historikken ændres ikke):')
with sqlite3.connect(db) as c:
    periods.archive(c, 'line', 'I:770199', iso(-40), 'SFC/SEA', 'gammel', 'program', 'Bo', 100.0, 'service', 'TESTKUNDE DELTA A/S', {'instance': '770199'})
    before = c.execute("SELECT status FROM period_history WHERE key='I:770199'").fetchone()[0]
h = [x for x in renewal.work_lines(db) if x.get('period') == 'tidligere' and x['instance'] == '770199']
check(h and h[0]['state'] == 'booked' and h[0]['cat'] == 'booked', 'Tidligere periode med SFC/SEA tæller som booket (kategorien beregnes ud fra den gemte status)')
with sqlite3.connect(db) as c:
    check(c.execute("SELECT status FROM period_history WHERE key='I:770199'").fetchone()[0] == before == 'SFC/SEA', 'Historikkens detaljerede status er uændret')

print('6) Subscriptions:')
it = lambda sid, ren, st='ACTIVE': {'sub_id': sid, 'customer': 'TESTKUNDE EPSILON A/S', 'offer': 'C9K-NETWORK-SUB', 'agent': '', 'status': '', 'notice': '',
                                   'renewal': ren, 'end': ren, 'start': '', 'currency': 'USD', 'monthly': '1', 'po': '', 'cisco_status': st}
subscriptions.save(db, 'c', {'source': 'Cisco CCW-R', 'items': [it('Sub4000001', iso(30)), it('Sub4000002', iso(31)), it('Sub4000003', iso(32)),
                                                                 it('Sub4000004', iso(33)), it('Sub4000005', iso(-45), 'EXPIRED'), it('Sub4000006', iso(-10), 'EXPIRED')], 'lines': None})
for sid, st in (('Sub4000002', 'I gang'), ('Sub4000003', 'Booket'), ('Sub4000004', 'Fravalgt')):
    subscriptions.edit(db, sid, 'status', st)
sw = {x['sub_id']: x['cat'] for x in subscriptions.work_lines(db) if x['sub_id'].startswith('Sub4')}
check(sw == {'Sub4000001': 'none', 'Sub4000002': 'in_progress', 'Sub4000003': 'booked', 'Sub4000004': 'declined', 'Sub4000005': 'declined', 'Sub4000006': 'none'},
      f'tom → Ikke behandlet, I gang, Booket, Fravalgt; udløbet over 30 dage → Fravalgt; udløbet inden for 30 dage → åben ({sw})')

print('7) Øvrige moduler bruger samme kategorier:')
with sqlite3.connect(db) as c:   # tilbudstabellen (oprettes ellers af app.py ved opstart)
    c.execute('CREATE TABLE IF NOT EXISTS quotes (id INTEGER PRIMARY KEY, name TEXT, draft TEXT, dg TEXT, fx TEXT, fx_date TEXT, version INTEGER, created TEXT, source TEXT, lines TEXT, status TEXT, deleted INTEGER DEFAULT 0)')
pmc.save_import(db, 'pmc.xlsx', [{'row_number': 1, 'customer': 'TESTKUNDE ZETA A/S', 'product': 'X', 'serial': 'S1', 'instance': '1', 'service': 'SNT', 'expiry': iso(10),
                                  'owner': 'Anna', 'customer_status': 'SFC/SEA', 'opportunity': '10', 'selection': 'Tilvalgt'},
                                 {'row_number': 2, 'customer': 'TESTKUNDE ZETA A/S', 'product': 'X', 'serial': 'S2', 'instance': '2', 'service': 'SNT', 'expiry': iso(10),
                                  'owner': 'Anna', 'customer_status': 'Tech refresh', 'opportunity': '10', 'selection': 'Tilvalgt'},
                                 {'row_number': 3, 'customer': 'TESTKUNDE ZETA A/S', 'product': 'X', 'serial': 'S3', 'instance': '3', 'service': 'SNT', 'expiry': iso(10),
                                  'owner': 'Anna', 'customer_status': 'Afventer kunden', 'opportunity': '10', 'selection': 'Tilvalgt'}], {})
dash = pmc.search(db, {'q': 'TESTKUNDE ZETA'})['dashboard']
check(dash['booked'] == 1 and dash['outstanding'] == 1, f"PMC-ark-visningen: 1 booket (SFC/SEA), 1 mangler håndtering, Tech refresh tæller ikke som åben ({dash['booked']}, {dash['outstanding']})")
a = pmc_assistant.ask(db, 'hvad er ikke booket')
check(all(r.get('customer_status') not in ('SFC/SEA', 'Tech refresh') for r in a.get('rows', [])), 'PMC-assistenten: "ikke booket" udelader SFC/SEA og Tech refresh')

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
