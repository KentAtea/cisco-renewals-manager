"""v1.27.0 (issue #42): Fornyelsesoverblik – Servicetilstand (E), Tilbudsnr., tilbudsbehandling og ens målinger overalt.
Kun opdigtede data. Kør fra repo-roden: python tests/renewal_v127_test.py"""
import os, sys, io, json, sqlite3, datetime, re
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import statuses, ccwr_lines, pmc, renewal, home, subscriptions, fun, koncern, ea_engine

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/renewal_v127.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
ccwr_lines.setup(db); pmc.setup(db); renewal.setup(db); home.setup(db); subscriptions.setup(db)
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()

print('1) Regel for kategori (prioritet fra #42):')
C = statuses.classify
check(C('Tilbud sendt', True, 'T-100', 'sent') == ('declined', '') and C('Booket', True) == ('declined', ''), '1. Servicetilstand Fravalgt er altid Fravalgt – uanset tilbudsnr., tilbudsbehandling og kundestatus')
check(C('Booket', False, 'T-1') == ('booked', '') and C('Kunden har fravalgt', False, 'T-1') == ('declined', '') and C('Afventer kunden', False) == ('in_progress', ''),
      '2. Udfyldt kundestatus bruger den godkendte mapping fra #18')
check(C('', False, 'T-1') == ('in_progress', 'Tilbud sendt'), '3. Tom status + tilbudsnr. = afledt "Tilbud sendt", I gang')
check(C('', False, '', 'in_quote') == ('in_progress', '') and C('', False, '', 'sent') == ('in_progress', '') and C('', False, '', 'approved') == ('in_progress', ''),
      '4. Tom status + tilbudsbehandling (kladde, sendt, godkendt) = I gang')
check(C('', False, '', 'closed') == ('none', '') and C('', False, '', 'not_started') == ('none', '') and C('') == ('none', ''),
      '5. Ellers Ikke behandlet (også når et tilbud er afsluttet/afvist)')
check(not statuses.is_optout('') and not statuses.is_optout('PMC') and not statuses.is_optout('Tilvalgt') and not statuses.is_optout('Blandet') and statuses.is_optout(' fravalgt '),
      'Tomme/ukendte/blandede servicetilstande er IKKE Fravalgt')

print('2) Fornyelsesoverblik med PMC-ark og gemte tilbud:')
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def dmy(days): return (T + datetime.timedelta(days=days)).strftime('%d-%b-%Y')
def svc(n, end):
    return {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '6%07d' % n, 'Status': 'ACTIVE', 'End Date': dmy(end), 'PAK/Serial Number': 'FOCV%04d' % n,
            'Instance Number': str(660100 + n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '881',
            'End Customer Name': 'TESTKUNDE OMIKRON A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
# n: (Servicetilstand, Status på kunden, Tilbudsnr., udløb om dage, forventet kategori, afledt)
CASES = {1: ('Fravalgt', 'Tilbud sendt', 'TB-1001', 20, 'declined', ''),     # fravalgt efter tilbud: nummer bevares, kategori Fravalgt
         2: ('Fravalgt', 'Booket', '', 25, 'declined', ''),
         3: ('Tilvalgt', 'Booket', 'TB-1003', 30, 'booked', ''),
         4: ('Tilvalgt', '', 'TB-1004', 35, 'in_progress', 'Tilbud sendt'),
         5: ('PMC', '', '', 40, 'in_progress', ''),                         # tilbudsbehandling via gemt tilbud (kladde)
         6: ('PMC', '', '', 45, 'none', ''),
         7: ('Tilvalgt', '', '', 50, 'none', ''),                           # gemt tilbud afvist = ikke igangværende behandling
         8: ('', '', '', 55, 'none', ''),                                   # tom servicetilstand er ikke Fravalgt
         9: ('Tilvalgt', 'Afventer kunden', '', 120, 'in_progress', '')}
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(sorted(CASES)): ws.write_row(5 + i, 0, [svc(n, CASES[n][3]).get(h, '') for h in HDR])
wb.close()
p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
items = [{'row_number': n, 'customer': 'TESTKUNDE OMIKRON A/S', 'product': 'C9300-48P', 'serial': 'FOCV%04d' % n, 'instance': str(660100 + n), 'service': 'SNT',
          'expiry': (T + datetime.timedelta(days=c[3])).strftime('%d-%m-%Y'), 'owner': 'Bo', 'customer_status': c[1], 'comment': '', 'opportunity': str(100 * n),
          'selection': c[0], 'offer': c[2]} for n, c in CASES.items()]
pmc.save_import(db, 'pmc.xlsx', items, {}, {})
with sqlite3.connect(db) as c:
    c.execute('CREATE TABLE IF NOT EXISTS quotes (id INTEGER PRIMARY KEY, name TEXT, draft TEXT, version INTEGER, status TEXT, lines TEXT, deleted INTEGER DEFAULT 0, kind TEXT)')
    c.execute("INSERT INTO quotes(name,draft,version,status,lines) VALUES('TESTKUNDE OMIKRON A/S','Q-5',1,'Kladde',?)", (json.dumps([{'instance': '660105', 'serial': 'FOCV0005'}]),))
    c.execute("INSERT INTO quotes(name,draft,version,status,lines) VALUES('TESTKUNDE OMIKRON A/S','Q-7',1,'Afvist',?)", (json.dumps([{'instance': '660107', 'serial': 'FOCV0007'}]),))
renewal.rebuild(db, force=True)
res = renewal.search(db, {'q': 'TESTKUNDE OMIKRON'})
rows = {r['instance']: r for r in res['rows']}
got = {n: rows[str(660100 + n)]['status_cat_key'] for n in CASES}
check(got == {n: c[4] for n, c in CASES.items()}, f'Overblikket viser den rigtige kategori for alle tilfælde ({got})')
check(rows['660101']['quote_no'] == 'TB-1001' and rows['660101']['status_cat'] == 'Fravalgt', 'Fravalgt + tilbudsnr.: nummeret bevares og vises, kategorien er Fravalgt (ikke I gang)')
check(rows['660104']['derived_status'] == 'Tilbud sendt' and rows['660104']['customer_status'] == '', 'Afledt "Tilbud sendt" vises, men kildens status forbliver tom')
with sqlite3.connect(db) as c:
    src = c.execute("SELECT customer_status FROM pmc_rows WHERE instance='660104'").fetchone()[0]
check(src == '', 'Afledt status skrives aldrig i PMC-data')
check(rows['660105']['treatment'] == 'I tilbud' and rows['660107']['treatment'] == 'Afsluttet', 'Tilbudsbehandling fra gemte tilbud vises (kladde = I tilbud; afvist = Afsluttet)')
check(rows['660101']['nav_label'] == 'Fravalgt' and rows['660105']['nav_label'] == 'Ikke i Navision' and rows['660108']['nav_label'] == '', 'Servicetilstand (E) vises (PMC = ikke fundet i Navision)')
check(renewal.search(db, {'q': 'TB-1004'})['total'] == 1, 'Søgning på tilbudsnr.')

print('3) Dashboard, filtre, markering og kopiering:')
base = {'q': 'TESTKUNDE OMIKRON'}
d = res['dashboard']
cat_n = {k: sum(1 for c in CASES.values() if c[4] == k) for k in statuses.ORDER}
check(d['lines'] == res['total'] == 9 and d['booked'] == cat_n['booked'] and d['outstanding'] == cat_n['none'] + cat_n['in_progress'],
      f"Dashboard: til fornyelse {d['lines']}, booket {d['booked']}, mangler {d['outstanding']} (Fravalgt tæller ikke som udestående)")
check(d['booked_percent'] == round(100 * cat_n['booked'] / 9, 1) and d['categories']['Fravalgt']['count'] == cat_n['declined'], 'Booket % = bookede ÷ alle linjer i filteret (antal)')
check(d['booked_value'] == 300 and d['outstanding_value'] == sum(100 * n for n, c in CASES.items() if c[4] in ('none', 'in_progress')),
      f"Beløb følger samme kategorier (booket {d['booked_value']}, udestående {d['outstanding_value']})")
r30 = renewal.search(db, {**base, 'expiry': '30'})
check(r30['total'] == 3 and r30['dashboard']['lines'] == 3, f"Udløb næste 30 dage ({r30['total']})")
rft = renewal.search(db, {**base, 'efrom': (T + datetime.timedelta(days=36)).isoformat(), 'eto': (T + datetime.timedelta(days=50)).isoformat()})
check(rft['total'] == 3, f"Fra-/til-dato ({rft['total']})")
check(renewal.search(db, {**base, 'ea': 'only'})['total'] == 0 and renewal.search(db, {**base, 'ea': 'show'})['total'] == 9, 'EA-filter (kun / vis også)')
dflt = renewal.search(db, {})
check(dflt['dashboard']['lines'] == 9 and dflt['dashboard']['optout_hidden'] == 2 and dflt['total'] == 7,
      f"Standardvisning: dashboardet tæller som Min uge (inkl. 2 fravalgt i Navision), listen skjuler dem ({dflt['dashboard']['lines']}/{dflt['total']})")
check(dflt['dashboard']['booked_percent'] == d['booked_percent'], 'Booket % er den samme med og uden søgning')
allf = renewal.numbers_for(db, base, 'instance')
check(sorted(allf['values']) == sorted(str(660100 + n) for n in CASES), 'Alle filtrerede instansnumre')
rids = [rows['660101']['rid'], rows['660109']['rid']]
selv = renewal.numbers_for(db, {**base, 'rids': ','.join(map(str, rids)), 'expiry': '30'}, 'serial')
check(sorted(selv['values']) == ['FOCV0001', 'FOCV0009'], 'Markerede linjers serienumre – uafhængigt af side og filtre')
exp = renewal.export_xlsx(db, base)
wbx = openpyxl.load_workbook(io.BytesIO(exp), read_only=True)
hdr = next(wbx.active.iter_rows(values_only=True))
erows = [dict(zip(hdr, r)) for r in list(wbx.active.iter_rows(values_only=True))[1:]]
e1 = next(r for r in erows if r['Instansnummer'] == '660101')
check(e1['Tilbudsnr. (PMC)'] == 'TB-1001' and e1['Statuskategori'] == 'Fravalgt' and e1['Servicetilstand (E)'] == 'Fravalgt' and len(erows) == 9,
      'Filtreret Excel-eksport har Tilbudsnr., Servicetilstand og samme kategori')

print('4) Samme tal i alle visninger (samme datasæt):')
wl = [x for x in renewal.work_lines(db) if x['instance'].startswith('6601')]
wl_cat = {k: sum(x['cat'] == k for x in wl) for k in statuses.ORDER}
check(wl_cat == cat_n, f'Min uge/prognose-grundlag har samme kategorier ({wl_cat})')
ov = home.overview(db, {})
fc = {k: sum(f[k] for f in ov['forecast']) for k in ('booked', 'lost', 'none', 'in_progress')}
check(fc == {'booked': cat_n['booked'], 'lost': cat_n['declined'], 'none': cat_n['none'], 'in_progress': cat_n['in_progress']}, f'Prognosen: samme fordeling ({fc})')
qs = ov['quarters']
qsum = {k: sum(q[k] for q in qs) for k in ('booked', 'declined', 'none', 'in_progress')}
inq = [n for n, c in CASES.items() if any(q['start'] <= (T + datetime.timedelta(days=c[3])).isoformat() <= q['end'] for q in qs)]
want = {'booked': 0, 'declined': 0, 'none': 0, 'in_progress': 0}
for n in inq:
    want[CASES[n][4]] += 1
check(qsum == want, f'Kvartalskortene: samme fordeling for linjer i kvartalerne ({qsum})')
pd = pmc.search(db, base)['dashboard']
check(pd['booked'] == cat_n['booked'] and pd['outstanding'] == cat_n['none'] + cat_n['in_progress'] and pd['optout'] == 2,
      f"PMC-arkets dashboard: samme tal ({pd['booked']} booket, {pd['outstanding']} udestående, {pd['optout']} fravalgt)")
check(pd['booked_percent'] == d['booked_percent'], 'Booket % er ens i PMC-ark og Fornyelsesoverblik')
with sqlite3.connect(db) as c:
    ks = koncern._pmc_stats(c, {'TESTKUNDE OMIKRON A/S'}) if hasattr(koncern, '_pmc_stats') else None
if ks:
    check(ks['booked'] == cat_n['booked'] and ks['open'] == cat_n['none'] + cat_n['in_progress'], f"Koncernstruktur: samme tal ({ks['booked']} booket, {ks['open']} åbne)")
src = {f: open(f, encoding='utf-8').read() for f in ('ea_engine.py', 'koncern.py', 'ea_finder.py', 'pmc.py', 'home.py', 'renewal.py')}
check(not any(re.search(r"\('Booket',\s*'Booket til EOS'\)", t) for t in src.values()), 'Ingen moduler har en egen, forældet liste over Booket (fx EA Finder-motoren)')

print('5) Gennemgang af PR #44 – EA-filter med rigtige EA-linjer og samme søgning i liste, eksport og kopiering:')
db2 = os.path.abspath('tdb/renewal_v127_ea.db')
for x in (db2, db2 + '-wal', db2 + '-shm', db2 + '-journal'):
    if os.path.exists(x): os.remove(x)
ccwr_lines.setup(db2); pmc.setup(db2); renewal.setup(db2); home.setup(db2); subscriptions.setup(db2)
def line2(serial, inst, end, level='SNT'):
    r = svc(1, end); r.update({'PAK/Serial Number': serial, 'Instance Number': inst, 'Service Level/Offer Type': level,
                               'Subscription ID/Contract Number': '7' + inst, 'End Customer Name': 'TESTKUNDE PI A/S'})
    return r
L2 = [line2('FOCW0001', '770001', 20), line2('FOCW00010', '770002', 25), line2('FOCW0100', '770003', 30),
      line2('FOCW0200', '770004', 35, 'EAEMB'),     # under EA (Services EA)
      line2('FOCW0300', '770005', 40)]              # fravalgt i Navision (PMC-arkets servicetilstand)
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, r in enumerate(L2): ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
wb.close()
p2 = ccwr_lines.preview(db2, b.getvalue(), 'svc2.xlsx'); ccwr_lines.confirm(db2, p2['token'], 'svc2.xlsx', '', 'service')
pmc.save_import(db2, 'pmc2.xlsx', [{'row_number': 1, 'customer': 'TESTKUNDE PI A/S', 'product': 'C9300-48P', 'serial': 'FOCW0300', 'instance': '770005',
                                    'service': 'SNT', 'expiry': (T + datetime.timedelta(days=40)).strftime('%d-%m-%Y'), 'owner': 'Bo', 'customer_status': '',
                                    'comment': '', 'opportunity': '500', 'selection': 'Fravalgt', 'offer': ''}], {}, {})
renewal.rebuild(db2, force=True)
with sqlite3.connect(db2) as c:
    rules = dict(c.execute("SELECT instance,rule FROM renewal_rows WHERE src='cisco'").fetchall())
check(rules.get('770004') == 'ea' and rules.get('770005') == 'optout', f'Testdata: én linje under EA og én fravalgt i Navision ({rules})')
only = renewal.search(db2, {'ea': 'only'})
check(only['total'] == 1 and only['rows'][0]['instance'] == '770004', f"Kun linjer under EA uden søgetekst viser EA-linjen ({only['total']})")
check(renewal.search(db2, {'ea': 'only', 'q': 'TESTKUNDE PI'})['total'] == 1, 'Kun linjer under EA med kundesøgning: samme resultat')
check(only['dashboard']['lines'] == 1, f"Dashboardet for \"kun EA\" tæller kun EA-linjen ({only['dashboard']['lines']})")
hide = renewal.search(db2, {})
show = renewal.search(db2, {'ea': 'show'})
check(hide['total'] == 3 and show['total'] == 4, f"Listen: standard skjuler EA ({hide['total']}), \"vis også EA\" tilføjer den ({show['total']})")
check(hide['dashboard']['optout_hidden'] == 1 and show['dashboard']['optout_hidden'] == 1 and show['dashboard']['lines'] == hide['dashboard']['lines'] + 1,
      f"Dashboardet: Navision-fravalget tæller med både med og uden EA-linjer ({hide['dashboard']['lines']} → {show['dashboard']['lines']})")
check(show['dashboard']['categories']['Fravalgt']['count'] == hide['dashboard']['categories']['Fravalgt']['count'] == 1,
      'Fravalgt-tallet er det samme, når EA-linjer vises')
ex = renewal.search(db2, {'q': 'FOCW0001'})
check(ex['total'] == 1 and ex['rows'][0]['serial'] == 'FOCW0001', f"Søgning på et helt serienummer viser kun den linje ({ex['total']})")
check(renewal.numbers_for(db2, {'q': 'FOCW0001'}, 'instance')['values'] == ['770001'],
      'Kopiér alle filtrerede instansnumre følger listen (ikke også FOCW00010)')
check(renewal.numbers_for(db2, {'q': 'FOCW0001'}, 'serial')['values'] == ['FOCW0001'], 'Samme for serienumre')
wbx = openpyxl.load_workbook(io.BytesIO(renewal.export_xlsx(db2, {'q': 'FOCW0001'})), read_only=True)
check(len(list(wbx.active.iter_rows(values_only=True))) - 1 == 1, 'Excel-eksporten følger listen')
part = renewal.search(db2, {'q': 'FOCW000'})
check(part['total'] == 2 and sorted(renewal.numbers_for(db2, {'q': 'FOCW000'}, 'instance')['values']) == ['770001', '770002'],
      'Delsøgning (ikke et helt nummer) finder fortsat begge – i liste og kopiering')
rid = ex['rows'][0]['rid']
check(renewal.numbers_for(db2, {'q': 'FOCW0100', 'rids': str(rid)}, 'instance')['values'] == ['770001'],
      'Markeret kopiering bruger stadig de markerede linjer – uafhængigt af den aktuelle søgning')

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
