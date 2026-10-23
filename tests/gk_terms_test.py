"""#73 (ejerens beslutninger 23-10-2026): Gentegningskladde i stedet for fornyelseskurv – nummerering og tekster.
- Nye kladder får GK- + fem cifre; eksisterende FK-numre ændres aldrig; rækken fortsætter efter det højeste FK/GK;
  intet nummer genbruges; ukendte nummerformater indgår ikke i rækken.
- Søgning i listen finder både FK og GK.
- Brugerrettede etiketter (aktivitetslog, notifikationer, behandling, Excel-kolonne) bruger "Gentegningskladde".
Uden server. Kun opdigtede data (TESTKUNDE GK). Kør fra repo-roden: python tests/gk_terms_test.py"""
import os, sys, io, re, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, renewal, baskets, activity, deadlines, pmc

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/gk_terms.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
INST = lambda n: str(773300 + n)
activity.set_context('Bo', 'testprofil')

HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def svc(n):
    return {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '6%07d' % n, 'Status': 'ACTIVE',
            'End Date': (T + datetime.timedelta(days=80 + n)).strftime('%d-%b-%Y'), 'PAK/Serial Number': 'FOCG%04d' % n, 'Instance Number': INST(n),
            'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '882', 'End Customer Name': 'TESTKUNDE GK A/S',
            'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(range(1, 7)): ws.write_row(5 + i, 0, [svc(n).get(h, '') for h in HDR])
wb.close()
p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
renewal.rebuild(db, force=True)
def new_kladde(ns, name):
    s = renewal.search(db, {'q': 'TESTKUNDE GK'})
    rid = {r['instance']: r['rid'] for r in s['rows']}
    return baskets.move(db, {'source': 'overview', 'rids': [rid[INST(n)] for n in ns], 'build': s['build'],
                             'target': {'new': {'name': name}}, 'remove_from': [], 'confirm': True}, 'Bo')
def numbers():
    with sqlite3.connect(db) as c:
        return [r[0] for r in c.execute('SELECT number FROM baskets ORDER BY id')]
def old_fk(number, name):   # en kladde oprettet før #73 (data fra en ældre version)
    with sqlite3.connect(db) as c:
        c.execute('INSERT INTO baskets(number,name,created_at) VALUES(?,?,?)', (number, name, datetime.datetime.now().isoformat(timespec='seconds')))

print('1) Ny database: første kladde får GK-00001:')
r = new_kladde([1], 'TESTKUNDE GK – første')
check(r['target'] == 'GK-00001' and re.fullmatch(r'GK-\d{5}', r['target']), f"Første nye kladde: {r['target']}")
check(baskets.fmt(42) == 'GK-00042', 'Formatet: GK- + fem cifre')

print('2) Eksisterende FK-numre: rækken fortsætter efter det højeste FK/GK:')
old_fk('FK-00007', 'TESTKUNDE GK – gammel FK')
r = new_kladde([2], 'TESTKUNDE GK – anden')
check(r['target'] == 'GK-00008', f"Efter FK-00007 kommer GK-00008 ({r['target']})")
r = new_kladde([3], 'TESTKUNDE GK – tredje')
check(r['target'] == 'GK-00009', f"Derefter GK-00009 ({r['target']})")
old_fk('FK-00015', 'TESTKUNDE GK – højere FK')   # kunstigt (FK oprettes ikke længere) – viser kun, at rækken følger det højeste nummer
r = new_kladde([4], 'TESTKUNDE GK – fjerde')
check(r['target'] == 'GK-00016', f"Et højere FK-nummer flytter rækken: GK-00016 ({r['target']})")
old_fk('XX-99998', 'Ukendt format (opdigtet)')
r = new_kladde([5], 'TESTKUNDE GK – ukendt format ignoreres')
check(r['target'] == 'GK-00017', f"Et ukendt nummerformat indgår ikke i rækken ({r['target']})")
ns = numbers()
check(len(ns) == len(set(ns)), f'Ingen dubletter ({ns})')
check('FK-00007' in ns and 'FK-00015' in ns, 'De eksisterende FK-numre er uændrede')
with sqlite3.connect(db) as c:
    try:
        c.execute("UPDATE baskets SET number='GK-00007' WHERE number='FK-00007'"); changed = True
    except sqlite3.DatabaseError:
        changed = False
check(not changed and 'FK-00007' in numbers(), 'Et FK-nummer kan ikke ændres til GK (databasen afviser det)')

print('3) Søgning finder både FK og GK:')
def found(q, state='all'):
    return [x['number'] for x in baskets.listing(db, {'state': state, 'q': q})['baskets']]
check(found('FK-00007') == ['FK-00007'] and found('fk-00015') == ['FK-00015'], 'Søgning på FK-nummer (også med små bogstaver)')
check(found('GK-00008') == ['GK-00008'] and found('gk-00001') == ['GK-00001'], 'Søgning på GK-nummer')
alln = found('')
check({'FK-00007', 'FK-00015', 'GK-00001', 'GK-00008', 'GK-00016'} <= set(alln), f'Listen viser begge slags ({alln})')
check(alln.index('GK-00009') < alln.index('GK-00008') < alln.index('FK-00007'), 'Nyeste øverst: GK (nyere) over FK (ældre)')

print('4) Grænsen for antal kladder:')
old_fk('GK-99999', 'Sidste nummer (opdigtet)')
try:
    new_kladde([6], 'For mange'); msg = ''
except Exception as e:
    msg = str(e)
check('flere gentegningskladder' in msg and 'GK-99999' in msg, f'Forståelig besked, når nummerrækken er brugt op ({msg[:80]})')

print('5) Brugerrettede etiketter:')
check(activity.CATALOG['basket_created'] == 'Gentegningskladde oprettet' and activity.CATALOG['basket_line_moved'] == 'Linje flyttet mellem gentegningskladder',
      'Aktivitetsloggens hændelser')
check(deadlines.KIND_LABELS['basket_deadline'] == 'Behandlingsfrist – gentegningskladde', 'Notifikationstypen')
check(pmc.TREATMENT_LABELS['in_basket'] == 'I gentegningskladde', 'Behandlingen i overblikket ("I gentegningskladde")')
xl = renewal.export_xlsx(db, {'q': 'TESTKUNDE GK'})
wsx = openpyxl.load_workbook(io.BytesIO(xl)).active
heads = {c.value for row in wsx.iter_rows(max_row=15) for c in row if isinstance(c.value, str)}
check('Gentegningskladde' in heads and 'Fornyelseskurv' not in heads, 'Excel-eksporten har kolonnen "Gentegningskladde"')
try:
    baskets.remove(db, {'basket_id': 999999, 'member_ids': [1], 'reason': 'x'}, 'Bo'); msg = ''
except Exception as e:
    msg = str(e)
check(msg == 'Gentegningskladden findes ikke', f'Fejlbesked med det nye ord ({msg})')
for f in ('index.html', 'app.py', 'baskets.py', 'activity.py', 'deadlines.py', 'pmc.py', 'renewal.py'):
    src = open(f, encoding='utf-8').read()
    check('Navision Gentegningskladde nummer' not in src, f'{f}: den gamle feltbetegnelse er væk')
html = open('index.html', encoding='utf-8').read()
check(html.count('Navision-kladdenummer') >= 3 and 'Opret gentegningskladde' in html, 'index.html: "Navision-kladdenummer" og "Opret gentegningskladde"')

print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
