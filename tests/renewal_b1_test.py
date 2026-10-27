"""v1.39.3 (#146, Del A): Fornyelsesoverblik i B1-stil – serverdelen bag faner, opgavekort og filterpanel.
Kontrollerer, at intet tal forsvinder (de tidligere tal-kasser findes stadig med samme regel), "Min arbejdsliste" = linjer,
hvor brugeren er ansvarlig (også via initialer), kortet "Udløber inden 90 dage", filtrene Udløb/Status/Type/Cisco-status,
antal ved hvert filtervalg, og at liste, eksport og kopiering bruger de samme filtre. Ren aflæsning – intet skrives.
Kun opdigtede data. Kør fra repo-roden: python tests/renewal_b1_test.py"""
import os, sys, io, json, sqlite3, datetime, hashlib
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import statuses, ccwr_lines, pmc, renewal, home, subscriptions

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/renewal_b1.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
ccwr_lines.setup(db); pmc.setup(db); renewal.setup(db); home.setup(db); subscriptions.setup(db)
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()


HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def dmy(days): return (T + datetime.timedelta(days=days)).strftime('%d-%b-%Y')
# n: (udløb om dage, ansvarlig i PMC, Status på kunden, Servicetilstand)  – n 1-9 service, 10-11 licens
CASES = {1: (20, 'Anna', '', 'Tilvalgt'),            # udløber inden 90 dage, uden status -> kortet "Udløber inden 90 dage"
         2: (45, 'ANDA', '', 'Tilvalgt'),            # samme person via initialer
         3: (60, 'Anna', 'Afventer kunden', 'Tilvalgt'),  # inden 90 dage, men har status (I gang)
         4: (200, 'Bo', '', 'Tilvalgt'),             # næste 12 mdr.
         5: (-30, 'Bo', '', 'Tilvalgt'),             # udløbet – kan vindes tilbage
         6: (500, 'Bo', '', 'Tilvalgt'),             # senere end 12 mdr. (tæller ikke med)
         7: (30, '', '', 'Tilvalgt'),                # mangler ansvarlig
         8: (40, 'Bo', 'Booket', 'Tilvalgt'),        # Booket
         9: (50, 'Bo', '', 'Fravalgt'),              # Fravalgt i Navision
         10: (70, 'Anna', '', 'Tilvalgt'),
         11: (80, 'Bo', 'Kunden har fravalgt', 'Tilvalgt')}
def svc(n, end):
    return {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '8%07d' % n, 'Status': 'ACTIVE', 'End Date': dmy(end), 'PAK/Serial Number': 'FOCB%04d' % n,
            'Instance Number': str(770100 + n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '992' if n == 7 else '991',
            'End Customer Name': 'TESTKUNDE GAMMA B1 A/S' if n == 7 else 'TESTKUNDE BETA B1 A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
def upload(cases, cat, name):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, n in enumerate(cases): ws.write_row(5 + i, 0, [svc(n, CASES[n][0]).get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), name); ccwr_lines.confirm(db, p['token'], name, '', cat)
# Opdigtede medarbejdere: Anna (initialerne ANDA kommer på profilen senere), Bo og Carl (ikke ansvarlig for noget).
with sqlite3.connect(db) as c:
    c.execute('CREATE TABLE IF NOT EXISTS employees (id INTEGER PRIMARY KEY, display_name TEXT NOT NULL, initials TEXT DEFAULT "", aliases TEXT DEFAULT "[]", active INTEGER DEFAULT 1)')
    c.executemany('INSERT INTO employees(display_name,initials,aliases) VALUES(?,?,?)', [('Anna', '', '[]'), ('Bo', 'BO', '[]'), ('Carl', 'CA', '[]')])
upload(range(1, 10), 'service', 'svc.xlsx')
upload((10, 11), 'license', 'lic.xlsx')
items = [{'row_number': n, 'customer': 'TESTKUNDE GAMMA B1 A/S' if n == 7 else 'TESTKUNDE BETA B1 A/S', 'product': 'C9300-48P', 'serial': 'FOCB%04d' % n, 'instance': str(770100 + n), 'service': 'SNT',
          'expiry': (T + datetime.timedelta(days=c[0])).strftime('%d-%m-%Y'), 'owner': c[1], 'customer_status': c[2], 'comment': '', 'opportunity': str(100 * n),
          'selection': c[3], 'offer': ''} for n, c in CASES.items()]
pmc.save_import(db, 'pmc.xlsx', items, {}, {})
renewal.rebuild(db, force=True)
# Initialerne ANDA lægges på Annas profil efter seneste ombygning, så linje 2 stadig har "ANDA" som ansvarlig i overblikket.
with sqlite3.connect(db) as c:
    c.execute("UPDATE employees SET initials='ANDA' WHERE display_name='Anna'")

def snapshot():
    with sqlite3.connect(db) as c:
        h = hashlib.sha256()
        for t in ('pmc_rows', 'renewal_rows', 'field_overrides', 'activity_log', 'period_history'):
            try:
                for r in c.execute(f'SELECT * FROM {t} ORDER BY 1'):
                    h.update(repr(r).encode())
            except sqlite3.OperationalError:
                pass
        return h.hexdigest()
renewal.search(db, {})   # overblikket er bygget, før der måles
with sqlite3.connect(db) as c:
    raw = c.execute("SELECT owner FROM renewal_rows WHERE instance='770102'").fetchone()[0]
before = snapshot()
inst = lambda res: sorted(int(r['instance']) - 770100 for r in res['rows'])
S = lambda **a: renewal.search(db, dict(a))

print('1) Intet tal forsvinder – de tidligere tal-kasser findes med samme regel:')
with renewal._connect(db) as c:
    old = renewal._cards(c)
    vc = renewal.view_counts(c)
keys = ('counts', 'missing', 'in_pmc', 'unassigned', 'action', 'svc', 'lic', 'dear', 'est', 'noest', 'dq_noprice')
check(all(vc[k] == old[k] for k in keys), 'Antal pr. visning = de tidligere kort (' + ', '.join(f'{k} {vc[k]}' for k in keys) + ')')
check(all(vc[r['key']] == r['n'] for r in old['rules']), 'Alle regelkategorier (FYRR, PYRR, Senere, EA, Historik …) har samme antal som før')
check(set(renewal.VIEWS) | {'soon90'} <= set(vc), 'Hver visning (også Skal rettes og Udløber inden 90 dage) har et antal')
for k in keys:
    if k in ('counts',):
        continue
    if S(view=k)['total'] != vc[k]:
        check(False, f'Listen for {k} har samme antal som tallet ({vc[k]})')
check(True, 'Listen for hver tidligere tal-kasse har samme antal som tallet')

print('2) Min arbejdsliste = linjer, hvor brugeren er ansvarlig (Kents svar 2):')
anna = S(scope='me', me='Anna')
check(raw == 'ANDA', 'Testforudsætning: linje 2 har initialerne ANDA som ansvarlig')
check(inst(anna) == [1, 2, 3, 10], f"Anna ser sine linjer – også dem med initialerne ANDA ({inst(anna)})")
check(inst(S(scope='me', me='Bo')) == [4, 5, 8, 11], 'Bo ser kun sine linjer, der tæller med (senere og fravalgt i Navision vises ikke i arbejdslisten)')
check(S(scope='me', me='Carl')['total'] == 0 and S(scope='me', me='')['total'] == 0, 'Uden ansvar eller uden profil: ingen linjer i Min arbejdsliste')
check(S(scope='me', me='Bo', _mine=['Anna'])['total'] == 4, 'Kun serveren afgør brugerens ansvarlig-værdier (en værdi fra browseren ignoreres)')
check(S(scope='me', me='Anna', q='FOCB0004')['total'] == 1, 'Søgning gælder alle linjer – også i Min arbejdsliste')
check(anna['vcounts_me']['counts'] == 4 and anna['vcounts']['counts'] == vc['counts'], 'Fanernes tal: brugerens egne og teamets')
check(S(me='Anna')['vcounts_me']['counts'] == 4, 'Brugerens tal følger med, også når en anden fane er valgt')

print('3) Opgavekort og Skal rettes:')
soon = S(view='soon90')
check(inst(soon) == [1, 2, 7, 10], f'Udløber inden 90 dage: linjer uden status fra i dag til og med om 90 dage ({inst(soon)})')
check(soon['vcounts']['soon90'] == 4 and anna['vcounts_me']['soon90'] == 3, 'Kortets tal følger fanen (teamet 4, Anna 3)')
check(inst(S(view='soon90', scope='me', me='Anna')) == [1, 2, 10], 'Kortet i Min arbejdsliste viser kun brugerens linjer')
check(inst(S(view='unassigned')) == [7] and S(view='unassigned')['vcounts']['unassigned'] == 1, 'Mangler ansvarlig')
fix = S(view='fix')
union = set()
for k in ('dq_noprice', 'unassigned', 'nodate'):
    union |= {r['rid'] for r in S(view=k)['rows']}
check({r['rid'] for r in fix['rows']} == union and fix['total'] == vc['fix'], f'Skal rettes = mangler listepris + mangler ansvarlig + mangler slutdato ({fix["total"]})')

print('3b) Søgning gælder alle linjer – fra alle faner, opgavekort og kategorier (review AFL-148-2, fund 1):')
VIEWS_UI = ['counts', 'fix', 'all', 'soon90', 'action', 'dear', 'unassigned', 'dq_noprice', 'nodate', 'missing', 'later', 'ea', 'history']
for scope in ({}, {'scope': 'me', 'me': 'Anna'}):
    hit = {v: S(view=v, q='FOCB0004', **scope)['total'] for v in VIEWS_UI}
    check(set(hit.values()) == {1}, f"Ét serienummer (Bos linje) findes fra alle visninger{' i Min arbejdsliste' if scope else ''} ({hit})")
check(all(inst(S(view=v, q='770104')) == [4] for v in VIEWS_UI), 'Ét instansnummer (præcist opslag) findes fra alle visninger')
multi = {v: inst(S(view=v, q='FOCB0004\nFOCB0006 FOCB0009')) for v in VIEWS_UI}
check(all(x == [4, 6, 9] for x in multi.values()), 'Flere numre fra Excel (også senere og fravalgt i Navision) findes fra alle visninger')
check(all(S(view=v, q='TESTKUNDE BETA B1')['total'] == 10 for v in ('fix', 'soon90', 'unassigned')), 'Fritekstsøgning fra Skal rettes og kortene finder alle kundens linjer')
check(S(view='fix', q='FOCB0004', type='license')['total'] == 0 and S(view='soon90', q='TESTKUNDE BETA B1', cat='booked')['total'] == 1,
      'Bevidst valgte filtre i panelet gælder fortsat under søgning')
a = {'view': 'fix', 'q': 'FOCB0004\nFOCB0006'}
erows = list(openpyxl.load_workbook(io.BytesIO(renewal.export_xlsx(db, a)), read_only=True).active.iter_rows(values_only=True))[1:]
check(len(erows) == 2 and sorted(renewal.numbers_for(db, a, 'instance')['values']) == ['770104', '770106'], 'Eksport og "Kopiér alle filtrerede" følger samme søgning fra Skal rettes')
check(inst(S(view='soon90')) == [1, 2, 7, 10] and S(view='fix')['total'] == vc['fix'], 'Uden søgning gælder kortets og fanens afgrænsning uændret')

print('4) Filterpanelet:')
check(inst(S(udl='90')) == [1, 2, 3, 7, 8, 10, 11], f"Udløb: inden 90 dage ({inst(S(udl='90'))})")
check(inst(S(view='all', udl='12m')) == [1, 2, 3, 4, 7, 8, 10, 11] and inst(S(view='all', udl='expired')) == [5] and inst(S(view='all', udl='later')) == [6],
      'Udløb: næste 12 mdr. / udløbet – kan vindes tilbage / senere end 12 mdr. (samme regler som FYRR/PYRR/Senere)')
check(inst(S(type='license')) == [10, 11] and S(type='service,license')['total'] == S()['total'], 'Type: Licenser; begge valgt = ingen afgrænsning')
tot = S(view='all')['total']
per = {k: S(view='all', cat=k) for k in statuses.ORDER}
check(sum(r['total'] for r in per.values()) == tot, 'Status på kunden: de fire kategorier dækker alle linjer præcis én gang')
check(all(all(x['status_cat_key'] == k for x in r['rows']) for k, r in per.items()), 'Status på kunden: kun linjer i den valgte kategori (fælles regel i statuses.py)')
check(inst(per['booked']) == [8] and inst(per['declined']) == [9, 11] and 3 in inst(per['in_progress']), 'Booket, Fravalgt (også via Servicetilstand) og I gang placeres rigtigt')
two = S(view='all', cat='booked,declined')
check(inst(two) == [8, 9, 11] and two['dashboard']['lines'] == 3, 'Flere kategorier på én gang – dashboardet følger filteret')
check(S(cat='bogus')['total'] == S()['total'], 'Ukendt kategori ignoreres')
check(S(cstat='ACTIVE')['total'] == S()['total'] and S(cstat='CANCELLED')['total'] == 0, 'Cisco-status')

print('5) Antal ved hvert valg (regnet ud fra de øvrige valg):')
f = renewal.facets(db, {'view': 'all'})
check(all(f['udl'][v] == S(view='all', udl=v)['total'] for v in f['udl']), f"Udløb-tallene = listens antal ({f['udl']})")
check(all(f['cat'][k] == per[k]['total'] for k in statuses.ORDER), f"Status-tallene = listens antal ({f['cat']})")
check(all(f['type'][t] == S(view='all', type=t)['total'] for t in f['type']), f"Type-tallene = listens antal ({f['type']})")
f2 = renewal.facets(db, {'view': 'all', 'type': 'license', 'cat': 'declined', 'udl': '12m'})
check(f2['udl']['12m'] == S(view='all', type='license', cat='declined', udl='12m')['total'] == 1, 'Et valg tæller med de øvrige valg (licens + fravalgt + 12 mdr.)')
check(f2['cat']['declined'] == 1 and f2['cat']['none'] == 1 and f2['type']['service'] == S(view='all', type='service', cat='declined', udl='12m')['total'],
      'Gruppens eget valg indgår ikke i dens egne tal')
fm = renewal.facets(db, {'scope': 'me', 'me': 'Anna'})
check(sum(fm['cat'].values()) == 4 and fm['udl']['90'] == 4, 'Tallene følger fanen (Min arbejdsliste)')
check(isinstance(f['cstat'], list) and any(x['value'] == 'ACTIVE' for x in f['cstat']), 'Cisco-status: valgmuligheder med antal')

print('6) Liste, eksport og kopiering bruger samme filtre:')
a = {'view': 'all', 'cat': 'declined'}
exp = renewal.export_xlsx(db, a)
erows = list(openpyxl.load_workbook(io.BytesIO(exp), read_only=True).active.iter_rows(values_only=True))[1:]
check(len(erows) == S(**a)['total'] == 2, f'Eksportér giver de filtrerede linjer ({len(erows)})')
check(sorted(renewal.numbers_for(db, a, 'instance')['values']) == ['770109', '770111'], 'Kopiér alle filtrerede instansnumre følger statusfilteret')
check(sorted(renewal.numbers_for(db, {'scope': 'me', 'me': 'Anna'}, 'instance')['values']) == ['770101', '770102', '770103', '770110'], 'Kopiér følger Min arbejdsliste')
cv = renewal.column_values(db, {'col': 'owner', 'scope': 'me', 'me': 'Anna'})
check(cv is not None, 'Kolonnefilterets værdier kan hentes med fanen og filtrene')

print('7) Ren aflæsning:')
check(snapshot() == before, 'Ingen data er ændret af søgning, tal, filtre, eksport eller kopiering')

print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
