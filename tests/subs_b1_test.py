"""v1.39.4 (#146 Del B): Subscriptions i B1-stil – serverdelen. Fanen "Mine aftaler" (profilen afgør, også via initialer),
kildefilteret (kun Cisco / kun arket / begge), "Aftaler i visningen" (alle statuskategorier, også Fravalgt) og at
nøgletal og liste altid bygger på samme søgeresultat (søgning, tidsvindue, ansvarlig, kilde og status). Ingen dubletter.
Begge importrækkefølger køres hver fra sin egen tomme database. Kun opdigtede data.
Kør fra repo-roden: python tests/subs_b1_test.py"""
import os, sys, io, json, datetime, sqlite3, itertools
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import ccwr_lines, pmc, renewal, home, subscriptions

os.makedirs('tdb', exist_ok=True)
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg); fails.append(msg) if not ok else None
T = datetime.date.today()
def d(days, fmt='%d-%b-%Y'): return (T + datetime.timedelta(days=days)).strftime(fmt) if days is not None else ''

# Samme opdigtede data som tests/subs_search_test.py + J (kun i arket, ansvarlig skrevet som initialerne ANDA)
CISCO = [('SubB0000001', 'TESTKUNDE BRAVO A/S', 120, 'ACTIVE'), ('SubC0000001', 'TESTKUNDE CHARLIE A/S', 200, 'ACTIVE'),
         ('SubD0000001', 'TESTKUNDE DELTA A/S', 900, 'ACTIVE'), ('SubE0000001', 'TESTKUNDE ECHO A/S', None, 'ACTIVE'),
         ('SubF0000001', 'TESTKUNDE FOXTROT A/S', -60, 'EXPIRED'), ('SubG0000001', 'TESTKUNDE GOLF A/S', -800, 'ACTIVE'),
         ('SubH0000001', 'TESTKUNDE HOTEL A/S', 900, 'ACTIVE'), ('SubI0000001', 'TESTKUNDE INDIA A/S', 400, 'CANCELLED')]
SHEET = [('SubA0000001', 'TESTKUNDE ALFA A/S', 'Anna', 'I gang', 'Kun i arket', 90),
         ('SubC0000001', 'TESTKUNDE CHARLIE A/S', 'Bo', 'Booket', 'I begge', 200),
         ('SubH0000001', 'TESTKUNDE HOTEL A/S', 'Carl', 'Fravalgt', 'Kunden har fravalgt', 900),
         ('SubJ0000001', 'TESTKUNDE JULIET A/S', 'ANDA', '', 'Initialer i arket', 60)]
EVERY = sorted({x[0] for x in CISCO} | {x[0] for x in SHEET})
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
SH = [c.value for c in openpyxl.load_workbook('testdata/synth_internt_subscriptions.xlsx').worksheets[0][1]]
def cisco_file():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for n, (sid, cust, days, st) in enumerate(CISCO):
        r = {'Product /Offer Name': 'E3-N-AIR', 'Subscription ID/Contract Number': sid, 'Status': st, 'Renewal Date': d(days), 'End Date': d(days),
             'End Customer ID': str(910000 + n), 'End Customer Name': cust, 'Item Type': 'Software', 'Major/Minor': 'Major', 'Quantity': '1', 'Currency': 'USD'}
        ws.write_row(5 + n, 0, [r.get(h, '') for h in HDR])
    wb.close(); return b.getvalue()
def sheet_file():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Subscription Details-Header')
    ws.write_row(0, 0, SH)
    for n, (sid, cust, agent, st, note, days) in enumerate(SHEET):
        v = [''] * len(SH); v[0], v[1], v[2], v[3], v[4], v[5], v[12], v[13], v[17] = cust, 'E3-N-AIR', sid, agent, st, note, sid, 'ACTIVE', d(days, '%d %b %Y')
        ws.write_row(1 + n, 0, v)
    wb.close(); return b.getvalue()
def fresh_db(name):
    db = os.path.abspath(f'tdb/subsb1_{name}.db')
    for x in (db, db + '-wal', db + '-shm', db + '-journal'):
        if os.path.exists(x): os.remove(x)
    ccwr_lines.setup(db); pmc.setup(db); renewal.setup(db); home.setup(db); subscriptions.setup(db)
    with sqlite3.connect(db) as c:   # samme tabel som app.py (opdigtede medarbejdere)
        c.execute('CREATE TABLE IF NOT EXISTS employees (id INTEGER PRIMARY KEY, display_name TEXT NOT NULL, initials TEXT DEFAULT "", aliases TEXT DEFAULT "[]", active INTEGER DEFAULT 1)')
        c.executemany('INSERT INTO employees(display_name,initials,aliases) VALUES(?,?,?)', [('Anna', 'ANDA', '[]'), ('Bo', 'BO', '[]'), ('Carl', 'CA', '[]')])
    return db
def import_cisco(db):
    p = ccwr_lines.preview(db, cisco_file(), 'subs.xlsx')
    return ccwr_lines.confirm(db, p['token'], 'subs.xlsx', '', 'subscription')
def import_sheet(db): return subscriptions.save(db, 'ark.xlsx', subscriptions.parse_file(sheet_file(), 'ark.xlsx'))
S = lambda db, **a: subscriptions.search(db, a)
ids = lambda r: sorted(x['sub_id'] for x in r['rows'])
ALL = dict(window='all', show_inactive='1', show_declined='1')

for order in ('cisco', 'ark'):
    print(f'\nRækkefølge: {"Cisco-eksport, derefter teamets ark" if order == "cisco" else "teamets ark, derefter Cisco-eksport"}')
    db = fresh_db(order)
    (import_cisco(db), import_sheet(db)) if order == 'cisco' else (import_sheet(db), import_cisco(db))
    r = S(db, **ALL)
    check(ids(r) == EVERY and len(r['rows']) == len(set(ids(r))), f'Alle {len(EVERY)} aftaler findes én gang ({len(r["rows"])})')

    print(' Fanen "Mine aftaler" (scope=me, profilen sættes af serveren):')
    check(ids(S(db, scope='me', me='Anna', **ALL)) == ['SubA0000001', 'SubJ0000001'], 'Anna: A og J (J står med initialerne ANDA i arket)')
    check(ids(S(db, scope='me', me='ANDA', **ALL)) == ['SubA0000001', 'SubJ0000001'], 'Profilen som initialer giver samme aftaler')
    check(ids(S(db, scope='me', me='Bo', **ALL)) == ['SubC0000001'], 'Bo: C')
    check(S(db, scope='me', me='', **ALL)['total'] == 0 and S(db, scope='me', me='Zed', **ALL)['total'] == 0, 'Uden profil eller ukendt profil: ingen aftaler')
    check(S(db, scope='', me='Anna', **ALL)['total'] == len(EVERY), 'Uden scope=me gælder profilen ikke (Teamets/Alle aftaler)')
    check(S(db, scope='me', me='Anna', q='TESTKUNDE', **ALL)['total'] == len(EVERY), 'En søgning gælder alle aftaler uanset fane (som Fornyelsesoverblikket)')
    m = S(db, scope='me', me='Anna', window='counts', show_declined='1')
    check(m['stats']['view_total'] == m['total'] == 2 and m['stats']['in_progress'] == 1 and m['stats']['unhandled'] == 1, f'Kortene i "Mine aftaler" følger fanen ({m["stats"]})')

    print(' Kilde (kun på subscription-ID):')
    check(ids(S(db, source='cisco', **ALL)) == ['SubB0000001', 'SubD0000001', 'SubE0000001', 'SubF0000001', 'SubG0000001', 'SubI0000001'], 'Kun Cisco')
    check(ids(S(db, source='sheet', **ALL)) == ['SubA0000001', 'SubJ0000001'], 'Kun teamets ark')
    check(ids(S(db, source='both', **ALL)) == ['SubC0000001', 'SubH0000001'], 'Både Cisco og arket')
    check(S(db, source='xyz', **ALL)['total'] == len(EVERY), 'Ukendt kildeværdi ignoreres')
    fl = {x['sub_id']: (x['in_cisco'], x['in_sheet']) for x in S(db, **ALL)['rows']}
    check(fl['SubA0000001'] == (False, True) and fl['SubB0000001'] == (True, False) and fl['SubC0000001'] == (True, True), 'Kildeoplysninger pr. aftale')

    print(' "Aftaler i visningen" og nøgletal = liste:')
    w = S(db, q='TESTKUNDE', window='counts', show_inactive='1', show_declined='1')
    check(w['stats']['view_total'] == w['total'] == 10 and w['stats']['declined'] == 1, f'Totalen indeholder Fravalgt, opsagt og udløbet ({w["stats"]["view_total"]})')
    h = S(db, q='TESTKUNDE', window='counts', show_inactive='1', show_declined='')
    check(h['stats']['view_total'] == h['total'] == 9 and 'SubH0000001' not in ids(h), 'Skjul fravalgte: kort og liste uden Fravalgt (9)')
    bad = []
    for q, win, agent, src, card, dec in itertools.product(('', 'TESTKUNDE', 'DELTA', 'Sub'), ('counts', 'all', 'fyrr', 'later', 'nodate'), ('', 'Anna', 'Bo', '__unassigned__'),
                                                        ('', 'cisco', 'sheet', 'both'), ('', 'unhandled', 'in_progress', 'booked', 'declined'), ('1', '')):
        a = dict(q=q, window=win, agent=agent, source=src, card=card, show_declined=dec, show_inactive='1' if q else '')
        r = subscriptions.search(db, a); raw = subscriptions.search(db, a, _raw=True)
        want = r['stats']['view_total'] if not card else r['stats'][card]
        if r['total'] != want or len(raw) != want or len({x['sub_id'] for x in raw}) != len(raw) or (card and any(x['group'] != card for x in raw)):
            bad.append((a, r['total'], want))
    check(not bad, f'Nøgletal = liste i alle {4*5*4*4*5*2} kombinationer af søgning, vindue, ansvarlig, kilde, status og fravalgte ({bad[:2]})')
    g = {x['sub_id']: x['group'] for x in S(db, **ALL)['rows']}
    check(g['SubC0000001'] == 'booked' and g['SubH0000001'] == 'declined' and g['SubA0000001'] == 'in_progress' and g['SubI0000001'] == 'cancelled', f'Statuskategori pr. aftale ({g})')

print('\nRESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
