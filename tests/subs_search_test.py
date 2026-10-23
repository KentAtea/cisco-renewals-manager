"""#82 (v1.35.2): Søgning i Subscriptions-overblikket finder subscriptions i alle tidsvinduer – også dem, der kun står i
Ciscos data og fornyes mere end 12 måneder frem, mangler dato eller ligger i historikken (samme regel som Fornyelsesoverblikket).
Et bevidst valgt tidsvindue respekteres fortsat. Tal og statuskort følger søgningen (ejerens beslutning 23-10-2026).
Kun opdigtede data. Kør fra repo-roden: python tests/subs_search_test.py"""
import os, sys, io, datetime
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import ccwr_lines, pmc, renewal, home, subscriptions

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/subssearch.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
ccwr_lines.setup(db); pmc.setup(db); renewal.setup(db); home.setup(db); subscriptions.setup(db)
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg); fails.append(msg) if not ok else None

T = datetime.date.today()
def d(days, fmt='%d-%b-%Y'): return (T + datetime.timedelta(days=days)).strftime(fmt) if days is not None else ''

# Ciscos eksport: B (om 120 dage), C (også i arket), D (om 900 dage), E (uden dato), F (EXPIRED for 60 dage siden)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
CISCO = [('SubB0000001', 'TESTKUNDE BRAVO A/S', 120, 'ACTIVE'), ('SubC0000001', 'TESTKUNDE CHARLIE A/S', 200, 'ACTIVE'),
         ('SubD0000001', 'TESTKUNDE DELTA A/S', 900, 'ACTIVE'), ('SubE0000001', 'TESTKUNDE ECHO A/S', None, 'ACTIVE'),
         ('SubF0000001', 'TESTKUNDE FOXTROT A/S', -60, 'EXPIRED')]
def cisco_file():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for n, (sid, cust, days, st) in enumerate(CISCO):
        r = {'Product /Offer Name': 'E3-N-AIR', 'Subscription ID/Contract Number': sid, 'Status': st, 'Renewal Date': d(days), 'End Date': d(days),
             'End Customer ID': str(910000 + n), 'End Customer Name': cust, 'Item Type': 'Software', 'Major/Minor': 'Major', 'Quantity': '1', 'Currency': 'USD'}
        ws.write_row(5 + n, 0, [r.get(h, '') for h in HDR])
    wb.close(); return b.getvalue()

# Teamets ark: A (kun i arket, om 90 dage) og C (i begge, med ansvarlig, status og note)
SH = [c.value for c in openpyxl.load_workbook('testdata/synth_internt_subscriptions.xlsx').worksheets[0][1]]
def sheet_file():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Subscription Details-Header')
    ws.write_row(0, 0, SH)
    for n, (sid, cust, agent, st, note, days) in enumerate([('SubA0000001', 'TESTKUNDE ALFA A/S', 'Anna', 'I gang', 'Kun i arket', 90),
                                                             ('SubC0000001', 'TESTKUNDE CHARLIE A/S', 'Bo', 'Booket', 'I begge', 200)]):
        v = [''] * len(SH); v[0], v[1], v[2], v[3], v[4], v[5], v[12], v[13], v[17] = cust, 'E3-N-AIR', sid, agent, st, note, sid, 'ACTIVE', d(days, '%d %b %Y')
        ws.write_row(1 + n, 0, v)
    wb.close(); return b.getvalue()

def import_cisco():
    p = ccwr_lines.preview(db, cisco_file(), 'subs.xlsx')
    return ccwr_lines.confirm(db, p['token'], 'subs.xlsx', '', 'subscription')
def import_sheet():
    return subscriptions.save(db, 'ark.xlsx', subscriptions.parse_file(sheet_file(), 'ark.xlsx'))

import_cisco(); import_sheet()
ALL = {'window': 'all', 'show_inactive': '1', 'show_declined': '1'}
def ids(args): return sorted(x['sub_id'] for x in subscriptions.search(db, args, _raw=True))
# Brugerfladen sender standardvinduet "I tidsvinduet" og slår "Vis EXPIRED / CANCELLED" til under søgning
def ui_search(q, **extra): return subscriptions.search(db, dict({'window': 'counts', 'q': q, 'show_inactive': '1'}, **extra))

print('1) Begge kilder samlet – én række pr. Subscription ID:')
check(ids(ALL) == ['SubA0000001', 'SubB0000001', 'SubC0000001', 'SubD0000001', 'SubE0000001', 'SubF0000001'], f'A–F i overblikket ({ids(ALL)})')
c = {x['sub_id']: x for x in subscriptions.search(db, ALL, _raw=True)}['SubC0000001']
check((c['agent'], c['status'], c['notice']) == ('Bo', 'Booket', 'I begge'), 'C har teamets ansvarlige, status og note')
check(ids({'window': 'counts'}) == ['SubA0000001', 'SubB0000001', 'SubC0000001'], 'Uden søgning: standardvinduet er uændret')

print('2) Søgning finder poster i alle tidsvinduer (fejlen i #82):')
for q, want in [('SubB0000001', 'SubB0000001'), ('BRAVO', 'SubB0000001'), ('SubD0000001', 'SubD0000001'), ('DELTA', 'SubD0000001'),
                ('SubE0000001', 'SubE0000001'), ('ECHO', 'SubE0000001'), ('SubF0000001', 'SubF0000001'), ('FOXTROT', 'SubF0000001'),
                ('SubA0000001', 'SubA0000001'), ('CHARLIE', 'SubC0000001')]:
    got = [x['sub_id'] for x in ui_search(q)['rows']]
    check(got == [want], f'Søg "{q}" finder {want} ({got})')
r = ui_search('DELTA')
check(r['rows'][0]['window'] == 'later' and r.get('search_all') is True, 'Rækken bærer sit tidsvindue, og svaret siger, at søgningen gælder alle vinduer')
check(ui_search('TESTKUNDE')['total'] == 6 and [x['sub_id'] for x in ui_search('SubC')['rows']] == ['SubC0000001'], 'Bred søgning: alle 6, og C kun én gang')

print('3) Tal og statuskort følger søgningen (ejerens beslutning):')
r = ui_search('DELTA')
check(r['stats']['total'] == 1 and r['stats']['unhandled'] == 1, f"Statuskort tæller træffere uden for tidsvinduet ({r['stats']})")
check(r['window_counts']['later'] == 1 and r['window_counts']['counts'] == 0, f"Vinduesknapperne viser, hvor trafferen ligger ({r['window_counts']})")

print('4) Et bevidst valgt tidsvindue respekteres:')
check(ui_search('DELTA', window='fyrr')['total'] == 0, 'Vindue "Næste 12 mdr." + søg DELTA: ingen træffere')
check([x['sub_id'] for x in ui_search('DELTA', window='later')['rows']] == ['SubD0000001'], 'Vindue "Senere" + søg DELTA: findes')
check(ui_search('ECHO', window='history')['total'] == 0, 'Vindue "Historik" + søg ECHO: ingen træffere')

print('5) Øvrige filtre gælder fortsat under søgning:')
check(ui_search('DELTA', agent='Anna')['total'] == 0, 'Agentfilter')
check(ui_search('FOXTROT', show_inactive='')['total'] == 0, 'Uden "Vis EXPIRED / CANCELLED" skjules F')
check(ui_search('DELTA', **{'from': d(0, '%Y-%m-%d'), 'to': d(365, '%Y-%m-%d')})['total'] == 0, 'Datofilter')
check(ui_search('DELTA', cf='{"sub_id":{"in":["SubB0000001"]}}')['total'] == 0, 'Kolonnefilter')
check(ui_search('DELTA', cf='{"sub_id":{"in":["SubD0000001"]}}')['total'] == 1, 'Kolonnefilter, der rammer D: findes')
check(ui_search('SubC', card='booked')['total'] == 1 and ui_search('DELTA', card='booked')['total'] == 0, 'Statuskort-filter (Booket)')
vals = subscriptions.column_values(db, {'window': 'counts', 'q': 'DELTA', 'show_inactive': '1', 'col': 'customer'})
check('TESTKUNDE DELTA A/S' in str(vals), 'Kolonnefilterets værdiliste følger søgningen')

print('6) Min uge, prognose og konkurrence er uændrede (søger ikke):')
wl = {x['sub_id'] for x in subscriptions.work_lines(db)}
check('SubD0000001' not in wl and 'SubE0000001' not in wl and {'SubA0000001', 'SubB0000001', 'SubC0000001'} <= wl, f'Min uge bruger kun tidsvinduet ({sorted(wl)})')

print('7) Genimport og omvendt rækkefølge – ingen dubletter, ingen tab:')
subscriptions.edit(db, 'SubD0000001', 'notice', 'Manuel note')
import_sheet(); import_cisco(); import_cisco(); import_sheet()
check(ids(ALL) == ['SubA0000001', 'SubB0000001', 'SubC0000001', 'SubD0000001', 'SubE0000001', 'SubF0000001'], 'Stadig A–F, ingen dubletter')
allr = {x['sub_id']: x for x in subscriptions.search(db, ALL, _raw=True)}
check(allr['SubD0000001']['notice'] == 'Manuel note' and (allr['SubC0000001']['agent'], allr['SubC0000001']['status']) == ('Bo', 'Booket'), 'Manuel note og teamets felter bevares')
check([x['sub_id'] for x in ui_search('Manuel note')['rows']] == ['SubD0000001'], 'Søgning på note finder D uden for tidsvinduet')

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
