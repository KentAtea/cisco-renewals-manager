"""#82 (v1.35.2): Søgning i Subscriptions-overblikket finder subscriptions i alle tidsvinduer – også dem, der kun står i
Ciscos data og fornyes mere end 12 måneder frem, mangler dato eller ligger i historikken (samme regel som Fornyelsesoverblikket).
Et bevidst valgt tidsvindue respekteres fortsat. Tal og statuskort følger søgningen (ejerens beslutning 23-10-2026).
Begge importrækkefølger køres hver fra sin egen tomme database. Kun opdigtede data.
Kør fra repo-roden: python tests/subs_search_test.py"""
import os, sys, io, json, datetime
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import ccwr_lines, pmc, renewal, home, subscriptions

os.makedirs('tdb', exist_ok=True)
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg); fails.append(msg) if not ok else None

T = datetime.date.today()
def d(days, fmt='%d-%b-%Y'): return (T + datetime.timedelta(days=days)).strftime(fmt) if days is not None else ''

# Ciscos eksport (Renewal Date = End Date, dage fra i dag; None = uden dato)
CISCO = [('SubB0000001', 'TESTKUNDE BRAVO A/S', 120, 'ACTIVE'),     # B: kun Cisco, i tidsvinduet
         ('SubC0000001', 'TESTKUNDE CHARLIE A/S', 200, 'ACTIVE'),   # C: begge kilder (Booket i arket)
         ('SubD0000001', 'TESTKUNDE DELTA A/S', 900, 'ACTIVE'),     # D: kun Cisco, senere end 12 mdr.
         ('SubE0000001', 'TESTKUNDE ECHO A/S', None, 'ACTIVE'),     # E: kun Cisco, uden dato
         ('SubF0000001', 'TESTKUNDE FOXTROT A/S', -60, 'EXPIRED'),  # F: kun Cisco, udløbet for 60 dage siden (over 30-dagesfristen)
         ('SubG0000001', 'TESTKUNDE GOLF A/S', -800, 'ACTIVE'),     # G: kun Cisco, ACTIVE, ikke booket, historik (ældre end 12 mdr.)
         ('SubH0000001', 'TESTKUNDE HOTEL A/S', 900, 'ACTIVE'),     # H: begge kilder, Fravalgt i arket, senere end 12 mdr.
         ('SubI0000001', 'TESTKUNDE INDIA A/S', 400, 'CANCELLED')]  # I: kun Cisco, opsagt
# Teamets ark: A (kun i arket), C og H (i begge)
SHEET = [('SubA0000001', 'TESTKUNDE ALFA A/S', 'Anna', 'I gang', 'Kun i arket', 90),
         ('SubC0000001', 'TESTKUNDE CHARLIE A/S', 'Bo', 'Booket', 'I begge', 200),
         ('SubH0000001', 'TESTKUNDE HOTEL A/S', 'Carl', 'Fravalgt', 'Kunden har fravalgt', 900)]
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
    db = os.path.abspath(f'tdb/subssearch_{name}.db')
    for x in (db, db + '-wal', db + '-shm', db + '-journal'):
        if os.path.exists(x): os.remove(x)
    ccwr_lines.setup(db); pmc.setup(db); renewal.setup(db); home.setup(db); subscriptions.setup(db)
    return db
def import_cisco(db):
    p = ccwr_lines.preview(db, cisco_file(), 'subs.xlsx')
    return ccwr_lines.confirm(db, p['token'], 'subs.xlsx', '', 'subscription')
def import_sheet(db):
    return subscriptions.save(db, 'ark.xlsx', subscriptions.parse_file(sheet_file(), 'ark.xlsx'))

ALL = {'window': 'all', 'show_inactive': '1', 'show_declined': '1'}
def rows(db, args): return subscriptions.search(db, args, _raw=True)
def ids(db, args): return sorted(x['sub_id'] for x in rows(db, args))
def found(r): return [x['sub_id'] for x in r['rows']]
# Brugerfladen sender standardvinduet "I tidsvinduet" og slår "Vis EXPIRED / CANCELLED" til under søgning
def ui_search(db, q, **extra): return subscriptions.search(db, dict({'window': 'counts', 'q': q, 'show_inactive': '1'}, **extra))
def signature(db):
    """Alt, hvad overblikket viser pr. subscription (til sammenligning af importrækkefølger)."""
    return {x['sub_id']: (x['customer'], x['agent'], x['status'], x['notice'], x['window'], (x.get('cisco_status') or '').upper(), x['renewal_iso'])
            for x in rows(db, ALL)}

# Forventede statusgrupper og tidsvinduer (A–I)
WANT_WIN = {'SubA0000001': 'fyrr', 'SubB0000001': 'fyrr', 'SubC0000001': 'fyrr', 'SubD0000001': 'later', 'SubE0000001': 'nodate',
            'SubF0000001': 'pyrr_done', 'SubG0000001': 'history', 'SubH0000001': 'later', 'SubI0000001': 'later'}
WANT_STATUS = {'SubA0000001': 'I gang', 'SubC0000001': 'Booket', 'SubF0000001': 'Expired', 'SubH0000001': 'Fravalgt', 'SubI0000001': 'Cancelled'}

sigs = {}
for order in ('cisco_foerst', 'ark_foerst'):
    print(f'== Tom database, rækkefølge: {order.replace("_", " ")} ==')
    db = fresh_db(order)
    if order == 'cisco_foerst': import_cisco(db); import_sheet(db)
    else: import_sheet(db); import_cisco(db)

    print('1) Begge kilder samlet – én række pr. Subscription ID:')
    allr = {x['sub_id']: x for x in rows(db, ALL)}
    check(sorted(allr) == EVERY and len(rows(db, ALL)) == len(EVERY), f'A–I i overblikket, hver én gang ({sorted(allr)})')
    check((allr['SubC0000001']['agent'], allr['SubC0000001']['status'], allr['SubC0000001']['notice']) == ('Bo', 'Booket', 'I begge'), 'C har teamets ansvarlige, status og note')
    check({k: v['window'] for k, v in allr.items()} == WANT_WIN, f"Tidsvinduer: {({k: v['window'] for k, v in allr.items()})}")
    check(all(allr[k]['status'] == v for k, v in WANT_STATUS.items()) and all(not allr[k]['status'] for k in ('SubB0000001', 'SubD0000001', 'SubE0000001', 'SubG0000001')),
          f"Status: {({k: v['status'] for k, v in allr.items()})}")
    check(ids(db, {'window': 'counts'}) == ['SubA0000001', 'SubB0000001', 'SubC0000001'], 'Uden søgning: standardvinduet er uændret (A, B, C)')
    sigs[order] = signature(db)

    print('2) Søgning finder poster i alle tidsvinduer (fejlen i #82):')
    for q, want in [('SubB0000001', 'SubB0000001'), ('BRAVO', 'SubB0000001'), ('SubD0000001', 'SubD0000001'), ('DELTA', 'SubD0000001'),
                    ('SubE0000001', 'SubE0000001'), ('ECHO', 'SubE0000001'), ('SubF0000001', 'SubF0000001'), ('FOXTROT', 'SubF0000001'),
                    ('SubG0000001', 'SubG0000001'), ('GOLF', 'SubG0000001'), ('SubI0000001', 'SubI0000001'), ('INDIA', 'SubI0000001'),
                    ('SubA0000001', 'SubA0000001'), ('CHARLIE', 'SubC0000001')]:
        got = found(ui_search(db, q))
        check(got == [want], f'Søg "{q}" finder {want} ({got})')
    r = ui_search(db, 'DELTA')
    check(bool(r['rows']) and r['rows'][0]['window'] == 'later' and r.get('search_all') is True, 'Rækken bærer sit tidsvindue, og svaret siger, at søgningen gælder alle vinduer')
    check(found(ui_search(db, 'SubC')) == ['SubC0000001'], 'C findes kun én gang')
    check(ui_search(db, '   ').get('search_all') is False and found(ui_search(db, '   ')) == ['SubA0000001', 'SubB0000001', 'SubC0000001'],
          'Kun mellemrum er ingen søgning: standardvinduet')

    print('3) Præcise tal og statuskort ved bred søgning ("TESTKUNDE", som i brugerfladen):')
    r = ui_search(db, 'TESTKUNDE')
    check(r['stats'] == {'total': 9, 'booked': 1, 'declined': 1, 'in_progress': 1, 'unhandled': 4, 'cancelled': 1, 'expired': 1, 'view_total': 8}, f"Statuskort (v1.39.4: view_total = listen uden Fravalgt, når fravalgte er skjult): {r['stats']}")
    check(r['window_counts'] == {'fyrr': 3, 'pyrr': 0, 'pyrr_done': 1, 'later': 3, 'history': 1, 'nodate': 1, 'counts': 3, 'all': 9}, f"Tidsvinduer: {r['window_counts']}")
    check(r['total'] == 8 and 'SubH0000001' not in found(r), f"Tabellen skjuler Fravalgt uden \"Vis fravalgte\" ({r['total']} rækker; kortene tæller fortsat alle 9 – eksisterende regel)")
    r = ui_search(db, 'TESTKUNDE', show_declined='1')
    check(r['total'] == 9 and 'SubH0000001' in found(r), 'Med "Vis fravalgte": H vises')
    r = ui_search(db, 'TESTKUNDE', show_inactive='')
    check(sorted(found(r)) == ['SubA0000001', 'SubB0000001', 'SubC0000001', 'SubD0000001', 'SubE0000001', 'SubG0000001'] and r['stats']['total'] == 7
          and r['stats']['cancelled'] == 0 and r['stats']['expired'] == 0, f"Uden \"Vis EXPIRED / CANCELLED\": F og I skjules ({sorted(found(r))}, kort {r['stats']['total']})")
    check(ui_search(db, 'INDIA', show_inactive='')['total'] == 0 and found(ui_search(db, 'INDIA', card='cancelled')) == ['SubI0000001'], 'CANCELLED: skjult uden flag, findes med kortet Cancelled')
    check(ui_search(db, 'HOTEL')['total'] == 0 and found(ui_search(db, 'HOTEL', show_declined='1')) == ['SubH0000001']
          and ui_search(db, 'HOTEL')['stats']['declined'] == 1, 'Fravalgt uden for tidsvinduet: skjult i tabellen, tælles i kortet, vises med "Vis fravalgte"')

    print('4) Fokus (Kræver handling) – reglen er uændret, kun populationen følger søgningen:')
    r = ui_search(db, 'GOLF')
    check(r['focus_total'] == 1 and r['focus_expired_total'] == 1, f"Historisk ACTIVE, ikke booket (G): i fokus under søgning ({r['focus_total']}/{r['focus_expired_total']})")
    check(found(ui_search(db, 'GOLF', card='focus')) == ['SubG0000001'], 'Fokuskortet viser G under søgning')
    check(subscriptions.search(db, {'window': 'counts'})['focus_total'] == 0, 'Uden søgning: G er uden for vinduet og ikke i fokus')
    check(subscriptions.search(db, {'window': 'all'})['focus_total'] == 1, 'Vindue "Alle" uden søgning: G i fokus (eksisterende regel)')
    check(ui_search(db, 'FOXTROT')['focus_total'] == 0, 'EXPIRED over 30-dagesfristen (F) er ikke i fokus')
    check(ui_search(db, 'TESTKUNDE')['focus_total'] == 1, 'Bred søgning: kun G i fokus (B, A og C er ikke inden for 30 dage; H fravalgt; I opsagt)')

    print('5) Et bevidst valgt tidsvindue respekteres:')
    check(ui_search(db, 'DELTA', window='fyrr')['total'] == 0, 'Vindue "Næste 12 mdr." + søg DELTA: ingen træffere')
    check(found(ui_search(db, 'DELTA', window='later')) == ['SubD0000001'], 'Vindue "Senere" + søg DELTA: findes')
    check(ui_search(db, 'GOLF', window='fyrr')['focus_total'] == 0, 'Vindue "Næste 12 mdr." + søg GOLF: ikke i fokus')
    check(ui_search(db, 'ECHO', window='history')['total'] == 0, 'Vindue "Historik" + søg ECHO: ingen træffere')

    print('6) Øvrige filtre gælder fortsat under søgning:')
    check(ui_search(db, 'DELTA', agent='Anna')['total'] == 0 and found(ui_search(db, 'HOTEL', agent='Carl', show_declined='1')) == ['SubH0000001'], 'Agentfilter')
    check(ui_search(db, 'DELTA', **{'from': d(0, '%Y-%m-%d'), 'to': d(365, '%Y-%m-%d')})['total'] == 0, 'Datofilter')
    check(ui_search(db, 'DELTA', cf=json.dumps({'sub_id': {'in': ['SubB0000001']}}))['total'] == 0, 'Kolonnefilter, der ikke rammer D')
    check(ui_search(db, 'DELTA', cf=json.dumps({'sub_id': {'in': ['SubD0000001']}}))['total'] == 1, 'Kolonnefilter, der rammer D')
    check(ui_search(db, 'SubC', card='booked')['total'] == 1 and ui_search(db, 'DELTA', card='booked')['total'] == 0, 'Statuskort-filter (Booket)')
    vals = subscriptions.column_values(db, {'window': 'counts', 'q': 'DELTA', 'show_inactive': '1', 'col': 'customer'})
    check('TESTKUNDE DELTA A/S' in str(vals), 'Kolonnefilterets værdiliste følger søgningen')

    print('7) Min uge, prognose og konkurrence er uændrede (søger ikke):')
    wl = {x['sub_id'] for x in subscriptions.work_lines(db)}
    check(wl == {'SubA0000001', 'SubB0000001', 'SubC0000001', 'SubF0000001'}, f'Min uge bruger kun tidsvinduet ({sorted(wl)})')

print('== Begge rækkefølger giver samme overblik ==')
check(sigs['cisco_foerst'] == sigs['ark_foerst'], 'Samme kunde, ansvarlig, status, note, tidsvindue og Cisco-status uanset rækkefølge'
      + ('' if sigs['cisco_foerst'] == sigs['ark_foerst'] else f" – forskel: {[k for k in EVERY if sigs['cisco_foerst'].get(k) != sigs['ark_foerst'].get(k)]}"))

print('== Genimport i en udfyldt database (ark først) – ingen dubletter, ingen tab ==')
db = os.path.abspath('tdb/subssearch_ark_foerst.db')
subscriptions.edit(db, 'SubD0000001', 'notice', 'Manuel note')
subscriptions.edit(db, 'SubG0000001', 'status', 'I gang')
import_cisco(db); import_sheet(db); import_cisco(db); import_sheet(db)
allr = {x['sub_id']: x for x in rows(db, ALL)}
check(sorted(allr) == EVERY and len(rows(db, ALL)) == len(EVERY), 'Stadig A–I, ingen dubletter')
check(allr['SubD0000001']['notice'] == 'Manuel note' and allr['SubG0000001']['status'] == 'I gang', 'Manuelle rettelser (note og status) bevares')
check((allr['SubC0000001']['agent'], allr['SubC0000001']['status']) == ('Bo', 'Booket') and allr['SubH0000001']['status'] == 'Fravalgt', 'Teamets felter bevares')
check(found(ui_search(db, 'Manuel note')) == ['SubD0000001'], 'Søgning på manuel note finder D uden for tidsvinduet')
check(ui_search(db, 'GOLF')['focus_total'] == 1 and found(ui_search(db, 'GOLF')) == ['SubG0000001'],
      'G med status "I gang": findes og er stadig i fokus (fokus undtager kun Booket, Fravalgt, Cancelled og Expired – uændret regel)')

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
