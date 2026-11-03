"""#222 del 3: konkurrencen – serverdelen uden server. Kontrollerer, at rangeringen er Booket % efter #153 (statuses.measure:
Fravalgt tæller med i grundlaget – før talt fra), mindst 3 fornyelser, rækkefølge (procent, booket, navn), linjer og aftaler
(én pr. aftale) i samme tal, at fun.basis giver præcis grundlaget bag deltagerens tal, at teamets tal er #153-målingen af de
samme fornyelser, at de gamle team-felter er uændrede, at "Grundlaget for <navn>" (home._fun_basis) stemmer med rækken og skelner
linjer/aftaler, og at fun_basis kræver adgang til Fornyelsesoverblik. Kun opdigtede data. Kør fra repo-roden: python tests/fun_222_test.py"""
import sys, os, datetime
sys.path.insert(0, os.path.abspath('.'))
import fun, home, statuses

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date(2026, 11, 2)
Q = home._quarter(T)
B = [home._quarter_bounds(Q)]
D = lambda n: T + datetime.timedelta(days=n)
def ln(owner, cat, days=10, kind='service', sub=None, cust='TESTKUNDE ALFA A/S'):
    state = {'booked': 'booked', 'declined': 'lost'}.get(cat, 'open')
    return {'owner': owner, 'cat': cat, 'state': state, 'date': D(days) if days is not None else None, 'kind': kind, 'sub_id': sub, 'value': 1000.0,
            'customer': cust, 'product': 'C9300-24P' if kind != 'subscription' else 'E3-N-AIR', 'status': ''}
L = ([ln('Anna', c) for c in ('booked', 'booked', 'booked', 'declined', 'none')] +                       # 3/5 = 60 % (før: 3/4 = 75 %)
     [ln('Bo', c) for c in ('booked', 'booked', 'in_progress')] +                                         # 2/3 = 66,7 %
     [ln('Carl', 'booked'), ln('Carl', 'none'), ln('Carl', 'booked', kind='subscription', sub='SUBC1'), ln('Carl', 'declined', kind='subscription', sub='SUBC2')] +  # 2/4 = 50 %
     [ln('Dina', 'booked'), ln('Dina', 'booked')] +                                                       # kun 2 -> ikke med
     [ln('Anna', 'booked', days=400), ln('Anna', 'booked', days=None)])                                   # uden for kvartalet / uden dato
os.makedirs('tdb', exist_ok=True)   # konkurrencen forsøger at gemme teamets øjebliksbillede – en tom database er nok
f = fun.compute(os.path.abspath('tdb/fun_222_dummy.db'), 'Anna', L, T, [Q], B)

print('1) Rangering efter Booket % med Fravalgt i grundlaget (#153):')
top = f['leaderboard']['top']
check([(r['owner'], r['pct']) for r in top] == [('Bo', 66.7), ('Anna', 60.0), ('Carl', 50.0)], f'Rækkefølge og procent ({[(r["owner"], r["pct"]) for r in top]})')
a = f['leaderboard']['me']
check(a and a['owner'] == 'Anna' and a['booked'] == 3 and a['basis'] == 5 and a['declined'] == 1 and a['missing'] == 1 and a['rank'] == 2,
      f'Anna: 3 af 5 (Fravalgt tæller med), 1 tilbage, nr. 2 ({a})')
check(a['pct'] == statuses.measure(['booked'] * 3 + ['declined', 'none'])['booked_percent'], 'Samme formel som Status i kvartalet (statuses.measure)')
check(f['leaderboard']['n'] == 3 and all(r['owner'] != 'Dina' for r in top) and f['leaderboard']['min_basis'] == 3, 'Under 3 fornyelser er ikke med (Dina)')
c = next(r for r in top if r['owner'] == 'Carl')
check(c['basis'] == 4 and c['lines'] == 2 and c['subs'] == 2, f'Linjer og aftaler i samme tal – hver aftale én gang ({c})')
L2 = L + [ln('Eva', 'booked'), ln('Eva', 'booked'), ln('Eva', 'none'), ln('Finn', 'booked'), ln('Finn', 'booked'), ln('Finn', 'none')]
order = [r['owner'] for r in fun.compute(os.path.abspath('tdb/fun_222_dummy.db'), '', L2, T, [Q], B)['leaderboard']['top']]
check(order == ['Bo', 'Eva', 'Finn'], f'Samme procent: flest bookede, derefter navn ({order})')

print('2) Grundlaget = tallene:')
for o in ('Anna', 'Bo', 'Carl'):
    sel = fun.basis(L, o, B)
    r = fun._row(o, sel)
    want = next(x for x in top if x['owner'] == o)
    check(len(sel) == want['basis'] and r['booked'] == want['booked'] and r['pct'] == want['pct'], f'{o}: fun.basis giver {len(sel)} = grundlaget i rangeringen')
check(all(x['date'] and B[0][0] <= x['date'] <= B[0][1] for x in fun.basis(L, 'Anna', B)), 'Kun fornyelser med udløb i perioden (ikke dag 400 eller uden dato)')

print('3) Teamets tal:')
tm = f['team']
inq = [x for x in L if x['date'] and B[0][0] <= x['date'] <= B[0][1]]
check(tm['measure'] == statuses.measure(x['cat'] for x in inq), f"Teamets måling = #153 af de samme fornyelser ({tm['measure']['booked']}/{tm['measure']['basis']})")
check(tm['measure']['basis'] == 14 and tm['measure']['declined'] == 2, 'Fravalgt tæller med i teamets grundlag')
check(tm['booked'] == sum(x['state'] == 'booked' for x in inq) and tm['lines'] == sum(x['state'] != 'lost' for x in inq) and tm['missing_lines'] == sum(x['state'] == 'open' for x in inq),
      'De gamle felter (booked, lines, missing_lines) er uændrede')

print('4) "Grundlaget for <navn>" (home._fun_basis):')
d = home._fun_basis(L, 'Carl', [Q], lambda v: str(v or '').strip(), None, False, T)
check(d['row']['basis'] == len(d['items']) == 4 and [x['kind'] for x in d['items']] == ['line', 'line', 'subscription', 'subscription'],
      'Alle fire fornyelser, linjer først og aftaler adskilt')
check({x['sub_id'] for x in d['items'] if x['kind'] == 'subscription'} == {'SUBC1', 'SUBC2'} and d['counted'], 'Aftalerne med Subscription ID; Carl er med i rangeringen')
check(set(d['items'][0]) == {'kind', 'customer', 'product', 'end', 'cat', 'status', 'sub_id', 'period'} and 'value' not in d['items'][0], 'Ingen beløb i svaret')
d2 = home._fun_basis(L, 'Dina', [Q], lambda v: str(v or '').strip(), None, True, T)
check(not d2['counted'] and d2['row']['basis'] == 2 and d2['subs_hidden'], 'Under 3: vises, men markeret "ikke med"; adgangsnoten for Subscriptions følger med')
d3 = home._fun_basis(L, ' anna ', [Q], lambda v: {'anna': 'Anna'}.get(str(v).strip().casefold(), str(v).strip()), None, False, T)
check(d3['owner'] == 'Anna' and d3['row']['basis'] == 5, 'Deltageren findes på den fælles ansvarlig-identitet (canon)')
for allow in ({'home', 'subs'}, set()):
    try:
        home.fun_basis('x.db', {'owner': 'Anna'}, allow); check(False, f'Uden Fornyelsesoverblik afvises ({allow})')
    except PermissionError:
        check(True, f'Uden Fornyelsesoverblik afvises ({sorted(allow)})')
try:
    home.fun_basis('x.db', {'owner': ''}, None); check(False, 'Uden deltager afvises')
except ValueError:
    check(True, 'Uden deltager afvises')

print()
print('ALT OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
