"""#204 (v1.45.0): Booket (Cisco) – Ciscos SIGNED-række for næste periode (uden server, isoleret testdatabase, kun opdigtede data).

Ejerens krav 1–8 (issue #204, 01-11-2026). Facit er skrevet i hånden herunder – det beregnes ikke med de funktioner, der testes.

Linjer (TESTKUNDE SIGNAL A/S, kunde-id 2041; alle udløber i samme Cisco-kvartal, kontrakt 9204000n, instans 204100n):
  L1  PMC-arket "Afventer kunden" + kommentar       + SIGNED næste periode -> Booket (Cisco); status og kommentar uændrede
  L2  rettet i programmet "Kunden har fravalgt"     + SIGNED              -> Fravalgt vinder (krav 3), "Cisco siger noget andet"
  L3  PMC Servicetilstand (E) = Fravalgt            + SIGNED              -> Fravalgt vinder (krav 3)
  L4  manuel Booket (med årsag)                     + SIGNED              -> Booket, uændret; manuel bookinglås bevares (krav 4)
  L5  ingen PMC-række og ingen status               + SIGNED              -> Booket (Cisco)
  L6  SIGNED starter 40 dage efter slutdatoen                              -> intet match (krav 1); to linjer som før
  L7  SIGNED på en anden kontrakt                                         -> #257 del 1: Booket (Cisco) · ny kontrakt (instansen
      har kun én aktuel linje – ejerens beslutning 2 på #255 og 09-11-2026; før #257: intet match, to linjer)
  L8  Cisco-status "BOOKED", ingen SIGNED-række (#184 CCWR-01)            -> IKKE Booket (Cisco); Ikke behandlet
Scenarier:
  A   kun ACTIVE-rækker (udgangspunkt)
  B   + SIGNED-rækker (#184 CCWR-08) – krav 1–5
  C   SIGNED forsvinder igen før periodeskiftet – krav 7 (intet var skrevet)
  D   periodeskift: den nye periode er ACTIVE; L1's gamle række står der stadig (EXPIRED), L5's er væk – krav 6
  E   periodeskift, hvor den nye periode SELV har en SIGNED-række for endnu en periode (L9, review af PR #206, P1):
      den gamle Booket (Cisco)-periode gemmes alligevel, og kvartalet tæller den fortsat som Booket
Kør fra repo-roden: python tests/cisco_booked_204_test.py
"""
import os, sys, io, json, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, users, activity, home, fun, statuses, period_status, periods, locks

os.makedirs('tdb', exist_ok=True)
DB = os.path.abspath('tdb/cisco_booked_204.db')
fails = []
def check(ok, msg):
    print(('  OK   ' if ok else '  FEJL ') + msg, flush=True)
    if not ok:
        fails.append(msg)

T = datetime.date.today()
D = datetime.timedelta
Q = home._quarter(T + D(45))
QS, QE = home._quarter_bounds(Q)
first = max(QS, T + D(5))
END = {n: first + D(n) for n in range(1, 9)}
assert all(QS <= d <= QE for d in END.values()), 'testdatoerne skal ligge i ét kvartal'
NEXT_END = {n: END[n] + D(365) for n in END}
INST = lambda n: str(2041000 + n)
CONTRACT = lambda n: '9204%04d' % n
NAME = 'TESTKUNDE SIGNAL A/S'
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
F = lambda d: d.strftime('%d-%b-%Y')


def svc(n, **kw):
    d = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': CONTRACT(n), 'Status': 'ACTIVE',
         'End Date': F(END[n]), 'Start Date': F(END[n] - D(364)), 'PAK/Serial Number': 'FOCS%04d' % n, 'Instance Number': INST(n),
         'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '2041', 'End Customer Name': NAME,
         'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
    d.update(kw)
    return d


def signed(n, gap=1, **kw):
    """Ciscos række for næste periode: start gap dage efter den nuværende slutdato."""
    return svc(n, Status='SIGNED', **{'Start Date': F(END[n] + D(gap)), 'End Date': F(NEXT_END[n] + D(gap - 1)), **kw})


def xlsx(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, r in enumerate(rows):
        ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
    wb.close()
    return b.getvalue()


def imp(rows, name):
    p = ccwr_lines.preview(DB, xlsx(rows), name)
    ccwr_lines.confirm(DB, p['token'], name, '', 'service')
    renewal.rebuild(DB)


FILE_A = [svc(n) for n in range(1, 9)]
FILE_B = [svc(n) for n in range(1, 8)] + [svc(8, Status='BOOKED')] + \
    [signed(n) for n in range(1, 6)] + [signed(6, gap=40), signed(7, **{'Subscription ID/Contract Number': '92049999'})]


def search(**a):
    return renewal.search(DB, {'q': NAME, 'limit': '500', **a})


def by_inst(rows):
    out = {}
    for r in rows:
        out.setdefault(r['instance'], []).append(r)
    return out


def cats():
    return {x['instance']: x['cat'] for x in renewal.work_lines(DB) if x.get('period') != 'tidligere'}


def competition():
    lines = renewal.work_lines(DB)
    f = fun.compute(DB, '', lines, T, [Q], [home._quarter_bounds(Q)])
    return {k: f['team'][k] for k in ('booked', 'lines', 'missing_lines')}


def period(rs=None):
    return period_status.window(DB, rs or [(QS.isoformat(), QE.isoformat())], 'line', show_declined=True)


def written():
    """Det, brugeren har registreret (må aldrig ændres af Booket (Cisco) før periodeskiftet)."""
    with sqlite3.connect(DB) as c:
        return (sorted(c.execute("SELECT instance,customer_status,comment FROM pmc_rows").fetchall()),
                sorted(c.execute("SELECT ident,customer_status,comment FROM renewal_edits").fetchall()),
                c.execute('SELECT COUNT(*) FROM period_history').fetchone()[0])


# ---------------- udgangspunkt ----------------
for s in ('', '-wal', '-shm', '-journal'):
    if os.path.exists(DB + s):
        os.remove(DB + s)
app.DB = Path(DB)
app.init()
with sqlite3.connect(DB) as c:
    ids = {r[1]: r[0] for r in c.execute('SELECT id,display_name FROM employees')}
    users.set_access(c, '', ids['Anna'], ['renewal'], True)
imp(FILE_A, 'A.xlsx')
pmc.save_import(DB, 'pmc.xlsx', [{'row_number': n, 'customer': NAME, 'product': 'C9300-48P', 'serial': 'FOCS%04d' % n, 'instance': INST(n),
                                  'service': 'SNT', 'expiry': END[n].strftime('%d-%m-%Y'), 'owner': 'Bo',
                                  'customer_status': 'Afventer kunden' if n == 1 else '', 'comment': 'PMC-kommentar L1' if n == 1 else '',
                                  'opportunity': str(1000 * n), 'selection': 'Fravalgt' if n == 3 else 'Tilvalgt', 'offer': ''}
                                 for n in (1, 2, 3, 4, 6, 7, 8)], {}, {})
renewal.rebuild(DB, force=True)
activity.set_context('Bo', 'testprofil')
R = {r['instance']: r for r in search()['rows']}
renewal.update(DB, {'rids': [R[INST(2)]['rid']], 'field': 'customer_status', 'value': 'Kunden har fravalgt', 'build': search()['build']})
R = {r['instance']: r for r in search()['rows']}
res = renewal.update(DB, {'rids': [R[INST(4)]['rid']], 'field': 'customer_status', 'value': 'Booket', 'reason': 'Testbooking', 'build': search()['build']})

print('A  Udgangspunkt (kun ACTIVE)')
cA = cats()
check(cA == {INST(1): 'in_progress', INST(2): 'declined', INST(3): 'declined', INST(4): 'booked', INST(5): 'none', INST(6): 'none',
             INST(7): 'none', INST(8): 'none'}, f'Kategorier før SIGNED ({cA})')
compA = competition()
check(compA == {'booked': 1, 'lines': 6, 'missing_lines': 5}, f'Konkurrencen før SIGNED = booket 1, linjer 6, mangler 5 ({compA})')
wA = written()

print('B  SIGNED-rækker for næste periode (#184 CCWR-08)')
imp(FILE_B, 'B.xlsx')
rows = search()['rows']
bi = by_inst(rows)
check(all(len(bi[INST(n)]) == 1 for n in range(1, 6)), 'Krav 5: L1–L5 er én linje i overblikket (SIGNED-rækken er ikke en linje for sig selv)')
check(len(bi[INST(6)]) == 2, 'Krav 1: SIGNED 40 dage efter parres ikke (to linjer som før)')
check(len(bi[INST(7)]) == 1 and (bi[INST(7)][0].get('cisco_signed') or {}).get('contract') == '92049999',
      f'#257: SIGNED på ny kontrakt (instansen har kun én aktuel linje) parres – kontraktnummeret følger med ({bi[INST(7)][0].get("cisco_signed")})')
L = {n: bi[INST(n)][0] for n in range(1, 6)}
cB = cats()
check({n: cB[INST(n)] for n in range(1, 9)} == {1: 'booked', 2: 'declined', 3: 'declined', 4: 'booked', 5: 'booked', 6: 'none', 7: 'booked', 8: 'none'},
      f'Krav 2–4: kategorier med SIGNED ({cB})')
check(L[1]['derived_status'] == 'Booket (Cisco)' and L[1]['customer_status'] == 'Afventer kunden' and L[1]['comment'] == 'PMC-kommentar L1',
      'Krav 2: L1 er afledt "Booket (Cisco)"; Status på kunden og kommentar er uændrede')
check(L[5]['derived_status'] == 'Booket (Cisco)' and L[5]['cisco_booked'] and L[5]['status_cat_key'] == 'booked', 'Krav 2: L5 (uden status) er Booket (Cisco)')
sg = L[1].get('cisco_signed') or {}
check(sg == {'start': (END[1] + D(1)).isoformat(), 'end': NEXT_END[1].isoformat(), 'contract': '', 'instance': ''}, f'Visning: SIGNED-perioden følger med hovedlinjen – samme kontrakt, intet kontrakt- eller instansnummer (#257 del 2) ({sg})')
check(L[2]['status_cat_key'] == 'declined' and L[2]['cisco_conflict'] and not L[2]['cisco_booked'], 'Krav 3: L2 (brugerens Fravalgt) forbliver Fravalgt – "Cisco siger noget andet"')
check(L[3]['status_cat_key'] == 'declined' and L[3]['cisco_conflict'] and not L[3]['cisco_booked'], 'Krav 3: L3 (Servicetilstand = Fravalgt) forbliver Fravalgt – "Cisco siger noget andet"')
check(L[4]['status_cat_key'] == 'booked' and not L[4]['cisco_booked'] and not L[4]['cisco_conflict'] and L[4]['derived_status'] == ''
      and L[4].get('cisco_signed'), 'Krav 4: L4 (manuel Booket) er uændret; SIGNED-rækken vises stadig under linjen')
check((L[4].get('lock') or {}).get('kind') == 'manual', f'Krav 4: L4 beholder sin manuelle bookinglås ({L[4].get("lock")})')
check(not L[1].get('lock') and not L[5].get('lock'), 'Krav 4: ingen bookinglås fra Booket (Cisco)')
with sqlite3.connect(DB) as c:
    lk = locks.locks_for(c, [L[1], L[5]])
check(not lk, 'Krav 4: locks.locks_for giver ingen lås på Booket (Cisco)-linjer')
check(not L[1]['signal'] and not L[5]['signal'], 'Designspec 2: ingen "Kræver handling" på Booket (Cisco)')
b8 = bi[INST(8)][0]
check(b8['status_cat_key'] == 'none' and not b8.get('cisco_signed'), '#184 CCWR-01: Cisco-status "BOOKED" uden SIGNED-række giver IKKE Booket (Cisco)')
check(written() == wA, 'Krav 2: intet er skrevet – PMC-arket, programmets rettelser og periodehistorikken er uændrede')
compB = competition()
check(compB == {'booked': 4, 'lines': 6, 'missing_lines': 2}, f'Krav 2: konkurrencen tæller L1, L4, L5 og (#257) L7 som Booket ({compB})')
pB = period()['stats']
check((pB['basis'], pB['booked'], pB['declined'], pB['missing']) == (8, 4, 2, 2), f'Krav 2: periodekortene i kvartalet: grundlag 8, Booket 4 (#257: med L7), Fravalgt 2, mangler 2 ({pB})')
nq = home._quarter(NEXT_END[1])
nb = home._quarter_bounds(nq)
pN = period([(nb[0].isoformat(), nb[1].isoformat())])['stats']
check(pN['basis'] == 1, f'Krav 5: SIGNED-rækkerne for L1–L5 og (#257) L7 tæller ikke i næste periodes kvartal (kun L6: grundlag {pN["basis"]})')
with sqlite3.connect(DB) as c:
    act = c.execute("SELECT COUNT(*) FROM renewal_rows WHERE signal<>'' AND instance IN (?,?)", (INST(1), INST(5))).fetchone()[0]
check(act == 0, 'Opgavekortet "Kræver handling" tæller ikke L1/L5')
f_booked = {r['instance'] for r in search(cat='booked')['rows']}
check({INST(1), INST(4), INST(5)} <= f_booked and INST(2) not in f_booked, 'Filterpanelet "Booket" viser Booket (Cisco)-linjerne')
dash = search()['dashboard']
check(dash['booked'] >= 3, f'Dashboardet tæller Booket (Cisco) som Booket ({dash["booked"]})')

# brugeren vælger Booket / Fravalgt på en Booket (Cisco)-linje
R = {r['instance']: r for r in search()['rows'] if r.get('cisco_signed')}
renewal.update(DB, {'rids': [R[INST(5)]['rid']], 'field': 'customer_status', 'value': 'Kunden har fravalgt', 'build': search()['build']})
r5 = {r['instance']: r for r in search()['rows']}[INST(5)]
check(r5['status_cat_key'] == 'declined' and r5['cisco_conflict'] and not r5['cisco_booked'], 'Brugeren vælger Fravalgt på en Booket (Cisco)-linje -> Fravalgt med konfliktvisning')
renewal.update(DB, {'rids': [r5['rid']], 'field': 'customer_status', 'value': '', 'build': search()['build']})
r5 = {r['instance']: r for r in search()['rows']}[INST(5)]
check(r5['cisco_booked'], 'Status ryddet igen -> Booket (Cisco) igen')
wB = written()

print('C  SIGNED forsvinder før periodeskiftet (krav 7)')
imp(FILE_A, 'C.xlsx')
cC = cats()
check(cC == cA, f'Krav 7: kategorierne er som før SIGNED ({cC})')
rC = by_inst(search()['rows'])
check(not any(r.get('cisco_signed') for v in rC.values() for r in v), 'Krav 7: ingen SIGNED-række og intet "Booket (Cisco)"')
check(written()[2] == 0, 'Krav 7: intet er gemt i periodehistorikken')

print('D  Periodeskift (krav 6)')
imp(FILE_B, 'B2.xlsx')
check(cats()[INST(1)] == 'booked', 'Før skiftet: L1 er Booket (Cisco) igen')
new = lambda n: svc(n, **{'Start Date': F(END[n] + D(1)), 'End Date': F(NEXT_END[n])})
FILE_D = ([svc(1, Status='EXPIRED'), new(1), new(5), svc(2, Status='EXPIRED'), new(2)] + [svc(n) for n in (3, 4, 6, 7)] + [signed(n) for n in (3, 4)]
          + [signed(6, gap=40), signed(7, **{'Subscription ID/Contract Number': '92049999'}), svc(8, Status='BOOKED')])
imp(FILE_D, 'D.xlsx')
with sqlite3.connect(DB) as c:
    hist = {k: (p, st, cm, src) for k, p, st, cm, src in c.execute("SELECT key,period,status,comment,source FROM period_history")}
    pst = c.execute('SELECT customer_status,comment FROM pmc_rows WHERE instance=?', (INST(1),)).fetchone()
idents = {INST(n): r['ident'] for n in (1, 2, 5) for r in by_inst(search()['rows'])[INST(n)]}
h1, h5 = hist.get(idents[INST(1)]), hist.get(idents[INST(5)])
check(h1 == (END[1].isoformat(), 'Booket', 'PMC-kommentar L1', 'cisco'), f'Krav 6: L1\'s gamle periode er gemt som Booket (Cisco) med periodens kommentar ({h1})')
check(h5 == (END[5].isoformat(), 'Booket', '', 'cisco'), f'Krav 6: L5\'s gamle periode er gemt som Booket (Cisco) ({h5})')
h2 = hist.get(idents[INST(2)])
check(h2 and h2[1] == 'Kunden har fravalgt' and h2[3] == 'program', f'Krav 3/6: L2 (Fravalgt) gemmes som Fravalgt – ikke Booket (Cisco) – ved periodeskiftet ({h2})')
check(len(by_inst(search()['rows'])[INST(2)]) == 2, 'Krav 6: L2\'s gamle periode var ikke Booket (Cisco) og vises derfor som før (to rækker)')
check(pst == ('', ''), f'Krav 6: PMC-arkets status/kommentar for den gamle periode er flyttet til historikken som ved ethvert periodeskift ({pst})')
dI = by_inst(search()['rows'])
check(len(dI[INST(1)]) == 1 and dI[INST(1)][0]['end_iso'] == NEXT_END[1].isoformat(),
      'Krav 6: L1 er én linje – den nye periode er hovedlinjen (den gamle EXPIRED-række tæller ikke igen)')
check(dI[INST(1)][0]['status_cat_key'] == 'none' and dI[INST(5)][0]['status_cat_key'] == 'none', 'Krav 6: den nye periode er åben (Ikke behandlet)')
pv = (dI[INST(1)][0].get('prev') or [{}])[0]
check(pv.get('source') == 'cisco' and pv.get('status') == 'Booket', f'Historikken på linjen viser kilden Cisco ({pv})')
pD = period()
check((pD['stats']['basis'], pD['stats']['booked'], pD['stats']['declined']) == (8, 4, 2), f'Krav 6: kvartalet tæller fortsat L1 og L5 som Booket – én gang (#257: + L7) ({pD["stats"]})')
prevs = {x['instance']: x for x in pD['previous']}
check(prevs.get(INST(1), {}).get('source') == 'cisco' and prevs.get(INST(5), {}).get('cat') == 'booked', 'Krav 6: kvartalets tidligere perioder viser Booket (Cisco)')
compD = competition()
check(compD['booked'] == 4, f'Krav 6: konkurrencen tæller L1, L4, L5 og (#257) L7 som Booket – én gang ({compD})')
wl = [x for x in renewal.work_lines(DB) if x['instance'] == INST(1)]
# den nye periode udløber mere end 12 måneder frem og er derfor ikke med i Min uge endnu
check(sorted((x['date'].isoformat(), x['state']) for x in wl) == [(END[1].isoformat(), 'booked')],
      f'Krav 6: Min uge/konkurrence: gammel periode booket, ny periode åben – ingen dobbelttælling ({[(x["date"], x["state"]) for x in wl]})')
renewal.rebuild(DB, force=True)
with sqlite3.connect(DB) as c:
    n_hist = c.execute('SELECT COUNT(*) FROM period_history').fetchone()[0]
check(n_hist == 3 and len(by_inst(search()['rows'])[INST(1)]) == 1, f'Ny ombygning: ingen ekstra historik ({n_hist}) og stadig én L1-linje')
check(cats()[INST(3)] == 'declined' and cats()[INST(4)] == 'booked', 'L3 (Fravalgt) og L4 (Booket) er uændrede')

print('E  Periodeskift, hvor den nye periode selv har en SIGNED-række (review af PR #206, P1)')
END[9] = END[8]
NEXT_END[9] = END[9] + D(365)
assert QS <= END[9] <= QE
imp(FILE_D + [svc(9), signed(9)], 'E1.xlsx')
check(cats()[INST(9)] == 'booked', 'Før skiftet: L9 er Booket (Cisco)')
pE1 = period()
check((pE1['stats']['basis'], pE1['stats']['booked']) == (9, 5), f'Før skiftet: kvartalet tæller L9 som Booket (#257: + L7) ({pE1["stats"]})')
third = svc(9, Status='SIGNED', **{'Start Date': F(NEXT_END[9] + D(1)), 'End Date': F(NEXT_END[9] + D(365))})
imp(FILE_D + [svc(9, **{'Start Date': F(END[9] + D(1)), 'End Date': F(NEXT_END[9])}), third], 'E2.xlsx')   # den gamle række er væk
eI = by_inst(search()['rows'])[INST(9)]
with sqlite3.connect(DB) as c:
    h9 = c.execute("SELECT period,status,source FROM period_history WHERE key=?", (eI[0]['ident'],)).fetchall()
check(h9 == [(END[9].isoformat(), 'Booket', 'cisco')], f'P1: L9\'s gamle periode er gemt som Booket (Cisco), selv om den nye periode har en SIGNED-række ({h9})')
check(len(eI) == 1 and eI[0]['end_iso'] == NEXT_END[9].isoformat() and eI[0]['cisco_booked'],
      'P1: L9 er én linje – den nye periode er hovedlinjen og er selv Booket (Cisco) via sin SIGNED-række')
pE2 = period()
check((pE2['stats']['basis'], pE2['stats']['booked']) == (9, 5), f'P1: det gamle kvartal tæller fortsat L9 som Booket (#257: + L7) – grundlag og antal falder ikke ({pE2["stats"]})')
renewal.rebuild(DB, force=True)
with sqlite3.connect(DB) as c:
    n9 = c.execute("SELECT COUNT(*) FROM period_history WHERE key=?", (eI[0]['ident'],)).fetchone()[0]
check(n9 == 1, f'P1: ny ombygning giver ingen ekstra historik for L9 ({n9})')

print()
print('FEJL: ' + str(len(fails)) if fails else 'Alle kontroller bestået')
sys.exit(1 if fails else 0)
