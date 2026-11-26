"""#331 (v1.62.3): "Se alle" på kortet Cisco-prisstigning og det interne Excel-udtræk (uden server, isoleret testdatabase, kun
opdigtede data). Facit er skrevet i hånden herunder – det regnes ikke med de funktioner, der testes. Excel-filen læses tilbage med openpyxl.

Opdigtede priser (fil A): TEST-A 100 -> 125 · TEST-B 1000 -> 1100 · TEST-C 10 -> 12 · TEST-DOWN 100 -> 90 · TEST-SAME 50 -> 50.
TEST-A2 står IKKE i filen (må ikke få prisen for TEST-A). Ikrafttrædelse = i dag + 10.

Koncerner (Navision-debitorer, Cisco-konti placeret som i fanen Uden debitor):
  K1 ALFA = debitor 20001 + 20002 lagt under: TEST-A ×1 (Anna, slut +40) og TEST-B ×1 (Anna, slut +41) -> én kunde, debitor "20001, 20002"
  K2 BETA (Anna): TEST-A ×1 slut +9 (= dagen før ikrafttræden -> "Udløber før ikrafttræden")
  K3 GAMMA (Bo): TEST-A ×1 slut +10 (selve dagen -> ingen markering) + TEST-A2 (ukendt) + tom SKU (ikke vurderet, ingen rækker)
  K4 DELTA (Bo): TEST-SAME ×1 med minor TEST-A -> kunde (+25 af 150), men INGEN række i Enheder (minor har ingen egen række)
  K5 EPS (Bo, status "Afventer kunden" = I gang): TEST-C ×2 (10 -> 12, +4)
  K6 ZETA (Bo): TEST-B ×1 · K7 ETA (Bo): TEST-A ×3 · K8 THETA (Bo): TEST-C ×10
  K9 IOTA (Bo): kun TEST-DOWN -> samlet stigning < 0 -> udeladt i begge faner
  Uden debitor (Bo): to linjer TEST-A på Cisco-konti, der ikke er placeret -> altid i Enheder med "Berørt – uden debitor"
Teamets tal: 8 kunder (kortet viser top 5 af 8). Kun mine kunder (Anna): K1 og K2 = 2 kunder.
Enheder (team): K1 2 + K2 1 + K3 1 + K5 1 + K6 1 + K7 1 + K8 1 + uden debitor 2 = 10 linjer, heraf 2 uden debitor.
Kør fra repo-roden: python tests/prisstigning_331_test.py
"""
import os, sys, io, json, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('tests'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, activity, kundekort, recon, prisstigning as ps
import kk_seed

os.makedirs('tdb', exist_ok=True)
DB = os.path.abspath('tdb/prisstigning_331.db')
fails = []


def check(ok, msg):
    print(('  OK   ' if ok else '  FEJL ') + msg, flush=True)
    if not ok:
        fails.append(msg)


def pricefile(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True})
    wb.add_worksheet('Products').write_row(0, 0, ['Product SKU'])
    ws = wb.add_worksheet('Services'); ws.write_row(0, 0, ['Published – blank cells mean change is not applicable'])
    ws.write_row(1, 0, [' Service SKU', ' EMEA Current GPL', ' EMEA Future GPL '])
    for i, r in enumerate(rows):
        ws.write_row(2 + i, 0, list(r))
    wb.close(); return b.getvalue()


T = datetime.date.today()
D = datetime.timedelta
EFF = T + D(10)
F = lambda d: d.strftime('%d-%b-%Y')
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
LINES, PMC = [], []
_n = [0]


def svc(acc, cust, sku, end, qty=1, owner='Bo', status='', **kw):
    _n[0] += 1
    n = _n[0]
    inst = str(3310000 + n)
    d = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9331%04d' % n, 'Status': 'ACTIVE', 'End Date': F(end),
         'Start Date': F(end - D(364)), 'PAK/Serial Number': 'FEXP%04d' % n, 'Instance Number': inst, 'Service SKU': sku,
         'Service Level/Offer Type': 'SNT', 'End Customer ID': acc, 'End Customer Name': cust, 'Item Type': 'CHASSIS',
         'Major/Minor': 'Major', 'Quantity': str(qty)}
    d.update(kw)
    LINES.append(d)
    PMC.append({'row_number': n, 'customer': cust, 'product': 'C9300-48P', 'serial': d['PAK/Serial Number'], 'instance': inst, 'service': 'SNT',
                'expiry': end.strftime('%d-%m-%Y'), 'owner': owner, 'customer_status': status, 'comment': '', 'opportunity': '1000',
                'selection': 'Tilvalgt', 'offer': ''})
    return d


K = lambda s: 'TESTKUNDE %s 331 A/S' % s
svc('83101', K('ALFA'), 'TEST-A', T + D(40), owner='Anna')
svc('83102', K('ALFA DATTER'), 'TEST-B', T + D(41), owner='Anna')
svc('83103', K('BETA'), 'TEST-A', T + D(9), owner='Anna')
svc('83104', K('GAMMA'), 'TEST-A', T + D(10))
svc('83104', K('GAMMA'), 'TEST-A2', T + D(12))
svc('83104', K('GAMMA'), '', T + D(13))
dm = svc('83105', K('DELTA'), 'TEST-SAME', T + D(50))
LINES.append(dict(dm, **{'Major/Minor': 'Minor', 'Parent Instance Number': dm['Instance Number'], 'Instance Number': '3319901',
                         'PAK/Serial Number': '', 'Service SKU': 'TEST-A', 'Item Type': 'MODULE'}))
svc('83106', K('EPS'), 'TEST-C', T + D(60), qty=2, status='Afventer kunden')
svc('83107', K('ZETA'), 'TEST-B', T + D(70))
svc('83108', K('ETA'), 'TEST-A', T + D(80), qty=3)
svc('83109', K('THETA'), 'TEST-C', T + D(90), qty=10)
svc('83110', K('IOTA'), 'TEST-DOWN', T + D(95))
u1 = svc('83198', K('UDEN EN'), 'TEST-A', T + D(30))
u2 = svc('83199', K('UDEN TO'), 'TEST-A', T + D(31))


def xlsx(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, r in enumerate(rows):
        ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
    wb.close()
    return b.getvalue()


def tx(fn):
    c = sqlite3.connect(DB, isolation_level=None)
    try:
        c.execute('BEGIN IMMEDIATE'); r = fn(c); c.execute('COMMIT'); return r
    except BaseException:
        if c.in_transaction:
            c.execute('ROLLBACK')
        raise
    finally:
        c.close()


def load_list(blob, name):
    with sqlite3.connect(DB) as c:
        pre = ps.preview(c, blob, EFF.strftime('%d-%m-%Y'))
    return tx(lambda c: ps.save(c, activity, blob, EFF.strftime('%d-%m-%Y'), pre['token'], name, 'Anna'))


for s in ('', '-wal', '-shm', '-journal'):
    if os.path.exists(DB + s):
        os.remove(DB + s)
app.DB = Path(DB)
app.init()
pv = ccwr_lines.preview(DB, xlsx(LINES), 'svc.xlsx')
ccwr_lines.confirm(DB, pv['token'], 'svc.xlsx', '', 'service')
pmc.save_import(DB, 'pmc.xlsx', PMC, {}, {})
kk_seed.place(DB, {'20001': ('KONCERN ALFA', ['83101']), '20002': ('ALFA DATTER', ['83102']), '20003': ('KONCERN BETA', ['83103']),
                   '20004': ('KONCERN GAMMA', ['83104']), '20005': ('KONCERN DELTA', ['83105']), '20006': ('KONCERN EPS', ['83106']),
                   '20007': ('KONCERN ZETA', ['83107']), '20008': ('KONCERN ETA', ['83108']), '20009': ('KONCERN THETA', ['83109']),
                   '20010': ('KONCERN IOTA', ['83110'])})
kundekort.act(DB, {'action': 'under', 'debitor': '20002', 'target': '20001'}, 'Anna')
renewal.rebuild(DB, force=True)
activity.set_context('Anna', 'testprofil')

print('1  Uden prisliste')
try:
    ps.export_data(DB, 'team', '', T); check(False, 'Uden prisliste: forklaring')
except LookupError as e:
    check(str(e) == 'Indlæs Ciscos prisliste først.', f'Uden prisliste: "Indlæs Ciscos prisliste først" ({e})')
try:
    ps.export_data(DB, 'alle', '', T); check(False, 'Ukendt valg afvises')
except ValueError:
    check(True, 'Ukendt valg afvises')

FILE_A = pricefile([('TEST-A', 100, 125), ('TEST-B', 1000, 1100), ('TEST-C', 10, 12), ('TEST-DOWN', 100, 90), ('TEST-SAME', 50, 50)])
load_list(FILE_A, 'prisfil-A.xlsx')

print('2  "Se alle" på kortet (krav 10)')
C = ps.card(DB, '', T)
CA = ps.card(DB, 'Anna', T)
NM = lambda keys, d=C: [d['customers'][k]['customer'] for k in keys]
check(C['total'] == 8 and all(len(C['tops'][s]) == 5 for s in ps.SORTS), f'Teamets tal: top 5 af 8 ({C["total"]})')
check(all(len(C['order'][s]) == 8 and C['order'][s][:5] == C['tops'][s] for s in ps.SORTS),
      'Se alle: alle 8 i hver af de fire sorteringer, begyndende med de samme 5 som kortet')
check(set(C['customers']) == set(C['order']['total']) and 'KONCERN IOTA' not in NM(C['order']['total']), 'Alle 8 kunder har kortets felter; kunden med fald er ikke med')
check(sorted(NM(C['order']['total'])) == sorted(['KONCERN ALFA', 'KONCERN BETA', 'KONCERN GAMMA', 'KONCERN DELTA', 'KONCERN EPS', 'KONCERN ZETA',
                                                   'KONCERN ETA', 'KONCERN THETA']), f'Koncern med to debitorer = én kunde; uden debitor er ikke en kunde ({NM(C["order"]["total"])})')
check(CA['total'] == 2 and CA['order'] == {} and sorted(NM(CA['tops']['total'], CA)) == ['KONCERN ALFA', 'KONCERN BETA'],
      'Mine tal (Anna): kun 2 egne kunder og ingen "Se alle" (5 eller færre)')
blob = json.dumps(C)
check(not any(w in blob for w in ('"inc"', '"base"', 'current', 'future', '1100', '"cur"', '"fut"')), 'Ingen beløb eller priser i kortets svar (#329)')

print('3  Excel – Teamets tal')
data, fname, counts = ps.export_xlsx(DB, 'team', '', T)
check(fname == f'Cisco-prisstigning_{EFF.isoformat()}_team_{T.isoformat()}_{recon.add_months(T, 6).isoformat()}.xlsx' and 'TESTKUNDE' not in fname, f'Filnavn uden kundenavne ({fname})')
wb = openpyxl.load_workbook(io.BytesIO(data))
check(wb.sheetnames == ['Kunder', 'Enheder', 'Om udtrækket'], f'Fanerne ({wb.sheetnames})')
ku = [list(r) for r in wb['Kunder'].iter_rows(values_only=True)]
en = [list(r) for r in wb['Enheder'].iter_rows(values_only=True)]
check(tuple(ku[0]) == ps.KUNDE_COLS and tuple(en[0]) == ps.ENHED_COLS, 'Kolonnerne i Kunder og Enheder')
check(len(ku) - 1 == 8 == C['total'], f'Kunder = kortets 8 kunder ({len(ku) - 1})')
kbn = {r[0]: r for r in ku[1:]}
alfa = kbn['KONCERN ALFA']
check(alfa[1] == '20001, 20002' and alfa[4] == 2 and alfa[5] == 1100 and alfa[6] == 1225 and alfa[7] == 125 and abs(alfa[8] - 125 / 1100) < 1e-9,
      f'Koncern ALFA: begge debitornumre, 2 linjer, 1.100 -> 1.225, +125 ({alfa})')
pcts = {C['customers'][k]['customer']: C['customers'][k]['pct'] for k in C['order']['total']}
check(all(round(r[8] * 100, 1) == pcts[r[0]] for r in ku[1:]), 'Samme procent som kortet for hver kunde')
check(ku[1][0] == C['customers'][C['order']['total'][0]]['customer'], 'Sorteret som kortets standard (størst samlet stigning)')
delta = kbn['KONCERN DELTA']
check(delta[5] == 150 and delta[7] == 25 and delta[4] == 1, f'DELTA: summen er over alle vurderede linjer (50 + minor 100 = 150), +25 ({delta})')
check(len(en) - 1 == 10 and counts['linjer'] == 10 and counts['uden_debitor'] == 2, f'Enheder: 10 berørte linjer, heraf 2 uden debitor ({len(en) - 1}, {counts})')
col = {h: i for i, h in enumerate(ps.ENHED_COLS)}
ebi = {r[col['Instansnummer']]: r for r in en[1:]}
check(not any(r[col['Kundenavn']] == K('DELTA') for r in en[1:]), 'Minor-linjer har ingen egen række (DELTA kun i Kunder)')
check(not any(r[col['Service SKU']] in ('TEST-A2', '', None) for r in en[1:]), 'Hel SKU: TEST-A2 får ikke TEST-A\'s pris; tom SKU giver ingen række')
check(not any(K('IOTA') == r[col['Kundenavn']] for r in en[1:]), 'Kunde med stigning ≤ 0 er udeladt i Enheder')
beta = [r for r in en[1:] if r[col['Kundenavn']] == K('BETA')][0]
gamma = [r for r in en[1:] if r[col['Kundenavn']] == K('GAMMA')][0]
check(beta[col['Nuværende GPL (pr. stk.)']] == 100 and beta[col['Fremtidig GPL (pr. stk.)']] == 125 and beta[col['Stigning (beløb)']] == 25
      and abs(beta[col['Stigning (%)']] - 0.25) < 1e-9, 'Én enhed 100 -> 125 = +25 og +25 %')
check(beta[col['Markering']] == ps.MARK_BEFORE and gamma[col['Markering']] in (None, ''), 'Udløb dagen før ikrafttræden markeres – selve dagen ikke')
check(isinstance(beta[col['Slutdato']], datetime.datetime) and beta[col['Slutdato']].date() == T + D(9), 'Slutdato som Excel-dato')
eps = [r for r in en[1:] if r[col['Kundenavn']] == K('EPS')][0]
check(eps[col['Status']] == 'I gang' and beta[col['Status']] == 'Ikke behandlet' and eps[col['Antal']] == 2 and eps[col['Stigning (beløb)']] == 4,
      'Status = statuskategori; antal 2 × (12 − 10) = +4')
ud = [r for r in en[1:] if r[col['Markering']] and ps.MARK_UDEN in r[col['Markering']]]
check(len(ud) == 2 and {r[col['Cisco-konto-ID']] for r in ud} == {'83198', '83199'} and {r[col['Cisco-kontonavn']] for r in ud} == {K('UDEN EN'), K('UDEN TO')}
      and all(r[col['Koncern']] in (None, '') for r in ud), 'Uden debitor: markering, Ciscos kontonavn og konto-ID')
check(all(isinstance(r[col['Nuværende GPL (pr. stk.)']], (int, float)) and r[col['Nuværende GPL (pr. stk.)']] != 0 for r in en[1:]), 'Kendte priser som tal – aldrig 0')
check(ps._num(None) == 'ukendt' and ps._num(0) == 0.0, 'En ukendt værdi skrives som "ukendt", aldrig 0')
om = {r[0]: r[1] for r in wb['Om udtrækket'].iter_rows(values_only=True) if r[0]}
check(om['Prisfil'] == 'prisfil-A.xlsx' and om['Grundlag'] == 'Teamets tal' and om['Kunder med prisstigning'] == 8 and om['Berørte linjer (fanen Enheder)'] == 10
      and om['  heraf uden debitor'] == 2 and om['Ikrafttrædelse'].date() == EFF and om['Periode fra'].date() == T
      and om['Periode til (inklusive)'].date() == recon.add_months(T, 6) and isinstance(om['Udtrukket'], datetime.datetime), 'Om udtrækket: kilder, datoer, periode, valg og antal')
check(om['  ' + ps.REASON_LABELS['unknown']] == 1 and om['  ' + ps.REASON_LABELS['nosku']] == 1 and om['Linjer, der ikke kunne vurderes'] == C['not_rated'],
      f'Uvurderede linjer pr. årsag som summer = kortets tal ({om["Linjer, der ikke kunne vurderes"]})')
txt = ' '.join(str(v) for r in wb['Om udtrækket'].iter_rows(values_only=True) for v in r if v)
check('større end summen' in txt and 'INTERNT' in txt, 'Om udtrækket forklarer summerne og at filen er intern')

print('4  Excel – Kun mine kunder')
dm_, fm, cm = ps.export_xlsx(DB, 'mine', 'Anna', T)
wm = openpyxl.load_workbook(io.BytesIO(dm_))
kum = [r for r in wm['Kunder'].iter_rows(min_row=2, values_only=True)]
check(len(kum) == 2 == CA['total'] and '_mine_' in fm and {r[0] for r in kum} == {'KONCERN ALFA', 'KONCERN BETA'}, 'Kun mine kunder: 2 kunder som kortets Mine tal')
check({r[0]: r[1] for r in wm['Om udtrækket'].iter_rows(values_only=True) if r[0]}['Grundlag'] == 'Kun mine kunder', 'Grundlaget står i Om udtrækket')
try:
    ps.export_data(DB, 'mine', '', T); check(False, 'Kun mine kunder uden profil afvises')
except ValueError:
    check(True, 'Kun mine kunder uden profil afvises')

print('5  Fil B afløser fil A, og ingen berørte linjer')
load_list(pricefile([('TEST-A', 100, 125), ('TEST-B', 1000, 1100), ('TEST-C', 10, 20), ('TEST-DOWN', 100, 90), ('TEST-SAME', 50, 50)]), 'prisfil-B.xlsx')
eb = [list(r) for r in openpyxl.load_workbook(io.BytesIO(ps.export_xlsx(DB, 'team', '', T)[0]))['Enheder'].iter_rows(min_row=2, values_only=True)]
epsb = [r for r in eb if r[col['Kundenavn']] == K('EPS')][0]
check(epsb[col['Fremtidig GPL (pr. stk.)']] == 20, 'Næste eksport bruger fil B')
load_list(pricefile([('TEST-INTET', 1, 2)]), 'prisfil-C.xlsx')
d0, f0, c0 = ps.export_xlsx(DB, 'team', '', T)
w0 = openpyxl.load_workbook(io.BytesIO(d0))
o0 = {r[0]: r[1] for r in w0['Om udtrækket'].iter_rows(values_only=True) if r[0]}
check(w0['Kunder'].max_row == 1 and w0['Enheder'].max_row == 1 and o0['Kunder med prisstigning'] == 0 and o0['Berørte linjer (fanen Enheder)'] == 0,
      'Ingen berørte: filen dannes med tomme faner og 0 i Om udtrækket')

print('6  Rettighed, log og intet skrevet')
src = open('app.py', encoding='utf-8').read()
admin = src.split('ADMIN_POST={')[1].split('}')[0]
view_ok = src.split('VIEW_POST_OK={')[1].split('}')[0]
check("'/api/prisliste/eksport'" in admin and '/api/prisliste/eksport' not in view_ok, 'Kun administrator (ADMIN_POST) og spærret under "Se som …" (ikke i VIEW_POST_OK)')
check("self.alog('export','export','prisstigning',ref=fname,details=counts)" in src and set(counts) == {'valg', 'fra', 'til', 'kunder', 'linjer', 'uden_debitor', 'ikke_vurderet'},
      'Hændelsen export med valg og antal – ingen kundedata')


def snap():
    with sqlite3.connect(DB) as c:
        return [c.execute(f'SELECT COUNT(*), COALESCE(MAX(rowid),0) FROM {t}').fetchone() for t in
                ('renewal_edits', 'period_history', 'activity_log', 'price_lists', 'price_items', 'pmc_rows')]


s0 = snap()
ps.export_xlsx(DB, 'team', '', T); ps.export_xlsx(DB, 'mine', 'Anna', T); ps.card(DB, '', T)
check(snap() == s0, 'Eksport og "Se alle" skriver intet i databasen')

print('8  Review AFL-332-2: ingen placerede konti – "uden debitor" følger linjens egen debitor')
# Ny database uden kundekort: kortet grupperer pr. kundenavn, men ingen linje har en debitor.
#  Anna: ALFA-U TEST-A ×1 (+25) · NET-U TEST-A ×1 (+25) + TEST-DOWN ×3 (−30) = samlet −5 (kunden udelades, linjerne ikke)
#  Bo:   BETA-U TEST-B ×1 (+100)
# Teamets tal: Kunder = ALFA-U og BETA-U; Enheder = 4 linjer, alle "Berørt – uden debitor". Kun mine kunder (Anna): 1 kunde, 3 linjer.
DB2 = os.path.abspath('tdb/prisstigning_331_uden.db')
for s_ in ('', '-wal', '-shm', '-journal'):
    if os.path.exists(DB2 + s_):
        os.remove(DB2 + s_)
LINES[:], PMC[:] = [], []
svc('83301', K('ALFA-U'), 'TEST-A', T + D(20), owner='Anna')
svc('83302', K('NET-U'), 'TEST-A', T + D(21), owner='Anna')
svc('83302', K('NET-U'), 'TEST-DOWN', T + D(22), qty=3, owner='Anna')
svc('83303', K('BETA-U'), 'TEST-B', T + D(23), owner='Bo')
DB, app.DB = DB2, Path(DB2)
app.init()
pv = ccwr_lines.preview(DB, xlsx(LINES), 'svc2.xlsx')
ccwr_lines.confirm(DB, pv['token'], 'svc2.xlsx', '', 'service')
pmc.save_import(DB, 'pmc2.xlsx', PMC, {}, {})
renewal.rebuild(DB, force=True)
load_list(FILE_A, 'prisfil-A.xlsx')
C2 = ps.card(DB, '', T)
check(not C2['grouped'] and C2['total'] == 2 and C2['uden'] == 0, f'Kortets kundegruppering er bevaret (pr. kundenavn, 2 kunder) ({C2["total"]}, grouped={C2["grouped"]})')
for scope, me, n_k, n_e in (('team', '', 2, 4), ('mine', 'Anna', 1, 3)):
    dx, fx, cx = ps.export_xlsx(DB, scope, me, T)
    wx = openpyxl.load_workbook(io.BytesIO(dx))
    kx = [r for r in wx['Kunder'].iter_rows(min_row=2, values_only=True)]
    ex = [r for r in wx['Enheder'].iter_rows(min_row=2, values_only=True)]
    ox = {r[0]: r[1] for r in wx['Om udtrækket'].iter_rows(values_only=True) if r[0]}
    marks = [r[col['Markering']] or '' for r in ex]
    check(len(kx) == n_k and K('NET-U') not in {r[2] for r in kx}, f'{scope}: Kunder = {n_k} (kunden med samlet fald er udeladt) ({[r[2] for r in kx]})')
    check(len(ex) == n_e and all(ps.MARK_UDEN in m for m in marks), f'{scope}: alle {n_e} berørte linjer uden debitor står i Enheder med "Berørt – uden debitor" ({len(ex)})')
    check(sum(1 for r in ex if r[col['Kundenavn']] == K('NET-U')) == 2, f'{scope}: linjerne hos kunden med samlet fald kommer alligevel med (krav 5)')
    check(ox['  heraf uden debitor'] == n_e == cx['uden_debitor'] and ox['Berørte linjer (fanen Enheder)'] == n_e == cx['linjer'],
          f'{scope}: Om udtrækket og eksportloggen har samme antal uden debitor ({ox["  heraf uden debitor"]}, {cx})')
    check(all(r[col['Cisco-konto-ID']] for r in ex) and all(r[col['Debitor / debitornr.']] in (None, '') for r in ex), f'{scope}: Cisco-konto-ID står; debitor er tom')

print('7  Siden')
html = open('index.html', encoding='utf-8').read()
check('data-pr-all' in html and "id=\"prExport\"" in html and 'Kun mine kunder' in html and 'Indlæs Ciscos prisliste først' in html, 'Se alle-knappen og eksportknappen med valget findes')
check('Det interne Excel-udtræk' in html and 'Priserne vises ingen steder' not in html, 'Hjælpeteksten ved prisfilen siger, at det interne udtræk viser beløb')

print()
print('ALT OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
