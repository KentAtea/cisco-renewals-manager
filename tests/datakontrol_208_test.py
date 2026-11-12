"""#208 (v1.46.0): Datakontrol – kontrol 1, 2, 3, 4 og 6 og CCW-R-forhåndsvisningens advarsler (kontrol 1 og 6).

Uden server, isoleret testdatabase, kun opdigtede data. Facit er skrevet i hånden herunder – det beregnes ikke med de funktioner,
der testes. Scenarierne genbruger #184: CCWR-06 (ren dublet), LIC-11 (RMA: samme instans, nyt serienummer), LIC-09 (fornyet licens:
gammelt og nyt instansnummer på samme PAK), #207 (samme serienummer på to instanser), CCWR-03 (ikke i seneste eksport), CCWR-04b
(lille fil behandlet som komplet) og #204 (ACTIVE + SIGNED for næste periode er ÉN linje – ingen dublet).

Import A (Services, komplet) – kunder ALFA (2081), BETA (2082), GAMMA (2083), EPSILON (2084):
  S1   ALFA  instans 2081001  ACTIVE + SIGNED næste periode (samme kontrakt)      -> #204: én linje, IKKE kontrol 1
  S2   ALFA  instans 2081002  serie FOCS2 og FOCS2R (RMA, LIC-11)                  -> kontrol 1 (2 linjer)
  S3   ALFA  instans 2081003  to helt ens rækker (CCWR-06)                          -> kontrol 1 (2 linjer)
  S4/5 ALFA  serie FOCS45 på instans 2081004 og 2081005 (#207)                      -> kontrol 2 (2 linjer)
  S6/7 ALFA  serie FOCS67 på instans 2081006 og 2081007                             -> kontrol 2 (2 linjer); PMC-række uden instans -> kontrol 3
  M1   ALFA  minor-linje to gange (instans 2081091)                                 -> ikke med (minor tæller ikke selv)
  B1/2 BETA  to almindelige linjer
  G1   GAMMA én linje ·  E1 EPSILON én linje
Licenser (komplet): K1 PAK1 instans 2085001 ACTIVE + K1N PAK1 ny instans 2085011 SIGNED (LIC-09) -> kontrol 2 Licenser (2 linjer)
Subscriptions: instans 2086001 to gange -> kontrol 1 Cisco Subscriptions (2 linjer)
PMC-arket: P4 instans 2081004 serie FOCS45 · P67 uden instans, serie FOCS67 · P9 instans 2089999 (ikke hos Cisco) -> Kun i PMC 1

Facit efter A:   k1 = Service 4 (2 instanser) + Subscriptions 2 (1) · k2 = Service 4 (2 serienumre) + Licenser 2 (1)
                 k3 = 1 PMC-række (2 Cisco-linjer) · k4 = 0 ikke i seneste eksport + 1 Kun i PMC · k6 = 0
Import B (Services, ALFA + GAMMA + EPSILON, 3 af 4 kunder -> komplet; BETA mangler, CCWR-04b):
  forhåndsvisning (Services): k1 Service 4 linjer · k6 Service 2 linjer, 1 af 4 kunder mangler
  efter B: k1 Service 4 · k4 Service 2 · k6 Service 2 linjer (1 kunde)
Import C (Services, kun GAMMA med G1 to gange – 1 af 3 kendte kunder -> partiel):
  forhåndsvisning: k1 Service 6 linjer (de 4 gemte bliver stående + GAMMA 2) · ingen kontrol 6 (partiel)
  efter C: k1 Service 6 · k4 Service 2 (uændret) · k6 Service 2 (B er stadig den seneste komplette import)
Regressionstests fra review AFL-212-2 (hver i sin egen tomme database):
  R1 (fund 1) ACTIVE (instans 2087001, serie FOCSA) + SIGNED næste periode (samme kontrakt og instans, serie FOCSB) + instans 2087002
     med serie FOCSB -> parret på hele grundlaget: SIGNED er ingen linje, så FOCSB har kun én instans -> kontrol 2 = 0 (side og
     forhåndsvisning)
  R2 (fund 2) 4 kendte kunder. Fil a: ALFA almindelig + BETA kun minor uden Service SKU -> 1 af 4 kunder -> partiel: ingen advarsel,
     kontrol 6 = 0. Fil b: ALFA + BETA almindelige + GAMMA kun minor uden SKU -> 2 af 4 -> komplet: GAMMA og EPSILON mangler
     (2 linjer) = kontrol 6 efter importen
  R3 (fund 3) komplet A/B/G/E -> partiel kun ALFA -> komplet ALFA+BETA: GAMMA og EPSILON (sidst set i første import) bliver
     markeret -> forhåndsvisning 2 linjer / 2 kunder = kontrol 6 efter importen = den afgrænsede liste
Regressionstests fra review AFL-212-4:
  RA (fund A) komplet A/B/G/E -> komplet A/B/G (EPSILON mangler) -> tre partielle importer (kun ALFA, kun BETA, kun GAMMA):
     ingen advarsler ved de partielle, kontrol 6 = 1 = listen (EPSILON) efter hver, den seneste komplette import er stadig import 2
  RB (fund B) 4 kendte kunder, hvor GAMMA og EPSILON kun har gemte minor-linjer uden Service SKU. Fil med kun ALFA:
     ubeskyttede nul-linjer slettes af importen -> 1 af 2 -> komplet -> advarsel om BETA (2 linjer) = kontrol 6 = listen;
     med brugerdata på GAMMAs nul-linje bliver den stående -> 1 af 3 -> partiel -> ingen advarsel, intet markeret
Kør fra repo-roden: python tests/datakontrol_208_test.py
"""
import os, sys, io, sqlite3, datetime, hashlib
from pathlib import Path
sys.path.insert(0, os.path.abspath('tests'))
import fixed_today
T = fixed_today.install('2026-11-16')
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, datakontrol

os.makedirs('tdb', exist_ok=True)
DB = os.path.abspath('tdb/datakontrol_208.db')
fails = []


def check(ok, msg):
    print(('  OK   ' if ok else '  FEJL ') + msg, flush=True)
    if not ok:
        fails.append(msg)


D = datetime.timedelta
F = lambda d: d.strftime('%d-%b-%Y')
END = T + D(60)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
CUST = {'2081': 'TESTKUNDE ALFA A/S', '2082': 'TESTKUNDE BETA A/S', '2083': 'TESTKUNDE GAMMA A/S', '2084': 'TESTKUNDE EPSILON A/S'}


def svc(inst, serial, cust='2081', **kw):
    d = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9208' + inst[-3:], 'Status': 'ACTIVE',
         'End Date': F(END), 'Start Date': F(END - D(364)), 'PAK/Serial Number': serial, 'Instance Number': inst,
         'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': cust, 'End Customer Name': CUST[cust],
         'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
    d.update(kw)
    return d


def lic(inst, pak, **kw):
    d = {'Product /Offer Name': 'L-DNA-ADV', 'Subscription ID/Contract Number': '9208500', 'Status': 'ACTIVE', 'End Date': F(END),
         'Start Date': F(END - D(364)), 'PAK/Serial Number': pak, 'Instance Number': inst, 'Service Level/Offer Type': 'DNA',
         'End Customer ID': '2081', 'End Customer Name': CUST['2081'], 'Item Type': 'Software', 'Major/Minor': 'Major', 'Quantity': '1'}
    d.update(kw)
    return d


def sub(inst, **kw):
    d = {'Product /Offer Name': 'E2-WEBEX', 'Subscription ID/Contract Number': 'Sub208001', 'Status': 'ACTIVE', 'End Date': F(END),
         'Start Date': F(END - D(364)), 'Instance Number': inst, 'End Customer ID': '2081', 'End Customer Name': CUST['2081'],
         'Major/Minor': 'Major', 'Quantity': '1'}
    d.update(kw)
    return d


def xlsx(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, r in enumerate(rows):
        ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
    wb.close()
    return b.getvalue()


def preview(rows, name):
    p = ccwr_lines.preview(DB, xlsx(rows), name)
    p['datakontrol'] = datakontrol.preview(DB, p['token'])
    return p


def confirm(p, cat):
    ccwr_lines.confirm(DB, p['token'], p['filename'], '', cat)
    renewal.rebuild(DB)


ALFA = [svc('2081001', 'FOCS1'), svc('2081001', 'FOCS1', Status='SIGNED', **{'Start Date': F(END + D(1)), 'End Date': F(END + D(365))}),
        svc('2081002', 'FOCS2'), svc('2081002', 'FOCS2R'), svc('2081003', 'FOCS3'), svc('2081003', 'FOCS3'),
        svc('2081004', 'FOCS45'), svc('2081005', 'FOCS45'), svc('2081006', 'FOCS67'), svc('2081007', 'FOCS67'),
        svc('2081091', 'FOCSM', **{'Major/Minor': 'Minor', 'Item Type': 'CARD'}), svc('2081091', 'FOCSM', **{'Major/Minor': 'Minor', 'Item Type': 'CARD'})]
BETA = [svc('2082001', 'FOCB1', '2082'), svc('2082002', 'FOCB2', '2082')]
GAMMA = [svc('2083001', 'FOCG1', '2083')]
EPS = [svc('2084001', 'FOCE1', '2084')]
FULL = {'all': True}


def report(allow=None):
    return {c['id']: c for c in datakontrol.report(DB, allow or {'renewal': True, 'subs': True}, refresh=True)['checks']}


def links(chk):
    return {x['view'] + (':' + x['part'] if x.get('part') else ''): x['count'] for x in chk['links']}


def listed(check, cat, stale=''):
    """Antal i den afgrænsede Cisco-visning (samme afgrænsning, som serveren sætter ved et klik)."""
    kind, r, order = datakontrol.restriction(DB, check, cat, {'renewal': True, 'subs': True})
    return ccwr_lines.search(DB, {'category': cat, 'stale': stale, '_dk': r, '_dk_order': order})


def state():
    """Fagligt indhold (alt undtagen staging og overblikkets afledte cachetabeller), så "intet ændres" kan kontrolleres."""
    # ccwr_stage_void: mellemlagerets markering af annullerede forhåndsvisninger (#292, review AFL-306-2)
    skip = ('ccwr_stage', 'ccwr_stage_void', 'renewal_rows', 'renewal_meta', 'renewal_dirty', 'home_snapshots', 'sqlite_sequence')
    h = hashlib.sha256()
    with sqlite3.connect(DB) as c:
        for (t,) in c.execute("SELECT name FROM sqlite_master WHERE type='table' ORDER BY name"):
            if t in skip or t.startswith('renewal_rows'):
                continue
            for row in c.execute(f'SELECT * FROM "{t}" ORDER BY 1'):
                h.update(repr((t, row)).encode())
    return h.hexdigest()


for s in ('', '-wal', '-shm', '-journal'):
    if os.path.exists(DB + s):
        os.remove(DB + s)
app.DB = Path(DB)
app.init()

print('Tom database')
r0 = datakontrol.report(DB, {'renewal': True, 'subs': True}, refresh=True)
check(not r0['has_data'] and all(c['count'] == 0 for c in r0['checks']), 'uden data: ingen fund, has_data=False')

print('Import A')
confirm(preview(ALFA + BETA + GAMMA + EPS, 'A_services.xlsx'), 'service')
confirm(preview([lic('2085001', 'PAK1'), lic('2085011', 'PAK1', Status='SIGNED')], 'A_term_software.xlsx'), 'license')
confirm(preview([sub('2086001'), sub('2086001', **{'Product /Offer Name': 'E2-WEBEX-ADDON'})], 'A_subscriptions.xlsx'), 'subscription')
pmc.save_import(DB, 'pmc.xlsx', [
    {'row_number': 1, 'customer': CUST['2081'], 'product': 'C9300-48P', 'serial': 'FOCS45', 'instance': '2081004', 'service': 'SNT',
     'expiry': END.strftime('%d-%m-%Y'), 'owner': 'Bo', 'customer_status': 'Afventer kunden', 'comment': '', 'opportunity': '100', 'selection': 'Tilvalgt', 'offer': ''},
    {'row_number': 2, 'customer': CUST['2081'], 'product': 'C9300-48P', 'serial': 'FOCS67', 'instance': '', 'service': 'SNT',
     'expiry': END.strftime('%d-%m-%Y'), 'owner': 'Bo', 'customer_status': '', 'comment': '', 'opportunity': '100', 'selection': 'Tilvalgt', 'offer': ''},
    {'row_number': 3, 'customer': CUST['2082'], 'product': 'C9300-48P', 'serial': 'FOCX9', 'instance': '2089999', 'service': 'SNT',
     'expiry': END.strftime('%d-%m-%Y'), 'owner': 'Bo', 'customer_status': '', 'comment': '', 'opportunity': '100', 'selection': 'Tilvalgt', 'offer': ''}], {}, {})
renewal.rebuild(DB, force=True)

R = report()
check(sorted(R) == [1, 2, 3, 4, 6], 'alle fem kontroller i fast rækkefølge (1, 2, 3, 4, 6), ingen kontrol 5')
check(R[1]['count'] == 6 and R[1]['groups'] == 3 and links(R[1]) == {'service': 4, 'subscription': 2},
      'kontrol 1: Service 4 linjer (RMA + ren dublet), Subscriptions 2 – 3 instanser i alt: %r' % ((R[1]['count'], R[1]['groups'], links(R[1])),))
s1 = listed(1, 'service')
insts = [x['instance'] for x in s1['rows']]
check(s1['total'] == 4 and sorted(insts) == ['2081002', '2081002', '2081003', '2081003'],
      'kontrol 1 → Cisco Service viser præcis de 4 linjer (#204-parret S1 og minor-linjerne er ikke med): %r' % insts)
check(insts == sorted(insts), 'linjer med samme instans står efter hinanden')
check(listed(1, 'subscription')['total'] == 2, 'kontrol 1 → Cisco Subscriptions viser 2 linjer')
check(R[2]['count'] == 6 and R[2]['groups'] == 3 and links(R[2]) == {'service': 4, 'license': 2},
      'kontrol 2: Service 4 (FOCS45, FOCS67) og Licenser 2 (fornyet licens LIC-09): %r' % ((R[2]['count'], R[2]['groups'], links(R[2])),))
s2 = listed(2, 'service')
check(s2['total'] == 4 and [x['serial'] for x in s2['rows']] == ['FOCS45', 'FOCS45', 'FOCS67', 'FOCS67'],
      'kontrol 2 → Cisco Service: 4 linjer, samme serienummer efter hinanden')
check(listed(2, 'license')['total'] == 2, 'kontrol 2 → Cisco Licenser: 2 linjer (ACTIVE og SIGNED med hver sit instansnummer)')
check(R[3]['count'] == 1 and R[3]['groups'] == 2 and links(R[3]) == {'pmc': 1},
      'kontrol 3: én PMC-række (uden instans, serie FOCS67) koblet til 2 Cisco-linjer; P4 er kun koblet til sin egen instans (#207)')
kind, ids, _ = datakontrol.restriction(DB, 3, 'pmc', {'renewal': True})
pm = pmc.search(DB, {'_dk': ids})
check(pm['total'] == 1 and pm['rows'][0]['serial'] == 'FOCS67', 'kontrol 3 → PMC-arket viser præcis den række')
check(R[4]['count'] == 1 and R[4]['stale'] == 0 and R[4]['pmc_only'] == 1 and links(R[4]) == {'renewal:pmc_only': 1},
      'kontrol 4: 0 ikke i seneste eksport, 1 Kun i PMC (P9): %r' % links(R[4]))
only = renewal.search(DB, {'view': 'pmc_only'})
check(only['total'] == 1, 'kontrol 4 → Fornyelsesoverblik, kategori Kun i PMC (med fravalgte vist) viser 1 linje')
check(R[6]['count'] == 0 and R[6]['links'] == [] and {x['view'] for x in R[6]['latest']} == {'service', 'license', 'subscription'},
      'kontrol 6: 0 – første import af hver visning, seneste import nævnes')

print('Adgang')
Rs = report({'renewal': False, 'subs': True})
check(sorted(Rs) == [1, 6] and links(Rs[1]) == {'subscription': 2} and Rs[1]['count'] == 2,
      'kun Subscriptions: kun kontrol 1 og 6 med Cisco Subscriptions – ingen tal fra Fornyelsesoverblikket')
Rr = report({'renewal': True, 'subs': False})
check(sorted(Rr) == [1, 2, 3, 4, 6] and links(Rr[1]) == {'service': 4} and Rr[1]['count'] == 4, 'kun Fornyelsesoverblik: kontrol 1 uden Cisco Subscriptions')
check(report({'renewal': False, 'subs': False}) == {}, 'uden adgang: ingen kontroller')
for args, why in (((1, 'subscription', {'renewal': True, 'subs': False}), 'Cisco Subscriptions uden Subscriptions-adgang'),
                  ((3, 'pmc', {'subs': True}), 'PMC-arket uden Fornyelsesoverblik'), ((5, 'service', FULL | {'renewal': True}), 'kontrol 5'),
                  (('x', 'service', {'renewal': True}), 'ukendt kontrol')):
    try:
        datakontrol.restriction(DB, *args)
        check(False, 'afgrænsning afvist: ' + why)
    except ValueError:
        check(True, 'afgrænsning afvist: ' + why)

print('Intet ændres')
before = state()
report(); datakontrol.restriction(DB, 1, 'service', {'renewal': True}); listed(2, 'service'); listed(6, 'service', '1')
check(state() == before, 'siden, Opdatér og afgrænsningerne skriver intet i databasen')

print('Import B (CCWR-04b: BETA mangler i en fil, der behandles som komplet)')
pB = preview(ALFA + GAMMA + EPS, 'B_services.xlsx')
dk = pB['datakontrol']['service']
check(not pB['partial'].get('service'), 'filen (3 af 4 kunder) behandles som komplet')
check([x['lines'] for x in dk['k1']] == [4] and dk['k1'][0]['instances'] == 2, 'forhåndsvisning kontrol 1: 4 linjer, 2 instanser')
check(len(dk['k6']) == 1 and dk['k6'][0]['lines'] == 2 and dk['k6'][0]['missing'] == 1 and dk['k6'][0]['known'] == 4
      and [c['name'] for c in dk['k6'][0]['customers']] == [CUST['2082']],
      'forhåndsvisning kontrol 6: 1 af 4 kendte kunder mangler (BETA) – 2 linjer: %r' % (dk['k6'],))
check(pB['datakontrol']['auto']['k6'] == dk['k6'], 'automatisk Line Category giver samme advarsel (filen er kun Service)')
lic_choice = pB['datakontrol']['license']
check(lic_choice['k6'] == [] and [x['lines'] for x in lic_choice['k1']] == [4],
      'valget Licenser: ingen kontrol 6 (licensernes eneste kunde ALFA er med), samme 4 dubletlinjer som Licenser')
before = state()
ccwr_lines.cancel(DB, pB['token'])
check(state() == before, 'forhåndsvisning og annullering ændrer intet')
pB = preview(ALFA + GAMMA + EPS, 'B_services.xlsx')
confirm(pB, 'service')
R = report()
check(R[1]['count'] == 6 and links(R[1])['service'] == 4, 'efter B: kontrol 1 Service = 4 = forhåndsvisningen')
check(R[4]['stale'] == 2 and links(R[4]).get('service:stale') == 2, 'efter B: kontrol 4 – 2 Service-linjer ikke i seneste eksport (CCWR-03)')
s4 = ccwr_lines.search(DB, {'category': 'service', 'stale': '1'})
check(s4['total'] == 2, 'kontrol 4 → Cisco Service, "Ikke i seneste eksport" viser 2 linjer')
check(R[6]['count'] == 2 and R[6]['groups'] == 1 and links(R[6]) == {'service': 2}, 'efter B: kontrol 6 – 2 linjer fra 1 kunde = forhåndsvisningen')
s6 = listed(6, 'service', '1')
check(s6['total'] == 2 and {x['end_customer_name'] for x in s6['rows']} == {CUST['2082']}, 'kontrol 6 → Cisco Service viser BETAs 2 linjer')

print('Import C (partiel fil med en ny dublet)')
pC = preview([svc('2083001', 'FOCG1', '2083'), svc('2083001', 'FOCG1', '2083')], 'C_services.xlsx')
dk = pC['datakontrol']['service']
check(pC['partial'].get('service') == 1, 'filen (1 af 3 kendte kunder) behandles som partiel')
check([x['lines'] for x in dk['k1']] == [6] and dk['k1'][0]['instances'] == 3,
      'forhåndsvisning kontrol 1: 6 linjer (4 gemte + GAMMA 2), 3 instanser: %r' % ([x['lines'] for x in dk['k1']],))
check(sum(1 for x in dk['k1'][0]['rows'] if x['stored']) == 4, 'de gemte linjer, der bliver stående, er markeret som gemte')
check(dk['k6'] == [], 'forhåndsvisning: ingen kontrol 6 ved en partiel fil')
confirm(pC, 'service')
R = report()
check(links(R[1])['service'] == 6, 'efter C: kontrol 1 Service = 6 = forhåndsvisningen')
check(R[4]['stale'] == 2, 'efter C: kontrol 4 uændret (partiel fil markerer intet)')
check(R[6]['count'] == 2 and links(R[6]) == {'service': 2},
      'efter C: kontrol 6 viser fortsat BETAs 2 linjer fra den seneste KOMPLETTE import (B) – en partiel import nulstiller ikke fundet')

def fresh():
    for x in ('', '-wal', '-shm', '-journal'):
        if os.path.exists(DB + x):
            os.remove(DB + x)
    app.init()


def k6_preview(p, choice='service'):
    return [(x['lines'], x['missing'], x['known']) for x in p['datakontrol'][choice]['k6']]


NULLMIN = lambda inst, cust: svc(inst, 'MIN' + inst, cust, **{'Major/Minor': 'Minor', 'Service SKU': '', 'Item Type': 'CABLE'})
print('R1 (review fund 1): parring på hele grundlaget')
fresh()
R1 = [svc('2087001', 'FOCSA'), svc('2087001', 'FOCSB', Status='SIGNED', **{'Start Date': F(END + D(1)), 'End Date': F(END + D(365))}),
      svc('2087002', 'FOCSB')]
p1 = preview(R1, 'R1.xlsx')
check(p1['datakontrol']['service']['k1'] == [], 'forhåndsvisning: ingen kontrol 1 (ACTIVE + SIGNED er én linje)')
confirm(p1, 'service')
R = report()
check(R[2]['count'] == 0 and R[1]['count'] == 0, 'kontrol 2 = 0: SIGNED-rækken (serie FOCSB) er ingen linje, så FOCSB har kun én instans')
src, sp = datakontrol._lines_src('service')
with sqlite3.connect(DB) as c:
    ccwr_lines._register(c)
    k2_stage, _ = datakontrol._check12(c, src, sp, 'service', 2)
check(k2_stage == [], 'den fælles beregning giver også 0 direkte')

print('R2 (review fund 2): forhåndsvisningen bruger de rækker, importen beholder (#200)')
fresh()
confirm(preview(ALFA + BETA + GAMMA + EPS, 'R2_A.xlsx'), 'service')
pa = preview([svc('2081002', 'FOCS2'), NULLMIN('2082091', '2082')], 'R2_a.xlsx')
check(k6_preview(pa) == [], 'fil a (1 af 4 kunder, BETA kun minor uden SKU): ingen kontrol 6-advarsel – filen er partiel efter frasortering')
before6 = report()[6]['count']
confirm(pa, 'service')
check(report()[6]['count'] == before6 == 0, 'fil a: kontrol 6 = 0 efter importen (intet markeret)')
with sqlite3.connect(DB) as c:
    stale = c.execute("SELECT COUNT(*) FROM ccwr_lines WHERE category='service' AND in_latest=0").fetchone()[0]
check(stale == 0, f'fil a: importen behandlede filen som partiel – ingen linjer markeret "Ikke i seneste eksport" ({stale})')
fresh()
confirm(preview(ALFA + BETA + GAMMA + EPS, 'R2_A.xlsx'), 'service')
pb = preview(ALFA + BETA + [NULLMIN('2083091', '2083')], 'R2_b.xlsx')
check(k6_preview(pb) == [(2, 2, 4)], f'fil b (2 af 4 kunder efter frasortering): advarsel 2 linjer, 2 af 4 kunder (GAMMA, EPSILON) {k6_preview(pb)}')
k1b = [x['lines'] for x in pb['datakontrol']['service']['k1']]
confirm(pb, 'service')
R = report()
check(R[6]['count'] == 2 and R[6]['groups'] == 2, f'fil b: kontrol 6 efter importen = forhåndsvisningen ({R[6]["count"]})')
check(k1b == [links(R[1]).get('service', 0)] and k1b == [4], 'fil b: kontrol 1 i forhåndsvisningen = siden efter importen')

print('R3 (review fund 3): komplet -> partiel -> komplet')
fresh()
confirm(preview(ALFA + BETA + GAMMA + EPS, 'R3_1.xlsx'), 'service')
p2 = preview([svc('2081002', 'FOCS2')], 'R3_2.xlsx')
check(p2['partial'].get('service') == 1 and k6_preview(p2) == [], 'import 2 (kun ALFA) er partiel – ingen advarsel')
confirm(p2, 'service')
p3 = preview(ALFA + BETA, 'R3_3.xlsx')
check(not p3['partial'].get('service') and k6_preview(p3) == [(2, 2, 4)],
      f'import 3 (ALFA + BETA, 2 af 4) er komplet: advarsel om GAMMA og EPSILON – 2 linjer, 2 af 4 kunder {k6_preview(p3)}')
confirm(p3, 'service')
R = report()
check(R[6]['count'] == 2 and R[6]['groups'] == 2 and links(R[6]) == {'service': 2}, 'kontrol 6 efter import 3 = advarslen (2 linjer, 2 kunder)')
s6 = listed(6, 'service', '1')
check(s6['total'] == 2 and {x['end_customer_name'] for x in s6['rows']} == {CUST['2083'], CUST['2084']},
      'kontrol 6 → Cisco Service viser GAMMAs og EPSILONs linjer')
check(R[4]['stale'] == 2, 'kontrol 4 viser de samme 2 linjer som "Ikke i seneste eksport"')

print('RA (review AFL-212-4 fund A): flere partielle importer flytter ikke den seneste komplette import')
fresh()
confirm(preview(ALFA + BETA + GAMMA + EPS, 'RA_1.xlsx'), 'service')
pA2 = preview(ALFA + BETA + GAMMA, 'RA_2.xlsx')
check(k6_preview(pA2) == [(1, 1, 4)], f'import 2 (3 af 4, komplet): advarsel om EPSILON – 1 linje {k6_preview(pA2)}')
confirm(pA2, 'service')
check(report()[6]['count'] == 1, 'efter import 2: kontrol 6 = 1 (EPSILON)')
for n, part in ((3, [svc('2081002', 'FOCS2')]), (4, BETA[:1]), (5, GAMMA)):
    pp = preview(part, f'RA_{n}.xlsx')
    check(pp['partial'].get('service') == 1 and k6_preview(pp) == [], f'import {n} (én kunde) er partiel – ingen advarsel')
    confirm(pp, 'service')
    R = report()
    s6 = listed(6, 'service', '1')
    check(R[6]['count'] == 1 and s6['total'] == 1 and s6['rows'][0]['end_customer_name'] == CUST['2084'],
          f'efter import {n}: kontrol 6 = 1 = listen (EPSILON) – fundet bevares ({R[6]["count"]})')
with sqlite3.connect(DB) as c:
    check(datakontrol._last_full(c, 'service') == 2, 'den seneste komplette import er stadig import 2')

print('RB (review AFL-212-4 fund B): gemte nul-linjer, som importen sletter, tæller ikke som kendte kunder')
def rb_setup(protect):
    fresh()
    # 4 kendte kunder: ALFA og BETA med hovedlinjer; GAMMA og EPSILON har hver kun en gemt nul-linje (partiel import lægger dem til)
    confirm(preview(ALFA + BETA + [svc(inst, 'MIN' + inst, cust, **{'Major/Minor': 'Minor', 'Item Type': 'CABLE', 'Service SKU': 'CON-OLD'})
                                    for inst, cust in (('2083091', '2083'), ('2084091', '2084'))], 'RB_1.xlsx'), 'service')
    with sqlite3.connect(DB) as c:
        c.execute("UPDATE ccwr_lines SET service_sku='' WHERE instance IN ('2083091','2084091')")
        known = c.execute("SELECT COUNT(DISTINCT end_customer_id) FROM ccwr_lines WHERE category='service' AND in_latest=1").fetchone()[0]
        if protect:   # brugerdata på GAMMAs nul-linje -> den slettes ikke (#200)
            c.execute("INSERT INTO renewal_edits(ident,customer_status,comment,changed) VALUES('I:2083091','','Ring til kunden','x')")
    return known
check(rb_setup(False) == 4, 'udgangspunkt: 4 kendte kunder (GAMMA og EPSILON kun med gemte nul-linjer)')
pB1 = preview([svc('2081002', 'FOCS2')], 'RB_2.xlsx')
check(k6_preview(pB1) == [(2, 1, 2)],
      f'ubeskyttede nul-linjer slettes: 1 af 2 kendte kunder -> komplet -> advarsel om BETA, 2 linjer {k6_preview(pB1)}')
confirm(pB1, 'service')
R = report()
check(R[6]['count'] == 2 and listed(6, 'service', '1')['total'] == 2, f'efter importen: kontrol 6 = 2 = advarslen = listen ({R[6]["count"]})')
check(rb_setup(True) == 4, 'udgangspunkt igen, nu med brugerdata på GAMMAs nul-linje')
pB2 = preview([svc('2081002', 'FOCS2')], 'RB_2.xlsx')
check(k6_preview(pB2) == [], f'beskyttet nul-linje bliver stående: 1 af 3 kendte kunder -> partiel -> ingen advarsel {k6_preview(pB2)}')
confirm(pB2, 'service')
with sqlite3.connect(DB) as c:
    stale = c.execute("SELECT COUNT(*) FROM ccwr_lines WHERE category='service' AND in_latest=0").fetchone()[0]
check(report()[6]['count'] == 0 and stale == 0, f'efter importen: partiel – intet markeret, kontrol 6 = 0 ({stale})')

print()
print(('FEJL: %d' % len(fails)) if fails else 'Alle datakontrol-tests (#208) bestået')
sys.exit(1 if fails else 0)
