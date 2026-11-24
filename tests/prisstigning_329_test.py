"""#329 (v1.62.2): Ciscos varslede prisstigning – prislisten og kortet "Cisco-prisstigning" på Min uge (uden server, isoleret
testdatabase, kun opdigtede data). Facit er skrevet i hånden herunder – det regnes ikke med de funktioner, der testes.

Prisfilen bygges af testen i samme form som Ciscos (B0): fanen Products (ignoreres) og fanen Services med tekst i række 1,
overskrifterne i række 2 med mellemrum (" EMEA Current GPL", " EMEA Future GPL ") og en ekstra kolonne "Prisstigning i %".

Opdigtede priser (nuværende -> ny):
  CON-SNT-A 100 -> 125 (25 %) · CON-SNT-B 1000 -> 1100 (10 %) · SP-X 100 -> 150 (50 %) · SD-Y 200 -> 230 (15 %)
  WTY-Z 10 -> 12 (20 %) · CON-DOWN 100 -> 90 (fald) · CON-SAME 50 -> 50 · " con-snt-c " = CON-SNT-C 40 -> 44
  CON-DUP to gange med samme pris (én) · CON-CONF to gange med forskellig pris (modstridende)
  Ugyldige: tom SKU, pris "abc", nuværende pris 0

Annas kunder (ikrafttrædelse = i dag + 10 dage):
  ALFA   CON-SNT-B ×1 (+100 af 1000) + minor-linje CON-SNT-A ×1 (+25 af 100)  slut +100 -> +125 af 1100 = 11,4 %, 1 enhed
  BETA   CON-SNT-A ×2 (+50 af 200)                                              slut +90  -> 25,0 %, 2 enheder (issuets eksempel)
  GAMMA  SP-X ×1 (+50 af 100)                                                   slut +120 -> 50,0 %, 1 enhed
  DELTA  WTY-Z ×10 (+20 af 100)                                                 slut +150 -> 20,0 %, 10 enheder
  EPS    SD-Y ×1 (+30 af 200)                                                   slut +2   -> 15,0 %, 1 enhed, før prisændringen
  ZETA   CON-SNT-A ×1 (+25) + CON-DOWN ×1 (−10)                                 slut +60  -> +15 af 200 = 7,5 %, 2 enheder
  ETA    CON-DOWN ×1 (kun fald)  -> ikke med · THETA CON-SAME ×1 (uændret) -> ikke med
  Sortering 1 (størst samlet):  ALFA, GAMMA (50 %), BETA (25 %), EPS, DELTA        (ZETA udelades)
  Sortering 2 (flest enheder):  DELTA, BETA (25 %), ZETA (7,5 %), GAMMA (50 %), EPS (15 %)   (ALFA udelades)
  Sortering 3 (højeste %):      GAMMA, BETA, DELTA, EPS, ALFA                      (ZETA udelades)
  Sortering 4 (udløber først):  EPS, ZETA, BETA, ALFA, GAMMA                       (DELTA udelades)

Carls linjer (kunde TESTKUNDE STATUS A/S, alle CON-SNT-A ×1): Ikke behandlet (med), I gang "Afventer kunden" (med), Booket (ikke),
Booket (Cisco) via SIGNED-række (ikke), "Kunden har fravalgt" (ikke), "Ingen svar fra kunden" (ikke), Under EA (ikke), Fornyes via
subscription (ikke), takeover (ikke), slut i går (ikke), slut i dag (med), slut i dag + 6 måneder (med), dagen efter (ikke),
samme enhed og periode på to kontrakter (én gang), ukendt SKU / modstridende SKU / ingen SKU / antal 0 (ikke vurderet).
Kør fra repo-roden: python tests/prisstigning_329_test.py
"""
import os, sys, io, json, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, users, activity, home, recon, prisstigning as ps

os.makedirs('tdb', exist_ok=True)
DB = os.path.abspath('tdb/prisstigning_329.db')
fails = []


def check(ok, msg):
    print(('  OK   ' if ok else '  FEJL ') + msg, flush=True)
    if not ok:
        fails.append(msg)


def pricefile(rows, sheet='Services', head=(' Service SKU', ' EMEA Current GPL', ' EMEA Future GPL ', 'Prisstigning i %'), products=True):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True})
    if products:
        p = wb.add_worksheet('Products'); p.write_row(0, 0, ['Product SKU', 'EMEA Current GPL', 'EMEA Future GPL']); p.write_row(1, 0, ['C9300-48P', 1, 2])
    ws = wb.add_worksheet(sheet)
    ws.write_row(0, 0, ['Published 01-Nov-2026 – blank cells mean change is not applicable'])
    ws.write_row(1, 0, list(head))
    for i, r in enumerate(rows):
        ws.write_row(2 + i, 0, list(r))
    wb.close()
    return b.getvalue()


PRICES = [('CON-SNT-A', 100, 125, 25), ('CON-SNT-B', 1000, 1100, 10), ('SP-X', 100, 150, 50), ('SD-Y', 200, 230, 15), ('WTY-Z', 10, 12, 20),
          ('CON-DOWN', 100, 90, -10), ('CON-SAME', 50, 50, 0), (' con-snt-c ', 40, 44, 10), ('CON-DUP', 7, 8, 14), ('CON-DUP', 7, 8, 14),
          ('CON-CONF', 10, 11, 10), ('CON-CONF', 10, 12, 20), ('', 5, 6, 20), ('CON-BAD', 'abc', 6, ''), ('CON-ZERO', 0, 6, '')]
FILE = pricefile(PRICES)

print('1  Prisfilen: genkendelse, forhåndsvisning og afvisninger')
p = ps.parse(FILE)
check(p['items'] == {'CON-SNT-A': (100, 125), 'CON-SNT-B': (1000, 1100), 'SP-X': (100, 150), 'SD-Y': (200, 230), 'WTY-Z': (10, 12),
                     'CON-DOWN': (100, 90), 'CON-SAME': (50, 50), 'CON-SNT-C': (40, 44), 'CON-DUP': (7, 8)},
      'Fanen Services med overskrifter i række 2 (mellemrum ignoreres), Products ignoreres, SKU med små bogstaver/mellemrum')
check(p['conflicts'] == {'CON-CONF'}, 'Modstridende dublet = ikke vurderet; ens dublet = én')
check(p['invalid'] == {'sku': 1, 'price': 1, 'zero': 1}, f'Ugyldige rækker pr. årsag ({p["invalid"]})')
cn = ps._counts(p)
check((cn['skus'], cn['up'], cn['down'], cn['same'], cn['invalid'], cn['conflicts'], cn['rows']) == (9, 7, 1, 1, 3, 1, 15), f'Antal ({cn})')


def refused(blob, part):
    try:
        ps.parse(blob)
    except ValueError as e:
        return part in str(e)
    return False


check(refused(pricefile(PRICES, sheet='Prices'), 'ingen fane, der hedder Services'), 'Afvist: ingen fane Services')
check(refused(pricefile(PRICES, head=('Service SKU', 'EMEA Current GPL', 'Pris')), 'mangler EMEA Future GPL'), 'Afvist: manglende kolonne nævnt ved navn')
check(refused(pricefile(PRICES, head=('SKU', 'EMEA Current GPL', 'EMEA Future GPL')), 'Service SKU'), 'Afvist: ingen Service SKU-kolonne')
check(refused(pricefile([('', 1, 2), ('CON-X', 'x', 2)]), 'ingen gyldige rækker'), 'Afvist: ingen gyldige rækker')
check(refused(b'ikke en excel-fil', 'Excel'), 'Afvist: ikke en Excel-fil')
check(ps.parse_date('05-12-2026') == '2026-12-05' and ps.parse_date('5.12.2026') == '2026-12-05', 'Ikrafttrædelsesdato dd-mm-åååå')
try:
    ps.parse_date('31-02-2026'); check(False, 'Ugyldig dato afvises')
except ValueError:
    check(True, 'Ugyldig dato afvises')

print('2  Vinduet: i dag til og med samme dato seks måneder frem (recon.add_months)')
check(recon.add_months(datetime.date(2026, 11, 24), 6) == datetime.date(2027, 5, 24), '24-11 -> 24-05 (25-05 udelades)')
check(recon.add_months(datetime.date(2026, 8, 31), 6) == datetime.date(2027, 2, 28), '31-08 -> 28-02')

T = datetime.date.today()
D = datetime.timedelta
HI = recon.add_months(T, 6)
EFF = T + D(10)
F = lambda d: d.strftime('%d-%b-%Y')
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
LINES, PMC = [], []
_n = [0]


def svc(cust, sku, end, qty=1, owner='Anna', status='', **kw):
    _n[0] += 1
    n = _n[0]
    inst = str(3290000 + n)
    d = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9329%04d' % n, 'Status': 'ACTIVE', 'End Date': F(end),
         'Start Date': F(end - D(364)), 'PAK/Serial Number': 'FPRS%04d' % n, 'Instance Number': inst, 'Service SKU': sku,
         'Service Level/Offer Type': 'SNT', 'End Customer ID': str(32900 + abs(hash(cust)) % 1000), 'End Customer Name': cust,
         'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': str(qty)}
    d.update(kw)
    LINES.append(d)
    PMC.append({'row_number': n, 'customer': cust, 'product': 'C9300-48P', 'serial': d['PAK/Serial Number'], 'instance': inst, 'service': 'SNT',
                'expiry': end.strftime('%d-%m-%Y'), 'owner': owner, 'customer_status': status, 'comment': '', 'opportunity': '1000',
                'selection': 'Tilvalgt', 'offer': ''})
    return d


K = lambda s: 'TESTKUNDE %s A/S' % s
alfa = svc(K('ALFA'), 'CON-SNT-B', T + D(100))
LINES.append(dict(alfa, **{'Major/Minor': 'Minor', 'Parent Instance Number': alfa['Instance Number'], 'Instance Number': '3299901',
                           'PAK/Serial Number': '', 'Service SKU': 'CON-SNT-A', 'Item Type': 'MODULE', 'Product /Offer Name': 'C9300-NM-8X'}))
svc(K('BETA'), 'CON-SNT-A', T + D(90), qty=2)
svc(K('GAMMA'), 'SP-X', T + D(120))
svc(K('DELTA'), 'WTY-Z', T + D(150), qty=10)
svc(K('EPS'), 'SD-Y', T + D(2))
svc(K('ZETA'), 'CON-SNT-A', T + D(60))
svc(K('ZETA'), 'CON-DOWN', T + D(61))
svc(K('ETA'), 'CON-DOWN', T + D(30))
svc(K('THETA'), 'CON-SAME', T + D(30))
ST = K('STATUS')
s_none = svc(ST, 'CON-SNT-A', T + D(40), owner='Carl')
s_ip = svc(ST, 'CON-SNT-A', T + D(41), owner='Carl', status='Afventer kunden')
s_bk = svc(ST, 'CON-SNT-A', T + D(42), owner='Carl', status='Booket')
s_cb = svc(ST, 'CON-SNT-A', T + D(43), owner='Carl')
LINES.append(dict(s_cb, **{'Status': 'SIGNED', 'Start Date': F(T + D(44)), 'End Date': F(T + D(44 + 364))}))   # Booket (Cisco)
s_fr = svc(ST, 'CON-SNT-A', T + D(45), owner='Carl', status='Kunden har fravalgt')
s_ns = svc(ST, 'CON-SNT-A', T + D(46), owner='Carl', status='Ingen svar fra kunden')
s_ea = svc(ST, 'CON-SNT-A', T + D(47), owner='Carl', **{'Reason for ineligibility': 'Do Not Renew - Migrated to Enterprise Agreement (CXEA-TOV)'})
s_vs = svc(ST, 'CON-SNT-A', T + D(48), owner='Carl', **{'Reason for ineligibility': 'Do Not Renew - SBP, Use Subscription ID Sub0032900'})
s_to = svc(ST, 'CON-SNT-A', T + D(49), owner='Carl', **{'Potential Takeover': 'Yes'})
s_y = svc(ST, 'CON-SNT-A', T - D(1), owner='Carl')
s_t = svc(ST, 'CON-SNT-A', T, owner='Carl')
s_hi = svc(ST, 'CON-SNT-A', HI, owner='Carl')
s_hi1 = svc(ST, 'CON-SNT-A', HI + D(1), owner='Carl')
s_dup = svc(ST, 'CON-SNT-A', T + D(50), owner='Carl')
LINES.append(dict(s_dup, **{'Subscription ID/Contract Number': '93299999', 'Service SKU': 'CON-SNT-B'}))   # samme enhed og periode, anden kontrakt
s_unk = svc(ST, 'CON-UNKNOWN', T + D(51), owner='Carl')
s_cf = svc(ST, 'CON-CONF', T + D(52), owner='Carl')
s_nos = svc(ST, '', T + D(53), owner='Carl')
s_q0 = svc(ST, 'CON-SNT-A', T + D(54), owner='Carl', qty=0)


# Review AFL-330-2 – Doras linjer (egne kunder, så Annas og Carls facit er uændret):
#  MINOR: hovedlinje CON-SAME (uændret, 50) slut +70 + minor CON-SNT-A (100 -> 125) med slut I GÅR (uden for vinduet)
#         -> minoren kobles (fund 2): +25 af 150 = 16,7 %, 0 berørte enheder (fund 3)
#  PER:   samme enhed i to perioder (+80 og +445, to kontrakter) med en minor for hver periode (CON-SNT-A til +80, CON-SNT-B til
#         +445) -> kun minoren for +80 kobles: +25 af 150 = 16,7 %
#  DUP1/DUP2: samme enhed og periode på to kontrakter; den ene er Booket (Cisco) via SIGNED-række – i hver sin rækkefølge (fund 4)
#         -> den åbne række tæller én gang: 1 berørt enhed, 25 %
#  TINY:  CON-TINY (0,0000004 -> 0,0000005) – kun i den anden prisliste (fund 6)
def dsvc(cust, sku, end, **kw):
    return svc(K(cust), sku, end, owner='Dora', **kw)


d_min = dsvc('DORA MINOR', 'CON-SAME', T + D(70))
LINES.append(dict(d_min, **{'Major/Minor': 'Minor', 'Parent Instance Number': d_min['Instance Number'], 'Instance Number': '3299902',
                            'PAK/Serial Number': '', 'Service SKU': 'CON-SNT-A', 'Item Type': 'MODULE', 'End Date': F(T - D(1)), 'Start Date': F(T - D(365))}))
d_per = dsvc('DORA PER', 'CON-SAME', T + D(80))
LINES.append(dict(d_per, **{'Subscription ID/Contract Number': '93298888', 'End Date': F(T + D(445)), 'Start Date': F(T + D(200))}))
LINES.append(dict(d_per, **{'Major/Minor': 'Minor', 'Parent Instance Number': d_per['Instance Number'], 'Instance Number': '3299903',
                            'PAK/Serial Number': '', 'Service SKU': 'CON-SNT-A', 'Item Type': 'MODULE'}))
LINES.append(dict(d_per, **{'Major/Minor': 'Minor', 'Parent Instance Number': d_per['Instance Number'], 'Instance Number': '3299904',
                            'PAK/Serial Number': '', 'Service SKU': 'CON-SNT-B', 'Item Type': 'MODULE', 'Subscription ID/Contract Number': '93298888',
                            'End Date': F(T + D(445)), 'Start Date': F(T + D(200))}))
# DUP1: den bookede kontrakt står først
d1 = dsvc('DORA DUP1', 'CON-SNT-A', T + D(90))
LINES.append(dict(d1, **{'Status': 'SIGNED', 'Start Date': F(T + D(91)), 'End Date': F(T + D(91 + 364))}))
LINES.append(dict(d1, **{'Subscription ID/Contract Number': '93297777'}))
# DUP2: den åbne kontrakt står først, den bookede bagefter
d2 = dsvc('DORA DUP2', 'CON-SNT-A', T + D(95), **{'Subscription ID/Contract Number': '93296666'})
LINES.append(dict(d2, **{'Subscription ID/Contract Number': '93295555'}))
LINES.append(dict(d2, **{'Subscription ID/Contract Number': '93295555', 'Status': 'SIGNED', 'Start Date': F(T + D(96)), 'End Date': F(T + D(96 + 364))}))
d_tiny = dsvc('DORA TINY', 'CON-TINY', T + D(100))
# Review AFL-330-4 fund 1: hovedlinjen står to gange (samme enhed og periode, to kontrakter, begge åbne); minoren har stigningen
#  DUPMIN1: minor med samme slutdato · DUPMIN2: minor med en anden slutdato (entydig kobling) -> begge: +25 af 150 = 16,7 %, 0 enheder
for nm, mend in (('DORA DUPMIN1', None), ('DORA DUPMIN2', T - D(5))):
    dm_ = dsvc(nm, 'CON-SAME', T + D(110))
    LINES.append(dict(dm_, **{'Subscription ID/Contract Number': dm_['Subscription ID/Contract Number'] + '9'}))
    LINES.append(dict(dm_, **{'Major/Minor': 'Minor', 'Parent Instance Number': dm_['Instance Number'], 'Instance Number': '39' + dm_['Instance Number'],
                              'PAK/Serial Number': '', 'Service SKU': 'CON-SNT-A', 'Item Type': 'MODULE',
                              **({'End Date': F(mend), 'Start Date': F(mend - D(364))} if mend else {})}))


def xlsx(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, r in enumerate(rows):
        ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
    wb.close()
    return b.getvalue()


for s in ('', '-wal', '-shm', '-journal'):
    if os.path.exists(DB + s):
        os.remove(DB + s)
app.DB = Path(DB)
app.init()
with sqlite3.connect(DB) as c:
    names = {r[0] for r in c.execute('SELECT display_name FROM employees')}
    for nm in ('Carl', 'Dora'):
        if nm not in names:
            c.execute("INSERT INTO employees(display_name,initials,aliases,active) VALUES(?,?,'[]',1)", (nm, nm.upper()))
pv = ccwr_lines.preview(DB, xlsx(LINES), 'svc.xlsx')
ccwr_lines.confirm(DB, pv['token'], 'svc.xlsx', '', 'service')
pmc.save_import(DB, 'pmc.xlsx', PMC, {}, {})
renewal.rebuild(DB, force=True)
activity.set_context('Anna', 'testprofil')

print('3  Uden prisliste')
C0 = ps.card(DB, '', T)
check(C0['state'] == 'nolist' and 'customers' not in C0, 'Kortet siger "Ingen prisliste" (ikke "ingen kunder")')

print('4  Gem: forhåndsvisning = gem, kontrolnøgle, genimport, ny liste erstatter')


def tx(fn):
    c = sqlite3.connect(DB, isolation_level=None)
    try:
        c.execute('BEGIN IMMEDIATE')
        r = fn(c)
        c.execute('COMMIT')
        return r
    except BaseException:
        if c.in_transaction:
            c.execute('ROLLBACK')
        raise
    finally:
        c.close()


with sqlite3.connect(DB) as c:
    pre0 = ps.preview(c, FILE, '')
    pre = ps.preview(c, FILE, EFF.strftime('%d-%m-%Y'))
check(pre0['token'] == '' and pre['token'] and pre['effective'] == EFF.isoformat(), 'Uden dato ingen kontrolnøgle (Gem slået fra)')
try:
    tx(lambda c: ps.save(c, activity, FILE, '', pre['token'], 'pris.xlsx', 'Anna')); check(False, 'Gem uden dato afvises')
except ValueError as e:
    check('ikrafttrædelsesdatoen' in str(e), 'Gem uden dato afvises')
try:
    tx(lambda c: ps.save(c, activity, FILE, (EFF + D(1)).strftime('%d-%m-%Y'), pre['token'], 'pris.xlsx', 'Anna')); check(False, 'Anden dato end forhåndsvisningen = 409')
except ps.Conflict:
    check(True, 'Anden dato end forhåndsvisningen = forældet (409)')
r1 = tx(lambda c: ps.save(c, activity, FILE, EFF.strftime('%d-%m-%Y'), pre['token'], 'pris.xlsx', 'Anna'))
check(r1['counts'] == pre['counts'], 'Forhåndsvisningens tal = de gemte')
try:
    tx(lambda c: ps.save(c, activity, FILE, EFF.strftime('%d-%m-%Y'), pre['token'], 'pris.xlsx', 'Anna')); check(False, 'Samme kontrolnøgle to gange = 409')
except ps.Conflict:
    check(True, 'Gem med en gammel forhåndsvisning (aktiv liste ændret) = 409')
C1 = ps.card(DB, 'Anna', T)
with sqlite3.connect(DB) as c:
    pre2 = ps.preview(c, FILE, EFF.strftime('%d-%m-%Y'))
r2 = tx(lambda c: ps.save(c, activity, FILE, EFF.strftime('%d-%m-%Y'), pre2['token'], 'pris.xlsx', 'Anna'))
C2 = ps.card(DB, 'Anna', T)
check(C2 == C1 and r2['counts'] == r1['counts'], 'Genimport af samme fil = samme tal (ingen fordobling)')
with sqlite3.connect(DB) as c:
    n_items = c.execute('SELECT list_id,COUNT(*) FROM price_items GROUP BY list_id').fetchall()
    act = ps.active(c)
    ev = c.execute("SELECT entity_type,details FROM activity_log WHERE action='price_list_imported' ORDER BY id").fetchall()
    try:
        c.execute('DELETE FROM price_items'); check(False, 'Prislister kan ikke slettes')
    except sqlite3.DatabaseError:
        check(True, 'Prislister kan ikke slettes (trigger)')
    try:
        c.execute('UPDATE price_lists SET effective=?', ('2030-01-01',)); check(False, 'Prislister kan ikke ændres')
    except sqlite3.DatabaseError:
        check(True, 'Prislister kan ikke ændres (trigger)')
check(n_items == [(1, 10), (2, 10)] and act['id'] == 2, f'Tidligere liste bevares; den nye er aktiv ({n_items})')
check(len(ev) == 2 and ev[0][0] == 'import' and '"skus":9' in ev[0][1] and EFF.isoformat() in ev[0][1] and '125' not in ev[0][1] and '1100' not in ev[0][1],
      'Hændelse med antal og dato – ingen priser')

print('5  Kortet – Annas fem kunder og de fire sorteringer')
C = ps.card(DB, 'Anna', T)
NM = lambda keys: [C['customers'][k]['customer'][10:-4] for k in keys]
check(C['state'] == 'ok' and C['effective'] == EFF.isoformat() and C['to'] == HI.isoformat(), 'Tilstand, ikrafttrædelse og vinduet')
check(NM(C['tops']['total']) == ['ALFA', 'GAMMA', 'BETA', 'EPS', 'DELTA'], f'Størst samlet stigning ({NM(C["tops"]["total"])})')
check(NM(C['tops']['units']) == ['DELTA', 'BETA', 'ZETA', 'GAMMA', 'EPS'], f'Flest berørte enheder ({NM(C["tops"]["units"])})')
check(NM(C['tops']['pct']) == ['GAMMA', 'BETA', 'DELTA', 'EPS', 'ALFA'], f'Højeste stigning i % ({NM(C["tops"]["pct"])})')
check(NM(C['tops']['first']) == ['EPS', 'ZETA', 'BETA', 'ALFA', 'GAMMA'], f'Udløber først ({NM(C["tops"]["first"])})')
check(C['total'] == 6, f'Seks kunder med stigning -> fem vises ({C["total"]}); fald alene (ETA) og uændret (THETA) er ikke med')
by = {v['customer'][10:-4]: v for v in C['customers'].values()}
check(by['BETA']['units'] == 2 and by['BETA']['pct'] == 25.0, 'Issuets eksempel: to enheder 100 -> 125 = 2 enheder og 25 %')
check(by['ALFA']['units'] == 1 and by['ALFA']['pct'] == round(125 / 1100 * 100, 1), f'Minor-linje med egen SKU: med i %, ikke ekstra enhed ({by["ALFA"]})')
check(by['ZETA']['pct'] == 7.5 and by['ZETA']['units'] == 2, 'Prisfald trækker fra kundens samlede stigning')
check(by['EPS']['before'] and not by['GAMMA']['before'] and by['EPS']['next'] == (T + D(2)).isoformat(), '"før <dato>": næste udløb før prisændringen')
check(all(v['owner'] == 'Anna' and v['owner_more'] == 0 for v in C['customers'].values()), 'Serviceansvarlig')
same = {k: dict(v) for k, v in C['customers'].items()}
check(all(same[k] == C['customers'][k] for s in ps.SORTS for k in C['tops'][s]), 'Tallene er ens uanset sortering')
blob = json.dumps(C)
check(not any(w in blob for w in ('"inc"', '"base"', 'current', 'future', '"value"')) and '1100' not in blob, 'Ingen beløb eller priser i svaret')

print('6  Grundlaget: status, regler, datogrænser, dubletter og ikke vurderet (Carl)')
CC = ps.card(DB, 'Carl', T)
B = ps.basis(DB, list(CC['customers'])[0], 'Carl', T)
inst = sorted(x['instance'] for x in B['items'])
want = sorted(d['Instance Number'] for d in (s_none, s_ip, s_t, s_hi, s_dup))
check(inst == want, f'Med: Ikke behandlet, I gang, slut i dag, slut i dag + 6 mdr., dobbelt-enheden én gang ({len(inst)} linjer)')
check(CC['customers'][B['key']]['units'] == 5 and CC['customers'][B['key']]['lines'] == 5, 'Fem berørte enheder')
NR = ps.basis(DB, ps.NOT_RATED_KEY, 'Carl', T)
why = {x['instance']: x['reason'] for x in NR['items']}
check(why == {s_unk['Instance Number']: ps.REASON_LABELS['unknown'], s_cf['Instance Number']: ps.REASON_LABELS['conflict'],
              s_nos['Instance Number']: ps.REASON_LABELS['nosku'], s_q0['Instance Number']: ps.REASON_LABELS['qty']}, f'Ikke vurderet med årsag ({why})')
check(CC['not_rated'] == 4, f'"4 linjer kunne ikke vurderes" ({CC["not_rated"]})')
check(all(x['sku'] != 'CON-SNT-B' for x in B['items']), 'Samme enhed og periode fra to Cisco-rækker = én gang')
bj = json.dumps(B)
check('"pct": 25.0' in bj and '125' not in bj.replace(s_none['Instance Number'], ''), 'Grundlaget viser % – ingen priser')

print('7  Mine tal / Teamets tal')
CT = ps.card(DB, '', T)
CD = ps.card(DB, 'Dora', T)
check(CT['total'] == C['total'] + CC['total'] + CD['total'] == 13, f'Teamets tal = Annas + Carls + Doras kunder ({CT["total"]})')
check(ps.card(DB, 'Bo', T)['state'] == 'none', 'Ingen linjer for Bo: "Ingen kunder får en prisstigning i perioden"')

print('8  Kendte quoteudløb (Price Protection) i grundlaget')
q = {'kind': 'renewal', 'name': K('BETA'), 'draft': 'KL-9001', 'version': 1, 'price_protection': (T + D(80)).isoformat(),
     'lines': json.dumps([{'instance': LINES[1]['Instance Number'] if False else [d for d in LINES if d['End Customer Name'] == K('BETA')][0]['Instance Number'],
                           'serial': '', 'qty': '2'}])}
with sqlite3.connect(DB) as c:
    c.execute("INSERT INTO quotes(kind,name,draft,version,price_protection,lines,created,status,dg,fx,source) VALUES(?,?,?,?,?,?,?,?,?,?,?)",
              (q['kind'], q['name'], q['draft'], q['version'], q['price_protection'], q['lines'], T.isoformat(), 'Kladde', '0', '1', ''))
kb = next(k for k, v in ps.card(DB, 'Anna', T)['customers'].items() if v['customer'] == K('BETA'))
Bb = ps.basis(DB, kb, 'Anna', T)
check(Bb['items'][0]['pp'] == [{'pp': (T + D(80)).isoformat(), 'quote': 'KL-9001 v1'}], f'Price Protection fra det gemte Renewal-tilbud ({Bb["items"][0]["pp"]})')

print('9  Intet skrives ved aflæsning')


def snap():
    with sqlite3.connect(DB) as c:
        return [c.execute(f'SELECT COUNT(*), COALESCE(MAX(rowid),0) FROM {t}').fetchone() for t in
                ('renewal_edits', 'period_history', 'activity_log', 'price_lists', 'price_items', 'pmc_rows')]


s0 = snap()
ps.card(DB, 'Anna', T); ps.basis(DB, kb, 'Anna', T); ps.basis(DB, ps.NOT_RATED_KEY, '', T); home.overview(DB, {'me': 'Anna'})
check(snap() == s0, 'Kort, grundlag og Min uge skriver intet')

print('10 Min uge (/api/home) og Tilpas siden')
H = home.overview(DB, {'me': 'Anna'})
check(H['pricerise'] and H['pricerise']['tops'] == C['tops'], '/api/home har kortet med samme tal')
check(home.overview(DB, {'me': 'Anna'}, allow={'subs'})['pricerise'] is None, 'Uden Se på Fornyelsesoverblik sendes kortet ikke')
keys = [k for k, *_x in users.LAYOUT_CARDS['home']]
check(keys[keys.index('topcust') + 1] == 'pricerise', 'Standardplads lige efter "Mine største åbne kunder"')
check(dict((k, (w, f)) for k, _l, w, f in users.LAYOUT_CARDS['home'])['pricerise'] == ('full', ('renewal',)), 'Fuld bredde, kræver Se på Fornyelsesoverblik')
with sqlite3.connect(DB) as c:
    eid = c.execute("SELECT id FROM employees WHERE display_name='Bo'").fetchone()[0]
    c.execute("INSERT OR REPLACE INTO user_prefs(employee_id,key,value) VALUES(?,'layout.home',?)", (eid, json.dumps({'order': ['tasks', 'topcust'], 'hidden': [], 'new_since': {}})))
    L = users.get_layout(c, 'Bo', 'home', today=T)
check('pricerise' in L['new'] and L['order'][-1] in ('pricerise', 'friday'), 'Gemt layout: kortet nederst med "Nyt"')

print('11 Grupperet pr. koncern: "Uden debitor" kommer aldrig i top 5')
rows = [{'changed': True, 'rated': True, 'unit_changed': True, 'card_key': 'DEB:1', 'kon_label': 'KONCERN A', 'customer': 'x', 'reason': '', 'inc': 10.0, 'base': 100.0, 'qty': 1.0,
         'end_iso': '2027-01-01', 'owner_c': 'Anna', 'minors': []},
        {'changed': True, 'rated': True, 'unit_changed': True, 'card_key': '', 'kon_label': '', 'customer': 'y', 'reason': '', 'inc': 99.0, 'base': 100.0, 'qty': 1.0,
         'end_iso': '2027-01-01', 'owner_c': 'Anna', 'minors': []}]
cs, uden = ps._customers(rows, True, '2026-12-05')
check([g['customer'] for g in cs] == ['KONCERN A'] and uden == 1, 'Linjer uden debitor tælles særskilt')

print('13 Review AFL-330-2 – regressionstests for de seks fund')


def L(inc, base, qty=1.0, minors=(), key='K1', end='2027-01-01', reason=''):
    ms = [{'reason': '', 'inc': i, 'base': b} for i, b in minors]
    r = {'card_key': '', 'kon_label': '', 'customer': key, 'reason': reason, 'inc': inc, 'base': base, 'qty': qty, 'end_iso': end,
         'owner_c': 'Anna', 'minors': ms}
    r['changed'] = any(x['reason'] == '' and x['inc'] != 0 for x in [r] + ms)
    r['unit_changed'] = reason == '' and inc != 0
    r['rated'] = any(x['reason'] == '' for x in [r] + ms)
    return r


sep, _u = ps._customers([L(25, 100), L(0, 900)], False, '')
mino, _u = ps._customers([L(0, 900, minors=[(25, 100)])], False, '')
check(round(sep[0]['pct_raw'], 1) == 2.5 == round(mino[0]['pct_raw'], 1),
      f'Fund 1: 100 -> 125 og 900 -> 900 giver 2,5 % – både som to hovedlinjer og med stigningen på en minor ({sep[0]["pct_raw"]:.1f} / {mino[0]["pct_raw"]:.1f})')
check(sep[0]['units'] == 1 and mino[0]['units'] == 0, f'Fund 3: berørte enheder 1 (hovedlinjens pris ændres) og 0 (kun minorens) ({sep[0]["units"]} / {mino[0]["units"]})')
rk, _u = ps._customers([L(25, 100, key='A'), L(0, 900, key='A'), L(20, 100, key='B')], False, '')
order = [g['customer'] for g in sorted(rk, key=ps._order('pct'))]
check(order == ['B', 'A'], f'Fund 1: rangeringen efter % bruger hele basen (A 2,5 % efter B 20 %) ({order})')
dm = {v['customer'][10:-4]: v for v in CD['customers'].values()}
check('DORA MINOR' in dm and dm['DORA MINOR']['pct'] == round(25 / 150 * 100, 1) and dm['DORA MINOR']['units'] == 0,
      f'Fund 2+3: minor med slutdato før vinduet kobles til sin hovedlinje; 0 berørte enheder ({dm.get("DORA MINOR")})')
check('DORA PER' in dm and dm['DORA PER']['pct'] == round(25 / 150 * 100, 1),
      f'Fund 2: ved to perioder kobles kun minoren med samme slutdato ({dm.get("DORA PER")})')
bm = ps.basis(DB, next(k for k, v in CD['customers'].items() if v['customer'] == K('DORA MINOR')), 'Dora', T)
check([(x['minor'], x['sku'], x['pct'], x['unit']) for x in bm['items']] == [(False, 'CON-SAME', 0.0, False), (True, 'CON-SNT-A', 25.0, False)],
      f'Grundlaget viser alle vurderede linjer bag procenten (også den uændrede) ({[(x["sku"], x["pct"]) for x in bm["items"]]})')
for nm in ('DORA DUP1', 'DORA DUP2'):
    check(nm in dm and dm[nm]['units'] == 1 and dm[nm]['lines'] == 1 and dm[nm]['pct'] == 25.0,
          f'Fund 4: Booket dublet skjuler ikke den åbne række – {nm} ({dm.get(nm)})')
anna, carl = ps.card(DB, 'Anna', T), ps.card(DB, 'Carl', T)
team = ps.card(DB, '', T)
check(sorted(team['customers']) == sorted(set(team['customers'])) and team['total'] == anna['total'] + carl['total'] + CD['total'],
      'Fund 4: dubletter fjernes før Mine tal – teamets tal = summen af medarbejdernes')
# Fund 5: kun fanen Services læses – en ødelagt Products-fane afviser ikke filen
import zipfile
src = zipfile.ZipFile(io.BytesIO(FILE))
out = io.BytesIO()
with zipfile.ZipFile(out, 'w') as z:
    for it in src.infolist():
        data = src.read(it.filename)
        if it.filename == 'xl/worksheets/sheet1.xml':
            data = b'<<< ikke xml'
        z.writestr(it, data)
check(ps.parse(out.getvalue())['items'] == p['items'], 'Fund 5: en ulæselig Products-fane afviser ikke en gyldig Services-fane')
check(refused(pricefile(PRICES, products=False)[:100], 'Excel'), 'Fund 5: en afkortet fil afvises med dansk besked')
# Fund 6: små priser bevares; tæt-på-ens priser er modstridende
pt = ps.parse(pricefile(PRICES + [('CON-TINY', 0.0000004, 0.0000005, 25), ('CON-NEAR', 1.0000001, 2, 1), ('CON-NEAR', 1.0000002, 2, 1)]))
check(pt['items']['CON-TINY'] == (0.0000004, 0.0000005) and 'CON-NEAR' in pt['conflicts'], 'Fund 6: 0,0000004 gemmes uden afrunding; næsten ens priser = modstridende dublet')
F2 = pricefile(PRICES + [('CON-TINY', 0.0000004, 0.0000005, 25)])
with sqlite3.connect(DB) as c:
    pre3 = ps.preview(c, F2, EFF.strftime('%d-%m-%Y'))
r3 = tx(lambda c: ps.save(c, activity, F2, EFF.strftime('%d-%m-%Y'), pre3['token'], 'pris2.xlsx', 'Anna'))
with sqlite3.connect(DB) as c:
    tiny = c.execute("SELECT current,future FROM price_items WHERE list_id=? AND sku='CON-TINY'", (r3['id'],)).fetchone()
CD2 = ps.card(DB, 'Dora', T)
dt = {v['customer'][10:-4]: v for v in CD2.get('customers', {}).values()}
check(pre3['counts'] == r3['counts'] and tiny == (0.0000004, 0.0000005) and CD2['state'] == 'ok' and dt.get('DORA TINY', {}).get('pct') == 25.0,
      f'Fund 6: kontrol, gem og visning med samme fil – prisen gemt præcist, kortet regner 25 % ({tiny}, {CD2["state"]})')

print('14 Review AFL-330-4 – regressionstests for de tre fund')
for nm in ('DORA DUPMIN1', 'DORA DUPMIN2'):
    v = dm.get(nm)
    check(v and v['pct'] == round(25 / 150 * 100, 1) and v['units'] == 0 and v['lines'] == 1,
          f'Fund 1: minoren kobles, selv om hovedlinjen står to gange (samme enhed og periode) – {nm} ({v})')
small, _u = ps._customers([L(0.01, 100), L(0, 20000000)], False, '')
check(len(small) == 1 and small[0]['inc'] > 0 and small[0]['units'] == 1, 'Fund 2: 100 -> 100,01 med en uændret basis på 20.000.000 er stadig en positiv stigning')
neutral, _u = ps._customers([L(10, 100), L(-10, 50)], False, '')
check(neutral == [], 'Fund 2: en stigning, der modsvares præcis af et fald, er ikke en stigning')
inc = lambda cu, fu: (ps._dec(fu) - ps._dec(cu)) * ps._dec(1.0)   # samme regnestykke som rate()
fp, _u = ps._customers([L(inc(1.0, 1.1), ps._dec(1.0)), L(inc(1.0, 0.9), ps._dec(1.0))], False, '')
check((1.1 - 1.0) + (0.9 - 1.0) > 0 and fp == [], 'Fund 2: 1,0 -> 1,1 og 1,0 -> 0,9 giver præcis 0 (almindelige kommatal ville give en rest over 0)')


def blank_rows(n_empty):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Services')
    ws.write_row(n_empty, 0, ['Service SKU', 'EMEA Current GPL', 'EMEA Future GPL']); ws.write_row(n_empty + 1, 0, ['CON-X', 10, 11])
    wb.close(); return b.getvalue()


check(ps.parse(blank_rows(4))['items'] == {'CON-X': (10, 11)}, 'Fund 3: overskrifter på Excel-række 5 efter fire tomme rækker godtages')
check(refused(blank_rows(5), 'Service SKU'), 'Fund 3: overskrifter på Excel-række 6 efter fem tomme rækker afvises (række 1–5)')

print('12 Siden og serveren')
html = open('index.html', encoding='utf-8').read()
check('data-hcard="pricerise"' in html and 'id="prBlock"' in html, 'Kortet og importkassen findes på siden')
src = open('app.py', encoding='utf-8').read()
check("'/api/prisliste/kontrol','/api/prisliste/gem'" in src and '/api/prisliste/' not in ''.join(x for x in src.split('VIEW_POST_OK=')[1].split('\n')[:3]),
      'Importen kun for administrator (ADMIN_POST) og spærret under "Se som …" (ikke i VIEW_POST_OK)')

print()
print('ALT OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
