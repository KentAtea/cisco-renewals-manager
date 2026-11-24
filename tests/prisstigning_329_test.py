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
    if 'Carl' not in names:
        c.execute("INSERT INTO employees(display_name,initials,aliases,active) VALUES('Carl','CARL','[]',1)")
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
check(CT['total'] == 7 and set(CC['customers']) <= set(CT['customers']) | {B['key']}, f'Teamets tal = Annas + Carls kunder ({CT["total"]})')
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
rows = [{'changed': True, 'card_key': 'DEB:1', 'kon_label': 'KONCERN A', 'customer': 'x', 'reason': '', 'inc': 10.0, 'base': 100.0, 'qty': 1.0,
         'end_iso': '2027-01-01', 'owner_c': 'Anna', 'minors': []},
        {'changed': True, 'card_key': '', 'kon_label': '', 'customer': 'y', 'reason': '', 'inc': 99.0, 'base': 100.0, 'qty': 1.0,
         'end_iso': '2027-01-01', 'owner_c': 'Anna', 'minors': []}]
cs, uden = ps._customers(rows, True, '2026-12-05')
check([g['customer'] for g in cs] == ['KONCERN A'] and uden == 1, 'Linjer uden debitor tælles særskilt')

print('12 Siden og serveren')
html = open('index.html', encoding='utf-8').read()
check('data-hcard="pricerise"' in html and 'id="prBlock"' in html, 'Kortet og importkassen findes på siden')
src = open('app.py', encoding='utf-8').read()
check("'/api/prisliste/kontrol','/api/prisliste/gem'" in src and '/api/prisliste/' not in ''.join(x for x in src.split('VIEW_POST_OK=')[1].split('\n')[:3]),
      'Importen kun for administrator (ADMIN_POST) og spærret under "Se som …" (ikke i VIEW_POST_OK)')

print()
print('ALT OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
