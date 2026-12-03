"""#348 (v1.66.0 · PR A – serveren): Ciscos Service til produkt og serviceforslag på udækkede enheder. Uden server, isoleret
testdatabase, kun opdigtede data (TEST-…-SKU'er, TESTKUNDE … A/S, TEST-PROGRAM B). Facit er skrevet i hånden.

Testplanen (issuecomment-7393910757) og eksemplerne (#347 issuecomment-7202219129):
  A  import (K3): overskrift efter 13 forklaringsrækker, priser på placering (800 og 14 → 14), de fem markører = tomt, Not Mapped i
     Service SKU = ingen kobling, forklaringsrækker tæller aldrig, gruppefelter arves, forhåndsvisning = gem, Annullér, forældet (409),
     én ad gangen, afviste filer begge veje, kun tilføjelse (triggere), historik, hændelse uden priser
  B  to programmer side om side, trin 1–6 (ny fil for ét program rører ikke det andet; navnet fra filen, ikke filnavnet; samme fil = 0
     ændringer; "test-program b " = TEST-PROGRAM B)
  C  prisreglen (ejerens beslutning 03-12-2026) og punkt 1–2 (GPL gemmer foreslåede service-SKU'er; konflikt i GPL = mangler)
  D  forslagene som data: intet skrives, ingen kobling = ingen forslag, tomme tilstande, sortering, uden Se = ingen priser
Stor fil (ca. 1,6 mio. koblinger, måler tid og databasens størrelse): python tests/stp_348_test.py stor
Kør fra repo-roden: python tests/stp_348_test.py
"""
import os, sys, io, json, sqlite3, datetime, decimal, tempfile, threading, time
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('tests'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, renewal, activity, gpl, stp, finder
import gpl_files as G
import stp_files as S

os.makedirs('tdb', exist_ok=True)
DB = os.path.abspath('tdb/stp_348.db')
TMP = tempfile.mkdtemp(prefix='stp348_')
fails = []
Dec = decimal.Decimal
BIG = 'stor' in sys.argv[1:]


def check(ok, msg):
    print(('  OK   ' if ok else '  FEJL ') + msg, flush=True)
    if not ok:
        fails.append(msg)


def f(name, sheets, **kw):
    return S.write(os.path.join(TMP, name), sheets, **kw)


def g(name, sheets, **kw):
    return G.write(os.path.join(TMP, name), sheets, **kw)


def refused(path, part, name='stp.xlsx'):
    try:
        r = stp.preview(DB, path, name)
        stp.cancel(r['token'])
    except ValueError as e:
        return part in str(e), str(e)
    return False, 'ingen fejl'


def dump(*tables):
    with sqlite3.connect(DB) as c:
        out = []
        for t in tables:
            try:
                out.append(c.execute(f'SELECT * FROM {t} ORDER BY 1,2').fetchall())
            except sqlite3.OperationalError:
                out.append(None)
        return out


def save(path, name='stp.xlsx'):
    pv = stp.preview(DB, path, name)
    return pv, stp.save(DB, pv['token'], 'Anna', activity)


def maps(product, acts=None):
    with sqlite3.connect(DB) as c:
        return sorted((m['program'], m['service'], m['level'], m['price']) for m in stp.mappings(c, product))


T = datetime.date.today()
D = datetime.timedelta
FD = lambda d: d.strftime('%d-%b-%Y')
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]

for s in ('', '-wal', '-shm', '-journal'):
    if os.path.exists(DB + s):
        os.remove(DB + s)
app.DB = Path(DB)
app.init()
activity.set_context('Anna', 'testprofil')

print('1  Felter, markører og programnavn')
for v, want in (('Not Mapped', ('', True)), ('nonord', ('', True)), ('N/A', ('', True)), (' Not Present ', ('', True)),
                ('NOT AVAILABLE', ('', True)), ('-', ('', True)), ('', ('', False)), ('TEST-S1', ('TEST-S1', False))):
    check(stp._cell(v) == want, f'_cell({v!r}) = {want}')
check(stp.prog_key('TEST-PROGRAM B') == stp.prog_key(' test-program b ') == stp.prog_key('Test-Program  B'),
      'Programnavnet sammenlignes uden forskel på store/små bogstaver og mellemrum (trin 6)')
check(stp.prog_key('TEST-PROGRAM B') != stp.prog_key('TEST-PROGRAM C'), 'Et andet navn er et andet program')

print('2  CCW-R: udækkede enheder og servicelinjer (opdigtede)')
LINES = []
_n = [0]
K = lambda s: f'TESTKUNDE {s} 348 A/S'


def unc(product, qty='1', serial=None):
    _n[0] += 1
    n = _n[0]
    d = {'Product /Offer Name': product, 'Subscription ID/Contract Number': '', 'Status': 'NOT COVERED', 'End Date': '',
         'PAK/Serial Number': serial or 'FSTP%04d' % n, 'Instance Number': str(3480000 + n), 'End Customer ID': '8348%02d' % n,
         'End Customer Name': K('UDAEKKET'), 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': qty}
    LINES.append(d)
    return d


def svc(sku, qty='1'):
    _n[0] += 1
    n = _n[0]
    d = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9348%04d' % n, 'Status': 'ACTIVE', 'End Date': FD(T + D(100)),
         'Start Date': FD(T - D(265)), 'PAK/Serial Number': 'FSVC%04d' % n, 'Instance Number': str(3481000 + n), 'Service SKU': sku,
         'Service Level/Offer Type': 'SNT', 'End Customer ID': '8349%02d' % n, 'End Customer Name': K('SERVICE'), 'Item Type': 'CHASSIS',
         'Major/Minor': 'Major', 'Quantity': qty}
    LINES.append(d)
    return d


def xlsx(rows, sheet='LineDetails'):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet(sheet)
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, r in enumerate(rows):
        ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
    wb.close()
    return b.getvalue()


U1 = unc('TEST-P1', '1', 'FSTPP1')      # TEST-P1 → TEST-S1 (+ TEST-S5 i program B)
U2 = unc('TEST-P2', '1', 'FSTPP2')
U10 = unc('TEST-P10', '1', 'FSTPP10')   # ingen kobling
UC = unc('TEST-PC', '3', 'FSTPPC')      # prisreglen, antal 3
svc('TEST-SVC-USED')
pv = ccwr_lines.preview(DB, xlsx(LINES), 'unc.xlsx')
ccwr_lines.confirm(DB, pv['token'], 'unc.xlsx', '', 'service')
with sqlite3.connect(DB) as c:
    cats = dict(c.execute("SELECT category,COUNT(*) FROM ccwr_lines WHERE in_latest=1 GROUP BY category").fetchall())
check(cats.get('uncovered') == 4 and cats.get('service') == 1, f'Opdigtede linjer indlæst ({cats})')

print('3  Tomme tilstande uden fil (D)')
r = stp.suggestions(DB, 'TEST-P1', '1', prices=True)
check(r['state'] == 'nofile' and r['rows'] == [], 'Ingen fil indlæst: tilstanden "nofile" og ingen forslag')
with sqlite3.connect(DB) as c:
    check(stp.summary(c, 'TEST-P1')['state'] == 'nofile', 'Find enheds sammendrag: "nofile"')
check(stp.status(DB)['programs'] == [] and stp.status(DB)['coverage'] is None, 'Kassen: ingen programmer')

print('4  Afviste filer – intet gemmes (designtillæg 3.3, designspec 4)')
ok, t = refused(g('gpl.xlsx', [[G.item('TEST-S1', '$1')]]), 'Det ligner Ciscos prisliste (Products & Services). Træk den i kassen Ciscos listepriser (GPL) ovenfor.')
check(ok, f'GPL-filen i kassen Service til produkt ({t})')
try:
    gpl.preview(DB, f('stp_i_gpl.xlsx', [[S.m('TEST-P1', 'TEST-S1', 'Basis', '$14')]]), 'stp.xlsx'); check(False, 'Service til produkt-fil i GPL-kassen afvises')
except ValueError as e:
    check(str(e) == 'Det ligner filen Service til produkt. Træk den i kassen Service til produkt herunder.',
          f'Service til produkt-filen i GPL-kassen: ny tekst ("{e}")')
ok, t = refused(f('noprog.xlsx', [[S.m('TEST-P1', 'TEST-S1', 'Basis', '$14')]], program=None), stp.TEXT_NOPROGRAM)
check(ok, f'Intet programnavn i rækkerne før overskriften ({t})')
ok, t = refused(f('nohead.xlsx', [[S.m('TEST-P1', 'TEST-S1', 'Basis', '$14')]], head=('A', 'B', 'C')), 'Overskrifterne Product SKU, Service SKU og Service Level blev ikke fundet')
check(ok, f'Overskrifterne findes ikke efter forklaringsrækkerne ({t})')
ok, t = refused(f('noprice.xlsx', [[S.m('TEST-P1', 'TEST-S1', 'Basis', '$14')]], head=S.HEAD[:11]), 'de to priskolonner')
check(ok, f'Priskolonnerne mangler ({t})')
ok, t = refused(f('empty.xlsx', [[]]), stp.TEXT_NOITEMS)
check(ok, f'Ingen koblinger ({t})')
ok, t = refused(f('onlyunmapped.xlsx', [[S.m('TEST-P1', 'Not Mapped', 'Basis', '$14')]]), stp.TEXT_NOITEMS)
check(ok, f'Kun "Not Mapped" i Service SKU = ingen koblinger ({t})')
broken = os.path.join(TMP, 'broken.xlsx'); open(broken, 'wb').write(b'ikke en zip')
ok, t = refused(broken, 'Filen kunne ikke læses')
check(ok, f'Ødelagt fil ({t})')
ok, t = refused(f('services.xlsx', [[('TEST-S1', '1', '2')]], head=('Service SKU', 'Current GPL', 'Future GPL'), pre=[], names=['Services']),
                'varslede prisændringer')
check(ok, f'Prisstigningsfilen ({t})')
with sqlite3.connect(DB) as c:
    check(c.execute('SELECT COUNT(*) FROM gpl_stp_files').fetchone()[0] == 0 and c.execute('SELECT COUNT(*) FROM gpl_service_map').fetchone()[0] == 0,
          'Intet er gemt efter afviste filer')
leftover = [x for x in os.listdir(tempfile.gettempdir()) if x.startswith(stp._stage_prefix(DB))]
check(not leftover, 'Ingen mellemlagre efter afviste filer')

print('5  K3-eksemplet: 13 forklaringsrækker, priser på placering (800 og 14)')
F1 = f('k3.xlsx', [[S.m('TEST-P1', 'TEST-S1', 'Basis', '$14', prod_price='$800')]], program='TEST-PROG-A', date='26-NOV-2026')
before = dump('gpl_stp_programs', 'gpl_stp_files', 'gpl_service_map')
pv = stp.preview(DB, F1, 'k3.xlsx')
check(dump('gpl_stp_programs', 'gpl_stp_files', 'gpl_service_map') == before, 'Forhåndsvisningen gemmer intet i programmets database')
check(pv['counts']['mappings'] == 1 and pv['counts']['products'] == 1 and pv['counts']['services'] == 1 and pv['counts']['levels'] == 1,
      f'Én kobling, ét produkt, én service-SKU, ét niveau ({pv["counts"]})')
check(pv['program']['file_name'] == 'TEST-PROG-A' and pv['cisco_date'] == '2026-11-26', f'Programnavn og Ciscos dato fra forklaringsrækkerne ({pv["program"]["file_name"]}, {pv["cisco_date"]})')
check(pv['program']['situation'] == 'first', 'Situationen "Første serviceprogram"')
check(pv['coverage']['before'] == 0 and pv['coverage']['after'] == 1 and pv['coverage']['units'] == 4,
      f'Dækning: 1 af 4 udækkede enheder får forslag efter Gem (før: 0) ({pv["coverage"]})')
r = stp.save(DB, pv['token'], 'Anna', activity)
check(r['ok'] and r['program'] == 'TEST-PROG-A', 'Gem')
check(maps('TEST-P1') == [('TEST-PROG-A', 'TEST-S1', 'Basis', '14')], f'TEST-P1 → TEST-S1, Basis, servicepris 14 USD (ikke produktets 800) ({maps("TEST-P1")})')
st = stp.status(DB)
check(len(st['programs']) == 1 and st['programs'][0]['products'] == 1 and st['coverage']['before'] == 1,
      f'Kassen: ét program og dækning = forhåndsvisningens "efter" ({st["coverage"]})')
check(not [x for x in os.listdir(tempfile.gettempdir()) if x.startswith(stp._stage_prefix(DB))], 'Mellemlageret er fjernet efter Gem')

print('6  Markører, Not Mapped, forklaringsrækker og gruppefelter (K3)')
rows = [S.m('TEST-PM', 'TEST-M1', 'Basis', 'Not Mapped'), S.m('', 'TEST-M2', 'Basis', 'NONORD'), S.m('', 'TEST-M3', 'Basis', 'N/A'),
        S.m('', 'TEST-M4', 'Basis', 'Not Present'), S.m('', 'TEST-M5', 'Basis', 'Not Available'), S.m('', 'Not Mapped', 'Basis', '$9'),
        # gruppefelter: produkt og niveau arves på tomme celler; en markør i niveauet arver ikke
        S.m('TEST-PG', 'TEST-G1', 'Udvidet', '$5'), S.m('', 'TEST-G2', '', '$6'), S.m('', 'TEST-G3', 'N/A', '$7')]
pm = stp.preview(DB, f('mark.xlsx', [rows, [S.m('', 'TEST-G4', '', '$8')]], program='TEST-PROG-M'), 'mark.xlsx')
k = pm['counts']
check(k['mappings'] == 9 and k['no_service'] == 1, f'Fem koblinger med markør + én række med "Not Mapped" i Service SKU (springes over) ({k["mappings"]}, {k["no_service"]})')
check(k['markers'] == 7, f'Markørerne tælles (5 priser + Not Mapped + N/A i niveauet; forklaringsrækkerne tæller aldrig) ({k["markers"]})')
check(k['priced'] == 4, f'De fem markører i serviceprisen = ingen pris ({k["priced"]} med pris)')
stp.save(DB, pm['token'], 'Anna', activity)
got = maps('TEST-PM')
check([x[3] for x in got] == [None] * 5 and 'NOT MAPPED' not in {x[1] for x in got}, f'TEST-PM: fem forslag uden pris, ingen "Not Mapped"-SKU ({got})')
got = maps('TEST-PG')
check(got == [('TEST-PROG-M', 'TEST-G1', 'Udvidet', '5'), ('TEST-PROG-M', 'TEST-G2', 'Udvidet', '6'), ('TEST-PROG-M', 'TEST-G3', '', '7'),
              ('TEST-PROG-M', 'TEST-G4', '', '8')],
      f'Produktet arves (også på næste fane); niveauet arves – ikke efter en markør ({got})')
with sqlite3.connect(DB) as c:
    legend = c.execute("SELECT COUNT(*) FROM gpl_service_map WHERE product IN ('NOT MAPPED','NONORD','N/A','LEGEND','SERVICE PROGRAM') OR service IN ('NOT MAPPED','NONORD')").fetchone()[0]
check(legend == 0, 'Forklaringsrækkerne er aldrig koblinger')

print('7  Dubletter og modstridende priser i filen')
pd = stp.preview(DB, f('dup.xlsx', [[S.m('TEST-PD', 'TEST-D1', 'Basis', '$3'), S.m('TEST-PD', 'TEST-D1', 'Basis', '$3.00'),
                                     S.m('TEST-PD', 'TEST-D2', 'Basis', '$3'), S.m('TEST-PD', 'TEST-D2', 'Basis', '$4'),
                                     S.m('TEST-PD', 'TEST-D3', 'Basis', 'abc')]], program='TEST-PROG-D'), 'dup.xlsx')
check(pd['counts']['dups'] == 2 and pd['counts']['conflicts'] == 1 and pd['counts']['bad_price'] == 1,
      f'1 dublet med samme pris, 1 med to priser (konflikt), 1 ulæselig pris ({pd["counts"]["dups"]}, {pd["counts"]["conflicts"]}, {pd["counts"]["bad_price"]})')
check(pd['conflict_rows'] and pd['conflict_rows'][0]['service'] == 'TEST-D2', 'Konflikten vises med SKU')
stp.save(DB, pd['token'], 'Anna', activity)
got = {x[1]: x[3] for x in maps('TEST-PD')}
check(got == {'TEST-D1': '3', 'TEST-D2': None, 'TEST-D3': None}, f'Konflikt og ulæselig pris = ingen pris – aldrig 0 ({got})')

print('8  Annullér, forældet forhåndsvisning (409) og "findes ikke længere"')
p1 = stp.preview(DB, f('x1.xlsx', [[S.m('TEST-PX', 'TEST-X1', 'Basis', '$1')]], program='TEST-PROG-X'), 'x1.xlsx')
before = dump('gpl_stp_programs', 'gpl_stp_files', 'gpl_service_map')
check(stp.cancel(p1['token'])['cancelled'], 'Annullér')
check(dump('gpl_stp_programs', 'gpl_stp_files', 'gpl_service_map') == before, 'Annullér: intet gemt')
try:
    stp.save(DB, p1['token']); check(False, 'Gem efter Annullér afvises')
except stp.Gone:
    check(True, 'Gem efter Annullér: "findes ikke længere" (410)')
p2 = stp.preview(DB, f('x2.xlsx', [[S.m('TEST-PX', 'TEST-X1', 'Basis', '$1')]], program='TEST-PROG-X'), 'x2.xlsx')
p3 = stp.preview(DB, f('x3.xlsx', [[S.m('TEST-PY', 'TEST-Y1', 'Basis', '$1')]], program='TEST-PROG-Y'), 'x3.xlsx')
try:
    stp.save(DB, p2['token']); check(False, 'En ældre forhåndsvisning er erstattet af den nyeste')
except stp.Gone:
    check(True, 'Kun den nyeste forhåndsvisning gemmes (den ældre "findes ikke længere")')
p4 = stp.preview(DB, f('x4.xlsx', [[S.m('TEST-PZ', 'TEST-Z1', 'Basis', '$1')]], program='TEST-PROG-Z'), 'x4.xlsx')
with stp._stage_lock:
    st4 = stp._stages[p4['token']]
st4_base = st4['base']
stp._stages['fake'] = dict(st4, base=st4_base)   # en anden forhåndsvisning med samme grundlag
stp.save(DB, p4['token'], 'Anna', activity)
try:
    stp.save(DB, 'fake'); check(False, 'Forældet forhåndsvisning afvises')
except stp.Conflict as e:
    check(str(e) == stp.STALE_TEXT, f'Forældet forhåndsvisning (en anden fil er gemt siden): 409 "{e}"')
stp._stages.pop('fake', None)

print('9  Én ad gangen – pladsen deles med GPL (#292-mønstret)')
hold, go = threading.Event(), threading.Event()


def holder(kind, box):
    with gpl.slot(kind, 'x', lambda: True, box=box):
        hold.set(); go.wait(10)


for kind, box, want in (('preview', 'gpl', gpl.BUSY_TEXT), ('save', 'gpl', gpl.SAVING_TEXT), ('preview', 'stp', gpl.SLOT_TEXTS['stp'][0]),
                        ('save', 'stp', gpl.SLOT_TEXTS['stp'][1])):
    th = threading.Thread(target=holder, args=(kind, box)); th.start(); hold.wait(5)
    try:
        stp.preview(DB, F1, 'k3.xlsx'); check(False, f'{box} {kind} i gang: Service til produkt afvises')
    except gpl.Busy as e:
        check(str(e) == want, f'{box}-{kind} i gang: "{e}"')
    go.set(); th.join(); hold.clear(); go.clear()
th = threading.Thread(target=holder, args=('preview', 'stp')); th.start(); hold.wait(5)
try:
    gpl.preview(DB, g('gx.xlsx', [[G.item('TEST-S1', '$1')]]), 'gx.xlsx'); check(False, 'GPL afvises, mens Service til produkt læses')
except gpl.Busy as e:
    check(str(e) == gpl.SLOT_TEXTS['stp'][0], f'GPL-kassen ser beskeden om den igangværende fil: "{e}"')
go.set(); th.join(); hold.clear(); go.clear()
before_files = set(os.listdir(tempfile.gettempdir()))
try:
    with gpl.slot('preview', 'mid.xlsx', lambda: False, box='stp') as sl:
        stp.preview(DB, S.big(os.path.join(TMP, 'mid.xlsx'), products=400, per=20), 'mid.xlsx', sl)
    check(False, 'Opgivet forhåndsvisning stopper')
except gpl.Stopped:
    new = {x for x in set(os.listdir(tempfile.gettempdir())) - before_files if x.startswith(stp._stage_prefix(DB))}
    check(not new, 'Browseren venter ikke længere: læsningen stopper, og mellemlageret fjernes')
check(gpl.progress() == {}, 'Fremdriften er nulstillet')

print('10 Kun tilføjelse (triggere) og hændelsen uden priser')
with sqlite3.connect(DB) as c:
    for sql in ('DELETE FROM gpl_service_map', 'UPDATE gpl_service_map SET price=1', 'DELETE FROM gpl_stp_files', "UPDATE gpl_stp_files SET filename='x'",
                'DELETE FROM gpl_stp_programs', "UPDATE gpl_stp_programs SET name='x'",
                "INSERT INTO gpl_service_map(pid,product,service,level,file_id) VALUES(1,'X','Y','',1)"):
        try:
            c.execute(sql); check(False, f'Afvises: {sql}')
        except sqlite3.DatabaseError:
            check(True, f'Afvises: {sql[:40]}')
    ev = [json.loads(d or '{}') for d, in c.execute("SELECT details FROM activity_log WHERE action='stp_file_imported'")]
check(len(ev) >= 4 and all('serviceprogram' in e and 'koblinger' in e for e in ev), f'Hændelsen stp_file_imported pr. gemt fil ({len(ev)})')
check(not any('14' in json.dumps(e) and 'pris' in json.dumps(e).lower() for e in ev) and all('price' not in e and 'pris' not in e for e in ev),
      'Hændelsen har ingen priser')

print('11 Tabel B – to programmer side om side (ejerens beslutning AFL-I348-1)')
# ny, ren database til tabel B, så antal og "første" passer
DB_MAIN = DB
DB = os.path.abspath('tdb/stp_348_b.db')
for s_ in ('', '-wal', '-shm', '-journal'):
    if os.path.exists(DB + s_):
        os.remove(DB + s_)
app.DB = Path(DB)
app.init()
pv = ccwr_lines.preview(DB, xlsx(LINES), 'unc.xlsx')
ccwr_lines.confirm(DB, pv['token'], 'unc.xlsx', '', 'service')
B1 = f('b1.xlsx', [[S.m('TEST-P1', 'TEST-S1', 'Basis', '$14')]], program='CISCO SERVICES & SUPPORT', date='01-DEC-2026')
pv1, r1 = save(B1, 'Service_to_Product_CSS.xlsx')
check(pv1['program']['situation'] == 'first' and len(r1['programs']) == 1, 'Trin 1: "Første serviceprogram" og ét program efter Gem')
B2 = f('b2.xlsx', [[S.m('TEST-P1', 'TEST-S5', 'Udvidet', '$30'), S.m('TEST-P2', 'TEST-S2', 'Basis', '$20')]], program='TEST-PROGRAM B', date='01-DEC-2026')
pv2 = stp.preview(DB, B2, 'b2.xlsx')
check(pv2['program']['situation'] == 'new' and pv2['others'] == ['CISCO SERVICES & SUPPORT'],
      f'Trin 2: "Nyt serviceprogram – de andre bevares (1: CISCO SERVICES & SUPPORT)" ({pv2["program"]["situation"]}, {pv2["others"]})')
r2 = stp.save(DB, pv2['token'], 'Anna', activity)
check([p['program'] for p in r2['programs']] == ['CISCO SERVICES & SUPPORT', 'TEST-PROGRAM B'], 'Trin 2: to programmer efter Gem (alfabetisk)')
check(maps('TEST-P1') == [('CISCO SERVICES & SUPPORT', 'TEST-S1', 'Basis', '14'), ('TEST-PROGRAM B', 'TEST-S5', 'Udvidet', '30')],
      f'Trin 2: TEST-P1 har to forslag (TEST-S1 og TEST-S5) ({maps("TEST-P1")})')
css_before = [p for p in stp.status(DB)['programs'] if p['program'] == 'CISCO SERVICES & SUPPORT'][0]
B3 = f('cisco_services.xlsx', [[S.m('TEST-P1', 'TEST-S5', 'Udvidet', '$32')]], program='TEST-PROGRAM B', date='15-DEC-2026')
pv3 = stp.preview(DB, B3, 'cisco_services.xlsx')
check(pv3['program']['situation'] == 'replace' and pv3['program']['name'] == 'TEST-PROGRAM B' and pv3['program']['active']['cisco_date'] == '2026-12-01',
      'Trin 3: "Erstatter den aktive fil for TEST-PROGRAM B (Ciscos dato 01-12-2026)" – programmet læses fra filen, ikke filnavnet')
check(stp.cancel(pv3['token'])['cancelled'], 'Trin 3a: Annullér')
check(maps('TEST-P1')[1][3] == '30' and maps('TEST-P2') == [('TEST-PROGRAM B', 'TEST-S2', 'Basis', '20')], 'Trin 3a: B\'s fil fra trin 2 er stadig aktiv (30 USD, TEST-P2 har forslag)')
pv3, r3 = save(B3, 'cisco_services.xlsx')
check(maps('TEST-P1') == [('CISCO SERVICES & SUPPORT', 'TEST-S1', 'Basis', '14'), ('TEST-PROGRAM B', 'TEST-S5', 'Udvidet', '32')] and maps('TEST-P2') == [],
      f'Trin 3b: TEST-S5 = 32 USD, TEST-P2 har intet forslag ({maps("TEST-P1")}, {maps("TEST-P2")})')
css_after = [p for p in stp.status(DB)['programs'] if p['program'] == 'CISCO SERVICES & SUPPORT'][0]
check(css_after == css_before, 'Trin 3b: CISCO SERVICES & SUPPORT er urørt (fil, Ciscos dato, indlæst dato, antal)')
hist = stp.status(DB)['history']
check([(h['program'], h['filename'], h['active']) for h in hist] == [('CISCO SERVICES & SUPPORT', 'Service_to_Product_CSS.xlsx', True),
                                                                   ('TEST-PROGRAM B', 'cisco_services.xlsx', True), ('TEST-PROGRAM B', 'b2.xlsx', False)],
      f'Trin 3b: B\'s fil fra trin 2 ligger i historikken (Erstattet) ({[(h["program"], h["filename"], h["active"]) for h in hist]})')
check(len(stp.status(DB)['programs']) == 2, 'Trin 3b: stadig to programmer')
B4 = f('b4.xlsx', [[S.m('TEST-P1', 'TEST-S1', 'Basis', '$15')]], program='CISCO SERVICES & SUPPORT', date='20-DEC-2026')
save(B4, 'b4.xlsx')
check(maps('TEST-P1') == [('CISCO SERVICES & SUPPORT', 'TEST-S1', 'Basis', '15'), ('TEST-PROGRAM B', 'TEST-S5', 'Udvidet', '32')],
      'Trin 4: kun CISCO SERVICES & SUPPORT skifter fil (TEST-S1 = 15); B er urørt (TEST-S5 = 32)')
n_files = len(stp.status(DB)['history'])
before = dump('gpl_stp_programs', 'gpl_stp_files', 'gpl_service_map')
pv5 = stp.preview(DB, B3, 'cisco_services.xlsx')
check(pv5['program']['situation'] == 'same' and pv5['unchanged'], 'Trin 5: "Filen er den samme som den aktive fil" i forhåndsvisningen')
r5 = stp.save(DB, pv5['token'], 'Anna', activity)
check(r5['unchanged'] and r5['changes'] == 0 and dump('gpl_stp_programs', 'gpl_stp_files', 'gpl_service_map') == before and len(r5['programs']) == 2,
      'Trin 5: Gem kaldt alligevel = 0 ændringer, ingen ny fil, stadig to programmer')
B6 = f('b6.xlsx', [[S.m('TEST-P1', 'TEST-S5', 'Udvidet', '$33')]], program='test-program b ', date='21-DEC-2026')
pv6 = stp.preview(DB, B6, 'b6.xlsx')
check(pv6['program']['situation'] == 'replace' and pv6['program']['name'] == 'TEST-PROGRAM B' and pv6['program']['name_differs']
      and pv6['program']['file_name'] == 'test-program b', 'Trin 6: "test-program b " = samme program som TEST-PROGRAM B (navnet står anderledes)')
r6 = stp.save(DB, pv6['token'], 'Anna', activity)
check(r6['program'] == 'TEST-PROGRAM B' and len(r6['programs']) == 2 and maps('TEST-P1')[1] == ('TEST-PROGRAM B', 'TEST-S5', 'Udvidet', '33'),
      'Trin 6: erstatter B; det viste navn er navnet fra den første fil')
B7 = f('b7.xlsx', [[S.m('TEST-P1', 'TEST-S1', 'Basis', '$15')]], program='CISCO SERVICES & SUPPORT', date='02-DEC-2026')
pv7 = stp.preview(DB, B7, 'b7.xlsx')
check(pv7['program']['older'], 'Ciscos dato ældre end den aktive fils: advarsel (kan stadig gemmes)')
stp.cancel(pv7['token'])

print('12 Tabel C – prisreglen og punkt 1–2')
PC = [S.m('TEST-PC', 'TEST-SVC-A', 'Basis', '$110'), S.m('', 'TEST-SVC-B', 'Basis', '$110'), S.m('', 'TEST-SVC-C', 'Basis', 'N/A'),
      S.m('', 'TEST-SVC-D', 'Basis', 'N/A'), S.m('', 'TEST-SVC-E', 'Basis', '', prod_price='$800'), S.m('', 'TEST-SVC-G', 'Basis', '$110')]
save(f('c_css.xlsx', [PC], program='CISCO SERVICES & SUPPORT', date='22-DEC-2026'), 'c_css.xlsx')
save(f('c_b.xlsx', [[S.m('TEST-PC', 'TEST-SVC-B', 'Basis', '$115'), S.m('TEST-P1', 'TEST-S5', 'Udvidet', '$33')]], program='TEST-PROGRAM B', date='22-DEC-2026'), 'c_b.xlsx')


def sug(product='TEST-PC', qty='3', prices=True):
    r = stp.suggestions(DB, product, qty, prices=prices)
    return r, {(x['program'], x['sku']): x for x in r['rows']}


r, by = sug()
a = by[('CISCO SERVICES & SUPPORT', 'TEST-SVC-A')]
check(a['unit'] == '110' and a['src'] == 'stp' and a['text'] == 'Pris fra Service til produkt' and a['total'] == '330',
      f'Ingen aktiv GPL-liste: 110 USD med teksten; "× 3 enheder" = 330 ({a})')
check(r['gpl'] == {'has': False, 'cisco_date': '', 'imported': ''}, 'Svaret siger, at der ingen aktiv GPL-liste er')
# punkt 1: GPL indlæst NU – de foreslåede service-SKU'er er i brug og gemmes
GF = g('gpl_c.xlsx', [[G.item('TEST-SVC-A', '$120'), G.item('TEST-SVC-D', '$120'), G.item('TEST-SVC-G', '$120'), G.item('TEST-SVC-G', '$125'),
                       G.item('TEST-SVC-H', '$120'), G.item('TEST-SVC-USED', '$9')]])
with sqlite3.connect(DB) as c:
    used = gpl.used_skus(c)
check({'TEST-SVC-A', 'TEST-SVC-B', 'TEST-SVC-C', 'TEST-SVC-D', 'TEST-SVC-E', 'TEST-SVC-G', 'TEST-S5', 'TEST-SVC-USED'} <= used and not {'TEST-SVC-H', 'TEST-S1'} & used,
      'Punkt 1: "SKU\'er i brug" omfatter de foreslåede service-SKU\'er til udækkede enheder (TEST-SVC-H er ikke foreslået, og TEST-S1 er ikke længere i CSS\'s aktive fil)')
gp = gpl.preview(DB, GF, 'gpl_c.xlsx')
gpl.save(DB, gp['token'], 'Anna', activity)
r, by = sug()
x = {k[1]: (v['unit'], v['src'], v['text'], v.get('total')) for k, v in by.items() if k[0] == 'CISCO SERVICES & SUPPORT'}
check(x['TEST-SVC-A'] == ('120', 'gpl', '', '360'), f'GPL 120, Service til produkt 110 → 120 USD (GPL), ingen ekstra tekst ({x["TEST-SVC-A"]})')
check(x['TEST-SVC-B'] == ('110', 'stp', 'Pris fra Service til produkt', '330'), f'Mangler i GPL, Service til produkt 110 → 110 med teksten ({x["TEST-SVC-B"]})')
check(x['TEST-SVC-C'] == (None, None, 'Pris ikke oplyst af Cisco', None), f'Mangler i GPL, serviceprisen N/A → uden beløb, aldrig 0 ({x["TEST-SVC-C"]})')
check(x['TEST-SVC-D'] == ('120', 'gpl', '', '360'), f'GPL 120, serviceprisen N/A → 120 USD (GPL) ({x["TEST-SVC-D"]})')
check(x['TEST-SVC-E'] == (None, None, 'Pris ikke oplyst af Cisco', None), f'Produktpris 800, serviceprisen tom → uden beløb (produktprisen bruges aldrig) ({x["TEST-SVC-E"]})')
check(x['TEST-SVC-G'] == ('110', 'stp', 'Pris fra Service til produkt', '330'), f'Punkt 2: konflikt i GPL (120 og 125) → 110 med teksten ({x["TEST-SVC-G"]})')
bb = by[('TEST-PROGRAM B', 'TEST-SVC-B')]
check((bb['unit'], bb['src']) == ('115', 'stp') and x['TEST-SVC-B'][0] == '110',
      'Samme service-SKU i to programmer (110 og 115), mangler i GPL: hvert forslag viser sit eget programs pris med teksten')
check(r['range'] == ['110', '120'] and r['gpl']['has'], f'Prisspændet tæller både GPL og Service til produkt ({r["range"]})')
# GPL indlæst FØR Service til produkt: TEST-SVC-H kommer først i brug, når B foreslår den
save(f('c_b2.xlsx', [[S.m('TEST-PC', 'TEST-SVC-B', 'Basis', '$115'), S.m('', 'TEST-SVC-H', 'Basis', '$110'), S.m('TEST-P1', 'TEST-S5', 'Udvidet', '$33')]],
       program='TEST-PROGRAM B', date='23-DEC-2026'), 'c_b2.xlsx')
r, by = sug()
h = by[('TEST-PROGRAM B', 'TEST-SVC-H')]
check((h['unit'], h['src'], h['text']) == ('110', 'stp', 'Pris fra Service til produkt'),
      f'GPL indlæst før Service til produkt: 110 med teksten ({h["unit"]}, {h["src"]})')
gp = gpl.preview(DB, GF, 'gpl_c.xlsx')
gpl.save(DB, gp['token'], 'Anna', activity)
r, by = sug()
h = by[('TEST-PROGRAM B', 'TEST-SVC-H')]
check((h['unit'], h['src'], h['text']) == ('120', 'gpl', ''), f'Efter ny GPL-import: 120 USD (GPL) ({h["unit"]}, {h["src"]})')
r1q, by1 = sug(qty='1')
check(all('total' not in v for v in r1q['rows']), 'Antal 1: ingen "× n enheder"')
check(stp.price_rule({'price': Dec('0'), 'conflict': False}, '110') == (Dec('0'), 'gpl'), 'GPL-pris 0 er Ciscos pris (bruges som den er)')
check(stp.price_rule(gpl.LATER, '110') == (Dec('110'), 'stp') and stp.price_rule(None, None) == (None, None), 'Prisreglen: LATER og ingen pris')

print('13 Tabel D – forslagene som data (K5)')
r, _ = sug(qty='3')
order = [(x['program'], x['level'], x['sku']) for x in r['rows']]
want = sorted(order, key=lambda t: (t[0].casefold(), t[1] == '', t[1].casefold()))
check([o[0] for o in order] == [w[0] for w in want], 'Sorteret efter serviceprogram (alfabetisk)')
units = [(x['program'], x['level'], x.get('unit')) for x in r['rows']]
ok = True
for i in range(1, len(units)):
    p0, l0, u0 = units[i - 1]; p1, l1, u1 = units[i]
    if (p0, l0) == (p1, l1) and u0 is None and u1 is not None:
        ok = False
    if (p0, l0) == (p1, l1) and u0 is not None and u1 is not None and Dec(u0) > Dec(u1):
        ok = False
check(ok, 'Inden for niveauet: billigst først, uden pris sidst')
check([p['program'] for p in r['programs']] == ['CISCO SERVICES & SUPPORT', 'TEST-PROGRAM B'] and r['multi'], 'Alle programmer med antal forslag; flere programmer')
check({p['program']: p['count'] for p in r['programs']} == {'CISCO SERVICES & SUPPORT': 6, 'TEST-PROGRAM B': 2}, f'Antal forslag pr. program ({r["programs"]})')
r10 = stp.suggestions(DB, 'TEST-P10', '1', prices=True)
check(r10['state'] == 'notfound' and r10['rows'] == [] and [p['count'] for p in r10['programs']] == [0, 0],
      'TEST-P10 uden kobling: ingen forslag – intet lånes fra TEST-P1 (begge programmer nævnt med 0)')
check(stp.suggestions(DB, '', '1', prices=True)['state'] == 'noproduct', 'Intet produkt-SKU: tilstanden "noproduct"')
check(stp.suggestions(DB, 'N/A', '1', prices=True)['state'] == 'noproduct', 'Tommarkør som produkt-SKU = intet produkt-SKU')
rn, _ = sug(prices=False)
blob = json.dumps(rn)
check(all(not ({'unit', 'src', 'text', 'total'} & set(x)) for x in rn['rows']) and 'range' not in rn and 'gpl' not in rn and 'price_text' not in rn
      and '110' not in blob and '120' not in blob and 'Pris fra' not in blob,
      'Uden Se på Fornyelsesoverblik: SKU og niveau, men ingen priser, ingen pristekst og ingen GPL-oplysning i svaret')
check(len(rn['rows']) == len(r['rows']), 'Samme forslag med og uden priser')
TABLES = ('ccwr_lines', 'gpl_items', 'gpl_lists', 'gpl_service_map', 'gpl_stp_files', 'gpl_stp_programs', 'activity_log')
before = dump(*TABLES)
fr = finder.find(DB, 'FSTPPC')
after = dump(*TABLES)
u = [x for x in fr['ccwr'] if x['category'] == 'uncovered']
check(len(u) == 1 and u[0]['stp'] == {'state': 'ok', 'count': 8, 'programs': 2, 'product': 'TEST-PC'} and u[0]['quantity'] == '3',
      f'Find enhed: den udækkede enhed får sammendraget (8 forslag i 2 programmer) og antal 3 – uden priser ({u[0].get("stp") if u else None})')
stp.suggestions(DB, 'TEST-PC', '3', prices=True)
check(dump(*TABLES) == after == before, 'Intet skrives: CCW-R-linjerne, prislisterne, Service til produkt og loggen er uændrede')
with sqlite3.connect(DB) as c:
    svc_sku = c.execute("SELECT COALESCE(service_sku,''),category FROM ccwr_lines WHERE serial='FSTPPC'").fetchone()
check(svc_sku == ('', 'uncovered'), 'Enheden er stadig udækket med tom Service SKU')
with sqlite3.connect(DB) as c:   # CCW-R indlæser ikke en udækket enhed uden produkt – sammendraget klarer alligevel en tom værdi
    check(stp.summary(c, '')['state'] == 'noproduct' and stp.summary(c, '-')['state'] == 'noproduct', 'Sammendraget: tomt produkt-SKU = "noproduct"')
f10 = finder.find(DB, 'FSTPP10')['ccwr']
check(f10 and f10[0]['stp']['state'] == 'notfound', 'Find enhed: produkt uden kobling = "notfound"')
fs = finder.find(DB, 'FSVC')['ccwr']
check(fs and all('stp' not in x for x in fs), 'Servicelinjer får intet serviceforslag')
cov = stp.status(DB)['coverage']
check(cov['units'] == 4 and cov['before'] == 2, f'Dækning i kassen: 2 af 4 udækkede enheder (TEST-P1 og TEST-PC; TEST-P2 mistede sit forslag i trin 3) ({cov})')

print('14 K7: aldrig til kunder')
import portal
src = open('portal.py', encoding='utf-8').read() + open('app.py', encoding='utf-8').read().split('def list_columns')[1][:4000]
check('gpl_service_map' not in src and 'stp.' not in open('portal.py', encoding='utf-8').read(), 'Kundeportalen læser aldrig Service til produkt')
for mod in ('kam.py', 'navision.py', 'quote_sync.py', 'export.py'):
    if os.path.exists(mod):
        check('stp' not in open(mod, encoding='utf-8').read().replace('stop', ''), f'{mod} bruger ikke Service til produkt')

if BIG:
    print('15 Stor fil (ca. 1,6 mio. koblinger, 2 faner)')
    DBB = os.path.abspath('tdb/stp_348_big.db')
    for s_ in ('', '-wal', '-shm', '-journal'):
        if os.path.exists(DBB + s_):
            os.remove(DBB + s_)
    app.DB = Path(DBB)
    app.init()
    DB = DBB
    size0 = os.path.getsize(DBB)
    t0 = time.time()
    bigf = S.big(os.path.join(TMP, 'big.xlsx'))
    print(f'     filen: {os.path.getsize(bigf) / 1e6:.0f} MB, skrevet på {time.time() - t0:.0f} s')
    import resource
    t0 = time.time()
    pb = stp.preview(DB, bigf, 'big.xlsx')
    t_prev = time.time() - t0
    t0 = time.time()
    rb = stp.save(DB, pb['token'], 'Anna', activity)
    t_save = time.time() - t0
    size1 = os.path.getsize(DBB)
    rss = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss / 1024
    print(f'     forhåndsvisning {t_prev:.0f} s · gem {t_save:.0f} s · databasen +{(size1 - size0) / 1e6:.0f} MB · højeste hukommelse {rss:.0f} MB')
    check(pb['counts']['mappings'] == 26_000 * 62 and pb['counts']['products'] == 26_000, f'Alle koblinger læst ({pb["counts"]["mappings"]})')
    check(rb['changes'] == 26_000 * 62, 'Første fil: alle koblinger gemt')
    with sqlite3.connect(DB) as c:
        got = stp.mappings(c, 'TST-PRD-000123')
    check(len(got) == 62, f'Opslag for ét produkt: 62 forslag ({len(got)})')
    t0 = time.time()
    with sqlite3.connect(DB) as c:
        for i in range(200):
            stp.mappings(c, f'TST-PRD-{i * 97:06d}')
    print(f'     200 opslag: {(time.time() - t0) * 1000:.0f} ms')
    # samme program igen med samme indhold, men ny dato: 0 ændringer i koblingerne, kun en ny filrække
    big2 = S.write(os.path.join(TMP, 'big2.xlsx'), [list(S.m(f'TST-PRD-{p:06d}', f'CON-TST-{p:06d}-{j:02d}', f'TEST LEVEL {(p * 7 + j) % 300:03d}',
                                                         'Not Available' if (p + j) % 41 == 0 else f'${(p % 997) * 1.5 + j + 0.95:.2f}')
                                                    for p in range(26_000) for j in range(62))], program='TEST SERVICES & SUPPORT', date='01-JAN-2027')
    t0 = time.time()
    pb2 = stp.preview(DB, big2, 'big2.xlsx')
    rb2 = stp.save(DB, pb2['token'], 'Anna', activity)
    size2 = os.path.getsize(DBB)
    print(f'     samme indhold igen (ny dato): {time.time() - t0:.0f} s · {rb2["changes"]} ændringer · databasen +{(size2 - size1) / 1e6:.1f} MB')
    check(rb2['changes'] == 0 and pb2['program']['situation'] == 'replace', 'En ny fil med samme koblinger gemmer kun ændringerne (0)')
    check(t_prev < 600 and t_save < 600, 'Forhåndsvisning og gem på under 10 minutter hver')

print()
print('ALLE TESTS OK' if not fails else f'{len(fails)} FEJL:\n  ' + '\n  '.join(fails))
sys.exit(1 if fails else 0)
