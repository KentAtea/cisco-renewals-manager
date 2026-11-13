"""#261 (v1.61.0): takeover-muligheder tæller ikke, og deres maskerede kunde-ID/GU bruges aldrig
(uden server, isoleret testdatabase, kun opdigtede data).

Ejerens beslutning 5 på #255, klargøringen 12-11-2026 (issuecomment-6818186270) og designspec'en (issuecomment-6819142913) med
Project Managers stillingtagen til afsnit 11. Facit er skrevet i hånden herunder – det beregnes ikke med de funktioner, der testes.

Linjer (alle udløber i samme Cisco-kvartal, instans 26110nn; "Potential Takeover" = Yes på T-rækkerne):
  L1  TESTKUNDE ALFA A/S, konto 2611, PMC-ansvarlig Anna                     -> tæller
  L2  TESTKUNDE ALFA A/S, konto 2611, ikke i PMC                             -> tæller, ansvarlig Anna via "Samme Cisco-konto"
  T4  takeover, konto 2611 (samme ID som en almindelig række), PMC-ansvarlig Bo  -> tæller ikke; er IKKE kilde for L2
  T5  takeover, konto 2611, PMC-ansvarlig Bo                                  -> (talte de med, ville Bo vinde 2–1 på L2)
  T1  takeover, maskeret konto 900000023 "TESTKUNDE DELTA A/S", PMC-ansvarlig Bo, PMC-status og -kommentar
      -> tæller ikke; PMC-koblingen bevares (I PMC, status, kommentar, ansvarlig) og PMC-rækken bliver ikke "Kun i PMC"
  T2  takeover, maskeret konto 900000023 "TESTKUNDE EPSILON A/S" (samme ID, andet kundenavn), ikke i PMC
      -> ingen ansvarlig (ikke Bo via "Samme Cisco-konto")
  L3  TESTKUNDE GAMMA A/S, konto 2612, PMC-ansvarlig Carl                     -> tæller
  L4  TESTKUNDE GAMMA A/S, konto 2612, ikke i PMC                             -> tæller, Carl via "Samme Cisco-konto" (ID'et bruges dér)
  T3  takeover, konto 2612 (samme ID som L3/L4), ikke i PMC                   -> ingen ansvarlig (er IKKE modtager)
  Subscription Sub0026101 på konto 2611 (E4).
Kundekort: debitor D100 (gemt placering af den maskerede konto 900000023 – fx fra Kundematch) og D200 (placering af konto 2612).
Kør fra repo-roden: python tests/takeover_261_test.py
"""
import os, sys, io, sqlite3, datetime, json
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
sys.path.insert(0, os.path.abspath('tests'))
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, users, activity, home, fun, period_status, recon, kundekort, owner_rules, portal, subscriptions
import kk_seed

os.makedirs('tdb', exist_ok=True)
DB = os.path.abspath('tdb/takeover_261.db')
fails = []


def check(ok, msg):
    print(('  OK   ' if ok else '  FEJL ') + msg, flush=True)
    if not ok:
        fails.append(msg)


print('0  Genkendelse (recon.is_takeover / classify)')
for v, want in (('Yes', True), (' yes ', True), ('YES', True), ('Y', True), ('Ja', True), ('No', False), ('', False), (None, False), ('-', False)):
    check(recon.is_takeover(v) is want, f'"Potential Takeover" = {v!r} -> {want}')
check('takeover' not in recon.COUNTS and 'takeover' not in period_status.LINE_RULES and 'takeover' not in renewal.NOOWNER_RULES,
      'Reglen takeover står hverken i COUNTS, LINE_RULES eller NOOWNER_RULES')
check(recon.LABELS['takeover'] == 'Takeover-mulighed', 'Kolonnen Regel / eksport: "Takeover-mulighed"')

T = datetime.date.today()
D = datetime.timedelta
Q = home._quarter(T + D(45))
QS, QE = home._quarter_bounds(Q)
first = max(QS, T + D(5))
END = {n: first + D(n) for n in range(1, 13)}
assert all(QS <= d <= QE for d in END.values()), 'testdatoerne skal ligge i ét kvartal'
INST = lambda n: str(2611000 + n)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
assert 'Potential Takeover' in HDR and 'End Customer GU' in HDR
F = lambda d: d.strftime('%d-%b-%Y')
PT = 'Potential Takeover'
A = {'End Customer ID': '2611', 'End Customer Name': 'TESTKUNDE ALFA A/S', 'End Customer GU': 'GU2611', 'End Customer GU Name': 'TESTKUNDE ALFA'}
G = {'End Customer ID': '2612', 'End Customer Name': 'TESTKUNDE GAMMA A/S', 'End Customer GU': 'GU2612', 'End Customer GU Name': 'TESTKUNDE GAMMA'}
MASK = '900000023'
M = {'End Customer ID': MASK, 'End Customer GU': 'GU900000023', 'End Customer GU Name': 'MASKERET'}
TK = {PT: 'Yes', 'Subscription ID/Contract Number': '', 'Status': ''}   # som i #255 fund 5: ingen kontrakt eller status


def svc(n, base, **kw):
    d = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9261%04d' % n, 'Status': 'ACTIVE',
         'End Date': F(END[n]), 'Start Date': F(END[n] - D(364)), 'PAK/Serial Number': 'FTKO%04d' % n, 'Instance Number': INST(n),
         'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
    d.update(base)
    d.update(kw)
    return d


SERVICES = [
    svc(1, A), svc(2, A), svc(4, A, **TK), svc(5, A, **TK),
    svc(11, M, **TK, **{'End Customer Name': 'TESTKUNDE DELTA A/S'}),
    svc(12, M, **TK, **{'End Customer Name': 'TESTKUNDE EPSILON A/S'}),
    svc(3, G), svc(6, G), svc(7, G, **TK),
]
L = {'L1': 1, 'L2': 2, 'T4': 4, 'T5': 5, 'T1': 11, 'T2': 12, 'L3': 3, 'L4': 6, 'T3': 7}
SUBS = [{'Product /Offer Name': 'Cisco Networking Subscription', 'Description': 'Cisco Networking Subscription',
         'Subscription ID/Contract Number': 'Sub0026101', 'Status': 'ACTIVE', 'End Date': F(END[10]), 'Start Date': F(END[10] - D(1094)),
         'Renewal Date': F(END[10] + D(1)), 'End Customer ID': '2611', 'End Customer Name': 'TESTKUNDE ALFA A/S', 'Quantity': '1'}]


def xlsx(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, r in enumerate(rows):
        ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
    wb.close()
    return b.getvalue()


def imp(rows, name, cat):
    p = ccwr_lines.preview(DB, xlsx(rows), name)
    ccwr_lines.confirm(DB, p['token'], name, '', cat)


def rows_by():
    rs = renewal.search(DB, {'q': 'TESTKUNDE', 'limit': '500'})['rows']
    return {k: next(r for r in rs if r['instance'] == INST(n)) for k, n in L.items()}


def written():
    with sqlite3.connect(DB) as c:
        return (sorted(c.execute("SELECT instance,customer_status,comment FROM pmc_rows").fetchall()),
                sorted(c.execute("SELECT ident,customer_status,comment FROM renewal_edits").fetchall()),
                c.execute('SELECT COUNT(*) FROM period_history').fetchone()[0])


for s in ('', '-wal', '-shm', '-journal'):
    if os.path.exists(DB + s):
        os.remove(DB + s)
app.DB = Path(DB)
app.init()
with sqlite3.connect(DB) as c:
    ids = {r[1]: r[0] for r in c.execute('SELECT id,display_name FROM employees')}
    users.set_access(c, '', ids['Anna'], ['renewal', 'subs'], True)
imp(SERVICES, 'svc.xlsx', 'service')
imp(SUBS, 'subs.xlsx', 'subscription')
PMC_OWNER = {1: 'Anna', 4: 'Bo', 5: 'Bo', 11: 'Bo', 3: 'Carl'}
pmc.save_import(DB, 'pmc.xlsx', [{'row_number': n, 'customer': 'PMC-kunde', 'product': 'C9300-48P', 'serial': 'FTKO%04d' % n, 'instance': INST(n),
                                  'service': 'SNT', 'expiry': END[n].strftime('%d-%m-%Y'), 'owner': o,
                                  'customer_status': 'Afventer kunden' if n == 11 else '', 'comment': 'PMC-kommentar T1' if n == 11 else '',
                                  'opportunity': str(1000 * n), 'selection': 'Tilvalgt', 'offer': ''}
                                 for n, o in PMC_OWNER.items()], {}, {})
kk_seed.place(DB, {'D100': ('TESTKUNDE DELTA DEBITOR A/S', [MASK]), 'D200': ('TESTKUNDE GAMMA DEBITOR A/S', ['2612'])})
renewal.rebuild(DB, force=True)
activity.set_context('Anna', 'testprofil')
w0 = written()

print('1  Reglen og listen "Takeover-muligheder" (krav 1–2)')
by = rows_by()
rule = {k: r['rule'] for k, r in by.items()}
check(all(rule[k] == 'takeover' for k in ('T1', 'T2', 'T3', 'T4', 'T5')) and all(rule[k] == 'active' for k in ('L1', 'L2', 'L3', 'L4')),
      f'Takeover-rækkerne har reglen takeover, de øvrige active ({rule})')
check([k for k, r in by.items() if r['counts']] == ['L1', 'L2', 'L3', 'L4'], 'Kun L1–L4 tæller med')
check(all(by[k]['rule_label'] == 'Takeover-mulighed' for k in ('T1', 'T2')), 'Kolonnen Regel: "Takeover-mulighed"')
kat = sorted(r['instance'] for r in renewal.search(DB, {'view': 'takeover', 'limit': '50'})['rows'])
check(kat == sorted(INST(L[k]) for k in ('T1', 'T2', 'T3', 'T4', 'T5')), f'Kategori "Takeover-muligheder" = de fem takeover-rækker ({len(kat)})')
with sqlite3.connect(DB) as c:
    vc = renewal.view_counts(c)
check(vc['takeover'] == len(kat) == 5, f'Kategoriens antal = listen ({vc["takeover"]})')
std = {r['instance'] for r in renewal.search(DB, {'limit': '500'})['rows']}
check(std == {INST(L[k]) for k in ('L1', 'L2', 'L3', 'L4')}, 'Fornyelsesoverblikkets standardliste viser kun L1–L4')
s3 = sorted(r['rule'] for r in renewal.search(DB, {'q': 'TESTKUNDE GAMMA', 'limit': '50'})['rows'])
check(s3 == ['active', 'active', 'takeover'], f'Søgning finder stadig takeover-rækken (samme ID som en almindelig række) ({s3})')
check(by['T1']['in_pmc'] == 'instance' and by['T1']['customer_status'] == 'Afventer kunden' and by['T1']['comment'] == 'PMC-kommentar T1'
      and by['T1']['owner'] == 'Bo', 'Krav 2/klargøring 2: T1 beholder PMC-koblingen (I PMC, status, kommentar og ansvarlig)')
with sqlite3.connect(DB) as c:
    po = c.execute("SELECT COUNT(*) FROM renewal_rows WHERE src='pmc'").fetchone()[0]
check(po == 0, 'PMC-rækkerne bag takeover-linjerne bliver ikke "Kun i PMC"')
check(written() == w0, 'Krav 6: intet skrevet ved ombygning og aflæsning (PMC-arket, rettelser, periodehistorik)')

print('2  Samme tal overalt (krav 1)')
p = period_status.window(DB, [(QS.isoformat(), QE.isoformat())], 'line', show_declined=True)['stats']
check(p['basis'] == 4, f'Status i kvartalet / periodekort: grundlag 4 ({p["basis"]})')
wl = sorted(x['instance'] for x in renewal.work_lines(DB) if x.get('period') != 'tidligere')
check(wl == sorted(INST(L[k]) for k in ('L1', 'L2', 'L3', 'L4')), f'Min uge (work_lines) = de 4 fornyelser ({len(wl)})')
f = fun.compute(DB, '', renewal.work_lines(DB), T, [Q], [home._quarter_bounds(Q)])
check(f['team']['lines'] == 4, f'Konkurrencen: teamets grundlag 4 linjer ({f["team"]["lines"]})')
nn = renewal.noowner_counts(DB)['service']['with']
check(nn == 0, f'Uden serviceansvarlig: takeover-linjer uden ansvarlig (T2, T3) tæller ikke ({nn})')
with sqlite3.connect(DB) as c:
    ud = c.execute("SELECT COUNT(*) FROM renewal_rows WHERE src='cisco' AND minor=0 AND counts=1 AND COALESCE(deb_no,'')=''").fetchone()[0]
check(ud == 2, f'Min uges "Uden debitor": kun L1 og L2 – ingen takeover-linjer ({ud})')
st = kundekort.struktur(DB)
check(st['lines_without_debitor'] == 2, f'Kundestruktur: linjer uden debitor tæller ikke takeover-linjer ({st["lines_without_debitor"]})')

print('3  Ansvarlig – trin "Samme Cisco-konto" (krav 3)')
check(by['L2']['owner'] == 'Anna' and by['L2']['owner_src'] == 'Samme Cisco-konto',
      f'L2 får Anna via sin konto – takeover-rækkerne T4/T5 (Bo) er ikke kilde ({by["L2"]["owner"]}, {by["L2"]["owner_src"]})')
check(by['T2']['owner'] == '' and by['T2']['owner_src'] == '', f'T2 (maskeret ID, andet kundenavn) får ikke Bo fra T1 ({by["T2"]["owner"]!r})')
check(by['T3']['owner'] == '' and by['T3']['owner_src'] == '', f'T3 (samme ID som L3/L4) er ikke modtager ({by["T3"]["owner"]!r})')
check(by['L4']['owner'] == 'Carl' and by['L4']['owner_src'] == 'Samme Cisco-konto', 'Samme ID på en almindelig række bruges dér som før (L4 = Carl)')
check(by['L1']['owner'] == 'Anna' and by['L3']['owner'] == 'Carl' and by['T4']['owner'] == 'Bo', 'Ansvarlig fra PMC-arket er uændret')
with sqlite3.connect(DB) as c:
    acc = dict(c.execute("SELECT instance,acc_id FROM renewal_rows WHERE src='cisco'").fetchall())
    cid = dict(c.execute("SELECT instance,customer_id FROM renewal_rows WHERE src='cisco'").fetchall())
check(acc[INST(L['T1'])] == '' and acc[INST(L['T3'])] == '' and acc[INST(L['L3'])] == '2612', 'acc_id er tom for takeover-rækker')
check(cid[INST(L['T1'])] == MASK and cid[INST(L['T3'])] == '2612', 'Ciscos kunde-ID vises uændret (customer_id)')

print('4  Uden debitor og placering af Cisco-konto (krav 3)')
check(by['L3']['deb_no'] == 'D200' if 'deb_no' in by['L3'] else True, 'L3 har debitoren fra kontoens placering')
with sqlite3.connect(DB) as c:
    deb = dict(c.execute("SELECT instance,COALESCE(deb_no,'') FROM renewal_rows WHERE src='cisco'").fetchall())
check(deb[INST(L['L3'])] == 'D200' and deb[INST(L['L4'])] == 'D200', 'Placeringen af konto 2612 giver L3/L4 debitoren D200')
check(deb[INST(L['T3'])] == '' and deb[INST(L['T1'])] == '' and deb[INST(L['T2'])] == '',
      'Placeringer giver aldrig en takeover-række en debitor (T3 på blandet konto, T1/T2 på maskeret konto)')
u = kundekort.uden_debitor(DB)
ua = sorted(a['customer_id'] for a in u['accounts'])
check(ua == ['2611'] and u['lines'] == 2, f'Fanen Uden debitor: kun konto 2611 (2 linjer) – ikke den maskerede konto ({ua}, {u["lines"]})')
pl = {x['customer_id']: x['takeover_only'] for x in u['placed']}
check(pl == {MASK: True, '2612': False}, f'Gemte placeringer: den maskerede markeres "kun takeover-linjer", den blandede ikke ({pl})')
cd = kundekort.card_detail(DB, 'D100')
placed = [x for r in cd['rows'] for x in r['placed']]
check(len(placed) == 1 and placed[0]['takeover_only'] and placed[0]['customer_id'] == MASK and placed[0]['name'],
      'Kundekortet viser placeringen med "Gælder ikke – kun takeover-linjer" (intet slettet)')
check(cd['lines'] == 0 and cd['stats']['service'] == 0, 'Kundekortet D100: ingen linjer (placeringen giver ingen linjer en debitor)')
try:
    kundekort.act(DB, {'action': 'place_account', 'customer_id': MASK, 'debitor': 'D200'}, 'Anna')
    check(False, 'En konto, der kun står på takeover-rækker, kan ikke placeres')
except ValueError as e:
    check(str(e) == kundekort.TAKEOVER_ONLY_TEXT, f'En konto, der kun står på takeover-rækker, kan ikke placeres ("{e}")')
r = kundekort.act(DB, {'action': 'place_account', 'customer_id': '2611', 'debitor': 'D200'}, 'Anna')
check(r.get('ok'), 'En almindelig konto kan placeres som før')
r = kundekort.act(DB, {'action': 'undo', 'op': r['op']}, 'Anna')
check(r.get('ok'), 'Placeringen kan fortrydes som før')
with sqlite3.connect(DB) as c:
    left = c.execute('SELECT COUNT(*) FROM kk_acc_places WHERE customer_id=?', (MASK,)).fetchone()[0]
check(left == 1, 'Den gemte placering af den maskerede konto er ikke slettet')
check(kundekort.takeover_only(sqlite3.connect(DB), [MASK, '2612', '2611', 'ukendt']) == {MASK}, 'takeover_only: kun den maskerede konto')

print('5  Kundekortets nøgletal "Linjer" og "Åbne" (krav 1, PM afsnit 11.2)')
cd2 = kundekort.card_detail(DB, 'D200')
check(cd2['lines'] == 2 and cd2['open'] == 2 and cd2['stats']['service'] == 2, f'D200: Linjer 2 og Åbne 2 (L3, L4) ({cd2["lines"]}, {cd2["open"]})')
# En takeover-linje med debitor (fx via QS) tæller heller ikke i "Linjer" – simuleret direkte i det byggede overblik
with sqlite3.connect(DB) as c:
    c.execute("UPDATE renewal_rows SET deb_no='D200',card_key='D200' WHERE instance=?", (INST(L['T3']),))
cd3 = kundekort.card_detail(DB, 'D200')
check(cd3['lines'] == 2 and cd3['open'] == 2 and cd3['stats']['service'] == 2,
      f'En takeover-linje med debitor tæller ikke i "Linjer"/"Åbne" ({cd3["lines"]}, {cd3["open"]}, {cd3["stats"]["service"]})')

print('6  Aftaleplacering ud fra Cisco-kontoens linjer (E4, krav 3)')
with sqlite3.connect(DB) as c:
    # takeover-rækkerne T4/T5 på aftalens konto 2611 får (simuleret) en debitor; L1/L2 har ingen
    c.execute("UPDATE renewal_rows SET deb_no='D100',card_key='D100' WHERE instance IN (?,?)", (INST(L['T4']), INST(L['T5'])))
    sx = kundekort.subs(c)
x = sx.get('Sub0026101')
check(x and x['how'] == 'unsure' and x['koncern'] == '' and x['reason'] == 'no_debitor' and x['suggest_debitor'] == '',
      f'Aftalen placeres ikke automatisk (eller foreslås) ud fra takeover-rækkerne ({x and (x["how"], x["koncern"], x["reason"])})')
with sqlite3.connect(DB) as c:
    c.execute("UPDATE renewal_rows SET deb_no='D100',card_key='D100' WHERE instance=?", (INST(L['L1']),))
    x = kundekort.subs(c).get('Sub0026101')
check(x and x['how'] == 'auto' and x['koncern'] == 'D100', 'Med en almindelig linje med debitor placeres aftalen automatisk som før')
renewal.rebuild(DB, force=True)   # tilbage til det rigtige overblik

print('7  Ret serviceansvarlig med "Cisco-konto" (#229, krav 3)')
by = rows_by()
with sqlite3.connect(DB) as c:
    try:
        owner_rules.plan(c, DB, {'rid': by['T2']['rid'], 'action': 'set', 'owner': 'Carl'})
        check(False, 'Cisco-konto tilbydes ikke for en takeover-linje uden debitor')
    except ValueError as e:
        check(str(e) == owner_rules.TAKEOVER_TEXT, 'Cisco-konto tilbydes ikke for en takeover-linje uden debitor')
    try:
        owner_rules.plan(c, DB, {'customer_id': MASK, 'action': 'set', 'owner': 'Carl'})
        check(False, 'En regel kan ikke sættes på et konto-ID, der kun står på takeover-rækker')
    except ValueError:
        check(True, 'En regel kan ikke sættes på et konto-ID, der kun står på takeover-rækker')
    pg = owner_rules.plan(c, DB, {'rid': by['L4']['rid'], 'scope': 'account', 'action': 'set', 'owner': 'Anna'})
check(pg['total'] == 2 and pg['takeover_same'] == 1 and pg['change']['n'] == 2,
      f'Kontoregel på den blandede konto: kun L3/L4 regnes med, "1 takeover-linje ændres ikke" ({pg["total"]}, {pg["takeover_same"]}, {pg["change"]["n"]})')
owner_rules.save(DB, {'rid': by['L4']['rid'], 'scope': 'account', 'action': 'set', 'owner': 'Anna', 'key_check': pg['key_check']}, 'Anna')
by = rows_by()
check(by['L3']['owner'] == 'Anna' and by['L4']['owner'] == 'Anna' and by['L4']['owner_src'] == owner_rules.SRC, 'Reglen gælder L3/L4')
check(by['T3']['owner'] == '' and by['T3']['owner_src'] == '', 'Reglen gælder aldrig takeover-rækken T3 (heller ikke efter ombygning)')
renewal.rebuild(DB, force=True)
check(rows_by()['T3']['owner'] == '', 'Efter fuld ombygning: T3 stadig uden ansvarlig')
# En gemt regel på et maskeret konto-ID (fra før #261) er uden virkning og kan fjernes – intet slettes
now = datetime.datetime.now().isoformat(timespec='seconds')
with sqlite3.connect(DB) as c:
    c.execute("INSERT INTO owner_rules(scope,key,owner,name,set_at,set_by) VALUES('account',?,?,?,?,?)", (MASK, 'Carl', 'TESTKUNDE DELTA A/S', now, 'Anna'))
renewal.rebuild(DB, force=True)
by = rows_by()
check(by['T1']['owner'] == 'Bo' and by['T1']['owner_src'] == 'PMC' and by['T2']['owner'] == '',
      f'Gemt kontoregel på det maskerede ID ændrer ingen linjer ({by["T1"]["owner"]}, {by["T2"]["owner"]!r})')
with sqlite3.connect(DB) as c:
    pa = owner_rules.plan(c, DB, {'rid': by['T2']['rid'], 'action': 'auto'})
check(pa['takeover_only'] and pa['total'] == 0 and [(a['account'], a['active'], a.get('takeover_only')) for a in pa['account_rules']] == [(MASK, False, True)],
      'Vinduet viser reglen som "Gælder ikke – kun takeover-linjer" og kan fjerne den')
owner_rules.save(DB, {'rid': by['T2']['rid'], 'action': 'auto', 'key_check': pa['key_check']}, 'Anna')
with sqlite3.connect(DB) as c:
    rr = c.execute("SELECT removed_at IS NOT NULL FROM owner_rules WHERE scope='account' AND key=?", (MASK,)).fetchall()
    ev = c.execute("SELECT COUNT(*) FROM activity_log WHERE action='owner_rule_removed'").fetchone()[0]
check(rr == [(1,)] and ev == 1, 'Reglen markeres fjernet (ikke slettet) og logges')
# Takeover-linje med debitor: koncernens regel gælder (Hele koncernen / Kun debitor tilbydes som i dag); en død kontoregel vises
with sqlite3.connect(DB) as c:
    c.execute("INSERT INTO owner_rules(scope,key,owner,name,set_at,set_by) VALUES('account',?,?,?,?,?)", (MASK, 'Carl', 'TESTKUNDE DELTA A/S', now, 'Anna'))
    c.execute("UPDATE renewal_rows SET deb_no='D100',card_key='D100',deb_row='D100' WHERE instance=?", (INST(L['T2']),))
    pk = owner_rules.plan(c, DB, {'rid': by['T2']['rid'], 'scope': 'koncern', 'action': 'set', 'owner': 'Carl'})
    try:
        owner_rules.plan(c, DB, {'rid': by['T2']['rid'], 'scope': 'account', 'action': 'set', 'owner': 'Carl'})
        check(False, '"Cisco-konto" tilbydes ikke for en takeover-linje med debitor')
    except ValueError:
        check(True, '"Cisco-konto" tilbydes ikke for en takeover-linje med debitor')
check(pk['scope'] == 'koncern' and pk['change']['n'] == 1 and any(a.get('takeover_only') for a in pk['account_rules']),
      'Takeover-linje med debitor: Hele koncernen virker, og den døde kontoregel vises "Gælder ikke"')
renewal.rebuild(DB, force=True)


print('7b Review AFL-312-2: "Brug automatisk" fjerner en kontoregel fra et koncernområde – kontoens øvrige linjer regnes med')
# Konto 2611 står på to koncerner: L1 under D300 og L2 under D400 (simuleret debitor fra QS). En kontoregel (Carl) gælder begge.
kk_seed.place(DB, {'D300': ('TESTKUNDE ALFA ØST A/S', []), 'D400': ('TESTKUNDE ALFA VEST A/S', [])})
renewal.rebuild(DB, force=True)
by = rows_by()
with sqlite3.connect(DB) as c:
    c.execute("UPDATE renewal_rows SET deb_no='D300',card_key='D300',deb_row='D300' WHERE rid=?", (by['L1']['rid'],))
    c.execute("UPDATE renewal_rows SET deb_no='D400',card_key='D400',deb_row='D400' WHERE rid=?", (by['L2']['rid'],))
    c.execute("INSERT INTO owner_rules(scope,key,owner,name,set_at,set_by) VALUES('account','2611','Carl','TESTKUNDE ALFA A/S',?,'Anna')", (now,))
    owner_rules.apply_table(c)
by = rows_by()
check(by['L1']['owner'] == 'Carl' and by['L2']['owner'] == 'Carl' and by['L1']['owner_src'] == owner_rules.SRC,
      'Kontoreglen gælder linjerne under begge koncerner')
check(by['T4']['owner'] == 'Bo' and by['T5']['owner'] == 'Bo', 'Kontoreglen gælder ikke takeover-rækkerne på samme konto')
with sqlite3.connect(DB) as c:
    pr = owner_rules.plan(c, DB, {'rid': by['L1']['rid'], 'scope': 'koncern', 'action': 'auto'})
check(pr['scope'] == 'koncern' and [a['account'] for a in pr['account_rules'] if a['active']] == ['2611'],
      'Vinduet for koncernen D300 viser kontoreglen som aktiv og kan fjerne den')
check(pr['total'] == 2 and sorted(pr['change']['rids']) == sorted([by['L1']['rid'], by['L2']['rid']]) and pr['change']['n'] == 2,
      f'Forhåndsvisningen medtager kontoens linje under den anden koncern (D400) ({pr["total"]}, {pr["change"]["n"]})')
check(sorted(x['rid'] for x in pr['lines']) == sorted([by['L1']['rid'], by['L2']['rid']]), 'Linjelisten = begge linjer')
res = owner_rules.save(DB, {'rid': by['L1']['rid'], 'scope': 'koncern', 'action': 'auto', 'key_check': pr['key_check']}, 'Anna')
check(sorted(res['rids']) == sorted(pr['change']['rids']) and res['changed'] == pr['change']['n'], 'Gem ændrer præcis de linjer, forhåndsvisningen viste')
by = rows_by()
check(by['L1']['owner_src'] != owner_rules.SRC and by['L2']['owner_src'] != owner_rules.SRC,
      f'Efter gem er ingen af linjerne "Sat manuelt" ({by["L1"]["owner_src"]}, {by["L2"]["owner_src"]})')
with sqlite3.connect(DB) as c:
    ev = c.execute("SELECT details FROM activity_log WHERE action='owner_rule_removed' ORDER BY id DESC LIMIT 1").fetchone()[0]
check(json.loads(ev)['lines'] == 2, 'Aktivitetsloggen registrerer 2 ændrede linjer')
renewal.rebuild(DB, force=True)

print('8  Kundeportalen (krav 3)')
with sqlite3.connect(DB) as c:
    portal.setup(c)
    ga = portal.gu_accounts(c, 'GU900000023')
    check(ga == [], f'Det maskerede GU giver ingen konti, der kan tildeles ({ga})')
    gg = [(a['account'], a['assignable']) for a in portal.gu_accounts(c, 'GU2612')]
    check(gg == [('2612', True)], f'Blandet konto kan tildeles som før ({gg})')
    uid = portal.create_user(c, 'Anna', 'Kunde Test', 'kunde@example.com', 'GU2612')
    pv = portal.preview_grants(c, uid, ['2612', MASK])
    check([x['account'] for x in pv['problems']] == [MASK] and 'takeover' in pv['problems'][0]['problem'],
          f'Den maskerede konto kan ikke tildeles ({pv["problems"]})')
    c.execute("INSERT INTO portal_grants(user_id,account,gu_at_grant,granted,granted_by,reason) VALUES(?,?,?,?,?,?)", (uid, '2612', 'GU2612', now, 'Anna', 'test'))
    c.execute("INSERT INTO portal_grants(user_id,account,gu_at_grant,granted,granted_by,reason) VALUES(?,?,?,?,?,?)", (uid, MASK, 'GU900000023', now, 'Anna', 'gammel'))
    gs = {g['account']: g['state'] for g in portal.grants(c, uid)}
    check(gs == {'2612': 'ok', MASK: 'takeover'}, f'En gemt tildeling på den maskerede konto står "I bero" ({gs})')
    check(portal.allowed_accounts(c, uid) == ['2612'], 'allowed_accounts: kun den almindelige konto')
    v = portal.view(c, uid)
    vi = sorted(d['instance'] for d in v['devices'])
    check(vi == sorted([INST(L['L3']), INST(L['L4'])]), f'Kunden ser aldrig takeover-rækken T3 ({vi})')
    ov = portal.overview(c, 'GU2612')
    oi = sorted(d['instance'] for d in ov.get('rows', ov.get('lines', [])))
    check(INST(L['T3']) not in oi and INST(L['L3']) in oi, f'"Log ind i kundeportal": ingen takeover-række ({oi})')
    check(portal.preview_accounts(c, 'GU900000023') == [], 'Forhåndsvisningen: det maskerede GU har ingen konti')

print('9  Overblik fra en ældre udgave bygges om én gang')
with sqlite3.connect(DB) as c:
    fp = c.execute("SELECT v FROM renewal_meta WHERE k='fp'").fetchone()[0]
check(int(fp.split('|')[0][1:]) >= 20, f'Kontrolnøglen har regelversion v20 eller nyere ({fp[:4]})')

print()
if fails:
    print(f'{len(fails)} FEJL')
    sys.exit(1)
print('ALLE OK')
