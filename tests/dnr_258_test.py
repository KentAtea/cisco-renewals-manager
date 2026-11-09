"""#258 (v1.55.3): Do Not Renew – EA-migrerede, SBP og L0SPT med Related Subscription ID tæller ikke som fornyelser
(uden server, isoleret testdatabase, kun opdigtede data).

Ejerens beslutning 4 på #255 (05–06-11-2026) og tillægget om L0SPT (08-11-2026), designspec AFL-I258-2. Facit er skrevet i
hånden herunder – det beregnes ikke med de funktioner, der testes.

Kendte tekster fra Ciscos "Reason for ineligibility" (opdigtede eksempler i samme form som #255 fund 4) og varianter:
  EA-migreret  "Do Not Renew - Migrated to Enterprise Agreement (CXEA-TOV)" · "DO NOT RENEW – CXEA-TOV" · "do-not-renew: EA"
  SBP          "Do Not Renew - SBP, Use Subscription ID Sub0012345" · "Do Not Renew – SBP, use Subscription ID Sub0012345 / Sub0067890"
               · "Do Not Renew - SBP" (uden Sub-ID: genkendes, "Sub-ID mangler")
  IKKE omfattet (ingen gæt): "Do Not Renew" alene · "Not eligible - SBP" (uden Do Not Renew) · "Migrated to EA" (uden Do Not Renew)
  L0SPT        Service Level = L0SPT og Related Subscription ID udfyldt -> Fornyes via subscription; uden ID (tom eller "-") uændret

Linjer (TESTKUNDE DNR A/S, kunde-id 2581; alle udløber i samme Cisco-kvartal, instans 258100n):
  L1  almindelig hardwarekontrakt (SNT)                          -> tæller
  L2  EA-migreret (CXEA-TOV)                                      -> Under EA (rule ea), tæller ikke
  L3  EA-migreret, anden stavemåde                                -> Under EA
  L4  SBP med ét Sub-ID + PMC-status og -kommentar               -> Fornyes via subscription Sub0012345; status/kommentar bevares
  L5  SBP med to Sub-ID'er                                        -> Fornyes via subscription (begge ID'er)
  L6  SBP uden Sub-ID                                             -> Fornyes via subscription, Sub-ID mangler ('-')
  L7  SAMME enhed: hardwarekontrakt (SNT, kontrakt A) + L0SPT-række med Related Subscription ID Sub0099999 (kontrakt B)
      -> hardwarelinjen tæller som før; L0SPT-rækken fornyes via subscription
  L8  L0SPT uden Related Subscription ID                          -> uændret (tæller)
  L9  "Do Not Renew" alene                                        -> uændret (tæller)
  L10 "Not eligible - SBP" (uden Do Not Renew)                    -> uændret (tæller)
  L11 L0SPT med Related Subscription ID "-" (tommarkør)          -> uændret (tæller)
  L6, L10 og L11 hører til en anden kunde uden ansvarlig (TESTKUNDE DNR BETA A/S, 2582).
  Subscription Sub0099999 (Cisco Subscriptions)                   -> tælles i Subscriptions som før (én aftale)
Kør fra repo-roden: python tests/dnr_258_test.py
"""
import os, sys, io, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, users, activity, home, fun, statuses, period_status, recon, finder

os.makedirs('tdb', exist_ok=True)
DB = os.path.abspath('tdb/dnr_258.db')
fails = []
def check(ok, msg):
    print(('  OK   ' if ok else '  FEJL ') + msg, flush=True)
    if not ok:
        fails.append(msg)

print('0  Genkendelse af Ciscos tekst (recon.inelig_kind / sub_ids / via_sub)')
TEXTS = {
    'Do Not Renew - Migrated to Enterprise Agreement (CXEA-TOV)': 'ea',
    'DO NOT RENEW – CXEA-TOV': 'ea',
    'do-not-renew: EA': 'ea',
    'Do Not Renew - SBP, Use Subscription ID Sub0012345': 'sbp',
    'Do Not Renew – SBP, use Subscription ID Sub0012345 / Sub0067890': 'sbp',
    'Do Not Renew - SBP': 'sbp',
    'Do Not Renew': '',
    'Not eligible - SBP': '',
    'Migrated to EA': '',
    '': '',
    'Product is past Last Date of Support': '',
}
for t, want in TEXTS.items():
    check(recon.inelig_kind(t) == want, f'"{t}" -> {want or "(ingen)"}')
check(recon.sub_ids('Do Not Renew – SBP, use Subscription ID Sub0012345 / Sub0067890 / sub0012345') == ['Sub0012345', 'Sub0067890'],
      'Sub-ID\'er i rækkefølge uden gentagelser (som de står)')
check(recon.via_sub({'inelig': '', 'related_sub': 'Sub0099999', 'service_level': 'l0spt '}) == 'Sub0099999', 'L0SPT + Related Subscription ID')
check(recon.via_sub({'inelig': '', 'related_sub': 'Sub0099999', 'service_level': 'SNT'}) == '', 'Related Subscription ID på en anden servicetype: uændret')
check(recon.via_sub({'inelig': '', 'related_sub': ' N/A ', 'service_level': 'L0SPT'}) == '', 'L0SPT med tommarkør: uændret')
check(recon.via_sub({'inelig': 'Do Not Renew - SBP', 'related_sub': '', 'service_level': 'SNT'}) == '-', 'SBP uden Sub-ID: genkendt ("-")')

T = datetime.date.today()
D = datetime.timedelta
Q = home._quarter(T + D(45))
QS, QE = home._quarter_bounds(Q)
first = max(QS, T + D(5))
END = {n: first + D(n) for n in range(1, 13)}
assert all(QS <= d <= QE for d in END.values()), 'testdatoerne skal ligge i ét kvartal'
INST = lambda n: str(2581000 + n)
NAME = 'TESTKUNDE DNR A/S'
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
F = lambda d: d.strftime('%d-%b-%Y')
RI, RS = 'Reason for ineligibility', 'Related Subscription ID'
B = {'End Customer ID': '2582', 'End Customer Name': 'TESTKUNDE DNR BETA A/S'}   # anden kunde uden ansvarlig (L6, L10, L11)


def svc(n, **kw):
    d = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9258%04d' % n, 'Status': 'ACTIVE',
         'End Date': F(END[n]), 'Start Date': F(END[n] - D(364)), 'PAK/Serial Number': 'FDNR%04d' % n, 'Instance Number': INST(n),
         'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '2581', 'End Customer Name': NAME,
         'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
    d.update(kw)
    return d


SERVICES = [
    svc(1),
    svc(2, **{RI: 'Do Not Renew - Migrated to Enterprise Agreement (CXEA-TOV)'}),
    svc(3, **{RI: 'DO NOT RENEW – CXEA-TOV'}),
    svc(4, **{RI: 'Do Not Renew - SBP, Use Subscription ID Sub0012345'}),
    svc(5, **{RI: 'Do Not Renew – SBP, use Subscription ID Sub0012345 / Sub0067890'}),
    svc(6, **{RI: 'Do Not Renew - SBP', **B}),
    svc(7),
    svc(7, **{'Subscription ID/Contract Number': 'Sub0099999', 'Service SKU': 'CON-L0SPT-C9300', 'Service Level/Offer Type': 'L0SPT',
              RS: 'Sub0099999'}),
    svc(8, **{'Service SKU': 'CON-L0SPT-C9300', 'Service Level/Offer Type': 'L0SPT'}),
    svc(9, **{RI: 'Do Not Renew'}),
    svc(10, **{RI: 'Not eligible - SBP', **B}),
    svc(11, **{'Service SKU': 'CON-L0SPT-C9300', 'Service Level/Offer Type': 'L0SPT', RS: '-', **B}),
]
SUBS = [{'Product /Offer Name': 'Cisco Networking Subscription', 'Description': 'Cisco Networking Subscription',
         'Subscription ID/Contract Number': 'Sub0099999', 'Status': 'ACTIVE', 'End Date': F(END[12]), 'Start Date': F(END[12] - D(1094)),
         'Renewal Date': F(END[12] + D(1)), 'End Customer ID': '2581', 'End Customer Name': NAME, 'Quantity': '1'}]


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


def search(**a):
    return renewal.search(DB, {'q': 'TESTKUNDE DNR', 'limit': '500', **a})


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
pmc.save_import(DB, 'pmc.xlsx', [{'row_number': n, 'customer': NAME, 'product': 'C9300-48P', 'serial': 'FDNR%04d' % n, 'instance': INST(n),
                                  'service': 'SNT', 'expiry': END[n].strftime('%d-%m-%Y'), 'owner': 'Bo',
                                  'customer_status': 'Afventer kunden' if n == 4 else '', 'comment': 'PMC-kommentar L4' if n == 4 else '',
                                  'opportunity': str(1000 * n), 'selection': 'Tilvalgt', 'offer': ''}
                                 for n in range(1, 10) if n != 6], {}, {})
renewal.rebuild(DB, force=True)
activity.set_context('Bo', 'testprofil')
w0 = written()

print('1  Reglen pr. linje (Fornyelsesoverblikket)')
rows = search()['rows']
by = {}
for r in rows:
    by.setdefault(r['instance'], []).append(r)
rule = {n: sorted(r['rule'] for r in by[INST(n)]) for n in range(1, 12)}
check(rule == {1: ['active'], 2: ['ea'], 3: ['ea'], 4: ['viasub'], 5: ['viasub'], 6: ['viasub'], 7: ['active', 'viasub'], 8: ['active'],
               9: ['active'], 10: ['active'], 11: ['active']}, f'Regler ({rule})')
via = {n: [r.get('via_sub') for r in by[INST(n)] if r['rule'] == 'viasub'] for n in (4, 5, 6, 7)}
check(via == {4: ['Sub0012345'], 5: ['Sub0012345,Sub0067890'], 6: ['-'], 7: ['Sub0099999']}, f'Sub-ID\'er på linjerne ({via})')
counted = sorted(r['instance'] for r in rows if r['counts'])
check(counted == sorted(INST(n) for n in (1, 7, 8, 9, 10, 11)), f'Kun L1, L7 (hardware), L8–L11 tæller med ({counted})')
hw7 = [r for r in by[INST(7)] if r['rule'] == 'active']
check(len(hw7) == 1 and hw7[0]['service_level'] == 'SNT' and hw7[0]['counts'] == 1, 'Separat hardwarekontrakt på samme enhed tæller som før')
lbl = {r['rule']: r['rule_label'] for r in rows}
check(lbl.get('viasub') == 'Fornyes via subscription' and lbl.get('ea') == 'Under EA', f'Kolonnen Regel / eksport ({lbl.get("viasub")}, {lbl.get("ea")})')
l4 = by[INST(4)][0]
check(l4['customer_status'] == 'Afventer kunden' and l4['comment'] == 'PMC-kommentar L4', 'Krav 5: status og kommentar på L4 bevares')
check(written() == w0, 'Krav 5: intet skrevet ved ombygning og aflæsning (PMC-arket, rettelser, periodehistorik)')
check(all(r['status_cat_key'] for r in by[INST(4)]), 'Linjen har stadig en statuskategori (vises i rækken)')

print('2  Søgning finder linjerne (krav 3)')
std = {r['instance'] for r in renewal.search(DB, {'limit': '500'})['rows']}
check(not {INST(n) for n in (2, 3, 4, 5, 6)} & std, 'Standardvisningen (Tæller med) viser ikke EA-/SBP-linjerne')
check({INST(n) for n in range(1, 12)} <= {r['instance'] for r in rows}, 'Søgning på kunden finder alle linjer – også dem, der ikke tæller')
s1 = sorted(r['instance'] for r in renewal.search(DB, {'q': 'Sub0012345', 'limit': '50'})['rows'])
check(s1 == [INST(4), INST(5)], f'Søgning på Sub-ID\'et finder linjerne, der fornyes via aftalen ({s1})')
s2 = [r['rule'] for r in renewal.search(DB, {'q': INST(7), 'limit': '50'})['rows']]
check(sorted(s2) == ['active', 'viasub'], f'Søgning på enhedens instansnummer finder begge kontrakter ({s2})')
kat = sorted(r['instance'] for r in renewal.search(DB, {'view': 'viasub', 'limit': '50'})['rows'])
check(kat == sorted(INST(n) for n in (4, 5, 6, 7)), f'Mere → Kategori "Fornyes via subscription" ({kat})')
eaonly = sorted(r['instance'] for r in renewal.search(DB, {'ea': 'only', 'limit': '50'})['rows'])
check(eaonly == [INST(2), INST(3)], f'"Kun linjer under EA" omfatter de EA-migrerede ({eaonly})')
with sqlite3.connect(DB) as c:
    vc = renewal.view_counts(c)
check(vc['viasub'] == 4 and vc['ea'] == 2 and vc['viasub'] == len(kat), f'Kategoriens antal = listen (viasub {vc["viasub"]}, ea {vc["ea"]})')

print('3  Samme tal overalt (krav 2)')
p = period_status.window(DB, [(QS.isoformat(), QE.isoformat())], 'line', show_declined=True)['stats']
check(p['basis'] == 6, f'Status i kvartalet / periodekort: grundlag 6 ({p["basis"]})')
wl = [x for x in renewal.work_lines(DB) if x.get('period') != 'tidligere']
wl_inst = sorted(x['instance'] for x in wl)
check(wl_inst == sorted(INST(n) for n in (1, 7, 8, 9, 10, 11)) and all(x['service'] != 'L0SPT' or x['instance'] in (INST(8), INST(11)) for x in wl),
      f'Min uge (work_lines) = de samme 6 fornyelser ({wl_inst})')
f = fun.compute(DB, '', renewal.work_lines(DB), T, [Q], [home._quarter_bounds(Q)])
check(f['team']['lines'] == 6, f'Konkurrencen: teamets grundlag 6 linjer ({f["team"]["lines"]})')
nn = renewal.noowner_counts(DB)['service']['with']
check(nn == 2, f'Uden serviceansvarlig: kun L10 og L11 – ikke SBP-linjen L6 hos samme kunde ({nn})')
check(sum(1 for r in renewal.search(DB, {'limit': '500'})['rows']) == 6, 'Fornyelsesoverblikkets standardliste = 6 linjer')
sb = period_status.window(DB, [(QS.isoformat(), QE.isoformat())], 'sub', show_declined=True)['stats']
check(sb['basis'] == 1, f'Subscriptions: aftalen Sub0099999 tælles som før (én aftale) ({sb["basis"]})')
with sqlite3.connect(DB) as c:
    dbl = c.execute("SELECT COUNT(*) FROM renewal_rows WHERE counts=1 AND instance=?", (INST(7),)).fetchone()[0]
check(dbl == 1, 'Enheden L7 tælles én gang i Fornyelsesoverblikket (hardware) og aftalen én gang i Subscriptions – ingen dobbelttælling')

print('4  Status kan stadig rettes – tallene ændres ikke (krav 5)')
r4 = {r['instance']: r for r in search()['rows'] if r['rule'] == 'viasub'}[INST(4)]
renewal.update(DB, {'rids': [r4['rid']], 'field': 'comment', 'value': 'Tjek aftalen', 'build': search()['build']})
r4b = {r['instance']: r for r in search()['rows'] if r['rule'] == 'viasub'}[INST(4)]
check(r4b['comment'] == 'Tjek aftalen' and r4b['customer_status'] == 'Afventer kunden' and r4b['counts'] == 0, 'Kommentar gemt på SBP-linjen; den tæller stadig ikke')
p2 = period_status.window(DB, [(QS.isoformat(), QE.isoformat())], 'line', show_declined=True)['stats']
check(p2['basis'] == 6, 'Grundlaget er uændret efter rettelsen')

print('5  Find enhed (designspec afsnit 5)')
fx = finder.find(DB, INST(4))
c4 = [x for x in fx['ccwr'] if x['category'] == 'service']
check(c4 and c4[0]['dnr'] == 'viasub' and c4[0]['subs'] == ['Sub0012345'] and c4[0]['why'][0] == finder.WHY_SUB.format('Sub0012345'),
      'Cisco-rækken: "Fornyes via subscription Sub0012345" + forklaring')
p4 = fx['pmc']
check(p4 and p4[0]['dnr'] == 'viasub' and p4[0]['subs'] == ['Sub0012345'], 'PMC-rækken: samme mærke (fra overblikkets linje)')
fx2 = finder.find(DB, INST(2))
check(fx2['ccwr'][0]['dnr'] == 'ea' and fx2['ccwr'][0]['why'][0] == finder.WHY_DNR_EA, 'EA-migreret: "Under EA" + Ciscos forklaring')
fx7 = finder.find(DB, INST(7))
k7 = sorted((x['dnr'], tuple(x['subs'])) for x in fx7['ccwr'] if x['category'] == 'service')
check(k7 == [('', ()), ('viasub', ('Sub0099999',))], f'Samme enhed: hardware uden mærke, L0SPT med mærke ({k7})')
fx6 = finder.find(DB, INST(6))
check(fx6['ccwr'][0]['dnr'] == 'viasub' and fx6['ccwr'][0]['subs'] == [] and fx6['ccwr'][0]['why'][0] == finder.WHY_SUB_NONE, 'SBP uden Sub-ID: "Sub-ID mangler"')
fx9 = finder.find(DB, INST(9))
check(fx9['ccwr'][0]['dnr'] == '', '"Do Not Renew" alene: intet mærke')

print('6  Overblik fra en ældre udgave bygges om én gang')
with sqlite3.connect(DB) as c:
    fp = c.execute("SELECT v FROM renewal_meta WHERE k='fp'").fetchone()[0]
check(int(fp.split('|')[0][1:]) >= 14, f'Kontrolnøglen har regelversion v14 eller nyere ({fp[:4]})')

print()
if fails:
    print(f'{len(fails)} FEJL')
    sys.exit(1)
print('ALLE OK')
