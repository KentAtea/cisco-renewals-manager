"""#260: "Forsvundet hos Cisco" – forsvundne linjer bliver i Fornyelsesoverblikket (PYRR og FYRR), forhåndsvisningens datointerval og
advarsel, Datakilder med alle filer. Uden server, isoleret testdatabase, kun opdigtede data. Facit er skrevet i hånden herunder.

Fast dato 2026-11-16. Grænsen for 12 måneder = 2025-11-16 (recon.add_months).
Import 1 (Service, komplet, kunder ALFA 2701 … ZETA 2706):
  A   ALFA    instans 270101  slut 2026-09-17 (PYRR)
  B   BETA    instans 270201  slut 2027-01-15 (FYRR)
  C   GAMMA   instans 270301  slut 2025-11-15 (dagen før grænsen)
  C2  GAMMA   instans 270302  slut 2025-11-16 (præcis grænsen)
  D   DELTA   instans 270401  slut 2026-10-17, Potential Takeover = Yes
  E   EPSILON instans 270501  kontrakt 92751 slut 2026-10-27
  F   ZETA    instans 270601  slut 2026-12-16
  K   ALFA    instans 270102  slut 2026-12-01 (bliver i alle filer)
  M   ALFA    minor-linje uden Service SKU under 270102 (#200 – slettes, aldrig forsvundet)
Import 2 (Service, komplet – 5 af 6 kunder): kun K, E på NY kontrakt 92752 (samme instans, #257 del 1) og G (ZETA, ny instans 270699
  med Renewed From 270601, #257 del 2) og BETA's anden linje B2 (så BETA er kendt).
  Facit: Forsvundet hos Cisco = A (PYRR), B (FYRR), C2 (grænsen). Ikke: C (> 12 mdr.), D (takeover), E (efterfølger på ny kontrakt),
  F (Ciscos gyldige kobling til ny instans – samme kontrakt og kunde, start dagen efter), M (#200).
Review AFL-299-2 fund 1: en henvisning i Ciscos felter alene fjerner ikke en forsvundet linje – flere numre (From/To), anden kunde,
  anden kontrakt, forkert datoafstand, to nye mod samme gamle og modstridende henvisninger står som "Forsvundet hos Cisco".
Review AFL-299-4 (gennem rebuild): en SIGNED-række, som #204 lægger under en anden linje, tæller stadig som henvisning – to nye mod
  samme gamle = "Forsvundet hos Cisco"; når kun én peger på den, er koblingen gyldig. Kategori "Forsvundet hos Cisco" (view=gone) = 3 – alle tæller (counts=1).
  A: rule expired, B: rule active. Status i kvartalet (period_status.line_items) har A og B som åbne.
  gone = "sidst med|import" – sidst med = import 1's dato, import = import 2 (cisco_link_info -> filnavn).
Teamet sætter Booket på A -> view=gone = 2, A har stadig gone (grå linje), A tæller som Booket.
Teamet sætter Fravalgt på B -> view=gone = 1.
Import 3 (partiel – kun ALFA, 1 af 4 kendte kunder): intet nyt markeres; A står uændret som forsvundet.
Import 4 (komplet) med A igen: A er ikke forsvundet; status Booket og kommentar er urørte.
Forhåndsvisningen (krav 4): "Slutdatoer i filen" pr. kategori; advarsel, når den tidligste slutdato for Service/Licenser er mere end
  31 dage senere end grænsen (2025-12-17 eller senere); antal gemte linjer med slutdato fra grænsen til før filens første, som
  ikke er i filen (kun komplet fil). Ingen advarsel for Subscriptions.
Datakilder (krav 5): alle filer, Service-linjerne kommer fra (to filer), antal pr. fil, slutdatoer fra–til, dækningsmærke.
Kør fra repo-roden: python tests/forsvundet_260_test.py
"""
import os, sys, io, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('tests'))
import fixed_today
T = fixed_today.install('2026-11-16')
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, renewal, datakontrol, period_status

os.makedirs('tdb', exist_ok=True)
fails = []


def check(ok, msg):
    print(('  OK   ' if ok else '  FEJL ') + msg, flush=True)
    if not ok:
        fails.append(msg)


D = datetime.timedelta
F = lambda d: d.strftime('%d-%b-%Y')
iso = datetime.date.fromisoformat
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
for extra in ('Renewed From Instance', 'Renewed To Instance', 'Potential Takeover'):
    if extra not in HDR:
        HDR.append(extra)
CUST = {'2701': 'TESTKUNDE ALFA A/S', '2702': 'TESTKUNDE BETA A/S', '2703': 'TESTKUNDE GAMMA A/S', '2704': 'TESTKUNDE DELTA A/S',
        '2705': 'TESTKUNDE EPSILON A/S', '2706': 'TESTKUNDE ZETA A/S'}


def svc(inst, end, contract=None, **kw):
    cust = inst[:4]
    e = iso(end)
    d = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': contract or ('927' + inst[3:]), 'Status': 'ACTIVE',
         'End Date': F(e), 'Start Date': F(e - D(364)), 'PAK/Serial Number': 'FOC' + inst, 'Instance Number': inst,
         'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': cust, 'End Customer Name': CUST[cust],
         'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
    d.update(kw)
    return d


A = svc('270101', '2026-09-17'); B = svc('270201', '2027-01-15'); B2 = svc('270202', '2027-03-01')
C = svc('270301', '2025-11-15'); C2 = svc('270302', '2025-11-16')
Dt = svc('270401', '2026-10-17', **{'Potential Takeover': 'Yes'})
E = svc('270501', '2026-10-27', contract='92751'); E_NEW = svc('270501', '2027-10-27', contract='92752', **{'Start Date': F(iso('2026-10-28'))})
Fz = svc('270601', '2026-12-16', **{'Renewed To Instance': '270699'})
G = svc('270699', '2027-12-16', contract='927601', **{'Renewed From Instance': '270601', 'Start Date': F(iso('2026-12-17'))})   # samme kontrakt, start dagen efter = gyldig kobling (#257 del 2)
K = svc('270102', '2026-12-01')
M = svc('270191', '2026-12-01', **{'Major/Minor': 'Minor', 'Item Type': 'CARD', 'Service SKU': '', 'Parent Instance Number': '270102',
                                     'Product /Offer Name': 'C9K-NM'})


def xlsx(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, r in enumerate(rows):
        ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
    wb.close()
    return b.getvalue()


DB = os.path.abspath('tdb/forsvundet_260.db')
for ext in ('', '-wal', '-shm'):
    if os.path.exists(DB + ext):
        os.remove(DB + ext)
app.DB = Path(DB)
app.init()


def imp(rows, name, cat='service'):
    p = ccwr_lines.preview(DB, xlsx(rows), name)
    res = ccwr_lines.confirm(DB, p['token'], name, '', cat)
    renewal.rebuild(DB)
    return p, res


def rows():
    with sqlite3.connect(DB) as c:
        c.row_factory = sqlite3.Row
        return {r['instance']: dict(r) for r in c.execute("SELECT * FROM renewal_rows WHERE src='cisco' AND minor=0")}


def gone_count():
    with sqlite3.connect(DB) as c:
        return renewal.view_counts(c)['gone']


def listed(view='gone'):
    return renewal.search(DB, {'view': view})


print('== Import 1 og 2')
imp([A, B, B2, C, C2, Dt, E, Fz, K, M], 'CCWR_Service_2026-10-20.xlsx')
with sqlite3.connect(DB) as c:
    c.execute("UPDATE ccwr_imports SET imported='2026-10-20T08:00:00'")
    c.execute("UPDATE ccwr_lines SET last_seen='2026-10-20T08:00:00'")
p2, res2 = imp([K, B2, E_NEW, G], 'CCWR_Service_2026-11-01.xlsx')
check(not p2['partial'].get('service'), 'import 2 er komplet (5 af 6 kunder)')
R = rows()
gone = {k for k, v in R.items() if v['gone']}
check(gone == {'270101', '270201', '270302'}, f'Forsvundet hos Cisco = A, B og C2 ({sorted(gone)})')
check('270301' not in R, 'C (slut dagen før 12-månedersgrænsen) er ikke i overblikket')
check('270401' not in R, 'D (takeover) er ikke forsvundet')
check(not R.get('270501', {}).get('gone') and R.get('270501', {}).get('contract') == '92752', 'E: kun efterfølgeren på den nye kontrakt (ikke forsvundet)')
check('270601' not in R or not R['270601']['gone'], 'F (Ciscos kobling til ny instans) er ikke forsvundet')
check('270191' not in R, 'M (#200 nul-linje) er ingen linje i overblikket')
check(R['270101']['rule'] == 'expired' and R['270101']['counts'] == 1, f'A tæller som PYRR ({R["270101"]["rule"]}, {R["270101"]["counts"]})')
check(R['270201']['rule'] == 'active' and R['270201']['counts'] == 1, f'B tæller som FYRR ({R["270201"]["rule"]})')
seen, _, iid = R['270101']['gone'].partition('|')
check(seen == '2026-10-20', f'sidst med = 2026-10-20 ({seen})')
info = renewal.cisco_link_info(DB, R['270101']['ident']).get('gone') or {}
check(info.get('last_seen') == '2026-10-20' and (info.get('import') or {}).get('filename') == 'CCWR_Service_2026-11-01.xlsx',
      f'historikboksen: sidst med og den komplette eksport, der registrerede det ({info})')
check(gone_count() == 3, f'Kategori "Forsvundet hos Cisco" = 3 ({gone_count()})')
lst = listed()
check(lst['total'] == 3 if 'total' in lst else len(lst['rows']) == 3, f'listen view=gone har 3 linjer ({lst.get("total", len(lst["rows"]))})')
items = period_status.line_items(DB, [('2026-08-01', '2027-01-31')])
cats = {x.get('instance'): x.get('cat') for x in items if x.get('instance') in ('270101', '270201')}
check(cats == {'270101': 'none', '270201': 'none'}, f'Status i kvartalet: A og B tæller som Ikke behandlet ({cats})')

print('== Teamet afklarer')
renewal.update(DB, {'rids': [R['270101']['rid']], 'field': 'customer_status', 'value': 'Booket', 'reason': 'Testårsag (opdigtet)',
                    'build': renewal.current_build(DB)})
renewal.update(DB, {'rids': [rows()['270101']['rid']], 'field': 'comment', 'value': 'Opdigtet kommentar', 'build': renewal.current_build(DB)})
check(gone_count() == 2, f'Booket på A -> Forsvundet hos Cisco = 2 ({gone_count()})')
check(bool(rows()['270101']['gone']), 'A har stadig gone (vises som grå linje)')
items = period_status.line_items(DB, [('2026-08-01', '2027-01-31')])
check({x['instance']: x['cat'] for x in items if x.get('instance') == '270101'} == {'270101': 'booked'}, 'A tæller som Booket')
renewal.update(DB, {'rids': [rows()['270201']['rid']], 'field': 'customer_status', 'value': 'Kunden har fravalgt', 'build': renewal.current_build(DB)})
check(gone_count() == 1, f'Fravalgt på B -> Forsvundet hos Cisco = 1 ({gone_count()})')

print('== Import 3: partiel fil (kun ALFA)')
p3, _ = imp([K], 'CCWR_Service_ALFA.xlsx')
check(bool(p3['partial'].get('service')), 'import 3 er partiel')
R = rows()
check({k for k, v in R.items() if v['gone']} == {'270101', '270201', '270302'}, 'intet nyt markeret; A, B og C2 uændrede')

print('== Import 4: A kommer igen')
imp([A, K, B2, E_NEW, G], 'CCWR_Service_2026-11-15.xlsx')
R = rows()
check(not R['270101']['gone'], 'A er ikke længere forsvundet')
check(R['270101']['customer_status'] == 'Booket' and R['270101']['comment'] == 'Opdigtet kommentar', 'A: status og kommentar urørte')
check(bool(R['270201']['gone']), 'B er stadig forsvundet (grå linje – Fravalgt)')

print('== Forhåndsvisningen: datointerval og advarsel (krav 4)')
p = ccwr_lines.preview(DB, xlsx([K, B2, E_NEW, G]), 'CCWR_Service_kort.xlsx')
cov = p.get('coverage') or {}
svc_auto = next((x for x in cov.get('auto', []) if x['cat'] == 'service'), None)
check(svc_auto and svc_auto['min'] == '2026-12-01' and svc_auto['max'] == '2027-12-16', f'Slutdatoer i filen: 01-12-2026 – 16-12-2027 ({svc_auto})')
check(svc_auto and svc_auto['short'] and svc_auto['need'] == '2025-11-16', 'advarsel: filen går ikke 12 måneder tilbage (grænse 16-11-2025)')
check(svc_auto and svc_auto['missing'] == 1, f'1 gemt linje (A) med slutdato fra grænsen til før filens første er ikke i filen ({svc_auto and svc_auto["missing"]})')
ccwr_lines.cancel(DB, p['token'])
p = ccwr_lines.preview(DB, xlsx([K, B2, E_NEW, G, svc('270103', '2025-12-17')]), 'CCWR_Service_31dage.xlsx')
s = next(x for x in p['coverage']['auto'] if x['cat'] == 'service')
check(not s['short'], f'tidligste slutdato 17-12-2025 (31 dage efter grænsen) -> ingen advarsel ({s})')
ccwr_lines.cancel(DB, p['token'])
p = ccwr_lines.preview(DB, xlsx([K, B2, E_NEW, G, svc('270103', '2025-12-18')]), 'CCWR_Service_32dage.xlsx')
s = next(x for x in p['coverage']['auto'] if x['cat'] == 'service')
check(s['short'], f'tidligste slutdato 18-12-2025 (32 dage) -> advarsel ({s})')
ccwr_lines.cancel(DB, p['token'])
p = ccwr_lines.preview(DB, xlsx([K]), 'CCWR_Service_ALFA.xlsx')
s = next(x for x in p['coverage']['auto'] if x['cat'] == 'service')
check(s['short'] and s['missing'] is None, f'delvis fil: advarsel uden antal ({s})')
ccwr_lines.cancel(DB, p['token'])
sub_rows = [{'Product /Offer Name': 'E2-WEBEX', 'Subscription ID/Contract Number': 'Sub270001', 'Status': 'ACTIVE', 'End Date': F(iso('2027-05-01')),
             'Start Date': F(iso('2026-05-01')), 'Instance Number': '279001', 'End Customer ID': '2701', 'End Customer Name': CUST['2701'],
             'Major/Minor': 'Major', 'Quantity': '1'}]
p = ccwr_lines.preview(DB, xlsx(sub_rows), 'CCWR_Subs.xlsx')
s = next(x for x in p['coverage']['subscription'] if x['cat'] == 'subscription')
check(s['min'] == '2027-05-01' and not s['short'], f'Subscriptions: datointerval, ingen advarsel ({s})')
ccwr_lines.cancel(DB, p['token'])

print('== Review AFL-299-2 fund 1: kun en kobling, den fælles regel (#257 del 2) godkender, fjerner en forsvundet linje')
neg = os.path.abspath('tdb/forsvundet_260_kobling.db')
for ext in ('', '-wal', '-shm'):
    if os.path.exists(neg + ext):
        os.remove(neg + ext)
app.DB = Path(neg); app.init()
DB = neg
OLD = {k: svc(k, '2026-12-16') for k in ('270601', '270602', '270603', '270604', '270605', '270606', '270607', '270608')}
NEW = [
    svc('270691', '2027-12-16', contract='927601', **{'Renewed From Instance': '270601', 'Start Date': F(iso('2026-12-17'))}),           # gyldig
    svc('270692', '2027-12-16', contract='927602', **{'Renewed From Instance': '270602,270999', 'Start Date': F(iso('2026-12-17'))}),    # flere numre
    svc('270693', '2027-12-16', contract='927603', **{'Renewed From Instance': '270603', 'Start Date': F(iso('2026-12-17')),
                                                       'End Customer ID': '2705', 'End Customer Name': CUST['2705']}),                     # anden kunde
    svc('270694', '2027-12-16', contract='9279999', **{'Renewed From Instance': '270604', 'Start Date': F(iso('2026-12-17'))}),           # anden kontrakt
    svc('270695', '2027-12-16', contract='927605', **{'Renewed From Instance': '270605', 'Start Date': F(iso('2026-12-20'))}),           # 4 dage imellem
    svc('270696', '2027-12-16', contract='927606', **{'Renewed From Instance': '270606', 'Start Date': F(iso('2026-12-17'))}),           # to nye peger på
    svc('270697', '2027-12-16', contract='927606', **{'Renewed From Instance': '270606', 'Start Date': F(iso('2026-12-17'))}),           #   samme gamle
    svc('270698', '2027-12-16', contract='927607', **{'Renewed From Instance': '270607', 'Start Date': F(iso('2026-12-17'))}),           # modstridende
    svc('270688', '2027-12-16', contract='927608', **{'Start Date': F(iso('2026-12-17'))}),                                               # (mål for To)
]
OLD['270607'] = svc('270607', '2026-12-16', **{'Renewed To Instance': '270688'})   # peger på en anden ny instans end den, der peger tilbage
OLD['270608'] = svc('270608', '2026-12-16', **{'Renewed To Instance': '270688,270999'})   # flere numre i "Renewed To"
KEEP = [svc(k + '50', '2027-06-01') for k in CUST]   # alle kunder er med i begge filer (komplet fil)
imp(list(OLD.values()) + KEEP, 'CCWR_Service_foer.xlsx')
imp(NEW + KEEP, 'CCWR_Service_efter.xlsx')
R = rows()
gone = {k for k, v in R.items() if v['gone']}
check('270601' not in gone and '270601' not in R, f'gyldig kobling (samme kontrakt og kunde, start dagen efter): ikke forsvundet ({sorted(gone)})')
for inst, why in (('270602', 'flere numre i "Renewed From"'), ('270603', 'anden kunde'), ('270604', 'anden kontrakt'),
                  ('270605', 'forkert datoafstand'), ('270606', 'to nye peger på samme gamle'), ('270607', 'modstridende henvisninger'),
                  ('270608', 'flere numre i "Renewed To"')):
    check(inst in gone, f'{why}: linjen står som "Forsvundet hos Cisco" ({inst} in {sorted(gone)})')

print('== Review AFL-299-4: en konkurrerende henvisning, som parringen skjuler, tæller med (gennem rebuild)')
amb = os.path.abspath('tdb/forsvundet_260_parret.db')
for ext in ('', '-wal', '-shm'):
    if os.path.exists(amb + ext):
        os.remove(amb + ext)
app.DB = Path(amb); app.init()
DB = amb
K900 = '927900'
A9 = svc('270610', '2026-11-30', contract=K900)                                                     # forsvinder
C9 = svc('270620', '2026-11-30', contract=K900)                                                     # ACTIVE på instans 200
B9 = svc('270620', '2027-11-30', contract=K900, Status='SIGNED',
         **{'Start Date': F(iso('2026-12-01')), 'Renewed From Instance': '270610'})                  # SIGNED på 200 – parres med C (#204)
D9 = svc('270630', '2027-11-30', contract=K900, Status='SIGNED',
         **{'Start Date': F(iso('2026-12-01')), 'Renewed From Instance': '270610'})                  # SIGNED på 300 – peger også på A
KEEP9 = [svc(k + '50', '2027-06-01') for k in CUST]
imp([A9, C9] + KEEP9, 'CCWR_Service_foer.xlsx')
imp([C9, B9, D9] + KEEP9, 'CCWR_Service_efter.xlsx')
R = rows()
check(bool(R.get('270620', {}).get('cisco_next')), f'#204: B (SIGNED) er lagt under C som næste periode ({R.get("270620", {}).get("cisco_next")!r})')
check(bool(R.get('270610', {}).get('gone')),
      f'to nye instanser peger på A (den ene skjult af parringen) -> flertydigt: A står som "Forsvundet hos Cisco" ({sorted(k for k, v in R.items() if v["gone"])})')
imp([C9, D9] + KEEP9, 'CCWR_Service_efter2.xlsx')
R = rows()
check(not R.get('270610') or not R['270610']['gone'],
      f'kun D peger på A (samme kontrakt og kunde, start dagen efter) -> gyldig kobling: A er ikke forsvundet ({sorted(k for k, v in R.items() if v["gone"])})')

print('== Datakilder (krav 5)')
two = os.path.abspath('tdb/forsvundet_260_kilder.db')
for ext in ('', '-wal', '-shm'):
    if os.path.exists(two + ext):
        os.remove(two + ext)
app.DB = Path(two); app.init()
DB = two
act = [svc('270101', '2027-02-01'), svc('270201', '2027-03-01'), svc('270301', '2027-04-01')]
sig = [svc('270101', '2028-02-01', Status='SIGNED', **{'Start Date': F(iso('2027-02-02'))}), svc('270201', '2028-03-01', Status='SIGNED', **{'Start Date': F(iso('2027-03-02'))})]
imp(act, 'CCWR_Service_Active.xlsx')
imp(sig, 'CCWR_Service_Signed_Overdue.xlsx')
src = {x['source']: x for x in ccwr_lines.sources(DB)['sources']}['CCW-R · Service']
files = src.get('files') or []
check(sorted(f['filename'] for f in files) == ['CCWR_Service_Active.xlsx', 'CCWR_Service_Signed_Overdue.xlsx'], f'Datakilder viser begge filer ({[f["filename"] for f in files]})')
check(sorted(f['lines'] for f in files) == [2, 3] and src['lines'] == 5, f'antal linjer pr. fil 3 + 2 = 5 ({[f["lines"] for f in files]})')
fa = next(f for f in files if 'Active' in f['filename'])
check((fa['min'], fa['max']) == ('2027-02-01', '2027-04-01'), f'slutdatoer fra–til pr. fil ({fa["min"]} – {fa["max"]})')
check(src['coverage'] == {'ok': False, 'earliest': '2027-02-01'}, f'dækningsmærke: går ikke 12 måneder tilbage ({src.get("coverage")})')
with sqlite3.connect(DB) as c:
    c.execute("UPDATE ccwr_imports SET imported='2026-11-01T08:00:00' WHERE filename LIKE '%Signed%'")
src = {x['source']: x for x in ccwr_lines.sources(DB)['sources']}['CCW-R · Service']
check(src['age_days'] == 15 and src['stale'], f'alder følger den ældste fil (15 dage, over 8 -> gammel) ({src["age_days"]}, {src["stale"]})')
check(src['imported'][:10] == T.isoformat(), f'Sidst opdateret = den nyeste fil ({src["imported"]})')

print()
if fails:
    print(f'{len(fails)} FEJL:')
    for f in fails:
        print(' -', f)
    sys.exit(1)
print('Alle tests for Forsvundet hos Cisco (#260) bestået')
