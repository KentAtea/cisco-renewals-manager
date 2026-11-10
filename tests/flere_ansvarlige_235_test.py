"""#235 (v1.53.0) med #295 (v1.58.0): Datakontrol – kunder med flere serviceansvarlige. Kun aflæsning.

#295 (E3): kontrollen tæller pr. koncern (den øverste Navision-debitor). Konti uden QS-linje placeres på debitoren (E7) i
stedet for #228's navnekobling; konti uden debitor indgår ikke.

Ejerens beslutninger 04-11-2026 (issue #235, krav 1–8 og linjegrundlaget "alle aktuelle Service- og Licenslinjer") og
designspec issuecomment-6641808414 afsnit 4, 6, 10 og 15. Kontrollerer: Anna + uden ansvarlig udløser ikke kontrollen, Anna +
Bo gør, "uden ansvarlig" vises særskilt, også minor og licenser, linjer med udløb mere end 12 måneder fremme tæller, kun
sikkert koblede kunder (to kunder med ens/lignende navn blandes aldrig, usikker konto indgår ikke), Subscriptions påvirker
ikke listen, mærkets tal = antal kunder, søgning (kunde, debitornummer, medarbejder), sideskift, aflæsning skriver intet, og
rettelse med #229's funktion tager kunden ud af listen. Uden server. Kun opdigtede data (TESTKUNDE …, Anna, Bo, Carl).
Kør fra repo-roden: python tests/flere_ansvarlige_235_test.py"""
import os, sys, io, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import fixed_today
T = fixed_today.install('2026-11-16')
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, qs, owner_rules, kundekort, flere_ansvarlige as fa

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/flere_ansvarlige_235_test.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

END = T + datetime.timedelta(days=80)
FAR = T + datetime.timedelta(days=500)    # udløb mere end 12 måneder fremme – tæller også (beslutning 04-11-2026)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
ST = datetime.date(2026, 3, 1)
# (instans, serie, GU, konto-ID, kontonavn, ansvarlig i PMC-arket, debitornummer i QS, minor-forælder, slutdato)
SVC = [
    # ALFA (debitor 23501): konto 7001 (QS-match), 7002 (samme debitor) og 7003 (præcis Debitor Navn) – Anna 3 (heraf minor,
    # udfyldt af "samme Cisco-konto"), Bo 2 (én langt ude) og 7003 uden ansvarlig (samme kunde: Anna 2 = Bo 2 -> uafgjort, tom)
    ('235001', 'FOC2351', '9001', '7001', 'TESTKUNDE ALFA A/S', 'Anna', '23501', '', END),
    ('235002', 'FOC2352', '9001', '7001', 'TESTKUNDE ALFA A/S', 'Anna', '', '', END),
    ('235003', 'FOC2353', '9001', '7001', 'TESTKUNDE ALFA A/S', '', '', '235001', END),   # minor
    ('235021', 'FOC23521', '9003', '7003', 'TESTKUNDE ALFA A/S', '', '', '', END),
    ('235011', 'FOC23511', '9002', '7002', 'TESTKUNDE ALFA SYD A/S', 'Bo', '23501', '', END),
    ('235012', 'FOC23512', '9002', '7002', 'TESTKUNDE ALFA SYD A/S', 'Bo', '', '', FAR),
    # GAMMA (debitor 23503, kontonavn = Debitor Navn): Anna 3 + uden 2 -> IKKE i listen
    ('235301', 'FOC235301', '9301', '7301', 'TESTKUNDE GAMMA A/S', 'Anna', '', '', END),
    ('235302', 'FOC235302', '9301', '7301', 'TESTKUNDE GAMMA A/S', 'Anna', '', '', END),
    ('235303', 'FOC235303', '9301', '7301', 'TESTKUNDE GAMMA A/S', 'Anna', '', '', END),
    ('235304', 'FOC235304', '9301', '7301', 'TESTKUNDE GAMMA A/S', '', '', '', END),
    ('235305', 'FOC235305', '9301', '7301', 'TESTKUNDE GAMMA A/S', '', '', '', END),
    # DELTA (debitor 23504): Anna 1 + Bo 1 + Carl 1 -> i listen med 3 forskellige
    ('235401', 'FOC235401', '9401', '7401', 'TESTKUNDE DELTA A/S', 'Anna', '', '', END),
    ('235402', 'FOC235402', '9401', '7401', 'TESTKUNDE DELTA A/S', 'Bo', '', '', END),
    ('235403', 'FOC235403', '9401', '7401', 'TESTKUNDE DELTA A/S', 'Carl', '', '', END),
    # BETA: usikker konto med to ansvarlige (intet kundekort) + en anden kunde med lignende navn -> ingen af dem i listen
    ('235101', 'FOC235101', '9101', '7101', 'TESTKUNDE BETA ApS', 'Anna', '', '', END),
    ('235102', 'FOC235102', '9101', '7101', 'TESTKUNDE BETA ApS', 'Bo', '', '', END),
    ('235111', 'FOC235111', '9102', '7102', 'TESTKUNDE BETA APS DANMARK', 'Carl', '', '', END),
]
LIC = [('235501', 'PAK235501', '9003', '7003', 'TESTKUNDE ALFA A/S', '', '', '', END)]   # licens uden ansvarlig på ALFA
ALFA, GAMMA, DELTA = '23501', '23503', '23504'   # #295: koncernen = den øverste debitor


def ccwr(lines, cat):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, (inst, ser, gu, ec, ecn, _, _, parent, end) in enumerate(lines):
        row = {'Product /Offer Name': 'C9300-48P' if cat == 'service' else 'DNA-E-T', 'Subscription ID/Contract Number': '8%07d' % i,
               'Status': 'ACTIVE', 'Start Date': ST.strftime('%d-%b-%Y'), 'End Date': end.strftime('%d-%b-%Y'), 'PAK/Serial Number': ser,
               'Instance Number': inst, 'Service SKU': 'CON-SNT-C9300' if cat == 'service' else '', 'Service Level/Offer Type': 'SNT',
               'End Customer ID': ec, 'End Customer Name': ecn, 'End Customer GU': gu, 'End Customer GU Name': ecn, 'Item Type': 'CHASSIS',
               'Major/Minor': 'Minor' if parent else 'Major', 'Parent Instance Number': parent, 'Quantity': '1'}
        ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), cat + '.xlsx'); ccwr_lines.confirm(db, p['token'], cat + '.xlsx', '', cat)


H = list(qs.HEADERS.values())
def xdate(d): return (d - datetime.date(1899, 12, 30)).days
def qs_import(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Sheet1')
    ws.write_row(0, 0, H)
    for i, (inst, ser, no, name) in enumerate(rows):
        d = {h: '' for h in H}
        d.update({'TableName': 'Service', '[D Item Name]': 'C9300-48P', 'D Service Level': 'SNT', 'Debitor Navn': name,
                  'Debitor Nummer': no, 'Quantity': 1, 'InstansId': inst, 'SerieNummer': ser, '[D Item End Date]': xdate(END),
                  'Service Ansvarlig': '', 'KAM': '', 'Servicetilstand': 'Tilvalgt'})
        for j, h in enumerate(H):
            v = d.get(h, '')
            if isinstance(v, (int, float)): ws.write_number(1 + i, j, v)
            else: ws.write_string(1 + i, j, str(v))
    wb.close()
    p = qs.preview(db, b.getvalue(), 'qs.xlsx', 'Anna')
    qs.confirm(db, p['token'], 'Anna')


def pmc_import():
    pmc.save_import(db, 'pmc.xlsx', [
        {'row_number': i + 1, 'customer': ecn, 'product': 'C9300-48P', 'serial': ser, 'instance': inst, 'service': 'SNT',
         'expiry': end.strftime('%d-%m-%Y'), 'owner': own, 'customer_status': '', 'comment': '',
         'opportunity': '', 'selection': 'Tilvalgt', 'offer': ''}
        for i, (inst, ser, gu, ec, ecn, own, _, _, end) in enumerate(SVC) if own], {}, {})


def new_debitor(no, name):
    with sqlite3.connect(db) as c:
        kundekort.setup(c)
        c.execute("INSERT INTO kk_debitors(debitor_no,name,first_seen,updated) VALUES(?,?,?,?)", (no, name, T.isoformat(), T.isoformat()))
        kundekort._bump(c)


def place(account, no):
    kundekort.act(db, {'action': 'place_account', 'customer_id': account, 'debitor': no}, 'Anna')


def state():
    with sqlite3.connect(db) as c:
        return (c.execute('SELECT * FROM renewal_rows ORDER BY rid').fetchall(), c.execute('SELECT COUNT(*) FROM activity_log').fetchone(),
                c.execute('SELECT * FROM owner_rules ORDER BY id').fetchall(), c.execute('PRAGMA data_version').fetchone())


print('0) Opsætning (Cisco Service + Licenser, PMC-arket, debitorer fra QS og konti placeret på debitoren)')
ccwr(SVC, 'service')
ccwr(LIC, 'license')
pmc_import()
qs_import([('235001', 'FOC2351', '23501', 'TESTKUNDE ALFA A/S'), ('235011', 'FOC23511', '23501', 'TESTKUNDE ALFA A/S')])
new_debitor(GAMMA, 'TESTKUNDE GAMMA A/S')
new_debitor(DELTA, 'TESTKUNDE DELTA A/S')
for acc, no in (('7001', ALFA), ('7002', ALFA), ('7003', ALFA), ('7301', GAMMA), ('7401', DELTA)):
    place(acc, no)
renewal.rebuild(db, force=True)
with sqlite3.connect(db) as c:
    ck = dict(c.execute("SELECT customer_id,COALESCE(card_key,'') FROM renewal_rows WHERE src='cisco' GROUP BY customer_id").fetchall())
    own = {r[0]: r[1] or '' for r in c.execute("SELECT instance,owner FROM renewal_rows WHERE src='cisco'")}
check(ck.get('7001') == ALFA and ck.get('7002') == ALFA and ck.get('7003') == ALFA, f'Forudsætning: ALFA-kontiene hører til koncernen 23501 (fik {ck})')
check(ck.get('7301') == GAMMA and ck.get('7401') == DELTA, 'Forudsætning: GAMMA og DELTA står på deres debitor')
check(ck.get('7101') == '' and ck.get('7102') == '', 'Forudsætning: BETA-kontiene har ingen debitor')
check(own.get('235001') == 'Anna' and own.get('235011') == 'Bo' and own.get('235003') == 'Anna' and own.get('235021') == '' and own.get('235501') == '',
      f'Forudsætning: ansvarlige fra PMC-arket; konto 7003 uden ansvarlig (uafgjort) (fik {own})')

print('1) Hvem står i listen')
S0 = state()
R = fa.report(db)
by = {r['key']: r for r in R['rows']}
check(set(by) == {ALFA, DELTA}, f'Kun ALFA og DELTA (mindst to navngivne ansvarlige) står i listen (fik {sorted(by)})')
check(GAMMA not in by, 'Anna på 3 linjer + 2 uden ansvarlig udløser ikke kontrollen')
check(not any(r['name'].upper().startswith('TESTKUNDE BETA') for r in R['rows']), 'Usikker konto og lignende navn indgår ikke (aldrig navnelighed)')
check(R['count'] == len(R['rows']) == R['total'] == 2, f'Mærkets tal = antal kunder i listen (fik count {R["count"]}, total {R["total"]})')
a = by[ALFA]
check(a['owners'] == [{'owner': 'Anna', 'n': 3}, {'owner': 'Bo', 'n': 2}], f'ALFA: hver navngiven ansvarlig med antal linjer (fik {a["owners"]})')
check(a['none'] == 2, f'ALFA: linjer uden ansvarlig særskilt – service + licens (fik {a["none"]})')
check(a['total'] == 7 and a['service'] == 6 and a['license'] == 1, f'ALFA: alle aktuelle linjer, også minor, licens og udløb > 12 mdr. (fik {a["total"]}/{a["service"]}/{a["license"]})')
check(a['n_accounts'] == 3 and {x['id'] for x in a['accounts']} == {'7001', '7002', '7003'} and a['debitors'] == ['23501'],
      f'ALFA: 3 Cisco-konti og debitornummeret (fik {a["accounts"]}, {a["debitors"]})')
check(a['name'] == 'TESTKUNDE ALFA A/S', f'ALFA: kundekortets hovednavn (fik {a["name"]})')
d = by[DELTA]
check(len(d['owners']) == 3 and d['none'] == 0, 'DELTA: tre forskellige ansvarlige, ingen uden ansvarlig')
check(R['rows'][0]['key'] == ALFA, 'Flest linjer øverst')
check(R['has_data'] and not R['stale'], 'Der er data, og overblikket er ikke forældet')

print('2) #229\'s vindue tæller de samme linjer')
with sqlite3.connect(db) as c:
    P = owner_rules.plan(c, db, {'customer_id': a['customer_id'], 'action': 'set', 'owner': ''})
check(P['scope'] == 'koncern' and P['key'] == ALFA and P['total'] == a['total'], f'Vinduet åbnes for hele kunden med samme antal linjer (fik {P["scope"]} {P["total"]})')
check({x['owner']: x['n'] for x in P['now']} == {'Anna': 3, 'Bo': 2, '': 2}, f'"Nu" i vinduet = kontrollens tal (fik {P["now"]})')

print('3) Subscriptions og periodehistorik påvirker ikke listen')
with sqlite3.connect(db) as c:
    c.execute("INSERT INTO renewal_rows(ident,src,category,customer,customer_id,owner,card_key,minor) VALUES('SUB-X','cisco','subscription','TESTKUNDE GAMMA A/S','7301','Bo',?,0)", (GAMMA,))
R3 = fa.report(db)
check({r['key'] for r in R3['rows']} == {ALFA, DELTA}, 'En subscription med en anden ansvarlig gør ikke GAMMA til et fund')
with sqlite3.connect(db) as c:
    c.execute("DELETE FROM renewal_rows WHERE ident='SUB-X'")
    # krav 3-eksemplet direkte: GAMMA med Anna + linjer uden ansvarlig (og et navn med mellemrum omkring) er ikke et fund
    c.execute("UPDATE renewal_rows SET owner='' WHERE instance IN ('235304','235305')")
    c.execute("UPDATE renewal_rows SET owner=' Anna ' WHERE instance='235303'")
check(GAMMA not in {r['key'] for r in fa.report(db)['rows']}, 'Anna + 2 linjer uden ansvarlig (krav 3-eksemplet) udløser ikke kontrollen')
renewal.rebuild(db, force=True)

print('4) Søgning og sideskift')
check([r['key'] for r in fa.report(db, 'gamma')['rows']] == [], 'Søgning på en kunde, der ikke er et fund: tom')
check([r['key'] for r in fa.report(db, '23501')['rows']] == [ALFA], 'Søgning på debitornummer')
check([r['key'] for r in fa.report(db, 'carl')['rows']] == [DELTA], 'Søgning på medarbejder')
check([r['key'] for r in fa.report(db, 'alfa syd')['rows']] == [ALFA], 'Søgning på et Cisco-kontonavn under kunden')
Rq = fa.report(db, 'ingen-kunde-hedder-sådan')
check(Rq['total'] == 0 and Rq['count'] == 2, 'Ingen søgeresultater: mærket viser fortsat antal kunder i kontrollen')
p1, p2 = fa.report(db, '', 0, 1), fa.report(db, '', 1, 1)
check([r['key'] for r in p1['rows'] + p2['rows']] == [ALFA, DELTA] and p1['total'] == 2, 'Sideskift: ingen kunde springes over eller gentages')

print('5) Aflæsning skriver intet')
check(state()[:3] == S0[:3], 'Overblik, aktivitetslog og regler er uændrede efter aflæsning')
with sqlite3.connect(db) as c:
    dv = c.execute('PRAGMA data_version').fetchone()
    fa.report(db); fa.report(db, 'anna')
    check(c.execute('PRAGMA data_version').fetchone() == dv, 'Ingen skrivning i databasen under aflæsning')

print('6) Rettelse med #229 for hele kunden tager kunden ud af listen')
with sqlite3.connect(db) as c:
    P = owner_rules.plan(c, db, {'customer_id': '7002', 'action': 'set', 'owner': 'Anna'})
res = owner_rules.save(db, {'customer_id': '7002', 'action': 'set', 'owner': 'Anna', 'key_check': P['key_check']}, 'Anna')
check(res['changed'] == 4, f'4 linjer ændret (Bo 2 + uden ansvarlig 2) (fik {res["changed"]})')
R6 = fa.report(db)
check([r['key'] for r in R6['rows']] == [DELTA] and R6['count'] == 1, 'ALFA er væk, og mærket er talt ned til 1')
with sqlite3.connect(db) as c:
    P = owner_rules.plan(c, db, {'customer_id': '7002', 'action': 'auto'})
owner_rules.save(db, {'customer_id': '7002', 'action': 'auto', 'key_check': P['key_check']}, 'Anna')
check({r['key'] for r in fa.report(db)['rows']} == {ALFA, DELTA}, '"Brug automatisk ansvarlig" -> ALFA er tilbage i listen')

print('7) Tom database og overblik uden kundekort')
empty = os.path.abspath('tdb/flere_ansvarlige_235_empty.db')
for x in (empty, empty + '-wal', empty + '-shm'):
    if os.path.exists(x): os.remove(x)
E0 = fa.report(empty)
check(E0['count'] == 0 and not E0['has_data'] and E0['rows'] == [], 'Ingen database/ingen Cisco-linjer: tomt og "ingen data"')
check(not os.path.exists(empty), 'Aflæsningen opretter ingen database')

print()
print('FEJL: ' + str(len(fails)) if fails else 'Alle kontroller bestået')
sys.exit(1 if fails else 0)
