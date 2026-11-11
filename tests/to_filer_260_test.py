"""#260 første skridt: Service som to filer (Active + Signed_Overdue) i begge rækkefølger.

Uden server, isoleret testdatabase, kun opdigtede data. Facit er skrevet i hånden herunder.

Kunder ALFA (2601), BETA (2602), GAMMA (2603), DELTA (2604), EPSILON (2605) – hver én ACTIVE-linje (instans 26010x).
Active-fil:          5 ACTIVE-linjer (alle fem kunder).
Signed_Overdue-fil:  ALFA og BETA: SIGNED-række for næste periode (samme kontrakt + instans, start dagen efter slut, #204)
                     GAMMA: OVERDUE-række på en anden instans (2603099).
                     3 af 5 kunder -> før rettelsen en "komplet" fil, der markerede Active-filens linjer forsvundet; i den
                     anden rækkefølge markerede Active-filen SIGNED-/OVERDUE-rækkerne og overskrev SIGNED-rækkerne (samme nøgle).
Reglen (ccwr_lines.protected_imports): en gemt linje, der sidst kom fra en fil uden fælles status med den nye fil, røres ikke.
Facit efter begge filer (begge rækkefølger): 8 linjer i seneste eksport (5 ACTIVE + 2 SIGNED + 1 OVERDUE), 0 "ikke i seneste
eksport", 0 'gone' i historikken, ALFA og BETA = Booket (Cisco) i overblikket, Datakontrol kontrol 6 = 0 i forhåndsvisningen.
Derefter:
  R1 samme Active-fil igen                                 -> intet ændret (8 / 0)
  R2 Active-fil uden EPSILON                               -> EPSILON ikke i seneste eksport (1), 'gone' 1; SIGNED/OVERDUE urørt
  R3 Signed_Overdue-fil uden GAMMAs OVERDUE                -> GAMMAs OVERDUE ikke i seneste eksport (2 i alt); ACTIVE urørt
  R4 ALFAs næste periode er nu ACTIVE (start = SIGNED-rækkens start), gammel periode væk
                                                           -> ALFAs SIGNED-linje opdateres til ACTIVE (samme nøgle, ingen dublet),
                                                              den gamle periode bliver "ikke i seneste eksport"; 5 linjer i alt
  R5 én samlet fil med alle statusser (som før #260)       -> en manglende linje markeres som før
  R6 (review AFL-299-2 fund 2) samme Signed_Overdue-eksport i to udgaver uden fælles status (SIGNED-only -> OVERDUE-only og
     omvendt) -> den gamle række markeres (samme statusgruppe), Active urørt, ingen falsk Booket (Cisco)
  R7 (review AFL-299-7) to filer uden fælles status, hvor ingen er en ren Signed_Overdue-fil (ACTIVE -> EXPIRED) -> som før #260:
     den nye fil er seneste eksport for alle gemte linjer
Kør fra repo-roden: python tests/to_filer_260_test.py
"""
import os, sys, io, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('tests'))
import fixed_today
T = fixed_today.install('2026-11-16')
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, renewal, datakontrol

os.makedirs('tdb', exist_ok=True)
fails = []


def check(ok, msg):
    print(('  OK   ' if ok else '  FEJL ') + msg, flush=True)
    if not ok:
        fails.append(msg)


D = datetime.timedelta
F = lambda d: d.strftime('%d-%b-%Y')
END = T + D(40)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
CUST = {'2601': 'TESTKUNDE ALFA A/S', '2602': 'TESTKUNDE BETA A/S', '2603': 'TESTKUNDE GAMMA A/S', '2604': 'TESTKUNDE DELTA A/S',
        '2605': 'TESTKUNDE EPSILON A/S'}


def svc(cust, inst, **kw):
    d = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '926' + cust[-1], 'Status': 'ACTIVE',
         'End Date': F(END), 'Start Date': F(END - D(364)), 'PAK/Serial Number': 'FOC' + inst, 'Instance Number': inst,
         'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': cust, 'End Customer Name': CUST[cust],
         'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
    d.update(kw)
    return d


def signed(cust, inst):
    return svc(cust, inst, Status='SIGNED', **{'Start Date': F(END + D(1)), 'End Date': F(END + D(365))})


ACTIVE = [svc(k, k + '01') for k in CUST]
SIGNED = [signed('2601', '260101'), signed('2602', '260201'), svc('2603', '2603099', Status='OVERDUE')]


def xlsx(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, r in enumerate(rows):
        ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
    wb.close()
    return b.getvalue()


def fresh(name):
    db = os.path.abspath(f'tdb/to_filer_260_{name}.db')
    for ext in ('', '-wal', '-shm'):
        if os.path.exists(db + ext):
            os.remove(db + ext)
    app.DB = Path(db)
    app.init()
    return db


def imp(db, rows, name):
    p = ccwr_lines.preview(db, xlsx(rows), name)
    dk = datakontrol.preview(db, p['token'])
    res = ccwr_lines.confirm(db, p['token'], name, '', 'service')
    renewal.rebuild(db)
    return p, dk, res


def state(db):
    with sqlite3.connect(db) as c:
        latest = c.execute("SELECT COUNT(*) FROM ccwr_lines WHERE category='service' AND in_latest=1").fetchone()[0]
        stale = c.execute("SELECT COUNT(*) FROM ccwr_lines WHERE category='service' AND in_latest=0").fetchone()[0]
        gone = c.execute("SELECT COUNT(*) FROM ccwr_history WHERE field='gone'").fetchone()[0]
        rows = {r[0]: r[1:] for r in c.execute("SELECT line_key,status,start_date_iso,in_latest FROM ccwr_lines WHERE category='service'")}
        nxt = {r[0]: r[1] for r in c.execute("SELECT instance,cisco_next FROM renewal_rows WHERE src='cisco' AND minor=0")}
    return latest, stale, gone, rows, nxt


def k6(dk):
    return sum(x['lines'] for x in dk.get('service', {}).get('k6', []))


for order, files in (('active_foerst', (('Active', ACTIVE), ('Signed_Overdue', SIGNED))),
                     ('signed_foerst', (('Signed_Overdue', SIGNED), ('Active', ACTIVE)))):
    print(f'\n== To Service-filer, rækkefølge: {files[0][0]} -> {files[1][0]}')
    db = fresh(order)
    imp(db, files[0][1], f'CCWR_Service_{files[0][0]}.xlsx')
    p, dk, res = imp(db, files[1][1], f'CCWR_Service_{files[1][0]}.xlsx')
    check(not p['partial'].get('service'), f'anden fil er komplet inden for sine statusser (partial={p["partial"]})')
    check(k6(dk) == 0, f'forhåndsvisningen: Datakontrol kontrol 6 = 0 ({k6(dk)})')
    latest, stale, gone, rows, nxt = state(db)
    check((latest, stale, gone) == (8, 0, 0), f'8 linjer i seneste eksport, 0 ikke i seneste, 0 forsvundet ({latest}, {stale}, {gone})')
    check(sum(1 for v in rows.values() if v[0] == 'SIGNED') == 2, 'begge SIGNED-rækker er gemt som egne linjer (ingen overskrivning)')
    check(sum(1 for v in rows.values() if v[0] == 'ACTIVE') == 5, 'alle fem ACTIVE-linjer er gemt')
    check(bool(nxt.get('260101')) and bool(nxt.get('260201')), f'#204: ALFA og BETA er Booket (Cisco) i overblikket ({nxt.get("260101")!r}, {nxt.get("260201")!r})')
    check(not nxt.get('260301'), 'GAMMA (ingen SIGNED) er ikke Booket (Cisco)')
    check(len([k for k in nxt if k]) == 6, f'6 linjer i overblikket (5 ACTIVE + GAMMAs OVERDUE; SIGNED er ingen linje) ({len(nxt)})')

    print('-- R1: samme Active-fil igen')
    before = state(db)[3]
    imp(db, ACTIVE, 'CCWR_Service_Active.xlsx')
    latest, stale, gone, rows, nxt = state(db)
    check((latest, stale, gone) == (8, 0, 0) and set(rows) == set(before), f'intet ændret ({latest}, {stale}, {gone}, {len(rows)} nøgler)')

    print('-- R2: Active-fil uden EPSILON')
    p, dk, res = imp(db, ACTIVE[:4], 'CCWR_Service_Active.xlsx')
    latest, stale, gone, rows, nxt = state(db)
    check((latest, stale, gone) == (7, 1, 1), f'EPSILON ikke i seneste eksport og registreret forsvundet ({latest}, {stale}, {gone})')
    check(k6(dk) == 1, f'forhåndsvisningen viste EPSILON i kontrol 6 ({k6(dk)})')
    check(sum(1 for v in rows.values() if v[0] in ('SIGNED', 'OVERDUE') and v[2]) == 3, 'SIGNED/OVERDUE er urørt')

    print('-- R3: Signed_Overdue-fil uden GAMMAs OVERDUE')
    imp(db, SIGNED[:2], 'CCWR_Service_Signed_Overdue.xlsx')
    latest, stale, gone, rows, nxt = state(db)
    check((latest, stale) == (6, 2), f'GAMMAs OVERDUE ikke i seneste eksport; ACTIVE urørt ({latest}, {stale})')
    check(bool(nxt.get('260101')), 'ALFA er stadig Booket (Cisco)')

    print('-- R4: ALFAs næste periode er nu ACTIVE, den gamle periode er væk')
    rolled = [svc('2601', '260101', **{'Start Date': F(END + D(1)), 'End Date': F(END + D(365))})] + ACTIVE[1:4]
    imp(db, rolled, 'CCWR_Service_Active.xlsx')
    latest, stale, gone, rows, nxt = state(db)
    alfa = {k: v for k, v in rows.items() if '260101' in k}
    live = [v for v in alfa.values() if v[2]]
    check(len(alfa) == 2 and len(live) == 1 and live[0][0] == 'ACTIVE' and live[0][1] == (END + D(1)).isoformat(),
          f'ALFA: SIGNED-linjen er nu ACTIVE (samme nøgle), gammel periode ikke i seneste eksport ({alfa})')
    check(latest == 5, f"ingen dublet: 5 linjer i seneste eksport (ALFA ny periode + BETA, GAMMA og DELTA ACTIVE + BETA SIGNED) ({latest})")

# gone_n: SIGNED-rækkens enhed (260101) findes stadig i Active-filen og er derfor ikke forsvundet; OVERDUE-rækkens enhed (2603099)
# findes ingen andre steder og registreres som forsvundet. booked: kun en SIGNED-række i den nyeste udgave giver Booket (Cisco).
for first, second, label, gone_n, booked in (
        (SIGNED[:1], [svc('2603', '2603099', Status='OVERDUE')], 'SIGNED-only -> OVERDUE-only', 0, set()),
        ([svc('2603', '2603099', Status='OVERDUE')], SIGNED[:1], 'OVERDUE-only -> SIGNED-only', 1, {'260101'})):
    print(f'\n== R6 (review AFL-299-2 fund 2): samme Signed_Overdue-eksport, {label}')
    db = fresh('r6_' + label.split()[0].replace('-', '_').lower())
    imp(db, ACTIVE, 'CCWR_Service_Active.xlsx')
    imp(db, first, 'CCWR_Service_Signed_Overdue.xlsx')
    p, dk, res = imp(db, second, 'CCWR_Service_Signed_Overdue.xlsx')
    latest, stale, gone, rows, nxt = state(db)
    old = [v for k, v in rows.items() if v[0] == first[0]['Status']]
    check(len(old) == 1 and old[0][2] == 0, f'den gamle udgaves {first[0]["Status"]}-række er ikke i seneste eksport ({old})')
    check(sum(1 for v in rows.values() if v[0] == 'ACTIVE' and v[2]) == 5, 'Active-filens linjer er urørte')
    check(gone == gone_n, f'historikken: {gone_n} enhed(er) forsvundet ({gone})')
    check(k6(dk) == 0, f'forhåndsvisningens kontrol 6 = 0 – kunden har stadig linjer fra Active-filen ({k6(dk)})')
    check({k for k, v in nxt.items() if v} == booked, f'Booket (Cisco) kun ved en SIGNED-række i nyeste udgave ({ {k: v for k, v in nxt.items() if v} })')

print('\n== R7 (review AFL-299-7): to filer uden fælles status, hvor ingen er en Signed_Overdue-fil, behandles som før #260')
db = fresh('r7')
imp(db, ACTIVE, 'CCWR_Service_A.xlsx')
expired = [svc(k, k + '01', Status='EXPIRED') for k in list(CUST)[:4]]   # samme 4 enheder med en ny status, EPSILON mangler
p, dk, res = imp(db, expired, 'CCWR_Service_B.xlsx')
latest, stale, gone, rows, nxt = state(db)
check((latest, stale, gone) == (4, 1, 1), f'den nye fil er seneste eksport for alle: EPSILON markeres, ingen beskyttes ({latest}, {stale}, {gone})')
check(len(rows) == 5 and {v[0] for v in rows.values() if v[2]} == {'EXPIRED'}, f'de 4 enheder er opdateret på samme nøgle (ingen dubletter) ({rows})')
check(k6(dk) == 1, f'forhåndsvisningen viste EPSILON i kontrol 6 ({k6(dk)})')

print('\n== R5: én samlet fil med alle statusser (som før #260)')
db = fresh('samlet')
imp(db, ACTIVE + SIGNED, 'CCWR_Service_alle.xlsx')
latest, stale, gone, rows, nxt = state(db)
check((latest, stale) == (8, 0), f'8 linjer ({latest}, {stale})')
imp(db, ACTIVE[:4] + SIGNED, 'CCWR_Service_alle.xlsx')
latest, stale, gone, rows, nxt = state(db)
check((latest, stale, gone) == (7, 1, 1), f'EPSILON markeres som før ({latest}, {stale}, {gone})')
imp(db, ACTIVE[:4] + SIGNED[:2], 'CCWR_Service_alle.xlsx')
latest, stale, gone, rows, nxt = state(db)
check((latest, stale) == (6, 2), f'GAMMAs OVERDUE markeres som før ({latest}, {stale})')

print()
if fails:
    print(f'{len(fails)} FEJL:')
    for f in fails:
        print(' -', f)
    sys.exit(1)
print('Alle tests for to Service-filer (#260) bestået')
