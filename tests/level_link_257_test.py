"""#257 del 1, PR A: PMC- og QS-rækker kobles til Ciscos linje på instans + serviceniveau (+ slutdato).

Ejerens beslutning 08-11-2026 (issuecomment-6726693411), i del 1 efter beslutningen 09-11-2026 (issuecomment-6735008003):
1. En PMC-/QS-række kobles til den Cisco-linje, der har samme instansnummer OG samme serviceniveau. Er der stadig flere,
   bruges slutdatoen. Er der stadig flere eller ingen, er koblingen usikker (som i dag) – intet gættes.
2. Uden serviceniveau i rækken gælder den nuværende regel (instans, ellers serie) uændret.
3. #207 og #252 gælder uændret.

PMC-arket:
  A  To samtidige kontrakter (SNTP + SSSNP) på samme instans: hver PMC-række på sin egen linje (status, kommentar, værdi,
     ansvarlig). Datakontrol 3 viser dem ikke længere.
  B  To linjer med samme serviceniveau: slutdatoen afgør; den anden linje får ingen PMC-række.
  C  Stadig flere (samme serviceniveau og slutdato): som i dag – PMC-rækken gælder for begge, og Datakontrol 3 viser den.
  D  PMC-række uden serviceniveau: som i dag (begge linjer).
  E  Én Cisco-linje med et andet serviceniveau: som i dag (koblet – intet går tabt).
  F  Servicetilstand (E) følger den koblede række: Fravalgt på SNTP gør ikke SSSNP Fravalgt (før: "Blandet").
  G  Tommarkør i serviceniveauet (#252): som uden serviceniveau.
  H  #204: en SIGNED-række for næste periode kan ikke få PMC-rækken (også når PMC-datoen er den nye periodes).
  J  To ens PMC-rækker (samme instans, serviceniveau og slutdato): den første kobles, den anden står som "Kun i PMC" (som før).
  K  En ombygning mere ændrer intet; regelversionen er talt op.
QS-filen:
  Q1 SNTP- og SSSNP-linjen på samme instans matches hver til sin Cisco-linje (qs_id og QS' ansvarlige kun på den rigtige).
  Q2 Samme serviceniveau og slutdato på to linjer: Kræver afklaring – noten "… med samme instansnummer og serviceniveau."
  Q3 QS-linje uden serviceniveau mod to linjer: Kræver afklaring – noten "… QS-linjen har intet serviceniveau."
  Q4 Én Cisco-linje med et andet serviceniveau: sikkert matchet som før.
  Q5 Slutdatoen afgør mellem to linjer med samme serviceniveau.
  Q6 Beregningsmarkøren er talt op (en gammel forhåndsvisning kan ikke gemmes med den gamle regel).
Uden server. Kun opdigtede data (TESTKUNDE …, Anna/Bo/Carl). Fast dato. Kør fra repo-roden: python tests/level_link_257_test.py"""
import os, sys, io, sqlite3, datetime, json
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import fixed_today
T = fixed_today.install('2026-11-16')
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, activity, navstate, datakontrol, qs, level_link

os.makedirs('tdb', exist_ok=True)
DB = os.path.abspath('tdb/level_link_257.db')
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
D = lambda n: T + datetime.timedelta(days=n)
FMT = lambda d: d.strftime('%d-%b-%Y')
CUST = 'TESTKUNDE NIVEAU A/S'
X, Y, Z, W, V, G, U, J, L = '2570001', '2570002', '2570003', '2570004', '2570005', '2570006', '2570007', '2570008', '2570009'
M1, M2, M3, M4 = '2570011', '2570012', '2570013', '2570014'   # review AFL-289-2: Servicetilstand fra flere PMC-rækker


def svc(inst, level, contract, end, start=None, status='ACTIVE'):
    return {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': contract, 'Status': status, 'End Date': FMT(end),
            'Start Date': FMT(start or end - datetime.timedelta(days=364)), 'Instance Number': inst, 'PAK/Serial Number': 'FOC' + inst,
            'End Customer ID': '7257', 'End Customer Name': CUST, 'Quantity': '1', 'Service SKU': 'CON-' + level + '-C9300',
            'Service Level/Offer Type': level, 'Item Type': 'CHASSIS', 'Major/Minor': 'Major'}


CISCO = [
    svc(X, 'SNTP', '88000001', D(30)), svc(X, 'SSSNP', '88000002', D(60)),                     # A/F: to samtidige kontrakter
    svc(Y, 'SNT', '88000003', D(30)), svc(Y, 'SNT', '88000004', D(200)),                       # B: slutdatoen afgør
    svc(Z, 'SNT', '88000005', D(40)), svc(Z, 'SNT', '88000006', D(40)),                        # C: stadig flere
    svc(W, 'SNT', '88000007', D(50)), svc(W, 'SSSNP', '88000008', D(50)),                      # D: PMC uden serviceniveau
    svc(V, 'SSSNP', '88000009', D(70)),                                                        # E: én linje, andet niveau
    svc(G, 'SNT', '88000010', D(80)), svc(G, 'SSSNP', '88000011', D(80)),                      # G: tommarkør
    svc(U, 'SNT', '88000012', D(20)), svc(U, 'SNT', '88000012', D(385), start=D(21), status='SIGNED'),   # H: #204
    svc(J, 'SNT', '88000013', D(90)),                                                          # J: to ens PMC-rækker
    svc(L, 'SNTP', '88000014', D(10), status='EXPIRED'), svc(L, 'SNTP', '88000014', D(375), start=D(11)),   # L: gammel + ny periode
    svc(L, 'SSSNP', '88000015', D(100)),                                                       #    og en anden kontrakt
    svc(M1, 'SNTP', '88000016', D(110)), svc(M2, 'SNTP', '88000017', D(110)), svc(M3, 'SNTP', '88000018', D(110)),   # M: to PMC-rækker
    svc(M4, 'SNTP', '88000019', D(120)), svc(M4, 'SSSNP', '88000020', D(120)),                   #    på samme linje
]


def imp_cisco(rows, name='service.xlsx'):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(3, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(5, 0, HDR)
    for i, r in enumerate(rows):
        ws.write_row(6 + i, 0, [r.get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(DB, b.getvalue(), name)
    ccwr_lines.confirm(DB, p['token'], name, '', 'service')


def prow(n, inst, level, end, status='', comment='', opp='', owner='Bo', selection='Tilvalgt'):
    return {'row_number': n, 'customer': CUST, 'product': 'C9300-48P', 'serial': 'FOC' + inst, 'instance': inst, 'service': level,
            'expiry': end.strftime('%d-%m-%Y'), 'd_item_end': end.strftime('%d-%m-%Y'), 'owner': owner, 'customer_status': status,
            'comment': comment, 'opportunity': opp, 'selection': selection, 'offer': ''}


PMC = [
    prow(1, X, 'SNTP', D(30), 'Afventer kunden', 'Kommentar SNTP', '1000', 'Bo', 'Fravalgt'),
    prow(2, X, 'SSSNP', D(60), 'Tilbud sendt', 'Kommentar SSSNP', '500', 'Carl', 'Tilvalgt'),
    prow(3, Y, 'SNT', D(200), 'Afventer salg', 'Kommentar Y', '300'),
    prow(4, Z, 'SNT', D(40), 'Afventer kunden', 'Kommentar Z', '200'),
    prow(5, W, '', D(50), 'Tilbud sendt', 'Kommentar W', '100'),
    prow(6, V, 'SNT', D(70), 'Afventer kunden', 'Kommentar V', '50'),
    prow(7, G, '-', D(80), 'Tilbud sendt', 'Kommentar G', '40'),
    prow(8, U, 'SNT', D(385), 'Afventer kunden', 'Kommentar U', '30'),
    prow(9, J, 'SNT', D(90), 'Afventer kunden', 'Første række', '20'),
    prow(10, J, 'SNT', D(90), 'Tilbud sendt', 'Anden række', '10'),
    prow(11, L, 'SNTP', D(10), 'Afventer kunden', 'Kommentar L SNTP', '15'),
    prow(12, L, 'SSSNP', D(100), 'Tilbud sendt', 'Kommentar L SSSNP', '25'),
    prow(13, M1, 'SNTP', D(110), 'Afventer kunden', 'M1 første', '5', selection=''),          # tom + Fravalgt
    prow(14, M1, 'SNTP', D(110), '', 'M1 anden', '5', selection='Fravalgt'),
    prow(15, M2, 'SNTP', D(110), 'Afventer kunden', 'M2 første', '5', selection='Fravalgt'),  # Fravalgt + Tilvalgt
    prow(16, M2, 'SNTP', D(110), '', 'M2 anden', '5', selection='Tilvalgt'),
    prow(17, M3, 'SNTP', D(110), 'Afventer kunden', 'M3 første', '5', selection='Tilvalgt'),  # omvendt rækkefølge
    prow(18, M3, 'SNTP', D(110), '', 'M3 anden', '5', selection='Fravalgt'),
    prow(19, M4, 'SNTP', D(120), 'Afventer kunden', 'M4 SNTP første', '5', selection=''),     # to serviceniveauer:
    prow(20, M4, 'SNTP', D(120), '', 'M4 SNTP anden', '5', selection='Fravalgt'),             #   tom + Fravalgt på SNTP,
    prow(21, M4, 'SSSNP', D(120), 'Tilbud sendt', 'M4 SSSNP', '5', selection='Tilvalgt'),     #   Tilvalgt på SSSNP
]

for s in ('', '-wal', '-shm', '-journal'):
    if os.path.exists(DB + s): os.remove(DB + s)
app.DB = Path(DB)
app.init()
activity.set_context('Bo', 'testprofil')
imp_cisco(CISCO)
pmc.save_import(DB, 'pmc.xlsx', PMC, {}, {})


def lines():
    renewal.rebuild(DB, force=True)
    with sqlite3.connect(DB) as c:
        c.row_factory = sqlite3.Row
        return [dict(r) for r in c.execute("SELECT * FROM renewal_rows WHERE customer=? ORDER BY instance,service_level,end_iso", (CUST,))]
def by(rows, inst, level=None, end=None):
    return [r for r in rows if r['instance'] == inst and r['src'] == 'cisco' and (level is None or r['service_level'] == level)
            and (end is None or r['end_iso'] == end.isoformat())]
def q(sql, *a):
    with sqlite3.connect(DB) as c:
        return c.execute(sql, a).fetchall()
def pid(n):
    return q('SELECT id FROM pmc_rows WHERE row_number=? AND import_id=(SELECT MAX(id) FROM pmc_imports)', n)[0][0]


rows = lines()
print('A  To samtidige kontrakter (SNTP + SSSNP) på samme instans:')
a, b = by(rows, X, 'SNTP')[0], by(rows, X, 'SSSNP')[0]
check(a['pmc_id'] == pid(1) and a['in_pmc'] == 'instance' and a['customer_status'] == 'Afventer kunden' and a['comment'] == 'Kommentar SNTP'
      and a['value'] == 1000.0 and a['owner'] == 'Bo', f'SNTP-linjen har SNTP-rækken ({a["customer_status"]!r}, {a["comment"]!r}, {a["value"]}, {a["owner"]!r})')
check(b['pmc_id'] == pid(2) and b['customer_status'] == 'Tilbud sendt' and b['comment'] == 'Kommentar SSSNP' and b['value'] == 500.0
      and b['owner'] == 'Carl', f'SSSNP-linjen har SSSNP-rækken ({b["customer_status"]!r}, {b["comment"]!r}, {b["value"]}, {b["owner"]!r})')

print('B  To linjer med samme serviceniveau – slutdatoen afgør:')
y1, y2 = by(rows, Y, 'SNT', D(30))[0], by(rows, Y, 'SNT', D(200))[0]
check(y2['pmc_id'] == pid(3) and y2['customer_status'] == 'Afventer salg', f'Linjen med PMC-rækkens slutdato har rækken ({y2["customer_status"]!r})')
check(y1['pmc_id'] is None and y1['in_pmc'] == '' and (y1['customer_status'] or '') == '' and y1['value'] is None,
      f'Den anden linje får ingen PMC-række ({y1["in_pmc"]!r}, {y1["customer_status"]!r}, {y1["value"]})')

print('C  Stadig flere (samme serviceniveau og slutdato) – som i dag:')
zz = by(rows, Z)
check(len(zz) == 2 and all(r['pmc_id'] == pid(4) and r['customer_status'] == 'Afventer kunden' for r in zz),
      f'PMC-rækken gælder for begge linjer som før ({[(r["pmc_id"], r["customer_status"]) for r in zz]})')

print('D  PMC-række uden serviceniveau – som i dag:')
ww = by(rows, W)
check(len(ww) == 2 and all(r['pmc_id'] == pid(5) and r['customer_status'] == 'Tilbud sendt' for r in ww),
      f'Begge linjer har rækken ({[(r["service_level"], r["pmc_id"]) for r in ww]})')

print('E  Én Cisco-linje med et andet serviceniveau – som i dag:')
v = by(rows, V)[0]
check(v['pmc_id'] == pid(6) and v['customer_status'] == 'Afventer kunden' and v['comment'] == 'Kommentar V',
      f'Linjen er stadig koblet – intet går tabt ({v["pmc_id"]}, {v["customer_status"]!r})')

print('F  Servicetilstand (E) følger den koblede række:')
check(a['nav'] == navstate.FRAVALGT and a['rule'] == 'optout' and a['counts'] == 0,
      f'SNTP-linjen er Fravalgt ({a["nav"]!r}, {a["rule"]!r})')
check(b['nav'] == navstate.TILVALGT and b['rule'] != 'optout' and b['counts'] == 1,
      f'SSSNP-linjen er Tilvalgt og tæller ({b["nav"]!r}, {b["rule"]!r}) – før: "Blandet" på begge')
with sqlite3.connect(DB) as c:
    ni, ns = navstate.load(c)
check(navstate.lookup(ni, ns, X, 'FOC' + X) == navstate.MIXED,
      'navstate.lookup (pr. instans – Find enhed, KAM-pakke, EA Finder) er uændret: "Blandet"')
check(navstate.lookup_line((ni, ns), 'x', X, 'FOC' + X) == navstate.MIXED, 'navstate.lookup_line uden ekstra oplysninger = lookup')

print('G  Tommarkør i serviceniveauet (#252) – som uden serviceniveau:')
gg = by(rows, G)
check(len(gg) == 2 and all(r['pmc_id'] == pid(7) for r in gg), f'"-" er et tomt felt: begge linjer har rækken ({[r["pmc_id"] for r in gg]})')

print('H  #204: SIGNED-rækken for næste periode får ikke PMC-rækken:')
uu = by(rows, U)
check(len(uu) == 1 and uu[0]['end_iso'] == D(20).isoformat() and uu[0]['pmc_id'] == pid(8) and uu[0]['cisco_next'],
      f'Den nuværende linje har PMC-rækken og Ciscos næste periode ({[(r["end_iso"], r["pmc_id"], r["cisco_next"]) for r in uu]})')

print('J  To ens PMC-rækker (samme instans, serviceniveau og slutdato):')
jj = by(rows, J)
only = [r for r in rows if r['src'] == 'pmc' and r['instance'] == J]
check(len(jj) == 1 and jj[0]['pmc_id'] == pid(9) and jj[0]['comment'] == 'Første række', f'Den første række kobles ({jj[0]["comment"]!r})')
check(len(only) == 1 and only[0]['pmc_id'] == pid(10) and only[0]['rule'] == 'pmc_only', 'Den anden står som "Kun i PMC" (som før)')

print('L  Gammel og ny periode på samme kontrakt (samme fornyelse) + en anden kontrakt på samme enhed:')
ll = by(rows, L, 'SNTP')
l2 = by(rows, L, 'SSSNP')[0]
check(len(ll) == 2 and all(r['pmc_id'] == pid(11) for r in ll), f'Begge perioder på kontrakten har SNTP-rækken som i dag ({[(r["end_iso"], r["pmc_id"]) for r in ll]})')
check(l2['pmc_id'] == pid(12) and l2['customer_status'] == 'Tilbud sendt', f'Den anden kontrakt har SSSNP-rækken ({l2["pmc_id"]}, {l2["customer_status"]!r})')
lh = q("SELECT period,status,comment FROM period_history WHERE key=?", 'I:' + L)
check(lh == [(D(10).isoformat(), 'Afventer kunden', 'Kommentar L SNTP')],
      f'Den gamle periodes status står i historikken som ved ethvert periodeskift – ikke SSSNP-rækkens ({lh})')

print('M  Servicetilstand fra flere PMC-rækker på samme linje (review AFL-289-2):')
m1, m2, m3 = by(rows, M1)[0], by(rows, M2)[0], by(rows, M3)[0]
check(m1['nav'] == navstate.FRAVALGT and m1['rule'] == 'optout' and m1['counts'] == 0,
      f'Tom + Fravalgt -> Fravalgt, tæller ikke ({m1["nav"]!r}, {m1["rule"]!r}, {m1["counts"]})')
check(m2['nav'] == navstate.MIXED and m2['rule'] != 'optout' and m2['counts'] == 1,
      f'Fravalgt + Tilvalgt -> Blandet, tæller ({m2["nav"]!r}, {m2["rule"]!r}, {m2["counts"]})')
check(m3['nav'] == navstate.MIXED and m3['rule'] != 'optout' and m3['counts'] == 1,
      f'Omvendt rækkefølge giver samme resultat ({m3["nav"]!r}, {m3["rule"]!r}, {m3["counts"]})')
check(m1['pmc_id'] == pid(13) and m1['comment'] == 'M1 første' and m2['pmc_id'] == pid(15) and m3['pmc_id'] == pid(17),
      'Status, kommentar og værdi kommer fortsat fra den første række (som før)')
m4a, m4b = by(rows, M4, 'SNTP')[0], by(rows, M4, 'SSSNP')[0]
check(m4a['nav'] == navstate.FRAVALGT and m4a['rule'] == 'optout' and m4a['counts'] == 0
      and m4b['nav'] == navstate.TILVALGT and m4b['rule'] != 'optout' and m4b['counts'] == 1,
      f'To serviceniveauer holdes adskilt: SNTP Fravalgt, SSSNP Tilvalgt ({m4a["nav"]!r}/{m4a["rule"]!r}, {m4b["nav"]!r}/{m4b["rule"]!r})')
with sqlite3.connect(DB) as c:
    ni, ns = navstate.load(c)
check(all(navstate.lookup(ni, ns, i, 'FOC' + i) == want for i, want in ((M1, navstate.FRAVALGT), (M2, navstate.MIXED), (M3, navstate.MIXED))),
      'Samme resultat som navstate.load pr. instans, når instansen kun har én linje')

print('Datakontrol 3 (én PMC-række koblet til flere Cisco-linjer):')
k3 = datakontrol._data(DB, refresh=True)['pmc']['k3']
check(sorted(k3) == sorted([pid(4), pid(5), pid(7), pid(11)]),
      f'Kun de usikre (C, D, G) og L\'s to perioder på samme kontrakt (som i dag) – ikke de to kontrakter på X, Y eller U ({sorted(k3)})')

print('K  En ombygning mere ændrer intet:')
again = lines()
# L: den almindelige periodelogik har flyttet den gamle periodes PMC-status til historikken i første ombygning (uændret regel,
# #257 PR B) – derfor sammenlignes L kun på koblingen.
strip = lambda rs: [(r['instance'], r['service_level'], r['end_iso'], r['pmc_id']) + (() if r['instance'] == L else (r['customer_status'], r['comment'], r['nav']))
                    for r in rs]
check(strip(again) == strip(rows), 'Samme kobling, status, kommentar og Servicetilstand')
check(q("SELECT COUNT(*) FROM period_history WHERE key<>?", 'I:' + L)[0][0] == 0 and len(q("SELECT 1 FROM period_history WHERE key=?", 'I:' + L)) == 1,
      'Intet nyt i periodehistorikken (kun L\'s periodeskift fra første ombygning)')
with sqlite3.connect(DB) as c:
    fp = renewal._fingerprint(c)
check(int(fp.split('|')[0][1:]) >= 15, f'Regelversion v15 eller nyere, så overblikket bygges om én gang ({fp[:4]})')

print('level_link.pick:')
cands = [{'l': 'SNT', 'e': '2027-01-31'}, {'l': 'snt ', 'e': '2027-06-30'}, {'l': 'SSSNP', 'e': '2027-01-31'}]
P = lambda lv, e: level_link.pick(cands, lv, e, lambda x: x['l'], lambda x: x['e'])
check(P('SSSNP', '') is cands[2], 'Ét serviceniveau passer -> den linje')
check(P('SNT', '2027-06-30') is cands[1] and P('SNT', '') is None and P('SNT', '2027-03-01') is None,
      'Samme serviceniveau to gange: slutdatoen afgør; uden eller med anden slutdato -> intet valg')
check(P('', '2027-01-31') is None and P('L1NBD', '2027-01-31') is None, 'Uden serviceniveau eller uden match -> intet valg (hidtidig regel)')

# ---------------------------------------------------------------- QS
print('QS-filen:')
def xd(d): return (d - datetime.date(1899, 12, 30)).days
def qrow(inst, level, end, owner='Anna', offer=''):
    return {'TableName': 'Service', '[D Item Name]': 'C9300-48P', 'D Service Level': level, 'Debitor Navn': CUST, 'Look-Up Customer Name': CUST,
            'InstansId': inst, 'SerieNummer': 'FOC' + inst, '[D Item End Date]': xd(end), 'Service Ansvarlig': owner, 'KAM': 'Carl',
            'Servicetilstand': 'Tilvalgt', 'Tilbuds nr.': offer, 'Quantity': 1}
QROWS = [qrow(X, 'SNTP', D(30), 'Anna', 'Q-X1'), qrow(X, 'SSSNP', D(60), 'Carl', 'Q-X2'), qrow(Z, 'SNT', D(40), offer='Q-Z'),
         qrow(W, '', D(50), offer='Q-W'), qrow(V, 'SNT', D(70), offer='Q-V'), qrow(Y, 'SNT', D(200), offer='Q-Y')]
NEW = list(qs.HEADERS.values())
bq = io.BytesIO(); wb = xlsxwriter.Workbook(bq, {'in_memory': True}); ws = wb.add_worksheet('Sheet1'); ws.write_row(0, 0, NEW)
for i, r in enumerate(QROWS):
    for j, h in enumerate(NEW):
        val = r.get(h, '')
        ws.write_number(1 + i, j, val) if isinstance(val, (int, float)) else ws.write_string(1 + i, j, str(val))
wb.close()
pv = qs.preview(DB, bq.getvalue(), 'qs.xlsx', 'Anna')
qs.confirm(DB, pv['token'], 'Anna')
rows = lines()
lst = {r['offer']: r for r in qs.list_lines(DB, {'limit': '100'})['rows']}
x1, x2 = by(rows, X, 'SNTP')[0], by(rows, X, 'SSSNP')[0]
qid = lambda off: q('SELECT id FROM qs_lines WHERE offer=?', off)[0][0]
check(lst['Q-X1']['match'] == 'matched' and lst['Q-X2']['match'] == 'matched',
      f'Q1 begge QS-linjer er sikkert matchet ({lst["Q-X1"]["match"]}, {lst["Q-X2"]["match"]})')
check(x1['qs_id'] == qid('Q-X1') and x2['qs_id'] == qid('Q-X2'), f'Q1 hver Cisco-linje har sin egen QS-linje ({x1["qs_id"]}, {x2["qs_id"]})')
check(x1['owner_src'] == 'QS' and x1['owner'] == 'Anna' and x2['owner_src'] == 'QS' and x2['owner'] == 'Carl',
      f'Q1 QS\' ansvarlige kun på den rigtige linje ({x1["owner"]!r}/{x1["owner_src"]!r}, {x2["owner"]!r}/{x2["owner_src"]!r})')
check(lst['Q-Z']['match'] == 'review' and lst['Q-Z']['state'] == 'ambiguous'
      and 'Flere mulige Cisco-linjer med samme instansnummer og serviceniveau.' in lst['Q-Z']['note'],
      f'Q2 samme serviceniveau og slutdato -> Kræver afklaring ({lst["Q-Z"]["state"]}, {lst["Q-Z"]["note"]!r})')
check(lst['Q-W']['state'] == 'ambiguous' and 'Flere mulige Cisco-linjer. QS-linjen har intet serviceniveau.' in lst['Q-W']['note'],
      f'Q3 uden serviceniveau -> Kræver afklaring ({lst["Q-W"]["state"]}, {lst["Q-W"]["note"]!r})')
check(lst['Q-V']['match'] == 'matched', f'Q4 én Cisco-linje med andet serviceniveau: sikkert matchet som før ({lst["Q-V"]["match"]})')
y2 = by(rows, Y, 'SNT', D(200))[0]
check(lst['Q-Y']['match'] == 'matched' and y2['qs_id'] == qid('Q-Y') and by(rows, Y, 'SNT', D(30))[0]['qs_id'] is None,
      f'Q5 slutdatoen afgør ({lst["Q-Y"]["match"]}, {y2["qs_id"]})')
check(all(r['qs_id'] is None for r in by(rows, Z) + by(rows, W)), 'Usikre QS-linjer kobles ikke til nogen linje')
check(int(qs.CALC.rsplit('-', 1)[1]) >= 6, f'Q6 beregningsmarkøren er talt op ({qs.CALC})')

print()
if fails:
    print(f'FEJL: {len(fails)}'); [print('  - ' + f) for f in fails]; sys.exit(1)
print('ALLE OK')
