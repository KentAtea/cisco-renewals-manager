"""#324 (v1.62.1): Kundekartoteket viser linjerne (instans og serienummer) og grundlaget, før en Cisco-konto placeres på en debitor.

Ejerens beslutning 16-11-2026 (krav 1–6, eksemplerne i issuet). Kun visning – regler for forslag og placering er uændrede.
Dækker:
 1. Fanen Uden debitor: pr. konto linjerne uden debitor (instans, serienummer, produkt, slutdato), højst 20, antallet i alt,
    grundlaget "x af y linjer" og de øvrige debitorer med antal.
 2. Kundekortets forslag ("Placér Cisco-konto …"): samme linjer og samme grundlag.
 3. Eksemplerne: 3 linjer + 6 med 10002 (6 af 9); 22 linjer + 1 med 10002 (20 vist + 2 mere, 1 af 23); 3 med 10002 og 2 med 10003
    (forslag 10002, også 10003 (2)); lige mange linjer på to debitorer (review AFL-325-2: intet forslag, begge debitorer med antal,
    ingen placering foreslået på kortene); kun linjer uden debitor (intet forslag, linjerne kan ses); to konti med samme navn (kun den
    valgte kontos linjer); takeover-linjer er ikke med (#261).
 4. Landingen: kolonnefiltrene Cisco-konto (ID) + Debitor "uden debitor" giver præcis de samme n linjer – også med to konti med
    samme navn.
 5. Forslagsreglen er uændret, og intet skrives ved aflæsning.
Uden server. Kun opdigtede data (TESTKUNDE …, debitor 100xx, instans 9xxxxx). Fast dato.
Kør fra repo-roden: python tests/kundekort_placering_test.py"""
import os, sys, io, json, sqlite3, datetime, hashlib
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import fixed_today
T = fixed_today.install('2026-11-16')
import openpyxl, xlsxwriter
import app, ccwr_lines, renewal, qs, kundekort

os.makedirs('tdb', exist_ok=True)
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

END = T + datetime.timedelta(days=80)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
assert 'Potential Takeover' in HDR
H_ALL = list(qs.HEADERS.values())


def fresh(name):
    db = os.path.abspath(f'tdb/{name}.db')
    for x in (db, db + '-wal', db + '-shm', db + '-journal'):
        if os.path.exists(x): os.remove(x)
    app.DB = Path(db)
    app.init()
    return db


def ccwr(db, lines):
    """lines: (instans, konto-ID, kontonavn, slutdato, takeover)"""
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, (inst, ec, ecn, end, to) in enumerate(lines):
        row = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9%07d' % int(inst), 'Status': 'ACTIVE',
               'Start Date': '01-Dec-2025', 'End Date': end.strftime('%d-%b-%Y'), 'PAK/Serial Number': 'FOC' + inst,
               'Instance Number': inst, 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': ec,
               'End Customer Name': ecn, 'End Customer GU': 'G' + ec, 'End Customer GU Name': 'GU ' + ecn, 'Item Type': 'CHASSIS',
               'Major/Minor': 'Major', 'Quantity': '1', 'Potential Takeover': 'Yes' if to else 'No'}
        ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')


def xdate(d): return (d - datetime.date(1899, 12, 30)).days


def qs_import(db, rows):
    """rows: (instans, debitornr., debitornavn, slutdato)"""
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Sheet1')
    ws.write_row(0, 0, H_ALL)
    for i, (inst, no, name, end) in enumerate(rows):
        d = {h: '' for h in H_ALL}
        d.update({'TableName': 'Service', '[D Item Name]': 'C9300-48P', 'D Service Level': 'SNT', 'Debitor Navn': name, 'Debitor Nummer': no,
                  'Quantity': 1, 'InstansId': inst, 'SerieNummer': 'FOC' + inst, '[D Item End Date]': xdate(end), 'Service Ansvarlig': 'Anna',
                  'Servicetilstand': 'Tilvalgt'})
        for j, h in enumerate(H_ALL):
            v = d.get(h, '')
            if isinstance(v, (int, float)): ws.write_number(1 + i, j, v)
            else: ws.write_string(1 + i, j, str(v))
    wb.close()
    p = qs.preview(db, b.getvalue(), 'qs.xlsx', 'Anna')
    qs.confirm(db, p['token'], 'Anna')


def dump(db):
    with sqlite3.connect(db) as c:
        return hashlib.sha256('\n'.join(c.iterdump()).encode()).hexdigest()


def landing(db, cid):
    """Det, "Vis de n linjer i Fornyelsesoverblikket" sender: Cisco-konto (ID) + Debitor "uden debitor" (fanen Alle linjer, fravalgte vist)."""
    r = renewal.search(db, {'cf': json.dumps({'account': {'in': [cid]}, 'debitor': {'in': ['uden debitor']}}), 'limit': '1000'})
    return r


# ---------------------------------------------------------------- data (eksemplerne i #324)
db = fresh('kk_placering_324')
L = []
A, B, G, D, A2, E = '1000001', '1000002', '1000003', '1000004', '1000005', '1000006'
# A "TESTKUNDE ALFA A/S": 3 uden debitor (900001–900003, forskellige slutdatoer) + 6 med 10002 (900011–900016) + én takeover-række
for inst, days in (('900003', 30), ('900001', 0), ('900002', 10)):   # i filen i en anden rækkefølge end slutdatoerne
    L.append((inst, A, 'TESTKUNDE ALFA A/S', END + datetime.timedelta(days=days), False))
for n in range(11, 17):
    L.append(('9000%02d' % n, A, 'TESTKUNDE ALFA A/S', END, False))
L.append(('900099', A, 'TESTKUNDE ALFA A/S', END, True))
# B: 22 uden debitor + 1 med 10002
for n in range(101, 123):
    L.append(('900%03d' % n, B, 'TESTKUNDE BETA A/S', END, False))
L.append(('900130', B, 'TESTKUNDE BETA A/S', END, False))
# G: 2 uden debitor, 3 med 10002, 2 med 10003
for inst in ('900201', '900202', '900211', '900212', '900213', '900221', '900222'):
    L.append((inst, G, 'TESTKUNDE GAMMA A/S', END, False))
# D: kun linjer uden debitor
for inst in ('900301', '900302'):
    L.append((inst, D, 'TESTKUNDE DELTA A/S', END, False))
# A2: samme navn som A, én linje uden debitor + én med 10002
L.append(('900401', A2, 'TESTKUNDE ALFA A/S', END, False))
L.append(('900411', A2, 'TESTKUNDE ALFA A/S', END, False))
# E (review AFL-325-2): 2 uden debitor, 2 med 10002 og 2 med 10003 – lige mange, så intet forslag
for inst in ('900501', '900502', '900511', '900512', '900521', '900522'):
    L.append((inst, E, 'TESTKUNDE EPSILON A/S', END, False))
ccwr(db, L)
QS = [('9000%02d' % n, '10002', 'TESTKUNDE DEBITOR B', END) for n in range(11, 17)]
QS += [('900130', '10002', 'TESTKUNDE DEBITOR B', END)]
QS += [(i, '10002', 'TESTKUNDE DEBITOR B', END) for i in ('900211', '900212', '900213', '900411')]
QS += [(i, '10003', 'TESTKUNDE DEBITOR C', END) for i in ('900221', '900222')]
QS += [(i, '10002', 'TESTKUNDE DEBITOR B', END) for i in ('900511', '900512')] + [(i, '10003', 'TESTKUNDE DEBITOR C', END) for i in ('900521', '900522')]
qs_import(db, QS)
renewal.rebuild(db)

print('1. Fanen Uden debitor')
before = dump(db)
u = kundekort.uden_debitor(db)
acc = {a['customer_id']: a for a in u['accounts']}
a = acc.get(A, {})
check(a.get('lines') == 3 and a.get('total_lines') == 9, f"konto {A}: 3 linjer uden debitor af 9 i alt ({a.get('lines')}/{a.get('total_lines')})")
check(a.get('suggest') == '10002' and a.get('suggest_lines') == 6 and a.get('others') == [], f"konto {A}: forslag 10002 med 6 linjer, ingen andre debitorer")
s = a.get('sample') or []
check([x['instance'] for x in s] == ['900001', '900002', '900003'], f"konto {A}: linjerne 900001–900003 (tidligste slutdato først): {[x['instance'] for x in s]}")
check(all(x['serial'] == 'FOC' + x['instance'] and x['product'] == 'C9300-48P' and len(x['end_iso']) == 10 for x in s), 'hver linje har instans, serienummer, produkt og slutdato')
check(all(x['instance'] != '900099' for v in acc.values() for x in v['sample']), 'takeover-linjen (#261) er ikke med')
b = acc.get(B, {})
check(b.get('lines') == 22 and len(b.get('sample') or []) == 20 and b.get('total_lines') == 23 and b.get('suggest_lines') == 1,
      f"konto {B}: 20 af 22 linjer vist (og 2 mere), 1 af 23 linjer")
check(kundekort.ACC_LINES_MAX == 20, 'højst 20 linjer')
g = acc.get(G, {})
check(g.get('suggest') == '10002' and g.get('suggest_lines') == 3 and g.get('total_lines') == 7
      and g.get('others') == [{'no': '10003', 'name': 'TESTKUNDE DEBITOR C', 'n': 2}], f"konto {G}: forslag 10002 (3 af 7), også 10003 (2): {g.get('others')}")
d = acc.get(D, {})
check(d.get('suggest') == '' and d.get('others') == [] and [x['instance'] for x in d.get('sample') or []] == ['900301', '900302'] and d.get('total_lines') == 2,
      f"konto {D}: intet forslag, linjerne kan stadig ses")
e = acc.get(E, {})
check(e.get('suggest') == '' and e.get('suggest_lines') == 0 and e.get('total_lines') == 6
      and e.get('others') == [{'no': '10002', 'name': 'TESTKUNDE DEBITOR B', 'n': 2}, {'no': '10003', 'name': 'TESTKUNDE DEBITOR C', 'n': 2}]
      and [x['instance'] for x in e.get('sample') or []] == ['900501', '900502'],
      f"konto {E}: lige mange linjer (2/2) – intet forslag, begge debitorer med antal, linjerne kan ses ({e.get('others')})")
a2 = acc.get(A2, {})
check([x['instance'] for x in a2.get('sample') or []] == ['900401'] and a2.get('lines') == 1, f"konto {A2} (samme navn som {A}): kun sin egen linje")

print('2. Kundekortets forslag')
cards = kundekort.list_cards(db)
key = next((cd['key'] for cd in cards['cards'] if cd['key'] == '10002' or '10002' in json.dumps(cd)), '')
cd = kundekort.card_detail(db, key) if key else {}
ud = {x['customer_id']: x for x in (cd or {}).get('uden', [])}
check(set(ud) == {A, B, G, A2}, f"forslag om placering på 10002 for {sorted(ud)} – ikke konto {E} med lige mange linjer")
cd3 = kundekort.card_detail(db, '10003')
check(E not in {x['customer_id'] for x in (cd3 or {}).get('uden', [])}, f"heller intet forslag om konto {E} på kortet for 10003")
check(ud.get(A, {}).get('sample') == a.get('sample') and ud.get(A, {}).get('total_lines') == 9 and ud.get(A, {}).get('suggest_lines') == 6,
      'forslaget har de samme linjer og samme grundlag som fanen Uden debitor')
check(ud.get(G, {}).get('others') == g.get('others') and len(ud.get(B, {}).get('sample') or []) == 20, 'andre debitorer og højst 20 linjer også i forslaget')

print('3. Landingen i Fornyelsesoverblikket (kontoens ID)')
for cid, n in ((A, 3), (B, 22), (G, 2), (D, 2), (A2, 1), (E, 2)):
    r = landing(db, cid)
    insts = sorted(x['instance'] for x in r['rows'])
    want = sorted(x['instance'] for x in acc[cid]['sample']) if n <= 20 else None
    check(r['total'] == n and (want is None or insts == want), f"konto {cid}: landingen viser præcis {n} linjer ({r['total']})")
check(sorted(x['instance'] for x in landing(db, A)['rows']) == ['900001', '900002', '900003'], f"to konti med samme navn: kun konto {A}s linjer")

print('4. Kun visning')
check(dump(db) == before, 'intet skrevet ved aflæsning (database uændret)')
with sqlite3.connect(db) as c:
    no_deb, with_deb, _ = kundekort._acc_matrix(c)
    st = kundekort.load(c)
    rule = kundekort._uden_suggest(no_deb, with_deb, st)
check(rule[A] == ('10002', 6) and rule[D] == ('', 0) and rule[G] == ('10002', 3) and rule[E] == ('', 0), 'forslagsreglen er uændret (også ved lige mange)')

print()
print('ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
