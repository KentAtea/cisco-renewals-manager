"""#228 (v1.51.0): ansvarlig på tværs af Cisco-konti for samme kunde.

Ejerens regler (issue #228, beslutning 5, 6 og 6b af 03-11-2026):
 * "Samme kunde" = samme kundekort via debitornummer (kontoens linjer er sikkert matchet til QS på instans/serie) eller via
   kortets navne (Debitor Navn / alias). Navnelighed alene (stavefejl) giver aldrig en kobling. Flere debitornumre på samme
   konto -> ingen kobling.
 * Placering: efter "samme Cisco-konto", før "samme koncern".
 * Den person, der står på flest linjer for kunden. Lige mange -> personen på linjen med den seneste startdato. Stadig lige
   (eller startdato mangler) -> tom (ingen gæt, heller ikke via "samme koncern").
 * Kun linjer uden ansvarlig udfyldes; en eksisterende ansvarlig overskrives aldrig.
Uden server. Kun opdigtede data (TESTKUNDE …, Anna, Bo, Carl). Fast dato. Kør fra repo-roden: python tests/ansvarlig_228_test.py"""
import os, sys, io, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import fixed_today
T = fixed_today.install('2026-11-16')
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, qs, debitors

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/ansvarlig_228_test.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
SAME = renewal.SRC_SAME_CUSTOMER

print('0) Uafgjort-reglen (renewal.card_owner)')
C = renewal.card_owner
check(C({'Bo': 2, 'Anna': 1}, {}) == 'Bo', 'Flest linjer vinder')
check(C({'Bo': 2, 'Anna': 2}, {'Anna': '2026-09-01', 'Bo': '2026-03-01'}) == 'Anna', 'Lige mange: seneste startdato vinder')
check(C({'Bo': 2, 'Anna': 2}, {'Anna': '2026-09-01', 'Bo': '2026-09-01'}) is None, 'Lige mange og samme startdato: tom')
check(C({'Bo': 2, 'Anna': 2}, {'Anna': '2026-09-01'}) is None, 'Lige mange og en startdato mangler: tom')
check(C({'Bo': 1, 'Anna': 1, 'Carl': 1}, {'Anna': '2026-01-01', 'Bo': '2026-05-01', 'Carl': '2026-02-01'}) == 'Bo', 'Tre lige: seneste startdato vinder')
check(C({}, {}) is None, 'Ingen ansvarlige: tom')

END = T + datetime.timedelta(days=80)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
S_OLD, S_NEW = datetime.date(2026, 3, 1), datetime.date(2026, 9, 1)
# (instans, serie, GU, konto-ID, kontonavn, startdato, ansvarlig i PMC-arket, debitornummer i QS)
LINES = [
    # 1) debitornummer: konto A og B har samme debitor (10001) i QS. Bo står på 2 linjer, Anna på 1 -> b1 og e1 får Bo.
    ('228001', 'FOC2281', '9001', '7001', 'TESTKUNDE ALFA A/S', S_OLD, 'Bo', '10001'),
    ('228002', 'FOC2282', '9001', '7001', 'TESTKUNDE ALFA A/S', S_OLD, 'Bo', ''),
    ('228003', 'FOC2283', '9001', '7001', 'TESTKUNDE ALFA A/S', S_NEW, 'Anna', ''),   # eksisterende ansvarlig urørt
    ('228011', 'FOC22811', '9002', '7002', 'TESTKUNDE ALPHA A/S', S_OLD, '', '10001'),  # anden konto, stavefejl i navnet
    # identisk navn (= Debitor Navn på kortet), ingen QS-linje, anden konto og koncern -> Bo
    ('228021', 'FOC22821', '9003', '7003', 'TESTKUNDE ALFA A/S', S_OLD, '', ''),
    # 2) stavefejl uden alias og nærliggende, men forskellig kunde -> intet
    ('228031', 'FOC22831', '9004', '7004', 'TESTKUNDE ALFFA A/S', S_OLD, '', ''),
    ('228041', 'FOC22841', '9005', '7005', 'TESTKUNDE ALFA SERVICE A/S', S_OLD, '', ''),
    # 3) godkendt alias: kort GAMMA (debitor 10003 uden QS-linjer); konto 7012 har aliasnavnet -> Carl
    ('228051', 'FOC22851', '9011', '7011', 'TESTKUNDE GAMMA A/S', S_OLD, 'Carl', ''),
    ('228052', 'FOC22852', '9011', '7011', 'TESTKUNDE GAMMA A/S', S_OLD, 'Carl', ''),
    ('228061', 'FOC22861', '9012', '7012', 'TESTKUNDE GAMA A/S', S_OLD, '', ''),
    # 4) uafgjort afgjort på startdato: Anna (nyeste start) og Bo med 1 linje hver -> Anna
    ('228071', 'FOC22871', '9021', '7021', 'TESTKUNDE DELTA A/S', S_NEW, 'Anna', ''),
    ('228072', 'FOC22872', '9021', '7021', 'TESTKUNDE DELTA A/S', S_OLD, 'Bo', ''),
    ('228081', 'FOC22881', '9022', '7022', 'TESTKUNDE DELTTA A/S', S_OLD, '', ''),   # alias på kortet DELTA
    # 5) stadig lige (samme startdato) -> tom, også selv om "samme koncern" (GU 9032) ville give Carl
    ('228091', 'FOC22891', '9031', '7031', 'TESTKUNDE EPSILON A/S', S_OLD, 'Anna', ''),
    ('228092', 'FOC22892', '9031', '7031', 'TESTKUNDE EPSILON A/S', S_OLD, 'Bo', ''),
    ('228101', 'FOC228101', '9032', '7032', 'TESTKUNDE EPSILLON A/S', S_OLD, '', ''),  # alias på kortet EPSILON
    ('228111', 'FOC228111', '9032', '7033', 'TESTKUNDE ANDEN ENHED A/S', S_OLD, 'Carl', ''),
    # 6) konto med to debitornumre (10001 og 10003) -> ingen kobling (heller ikke via aliasnavnet)
    ('228121', 'FOC228121', '9041', '7041', 'TESTKUNDE ZETA A/S', S_OLD, '', '10001'),
    ('228122', 'FOC228122', '9041', '7041', 'TESTKUNDE ZETA A/S', S_OLD, '', '10003'),
    ('228123', 'FOC228123', '9041', '7041', 'TESTKUNDE ZETA A/S', S_OLD, '', ''),
    # 7) samme Cisco-konto går stadig forud: konto 7051 er på kortet ALFA (alias), men har selv Carl
    ('228131', 'FOC228131', '9051', '7051', 'TESTKUNDE ALFA DANMARK A/S', S_OLD, 'Carl', ''),
    ('228132', 'FOC228132', '9051', '7051', 'TESTKUNDE ALFA DANMARK A/S', S_OLD, '', ''),
    # 8) navnet er alias på to kort -> ingen kobling
    ('228141', 'FOC228141', '9061', '7061', 'TESTKUNDE DOBBELT A/S', S_OLD, '', ''),
    # 9) aliasnavn senere tilføjet (ombygning uden force skal tage det med)
    ('228151', 'FOC228151', '9071', '7071', 'TESTKUNDE GAMMMA A/S', S_OLD, '', ''),
]
CARD_ALFA, CARD_GAMMA, CARD_DELTA, CARD_EPS = 'GU:9001', 'GU:9011', 'GU:9021', 'GU:9031'


def ccwr():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, (inst, ser, gu, ec, ecn, st, _, _) in enumerate(LINES):
        row = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9%07d' % i, 'Status': 'ACTIVE',
               'Start Date': st.strftime('%d-%b-%Y'), 'End Date': END.strftime('%d-%b-%Y'), 'PAK/Serial Number': ser,
               'Instance Number': inst, 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': ec,
               'End Customer Name': ecn, 'End Customer GU': gu, 'End Customer GU Name': ecn, 'Item Type': 'CHASSIS',
               'Major/Minor': 'Major', 'Quantity': '1'}
        ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')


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


def seed_card(group, no, name, aliases=()):
    with sqlite3.connect(db) as c:
        debitors.setup(c)
        if no:
            c.execute("INSERT INTO cust_debitors(debitor_no,group_key,qs_name,is_primary,source,added,actor) VALUES(?,?,?,1,'test',?,'Anna')",
                      (no, group, name, T.isoformat()))
        for a in aliases:
            c.execute("INSERT INTO cust_name_aliases(group_key,alias,source,added,actor) VALUES(?,?,'user',?,'Anna')", (group, a, T.isoformat()))
        debitors._bump(c)


def owners():
    with sqlite3.connect(db) as c:
        return {r[0]: (r[1] or '', r[2] or '') for r in c.execute("SELECT instance,owner,owner_src FROM renewal_rows WHERE src='cisco'")}


ccwr()
pmc.save_import(db, 'pmc.xlsx', [
    {'row_number': i + 1, 'customer': ecn, 'product': 'C9300-48P', 'serial': ser, 'instance': inst, 'service': 'SNT',
     'expiry': END.strftime('%d-%m-%Y'), 'owner': own, 'customer_status': '', 'comment': '', 'opportunity': '', 'selection': 'Tilvalgt', 'offer': ''}
    for i, (inst, ser, gu, ec, ecn, st, own, _) in enumerate(LINES) if own], {}, {})
seed_card(CARD_ALFA, '10001', 'TESTKUNDE ALFA A/S', ['TESTKUNDE ALFA DANMARK A/S', 'TESTKUNDE ZETA A/S', 'TESTKUNDE DOBBELT A/S'])
seed_card(CARD_GAMMA, '10003', 'TESTKUNDE GAMMA A/S', ['TESTKUNDE GAMA A/S'])
seed_card(CARD_DELTA, '', '', ['TESTKUNDE DELTA A/S', 'TESTKUNDE DELTTA A/S'])
seed_card(CARD_EPS, '', '', ['TESTKUNDE EPSILON A/S', 'TESTKUNDE EPSILLON A/S', 'TESTKUNDE DOBBELT A/S'])
qs_import([(inst, ser, no, 'TESTKUNDE ALFA A/S' if no == '10001' else 'TESTKUNDE GAMMA A/S') for inst, ser, *_, no in LINES if no])
renewal.rebuild(db, force=True)
O = owners()
with sqlite3.connect(db) as c:
    matched = c.execute("SELECT COUNT(*) FROM renewal_rows WHERE src='cisco' AND qs_id IS NOT NULL").fetchone()[0]
check(matched == 4, f'Forudsætning: 4 Cisco-linjer er sikkert matchet til QS (fik {matched})')

print('1) Debitornummer og identisk navn')
check(O['228011'] == ('Bo', SAME), f'Anden konto med samme debitornummer (stavefejl i navnet) får Bo – flest linjer (fik {O["228011"]})')
check(O['228021'] == ('Bo', SAME), f'Konto med præcis kortets Debitor Navn får Bo (fik {O["228021"]})')
check(O['228003'] == ('Anna', 'PMC') and O['228001'] == ('Bo', 'PMC'), 'Eksisterende ansvarlige er urørte (Anna beholder sin linje)')

print('2) Navnelighed giver ingen kobling')
check(O['228031'] == ('', ''), f'Stavefejl uden alias: ansvarlig tom (fik {O["228031"]})')
check(O['228041'] == ('', ''), f'Nærliggende, men anden kunde: ansvarlig tom (fik {O["228041"]})')

print('3) Godkendt alias')
check(O['228061'] == ('Carl', SAME), f'Konto med aliasnavnet får Carl fra kortets anden konto (fik {O["228061"]})')

print('4) Uafgjort')
check(O['228081'] == ('Anna', SAME), f'Lige mange: Anna (seneste startdato) (fik {O["228081"]})')
check(O['228101'] == ('', ''), f'Stadig lige: tom – "samme koncern" (Carl) bruges ikke (fik {O["228101"]})')
check(O['228111'] == ('Carl', 'PMC'), 'Koncernens anden konto beholder Carl')

print('5) Usikker kunde')
check(O['228123'] == ('', ''), f'Konto med to debitornumre: ingen kobling (fik {O["228123"]})')
check(O['228141'] == ('', ''), f'Navn, der er alias på to kort: ingen kobling (fik {O["228141"]})')
check(O['228132'] == ('Carl', 'Samme Cisco-konto'), f'"Samme Cisco-konto" går forud for samme kunde (fik {O["228132"]})')

print('6) Nyt alias tages med ved næste ombygning (uden force)')
check(O['228151'] == ('', ''), 'Før aliasset: tom')
seed_card(CARD_GAMMA, '', '', ['TESTKUNDE GAMMMA A/S'])
renewal.rebuild(db)
O2 = owners()
check(O2['228151'] == ('Carl', SAME), f'Efter aliasset: Carl (fik {O2["228151"]})')
check({k: v for k, v in O2.items() if k != '228151'} == {k: v for k, v in O.items() if k != '228151'}, 'Ingen andre linjer ændret')

print('7) Gentagen ombygning')
with sqlite3.connect(db) as c:
    c.execute("UPDATE renewal_meta SET v='' WHERE k='fp'")
renewal.rebuild(db, force=True)
check(owners() == O2, 'Ombygning giver samme resultat (deterministisk)')

print('8) Konto med flere debitornumre står i Kundematch (beslutning 5)')
def rep(tab='pending'): return debitors.report(db, tab, '', 0, 1000)
def acc_row(tab='pending'): return next((r for r in rep(tab)['rows'] if r['key'] == 'A:7041'), None)
r = acc_row()
check(r is not None and r['kind'] == 'accounts' and r['kind_label'] == 'Cisco-konto med flere debitornumre', 'Kontoen 7041 er én række i Kundematch med årsagen "Cisco-konto med flere debitornumre"')
check(r and [x['no'] for x in r['debitors']] == ['10001', '10003'] and r['lines'] == 2, 'Rækken viser begge debitornumre og antal QS-linjer')
check(r and sorted(x['key'] for x in r['candidates']) == sorted([CARD_ALFA, CARD_GAMMA]), 'Forslagene er kundekortene for de to debitornumre')
check(sum(1 for x in rep()['rows'] if x['key'].startswith('A:')) == 1, 'Kun kontoen med to numre står i køen (konti med ét nummer gør ikke)')
with sqlite3.connect(db) as c:
    n_dec = c.execute('SELECT COUNT(*) FROM cust_match_decisions').fetchone()[0]
    check(n_dec == 0 and c.execute('SELECT COUNT(*) FROM cust_debitors').fetchone()[0] == 2, 'Aflæsning af køen skriver intet')
for bad, msg in (({'action': 'link', 'group_key': CARD_DELTA}, 'en kunde, kontoens numre ikke hører til'), ({'action': 'create'}, '"Opret som ny kunde"')):
    try:
        debitors.decide(db, dict(bad, key='A:7041', kind='accounts'), 'Anna'); ok = False
    except ValueError:
        ok = True
    check(ok, f'Afvises: {msg}')
debitors.decide(db, {'key': 'A:7041', 'kind': 'accounts', 'action': 'link', 'group_key': CARD_GAMMA}, 'Anna')
renewal.rebuild(db)
O3 = owners()
check(acc_row() is None and acc_row('done') is not None, 'Efter "Knyt til": rækken står under Afgjort')
check(O3['228123'] == ('Carl', SAME), f'Kontoen hører nu til kortet GAMMA: tom linje får Carl (fik {O3["228123"]})')
with sqlite3.connect(db) as c:
    check(c.execute('SELECT COUNT(*) FROM cust_debitors WHERE removed IS NULL').fetchone()[0] == 2
          and c.execute("SELECT COUNT(*) FROM cust_name_aliases WHERE alias='TESTKUNDE ZETA A/S' AND group_key=?", (CARD_GAMMA,)).fetchone()[0] == 0,
          'Afgørelsen ændrer hverken debitornumre eller aliaser')
    check(c.execute("SELECT COUNT(*) FROM activity_log WHERE action='kundematch_decided'").fetchone()[0] == 1, 'Afgørelsen står i aktivitetsloggen')
rows3 = [{'src': 'cisco', 'customer_id': '7041', 'customer': 'TESTKUNDE ZETA A/S', 'qs_id': q} for (q,) in
         sqlite3.connect(db).execute("SELECT qs_id FROM renewal_rows WHERE customer_id='7041' AND qs_id IS NOT NULL")]
with sqlite3.connect(db) as c:
    check(len(rows3) == 2 and debitors.account_cards(c, rows3).get('7041') == CARD_GAMMA, 'account_cards bruger afgørelsen for de samme debitornumre')
    # Kontoens debitornumre ændres (simuleret: afgørelsen blev truffet for 10001 + 10009) -> afgørelsen gælder ikke længere
    did, det = c.execute("SELECT id,details FROM cust_match_decisions WHERE item_key='A:7041' AND undone IS NULL").fetchone()
    import json
    d2 = json.loads(det); d2['debitors'] = ['10001', '10009']
    c.execute('UPDATE cust_match_decisions SET details=? WHERE id=?', (json.dumps(d2), did)); debitors._bump(c)
with sqlite3.connect(db) as c:
    check(debitors.account_cards(c, rows3).get('7041') is None, 'Andre debitornumre end ved afgørelsen: kontoen kobles ikke')
check(acc_row() is not None, 'Andre debitornumre end ved afgørelsen: kontoen står i køen igen')
renewal.rebuild(db)
check(owners()['228123'] == ('', ''), 'Andre debitornumre end ved afgørelsen: linjen er tom igen')
with sqlite3.connect(db) as c:
    c.execute('UPDATE cust_match_decisions SET details=? WHERE id=?', (det, did)); debitors._bump(c)
dd = acc_row('done')['decision']['id']
debitors.decide(db, {'action': 'undo', 'decision': dd}, 'Anna')
renewal.rebuild(db)
check(acc_row() is not None and owners()['228123'] == ('', ''), 'Fortryd: rækken er tilbage i køen, og linjen er tom igen')
debitors.decide(db, {'key': 'A:7041', 'kind': 'accounts', 'action': 'leave'}, 'Anna')
renewal.rebuild(db)
check(acc_row() is None and acc_row('rejected') is not None and owners()['228123'] == ('', ''), '"Lad stå": rækken står under Afvist, og linjen forbliver tom')

print('9) Ny QS-import: Kundematch passer straks – uden en ombygning imellem (review AFL-240-3)')
def fp_now():
    with sqlite3.connect(db) as c: return c.execute("SELECT v FROM renewal_meta WHERE k='fp'").fetchone()[0]
check(debitors.report(db)['stale'] is False, 'Før: overblikket er opdateret (ingen note)')
# Konto 7021 (DELTA) får nu to debitornumre i QS: 228071 -> 10001 og 228072 -> 10003. Ingen renewal.rebuild() herefter.
qs_import([(inst, ser, no, 'TESTKUNDE ALFA A/S' if no == '10001' else 'TESTKUNDE GAMMA A/S') for inst, ser, *_, no in LINES if no] +
          [('228071', 'FOC22871', '10001', 'TESTKUNDE ALFA A/S'), ('228072', 'FOC22872', '10003', 'TESTKUNDE GAMMA A/S')])
R9 = debitors.report(db)
r9 = next((r for r in R9['rows'] if r['key'] == 'A:7021'), None)
check(r9 is not None and [x['no'] for x in r9['debitors']] == ['10001', '10003'], 'Lige efter QS-importen står den nye konto med to debitornumre i Kundematch')
check(R9['stale'] is False, 'Ingen "ikke opdateret"-note efter QS-importen (overblikket er bygget efter gemningen)')
O9 = owners()
check(O9['228081'] == ('', ''), f'Konto 7021 kobles ikke længere automatisk: DELTTA-linjen får ingen ansvarlig (fik {O9["228081"]})')
print('10) Ny CCW-R-import før overblikket er bygget: Kundematch viser noten og skriver intet')
fp0 = fp_now()
ccwr()
R10 = debitors.report(db)
check(R10['stale'] is True, 'Efter en CCW-R-import uden ombygning: Kundematch melder "ikke opdateret"')
check(fp_now() == fp0, 'Aflæsning af Kundematch bygger ikke overblikket (GET skriver intet)')
renewal.rebuild(db)
check(debitors.report(db)['stale'] is False, 'Når overblikket er bygget, forsvinder noten')

print()
print('ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
