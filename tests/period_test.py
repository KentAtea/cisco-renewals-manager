"""v1.23.0: Én fornyelse ad gangen – status og note hører til én periode. Kun opdigtede data.
Kør fra repo-roden: python tests/period_test.py"""
import os, sys, sqlite3, datetime
sys.path.insert(0, os.path.abspath('.'))
import ccwr_lines, pmc, renewal, home, subscriptions, periods

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/period.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
ccwr_lines.setup(db); pmc.setup(db); renewal.setup(db); home.setup(db); subscriptions.setup(db)
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
def iso(days): return (T + datetime.timedelta(days=days)).isoformat()
def q(sql, *a):
    with sqlite3.connect(db) as c: return c.execute(sql, a).fetchall()

print('0) Regel for ny periode:')
check(periods.is_new('2026-11-30', '2027-11-30') and not periods.is_new('2026-11-30', '2026-12-20') and not periods.is_new('2026-11-30', '2026-01-01'),
      'Mere end 30 dage senere = ny periode; små rettelser og tidligere datoer er ikke')
check(not periods.is_new('', '2027-11-30') and not periods.is_new('2026-11-30', ''), 'Mangler en dato, er det ikke en ny periode')

print('1) Subscription fulgt over to fornyelser (samme Subscription ID):')
def it(sid, ren, st='ACTIVE', **kw):
    x = {'sub_id': sid, 'customer': 'TESTKUNDE ALFA A/S', 'offer': 'C9K-NETWORK-SUB', 'agent': '', 'status': '', 'notice': '', 'renewal': ren,
         'end': ren, 'start': '', 'currency': 'USD', 'monthly': '1', 'po': '', 'cisco_status': st}
    x.update(kw); return x
cisco = lambda *items: subscriptions.save(db, 'cisco', {'source': 'Cisco CCW-R', 'items': list(items), 'lines': None})
cisco(it('Sub1000001', iso(20)), it('Sub1000002', iso(25)))
subscriptions.edit(db, 'Sub1000001', 'status', 'Booket'); subscriptions.edit(db, 'Sub1000001', 'notice', 'Aftalt med kunden i september')
subscriptions.edit(db, 'Sub1000001', 'agent', 'Anna')
subscriptions.edit(db, 'Sub1000002', 'status', 'I gang')
wl = {x['sub_id']: x for x in subscriptions.work_lines(db)}
check(wl['Sub1000001']['state'] == 'booked', 'I år: booket')
r = cisco(it('Sub1000001', iso(20)), it('Sub1000002', iso(35)))   # samme periode (Sub2: kun 10 dage rettet)
check(r['new_period'] == 0 and q("SELECT status FROM sub_rows WHERE sub_id='Sub1000002'")[0][0] == 'I gang', 'Samme periode og lille datorettelse: intet nulstilles')
r = cisco(it('Sub1000001', iso(20 + 365)), it('Sub1000002', iso(35)))   # Cisco har forlænget Sub1 et år
row = q("SELECT status,notice,agent,status_period FROM sub_rows WHERE sub_id='Sub1000001'")[0]
check(r['new_period'] == 1 and row[0] == '' and row[1] == '' and row[3] == iso(385), f'Ny periode: status og notice er nulstillet ({row})')
check(row[2] == 'Anna', 'Ansvarlig (agent) følger med til den nye periode')
h = q("SELECT period,status,comment,source,owner FROM period_history WHERE kind='sub' AND key='Sub1000001'")
check(h == [(iso(20), 'Booket', 'Aftalt med kunden i september', 'program', 'Anna')], f'Den gamle periode er gemt i historikken ({h})')
wl = [x for x in subscriptions.work_lines(db) if x['sub_id'] == 'Sub1000001']
check(any(x['state'] == 'booked' and x['date'].isoformat() == iso(20) for x in wl),
      'Min uge: bookingen fra den gamle periode tæller stadig på sin egen dato (kvartalets tal falder ikke, når Cisco forlænger)')
cur = [x for x in subscriptions.work_lines(db) if x['sub_id'] == 'Sub1000001' and x['date'].isoformat() == iso(385)]
check(not cur or cur[0]['state'] == 'open', 'Næste år: ikke længere booket (åben, når den nærmer sig)')
res = subscriptions.search(db, {'window': 'all', 'show_inactive': '1', 'q': 'Sub1000001'})
check(res['rows'] and res['rows'][0]['prev'] and res['rows'][0]['prev'][0]['status'] == 'Booket' and res['rows'][0]['prev'][0]['period'] == iso(20),
      'Søgningen viser tidligere periode: Booket')
subscriptions.edit(db, 'Sub1000001', 'status', 'Booket')
r = cisco(it('Sub1000001', iso(20 + 365)))
check(q("SELECT status FROM sub_rows WHERE sub_id='Sub1000001'")[0][0] == 'Booket' and r['new_period'] == 0, 'Ny booking i den nye periode bliver stående ved næste import')

print('2) Teamets subscription-ark fra sidste periode genopliver ikke den gamle booking:')
sheet = lambda *items: subscriptions.save(db, 'ark', {'source': 'Atea Header', 'items': list(items), 'lines': None})
cisco(it('Sub1000003', iso(10)))
sheet(it('Sub1000003', iso(10), status='Booket', notice='Booket via ark'))
check(q("SELECT status FROM sub_rows WHERE sub_id='Sub1000003'")[0][0] == 'Booket', 'Arkets status gælder i samme periode')
cisco(it('Sub1000003', iso(375)))
check(q("SELECT status,notice FROM sub_rows WHERE sub_id='Sub1000003'")[0] == ('', ''), 'Cisco viser ny periode: nulstillet')
sheet(it('Sub1000003', iso(10), status='Booket', notice='Booket via ark'))   # det gamle ark indlæses igen
check(q("SELECT status,notice FROM sub_rows WHERE sub_id='Sub1000003'")[0] == ('', ''), 'Gammelt ark (gammel Renewal Date) sætter ikke "Booket" igen')
cisco(it('Sub1000003', iso(375)))
check(q("SELECT status_period FROM sub_rows WHERE sub_id='Sub1000003'")[0][0] == iso(375), 'Perioden går aldrig baglæns')
sheet(it('Sub1000003', iso(375), status='I gang', notice='Nyt år'))
check(q("SELECT status,notice FROM sub_rows WHERE sub_id='Sub1000003'")[0] == ('I gang', 'Nyt år'), 'Et ark for den nye periode bruges')

print('3) Cisco-livscyklus og ny periode:')
cisco(it('Sub1000004', iso(-5)))
subscriptions.edit(db, 'Sub1000004', 'status', 'Booket')
cisco(it('Sub1000004', iso(-5), st='EXPIRED'))
check(q("SELECT status FROM sub_rows WHERE sub_id='Sub1000004'")[0][0] == 'Booket', 'Samme periode + EXPIRED: Booket bevares (v1.22.0)')
cisco(it('Sub1000004', iso(360)))
check(q("SELECT status FROM sub_rows WHERE sub_id='Sub1000004'")[0][0] == '', 'Forlænget hos Cisco: Booket flyttes til historikken')
cisco(it('Sub1000005', iso(30)))
cisco(it('Sub1000005', iso(30), st='CANCELLED'))
cisco(it('Sub1000005', iso(395), st='CANCELLED'))
check(q("SELECT status FROM sub_rows WHERE sub_id='Sub1000005'")[0][0] == 'Cancelled' and
      not q("SELECT 1 FROM period_history WHERE key='Sub1000005' AND status='Cancelled'"), 'Opsagt forbliver opsagt; Ciscos livscyklus gemmes ikke som teamets status')

print('4) Historikken kan ikke ændres:')
for sql in ("UPDATE period_history SET value='x'", 'DELETE FROM period_history'):
    try:
        with sqlite3.connect(db) as c: c.execute(sql)
        check(False, sql)
    except sqlite3.DatabaseError:
        check(True, f'Afvist: {sql.split()[0]}')

print('5) Migrering: eksisterende status knyttes til den periode, den har i dag:')
db2 = os.path.abspath('tdb/period_mig.db')
for x in (db2, db2 + '-wal', db2 + '-shm'):
    if os.path.exists(x): os.remove(x)
with sqlite3.connect(db2) as c:  # database som før v1.23.0
    c.execute('CREATE TABLE sub_rows (sub_id TEXT PRIMARY KEY,customer TEXT,offer TEXT,agent TEXT,status TEXT,notice TEXT,renewal TEXT,end TEXT,start TEXT,currency TEXT,monthly TEXT,po TEXT,cisco_status TEXT)')
    c.execute("INSERT INTO sub_rows VALUES('Sub2000001','TESTKUNDE BETA A/S','X','Bo','Booket','Gammel note','" + iso(40) + "','','','USD','1','','ACTIVE')")
subscriptions.setup(db2)
with sqlite3.connect(db2) as c:
    row = c.execute("SELECT status,notice,status_period FROM sub_rows").fetchone()
check(row == ('Booket', 'Gammel note', iso(40)), f'Status og note er uændrede og knyttet til perioden ({row})')

print('6) Service-linjer (Cisco) og PMC-arket over to fornyelser:')
import io, openpyxl
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import xlsxwriter
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def dmy(days): return (T + datetime.timedelta(days=days)).strftime('%d-%b-%Y')
def svc(n, end):
    return {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9%07d' % n, 'Status': 'ACTIVE', 'End Date': dmy(end), 'PAK/Serial Number': 'FOCP%04d' % n,
            'Instance Number': str(990100 + n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '778',
            'End Customer Name': 'TESTKUNDE GAMMA A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
def cisco_svc(ends):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, (n, end) in enumerate(sorted(ends.items())): ws.write_row(5 + i, 0, [svc(n, end).get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
    renewal.rebuild(db)
def pmc_item(n, end, status='', comment=''):
    return {'row_number': n, 'customer': 'TESTKUNDE GAMMA A/S', 'product': 'C9300-48P', 'serial': 'FOCP%04d' % n, 'instance': str(990100 + n), 'service': 'SNT',
            'expiry': (T + datetime.timedelta(days=end)).strftime('%d-%m-%Y'), 'owner': 'Bo', 'customer_status': status, 'comment': comment,
            'opportunity': '500', 'selection': 'Tilvalgt'}
def pmc_imp(items):
    st = {}; pmc.save_import(db, 'pmc.xlsx', items, {}, st); renewal.rebuild(db); return st
def line(n):
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        return dict(c.execute('SELECT * FROM renewal_rows WHERE instance=?', (str(990100 + n),)).fetchone())
def set_line(n, field, value):
    return renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'rids': [line(n)['rid']], 'field': field, 'value': value, 'build': renewal.current_build(db)})
def wl_for(n):
    return [x for x in renewal.work_lines(db) if x['instance'] == str(990100 + n)]

ENDS = {1: 20, 2: 25, 3: 30, 4: 40, 5: 50}
cisco_svc(ENDS)
pmc_imp([pmc_item(2, 25, 'Booket', 'Booket i Excel'), pmc_item(3, 30)])
set_line(1, 'customer_status', 'Booket'); set_line(1, 'comment', 'Ordre modtaget')
set_line(3, 'customer_status', 'Booket')   # PMC-linje: programmets forrang
set_line(4, 'customer_status', 'Tilbud sendt'); set_line(5, 'customer_status', 'Afventer kunden')
check(line(1)['customer_status'] == 'Booket' and line(2)['customer_status'] == 'Booket' and line(3)['customer_status'] == 'Booket', 'I år: tre linjer er booket')
with sqlite3.connect(db) as c:
    per1 = c.execute("SELECT period FROM renewal_edits WHERE ident='I:990101'").fetchone()[0]
check(per1 == iso(20), f'Rettelsen gemmes med linjens periode ({per1})')
booked_before = sum(x['state'] == 'booked' for n in (1, 2, 3) for x in wl_for(n))

cisco_svc({1: 385, 2: 390, 3: 395, 4: 55, 5: 50})   # Cisco har forlænget 1-3 med et år; linje 4 er rettet 15 dage
l1, l2, l3, l4, l5 = (line(n) for n in range(1, 6))
check(l1['customer_status'] == '' and l1['comment'] == '', 'Linje uden for PMC: status og kommentar nulstillet ved ny periode')
check(l2['customer_status'] == '' and l2['comment'] == '', 'PMC-linje: arkets "Booket" fra sidste periode tæller ikke i den nye periode')
check(l3['customer_status'] == '', 'PMC-linje med programmets forrang: forrangen ophører ved ny periode')
check(l4['customer_status'] == 'Tilbud sendt' and l5['customer_status'] == 'Afventer kunden', 'Lille datorettelse og uændret dato: intet nulstilles')
h = {k: (p_, st_, cm, src) for k, p_, st_, cm, src in q("SELECT key,period,status,comment,source FROM period_history WHERE kind='line'")}
check(h.get('I:990101') == (iso(20), 'Booket', 'Ordre modtaget', 'program'), f"Historik linje 1: {h.get('I:990101')}")
check(h.get('I:990102') == (iso(25), 'Booket', 'Booket i Excel', 'pmc-ark'), f"Historik linje 2: {h.get('I:990102')}")
check(h.get('I:990103', ('',))[0] == iso(30) and h['I:990103'][1] == 'Booket' and h['I:990103'][3] == 'program', f"Historik linje 3: {h.get('I:990103')}")
check(not q("SELECT 1 FROM field_overrides WHERE line_key LIKE '%|990103'"), 'Forrangen for den gamle periode er fjernet')
check(q("SELECT xl_status FROM pmc_rows WHERE instance='990102'")[0][0] == 'Booket', 'Arkets egen værdi er bevaret (intet slettet)')
booked_after = sum(x['state'] == 'booked' for n in (1, 2, 3) for x in wl_for(n))
cur = [x for n in (1, 2, 3) for x in wl_for(n) if x.get('period') != 'tidligere']
check(booked_after == booked_before == 3, f'Min uge: de tre bookinger tæller stadig på deres egen dato ({booked_before} -> {booked_after})')
check(all(x['state'] == 'open' for x in cur), 'Min uge: den nye periode er åben')
res = renewal.search(db, {'q': '990101'})
check(res['rows'] and res['rows'][0].get('prev', [{}])[0].get('status') == 'Booket', 'Overblikket viser tidligere periode på linjen')

print('7) Nyt PMC-ark efter Ciscos forlængelse:')
st = pmc_imp([pmc_item(2, 390, 'Booket', 'Booket i Excel'), pmc_item(3, 395)])   # ny udløbsdato, men samme status ført videre
check(st.get('carried_old_period') == 1 and line(2)['customer_status'] == '', 'Samme status ført videre med ny udløbsdato: tæller ikke som ny booking')
st = pmc_imp([pmc_item(2, 390, 'Tilbud sendt', 'Nyt tilbud'), pmc_item(3, 395)])
check(line(2)['customer_status'] == 'Tilbud sendt' and line(2)['comment'] == 'Nyt tilbud', 'Ny status i arket for den nye periode bruges')
st = pmc_imp([pmc_item(2, 25, 'Booket', 'Booket i Excel'), pmc_item(3, 395)])   # det gamle ark indlæses igen
check(line(2)['customer_status'] == '', 'Gammelt PMC-ark (gammel udløbsdato) genopliver ikke den gamle booking')
set_line(3, 'customer_status', 'Booket')
pmc_imp([pmc_item(2, 390), pmc_item(3, 395, 'Tilbud sendt')])
check(line(3)['customer_status'] == 'Booket', 'Ny booking i programmet i den nye periode har forrang over arket som i v1.22.0')
set_line(1, 'customer_status', 'Booket')
cisco_svc({1: 385, 2: 390, 3: 395, 4: 55, 5: 50})
check(line(1)['customer_status'] == 'Booket', 'Ny booking uden for PMC bliver stående ved næste Cisco-import (samme periode)')

print('8) Migrering af rettelser fra før v1.23.0:')
with sqlite3.connect(db) as c:
    c.execute("UPDATE renewal_edits SET period='' WHERE ident='I:990105'")
    c.execute("DELETE FROM renewal_meta WHERE k='fp'")
renewal.rebuild(db)
check(line(5)['customer_status'] == 'Afventer kunden' and q("SELECT period FROM renewal_edits WHERE ident='I:990105'")[0][0] == iso(50),
      'Rettelse uden periode beholder sin værdi og får linjens nuværende slutdato')

print('9) Gentagne importer (gennemgang af PR #16):')
# PMC: Booket i gammel periode -> Cisco forlænger -> nyt ark med ny udløbsdato, men uændret status og note – indlæst flere gange
ENDS2 = {1: 385, 2: 390, 3: 395, 4: 55, 5: 50, 6: 15, 7: 18}
cisco_svc(ENDS2)
base = [pmc_item(2, 390), pmc_item(3, 395)]
pmc_imp(base + [pmc_item(6, 15, 'Booket', 'Ordre 4711'), pmc_item(7, 18, 'Tilbud sendt', '')])
check(line(6)['customer_status'] == 'Booket', 'Linje 6: Booket i den gamle periode')
ENDS2.update({6: 200, 7: 203}); cisco_svc(ENDS2)   # Cisco forlænger linje 6 og 7
check(line(6)['customer_status'] == '' and line(7)['customer_status'] == '', 'Cisco forlænger: begge linjer åbne')
for i in range(1, 4):
    st = pmc_imp(base + [pmc_item(6, 200, 'Booket', 'Ordre 4711'), pmc_item(7, 203, 'Tilbud sendt', '')])
    check(line(6)['customer_status'] == '' and line(7)['customer_status'] == '',
          f'Import nr. {i} af samme nye ark (ny udløbsdato, uændret status og note): linjerne forbliver åbne')
check(sum(x['state'] == 'booked' for x in wl_for(6)) == 1, 'Min uge: kun den gamle booking tæller – ingen ny booking opstår ved gentagne importer')
check(len(q("SELECT 1 FROM period_history WHERE key='I:990106'")) == 1, 'Historikken har én post for den gamle periode (ingen dubletter)')
pmc_imp(base + [pmc_item(6, 200, 'Booket', 'Ny ordre 2027'), pmc_item(7, 203, 'Tilbud sendt', '')])
check(line(6)['customer_status'] == '' and line(6)['comment'] == 'Ny ordre 2027',
      'v1.23.1: ændret note med uændret "Booket": noten er aktuel, men den gamle status gælder ikke den nye periode')
pmc_imp(base + [pmc_item(6, 200, 'Booket', 'Ny ordre 2027'), pmc_item(7, 203, 'Tilbud sendt', '')])
check(line(6)['customer_status'] == '' and line(6)['comment'] == 'Ny ordre 2027', '... også ved næste import af samme ark')

# Subscriptions: gammelt subscription-ark efter forlængelse – også gentaget
cisco(it('Sub3000001', iso(20)))
subscriptions.edit(db, 'Sub3000001', 'status', 'Booket')
cisco(it('Sub3000001', iso(200)))   # forlænget (inden for 12 mdr., så begge perioder ses i Min uge)
for i in range(1, 3):
    sheet(it('Sub3000001', iso(20), status='Booket', notice='gammel note', monthly='99'))
    row = q("SELECT renewal,status,status_period,monthly FROM sub_rows WHERE sub_id='Sub3000001'")[0]
    check(row == (iso(200), '', iso(200), '1'), f'Gammelt subscription-ark nr. {i}: flytter ikke dato eller andre felter tilbage ({row})')
w = sorted((x['date'].isoformat(), x['state']) for x in subscriptions.work_lines(db) if x['sub_id'] == 'Sub3000001')
check(w == [(iso(20), 'booked'), (iso(200), 'open')], f'Min uge: gammel booking på gammel dato, ny åben mulighed på ny dato ({w})')
sheet(it('Sub3000001', iso(200), status='I gang', notice='nyt år'))
check(q("SELECT renewal,status FROM sub_rows WHERE sub_id='Sub3000001'")[0] == (iso(200), 'I gang'), 'Et ark for den nuværende periode opdaterer som hidtil')

print('10) Gammelt subscription-ark ændrer hverken ansvarlig eller livscyklus (gennemgang af PR #16):')
def sub_row(sid): return q("SELECT status,agent,cisco_status,renewal FROM sub_rows WHERE sub_id=?", sid)[0]
def wl_sub(sid): return sorted((x['date'].isoformat(), x['state'], x['owner']) for x in subscriptions.work_lines(db) if x['sub_id'] == sid)
for sid, old_cs in (('Sub3000010', 'CANCELLED'), ('Sub3000011', 'EXPIRED'), ('Sub3000013', 'CANCELED')):
    cisco(it(sid, iso(-215)))
    cisco(it(sid, iso(150)))                                                  # nuværende periode
    sheet(it(sid, iso(150), status='I gang', agent='Bo'))                     # teamets ark for den nuværende periode
    before = sub_row(sid)
    check(before == ('I gang', 'Bo', 'ACTIVE', iso(150)), f'{sid}: udgangspunkt I gang / Bo / ACTIVE ({before})')
    for i in (1, 2):
        sheet(it(sid, iso(-215), st=old_cs, status='Cancelled' if old_cs != 'EXPIRED' else 'Expired', agent='Anna'))
        after = sub_row(sid)
        check(after == before, f'{sid}: gammelt ark med {old_cs} og ansvarlig Anna (import {i}): status, ansvarlig, Cisco-status og dato uændret ({after})')
    check(wl_sub(sid) == [(iso(150), 'open', 'Bo')], f'{sid}: Min uge viser stadig den aktuelle fornyelse som åben hos Bo ({wl_sub(sid)})')
# Cisco har selv sat den nuværende periode til EXPIRED – et gammelt ark med ACTIVE må ikke "genaktivere" den
cisco(it('Sub3000012', iso(-400)))
cisco(it('Sub3000012', iso(-10), st='EXPIRED'))
check(sub_row('Sub3000012')[0] == 'Expired', 'Sub3000012: Cisco EXPIRED i den nuværende periode')
sheet(it('Sub3000012', iso(-400), st='ACTIVE', status='I gang', agent='Anna'))
check(sub_row('Sub3000012')[:3] == ('Expired', '', 'EXPIRED'), f"Gammelt ark med ACTIVE fjerner ikke Expired og sætter ingen ansvarlig ({sub_row('Sub3000012')})")
# Et ark for den NUVÆRENDE periode virker som hidtil: ansvarlig og livscyklus opdateres
sheet(it('Sub3000010', iso(150), st='CANCELLED', status='I gang', agent='Carl'))
check(sub_row('Sub3000010')[:2] == ('Cancelled', 'Carl'), f"Ark for den nuværende periode: ansvarlig og CANCELLED bruges som hidtil ({sub_row('Sub3000010')})")

print('11) v1.23.1 – status og kommentar hver for sig (PMC):')
ENDS3 = dict(ENDS2); ENDS3.update({8: 12, 9: 14, 10: 16, 11: 18}); cisco_svc(ENDS3)
base3 = base + [pmc_item(6, 200, 'Booket', 'Ny ordre 2027'), pmc_item(7, 203, 'Tilbud sendt', '')]
pmc_imp(base3 + [pmc_item(8, 12, 'Booket', 'Ordre A'), pmc_item(9, 14, 'Booket', 'Ordre B'), pmc_item(10, 16, 'Booket', 'Ordre C'), pmc_item(11, 18, 'Booket', 'Ordre D')])
set_line(11, 'comment', 'Rettet i programmet')       # lokal rettelse (forrang) på kommentaren
check(all(line(n)['customer_status'] == 'Booket' for n in (8, 9, 10, 11)), 'Udgangspunkt: fire linjer booket i den gamle periode')
ENDS3.update({8: 190, 9: 192, 10: 194, 11: 196}); cisco_svc(ENDS3)   # Cisco forlænger alle fire
check(all(line(n)['customer_status'] == '' for n in (8, 9, 10, 11)), 'Cisco forlænger: alle fire åbne i den nye periode')
h11 = q("SELECT status,comment,source FROM period_history WHERE key='I:990111'")
check(h11 == [('Booket', 'Rettet i programmet', 'program')], f'Linje med lokal kommentar: status og programmets kommentar i historikken ({h11})')
newsheet = lambda st8, cm8, st9, cm9, st10, cm10, st11, cm11: pmc_imp(base3 + [pmc_item(8, 190, st8, cm8), pmc_item(9, 192, st9, cm9),
                                                                          pmc_item(10, 194, st10, cm10), pmc_item(11, 196, st11, cm11)])
for i in (1, 2, 3):
    st = newsheet('Booket', 'Ordre A', 'Booket', 'Kunden ringer i maj', 'Tilbud sendt', 'Ordre C', 'Booket', 'Ordre D')
    l8, l9, l10, l11 = (line(n) for n in (8, 9, 10, 11))
    check(l8['customer_status'] == '' and l8['comment'] == '', f'Import {i} – uændret status og kommentar: begge hører til den gamle periode')
    check(l9['customer_status'] == '' and l9['comment'] == 'Kunden ringer i maj', f'Import {i} – ændret kommentar, uændret "Booket": kommentaren er aktuel, status er ikke')
    check(l10['customer_status'] == 'Tilbud sendt' and l10['comment'] == '', f'Import {i} – ændret status, uændret kommentar: status er aktuel, den gamle kommentar er ikke')
    check(l11['customer_status'] == '' and l11['comment'] == '', f'Import {i} – lokal kommentar fra sidste periode har ikke forrang i den nye')
wl9 = [x for x in wl_for(9)]
check(sorted((x['date'].isoformat(), x['state']) for x in wl9) == [(iso(14), 'booked'), (iso(192), 'open')],
      f"Min uge: kun den gamle booking tæller; den nye periode er åben ({sorted((x['date'].isoformat(), x['state']) for x in wl9)})")
check(st.get('carried_old_period', 0) >= 3, f"Importbeskeden tæller statusser ført videre ({st.get('carried_old_period')})")
# programmets feltvise forrang virker fortsat i den nye periode
set_line(9, 'customer_status', 'Booket')
set_line(10, 'comment', 'Programmets note 2027')
newsheet('Booket', 'Ordre A', 'Booket', 'Kunden ringer i maj', 'Afventer kunden', 'Ordre C', 'Booket', 'Ordre D')
check(line(9)['customer_status'] == 'Booket' and line(9)['comment'] == 'Kunden ringer i maj', 'Ny booking sat i programmet gælder den nye periode; arkets aktuelle kommentar står')
check(line(10)['customer_status'] == 'Afventer kunden' and line(10)['comment'] == 'Programmets note 2027', 'Forrang pr. felt: programmets kommentar vinder, arkets nye status bruges')
n_hist = len(q('SELECT 1 FROM period_history'))
newsheet('Booket', 'Ordre A', 'Booket', 'Kunden ringer i maj', 'Afventer kunden', 'Ordre C', 'Booket', 'Ordre D')
check(len(q('SELECT 1 FROM period_history')) == n_hist, 'Gentaget import tilføjer ingen dubletter til historikken')

print('12) Rettelse af en booking registreret forkert med v1.23.0 (manuelt, uden at røre historikken):')
# Simulér v1.23.0-fejlen: linje 8 står "Booket" fra arket og er (forkert) knyttet til den nye periode
with sqlite3.connect(db) as c:
    c.execute("UPDATE pmc_rows SET customer_status='Booket',st_period=?,xl_period=? WHERE instance='990108'", (iso(190), iso(190)))
    c.execute("DELETE FROM renewal_meta WHERE k='fp'")
renewal.rebuild(db)
check(line(8)['customer_status'] == 'Booket', 'Udgangspunkt: forkert "Booket" i den nye periode')
n_hist = q('SELECT COUNT(*) FROM period_history')[0][0]
import locks   # #63: en (forkert) manuel Booket er låst – den ophæves med "Ophæv manuel Booket" (årsag), derefter rettes status
locks.release_manual(db, {'rids': [line(8)['rid']], 'build': renewal.current_build(db), 'reason': 'Forkert periode (v1.23.0-fejl) – opdigtet test'})
set_line(8, 'customer_status', 'Tilbud sendt')           # rettelsen: sæt den rigtige status i programmet
for i in (1, 2):
    newsheet('Booket', 'Ordre A', 'Booket', 'Kunden ringer i maj', 'Afventer kunden', 'Ordre C', 'Booket', 'Ordre D')
    check(line(8)['customer_status'] == 'Tilbud sendt', f'Import {i} efter rettelsen: arket sætter ikke "Booket" tilbage')
check(q('SELECT COUNT(*) FROM period_history')[0][0] == n_hist, 'Historikken er urørt')
check(q("SELECT COUNT(*) FROM pmc_status_events WHERE line_key LIKE '%|990108' AND new_status='Tilbud sendt' AND source='edit'")[0][0] == 1, 'Rettelsen er logget')

print('13) "Følg PMC-arket igen" må ikke genoplive en gammel booking (gennemgang af PR #17):')
ENDS4 = dict(ENDS3); ENDS4.update({12: 11, 13: 13, 14: 15}); cisco_svc(ENDS4)
base4 = base3 + [pmc_item(8, 190, 'Booket', 'Ordre A'), pmc_item(9, 192, 'Booket', 'Kunden ringer i maj'), pmc_item(10, 194, 'Afventer kunden', 'Ordre C'),
                 pmc_item(11, 196, 'Booket', 'Ordre D')]
pmc_imp(base4 + [pmc_item(12, 11, 'Booket', 'Gammel 12'), pmc_item(13, 13, 'Booket', 'Gammel 13'), pmc_item(14, 15, 'Booket', 'Gammel 14')])
ENDS4.update({12: 180, 13: 182, 14: 184}); cisco_svc(ENDS4)
sheet4 = base4 + [pmc_item(12, 180, 'Booket', 'Ny kommentar 12'), pmc_item(13, 182, 'Booket', 'Gammel 13'), pmc_item(14, 184, 'Booket', 'Ny kommentar 14')]
pmc_imp(sheet4)
check(all(line(n)['customer_status'] == '' for n in (12, 13, 14)), 'Udgangspunkt: den nye periode er åben på alle tre linjer')
check(line(12)['comment'] == 'Ny kommentar 12' and line(13)['comment'] == '', 'Ny kommentar er aktuel; uændret kommentar er ikke')
def follow(n, field=''):
    return renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'rids': [line(n)['rid']], 'action': 'follow_pmc', 'field': field, 'build': renewal.current_build(db)})
def booked_now(n): return [x['date'].isoformat() for x in wl_for(n) if x['state'] == 'booked']
# a) enkeltlinje i Fornyelsesoverblikket, status
set_line(12, 'customer_status', 'Tilbud sendt'); follow(12, 'customer_status')
check(line(12)['customer_status'] == '', f"Følg arket (status, én linje): arkets gamle \"Booket\" gælder ikke den nye periode ({line(12)['customer_status']!r})")
check(booked_now(12) == [iso(11)], f'Min uge: kun den gamle periode er booket ({booked_now(12)})')
# b) kommentar: følg en kommentar, der hører til sidste periode
set_line(13, 'comment', 'Programmets note'); follow(13, 'comment')
check(line(13)['comment'] == '', f"Følg arket (kommentar): arkets kommentar fra sidste periode vises ikke som aktuel ({line(13)['comment']!r})")
set_line(12, 'comment', 'Programmets note 12'); follow(12, 'comment')
check(line(12)['comment'] == 'Ny kommentar 12', 'Følg arket (kommentar): arkets nye kommentar for den nye periode bruges')
# c) massehandling (begge felter) på flere linjer
set_line(14, 'customer_status', 'Tilbud sendt'); set_line(13, 'customer_status', 'Udbud')
renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'rids': [line(13)['rid'], line(14)['rid']], 'action': 'follow_pmc', 'field': '', 'build': renewal.current_build(db)})
check(line(13)['customer_status'] == '' and line(14)['customer_status'] == '' and line(14)['comment'] == 'Ny kommentar 14',
      'Følg arket som massehandling: ingen gammel "Booket" i den nye periode; ny kommentar bruges')
# d) PMC-ark-visningen
set_line(12, 'customer_status', 'Afventer salg')
pid12 = line(12)['pmc_id']; pmc.follow_pmc(db, pid12, 'customer_status'); renewal.sync_pmc_row(db, pid12)
check(line(12)['customer_status'] == '' and q('SELECT customer_status FROM pmc_rows WHERE id=?', pid12)[0][0] == '',
      'Følg arket fra PMC-ark-visningen: samme regel')
# e) efter ny import og ombygning: stadig ingen ny booking
pmc_imp(sheet4)
with sqlite3.connect(db) as c: c.execute("DELETE FROM renewal_meta WHERE k='fp'")
renewal.rebuild(db)
check(all(line(n)['customer_status'] == '' for n in (12, 13, 14)) and all(booked_now(n) == [iso(e)] for n, e in ((12, 11), (13, 13), (14, 15))),
      'Efter ny import og ombygning: kun de gamle perioder er booket')
# f) følg arket, når arkets status ER for den nye periode: bruges som hidtil
set_line(10, 'customer_status', 'Udbud'); follow(10, 'customer_status')
check(line(10)['customer_status'] == 'Afventer kunden', 'Følg arket, når arkets status hører til den nuværende periode: den bruges som hidtil')

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
