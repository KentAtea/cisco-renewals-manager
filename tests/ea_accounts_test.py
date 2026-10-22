"""v1.26.0 (issue #32): EA-test – import, regler og overblik uden server. Kun syntetiske data (ea_demo.py).
Kør fra repo-roden: python tests/ea_accounts_test.py"""
import os, sys, io, json, sqlite3, datetime
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import xlsxwriter
import dktime, ea_accounts as eaa, ea_import as imp, ea_demo

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
def raises(fn, exc=ValueError):
    try:
        fn(); return ''
    except exc as e:
        return str(e) or 'fejl'
T = dktime.today()
os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/ea_accounts.db')
def fresh():
    for x in (db, db + '-wal', db + '-shm'):
        if os.path.exists(x): os.remove(x)
    with sqlite3.connect(db) as c:
        eaa.setup(c)
        c.execute('CREATE TABLE sub_rows (sub_id TEXT PRIMARY KEY,customer TEXT,offer TEXT,agent TEXT,status TEXT,notice TEXT,renewal TEXT,end TEXT,start TEXT,currency TEXT,monthly TEXT,po TEXT,cisco_status TEXT)')
def q(sql, *a):
    with sqlite3.connect(db) as c: return c.execute(sql, a).fetchall()
def counts():
    return tuple(q(f'SELECT COUNT(*) FROM {t}')[0][0] for t in ('eaa_customers', 'eaa_agreements', 'eaa_opps', 'eaa_umbrella', 'eaa_raw', 'eaa_activities', 'eaa_imports'))
ACK = {'ack:columns': True}
def run(blob, fn, choices=None, scope='real', link=False):
    """link=True: brugeren vælger "samme kunde" for kunder med præcis samme navn (fx genimport af samme fil)."""
    p = imp.preview(db, blob, fn, scope)
    ch = {x['id']: 0 for x in p['conflicts']}
    ch.update({x['id']: next((c['id'] for c in x['candidates'] if c.get('same_name')), 'new') if link and x['kind'] == 'kunde' else 'new' for x in p['doubts']})
    ch.update(ACK)
    ch.update(choices or {})
    return p, imp.confirm(db, p['token'], ch)
def wb(sheets):
    b = io.BytesIO(); w = xlsxwriter.Workbook(b, {'in_memory': True})
    for name, rows in sheets.items():
        ws = w.add_worksheet(name)
        for i, r in enumerate(rows):
            for j, v in enumerate(r):
                if v is not None: ws.write(i, j, v)
    w.close(); return b.getvalue()

A, B = ea_demo.build_mapping(T), ea_demo.build_attack(T)

print('1) Excel-læser og tabeller (begge formater):')
shA, shB = imp.read_workbook(A), imp.read_workbook(B)
fA, iA = imp.tables(shA); fB, iB = imp.tables(shB)
check(imp.detect_format(shA)[0] == 'A' and imp.detect_format(shB)[0] == 'B', 'Format A (EA Account Mapping) og B (Kunde attackliste FY27) genkendes')
salg = next(s for s in iB if s['name'] == 'Salg')
check(salg['hidden'] and salg['tables'][0]['type'] == 'salg' and salg['tables'][0]['rows'] == 2 and 'kontrol' in salg['note'], 'Skjult Salg-fane læses som separat kilde til kontrol')
farm = next(t for t in fB if t['sheet'] == 'Farming FY27')
check(any(r['values'].get('sub_id') == 'Sub900004' for r in farm['rows']), 'Skjult/filtreret række læses (Sub900004 i Farming)')
anna = [t for t in fA if t['sheet'] == 'Anna']
check([t['type'] for t in anna] == ['mapping', 'opp'] and anna[1]['section'] == 'Pipeline', 'Flere tabeller pr. fane: Active Target Accounts og Pipeline')
check(all(16384 not in t['map'] for t in anna) and 'kolonne' not in json.dumps([t['map'] for t in fA]).casefold(), 'Referencetabel til XFD og generiske "Kolonne"-felter ignoreres')
tmpl = next(s for s in iA if s['name'] == 'Template overview')
check(not tmpl['tables'] and 'Tom fane' in tmpl['note'], 'Tom skabelon genkendes og springes over')
data = next(s for s in iA if s['name'] == 'Attackliste DATA')
check('Ukendt testfelt' in data['tables'][0]['unknown_columns'], 'Ukendte kolonner vises i forhåndsvisningen')
check(raises(lambda: imp.read_workbook(b'ikke en excel-fil')) != '' and raises(lambda: imp.preview(db, A, 'fil.csv')) != '', 'Ugyldig fil og forkert filtype afvises')

print('2) Datoer:')
check(imp.parse_date(46000.0) == ('2025-12-09', 'ok') and imp.parse_date('15-01-2027') == ('2027-01-15', 'ok') and imp.parse_date('2027-01-15') == ('2027-01-15', 'ok'),
      'Excel-dato, dansk dato og ISO-dato læses')
check(imp.parse_date('marts')[1] == 'month' and imp.parse_date('Maj')[1] == 'month', 'Månedsnavne (TEXT(slutdato,"MMMM")) er ikke datoer')
check(imp.parse_date('31-02-2027')[1] == 'invalid' and imp.parse_date('TBD')[1] == 'text', 'Ugyldig dato og fritekst skelnes')

print('3) Import af format A og B – én aftale pr. Subscription ID:')
fresh()
pA, rA = run(A, 'A.xlsx')
pB = imp.preview(db, B, 'B.xlsx')
conf = [x for x in pB['conflicts'] if x['id'].startswith('agr:SUB900001:owner')]
check(conf and {o['value'] for o in conf[0]['options']} == {'Anna', 'Dorthe'}, 'Konflikt: forskellig ansvarlig for samme aftale på to faner')
before = counts()
check('Vælg en værdi' in raises(lambda: imp.confirm(db, pB['token'], {})) and counts() == before, 'Konflikt kræver valg – uden valg gemmes intet')
ch = {x['id']: 0 for x in pB['conflicts']} | ACK
ch[conf[0]['id']] = [o['value'] for o in conf[0]['options']].index('Dorthe')
rB = imp.confirm(db, pB['token'], ch)
agr = {r[0]: r for r in q('SELECT sub_id,owner,prov,next_tf,next_tf_raw,raw,end FROM eaa_agreements')}
check(len(agr) == 4 and len(json.loads(agr['Sub900001'][2])) == 3, f'Én aftale pr. Subscription ID med alle kilder (Sub900001: {len(json.loads(agr["Sub900001"][2]))} kilder fra 3 rækker)')
check(agr['Sub900001'][1] == 'Dorthe', 'Det valgte svar på konflikten gemmes')
check(agr['Sub900004'][3] == '' and agr['Sub900004'][4] == 'marts', 'Next TF som månedsnavn gemmes som original – ikke som dato')
check(json.loads(agr['Sub900001'][5]).get('monthly') in ('1.250,00', '1250') and agr['Sub900002'][6] != '', 'Beløb som tekst gemmes som i filen')
check(json.loads(agr['Sub900002'][5]).get('days_until_renewal') == '5', 'Days Until Renewal gemmes kun som original (genberegnes ved visning)')
check(q('SELECT offer FROM eaa_agreements WHERE sub_id="Sub900001"')[0][0] == 'Cisco EA 3.0 Networking', 'Felter fra en anden fil bevares, når en fil mangler dem (Offer Name)')
check(q("SELECT COUNT(*) FROM eaa_raw WHERE kind='salg'")[0][0] == 2 and rB['salg_rows'] == 2, 'Salg-rækker gemmes kun som kontrolkilde')
check(len(pA['totals']) == 1 and q('SELECT COUNT(*) FROM eaa_umbrella')[0][0] == 3, 'Umbrella: totalrække foreslås til kontrol og tælles ikke med')
opp = {r[0]: r for r in q('SELECT title,focus,focus_raw,status,status_raw,raw FROM eaa_opps')}
mixed = next(r for r in opp.values() if r[2] == 'Convert/Expand')
check(mixed[1] == '' and mixed[3] == 'I gang', 'Blandet fokus (Convert/Expand) bevares som original – ingen gætteregel')
empty = [r for r in opp.values() if r[4] == '']
check(empty and all(r[3] == eaa.STATUS_UNKNOWN for r in empty), 'Tom importeret status = Ikke afklaret (ikke automatisk åben pipeline)')
check('125.000 kr' in json.dumps(json.loads(next(r for r in opp.values() if r[1] == 'Expand')[5]), ensure_ascii=False), 'Salgspris som tekst bevares rå med "betydning uafklaret"')
cust = q('SELECT COUNT(*),COUNT(DISTINCT norm) FROM eaa_customers')[0]
check(cust[0] == cust[1] == 5, f'Kunder på tværs af faner og filer oprettes én gang ({cust[0]})')

print('4) Genimport er idempotent:')
before = counts()
p2, r2 = run(A, 'A.xlsx', link=True)
after = counts()
check(after[:5] == before[:5] and r2['customers_new'] == r2['agreements_new'] == r2['opps_new'] == 0, f'Samme fil igen giver ingen dubletter ({before[:5]} → {after[:5]})')
check(len(json.loads(q('SELECT prov FROM eaa_agreements WHERE sub_id="Sub900001"')[0][0])) == 4, 'Kilderne opdateres med den nye import (proveniens)')

print('5) Eget arbejde bevares ved import af opdateret fil (acceptkriterium):')
with sqlite3.connect(db) as c:
    cid = eaa.create_customer(c, {'name': 'TESTKUNDE OMEGA (manuel)', 'owner': 'Carl'}, 'Carl')['id']
    eaa.add_activity(c, {'customer_id': cid, 'kind': 'opgave', 'text': 'Ring op', 'due': (T - datetime.timedelta(days=1)).isoformat()}, 'Carl')
    oid = eaa.save_opp(c, {'customer_id': cid, 'title': 'Manuel mulighed', 'focus': 'Nyt logo'}, 'Carl')['id']
    alfa = c.execute("SELECT id FROM eaa_customers WHERE name='TESTKUNDE ALFA A/S'").fetchone()[0]
    aopp = c.execute("SELECT id FROM eaa_opps WHERE customer_id=? AND focus='Expand'", (alfa,)).fetchone()[0]
    eaa.save_opp(c, {'id': aopp, 'status': 'Vundet', 'owner': 'Bo'}, 'Carl')
    eaa.update_customer(c, {'id': alfa, 'owner': 'Carl'}, 'Carl')
    eaa.add_activity(c, {'customer_id': alfa, 'kind': 'note', 'text': 'Egen note'}, 'Carl')
pU, rU = run(ea_demo.build_mapping(T, 'updated'), 'A_opdateret.xlsx', link=True)
check(any('ændres fra' in x for x in pU['changes']), 'Ændringer i eksisterende data vises før import (gammel → ny)')
check(q('SELECT status,owner FROM eaa_opps WHERE id=?', aopp)[0] == ('Vundet', 'Bo') and rU['kept_manual'] >= 2, 'Manuelt ændret status og ansvarlig på en importeret mulighed bevares')
check(q('SELECT owner FROM eaa_customers WHERE id=?', alfa)[0][0] == 'Carl', 'Manuelt ændret ansvarlig på kunden bevares')
check(q('SELECT COUNT(*) FROM eaa_activities WHERE customer_id IN (?,?)', cid, alfa)[0][0] == 2 and q('SELECT title FROM eaa_opps WHERE id=?', oid)[0][0] == 'Manuel mulighed',
      'Manuel kunde, opgave, note og mulighed er urørte')
check(rU['opps_new'] == 1, 'Den nye mulighed i den opdaterede fil oprettes')
check(q("SELECT json_extract(mapping,'$.next_step.value') FROM eaa_customers WHERE id=?", alfa)[0][0] == 'Send forslag', 'Importerede kundeoplysninger opdateres')

print('6) Tvivl kræver valg – samme navn er ikke bevis for dublet:')
with sqlite3.connect(db) as c:
    eaa.create_customer(c, {'name': 'TESTKUNDE SIGMA A/S', 'owner': 'Anna'}, 'Anna')
f = wb({'Renewal prio': [['Subscription ID', 'Kunde', 'Ansvarlig', 'End Date'], ['Sub777001', 'TESTKUNDE SIGMA A/S', 'Anna', '01-06-2027']]})
p = imp.preview(db, f, 'sigma.xlsx')
check(len(p['doubts']) == 1 and p['doubts'][0]['kind'] == 'kunde', 'En manuel kunde med samme navn giver et tvivlstilfælde')
check('mangler' in raises(lambda: imp.confirm(db, p['token'], {})), 'Uden valg gemmes intet')
sig = q("SELECT id FROM eaa_customers WHERE name='TESTKUNDE SIGMA A/S'")[0][0]
imp.confirm(db, p['token'], {p['doubts'][0]['id']: sig} | ACK)
check(q("SELECT COUNT(*) FROM eaa_customers WHERE norm=?", eaa.norm('TESTKUNDE SIGMA A/S'))[0][0] == 1 and q("SELECT customer_id FROM eaa_agreements WHERE sub_id='Sub777001'")[0][0] == sig,
      'Valg "samme kunde" kobler aftalen til den manuelle kunde')
f2 = wb({'Pipeline': [['Kunde', 'Type', 'Noter', 'Salgspris'], ['TESTKUNDE ALFA A/S', 'Expand', 'Anden tekst end før', '1']]})
p = imp.preview(db, f2, 'opp.xlsx')
check(any(d['kind'] == 'mulighed' for d in p['doubts']), 'Mulighed uden ID, der ligner en eksisterende, kræver afklaring')

print('7) Fejl giver ingen delvis skrivning:')
bad = wb({'Attackliste DATA': [['Subscription ID', 'Kunde', 'End Date'], ['Sub888001', 'TESTKUNDE TAU A/S', '31-02-2027']]})
before = counts()
p = imp.preview(db, bad, 'bad.xlsx')
check(not p['ready'] and p['errors'] and 'ugyldig dato' in p['errors'][0], 'Ugyldig dato er en fejl, der skal rettes i filen')
check('fejl' in raises(lambda: imp.confirm(db, p['token'], {})) and counts() == before, 'Fil med fejl kan ikke importeres – intet gemt')
p = imp.preview(db, ea_demo.build_attack(T, 'updated'), 'B2.xlsx')
ch = {x['id']: 0 for x in p['conflicts']} | ACK
before = counts()
check(raises(lambda: imp.confirm(db, p['token'], ch, fail_after=3), RuntimeError) != '' and counts() == before, 'Fejl midt i importen: hele importen rulles tilbage')
wrong18 = wb({'Attackliste DATA': [['Subscription ID', 'Kunde', 'End Date', 'Udløb minus 18 måneder'], ['Sub999001', 'TESTKUNDE ETA A/S', '15-12-2027', '15-01-2026']]})
check(any('18 måneder' in w for w in imp.preview(db, wrong18, 'e18.xlsx')['warnings']), '"Udløb minus 18 måneder" kontrolleres mod slutdatoen')

print('8) Fælles Cisco-/Renewal-data ændres aldrig:')
with sqlite3.connect(db) as c:
    c.execute("INSERT INTO sub_rows(sub_id,customer,status,notice,renewal,end,cisco_status) VALUES('Sub900003','TESTKUNDE GAMMA A/S','Booket','Renewal-note','2026-01-01','2026-01-01','ACTIVE')")
p, r = run(ea_demo.build_attack(T, 'updated'), 'B3.xlsx', link=True)
check(q("SELECT status,notice,renewal FROM sub_rows WHERE sub_id='Sub900003'")[0] == ('Booket', 'Renewal-note', '2026-01-01'), 'Subscription-status, note og dato i fælles data er urørte')
check(any('Sub900003' in x and 'Fælles data ændres ikke' in x for x in p['source_conflicts']), 'Kildemodstrid mod Cisco/Renewal-data vises')

print('9) Overblik: tal, kliklister, datoer, delte ejere og ukendt:')
fresh()
with sqlite3.connect(db) as c:
    a = eaa.create_customer(c, {'name': 'TESTKUNDE A', 'owner': 'Anna'}, 'Anna')['id']
    b = eaa.create_customer(c, {'name': 'TESTKUNDE B', 'owner': 'Bo'}, 'Bo')['id']
    eaa.update_customer(c, {'id': b, 'co_owners': ['Anna']}, 'Bo')
    for sid, cid, tf, end in (('S1', a, T + datetime.timedelta(days=90), T + datetime.timedelta(days=30)), ('S2', a, T + datetime.timedelta(days=91), eaa.add_months(T, 18)),
                              ('S3', b, None, eaa.add_months(T, 18) + datetime.timedelta(days=1)), ('S4', b, T - datetime.timedelta(days=1), None)):
        c.execute('INSERT INTO eaa_agreements(scope,sub_id,customer_id,next_tf,end) VALUES(?,?,?,?,?)', ('real', sid, cid, tf.isoformat() if tf else '', end.isoformat() if end else ''))
    eaa.add_activity(c, {'customer_id': b, 'kind': 'opgave', 'text': 'x', 'due': (T - datetime.timedelta(days=1)).isoformat()}, 'Bo')
    eaa.add_activity(c, {'customer_id': b, 'kind': 'opgave', 'text': 'i dag', 'due': T.isoformat()}, 'Bo')
    eaa.save_opp(c, {'customer_id': a, 'title': 'uden ejer'}, '')
    eaa.save_opp(c, {'customer_id': a, 'title': 'med ejer', 'owner': 'Anna'}, '')
team = {x['key']: x for x in eaa.cards(db, 'real', '', T)['cards']}
anna = {x['key']: x for x in eaa.cards(db, 'real', 'Anna', T)['cards']}
bo = {x['key']: x for x in eaa.cards(db, 'real', 'Bo', T)['cards']}
check(team['customers']['count'] == 2 and anna['customers']['count'] == 2 and bo['customers']['count'] == 1, 'Medansvarlig ser kunden under "Mine", men teamet tæller den én gang')
check(team['tf']['count'] == 1 and team['tf']['unknown']['count'] == 1, 'True Forward: dag 90 er med, dag 91 og en passeret dato er ikke; manglende dato vises som ukendt')
check(team['expiry']['count'] == 2 and team['expiry']['unknown']['count'] == 1, 'Udløb: præcis 18 mdr. er med, dagen efter er ikke; manglende slutdato vises som ukendt')
check(team['overdue']['count'] == 1, 'Forfaldne opgaver: kun frist før i dag')
check(team['no_owner']['count'] == 1 and team['no_owner']['unknown']['count'] == 2, 'Muligheder uden ansvarlig (1) og Ikke afklaret (2) tælles hver for sig')
ok = True
for k, cdef in team.items():
    rows = eaa.items(db, cdef['kind'], cdef['ids'])['rows']
    ok &= len(rows) == cdef['count']
    if cdef['unknown']:
        ok &= len(eaa.items(db, cdef['kind'], cdef['unknown']['ids'])['rows']) == cdef['unknown']['count']
check(ok, 'Hver klikliste indeholder præcis de poster, tallet tæller (også "ukendt")')
check(all(c['unit'] and c['source'] for c in team.values()), 'Alle tal har tælleenhed og kilde')

print('10) Demo og rigtige data er adskilt:')
before = counts()
ea_demo.load(db, 'Anna')
check(counts()[0] > before[0] and eaa.scopes(db)['demo'] > 0 and eaa.scopes(db)['real'] == 2, 'Demodata indlæses kun i demodatasættet')
check({x['key']: x['count'] for x in eaa.cards(db, 'real', '', T)['cards']} == {k: v['count'] for k, v in team.items()}, 'Rigtige tal er uændrede efter indlæsning af demo')
with sqlite3.connect(db) as c:
    eaa.demo_clear(c)
check(counts() == before and eaa.scopes(db) == {'real': 2, 'demo': 0}, 'Ryd demodata sletter kun demo – rigtige data og manuelle registreringer er urørte')
check('Ukendt datasæt' in raises(lambda: eaa.cards(db, 'andet')), 'Ukendt datasæt afvises')

print('11) Review af PR #43 – fund 1: de faktiske overskrifter, sektioner over flere celler og Umbrella-linjer:')
fresh()
att = wb({'Farming FY27': [
    ['Pipeline', 'FY27'],                                                   # sektionstitel i to celler
    ['Kunde', 'Ansvarlig', 'Type', 'Opportunity portfolio', 'Note / lead type', 'Cisco Segment', 'Status', 'Salgspris'],
    ['TESTKUNDE PI A/S', 'Anna', 'Expand', 'Security', 'Kampagne', 'Enterprise', 'Åben', '1000'],
    ['TESTKUNDE PI A/S', 'Bo', 'Expand', 'Networking', 'Inbound', 'Enterprise', 'I gang', '2000']]})
ft, _ = imp.tables(imp.read_workbook(att))
check(len(ft) == 1 and ft[0]['type'] == 'opp' and ft[0]['section'] == 'Pipeline · FY27' and not ft[0]['unknown'],
      f'Attackliste: "Opportunity portfolio", "Note / lead type" og "Cisco Segment" genkendes; titel i to celler er en sektion ({ft[0]["type"]}, ukendte: {ft[0]["unknown"]})')
mapf = wb({'Anna': [
    ['Active Target Accounts'],
    ['Account Owner', 'End Customer', 'Attack Prio', 'Nex TF Date', 'Upsell Oppotunities', 'LicensManager', 'Service ContactP', 'Activity Status'],
    ['Anna', 'TESTKUNDE RHO A/S', 'A', '15-03-2027', 'Mere Security', 'lm@example.com', 'svc@example.com', 'Møde booket'],
    [],
    ['Pipeline', 'Anna'],                                                   # pipelineområde med to udfyldte titelceller
    ['Account Owner', 'End Customer', 'Next Step', 'Info'],
    ['Anna', 'TESTKUNDE RHO A/S', 'Send tilbud', 'Udvidelse af licenser']]})
mt, _ = imp.tables(imp.read_workbook(mapf))
check([t['type'] for t in mt] == ['mapping', 'opp'] and not mt[0]['unknown'],
      f'Mapping: Attack Prio, Nex TF Date, Upsell Oppotunities, LicensManager og Service ContactP genkendes; pipelineområdet læses som muligheder ({[t["type"] for t in mt]}, ukendte: {mt[0]["unknown"]})')
umbf = wb({'Umbrella Attack': [
    ['SAV Name', 'Produktbeskrivelse', 'Covered Line End Date FY-FQ', 'Service Bill to Partner Name', 'Sum af Item Quantity'],
    ['TESTKUNDE RHO A/S', 'Umbrella DNS Essentials', 'FY27-Q3', 'Partner Test ApS', 100],
    ['TESTKUNDE RHO A/S', 'Umbrella DNS Essentials', 'FY27-Q3', 'Partner Test ApS', 40],   # samme nøgle, anden linje – må ikke forsvinde
    ['TESTKUNDE RHO A/S', 'Umbrella DNS Essentials', 'FY28-Q1', 'Partner Test ApS', 100],
    ['TESTKUNDE RHO A/S', 'Umbrella SIG Add-on', 'FY27-Q3', 'Anden Partner A/S', 25],
    ['TESTKUNDE PI A/S', 'Umbrella Support', 'FY27-Q4', 'Partner Test ApS', 5],
    ['Total', None, None, None, 270]]})
pM = imp.preview(db, mapf, 'mapping_test.xlsx')
check([x['header'] for x in pM['columns']] == ['Type/fokus eller Mulighed eller Portfolio eller Attack Prio'] and pM['needs_ack'],
      'Pipelineområde uden fokus-kolonne (og uden Attack Prio): det manglende felt vises og skal bekræftes')
imp.confirm(db, pM['token'], ACK)
rho = q("SELECT mapping FROM eaa_customers WHERE name='TESTKUNDE RHO A/S'")[0][0]
mv = {k: v['value'] for k, v in json.loads(rho).items()}
reg_tf = q("SELECT next_tf FROM eaa_mapregs WHERE customer_id=(SELECT id FROM eaa_customers WHERE name='TESTKUNDE RHO A/S')")   # v1.26.3: pr. aftale
check(mv.get('attack_prio') == 'A' and reg_tf == [('2027-03-15',)] and 'next_tf' not in mv and mv.get('upsell') == 'Mere Security' and mv.get('license_manager') == 'lm@example.com'
      and mv.get('service_contact') == 'svc@example.com', f'Feltværdierne gemmes i de rigtige felter ({mv})')
check(q("SELECT COUNT(*) FROM eaa_opps")[0][0] == 1 and q("SELECT title FROM eaa_opps")[0][0] != '' and 'next_step' not in mv,
      'Rækken fra pipelineområdet bliver en mulighed – ikke kundeoplysninger')
pA2 = imp.preview(db, att, 'attack_test.xlsx')
check(not pA2['needs_ack'], 'De faktiske overskrifter kræver ingen ekstra bekræftelse')
imp.confirm(db, pA2['token'], {x['id']: 'new' for x in pA2['doubts']})
o = q("SELECT portfolio,lead_type,json_extract(raw,'$.segment'),status_raw,owner FROM eaa_opps WHERE customer_id=(SELECT id FROM eaa_customers WHERE name='TESTKUNDE PI A/S') ORDER BY id")
check(o == [('Security', 'Kampagne', 'Enterprise', 'Åben', 'Anna'), ('Networking', 'Inbound', 'Enterprise', 'I gang', 'Bo')], f'Portfolio, lead type og segment gemmes pr. mulighed ({o})')
pU1 = imp.preview(db, umbf, 'umbrella_test.xlsx')
check(not pU1['needs_ack'], 'Umbrella-overskrifterne kræver ingen ekstra bekræftelse')
check(sum(pU1['counts']['umbrella'].values()) == 5 and len(pU1['totals']) == 1, f'Umbrella: alle 5 produktlinjer bevares, totalrækken tælles ikke ({pU1["counts"]["umbrella"]})')
SAME = lambda p: {x['id']: next((c['id'] for c in x['candidates'] if c.get('same_name')), 'new') for x in p['doubts']}
imp.confirm(db, pU1['token'], SAME(pU1))
u = q("SELECT product,fy_raw,partner,qty_raw FROM eaa_umbrella ORDER BY id")
check(len(u) == 5 and ('Umbrella DNS Essentials', 'FY27-Q3', 'Partner Test ApS', '40') in u and ('Umbrella SIG Add-on', 'FY27-Q3', 'Anden Partner A/S', '25') in u,
      'Umbrella: kvartal, partner og antal gemmes for hver linje')
pU2 = imp.preview(db, umbf, 'umbrella_test.xlsx')
imp.confirm(db, pU2['token'], SAME(pU2))
check(q("SELECT COUNT(*) FROM eaa_umbrella")[0][0] == 5, 'Umbrella: genimport af samme fil giver ingen dubletter')
unk = wb({'Umbrella Attack': [['SAV Name', 'Produktbeskrivelse', 'Ny ukendt kolonne'], ['TESTKUNDE RHO A/S', 'Umbrella DNS Essentials', 'x']]})
pX = imp.preview(db, unk, 'ukendt.xlsx')
miss = {x['header'] for x in pX['columns'] if x['issue'] == 'missing'}
check(pX['needs_ack'] and any(x['header'] == 'Ny ukendt kolonne' for x in pX['columns']) and {'FY/FQ', 'Antal'} <= miss,
      f'Ukendte kolonner og manglende nøglefelter vises tydeligt ({sorted(miss)})')
before = counts()
check('Bekræft' in raises(lambda: imp.confirm(db, pX['token'], {x['id']: 'new' for x in pX['doubts']})) and counts() == before,
      'En delvist genkendt fil kan ikke importeres uden udtrykkelig bekræftelse – intet gemt')
imp.confirm(db, pX['token'], {x['id']: 'new' for x in pX['doubts']} | ACK)
check(q("SELECT json_extract(raw,'$.\"Ny ukendt kolonne\"') FROM eaa_umbrella ORDER BY id DESC LIMIT 1")[0][0] == 'x', 'Ukendte kolonner gemmes som original tekst (intet tabes)')

print('12) Fund 2: forskellige muligheder slås ikke sammen:')
fresh()
two = wb({'Pipeline': [['Kunde', 'Type', 'Opportunity portfolio', 'Status', 'Ansvarlig'],
                       ['TESTKUNDE MY A/S', 'Expand', 'Security', 'Åben', 'Anna'],
                       ['TESTKUNDE MY A/S', 'Expand', 'Security', 'I gang', 'Bo'],        # samme kunde/fokus/portfolio, anden status/ansvarlig
                       ['TESTKUNDE MY A/S', 'Expand', 'Networking', 'Åben', 'Anna']]})
p = imp.preview(db, two, 'to.xlsx')
check(p['counts']['opps']['new'] == 3 and not p['doubts'], 'Tre forskellige rækker = tre muligheder (status og ansvarlig indgår i sammenligningen)')
imp.confirm(db, p['token'], {})
check(q("SELECT COUNT(*) FROM eaa_opps")[0][0] == 3, 'Alle tre muligheder gemmes selvstændigt')
dup = wb({'Pipeline': [['Kunde', 'Type', 'Status'], ['TESTKUNDE NY A/S', 'Convert', 'Åben'], ['TESTKUNDE NY A/S', 'Convert', 'Åben']]})
p = imp.preview(db, dup, 'dup.xlsx')
dd = [x for x in p['doubts'] if x['kind'] == 'mulighed']
check(len(dd) == 1 and dd[0]['candidates'][0]['id'] == 'same', 'Helt ens rækker kræver et valg: samme mulighed eller to')
check('mangler' in raises(lambda: imp.confirm(db, p['token'], {})), 'Uden valg gemmes intet')
imp.confirm(db, p['token'], {dd[0]['id']: 'new'})
check(q("SELECT COUNT(*) FROM eaa_opps o JOIN eaa_customers c ON c.id=o.customer_id WHERE c.name='TESTKUNDE NY A/S'")[0][0] == 2, 'Valget "to selvstændige" giver to muligheder')
p = imp.preview(db, two, 'to.xlsx')
check(not [x for x in p['doubts'] if x['kind'] == 'mulighed'] and p['counts']['opps']['update'] == 3, 'Genimport af samme fil: helt ens rækker matches sikkert (3 opdateres)')
imp.confirm(db, p['token'], {x['id']: next(c['id'] for c in x['candidates'] if c.get('same_name')) for x in p['doubts']})
check(q("SELECT COUNT(*) FROM eaa_opps")[0][0] == 5, 'Ingen dubletter ved genimport')
chg = wb({'Pipeline': [['Kunde', 'Type', 'Opportunity portfolio', 'Status', 'Ansvarlig'], ['TESTKUNDE MY A/S', 'Convert', 'Security', 'Åben', 'Anna']]})
p = imp.preview(db, chg, 'chg.xlsx')
od = [x for x in p['doubts'] if x['kind'] == 'mulighed']
check(len(od) == 1 and len(od[0]['candidates']) == 3, 'Ændret fokus ved genimport: brugeren vælger, hvilken mulighed det er (eller ny)')
cust_ch = {x['id']: next(c['id'] for c in x['candidates'] if c.get('same_name')) for x in p['doubts'] if x['kind'] == 'kunde'}
target = od[0]['candidates'][0]['id']
imp.confirm(db, p['token'], cust_ch | {od[0]['id']: target})
check(q("SELECT focus_raw FROM eaa_opps WHERE id=?", target)[0][0] == 'Convert' and q("SELECT COUNT(*) FROM eaa_opps")[0][0] == 5, 'Den valgte mulighed opdateres – ingen ny')
both = wb({'Pipeline': [['Kunde', 'Type', 'Status'], ['TESTKUNDE MY A/S', 'Renewal', 'Åben'], ['TESTKUNDE MY A/S', 'Renewal', 'Vundet']]})
p = imp.preview(db, both, 'both.xlsx')
od = [x for x in p['doubts'] if x['kind'] == 'mulighed']
cust_ch = {x['id']: next(c['id'] for c in x['candidates'] if c.get('same_name')) for x in p['doubts'] if x['kind'] == 'kunde'}
before = counts()
check('samme eksisterende' in raises(lambda: imp.confirm(db, p['token'], cust_ch | {x['id']: target for x in od})) and counts() == before,
      'To rækker kan ikke kobles til samme eksisterende mulighed – intet gemt')

print('13) Fund 4: samme kundenavn er ikke nok på tværs af importer:')
fresh()
ia = wb({'Renewal prio': [['Subscription ID', 'Kunde', 'End Date'], ['SubTEST1', 'TESTKUNDE ENS', '01-06-2027']]})
ib = wb({'Renewal prio': [['Subscription ID', 'Kunde', 'End Date'], ['SubTEST2', 'TESTKUNDE ENS', '01-07-2027']]})
p = imp.preview(db, ia, 'a.xlsx'); imp.confirm(db, p['token'], {})
p = imp.preview(db, ib, 'b.xlsx')
check(p['counts']['customers'] == {'new': 0, 'update': 0, 'doubt': 1} and p['doubts'][0]['kind'] == 'kunde',
      f'Import B med samme navn, men et andet Subscription ID, giver et tvivlstilfælde – ikke en automatisk opdatering ({p["counts"]["customers"]})')
check('mangler' in raises(lambda: imp.confirm(db, p['token'], {})), 'Uden koblingsvalg gemmes intet')
check('Ugyldigt' in raises(lambda: imp.confirm(db, p['token'], {p['doubts'][0]['id']: 999})), 'Kun de tilbudte kunder kan vælges')
imp.confirm(db, p['token'], {p['doubts'][0]['id']: 'new'})
check(q("SELECT COUNT(*) FROM eaa_customers WHERE norm=?", eaa.norm('TESTKUNDE ENS'))[0][0] == 2, 'Valget "ny kunde" giver to selvstændige kunder')
p = imp.preview(db, ia, 'a.xlsx')
check(p['counts']['customers'] == {'new': 0, 'update': 1, 'doubt': 0} and not p['doubts'], 'Genimport af A: koblet sikkert via Subscription ID – ingen tvivl, ingen dublet')
ic = wb({'Renewal prio': [['Subscription ID', 'Kunde', 'End Date'], ['SubTEST1', 'TESTKUNDE ENS (anonymiseret)', '01-06-2027']]})
p = imp.preview(db, ic, 'c.xlsx')
check(p['counts']['customers']['update'] == 1 and any('via Subscription ID' in x for x in p['changes']), 'Andet navn, men samme Subscription ID: koblet via den sikre reference og vist i ændringerne')

print('14) Fund 3: kundesiden filtrerer tilbud pr. type og kontakter på serveren:')
fresh()
with sqlite3.connect(db) as c:
    k = eaa.create_customer(c, {'name': 'TESTKUNDE KORT A/S', 'card': 'TESTKUNDE KORT A/S', 'owner': 'Carl'}, 'Carl')['id']
    c.execute('CREATE TABLE quotes (id INTEGER PRIMARY KEY, name TEXT, draft TEXT, version INTEGER, status TEXT, kind TEXT, deleted INTEGER)')
    c.execute("INSERT INTO quotes(name,draft,version,kind) VALUES('TESTKUNDE KORT A/S','EA-1',1,'ea'),('TESTKUNDE KORT A/S','REN-1',1,'renewal'),('TESTKUNDE KORT A/S','GAMMEL-1',1,NULL)")
    c.execute('CREATE TABLE customer_contacts (customer TEXT, name TEXT, email TEXT, phone TEXT, role TEXT)')
    c.execute("INSERT INTO customer_contacts VALUES('TESTKUNDE KORT A/S','Kontakt Test','k@example.com','','')")
dq = lambda **kw: eaa.detail(db, k, **kw)['shared']
check([x['draft'] for x in dq(quote_kinds=['ea'])['quotes']] == ['EA-1'], 'Kun EA-adgang: Renewal-tilbud vises ikke')
check(sorted(x['draft'] for x in dq(quote_kinds=['renewal'])['quotes']) == ['GAMMEL-1', 'REN-1'], 'Kun Renewal-adgang: EA-tilbud vises ikke (tilbud uden type er Renewal)')
check(dq()['quotes'] is None and dq(quote_kinds=['ukendt'])['quotes'] is None, 'Ingen tilbudsadgang: ingen tilbud')
check(dq()['contacts'] is None and dq(can_contacts=True)['contacts'][0]['name'] == 'Kontakt Test', 'Kontakter kun med se-adgang til kundekartoteket')

print('15) Anden gennemgang af PR #43:')
print(' a) "Ny kunde" må ikke flytte eksisterende Umbrella-data:')
fresh()
u1 = wb({'Umbrella Attack': [['SAV Name', 'Produktbeskrivelse', 'FY/FQ', 'Partner', 'Antal'], ['TESTKUNDE U A/S', 'Umbrella DNS', 'FY27 Q1', 'Partner Test', 5]]})
p = imp.preview(db, u1, 'u.xlsx'); imp.confirm(db, p['token'], {})
old = q("SELECT id FROM eaa_customers")[0][0]
p = imp.preview(db, u1, 'u.xlsx')
check(p['counts']['umbrella'] == {'new': 0, 'update': 0, 'doubt': 1}, 'Forhåndsvisning: Umbrella-linjen afventer kundevalget (tvivl)')
imp.confirm(db, p['token'], {p['doubts'][0]['id']: 'new'})
new_c = q("SELECT id FROM eaa_customers WHERE id<>?", old)[0][0]
check(q("SELECT customer_id,qty_raw FROM eaa_umbrella ORDER BY id") == [(old, '5'), (new_c, '5')], 'Valget "ny kunde": den gamle kunde beholder sin linje, den nye kunde får sin egen')
u2 = wb({'Umbrella Attack': [['SAV Name', 'Produktbeskrivelse', 'FY/FQ', 'Partner', 'Antal'], ['TESTKUNDE U A/S', 'Umbrella DNS', 'FY27 Q1', 'Partner Test', 7]]})
p = imp.preview(db, u2, 'u.xlsx')
imp.confirm(db, p['token'], {p['doubts'][0]['id']: old})
check(q("SELECT customer_id,qty_raw FROM eaa_umbrella ORDER BY id") == [(old, '7'), (new_c, '5')], 'Valget "samme kunde": den gamle kundes linje opdateres – ingen dublet, den anden kunde er urørt')
print(' b) Lignende navne i samme fil lægges ikke sammen uden valg:')
fresh()
ens = wb({'Farming': [['Subscription ID', 'Kunde', 'End Date'], ['SubTEST1', 'TESTKUNDE ENS A/S', '01-06-2027']],
          'Renewal prio': [['Subscription ID', 'Kunde', 'End Date'], ['SubTEST2', 'TESTKUNDE ENS ApS', '01-07-2027']]})
p = imp.preview(db, ens, 'ens.xlsx')
d = p['doubts']
check(p['counts']['customers'] == {'new': 1, 'update': 0, 'doubt': 1} and len(d) == 1 and d[0]['candidates'][0]['id'].startswith('file:'),
      '"TESTKUNDE ENS A/S" og "TESTKUNDE ENS ApS" i samme fil giver et tvivlstilfælde (virksomhedsformen er en del af navnet)')
check('mangler' in raises(lambda: imp.confirm(db, p['token'], {})), 'Uden valg gemmes intet')
imp.confirm(db, p['token'], {d[0]['id']: 'new'})
check(q("SELECT COUNT(*) FROM eaa_customers")[0][0] == 2 and q("SELECT COUNT(DISTINCT customer_id) FROM eaa_agreements")[0][0] == 2, 'Valget "ny kunde": to kunder, hver med sin aftale')
fresh()
p = imp.preview(db, ens, 'ens.xlsx')
imp.confirm(db, p['token'], {p['doubts'][0]['id']: p['doubts'][0]['candidates'][0]['id']})
check(q("SELECT COUNT(*) FROM eaa_customers")[0][0] == 1 and q("SELECT COUNT(DISTINCT customer_id) FROM eaa_agreements")[0][0] == 1, 'Valget "samme kunde som i filen": én kunde med begge aftaler')
fresh()
same = wb({'Farming': [['Subscription ID', 'Kunde', 'End Date'], ['SubTEST1', 'TESTKUNDE ENS A/S', '01-06-2027']],
           'Renewal prio': [['Subscription ID', 'Kunde', 'End Date'], ['SubTEST2', 'TESTKUNDE ENS A/S', '01-07-2027']]})
p = imp.preview(db, same, 'same.xlsx')
check(p['counts']['customers']['new'] == 1 and not p['doubts'], 'Præcis samme navn på to faner i samme fil er én kunde (antagelse – afventer EA-teamets praksis)')
print(' c) Ikke-understøttede tabeller kommer ikke uden om advarslen:')
fresh()
unk = wb({'Nyt ark': [['Kunde', 'Ansvarlig', 'Nyt portfoliofelt'], ['TESTKUNDE X A/S', 'Anna', 'abc'], ['TESTKUNDE Y A/S', 'Bo', 'def']]})
p = imp.preview(db, unk, 'unk.xlsx')
check(p['needs_ack'] and any(x['issue'] == 'table' for x in p['columns']) and any('ikke kan importere' in w for w in p['warnings']),
      'Ukendt tabeltype med data: vises tydeligt og kræver bekræftelse')
before = counts()
check('Bekræft' in raises(lambda: imp.confirm(db, p['token'], {})) and counts() == before, 'Uden bekræftelse gemmes intet')
r = imp.confirm(db, p['token'], ACK)
check(r.get('unsupported_rows') == 2 and q("SELECT COUNT(*) FROM eaa_raw WHERE kind='ikke_importeret'")[0][0] == 2, 'Med bekræftelse: rækkerne gemmes som original til kontrol – intet tabes')
loose = wb({'Anna': [['Pipeline'], ['TESTKUNDE Z A/S', 'Expand'], ['Kunde', 'Type'], ['TESTKUNDE Q A/S', 'Convert']]})
p = imp.preview(db, loose, 'loose.xlsx')
check(p['needs_ack'] and any(x['issue'] == 'table' for x in p['columns']) and p['counts']['opps']['new'] == 1, 'Rækker uden for en genkendt tabel vises og kræver bekræftelse')
print(' d) Datarækker læses ikke som sektionstitler:')
fresh()
pip = wb({'P': [['Kunde', 'Type', 'Portfolio'], ['TESTKUNDE ALFA A/S', 'Expand', 'Pipeline Security'], ['TESTKUNDE BETA A/S', 'Expand', 'Networking']]})
p = imp.preview(db, pip, 'pip.xlsx')
check(p['counts']['opps']['new'] == 2 and not p['needs_ack'], 'Portfolio "Pipeline Security" er en værdi – begge muligheder bevares')
pip2 = wb({'P': [['Kunde', 'Type', 'Portfolio'], ['TESTKUNDE ALFA A/S', 'Expand', 'Pipeline'], [], ['Pipeline']]})
p = imp.preview(db, pip2, 'pip2.xlsx')
check(p['counts']['opps']['new'] == 1 and p['needs_ack'] and any('fra række 4' in x['header'] for x in p['columns']),
      'Værdien "Pipeline" i en tabel er en værdi; en løs "Pipeline"-række uden ny tabel bliver ikke en kunde, men vises til kontrol')
pip3 = wb({'P': [['Kunde', 'Type', 'Portfolio'], ['TESTKUNDE ALFA A/S', 'Expand', 'Security'], ['Pipeline', 'FY27'], ['Kunde', 'Type', 'Portfolio'],
                 ['TESTKUNDE BETA A/S', 'Convert', 'Networking']]})
ft, _ = imp.tables(imp.read_workbook(pip3))
check([(t['type'], t['section'], len(t['rows'])) for t in ft] == [('opp', '', 1), ('opp', 'Pipeline · FY27', 1)], '"Pipeline" + "FY27" lige før en ny overskrift er stadig en sektionstitel')

print('16) Tredje gennemgang: "samme kunde" er ikke et valg af ansvarlig:')
fresh()
ens2 = wb({'Farming': [['Kunde', 'Ansvarlig', 'Next Step'], ['TESTKUNDE ENS A/S', 'Anna', 'Ring']],
           'Renewal prio': [['Kunde', 'Ansvarlig', 'Next Step'], ['TESTKUNDE ENS ApS', 'Bo', 'Mail']]})
p = imp.preview(db, ens2, 'ens2.xlsx')
d = p['doubts'][0]; same_opt = d['candidates'][0]['id']
lc = {x['field']: x for x in p['conflicts'] if x.get('when')}
check(set(lc) == {'owner', 'next_step'} and {o['value'] for o in lc['owner']['options']} == {'Anna', 'Bo'} and lc['owner']['when'] == {'doubt': d['id'], 'choice': same_opt},
      'Forhåndsvisning: ansvarlig (Anna/Bo) og Next Step vises som konflikter, der gælder ved valget "samme kunde"')
before = counts()
check('mangler' in raises(lambda: imp.confirm(db, p['token'], {d['id']: same_opt})) and counts() == before, '"Samme kunde" uden valg af ansvarlig: intet gemmes')
pick = lambda x, v: [o['value'] for o in x['options']].index(v)
imp.confirm(db, p['token'], {d['id']: same_opt, lc['owner']['id']: pick(lc['owner'], 'Anna'), lc['next_step']['id']: pick(lc['next_step'], 'Ring')})
r = q("SELECT owner,json_extract(mapping,'$.next_step.value') FROM eaa_customers")
check(r == [('Anna', 'Ring')], f'Efter import: det valgte (Anna, Ring) står på kunden – den sidste række overskriver ikke ({r})')
fresh()
p = imp.preview(db, ens2, 'ens2.xlsx'); d = p['doubts'][0]; lc = {x['field']: x for x in p['conflicts'] if x.get('when')}
imp.confirm(db, p['token'], {d['id']: d['candidates'][0]['id'], lc['owner']['id']: pick(lc['owner'], 'Bo'), lc['next_step']['id']: pick(lc['next_step'], 'Mail')})
check(q("SELECT owner,json_extract(mapping,'$.next_step.value') FROM eaa_customers") == [('Bo', 'Mail')], 'Det modsatte valg (Bo, Mail) gemmes også korrekt')
fresh()
p = imp.preview(db, ens2, 'ens2.xlsx'); d = p['doubts'][0]
imp.confirm(db, p['token'], {d['id']: 'new'})
check(sorted(q("SELECT name,owner FROM eaa_customers")) == [('TESTKUNDE ENS A/S', 'Anna'), ('TESTKUNDE ENS ApS', 'Bo')], '"Ny kunde": ingen konfliktvalg nødvendige – hver kunde beholder sin ansvarlige')
print('    Kobling til en eksisterende kunde:')
fresh()
k1 = wb({'Farming': [['Kunde', 'Ansvarlig', 'Next Step', 'Activity Status'], ['TESTKUNDE KAPPA A/S', 'Anna', 'Ring', 'Ny']]})
k2 = wb({'Farming': [['Kunde', 'Ansvarlig', 'Next Step', 'Activity Status'], ['TESTKUNDE KAPPA A/S', 'Bo', 'Mail', 'Ny']]})
p = imp.preview(db, k1, 'k1.xlsx'); imp.confirm(db, p['token'], {})
kid = q("SELECT id FROM eaa_customers")[0][0]
p = imp.preview(db, k2, 'k2.xlsx'); d = p['doubts'][0]; lc = {x['field']: x for x in p['conflicts'] if x.get('when')}
check(set(lc) == {'owner', 'next_step'} and 'i programmet' in json.dumps(lc['owner']['options'], ensure_ascii=False),
      'Eksisterende kunde: ansvarlig og ændrede oplysninger vises som konflikter (uændrede felter giver ingen konflikt)')
imp.confirm(db, p['token'], {d['id']: kid, lc['owner']['id']: pick(lc['owner'], 'Anna'), lc['next_step']['id']: pick(lc['next_step'], 'Ring')})
check(q("SELECT owner,json_extract(mapping,'$.next_step.value') FROM eaa_customers") == [('Anna', 'Ring')], 'Valget "behold programmets værdi" bevarer ansvarlig og oplysning')
with sqlite3.connect(db) as c:
    eaa.update_customer(c, {'id': kid, 'owner': 'Carl'}, 'Carl')        # manuel rettelse
p = imp.preview(db, k2, 'k2.xlsx'); d = p['doubts'][0]; lc = {x['field']: x for x in p['conflicts'] if x.get('when')}
check('owner' not in lc and 'next_step' in lc, 'Manuelt rettet ansvarlig giver ingen konflikt – den bevares')
imp.confirm(db, p['token'], {d['id']: kid, lc['next_step']['id']: pick(lc['next_step'], 'Mail')})
check(q("SELECT owner,json_extract(mapping,'$.next_step.value') FROM eaa_customers") == [('Carl', 'Mail')], 'Efter import: manuel ansvarlig (Carl) er bevaret; den valgte oplysning gemmes')

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
