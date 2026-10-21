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
def run(blob, fn, choices=None, scope='real'):
    p = imp.preview(db, blob, fn, scope)
    ch = {x['id']: 0 for x in p['conflicts']}
    ch.update({x['id']: 'new' for x in p['doubts']})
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
ch = {x['id']: 0 for x in pB['conflicts']}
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
p2, r2 = run(A, 'A.xlsx')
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
pU, rU = run(ea_demo.build_mapping(T, 'updated'), 'A_opdateret.xlsx')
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
imp.confirm(db, p['token'], {p['doubts'][0]['id']: sig})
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
ch = {x['id']: 0 for x in p['conflicts']}
before = counts()
check(raises(lambda: imp.confirm(db, p['token'], ch, fail_after=3), RuntimeError) != '' and counts() == before, 'Fejl midt i importen: hele importen rulles tilbage')
wrong18 = wb({'Attackliste DATA': [['Subscription ID', 'Kunde', 'End Date', 'Udløb minus 18 måneder'], ['Sub999001', 'TESTKUNDE ETA A/S', '15-12-2027', '15-01-2026']]})
check(any('18 måneder' in w for w in imp.preview(db, wrong18, 'e18.xlsx')['warnings']), '"Udløb minus 18 måneder" kontrolleres mod slutdatoen')

print('8) Fælles Cisco-/Renewal-data ændres aldrig:')
with sqlite3.connect(db) as c:
    c.execute("INSERT INTO sub_rows(sub_id,customer,status,notice,renewal,end,cisco_status) VALUES('Sub900003','TESTKUNDE GAMMA A/S','Booket','Renewal-note','2026-01-01','2026-01-01','ACTIVE')")
p, r = run(ea_demo.build_attack(T, 'updated'), 'B3.xlsx')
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

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
