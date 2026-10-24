"""#95 fase B (v1.39.0): kundeportalens afgrænsning. Kun opdigtede data (tests/portal_fixtures.py).
Kontrollerer, at en kundebruger KUN ser Ciscos data for de aktivt tildelte kundekonti – via liste, opslag på ID, søgning,
filtre, tællere og EA – og at intet internt felt eller andre kunders data kommer med. Kør fra repo-roden:
  python tests/portal_scope_test.py"""
import os, sys, json, sqlite3, datetime
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('tests'))
import portal_fixtures as F
import portal, ccwr_lines

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
def raises(fn, exc):
    try:
        fn()
    except exc as e:
        return str(e)
    return None

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/portal_scope.db')
F.build(db)
c = sqlite3.connect(db, isolation_level=None)
a1, a2, b = F.make_users(c)
serials = lambda v: sorted(x['serial'] for x in v['devices'])
A1_SERIALS = ['FOCA0001', 'FOCA0099', 'FOCB0001', 'FOCB0002', 'FOCD0001', 'LICA0001']

print('1) Kun de tildelte kundekonti:')
v1 = portal.view(c, a1)
check(portal.allowed_accounts(c, a1) == ['1001', '1002', '1004'], f'A1 må se 1001, 1002 og 1004 ({portal.allowed_accounts(c, a1)})')
check(serials(v1) == A1_SERIALS, f'A1 ser præcis sine hovedlinjer i service og licens ({serials(v1)})')
check('FOCC0001' not in serials(v1), 'A1 ser ikke 1003 (anden konto under samme GU, ikke tildelt A1)')
check('FOCE0001' not in serials(v1), 'A1 ser ikke kunde B')
check('FOCN0001' not in serials(v1), 'Linje uden Cisco-konto, men med samme kundenavn, ses ikke (ingen navnekobling)')
check('FOCA0002' not in serials(v1), 'Minor-linje ses ikke')
check('FOCU0001' not in serials(v1), 'Udækket enhed ses ikke')
check('FOCA0099' in serials(v1), "Konto skrevet som '1001.0' i Ciscos data genkendes som 1001")
check(serials(portal.view(c, a2)) == ['FOCC0001'], 'A2 (anden administrator i samme koncern) ser kun 1003')
check(serials(portal.view(c, b)) == ['FOCE0001'], 'Kunde B ser kun sin egen konto')
check([a['account'] for a in v1['accounts']] == ['1001', '1002', '1004'] and v1['accounts'][0]['company'] == 'TESTKUNDE ALFA A/S',
      'Selskaberne, A1 har adgang til, vises med navn')

print('2) EA kun via subscription-ID på en tildelt konto, kun datasættet "real":')
check([e['sub_id'] for e in v1['ea']] == ['SUB0001'], f"A1: kun SUB0001 ({[e['sub_id'] for e in v1['ea']]})")
check(v1['ea'][0]['next_true_forward'] != '' and v1['ea'][0]['agreement'] == 'Networking EA 3.0', 'EA-kortet har aftale og True Forward')
check([e['sub_id'] for e in portal.view(c, b)['ea']] == ['SUB2001'] and portal.view(c, b)['ea'][0]['next_true_forward'] == '',
      'Kunde B: SUB2001 uden True Forward (tom, ikke opdigtet)')
check(portal.view(c, a2)['ea'] == [], 'A2: ingen EA')

print('3) Kun tilladte felter – ingen interne data:')
check(set(v1) == {'user', 'accounts', 'counts', 'devices', 'total', 'ea', 'contact', 'updated', 'today'}, f'Svarets nøgler ({sorted(v1)})')
check(all(set(d) == set(portal.DEVICE_FIELDS) for d in v1['devices']), 'Enheder: præcis de tilladte felter')
check(all(set(e) == set(portal.EA_FIELDS) for e in v1['ea']), 'EA: præcis de tilladte felter')
check(all(set(a) == set(portal.ACCOUNT_FIELDS) for a in v1['accounts']), 'Konti: præcis de tilladte felter')
check(set(v1['user']) == {'name'}, 'Brugeren: kun navn (ingen e-mail, GU eller ID)')
for who, uid in (('A1', a1), ('A2', a2), ('B', b)):
    txt = json.dumps(portal.view(c, uid), ensure_ascii=False)
    leaks = [s for s in F.SECRET_TEXTS if s in txt] + [s for s in ('example.com', 'GU100', 'GU200', 'TESTPARTNER', 'intern.xlsx') if s in txt]
    check(not leaks, f'{who}: ingen interne tekster, e-mail, GU eller forhandler i svaret ({leaks})')

print('4) Opslag på ID – uvedkommende ID svarer som ukendt ID:')
own = v1['devices'][0]['id']
check(portal.device(c, a1, own)['id'] == own, 'Egen enhed kan slås op')
other = portal.view(c, b)['devices'][0]['id']
m1, m2 = raises(lambda: portal.device(c, a1, other), portal.NotFound), raises(lambda: portal.device(c, a1, 'findes|ikke'), portal.NotFound)
check(m1 is not None and m1 == m2, f'Kunde B\'s enhed og et ukendt ID giver samme svar ("{m1}" / "{m2}")')
check(raises(lambda: portal.device(c, a1, 'service|I|CON9001|50000021'), portal.NotFound) is not None, 'Opslag på 1003-enhed (samme GU) afvises')
check(raises(lambda: portal.view(c, 99999), portal.NotFound) is not None and raises(lambda: portal.view(c, 'x;DROP'), portal.NotFound) is not None,
      'Ukendt eller manipuleret kundebruger-ID: findes ikke')

print('5) Søgning, filtre og tællere holder sig inden for afgrænsningen:')
check(portal.view(c, a1, {'q': 'FOCE'})['total'] == 0 and portal.view(c, a1, {'q': 'ECHO'})['total'] == 0, 'Søgning på kunde B: intet')
check(portal.view(c, a1, {'q': 'CHARLIE'})['total'] == 0 and portal.view(c, a1, {'q': 'NAVN'})['total'] == 0, 'Søgning på 1003 og navnelinjen: intet')
check(serials(portal.view(c, a1, {'q': 'foca'})) == ['FOCA0001', 'FOCA0099'], 'Søgning på egne serienumre virker')
check(portal.view(c, a1, {'account': '2001'})['total'] == 0 and portal.view(c, a1, {'account': '1003'})['total'] == 0,
      'Filter på en konto uden adgang: ingen rækker')
check(serials(portal.view(c, a1, {'account': '1002'})) == ['FOCB0001', 'FOCB0002'], 'Filter på egen konto')
check(serials(portal.view(c, a1, {'coverage': 'Udløbet'})) == ['FOCB0001'] and serials(portal.view(c, a1, {'coverage': 'Ukendt'})) == ['FOCB0002'],
      'Filter på dækning: Udløbet / Ukendt (uden slutdato)')
check(serials(portal.view(c, a1, {'window': '60'})) == ['FOCA0001'], 'Filter: udløber inden for 60 dage')
cnt = v1['counts']
check(cnt == {'devices': 6, 'ea': 1, 'd30': 0, 'd60': 1, 'd90': 1, 'd180': 3}, f'Tællere for A1 ({cnt})')
check(portal.view(c, a1, {'account': '2001'})['counts'] == cnt, 'Tællerne påvirkes ikke af filtre uden for afgrænsningen')
check(all(d['seen'] for d in v1['devices']), 'Hver enhed viser "sidst set i Ciscos data"')
check(v1['updated']['cisco'] and v1['updated']['ea'], 'Data opdateret pr. kilde vises')

print('6) "Vis som kunde" giver præcis kundesvaret og logges kun med ID:')
check(portal.preview_as_customer(c, 'Anna', a1) == portal.view(c, a1), 'Forhåndsvisning = kundesvar (samme funktion)')
check(portal.preview_as_customer(c, 'Anna', b, {'q': 'FOC'}) == portal.view(c, b, {'q': 'FOC'}), 'Også med søgning og for en anden kunde')
log = c.execute("SELECT action, entity_key, customer, old_value, new_value, reason, details FROM activity_log WHERE action LIKE 'portal_%'").fetchall()
check({r[0] for r in log} >= {'portal_user_created', 'portal_access_changed', 'portal_preview'}, f'Hændelser logget ({sorted({r[0] for r in log})})')
txt = json.dumps(log, ensure_ascii=False)
check(not any(s in txt for s in ('example.com', 'Kunde A1', 'Kunde B', 'TESTKUNDE')), 'Loggen indeholder ingen navne eller e-mailadresser')
check(all(r[1].isdigit() and r[2] == '' for r in log), 'Loggen nøgler kun på kundebrugerens ID')

print('7) Ændringer i adgangen:')
p = portal.preview_grants(c, a1, ['1001', '1002'])
check(p['removed'] == ['1004'] and p['added'] == [] and portal.allowed_accounts(c, a1) == ['1001', '1002', '1004'], 'Forhåndsvisning ændrer intet')
portal.save_grants(c, 'Anna', a1, ['1001', '1002'], 'Test: fjern 1004', p['key'])
check('FOCD0001' not in serials(portal.view(c, a1)), 'Fjernet adgang virker straks')
p2 = portal.preview_grants(c, a1, ['1001', '1002', '1004'])
portal.save_grants(c, 'Anna', a1, ['1001', '1002', '1004'], 'Test: giv 1004 igen', p2['key'])
check(c.execute('SELECT COUNT(*) FROM portal_grants WHERE user_id=? AND account=?', (a1, '1004')).fetchone()[0] == 2,
      'Historikken bevares (fjernet tildeling slettes ikke)')
stale = portal.preview_grants(c, a1, ['1001'])
portal.save_grants(c, 'Bo', a1, ['1001', '1002'], 'Anden medarbejder gemmer imens', portal.preview_grants(c, a1, ['1001', '1002'])['key'])
check(raises(lambda: portal.save_grants(c, 'Anna', a1, ['1001'], 'Forældet kladde', stale['key']), portal.Conflict) is not None,
      'Forældet kladde afvises (som HTTP 409)')
portal.save_grants(c, 'Anna', a1, ['1001', '1002', '1004'], 'Gendan', portal.preview_grants(c, a1, ['1001', '1002', '1004'])['key'])
bad = portal.preview_grants(c, a1, ['1001', '2001', '9999'])
check({x['account'] for x in bad['problems']} == {'2001', '9999'}, 'Konto under anden GU eller ukendt konto kan ikke tildeles')
check(raises(lambda: portal.save_grants(c, 'Anna', a1, ['1001', '2001'], 'Forsøg', bad['key']), ValueError) is not None
      and portal.allowed_accounts(c, a1) == ['1001', '1002', '1004'], 'Ugyldig kladde gemmes ikke (alt eller intet)')
check(raises(lambda: portal.save_grants(c, 'Anna', a1, ['1001'], '', portal.preview_grants(c, a1, ['1001'])['key']), ValueError) == 'Angiv en årsag',
      'Ændring kræver årsag')
gu = {x['account']: x for x in portal.gu_accounts(c, 'GU100')}
check(sorted(gu) == ['1001', '1002', '1003', '1004'] and all(x['assignable'] for x in gu.values()), 'Medarbejderen ser konti under GU100')

print('8) Tilbagekaldelse:')
portal.revoke_user(c, 'Anna', a2, 'Test: medarbejder hos kunden er stoppet')
check(portal.allowed_accounts(c, a2) == [] and portal.view(c, a2)['devices'] == [] and portal.view(c, a2)['counts']['devices'] == 0,
      'Tilbagekaldt kundebruger ser intet')
check(raises(lambda: portal.preview_grants(c, a2, ['1003']), ValueError) is not None, 'Tilbagekaldt kundebruger kan ikke få ny adgang')
check(raises(lambda: portal.revoke_user(c, 'Anna', a1, ' '), ValueError) == 'Angiv en årsag', 'Tilbagekaldelse kræver årsag')

print('9) Kun opdigtede kundebrugere i fase B:')
check(raises(lambda: portal.create_user(c, 'Anna', 'Rigtig', 'kunde@testkunde.local', 'GU100'), ValueError) is not None, 'E-mailadresse uden for de opdigtede domæner afvises')
check(raises(lambda: portal.create_user(c, 'Anna', 'Dublet', 'A1@EXAMPLE.COM', 'GU100'), ValueError) is not None, 'Samme e-mail som aktiv bruger afvises')
check(isinstance(portal.create_user(c, 'Anna', 'Kunde A2 igen', 'a2@example.com', 'GU100'), int), 'E-mail fra tilbagekaldt bruger kan genbruges')

print('10) Ny konto under GU og flyttet konto:')
F.reimport_moved(db)   # 1004 ligger nu under GU200
g = {x['account']: x['state'] for x in portal.grants(c, a1)}
check(g == {'1001': 'ok', '1002': 'ok', '1004': 'moved'}, f'Flyttet konto er markeret ({g})')
check('FOCD0001' not in serials(portal.view(c, a1)) and portal.allowed_accounts(c, a1) == ['1001', '1002'],
      'Flyttet konto giver ingen adgang (i bero) – heller ikke via opslag')
check(raises(lambda: portal.device(c, a1, 'service|I|CON9001|50000031'), portal.NotFound) is not None, 'Opslag på flyttet kontos enhed afvises')
check('FOCD0001' not in serials(portal.view(c, b)), 'Kunde B får ikke automatisk adgang til den flyttede konto')
c.execute("UPDATE ccwr_lines SET end_customer_gu='GU300' WHERE serial='FOCB0002'")   # 1002 ligger nu under to GU'er
g = {x['account']: x['state'] for x in portal.grants(c, a1)}
check(g['1002'] == 'ambiguous' and portal.allowed_accounts(c, a1) == ['1001'], 'Konto under flere GU\'er: i bero')
check(not {x['account']: x for x in portal.gu_accounts(c, 'GU100')}['1002']['assignable'], 'Konto under flere GU\'er kan ikke tildeles')
new = dict(F.service_rows()[0], **{'End Customer ID': '1005', 'PAK/Serial Number': 'FOCF0001', 'Instance Number': '50000061',
                                    'End Customer Name': 'TESTKUNDE FOXTROT A/S'})
F._import(db, F.service_rows(moved=True) + F.uncovered_rows() + [new], 'service')
check('FOCF0001' not in serials(portal.view(c, a1)) and '1005' not in portal.allowed_accounts(c, a1),
      'Ny konto under kundens GU tilføjes ikke af sig selv')

print('10b) Kontakt: kun en fælles teamadresse (ejerens beslutning 24-10-2026):')
check(portal.view(c, a1)['contact'] == {'label': '', 'email': ''}, 'Uden indstilling: tom kontakt (ingen medarbejder vises)')
check(raises(lambda: portal.set_contact(c, 'Anna', 'Team', 'ikke-en-adresse', 'Test'), ValueError) is not None, 'Ugyldig adresse afvises')
check(raises(lambda: portal.set_contact(c, 'Anna', 'Team', 'renewal@example.com', ''), ValueError) == 'Angiv en årsag', 'Ændring kræver årsag')
portal.set_contact(c, 'Anna', 'Cisco Renewal-teamet', 'renewal@example.com', 'Fælles postkasse')
vc = portal.view(c, a1)
check(vc['contact'] == {'label': 'Cisco Renewal-teamet', 'email': 'renewal@example.com'} and set(vc['contact']) == set(portal.CONTACT_FIELDS),
      'Kunden ser teamets navn og fælles adresse')
check(portal.view(c, b)['contact'] == vc['contact'], 'Samme kontakt for alle kunder')
check(not any(x in json.dumps(vc, ensure_ascii=False) for x in ('Anna', 'ANDA', 'owner')), 'Ingen medarbejdernavne eller ansvarlige i svaret')
portal.set_contact(c, 'Anna', 'Cisco Renewal-teamet', 'renewal-ny@example.com', 'Ny fælles postkasse')   # review AFL-97-1 fund 2
check(portal.view(c, a1)['contact']['email'] == 'renewal-ny@example.com', 'Ny adresse vises for kunden')
lg = c.execute("SELECT entity_key, field, old_value, new_value, reason, details FROM activity_log WHERE action='setting_changed' "
               "AND entity_key='portal_contact' ORDER BY id").fetchall()
check(len(lg) == 2 and [r[4] for r in lg] == ['Fælles postkasse', 'Ny fælles postkasse'], f'Begge ændringer logges med årsag ({lg})')
alltxt = json.dumps(c.execute('SELECT * FROM activity_log').fetchall(), ensure_ascii=False)
check('example.com' not in alltxt and 'renewal' not in alltxt.lower().replace('renewal-teamet', ''),
      'Hverken den gamle eller den nye adresse står i aktivitetsloggen (kun ID og hvad der er ændret)')
check([(r[2], r[3]) for r in lg] == [('ikke sat', 'ændret'), ('sat', 'ændret')], f'Loggen viser kun, at adressen er ændret ({[(r[2], r[3]) for r in lg]})')

print('11) Tomme og manglende data:')
nobody = portal.create_user(c, 'Anna', 'Uden adgang', 'nul@example.com', 'GU100')
v0 = portal.view(c, nobody)
check(v0['devices'] == [] and v0['ea'] == [] and v0['accounts'] == [] and v0['counts']['devices'] == 0, 'Bruger uden tildelinger: tomt svar')
db2 = os.path.abspath('tdb/portal_empty.db')
for x in (db2, db2 + '-wal', db2 + '-shm'):
    if os.path.exists(x): os.remove(x)
ccwr_lines.setup(db2)
with sqlite3.connect(db2) as c2:
    import activity
    activity.setup(c2); portal.setup(c2)
    c2.execute("INSERT INTO portal_users(name,email,gu,status,created) VALUES('T','t@example.com','GU1','active','x')")
    c2.execute("INSERT INTO portal_grants(user_id,account,gu_at_grant,granted) VALUES(1,'1','GU1','x')")
    e = portal.view(c2, 1)
check(e['devices'] == [] and e['ea'] == [] and e['updated'] == {'cisco': '', 'ea': ''}, 'Uden Cisco- og EA-data: tomt svar uden fejl')

print('11b) Dækning: en periode, der ikke er begyndt, er ikke aktuel dækning (review AFL-97-1 fund 1):')
TD = datetime.date.today()
iso = lambda n: (TD + datetime.timedelta(days=n)).isoformat()
cnt_before = portal.view(c, a1)['counts']
keep = c.execute("SELECT serial, start_date_iso FROM ccwr_lines WHERE serial IN ('FOCA0001','FOCA0099','LICA0001')").fetchall()
c.execute("UPDATE ccwr_lines SET start_date_iso=? WHERE serial='FOCA0001'", (iso(20),))    # start om 20 dage, slut om 45
c.execute("UPDATE ccwr_lines SET start_date_iso=? WHERE serial='LICA0001'", (iso(0),))     # start i dag
c.execute("UPDATE ccwr_lines SET start_date_iso='' WHERE serial='FOCA0099'")               # mangler start
vf = {d['serial']: d for d in portal.view(c, a1)['devices']}
check(vf['FOCA0001']['coverage'] == 'Ikke startet' and vf['FOCA0001']['start'] == iso(20), f"Start i fremtiden: 'Ikke startet' ({vf['FOCA0001']['coverage']})")
check(vf['LICA0001']['coverage'] == 'Dækket', f"Start i dag: Dækket ({vf['LICA0001']['coverage']})")
check(vf['FOCA0099']['coverage'] == 'Dækket' and vf['FOCA0099']['start'] == '', f"Mangler start, slut i fremtiden: Dækket ({vf['FOCA0099']['coverage']})")
check(portal.device(c, a1, vf['FOCA0001']['id'])['coverage'] == 'Ikke startet', 'Opslag på ID viser det samme')
check('FOCA0001' not in serials(portal.view(c, a1, {'coverage': 'Dækket'})), 'Filter Dækket: fremtidig periode er ikke med')
check(serials(portal.view(c, a1, {'coverage': 'Ikke startet'})) == ['FOCA0001'], 'Filter Ikke startet: kun den fremtidige periode')
check(portal.view(c, a1)['counts'] == cnt_before, 'Tællerne (følger slutdatoen) er uændrede')
for s_, v_ in keep:
    c.execute('UPDATE ccwr_lines SET start_date_iso=? WHERE serial=?', (v_, s_))

print('12) Afgrænsningen bruger indekset (ingen TRIM):')
plan = ' '.join(str(r) for r in c.execute("EXPLAIN QUERY PLAN SELECT line_key FROM ccwr_lines WHERE end_customer_id IN ('1001','1001.0') "
                                           "AND in_latest=1 AND category IN ('service','license')"))
check('ccwr_cust_idx' in plan or 'ccwr_view_idx' in plan, f'Forespørgslen bruger et indeks ({plan[:120]})')
src = open('portal.py', encoding='utf-8').read()
import ast
tree = ast.parse(src)
imported = {n.name for x in ast.walk(tree) if isinstance(x, (ast.Import, ast.ImportFrom)) for n in x.names} | \
           {x.module for x in ast.walk(tree) if isinstance(x, ast.ImportFrom) and x.module}
strings = [x.value for x in ast.walk(tree) if isinstance(x, ast.Constant) and isinstance(x.value, str) and 'SELECT' in x.value.upper()]
check(not ({'koncern', 'customers', 'customer360'} & imported), f'portal.py importerer hverken koncern eller kundekartotekets kode ({sorted(imported)})')
check(not any("TRIM(COALESCE(end_customer_id,'')) IN" in q for q in strings), 'Afgrænsningen bruger ikke TRIM på kontoen')
print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
