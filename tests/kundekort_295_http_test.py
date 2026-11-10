"""#295 (v1.58.0, PR A1): kundekortets ruter på serveren – rettigheder, "Se som …", aktivitetslog og Kundematch afløst.

Krav 9 og 25: Se kortet = Se på Kundekartotek; ændre = Koncernstruktur (se og rette) – kontrolleret af serveren ved hver
handling og spærret under "Se som …". Kundematchs afgørelsesruter er afløst (410) – intet gemmes (krav 6, 21).
Kræver kørende program med tom database (python tools/run_tests.py starter det). Kun opdigtede debitorer og brugere.
Kør fra repo-roden: python tests/kundekort_295_http_test.py"""
import os, sys, sqlite3, datetime
sys.path.insert(0, os.path.abspath('tests'))
import crm_login as L

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

DB = os.path.abspath('renewals.db')
now = datetime.datetime.now().isoformat(timespec='seconds')

print('0) Opdigtede brugere og debitorer')
L.admin_sid()
st, emps = L.call('GET', '/api/employees')
EMP = {e['display_name']: e['id'] for e in emps['employees']}
for nm, perms in (('Bo', {'home': 'view', 'customers': 'view'}), ('Carl', {'home': 'view', 'customers': 'view', 'koncern': 'edit'}),
                  ('Dorthe', {'home': 'view', 'renewal': 'view'})):
    st, r = L.call('POST', '/api/users/access', {'id': EMP[nm], 'teams': ['renewal'], 'is_admin': False, 'perms': perms})
    check(st == 200, f'{nm}: {perms} ({st})')
with sqlite3.connect(DB, timeout=30) as c:
    for no, name, rel in (('10001', 'TESTKUNDE ALFA HOLDING A/S', ''), ('10002', 'TESTKUNDE ALFA DANMARK A/S', '10001'),
                          ('10003', 'TESTKUNDE ALFA SVERIGE AB', '10001')):
        c.execute("INSERT INTO kk_debitors(debitor_no,name,koncern_rel,nav,first_seen,updated) VALUES(?,?,?,1,?,?)", (no, name, rel, now, now))
    c.execute("INSERT INTO kk_meta(k,v) VALUES('rev','100') ON CONFLICT(k) DO UPDATE SET v='100'")

print('1) Se: Kundekartotek – Se')
for path in ('/api/kundekort', '/api/kundekort/uden', '/api/kundekort/struktur', '/api/kundekort/subs'):
    st, r = L.call('GET', path, profile='Bo')
    check(st == 200 and r.get('can_edit') is False, f'Bo (kun Se) kan læse {path}, uden rettighed til at ændre ({st})')
    st, r = L.call('GET', path, profile='Dorthe')
    check(st == 403, f'Dorthe (uden Se på Kundekartotek) afvises på {path} ({st})')
st, r = L.call('GET', '/api/kundekort', profile='Carl')
check(st == 200 and r['can_edit'] is True and r['total'] == 3, f'Carl (Koncernstruktur – rette) ser 3 kort og må ændre (fik {st}, {r.get("total")})')
card = {x['key']: x for x in r['cards']}
check(len(card['10001']['suggestions']) == 2, 'Forslagene fra Navisions koncernrelation står på koncernens kort')

print('2) Ændre: Koncernstruktur – rette, kontrolleret af serveren')
st, r = L.call('POST', '/api/kundekort/preview', {'action': 'under', 'debitor': '10002', 'target': '10001'}, profile='Bo')
check(st == 403, f'Bo: forhåndsvisning af en ændring afvises ({st})')
st, r = L.call('POST', '/api/kundekort/act', {'action': 'under', 'debitor': '10002', 'target': '10001'}, profile='Bo')
check(st == 403, f'Bo: handlingen afvises ({st})')
st, pv = L.call('POST', '/api/kundekort/preview', {'action': 'under', 'debitor': '10002', 'target': '10001'}, profile='Carl')
check(st == 200 and pv['events'][0]['debitor'] == '10002' and 'owner_change' in pv, f'Carl: forhåndsvisning med "n linjer får en anden ansvarlig" ({st})')
st, r = L.call('POST', '/api/kundekort/act', {'action': 'under', 'debitor': '10002', 'target': '10001', 'check': pv['check']}, profile='Carl')
check(st == 200 and r.get('ok') and r.get('op'), f'Carl: Læg under gemmes ({st})')
st, r2 = L.call('POST', '/api/kundekort/act', {'action': 'under', 'debitor': '10003', 'target': '10001', 'check': pv['check']}, profile='Carl')
check(st == 409 and r2.get('stale'), f'Forældet forhåndsvisning (strukturen er ændret imens): 409 og intet gemmes ({st})')
st, r3 = L.call('POST', '/api/kundekort/act', {'action': 'under', 'debitor': '99999', 'target': '10001'}, profile='Carl')
check(st == 400, f'Ukendt debitor afvises med en forklaring ({st})')
with sqlite3.connect(DB, timeout=30) as c:
    ev = c.execute("SELECT action,entity_type,entity_key,actor FROM activity_log WHERE action LIKE 'kk_%'").fetchall()
check(ev == [('kk_under', 'debitor', '10002', 'Carl')], f'Én hændelse i aktivitetsloggen med debitoren og personen fra login-sessionen (fik {ev})')
st, r = L.call('POST', '/api/kundekort/act', {'action': 'undo', 'op': r['op']}, profile='Carl')
check(st == 200, f'Fortryd ({st})')
# Review AFL-298-2: A under B -> løsn A -> B under A -> fortryd løsningen af A = 409, intet gemmes
L.call('POST', '/api/kundekort/act', {'action': 'under', 'debitor': '10002', 'target': '10003'}, profile='Carl')
st, rr = L.call('POST', '/api/kundekort/act', {'action': 'release', 'debitor': '10002'}, profile='Carl')
L.call('POST', '/api/kundekort/act', {'action': 'under', 'debitor': '10003', 'target': '10002'}, profile='Carl')
with sqlite3.connect(DB, timeout=30) as c:
    n_links = c.execute('SELECT COUNT(*),COUNT(removed) FROM kk_links').fetchone()
st, r = L.call('POST', '/api/kundekort/act', {'action': 'undo', 'op': rr['op']}, profile='Carl')
with sqlite3.connect(DB, timeout=30) as c:
    n_after = c.execute('SELECT COUNT(*),COUNT(removed) FROM kk_links').fetchone()
check(st == 409 and r.get('stale') and n_after == n_links, f'Fortryd, der ville lægge to debitorer under hinanden: 409 og intet gemmes ({st}, {n_links} -> {n_after})')
L.call('POST', '/api/kundekort/act', {'action': 'release', 'debitor': '10003'}, profile='Carl')

print('3) "Se som …": ændringer er spærret')
st, r = L.call('POST', '/api/auth/view-as', {'employee_id': EMP['Carl']})
check(st == 200, 'Administratoren ser programmet som Carl')
st, r = L.call('GET', '/api/kundekort')
check(st == 200 and r.get('can_edit') is False, '"Se som …": kortet kan ses, men ikke ændres')
st, r = L.call('POST', '/api/kundekort/act', {'action': 'under', 'debitor': '10003', 'target': '10001'})
check(st == 403 and r.get('read_only'), f'"Se som …": serveren afviser handlingen ({st})')
L.call('POST', '/api/auth/view-as/stop')

print('4) Kundematch er afløst (krav 6, 21)')
for path in ('/api/kundematch/decide', '/api/kundematch/card'):
    st, r = L.call('POST', path, {'key': 'D:10001', 'action': 'link'}, profile='Carl')
    check(st == 410 and r.get('gone'), f'{path}: 410 – intet gemmes ({st})')
with sqlite3.connect(DB, timeout=30) as c:
    n = c.execute('SELECT COUNT(*) FROM cust_match_decisions').fetchone()[0]
check(n == 0, 'Ingen nye Kundematch-afgørelser')

print()
print('ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
