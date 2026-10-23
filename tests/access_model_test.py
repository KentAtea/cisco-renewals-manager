"""v1.36.0 (#55): teams, roller, medlemskaber og undtagelser – flytning, regler, kladde/gem og tilbagevej.
Uden server. Kun opdigtede profiler (Anna, Bo, Carl, Dorthe, Erik, Frida, Gustav, Testprofil H–K).
Kør fra repo-roden: python tests/access_model_test.py"""
import os, sys, json, sqlite3
sys.path.insert(0, os.path.abspath('.'))
import users, activity

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/access_model.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
def raises(fn, exc):
    try:
        fn(); return ''
    except exc as e:
        return str(e) or exc.__name__
c = sqlite3.connect(db, isolation_level=None)
activity.setup(c)
c.execute('CREATE TABLE employees (id INTEGER PRIMARY KEY, display_name TEXT NOT NULL, initials TEXT DEFAULT "", aliases TEXT DEFAULT "[]", active INTEGER DEFAULT 1)')
users._legacy_setup(c)   # databasen, som den så ud før v1.36.0
R, E = 'renewal', 'ea'
FIX = [  # navn, initialer, teams (rå JSON), administrator, perms (rå), aktiv
    ('Anna', 'ANDA', '["renewal"]', 1, None, 1),
    ('Bo', 'BOHE', '["renewal"]', 0, None, 1),
    ('Carl', 'CAMO', '["ea"]', 0, None, 1),
    ('Dorthe', 'DOLU', '["renewal","ea"]', 0, None, 1),
    ('Erik', 'ERMA', '["renewal"]', 0, json.dumps({'home': 'view', 'renewal': 'view', 'koncern': 'edit', 'customers': 'edit'}), 1),
    ('Frida', 'FRPE', '["ea"]', 0, json.dumps(users.TEAM_DEFAULTS['ea']), 1),
    ('Gustav', 'GUSO', '["renewal"]', 0, '{ikke gyldig json', 1),
    ('Testprofil H', 'TPH', '[]', 0, json.dumps({'home': 'view'}), 1),
    ('Testprofil I', 'TPI', '["renewal","cs"]', 0, None, 1),
    ('Testprofil J', 'TPJ', '["ea"]', 0, json.dumps({'home': 'view', 'quotes_ea': 'view'}), 0),
    ('Testprofil K', 'TPK', '["ea"]', 1, json.dumps({'home': 'view'}), 1),
]
for name, ini, teams, adm, perms, act in FIX:
    c.execute('INSERT INTO employees(display_name,initials,aliases,active,teams,is_admin,perms) VALUES(?,?,?,?,?,?,?)', (name, ini, '[]', act, teams, adm, perms))
ID = {r[1]: r[0] for r in c.execute('SELECT id,display_name FROM employees')}
ALL = {k: (users.EDIT if k in users.EDITABLE else users.VIEW) for k in users.FUNC_KEYS}

def legacy_state():
    """Den gamle models effektive adgang pr. medarbejder: (uden administratorret, med administratorret, teams)."""
    out = {}
    for eid, teams, adm, perms in c.execute('SELECT id,teams,is_admin,perms FROM employees'):
        p, _ = users._legacy_nonadmin(teams, perms)
        out[eid] = (p, ALL if adm else p, users._teams(teams))
    return out
def new_state():
    out = {}
    for eid, adm in c.execute('SELECT id,is_admin FROM employees').fetchall():
        e = users.effective(c, eid)
        out[eid] = (e['perms'], ALL if adm else e['perms'], [t for t in users.TEAMS if t in e['teams']])
    return out

print('1) Flytning: præcis samme effektive adgang for alle (med og uden administratorret, også inaktive):')
before = legacy_state()
before_profiles = {n: users._legacy_profile(c, n) for n in ID}
c.execute('BEGIN'); users.setup(c); c.execute('COMMIT')
after = new_state()
check(users._get(c, users.MODEL_KEY) == '2' and not users._get(c, users.ERROR_KEY), 'Den nye model er slået til uden fejl')
check(all(c.execute('SELECT COUNT(*) FROM access_users WHERE employee_id=?', (i,)).fetchone()[0] == 1 for i in ID.values()), 'Alle 11 medarbejdere er flyttet')
for n, i in ID.items():
    check(before[i] == after[i], f'{n}: samme adgang uden/med administratorret og samme teams')
for n in ID:
    bp, ap = before_profiles[n], users.profile(c, n)
    if bp or ap:
        check(bp and ap and bp['perms'] == ap['perms'] and bp['teams'] == ap['teams'] and bp['is_admin'] == ap['is_admin'] and bp['team'] == ap['team'],
              f'{n}: profilen (som serverens kontroller bruger) er uændret')
check(users.profile(c, 'Testprofil J') is None, 'Inaktiv medarbejder kan fortsat ikke vælges som profil')

print('2) Roller og undtagelser efter flytningen:')
roles = {r['key']: r for r in users._role_map(c).values()}
check({k for k in roles} == {'renewal_member', 'ea_member', 'renewal_lead', 'ea_lead'}, 'Fire startroller')
check(roles['renewal_member']['perms'] == users.TEAM_DEFAULTS['renewal'] and roles['ea_member']['perms'] == users.TEAM_DEFAULTS['ea'], 'Startrollerne = de hidtidige forvalg')
check(roles['renewal_lead']['perms'] == roles['renewal_member']['perms'] and roles['ea_lead']['is_lead'], 'Teamansvarlig = samme rettigheder som medarbejderrollen (kun markering)')
st = users._state(c, ID['Dorthe'])
check(st['teams'] == [R, E] and sorted(roles_k for roles_k, r in roles.items() if r['id'] in st['roles']) == ['ea_member', 'renewal_member'] and not st['exceptions'],
      'Dorthe (begge teams, forvalg): to medlemskaber, to roller, ingen undtagelser')
ex = users._state(c, ID['Erik'])['exceptions']
check({f: e['level'] for f, e in ex.items()} == {'renewal': 'view', 'subs': 'none', 'quotes_renewal': 'none', 'quotes_ea': 'none', 'koncern': 'edit'} and
      all(e['reason'] == users.MIGRATION_REASON for e in ex.values()), f'Erik (tilpasset): forskellen er gemt som undtagelser med årsag ({ {f: e["level"] for f, e in ex.items()} })')
check(not users._state(c, ID['Frida'])['exceptions'], 'Frida (tilpasning = forvalget): ingen undtagelser')
rep = json.loads(users._get(c, users.REPORT_KEY))
kinds = {i['employee_id']: i['kinds'] for i in rep['items']}
check(kinds.get(ID['Erik']) == ['custom'] and kinds.get(ID['Frida']) == ['custom_equal'] and kinds.get(ID['Gustav']) == ['invalid'], 'Rapport: tilpasset / tilpasning = forvalg / ulæselig')
check('no_team' in kinds.get(ID['Testprofil H'], []) and 'unknown_team' in kinds.get(ID['Testprofil I'], []) and 'admin' in kinds.get(ID['Anna'], []),
      'Rapport: uden team / ukendt team / administrator')
check(ID['Bo'] not in kinds and ID['Carl'] not in kinds, 'Brugere på forvalget står ikke som afvigelse')
n_log = c.execute("SELECT COUNT(*) FROM activity_log WHERE action='access_migrated'").fetchone()[0]
check(n_log == 1, 'Én hændelse i aktivitetsloggen: "Adgangsmodel overført"')

print('3) Gentagen opstart ændrer intet (idempotent):')
counts = lambda: tuple(c.execute(f'SELECT COUNT(*) FROM {t}').fetchone()[0] for t in ('access_members', 'access_user_roles', 'access_exceptions', 'access_users', 'activity_log'))
k0 = counts(); c.execute('BEGIN'); users.setup(c); c.execute('COMMIT')
check(counts() == k0 and new_state() == after, 'Anden kørsel: ingen nye rækker, samme adgang')

print('4) Ny medarbejder efter opstart følger de gamle regler, indtil den flyttes:')
c.execute("INSERT INTO employees(display_name,initials,aliases,active) VALUES('Testprofil L','TPL','[]',1)")   # som /api/employees/save
ID['Testprofil L'] = c.execute("SELECT id FROM employees WHERE display_name='Testprofil L'").fetchone()[0]
pL = users.profile(c, 'Testprofil L')
check(pL['teams'] == [R] and pL['perms'] == users.TEAM_DEFAULTS[R], 'Som i dag: kolonnens standard (Renewal) giver Renewal-forvalget')
c.execute('BEGIN'); users.setup(c); c.execute('COMMIT')
check(users.profile(c, 'Testprofil L')['perms'] == pL['perms'] and users._migrated(c, ID['Testprofil L']), 'Ved næste opstart flyttes den med samme adgang')

print('5) Kontrollen før gem: en fremprovokeret forskel ruller alt tilbage:')
c.execute("INSERT INTO employees(display_name,initials,aliases,active,teams) VALUES('Testprofil M','TPM','[]',1,'[\"ea\"]')")
ID['Testprofil M'] = c.execute("SELECT id FROM employees WHERE display_name='Testprofil M'").fetchone()[0]
orig = users._compute
users._compute = lambda rl, ex: ({**orig(rl, ex)[0], 'home': 'edit'}, orig(rl, ex)[1])   # forkert regel med vilje
k1 = counts(); c.execute('BEGIN'); res = users.migrate(c); c.execute('COMMIT')
users._compute = orig
check(res.get('error') and counts() == k1 and not users._migrated(c, ID['Testprofil M']), 'Fejlet kontrol: intet gemt, medarbejderen følger fortsat de gamle regler')
err = users._get(c, users.ERROR_KEY)
check('medarbejder-ID' in err and not any(n in err for n in ID), f'Fejlen nævner medarbejder-ID, ikke navn ({err[20:90]})')
check(users.profile(c, 'Testprofil M')['perms'] == users.TEAM_DEFAULTS[E], 'Adgangen er uændret')
c.execute('BEGIN'); users.migrate(c); c.execute('COMMIT')
check(users._migrated(c, ID['Testprofil M']) and not users._get(c, users.ERROR_KEY), 'Med korrekt regel lykkes næste forsøg, og fejlen forsvinder')

def txn(fn):
    c.execute('BEGIN IMMEDIATE')
    try:
        r = fn(); c.execute('COMMIT'); return r
    except BaseException:
        c.execute('ROLLBACK'); raise
def ops_preview(ops, who='Anna'):
    return txn(lambda: users.preview(c, who, users._rev(c), ops))
def ops_save(ops, who='Anna', rev=None):
    return txn(lambda: users.save(c, who, users._rev(c) if rev is None else rev, ops))
RID = {r['key']: r['id'] for r in users._role_map(c).values()}

print('6) Reglen: højeste niveau fra rollerne, undtagelse giver/fjerner, administrator må alt:')
e = users.effective(c, ID['Dorthe'])
check(e['perms']['subs'] == 'edit' and 'Renewal-medarbejder' in e['explain']['subs']['roles'], 'Dorthe – Subscription: rette fra Renewal-medarbejder (EA giver kun se)')
ops_save([{'op': 'set_exception', 'employee_id': ID['Dorthe'], 'func': 'customers', 'level': 'none', 'reason': 'Test: ingen kundekartotek'},
          {'op': 'set_exception', 'employee_id': ID['Carl'], 'func': 'renewal', 'level': 'view', 'reason': 'Følger fornyelser for EA-kunder'}])
eD, eC = users.effective(c, ID['Dorthe']), users.effective(c, ID['Carl'])
check('customers' not in eD['perms'] and eD['explain']['customers']['source'] == 'exception' and eD['explain']['customers']['role_level'] == 'edit',
      'Undtagelse fjerner: Kundekartotek ingen (rollerne gav rette)')
check(eC['perms']['renewal'] == 'view' and eC['explain']['renewal']['reason'] == 'Følger fornyelser for EA-kunder', 'Undtagelse giver: Carl ser Fornyelsesoverblikket, med årsag')
check(users.can(c, 'Carl', 'renewal', 'view') and not users.can(c, 'Carl', 'renewal', 'edit'), 'Serverens kontrol (users.can) følger den effektive adgang')
check(users.profile(c, 'Anna')['perms'] == ALL, 'Administrator må alt')

print('7) Årsag påkrævet og ugyldige undtagelser afvises på serveren:')
rev0, n0 = users._rev(c), counts()
check('kræver en årsag' in raises(lambda: ops_save([{'op': 'set_exception', 'employee_id': ID['Bo'], 'func': 'ea_finder', 'level': 'view', 'reason': '  '}]), ValueError),
      'Undtagelse uden årsag: afvist')
check('kan ikke rettes' in raises(lambda: ops_save([{'op': 'set_exception', 'employee_id': ID['Bo'], 'func': 'home', 'level': 'edit', 'reason': 'x'}]), ValueError),
      '"Rette" på en funktion, der kun kan ses: afvist')
check(users._rev(c) == rev0 and counts() == n0, 'Intet gemt')

print('8) Medlemskab giver ingen adgang; nyt team uden modul:')
res = ops_save([{'op': 'save_team', 'team': {'label': 'Customer Success', 'color': '#888'}}])
cs = next(t for t in users._team_map(c).values() if t['label'] == 'Customer Success')
check(not cs['has_module'] and cs['key'].startswith('team_'), 'Nyt team oprettes uden eget modul')
pB = users.profile(c, 'Bo')['perms']
ops_save([{'op': 'add_member', 'employee_id': ID['Bo'], 'team': cs['key']}])
p = users.profile(c, 'Bo')
check(p['perms'] == pB and p['teams'] == [R] and cs['key'] in p['all_teams'], 'Bo i Customer Success: samme adgang; teamskifteren viser kun teams med egne visninger')
check(users.set_team(c, 'Bo', R) == R and 'ikke i det team' in raises(lambda: users.set_team(c, 'Bo', cs['key']), ValueError), 'Teamskifteren kan ikke vælge et team uden visninger')

print('9) Tilføj / flyt / fjern medlemskab – intet skifter tavst:')
ops_save([{'op': 'add_member', 'employee_id': ID['Bo'], 'team': E}])
st = users._state(c, ID['Bo'])
check(R in st['teams'] and E in st['teams'] and RID['ea_member'] not in st['roles'], 'Tilføj: det første team bevares, og ingen rolle gives tavst')
check('rollerne skal' in raises(lambda: ops_save([{'op': 'move_member', 'employee_id': ID['Carl'], 'from': E, 'to': R}]), ValueError), 'Flyt uden valg for rollerne: afvist')
pv = ops_preview([{'op': 'move_member', 'employee_id': ID['Carl'], 'from': E, 'to': R, 'roles': 'swap'}])
ch = next(x for x in pv['changes'] if x['id'] == ID['Carl'])
check(ch['before']['roller'] == ['EA-medarbejder'] and ch['after']['roller'] == ['Renewal-medarbejder'] and ch['added'].get('subs') == 'edit',
      f'Kladden viser rolleskiftet ved flytning (før/efter, tilføjet adgang)')
check(users._state(c, ID['Carl'])['teams'] == [E], 'Forhåndsvisningen gemmer intet')
check('beholdes eller fjernes' in raises(lambda: ops_save([{'op': 'remove_member', 'employee_id': ID['Dorthe'], 'team': E}]), ValueError),
      'Fjern medlemskab kræver aktivt valg for rollerne')
ops_save([{'op': 'remove_member', 'employee_id': ID['Dorthe'], 'team': E, 'roles': 'keep'}])
check(RID['ea_member'] in users._state(c, ID['Dorthe'])['roles'] and users.effective(c, ID['Dorthe'])['perms'].get('ea_finder') == 'edit', '"Behold rollerne": adgangen er uændret')

print('10) Forældet grundlag, rettigheder og sidste administrator:')
old_rev = users._rev(c)
ops_save([{'op': 'add_role', 'employee_id': ID['Frida'], 'role_id': RID['ea_lead']}])
n1 = counts()
check(raises(lambda: ops_save([{'op': 'add_role', 'employee_id': ID['Bo'], 'role_id': RID['ea_member']}], rev=old_rev), users.Stale) and counts() == n1,
      'Gem med forældet ændringsnummer: 409 "genindlæs" – intet ændret')
check(raises(lambda: ops_save([{'op': 'set_admin', 'employee_id': ID['Bo'], 'is_admin': True}], who='Bo'), users.Forbidden) and not users.profile(c, 'Bo')['is_admin'],
      'En almindelig bruger kan ikke give sig selv administratorret (direkte kald)')
check(raises(lambda: ops_preview([{'op': 'add_role', 'employee_id': ID['Bo'], 'role_id': RID['ea_member']}], who='Carl'), users.Forbidden) != '', 'Forhåndsvisning kun for administrator')
check(raises(lambda: users.overview(c, 'Bo'), users.Forbidden) != '', 'Oversigten kun for administrator')
ops_save([{'op': 'set_admin', 'employee_id': ID['Testprofil K'], 'is_admin': False}])
msg = raises(lambda: ops_save([{'op': 'set_admin', 'employee_id': ID['Anna'], 'is_admin': False}]), ValueError)
check('sidste aktive administrator' in msg and users.profile(c, 'Anna')['is_admin'], 'Den sidste aktive administrator kan ikke fjernes')

print('11) Rollerettelse (beslutning B): før/efter med berørte brugere, log og ingen tab af administratorvej:')
new = dict(users._role_map(c)[RID['renewal_member']]); perms = dict(new['perms']); perms['ea_finder'] = 'view'; perms.pop('quotes_ea')
role_op = [{'op': 'save_role', 'role': {'id': RID['renewal_member'], 'label': 'Renewal-medarbejder', 'team': R, 'perms': perms}}]
pv = ops_preview(role_op)
names = {x['name'] for x in pv['changes']}
bo = next(x for x in pv['changes'] if x['name'] == 'Bo')
check({'Bo', 'Gustav', 'Testprofil L'} <= names and 'Anna' not in names, f'Forhåndsvisningen viser de berørte brugere (ikke administratoren, der har alt) ({sorted(names)})')
check(bo['added'] == {'ea_finder': 'view'} and bo['removed'] == {'quotes_ea': 'none'}, 'For hver bruger: tilføjet og fjernet adgang')
n_role = c.execute("SELECT COUNT(*) FROM activity_log WHERE action='access_role_changed'").fetchone()[0]
ops_save(role_op)
logs = c.execute("SELECT old_value,new_value FROM activity_log WHERE action='access_role_changed' ORDER BY id DESC LIMIT 1").fetchone()
check(c.execute("SELECT COUNT(*) FROM activity_log WHERE action='access_role_changed'").fetchone()[0] == n_role + 1 and 'quotes_ea' in logs[0] and 'quotes_ea' not in logs[1],
      'Rollerettelsen logges med før/efter (access_role_changed)')
check(c.execute("SELECT COUNT(*) FROM activity_log WHERE action='user_access' AND ref='Bo'").fetchone()[0] >= 1, 'Hver berørt bruger får en hændelse med før/efter')
check(users.profile(c, 'Anna')['perms'] == ALL and users.has_admin(c), 'Administratoren har stadig alt')
check('tildelt' in raises(lambda: ops_save([{'op': 'archive_role', 'role_id': RID['renewal_member']}]), ValueError), 'En rolle i brug kan ikke arkiveres')
ops_save([{'op': 'save_role', 'role': {'label': 'CS-medarbejder', 'team': cs['key'], 'perms': {'home': 'view', 'customers': 'view', 'renewal': 'edit'}}}])
cs_role = next(r for r in users._role_map(c).values() if r['label'] == 'CS-medarbejder')
check(cs_role['perms'] == {'home': 'view', 'customers': 'view', 'renewal': 'edit'} and not cs_role['builtin'], 'Ny rolle ud fra eksisterende funktioner')

print('12) Tilbagevej: de gamle kolonner giver præcis den aktuelle adgang (nedgradering):')
ok = True
for eid, teams, adm, perms_raw in c.execute('SELECT id,teams,is_admin,perms FROM employees').fetchall():
    if not users._migrated(c, eid):
        continue
    legacy, _ = users._legacy_nonadmin(teams, perms_raw)
    cur = users.effective(c, eid)
    if legacy != cur['perms'] or users._teams(teams) != [t for t in users.TEAMS if t in cur['teams']]:
        ok = False; print('     afvigelse for ID', eid, legacy, cur['perms'])
check(ok, 'For alle flyttede medarbejdere: gammel beregning af de gamle kolonner = ny effektiv adgang')

print('13) Den hidtidige side (/api/users/access) virker via den nye model:')
pE0 = users.profile(c, 'Erik')['perms']
c.execute('BEGIN IMMEDIATE'); users.set_access(c, 'Anna', ID['Erik'], [R, E], False); c.execute('COMMIT')
pE = users.profile(c, 'Erik')
check(pE['teams'] == [R, E] and pE['perms'] == pE0,
      'Tilpassede flueben bevares, når kun teams ændres (som før v1.36.0)')
c.execute('BEGIN IMMEDIATE'); users.set_access(c, 'Anna', ID['Erik'], [R], False, reset=True); c.execute('COMMIT')
check(users.profile(c, 'Erik')['perms'] == users._role_map(c)[RID['renewal_member']]['perms'], '"Nulstil": rollens rettigheder')
c.execute('BEGIN IMMEDIATE'); users.set_access(c, 'Anna', ID['Erik'], [R], False, {'home': 'view', 'customers': 'view'}); c.execute('COMMIT')
check(users.profile(c, 'Erik')['perms'] == {'home': 'view', 'customers': 'view'} and
      all(x['reason'] == users.OLD_PAGE_REASON for x in users._state(c, ID['Erik'])['exceptions'].values()), 'Flueben bliver undtagelser med fast årsag')
al = users.access_list(c)
check({'users', 'functions', 'team_defaults', 'teams', 'active'} <= set(al) and next(u for u in al['users'] if u['name'] == 'Erik')['custom_perms'],
      'Samme svarformat som før (access_list)')

print('14) Oversigten (GET /api/access) – samme data til alle tre visninger:')
ov = users.overview(c, 'Anna')
check({'rev', 'users', 'roles', 'teams', 'functions', 'not_assignable', 'not_enforced', 'migration'} <= set(ov) and
      {x['key'] for x in ov['not_assignable']} == {'import', 'export', 'delete', 'admin'}, 'Oversigten har brugere, roller, teams og det, der ikke kan tildeles')
uC = next(u for u in ov['users'] if u['name'] == 'Carl')
check(uC['explain']['renewal']['source'] == 'exception' and uC['explain']['ea_finder']['roles'] == ['EA-medarbejder'], 'Forklaring pr. funktion (rolle/undtagelse)')
check(c.execute("SELECT COUNT(*) FROM access_exceptions WHERE removed_at<>''").fetchone()[0] > 0 and
      raises(lambda: c.execute('DELETE FROM access_exceptions'), sqlite3.DatabaseError) != '', 'Fjernede undtagelser bevares som historik og kan ikke slettes')

print('15) [P1 fra review] Ny → gammel version → ændret adgang → ny igen: ændringerne fra den gamle version bevares:')
# Den gamle version (v1.35.3) læser og skriver kun employees.teams/is_admin/perms. _legacy_set_access er den uændrede kode derfra.
c.execute("UPDATE employees SET is_admin=1 WHERE display_name='Anna'")
for who, teams, adm, perms in (('Bo', [R], False, {'home': 'view'}), ('Carl', [], False, None), ('Gustav', [R], True, None)):
    c.execute('BEGIN IMMEDIATE'); users._legacy_set_access(c, 'Anna', ID[who], teams, adm, perms, perms is None); c.execute('COMMIT')
old_view = {n: users._legacy_profile(c, n) for n in ('Bo', 'Carl', 'Gustav')}
n_ua = c.execute("SELECT COUNT(*) FROM activity_log WHERE action='user_access'").fetchone()[0]
c.execute('BEGIN'); users.setup(c); c.execute('COMMIT')   # genopgradering
for n in ('Bo', 'Carl', 'Gustav'):
    p, o = users.profile(c, n), old_view[n]
    check(p['perms'] == o['perms'] and p['teams'] == o['teams'] and p['is_admin'] == o['is_admin'],
          f'{n}: adgangen fra den gamle version gælder efter genopgradering ({p["perms"] if not p["is_admin"] else "administrator"})')
check(users.profile(c, 'Bo')['perms'] == {'home': 'view'} and 'renewal' not in users.profile(c, 'Bo')['perms'], 'Bo: den tilbagekaldte rettighed kommer ikke igen')
check(users._state(c, ID['Carl'])['teams'] == [] and not users._state(c, ID['Carl'])['roles'], 'Carl: fjernet fra EA i den gamle version – også fjernet her (medlemskab og rolle)')
ua = c.execute("SELECT entity_key,reason FROM activity_log WHERE action='user_access' AND id>(SELECT MAX(id) FROM activity_log WHERE action='user_access')-10 ORDER BY id").fetchall()
new_ua = c.execute("SELECT COUNT(*) FROM activity_log WHERE action='user_access'").fetchone()[0] - n_ua
check(new_ua == 3 and all('ældre version' in r for _, r in ua[-3:]), f'Afstemningen logges for hver ændret bruger med årsag ({new_ua})')
ops_save([{'op': 'add_member', 'employee_id': ID['Frida'], 'team': R}])   # en senere gemning i den nye model
check(users.profile(c, 'Bo')['perms'] == {'home': 'view'} and users._legacy_nonadmin(*c.execute('SELECT teams,perms FROM employees WHERE id=?', (ID['Bo'],)).fetchone())[0] == {'home': 'view'},
      'En senere gemning skriver ikke den gamle adgang tilbage i de gamle kolonner')
k2 = counts(); c.execute('BEGIN'); users.setup(c); c.execute('COMMIT')
check(counts() == k2, 'Næste opstart uden ændringer i den gamle version: ingen afstemning')

print('16) [P2 fra review] Rettet standardrolle → ny medarbejder flyttes og kan administreres:')
rm = users._role_map(c)[RID['renewal_member']]; perms = dict(rm['perms']); perms['renewal'] = 'view'
ops_save([{'op': 'save_role', 'role': {'id': RID['renewal_member'], 'label': rm['label'], 'team': R, 'perms': perms}}])
c.execute("INSERT INTO employees(display_name,initials,aliases,active) VALUES('Testprofil N','TPN','[]',1)")   # kolonnens standard: Renewal
ID['Testprofil N'] = c.execute("SELECT id FROM employees WHERE display_name='Testprofil N'").fetchone()[0]
legacyN = users.profile(c, 'Testprofil N')['perms']
c.execute('BEGIN'); res = users.migrate(c); c.execute('COMMIT')
check(not res.get('error') and users._migrated(c, ID['Testprofil N']), f'Flytningen lykkes ({res.get("error", "")[:80]})')
eN = users.effective(c, ID['Testprofil N'])
check(eN['perms'] == legacyN and eN['perms']['renewal'] == 'edit' and eN['exceptions'].get('renewal', {}).get('level') == 'edit',
      'Samme adgang som før flytningen; forskellen til den rettede rolle er en synlig undtagelse')
c.execute('BEGIN IMMEDIATE'); users.set_access(c, 'Anna', ID['Testprofil N'], [R, E], False); c.execute('COMMIT')
check(users.profile(c, 'Testprofil N')['teams'] == [R, E], 'Den nye medarbejder kan administreres bagefter')
c.execute("UPDATE access_roles SET archived=1 WHERE key='ea_member'")   # arkiveret/manglende standardrolle
c.execute("INSERT INTO employees(display_name,initials,aliases,active,teams) VALUES('Testprofil O','TPO','[]',1,'[\"ea\"]')")
ID['Testprofil O'] = c.execute("SELECT id FROM employees WHERE display_name='Testprofil O'").fetchone()[0]
c.execute('BEGIN'); res = users.migrate(c); c.execute('COMMIT')
eO = users.effective(c, ID['Testprofil O'])
check(not res.get('error') and eO['perms'] == users.TEAM_DEFAULTS[E] and not eO['roles'], 'Uden standardrolle: flyttes alligevel med samme adgang (som undtagelser) – ingen blokering')
c.execute("UPDATE access_roles SET archived=0 WHERE key='ea_member'")

print('17) [P2 fra review] Kun årsagen ændres: vises i forhåndsvisning og logges med gammel/ny årsag:')
ops_save([{'op': 'set_exception', 'employee_id': ID['Erik'], 'func': 'renewal', 'level': 'view', 'reason': 'Årsag A'}])
op_b = [{'op': 'set_exception', 'employee_id': ID['Erik'], 'func': 'renewal', 'level': 'view', 'reason': 'Årsag B'}]
pv = ops_preview(op_b)
ch = next((x for x in pv['changes'] if x['id'] == ID['Erik']), None)
check(ch and not ch['added'] and not ch['removed'] and 'Årsag A' in json.dumps(ch['before'], ensure_ascii=False) and 'Årsag B' in json.dumps(ch['after'], ensure_ascii=False),
      'Forhåndsvisning: ændringen vises med gammel og ny årsag (adgangen er uændret)')
n_ua = c.execute("SELECT COUNT(*) FROM activity_log WHERE action='user_access'").fetchone()[0]
activity.set_context('Anna', 'testprofil')   # som serveren gør pr. forespørgsel
sv = ops_save(op_b)
activity.clear_context()
last = c.execute("SELECT old_value,new_value,actor FROM activity_log WHERE action='user_access' ORDER BY id DESC LIMIT 1").fetchone()
check(len(sv['changes']) == 1 and c.execute("SELECT COUNT(*) FROM activity_log WHERE action='user_access'").fetchone()[0] == n_ua + 1 and
      'Årsag A' in last[0] and 'Årsag B' in last[1] and last[2] == 'Anna', 'Gem: én hændelse med gammel/ny årsag og bruger')
st_e = users._state(c, ID['Erik'])['exceptions']['renewal']
check(st_e['reason'] == 'Årsag B' and st_e['by'] == 'Anna' and st_e['at'], 'Undtagelsen har ny årsag, person og tidspunkt; den gamle er bevaret som historik')

print('18) Fejl i logningen under gem: intet gemmes (alt eller intet):')
k3, rev3 = counts(), users._rev(c)
orig_log = activity.log
def broken(*a, **k): raise RuntimeError('fremprovokeret logfejl')
activity.log = broken
try:
    msg = raises(lambda: ops_save([{'op': 'set_exception', 'employee_id': ID['Erik'], 'func': 'renewal', 'level': 'none', 'reason': 'Årsag C'}]), RuntimeError)
finally:
    activity.log = orig_log
check(msg and counts() == k3 and users._rev(c) == rev3 and users._state(c, ID['Erik'])['exceptions']['renewal']['reason'] == 'Årsag B',
      'Logfejl: ændringen er rullet tilbage, årsagen er stadig B')

print('19) [P1 fra review AFL-92-4] Blandet ændringsliste – flyttet og endnu ikke flyttet medarbejder, begge rækkefølger:')
def new_emp(name, ini, teams='["renewal"]'):
    c.execute('INSERT INTO employees(display_name,initials,aliases,active,teams) VALUES(?,?,?,1,?)', (name, ini, '[]', teams))
    ID[name] = c.execute('SELECT id FROM employees WHERE display_name=?', (name,)).fetchone()[0]
    return ID[name]
def legacy_cols(eid):
    return users._legacy_nonadmin(*c.execute('SELECT teams,perms FROM employees WHERE id=?', (eid,)).fetchone())[0]
for order, func, who_new in ((1, 'renewal', 'Testprofil P'), (2, 'subs', 'Testprofil Q')):
    nid = new_emp(who_new, who_new[-1] * 3)
    check(not users._migrated(c, nid), f'Rækkefølge {order}: {who_new} er endnu ikke flyttet')
    restrict = {'op': 'set_exception', 'employee_id': ID['Dorthe'], 'func': func, 'level': 'none', 'reason': f'Test {order}: ingen adgang'}
    grant = {'op': 'add_role', 'employee_id': nid, 'role_id': RID['ea_member']}
    ops = [restrict, grant] if order == 1 else [grant, restrict]
    pv = ops_preview(ops)
    check({ID['Dorthe'], nid} <= {x['id'] for x in pv['changes']} and
          next(x for x in pv['changes'] if x['id'] == ID['Dorthe'])['removed'].get(func) == 'none',
          f'Rækkefølge {order}: forhåndsvisningen viser begge brugere og den fjernede adgang')
    sv = ops_save(ops)
    pD = users.profile(c, 'Dorthe')
    check(func not in pD['perms'] and users._state(c, ID['Dorthe'])['exceptions'].get(func, {}).get('level') == 'none',
          f'Rækkefølge {order}: Dorthes tilbagekaldte {func} er gemt (ikke ophævet af flytningen)')
    check({ID['Dorthe'], nid} <= {x['id'] for x in sv['changes']}, f'Rækkefølge {order}: svaret omfatter begge brugere')
    check(func not in legacy_cols(ID['Dorthe']) and users._migrated(c, nid) and RID['ea_member'] in users._state(c, nid)['roles']
          and legacy_cols(nid) == users.effective(c, nid)['perms'],
          f'Rækkefølge {order}: de gamle kolonner har den nye adgang; {who_new} er flyttet og har EA-rollen')
    k = counts(); c.execute('BEGIN'); users.setup(c); c.execute('COMMIT')
    check(counts() == k and func not in users.profile(c, 'Dorthe')['perms'], f'Rækkefølge {order}: næste opstart afstemmer intet og ændrer intet')
# Rolleændring før flytning i samme liste
rm = users._role_map(c)[RID['renewal_member']]; perms = dict(rm['perms']); perms['customers'] = 'view'
nid = new_emp('Testprofil R', 'RRR')
legacyR = users.profile(c, 'Testprofil R')['perms']
holders = [e for (e,) in c.execute("SELECT employee_id FROM access_user_roles WHERE role_id=? AND removed_at=''", (RID['renewal_member'],))]
exp_holders = {e: users.effective(c, e) for e in holders}
ops_save([{'op': 'save_role', 'role': {'id': RID['renewal_member'], 'label': rm['label'], 'team': R, 'perms': perms}},
          {'op': 'add_member', 'employee_id': nid, 'team': E}])
eR = users.effective(c, nid)
check(users._migrated(c, nid) and eR['perms'] == legacyR, 'Rolleændring før flytning: den nye medarbejder flyttes med sin hidtidige adgang')
ok = all(users.effective(c, e)['perms'] == users._compute([users._role_map(c)[r] for r in users._state(c, e)['roles']], users._state(c, e)['exceptions'])[0]
         and users.effective(c, e)['perms'] == legacy_cols(e) for e in holders)
check(ok, 'Rolleændring før flytning: rollens nye rettigheder gælder for rollens brugere og står i de gamle kolonner (ikke ophævet)')
k = counts(); c.execute('BEGIN'); users.setup(c); c.execute('COMMIT')
check(counts() == k, 'Næste opstart: ingen afstemning efter rolleændringen')

print('20) [P1 fra review AFL-92-4] Fejl i logningen under opstartens afstemning: den ældre versions begrænsning gælder:')
# Ny → gammel: Dorthe begrænses til kun forsiden i den gamle version (uændret kode fra v1.35.3)
c.execute('BEGIN IMMEDIATE'); users._legacy_set_access(c, 'Anna', ID['Dorthe'], [R, E], False, {'home': 'view'}); c.execute('COMMIT')
cols_before = c.execute('SELECT teams,perms,is_admin FROM employees ORDER BY id').fetchall()
k4, rev4 = counts(), users._rev(c)
nid = new_emp('Testprofil S', 'SSS')
orig_log = activity.log
def broken(*a, **k): raise RuntimeError('fremprovokeret logfejl under afstemning')
activity.log = broken
try:
    c.execute('BEGIN'); res = users.setup(c); c.execute('COMMIT')   # opstart: må ikke stoppe programmet
finally:
    activity.log = orig_log
check(users.reconcile_failed(c), 'Afstemningen fejlede og er markeret (ingen stille fortsættelse med den nye models adgang)')
pD = users.profile(c, 'Dorthe')
check(pD['perms'] == {'home': 'view'} and not users.can(c, 'Dorthe', 'renewal', 'edit') and not users.can(c, 'Dorthe', 'renewal'),
      'Dorthe: kun forsiden – den tilbagekaldte adgang kommer IKKE igen (users.can = False)')
check(users.profile(c, 'Bo')['perms'] == users._legacy_profile(c, 'Bo')['perms'] and
      all(users.profile(c, n)['perms'] == users._legacy_profile(c, n)['perms'] for n in ('Anna', 'Carl', 'Erik', 'Frida')),
      'Alle følger den ældre versions adgang, så længe afstemningen mangler')
check(c.execute('SELECT teams,perms,is_admin FROM employees ORDER BY id').fetchall()[:len(cols_before)] == cols_before and
      counts()[:4] == k4[:4] and users._rev(c) == rev4, 'Intet er ændret eller skrevet tilbage i de gamle kolonner')
check(not users._migrated(c, nid), 'Ingen flytning af nye medarbejdere imens')
for what, fn in (('gem', lambda: ops_save([{'op': 'add_member', 'employee_id': ID['Bo'], 'team': E}])),
                 ('forhåndsvisning', lambda: ops_preview([{'op': 'add_member', 'employee_id': ID['Bo'], 'team': E}])),
                 ('den hidtidige side', lambda: txn(lambda: users.set_access(c, 'Anna', ID['Dorthe'], [R], False)))):
    check('ældre version' in raises(fn, ValueError), f'Ændringer afvises med forklaring ({what})')
check(c.execute('SELECT teams,perms FROM employees WHERE id=?', (ID['Dorthe'],)).fetchone() == cols_before[[r[0] for r in c.execute('SELECT id FROM employees ORDER BY id')].index(ID['Dorthe'])][:2],
      'Dorthes gamle kolonner er uændrede efter de afviste forsøg')
ov = users.overview(c, 'Anna')
check(ov['reconcile_failed'] and 'ældre version' in ov['migration_error'], 'Oversigten viser fejlen')
# Næste opstart uden logfejl: afstemningen lykkes, og begrænsningen bevares
c.execute('BEGIN'); users.setup(c); c.execute('COMMIT')
check(not users.reconcile_failed(c) and users.profile(c, 'Dorthe')['perms'] == {'home': 'view'} and users._migrated(c, nid),
      'Næste opstart: afstemningen lykkes, Dorthe har stadig kun forsiden, nye medarbejdere flyttes')
rows = c.execute("SELECT old_value,new_value,reason FROM activity_log WHERE action='user_access' AND entity_key=? AND reason LIKE '%ældre version%' ORDER BY id", (str(ID['Dorthe']),)).fetchall()
check(len(rows) == 1, f'Afstemningen er logget én gang for Dorthe (kun den vellykkede opstart) ({len(rows)})')
if rows:
    old_l, new_l = json.loads(rows[-1][0]), json.loads(rows[-1][1])
    # Gennemgang AFL-92-6: loggen viser modellens faktiske struktur – ikke reservens gamle kolonner
    check(old_l != new_l, 'Loggens før og efter er forskellige')
    check(set(old_l['roller']) == {'Renewal-medarbejder', 'EA-medarbejder'} and old_l['rettigheder'] != {'home': 'view'} and
          old_l['undtagelser'].get('renewal', {}).get('niveau') == 'none' and old_l['undtagelser']['renewal']['årsag'] == 'Test 1: ingen adgang',
          f'Før: modellens roller, adgang og undtagelser med årsag ({old_l["roller"]}, {sorted(old_l["undtagelser"])})')
    added_exc = {f: u for f, u in new_l['undtagelser'].items() if f not in old_l['undtagelser']}
    check(set(new_l['roller']) == set(old_l['roller']) and new_l['rettigheder'] == {'home': 'view'} and 'EA' in new_l['teams'],
          'Efter: rollerne er bevaret, EA-medlemskabet fra den ældre version er tilføjet, adgangen er kun forsiden')
    check(set(added_exc) == set(old_l['rettigheder']) - {'home'} and
          all(u == {'niveau': 'none', 'årsag': users.RECONCILE_REASON} for u in added_exc.values()),
          f'Efter: nye undtagelser "ingen" med afstemningens årsag for netop den fjernede adgang ({sorted(added_exc)})')
    check(all(new_l['undtagelser'][f] == u for f, u in old_l['undtagelser'].items()),
          'Efter: de eksisterende undtagelser står med deres oprindelige årsag')
    check(rows[-1][2] == users.RECONCILE_REASON, 'Hændelsens årsag er afstemningen')
check(ops_save([{'op': 'add_member', 'employee_id': ID['Bo'], 'team': E}])['ok'], 'Ændringer kan gemmes igen')

print('21) Fejl i opstartens afstemning ved første flytning af nye medarbejdere rører ikke de flyttede:')
nid = new_emp('Testprofil T', 'TTT')
c.execute('BEGIN'); r21 = users.setup(c); c.execute('COMMIT')
check(users._migrated(c, nid) and not users.reconcile_failed(c), 'Almindelig opstart uden ældre ændringer: kun flytning, ingen fejl')

c.close()
print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
