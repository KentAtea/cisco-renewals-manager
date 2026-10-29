"""#165: kolonnevalg pr. medarbejderprofil på de fem kildevisninger (PMC-ark, Cisco Service, Cisco Licenser, Cisco
Subscriptions og Subscriptions-ark) – users.get_cols/set_cols med de nye visninger, hver sin nøgle, kun kendte kolonner,
Gendan standard kun for den aktuelle visning. Kontrollerer også, at kolonnenøglerne i index.html (tabellernes kolonner og
kolonnefiltrenes navne) er de samme som serverens lister, så et gemt valg altid rammer den rigtige kolonne.
Uden server, egen database i tdb/. Kun opdigtede data (Anna, Bo). Kør fra repo-roden: python tests/cols_165_test.py"""
import sys, os, re, json, sqlite3
sys.path.insert(0, os.path.abspath('.'))
import users, pmc, ccwr_lines, subscriptions, renewal

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

os.makedirs('tdb', exist_ok=True)
DB = os.path.join('tdb', 'cols_165.db')
for x in (DB, DB + '-wal', DB + '-shm'):
    if os.path.exists(x): os.remove(x)
c = sqlite3.connect(DB)
c.execute('CREATE TABLE employees (id INTEGER PRIMARY KEY, display_name TEXT, initials TEXT, aliases TEXT, active INTEGER DEFAULT 1)')
c.executemany('INSERT INTO employees(id,display_name,initials,aliases) VALUES(?,?,?,?)', [(1, 'Anna', 'ANDA', '[]'), (2, 'Bo', 'BO', '[]')])
users.setup(c)
c.commit()
VIEWS = {'pmc': pmc.VIEW_COLS, 'ccwr_service': ccwr_lines.VIEW_COLS['service'], 'ccwr_license': ccwr_lines.VIEW_COLS['license'],
         'ccwr_subscription': ccwr_lines.VIEW_COLS['subscription'], 'subsheet': subscriptions.SHEET_COLS}

print('1) Fem nye visninger med hver sin nøgle:')
check(all(v in users.VIEW_PREFS for v in VIEWS), f'Alle fem visninger kendes ({sorted(VIEWS)})')
keys = [users.VIEW_PREFS[v] for v in list(VIEWS) + ['renewal', 'subs']]
check(len(set(keys)) == len(keys), f'Hver visning har sin egen nøgle ({keys})')
for v, allowed in VIEWS.items():
    check(users.get_cols(c, 'Anna', v) == {'profile': 'Anna', 'saved': False, 'cols': None}, f'{v}: intet gemt = standarden')

print('2) Gem pr. profil og visning:')
pick = {v: [allowed[2], allowed[0]] for v, allowed in VIEWS.items()}
for v, allowed in VIEWS.items():
    r = users.set_cols(c, 'Anna', v, pick[v] + ['ukendt', pick[v][0], 7], allowed)
    check(r['saved'] and r['cols'] == pick[v], f'{v}: Annas valg gemmes; ukendte nøgler og dubletter fjernes ({r["cols"]})')
check(all(users.get_cols(c, 'Anna', v)['cols'] == pick[v] for v in VIEWS), 'Hver visning beholder sit eget valg')
check(all(users.get_cols(c, 'Bo', v)['saved'] is False for v in VIEWS), 'Bo overtager ikke Annas valg')
users.set_cols(c, 'Bo', 'pmc', ['kam'], pmc.VIEW_COLS)
check(users.get_cols(c, 'Bo', 'pmc')['cols'] == ['kam'] and users.get_cols(c, 'Anna', 'pmc')['cols'] == pick['pmc'], 'To profiler har hver sit valg')
r = users.set_cols(c, 'Anna', 'ccwr_service', ['po', 'kam'], ccwr_lines.VIEW_COLS['service'])
check(r['cols'] == ['po'], f'En kolonne fra en anden visning (KAM) kan ikke gemmes på Cisco Service ({r["cols"]})')
r = users.set_cols(c, 'Anna', 'ccwr_subscription', [], ccwr_lines.VIEW_COLS['subscription'])
check(r['saved'] and r['cols'] == [], 'Et tomt valg (alt fravalgt) gemmes og er ikke det samme som standarden')

print('3) Gendan standard kun for den aktuelle visning:')
r = users.set_cols(c, 'Anna', 'pmc', None, pmc.VIEW_COLS, reset=True)
check(r == {'profile': 'Anna', 'saved': False, 'cols': None}, 'PMC-ark: Gendan standard fjerner det gemte valg')
check(users.get_cols(c, 'Anna', 'subsheet')['cols'] == pick['subsheet'] and users.get_cols(c, 'Anna', 'ccwr_license')['cols'] == pick['ccwr_license'],
      'De andre visninger er urørte')
check(users.get_cols(c, 'Bo', 'pmc')['cols'] == ['kam'], 'Bos PMC-valg er urørt')
users.set_cols(c, 'Anna', 'renewal', ['kam'], renewal.VIEW_COLS)
users.set_cols(c, 'Anna', 'subsheet', None, subscriptions.SHEET_COLS, reset=True)
check(users.get_cols(c, 'Anna', 'renewal')['cols'] == ['kam'], 'Fornyelsesoverblikkets valg (#158) påvirkes ikke')
try:
    users.set_cols(c, '', 'pmc', ['kam'], pmc.VIEW_COLS); check(False, 'Uden profil kan intet gemmes')
except users.Forbidden:
    check(True, 'Uden profil kan intet gemmes (Forbidden)')
for bad in ('pmcx', 'cols.pmc', 'ccwr_uncovered'):
    try:
        users.get_cols(c, 'Anna', bad); check(False, f'Ukendt visning afvises ({bad})')
    except ValueError:
        check(True, f'Ukendt visning afvises ({bad})')
c.commit()

print('4) Kolonnenøglerne i index.html = serverens lister:')
H = open('index.html', encoding='utf-8').read()
th = lambda tid: re.findall(r'<th[^>]*>', re.search(r'<table[^>]*id="' + tid + r'"[^>]*><thead><tr>(.*?)</tr></thead>', H).group(1))
m = re.search(r"window\.pmcCF=makeColFilter\(\{prefix:'pmc',table:[^,]+,cols:\[([^\]]*)\]", H)
js = [x.strip().strip("'") for x in m.group(1).split(',')]
check(['sel' if x == 'null' else x for x in js] == list(pmc.VIEW_COLS), f'PMC-ark: kolonnefiltrenes nøgler = pmc.VIEW_COLS ({len(js)})')
check(len(th('pmcTable')) == len(pmc.VIEW_COLS), f'PMC-ark: tabellen har {len(th("pmcTable"))} kolonner (Vælg + 17 datakolonner)')
# #174: de tre Cisco-sider bygger kolonnerne af CFG (visningens danske kolonner) + CC_FIELDS (alle CCW-R-felter, CC_KEY = FIELD_KEY)
base = {k: tuple(re.findall(r"\['(\w+)','[^']+',", re.search(k + r":\{title:.*?cols:\[(.*?)\]\]\}", H, re.S).group(1))) for k in ('subscription', 'license', 'service')}
check(all(base[k] == ccwr_lines.VIEW_BASE[k] for k in base), f'Cisco-siderne: de danske kolonner = ccwr_lines.VIEW_BASE ({ {k: len(v) for k, v in base.items()} })')
pairs = re.findall(r"\['(\w+)','([^']+)','\w+'\]", re.search(r'const CC_FIELDS=\[(.*?)\];', H, re.S).group(1))
fields = [f for f, _ in pairs]
check(len(fields) == len(set(fields)) and dict(pairs) == ccwr_lines.FIELDS, f'Cisco-siderne: CC_FIELDS = ccwr_lines.FIELDS med Ciscos overskrifter ({len(fields)})')
ck = dict(re.findall(r"(\w+):'(\w+)'", re.search(r'const CC_KEY=\{(.*?)\};', H).group(1)))
check(ck == ccwr_lines.FIELD_KEY, 'Cisco-siderne: CC_KEY = ccwr_lines.FIELD_KEY')
check(all(set(base[k]) | {ck.get(f, f) for f in fields} == set(ccwr_lines.VIEW_COLS[k]) for k in base), 'Cisco-siderne: alle kolonnenøgler = ccwr_lines.VIEW_COLS')
ss = re.findall(r'data-sort="(\w+)"', re.search(r'<table class="pmc-table" id="ssTable"><thead><tr>(.*?)</tr>', H).group(1))
check(tuple(ss) == subscriptions.SHEET_COLS, f'Subscriptions-ark: data-sort = subscriptions.SHEET_COLS ({len(ss)})')
for v in VIEWS:
    check(f"profileCols('{v}'" in H or (v.startswith('ccwr_') and "profileCols('ccwr_'+cat" in H), f'{v}: brugerfladen bruger den fælles profilgemte kolonnevælger')
check("localStorage.setItem('crm.cols.pmc'" not in H and 'crm.cols.subsheet' not in H.replace("'crm.cols.'+view", ''),
      'Intet browservalg for de fem visninger')

c.close()
print()
if fails: print(f'{len(fails)} FEJL'); sys.exit(1)
print('Alle kontroller bestået.')
