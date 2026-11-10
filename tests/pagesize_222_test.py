"""#222 del 2: Linjer pr. side (100 · 500 · 1.000 · Alle) – serverdelen og sidens faste opbygning uden server.
Kontrollerer colfilter.page_limit (kun 100/500/1.000; ellers listens hidtidige størrelse), users.get_pagesizes/set_pagesize
(standard 100, gemt pr. profil og liste med hver sin nøgle, 100 fjerner det gemte, ukendt liste/antal afvises, uden profil
gemmes intet), at listefunktionerne respekterer limit (Subscriptions-arket og EA-listen med opdigtede rækker), og at alle
ni lister med sideskift i index.html bruger den fælles crmPager med en kendt liste – ingen faste 50/40 tilbage.
Egen database i tdb/. Kun opdigtede data (Anna, Bo, TESTKUNDE …). Kør fra repo-roden: python tests/pagesize_222_test.py"""
import sys, os, re, json, sqlite3
sys.path.insert(0, os.path.abspath('.'))
import users, colfilter, subscriptions

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

print('1) colfilter.page_limit:')
check([colfilter.page_limit({'limit': v}, 50) for v in ('100', '500', '1000', 1000)] == [100, 500, 1000, 1000], 'Kun 100, 500 og 1.000 tillades')
check([colfilter.page_limit(a, 50) for a in ({}, {'limit': ''}, {'limit': '50'}, {'limit': '2000'}, {'limit': 'all'}, {'limit': '-1'}, None)] == [50] * 7,
      'Ukendt eller manglende limit giver listens hidtidige størrelse (ingen skjult større side)')
check(colfilter.page_limit({}, 40) == 40, 'EA-listen beholder 40 uden limit (eksporten henter side efter side som før)')

print('2) Gemt pr. profil og liste:')
os.makedirs('tdb', exist_ok=True)
DB = os.path.join('tdb', 'pagesize_222.db')
for x in (DB, DB + '-wal', DB + '-shm'):
    if os.path.exists(x): os.remove(x)
c = sqlite3.connect(DB)
c.execute('CREATE TABLE employees (id INTEGER PRIMARY KEY, display_name TEXT, initials TEXT, aliases TEXT, active INTEGER DEFAULT 1)')
c.executemany('INSERT INTO employees(id,display_name,initials,aliases) VALUES(?,?,?,?)', [(1, 'Anna', 'ANDA', '[]'), (2, 'Bo', 'BO', '[]')])
users.setup(c); c.commit()
check(users.get_pagesizes(c, 'Anna') == {'profile': 'Anna', 'sizes': {}, 'default': 100}, 'Intet gemt: standard 100')
check(users.get_pagesizes(c, '') == {'profile': '', 'sizes': {}, 'default': 100}, 'Uden profil: standard 100')
r = users.set_pagesize(c, 'Anna', 'renewal', 500)
check(r['sizes'] == {'renewal': 500}, f'Anna: Fornyelsesoverblik 500 ({r["sizes"]})')
users.set_pagesize(c, 'Anna', 'ccwr_service', 'all')
users.set_pagesize(c, 'Bo', 'renewal', 1000)
check(users.get_pagesizes(c, 'Anna')['sizes'] == {'renewal': 500, 'ccwr_service': 'all'} and users.get_pagesizes(c, 'Bo')['sizes'] == {'renewal': 1000},
      'Hver liste og hver profil har sit eget valg')
keys = sorted(k for (k,) in c.execute("SELECT key FROM user_prefs WHERE employee_id=1 AND key LIKE 'pagesize.%'"))
check(keys == ['pagesize.ccwr_service', 'pagesize.renewal'], f'Én nøgle pr. liste ({keys})')
users.set_pagesize(c, 'Anna', 'renewal', 100)
check(users.get_pagesizes(c, 'Anna')['sizes'] == {'ccwr_service': 'all'} and
      not c.execute("SELECT 1 FROM user_prefs WHERE employee_id=1 AND key='pagesize.renewal'").fetchone(), 'Standardvalget 100 fjerner den gemte række')
for lst, size, err in (('ukendt', 100, ValueError), ('renewal', 50, ValueError), ('renewal', '500', ValueError), ('renewal', None, ValueError), ('renewal', 2000, ValueError)):
    try:
        users.set_pagesize(c, 'Anna', lst, size); check(False, f'{lst}/{size!r} afvises')
    except err:
        check(True, f'{lst}/{size!r} afvises')
try:
    users.set_pagesize(c, '', 'renewal', 500); check(False, 'Uden profil gemmes intet')
except users.Forbidden:
    check(True, 'Uden profil gemmes intet (Forbidden)')
c.execute("INSERT INTO user_prefs(employee_id,key,value) VALUES(1,'pagesize.pmc','\"x\"'),(1,'pagesize.foo','500')")
check(users.get_pagesizes(c, 'Anna')['sizes'] == {'ccwr_service': 'all'}, 'Ugyldige gemte værdier ignoreres')
c.commit(); c.close()

print('3) Listefunktionerne følger limit (opdigtede rækker):')
c = sqlite3.connect(DB)
cols = ['sub_id', 'customer', 'offer', 'agent', 'status', 'notice', 'renewal', 'end', 'start', 'monthly', 'currency', 'po']
c.execute('CREATE TABLE IF NOT EXISTS sub_sheet_rows (' + ','.join(x + ' TEXT' for x in cols) + ',filename TEXT,imported TEXT)')
c.executemany('INSERT INTO sub_sheet_rows VALUES(' + ','.join('?' * (len(cols) + 2)) + ')',
              [('SUBT%04d' % i, 'TESTKUNDE %03d A/S' % (i % 300), 'E3', 'Anna', '', '', '', '2027-01-01', '', '1', 'USD', '', 'ark.xlsx', '2026-11-02T10:00:00') for i in range(1234)])
c.commit(); c.close()
for lim, want in ((None, 50), ('100', 100), ('500', 500), ('1000', 1000)):
    a = {'offset': '0'} if lim is None else {'offset': '0', 'limit': lim}
    d = subscriptions.sheet(DB, a)
    check(len(d['rows']) == want and d['total'] == 1234, f'Subscriptions-arket limit={lim}: {len(d["rows"])} af {d["total"]}')
d = subscriptions.sheet(DB, {'offset': '1000', 'limit': '1000', 'sort': 'sub_id'})
check(len(d['rows']) == 234 and d['rows'][0]['sub_id'] == 'SUBT1000', 'Næste bid à 1.000 giver resten (234), uden overlap')
ids = [x['sub_id'] for off in (0, 500, 1000) for x in subscriptions.sheet(DB, {'offset': str(off), 'limit': '500', 'sort': 'sub_id'})['rows']]
check(len(ids) == 1234 and len(set(ids)) == 1234, 'Tre sider à 500 = alle 1.234 rækker, ingen dobbelte')

print('4) index.html – alle lister med sideskift bruger den fælles bjælke:')
html = open('index.html', encoding='utf-8').read()
used = re.findall(r"crmPager\(\s*'([a-z_]+)'", html) + (['ccwr_service', 'ccwr_license', 'ccwr_subscription', 'kc_service', 'kc_license', 'kc_subscription']
                                                          if "crmPager(pgList(view)" in html and "view.startsWith('kc_')?view:'ccwr_'+view" in html else [])
check(sorted(used) == sorted(users.PAGE_LISTS), f'Hver liste i users.PAGE_LISTS har en bjælke ({sorted(used)})')
sites = [l for l in html.splitlines() if 'crmPager(' in l and "closest('.pmc-pager')" in l]
check(len(sites) == 9, f'Ni steder i koden (ti lister; Cisco-visningerne deler ét; #295 Kundekartotekets liste er nr. 9) sætter bjælken på det eksisterende sideskift ({len(sites)})')
left = re.findall(r'offset\s*[+-]\s*(?:50|40)\b|Offset\s*[+-]\s*50\b', html)
check(not left, f'Ingen faste sidestørrelser 50/40 tilbage i listerne ({left[:5]})')
check('">Linjer pr. side</span><select data-pagesize=' in html and 'aria-labelledby="\'+lid+\'"' in html and "(v==='all'?'Alle':N(v))" in html, 'Rigtig <select> med label "Linjer pr. side" og valget Alle')
m = re.search(r"const SIZES=\[([^\]]*)\],CHUNK=(\d+),DEF=(\d+)", html)
check(m and m.group(1) == "100,500,1000,'all'" and m.group(2) == '1000' and m.group(3) == '100', 'Valg 100 · 500 · 1.000 · Alle, standard 100, bidder à 1.000')
check("'/api/me/pagesize'&&m==='POST'" in html, 'Under "Se som …" gemmes valget ikke på den viste profil (ingen infoboks)')

print()
print('ALT OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
