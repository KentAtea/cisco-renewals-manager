"""#244: boksen "Uden serviceansvarlig" på Min uge – uden server.
1) Tallene pr. kilde (renewal.noowner_counts / subscriptions.noowner_counts) = præcis kliklistens antal og linjer – med og uden
   udløbne (nexp=1), også poster uden udløbsdato (tælles altid med) og udløb i dag (med, når udløbne er fravalgt).
2) Alle aktuelle poster: ingen øvre datogrænse (også senere end 12 mdr. og ældre end 12 mdr.), men ikke opsagte, EA, minor eller
   linjer med en udledt ansvarlig (PMC-arket, samme Cisco-konto #228, manuel regel #229). Subscriptions én pr. aftale.
3) "Mangler ansvarlig" (fanen Skal rettes) er samme regel, kun i 12-månedersvinduet – derfor en delmængde af boksens linjer.
4) /api/home (home.overview): samme tal under Mine tal og Teamets tal; kilder uden adgang sendes ikke.
5) Layout (#186): kortet "noowner" i fuld bredde efter rækken med Kvartalets fremdrift, vist som standard, "Nyt" hos eget layout,
   intet kort uden adgang til begge moduler.
6) Intet skrives ved aflæsning. 7) Brugerfladen (index.html): kortet, teksterne og landingerne.
Kun opdigtede data (TESTKUNDE … A/S; Anna, Bo). Kør fra repo-roden: python tests/noowner_244_test.py"""
import os, sys, io, json, sqlite3, datetime, hashlib
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('tests'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import fixed_today
T = fixed_today.install('2026-11-04')
import openpyxl, xlsxwriter
import ccwr_lines, pmc, renewal, home, subscriptions, users

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/noowner_244.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
ccwr_lines.setup(db); pmc.setup(db); renewal.setup(db); home.setup(db); subscriptions.setup(db)
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
D = lambda n: (T + datetime.timedelta(days=n)).strftime('%d-%b-%Y') if n is not None else ''
N, A = 'TESTKUNDE NORD 244 A/S', 'TESTKUNDE ALFA 244 A/S'
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
# Service: n -> (kunde, udløb om dage (None = ingen slutdato), Cisco-status, i PMC-arket med ansvarlig)
SVC = {1: (N, -40, 'ACTIVE', ''),      # udløbet (PYRR) – uden ansvarlig
       2: (N, 0, 'ACTIVE', ''),        # udløber i dag – med, også når udløbne er fravalgt
       3: (N, 200, 'ACTIVE', ''),      # næste 12 mdr.
       4: (N, 500, 'ACTIVE', ''),      # senere end 12 mdr. – ingen øvre grænse
       5: (N, -500, 'ACTIVE', ''),     # ældre end 12 mdr. (udløbet)
       6: (N, None, 'ACTIVE', ''),     # ingen slutdato – tælles altid med, står for sig selv
       7: (N, 30, 'CANCELLED', ''),    # opsagt – ikke en aktuel fornyelse
       8: (A, 10, 'ACTIVE', 'Anna'),   # ansvarlig fra PMC-arket
       9: (A, 400, 'ACTIVE', '')}      # samme Cisco-konto som linje 8 -> udledt ansvarlig (#228) – tælles ikke
LIC = {21: (N, -10, 'ACTIVE', ''), 22: (N, 100, 'ACTIVE', ''), 23: (A, 50, 'ACTIVE', '')}
def row(n, c, lic=False):
    return {'Product /Offer Name': 'C9300-DNA-A-24' if lic else 'C9300-24P', 'Subscription ID/Contract Number': '9%07d' % n, 'Status': c[2],
            'End Date': D(c[1]), 'PAK/Serial Number': 'FOCN%04d' % n, 'Instance Number': str(824400 + n),
            'Service SKU': '' if lic else 'CON-SNT-C9300', 'Service Level/Offer Type': 'SSTC' if lic else 'SNT',
            'End Customer ID': '2441' if c[0] == A else '2442', 'End Customer Name': c[0], 'Item Type': 'Software' if lic else 'CHASSIS',
            'Major/Minor': 'Major', 'Quantity': '1'}
def xlsx(cases, lic=False):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, (n, c) in enumerate(cases.items()): ws.write_row(5 + i, 0, [row(n, c, lic).get(h, '') for h in HDR])
    wb.close(); return b.getvalue()
for cases, cat in ((SVC, 'service'), (LIC, 'license')):
    p = ccwr_lines.preview(db, xlsx(cases, cat == 'license'), cat + '.xlsx'); ccwr_lines.confirm(db, p['token'], cat + '.xlsx', '', cat)
pmc.save_import(db, 'pmc.xlsx', [{'row_number': n, 'customer': c[0], 'product': 'C9300-24P', 'serial': 'FOCN%04d' % n, 'instance': str(824400 + n),
                                  'service': 'SNT', 'expiry': (T + datetime.timedelta(days=c[1])).strftime('%d-%m-%Y'), 'owner': c[3],
                                  'customer_status': '', 'comment': '', 'opportunity': '100', 'selection': 'Tilvalgt', 'offer': ''}
                                 for n, c in SVC.items() if c[3]], {}, {})
# Subscriptions: én række pr. aftale (subscription-ID er nøglen). (kunde, ansvarlig, fornyelse om dage, Cisco-status)
SUBS = {'SUB244A': (N, '', -20, 'ACTIVE'),    # fornyelse passeret, stadig aktiv -> udløbet
        'SUB244B': (N, '', 30, 'ACTIVE'),
        'SUB244C': (N, '', None, 'ACTIVE'),   # ingen dato
        'SUB244D': (N, 'Anna', 30, 'ACTIVE'),  # har ansvarlig
        'SUB244E': (N, '', -100, 'EXPIRED'),  # EXPIRED efter de 30 dage – vises ikke i overblikket
        'SUB244F': (N, '', 30, 'CANCELLED'),  # opsagt – tæller ikke
        'SUB244G': (A, '', 700, 'ACTIVE')}    # senere end 12 mdr. – ingen øvre grænse
with sqlite3.connect(db) as c:
    for sid, (cust, ag, d, cs) in SUBS.items():
        iso = (T + datetime.timedelta(days=d)).isoformat() if d is not None else ''
        c.execute("INSERT INTO sub_rows(sub_id,customer,offer,agent,status,notice,renewal,end,start,currency,monthly,po,cisco_status) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)",
                  (sid, cust, 'Webex Suite', ag, '', '', iso, iso, '', 'USD', '10', '', cs))
renewal.rebuild(db, force=True)
renewal.search(db, {})

def snapshot():
    with sqlite3.connect(db) as c:
        h = hashlib.sha256()
        for t in ('pmc_rows', 'renewal_rows', 'renewal_edits', 'field_overrides', 'activity_log', 'period_history', 'sub_rows', 'sub_edits', 'owner_rules', 'user_prefs'):
            try:
                for r in c.execute(f'SELECT * FROM {t} ORDER BY 1'): h.update(repr(r).encode())
            except sqlite3.OperationalError:
                pass
        return h.hexdigest()
before = snapshot()
ALL4 = 'none,in_progress,booked,declined'
# Kliklisten præcis som brugerfladen sender den (rnGo med n222.noowner: view=noowner, Type, alle fire statusser, fravalgte vist)
def rlist(typ, nexp=False, **extra):
    a = dict({'view': 'noowner', 'type': typ, 'cat': ALL4, 'limit': '1000'}, **extra)
    if nexp: a['nexp'] = '1'
    return renewal.search(db, a)
def subs_list(nexp=False):
    a = dict(subscriptions.NOOWNER_ARGS, card='', q='', source='', scope='', show_inactive='', limit='1000')
    if nexp: a['nexp'] = '1'
    return subscriptions.search(db, a)
ids = lambda res: sorted(int(r['instance']) - 824400 for r in res['rows'])

print('1) Service og Licenser: tal = kliklisten (med og uden udløbne):')
C = renewal.noowner_counts(db, T)
check(C['service'] == {'with': 6, 'without': 4, 'expired': 2, 'nodate': 1}, f"Service: 6 linjer, heraf 2 udløbet og 1 uden udløbsdato ({C['service']})")
check(C['license'] == {'with': 2, 'without': 1, 'expired': 1, 'nodate': 0}, f"Licenser: 2 linjer, heraf 1 udløbet ({C['license']})")
r = rlist('service')
check(ids(r) == [1, 2, 3, 4, 5, 6] and r['total'] == C['service']['with'], f'Klikliste Service med udløbne = tallet ({ids(r)})')
r = rlist('service', True)
check(ids(r) == [2, 3, 4, 6] and r['total'] == C['service']['without'], f'Uden udløbne: udløb i dag eller senere + uden slutdato ({ids(r)})')
check(ids(rlist('license')) == [21, 22] and ids(rlist('license', True)) == [22], 'Klikliste Licenser med/uden udløbne = tallene')
check(2 in ids(rlist('service', True)), 'Udløb i dag tæller med, når udløbne er fravalgt')
nd = [x for x in rlist('service')['rows'] if not x['end_iso']]
check(len(nd) == 1 and nd[0]['rule'] == 'nodate', 'Linjen uden slutdato står i listen med tom dato (vises som "ukendt udløbsdato")')
f = renewal.facets(db, {'view': 'noowner', 'type': 'service', 'cat': ALL4})
check(sum(f['cat'].values()) == C['service']['with'], f"Landingens knapper (filterpanelets optælling) = tallet ({f['cat']})")
f = renewal.facets(db, {'view': 'noowner', 'type': 'service', 'cat': ALL4, 'nexp': '1'})
check(sum(f['cat'].values()) == C['service']['without'], 'Også uden udløbne')
check(rlist('service', declined='hide')['total'] == C['service']['with'], 'Ingen fravalgte i grundlaget her: "Vis fravalgte" ændrer ikke tallet')

print('2) Kun linjer uden udledt ansvarlig – ingen egen regel:')
with sqlite3.connect(db) as c:
    own = dict(c.execute("SELECT CAST(instance AS INTEGER)-824400,owner FROM renewal_rows WHERE src='cisco' AND instance IN ('824408','824409','824423')").fetchall())
    src9 = c.execute("SELECT owner_src FROM renewal_rows WHERE instance='824409'").fetchone()[0]
check(own.get(8) == 'Anna' and own.get(9) == 'Anna' and own.get(23) == 'Anna', f'Konto 2441: ansvarlig fra PMC-arket og samme Cisco-konto ({own}, {src9})')
check(not {8, 9, 23} & set(ids(rlist('service')) + ids(rlist('license'))), 'Linjer med udledt ansvarlig er ikke med')
check(7 not in ids(rlist('service')), 'Opsagt linje (CANCELLED) er ikke med')
un = renewal.search(db, {'view': 'unassigned', 'limit': '1000'})
check(set(ids(un)) == {1, 2, 3, 21, 22} and set(ids(un)) <= set(ids(rlist('service')) + ids(rlist('license'))),
      f'"Mangler ansvarlig" = samme regel i 12-månedersvinduet – en delmængde af boksens linjer ({ids(un)})')

print('3) Subscriptions: én pr. aftale, samme afgrænsning som overblikket:')
S = subscriptions.noowner_counts(db, T)
check(S == {'with': 4, 'without': 3, 'expired': 1, 'nodate': 1}, f'4 aftaler, heraf 1 udløbet og 1 uden dato ({S})')
sl = subs_list()
check(sorted(x['sub_id'] for x in sl['rows']) == ['SUB244A', 'SUB244B', 'SUB244C', 'SUB244G'] and sl['total'] == S['with'],
      f"Kliklisten = tallet; ikke med ansvarlig, EXPIRED efter 30 dage eller opsagt ({[x['sub_id'] for x in sl['rows']]})")
sl = subs_list(True)
check(sorted(x['sub_id'] for x in sl['rows']) == ['SUB244B', 'SUB244C', 'SUB244G'] and sl['total'] == S['without'], 'Uden udløbne: fornyelse i dag eller senere + uden dato')
check(sl['measure']['basis'] == S['without'], f"Landingens knapper (målingen af aftalerne) = tallet ({sl['measure']})")
check(subscriptions.search(db, {'window': 'all', 'limit': '1000'})['total'] >= S['with'], 'Overblikket uden afgrænsning har flere aftaler')

print('4) /api/home: samme tal under Mine tal og Teamets tal; kun kilder med adgang:')
H1, H2 = home.overview(db, {}), home.overview(db, {'me': 'Anna'})
check(H1['noowner'] == H2['noowner'], 'Mine tal og Teamets tal giver samme tal')
check(H1['noowner']['service'] == C['service'] and H1['noowner']['license'] == C['license'] and H1['noowner']['subs'] == S, 'Svaret har tallene for alle tre kilder')
h = home.overview(db, {}, allow={'subs'})['noowner']
check(h['service'] is None and h['license'] is None and h['subs'] == S, 'Uden Fornyelsesoverblik: kun Subscriptions')
h = home.overview(db, {}, allow={'renewal'})['noowner']
check(h['subs'] is None and h['service'] == C['service'], 'Uden Subscriptions: kun Service og Licenser')
h = home.overview(db, {}, allow=set())['noowner']
check(h['service'] is None and h['license'] is None and h['subs'] is None, 'Uden begge: ingen tal')

print('5) Layout (#186):')
H = users.LAYOUT_CARDS['home']
keys = [k for k, *_x in H]
row = [x for x in H if x[0] == 'noowner']
check(len(row) == 1 and row[0][1:] == ('Uden serviceansvarlig', 'full', ('renewal', 'subs')), f'Kortet hedder "Uden serviceansvarlig", fuld bredde, adgang via et af modulerne ({row})')
check(keys.index('noowner') == keys.index('missing') + 1 and keys.index('progress') + 1 == keys.index('missing'),
      'Standardplads: efter rækken med Kvartalets fremdrift (parret af halve kort brydes ikke)')
check('noowner' not in users.LAYOUT_HIDDEN['home'], 'Vist som standard')
c = sqlite3.connect(db)
c.execute('CREATE TABLE IF NOT EXISTS employees (id INTEGER PRIMARY KEY, display_name TEXT, initials TEXT, aliases TEXT, active INTEGER DEFAULT 1)')
c.executemany('INSERT OR IGNORE INTO employees(id,display_name,initials,aliases) VALUES(?,?,?,?)', [(1, 'Anna', 'ANDA', '[]'), (2, 'Bo', 'BO', '[]')])
users.setup(c)
old = [k for k in keys if k not in ('noowner', 'friday')]
c.execute("INSERT INTO user_prefs(employee_id,key,value) VALUES(1,'layout.home',?)", (json.dumps({'order': old, 'hidden': [], 'new_since': {}}),))
c.commit()
L = users.get_layout(c, 'Anna', 'home', today=T)
check(L['order'][-2:] == ['noowner', 'friday'] and 'noowner' in L['new'] and 'noowner' not in L['hidden'], f'Eget layout: nederst, synligt og med "Nyt" ({L["order"][-2:]}, {L["new"]})')
L = users.get_layout(c, 'Bo', 'home', today=T)
check(L['order'].index('noowner') == L['order'].index('missing') + 1 and L['new'] == [], 'Uden eget layout: standardpladsen uden "Nyt"')
c.close()
before = snapshot()   # layoutet ovenfor er testens egen opsætning

print('6) Intet skrives ved aflæsning:')
renewal.noowner_counts(db, T); subscriptions.noowner_counts(db, T); home.overview(db, {}); rlist('service', True); subs_list(True)
check(snapshot() == before, 'Status, kommentar, ansvarlig, booking, historik og regler er uændrede')

print('7) Rettelse med #229 fra kliklisten – posterne forlader tallet; Subscriptions røres ikke:')
import owner_rules
renewal.rebuild(db)
with sqlite3.connect(db) as c:
    p = owner_rules.plan(c, db, {'customer_id': '2442', 'action': 'set', 'owner': 'Bo'})
owner_rules.save(db, {'customer_id': p['accounts'][0]['id'], 'action': 'set', 'owner': 'Bo', 'key_check': p['key_check']}, 'Anna')
C2 = renewal.noowner_counts(db, T)
check(C2['service']['with'] == 0 and C2['license']['with'] == 0 and rlist('service')['total'] == 0,
      f"Manuel ansvarlig for kunden (#229) = den udledte ansvarlig: Service og Licenser er nu 0 ({C2})")
check(subscriptions.noowner_counts(db, T) == S, 'Subscriptions-tallet er uændret (#229 gælder kun Service og Licenser)')

print('8) Brugerfladen (index.html):')
html = open('index.html', encoding='utf-8').read()
check('data-hcard="noowner" id="homeNoOwnerCard"' in html and '<h3 id="homeNoH">Uden serviceansvarlig</h3>' in html, 'Kortet findes på Min uge')
check('<input type="checkbox" id="homeNoExp" checked> Medtag udløbne' in html, 'Fluebenet "Medtag udløbne" er slået til som standard')
for t in ('Vis linjer ›', 'Vis aftaler ›', ' udløbet</span>', 'uden udløbsdato', 'uden dato', 'Alle fordelt', 'Alle poster har en serviceansvarlig',
          'Gælder hele teamet – samme tal under Mine tal og Teamets tal.', 'Poster uden udløbsdato tælles altid med og står for sig selv.',
          'Viser kun poster med udløb i dag eller senere – og poster uden udløbsdato.', 'udløbne er skjult.', 'uden serviceansvarlig.',
          'Derfor kan tallet være større end Mangler ansvarlig under Skal rettes', 'ukendt udløbsdato'):
    check(t in html, f'Teksten findes: "{t}"')
check("['unassigned','Mangler ansvarlig','Kun linjer i 12-månedersvinduet. Alle linjer uden ansvarlig: se Min uge.','warn']" in html
      and "'Ingen ansvarlig fundet'" not in html, 'Ny hjælpetekst ved "Mangler ansvarlig" (erstatter "Ingen ansvarlig fundet")')
check("window.rnGo({cats:N222SETS.all,owner:'',n222:{...n2,noowner:{type:x.type,nexp:x.nexp}}})" in html, 'Service/Licenser: Teamets arbejdsliste uden ansvarlig-filter, alle fire statusser')
check("(S.n222&&S.n222.noowner?'noowner':'')" in html and "nexp:S.n222&&S.n222.noowner&&S.n222.noowner.nexp?'1':''" in html, 'Landingen sender kun visningens navn og nexp – serveren sætter afgrænsningen')
check("subEl('subAgent').value='__unassigned__'" in html and "subWindow='all'" in html, 'Subscriptions: Ansvarlig = Ikke tildelt, Alle datoer')
i = html.index('const NO244={exp:true}')
check('localStorage' not in html[i:i + 4000], 'Valget huskes kun på siden (intet i browserens lager)')

print()
print('ALT OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
