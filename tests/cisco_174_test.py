"""#174 (Del 1 af #173): rene Cisco-visninger og kolonnevalg med alle CCW-R-kolonner – serverdelen.
- Cisco Service, Licenser og Subscriptions viser alle importerede CCW-R-linjer, også linjer, der er fravalgt i PMC-arket
  (Servicetilstand E = Fravalgt). Ingen PMC-/Navision-kolonner, -filtre eller -tal (R1–R4); R5–R11 er uændrede.
- Alle CCW-R-kolonner kan vælges, filtreres og sorteres; overskrifter, der kun findes i originalrækken (raw), kan vises.
- Kolonnevalget kan gemme alle kolonner pr. profil og visning; gemte nøgler som 'pmc'/'nav' giver ingen fejl.
- Find enhed viser stadig fravalget som oplysning (nav = Fravalgt) uden "skjult som standard".
Uden server, egen database i tdb/. Kun opdigtede data (testdata/synth_*, Anna/Bo). Kør fra repo-roden:
python tests/cisco_174_test.py"""
import sys, os, io, json, sqlite3
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import ccwr_lines, pmc, users, finder, navstate

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

os.makedirs('tdb', exist_ok=True)
DB = os.path.abspath(os.path.join('tdb', 'cisco_174.db'))
for x in (DB, DB + '-wal', DB + '-shm', DB + '-journal'):
    if os.path.exists(x): os.remove(x)
ccwr_lines.setup(DB); pmc.setup(DB)
import openpyxl, xlsxwriter
# Service: egen opdigtet fil med Ciscos 105 overskrifter, hvor også kolonner uden eget felt er udfyldt (én kun på én linje)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def line(i):
    d = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': str(90_000_000 + i // 10), 'Status': 'ACTIVE',
         'End Date': '15-Jun-2027', 'Ship Date': '0%d-Mar-2021' % (1 + i % 9), 'PAK/Serial Number': 'FOCX%06d' % i, 'Instance Number': str(700_000 + i),
         'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': str(100 + i % 7), 'End Customer Name': 'TESTKUNDE %d A/S' % (i % 7),
         'Item Type': ('CHASSIS', 'CARD', 'CABLE')[i % 3], 'Major/Minor': ('Major', 'Minor')[i % 2], 'Quantity': '1', 'Site URL': 'https://example.com/%d' % i,
         'Renewed To Instance': '999%03d' % i if i < 5 else ''}
    if i == 77: d['Replacement Serial Number'] = 'FOCXREPL77'
    return d
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', '29-Oct-2026']); ws.write_row(4, 0, HDR)
for n in range(120): ws.write_row(5 + n, 0, [line(n).get(h, '') for h in HDR])
wb.close()
files = [('synth_service_174.xlsx', b.getvalue(), 'service')] + [(n, open(os.path.join('testdata', n), 'rb').read(), cat) for n, cat in
         (('synth_ccwr_licenses.xlsx', 'license'), ('synth_ccwr_subscriptions.xlsx', 'subscription'))]
for name, blob, cat in files:
    p = ccwr_lines.preview(DB, blob, name)
    ccwr_lines.confirm(DB, p['token'], name, '', cat)
with sqlite3.connect(DB) as c:
    n_cisco = {cat: c.execute('SELECT COUNT(*) FROM ccwr_lines WHERE category=? AND in_latest=1', (cat,)).fetchone()[0] for cat in ('service', 'license', 'subscription')}
    # PMC-ark med Servicetilstand = Fravalgt for de første 5 service- og 3 licenslinjer (match på instans/serie)
    cols = {x[1] for x in c.execute('PRAGMA table_info(pmc_rows)')}
    iid = c.execute("INSERT INTO pmc_imports(filename,imported,row_count,mapping) VALUES('pmc.xlsx','2026-10-29',8,'{}')").lastrowid
    picks = [('service', r) for r in c.execute("SELECT instance,serial FROM ccwr_lines WHERE category='service' ORDER BY line_key LIMIT 5")] + \
            [('license', r) for r in c.execute("SELECT instance,serial FROM ccwr_lines WHERE category='license' AND instance<>'' ORDER BY line_key LIMIT 3")]
    for _, (inst, ser) in picks:
        v = {k: x for k, x in {'import_id': iid, 'instance': inst, 'serial': ser, 'selection': 'Fravalgt', 'customer': 'TESTKUNDE ALFA A/S'}.items() if k in cols}
        c.execute(f'INSERT INTO pmc_rows({",".join(v)}) VALUES({",".join("?" for _ in v)})', list(v.values()))
    nav = navstate.load(c)
    optout = {cat: sum(1 for k, (i, s) in picks if k == cat and navstate.lookup(nav[0], nav[1], i, s) == navstate.FRAVALGT) for cat in ('service', 'license')}
check(all(n_cisco.values()) and optout == {'service': 5, 'license': 3}, f'Opdigtede data: Cisco-linjer {n_cisco}, fravalgt i PMC {optout}')
ccwr_lines._STATS.clear()

print('1) Visningerne viser alle Ciscos linjer – også PMC-fravalgte (R1–R4 er væk):')
for cat in ('service', 'license', 'subscription'):
    d = ccwr_lines.search(DB, {'category': cat})
    check(d['total'] == n_cisco[cat] and d['stats']['lines'] == n_cisco[cat], f'{cat}: antal = Ciscos linjer i seneste eksport ({d["total"]})')
    check('optout' not in d['stats'] and 'pmc_loaded' not in d and all('nav' not in r and 'in_pmc' not in r for r in d['rows']),
          f'{cat}: ingen PMC-/Navision-tal eller -felter i svaret')
    for old in ('only', 'show', ''):
        check(ccwr_lines.search(DB, {'category': cat, 'optout': old})['total'] == n_cisco[cat], f'{cat}: det gamle fravalgsfilter (optout={old!r}) har ingen virkning')
with sqlite3.connect(DB) as c:
    i0, s0 = picks[0][1]
d = ccwr_lines.search(DB, {'category': 'service', 'q': s0 or i0})
check(d['total'] >= 1 and any((r['serial'] == s0) or (r['instance'] == i0) for r in d['rows']), 'En PMC-fravalgt enhed findes i Cisco Service')
for k in ('pmc', 'nav'):
    check(k not in ccwr_lines.CF_EXPR and all(k not in v for v in ccwr_lines.VIEW_COLS.values()), f'Kolonne og kolonnefilter "{k}" findes ikke')
    try:
        ccwr_lines.column_values(DB, {'category': 'service', 'col': k}); check(False, f'Filterværdier for "{k}" afvises')
    except ValueError:
        check(True, f'Filterværdier for "{k}" afvises')
cf = json.dumps({'pmc': {'in': ['Ikke i PMC']}, 'nav': {'in': ['Fravalgt']}})
check(ccwr_lines.search(DB, {'category': 'service', 'cf': cf})['total'] == n_cisco['service'], 'Et gammelt PMC-/Navision-kolonnefilter i adressen ignoreres')

print('2) R5–R11 er uændrede:')
st = ccwr_lines.search(DB, {'category': 'service'})['stats']
check(set(st) == {'lines', 'not_in_latest', 'expiring_90', 'ldos_passed', 'customers', 'scoped'}, f'Kortene: Linjer, Kunder, Udløber inden 90 dage, LDoS passeret, Ikke i seneste eksport ({sorted(st)})')
check(ccwr_lines.search(DB, {'category': 'service', 'stale': 'all'})['total'] >= n_cisco['service'], 'R5: "Alle linjer" virker')
check(ccwr_lines.search(DB, {'category': 'service', 'expiry': 'expired'})['total'] <= n_cisco['service'], 'R7: udløbsfilter virker')
if s0 and len(s0) > 5:
    dash = s0[:3] + '-' + s0[3:]
    check(ccwr_lines.search(DB, {'category': 'service', 'q': dash})['total'] >= 1, f'R9: søgning ignorerer bindestreg ({dash})')

print('3) Alle CCW-R-kolonner kan vælges, filtreres og sorteres:')
for cat in ('service', 'license', 'subscription'):
    keys = ccwr_lines.VIEW_COLS[cat]
    mapped = {ccwr_lines.FIELD_KEY.get(f, f) for f in ccwr_lines.FIELDS}
    check(mapped <= set(keys) and len(keys) == len(set(keys)), f'{cat}: alle {len(ccwr_lines.FIELDS)} CCW-R-felter kan vælges ({len(keys)} nøgler)')
    check(all(k in ccwr_lines.CF_EXPR or k in ccwr_lines.VIEW_ONLY for k in keys), f'{cat}: alle faste kolonner har et kolonnefilter (undtagen kolonner, der kun kan vises – #347 Listepris (GPL))')
d = ccwr_lines.search(DB, {'category': 'service', 'stale': 'all'})
ship = next((r['ship_date_iso'] if 'ship_date_iso' in r else None for r in d['rows'] if r.get('ship_date')), None)
vals = ccwr_lines.column_values(DB, {'category': 'service', 'col': 'item_type'})
check(vals['values'], f'Filterværdier for en ny kolonne (Item Type): {[v["v"] for v in vals["values"]][:3]}')
v0 = vals['values'][0]
d = ccwr_lines.search(DB, {'category': 'service', 'cf': json.dumps({'item_type': {'in': [v0['v']]}})})
check(d['total'] == v0['n'] and all((r['item_type'] or '').strip() == v0['v'] for r in d['rows']), f'Kolonnefilter på Item Type giver {v0["n"]} linjer')
a = [r['major_minor'] for r in ccwr_lines.search(DB, {'category': 'service', 'sort': 'major_minor', 'dir': 'asc'})['rows']]
z = [r['major_minor'] for r in ccwr_lines.search(DB, {'category': 'service', 'sort': 'major_minor', 'dir': 'desc'})['rows']]
check(a and a[0] <= a[-1] and z[0] >= z[-1], 'Sortering på en ny kolonne (Major/Minor)')
dv = ccwr_lines.column_values(DB, {'category': 'service', 'col': 'ship_date'})
check(all(not v['v'] or len(v['v']) == 10 and v['v'][4] == '-' for v in dv['values']), 'Datokolonner filtreres på den læsbare dato (ISO)')

print('4) Kolonner, der kun findes i originalrækken (raw):')
raw = ccwr_lines.raw_headings(DB, 'service')
check({'Renewed To Instance', 'Site URL', 'Replacement Serial Number'} <= set(raw) and not set(raw) & set(ccwr_lines.FIELDS.values()),
      f'De ekstra Cisco-overskrifter findes ({len(raw)}), og ingen af de 50 faste står der igen')
check(raw == sorted(raw, key=str.casefold), 'Sorteret A–Å')
d = ccwr_lines.search(DB, {'category': 'service'})
check(d['raw_cols'] == raw and all(isinstance(r['x'], dict) and not set(r['x']) & set(ccwr_lines.FIELDS.values()) for r in d['rows']),
      'Svaret har overskrifterne og hver linjes ekstra værdier (kun de kolonner, der ikke har eget felt)')
check('raw' not in d['rows'][0], 'Hele originalrækken sendes ikke')
check(any(r['x'].get('Site URL', '').startswith('https://example.com/') for r in d['rows']), 'Værdien fra en ekstra kolonne følger med linjen')
check(ccwr_lines.raw_headings(DB, 'license') == [], 'Licenser: ingen ekstra kolonner, når de er tomme i hele filen')
vc = ccwr_lines.view_cols(DB, 'service')
check(vc[:len(ccwr_lines.VIEW_COLS['service'])] == ccwr_lines.VIEW_COLS['service'] and all(ccwr_lines.RAW_PREFIX + h in vc for h in raw),
      f'Tilladte nøgler = faste + raw:<overskrift> ({len(vc)})')

print('5) Kolonnevalg pr. profil og visning med alle kolonner:')
c = sqlite3.connect(DB)
c.execute('CREATE TABLE IF NOT EXISTS employees (id INTEGER PRIMARY KEY, display_name TEXT, initials TEXT, aliases TEXT, active INTEGER DEFAULT 1)')
c.executemany('INSERT INTO employees(id,display_name,initials,aliases) VALUES(?,?,?,?)', [(1, 'Anna', 'ANDA', '[]'), (2, 'Bo', 'BO', '[]')])
users.setup(c); c.commit()
r = users.set_cols(c, 'Anna', 'ccwr_service', list(vc), vc)
check(r['saved'] and r['cols'] == list(vc), f'Alle {len(vc)} kolonner kan gemmes')
many = tuple(vc) + tuple(ccwr_lines.RAW_PREFIX + 'Opdigtet %02d' % i for i in range(60))   # en eksport med mange ekstra kolonner
r = users.set_cols(c, 'Bo', 'ccwr_service', list(many), many)
check(r['saved'] and len(r['cols']) == len(many) > 60, f'Grænsen på 60 er hævet for de lange lister ({len(many)} kolonner gemt)')
users.set_cols(c, 'Bo', 'ccwr_service', None, many, reset=True)
try:
    users.set_cols(c, 'Anna', 'ccwr_service', list(vc) + ['x%d' % i for i in range(len(vc))], vc); check(False, 'En liste længere end visningens kolonner afvises')
except ValueError:
    check(True, 'En liste længere end visningens kolonner afvises')
try:
    users.set_cols(c, 'Anna', 'pmc', ['x'] * 61, pmc.VIEW_COLS); check(False, 'Andre visninger har stadig grænsen på 60')
except ValueError:
    check(True, 'Andre visninger har stadig grænsen på 60')
r = users.set_cols(c, 'Anna', 'ccwr_license', ['pmc', 'nav', 'po', 'ship_date', 'raw:Site URL'], ccwr_lines.view_cols(DB, 'license'))
check(r['cols'] == ['po', 'ship_date'], f'pmc/nav og en overskrift, licenserne ikke har, gemmes ikke ({r["cols"]})')
r = users.set_cols(c, 'Bo', 'ccwr_service', ['raw:Site URL', 'raw:Findes ikke', 'nav'], vc)
check(r['cols'] == ['raw:Site URL'], f'En ekstra Cisco-kolonne kan gemmes; ukendte gemmes ikke ({r["cols"]})')
users.set_cols(c, 'Bo', 'ccwr_service', None, vc, reset=True)
check(users.get_cols(c, 'Anna', 'ccwr_service')['cols'] == list(vc) and users.get_cols(c, 'Bo', 'ccwr_license')['saved'] is False, 'Hver profil og visning har sit eget valg')
# Et valg gemt med #165 (før #174) med pmc/nav: læses uden fejl, og intet andet i profilen ændres
c.execute("INSERT INTO user_prefs(employee_id,key,value) VALUES(2,'cols.ccwr_service',?) ON CONFLICT(employee_id,key) DO UPDATE SET value=excluded.value",
          (json.dumps(['product', 'pmc', 'nav', 'po']),))
c.execute("INSERT INTO user_prefs(employee_id,key,value) VALUES(2,'cols.pmc','[\"kam\"]') ON CONFLICT(employee_id,key) DO NOTHING")
before = c.execute('SELECT key,value FROM user_prefs WHERE employee_id=2 ORDER BY key').fetchall()
g = users.get_cols(c, 'Bo', 'ccwr_service')
check(g['saved'] and g['cols'] == ['product', 'pmc', 'nav', 'po'], 'Et gammelt valg med pmc/nav læses uden fejl (brugerfladen ignorerer ukendte nøgler)')
check(c.execute('SELECT key,value FROM user_prefs WHERE employee_id=2 ORDER BY key').fetchall() == before, 'Aflæsningen ændrer intet i profilen')
r = users.set_cols(c, 'Anna', 'ccwr_service', None, vc, reset=True)
check(r['saved'] is False and users.get_cols(c, 'Anna', 'ccwr_license')['saved'], 'Gendan standard fjerner kun denne visnings valg')
c.close()

print('6) Find enhed – fravalg kun som oplysning:')
f = finder.find(DB, s0 or i0)
hit = [x for x in f['ccwr'] if x['serial'] == s0 or x['instance'] == i0]
check(hit and hit[0]['nav'] == navstate.FRAVALGT, 'Enheden findes, og fravalget i PMC er stadig med i svaret (vises som "Fravalgt via PMC")')
check(not any('skjult som standard' in w and 'Navision' in w for x in f['ccwr'] for w in x['why']), 'Den gamle tekst "skjult som standard" er fjernet')
H = open('index.html', encoding='utf-8').read()
check('Fravalgt via PMC' in H and 'find-tag pmc-out' in H and '.find-tag.pmc-out{background:var(--status-lost-bg);color:var(--status-lost-fg)}' in H,
      'Mærket "Fravalgt via PMC" er rødt (statusfarven for fravalg)')
check('Skjul fravalgte i Navision' not in H and 'Kun fravalgte i Navision' not in H and "'Fravalgt i Navision'+(" not in H,
      'Vælgeren "Skjul fravalgte i Navision" og kortet "Fravalgt i Navision (skjult)" er fjernet')

print()
if fails: print(f'{len(fails)} FEJL'); sys.exit(1)
print('Alle kontroller bestået.')
