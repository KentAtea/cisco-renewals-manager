"""#200 (v1.44.1): minor-linjer uden Service SKU i Services-eksporten fra CCW-R frasorteres, og allerede gemte slettes.
Ejerens beslutning 31-10-2026: kun Services · Major/Minor = Minor · tom Service SKU (også med kontrakt/serviceniveau).
Sikkerhed: forhåndsvisning med antal og intet før Bekræft; sletning kun ved en Services-upload i samme transaktion;
sikkerhedskopi før (purge_pending); én hændelse i aktivitetsloggen med antal; linjer med brugerdata slettes aldrig.
Uden server. Kun opdigtede data (TESTKUNDE …, Anna/Bo). Kør fra repo-roden: python tests/minor_sku_200_test.py"""
import os, sys, io, json, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, activity

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/minor_sku_200.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
def d(days): return (T + datetime.timedelta(days=days)).strftime('%d-%b-%Y')
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
CUST = {'A': ('201', 'TESTKUNDE ALFA A/S'), 'B': ('202', 'TESTKUNDE BETA ApS'), 'C': ('203', 'TESTKUNDE GAMMA A/S')}

def major(i, cust='A', **kw):
    r = {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '7200%03d' % i, 'Status': 'ACTIVE', 'End Date': d(90),
         'PAK/Serial Number': 'FOCZ%04d' % i, 'Instance Number': str(200000 + i), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
         'End Customer ID': CUST[cust][0], 'End Customer Name': CUST[cust][1], 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
    r.update(kw); return r
def minor(i, parent, sku='', cust='A', item='CABLE', **kw):
    r = {'Product /Offer Name': 'CAB-%03d' % i, 'Subscription ID/Contract Number': '', 'Status': 'ACTIVE', 'End Date': d(90),
         'PAK/Serial Number': 'MINZ%04d' % i, 'Instance Number': str(210000 + i), 'Service SKU': sku, 'Service Level/Offer Type': '',
         'End Customer ID': CUST[cust][0], 'End Customer Name': CUST[cust][1], 'Item Type': item, 'Major/Minor': 'Minor',
         'Parent Instance Number': str(200000 + parent), 'Quantity': '1'}
    r.update(kw); return r
def xlsx(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for n, r in enumerate(rows): ws.write_row(5 + n, 0, [r.get(h, '') for h in HDR])
    wb.close(); return b.getvalue()
def imp(rows, name, cat='service'):
    p = ccwr_lines.preview(db, xlsx(rows), name)
    return p, ccwr_lines.confirm(db, p['token'], name, '', cat)
def q(sql, *a):
    with sqlite3.connect(db) as c: return c.execute(sql, a).fetchall()
def insts(cat='service'): return {r[0] for r in q('SELECT instance FROM ccwr_lines WHERE category=?', cat)}
def nlog(): return q("SELECT COUNT(*) FROM activity_log WHERE action='ccwr_minor_purged'")[0][0]
MI = lambda i: str(210000 + i)

print('1) Ny upload: nul-linjer indlæses ikke (Services):')
rows = [major(1), major(2, cust='C'), major(3, cust='B'),
        minor(1, 1, sku='CON-SNT-INCL'),                                   # minor MED Service SKU → indlæses
        minor(2, 1),                                                       # minor uden SKU → frasorteres
        minor(3, 1, **{'Subscription ID/Contract Number': '7200001', 'Service Level/Offer Type': 'SNT'}),   # med kontrakt + niveau → frasorteres
        minor(4, 2, sku='--'),                                             # "--" er ingen SKU → frasorteres
        minor(5, 3, cust='B', **{'Major/Minor': 'MINOR'}),                 # store bogstaver → frasorteres
        major(4, **{'Service SKU': ''}),                                   # major uden SKU → indlæses som i dag
        {**minor(6, 2), 'Subscription ID/Contract Number': '', 'Status': 'NEVER COVERED', 'Item Type': 'CHASSIS'}]   # udækket → ikke omfattet
p = ccwr_lines.preview(db, xlsx(rows), 'svc1.xlsx')
m = p['minor_no_sku']
check(m['skip']['service'] == 4 and m['skip']['auto'] == 4, f"Forhåndsvisning: 4 nul-linjer frasorteres ved Services/automatisk ({m['skip']})")
check(m['skip']['license'] == 0 and m['skip']['subscription'] == 0, 'Forhåndsvisning: Licenser/Subscriptions frasorterer intet')
check(m['applies']['service'] and not m['applies']['license'] and not m['applies']['subscription'], 'Forhåndsvisning: sletning gælder kun en Services-upload')
check(m['delete'] == 0 and m['protected_count'] == 0, 'Forhåndsvisning: ingen gemte nul-linjer endnu')
check(q('SELECT COUNT(*) FROM ccwr_lines')[0][0] == 0, 'Forhåndsvisning ændrer intet i Ciscos data')
r = ccwr_lines.confirm(db, p['token'], 'svc1.xlsx', '', 'service')
check(r['minor_no_sku']['skipped'] == 4 and r['minor_no_sku']['deleted'] == 0, f"Bekræft: 4 frasorteret, 0 slettet ({r['minor_no_sku']})")
check(r['rows'] == len(rows) - 4 and r['counts'].get('service') == 5 and r['counts'].get('uncovered') == 1, f"Bekræft: {r['rows']} linjer indlæst ({r['counts']})")
got = insts()
check(MI(1) in got and not {MI(2), MI(3), MI(4), MI(5)} & got, 'Minor med Service SKU indlæst; minor uden SKU (også med kontrakt/"--"/MINOR) ikke')
check('200004' in got, 'Major-linje uden Service SKU indlæses som før')
check(MI(6) in insts('uncovered'), 'Udækket minor-enhed (NEVER COVERED) er ikke omfattet')
check(nlog() == 1, 'Én hændelse i aktivitetsloggen')
det = json.loads(q("SELECT details FROM activity_log WHERE action='ccwr_minor_purged'")[0][0])
check(det == {'frasorteret': 4, 'slettet': 0, 'beskyttet': 0}, f'Hændelsen indeholder kun antal ({det})')
check('TESTKUNDE' not in json.dumps(q("SELECT * FROM activity_log WHERE action='ccwr_minor_purged'")), 'Ingen kundedata i hændelsen')
check(not q('SELECT 1 FROM ccwr_stage'), 'Forhåndsvisningen er ryddet')

print('2) Licenser og Subscriptions er ikke omfattet:')
lic = [major(20, **{'Item Type': 'Software', 'Service SKU': 'L-DNA-3Y', 'Product /Offer Name': 'C9300-DNA-A'}),
       minor(20, 20, item='Software', **{'Subscription ID/Contract Number': '7200020', 'Service Level/Offer Type': 'SSTC'})]
p, r = imp(lic, 'lic.xlsx', 'license')
check(p['minor_no_sku']['skip']['license'] == 0 and r['minor_no_sku']['skipped'] == 0, 'Licenser: intet frasorteres')
check(MI(20) in insts('license'), 'Licenser: minor uden Service SKU er gemt')
sub = [{'Product /Offer Name': 'E3-N-AIRDNA', 'Subscription ID/Contract Number': 'Sub200001', 'Status': 'ACTIVE', 'End Date': d(200),
        'End Customer ID': '201', 'End Customer Name': 'TESTKUNDE ALFA A/S', 'Major/Minor': 'Major', 'Quantity': '1', 'Instance Number': '230001'},
       {'Product /Offer Name': 'AIR-DNA-E', 'Subscription ID/Contract Number': 'Sub200001', 'Status': 'ACTIVE', 'End Date': d(200),
        'End Customer ID': '201', 'End Customer Name': 'TESTKUNDE ALFA A/S', 'Major/Minor': 'Minor', 'Quantity': '5', 'Instance Number': '230002'}]
p, r = imp(sub, 'sub.xlsx', 'subscription')
check(r['minor_no_sku']['skipped'] == 0 and '230002' in insts('subscription'), 'Subscriptions: minor-linjen (aftalens indhold) er gemt')
check(q("SELECT COUNT(*) FROM sub_lines WHERE sub_id='SUB200001' OR sub_id='Sub200001'")[0][0] >= 2, 'Subscriptions: linjedetaljerne findes stadig')
check(nlog() == 1, 'Ingen ny hændelse, når intet frasorteres')

print('3) Allerede gemte nul-linjer (fra før #200):')
# Simulér data fra en ældre version: indlæs minor-linjer med SKU og fjern SKU'en direkte i databasen.
old = [minor(i, 1 if i < 40 else 3, sku='CON-OLD', cust='A' if i < 40 else 'B') for i in range(30, 45)]
imp(rows[:3] + old, 'svc_old.xlsx')
with sqlite3.connect(db) as c:
    c.execute("UPDATE ccwr_lines SET service_sku='' WHERE category='service' AND instance BETWEEN ? AND ?", (MI(30), MI(44)))
    # Brugerdata på enkelte linjer (opdigtet): status, kommentar, tidligere periode, gentegningskladde, tilbud, booking, PMC-arket
    c.execute("INSERT INTO renewal_edits(ident,customer_status,comment,changed) VALUES(?,?,?,?)", ('I:' + MI(30), 'Afventer kunden', '', 'x'))
    c.execute("INSERT INTO renewal_edits(ident,customer_status,comment,changed) VALUES(?,?,?,?)", ('I:' + MI(31), '', 'Ring til kunden', 'x'))
    c.execute("INSERT INTO renewal_edits(ident,customer_status,comment,changed) VALUES(?,?,?,?)", ('I:' + MI(43), '', '', 'x'))   # tom = ingen brugerdata
    c.execute("INSERT INTO period_history(kind,key,period,status,archived) VALUES('line',?,?,?,?)", ('I:' + MI(32), '2025-01-01', 'Booket', 'x'))
    c.execute("INSERT INTO baskets(number,name,created_at) VALUES('GK-09001','Test','x')")
    c.execute("INSERT INTO basket_lines(basket_id,ident,added_at) VALUES(1,?,?)", ('I:' + MI(33), 'x'))
    c.execute("INSERT INTO quotes(name,draft,version,lines) VALUES(?,?,?,?)", ('TESTKUNDE ALFA A/S', 'KL-200', 1,
              json.dumps([{'instance': MI(34)}, {'serial': 'MINZ%04d' % 35}])))
    c.execute("INSERT INTO quote_line_sync(draft,quote_id,ident,action,new_status,at) VALUES('KL-200',1,?,'booked','Booket','x')", ('I:' + MI(36),))
    c.execute("INSERT INTO pmc_imports(filename,imported,row_count) VALUES('pmc.xlsx','x',1)")
    c.execute("INSERT INTO pmc_rows(import_id,instance,customer_status,comment) VALUES(1,?,?,'')", (MI(37), 'Booket'))
    # Review af PR #202 (P1): PMC-brugerdata uden for det seneste ark – programmets gemte rettelse (pmc_edits), forrang
    # (field_overrides) og status i et ældre ark. Nøglen er kunde|produkt|serie|instans.
    c.execute("INSERT INTO pmc_rows(import_id,instance,customer_status,comment) VALUES(1,?,'',?)", (MI(40), 'Ring til kunden'))
    c.execute("INSERT INTO pmc_imports(filename,imported,row_count) VALUES('pmc2.xlsx','x',1)")
    c.execute("INSERT INTO pmc_rows(import_id,instance,customer_status,comment) VALUES(2,?,?,'')", (MI(37), 'Booket'))
    c.execute("INSERT INTO pmc_edits(line_key,customer_status,comment,changed) VALUES(?,?,?,?)",
              ('TESTKUNDE ALFA A/S|CAB-038|MINZ0038|' + MI(38), '', 'Afventer svar', 'x'))
    c.execute("INSERT INTO field_overrides(line_key,field,value,changed) VALUES(?,?,?,?)",
              ('TESTKUNDE ALFA A/S|CAB-039|MINZ0039|', 'customer_status', 'Booket', 'x'))   # kun serienummer i nøglen
stored = {MI(i) for i in range(30, 45)}
check(stored <= insts(), '15 gemte nul-linjer findes før oprydningen')
PROT = {MI(i) for i in range(30, 41)}

print('4) Forhåndsvisning og Annullér ændrer intet:')
p = ccwr_lines.preview(db, xlsx(rows[:3] + [minor(2, 1)]), 'svc2.xlsx')
m = p['minor_no_sku']
check(m['delete'] == 4 and m['protected_count'] == 11, f"Forhåndsvisning: 4 slettes, 11 beholdes ({m['delete']}/{m['protected_count']})")
why = {x['instance']: x['reasons'] for x in m['protected']}
check(why.get(MI(30)) == ['Status/kommentar'] and why.get(MI(31)) == ['Status/kommentar'] and why.get(MI(32)) == ['Tidligere periode']
      and why.get(MI(33)) == ['Gentegningskladde'] and why.get(MI(34)) == ['Tilbud'] and why.get(MI(35)) == ['Tilbud']
      and why.get(MI(36)) == ['Booking'] and why.get(MI(37)) == ['Status/kommentar'], f'Årsagerne vises pr. beskyttet linje ({why})')
check(why.get(MI(38)) == why.get(MI(39)) == why.get(MI(40)) == ['Status/kommentar'],
      'PMC: gemt rettelse, forrang og status i et ældre ark beskytter også (ikke kun det seneste ark)')
check(MI(43) not in why, 'Tom status og kommentar er ikke brugerdata')
check(ccwr_lines.purge_pending(db, p['token'], 'service') and ccwr_lines.purge_pending(db, p['token'], ''), 'Sikkerhedskopi kræves ved Services/automatisk')
check(not ccwr_lines.purge_pending(db, p['token'], 'license') and not ccwr_lines.purge_pending(db, p['token'], 'subscription'),
      'Ingen sikkerhedskopi/sletning ved Licenser/Subscriptions')
check(stored <= insts(), 'Forhåndsvisning sletter intet')
ccwr_lines.cancel(db, p['token'])
check(stored <= insts() and nlog() == 1, 'Annullér sletter intet')

print('5) Licens-upload sletter ikke Services-nul-linjer:')
p, r = imp(lic, 'lic2.xlsx', 'license')
check(r['minor_no_sku']['deleted'] == 0 and stored <= insts(), 'Licens-upload: intet slettet i Services')

print('6) Fejl undervejs: alt eller intet:')
p = ccwr_lines.preview(db, xlsx(rows[:3] + [minor(2, 1)]), 'svc3.xlsx')
real = activity.log
def boom(*a, **k): raise RuntimeError('simuleret fejl')
activity.log = boom
try:
    ccwr_lines.confirm(db, p['token'], 'svc3.xlsx', '', 'service'); crashed = False
except RuntimeError:
    crashed = True
activity.log = real
check(crashed and stored <= insts() and nlog() == 1, 'Fejl i aktivitetsloggen: intet slettet (samme transaktion)')
check(q('SELECT COUNT(*) FROM ccwr_stage WHERE token=?', p['token'])[0][0] == 4, 'Forhåndsvisningen findes stadig og kan bekræftes igen')

print('7) Partiel Services-upload (én kunde) sletter de gemte nul-linjer, beholder brugerdata:')
before_b = q("SELECT COUNT(*) FROM ccwr_lines WHERE category='service' AND end_customer_id='202' AND in_latest=1")[0][0]
p = ccwr_lines.preview(db, xlsx([major(1), minor(2, 1)]), 'svc_alfa.xlsx')
r = ccwr_lines.confirm(db, p['token'], 'svc_alfa.xlsx', '', 'service')
mm = r['minor_no_sku']
check(r['partial'].get('service') and mm['skipped'] == 1 and mm['deleted'] == 4 and mm['protected_count'] == 11, f'Partiel: 1 frasorteret, 4 slettet, 11 beholdt ({mm["skipped"]}/{mm["deleted"]}/{mm["protected_count"]})')
got = insts()
check(PROT <= got and not (stored - PROT) & got, 'Linjer med brugerdata er beholdt; de øvrige gemte nul-linjer er slettet')
check(q("SELECT COUNT(*) FROM ccwr_lines WHERE category='service' AND end_customer_id='202' AND in_latest=1 AND major_minor='Major'")[0][0] == 1,
      'Partiel: den anden kundes hovedlinje er urørt')
check(MI(1) in got and MI(20) in insts('license') and '230002' in insts('subscription'), 'Minor med SKU, Licenser og Subscriptions er urørte')
check(nlog() == 2, 'Én hændelse for oprydningen')
det = json.loads(q("SELECT details FROM activity_log WHERE action='ccwr_minor_purged' ORDER BY id DESC LIMIT 1")[0][0])
check(det == {'frasorteret': 1, 'slettet': 4, 'beskyttet': 11}, f'Hændelsen har antallene ({det})')
p2 = ccwr_lines.preview(db, xlsx([major(1)]), 'svc_igen.xlsx')
check(p2['minor_no_sku']['delete'] == 0 and p2['minor_no_sku']['protected_count'] == 11 and not ccwr_lines.purge_pending(db, p2['token'], 'service'),
      'Næste upload: intet mere at slette (ingen ny sikkerhedskopi), de beskyttede vises stadig')
ccwr_lines.cancel(db, p2['token'])

print('8) Komplet Services-upload og en gemt nul-linje, der nu har Service SKU:')
with sqlite3.connect(db) as c:
    c.execute("UPDATE ccwr_lines SET service_sku='' WHERE instance=?", (MI(1),))
    first = c.execute('SELECT first_seen FROM ccwr_lines WHERE instance=?', (MI(1),)).fetchone()[0]
p, r = imp(rows, 'svc_full.xlsx')
check(MI(1) in insts() and q('SELECT service_sku,first_seen FROM ccwr_lines WHERE instance=?', MI(1))[0] == ('CON-SNT-INCL', first),
      'Linjen i filen med Service SKU opdateres (slettes ikke, samme første dato)')
check(r['minor_no_sku']['skipped'] == 4 and r['minor_no_sku']['deleted'] == 0, 'Komplet: 4 frasorteret, intet at slette')
check(PROT <= insts() and q("SELECT COUNT(*) FROM ccwr_lines WHERE instance=? AND in_latest=0", MI(30))[0][0] == 1,
      'Beskyttede linjer bliver stående og markeres "ikke i seneste eksport"')

print('9) Automatisk Line Category:')
auto = [major(50), minor(50, 50), minor(51, 50, item='SOFTWARE')]   # hardware-minor → Service (frasorteres); SOFTWARE-minor → Licenser
p = ccwr_lines.preview(db, xlsx(auto), 'blandet.xlsx')
check(p['minor_no_sku']['skip']['auto'] == 1 and p['minor_no_sku']['skip']['service'] == 2, f"Automatisk: 1 frasorteres; valgt Services: 2 ({p['minor_no_sku']['skip']})")
r = ccwr_lines.confirm(db, p['token'], 'blandet.xlsx', '', '')
check(r['minor_no_sku']['skipped'] == 1 and MI(51) in insts('license') and MI(50) not in insts(), 'Automatisk: kun Services-delen frasorteres')

print('10) En fil med kun nul-linjer:')
with sqlite3.connect(db) as c:   # en gemt nul-linje, der skal slettes ved denne upload
    c.execute("UPDATE ccwr_lines SET service_sku='' WHERE instance=?", (MI(1),))
last = q('SELECT MAX(id) FROM ccwr_imports')[0][0]
p = ccwr_lines.preview(db, xlsx([minor(60, 1), minor(61, 1)]), 'kun_minor.xlsx')
r = ccwr_lines.confirm(db, p['token'], 'kun_minor.xlsx', '', 'service')
check(r['ok'] and r['rows'] == 0 and r['minor_no_sku']['skipped'] == 2 and not q('SELECT 1 FROM ccwr_stage'), 'Intet indlæst, intet fejler, forhåndsvisningen ryddet')
check(r['minor_no_sku']['deleted'] == 1 and MI(1) not in insts(), 'Den gemte nul-linje er slettet')
check(r['import_id'] and q('SELECT MAX(id) FROM ccwr_imports')[0][0] == r['import_id'] > last
      and q('SELECT row_count FROM ccwr_imports WHERE id=?', r['import_id'])[0][0] == 0,
      'Importen registreres (0 linjer), så overblikkene opdager sletningen (review af PR #202, P2)')
check(q("SELECT COUNT(*) FROM ccwr_lines WHERE category='service' AND in_latest=1 AND major_minor='Major'")[0][0] > 0,
      'Ingen andre linjer markeret "ikke i seneste eksport"')

print('10b) Filnavnet gemmes ikke i hændelsen (review AFL-202-3, P2):')
FN = 'CCWR Services TESTKUNDE DELTA Holding ApS 2026.xlsx'   # opdigtet filnavn, der ligner et kundenavn
before = q("SELECT MAX(id) FROM activity_log WHERE action='ccwr_minor_purged'")[0][0]
p = ccwr_lines.preview(db, xlsx([major(70), minor(70, 70)]), FN)
r = ccwr_lines.confirm(db, p['token'], FN, '', 'service')
ev = q("SELECT * FROM activity_log WHERE action='ccwr_minor_purged' AND id>?", before)
check(r['minor_no_sku']['skipped'] == 1 and len(ev) == 1, f'Én ny hændelse ved upload med kundelignende filnavn ({len(ev)})')
cols = [x[1] for x in sqlite3.connect(db).execute('PRAGMA table_info(activity_log)')]
row = dict(zip(cols, ev[0])) if ev else {}
check(not any(isinstance(v, str) and ('DELTA' in v or 'TESTKUNDE' in v or '.xlsx' in v) for v in row.values()),
      'Filnavnet (og kundenavnet) står ikke i nogen af hændelsens felter')
check(row.get('entity_key') == ccwr_lines.MINOR_PURGE_KEY and row.get('ref') == '' and row.get('customer') == '',
      f"Fast, neutral nøgle og tom reference ({row.get('entity_key')!r}/{row.get('ref')!r})")
det = json.loads(row.get('details') or '{}')
check(set(det) == {'frasorteret', 'slettet', 'beskyttet'} and all(type(v) is int for v in det.values()) and det['frasorteret'] == 1,
      f'Hændelsen indeholder kun de aftalte antal ({det})')
check(not q("SELECT 1 FROM activity_log WHERE action='ccwr_minor_purged' AND (entity_key LIKE '%.xlsx%' OR ref LIKE '%.xlsx%')"),
      'Ingen hændelse ccwr_minor_purged har et filnavn som nøgle eller reference')

print('11) Kode og brugerflade:')
src = open('app.py', encoding='utf-8').read()
i = src.index("ccwr_lines.purge_pending(DB"); j = src.index("res=ccwr_lines.confirm(DB")
check(i < j and 'backup_database(force=True)' in src[i:j], 'Serveren tager sikkerhedskopi før en bekræftelse, der sletter')
check('ccwr_minor_purged' in activity.CATALOG, 'Hændelsen findes i hændelseskataloget')
html = open('index.html', encoding='utf-8').read()
check('id="ccwrMinor"' in html and 'minor_no_sku' in html, 'Forhåndsvisningen viser antal og beskyttede linjer')

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
