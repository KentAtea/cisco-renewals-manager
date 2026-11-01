"""v1.20.2: regler for minor-linjer (beslutning A og B + EA Finder). Kun opdigtede data.
Kør fra repo-roden: python tests/minor_rules_test.py"""
import os, sys, io, sqlite3, datetime
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import ccwr_lines, pmc, renewal, recon, history, ea_engine

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/minor.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
ccwr_lines.setup(db); pmc.setup(db); renewal.setup(db)
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg); fails.append(msg) if not ok else None
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
T = datetime.date.today()
def d(days): return (T + datetime.timedelta(days=days)).strftime('%d-%b-%Y')
def major(i, days, **kw):
    r = {'Product /Offer Name': 'C9300-24H-A', 'Subscription ID/Contract Number': '9200%d' % i, 'Status': 'ACTIVE', 'End Date': d(days),
         'PAK/Serial Number': 'FOCM%04d' % i, 'Instance Number': str(8000 + i), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
         'End Customer ID': '555', 'End Customer GU': '500', 'End Customer Name': 'TESTKUNDE SIGMA A/S', 'Item Type': 'CHASSIS',
         'Major/Minor': 'Major', 'Quantity': '1'}
    r.update(kw); return r
def minor(i, parent, product, days=-700, item='CABLE', **kw):
    # Cisco's minor lines: "Incl.", no own contract and often an OLD end date (seen in CCW-R)
    # #200: minor-linjer uden Service SKU indlæses ikke længere i Services – testens minor-linjer har derfor en Service SKU
    # (reglerne for visning, historik og afstemning er de samme). Licens-delene herunder er fortsat uden SKU.
    r = {'Product /Offer Name': product, 'Subscription ID/Contract Number': '', 'Status': 'ACTIVE', 'End Date': d(days),
         'PAK/Serial Number': '', 'Instance Number': str(9000 + i), 'Service SKU': 'CON-SNT-INCL', 'Service Level/Offer Type': '',
         'End Customer ID': '555', 'End Customer GU': '500', 'End Customer Name': 'TESTKUNDE SIGMA A/S', 'Item Type': item,
         'Major/Minor': 'Minor', 'Parent Instance Number': parent, 'Quantity': '1'}
    r.update(kw); return r
def imp(rows, name, cat='service'):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for n, r in enumerate(rows): ws.write_row(5 + n, 0, [r.get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), name)
    return ccwr_lines.confirm(db, p['token'], name, '', cat)

base = [major(1, 60),                                                   # FYRR – tæller
        minor(1, '8001', 'PWR-C1-1100WAC-P', item='POWER SUPPLY'),      # del med gammel slutdato
        minor(2, '8001', 'C9300-NW-A-24', item='SOFTWARE'),             # permanent network stack
        major(2, 500),                                                  # Senere – tæller ikke
        minor(3, '8002', 'CAB-TA-EU'), minor(4, '8002', 'STACK-T1-50CM'),
        major(3, -90),                                                  # PYRR – tæller
        minor(5, '8003', 'C9300-NM-8X', item='MODULE')]
imp(base, 'svc1.xlsx')

print('A) Relevante minor-linjer i Fornyelsesoverblikket:')
renewal.rebuild(db, force=True)
with sqlite3.connect(db) as c:
    c.row_factory = sqlite3.Row
    R = {r['instance']: dict(r) for r in c.execute('SELECT * FROM renewal_rows')}
check('9001' in R and '9002' in R, 'Minor-linjer under en FYRR-linje er med')
check('9005' in R, 'Minor-linje under en PYRR-linje er med')
check(R['9001']['counts'] == 0 and R['8001']['counts'] == 1, 'Minor-linjer tæller ikke selv – hovedlinjen tæller')
check('9001' in R and R['9001']['rule'] == 'history', 'Minor-linje med gammel egen slutdato er med alligevel (følger hovedlinjen)')
check('9003' not in R and '9004' not in R, 'Minor-linjer under en "Senere"-linje er ikke i overblikket')
check(R['8002']['n_minor'] == 2 and R['8001']['n_minor'] == 2, '＋ viser stadig antal dele på alle hovedlinjer (også skjulte)')
s = renewal.search(db, {'parent': '8002'})
check(s['total'] == 2 and all(r.get('readonly') for r in s['rows']) and {r['product'] for r in s['rows']} == {'CAB-TA-EU', 'STACK-T1-50CM'},
      '＋ på en skjult hovedlinje henter delene direkte fra Ciscos data (kun til visning)')
s = renewal.search(db, {'parent': '8001'})
check(s['total'] == 2 and not any(r.get('readonly') for r in s['rows']), '＋ på en linje der tæller viser overblikkets egne minor-linjer')
with sqlite3.connect(db) as c:
    check(c.execute("SELECT COUNT(*) FROM ccwr_lines WHERE lower(major_minor)='minor'").fetchone()[0] == 5, 'Ingen minor-linjer er slettet fra Ciscos data')
rep = recon.report(db)
svc = rep['categories']['service']
check(svc['minor_lines'] == 5 and svc['minor_in_window'] == 3, f"Afstemning: 5 minor-linjer i alt, 3 under linjer der tæller ({svc['minor_lines']}/{svc['minor_in_window']})")
check(svc['counting'] == 2, 'Afstemning: 2 hovedlinjer tæller med')

print('B) Historik for minor-linjer:')
nxt = [r for r in base if r['Instance Number'] != '9004'] + [major(4, 120), minor(6, '8001', 'CAB-GUIDE-1RU')]
nxt = [dict(r, **{'Status': 'OVERDUE'}) if r['Instance Number'] == '9001' else r for r in nxt]
res = imp(nxt, 'svc2.xlsx')
h = res['history']
check(h['new'] == 1 and h['new_minor'] == 1, f"Ny hovedlinje registreres som række, ny minor-linje kun som antal ({h['new']}/{h['new_minor']})")
check(h['gone'] == 0 and h['gone_minor'] == 1, f"Forsvundet minor-linje kun som antal ({h['gone']}/{h['gone_minor']})")
check(h['status'] == 1, 'Statusændring på en minor-linje registreres stadig som række')
with sqlite3.connect(db) as c:
    rows = dict(c.execute("SELECT field,COUNT(*) FROM ccwr_history GROUP BY field").fetchall())
check(rows.get('new') == 1 and 'new_minor' not in rows and rows.get('status') == 1, f'Rækker i historikken: {rows}')
sm = history.summary(db, 3)
check(sm['total'] == 2 and sm['minor_total'] == 2, f"Oversigt: 2 ændringer + 2 minor-linjer for sig ({sm['total']}/{sm['minor_total']})")
check(sm['imports'][0]['changes'].get('new_minor') == 1, 'Oversigt pr. import viser nye minor-linjer for sig')
with sqlite3.connect(db) as c:  # gamle rækker fra før v1.20.2 får ny betegnelse én gang – de slettes ikke
    c.execute('DROP TABLE ccwr_history_counts')
    c.execute("INSERT INTO ccwr_history(import_id,changed,category,ident,field,old,new) VALUES(1,'x','service','I:9002','new','','')")
    before = c.execute('SELECT COUNT(*) FROM ccwr_history').fetchone()[0]
    history.setup(c)
    after = c.execute('SELECT COUNT(*) FROM ccwr_history').fetchone()[0]
    lab = c.execute("SELECT field FROM ccwr_history WHERE ident='I:9002' AND old=''").fetchone()[0]
    keep = c.execute("SELECT field FROM ccwr_history WHERE ident='I:8004'").fetchone()[0]
check(before == after, 'Opgradering: ingen historikrækker slettes')
check(lab == 'new_minor' and keep == 'new', 'Opgradering: gamle "ny minor-linje"-rækker markeres; hovedlinjer uændrede')

print('EA Finder tæller kun hovedlinjer:')
imp([major(10, 300, **{'Product /Offer Name': 'C9300-DNA-A-24', 'Item Type': 'Software', 'Service SKU': 'C9300-DNA-A-24-3Y',
                       'Service Level/Offer Type': 'SSTC', 'Instance Number': '7010'}),
     major(11, 300, **{'Product /Offer Name': 'DNA-AIR-RENEW', 'Item Type': 'Software', 'Service SKU': 'AIR-DNA-TRK-1Y',
                       'Service Level/Offer Type': 'SSTC', 'Instance Number': '7011', 'Description': 'DNA SUB RENEW - WIRELESS'}),
     minor(20, '7011', 'AIR-DNA-E-T', days=300, item='Software', **{'Subscription ID/Contract Number': '920011', 'Service Level/Offer Type': 'SSTC', 'Service SKU': ''}),
     minor(21, '7011', 'AIR-DNA-E', days=300, item='Software', **{'Subscription ID/Contract Number': '920011', 'Service Level/Offer Type': 'SSTC'})],
    'lic.xlsx', 'license')
lines = ea_engine._load(db)[0]
cats = {}
for r in lines:
    cats.setdefault(r['category'], []).append(r['major_minor'])
check(all(m == 'Major' for m in cats.get('service', [])) and len(cats.get('service', [])) == 4, f"Enheder: kun de 4 hovedlinjer ({len(cats.get('service', []))})")
check(all(m == 'Major' for m in cats.get('license', [])) and len(cats.get('license', [])) == 2, f"Licenser: kun de 2 hovedlinjer, ikke DNA-delene ({len(cats.get('license', []))})")
res = ea_engine.analyse(db)
check(len(res) == 1, 'EA Finder kører og finder kunden')
with sqlite3.connect(db) as c:
    check(c.execute("SELECT COUNT(*) FROM ccwr_lines WHERE product IN ('AIR-DNA-E-T','AIR-DNA-E')").fetchone()[0] == 2,
          'Licensniveauet på DNA-delene (AIR-DNA-E…) er stadig gemt i Ciscos data')

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
