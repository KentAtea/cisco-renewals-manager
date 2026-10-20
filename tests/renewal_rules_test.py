"""v1.20.0: FYRR/PYRR-vindue, minor-linjer, anslået listepris og dyre fravalg (beslutning 13-17). Kun opdigtede data.
Kør fra repo-roden: python tests/renewal_rules_test.py"""
import os, sys, io, sqlite3, datetime, openpyxl
sys.path.insert(0, os.path.abspath('.'))
import ccwr_lines, pmc, renewal
os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/rules.db')
for x in (db, db + '-wal', db + '-shm'):
    if os.path.exists(x): os.remove(x)
ccwr_lines.setup(db); pmc.setup(db); renewal.setup(db)
hdr = next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True) if r and 'Product /Offer Name' in r)
T = datetime.date.today()
def d(days): return (T + datetime.timedelta(days=days)).strftime('%d-%b-%Y')
def line(i, days, **kw):
    r = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9100%d' % i, 'Status': 'ACTIVE', 'End Date': d(days),
         'PAK/Serial Number': 'FOCX%04d' % i, 'Instance Number': str(5000 + i), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
         'End Customer ID': '777', 'End Customer GU': '700', 'End Customer Name': 'TESTKUNDE OMEGA A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major'}
    r.update(kw); return r
rows = [line(1, 30), line(2, 200), line(3, -100), line(4, 500), line(5, -500),
        line(6, 60, **{'Major/Minor': 'Minor', 'Parent Instance Number': '5001', 'Instance Number': '5006', 'Product /Offer Name': 'PWR-C1-715WAC'}),
        line(7, 90, **{'Product /Offer Name': 'C9300-48P'}),          # ikke i PMC -> anslået listepris
        line(8, 120, **{'Product /Offer Name': 'C9500-UNKNOWN'})]     # ikke i PMC, ukendt produkt -> intet beløb
wb = openpyxl.Workbook(); ws = wb.active
for r in (['Report'], [], ['Date', T.strftime('%d-%b-%Y')], [], hdr): ws.append(r)
for r in rows: ws.append([r.get(h, '') for h in hdr])
b = io.BytesIO(); wb.save(b)
p = ccwr_lines.preview(db, b.getvalue(), 'CCWR_Service_test.xlsx'); ccwr_lines.confirm(db, p['token'], 'CCWR_Service_test.xlsx', '', 'service')
with sqlite3.connect(db) as c:
    cols = {x[1] for x in c.execute('PRAGMA table_info(pmc_rows)')}
    iid = c.execute("INSERT INTO pmc_imports(filename,imported,row_count,mapping) VALUES('pmc.xlsx',?,3,'{}')", (T.isoformat(),)).lastrowid
    def prow(inst, ser, val, sel='Tilvalgt'):
        v = {'import_id': iid, 'customer': 'TESTKUNDE OMEGA A/S', 'product': 'C9300-48P', 'serial': ser, 'instance': inst, 'expiry': d(30),
             'owner': 'ANDA', 'opportunity': str(val), 'selection': sel, 'service': 'SNT'}
        v = {k: x for k, x in v.items() if k in cols}
        c.execute(f'INSERT INTO pmc_rows({",".join(v)}) VALUES({",".join("?" for _ in v)})', list(v.values()))
    prow('5001', 'FOCX0001', 400); prow('5002', 'FOCX0002', 600); prow('5003', 'FOCX0003', 1500, 'Fravalgt')
renewal.rebuild(db, force=True)
with sqlite3.connect(db) as c:
    c.row_factory = sqlite3.Row
    R = {r['instance']: dict(r) for r in c.execute('SELECT * FROM renewal_rows')}
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg); fails.append(msg) if not ok else None
check(R['5001']['rule'] == 'active' and R['5001']['counts'] == 1, 'Udløb om 30 dage = FYRR og tæller')
check(R['5002']['rule'] == 'active' and R['5002']['counts'] == 1, 'Udløb om 200 dage = FYRR og tæller')
check(R['5004']['rule'] == 'later' and R['5004']['counts'] == 0, 'Udløb om 500 dage = Senere og tæller ikke')
check(R['5005']['rule'] == 'history' and R['5005']['counts'] == 0, 'Udløbet for 500 dage siden = historik')
check(R['5003']['rule'] == 'optout', 'Fravalgt i Navision skjules')
check(R['5006']['minor'] == 1 and R['5006']['counts'] == 0 and R['5001']['n_minor'] == 1, 'Minor-linje tæller ikke og ligger under hovedenheden')
check(R['5007']['value_est'] == 1 and R['5007']['value'] == 600, 'Anslået listepris = median af PMC-listepriser på samme produkt og serviceniveau (400, 600, 1500 -> 600)')
check(R['5008']['value'] is None, 'Ukendt produkt får intet anslået beløb')
check(R['5001']['value'] == 400 and R['5001']['value_est'] == 0, 'Linje i PMC bruger PMC-listeprisen')
check(R['5003']['dear_optout'] == 2 and R['5001']['dear_optout'] == 1, 'Fravalgt over 1.000 USD markeres – og kunden markeres på andre linjer')
renewal.set_threshold(db, 2000); renewal.rebuild(db)
with sqlite3.connect(db) as c:
    check(c.execute("SELECT dear_optout FROM renewal_rows WHERE instance='5003'").fetchone()[0] == 0, 'Ny grænse 2.000 USD -> ikke længere markeret')
print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
