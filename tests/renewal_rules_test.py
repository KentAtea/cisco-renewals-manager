"""v1.20.0: FYRR/PYRR-vindue, minor-linjer, anslået listepris og dyre fravalg (beslutning 13-17) – inkl. rettelser
efter gennemgang (bookede PYRR-linjer, kalendermåneder, valuta, normaliseret estimat, ens tal i overblik/afstemning/
eksport). Kun opdigtede data. Kør fra repo-roden: python tests/renewal_rules_test.py"""
import os, sys, io, sqlite3, datetime, openpyxl
sys.path.insert(0, os.path.abspath('.'))
import ccwr_lines, pmc, renewal, recon, eastate, navstate
os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/rules.db')
for x in (db, db + '-wal', db + '-shm'):
    if os.path.exists(x): os.remove(x)
ccwr_lines.setup(db); pmc.setup(db); renewal.setup(db)
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg); fails.append(msg) if not ok else None

# ---------------------------------------------------------------- 1) Kalendervindue, grænsedatoer og skudår
print('Kalendervindue (12 kalendermåneder):')
D = datetime.date
with sqlite3.connect(db) as c:
    EA, NAV = eastate.load(c), navstate.load(c)
def rule(end, today):
    ln = {'instance': '1', 'serial': 'S', 'service_level': 'SNT', 'status': 'ACTIVE', 'last_date_of_support_iso': '', 'end_date_iso': end}
    return recon.classify(ln, EA, NAV, today)
for today, end, want in [
        (D(2026, 10, 20), '2026-10-20', 'active'), (D(2026, 10, 20), '2026-10-19', 'expired'),
        (D(2026, 10, 20), '2027-10-20', 'active'), (D(2026, 10, 20), '2027-10-21', 'later'),
        (D(2026, 10, 20), '2025-10-20', 'expired'), (D(2026, 10, 20), '2025-10-19', 'history'),
        (D(2024, 2, 29), '2025-02-28', 'active'), (D(2024, 2, 29), '2025-03-01', 'later'),
        (D(2024, 2, 29), '2023-02-28', 'expired'), (D(2024, 2, 29), '2023-02-27', 'history'),
        (D(2025, 2, 28), '2026-02-28', 'active'), (D(2025, 2, 28), '2024-02-28', 'expired'), (D(2025, 2, 28), '2024-02-27', 'history'),
        (D(2026, 3, 31), '2027-03-31', 'active'), (D(2026, 3, 31), '2027-04-01', 'later')]:
    check(rule(end, today) == want, f'I dag {today}, slutdato {end} -> {want}')
check(recon.add_months(D(2026, 1, 31), 1) == D(2026, 2, 28) and recon.add_months(D(2024, 2, 29), -12) == D(2023, 2, 28),
      'Månedsskift: 31-01 + 1 md = 28-02 · 29-02-2024 − 12 mdr = 28-02-2023')
check(rule('', D(2026, 10, 20)) == 'nodate', 'Uden slutdato -> "Uden slutdato"')

# ---------------------------------------------------------------- 2) Syntetisk Cisco-eksport + PMC-ark
hdr = next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True) if r and 'Product /Offer Name' in r)
T = datetime.date.today()
def d(days): return (T + datetime.timedelta(days=days)).strftime('%d-%b-%Y')
def line(i, days, **kw):
    r = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9100%d' % i, 'Status': 'ACTIVE', 'End Date': d(days),
         'PAK/Serial Number': 'FOCX%04d' % i, 'Instance Number': str(5000 + i), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
         'End Customer ID': '777', 'End Customer GU': '700', 'End Customer Name': 'TESTKUNDE OMEGA A/S', 'Item Type': 'CHASSIS',
         'Major/Minor': 'Major', 'Quantity': '1'}
    r.update(kw); return r
minor = lambda parent: {'Major/Minor': 'Minor', 'Parent Instance Number': parent, 'Product /Offer Name': 'PWR-C1-715WAC'}
rows = [line(1, 30), line(2, 200),
        line(3, -100, **{'Product /Offer Name': 'C9407R'}),             # Fravalgt i Navision, dyr
        line(4, 500), line(5, -500),
        line(6, 60, **minor('5001')),                                  # minor under 5001 (FYRR)
        line(7, 90, **{'Quantity': '2'}),                              # ikke i PMC -> anslået 2 x stykpris
        line(8, 120, **{'Product /Offer Name': 'C9500-UNKNOWN'}),      # ikke i PMC, ukendt produkt
        line(9, -60),                                                  # PYRR, booket i PMC-arket
        line(10, -30),                                                 # PYRR, ikke i PMC (status sættes i programmet)
        line(11, -20, **minor('5010')),                                # minor under 5010 (PYRR)
        line(12, 100, **{'Product /Offer Name': 'C9200-24T'}),         # PMC-priser spreder sig for meget
        line(13, 110, **{'Product /Offer Name': 'C9200-48T'}),         # kun én PMC-reference
        line(14, 130, **{'Quantity': ''})]                             # antal mangler
wb = openpyxl.Workbook(); ws = wb.active
for r in (['Report'], [], ['Date', T.strftime('%d-%b-%Y')], [], hdr): ws.append(r)
for r in rows: ws.append([r.get(h, '') for h in hdr])
b = io.BytesIO(); wb.save(b)
p = ccwr_lines.preview(db, b.getvalue(), 'CCWR_Service_test.xlsx'); ccwr_lines.confirm(db, p['token'], 'CCWR_Service_test.xlsx', '', 'service')
PID = {}
with sqlite3.connect(db) as c:
    cols = {x[1] for x in c.execute('PRAGMA table_info(pmc_rows)')}
    iid = c.execute("INSERT INTO pmc_imports(filename,imported,row_count,mapping) VALUES('pmc.xlsx',?,7,'{}')", (T.isoformat(),)).lastrowid
    def prow(inst, ser, val, sel='Tilvalgt', product='C9300-48P', qty='1', status=''):
        v = {'import_id': iid, 'customer': 'TESTKUNDE OMEGA A/S', 'product': product, 'serial': ser, 'instance': inst, 'expiry': d(30),
             'owner': 'ANDA', 'opportunity': str(val), 'selection': sel, 'service': 'SNT', 'quantity': qty, 'customer_status': status}
        v = {k: x for k, x in v.items() if k in cols}
        PID[inst] = c.execute(f'INSERT INTO pmc_rows({",".join(v)}) VALUES({",".join("?" for _ in v)})', list(v.values())).lastrowid
    prow('5001', 'FOCX0001', 400); prow('5002', 'FOCX0002', 840, qty='2')    # stykpris 400 og 420
    prow('5003', 'FOCX0003', 1500, 'Fravalgt', product='C9407R')
    prow('5009', 'FOCX0009', 410, status='Booket')                            # stykpris 410
    prow('9901', 'PMCX9901', 100, product='C9200-24T'); prow('9902', 'PMCX9902', 400, product='C9200-24T')
    prow('9903', 'PMCX9903', 300, product='C9200-48T')

def load():
    renewal.rebuild(db)
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        return {r['instance']: dict(r) for r in c.execute('SELECT * FROM renewal_rows')}
renewal.rebuild(db, force=True)
R = load()

print('Regler og minor-linjer:')
check(R['5001']['rule'] == 'active' and R['5001']['counts'] == 1, 'Udløb om 30 dage = FYRR og tæller')
check(R['5002']['rule'] == 'active' and R['5002']['counts'] == 1, 'Udløb om 200 dage = FYRR og tæller')
check(R['5004']['rule'] == 'later' and R['5004']['counts'] == 0, 'Udløb om 500 dage = Senere og tæller ikke')
check(R['5005']['rule'] == 'history' and R['5005']['counts'] == 0, 'Udløbet for 500 dage siden = historik')
check(R['5003']['rule'] == 'optout', 'Fravalgt i Navision skjules')
check(R['5006']['minor'] == 1 and R['5006']['counts'] == 0 and R['5001']['n_minor'] == 1, 'Minor-linje (FYRR) tæller ikke og ligger under hovedenheden')
check(R['5011']['minor'] == 1 and R['5011']['counts'] == 0 and R['5011']['rule'] == 'expired', 'Minor-linje (PYRR) tæller ikke')

print('Bookede PYRR-linjer:')
check(R['5009']['rule'] == 'pyrr_booked' and R['5009']['counts'] == 0, 'PYRR booket i PMC-arket -> "PYRR booket", ikke åben, tæller ikke')
check(R['5010']['rule'] == 'expired' and R['5010']['counts'] == 1, 'PYRR uden status -> åben mulighed, tæller')
renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'build': renewal.current_build(db), 'rids': [R['5010']['rid']], 'field': 'customer_status', 'value': 'Booket'})
with sqlite3.connect(db) as c:
    x = c.execute("SELECT rule,counts FROM renewal_rows WHERE instance='5010'").fetchone()
check(tuple(x) == ('pyrr_booked', 0), 'Status "Booket" sat i programmet -> straks ude af PYRR')
renewal.rebuild(db, force=True)
check(load()['5010']['rule'] == 'pyrr_booked', 'Status gemt i programmet holder efter genopbygning')
import locks   # #63: manuel Booket fjernes med "Ophæv manuel Booket" (årsag) – ikke ved at vælge tom status
locks.release_manual(db, {'build': renewal.current_build(db), 'rids': [load()['5010']['rid']], 'reason': 'Testårsag (opdigtet)'})
check(load()['5010']['rule'] == 'expired' and load()['5010']['counts'] == 1, 'Status fjernet igen -> åben PYRR igen')
pmc.update_line(db, PID['5009'], 'customer_status', 'Tilbud sendt'); renewal.sync_pmc_row(db, PID['5009'])
check(load()['5009']['rule'] == 'expired', 'Status ændret i PMC-ark-visningen fra Booket -> åben PYRR')
pmc.update_line(db, PID['5009'], 'customer_status', 'Booket'); renewal.sync_pmc_row(db, PID['5009'])
check(load()['5009']['rule'] == 'pyrr_booked', 'Booket igen i PMC-ark-visningen -> "PYRR booket"')
R = load()
check(R['5001']['rule'] == 'active', 'FYRR-linjer bliver i FYRR (også når de er booket – bruges til booket-%)')

print('Anslået listepris:')
check(R['5007']['value'] is None and R['5007']['value_est'] == 1 and R['5007']['value_est_amt'] == 820,
      'Normaliseret: stykpris (400, 420, 410 -> 410) × Ciscos antal 2 = 820, i egen kolonne')
check(R['5010']['value_est_amt'] == 410, 'Åben PYRR-linje uden PMC-linje får også et anslået beløb (1 × 410)')
check(R['5008']['value_est_amt'] is None and 'ingen PMC-linjer' in R['5008']['est_note'], 'Ukendt produkt: intet beløb, årsag vises')
check(R['5012']['value_est_amt'] is None and 'for forskellige' in R['5012']['est_note'], 'PMC-priser 100 og 400: for usikkert, intet beløb')
check(R['5013']['value_est_amt'] is None and 'kun én' in R['5013']['est_note'], 'Kun én PMC-reference: for usikkert, intet beløb')
check(R['5014']['value_est_amt'] is None and 'antal mangler' in R['5014']['est_note'], 'Antal mangler i Cisco: intet beløb')
check(R['5001']['value'] == 400 and R['5001']['value_est'] == 0 and R['5001']['value_est_amt'] is None, 'Linje i PMC bruger den kendte PMC-listepris')

print('Dyre fravalg og valuta:')
check(R['5003']['dear_optout'] == 2, 'Standard (v1.21.0): valuta USD -> dyrt fravalg markeres')
renewal.set_currency(db, ''); R = load()
check(R['5003']['dear_optout'] == 3 and R['5001']['dear_optout'] == 0, 'Valuta ikke bekræftet -> kun "mulig", kunden markeres ikke')
renewal.set_currency(db, 'USD'); R = load()
check(R['5003']['dear_optout'] == 2 and R['5001']['dear_optout'] == 1, 'Valuta USD bekræftet -> enheden og kunden markeres')
renewal.set_threshold(db, 2000); R = load()
check(R['5003']['dear_optout'] == 0 and R['5001']['dear_optout'] == 0, 'Ny grænse 2.000 -> ikke længere markeret')
try:
    renewal.set_currency(db, 'NOK'); check(False, 'Ukendt valuta afvises')
except ValueError:
    check(True, 'Ukendt valuta afvises')
renewal.set_threshold(db, 1000)

print('Samme tal i overblik, afstemning og eksport:')
s = renewal.search(db, {'view': 'counts'})
cards = s['cards']
rep = recon.report(db)
with sqlite3.connect(db) as c:
    n_counts = c.execute('SELECT COUNT(*) FROM renewal_rows WHERE counts=1').fetchone()[0]
    known = c.execute('SELECT COALESCE(SUM(value),0) FROM renewal_rows WHERE counts=1').fetchone()[0]
    est = c.execute('SELECT COALESCE(SUM(value_est_amt),0) FROM renewal_rows WHERE counts=1').fetchone()[0]
svc = rep['categories']['service']
check(cards['counts'] == n_counts == s['total'] == svc['counting'] + rep['categories']['license']['counting'],
      f'Tæller med: kort {cards["counts"]} = liste {s["total"]} = afstemning {svc["counting"]}')
check(n_counts == 8, 'Tæller med = 8 (5001, 5002, 5007, 5008, 5010, 5012, 5013, 5014)')
by = {x['key']: x['n'] for x in svc['rules']}
cr = {x['key']: x['n'] for x in cards['rules']}
check(all(by[k] == cr.get(k, 0) for k in recon.ORDER), 'Hver regel har samme antal i overblikkets kort og i afstemningen')
check(by['active'] == 7 and by['expired'] == 1 and by['pyrr_booked'] == 1, 'Afstemning: FYRR 7, PYRR 1 (åben), PYRR booket 1 – minor-linjer ikke med')
check(svc['minor_lines'] == 2 and svc['minor_in_window'] == 2 and svc['missing_minor'] == 2, 'Afstemning: 2 minor-linjer vises for sig og tæller ikke')
check(svc['lines'] + svc['minor_lines'] == len(rows), 'Afstemning: hovedlinjer + minor-linjer = alle Cisco-linjer')
check(s['value'] == round(known) and s['value_est'] == round(est) == 820 + 410 and cards['value_counts'] == round(known),
      f'Kendt listepris {s["value"]} og anslået {s["value_est"]} holdes adskilt')
check(rep['missing']['total'] == svc['missing_major'] + svc['missing_minor'], 'Afstemning: "mangler i PMC i alt" = hovedenheder + minor')
check('minor-linjer' in recon.as_text(rep), 'Afstemningens tekst nævner minor-linjer for sig')
import zipfile, re
xb = renewal.export_xlsx(db, {'view': 'counts'})
wbx = openpyxl.load_workbook(io.BytesIO(xb), read_only=True); wsx = wbx.active
data = list(wsx.iter_rows(values_only=True)); head = list(data[0]); body = data[1:]
ci, ce = head.index('Listepris (PMC)'), head.index('Listepris anslået')
check(len(body) == cards['counts'], f'Eksport: {len(body)} rækker = kortet "Tæller med"')
check(round(sum(r[ci] or 0 for r in body)) == s['value'] and round(sum(r[ce] or 0 for r in body)) == s['value_est'],
      'Eksport: kendt og anslået listepris i hver sin kolonne med samme summer som skærmen')
check('Anslået – bemærkning' in head, 'Eksport: årsag når et beløb ikke kan anslås')

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
