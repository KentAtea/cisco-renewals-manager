"""#256 (v1.53.1): små rettelser efter systemgennemgangen – serverdelen og sidens faste tekster.

Krav 1 (beslutning 7): Min uge (/api/home) og PMC-arket (/api/pmc) sender valutaen fra indstillingen "Valuta for PMC-priser";
beløbene er de samme uanset valuta (ingen omregning), og siden skriver aldrig "kr." ved PMC-beløb. Krav 2 (N1): parse_file
tæller rækkerne i filen (Header og Line Level, xlsx og csv) – ikke nøglerne i svaret. Krav 3: Subscriptions-overblikket får den
seneste import. Krav 4: Flere serviceansvarlige siger, om der er kundekort og en gemt QS-fil. Krav 5: Kritisk-kortet nævner ikke
PMC. Uden server. Kun opdigtede data (TESTKUNDE …, Anna, Bo). Kør fra repo-roden: python tests/smaa_256_test.py"""
import os, sys, io, re, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import fixed_today
T = fixed_today.install('2026-11-16')
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, qs, home, subscriptions, debitors, flere_ansvarlige as fa

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/smaa_256_test.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

D = lambda n: T + datetime.timedelta(days=n)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
# (instans, serie, konto-ID, kontonavn, ansvarlig i PMC-arket, udløb om dage, listepris i PMC-arket)
SVC = [('256001', 'FOC256001', '7561', 'TESTKUNDE ALFA 256 A/S', 'Anna', -10, 1000),
       ('256002', 'FOC256002', '7561', 'TESTKUNDE ALFA 256 A/S', 'Anna', 20, 2000),
       ('256003', 'FOC256003', '7561', 'TESTKUNDE ALFA 256 A/S', 'Bo', 45, 3000)]


def ccwr(lines):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, (inst, ser, ec, ecn, _, days, _) in enumerate(lines):
        row = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '8%07d' % i, 'Status': 'ACTIVE',
               'Start Date': D(-300).strftime('%d-%b-%Y'), 'End Date': D(days).strftime('%d-%b-%Y'), 'PAK/Serial Number': ser,
               'Instance Number': inst, 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': ec,
               'End Customer Name': ecn, 'End Customer GU': '9561', 'End Customer GU Name': ecn, 'Item Type': 'CHASSIS',
               'Major/Minor': 'Major', 'Quantity': '1'}
        ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), 'service.xlsx'); ccwr_lines.confirm(db, p['token'], 'service.xlsx', '', 'service')


H = list(qs.HEADERS.values())
def xdate(d): return (d - datetime.date(1899, 12, 30)).days
def qs_import(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Sheet1')
    ws.write_row(0, 0, H)
    for i, (inst, ser, no, name) in enumerate(rows):
        d = {h: '' for h in H}
        d.update({'TableName': 'Service', '[D Item Name]': 'C9300-48P', 'D Service Level': 'SNT', 'Debitor Navn': name,
                  'Debitor Nummer': no, 'Quantity': 1, 'InstansId': inst, 'SerieNummer': ser, '[D Item End Date]': xdate(D(20)),
                  'Service Ansvarlig': '', 'KAM': '', 'Servicetilstand': 'Tilvalgt'})
        for j, h in enumerate(H):
            v = d.get(h, '')
            if isinstance(v, (int, float)): ws.write_number(1 + i, j, v)
            else: ws.write_string(1 + i, j, str(v))
    wb.close()
    p = qs.preview(db, b.getvalue(), 'qs.xlsx', 'Anna')
    qs.confirm(db, p['token'], 'Anna')


print('0) Opsætning (Cisco Service + PMC-arket med listepris)')
ccwr(SVC)
pmc.save_import(db, 'pmc.xlsx', [
    {'row_number': i + 1, 'customer': ecn, 'product': 'C9300-48P', 'serial': ser, 'instance': inst, 'service': 'SNT',
     'expiry': D(days).strftime('%d-%m-%Y'), 'owner': own, 'customer_status': '', 'comment': '', 'opportunity': str(val),
     'selection': 'Tilvalgt', 'offer': ''} for i, (inst, ser, ec, ecn, own, days, val) in enumerate(SVC)], {}, {})
renewal.rebuild(db, force=True)

print('1) Krav 1: valutaen følger indstillingen – beløbene er uændrede (ingen omregning)')
H0 = home.overview(db, {'me': '', 'focus': ''})
check(H0['source'] == 'Fornyelsesoverblik', f'Forudsætning: Min uge læser Fornyelsesoverblikket (fik {H0["source"]})')
check(H0['currency'] == 'USD', f'Standard = USD, som indstillingen viser (fik {H0.get("currency")!r})')
check(H0['kpi']['overdue']['value'] == 1000 and H0['kpi']['d30']['value'] == 2000 and H0['kpi']['d60']['value'] == 3000,
      f'Forudsætning: Kritisk 1.000, Haster 2.000 og 31–60 dage 3.000 (fik {H0["kpi"]})')
P0 = pmc.search(db, {})
check(P0['currency'] == 'USD', f'PMC-arket: samme valuta (fik {P0.get("currency")!r})')
for cur in ('DKK', 'EUR', ''):
    renewal.set_currency(db, cur)
    Hc, Pc = home.overview(db, {'me': '', 'focus': ''}), pmc.search(db, {})
    check(Hc['currency'] == cur and Pc['currency'] == cur, f'Valuta {cur or "Ikke bekræftet"!r}: Min uge og PMC-arket sender den (fik {Hc["currency"]!r}/{Pc["currency"]!r})')
    same = all(Hc[k] == H0[k] for k in ('kpi', 'forecast', 'quarters', 'act')) and Pc['dashboard'] == P0['dashboard']
    check(same, f'Valuta {cur or "Ikke bekræftet"!r}: alle beløb er de samme som med USD (ingen omregning)')
renewal.set_currency(db, 'USD')
with sqlite3.connect(db) as c:
    c.execute("DELETE FROM renewal_meta WHERE k='pmc_currency'")
check(home.overview(db, {'me': '', 'focus': ''})['currency'] == 'USD', 'Aldrig gemt indstilling: USD (ejerens bekræftelse H-5)')

print('2) Krav 2 (N1): antal rækker i filen ved Subscriptions-import')
def xlsx(sheet, header, rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet(sheet)
    ws.write_row(0, 0, header)
    for i, r in enumerate(rows): ws.write_row(1 + i, 0, r)
    wb.close(); return b.getvalue()
SH = [c.value for c in openpyxl.load_workbook('testdata/synth_internt_subscriptions.xlsx').worksheets[0][1]]
def sheet_row(sid, cust):
    v = [''] * len(SH); v[0], v[1], v[2], v[3], v[12], v[13], v[17] = cust, 'E3-N-AIR', sid, 'Anna', sid, 'ACTIVE', D(40).strftime('%d %b %Y')
    return v
hdr = subscriptions.parse_file(xlsx('Subscription Details-Header', SH, [sheet_row('Sub256A', 'TESTKUNDE SUB 256 A/S'), sheet_row('Sub256B', 'TESTKUNDE SUB 256 A/S'),
                                                                     sheet_row('Sub256A', 'TESTKUNDE SUB 256 A/S'), ['']*len(SH)]), 'ark.xlsx')
check(hdr['rows'] == 3 and len(hdr['items']) == 2 and len(hdr) != hdr['rows'],
      f'Teamets ark (xlsx): 3 rækker med Subscription ID (én gentaget, én tom springes over), 2 subscriptions (fik {hdr["rows"]}/{len(hdr["items"])})')
LL = ['Subscription ID', 'Item Name', 'End Customer', 'Offer Name', 'Renewal Date', 'End Date', 'Major/Minor', 'Quantity']
ll_rows = [['Sub256C', 'E3-N-AIRA', 'TESTKUNDE SUB 256 A/S', 'E3', '2027-01-01', '2027-01-01', 'Major', '1'],
           ['Sub256C', 'E3-N-AIRB', 'TESTKUNDE SUB 256 A/S', 'E3', '2027-01-01', '2027-01-01', 'Minor', '1'],
           ['Sub256D', '', 'TESTKUNDE SUB 256 A/S', 'E3', '2027-02-01', '2027-02-01', '', ''],
           ['Sub256D', 'E3-N-AIRC', 'TESTKUNDE SUB 256 A/S', 'E3', '2027-02-01', '2027-02-01', 'Major', '1'],
           ['', 'E3-N-AIRD', '', '', '', '', '', '']]
ll = subscriptions.parse_file(xlsx('Subscription Details-Line Level', LL, ll_rows), 'cisco.xlsx')
check(ll['rows'] == 4 and len(ll['items']) == 2 and len(ll['lines']) == 3, f'Cisco Line Level (xlsx): 4 rækker, 2 subscriptions, 3 licenslinjer (fik {ll["rows"]}/{len(ll["items"])}/{len(ll["lines"])})')
csv_ll = '\n'.join(','.join(r) for r in [LL] + ll_rows).encode()
cl = subscriptions.parse_file(csv_ll, 'cisco.csv')
check(cl['rows'] == 4 and len(cl['items']) == 2, f'Cisco Line Level (csv): 4 rækker, 2 subscriptions (fik {cl["rows"]}/{len(cl["items"])})')
csv_h = '\n'.join(','.join(r) for r in [['Subscription ID', 'End Customer', 'Offer Name', 'Renewal Date'], ['Sub256E', 'TESTKUNDE SUB 256 A/S', 'E3', '2027-03-01'],
                                        ['Sub256F', 'TESTKUNDE SUB 256 A/S', 'E3', '2027-03-01'], ['Sub256G', 'TESTKUNDE SUB 256 A/S', 'E3', '2027-03-01'],
                                        ['', '', '', '']]).encode()
ch = subscriptions.parse_file(csv_h, 'header.csv')
check(ch['rows'] == 3 and len(ch['items']) == 3, f'Cisco Header (csv): 3 rækker, 3 subscriptions (fik {ch["rows"]}/{len(ch["items"])})')
src = Path('app.py').read_text(encoding='utf-8')
m = re.search(r"self\.alog\('import_subs'.*", src)
check(bool(m) and "'rækker':len(rows)" not in src and "parsed.get('rows'" in m.group(0), 'Aktivitetsloggen bruger antal rækker i filen (ikke antal nøgler i svaret)')

print('3) Krav 3: Subscriptions-overblikket får den seneste import')
check(subscriptions.last_import(db) is None and subscriptions.search(db, {})['last_import'] is None, 'Ingen import endnu: ingen seneste import (starttekst som før)')
r1 = subscriptions.save(db, 'ark.xlsx', hdr)
li = subscriptions.last_import(db)
check(li and li['filename'] == 'ark.xlsx' and li['count'] == 2 and li['source'] == 'Atea Header' and li['imported'][:10] == T.isoformat(),
      f'Efter import: filnavn, antal subscriptions, kilde og tidspunkt (fik {li})')
check(r1.get('import_id') == li['id'], f'Svaret på importen har import-ID\'et = den seneste import (review AFL-264-2) (fik {r1.get("import_id")} / {li["id"]})')
r2 = subscriptions.save(db, 'cisco.xlsx', ll)
li2 = subscriptions.search(db, {'window': 'all'})['last_import']
check(li2['filename'] == 'cisco.xlsx' and li2['count'] == 2 and li2['id'] > li['id'] and r2['import_id'] == li2['id'] != r1['import_id'],
      f'Den nyeste import vises, og hver import har sit eget ID (fik {li2}, {r2.get("import_id")})')

print('4) Krav 4: Flere serviceansvarlige uden kundekort')
R = fa.report(db)
check(R['has_data'] and R['count'] == 0 and R['has_cards'] is False and R['qs_saved'] is False,
      f'Ingen QS gemt: der er linjer, men ingen kundekort – siden kan sige, at kontrollen kræver QS (fik {R["has_data"]}/{R["has_cards"]}/{R["qs_saved"]}/{R["count"]})')
qs_import([('999256', 'FOC999256', '25699', 'TESTKUNDE ANDEN 256 A/S')])   # gemt QS-fil uden match til Ciscos linjer
renewal.rebuild(db, force=True)
R = fa.report(db)
check(R['has_cards'] is False and R['qs_saved'] is True and R['count'] == 0, f'QS gemt, men ingen Cisco-konto koblet til et kundekort (fik {R["has_cards"]}/{R["qs_saved"]})')
with sqlite3.connect(db) as c:   # kundekortet for koncernen med debitornummeret (som i #235's test)
    debitors.setup(c)
    c.execute("INSERT INTO cust_debitors(debitor_no,group_key,qs_name,is_primary,source,added,actor) VALUES('25601','GU:9561','TESTKUNDE ALFA 256 A/S',1,'test',?,'Anna')", (T.isoformat(),))
    debitors._bump(c)
qs_import([('256001', 'FOC256001', '25601', 'TESTKUNDE ALFA 256 A/S')])
renewal.rebuild(db, force=True)
R = fa.report(db)
check(R['has_cards'] is True and R['qs_saved'] is True, f'Konto koblet via debitornummer: kontrollen har kundekort (fik {R["has_cards"]})')
check(R['count'] == 1 and R['rows'][0]['owners'] == [{'owner': 'Anna', 'n': 2}, {'owner': 'Bo', 'n': 1}],
      f'Og finder kunden med Anna og Bo som før (fik {R["count"]}, {R["rows"][0]["owners"] if R["rows"] else None})')

print('5) Sidens faste tekster (krav 1, 3, 4 og 5)')
html = Path('index.html').read_text(encoding='utf-8')
check("' kr.'" not in html and '" kr."' not in html, 'Ingen fast "kr." ved beløb i brugerfladen')
check('Åbne PMC-linjer' not in html and "'Åbne linjer med udløbsdato før i dag, som hverken er booket eller fravalgt'" in html, 'Kritisk-kortet nævner ikke PMC')
check('listepris fra PMC i USD' not in html and 'Adjusted Opportunity (listepris i USD)' not in html and 'kildevaluta ikke verificeret' not in html,
      'Noterne under Min uge og PMC-arket har ingen fast valuta')
check(html.count('Ingen fil importeret endnu') == 1 and 'subImportShow(d.last_import)' in html, 'Starttekst kun før første import; ellers seneste import')
check('Kontrollen kræver kundekort fra QS' in html, 'Flere serviceansvarlige har teksten om kundekort fra QS')

print()
if fails:
    print(f'{len(fails)} FEJL'); sys.exit(1)
print('Alle tests bestået')
