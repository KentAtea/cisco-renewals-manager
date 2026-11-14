"""#295 afsnit B, PR B2 (krav 16–17): forslaget "Opret Navision-kladden på hovedkontrakt <nr.> (nyeste)".

Testplanen (Project Manager issuecomment-6849858688, udviklerens kvittering issuecomment-6876945104) og ejerens beslutning AFL-I295-16
(spærret debitor: forslaget vises med en advarsel, blokerer intet og flytter intet). Kontrollerer:
 1. Ingen Navision-data (QS uden SP_MainContract…): known = False, intet forslag.
 2. Nyeste = Ændringsstatus "Åben" + seneste startdato, ved samme startdato højeste nummer (B1's regel); kontrakter, der ikke er
    åbne, foreslås ikke; uden åben kontrakt intet forslag men en forklaring; forslaget er DEBITORENS nyeste – også når kladdens
    linjer ligger på en ældre kontrakt (ejerens beslutning 10-11-2026).
 3. Gentegningskladden (baskets.detail): linjens hovedkontrakt (`hk`), forslaget pr. debitor (også koncernens øverste debitor til
    "Saml alt på én debitor"), flere debitorer, linjer uden debitor.
 4. Renewal-tilbuddet (kundekort.quote_debitors): samme forslag, linjernes kontrakter pr. debitor, linjer uden kontrakt, feltet
    Debitor nr. (også en debitor uden linjer i tilbuddet), og bookingadvarslen (quote_warning) er uændret.
 5. Spærret debitor: forslaget vises stadig, med Navisions Spærret-tekst; intet flyttes (kundekortets struktur er uændret).
 6. Intet gemmes: kladde, tilbud, debitorstruktur, aktivitetslog og overblikkets status/kommentarer er uændrede; Navision-journalen
    (app.make_xlsx 'journal') er byte for byte den samme (krav 17).
Uden server. Kun opdigtede data (TESTKUNDE …, debitor 100xx, hovedkontrakt 4xxxx). Fast dato.
Kør fra repo-roden: python tests/hovedkontrakt_295_b2_test.py"""
import os, sys, io, json, sqlite3, datetime, zipfile
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('tests'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import fixed_today
T = fixed_today.install('2026-11-16')
import openpyxl, xlsxwriter
import app, qs, ccwr_lines, renewal, kundekort, hovedkontrakt, baskets

os.makedirs('tdb', exist_ok=True)
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

db = os.path.abspath('tdb/hovedkontrakt_295_b2.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()

F = lambda d: d.strftime('%d-%b-%Y')
X = lambda d: (d - datetime.date(1899, 12, 30)).days
END = T + datetime.timedelta(days=60)
def end_of(inst): return END + datetime.timedelta(days=int(inst[-2:]))
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
MAIN_H = ['SP_MainContractNo', 'SP_MainContractBilltoCustomerNo', 'SP_MainContractStartingDate', 'SP_MainContractExpirationDate', 'SP_MainContractChangeStatus']
H_ALL = list(qs.HEADERS.values())
H_OLD = [h for h in H_ALL if h not in MAIN_H]
D_NEW, D_OLD = datetime.date(2026, 4, 1), datetime.date(2025, 4, 1)
NAMES = {'10001': 'TESTKUNDE ALFA HOLDING A/S', '10002': 'TESTKUNDE ALFA DANMARK A/S', '10003': 'TESTKUNDE ALFA SVERIGE AB',
         '10004': 'TESTKUNDE ALFA NORGE AS'}
SPAERRET = {'10003': 'Alle'}
REL = {'10002': '10001', '10003': '10001', '10004': '10001'}
ACC = {'10001': '7401', '10002': '7402', '10003': '7403', '10004': '7404'}
# instans -> (debitor, kontrakt, startdato, Ændringsstatus)
QS = {'295601': ('10002', '40012', D_NEW, 'Åben'), '295602': ('10002', '40012', D_NEW, 'Åben'),
      '295603': ('10002', '39877', D_OLD, 'Åben'), '295604': ('10002', '', '', ''),
      '295605': ('10002', '40099', datetime.date(2026, 9, 1), 'Låst'),   # nyere start, men ikke åben -> foreslås ikke
      '295611': ('10003', '40031', D_NEW, 'Åben'),                       # spærret debitor
      '295621': ('10001', '40020', datetime.date(2026, 6, 1), 'Åben'),   # øverste debitor (kun i "Saml alt")
      '295631': ('10004', '40040', D_NEW, 'Låst')}                       # ingen åben kontrakt
CISCO = sorted(QS) + ['295641']   # 295641: Cisco-linje uden QS-linje og uden debitor


def ccwr_file():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', F(T)]); ws.write_row(4, 0, HDR)
    for i, inst in enumerate(CISCO):
        cid = ACC[QS[inst][0]] if inst in QS else '7499'
        cn = 'TESTKONTO ' + cid
        row = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9296%03d' % i, 'Status': 'ACTIVE', 'End Date': F(end_of(inst)),
               'Start Date': F(end_of(inst) - datetime.timedelta(days=364)), 'PAK/Serial Number': 'HB' + inst, 'Instance Number': inst, 'Service SKU': 'CON-SNT-C9300',
               'Service Level/Offer Type': 'SNT', 'End Customer ID': cid, 'End Customer Name': cn, 'End Customer GU': '9' + cid, 'End Customer GU Name': cn,
               'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
        ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
    wb.close(); return b.getvalue()


def qs_file(headers):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Sheet1'); ws.write_row(0, 0, headers)
    for i, (inst, (no, kno, start, status)) in enumerate(sorted(QS.items())):
        d = {'TableName': 'Service', '[D Item Name]': 'C9300-48P', 'D Service Level': 'SNT', 'Debitor Navn': NAMES[no], 'Debitor Nummer': no,
             'KoncernRelation': REL.get(no, ''), 'Spærret': SPAERRET.get(no, 'Nej'), 'Quantity': 1, 'InstansId': inst, 'SerieNummer': 'HB' + inst,
             '[D Item End Date]': X(end_of(inst)), 'Servicetilstand': 'Tilvalgt', 'SP_MainContractNo': kno, 'SP_MainContractBilltoCustomerNo': no if kno else '',
             'SP_MainContractStartingDate': X(start) if start else '', 'SP_MainContractExpirationDate': X(datetime.date(2027, 3, 31)) if kno else '',
             'SP_MainContractChangeStatus': status}
        for j, h in enumerate(headers):
            v = d.get(h, '')
            (ws.write_number if isinstance(v, (int, float)) else ws.write_string)(1 + i, j, v if isinstance(v, (int, float)) else str(v))
    wb.close(); return b.getvalue()


def q(sql, *a):
    with sqlite3.connect(db) as c:
        return c.execute(sql, a).fetchall()


def imp(headers):
    p = qs.preview(db, qs_file(headers), 'qs.xlsx', 'Anna'); qs.confirm(db, p['token'], 'Anna'); renewal.rebuild(db)


def journal_xml(lines):
    """Navision-journalens indhold (alle XML-dele i filen) for et opdigtet tilbud – til byte-sammenligning (krav 17)."""
    c = sqlite3.connect(':memory:'); c.row_factory = sqlite3.Row
    c.execute('CREATE TABLE q (id INTEGER, name TEXT, draft TEXT, version INTEGER, fx TEXT, fx_date TEXT, created TEXT, lines TEXT, currency TEXT, language TEXT, kind TEXT, debtor_number TEXT)')
    c.execute('INSERT INTO q VALUES (1,?,?,1,?,?,?,?,?,?,?,?)', ('TESTKUNDE ALFA HOLDING A/S', 'KL-29560', '6.90', '2026-11-16', '2026-11-16T10:00:00',
              json.dumps(lines), 'DKK', 'da', 'renewal', '10002'))
    blob = app.make_xlsx(c.execute('SELECT * FROM q').fetchone(), 'journal')
    with zipfile.ZipFile(io.BytesIO(blob)) as z:
        return {n: z.read(n) for n in sorted(z.namelist()) if not n.startswith('docProps/')}


QLINES = [{'product': 'C9300-48P', 'serial': 'HB' + i, 'instance': i, 'qty': '1', 'service': 'SNT', 'major_minor': 'Major', 'start': '01-Apr-2027',
           'end': '31-Mar-2028', 'net_usd': '100.00', 'sales_dkk': '850.00', 'sales_currency': '850.00', 'description': 'Testlinje'} for i in ('295601', '295603', '295611')]

print('0) Opdigtede data')
p = ccwr_lines.preview(db, ccwr_file(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
renewal.rebuild(db, force=True)
J0 = journal_xml(QLINES)

print('1) Uden Navision-data: intet forslag')
imp(H_OLD)
with sqlite3.connect(db) as c:
    check(hovedkontrakt.known(c) is False, 'known = False uden SP_MainContract…-kolonner')
    s0 = hovedkontrakt.suggest(c, ['10002'])
check(s0['10002']['newest'] == '' and s0['10002']['reason'], f'Intet forslag, men en forklaring ({s0["10002"]["reason"]!r})')
info0 = kundekort.quote_debitors(db, [{'instance': '295601', 'serial': ''}])
check(info0['main']['known'] is False, 'Tilbuddet: known = False (tilbuddet viser intet)')

print('2) Med hovedkontrakterne')
imp(H_ALL)
for no, rel in REL.items():   # koncernen: 10002–10004 under 10001 (teamets handling – importen beslutter intet)
    kundekort.act(db, {'action': 'under', 'debitor': no, 'target': rel}, 'Anna')
renewal.rebuild(db)
with sqlite3.connect(db) as c:
    S = hovedkontrakt.suggest(c, ['10001', '10002', '10003', '10004', '19999'])
    check(hovedkontrakt.known(c) is True, 'known = True')
check(S['10002']['newest'] == '40012' and S['10002']['start'] == '2026-04-01' and S['10002']['contracts'] == 3,
      f'10002: nyeste åbne = 40012 (40099 er nyere, men låst; 39877 ældre) ({S["10002"]})')
check(S['10001']['newest'] == '40020', 'Den øverste debitor 10001: 40020')
check(S['10004']['newest'] == '' and 'ingen åben hovedkontrakt' in S['10004']['reason'], f'10004: kun en låst kontrakt -> forklaring ({S["10004"]["reason"]!r})')
check(S['19999']['newest'] == '' and 'ingen hovedkontrakt' in S['19999']['reason'], 'En ukendt debitor: ingen hovedkontrakt i QS-filen')
check(S['10003']['newest'] == '40031' and S['10003']['blocked'] == 'Alle' and S['10002']['blocked'] == '',
      f'Spærret debitor 10003: forslaget vises stadig, med Navisions Spærret-tekst ({S["10003"]["blocked"]!r})')

print('3) Gentegningskladden')
R = {r['instance']: r for r in renewal.search(db, {'limit': '100'})['rows']}
before_struct = q('SELECT debitor_no,kind,target_no FROM kk_links WHERE removed IS NULL ORDER BY debitor_no')
before_log = q('SELECT COUNT(*) FROM activity_log')[0][0]
ov = renewal.search(db, {'limit': '100'})
r1 = baskets.move(db, {'source': 'overview', 'rids': [R[i]['rid'] for i in ('295601', '295602', '295603', '295604')], 'build': ov['build'],
                       'target': {'new': {'name': 'Kladde én debitor'}}, 'remove_from': [], 'confirm': True}, 'Anna')
B1 = baskets.detail(db, r1['target_id'])
hk = {x['instance']: x['hk'] for x in B1['lines']}
check(hk == {'295601': '40012', '295602': '40012', '295603': '39877', '295604': ''}, f'Linjernes hovedkontrakt i kladden ({hk})')
check(B1['main']['known'] and B1['main']['debitors']['10002']['newest'] == '40012', 'Én debitor: forslaget 40012 – også når en linje ligger på 39877')
check('10001' in B1['main']['debitors'] and B1['main']['debitors']['10001']['newest'] == '40020', 'Koncernens øverste debitor er med (til "Saml alt på én debitor")')
ov = renewal.search(db, {'limit': '100'})
r2 = baskets.move(db, {'source': 'overview', 'rids': [R[i]['rid'] for i in ('295605', '295611', '295631', '295641')], 'build': ov['build'],
                       'target': {'new': {'name': 'Kladde flere debitorer'}}, 'remove_from': [], 'confirm': True}, 'Anna')
B2 = baskets.detail(db, r2['target_id'])
debs = sorted({x['debitor'] for x in B2['lines'] if x['debitor']})
check(debs == ['10002', '10003', '10004'] and sum(1 for x in B2['lines'] if not x['debitor']) == 1, f'Flere debitorer og én linje uden debitor ({debs})')
M = B2['main']['debitors']
check(M['10002']['newest'] == '40012' and M['10003']['newest'] == '40031' and M['10004']['newest'] == '',
      'Ét forslag pr. debitor (40099 på linjen er låst – debitorens nyeste åbne er stadig 40012)')

print('4) Renewal-tilbuddet')
I = kundekort.quote_debitors(db, [{'instance': i, 'serial': ''} for i in ('295601', '295602', '295603', '295604', '295641')])
d2 = I['debitors'][0]
check(d2['no'] == '10002' and d2['contracts'] == {'40012': 2, '39877': 1} and d2['no_contract'] == 1 and I['none'] == 1,
      f'Linjernes kontrakter pr. debitor, uden kontrakt og uden debitor ({d2["contracts"]}, {d2["no_contract"]}, {I["none"]})')
check(I['main']['debitors']['10002']['newest'] == '40012', 'Samme forslag som kladden')
I2 = kundekort.quote_debitors(db, [{'instance': '295601', 'serial': ''}], debitor='10001')
check(I2['main']['debitors'].get('10001', {}).get('newest') == '40020', 'Feltet Debitor nr. (10001, uden egne linjer i tilbuddet) får sit forslag')
I3 = kundekort.quote_debitors(db, [{'instance': '', 'serial': 'HB295611'}])
check(I3['main']['debitors']['10003']['blocked'] == 'Alle' and I3['main']['debitors']['10003']['newest'] == '40031', 'Spærret debitor i tilbuddet: forslag + Spærret-tekst (serienummer)')
w = kundekort.warning_text(I, '10002')
check(w == '', f'Bookingadvarslen (A3) er uændret: én debitor = ingen advarsel ({w!r})')

print('5) Intet gemmes, intet flyttes (krav 17, AFL-I295-16)')
before_log = q('SELECT COUNT(*) FROM activity_log')[0][0]   # efter de to kladdeoprettelser
check(q('SELECT debitor_no,kind,target_no FROM kk_links WHERE removed IS NULL ORDER BY debitor_no') == before_struct, 'Debitorstrukturen er uændret (spærret debitor flyttes ikke)')
for _ in range(3):
    baskets.detail(db, r1['target_id']); baskets.detail(db, r2['target_id'])
    kundekort.quote_debitors(db, [{'instance': '295611', 'serial': ''}], debitor='10003')
after_log = q('SELECT COUNT(*) FROM activity_log')[0][0]
check(after_log == before_log, f'Aflæsning af kladde og tilbud skriver intet i aktivitetsloggen ({after_log - before_log})')
check(q('SELECT COUNT(*) FROM quotes')[0][0] == 0, 'Ingen tilbud oprettet eller ændret')
check(journal_xml(QLINES) == J0, 'Navision-journalen er byte for byte den samme (krav 17)')

print()
if fails:
    print(f'{len(fails)} FEJL'); sys.exit(1)
print('ALLE #295 B2-TESTS OK')
