"""#66: QS-import – genkendelse, forhåndsvisning, sikker match, kildeprioritet, genimport, forældet forhåndsvisning,
rollback, flere perioder og at "Kun i QS" ikke påvirker målingerne. Uden server.
Kun opdigtede data (TESTKUNDE, Anna/Bo/Carl/Dorthe). Kør fra repo-roden: python tests/qs_test.py"""
import os, sys, io, json, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, baskets, qs, activity

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/qs_test.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
INST = lambda n: str(770100 + n)
SER = lambda n: 'FOCQ%04d' % n
END = {n: T + datetime.timedelta(days=60 + n) for n in range(1, 13)}
SERIAL = {n: SER(n) for n in range(1, 13)}
SERIAL[10] = 'FOCQDUP'; SERIAL[9] = 'FOCQDUP'   # to Cisco-linjer med samme serienummer + produkt

HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def dmy(d): return d.strftime('%d-%b-%Y')
def ccwr(ends):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, n in enumerate(sorted(ends)):
        row = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '7%07d' % n, 'Status': 'ACTIVE', 'End Date': dmy(ends[n]),
               'PAK/Serial Number': SERIAL[n], 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
               'End Customer ID': '881', 'End Customer Name': 'TESTKUNDE OMEGA A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
        ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
ccwr(END)

def pmc_import(owner1='Bo'):
    pmc.save_import(db, 'pmc.xlsx', [{'row_number': n, 'customer': 'TESTKUNDE OMEGA A/S', 'product': 'C9300-48P', 'serial': SERIAL[n], 'instance': INST(n),
                                      'service': 'SNT', 'expiry': END[n].strftime('%d-%m-%Y'), 'owner': owner1 if n == 1 else 'Bo', 'kam': 'Carl',
                                      'customer_status': {2: 'Booket'}.get(n, ''), 'comment': 'note %d' % n if n == 3 else '',
                                      'opportunity': str(100 * n), 'selection': 'Fravalgt' if n == 6 else 'Tilvalgt', 'offer': ''} for n in range(1, 7)], {}, {})
pmc_import()
renewal.rebuild(db, force=True)

# QS-filens overskrifter – præcis som i den verificerede QS-fil (A..AC). Ingen kundedata.
QS_HEADERS = list(qs.HEADERS.values())
def qrow(**kw):
    d = {h: '' for h in QS_HEADERS}
    d.update({'TableName': 'Service', '[D Item Name]': 'C9300-48P', 'D Service Level': 'SNT', 'Debitor Navn': 'TESTKUNDE OMEGA A/S',
              'Look-Up Customer Name': 'TESTKUNDE OMEGA A/S', 'Quantity': 1, '[Adjusted Opportunity]': 100})
    for k, v in kw.items():
        d[{'inst': 'InstansId', 'ser': 'SerieNummer', 'end': '[D Item End Date]', 'owner': 'Service Ansvarlig', 'kam': 'KAM',
           'offer': 'Tilbuds nr.', 'sel': 'Servicetilstand', 'prod': '[D Item Name]'}.get(k, k)] = v
    return d
def xdate(d):   # Excel-dato (tal), som Excel gemmer en rigtig dato
    return (d - datetime.date(1899, 12, 30)).days
def qs_file(rows, sheet='Sheet1', headers=None, extra_sheets=(), hidden=False):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True})
    for name, hdr in extra_sheets:
        ws = wb.add_worksheet(name); ws.write_row(0, 0, hdr)
    ws = wb.add_worksheet(sheet)
    if hidden: ws.hide()
    hdr = headers or QS_HEADERS
    ws.write_row(0, 0, hdr)
    for i, r in enumerate(rows):
        for j, h in enumerate(hdr):
            v = r.get(h, '')
            if isinstance(v, (int, float)): ws.write_number(1 + i, j, v)
            else: ws.write_string(1 + i, j, str(v))
    wb.close()
    return b.getvalue()

ROWS = [
    qrow(inst=INST(1), ser=SERIAL[1], end=xdate(END[1]), owner='Anna', kam='Dorthe', offer='T-1001', sel='Tilvalgt'),   # matchet, ny ansvarlig
    qrow(inst=INST(2), ser=SERIAL[2], end=END[2].strftime('%d-%m-%Y')),                                               # matchet, alt tomt (tekstdato)
    qrow(inst=INST(3), ser=SERIAL[3], end=xdate(END[3] + datetime.timedelta(days=400)), owner='Anna'),                 # anden periode
    qrow(inst=INST(4), ser=SERIAL[4], end='', owner='Anna'),                                                           # slutdato mangler
    qrow(ser=SERIAL[5], end=xdate(END[5])),                                                                            # kun serie + produkt
    qrow(inst=INST(6), ser=SERIAL[6], end=xdate(END[6]), sel='Tilvalgt'),                                              # Servicetilstand-konflikt
    qrow(inst='999999901', ser='FOCQNEW1', end=xdate(END[7]), owner='Anna', offer='T-7'),                              # ny licensinstans -> Kun i QS
    qrow(inst='999999902', ser=SERIAL[8], end=xdate(END[8]), owner='Anna'),                                            # serie kendt, instans ny
    qrow(ser='FOCQDUP', end=xdate(END[9])),                                                                            # tvetydigt (to Cisco-linjer)
    qrow(inst=INST(10), ser='FOCQDUP', end=xdate(END[10]), owner='Anna'),                                              # dublet med forskel …
    qrow(inst=INST(10), ser='FOCQDUP', end=xdate(END[10]), owner='Bo'),                                                # … gemmes ikke
    qrow(inst=INST(11), ser=SERIAL[11], end='31-02-2026x', owner='Anna'),                                              # ugyldig dato
    qrow(inst=INST(12), ser=SERIAL[12], end=xdate(END[12]), owner='Carl', sel='Fravalgt'),                            # ens dublet … (Fravalgt kun i QS)
    qrow(inst=INST(12), ser=SERIAL[12], end=xdate(END[12]), owner='Carl', sel='Fravalgt'),                            # … tælles som én
]
BLOB = qs_file(ROWS)

def search(**kw):
    a = {'q': 'TESTKUNDE OMEGA'}; a.update(kw)
    return renewal.search(db, a)
def rows():
    return {r['instance']: r for r in search()['rows']}
def ncount(sql, *a):
    with sqlite3.connect(db) as c: return c.execute(sql, a).fetchone()[0]
PROTECTED = ('pmc_rows', 'pmc_imports', 'pmc_edits', 'field_overrides', 'renewal_edits', 'baskets', 'basket_lines', 'period_history',
             'pmc_status_events', 'ccwr_lines')
def snap():
    out = {}
    with sqlite3.connect(db) as c:
        for t in PROTECTED:
            try: out[t] = c.execute(f'SELECT * FROM {t} ORDER BY rowid').fetchall()
            except sqlite3.OperationalError: out[t] = None
    return out
def nlog(action=None):
    return ncount('SELECT COUNT(*) FROM activity_log' + (' WHERE action=?' if action else ''), *([action] if action else []))

print('1) Genkendelse på indhold (faner og overskrifter), ikke filnavn:')
check(qs.detect(BLOB) == {'kind': 'qs', 'sheet': 'Sheet1'}, 'QS-filen (fanen Sheet1, 29 QS-overskrifter) genkendes som QS')
pmc_hdr = QS_HEADERS + ['Kommentar', 'Status på kunden']
check(qs.detect(qs_file([qrow(inst=INST(1))], sheet='Data', headers=pmc_hdr))['kind'] == 'pmc', 'Fanen Data med Kommentar/Status på kunden er et PMC-ark (læses som i dag)')
check(qs.detect(qs_file([qrow(inst=INST(1))], sheet='Data'))['kind'] == 'qs', 'QS-overskrifter på en fane med navnet Data (uden PMC-kolonnerne) er stadig QS')
check(qs.detect(qs_file([qrow(inst=INST(1))], sheet='Skjult', hidden=True, extra_sheets=[('Forside', ['Info'])])) == {'kind': 'qs', 'sheet': 'Skjult'},
      'En skjult QS-fane findes også')
check(qs.detect(qs_file([{}], sheet='Ark', headers=['Noget', 'Andet']))['kind'] == 'pmc', 'Ukendt fil sendes uændret til PMC-importen (dens egne fejl)')
try:
    pmc.import_pmc(qs_file([{}], sheet='Ark', headers=['Noget', 'Andet'])); check(False, 'Ukendt fil afvises af PMC-importen')
except ValueError as e: check('Data' in str(e), 'Ukendt fil afvises af PMC-importen: ' + str(e))
try:
    qs.detect(qs_file([qrow(inst=INST(1))], extra_sheets=[('Kopi', QS_HEADERS)])); check(False, 'To QS-faner afvises')
except ValueError as e: check('flere faner' in str(e), 'To QS-faner afvises med forklaring')
try:
    qs.parse(qs_file([])); check(False, 'Fil med kun overskrifter afvises')
except ValueError as e: check('kun overskrifter' in str(e), 'Fil med kun overskrifter afvises: ' + str(e))
recs, meta = qs.parse(BLOB)
check(len(recs) == len(ROWS) and meta['missing_columns'] == [] and meta['extra_columns'] == [], 'Alle 14 rækker og alle kolonner læses')
check(recs[0]['end_iso'] == END[1].isoformat() and recs[1]['end_iso'] == END[2].isoformat(), 'Excel-dato (tal) og tekstdato (dd-mm-åååå) læses ens')
check(recs[11]['errors'] and 'Ugyldig dato' in recs[11]['errors'][0], 'Ugyldig dato markeres som fejl i linjen')
check(all(r['debitor_name'] for r in recs) and 'debitor_no' not in qs.REQUIRED, 'Debitornummer kræves ikke (#185: læses og gemmes, når kolonnen findes)')

print('2) Forhåndsvisning – intet gemmes:')
# eksisterende arbejde, der skal bevares: en kurv og en manuel status
R0 = rows()
with sqlite3.connect(db) as c: pass
mv = baskets.move(db, {'source': 'overview', 'rids': [R0[INST(5)]['rid']], 'build': search()['build'], 'target': {'new': {'name': 'TESTKUNDE OMEGA kurv'}},
                       'remove_from': [], 'confirm': True}, 'Anna')
pid3 = R0[INST(3)]['pmc_id']; pmc.update_line(db, pid3, 'customer_status', 'Afventer kunden'); renewal.sync_pmc_row(db, pid3)
renewal.rebuild(db)
R0 = rows(); S0 = snap(); L0 = nlog(); M0 = search()
pv = qs.preview(db, BLOB, 'QS 19-10.xlsx', 'Anna')
C = pv['counts']
check(ncount('SELECT COUNT(*) FROM qs_lines') == 0 and ncount('SELECT COUNT(*) FROM qs_imports') == 0 and snap() == S0 and nlog() == L0,
      'Forhåndsvisningen skriver ikke i QS-lageret, PMC, status, kurve eller aktivitetsloggen')
check(C['new'] == 11 and C['changed'] == 0 and C['unchanged'] == 0, f"11 nye linjer (14 rækker – 2 forskellige dubletter – 1 ens dublet): {C['new']}")
check(C.get('matched') == 5, f"5 sikkert matchede (1, 2, 5 via serie+produkt, 6 og 12): {C.get('matched')}")
check(C.get('unmatched') == 1, f"1 Kun i QS (ny licensinstans): {C.get('unmatched')}")
check(C.get('period_other') == 1 and C.get('period_unknown') == 1, 'Anden fornyelsesperiode og manglende slutdato kræver afklaring')
check(C.get('ids_conflict') == 1, 'Nyt instansnummer med kendt serienummer: modstridende numre – ingen automatisk kobling')
check(C.get('ambiguous') == 1, 'Serienummer, der findes på to Cisco-linjer: tvetydigt')
check(C.get('invalid') == 1, 'Ugyldig dato: fejl i linjen')
check(C.get('duplicate_rows') == 2 and C.get('duplicate_same') == 1, 'Dubletter: 2 forskellige rækker gemmes ikke; ens dublet tælles som én')
check(C.get('owner_changes') == 2, f"Ansvarlig ændres for 2 linjer (1: Bo→Anna, 12: udledt→Carl): {C.get('owner_changes')}")
check(C.get('selection_conflicts') == 1 and pv['examples']['selection_conflicts'][0]['pmc'] == 'Fravalgt' and
      pv['examples']['selection_conflicts'][0]['qs'] == 'Tilvalgt' and pv['examples']['selection_conflicts'][0]['pmc_date'],
      'Servicetilstand-konflikt vises med begge værdier og PMC-importdato')
check(C.get('selection_qs_optout') == 1 and pv['examples']['selection_qs_optout'][0]['instance'] == INST(12),
      'Fravalgt i QS på en linje uden værdi i PMC-arket: vises som "kræver afklaring" (ikke som uenighed)')
check(C.get('kam_changes') == 1 and C.get('offer_changes') == 1, 'KAM- og tilbudsnr.-ændringer vises (linje 1)')

print('3) Bekræft – ét samlet trin med log:')
res = qs.confirm(db, pv['token'], 'Anna')
check(res['ok'] and ncount('SELECT COUNT(*) FROM qs_lines') == 11 and ncount('SELECT COUNT(*) FROM qs_imports') == 1, '11 QS-linjer og 1 import gemt')
check(nlog('import_qs') == 1, 'Én hændelse "QS-fil importeret" i aktivitetsloggen')
with sqlite3.connect(db) as c: det = c.execute("SELECT details FROM activity_log WHERE action='import_qs'").fetchone()[0]
check('TESTKUNDE' not in det and 'sha256' in det and 'Anna' not in det, 'Hændelsen indeholder antal og SHA-256 – ingen kundenavne eller ansvarlige')
check(snap() == S0, 'PMC-snapshot, rettelser, forrang, status, kurve, periodehistorik og Cisco-data er uændrede')
renewal.rebuild(db)
R1 = rows()
check(R1[INST(1)]['owner'] == 'Anna' and R1[INST(1)]['owner_src'] == 'QS', 'QS bestemmer den sikkert matchede linjes serviceansvarlige (Bo → Anna)')
check(R1[INST(2)]['owner'] == 'Bo' and R1[INST(2)]['owner_src'] == 'PMC', 'Tom QS-celle ændrer ikke ansvarlig')
check(R1[INST(2)]['customer_status'] == 'Booket', 'Booket bevares')
check(R1[INST(3)]['owner'] == 'Bo' and R1[INST(3)]['customer_status'] == 'Afventer kunden', 'Anden periode: intet ændres (ansvarlig og manuel status bevaret)')
check(R1[INST(4)]['owner'] == 'Bo', 'Manglende slutdato: ansvarlig ændres ikke')
check(R1[INST(6)]['nav'] == 'Fravalgt' and R1[INST(6)]['status_cat_key'] == R0[INST(6)]['status_cat_key'], 'PMC-arkets Fravalgt vinder ved konflikt (uændret kategori)')
check(R1[INST(8)]['owner'] == R0[INST(8)]['owner'] and R1[INST(8)]['owner_src'] != 'QS', 'Modstridende numre: ingen ændring på Cisco-linjen')
check(R1[INST(12)]['owner'] == 'Carl' and R1[INST(12)]['owner_src'] == 'QS', 'QS-ansvarlig på en linje, der ikke er i PMC-arket')
check(R1[INST(12)]['nav'] == '' and R1[INST(12)]['status_cat_key'] == R0[INST(12)]['status_cat_key'], 'Fravalgt kun i QS bruges ikke: linjen er ikke Fravalgt')
check(all(R1[k]['status_cat_key'] == R0[k]['status_cat_key'] and R1[k]['customer_status'] == R0[k]['customer_status'] for k in R0),
      'Ingen linje skifter status eller statuskategori (QS-tilbudsnr. giver ikke "Tilbud sendt" eller I gang)')
check(R1[INST(1)]['derived_status'] == '' and R1[INST(1)].get('treatment', '') == R0[INST(1)].get('treatment', ''), 'QS-tilbudsnr. T-1001 giver ingen afledt status eller behandling')
check(R1[INST(5)]['treatment'] == 'I gentegningskladde' and [b['number'] for b in R1[INST(5)]['baskets']] == ['GK-00001'], 'Kurven og dens linje er uændrede')
M1 = search()
OWN = ('owner_konto', 'owner_koncern', 'owner_kartotek', 'unassigned')
check(M1['total'] == M0['total'] and M1['value'] == M0['value'] and {k: v for k, v in M1['cards'].items() if k not in OWN} == {k: v for k, v in M0['cards'].items() if k not in OWN},
      'Kun i QS påvirker hverken antal, værdi eller kort i Fornyelsesoverblikket')
check(M1['cards']['owner_konto'] == M0['cards']['owner_konto'] - 1, 'Eneste ændring: linje 12 har nu ansvarlig fra QS i stedet for "Samme Cisco-konto"')
check(not search(q='999999901')['rows'], 'Linjen "Kun i QS" er ikke i Fornyelsesoverblikket')
with sqlite3.connect(db) as c: km = qs.kam_map(c)
check(km.get('I:' + INST(1)) == 'Dorthe' and 'I:' + INST(2) not in km, 'KAM fra QS for linje 1; tom QS-KAM på linje 2 giver ingen QS-værdi (PMC bruges)')
li = qs.line_info(db, R1[INST(1)]['ident'])['qs']
check(li and li['offer'] == 'T-1001' and li['owner'] == 'Anna' and li['imported'], 'Linjedetaljen viser QS-tilbudsnr., ansvarlig og importdato')
check(qs.line_info(db, R1[INST(3)]['ident'])['qs'] is None, 'Usikker linje (anden periode) viser ingen QS-oplysninger på Cisco-linjen')
ov = qs.overview(db, 'unmatched')
check(ov['total'] == 1 and ov['rows'][0]['instance'] == '999999901' and ov['rows'][0]['state_label'] == 'Kun i QS – ikke afstemt', 'Oversigten viser "Kun i QS – ikke afstemt"')
ov = qs.overview(db, 'review')
check(ov['total'] == 5 and ov['counts']['review'] == 5, f"Kræver afklaring: 5 linjer: {ov['total']}")
ov = qs.overview(db, 'selection')
sc = {r['instance']: r for r in ov['rows']}
check(ov['total'] == 2 and sc[INST(6)]['selection_conflict'] == 'conflict' and sc[INST(6)]['pmc_selection'] == 'Fravalgt' and sc[INST(6)]['selection'] == 'Tilvalgt'
      and sc[INST(6)]['qs_date'] and sc[INST(6)]['pmc_date'] and sc[INST(12)]['selection_conflict'] == 'qs_optout',
      'Servicetilstand: uenighed (begge værdier og importdatoer) og Fravalgt kun i QS vises hver for sig')

print('4) Genimport af samme fil – ingen dubletter, ingen ændringer:')
pv2 = qs.preview(db, BLOB, 'QS 19-10.xlsx', 'Anna')
check(pv2['counts']['new'] == 0 and pv2['counts']['changed'] == 0 and pv2['counts']['unchanged'] == 11 and pv2['same_file_imported'],
      'Samme fil: 0 nye, 0 ændrede, 11 uændrede, og der vises, at filen er indlæst før')
qs.confirm(db, pv2['token'], 'Anna')
check(ncount('SELECT COUNT(*) FROM qs_lines') == 11 and ncount('SELECT COUNT(*) FROM qs_field_log') == 0, 'Stadig 11 QS-linjer og ingen feltændringer')

print('5) Ny QS-fil: tom celle sletter ikke, tilbudsnr. kan spores:')
ROWS2 = [dict(r) for r in ROWS]
ROWS2[0] = qrow(inst=INST(1), ser=SERIAL[1], end=xdate(END[1]), owner='', kam='', offer='T-1002', sel='')
pv3 = qs.preview(db, qs_file(ROWS2), 'QS 26-10.xlsx', 'Anna')
check(pv3['counts']['changed'] == 1 and pv3['counts']['new'] == 0, 'Én ændret linje')
ch = pv3['examples']['changed'][0]['changes']
check([x['field'] for x in ch] == ['Tilbuds nr.'] and ch[0]['old'] == 'T-1001' and ch[0]['new'] == 'T-1002', 'Kun tilbudsnr. ændres (tomme celler tæller ikke)')
qs.confirm(db, pv3['token'], 'Anna'); renewal.rebuild(db)
R2 = rows()
check(R2[INST(1)]['owner'] == 'Anna' and R2[INST(1)]['owner_src'] == 'QS', 'Tom QS-ansvarlig sletter ikke den gemte QS-ansvarlige')
li = qs.line_info(db, R2[INST(1)]['ident'])['qs']
check(li['offer'] == 'T-1002' and li['kam'] == 'Dorthe' and any(h['old'] == 'T-1001' and h['new'] == 'T-1002' for h in li['history']),
      'Tidligere QS-tilbudsnr. T-1001 kan spores i historikken; KAM bevaret')
try:
    with sqlite3.connect(db) as c: c.execute('DELETE FROM qs_field_log')
    check(False, 'QS-historikken kan ikke slettes')
except sqlite3.DatabaseError: check(True, 'QS-historikken kan ikke slettes')
try:
    with sqlite3.connect(db) as c: c.execute('DELETE FROM qs_lines')
    check(False, 'QS-linjer kan ikke slettes')
except sqlite3.DatabaseError: check(True, 'QS-linjer kan ikke slettes')

print('6) Forældet forhåndsvisning skriver aldrig:')
pv4 = qs.preview(db, qs_file(ROWS), 'QS 27-10.xlsx', 'Anna')
pmc_import(owner1='Bo')   # nyt PMC-ark efter forhåndsvisningen
n_imp, n_lines, n_log = ncount('SELECT COUNT(*) FROM qs_imports'), ncount('SELECT COUNT(*) FROM qs_field_log'), nlog()
try:
    qs.confirm(db, pv4['token'], 'Anna'); check(False, 'Bekræftelse efter nyt PMC-ark afvises')
except qs.Stale: check(True, 'Bekræftelse efter nyt PMC-ark afvises (forældet forhåndsvisning)')
check(ncount('SELECT COUNT(*) FROM qs_imports') == n_imp and ncount('SELECT COUNT(*) FROM qs_field_log') == n_lines and nlog() == n_log, 'Intet er skrevet')
pa = qs.preview(db, qs_file(ROWS), 'a.xlsx', 'Anna'); pb = qs.preview(db, qs_file(ROWS2), 'b.xlsx', 'Bo')
qs.confirm(db, pb['token'], 'Bo')
try:
    qs.confirm(db, pa['token'], 'Anna'); check(False, 'To forhåndsvisninger: den ældste afvises efter den første import')
except qs.Stale: check(True, 'To forhåndsvisninger: den anden afvises, når den første er gemt')
try:
    qs.confirm(db, 'findes-ikke', 'Anna'); check(False, 'Ukendt forhåndsvisning afvises')
except ValueError as e: check('findes ikke' in str(e), 'Ukendt forhåndsvisning afvises')

print('7) Rollback ved fejl midt i skrivningen:')
pv5 = qs.preview(db, qs_file(ROWS), 'QS 28-10.xlsx', 'Anna')
before = (ncount('SELECT COUNT(*) FROM qs_imports'), ncount('SELECT COUNT(*) FROM qs_field_log'), nlog())
with sqlite3.connect(db) as c: lines_before = c.execute('SELECT * FROM qs_lines ORDER BY id').fetchall()
try:
    qs.confirm(db, pv5['token'], 'Anna', _fail_after=3); check(False, 'Testfejl')
except RuntimeError: pass
with sqlite3.connect(db) as c: lines_after = c.execute('SELECT * FROM qs_lines ORDER BY id').fetchall()
check((ncount('SELECT COUNT(*) FROM qs_imports'), ncount('SELECT COUNT(*) FROM qs_field_log'), nlog()) == before and lines_after == lines_before,
      'Fejl midt i importen: alt rulles tilbage (linjer, import, historik, log)')
r = qs.confirm(db, pv5['token'], 'Anna')
check(r['ok'], 'Samme forhåndsvisning kan bekræftes, når fejlen er væk')

print('8) PMC-ark efter QS – rækkefølgen er ligegyldig:')
pmc_import(owner1='Carl'); renewal.rebuild(db)
R3 = rows()
check(R3[INST(1)]['owner'] == 'Anna' and R3[INST(1)]['owner_src'] == 'QS', 'Nyt PMC-ark efter QS: QS-ansvarlig på linje 1 bevares')
check(ncount('SELECT COUNT(*) FROM qs_lines') == 11, 'PMC-importen rører ikke QS-lageret')
check(R3[INST(2)]['owner'] == 'Bo' and R3[INST(2)]['customer_status'] == 'Booket', 'Øvrige linjer følger PMC-arket som hidtil')

print('9) Ny fornyelse hos Cisco og licens med nyt instansnummer:')
END2 = dict(END); END2[1] = END[1] + datetime.timedelta(days=365)
ccwr(END2); renewal.rebuild(db)
R4 = rows()
check(R4[INST(1)]['owner_src'] != 'QS', 'Cisco viser ny fornyelse: den gamle QS-linje gælder ikke den nye periode')
ROWS3 = [dict(r) for r in ROWS2]
ROWS3[0] = qrow(inst=INST(1), ser=SERIAL[1], end=xdate(END2[1]), owner='Dorthe', offer='T-2001')
pv6 = qs.preview(db, qs_file(ROWS3), 'QS ny periode.xlsx', 'Anna')
check(pv6['counts']['new'] == 1, 'QS-linjen for den nye fornyelse er en ny linje (den gamle bevares)')
qs.confirm(db, pv6['token'], 'Anna'); renewal.rebuild(db)
R5 = rows()
check(R5[INST(1)]['owner'] == 'Dorthe' and R5[INST(1)]['owner_src'] == 'QS' and ncount('SELECT COUNT(*) FROM qs_lines WHERE instance=?', INST(1)) == 2,
      'Ny periode: ny QS-ansvarlig; begge perioders QS-linjer er gemt')
check(R5[INST(7)]['owner_src'] != 'QS' and ncount("SELECT COUNT(*) FROM qs_lines WHERE instance='999999901'") == 1,
      'Licens med nyt instansnummer: gammel Cisco-linje uændret, den nye vises fortsat som Kun i QS (én linje, ingen dublet)')

print('10) Gennemgang af PR #69 – modstridende numre og KAM bundet til den matchede linje:')
import kam as kam_mod, ea_engine
# Ren enhedstest af reglerne
IX = qs.Index([{'ident': 'I:1', 'instance': '1', 'serial': '', 'product': 'PROD-A', 'end_iso': '2027-01-01'},
               {'ident': 'I:2', 'instance': '2', 'serial': 'SER-B', 'product': 'PROD-B', 'end_iso': '2027-01-01'},
               {'ident': 'I:3', 'instance': '3', 'serial': 'SHARED', 'product': 'PROD-C', 'end_iso': '2027-01-01'},
               {'ident': 'I:4', 'instance': '4', 'serial': 'SHARED', 'product': 'PROD-C', 'end_iso': '2027-01-01'},
               {'ident': 'I:5', 'instance': '5', 'serial': 'SER-E', 'product': 'PROD-E', 'end_iso': '2027-01-01'},
               {'ident': 'I:5', 'instance': '5', 'serial': 'SER-F', 'product': 'PROD-F', 'end_iso': '2027-01-01'}])
def cl(**kw): return qs.classify(dict({'end_iso': '2027-01-01', 'errors': [], 'serial': '', 'product': ''}, **kw), IX)[0]
check(cl(instance='1', serial='SER-B', product='PROD-B') == 'ids_conflict', 'Instans → A (uden serienummer), serie+produkt → B: konflikt, ingen berigelse')
check(qs.classify({'instance': '1', 'serial': 'SER-B', 'product': 'PROD-B', 'end_iso': '2027-01-01', 'errors': []}, IX)[1] == '', 'Konflikten peger ikke på nogen Cisco-linje')
check(cl(instance='1', serial='SER-NY', product='PROD-A') == 'matched', 'Instans → A uden serienummer; ukendt serienummer er ingen modstrid')
check(cl(instance='3', serial='SHARED', product='PROD-C') == 'matched', 'Serienummer, der deles af to instanser, men passer på instansens linje: matchet')
check(cl(instance='2', serial='SER-X', product='PROD-B') == 'ids_conflict', 'Instans → B, men et andet serienummer end Ciscos: konflikt')
check(cl(instance='5', serial='SER-E', product='PROD-E') == 'ambiguous', 'Tvetydig instans omgås ikke via serie+produkt (ingen fallback)')
check(qs.kam_lookup({'I:3': 'Dorthe'}, '4', 'SHARED', 'PROD-C') == '' and qs.kam_lookup({'I:3': 'Dorthe'}, '3', 'SHARED', 'PROD-C') == 'Dorthe',
      'kam_lookup: delt serienummer giver ikke KAM til den anden instans')

# Hele vejen: ny database med to instanser med samme serienummer og kun ét sikkert QS-match
db2 = os.path.abspath('tdb/qs_test2.db')
for x in (db2, db2 + '-wal', db2 + '-shm', db2 + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db2); app.init(); db = db2
E2 = T + datetime.timedelta(days=90)
L2 = [('880001', 'SHARED9', 'C9300-48P', 'K1'), ('880002', 'SHARED9', 'C9300-48P', 'K2'), ('880003', '', 'PROD-A', 'K3'), ('880004', 'SER-B9', 'PROD-B', 'K4'),
      ('880005', 'SER-E9', 'PROD-E', 'K5'), ('880005', 'SER-F9', 'PROD-F', 'K6'), ('880006', '', 'PROD-G', 'K7'), ('880007', 'SER-H9', 'PROD-H', 'K8')]
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, (ins, ser, prod, k) in enumerate(L2):
    row = {'Product /Offer Name': prod, 'Subscription ID/Contract Number': k, 'Status': 'ACTIVE', 'End Date': dmy(E2), 'PAK/Serial Number': ser,
           'Instance Number': ins, 'Service SKU': 'CON-SNT-X', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '77001',
           'End Customer Name': 'TESTKUNDE SIGMA A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
    ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
wb.close()
p_ = ccwr_lines.preview(db, b.getvalue(), 'svc2.xlsx'); ccwr_lines.confirm(db, p_['token'], 'svc2.xlsx', '', 'service')
pmc.save_import(db, 'pmc2.xlsx', [{'row_number': 2, 'customer': 'TESTKUNDE SIGMA A/S', 'product': 'C9300-48P', 'serial': 'SHARED9', 'instance': '880002',
                                   'service': 'SNT', 'expiry': E2.strftime('%d-%m-%Y'), 'owner': 'Bo', 'kam': 'Carl', 'customer_status': '', 'comment': '',
                                   'opportunity': '100', 'selection': 'Tilvalgt', 'offer': ''}], {}, {})
renewal.rebuild(db, force=True)
Q2 = [qrow(inst='880001', ser='SHARED9', prod='C9300-48P', end=xdate(E2), owner='Anna', kam='Dorthe'),   # sikkert match
      qrow(inst='880003', ser='SER-B9', prod='PROD-B', end=xdate(E2), owner='Anna', kam='Dorthe'),       # instans → C, serie+produkt → D
      qrow(inst='880005', ser='SER-E9', prod='PROD-E', end=xdate(E2), owner='Anna', kam='Dorthe'),       # tvetydig instans
      qrow(inst='880007', ser='SER-X9', prod='PROD-H', end=xdate(E2), owner='Anna', kam='Dorthe')]       # anden serie end Cisco
pv7 = qs.preview(db, qs_file(Q2), 'QS sigma.xlsx', 'Anna')
c7 = pv7['counts']
check(c7['matched'] == 1 and c7['ids_conflict'] == 2 and c7['ambiguous'] == 1, f"1 matchet, 2 modstridende, 1 tvetydig: {c7['matched']}/{c7['ids_conflict']}/{c7['ambiguous']}")
qs.confirm(db, pv7['token'], 'Anna'); renewal.rebuild(db)
RR = {}
for r_ in renewal.search(db, {'q': 'TESTKUNDE SIGMA'})['rows']: RR.setdefault(r_['instance'], []).append(r_)
check(RR['880001'][0]['owner_src'] == 'QS' and RR['880001'][0]['owner'] == 'Anna', 'Linjen med sikkert match får QS-ansvarlig')
check(all(r_['owner_src'] != 'QS' for k_ in ('880002', '880003', '880004', '880005', '880007') for r_ in RR[k_]),
      'Ingen anden linje får QS-ansvarlig (delt serienummer, modstrid, tvetydig instans)')
with sqlite3.connect(db) as c: km2 = qs.kam_map(c)
check(km2 == {'I:880001': 'Dorthe'}, f'QS-KAM er kun bundet til den matchede linje: {km2}')
KL = {r_['instance']: r_ for r_ in kam_mod._lines(db, 'EC:77001')}
check(KL['880001']['qs_kam'] == 'Dorthe' and KL['880002']['qs_kam'] == '' and KL['880003']['qs_kam'] == '' and KL['880004']['qs_kam'] == '',
      'KAM-pakken: QS-KAM kun på den matchede instans – ikke på instansen med samme serienummer')
check(KL['880002']['pmc'] and KL['880002']['pmc'][1].get('kam') == 'Carl', 'KAM-pakken: den anden instans beholder PMC-arkets KAM')
G = next(g for g in ea_engine.analyse(db) if 'SIGMA' in g['customer'])
check('Dorthe' in G['kam'] and 'Carl' in G['kam'], f"EA Finder: QS-KAM tæller én linje, PMC-KAM den anden (ingen spredning via serienummer): {G['kam']}")
print('\n' + ('ALLE QS-TESTS OK' if not fails else f'{len(fails)} FEJL'))
sys.exit(1 if fails else 0)
