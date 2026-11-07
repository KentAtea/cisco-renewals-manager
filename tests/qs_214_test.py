"""#214 (v1.46.0): QS-listen under Fornyelsesoverblik – serverdelen (qs.list_lines / qs.list_values).
Kontrollerer: matchtilstand for alle tilstande i qs.STATE_LABELS + uenighed med PMC (conflict, qs_optout) med mærke og
forklaring, nøgletal = antal i listen med samme filter, de fire tilstande giver tilsammen QS-linjer, gammel fil (uden Debitor
Nummer) og ny fil med flyttede kolonner, Debitor Nummer som tekst med indledende nuller (vises, søges, filtreres, sorteres),
gentagen import af samme fil, Kun i QS tæller ikke i Fornyelsesoverblikket, ingen kobling på kundenavn/debitornummer/produkt
alene, søgning/Matchtilstand/Slutdato/kolonnefiltre/sortering/sideskift og at aflæsning ikke skriver noget i databasen.
Uden server. Kun opdigtede data (TESTKUNDE …). Kør fra repo-roden: python tests/qs_214_test.py"""
import os, sys, io, json, sqlite3, datetime, hashlib
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, qs, users

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/qs_214_test.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
INST = lambda n: str(214100 + n)
SER = lambda n: 'FOCQ%04d' % n
END = {n: T + datetime.timedelta(days=20 + 10 * n) for n in range(1, 9)}
CUST = 'TESTKUNDE TAU A/S'

HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(sorted(END)):
    row = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9%07d' % n, 'Status': 'ACTIVE',
           'End Date': END[n].strftime('%d-%b-%Y'), 'PAK/Serial Number': SER(n), 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300',
           'Service Level/Offer Type': 'SNT', 'End Customer ID': '214', 'End Customer Name': CUST, 'Item Type': 'CHASSIS',
           'Major/Minor': 'Major', 'Quantity': '1'}
    ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
wb.close()
p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
# PMC-arket: Servicetilstand Tilvalgt – undtagen linje 2 (tom), så QS' Fravalgt dér er "Fravalgt kun i QS"
pmc.save_import(db, 'pmc.xlsx', [{'row_number': n, 'customer': CUST, 'product': 'C9300-48P', 'serial': SER(n), 'instance': INST(n), 'service': 'SNT',
                                  'expiry': END[n].strftime('%d-%m-%Y'), 'owner': 'Bo', 'kam': 'Carl', 'customer_status': '', 'comment': '',
                                  'opportunity': '100', 'selection': '' if n == 2 else 'Tilvalgt', 'offer': ''} for n in sorted(END)], {}, {})
renewal.rebuild(db, force=True)
def rr(sql, *a):
    with sqlite3.connect(db) as c: return c.execute(sql, a).fetchall()
before_rows = rr("SELECT ident,src,end_iso FROM renewal_rows ORDER BY ident")

NEW = list(qs.HEADERS.values())
OLD = [h for h in NEW if h != 'Debitor Nummer']
def xd(d): return (d - datetime.date(1899, 12, 30)).days
def q(n, **kw):
    d = {'TableName': 'Service', '[D Item Name]': 'C9300-48P', 'D Service Level': 'SNT', 'Debitor Navn': CUST, 'Look-Up Customer Name': CUST,
         'InstansId': INST(n), 'SerieNummer': SER(n), '[D Item End Date]': xd(END[n]) if n in END else xd(T + datetime.timedelta(days=40)),
         'Service Ansvarlig': 'Anna', 'KAM': 'Carl', 'Servicetilstand': 'Tilvalgt', 'Tilbuds nr.': 'QS-%d' % n, 'Quantity': 1}
    d.update(kw); return d
ROWS = [
    q(1, Servicetilstand='Fravalgt', **{'Debitor Nummer': '12345'}),            # uenig med PMC (conflict)
    q(2, Servicetilstand='Fravalgt', **{'Debitor Nummer': '0099'}),             # Fravalgt kun i QS (qs_optout)
    q(3, **{'Debitor Nummer': '0012345'}),                                       # sikkert matchet
    q(4), q(4, InstansId='', **{'Tilbuds nr.': 'QS-4b'}),                         # to QS-linjer på samme Cisco-linje (ambiguous)
    q(5, **{'[D Item End Date]': xd(END[5] + datetime.timedelta(days=200))}),    # anden fornyelsesperiode
    q(6, SerieNummer='FOCQ9999'),                                               # modstridende instans-/serienummer
    q(7, **{'[D Item End Date]': ''}),                                           # slutdato mangler
    q(8, **{'[D Item Begin Date]': 'ikke en dato'}),                             # fejl i linjen
    q(91, InstansId='214991', SerieNummer='FOCQ0991'),                           # kun i QS (samme kunde og produkt – må ikke matche)
    q(92, InstansId='', SerieNummer='FOCQ0992', **{'Debitor Nummer': '0012345'}),  # kun i QS (samme debitornummer – må ikke matche)
]
def qs_file(rows, headers):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Sheet1'); ws.write_row(0, 0, headers)
    for i, r in enumerate(rows):
        for j, h in enumerate(headers):
            v = r.get(h, '')
            ws.write_number(1 + i, j, v) if isinstance(v, (int, float)) else ws.write_string(1 + i, j, str(v))
    wb.close(); return b.getvalue()
def imp(blob):
    p = qs.preview(db, blob, 'qs.xlsx', 'Anna'); return qs.confirm(db, p['token'], 'Anna')
def L(**a): return qs.list_lines(db, {k: (json.dumps(v) if k == 'cf' else v) for k, v in a.items()})
def by_inst(d): return {(r['instance'] or r['serial']) + ('/' + r['offer'] if r['offer'] == 'QS-4b' else ''): r for r in d['rows']}

print('0) Ingen QS-fil:')
d = L()
check(d['import'] is None and d['rows'] == [] and d['total'] == 0, 'Uden QS-import: ingen linjer og ingen import')
check(d['cisco'] is True, 'Ciscos data er registreret som importeret')

print('1) Gammel QS-fil uden Debitor Nummer:')
imp(qs_file(ROWS, OLD))
d = L()
st = d['stats']
check(st['lines'] == 11 and d['total'] == 11, f'11 QS-linjer i listen ({st["lines"]}/{d["total"]})')
check((st['conflict'], st['review'], st['unmatched'], st['matched']) == (2, 6, 2, 1),
      f'Nøgletal: Uenig med PMC 2 · Kræver afklaring 6 · Kun i QS 2 · Sikkert matchet 1 ({st})')
check(st['conflict'] + st['review'] + st['unmatched'] + st['matched'] == st['lines'], 'De fire tilstande giver tilsammen QS-linjer')
check(all(r['debitor_no'] == '' for r in d['rows']), 'Gammel fil: Debitor Nummer er tom')
check([r['match'] for r in d['rows']] == sorted([r['match'] for r in d['rows']], key=qs.MATCH_ORDER.index),
      'Standardrækkefølge: Uenig med PMC → Kræver afklaring → Kun i QS → Sikkert matchet')

print('2) Ny QS-fil med Debitor Nummer og flyttede kolonner:')
imp(qs_file(ROWS, list(reversed(NEW))))
d = L(); R = by_inst(d)
check(d['stats'] == st, f'Samme nøgletal med flyttede kolonner ({d["stats"]})')
exp = {INST(1): ('conflict', 'Servicetilstand: QS Fravalgt'), INST(2): ('conflict', 'QS siger Fravalgt, PMC-arket er tomt'),
       INST(3): ('matched', 'Koblet til Ciscos linje'), INST(4): ('review', 'To QS-linjer peger på samme Cisco-linje'),
       SER(4) + '/QS-4b': ('review', 'To QS-linjer peger på samme Cisco-linje'), INST(5): ('review', 'Senere fornyelse (Service): QS'),   # #253 designspec 9 (TableName i parentes)
       INST(6): ('review', 'Instans- og serienummer passer ikke sammen'), INST(7): ('review', 'Slutdato mangler'),
       INST(8): ('review', 'Fejl i linjen: ugyldig dato i [D Item Begin Date]'), '214991': ('unmatched', 'Instansnummeret findes ikke'),
       'FOCQ0992': ('unmatched', 'Serienummer + produkt findes ikke')}
for k, (m, txt) in exp.items():
    r = R.get(k)
    check(r is not None and r['match'] == m and txt in r['note'] and r['match_label'] == qs.MATCH_LABELS[m], f'{k}: {qs.MATCH_LABELS[m]} – "{txt}" ({r and (r["match"], r["note"])})')
check(R[INST(1)]['state'] == 'matched' and 'PMC Tilvalgt' in R[INST(1)]['note'] and 'PMC-arket gælder' in R[INST(1)]['note'], 'Uenighed viser begge værdier og at PMC-arket gælder')
check(R[INST(4)]['state'] == 'ambiguous' and R[INST(5)]['state'] == 'period_other' and R[INST(6)]['state'] == 'ids_conflict'
      and R[INST(7)]['state'] == 'period_unknown' and R[INST(8)]['state'] == 'invalid', 'Alle tilstande i qs.STATE_LABELS er dækket')
for k in ('214991', 'FOCQ0992', INST(4), INST(5)):
    check('Tæller ikke med.' in R[k]['note'], f'{k}: "Tæller ikke med." står i forklaringen')
check(R[INST(3)]['debitor_no'] == '0012345' and R[INST(2)]['debitor_no'] == '0099', 'Debitor Nummer vises som tekst med indledende nuller')
check(R[INST(3)]['customer'] == CUST and R[INST(3)]['d_item_end'] == END[3].isoformat(), 'Kunde = Debitor Navn; Slut som dato (ÅÅÅÅ-MM-DD)')
check('sum' not in json.dumps(d['stats']), 'Ingen beløb eller summer i nøgletallene')

print('3) Ingen kobling på kundenavn, debitornummer eller produkt alene – Kun i QS tæller ikke:')
after_rows = rr("SELECT ident,src,end_iso FROM renewal_rows ORDER BY ident")
check(after_rows == before_rows, f'Fornyelsesoverblikkets linjer er de samme før og efter QS-importen ({len(before_rows)})')
check(not rr("SELECT 1 FROM renewal_rows WHERE instance IN ('214991') OR serial IN ('FOCQ0991','FOCQ0992')"), 'Kun i QS-linjerne er ikke i Fornyelsesoverblikket')
qsids = {r[0] for r in rr("SELECT qs_id FROM renewal_rows WHERE qs_id IS NOT NULL")}
check(qsids == {R[INST(1)]['qs_id'], R[INST(2)]['qs_id'], R[INST(3)]['qs_id']}, f'Kun sikkert matchede QS-linjer er koblet til Cisco-linjer ({len(qsids)})')

print('4) Søgning, Matchtilstand, Slutdato, kolonnefiltre, sortering og værdier:')
check(L(q='0012345')['total'] == 2 and L(q='0012')['total'] == 2 and L(q='12345')['total'] == 3, 'Søgning finder Debitor Nummer som tekst ("0012" finder kun de to med nuller)')
check(L(q='qs-4b')['total'] == 1 and L(q='214991')['total'] == 1, 'Søgning i tilbudsnr. og instans (store/små bogstaver er ens)')
for m, n in (('conflict', 2), ('review', 6), ('unmatched', 2), ('matched', 1)):
    check(L(match=m)['total'] == n == st[m], f'Matchtilstand {qs.MATCH_LABELS[m]}: {n} linjer = nøgletallet')
check(L(match='unmatched', q='TESTKUNDE')['stats'] == st, 'Nøgletallene følger ikke søgning og filtre')
check(L(cf={'debitor_no': {'in': ['0012345']}})['total'] == 2 and L(cf={'debitor_no': {'in': ['12345']}})['total'] == 1,
      '"0012345" og "12345" er forskellige værdier i kolonnefilteret')
check(L(cf={'debitor_no': {'contains': '0012'}})['total'] == 2, 'Kolonnefilter "indeholder 0012" finder numrene med nuller')
s = [r['debitor_no'] for r in L(sort='debitor_no')['rows']]
check(s[:3] == ['0012345', '0012345', '0099'] and s.index('12345') > s.index('0099') and s[-1] == '', f'Debitor Nummer sorteres som tekst, tomme sidst ({s[:4]})')
check(L(cf={'match': {'in': ['Kun i QS']}})['total'] == 2, 'Kolonnefilter på Matchtilstand bruger de danske navne')
v = qs.list_values(db, {'col': 'match'})
check([x['v'] for x in v['values']] == ['Uenig med PMC', 'Kræver afklaring', 'Kun i QS', 'Sikkert matchet'] and [x['n'] for x in v['values']] == [2, 6, 2, 1],
      f'Værdier for Matchtilstand i vigtighedsorden med antal ({v["values"]})')
v = qs.list_values(db, {'col': 'debitor_no', 'match': 'unmatched'})
check({x['v']: x['n'] for x in v['values']} == {'0012345': 1, '': 1}, f'Værdierne følger de øvrige filtre ({v["values"]})')
v = qs.list_values(db, {'col': 'customer', 'cf': json.dumps({'customer': {'in': ['x']}})})
check(v['values'] == [{'v': CUST, 'n': 11}], 'Kolonnens eget filter indgår ikke i dens værdier')
try: qs.list_values(db, {'col': 'raw'}); check(False, 'Ukendt kolonne afvises')
except ValueError: check(True, 'Ukendt kolonne afvises')
check(L(cf={'customer': {'in': [CUST]}})['total'] == 11 and L(cf={'customer': {'in': ['TESTKUNDE ANDEN']}})['total'] == 0, 'Firmafilteret (Kunde) afgrænser listen')
check(L(expiry='30')['total'] == len([r for r in L()['rows'] if r['d_item_end'] and r['d_item_end'] <= (T + datetime.timedelta(days=30)).isoformat() and r['d_item_end'] >= T.isoformat()]),
      'Slutdato "inden 30 dage" følger QS-slutdatoen')
e = [r['d_item_end'] for r in L(sort='d_item_end', dir='desc')['rows'] if r['d_item_end']]
check(e == sorted(e, reverse=True), 'Slut sorteres som dato (faldende)')
ms = [r['match'] for r in L(sort='match', dir='desc')['rows']]
check(ms[0] == 'matched' and ms[-1] == 'conflict', 'Matchtilstand sorteres efter vigtighed (begge veje)')
check(L(offset='50')['offset'] == 0 and L(offset='x')['offset'] == 0, 'Sideskift ud over listen giver første side')

print('5) Gentagen import og aflæsning skriver intet:')
NEWFILE = qs_file(ROWS, list(reversed(NEW)))
n_lines = rr('SELECT COUNT(*) FROM qs_lines')[0][0]
key = lambda d: [(r['instance'], r['serial'], r['match'], r['note'], r['debitor_no']) for r in d['rows']]
before = L()
imp(NEWFILE)
again = L()
check(rr('SELECT COUNT(*) FROM qs_lines')[0][0] == n_lines and key(again) == key(before) and again['stats'] == before['stats'],
      'Gentagen import af samme fil: samme liste og tal')
renewal.rebuild(db)
def snap():
    with sqlite3.connect(db) as c: return hashlib.sha256('\n'.join(c.iterdump()).encode()).hexdigest(), c.execute('SELECT COUNT(*) FROM activity_log').fetchone()[0]
s0 = snap()
for a in ({}, {'q': 'TESTKUNDE'}, {'match': 'review', 'sort': 'debitor_no', 'dir': 'desc'}, {'expiry': 'expired'}):
    L(**a)
qs.list_values(db, {'col': 'debitor_no'}); qs.list_values(db, {'col': 'match'})
check(snap() == s0, 'Åbning, søgning, filtre, sortering og værdier ændrer intet i databasen (heller ikke aktivitetsloggen)')
check(rr("SELECT COUNT(*) FROM renewal_edits")[0][0] == 0 and rr("SELECT COUNT(*) FROM period_history")[0][0] == 0,
      'Ingen status, kommentar eller historik er skrevet')

print('5b) Første QS-aflæsning skriver intet, selv når Fornyelsesoverblikket er forældet (review AFL-216-5):')
def files():
    out = []
    for x in (db, db + '-wal', db + '-journal'):
        if os.path.exists(x):
            st = os.stat(x); out.append((x, st.st_size, st.st_mtime_ns, hashlib.sha256(open(x, 'rb').read()).hexdigest()))
    return out
def stored_fp():
    with sqlite3.connect(db) as c: return c.execute("SELECT v FROM renewal_meta WHERE k='fp'").fetchone()[0]
def current_fp():
    with sqlite3.connect(db) as c: return renewal._fingerprint(c)
# A) Ny dag: kun datoen i overblikkets fingeraftryk er ændret (sådan er det ved første QS-kald hver dag)
renewal.rebuild(db)
with sqlite3.connect(db) as c:
    c.execute("UPDATE renewal_meta SET v=? WHERE k='fp'", (stored_fp().replace(T.isoformat(), (T - datetime.timedelta(days=1)).isoformat()),))
qs._LIST.update(stamp=None)   # som første kald efter opstart
check(stored_fp() != current_fp(), 'Forudsætning: overblikkets fingeraftryk er forældet (ny dag)')
f0, s0 = files(), snap()
d = L(); qs.list_values(db, {'col': 'debitor_no'}); L(match='review', sort='debitor_no')
check(files() == f0 and snap() == s0, 'Ny dag: første QS-kald ændrer hverken databasefilen eller indholdet (intet rebuild)')
check(d['stale'] is False and d['stats'] == st, 'Ny dag: samme matchtilstande, ingen note (Ciscos linjer er de samme)')
# B) Ny CCW-R-import uden at overblikket er bygget om: linjen 214991 findes nu hos Cisco
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
rows = [(n, INST(n), SER(n), END[n]) for n in sorted(END)] + [(91, '214991', 'FOCQ0991', T + datetime.timedelta(days=40))]
for i, (n, inst, ser, e) in enumerate(rows):
    row = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9%07d' % n, 'Status': 'ACTIVE', 'End Date': e.strftime('%d-%b-%Y'),
           'PAK/Serial Number': ser, 'Instance Number': inst, 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
           'End Customer ID': '214', 'End Customer Name': CUST, 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
    ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
wb.close()
p = ccwr_lines.preview(db, b.getvalue(), 'svc2.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc2.xlsx', '', 'service')
qs._LIST.update(stamp=None)
check(stored_fp() != current_fp(), 'Forudsætning: overblikkets fingeraftryk er forældet (ny CCW-R-import)')
fp_before, f0, s0 = stored_fp(), files(), snap()
d = L(); qs.list_values(db, {'col': 'match'}); L(q='214991')
check(files() == f0 and snap() == s0 and stored_fp() == fp_before, 'Ny CCW-R-import: første QS-kald ændrer hverken databasefilen, indholdet eller overblikkets fingeraftryk')
check(d['stale'] is True and by_inst(d)['214991']['match'] == 'unmatched', 'Ny CCW-R-import: listen siger, at overblikket ikke er opdateret, og bruger de linjer, overblikket senest byggede')
renewal.rebuild(db)   # sker, når Fornyelsesoverblikket åbnes – ikke fra QS-listen
d = L()
check(d['stale'] is False and by_inst(d)['214991']['match'] == 'matched', 'Når overblikket er opdateret, følger QS-listen med (214991 er nu sikkert matchet)')

print('6) Kolonnevalg pr. profil:')
check(users.VIEW_PREFS.get('qs') == 'cols.qs' and 'qsPanel' in users.MENU_KEYS, 'Visningen "qs" (cols.qs) og menupunktet qsPanel er kendt')
check(set(qs.VIEW_COLS) >= {'customer', 'match', 'debitor_no', 'selection', 'owner', 'kam', 'offer', 'instance', 'serial', 'd_item_end'}, 'Kolonnerne fra designspec\'en findes')
check(all(k in qs.VIEW_COLS for k in qs.FIELDS if k not in ('debitor_name',)), 'Alle QS-felter kan vælges (Debitor Navn er Kunde)')

print('\n' + ('ALLE #214-TESTS OK' if not fails else f'{len(fails)} FEJL'))
sys.exit(1 if fails else 0)
