"""#257 del 1, PR B: Booket (Cisco) på ny kontrakt, sikkert periodeskift og genskabelse fra periodehistorikken.

Ejerens beslutning 2 på #255 (05–06-11-2026) med præciseringerne 09-11-2026 (#257 issuecomment-6735021221 og -6735042112)
og testkravene i AFL-I257-5 (issuecomment-6735555103):
  A  SIGNED på ny kontrakt, 1–30 dage efter, instansen har én aktuel linje -> én linje, Booket (Cisco), kontraktnummeret følger
     med; status og kommentar uændrede; intet skrevet.
  B  Co-term: ny kontrakt kortere end 12 måneder (31-12 -> 01-01 til 31-10) parres som A, også efter gentagne ombygninger.
  C  To samtidige kontrakter (SNTP + SSSNP) + SIGNED SNTP på ny kontrakt -> kun SNTP-linjen parres.
  D  Ikke entydigt -> intet parres (linjerne som i dag): to samtidige linjer med samme serviceniveau; ændret serviceniveau ved
     fornyelsen, når instansen har flere linjer; to SIGNED-rækker mod samme linje; minor og annullerede rækker; 40 dage.
  E  Krav 2: en anden række med samme instans og senere slutdato (ikke parret) flytter ikke status/kommentar til
     historikken – hverken linjens egen rettelse eller PMC-rækkens; den senere linje viser ikke den gamle periodes værdi.
  F  AFL-I257-5 (1): genimport af en identisk fil -> 0 nye rækker i period_history og uændrede renewal_edits for instanser med
     flere rækker (ny kontrakt, lagdelt service, EA-række).
  G  Krav 3: genskabelse fra period_history (tilstanden efter fejlen) – kun tomme felter, status og kommentar hver for sig:
     tomt felt, ny status, ny kommentar, begge nye; PMC-række (pmc-ark og program/forrang); historikposten bevares; logges;
     gentagen ombygning genskaber ikke igen (heller ikke efter at brugeren har tømt feltet); ingen dobbelttælling i
     "Status i kvartalet"; en historikpost uden årsag (kun én række) røres ikke.
  I  Review AFL-290-2: ændret serviceniveau ved fornyelsen – parringen bevares gennem periodeskiftet og gentagne ombygninger.
  K  Review AFL-290-4: to kontrakter med samme udløb fornyes begge – hver parret på serviceniveau, før og efter skiftet og ved
     gentagne ombygninger (relationen fra cisco_next og fra periodehistorikken).
  J  Review AFL-290-2: status og kommentar fra hver sin historikpost (forskellige perioder) genskabes begge i én ombygning.
  H  Periodeskift efter parringen: Cisco viser den nye kontrakt som nuværende -> den gamle periode gemmes som Booket (Cisco),
     én linje, den gamle række (EXPIRED) tæller ikke igen.
Uden server. Kun opdigtede data (TESTKUNDE …, Anna/Bo/Carl). Fast dato. Kør fra repo-roden: python tests/ny_kontrakt_257_test.py"""
import os, sys, io, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import fixed_today
T = fixed_today.install('2026-11-16')
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, activity, periods, period_status

os.makedirs('tdb', exist_ok=True)
DB = os.path.abspath('tdb/ny_kontrakt_257.db')
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
D = lambda n: T + datetime.timedelta(days=n)
d = datetime.date.fromisoformat
FMT = lambda x: x.strftime('%d-%b-%Y')
CUST = 'TESTKUNDE KONTRAKT A/S'
I = lambda n: str(2572000 + n)


def svc(n, level, contract, end, start=None, status='ACTIVE', **kw):
    r = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': contract, 'Status': status, 'End Date': FMT(end),
         'Start Date': FMT(start or end - datetime.timedelta(days=364)), 'Instance Number': I(n), 'PAK/Serial Number': 'FOC' + I(n),
         'End Customer ID': '7257', 'End Customer Name': CUST, 'Quantity': '1', 'Service SKU': 'CON-' + level + '-C9300',
         'Service Level/Offer Type': level, 'Item Type': 'CHASSIS', 'Major/Minor': 'Major'}
    r.update(kw)
    return r


def file_bytes(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(3, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(5, 0, HDR)
    for i, r in enumerate(rows):
        ws.write_row(6 + i, 0, [r.get(h, '') for h in HDR])
    wb.close()
    return b.getvalue()


def imp(rows, name='service.xlsx'):
    p = ccwr_lines.preview(DB, file_bytes(rows), name)
    ccwr_lines.confirm(DB, p['token'], name, '', 'service')


def fresh(rows, pmc_rows=None):
    for s in ('', '-wal', '-shm', '-journal'):
        if os.path.exists(DB + s): os.remove(DB + s)
    app.DB = Path(DB)
    app.init()
    activity.set_context('Bo', 'testprofil')
    if pmc_rows:
        pmc.save_import(DB, 'pmc.xlsx', pmc_rows, {}, {})
    imp(rows)


def prow(n, num, level, end, status='', comment='', selection='Tilvalgt'):
    return {'row_number': n, 'customer': CUST, 'product': 'C9300-48P', 'serial': 'FOC' + I(num), 'instance': I(num), 'service': level,
            'expiry': end.strftime('%d-%m-%Y'), 'd_item_end': end.strftime('%d-%m-%Y'), 'owner': 'Bo', 'customer_status': status,
            'comment': comment, 'opportunity': '100', 'selection': selection, 'offer': ''}


def lines(n=None):
    renewal.rebuild(DB, force=True)
    out = []
    off = 0
    while True:
        page = renewal.search(DB, {'q': CUST, 'offset': off, 'limit': '500'})['rows']
        out += [r for r in page if not r.get('minor')]
        if len(page) < 500:
            break
        off += 500
    return [r for r in out if n is None or r['instance'] == I(n)]


def q(sql, *a):
    with sqlite3.connect(DB) as c:
        return c.execute(sql, a).fetchall()
def hist(n=None):
    return q("SELECT key,period,status,comment,source FROM period_history WHERE kind='line'" + (' AND key=?' if n else '') + ' ORDER BY key,period',
             *(['I:' + I(n)] if n else []))
def edits(): return q('SELECT ident,customer_status,comment,period FROM renewal_edits ORDER BY ident')
def build(): return renewal.current_build(DB)
def setv(r, field, value):
    renewal.update(DB, {'rids': [r['rid']], 'field': field, 'value': value, 'build': build()})


END1 = D(20)
print('A  SIGNED på ny kontrakt – én aktuel linje:')
fresh([svc(1, 'SNT', '91000001', END1), svc(1, 'SNT', '91000002', END1 + datetime.timedelta(days=365), start=END1 + datetime.timedelta(days=1), status='SIGNED')])
L = lines(1)
setv(L[0], 'customer_status', 'Afventer kunden'); setv(L[0], 'comment', 'Egen kommentar')
L = lines(1)
check(len(L) == 1 and L[0]['end_iso'] == END1.isoformat(), f'Én linje – SIGNED-rækken er ikke en linje for sig selv ({[(r["end_iso"], r["contract"]) for r in L]})')
sg = L[0].get('cisco_signed') or {}
check(sg.get('contract') == '91000002' and sg.get('start') == (END1 + datetime.timedelta(days=1)).isoformat(),
      f'Ciscos næste periode og den nye kontrakts nummer følger med til visningen ({sg})')
check(L[0]['cisco_booked'] and L[0]['status_cat_key'] == 'booked' and L[0]['derived_status'] == 'Booket (Cisco)',
      f'Booket (Cisco) ({L[0]["status_cat_key"]}, {L[0]["derived_status"]!r})')
check(L[0]['customer_status'] == 'Afventer kunden' and L[0]['comment'] == 'Egen kommentar', 'Status på kunden og kommentar er uændrede')
check(hist() == [] and not L[0].get('lock'), 'Intet i periodehistorikken, ingen bookinglås')

print('B  Co-term: ny kontrakt kortere end 12 måneder (31-12-2026 -> 01-01-2027 til 31-10-2027):')
CO = [svc(2, 'SNTP', '91000011', d('2026-12-31'), start=d('2026-01-01')),
      svc(2, 'SNTP', '91000012', d('2027-10-31'), start=d('2027-01-01'), status='SIGNED')]
fresh(CO)
L = lines(2)
setv(L[0], 'customer_status', 'Afventer kunden'); setv(L[0], 'comment', 'Co-term')
for _ in range(3):
    L = lines(2)
check(len(L) == 1 and L[0]['cisco_booked'] and (L[0].get('cisco_signed') or {}).get('end') == '2027-10-31',
      f'Parret som A – én linje, Booket (Cisco) til 31-10-2027 ({[(r["end_iso"], r.get("cisco_signed")) for r in L]})')
check(L[0]['customer_status'] == 'Afventer kunden' and L[0]['comment'] == 'Co-term' and hist() == [],
      f'Status og kommentar bliver stående efter gentagne ombygninger; intet i historikken ({hist()})')
imp(CO, 'samme.xlsx')
L = lines(2)
check(hist() == [] and edits() == [('I:' + I(2), 'Afventer kunden', 'Co-term', '2026-12-31')], f'Genimport af samme fil: intet flyttet ({edits()})')

print('C  To samtidige kontrakter + SIGNED SNTP på ny kontrakt:')
fresh([svc(3, 'SNTP', '91000021', END1), svc(3, 'SSSNP', '91000022', D(60)),
       svc(3, 'SNTP', '91000023', END1 + datetime.timedelta(days=365), start=END1 + datetime.timedelta(days=1), status='SIGNED')])
L = {r['service_level']: r for r in lines(3)}
check(len(L) == 2 and (L['SNTP'].get('cisco_signed') or {}).get('contract') == '91000023' and not L['SSSNP'].get('cisco_signed'),
      f'Kun linjen med samme serviceniveau parres ({ {k: v.get("cisco_signed") for k, v in L.items()} })')

print('D  Ikke entydigt – intet parres:')
SIG = lambda n, level, k, gap=1, **kw: svc(n, level, k, END1 + datetime.timedelta(days=365), start=END1 + datetime.timedelta(days=gap), status='SIGNED', **kw)
fresh([svc(4, 'SNT', '91000031', END1), svc(4, 'SNT', '91000032', END1), SIG(4, 'SNT', '91000033'),               # to linjer, samme niveau
       svc(5, 'SNTP', '91000041', END1), svc(5, 'SSSNP', '91000042', D(60)), SIG(5, 'SNT', '91000043'),           # niveau ændret
       svc(6, 'SNT', '91000051', END1), SIG(6, 'SNT', '91000052'), SIG(6, 'SNT', '91000053'),                     # to SIGNED
       svc(7, 'SNT', '91000061', END1), SIG(7, 'SNT', '91000062', gap=40),                                        # 40 dage
       svc(8, 'SNT', '91000071', END1, status='CANCELLED'), SIG(8, 'SNT', '91000072'),                             # annulleret
       svc(9, 'SNT', '91000081', END1, **{'Major/Minor': 'Minor'}), SIG(9, 'SNT', '91000082', **{'Major/Minor': 'Minor'})])  # minor
for n, want, label in ((4, 3, 'to samtidige linjer med samme serviceniveau'), (5, 3, 'ændret serviceniveau, flere linjer'),
                       (6, 3, 'to SIGNED-rækker mod samme linje'), (7, 2, 'SIGNED 40 dage efter'), (8, 2, 'annulleret række')):
    L = lines(n)
    check(len(L) == want and not any(r.get('cisco_signed') for r in L), f'{label}: {want} linjer som i dag, ingen Booket (Cisco) ({len(L)})')
with sqlite3.connect(DB) as c:
    c.row_factory = sqlite3.Row
    mi = [dict(r) for r in c.execute("SELECT cisco_next FROM renewal_rows WHERE instance=?", (I(9),))]
check(all(not r['cisco_next'] for r in mi), 'Minor-linjer parres ikke')

print('E  Krav 2: en senere, ikke-parret række flytter intet:')
LATE = [svc(10, 'SNT', '91000091', END1), SIG(10, 'SNT', '91000092', gap=40),                                    # egen rettelse
        svc(11, 'SNT', '91000101', END1), svc(11, 'SNT', '91000102', D(200), start=D(-160))]                       # PMC uden niveau
fresh(LATE, [prow(1, 11, '', END1, 'Afventer salg', 'PMC-kommentar')])
L = lines(10)
setv([r for r in L if r['end_iso'] == END1.isoformat()][0], 'customer_status', 'Afventer kunden')
for _ in range(2):
    L10, L11 = lines(10), lines(11)
old10 = [r for r in L10 if r['end_iso'] == END1.isoformat()][0]
new10 = [r for r in L10 if r['end_iso'] != END1.isoformat()][0]
check(hist() == [], f'Intet i periodehistorikken ({hist()})')
check(old10['customer_status'] == 'Afventer kunden' and (new10['customer_status'] or '') == '',
      f'Egen rettelse: den gamle linje beholder sin status; den senere viser den ikke ({old10["customer_status"]!r} / {new10["customer_status"]!r})')
old11 = [r for r in L11 if r['end_iso'] == END1.isoformat()][0]
new11 = [r for r in L11 if r['end_iso'] != END1.isoformat()][0]
check(old11['customer_status'] == 'Afventer salg' and old11['comment'] == 'PMC-kommentar' and (new11['customer_status'] or '') == ''
      and q('SELECT customer_status,comment FROM pmc_rows')[0] == ('Afventer salg', 'PMC-kommentar'),
      f'PMC-rækken: status og kommentar står stadig på PMC-rækken og den gamle linje ({old11["customer_status"]!r}, {new11["customer_status"]!r})')

print('F  AFL-I257-5: genimport af en identisk fil – instanser med flere rækker:')
INEL = {'Reason for ineligibility': 'Do Not Renew - Migrated to EA CXEA-TOV'}
SAME = [svc(12, 'SNT', '91000111', END1), SIG(12, 'SNT', '91000112'),                                              # ny kontrakt (parret)
        svc(13, 'SNTP', '91000121', END1), svc(13, 'SSSNP', '91000122', D(60)),                                    # lagdelt service
        svc(14, 'SNT', '91000131', END1), svc(14, 'SNT', '91000132', D(300), start=D(-60), **INEL),                # EA-række
        svc(15, 'SNT', '91000141', END1), SIG(15, 'SNT', '91000142', gap=40)]                                      # ikke parret
fresh(SAME, [prow(1, 13, 'SSSNP', D(60), 'Tilbud sendt', 'Lagdelt')])
for n in (12, 13, 14, 15):
    r = [x for x in lines(n) if x['end_iso'] == END1.isoformat()][0]
    setv(r, 'customer_status', 'Afventer kunden'); setv(r, 'comment', f'Kommentar {n}')
lines()
h0, e0, p0 = hist(), edits(), q('SELECT customer_status,comment,st_period,cm_period FROM pmc_rows')
imp(SAME, 'identisk.xlsx')
lines(); lines()
check(hist() == h0 == [], f'0 nye rækker i period_history ({hist()})')
check(edits() == e0, f'renewal_edits uændret ({edits()})')
check(q('SELECT customer_status,comment,st_period,cm_period FROM pmc_rows') == p0, 'PMC-rækken uændret')
st = {n: [x for x in lines(n) if x['end_iso'] == END1.isoformat()][0]['customer_status'] for n in (12, 13, 14, 15)}
check(all(v == 'Afventer kunden' for v in st.values()), f'Status står fortsat på de gamle linjer ({st})')

print('G  Krav 3: genskabelse fra period_history (tilstanden efter fejlen):')
CASES = {16: ('', ''), 17: ('Afventer salg', ''), 18: ('', 'Ny kommentar'), 19: ('Afventer salg', 'Ny kommentar')}
G = []
for n in CASES:
    G += [svc(n, 'SNT', f'9100{n:02d}01', END1), SIG(n, 'SNT', f'9100{n:02d}02')]
G += [svc(20, 'SNT', '91002001', END1), SIG(20, 'SNT', '91002002'),    # PMC-række, værdien fra PMC-arket
      svc(21, 'SNT', '91002101', END1), SIG(21, 'SNT', '91002102'),    # PMC-række, værdien rettet i programmet (forrang)
      svc(22, 'SNT', '91002201', END1)]                                 # kun én række – ingen årsag, røres ikke
fresh(G, [prow(1, 20, 'SNT', END1), prow(2, 21, 'SNT', END1)])
nxt = (END1 + datetime.timedelta(days=365)).isoformat()
with sqlite3.connect(DB) as c:   # tilstanden, som den fejlagtige _roll efterlod den (#255: SIGNED på ny kontrakt med senere slutdato)
    for n, (st_new, cm_new) in CASES.items():
        periods.archive(c, 'line', 'I:' + I(n), END1.isoformat(), 'Afventer kunden', f'Gammel kommentar {n}', 'program', 'Bo', None,
                        'service', CUST, {'instance': I(n)})
        c.execute('INSERT INTO renewal_edits(ident,customer_status,comment,changed,period) VALUES(?,?,?,?,?)',
                  ('I:' + I(n), st_new or None, cm_new or None, '2026-11-10T10:00:00', nxt))
    periods.archive(c, 'line', 'I:' + I(20), END1.isoformat(), 'Afventer salg', 'Fra PMC-arket', 'pmc-ark', 'Bo', None, 'service', CUST, {})
    periods.archive(c, 'line', 'I:' + I(21), END1.isoformat(), 'Tilbud sendt', '', 'program', 'Bo', None, 'service', CUST, {})
    periods.archive(c, 'line', 'I:' + I(22), END1.isoformat(), 'Afventer kunden', 'Uden årsag', 'program', 'Bo', None, 'service', CUST, {})
    c.execute("UPDATE pmc_rows SET st_period=?,cm_period=?", (nxt, nxt))
nh = len(hist())
R = {n: lines(n)[0] for n in range(16, 23)}
want = {16: ('Afventer kunden', 'Gammel kommentar 16'), 17: ('Afventer salg', 'Gammel kommentar 17'),
        18: ('Afventer kunden', 'Ny kommentar'), 19: ('Afventer salg', 'Ny kommentar')}
for n, (ws, wc) in want.items():
    check((R[n]['customer_status'], R[n]['comment']) == (ws, wc), f'{n}: kun tomme felter genskabes ({R[n]["customer_status"]!r}, {R[n]["comment"]!r})')
check((R[20]['customer_status'], R[20]['comment']) == ('Afventer salg', 'Fra PMC-arket')
      and q('SELECT customer_status,comment,st_period FROM pmc_rows WHERE instance=?', I(20))[0] == ('Afventer salg', 'Fra PMC-arket', END1.isoformat())
      and q("SELECT COUNT(*) FROM field_overrides WHERE line_key LIKE ?", '%' + I(20))[0][0] == 0,
      'PMC-række (fra PMC-arket): ført tilbage på PMC-rækken med periodens dato, uden forrang')
check(R[21]['customer_status'] == 'Tilbud sendt' and q("SELECT field,value FROM field_overrides WHERE line_key LIKE ?", '%' + I(21)) == [('customer_status', 'Tilbud sendt')],
      'PMC-række (rettet i programmet): ført tilbage med programmets forrang som før')
check(R[22]['customer_status'] == '' and R[22]['comment'] == '', 'Kun én række (ingen årsag): historikposten røres ikke')
check(len(hist()) == nh, 'Intet slettet: historikposterne findes stadig')
log = q("SELECT entity_key,field,new_value,period FROM activity_log WHERE action='period_restored' ORDER BY entity_key,field")
# 16: status + kommentar, 17: kommentar, 18: status, 19: intet, 20: status + kommentar, 21: status = 7 felter
check(len(log) == 7 and all(p == END1.isoformat() for *_, p in log), f'Hver genskabelse logges (period_restored, ét pr. felt) ({len(log)})')
lines(); lines()
check(len(q("SELECT 1 FROM activity_log WHERE action='period_restored'")) == 7, 'Gentagen ombygning genskaber ikke igen')
setv(lines(16)[0], 'comment', '')
lines(); lines()
check((lines(16)[0]['comment'] or '') == '' and len(q("SELECT 1 FROM activity_log WHERE action='period_restored'")) == 7,
      'Brugeren tømmer feltet: det genskabes ikke igen')
qs = period_status.ranges({'efrom': (END1 - datetime.timedelta(days=10)).isoformat(), 'eto': (END1 + datetime.timedelta(days=10)).isoformat()})
items = [x for x in period_status.line_items(DB, qs) if x['key'] in {'I:' + I(n) for n in range(16, 23)}]
check(len(items) == len({x['key'] for x in items}) == 7, f'Status i kvartalet: én fornyelse pr. linje – ingen dobbelttælling ({len(items)})')

print('H  Periodeskift efter parringen (den nye kontrakt er nuværende):')
NEW_END = END1 + datetime.timedelta(days=365)
fresh([svc(23, 'SNT', '91002301', END1), SIG(23, 'SNT', '91002302')])
L = lines(23)
setv(L[0], 'comment', 'Gammel periode')
check(L[0]['cisco_booked'], 'Før skiftet: Booket (Cisco)')
imp([svc(23, 'SNT', '91002301', END1, status='EXPIRED'), svc(23, 'SNT', '91002302', NEW_END, start=END1 + datetime.timedelta(days=1))], 'skift.xlsx')
L = lines(23)
h = hist(23)
check(h == [('I:' + I(23), END1.isoformat(), 'Booket', 'Gammel periode', 'cisco')], f'Den gamle periode er gemt som Booket (Cisco) med kommentaren ({h})')
check(len(L) == 1 and L[0]['end_iso'] == NEW_END.isoformat() and L[0]['status_cat_key'] == 'none',
      f'Én linje – den nye periode er åben; den gamle række tæller ikke igen ({[(r["end_iso"], r["status_cat_key"]) for r in L]})')
lines()
check(len(hist(23)) == 1, 'Ny ombygning: ingen ekstra historik')

print('I  Review AFL-290-2 (P1): ændret serviceniveau ved fornyelsen – parringen bevares gennem periodeskiftet:')
NE = END1 + datetime.timedelta(days=365)
fresh([svc(24, 'SNTP', '91002401', END1), svc(24, 'SSSNP', '91002402', NE, start=END1 + datetime.timedelta(days=1), status='SIGNED')])
L = lines(24)
setv(L[0], 'comment', 'Gammel periode 24')
check(len(L) == 1 and (L[0].get('cisco_signed') or {}).get('contract') == '91002402' and L[0]['cisco_booked'],
      'Før skiftet: én aktuel linje -> parret, Booket (Cisco) trods andet serviceniveau')
SHIFT = [svc(24, 'SNTP', '91002401', END1, status='EXPIRED'), svc(24, 'SSSNP', '91002402', NE, start=END1 + datetime.timedelta(days=1))]
imp(SHIFT, 'skift24.xlsx')
for i in range(3):   # gentagen ombygning (også efter at den forrige udgave ikke længere har cisco_next)
    L = lines(24)
    check(len(L) == 1 and L[0]['end_iso'] == NE.isoformat() and L[0]['service_level'] == 'SSSNP',
          f'Ombygning {i + 1}: én linje – den nye periode; den gamle EXPIRED-række vises ikke igen ({[(r["end_iso"], r["service_level"]) for r in L]})')
check(hist(24) == [('I:' + I(24), END1.isoformat(), 'Booket', 'Gammel periode 24', 'cisco')],
      f'Den gamle periode er gemt som Booket (Cisco) med kommentaren – én gang ({hist(24)})')
qs24 = period_status.ranges({'efrom': (END1 - datetime.timedelta(days=5)).isoformat(), 'eto': (END1 + datetime.timedelta(days=5)).isoformat()})
it24 = [x for x in period_status.line_items(DB, qs24) if x['key'] == 'I:' + I(24)]
check(len(it24) == 1 and it24[0]['cat'] == 'booked', f'Den tidligere periode tæller som Booket – én gang ({it24})')
import datakontrol
dk = datakontrol._data(DB, refresh=True)['cisco']['service']
check(dk['k1'] == [] and dk['k1_groups'] == 0, f'Datakontrol 1: instansen står ikke som "samme instans flere gange" ({dk["k1"]}, {dk["k1_groups"]})')
with sqlite3.connect(DB) as c:
    probe = c.execute("SELECT COUNT(*) FROM renewal_rows WHERE instance=? AND src='cisco'", (I(24),)).fetchone()[0]
check(probe == 1, f'Overblikket har én række for instansen ({probe})')

print('K  Review AFL-290-4 (P1): to kontrakter med samme udløb fornyes begge (SNTP -> SNTP, SSSNP -> SSSNP):')
NE = END1 + datetime.timedelta(days=365)
S1 = END1 + datetime.timedelta(days=1)
fresh([svc(28, 'SNTP', '91002801', END1), svc(28, 'SSSNP', '91002802', END1),
       svc(28, 'SNTP', '91002803', NE, start=S1, status='SIGNED'), svc(28, 'SSSNP', '91002804', NE, start=S1, status='SIGNED')])
L = {r['service_level']: r for r in lines(28)}
check(len(L) == 2 and (L['SNTP'].get('cisco_signed') or {}).get('contract') == '91002803'
      and (L['SSSNP'].get('cisco_signed') or {}).get('contract') == '91002804',
      f'Før skiftet: to linjer, hver parret med sin nye kontrakt på serviceniveau ({ {k: (v.get("cisco_signed") or {}).get("contract") for k, v in L.items()} })')
imp([svc(28, 'SNTP', '91002801', END1, status='EXPIRED'), svc(28, 'SSSNP', '91002802', END1, status='EXPIRED'),
     svc(28, 'SNTP', '91002803', NE, start=S1), svc(28, 'SSSNP', '91002804', NE, start=S1)], 'skift28.xlsx')
for i in range(3):   # første skift (relationen fra cisco_next) og gentagne ombygninger (relationen fra periodehistorikken)
    L = lines(28)
    check(sorted((r['contract'], r['end_iso']) for r in L) == [('91002803', NE.isoformat()), ('91002804', NE.isoformat())],
          f'Ombygning {i + 1}: kun de to nye kontrakter – de gamle EXPIRED-rækker vises ikke igen ({[(r["contract"], r["end_iso"]) for r in L]})')
check(len(hist(28)) == 1 and hist(28)[0][4] == 'cisco', f'Den gamle periode er gemt som Booket (Cisco) ({hist(28)})')
dk = datakontrol._data(DB, refresh=True)['cisco']['service']
k1c = sorted(x[0] for x in q(f"SELECT contract_id FROM ccwr_lines WHERE rowid IN ({','.join('?' * len(dk['k1']))})", *dk['k1'])) if dk['k1'] else []
check(k1c == ['91002803', '91002804'], f'Datakontrol 1: kun de to samtidige nye kontrakter – ikke de gamle rækker ({k1c})')

print('J  Review AFL-290-2 (P1): status og kommentar fra hver sin historikpost (forskellige perioder inden for 30 dage):')
fresh([svc(25, 'SNT', '91002501', END1), SIG(25, 'SNT', '91002502'),
       svc(26, 'SNT', '91002601', END1), SIG(26, 'SNT', '91002602')], [prow(1, 26, 'SNT', END1)])
st_per = (END1 - datetime.timedelta(days=5)).isoformat()
with sqlite3.connect(DB) as c:
    for n, src in ((25, 'program'), (26, 'program')):
        periods.archive(c, 'line', 'I:' + I(n), st_per, 'Booket', '', src, 'Bo', None, 'service', CUST, {})
        periods.archive(c, 'line', 'I:' + I(n), END1.isoformat(), '', 'Bevaret note', src, 'Bo', None, 'service', CUST, {})
    c.execute("UPDATE pmc_rows SET st_period=?,cm_period=?", (nxt, nxt))
nh = len(hist())
r25, r26 = lines(25)[0], lines(26)[0]   # ÉN ombygning
check((r25['customer_status'], r25['comment']) == ('Booket', 'Bevaret note'),
      f'Egen rettelse: begge felter tilbage efter én ombygning ({r25["customer_status"]!r}, {r25["comment"]!r})')
check((r26['customer_status'], r26['comment']) == ('Booket', 'Bevaret note')
      and q('SELECT customer_status,st_period,comment,cm_period FROM pmc_rows')[0] == ('Booket', st_per, 'Bevaret note', END1.isoformat()),
      'PMC-række: begge felter tilbage, hver med sin egen periode')
check(sorted(f for f, v in q("SELECT field,value FROM field_overrides")) == ['comment', 'customer_status'], 'Forrangen som før (kilde: programmet)')
lg = q("SELECT entity_key,field,period FROM activity_log WHERE action='period_restored' ORDER BY entity_key,field")
check(lg == [('I:' + I(25), 'comment', END1.isoformat()), ('I:' + I(25), 'customer_status', st_per),
             ('I:' + I(26), 'comment', END1.isoformat()), ('I:' + I(26), 'customer_status', st_per)], f'Logget pr. felt med sin periode ({lg})')
check(len(hist()) == nh, 'Historikken er bevaret')
lines(); lines()
check(len(q("SELECT 1 FROM activity_log WHERE action='period_restored'")) == 4, 'Gentagen ombygning genskaber ikke igen')
fresh([svc(27, 'SNT', '91002701', END1), SIG(27, 'SNT', '91002702')])
with sqlite3.connect(DB) as c:
    periods.archive(c, 'line', 'I:' + I(27), st_per, 'Booket', '', 'program', 'Bo', None, 'service', CUST, {})
    periods.archive(c, 'line', 'I:' + I(27), END1.isoformat(), '', 'Bevaret note', 'program', 'Bo', None, 'service', CUST, {})
    c.execute('INSERT INTO renewal_edits(ident,customer_status,comment,changed,period) VALUES(?,?,?,?,?)',
              ('I:' + I(27), 'Afventer salg', None, '2026-11-10T10:00:00', nxt))
r27 = lines(27)[0]
check((r27['customer_status'], r27['comment']) == ('Afventer salg', 'Bevaret note'), f'En ny status bliver stående; kun kommentaren genskabes ({r27["customer_status"]!r}, {r27["comment"]!r})')

print()
if fails:
    print(f'FEJL: {len(fails)}'); [print('  - ' + f) for f in fails]; sys.exit(1)
print('ALLE OK')
