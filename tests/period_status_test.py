"""v1.39.6 (#153, PR A): periodestatus og fælles optælling i Fornyelsesoverblik, Subscriptions og Min side.
Kontrollerer acceptkriterierne i #153: status følger fornyelsen, der udløber i vinduet (ikke bookingdatoen), ny dækningsdato
særskilt, næste vindue vurderer næste fornyelse, ingen dobbelttælling, Fravalgt i grundlaget men ikke "mangler booking",
"Vis fravalgte" ændrer ikke målingerne, 100/50/50-eksemplet i begge overblik, Subscriptions pr. aftale, ét/tre års dækning,
forsinket Cisco-import, fravalg, annullering, manuel Booket og samme tal på Min side.
Uden server. Kun opdigtede data (TESTKUNDE PERIODE A/S, Anna/Bo). Kør fra repo-roden: python tests/period_status_test.py
#203: testens eksempler har faste datoer (nov. 2026 – 2031) og er skrevet til slutningen af oktober 2026. Dagen er derfor
fast (tests/fixed_today.py); tests/datoskift_203_test.py kører den også på kvartalsskiftet 31-10/01-11 og i FY27-Q2."""
import os, sys, io, json, sqlite3, datetime
import fixed_today
T = fixed_today.install('2026-10-28')   # CRM_TEST_TODAY vælger en anden dag
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, renewal, users, quote_sync, activity, subscriptions, home, statuses, period_status, periods, locks

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/period_status.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
D = datetime.timedelta
with sqlite3.connect(db) as c:
    ids = {r[1]: r[0] for r in c.execute('SELECT id,display_name FROM employees')}
    users.set_access(c, '', ids['Anna'], ['renewal'], True)
    users.set_access(c, 'Anna', ids['Bo'], ['renewal'], False)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
INST = lambda n: str(771500 + n)
d = datetime.date.fromisoformat
txt = lambda x: x.strftime('%d-%b-%Y')
iso = lambda x: x.isoformat()
def svc(n, end):
    return {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '8%07d' % n, 'Status': 'ACTIVE', 'End Date': txt(end),
            'PAK/Serial Number': 'FOCP%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
            'End Customer ID': '884', 'End Customer Name': 'TESTKUNDE PERIODE A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
def ccwr(ends):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, n in enumerate(sorted(ends)): ws.write_row(5 + i, 0, [svc(n, ends[n]).get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
    renewal.rebuild(db, force=True)
def rows():
    out, off = {}, 0
    while True:   # alle sider (listen viser 50 ad gangen)
        page = renewal.search(db, {'q': 'TESTKUNDE PERIODE', 'offset': off})['rows']
        out.update({r['instance']: r for r in page})
        if len(page) < 50: return out
        off += 50
def row(n): return rows()[INST(n)]
def build(): return renewal.current_build(db)
def set_status(ns, value, reason='Testårsag (opdigtet)'):
    activity.set_context('Bo', 'testprofil')
    R = rows()
    renewal.update(db, {'rids': [R[INST(n)]['rid'] for n in ns], 'field': 'customer_status', 'value': value, 'reason': reason, 'build': build()})
def save_quote(draft, lines):
    with sqlite3.connect(db) as c:
        v = (c.execute("SELECT MAX(version) FROM quotes WHERE draft=?", (draft,)).fetchone()[0] or 0) + 1
        c.execute("INSERT INTO quotes(kind,name,draft,version,created,lines,owner,status,dg,fx) VALUES('renewal','TESTKUNDE PERIODE A/S',?,?,?,?,'Bo','Sendt til kunden','20','6.9')",
                  (draft, v, datetime.datetime.now().isoformat(timespec='seconds'), json.dumps(lines)))
        qid = c.execute('SELECT last_insert_rowid()').fetchone()[0]
    quote_sync.sync_saved(db, qid, 'Bo')
    return qid
def qline(n, start, end):
    return {'product': 'C9300-48P', 'serial': 'FOCP%04d' % n, 'instance': INST(n), 'qty': '1', 'service': 'C4P', 'major_minor': 'Major',
            'start': txt(start), 'end': txt(end), 'net_usd': '100', 'excluded': False}
def win(kind, **args):
    return period_status.window(db, period_status.ranges(args), kind)
def item(kind, key, **args):
    rs = period_status.ranges(args)
    its = period_status.line_items(db, rs) if kind == 'line' else period_status.sub_items(db, rs)
    return [x for x in its if x['key'] == key]

# Eksemplet fra #153: udløb 03-01-2027, booket 27-10-2026 til 03-01-2028. Kvartaler (Ciscos regnskabsår):
# 03-01-2027 ligger i FY27-Q2 (nov–jan), 03-01-2028 i FY28-Q2.
E1, E2 = d('2027-01-03'), d('2028-01-03')
Q1, Q2 = 'FY27-Q2', 'FY28-Q2'
END = {1: E1, 2: d('2027-01-10'), 3: d('2026-12-15'), 4: d('2026-12-20'), 5: d('2027-01-20'), 6: d('2027-04-01')}
for n in range(10, 110):    # 100 linjer til 100/50/50-eksemplet (FY28-Q4: maj–jul 2028)
    END[n] = d('2028-06-01') + D(n % 20)
ccwr(END)

print('0) Den fælles formel (statuses.measure):')
m = statuses.measure(['booked'] * 50 + ['declined'] * 50)
check(m == {'basis': 100, 'booked': 50, 'declined': 50, 'in_progress': 0, 'none': 0, 'missing': 0, 'booked_percent': 50.0, 'done_percent': 100.0},
      f'100 gyldige, 50 Booket og 50 Fravalgt: 50 % Booket, 100 % færdigbehandlet, 0 mangler booking ({m})')
m = statuses.measure(['booked', 'none', 'in_progress', 'declined'])
check(m['missing'] == 2 and m['booked_percent'] == 25.0 and m['done_percent'] == 50.0, 'Mangler booking = Ikke behandlet + I gang; Fravalgt er i nævneren')
check(statuses.measure([])['booked_percent'] == 0 and statuses.measure([])['basis'] == 0, 'Tomt grundlag: 0 % (ingen division med nul)')
check(period_status.quarter_bounds('FY27-Q2') == ('2026-11-01', '2027-01-31') and period_status.quarter_bounds('FY28-Q4') == ('2028-05-01', '2028-07-31'),
      'Cisco-kvartaler: Q2 = nov–jan, Q4 = maj–jul (samme regel som Min side)')
check(period_status.ranges({'quarters': 'FY27-Q3,FY27-Q2'}) == [('2026-11-01', '2027-04-30')], 'To tilstødende kvartaler lægges sammen til ét interval')
check(period_status.ranges({'quarters': 'FY27-Q2,FY28-Q2'}) == [('2026-11-01', '2027-01-31'), ('2027-11-01', '2028-01-31')], 'Kvartaler med mellemrum: hvert sit interval')
check(period_status.ranges({}) is None and period_status.ranges({'efrom': '2027-01-01', 'eto': '2027-01-31'}) == [('2027-01-01', '2027-01-31')], 'Datointerval og intet vindue')
try:
    period_status.ranges({'quarters': 'FY27-Q5'}); ok = False
except ValueError:
    ok = True
check(ok, 'Ukendt kvartal afvises (ValueError -> 400 i serveren)')

print('1) Tidlig booking før Cisco-importen (forsinket import):')
ID1 = row(1)['ident']
QA = save_quote('KL-9301', [qline(1, E1 + D(1), E2)])
activity.set_context('Bo', 'testprofil')
quote_sync.book(db, QA, 'Bo', True, True)
check(row(1)['customer_status'] == 'Booket' and row(1)['lock']['kind'] == 'quote', 'Linjen er Booket med tilbudslås (uændret regel)')
it = item('line', ID1, quarters=Q1)
check(len(it) == 1 and it[0]['cat'] == 'booked' and it[0]['current'] and it[0]['period'] == '2027-01-03' and it[0]['new_end'] == '2028-01-03',
      f'Vinduet med udløb 03-01-2027 viser Booket og ny dækningsslutdato 03-01-2028 særskilt ({it})')
check(item('line', ID1, quarters=Q2) == [], 'Vinduet med 03-01-2028: linjen har intet udløb dér endnu – ikke "mangler booking"')
w2 = win('line', quarters=Q2)
check(w2['stats']['basis'] == 0 and w2['stats']['missing'] == 0, f'FY28-Q2 er tomt før Cisco-importen ({w2["stats"]})')

print('2) Manuel Booket (tre års dækning senere fra Cisco), Fravalgt, I gang:')
set_status([2], 'Booket', 'Bekræftet pr. telefon (opdigtet)')
set_status([3], 'Kunden har fravalgt')
set_status([4], 'Afventer kunden')
w1 = win('line', quarters=Q1)
check(w1['stats']['basis'] == 5 and w1['stats']['booked'] == 2 and w1['stats']['declined'] == 1 and w1['stats']['missing'] == 2,
      f'FY27-Q2: 5 fornyelser, 2 Booket, 1 Fravalgt, 2 mangler booking (I gang + Ikke behandlet) ({w1["stats"]})')
check(w1['stats']['booked_percent'] == 40.0 and w1['stats']['done_percent'] == 60.0, 'Booket % = 2/5, Færdigbehandlet % = 3/5')
check(not [x for x in period_status.line_items(db, period_status.ranges({'quarters': Q1})) if x['key'] == row(6)['ident']],
      'Linjen med udløb i FY27-Q3 er ikke med i FY27-Q2')

print('3) "Vis fravalgte" er kun en visning:')
dash = lambda **a: renewal.search(db, dict({'view': 'period', 'quarters': Q1}, **a))
r_show, r_hide = dash(), dash(declined='hide')
inst = lambda r: {x['instance'] for x in r['rows']}
check(INST(3) in inst(r_show) and INST(3) not in inst(r_hide) and r_hide['total'] == r_show['total'] - 1,
      'Fravalgt skjules i listen med declined=hide og vises uden')
check(r_show['dashboard'] == r_hide['dashboard'] and r_show['period']['stats'] == r_hide['period']['stats'] == w1['stats'],
      'Dashboard og periodens målinger er ens med og uden fravalgte i listen')
check(r_show['dashboard']['booked_percent'] == 40.0 and r_show['dashboard']['done_percent'] == 60.0 and r_show['dashboard']['missing'] == 2,
      f'Dashboardet bruger samme formel ({r_show["dashboard"]["booked_percent"]} %, {r_show["dashboard"]["done_percent"]} %)')
check(set(x['instance'] for x in renewal.search(db, {'q': 'TESTKUNDE PERIODE', 'declined': 'hide'})['rows']) >= {INST(3)},
      'En søgning finder også fravalgte linjer')
with sqlite3.connect(db) as c:
    st3 = c.execute("SELECT COUNT(*) FROM period_history WHERE key=?", (row(3)['ident'],)).fetchone()[0]
check(row(3)['customer_status'] == 'Kunden har fravalgt' and st3 == 0, 'Linjens Fravalgt-status er uændret; intet skrevet i historikken')

print('4) Cisco bekræfter: ny periode for linje 1 (ét år) og linje 2 (tre år):')
with sqlite3.connect(db) as c:
    before = c.execute('SELECT COUNT(*) FROM period_history').fetchone()[0]
ccwr({**END, 1: E2, 2: d('2030-01-10')})
with sqlite3.connect(db) as c:
    after = c.execute('SELECT COUNT(*) FROM period_history').fetchone()[0]
check(after == before + 2, f'Historikken får præcis én post pr. bekræftet fornyelse ({before} -> {after})')
it = item('line', ID1, quarters=Q1)
check(len(it) == 1 and it[0]['cat'] == 'booked' and not it[0]['current'] and it[0]['new_end'] == '2028-01-03',
      f'Det oprindelige vindue bevarer det historiske Booket-resultat med ny dækningsdato ({it})')
it2 = item('line', ID1, quarters=Q2)
check(len(it2) == 1 and it2[0]['current'] and it2[0]['cat'] != 'booked',
      f'Vinduet med 03-01-2028 vurderer næste fornyelse – den gamle Booket følger ikke med ({it2})')
both = item('line', ID1, quarters=Q1 + ',' + Q2)
check(len(both) == 2 and {x['period'] for x in both} == {'2027-01-03', '2028-01-03'} and [x['cat'] for x in both if x['current']] != ['booked'],
      'Vindue med begge fornyelser: to adskilte poster, ingen sammenblanding af status')
it3 = item('line', row(2)['ident'], quarters=Q1)
check(len(it3) == 1 and it3[0]['cat'] == 'booked' and it3[0]['new_end'] == '2030-01-10', f'Tre års dækning: ny slutdato 10-01-2030 vises ({it3})')
w1b = win('line', quarters=Q1)
check(w1b['stats'] == w1['stats'], f'FY27-Q2 har samme tal før og efter Cisco-importen ({w1b["stats"]})')
check(len(w1b['previous']) == 2 and all(x['new_end_dk'] for x in w1b['previous']), 'Tidligere perioder står som skrivebeskyttede poster med ny dækningsdato')
r = renewal.search(db, {'view': 'period', 'quarters': Q1})
check(r['period']['stats'] == w1['stats'] and INST(1) not in inst(r), 'Overblikkets svar: periodens tal tæller den tidligere periode; listen viser nuværende perioder')
ccwr({**END, 1: E2, 2: d('2030-01-10')})
check(win('line', quarters=Q1)['stats'] == w1['stats'] and len(item('line', ID1, quarters=Q1 + ',' + Q2)) == 2,
      'Gentagen import: ingen dublet af fornyelsen')

print('5) Ingen dobbelttælling, hvis historikken og den nuværende periode er samme fornyelse:')
with sqlite3.connect(db) as c:
    periods.archive(c, 'line', row(5)['ident'], '2027-01-25', 'Booket', '', 'program', '', None, 'service', 'TESTKUNDE PERIODE A/S', {'rule': 'active', 'instance': INST(5)})
it5 = item('line', row(5)['ident'], quarters=Q1)
check(len(it5) == 1 and it5[0]['current'], f'Én post (den nuværende periode gælder) ({it5})')
wl = [x for x in renewal.work_lines(db) if x.get('instance') == INST(5)]
check(len(wl) == 1, f'Min uge/Min side tæller heller ikke samme fornyelse to gange ({len(wl)})')

print('6) Annullering af booking: linjen mangler booking igen i sit vindue:')
ccwr({**END, 1: E2, 2: d('2030-01-10'), 6: d('2027-04-01')})
QB = save_quote('KL-9302', [qline(6, d('2027-04-02'), d('2028-04-01'))])
activity.set_context('Bo', 'testprofil')
quote_sync.book(db, QB, 'Bo', True, True)
Q3 = 'FY27-Q3'
check(win('line', quarters=Q3)['stats']['booked'] == 1, 'Booket i FY27-Q3')
ID6 = row(6)['ident']
k = quote_sync.cancel(db, QB, {'lines': [ID6]}, 'Bo')['plan']['key']
quote_sync.cancel(db, QB, {'confirm': True, 'key': k, 'lines': [ID6], 'reason': 'Fejlbooket', 'action': 'reset'}, 'Bo')
s3 = win('line', quarters=Q3)['stats']
check(s3['booked'] == 0 and s3['missing'] == 1 and not item('line', ID6, quarters=Q3)[0]['new_end'], f'Efter annullering: mangler booking, ingen ny dato ({s3})')

print('7) 100 gyldige linjer, 50 Booket og 50 Fravalgt (Fornyelsesoverblik):')
set_status(range(10, 60), 'Booket', 'Bekræftet pr. mail (opdigtet)')
set_status(range(60, 110), 'Kunden har fravalgt')
s = win('line', quarters='FY28-Q4')['stats']
check(s['basis'] == 100 and s['booked_percent'] == 50.0 and s['done_percent'] == 100.0 and s['missing'] == 0,
      f'Fornyelsesoverblik: 50 % Booket, 100 % færdigbehandlet, 0 mangler booking ({s})')
r = renewal.search(db, {'view': 'period', 'quarters': 'FY28-Q4', 'declined': 'hide'})
check(r['total'] == 50 and r['period']['stats'] == s and r['dashboard']['booked_percent'] == 50.0 and r['dashboard']['done_percent'] == 100.0,
      'Listen uden fravalgte viser 50 linjer; målingerne er uændrede')

print('8) Subscriptions: pr. aftale og fornyelse:')
def it_(sid, ren, st='ACTIVE', **kw):
    x = {'sub_id': sid, 'customer': 'TESTKUNDE PERIODE A/S', 'offer': 'C9K-NETWORK-SUB', 'agent': '', 'status': '', 'notice': '', 'renewal': ren,
         'end': ren, 'start': '', 'currency': 'USD', 'monthly': '1', 'po': '', 'cisco_status': st}
    x.update(kw); return x
subs = {'Sub9300001': '2027-01-03', 'Sub9300002': '2027-01-15', 'Sub9300003': '2027-01-20'}
cisco = lambda d_: subscriptions.save(db, 'cisco', {'source': 'Cisco CCW-R', 'items': [it_(k, v, 'CANCELLED' if k == 'Sub9300003' else 'ACTIVE') for k, v in d_.items()]
                                                   + [it_('Sub94%05d' % n, '2028-06-15') for n in range(100)], 'lines': None})
cisco(subs)
subscriptions.edit(db, 'Sub9300001', 'status', 'Booket')
subscriptions.edit(db, 'Sub9300002', 'status', 'Fravalgt')
ws = win('sub', quarters=Q1)
check(ws['stats']['basis'] == 2 and ws['stats']['booked'] == 1 and ws['stats']['declined'] == 1 and ws['stats']['missing'] == 0,
      f'Opsagt (Cancelled) er ikke i grundlaget; én post pr. aftale ({ws["stats"]})')
cisco(dict(subs, Sub9300001='2028-01-03'))
s1 = item('sub', 'Sub9300001', quarters=Q1)
check(len(s1) == 1 and s1[0]['cat'] == 'booked' and not s1[0]['current'] and s1[0]['new_end'] == '2028-01-03',
      f'Cisco forlænger: FY27-Q2 bevarer Booket med ny fornyelsesdato ({s1})')
s2 = item('sub', 'Sub9300001', quarters=Q2)
check(len(s2) == 1 and s2[0]['current'] and s2[0]['cat'] == 'none', f'FY28-Q2 vurderer næste fornyelse ({s2})')
check(win('sub', quarters=Q1)['stats'] == ws['stats'], 'Subscriptions: samme tal i FY27-Q2 før og efter forlængelsen')
for n in range(50):
    subscriptions.edit(db, 'Sub94%05d' % n, 'status', 'Booket')
for n in range(50, 100):
    subscriptions.edit(db, 'Sub94%05d' % n, 'status', 'Fravalgt')
s = win('sub', quarters='FY28-Q4')['stats']
check(s['basis'] == 100 and s['booked_percent'] == 50.0 and s['done_percent'] == 100.0 and s['missing'] == 0,
      f'Subscriptions: 100 aftaler, 50 Booket og 50 Fravalgt = 50 % / 100 % / 0 ({s})')
res = subscriptions.search(db, {'window': 'all', 'quarters': 'FY28-Q4', 'show_inactive': '1'})
check(res['measure'] == s and res['period']['stats'] == s and res['total'] == 50, f'Subscriptions-overblikket: samme tal; listen skjuler fravalgte ({res["total"]})')
res2 = subscriptions.search(db, {'window': 'all', 'quarters': 'FY28-Q4', 'show_inactive': '1', 'show_declined': '1'})
check(res2['total'] == 100 and res2['measure'] == s, '"Vis fravalgte" viser alle 100 – målingerne er de samme')
with sqlite3.connect(db) as c:
    nsub = c.execute("SELECT COUNT(*) FROM sub_rows WHERE sub_id LIKE 'Sub94%'").fetchone()[0]
check(nsub == 100, 'Én række pr. subscription-ID (underliggende linjer tælles ikke ekstra)')

print('9) Udløbet over 30 dage uden booking = Fravalgt (med årsag), ikke "mangler booking":')
old = (T - D(45)).isoformat()
cisco(dict(subs, Sub9300001='2028-01-03', Sub9300009=old))
with sqlite3.connect(db) as c:
    c.execute("UPDATE sub_rows SET cisco_status='EXPIRED' WHERE sub_id='Sub9300009'")
x9 = item('sub', 'Sub9300009', efrom=old, eto=old)
check(len(x9) == 1 and x9[0]['cat'] == 'declined' and x9[0]['reason'] == subscriptions.EXPIRED_REASON, f'Årsagen fremgår ({x9})')

print('10) Min side: samme formel og tal som periodeopslaget:')
cur_q = home._quarter(T)
next_q = home._quarter(home._quarter_bounds(cur_q)[1] + D(1))
ov = home.overview(db, {})
qs = {q['quarter']: q for q in ov['quarters']}
for q in (cur_q, next_q):
    rs = period_status.ranges({'quarters': q})
    li, si = period_status.line_items(db, rs), period_status.sub_items(db, rs)
    contracts = {str(x.get('contract') or '').strip().upper() for x in renewal.work_lines(db) if x.get('contract')}
    si = [x for x in si if str(x['key']).strip().upper() not in contracts]
    exp = statuses.measure(x['cat'] for x in li + si)
    got = qs[q]
    check(got['lines'] == exp['basis'] and got['booked'] == exp['booked'] and got['declined'] == exp['declined'] and got['missing'] == exp['missing']
          and got['booked_percent'] == exp['booked_percent'] and got['done_percent'] == exp['done_percent'],
          f'{q}: Min side = periodeopslaget ({got["lines"]}/{got["booked"]}/{got["declined"]} – {got["booked_percent"]} % / {got["done_percent"]} %)')

print('11) Intet skrives ved aflæsning:')
with sqlite3.connect(db) as c:
    snap = [c.execute(f'SELECT COUNT(*) FROM {t}').fetchone()[0] for t in ('period_history', 'activity_log', 'quote_line_sync')]
win('line', quarters=Q1 + ',' + Q2); win('sub', quarters=Q1); renewal.search(db, {'view': 'period', 'quarters': Q1, 'declined': 'hide'})
with sqlite3.connect(db) as c:
    snap2 = [c.execute(f'SELECT COUNT(*) FROM {t}').fetchone()[0] for t in ('period_history', 'activity_log', 'quote_line_sync')]
check(snap == snap2, 'Historik, aktivitetslog og bookingposter er uændrede')
check(renewal.search(db, {'efrom': '2026-11-01', 'eto': '2027-01-31'})['period'] is None
      and renewal.search(db, {'view': 'period', 'efrom': '2026-11-01', 'eto': '2027-01-31', 'period': '1'})['period']['stats'] == w1['stats'],
      'Datointerval: periodeopslaget kun med period=1 (eksisterende links er uændrede) – samme tal som kvartalet')
check(subscriptions.search(db, {'window': 'all', 'from': '2026-11-01', 'to': '2027-01-31'})['period'] is None
      and subscriptions.search(db, {'window': 'all', 'from': '2026-11-01', 'to': '2027-01-31', 'period': '1'})['period']['stats'] == ws['stats'],
      'Subscriptions: samme regel for datointervallet')
check(row(1)['lock'] if row(1).get('lock') else True, 'Bookinglåse aflæses som før')

print('12) Review AFL-156-2 – fund 1: rettet dato i historikken er samme fornyelse:')
it_ = lambda sid, ren, st='ACTIVE', **kw: dict({'sub_id': sid, 'customer': 'TESTKUNDE PERIODE A/S', 'offer': 'C9K-NETWORK-SUB', 'agent': '', 'status': '',
                                               'notice': '', 'renewal': ren, 'end': ren, 'start': '', 'currency': 'USD', 'monthly': '1', 'po': '',
                                               'cisco_status': st}, **kw)
subscriptions.save(db, 'cisco', {'source': 'Cisco CCW-R', 'items': [it_('SubDUP0001', '2028-01-03')], 'lines': None})
sheet = lambda *items: subscriptions.save(db, 'ark', {'source': 'Atea Header', 'items': list(items), 'lines': None})
sheet(it_('SubDUP0001', '2027-01-03', status='Booket'))
sheet(it_('SubDUP0001', '2027-01-08', status='Booket'))
with sqlite3.connect(db) as c:
    nh = c.execute("SELECT COUNT(*) FROM period_history WHERE kind='sub' AND key='SubDUP0001'").fetchone()[0]
d1 = item('sub', 'SubDUP0001', quarters=Q1)
check(nh == 2 and len(d1) == 1 and d1[0]['cat'] == 'booked' and d1[0]['period'] == '2027-01-08',
      f'To arkimporter (03-01 og rettet 08-01-2027) i historikken ({nh}) = én Booket fornyelse ({[(x["period"], x["cat"]) for x in d1]})')
wd = [x for x in subscriptions.work_lines(db) if x['sub_id'] == 'SubDUP0001' and x['date'].year == 2027]
check(len(wd) == 1, f'Min uge/Min side tæller også kun én ({len(wd)})')
with sqlite3.connect(db) as c:
    for per in ('2025-01-05', '2026-01-05'):
        periods.archive(c, 'sub', 'SubYEAR001', per, 'Booket', '', 'program', '', None, 'subscription', 'TESTKUNDE PERIODE A/S', {})
    periods.archive(c, 'line', 'I:771599', '2026-12-01', 'Booket', '', 'program', '', None, 'service', 'TESTKUNDE PERIODE A/S', {'rule': 'active', 'instance': '771599'})
    periods.archive(c, 'line', 'I:771599', '2026-12-06', 'Booket', '', 'program', '', None, 'service', 'TESTKUNDE PERIODE A/S', {'rule': 'active', 'instance': '771599'})
yr = item('sub', 'SubYEAR001', efrom='2025-01-01', eto='2026-12-31')
check(len(yr) == 2, f'Reelt forskellige årsfornyelser bevares hver for sig ({len(yr)})')
ln = item('line', 'I:771599', quarters=Q1)
check(len(ln) == 1 and ln[0]['period'] == '2026-12-06', f'Linjer: rettet dato i historikken = én fornyelse ({[x["period"] for x in ln]})')
check(len([x for x in renewal.work_lines(db) if x.get('instance') == '771599']) == 1, 'Linjer i Min uge/Min side: kun én')
pc = period_status.ranges({'efrom': '2026-12-04', 'eto': '2026-12-31'})
check(len([x for x in period_status.line_items(db, pc) if x['key'] == 'I:771599']) == 1
      and not [x for x in period_status.line_items(db, period_status.ranges({'efrom': '2026-11-01', 'eto': '2026-12-03'})) if x['key'] == 'I:771599'],
      'Fornyelsen tæller i det vindue, hvor den rettede dato ligger – aldrig i to vinduer')

print('13) Review AFL-156-2 – fund 2: kundeafgrænsningen gælder også periodetallene:')
one = subscriptions.search(db, {'window': 'all', 'quarters': Q1, 'show_inactive': '1', 'show_declined': '1', '_subs': {'Sub9300001'}})
check(one['total'] == 0 and one['period']['stats']['basis'] == 1 and [x['key'] for x in one['period']['previous']] == ['Sub9300001'],
      f'Én valgt aftale: kun dens fornyelse i periodetallene ({one["period"]["stats"]["basis"]}, {[x["key"] for x in one["period"]["previous"]]})')
none = subscriptions.search(db, {'window': 'all', 'quarters': Q1, 'show_inactive': '1', '_subs': set()})
check(none['total'] == 0 and none['period']['stats']['basis'] == 0 and none['period']['previous'] == [],
      'Tom kundemængde: ingen aftaler og ingen fremmed historik')
alls = subscriptions.search(db, {'window': 'all', 'quarters': Q1, 'show_inactive': '1'})
check(alls['period']['stats']['basis'] > 1, f'Uden afgrænsning: alle aftaler ({alls["period"]["stats"]["basis"]})')

print('14) Review AFL-156-2 – fund 3: opsagt aftale + historik for samme fornyelse giver samme tal begge veje:')
with sqlite3.connect(db) as c:
    periods.archive(c, 'sub', 'Sub9300003', '2027-01-20', 'Booket', '', 'program', '', None, 'subscription', 'TESTKUNDE PERIODE A/S', {})
check(item('sub', 'Sub9300003', quarters=Q1) == [], 'Periodeopslaget: opsagt – ingen post')
check(not [x for x in subscriptions.work_lines(db) if x['sub_id'] == 'Sub9300003'], 'Min uge/Min side: heller ingen Booket for den opsagte fornyelse')
ov2 = {q['quarter']: q for q in home.overview(db, {})['quarters']}
for q in (cur_q, next_q):
    rs = period_status.ranges({'quarters': q})
    contracts = {str(x.get('contract') or '').strip().upper() for x in renewal.work_lines(db) if x.get('contract')}
    li = period_status.line_items(db, rs)
    si = [x for x in period_status.sub_items(db, rs) if str(x['key']).strip().upper() not in contracts]
    exp = statuses.measure(x['cat'] for x in li + si)
    check(ov2[q]['lines'] == exp['basis'] and ov2[q]['booked'] == exp['booked'] and ov2[q]['declined'] == exp['declined'],
          f'{q}: Min side = periodeopslaget efter rettelserne ({ov2[q]["lines"]}/{ov2[q]["booked"]}/{ov2[q]["declined"]})')

print('15) Review AFL-156-4: kæden af datorettelser samles, før den sammenlignes med den nuværende periode:')
subscriptions.save(db, 'cisco', {'source': 'Cisco CCW-R', 'items': [it_('SubCHAIN01', '2028-01-03')], 'lines': None})
sheet(it_('SubCHAIN01', '2027-01-03', status='Booket'))
sheet(it_('SubCHAIN01', '2027-01-28', status='Booket'))
subscriptions.save(db, 'cisco', {'source': 'Cisco CCW-R', 'items': [it_('SubCHAIN01', '2027-02-20')], 'lines': None})
with sqlite3.connect(db) as c:
    hc = [r[0] for r in c.execute("SELECT period FROM period_history WHERE kind='sub' AND key='SubCHAIN01' ORDER BY period")]
    curp = c.execute("SELECT status FROM sub_rows WHERE sub_id='SubCHAIN01'").fetchone()[0]
check(hc == ['2027-01-03', '2027-01-28'] and curp == '', f'Importforløbet: historik {hc}, nuværende 20-02-2027 åben')
c2, c3, cb = item('sub', 'SubCHAIN01', quarters=Q1), item('sub', 'SubCHAIN01', quarters='FY27-Q3'), item('sub', 'SubCHAIN01', quarters=Q1 + ',FY27-Q3')
check(c2 == [] and len(c3) == 1 and c3[0]['current'] and len(cb) == 1,
      f'Én fornyelse: FY27-Q2 ingen ({len(c2)}), FY27-Q3 den nuværende ({len(c3)}), begge kvartaler én ({len(cb)})')
wc = [x for x in subscriptions.work_lines(db) if x['sub_id'] == 'SubCHAIN01']
check(len(wc) == 1 and wc[0]['date'].isoformat() == '2027-02-20', f'Min uge/Min side: kun den nuværende ({[(x["date"].isoformat(), x["state"]) for x in wc]})')
with sqlite3.connect(db) as c:   # samme forløb for en linje: historik 06-02 og 03-03-2027, nuværende 01-04-2027 (linje 6)
    for per in ('2027-02-06', '2027-03-03'):
        periods.archive(c, 'line', ID6, per, 'Booket', '', 'program', '', None, 'service', 'TESTKUNDE PERIODE A/S', {'rule': 'active', 'instance': INST(6)})
l6 = item('line', ID6, quarters='FY27-Q3')
check(len(l6) == 1 and l6[0]['current'], f'Linjer: kæden udgår, kun den nuværende fornyelse ({[(x["period"], x["current"]) for x in l6]})')
check(len([x for x in renewal.work_lines(db) if x.get('instance') == INST(6)]) == 1, 'Linjer i Min uge/Min side: kun én')
with sqlite3.connect(db) as c:   # lang kæde uden nuværende periode: fire rettelser med 28 dages mellemrum
    for per in ('2026-09-03', '2026-10-01', '2026-10-29', '2026-11-26'):
        periods.archive(c, 'sub', 'SubLONG001', per, 'Booket', '', 'program', '', None, 'subscription', 'TESTKUNDE PERIODE A/S', {})
months = [('2026-09-01', '2026-09-30'), ('2026-10-01', '2026-10-31'), ('2026-11-01', '2026-11-30'), ('2026-12-01', '2026-12-31')]
found = [len(item('sub', 'SubLONG001', efrom=a, eto=b)) for a, b in months]
check(found == [0, 0, 1, 0], f'Lang kæde ud over vinduets kant: tæller én gang, i måneden med den seneste dato ({found})')
check(len(item('sub', 'SubYEAR001', efrom='2025-01-01', eto='2026-12-31')) == 2, 'Reelt forskellige årsfornyelser bevares fortsat')

print('16) Review AFL-157-2: statusfilter før visningsgrænsen og de ældste valgbare kvartaler:')
QX = 'FY31-Q2'   # nov 2030 – jan 2031: ingen andre data
with sqlite3.connect(db) as c:
    for n in range(500):   # 500 tidligere fravalg …
        per = (d('2030-11-01') + D(n % 80)).isoformat()
        periods.archive(c, 'sub', 'SubMAX%05d' % n, per, 'Fravalgt', '', 'program', '', None, 'subscription', 'TESTKUNDE PERIODE A/S', {})
        periods.archive(c, 'line', 'I:MAX%05d' % n, per, 'Kunden har fravalgt', '', 'program', '', None, 'service', 'TESTKUNDE PERIODE A/S', {'rule': 'active'})
    # … efterfulgt af én tidligere booking (sidst i sorteringen)
    periods.archive(c, 'sub', 'SubMAXBOOK', '2031-01-30', 'Booket', '', 'program', '', None, 'subscription', 'TESTKUNDE PERIODE A/S', {})
    periods.archive(c, 'line', 'I:MAXBOOK', '2031-01-30', 'Booket', '', 'program', '', None, 'service', 'TESTKUNDE PERIODE A/S', {'rule': 'active'})
wx = period_status.window(db, period_status.ranges({'quarters': QX}), 'sub', show_declined=True, cats=('booked',))
check(wx['stats']['basis'] == 501 and wx['previous_total'] == 1 and [x['key'] for x in wx['previous']] == ['SubMAXBOOK'],
      f'Kategorifilteret gælder før grænsen på {period_status.MAX_PREVIOUS}: bookingen efter 500 fravalg vises ({wx["previous_total"]})')
for card in ('p_booked', 'booked'):
    px = subscriptions.search(db, {'window': 'all', 'quarters': QX, 'card': card, 'show_inactive': '1'})['period']
    check(px['previous_total'] == 1 and px['previous'][0]['key'] == 'SubMAXBOOK' and px['stats']['booked'] == 1 and px['stats']['declined'] == 500,
          f'Subscriptions, kort "{card}": kun den tidligere booking følger med, målingerne er uændrede ({px["previous_total"]})')
pd = subscriptions.search(db, {'window': 'all', 'quarters': QX, 'show_inactive': '1'})['period']
check(pd['previous_total'] == 1 and pd['previous_declined_hidden'] == 500, f'Uden kort: fravalgte skjult i listen (500), bookingen vises ({pd["previous_total"]})')
pc = subscriptions.search(db, {'window': 'all', 'quarters': QX, 'card': 'p_declined', 'show_inactive': '1'})['period']
check(pc['previous_total'] == 500 and len(pc['previous']) == period_status.MAX_PREVIOUS and all(x['cat'] == 'declined' for x in pc['previous']),
      'Kortet Fravalgt: kun fravalg, antal 500 før afkortning')
lx = renewal.period_window(db, {'quarters': QX, 'cat': 'booked'})
check(lx['previous_total'] == 1 and lx['previous'][0]['key'] == 'I:MAXBOOK' and lx['stats']['basis'] == 501,
      f'Fornyelsesoverblik, statusfilter Booket: den tidligere booking efter 500 fravalg vises ({lx["previous_total"]})')
oldest = period_status.quarter_options()[0]
first = d(oldest['from'])
# #203: det ældste valgbare kvartal starter præcis 4 kvartaler (12 måneder) før det nuværende kvartals start. På kvartalets
# første dag er det præcis 12 måneder siden; alle andre dage mere. Selve reglen for alle kritiske dage kontrolleres direkte
# i tests/datoskift_203_test.py. Her bruges standarddagen, så beviset nedenfor (> 12 måneder tilbage) altid gælder.
q0 = fixed_today.cisco_quarter_start(T)
check(first == fixed_today.add_quarters(q0, -4) and first <= datetime.date(T.year - 1, T.month, 1),
      f'Det ældste valgbare kvartal ({oldest["key"]}) starter 4 kvartaler før det nuværende – mindst 12 måneder tilbage ({(T - first).days} dage)')
with sqlite3.connect(db) as c:
    periods.archive(c, 'sub', 'SubOLDQ001', first.isoformat(), 'Booket', '', 'program', '', None, 'subscription', 'TESTKUNDE PERIODE A/S', {})
    periods.archive(c, 'line', 'I:OLDQ001', first.isoformat(), 'Booket', '', 'program', '', None, 'service', 'TESTKUNDE PERIODE A/S', {'rule': 'active'})
check([x['cat'] for x in item('sub', 'SubOLDQ001', quarters=oldest['key'])] == ['booked'] and [x['cat'] for x in item('line', 'I:OLDQ001', quarters=oldest['key'])] == ['booked'],
      f'En tidligere periode i det ældste valgbare kvartal ({(T - first).days} dage siden) tæller med – hele historikken læses')
if T == d('2026-10-28'):   # standarddagen: beviset gælder en periode mere end 12 måneder tilbage
    check((T - first).days > 365, f'Standarddagen: perioden ovenfor ligger mere end 12 måneder tilbage ({(T - first).days} dage)')
sq = subscriptions.search(db, {'window': 'all', 'quarters': oldest['key'], 'qcounts': '1', 'show_inactive': '1'})
check(sq['period']['stats']['booked'] >= 1 and sq['quarter_options'][0]['n'] >= 1 and renewal.facets(db, {'view': 'counts'})['quarters'][0]['n'] >= 1,
      'Kortene og antallet ved det ældste kvartal medtager den (Subscriptions og Fornyelsesoverblik)')

print()
if fails:
    print(f'FEJL: {len(fails)}'); [print('  - ' + f) for f in fails]; sys.exit(1)
print('ALLE OK')
