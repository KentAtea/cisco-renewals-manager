"""v1.30.0: fælles aktivitetslog (roadmap punkt 10, #28). Kun opdigtede data.
Kør fra repo-roden: python tests/activity_test.py"""
import os, sys, sqlite3, datetime, io, threading
sys.path.insert(0, os.path.abspath('.'))
import activity, ccwr_lines, pmc, renewal, home, subscriptions
import openpyxl
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import xlsxwriter

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/activity.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
ccwr_lines.setup(db); pmc.setup(db); renewal.setup(db); home.setup(db); subscriptions.setup(db)
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
def q(sql, *a):
    with sqlite3.connect(db) as c: return c.execute(sql, a).fetchall()
def events(**kw):
    w = ' AND '.join(f'{k}=?' for k in kw) or '1'
    return q(f'SELECT action,entity_type,entity_key,field,old_value,new_value,actor,actor_kind,ref,period FROM activity_log WHERE {w} ORDER BY id', *kw.values())

HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def dmy(days): return (T + datetime.timedelta(days=days)).strftime('%d-%b-%Y')
def svc(n, end):
    return {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9%07d' % n, 'Status': 'ACTIVE', 'End Date': dmy(end), 'PAK/Serial Number': 'FOCP%04d' % n,
            'Instance Number': str(990100 + n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '778',
            'End Customer Name': 'TESTKUNDE GAMMA A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
def cisco_svc(ends):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, (n, end) in enumerate(sorted(ends.items())): ws.write_row(5 + i, 0, [svc(n, end).get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
    renewal.rebuild(db)
def pmc_item(n, end, status='', comment=''):
    return {'row_number': n, 'customer': 'TESTKUNDE GAMMA A/S', 'product': 'C9300-48P', 'serial': 'FOCP%04d' % n, 'instance': str(990100 + n), 'service': 'SNT',
            'expiry': (T + datetime.timedelta(days=end)).strftime('%d-%m-%Y'), 'owner': 'Bo', 'customer_status': status, 'comment': comment,
            'opportunity': '500', 'selection': 'Tilvalgt'}
def line(n):
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        return dict(c.execute('SELECT * FROM renewal_rows WHERE instance=?', (str(990100 + n),)).fetchone())
def upd(ns, **kw):
    return renewal.update(db, {'rids': [line(n)['rid'] for n in ns], 'build': renewal.current_build(db), **kw})

print('1) Hændelser fra Fornyelsesoverblikket bærer aktøren fra serveren:')
cisco_svc({1: 40, 2: 50, 3: 60, 4: 70})
pmc.save_import(db, 'pmc.xlsx', [pmc_item(4, 70, 'Afventer kunden', 'fra arket')], {}, {}); renewal.rebuild(db)
activity.set_context('Anna', 'testprofil')
upd([1], field='customer_status', value='Afventer kunden')
e = events(entity_key=line(1)['ident'])
check(len(e) == 1 and e[0][:6] == ('line_status', 'line', line(1)['ident'], 'customer_status', '', 'Afventer kunden') and e[0][6:8] == ('Anna', 'testprofil'),
      f'Status ændret: før/efter, person og "testprofil" ({e})')
check(e[0][9] == line(1)['end_iso'][:10], 'Hændelsen hører til linjens periode (Ciscos slutdato)')
upd([1], field='customer_status', value='Afventer kunden')
check(len(events(entity_key=line(1)['ident'])) == 1, 'Samme værdi igen giver ingen ny hændelse (ingen dobbeltregistrering)')
activity.set_context('Bo', 'testprofil')
upd([1, 2, 3], field='comment', value='Ringet til kunden')
e = events(action='line_comment')
check(len(e) == 3 and all(x[6] == 'Bo' and x[8].startswith('Massehandling') for x in e), f'Massehandling: én hændelse pr. linje med fælles reference ({len(e)})')
upd([4], field='customer_status', value='Booket')
e = events(entity_type='line', entity_key=line(4)['ident'])
check(e and e[-1][4:6] == ('Afventer kunden', 'Booket'), f'PMC-linje rettet i overblikket: før = arkets værdi ({e[-1:]})')
upd([4], action='follow_pmc', field='customer_status')
e = events(action='line_follow_pmc')
check(len(e) == 1 and e[0][4:6] == ('Booket', 'Afventer kunden'), f'"Følg PMC-arket igen" logges med før/efter ({e})')

print('2) Ændringen og hændelsen hører sammen (alt eller intet):')
n0 = len(events())
try:
    renewal.update(db, {'rids': [line(1)['rid']], 'build': 'forældet', 'field': 'customer_status', 'value': 'Booket'})
except renewal.Stale:
    pass
check(len(events()) == n0 and line(1)['customer_status'] == 'Afventer kunden', 'Afvist gem (forældet liste): ingen ændring og ingen hændelse')

print('3) PMC-ark og subscriptions:')
pid = q('SELECT id FROM pmc_rows LIMIT 1')[0][0]
activity.set_context('Carl', 'testprofil')
pmc.update_line(db, pid, 'comment', 'Ny kommentar i PMC-ark')
e = events(entity_type='pmc_line')
check(len(e) == 1 and e[0][0] == 'line_comment' and e[0][5] == 'Ny kommentar i PMC-ark' and e[0][6] == 'Carl', f'PMC-ark-visningen logges ({e})')
subscriptions.save(db, 'cisco', {'source': 'Cisco CCW-R', 'lines': None, 'items': [
    {'sub_id': 'Sub7000001', 'customer': 'TESTKUNDE ALFA A/S', 'offer': 'X', 'agent': '', 'status': '', 'notice': '', 'renewal': (T + datetime.timedelta(days=30)).isoformat(),
     'end': '', 'start': '', 'currency': 'USD', 'monthly': '1', 'po': '', 'cisco_status': 'ACTIVE'}]})
subscriptions.edit(db, 'Sub7000001', 'status', 'I gang'); subscriptions.edit(db, 'Sub7000001', 'agent', 'Anna')
e = events(entity_type='subscription')
check([x[0] for x in e] == ['sub_status', 'sub_agent'] and e[0][9] == (T + datetime.timedelta(days=30)).isoformat(), f'Subscription-status og ansvarlig logges med periode ({e})')

print('4) Loggen kan kun tilføjes til og kan kontrolleres:')
with sqlite3.connect(db) as c:
    v = activity.verify(c)
check(v['ok'] and v['count'] == len(events()), f'Kontrol: intakt ({v["message"]})')
for sql in ('UPDATE activity_log SET actor="X"', 'DELETE FROM activity_log', 'UPDATE activity_seal SET hash="x"', 'DELETE FROM activity_seal'):
    try:
        with sqlite3.connect(db) as c: c.execute(sql)
        check(False, 'Afvist: ' + sql)
    except sqlite3.DatabaseError:
        check(True, 'Databasen afviser: ' + sql.split(' SET')[0])
cp = db + '.copy'
with sqlite3.connect(db) as src, sqlite3.connect(cp) as dst: src.backup(dst)
with sqlite3.connect(cp) as c:
    c.execute('DROP TRIGGER activity_log_no_update'); c.execute("UPDATE activity_log SET actor='Snyd' WHERE id=2")
    v = activity.verify(c)
check(not v['ok'] and v['broken_at'] == 2, f'En ændring uden om programmet opdages ({v["message"]})')
os.remove(cp)

print('5) Samtidige skrivninger bryder ikke kæden:')
def worker(name):
    activity.set_context(name, 'testprofil')
    for i in range(25):
        activity.log_db(db, 'export', 'export', f'{name}-{i}')
ts = [threading.Thread(target=worker, args=(n,)) for n in ('Anna', 'Bo', 'Carl', 'Dorthe')]
[t.start() for t in ts]; [t.join() for t in ts]
with sqlite3.connect(db) as c:
    v = activity.verify(c)
check(v['ok'] and len(events(action='export')) == 100, f'4 tråde × 25 hændelser: kæden er intakt ({v["message"]})')

print('6) Historik pr. enhed og ældre registreringer:')
with sqlite3.connect(db) as c:
    c.execute("INSERT INTO pmc_status_events(line_key,owner,customer,old_status,new_status,expiry,opportunity,changed,source) VALUES(?,?,?,?,?,?,?,?,?)",
              ('R|' + line(3)['ident'], 'Bo', 'TESTKUNDE GAMMA A/S', '', 'Afventer kunden', '', '', '2000-01-01T10:00:00', 'renewal'))
    h = activity.entity(c, [('line', line(3)['ident'])])
check(any(x.get('legacy') and x['actor'] == '' and 'før' in x['actor_kind'] for x in h), 'Ældre statusskift vises uden person ("før v1.30.0") – der opdigtes ingen')
check(any(x['action'] == 'line_comment' and x['actor'] == 'Bo' for x in h) and h[0]['ts'] >= h[-1]['ts'], 'Nye hændelser vises med person, nyeste først')
cisco_svc({1: 40 + 365, 2: 50, 3: 60, 4: 70})   # Cisco forlænger linje 1: ny periode
with sqlite3.connect(db) as c:
    h = activity.entity(c, [('line', line(1)['ident'])])
check(any(x['action'] == 'period_closed' and x['old_value'] == 'Afventer kunden' and x['source'] == 'automatisk' for x in h),
      'Ny periode hos Cisco: "Periode lukket" vises som automatisk hændelse fra periodehistorikken')
with sqlite3.connect(db) as c:
    s = activity.search(c, {'actor': 'Bo'})
check(s['total'] == 30 and all(r['actor'] == 'Bo' for r in s['rows']), f'Søgning i hele loggen på person: 5 rettelser + 25 eksporter ({s["total"]})')
with sqlite3.connect(db) as c:
    s = activity.search(c, {'q': 'Sub7000001'})
check(s['total'] == 2, 'Søgning på nøgle (Subscription ID)')

print('7) Ukendt hændelse afvises:')
try:
    with sqlite3.connect(db) as c: activity.log(c, 'opfundet', 'line', 'x')
    check(False, 'Ukendt hændelse afvises')
except ValueError:
    check(True, 'Ukendt hændelse afvises (fast hændelseskatalog)')

print('\nALLE OK' if not fails else f'\n{len(fails)} FEJL')
sys.exit(1 if fails else 0)
