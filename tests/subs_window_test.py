"""v1.22.0: Subscriptions-overblik efter samme model som Fornyelsesoverblikket (Renewal Date, 12-måneders vindue, Min uge).
Kun opdigtede data. Kør fra repo-roden: python tests/subs_window_test.py
#203: fast dato (tests/fixed_today.py); tests/datoskift_203_test.py kører den også på kvartalsskift og andre kritiske dage."""
import os, sys, io, sqlite3, datetime
import fixed_today
T = fixed_today.install('2026-12-15')   # midt i et kvartal; CRM_TEST_TODAY vælger en anden dag
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import ccwr_lines, pmc, renewal, home, subscriptions

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/subswin.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
ccwr_lines.setup(db); pmc.setup(db); renewal.setup(db); home.setup(db); subscriptions.setup(db)
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg); fails.append(msg) if not ok else None
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
check('Subscription End of Change/Renew Date' in HDR and 'Renewal Date' in HDR, 'Ciscos eksport har Renewal Date og frist-kolonnen')
def d(days): return (T + datetime.timedelta(days=days)).strftime('%d-%b-%Y')
def sub(n, renewal_days=None, end_days=None, deadline_days=None, status='ACTIVE'):
    return {'Product /Offer Name': 'E3-N-AIRDNAA', 'Subscription ID/Contract Number': 'Sub%07d' % n, 'Status': status,
            'Renewal Date': d(renewal_days) if renewal_days is not None else '', 'End Date': d(end_days if end_days is not None else (renewal_days or 0) - 1),
            'Subscription End of Change/Renew Date': d(deadline_days) if deadline_days is not None else '',
            'Instance Number': str(880000 + n), 'End Customer ID': '777', 'End Customer Name': 'TESTKUNDE OMEGA A/S', 'Item Type': 'Software',
            'Major/Minor': 'Major', 'Quantity': '1', 'Currency': 'USD', 'Monthly Cost': '100'}
rows = [sub(1, 30, deadline_days=12), sub(2, -30), sub(3, -30), sub(4, 500), sub(5, -500), sub(6, None, end_days=60), sub(7, 45, status='CANCELLED'),
        sub(8, -60, status='EXPIRED'), sub(9, 70, deadline_days=-3), sub(10, None, end_days=None)]
rows[9]['End Date'] = ''
rows[0]['Product /Offer Name'] = 'C9K-NETWORK-SUB'  # ikke en EA – bruges til testen for dobbelttælling
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for n, r in enumerate(rows): ws.write_row(5 + n, 0, [r.get(h, '') for h in HDR])
wb.close()
p = ccwr_lines.preview(db, b.getvalue(), 'subs.xlsx')
ccwr_lines.confirm(db, p['token'], 'subs.xlsx', '', 'subscription')
subscriptions.edit(db, 'Sub0000003', 'status', 'Booket')
subscriptions.edit(db, 'Sub0000001', 'agent', 'Anna')
subscriptions.edit(db, 'Sub0000002', 'agent', 'Anna')

print('1) Tidsvindue efter Renewal Date:')
allr = {x['sub_id']: x for x in subscriptions.search(db, {'window': 'all', 'show_inactive': '1', 'show_declined': '1'}, _raw=True)}
W = {k: v['window'] for k, v in allr.items()}
check(W['Sub0000001'] == 'fyrr' and W['Sub0000002'] == 'pyrr' and W['Sub0000003'] == 'pyrr_done', 'Næste 12 mdr. / udløbet ikke booket / udløbet og booket')
check(W['Sub0000004'] == 'later' and W['Sub0000005'] == 'history' and W['Sub0000010'] == 'nodate', 'Senere / historik / uden dato')
check(W['Sub0000006'] == 'fyrr', 'Mangler Renewal Date: End Date bruges')
r = subscriptions.search(db, {'window': 'counts'})
ids = {x['sub_id'] for x in r['rows']}
check(ids == {'Sub0000001', 'Sub0000002', 'Sub0000006', 'Sub0000009'}, f'Standardvisning: næste 12 mdr. + ubookede seneste 12 mdr. ({sorted(ids)})')
check(r['window_counts']['counts'] == 4 and r['window_counts']['later'] == 1 and r['window_counts']['history'] == 1, f"Kort med antal pr. vindue: {r['window_counts']}")
check(subscriptions.search(db, {})['total'] == subscriptions.search(db, {'window': 'all'})['total'] and subscriptions.search(db, {})['total'] > 4,
      'Andre moduler (fx Kundekartotek) ser stadig alle subscriptions')

print('2) Frist for ændring/opsigelse:')
check(allr['Sub0000001']['change_deadline'] == (T + datetime.timedelta(days=12)).isoformat() and allr['Sub0000001']['deadline_days'] == 12, 'Frist hentes fra Ciscos eksport (om 12 dage)')
check(allr['Sub0000009']['deadline_days'] == -3, 'Overskredet frist kan ses (-3 dage)')
check(allr['Sub0000002']['deadline_days'] is None, 'Uden frist i eksporten: intet mærke')

print('3) Min uge:')
wl = {x['sub_id']: x for x in subscriptions.work_lines(db)}
check(set(wl) == {'Sub0000001', 'Sub0000002', 'Sub0000003', 'Sub0000006', 'Sub0000008', 'Sub0000009'}, f'Med i Min uge: vinduet inkl. booket/udløbet ({sorted(wl)})')
check('Sub0000007' not in wl, 'Opsagt (CANCELLED) tæller aldrig')
check(wl['Sub0000003']['state'] == 'booked' and wl['Sub0000008']['state'] == 'lost' and wl['Sub0000002']['state'] == 'open', 'Booket / udløbet = tabt / åben')
check(all(x['value'] == 0 and x['kind'] == 'subscription' for x in wl.values()), 'Tælles som antal (intet beløb)')
ov = home.overview(db, {})
qs = ov['quarters']
nsub = sum(q['sub_lines'] for q in qs)
want = sum(1 for x in wl.values() for q in qs if q['start'] <= x['date'].isoformat() <= q['end'])
check(nsub == want and nsub >= 1, f'Kvartalskortene tæller subscriptions ({nsub})')
check(sum(f['sub'] for f in ov['forecast']) >= 4, 'Prognosen tæller subscriptions pr. måned')
check(ov['kpi']['overdue']['count'] == 0, 'Kortene øverst (som åbner Fornyelsesoverblikket) tæller ikke subscriptions')
check(ov['fun']['team']['missing_sub'] >= 1, 'Konkurrencens "Mangler at booke" tæller subscriptions for sig')
check('Anna' in ov['owners'], 'Agent på en subscription kan vælges under "Vis for"')
mine = home.overview(db, {'me': 'Anna'})
check(sum(q['sub_lines'] for q in mine['quarters']) >= 1 and sum(f['sub'] for f in mine['forecast']) == 2, 'Vis for: kun egne subscriptions')
check(ov['subscriptions']['all'] == 4, f"Kortet 'Subscriptions kræver handling' bruger tidsvinduet ({ov['subscriptions']})")

print('4) Ens livscyklus og ingen dobbelttælling:')
subscriptions.edit(db, 'Sub0000008', 'status', 'I gang')   # Cisco siger EXPIRED, men nogen har sat "I gang"
subscriptions.edit(db, 'Sub0000007', 'status', 'Booket')   # Cisco siger CANCELLED
allr = {x['sub_id']: x for x in subscriptions.search(db, {'window': 'all', 'show_inactive': '1', 'show_declined': '1'}, _raw=True)}
wl = {x['sub_id']: x for x in subscriptions.work_lines(db)}
check(allr['Sub0000008']['window'] == 'pyrr_done' and wl['Sub0000008']['state'] == 'lost', 'Cisco EXPIRED behandles som udløbet overalt – også med en anden intern status')
check('Sub0000007' not in wl, 'Cisco CANCELLED tæller aldrig – også med intern status "Booket"')
st = subscriptions.search(db, {'window': 'all', 'show_inactive': '1'})['stats']
check(st['expired'] == 1 and st['cancelled'] == 1, f"Subscriptions-overblikkets kort bruger samme regel ({st['expired']} udløbet, {st['cancelled']} opsagt)")
before = sum(q['sub_lines'] for q in home.overview(db, {})['quarters'])
svc = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': 'Sub0000001', 'Status': 'ACTIVE', 'End Date': d(30), 'PAK/Serial Number': 'FOCS0001',
       'Instance Number': '990001', 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'L0SPT', 'End Customer ID': '777', 'End Customer Name': 'TESTKUNDE OMEGA A/S',
       'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
b2 = io.BytesIO(); wb = xlsxwriter.Workbook(b2, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR); ws.write_row(5, 0, [svc.get(h, '') for h in HDR]); wb.close()
p = ccwr_lines.preview(db, b2.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
ov = home.overview(db, {})
after = sum(q['sub_lines'] for q in ov['quarters'])
lines_q = sum(q['lines'] for q in ov['quarters'])
check(after == before - 1, f'Subscription med indbygget support, der tæller som service-linje, tælles ikke to gange ({before} -> {after})')
with sqlite3.connect(db) as c:
    rule = c.execute("SELECT rule FROM renewal_rows WHERE instance='990001'").fetchone()[0]
check(rule == 'active' and lines_q == after + 1, f'Linjen tæller én gang – som service-linje i Fornyelsesoverblikket ({rule})')

print('5) Udløbet hos Cisco: kan bookes i 30 dage:')
iso = lambda n: (T + datetime.timedelta(days=n)).isoformat()
with sqlite3.connect(db) as c:
    for sid, end, st in (('Sub0000011', -10, 'Expired'), ('Sub0000012', -10, 'Booket'), ('Sub0000013', -31, 'Expired'), ('Sub0000014', -30, 'Expired')):
        c.execute("INSERT INTO sub_rows(sub_id,customer,offer,agent,status,notice,renewal,end,start,currency,monthly,po,cisco_status) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)",
                  (sid, 'TESTKUNDE SIGMA A/S', 'C9K-NETWORK-SUB', 'Bo', st, '', iso(end + 1), iso(end), iso(end - 365), 'USD', '100', '', 'EXPIRED'))
allr = {x['sub_id']: x for x in subscriptions.search(db, {'window': 'all', 'show_inactive': '1', 'show_declined': '1'}, _raw=True)}
wl = {x['sub_id']: x for x in subscriptions.work_lines(db)}
check(allr['Sub0000011']['grace_left'] == 20 and allr['Sub0000011']['window'] == 'pyrr' and wl['Sub0000011']['state'] == 'open',
      'Udløbet for 10 dage siden: åben mulighed (20 dage tilbage)')
check(allr['Sub0000014']['grace_left'] == 0 and wl['Sub0000014']['state'] == 'open', 'Dag 30 efter udløb: stadig åben (sidste dag)')
check(allr['Sub0000013']['grace_left'] is None and allr['Sub0000013']['window'] == 'pyrr_done' and wl['Sub0000013']['state'] == 'lost', 'Udløbet for 31 dage siden: tabt')
check(wl['Sub0000012']['state'] == 'booked', 'Booket inden for de 30 dage: tæller som booket')
dflt = {x['sub_id'] for x in subscriptions.search(db, {'window': 'counts'})['rows']}
check('Sub0000011' in dflt and 'Sub0000013' not in dflt, 'Standardvisningen viser udløbne inden for 30 dage, men ikke ældre')
foc = {x['sub_id'] for x in subscriptions.search(db, {'window': 'counts', 'card': 'focus'})['rows']}
check('Sub0000011' in foc and 'Sub0000012' not in foc and 'Sub0000013' not in foc, '"Kræver handling" medtager udløbne, der stadig kan bookes')
ov = home.overview(db, {'me': 'Bo'})
check(ov['fun']['team']['missing_sub'] >= 2 or sum(q['sub_open'] for q in ov['quarters']) >= 2, 'Min uge: udløbne inden for 30 dage tæller som "mangler at booke"')

print('6) Booket subscription efter 30-dages-fristen:')
with sqlite3.connect(db) as c:
    for sid, end in (('Sub0000015', -30), ('Sub0000016', -31)):
        c.execute("INSERT INTO sub_rows(sub_id,customer,offer,agent,status,notice,renewal,end,start,currency,monthly,po,cisco_status) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)",
                  (sid, 'TESTKUNDE TAU A/S', 'C9K-NETWORK-SUB', 'Carl', 'Booket', '', iso(end + 1), iso(end), iso(end - 365), 'USD', '100', '', 'EXPIRED'))
allr = {x['sub_id']: x for x in subscriptions.search(db, {'window': 'all', 'show_inactive': '1', 'show_declined': '1'}, _raw=True)}
wl = {x['sub_id']: x for x in subscriptions.work_lines(db)}
check(wl['Sub0000015']['state'] == 'booked' and wl['Sub0000016']['state'] == 'booked', 'Booket + Cisco EXPIRED: booket på dag 30 og stadig booket på dag 31')
check(allr['Sub0000016']['window'] == 'pyrr_done' and allr['Sub0000015']['window'] == 'pyrr_done', 'Begge ligger under "udløbet, booket/fravalgt" (tæller ikke som åben)')
r = subscriptions.search(db, {'window': 'all', 'show_inactive': '1', 'q': 'TESTKUNDE TAU'})
check(r['stats']['booked'] == 2 and r['stats']['expired'] == 0, f"Statuskortene viser dem som Booket ({r['stats']['booked']} booket, {r['stats']['expired']} udløbet)")
foc = {x['sub_id'] for x in subscriptions.search(db, {'window': 'counts', 'card': 'focus'})['rows']}
check(not ({'Sub0000015', 'Sub0000016'} & foc), 'Bookede er ikke under "Kræver handling"')
mine = home.overview(db, {'me': 'Carl'})
# #203: Min uge viser kun det nuværende og det næste Cisco-kvartal (ejerens bekræftelse 01-11-2026). En subscription tæller
# på sin fornyelsesdato (regel #153), så de to bookede (fornyelse for 29 og 30 dage siden) er kun med, når datoen ligger i
# det nuværende kvartal. De første 30 dage af et kvartal hører de til forrige kvartal og vises ikke i Min uge.
q0 = fixed_today.cisco_quarter_start(T); shown = (q0, fixed_today.add_quarters(q0, 2) - datetime.timedelta(days=1))
exp_booked = sum(shown[0] <= T + datetime.timedelta(days=n) <= shown[1] for n in (-29, -30))
check(len(mine['quarters']) == 2 and [home._quarter_bounds(q['quarter']) for q in mine['quarters']] == [(q0, fixed_today.add_quarters(q0, 1) - datetime.timedelta(days=1)), (fixed_today.add_quarters(q0, 1), shown[1])],
      f"Min uge viser det nuværende og det næste kvartal ({[q['quarter'] for q in mine['quarters']]})")
check(sum(q['sub_booked'] for q in mine['quarters']) == exp_booked and sum(q['sub_open'] for q in mine['quarters']) == 0,
      f"Min uge tæller de bookede, hvis fornyelse ligger i de viste kvartaler, som booket – ingen som åbne ({exp_booked} af 2)")
with sqlite3.connect(db) as c:
    c.execute("UPDATE sub_rows SET status='Fravalgt' WHERE sub_id='Sub0000016'")
check({x['sub_id']: x for x in subscriptions.work_lines(db)}['Sub0000016']['state'] == 'lost', 'Fravalgt efter fristen: tabt')
check(subscriptions.search(db, {'window': 'all', 'show_inactive': '1', 'q': 'Sub0000007'})['stats']['cancelled'] == 1, 'Opsagt (CANCELLED) med intern "Booket" er stadig opsagt')

print('7) Cisco-import overskriver ikke "Booket" med "Expired":')
it = lambda sid, st: {'sub_id': sid, 'customer': 'TESTKUNDE PHI A/S', 'offer': 'C9K-NETWORK-SUB', 'agent': '', 'status': '', 'notice': '', 'renewal': iso(-39),
                      'end': iso(-40), 'start': iso(-405), 'currency': 'USD', 'monthly': '1', 'po': '', 'cisco_status': st}
subscriptions.save(db, 'a', {'source': 'Cisco CCW-R', 'items': [it('Sub0000020', 'ACTIVE'), it('Sub0000021', 'ACTIVE'), it('Sub0000022', 'ACTIVE')], 'lines': None})
subscriptions.edit(db, 'Sub0000020', 'status', 'Booket')
subscriptions.edit(db, 'Sub0000021', 'status', 'I gang')
subscriptions.edit(db, 'Sub0000022', 'status', 'Booket')
subscriptions.save(db, 'b', {'source': 'Cisco CCW-R', 'items': [it('Sub0000020', 'EXPIRED'), it('Sub0000021', 'EXPIRED'), it('Sub0000022', 'CANCELLED')], 'lines': None})
with sqlite3.connect(db) as c:
    st = dict(c.execute("SELECT sub_id,status FROM sub_rows WHERE sub_id IN ('Sub0000020','Sub0000021','Sub0000022')").fetchall())
    cs = c.execute("SELECT cisco_status FROM sub_rows WHERE sub_id='Sub0000020'").fetchone()[0]
check(st['Sub0000020'] == 'Booket' and cs == 'EXPIRED', 'Booket + Cisco EXPIRED ved import: status forbliver Booket (Ciscos status står for sig)')
check(st['Sub0000021'] == 'Expired', 'Ikke booket + Cisco EXPIRED ved import: bliver Expired som hidtil')
check(st['Sub0000022'] == 'Cancelled', 'Cisco CANCELLED overskriver stadig – også Booket')
wl = {x['sub_id']: x for x in subscriptions.work_lines(db)}
check(wl['Sub0000020']['state'] == 'booked' and wl['Sub0000021']['state'] == 'lost' and 'Sub0000022' not in wl, 'Min uge: booket / tabt (40 dage efter udløb) / opsagt tæller ikke')

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
