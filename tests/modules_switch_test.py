"""v1.21.0: Min uge, kvartalsmål, konkurrence, KAM-pakke, Kundekartotek og PMC-assistenten bruger Fornyelsesoverblikket fra
skiftedatoen – plus tabte PYRR-linjer, datakvalitet og licenser som antal. Kun opdigtede data.
Kør fra repo-roden: python tests/modules_switch_test.py"""
import os, sys, io, sqlite3, datetime
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import ccwr_lines, pmc, renewal, recon, home, koncern, pmc_assistant, kam

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/switch.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
ccwr_lines.setup(db); pmc.setup(db); renewal.setup(db); home.setup(db)
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg); fails.append(msg) if not ok else None
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
T = datetime.date.today()
def d(days): return (T + datetime.timedelta(days=days)).strftime('%d-%b-%Y')
def line(i, days, **kw):
    r = {'Product /Offer Name': 'C9300-24P-E', 'Subscription ID/Contract Number': '9300%d' % i, 'Status': 'ACTIVE', 'End Date': d(days),
         'PAK/Serial Number': 'FOCS%04d' % i, 'Instance Number': str(6000 + i), 'Service SKU': 'CON-SNT-C93002PE', 'Service Level/Offer Type': 'SNT',
         'End Customer ID': '444', 'End Customer GU': '400', 'End Customer Name': 'TESTKUNDE DELTA A/S', 'End Customer GU Name': 'TESTKUNDE DELTA KONCERN',
         'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
    r.update(kw); return r
def imp(rows, name, cat):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for n, r in enumerate(rows): ws.write_row(5 + n, 0, [r.get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), name)
    return ccwr_lines.confirm(db, p['token'], name, '', cat)
imp([line(1, 20), line(2, 40), line(3, -30), line(4, -60), line(5, 50)], 'svc.xlsx', 'service')     # 6005 ikke i PMC
imp([line(10, 25, **{'Product /Offer Name': 'C9300-DNA-E-24', 'Item Type': 'Software', 'Service SKU': 'C9300-DNA-E-24-3Y',
                      'Service Level/Offer Type': 'SSTC', 'Instance Number': '6010'})], 'lic.xlsx', 'license')
with sqlite3.connect(db) as c:
    cols = {x[1] for x in c.execute('PRAGMA table_info(pmc_rows)')}
    iid = c.execute("INSERT INTO pmc_imports(filename,imported,row_count,mapping) VALUES('pmc.xlsx',?,4,'{}')", (T.isoformat(),)).lastrowid
    def prow(inst, ser, val, status=''):
        v = {'import_id': iid, 'customer': 'TESTKUNDE DELTA A/S', 'product': 'C9300-24P-E', 'serial': ser, 'instance': inst, 'expiry': d(20),
             'owner': 'ANDA', 'opportunity': str(val), 'selection': 'Tilvalgt', 'service': 'SNT', 'quantity': '1', 'customer_status': status}
        v = {k: x for k, x in v.items() if k in cols}
        c.execute(f'INSERT INTO pmc_rows({",".join(v)}) VALUES({",".join("?" for _ in v)})', list(v.values()))
    prow('6001', 'FOCS0001', 667, 'Booket'); prow('6002', 'FOCS0002', 667); prow('6003', 'FOCS0003', 500, 'Anden partner'); prow('6004', 'FOCS0004', 400)

print('Beslutning 2–4 i Fornyelsesoverblikket:')
renewal.rebuild(db, force=True)
with sqlite3.connect(db) as c:
    c.row_factory = sqlite3.Row
    R = {r['instance']: dict(r) for r in c.execute('SELECT * FROM renewal_rows')}
check(R['6003']['rule'] == 'pyrr_lost' and R['6003']['counts'] == 0, 'PYRR med status "Anden partner" -> "PYRR tabt", tæller ikke')
check(R['6004']['rule'] == 'expired' and R['6004']['counts'] == 1, 'PYRR uden status tæller stadig')
renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'build': renewal.current_build(db), 'rids': [R['6004']['rid']], 'field': 'customer_status', 'value': 'Kunden har fravalgt'})
check(renewal.search(db, {'view': 'pyrr_lost'})['total'] == 2, 'Tabt status sat i programmet -> straks "PYRR tabt"')
renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'build': renewal.current_build(db), 'rids': [R['6004']['rid']], 'field': 'customer_status', 'value': ''})
cards = renewal.search(db, {})['cards']
check(cards['dq_noprice'] == 1, f"Datakvalitet: 1 service-linje uden listepris (6005 – ingen sammenlignelig PMC-pris) ({cards['dq_noprice']})")
check(cards['unassigned'] == 0, 'Datakvalitet: ingen linjer uden ansvarlig (ansvarlig fundet via samme Cisco-konto)')

print('Skiftedato:')
with sqlite3.connect(db) as c:
    check(renewal.switch_date(c) == renewal.DEFAULT_SWITCH and renewal.active(c), f'Standard: det nye overblik bruges fra {renewal.DEFAULT_SWITCH}')
renewal.set_switch_date(db, (T + datetime.timedelta(days=30)).isoformat())
old = home.overview(db, {})
check(old['source'] == 'PMC-ark' and old['lines'] == 4, f"Dato frem i tiden: Min uge bruger PMC-arket (4 linjer) ({old['source']}, {old['lines']})")
try:
    renewal.set_switch_date(db, 'i morgen'); check(False, 'Ugyldig dato afvises')
except ValueError:
    check(True, 'Ugyldig dato afvises')
renewal.set_switch_date(db, T.isoformat())

print('Min uge, kvartalsmål og konkurrence:')
new = home.overview(db, {})
check(new['source'] == 'Fornyelsesoverblik', 'Min uge bruger Fornyelsesoverblikket')
check(new['lines'] == 6, f"Alle 6 hovedlinjer i vinduet er med – også licensen og linjen der ikke er i PMC ({new['lines']})")
check(new['lic_lines'] == 1, 'Licensen tælles som 1 linje')
q = new['quarters']
tot_lic = sum(x['lic_lines'] for x in q)
check(tot_lic <= 1 and all('lic_open' in x for x in q), 'Kvartalskortene har licenser for sig (antal)')
fc = new['forecast']
check(sum(f['lic'] for f in fc) == 1, 'Prognosen viser licenser som antal')
check(sum(f['booked_value'] for f in fc) == 667 and sum(f['lost_value'] for f in fc) == 500, 'Beløb: booket 667, tabt 500 – kun service har beløb')
mine = home.overview(db, {'me': 'ANDA'})
check(mine['lines'] == 6, f"ANDA har alle 6 linjer – også dem uden PMC-linje (ansvarlig via samme konto) ({mine['lines']})")
check('error' not in (new.get('fun') or {}), 'Konkurrencen regner uden fejl på de nye linjer')

print('Kundekartotek:')
with sqlite3.connect(db) as c:
    st = koncern._renewal_stats(c, ['444'], '400')
check(st['lines'] == 6 and st['licenses'] == 1 and st['booked'] == 1, f"Koncernens fornyelser fra overblikket: 6 linjer, 1 licens, 1 booket ({st})")
check(st['open'] == 4 and st['overdue'] == 1, 'Åbne 4 (heraf 1 udløbet) – booket og tabt tæller ikke som åbne')

print('PMC-assistenten:')
a = pmc_assistant.ask(db, 'Hvilke fornyelser mangler at blive booket de næste 90 dage for hele teamet')
check(a['count'] == 3 and 'Fornyelsesoverblikket' in a['answer'], f"Svarer fra overblikket: 3 åbne linjer de næste 90 dage ({a['count']})")
check('USD' in a['answer'] and 'ikke verificeret' not in a['answer'], 'Beløb vises som listepris i USD')

print('KAM-pakke:')
rows = kam._lines(db, 'GU:400')
own = {r['instance']: r['rn_owner'][0] for r in rows}
check(own.get('6005') == 'ANDA' and not next(r for r in rows if r['instance'] == '6005')['pmc'],
      'Linje uden PMC får ansvarlig fra overblikket i KAM-pakken')

print('Links fra Min uge (v1.21.1):')
r = renewal.search(db, {'customer': 'TESTKUNDE DELTA A/S', 'eto': (T + datetime.timedelta(days=90)).isoformat(), 'state': 'open'})
check(r['total'] == 4, f"Kunde + udløb ≤ 90 dage + kun åbne: 4 linjer (booket og tabt er ikke med) ({r['total']})")
r = renewal.search(db, {'eto': (T - datetime.timedelta(days=1)).isoformat(), 'state': 'open'})
check(r['total'] == 1, f"Udløbet og åben: 1 linje ({r['total']})")
r = renewal.search(db, {'state': 'none', 'customer': 'TESTKUNDE DELTA A/S'})
check(r['total'] == 4, f"Uden status: 4 linjer ({r['total']})")

print('Ciscos kvartaler og fokus (v1.21.2):')
D = datetime.date
for day, key, label in [(D(2026, 10, 20), 'FY27-Q1', 'FY27 Q1 (aug–okt)'), (D(2026, 11, 1), 'FY27-Q2', 'FY27 Q2 (nov–jan)'),
                        (D(2027, 1, 31), 'FY27-Q2', 'FY27 Q2 (nov–jan)'), (D(2027, 2, 1), 'FY27-Q3', 'FY27 Q3 (feb–apr)'),
                        (D(2027, 7, 31), 'FY27-Q4', 'FY27 Q4 (maj–jul)'), (D(2027, 8, 1), 'FY28-Q1', 'FY28 Q1 (aug–okt)')]:
    check(home._quarter(day) == key and home._quarter_label(key) == label, f'{day} -> {label}')
cur = home._quarter(T)
ov = home.overview(db, {})
check(ov['quarters'][0]['quarter'] == cur and ov['quarters'][0]['label'].startswith('FY'), f"Kvartalskort i Min uge følger Ciscos år ({ov['quarters'][0]['label']})")
f = ov['fun']
check(f['focus'] == [cur] and len(f['focus_options']) == 6, 'Konkurrencen fokuserer som standard på kvartalet, vi er i (6 kvartaler at vælge)')
tm = f['team']
open_in = [x for x in renewal.work_lines(db) if x['state'] == 'open' and x['date'] and home._quarter_bounds(cur)[0] <= x['date'] <= home._quarter_bounds(cur)[1]]
check(tm['missing_lines'] == len(open_in), f"Mangler at booke = åbne linjer i kvartalet ({tm['missing_lines']})")
both = ','.join([cur, home._shift(cur, 1)])
f2 = home.overview(db, {'focus': both})['fun']
check(f2['focus'] == both.split(',') and ' + ' in f2['quarter'], f"Fokus på to kvartaler: {f2['quarter']}")
check(f2['team']['missing_lines'] >= tm['missing_lines'], 'To kvartaler giver mindst lige så mange manglende linjer')
home.set_target(db, {'owner': '', 'quarter': cur, 'amount': '1000'})
home.set_target(db, {'owner': '', 'quarter': home._shift(cur, 1), 'amount': '2000'})
check(home.overview(db, {'focus': both})['fun']['team']['target'] == 3000, 'Teammål for de valgte kvartaler lægges sammen')
try:
    home.set_target(db, {'owner': '', 'quarter': '2026-Q4', 'amount': '5'}); check(False, 'Gammelt kalenderkvartal afvises')
except ValueError:
    check(True, 'Gammelt kalenderkvartal afvises som nyt mål')
bad = home.overview(db, {'focus': 'xyz'})['fun']
check(bad['focus'] == [cur], 'Ugyldigt fokus -> kvartalet vi er i')

print('Fokusvalg, pipeline og faktiske bookinger (v1.21.2, efter gennemgang):')
import bookings
check(home._quarter(D(2026, 12, 31)) == 'FY27-Q2' and home._shift('FY27-Q4', 1) == 'FY28-Q1' and home._shift('FY27-Q1', -1) == 'FY26-Q4',
      'Årsskifte: 31-12-2026 er FY27 Q2; Q4 -> næste års Q1; Q1 -> sidste års Q4')
check(tuple(map(str, home._quarter_bounds('FY27-Q2'))) == ('2026-11-01', '2027-01-31') and str(home._quarter_bounds('FY27-Q3')[0]) == '2027-02-01',
      'FY27 Q2 går fra 01-11-2026 til 31-01-2027 – på tværs af kalenderåret')
with sqlite3.connect(db) as c:
    keep = lambda: (c.execute('SELECT owner,quarter,amount FROM home_targets ORDER BY 1,2').fetchall(),
                    c.execute('SELECT COUNT(*) FROM pmc_status_events').fetchone()[0],
                    c.execute("SELECT instance,customer_status,comment FROM renewal_rows ORDER BY instance").fetchall() if c.execute("SELECT 1 FROM sqlite_master WHERE name='renewal_rows'").fetchone() else [])
    before = keep()
opts = [o['key'] for o in home.overview(db, {})['fun']['focus_options']]
f = home.overview(db, {'focus': 'FY35-Q1'})['fun']
check(f['focus'] == [cur] and f['focus_ignored'] == 1 and f['focus_default'], 'Kvartal uden for de seks viste ignoreres -> kvartalet vi er i')
f = home.overview(db, {'focus': ','.join([home._shift(cur, 1), 'FY35-Q1', 'xyz', '2026-Q4'])})['fun']
check(f['focus'] == [home._shift(cur, 1)] and f['focus_ignored'] == 3 and not f['focus_default'], 'Blandet gammelt valg: kun gyldige, viste kvartaler bruges')
f = home.overview(db, {'focus': ','})['fun']
check(f['focus'] == [cur] and f['focus_ignored'] == 0, 'Tomt valg -> altid mindst ét kvartal (det vi er i)')
f = home.overview(db, {'focus': ','.join(opts + opts)})['fun']
check(f['focus'] == opts, 'Alle seks kan vælges; dubletter tælles kun én gang')
wl = [x for x in renewal.work_lines(db) if x['date']]
def in_q(q, state): a, b = home._quarter_bounds(q); return sum(1 for x in wl if x['state'] == state and a <= x['date'] <= b)
q1, q2 = cur, home._shift(cur, 1)
t1 = home.overview(db, {'focus': q1})['fun']['team']; t2 = home.overview(db, {'focus': q2})['fun']['team']
t12 = home.overview(db, {'focus': q1 + ',' + q2})['fun']['team']
check(t1['booked'] == in_q(q1, 'booked') and t2['booked'] == in_q(q2, 'booked'), f"Pipeline bruger udløbsdato: bookede linjer lander i udløbskvartalet ({t1['booked']}/{t2['booked']})")
check(t12['booked'] == t1['booked'] + t2['booked'] and t12['missing_lines'] == t1['missing_lines'] + t2['missing_lines']
      and t12['booked_value'] == t1['booked_value'] + t2['booked_value'], 'To kvartaler = summen af hvert kvartal (ingen linje tælles to gange)')
check(in_q(q1, 'booked') + in_q(q2, 'booked') >= 1, 'Testdata har mindst én booket linje i fokus')
try:  # 6002 udløber om 40 dage (FYRR) – status på en FYRR-linje gav fejl før v1.21.2
    renewal.update(db, {'reason': 'Testårsag (opdigtet)', 'build': renewal.current_build(db), 'rids': [R['6002']['rid']], 'field': 'customer_status', 'value': 'Booket'}); check(True, 'Status på en FYRR-linje gemmes uden fejl')
except Exception as exc:
    check(False, f'Status på en FYRR-linje gemmes uden fejl ({exc!r})')
fb = home.overview(db, {'focus': q1 + ',' + q2})['fun']
bk = fb['bookings']
check(fb['basis'] == 'pipeline' and bk['available'] is False and bk['reason'] == bookings.WAITING,
      'Faktiske bookinger: "Afventer verificeret datagrundlag" – selv med bookede linjer og statusskift i dag')
check(not any(isinstance(v, (int, float)) and not isinstance(v, bool) for v in bk.values()), 'Faktiske bookinger indeholder ingen tal (ingen gæt ud fra udløbsdato eller status)')
check(set(bookings.REQUIRED) >= {'booking_ref', 'booking_date', 'amount', 'currency', 'owner'}, 'Krav til en bookingkilde: reference, dato, beløb, valuta, medarbejder')
import locks   # #63: manuel Booket fjernes med "Ophæv manuel Booket" (årsag)
locks.release_manual(db, {'build': renewal.current_build(db), 'rids': [R['6002']['rid']], 'reason': 'Testårsag (opdigtet)'})
with sqlite3.connect(db) as c:
    after = keep()
check(before[0] == after[0], 'Kvartalsmål er uændrede efter alle visninger')
check(before[2] == after[2], 'Statusser i overblikket er uændrede (testens egen ændring er rullet tilbage)')
check(after[1] >= before[1], 'Ingen statusskift er slettet')

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
