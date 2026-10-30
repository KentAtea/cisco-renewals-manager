"""#178: Min side – "Kunder at tage fat i" for Fornyelser og Subscriptions med statusvalgene Ikke behandlet / I gang.
Kontrollerer acceptkriterierne: fælles beregnede kategorier (afledt I gang trods tom "Status på kunden"), kun åbne fornyelser
udløbet eller ≤ 90 dage (udløbet / i dag / 90 / 91 dage), Booket og Fravalgt indgår ikke, tal beregnet efter statusvalget FØR
gruppering og top-12, blandede statusser på samme kunde, Subscriptions pr. aftale fra begge kilder uden dubletter, Mine tal /
Teamets tal, adgang (ingen oplysninger fra et modul uden adgang), at klik-afgrænsningen i Fornyelsesoverblikket og
Subscriptions-overblikket giver præcis de viste tal, og at kvartal, prognose og opgavekort er uændrede.
Uden server. Kun opdigtede data (TESTKUNDE … A/S, Anna/Bo). Kør fra repo-roden: python tests/home_178_test.py"""
import os, sys, io, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, renewal, users, subscriptions, home, pmc, qs

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/home_178.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
D = lambda n: T + datetime.timedelta(days=n)

print('1) Den rene beregning (home._act):')
def it(c, days, cat, value=0.0, sid=None):
    state = {'booked': 'booked', 'declined': 'lost'}.get(cat, 'open')
    return {'customer': c, 'date': D(days) if days is not None else None, 'state': state, 'cat': cat, 'value': value, 'sub_id': sid, 'owner': ''}
items = [it('A', -3, 'none', 10), it('A', 5, 'in_progress', 20), it('B', 0, 'in_progress', 5), it('C', 90, 'none', 1), it('C', 91, 'none', 99),
         it('D', 1, 'booked', 50), it('D', 2, 'declined', 50), it('E', None, 'none', 7)]
a = home._act(items, T, 'lines')
by = lambda pick: {g['customer']: g for g in a[pick]['customers']}
check(set(by('both')) == {'A', 'B', 'C'} and set(by('none')) == {'A', 'C'} and set(by('in_progress')) == {'A', 'B'},
      f"Valgene giver de rigtige kunder (begge {sorted(by('both'))}, Ikke behandlet {sorted(by('none'))}, I gang {sorted(by('in_progress'))})")
check(by('both')['A']['n'] == 2 and by('both')['A']['none'] == 1 and by('both')['A']['in_progress'] == 1 and by('both')['A']['value'] == 30,
      'Blandede statusser på samme kunde: 1 Ikke behandlet + 1 I gang, værdi lagt sammen')
check(by('in_progress')['A']['n'] == 1 and by('in_progress')['A']['overdue'] == 0 and by('in_progress')['A']['first'] == D(5).isoformat() and by('in_progress')['A']['value'] == 20,
      'Kun I gang: antal, første udløb, udløbsmærke og værdi følger valget (det udløbne Ikke behandlet tæller ikke)')
check(by('none')['A']['overdue'] == 1 and by('none')['A']['first'] == D(-3).isoformat(), 'Kun Ikke behandlet: udløbet linje giver mærket "1 udløbet"')
check(by('both')['C']['n'] == 1 and by('both')['C']['first'] == D(90).isoformat(), 'Dag 90 er med, dag 91 er ikke')
check(by('both')['B']['first'] == T.isoformat() and by('both')['B']['overdue'] == 0, 'I dag er med og tæller ikke som udløbet')
check('D' not in by('both') and 'E' not in by('both'), 'Booket, Fravalgt og linjer uden dato indgår ikke')
check([g['customer'] for g in a['both']['customers']] == ['A', 'B', 'C'], 'Sortering som før: udløbne først, derefter tidligste dato')
many = [it('K%02d' % k, 10 + k, 'none') for k in range(15)] + [it('LATE', 80, 'in_progress')]
m = home._act(many, T, 'lines')
check(m['both']['total'] == 16 and len(m['both']['customers']) == 12 and 'LATE' not in [g['customer'] for g in m['both']['customers']],
      'Begge valgt: 16 kunder, højst 12 vises – den sene I gang-kunde er skåret fra')
check(m['in_progress']['total'] == 1 and [g['customer'] for g in m['in_progress']['customers']] == ['LATE'],
      'Kun I gang: begrænsningen sker EFTER filtreringen, så kunden vises')
s = home._act([it('S', 3, 'none', sid='SUB1'), it('S', 4, 'none', sid='sub1'), it('S', 5, 'in_progress', sid='SUB2')], T, 'subs')
check(s['both']['customers'][0]['n'] == 2 and 'value' not in s['both']['customers'][0], 'Subscriptions: pr. aftale (samme subscription-ID én gang), intet beløb')

print('2) Opdigtede data (CCW-R, PMC-ark, subscriptions fra begge kilder):')
with sqlite3.connect(db) as c:
    ids = {r[1]: r[0] for r in c.execute('SELECT id,display_name FROM employees')}
    users.set_access(c, '', ids['Anna'], ['renewal'], True)
    users.set_access(c, 'Anna', ids['Bo'], ['renewal'], False)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
INST = lambda n: str(781700 + n)
# n: (kunde, udløb om dage, ansvarlig, Status på kunden, Tilbuds nr.)
L = {1: ('TESTKUNDE ALFA A/S', -10, 'Anna', '', ''), 2: ('TESTKUNDE ALFA A/S', 30, 'Anna', 'Afventer kunden', ''),
     3: ('TESTKUNDE BRAVO A/S', 0, 'Bo', '', 'KL-90001'),          # tom status + tilbudsnr. = afledt I gang
     4: ('TESTKUNDE CHARLIE A/S', 90, 'Anna', '', ''), 5: ('TESTKUNDE CHARLIE A/S', 91, 'Anna', '', ''),
     6: ('TESTKUNDE DELTA A/S', 20, 'Bo', 'Booket', ''), 7: ('TESTKUNDE DELTA A/S', 25, 'Bo', 'Kunden har fravalgt', ''),
     8: ('TESTKUNDE FOXTROT A/S', 85, 'Bo', 'Afventer kunden', '')}
for k in range(13):
    L[20 + k] = ('TESTKUNDE ECHO %02d A/S' % k, 40 + k, 'Anna', '', '')
END = {n: D(v[1]) for n, v in L.items()}
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(sorted(L)):
    row = {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '7%07d' % n, 'Status': 'ACTIVE', 'End Date': END[n].strftime('%d-%b-%Y'),
           'PAK/Serial Number': 'FOCQ%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
           'End Customer ID': '9%03d' % n, 'End Customer Name': L[n][0], 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
    ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
wb.close()
p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
xd = lambda d: (d - datetime.date(1899, 12, 30)).days
hdr = list(qs.HEADERS.values()) + ['Kommentar', 'Status på kunden', 'Tilbuds nr.']
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Data'); ws.write_row(0, 0, hdr)
for i, n in enumerate(sorted(L)):
    r = {'TableName': 'Service', '[D Item Name]': 'C9300-24P', 'SerieNummer': 'FOCQ%04d' % n, 'InstansId': INST(n), 'D Service Level': 'SNT',
         '[D Item End Date]': xd(END[n]), 'Debitor Navn': L[n][0], 'Service Ansvarlig': L[n][2], 'KAM': '', 'Servicetilstand': 'Tilvalgt',
         '[Adjusted Opportunity]': 100 * n, 'Status på kunden': L[n][3], 'Tilbuds nr.': L[n][4]}
    for j, h in enumerate(hdr):
        v = r.get(h, ''); ws.write_number(1 + i, j, v) if isinstance(v, (int, float)) else ws.write_string(1 + i, j, str(v))
wb.close()
items_, meta = pmc.import_pmc(b.getvalue()); pmc.save_import(db, 'PMC test.xlsx', items_, meta, {})
renewal.rebuild(db, force=True)
def sub(sid, cust, days, agent, status='', st='ACTIVE'):
    return {'sub_id': sid, 'customer': cust, 'offer': 'C9K-NETWORK-SUB', 'agent': agent, 'status': status, 'notice': '', 'renewal': D(days).isoformat(),
            'end': D(days).isoformat(), 'start': '', 'currency': 'USD', 'monthly': '1', 'po': '', 'cisco_status': st}
subscriptions.save(db, 'cisco', {'source': 'Cisco CCW-R', 'items': [
    sub('SubT178A01', 'TESTKUNDE SUB ALFA A/S', -5, 'Anna'), sub('SubT178A02', 'TESTKUNDE SUB ALFA A/S', 60, 'Anna', 'I gang'),
    sub('SubT178B01', 'TESTKUNDE SUB BRAVO A/S', 91, 'Bo'), sub('SubT178B02', 'TESTKUNDE SUB BRAVO A/S', 10, 'Bo', 'Booket'),
    sub('SubT178C01', 'TESTKUNDE SUB CHARLIE A/S', 15, 'Bo', st='CANCELLED'), sub('SubT178D01', 'TESTKUNDE SUB DELTA A/S', 20, 'Bo')], 'lines': None})
# samme aftale også i teamets ark (begge kilder) + én kun i arket
subscriptions.save(db, 'ark', {'source': 'Atea Header', 'items': [sub('SubT178D01', 'TESTKUNDE SUB DELTA A/S', 20, 'Bo'),
                                                                   sub('SubT178E01', 'TESTKUNDE SUB ECHO A/S', 30, 'Anna')], 'lines': None})
with sqlite3.connect(db) as c:
    nd = c.execute("SELECT COUNT(*) FROM sub_rows WHERE sub_id='SubT178D01'").fetchone()[0]
check(nd == 1, f'Samme aftale fra begge kilder er én række i Subscriptions ({nd})')

print('3) Min side (/api/home) – Fornyelser:')
H = home.overview(db, {'me': '', 'focus': ''})
A = H['act']
R = {k: {g['customer']: g for g in A['renewal'][k]['customers']} for k in ('none', 'in_progress', 'both')}
check(A['to'] == D(90).isoformat() and A['days'] == 90 and A['limit'] == 12, 'Afgrænsning: udløbet eller til og med dag 90, højst 12 kunder')
check(R['in_progress'].get('TESTKUNDE BRAVO A/S', {}).get('in_progress') == 1 and 'TESTKUNDE BRAVO A/S' not in R['none'],
      'Tom "Status på kunden" + tilbudsnr. = afledt I gang (ikke Ikke behandlet)')
al = R['both'].get('TESTKUNDE ALFA A/S', {})
check(al.get('none') == 1 and al.get('in_progress') == 1 and al.get('overdue') == 1 and al.get('value') == 300,
      f'Blandede statusser på ALFA: 1 Ikke behandlet (udløbet) + 1 I gang, værdi 100+200 ({al})')
ch = home._act([x for x in renewal.work_lines(db) if x['customer'] == 'TESTKUNDE CHARLIE A/S'], T, 'lines')['both']['customers']   # CHARLIE (dag 90) er uden for top-12 med begge valgt
check(len(ch) == 1 and ch[0]['n'] == 1 and ch[0]['first'] == D(90).isoformat(), 'CHARLIE: dag 90 med, dag 91 ikke (samme linjer som Min side)')
check('TESTKUNDE DELTA A/S' not in R['both'], 'DELTA (Booket + Fravalgt) indgår ikke')
check(A['renewal']['both']['total'] == 17 and len(A['renewal']['both']['customers']) == 12 and 'TESTKUNDE FOXTROT A/S' not in R['both'],
      f"Begge valgt: {A['renewal']['both']['total']} kunder, 12 vist – FOXTROT (dag 85) er skåret fra")
check('TESTKUNDE FOXTROT A/S' in R['in_progress'] and A['renewal']['in_progress']['total'] == 3,
      'Kun I gang: FOXTROT vises (filtrering før top-12)')
check(H['customers'] == A['renewal']['both']['customers'], '"customers" (ældre felt) = begge valgt')

print('4) Klik åbner Fornyelsesoverblikket med samme kunde, status og datoafgrænsning:')
def rn_total(cust, cats, owner=''):
    return renewal.search(db, {'customer': cust, 'eto': A['to'], 'cat': ','.join(cats), 'owner': owner})['total']
ok = []
for pick, cats in (('both', ['none', 'in_progress']), ('none', ['none']), ('in_progress', ['in_progress'])):
    for g in A['renewal'][pick]['customers']:
        ok.append(rn_total(g['customer'], cats) == g['n'])
check(all(ok) and len(ok) > 20, f'Alle {len(ok)} kunder: antal linjer i overblikket = antal på Min side')
check(rn_total('TESTKUNDE ALFA A/S', ['in_progress']) == 1 and rn_total('TESTKUNDE CHARLIE A/S', ['none']) == 1,
      'Ingen bredere liste: I gang alene viser kun I gang-linjen; dag 91 er ikke med')

print('5) Subscriptions-kassen:')
S = {k: {g['customer']: g for g in A['subs'][k]['customers']} for k in ('none', 'in_progress', 'both')}
check(S['both'].get('TESTKUNDE SUB ALFA A/S', {}).get('n') == 2 and S['both']['TESTKUNDE SUB ALFA A/S']['overdue'] == 1
      and S['both']['TESTKUNDE SUB ALFA A/S']['none'] == 1 and S['both']['TESTKUNDE SUB ALFA A/S']['in_progress'] == 1,
      'ALFA: 2 aftaler (1 udløbet Ikke behandlet i 30-dages-fristen + 1 I gang)')
check('TESTKUNDE SUB BRAVO A/S' not in S['both'] and 'TESTKUNDE SUB CHARLIE A/S' not in S['both'], 'Booket, dag 91 og opsagte (Cancelled) indgår ikke')
check(S['both'].get('TESTKUNDE SUB DELTA A/S', {}).get('n') == 1 and S['both'].get('TESTKUNDE SUB ECHO A/S', {}).get('n') == 1,
      'Begge kilder samlet: aftale fra Cisco + ark tælles én gang; aftale kun i arket er med')
check(all('value' not in g for g in A['subs']['both']['customers']), 'Intet beløb for subscriptions')
def sb_total(cust, cats, agent=''):
    return subscriptions.search(db, {'customer': cust, 'cats': ','.join(cats), 'to': A['to'], 'window': 'counts', 'agent': agent})['total']
ok = [sb_total(g['customer'], cats) == g['n'] for pick, cats in (('both', ['none', 'in_progress']), ('none', ['none']), ('in_progress', ['in_progress']))
      for g in A['subs'][pick]['customers']]
check(all(ok) and len(ok) >= 5, f'Alle {len(ok)} kunder: antal aftaler i Subscriptions-overblikket = antal på Min side')
check(sb_total('TESTKUNDE SUB ALFA A/S', ['in_progress']) == 1, 'Kun I gang: overblikket viser kun I gang-aftalen')
check(subscriptions.search(db, {'window': 'counts'})['total'] > sb_total('TESTKUNDE SUB ALFA A/S', ['none', 'in_progress']),
      'Uden kunde/statusafgrænsning er listen uændret')

print('6) Mine tal / Teamets tal og adgang:')
HA = home.overview(db, {'me': 'Anna', 'focus': ''})
ra = {g['customer'] for g in HA['act']['renewal']['both']['customers']} | {g['customer'] for g in HA['act']['subs']['both']['customers']}
check('TESTKUNDE BRAVO A/S' not in ra and 'TESTKUNDE ALFA A/S' in ra and 'TESTKUNDE SUB DELTA A/S' not in ra and 'TESTKUNDE SUB ALFA A/S' in ra,
      'Mine tal (Anna): kun Annas linjer og aftaler i begge kasser')
check(rn_total('TESTKUNDE ALFA A/S', ['none', 'in_progress'], 'Anna') == 2 and sb_total('TESTKUNDE SUB ALFA A/S', ['none', 'in_progress'], 'Anna') == 2,
      'Klik med Mine tal: samme ansvarlig-afgrænsning giver samme tal')
HS = home.overview(db, {'me': '', 'focus': ''}, allow={'home', 'renewal'})
check(HS['act']['subs'] is None and HS['act']['renewal'] is not None, 'Uden adgang til Subscriptions: ingen subscriptions-data sendes')
HR = home.overview(db, {'me': '', 'focus': ''}, allow={'home', 'subs'})
check(HR['act']['renewal'] is None and HR['act']['subs'] is not None and HR['customers'] == [], 'Uden adgang til Fornyelsesoverblik: ingen linjedata sendes')

print('7) Øvrige tal på Min side er uændrede af kasserne:')
H2 = home.overview(db, {'me': '', 'focus': ''})
check(H2['kpi'] == H['kpi'] and H2['quarters'] == H['quarters'] and H2['forecast'] == H['forecast'], 'Opgavekort, kvartaler og prognose er de samme ved gentagen hentning')
sub_lines = sum(f['sub'] for f in H['forecast'])
check(sub_lines >= 1, 'Prognosen tæller fortsat subscriptions (uændret regel)')

print('8) Den gamle PMC-tilstand (før skiftedatoen) – review AFL-180-2:')
renewal.set_switch_date(db, D(30).isoformat())
HP = home.overview(db, {'me': '', 'focus': ''})
check(HP['source'] == 'PMC-ark' and HP['act']['renewal']['both']['total'] >= 3, f"Min side læser PMC-arket ({HP['source']})")
P = {k: {g['customer']: g for g in HP['act']['renewal'][k]['customers']} for k in ('none', 'in_progress', 'both')}
check('TESTKUNDE BRAVO A/S' in P['in_progress'] and 'TESTKUNDE BRAVO A/S' not in P['none'], 'PMC-tilstand: tom status + tilbudsnr. = afledt I gang')
def pmc_total(cust, cats, owner=''):
    return pmc.search(db, {'customer': cust, 'cats': ','.join(cats), 'to': HP['act']['to'], 'owner': owner})['total']
ok = [pmc_total(g['customer'], cats) == g['n'] for pick, cats in (('both', ['none', 'in_progress']), ('none', ['none']), ('in_progress', ['in_progress']))
      for g in HP['act']['renewal'][pick]['customers']]
check(all(ok) and len(ok) > 20, f'Alle {len(ok)} kunder: antal linjer i PMC-arket (kunde + statusser + datogrænse) = antal på Min side')
check(pmc_total('TESTKUNDE ALFA A/S', ['in_progress']) == 1 and pmc_total('TESTKUNDE ALFA A/S', ['none']) == 1,
      'Ingen bredere liste: I gang og Ikke behandlet hver for sig på ALFA')
check(pmc_total('TESTKUNDE DELTA A/S', ['none', 'in_progress']) == 0, 'Booket og Fravalgt kommer ikke med')
check(pmc.search(db, {'customer': 'TESTKUNDE ALFA A/S'})['total'] == 2 and pmc.search(db, {'customer': 'TESTKUNDE DELTA A/S'})['total'] == 2,
      'Uden statusafgrænsning er PMC-arket uændret')
HPA = home.overview(db, {'me': 'Anna', 'focus': ''})
g = {x['customer']: x for x in HPA['act']['renewal']['both']['customers']}.get('TESTKUNDE ALFA A/S', {})
check(g.get('n') == 2 and pmc_total('TESTKUNDE ALFA A/S', ['none', 'in_progress'], 'Anna') == 2, 'Mine tal i PMC-tilstanden: samme ansvarlig-afgrænsning')
renewal.set_switch_date(db, T.isoformat())

print()
print('FEJL:' if fails else 'Alle tests bestået.', *fails, sep='\n  ')
sys.exit(1 if fails else 0)
