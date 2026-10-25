"""#88 del 1 (v1.37.1): "Booket til <dato> – afventer Cisco" – den bookede dækning vises sammen med Ciscos slutdato.
Ejerens beslutning 24-10-2026: kun ved en aktiv tilbudsbooking med fastfrosset dækning; manuel Booket viser ingen ny dato.
Kontrollerer: fastfrysning ved booking, flere versioner, opdatering efter booking, ældre bookinger, datoformater,
tvetydige datoer, afstand til Ciscos dato, annullering og genbooking, Cisco-import med samme/afvigende dato, lille
rettelse, gentagen import, "Set" på en afvigelse, Find enhed og eksport – og at intet andet ændres (status, lås, periode).
Uden server. Kun opdigtede data (TESTKUNDE SIGMA, Anna/Bo/Carl). Kør fra repo-roden: python tests/booked_cov_test.py"""
import os, sys, io, json, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, renewal, users, quote_sync, activity, finder

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/booked_cov.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
INST = lambda n: str(661300 + n)
with sqlite3.connect(db) as c:
    ids = {r[1]: r[0] for r in c.execute('SELECT id,display_name FROM employees')}
    users.set_access(c, '', ids['Anna'], ['renewal'], True)
    users.set_access(c, 'Anna', ids['Bo'], ['renewal'], False)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
NOINST = {15: 'FOCS0015', 16: 'FOCS0016', 17: 'FOCS0016'}   # AFL-120-2 fund 3: uden instansnummer (16 og 17 deler serie + produkt)
SER = lambda n: NOINST.get(n, 'FOCS%04d' % n)
INS = lambda n: '' if n in NOINST else INST(n)
def svc(n, end):
    return {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '7%07d' % n, 'Status': 'ACTIVE', 'End Date': end.strftime('%d-%b-%Y'),
            'PAK/Serial Number': SER(n), 'Instance Number': INS(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
            'End Customer ID': '883', 'End Customer Name': 'TESTKUNDE SIGMA A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
END = {n: T + datetime.timedelta(days=60 + n) for n in range(1, 17)}   # 17 kommer først med i en senere import
def ccwr(ends, rebuild=True):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, n in enumerate(sorted(ends)): ws.write_row(5 + i, 0, [svc(n, ends[n]).get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
    if rebuild:   # rebuild=False: samme vej som serverruten /api/ccwr/confirm (overblikket genberegnes ikke her) – AFL-120-2 fund 2
        renewal.rebuild(db, force=True)
ccwr(END)

D = datetime.timedelta
txt = lambda d: d.strftime('%d-%b-%Y')                                   # Ciscos tekstformat, fx 01-Dec-2026
xl = lambda d: str((d - datetime.date(1899, 12, 30)).days)                # Excel-tal
iso = lambda d: d.isoformat()
dk = lambda d: d.strftime('%d-%m-%Y')
def qline(n, start=None, end=None, excluded=False):
    start = txt(END[n] + D(1)) if start is None else start
    end = txt(END[n] + D(365)) if end is None else end
    return {'product': 'C9300-48P', 'serial': SER(n), 'instance': INS(n), 'qty': '1', 'service': 'C4P', 'major_minor': 'Major',
            'start': start, 'end': end, 'net_usd': '100', 'excluded': excluded}
def save(draft, lines):
    with sqlite3.connect(db) as c:
        v = (c.execute("SELECT MAX(version) FROM quotes WHERE draft=?", (draft,)).fetchone()[0] or 0) + 1
        c.execute("INSERT INTO quotes(kind,name,draft,version,created,lines,owner,status,dg,fx) VALUES('renewal','TESTKUNDE SIGMA A/S',?,?,?,?,'Bo','Sendt til kunden','20','6.9')",
                  (draft, v, datetime.datetime.now().isoformat(timespec='seconds'), json.dumps(lines)))
        qid = c.execute('SELECT last_insert_rowid()').fetchone()[0]
    quote_sync.sync_saved(db, qid, 'Bo')
    return qid
def update_lines(qid, lines):
    """Som "Opdatér" på et booket tilbud (samme version, bekræftet): linjerne overskrives, og tilbuddet synkroniseres."""
    with sqlite3.connect(db) as c:
        c.execute('UPDATE quotes SET lines=? WHERE id=?', (json.dumps(lines), qid))
    quote_sync.sync_saved(db, qid, 'Bo')
def rows(): return {r['instance']: r for r in renewal.search(db, {'q': 'TESTKUNDE SIGMA'})['rows']}
def row(n): return rows()[INST(n)]
def cov(n): return row(n).get('booked_cov')
def book(qid, actor='Bo'):
    activity.set_context(actor, 'testprofil')
    return quote_sync.book(db, qid, actor, True, True)
def q1(sql, *a):
    with sqlite3.connect(db) as c: return c.execute(sql, a).fetchone()
def nlog(**kw):
    w = ' AND '.join(f'{k}=?' for k in kw) or '1'
    return q1(f'SELECT COUNT(*) FROM activity_log WHERE {w}', *kw.values())[0]
def ident(n): return 'I:' + INST(n) if n not in NOINST else 'S:' + SER(n) + '|C9300-48P'
def raises(fn, exc=ValueError):
    try:
        fn(); return ''
    except exc as e:
        return str(e) or 'fejl'
def build(): return renewal.search(db, {'q': 'TESTKUNDE SIGMA'})['build']
def snap():
    with sqlite3.connect(db) as c:
        return {t: c.execute(f'SELECT * FROM {t} ORDER BY 1').fetchall() for t in ('renewal_edits', 'quote_line_sync', 'period_history', 'quotes')}

print('1) Aktiv tilbudsbooking: dækningen fastfryses og vises under Ciscos dato:')
QA = save('KL-8801', [qline(1), qline(2, xl(END[2] + D(1)), xl(END[2] + D(365)))])
check(not cov(1), 'Gemt, ikke booket: ingen bookede dato')
book(QA)
rec = q1("SELECT cov_start,cov_end FROM quote_line_sync WHERE ident=? AND action='booked'", ident(1))
check(rec == (iso(END[1] + D(1)), iso(END[1] + D(365))), f'Bookingposten har dækningen som ISO-dato ({rec})')
c1 = cov(1)
check(row(1)['end_iso'] == iso(END[1]) and c1 and c1['state'] == 'pending' and c1['end'] == iso(END[1] + D(365))
      and c1['text'] == f'Booket til {dk(END[1] + D(365))} – afventer Cisco' and c1['ref'] == 'KL-8801 v1',
      f'Ciscos slutdato er uændret, og "Booket til … – afventer Cisco" vises ({c1})')
check(cov(2) and cov(2)['end'] == iso(END[2] + D(365)), f'Excel-tal i tilbuddet aflæses også ({cov(2)})')
check(row(1)['customer_status'] == 'Booket' and row(1)['lock']['kind'] == 'quote', 'Status og bookinglås er uændrede')

print('2) Manuel Booket: ingen ny dato:')
activity.set_context('Bo', 'testprofil')
renewal.update(db, {'rids': [row(3)['rid']], 'field': 'customer_status', 'value': 'Booket', 'reason': 'Bekræftet pr. telefon (opdigtet)', 'build': build()})
check(row(3)['lock']['kind'] == 'manual' and not cov(3), 'Manuel Booket viser ingen bookede dato')

print('3) Datoformater og tvetydige datoer – ingen gæt:')
cases = {4: ('03/04/2027', txt(END[4] + D(365)), 'tvetydigt format'), 5: ('', txt(END[5] + D(365)), 'tom startdato'),
         6: (txt(END[6] + D(365)), txt(END[6] + D(1)), 'start efter slut'), 7: ('31-Feb-2027', txt(END[7] + D(365)), 'ugyldig dato')}
QB = save('KL-8802', [qline(n, a, b) for n, (a, b, _) in cases.items()])
book(QB)
for n, (_, _, why) in cases.items():
    r = q1("SELECT cov_start,cov_end FROM quote_line_sync WHERE ident=? AND action='booked'", ident(n))
    check(r == ('', '') and not cov(n) and row(n)['customer_status'] == 'Booket', f'{why}: ingen dato gemt eller vist – linjen er stadig Booket')
QC = save('KL-8803', [qline(8, txt(END[8] + D(45)), txt(END[8] + D(410)))])
book(QC)
check(cov(8) and cov(8)['state'] == 'mismatch' and cov(8)['text'] == 'Datoerne i tilbuddet passer ikke med Ciscos slutdato' and 'Booket til' not in cov(8)['text'],
      f'Start langt fra Ciscos slutdato: advarsel, ingen dato ({cov(8)})')
QD = save('KL-8804', [qline(9), qline(9, txt(END[9] + D(1)), txt(END[9] + D(730)))])
book(QD)
check(row(9)['customer_status'] == 'Booket' and not cov(9), 'Samme nummer to gange med forskellige datoer i tilbuddet: ingen dato')

print('4) Flere versioner og opdatering efter booking:')
save('KL-8805', [qline(10, txt(END[10] + D(1)), txt(END[10] + D(200)))])
QE2 = save('KL-8805', [qline(10, txt(END[10] + D(1)), txt(END[10] + D(365)))])
book(QE2)
check(cov(10)['end'] == iso(END[10] + D(365)) and cov(10)['ref'] == 'KL-8805 v2', f'Datoen fra den bookede version (v2) ({cov(10)})')
update_lines(QE2, [qline(10, txt(END[10] + D(1)), txt(END[10] + D(500)))])
check(cov(10)['end'] == iso(END[10] + D(365)), 'Tilbuddet opdateret efter booking: den fastfrosne dato består')

print('5) Ældre booking (før v1.37.1) uden fastfrosset dækning:')
QF = save('KL-8806', [qline(11)])
book(QF)
with sqlite3.connect(db) as c:
    c.execute("UPDATE quote_line_sync SET cov_start='',cov_end='' WHERE ident=?", (ident(11),))
check(cov(11) and cov(11)['end'] == iso(END[11] + D(365)), 'Ikke gemt efter bookingen: datoen aflæses af den bookede version')
update_lines(QF, [qline(11)])
check(not cov(11) and row(11)['customer_status'] == 'Booket', 'Gemt igen efter bookingen: ingen dato (intet gæt) – stadig Booket')

print('6) Annullér booking og genbooking:')
s_hist = q1("SELECT COUNT(*) FROM quote_line_sync WHERE ident=?", ident(2))[0]
activity.set_context('Bo', 'testprofil')
k = quote_sync.cancel(db, QA, {'lines': [ident(2)]}, 'Bo')['plan']['key']
quote_sync.cancel(db, QA, {'confirm': True, 'key': k, 'lines': [ident(2)], 'reason': 'Fejlbooket', 'action': 'reset'}, 'Bo')
check(not cov(2) and q1("SELECT COUNT(*) FROM quote_line_sync WHERE ident=?", ident(2))[0] == s_hist
      and q1("SELECT undone_at<>'' FROM quote_line_sync WHERE ident=? AND action='booked'", ident(2))[0] == 1,
      'Annulleret: datoen forsvinder – bookingposten bevares (markeret annulleret)')
QG = save('KL-8807', [qline(2, txt(END[2] + D(1)), txt(END[2] + D(400)))])
book(QG)
check(cov(2) and cov(2)['end'] == iso(END[2] + D(400)) and cov(2)['ref'] == 'KL-8807 v1', f'Genbooket: den nye dato ({cov(2)})')

print('7) Find enhed og eksport:')
f = finder.find(db, INST(1))
tags = [x.get('booked_cov', {}).get('text') for x in f['ccwr']]
check(f'Booket til {dk(END[1] + D(365))} – afventer Cisco' in tags, f'Find enhed viser den bookede dato ({tags})')
check(not any(x.get('booked_cov') for x in finder.find(db, INST(3))['ccwr']), 'Find enhed: manuel Booket uden dato')
wb = openpyxl.load_workbook(io.BytesIO(renewal.export_xlsx(db, {'q': 'TESTKUNDE SIGMA'})))
ws = wb.active; head = [c.value for c in ws[1]]
col = head.index('Booket dækning til'); icol = head.index('Instansnummer')
vals = {r[icol]: r[col] for r in ws.iter_rows(min_row=2, values_only=True)}
check(vals.get(INST(1)) == dk(END[1] + D(365)) and not vals.get(INST(3)) and not vals.get(INST(8)),
      f'Eksport: kolonnen "Booket dækning til" (kun "afventer Cisco") ({vals.get(INST(1))}, {vals.get(INST(3))}, {vals.get(INST(8))})')

print('8) Cisco opdaterer – samme dato, lille rettelse, afvigende dato og gentagen import:')
before = {n: q1("SELECT COUNT(*) FROM period_history WHERE key=?", ident(n))[0] for n in (1, 10, 11)}
NEW = dict(END)
NEW[1] = END[1] + D(365)          # samme som bookede dækning
NEW[10] = END[10] + D(10)         # lille rettelse (≤ 30 dage) – samme fornyelse
NEW[2] = END[2] + D(430)          # afviger fra den bookede (400)
ccwr(NEW)
check(not cov(1) and row(1)['end_iso'] == iso(NEW[1]), 'Samme dato: dobbeltvisningen bortfalder')
ph = q1("SELECT period,status FROM period_history WHERE key=? ORDER BY period DESC LIMIT 1", ident(1))
check(ph == (iso(END[1]), 'Booket') and row(1)['customer_status'] == '', f'Bookingen står på sin egen (tidligere) fornyelse; den nye er åben ({ph})')
check(cov(10) and cov(10)['state'] == 'pending' and row(10)['customer_status'] == 'Booket', f'Lille rettelse: bookingen og datoen består ({cov(10)})')
dv = cov(2)
check(dv and dv['state'] == 'deviation' and dv['text'] == f'Afvigelse: booket til {dk(END[2] + D(400))}, Cisco viser {dk(NEW[2])}',
      f'Afvigende dato: afvigelsen vises ({dv})')
ccwr(NEW)
check(not cov(1) and cov(2) and cov(2)['state'] == 'deviation' and q1("SELECT COUNT(*) FROM period_history WHERE key=?", ident(2))[0] == 1,
      'Gentagen import: samme visning, ingen dubletter i historikken')

print('9) "Set" på en afvigelse – kun en markering:')
s0 = snap(); n0 = nlog(action='booked_coverage_seen')
check('Genindlæs' in str(raises(lambda: quote_sync.coverage_seen(db, {'ident': ident(2), 'booking': dv['booking'] + 999, 'cisco': dv['cisco']}), quote_sync.Conflict))
      and nlog(action='booked_coverage_seen') == n0, 'Forkert booking-id: afvist (409), intet registreres')
check(raises(lambda: quote_sync.coverage_seen(db, {'ident': ident(2), 'booking': dv['booking']})) and nlog(action='booked_coverage_seen') == n0,
      'Uden den viste Cisco-dato: afvist, intet registreres')
activity.set_context('Bo', 'testprofil')
check(quote_sync.coverage_seen(db, {'ident': ident(2), 'booking': dv['booking'], 'cisco': dv['cisco']})['ok'] and nlog(action='booked_coverage_seen') == n0 + 1, 'Set: én hændelse i aktivitetsloggen')
ev = q1("SELECT actor,old_value,new_value,ref FROM activity_log WHERE action='booked_coverage_seen' ORDER BY id DESC LIMIT 1")
check(ev[0] == 'Bo' and ev[3] == f"booking:{dv['booking']}", f'Aktør sat af serveren og bookingposten som reference ({ev})')
check(not cov(2) and snap() == s0, 'Afvigelsen er væk – status, bookinger, periodehistorik og tilbud er uændrede')
check(quote_sync.coverage_seen(db, {'ident': ident(2), 'booking': dv['booking'], 'cisco': dv['cisco']}).get('unchanged') and nlog(action='booked_coverage_seen') == n0 + 1,
      'Gentaget "Set": intet nyt')
check(not cov(3) and row(3)['customer_status'] == 'Booket', 'Manuel Booket: stadig ingen dato')


print('10) "Set" gælder kun den viste afvigelse (review AFL-120-2 fund 1):')
CUR = dict(NEW)
CUR[2] = NEW[2] + D(10)               # Cisco ændrer datoen igen (samme nye fornyelse) efter "Set"
n1 = nlog(action='booked_coverage_seen')
ccwr(CUR, rebuild=False)              # som serverruten: overblikket genberegnes ikke ved importen
dv2 = cov(2)
check(dv2 and dv2['state'] == 'deviation' and dv2['cisco'] == iso(CUR[2]) and dv2['text'] == f'Afvigelse: booket til {dk(END[2] + D(400))}, Cisco viser {dk(CUR[2])}',
      f'Ny Cisco-dato efter "Set": ny afvigelse vises – kun {dk(NEW[2])} er set ({dv2})')
s1 = snap()
e = raises(lambda: quote_sync.coverage_seen(db, {'ident': ident(2), 'booking': dv['booking'], 'cisco': dv['cisco']}), quote_sync.Conflict)
check('Genindlæs' in e and nlog(action='booked_coverage_seen') == n1 and cov(2) and snap() == s1,
      f'Gammel visning ({dk(NEW[2])}) kvitterer ikke den nye forskel: 409, intet logget, afvigelsen vises stadig ({e})')
# forældet overblik under "Set": ny import uden genberegning – kvitteringen bygger aldrig på en gammel liste
CUR[2] = NEW[2] + D(20)
ccwr(CUR, rebuild=False)
e = raises(lambda: quote_sync.coverage_seen(db, {'ident': ident(2), 'booking': dv['booking'], 'cisco': iso(NEW[2] + D(10))}), quote_sync.Conflict)
check('Genindlæs' in e and nlog(action='booked_coverage_seen') == n1,
      f'Visning fra før en ny import (overblikket ikke genberegnet endnu): afvist, intet logget ({e})')
real_log = activity.log
def boom(*a, **k): raise sqlite3.OperationalError('Testfejl i aktivitetsloggen')
quote_sync.activity.log = boom
try:
    e = raises(lambda: quote_sync.coverage_seen(db, {'ident': ident(2), 'booking': dv['booking'], 'cisco': iso(CUR[2])}), sqlite3.OperationalError)
finally:
    quote_sync.activity.log = real_log
check(e and nlog(action='booked_coverage_seen') == n1 and cov(2) and cov(2)['cisco'] == iso(CUR[2]) and snap() == s1,
      'Fejl i loggen: alt rulles tilbage, afvigelsen vises stadig')
activity.set_context('Bo', 'testprofil')
check(quote_sync.coverage_seen(db, {'ident': ident(2), 'booking': dv['booking'], 'cisco': iso(CUR[2])})['ok'] and nlog(action='booked_coverage_seen') == n1 + 1 and not cov(2),
      'Den aktuelle afvigelse kan sættes som set (én hændelse)')
ev = q1("SELECT period,new_value FROM activity_log WHERE action='booked_coverage_seen' ORDER BY id DESC LIMIT 1")
check(ev == (iso(CUR[2]), iso(CUR[2])), f'Loggen nævner netop den viste Cisco-dato ({ev})')
ccwr(CUR, rebuild=False)
check(not cov(2) and quote_sync.coverage_seen(db, {'ident': ident(2), 'booking': dv['booking'], 'cisco': iso(CUR[2])}).get('unchanged')
      and nlog(action='booked_coverage_seen') == n1 + 1, 'Samme import gentaget og samme klik igen: intet nyt')

print('11) Find enhed efter Cisco-import uden mellemliggende overblik (review AFL-120-2 fund 2):')
QH = save('KL-8808', [qline(12), qline(13), qline(14)])
book(QH)
check(all(cov(n) and cov(n)['state'] == 'pending' for n in (12, 13, 14)), 'Forudsætning: tre bookede linjer med "afventer Cisco"')
fcov = lambda q: [x.get('booked_cov') for x in finder.find(db, q)['ccwr'] if x.get('in_latest')]
CUR[12] = END[12] + D(365)            # Cisco bekræfter den bookede dato
CUR[13] = END[13] + D(500)            # Cisco viser en anden dato
ccwr(CUR, rebuild=False)              # ingen overbliks-søgning, Min side eller eksport imellem
f12, f13 = fcov(INST(12)), fcov(INST(13))
check(f12 == [None], f'Bekræftet dato: Find enhed viser ikke længere "afventer Cisco" ({f12})')
check(len(f13) == 1 and f13[0] and f13[0]['state'] == 'deviation' and f13[0]['cisco'] == iso(CUR[13]),
      f'Afvigende dato: Find enhed viser straks afvigelsen ({f13})')
CUR[14] = END[14] + D(365)
ccwr(CUR, rebuild=False)
app.init()                            # som en opstart med ændrede kildedata
f14 = fcov(INST(14))
check(f14 == [None], f'Efter opstart med ændrede kildedata: samme aktuelle visning ({f14})')
f = [x for x in finder.find(db, INST(12))['ccwr'] if x.get('in_latest')]
check(len(f) == 1 and f[0]['end'] == txt(CUR[12]), f'Find enhed viser Ciscos nye dato som kildedato ({f[0]["end"] if f else None})')

print('12) Linjer uden instansnummer: serienummer + produkt (review AFL-120-2 fund 3):')
QI = save('KL-8809', [qline(15), qline(16)])
book(QI)
r15 = next(r for r in renewal.search(db, {'q': 'FOCS0015'})['rows'] if r['ident'] == ident(15))
check(r15['customer_status'] == 'Booket' and r15.get('booked_cov') and r15['booked_cov']['state'] == 'pending', f'Overblikket: booket på serie + produkt ({r15.get("booked_cov")})')
f15 = [x.get('booked_cov') for x in finder.find(db, 'FOCS0015')['ccwr'] if x.get('in_latest')]
check(len(f15) == 1 and f15[0] and f15[0]['text'] == r15['booked_cov']['text'], f'Find enhed viser samme dato som overblikket ({f15})')
f16 = [x.get('booked_cov') for x in finder.find(db, 'FOCS0016')['ccwr'] if x.get('in_latest')]
check(len(f16) == 1 and f16[0] and f16[0]['state'] == 'pending', f'Forudsætning: entydig linje 16 viser datoen ({f16})')
CUR[15], CUR[16], CUR[17] = END[15], END[16], END[16] + D(3)    # ny Cisco-linje med samme serie + produkt og intet instansnummer
ccwr(CUR, rebuild=False)
f16 = [x.get('booked_cov') for x in finder.find(db, 'FOCS0016')['ccwr'] if x.get('in_latest')]
check(len(f16) == 2 and not any(f16), f'Tvetydigt (to linjer med samme serie + produkt): ingen dato udledes ({f16})')

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
