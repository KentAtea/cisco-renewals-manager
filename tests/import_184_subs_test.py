"""#184 – samlet importtest, delområde Subscriptions: Cisco Workbench (Line Level .xlsx og .csv), teamets Subscriptions-ark
(Atea Header) og CCW-R Subscriptions (uden server, isoleret testdatabase, kun opdigtede data, fast dato).

Facit er skrevet i hånden (FACIT_* herunder) og beregnes ikke med de funktioner, der testes. Databasen sammenlignes
før/efter med tests/import_184_snapshot.py mod en tilladelsesliste; alt andet, der ændrer sig, er en fejl.

Udgangspunkt (genskabes før hvert uafhængigt scenarie) – Workbench først, derefter teamets ark, derefter rettelser i programmet:
  SubA (TESTKUNDE ALFA A/S) – to produktlinjer (Major + Minor) i Workbench · ark: Anna, "I gang", "Note A" · programmet: ansvarlig Bo
  SubB (TESTKUNDE ALFA A/S) – ark: Bo, "Booket", "Note B"
  SubC (TESTKUNDE BETA A/S) – ark: Carl, tom status, "Note C" · programmet: status "Fravalgt"
  SubD (TESTKUNDE BETA A/S) – ark: ingen ansvarlig, ingen status
Alle ACTIVE hos Cisco, fornyelse inden for de næste 12 måneder.

Scenarier:
  SUB-01  Workbench A -> A: identisk genimport – ingen faglig ændring, linjedetaljer uændrede.
  SUB-02  CCW-R Subscriptions (via CCW-R-importen) med de samme aftaler + en ny (SubE): én aftale pr. ID, Workbench-linjer
          bevares, ansvarlig/status/notice uændret, SubE oprettes med CCW-R-linjer.
  SUB-03  Cisco-livscyklus: EXPIRED på Booket (SubB) overskriver ikke Booket; CANCELLED (SubD) sætter Cancelled;
          ansvarlig og notice røres aldrig.
  SUB-04  Genaktivering: CANCELLED -> ACTIVE fjerner kun den Cisco-afledte livscyklusstatus.
  SUB-05  Teamets ark med ændringer: rettelser i programmet vinder; ikke-rettede felter følger arket; tom ansvarlig i
          arket = ingen ansvarlig (særregel), undtagen ved rettelse i programmet.
  SUB-06  Teamets ark fra en tidligere periode importeret efter den nuværende: datoer og status flyttes ikke tilbage;
          arkets værdier gemmes kun i historikken.
  SUB-07  Rækkefølge: teamets ark FØR Workbench (ny database): Cisco tildeler ikke ansvarlig og fjerner ikke arkets.
  SUB-08  Ny periode fra Workbench (SubB fornyet et år): status og notice flyttes til historikken; ansvarlig bliver;
          den bookede tidligere periode tæller på sin egen dato.
  SUB-09  Workbench med kun SubA (ændret antal): kun SubA's linjedetaljer udskiftes; de andre aftaler er urørte.
  SUB-10  Ugyldig fil (ukendt fane, tom CSV, CSV uden Subscription ID): afvises, intet ændres.
  SUB-11  Samme Workbench-indhold som CSV giver samme faglige resultat som .xlsx (ny database).
Kør fra repo-roden: python tests/import_184_subs_test.py
"""
import os, sys, io, csv, json, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('tests'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import fixed_today
T = fixed_today.install('2026-11-16')
import openpyxl, xlsxwriter
import app, ccwr_lines, subscriptions, activity, periods
from import_184_snapshot import snapshot, diff, changes, report

os.makedirs('tdb', exist_ok=True)
DB = os.path.abspath('tdb/import_184_subs.db')
BASE = os.path.abspath('tdb/import_184_subs_base.db')
RESULTS = []
def check(scn, ok, msg, unresolved=False):
    res = 'UAFKLARET' if unresolved else ('BESTÅET' if ok else 'FEJL')
    print(f'  {res:9} {scn} {msg}', flush=True)
    RESULTS.append((scn, msg, res))

WB_HDR = [h for h in next(openpyxl.load_workbook('testdata/synth_workbench.xlsx', read_only=True).active.iter_rows(values_only=True)) if h]
TS_HDR = [h for h in next(openpyxl.load_workbook('testdata/synth_internt_subscriptions.xlsx', read_only=True).active.iter_rows(values_only=True))]
CC_HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_licenses.xlsx', read_only=True).active.iter_rows(values_only=True)
                          if r and 'Product /Offer Name' in r) if h]
TXT = lambda d: d.strftime('%d %b %Y')
REN = {'SubA': datetime.date(2027, 1, 15), 'SubB': datetime.date(2027, 2, 15), 'SubC': datetime.date(2027, 3, 15),
       'SubD': datetime.date(2027, 4, 15), 'SubE': datetime.date(2027, 5, 15)}
CUST = {'SubA': 'TESTKUNDE ALFA A/S', 'SubB': 'TESTKUNDE ALFA A/S', 'SubC': 'TESTKUNDE BETA A/S', 'SubD': 'TESTKUNDE BETA A/S', 'SubE': 'TESTKUNDE GAMMA A/S'}
SID = {k: 'Sub1840' + str(i) for i, k in enumerate(REN, 1)}
NOTE = {'SubA': 'Note A', 'SubB': 'Note B', 'SubC': 'Note C', 'SubD': ''}


def wb_line(k, item='E3N-AIRT-DNA-A', mm='Major', qty=5, status='ACTIVE', ren=None):
    r = ren or REN[k]
    return {'End Customer': CUST[k], 'Offer Name': 'E3-N-AIR', 'Item Name': item, 'Major/Minor': mm, 'Quantity': qty,
            'Subscription ID': SID[k], 'Status': status, 'Start Date': TXT(r - datetime.timedelta(days=365)), 'End Date': TXT(r - datetime.timedelta(days=1)),
            'Renewal Date': TXT(r), 'Currency': 'USD', 'Monthly Charge': '10.00', 'Purchase Order Number': 'PO-' + k, 'Unit Net Price': '2.00',
            'Unit List Price': '3.00', 'Customer Success Manager': 'Cisco Testperson'}


def WB(changes_=None, only=None):
    """Workbench-linjer; changes_ = {k: dict af wb_line-argumenter} for de linjer, der skal se anderledes ud."""
    ch = changes_ or {}
    out = []
    for k in ('SubA', 'SubB', 'SubC', 'SubD'):
        if only and k not in only:
            continue
        out.append(wb_line(k, **ch.get(k, {})))
        if k == 'SubA':
            out.append(wb_line(k, item='E3N-AIRT-ADD-ON', mm='Minor', qty=ch.get(k, {}).get('qty', 5), status=ch.get(k, {}).get('status', 'ACTIVE'),
                               ren=ch.get(k, {}).get('ren')))
    return out


def ts_row(k, agent, status, notice, ren=None):
    r = ren or REN[k]
    vals = {'End Customer': CUST[k], 'Offer Name': 'E3-N-AIR', 'Service Agent': agent, 'Notice': notice, 'Start Date': TXT(r - datetime.timedelta(days=365)),
            'End Date': TXT(r - datetime.timedelta(days=1)), 'Renewal Date': TXT(r), 'Currency': 'USD', 'Monthly Charge': '10.00'}
    row, seen = [], {}
    for h in TS_HDR:
        seen[h] = seen.get(h, 0) + 1
        if h == 'Subscription ID':
            row.append(SID[k])
        elif h == 'Status':
            row.append(status if seen[h] == 1 else 'ACTIVE')   # 1. "Status" = teamets status, 2. "Status" = Ciscos status
        else:
            row.append(vals.get(h, ''))
    return row


TS_A = [ts_row('SubA', 'Anna', 'I gang', 'Note A'), ts_row('SubB', 'Bo', 'Booket', 'Note B'),
        ts_row('SubC', 'Carl', '', 'Note C'), ts_row('SubD', '', '', '')]


def xlsx(sheet, header, rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet(sheet)
    ws.write_row(0, 0, header)
    for i, r in enumerate(rows):
        ws.write_row(1 + i, 0, [r.get(h, '') for h in header] if isinstance(r, dict) else r)
    wb.close()
    return b.getvalue()


def wb_csv(rows):
    s = io.StringIO(); w = csv.writer(s, delimiter=';')
    w.writerow(['Report: Subscription Details-Line Level']); w.writerow([])
    w.writerow(WB_HDR)
    for r in rows:
        w.writerow([r.get(h, '') for h in WB_HDR])
    return s.getvalue().encode('utf-8-sig')


def imp_wb(rows, name='workbench.xlsx'):
    return subscriptions.save(DB, name, subscriptions.parse_file(xlsx('Subscription Details-Line Level', WB_HDR, rows), name))
def imp_ts(rows, name='teamets-ark.xlsx'):
    return subscriptions.save(DB, name, subscriptions.parse_file(xlsx('Subscription Details-Header', TS_HDR, rows), name))


def cc_line(k, product, mm, status='ACTIVE'):
    r = REN[k]
    return {'Product /Offer Name': product, 'Subscription ID/Contract Number': SID[k], 'Status': status, 'End Customer Name': CUST[k],
            'End Customer ID': '72%02d' % list(REN).index(k), 'Major/Minor': mm, 'Start Date': (r - datetime.timedelta(days=365)).strftime('%d-%b-%Y'),
            'End Date': (r - datetime.timedelta(days=1)).strftime('%d-%b-%Y'), 'Renewal Date': r.strftime('%d-%b-%Y'), 'Currency': 'USD',
            'Monthly Cost': '10.00', 'Quantity': '5', 'Description': 'Testsubscription'}


def imp_cc(rows, name='ccwr-subs.xlsx'):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(3, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(5, 0, CC_HDR)
    for i, r in enumerate(rows):
        ws.write_row(6 + i, 0, [r.get(h, '') for h in CC_HDR])
    wb.close()
    p = ccwr_lines.preview(DB, b.getvalue(), name)
    return p, ccwr_lines.confirm(DB, p['token'], name, '', '')


def _copy(src, dst):
    with sqlite3.connect(src) as a, sqlite3.connect(dst) as b:
        a.backup(b)


def fresh():
    for s in ('', '-wal', '-shm', '-journal'):
        if os.path.exists(DB + s): os.remove(DB + s)
    app.DB = Path(DB)
    app.init()
    subscriptions.setup(DB)
    activity.set_context('Bo', 'testprofil')


def build_base():
    fresh()
    imp_wb(WB())
    imp_ts(TS_A)
    subscriptions.edit(DB, SID['SubA'], 'agent', 'Bo')
    subscriptions.edit(DB, SID['SubC'], 'status', 'Fravalgt')
    _copy(DB, BASE)


def restore():
    _copy(BASE, DB)
    app.DB = Path(DB)


def subs():
    with sqlite3.connect(DB) as c:
        c.row_factory = sqlite3.Row
        return {r['sub_id']: dict(r) for r in c.execute('SELECT * FROM sub_rows')}
def lines(sid):
    with sqlite3.connect(DB) as c:
        return sorted(c.execute('SELECT item,major_minor,quantity,unit_net_price FROM sub_lines WHERE sub_id=?', (sid,)).fetchall())
def hist(sid):
    with sqlite3.connect(DB) as c:
        return c.execute("SELECT period,status,comment FROM period_history WHERE kind='sub' AND key=? ORDER BY period", (sid,)).fetchall()


BUSINESS = ('agent', 'status', 'notice')
# ---------------- facit (skrevet i hånden) ----------------
FACIT_BASE = {'SubA': ('Bo', 'I gang', 'Note A'), 'SubB': ('Bo', 'Booket', 'Note B'), 'SubC': ('Carl', 'Fravalgt', 'Note C'), 'SubD': ('', '', '')}
FACIT_LINES_A = [('E3N-AIRT-ADD-ON', 'Minor', '5', '2.00'), ('E3N-AIRT-DNA-A', 'Major', '5', '2.00')]


def same_business(scn, label, facit=FACIT_BASE, keys=None):
    S = subs()
    for k in keys or facit:
        got = tuple((S.get(SID[k]) or {}).get(f) or '' for f in BUSINESS)
        check(scn, got == facit[k], f'{k} {label}: ansvarlig/status/notice {facit[k]} (faktisk {got})')


def unexpected(scn, before, after, allow):
    bad = diff(before, after, allow)
    check(scn, not bad, 'Ingen uforklarede ændringer uden for tilladelseslisten' + ('' if not bad else '\n' + report(bad)))


# Hvad en almindelig subscriptions-import MÅ ændre: importpost, last_seen og source_type (= seneste kilde, kun oplysning).
# sub_sheet_rows er teamets ark "præcis som uploadet" og udskiftes helt ved hver import af arket.
WB_ALLOW = {'sub_imports': {'insert': True}, 'sub_rows': {'update': {'last_seen', 'source_type'}}, 'sub_lines': {}}
SHEET = {'sub_sheet_rows': {'insert': True, 'delete': True, 'update': '*'}}


# ================= kørsel =================
print('Udgangspunkt: Workbench -> teamets ark -> rettelser i programmet')
build_base()
same_business('BASIS', 'før')
check('BASIS', lines(SID['SubA']) == FACIT_LINES_A, f'SubA har to produktlinjer fra Workbench ({lines(SID["SubA"])})')
check('BASIS', len(subs()) == 4, f'Fire aftaler – én pr. Subscription ID ({len(subs())})')

# ---- SUB-01 ----
print('SUB-01  Workbench A -> A')
restore()
b0 = snapshot(DB)
r = imp_wb(WB(), 'workbench-igen.xlsx')
b1 = snapshot(DB)
unexpected('SUB-01', b0, b1, WB_ALLOW)
same_business('SUB-01', 'efter identisk Workbench')
check('SUB-01', lines(SID['SubA']) == FACIT_LINES_A and r['new_period'] == 0, f'Linjedetaljer uændrede, ingen ny periode ({r})')

# ---- SUB-02 ----
print('SUB-02  CCW-R Subscriptions med de samme aftaler + SubE')
restore()
b0 = snapshot(DB)
cc = [cc_line('SubA', 'E3-N-AIR', 'Major'), cc_line('SubA', 'E3N-CCWR-ONLY', 'Minor'), cc_line('SubB', 'E3-N-AIR', 'Major'),
      cc_line('SubC', 'E3-N-AIR', 'Major'), cc_line('SubD', 'E3-N-AIR', 'Major'), cc_line('SubE', 'E3-N-AIR', 'Major')]
p, r = imp_cc(cc)
b1 = snapshot(DB); S = subs()
check('SUB-02', p['counts'].get('subscription') == 6 and r['subscriptions_synced'] == 5, f'6 CCW-R-linjer -> 5 aftaler synkroniseret ({p["counts"]}, {r["subscriptions_synced"]})')
check('SUB-02', len(S) == 5 and SID['SubE'] in S, f'Én aftale pr. Subscription ID: 5 aftaler, SubE oprettet ({sorted(S)})')
same_business('SUB-02', 'efter CCW-R')
check('SUB-02', lines(SID['SubA']) == FACIT_LINES_A, f'SubA beholder Workbench-linjerne (de rigere); CCW-R-linjen "E3N-CCWR-ONLY" er ikke tilføjet ({lines(SID["SubA"])})')
check('SUB-02', [x[0] for x in lines(SID['SubE'])] == ['E3-N-AIR'], f'SubE får CCW-R-linjen som detalje ({lines(SID["SubE"])})')
check('SUB-02', (S[SID['SubE']]['agent'] or '') == '' and (S[SID['SubE']]['status'] or '') == '', 'Cisco tildeler ikke ansvarlig eller status til den nye aftale')
mon = changes(b0, b1, 'sub_rows', ['monthly'])
check('SUB-02', True, f'Månedsprisen skifter efter den sidst importerede kilde: SubA {mon.get((SID["SubA"],), {}).get("monthly")} – Workbench tager '
      'første linjes "Monthly Charge", CCW-R lægger "Monthly Cost" for alle aftalens linjer sammen. Hvilken kilde der gælder for pris, og om Ciscos '
      'linjebeløb er pr. linje eller pr. aftale, er ikke dokumenteret (syntetiske data – skal efterprøves på ejerens rigtige filer)', unresolved=True)
allow = {'sub_imports': {'insert': True}, 'sub_rows': {'update': {'last_seen', 'source_type', 'renewal', 'end', 'start', 'auto_renew_term', 'change_deadline', 'monthly'}, 'insert': True},
         'sub_lines': {'insert': True, 'only': {k for k in b1['sub_lines'] if k[0] == SID['SubE']}},
         'ccwr_lines': {'insert': True}, 'ccwr_imports': {'insert': True}, 'ccwr_history': {'insert': True}, 'ccwr_history_counts': {'insert': True},
         'ccwr_stage': {'insert': True, 'delete': True}, 'app_settings': {'update': {'value'}, 'insert': True}}
unexpected('SUB-02', b0, b1, allow)
dch = changes(b0, b1, 'sub_rows', ['renewal', 'end', 'start'])
same_dates = all(subscriptions.iso_date(a or '') == subscriptions.iso_date(b or '') for v in dch.values() for a, b in v.values())
check('SUB-02', same_dates, f'Datoerne skrives om til ISO-format, men er de samme datoer ({len(dch)} aftaler)')

# ---- SUB-03 ----
print('SUB-03  EXPIRED på Booket og CANCELLED')
restore()
b0 = snapshot(DB)
imp_wb(WB({'SubB': {'status': 'EXPIRED'}, 'SubD': {'status': 'CANCELLED'}, 'SubC': {'status': 'EXPIRED'}}), 'workbench-livscyklus.xlsx')
b1 = snapshot(DB); S = subs()
check('SUB-03', S[SID['SubB']]['status'] == 'Booket' and S[SID['SubB']]['cisco_status'] == 'EXPIRED',
      f'EXPIRED overskriver ikke Booket; Ciscos status står særskilt (status {S[SID["SubB"]]["status"]!r}, Cisco {S[SID["SubB"]]["cisco_status"]!r})')
check('SUB-03', S[SID['SubD']]['status'] == 'Cancelled', f'CANCELLED sætter Cancelled – den dokumenterede undtagelse ({S[SID["SubD"]]["status"]!r})')
check('SUB-03', S[SID['SubC']]['status'] == 'Expired',
      f'EXPIRED på en aftale, der er rettet til "Fravalgt" i programmet, sætter Expired ({S[SID["SubC"]]["status"]!r}). Følger reglen "Cisco er autoritativ for '
      'Cancelled/Expired" (kun Booket er undtaget); begge tæller som Fravalgt')
check('SUB-03', subscriptions.period_cat(S[SID['SubC']])[0] == 'declined', 'SubC tæller fortsat som Fravalgt')
same_business('SUB-03', 'efter livscyklus', {k: (a, s, n) for k, (a, s, n) in
                                             {**FACIT_BASE, 'SubC': ('Carl', 'Expired', 'Note C'), 'SubD': ('', 'Cancelled', '')}.items()})
unexpected('SUB-03', b0, b1, {'sub_imports': {'insert': True}, 'sub_rows': {'update': {'last_seen', 'source_type', 'cisco_status', 'status'}, 'only': {(SID[k],) for k in ('SubB', 'SubC', 'SubD')} | {(SID['SubA'],)}}})

# ---- SUB-04 ----
print('SUB-04  CANCELLED -> ACTIVE')
imp_wb(WB(), 'workbench-aktiv-igen.xlsx')
S = subs()
check('SUB-04', (S[SID['SubD']]['status'] or '') == '', f'SubD: den Cisco-afledte Cancelled fjernes ved genaktivering ({S[SID["SubD"]]["status"]!r})')
check('SUB-04', S[SID['SubC']]['status'] == 'Fravalgt', f'SubC: programmets rettelse "Fravalgt" kommer tilbage ved genaktivering ({S[SID["SubC"]]["status"]!r})')
check('SUB-04', S[SID['SubB']]['status'] == 'Booket', 'SubB er fortsat Booket')

# ---- SUB-05 ----
print('SUB-05  Teamets ark med ændringer')
restore()
b0 = snapshot(DB)
imp_ts([ts_row('SubA', 'Carl', 'Booket', 'Ny note A'), ts_row('SubB', '', 'I gang', 'Ny note B'),
        ts_row('SubC', 'Anna', 'I gang', ''), ts_row('SubD', 'Bo', '', '')], 'teamets-ark-B.xlsx')
b1 = snapshot(DB)
# Facit: SubA ansvarlig rettet i programmet (Bo) vinder; status/notice følger arket. SubB tom ansvarlig = ingen ansvarlig.
# SubC status rettet i programmet (Fravalgt) vinder; notice følger arket (tom). SubD ansvarlig Bo fra arket.
FACIT_5 = {'SubA': ('Bo', 'Booket', 'Ny note A'), 'SubB': ('', 'I gang', 'Ny note B'), 'SubC': ('Anna', 'Fravalgt', ''), 'SubD': ('Bo', '', '')}
same_business('SUB-05', 'efter teamets ark B', FACIT_5)
check('SUB-05', True, 'SubC: en tom Notice i teamets ark sletter den gemte note "Note C" (arket gælder for felter, der ikke er rettet i programmet). '
      'Det er nuværende adfærd og ikke beskrevet som regel for blanke felter i teamets ark – PMC-reglen ("tom celle overskriver aldrig") gælder ikke her',
      unresolved=True)
unexpected('SUB-05', b0, b1, {'sub_imports': {'insert': True}, 'sub_rows': {'update': {'last_seen', 'agent', 'agent_source', 'status', 'notice', 'source_type'}}, **SHEET})

# ---- SUB-06 ----
print('SUB-06  Teamets ark fra en tidligere periode efter den nuværende')
restore()
before = subs()
old = REN['SubB'] - datetime.timedelta(days=365)
b0 = snapshot(DB)
r = imp_ts([ts_row('SubB', 'Anna', 'Fravalgt', 'Gammel note', ren=old)], 'gammelt-ark.xlsx')
b1 = snapshot(DB); S = subs()
check('SUB-06', all(S[SID['SubB']][f] == before[SID['SubB']][f] for f in ('renewal', 'end', 'start', 'status', 'notice', 'agent', 'status_period')),
      f'SubB: datoer, status, notice, ansvarlig og periode er uændrede (renewal {S[SID["SubB"]]["renewal"]}, status {S[SID["SubB"]]["status"]!r})')
check('SUB-06', hist(SID['SubB']) == [(old.isoformat(), 'Fravalgt', 'Gammel note')] and r['old_period_values'] == 1,
      f'Arkets værdier for den gamle periode står kun i historikken ({hist(SID["SubB"])})')
unexpected('SUB-06', b0, b1, {'sub_imports': {'insert': True}, 'period_history': {'insert': True}, 'sub_rows': {'update': {'last_seen'}, 'only': {(SID['SubB'],)}}, **SHEET})

# ---- SUB-07 ----
print('SUB-07  Teamets ark før Workbench (ny database)')
fresh()
imp_ts(TS_A, 'ark-forst.xlsx')
b0 = snapshot(DB)
imp_wb(WB(), 'workbench-efter.xlsx')
b1 = snapshot(DB)
FACIT_7 = {'SubA': ('Anna', 'I gang', 'Note A'), 'SubB': ('Bo', 'Booket', 'Note B'), 'SubC': ('Carl', '', 'Note C'), 'SubD': ('', '', '')}
same_business('SUB-07', 'efter Workbench', FACIT_7)
check('SUB-07', lines(SID['SubA']) == FACIT_LINES_A, 'Workbench tilføjer linjedetaljerne')
unexpected('SUB-07', b0, b1, {'sub_imports': {'insert': True}, 'sub_rows': {'update': {'last_seen', 'source_type', 'offer', 'po', 'cisco_status', 'currency', 'monthly'}},
                              'sub_lines': {'insert': True}})

# ---- SUB-08 ----
print('SUB-08  Ny periode fra Workbench')
restore()
nxt = REN['SubB'] + datetime.timedelta(days=181)   # ny periode (> 30 dage senere) og inden for de næste 12 måneder
r = imp_wb(WB({'SubB': {'ren': nxt}}), 'workbench-fornyet.xlsx')
S = subs()
check('SUB-08', r['new_period'] == 1, f'Én aftale får ny periode ({r["new_period"]})')
check('SUB-08', (S[SID['SubB']]['status'] or '') == '' and (S[SID['SubB']]['notice'] or '') == '' and S[SID['SubB']]['agent'] == 'Bo',
      f'SubB er åben igen (status/notice tomme); ansvarlig Bo bliver ({S[SID["SubB"]]["agent"]!r})')
check('SUB-08', hist(SID['SubB']) == [(REN['SubB'].isoformat(), 'Booket', 'Note B')], f'Booket og Note B står i historikken på den gamle periode ({hist(SID["SubB"])})')
wl = [x for x in subscriptions.work_lines(DB) if x['sub_id'] == SID['SubB']]
check('SUB-08', sorted((x['date'].isoformat(), x['cat']) for x in wl) == [(REN['SubB'].isoformat(), 'booked'), (nxt.isoformat(), 'none')],
      f'Min uge/konkurrence: den bookede periode tæller på sin egen dato, den nye er åben ({sorted((x["date"].isoformat(), x["cat"]) for x in wl)})')
same_business('SUB-08', 'efter ny periode', keys=['SubA', 'SubC', 'SubD'])

# ---- SUB-09 ----
print('SUB-09  Workbench med kun SubA')
restore()
b0 = snapshot(DB)
imp_wb(WB({'SubA': {'qty': 7}}, only=['SubA']), 'workbench-kun-A.xlsx')
b1 = snapshot(DB)
check('SUB-09', [x[2] for x in lines(SID['SubA'])] == ['7', '7'], f'SubA får de nye linjedetaljer (antal 7) ({lines(SID["SubA"])})')
unexpected('SUB-09', b0, b1, {'sub_imports': {'insert': True}, 'sub_rows': {'update': {'last_seen', 'source_type'}, 'only': {(SID['SubA'],)}},
                              'sub_lines': {'update': {'quantity'}, 'only': {k for k in b0['sub_lines'] if k[0] == SID['SubA']}}})
same_business('SUB-09', 'efter Workbench kun A')

# ---- SUB-10 ----
print('SUB-10  Ugyldige filer')
restore()
b0 = snapshot(DB)
for label, blob, name in [('ukendt fane', xlsx('Ark1', WB_HDR, WB()), 'forkert.xlsx'), ('tom CSV', b'', 'tom.csv'),
                          ('CSV uden Subscription ID', 'A;B\n1;2\n'.encode(), 'uden-id.csv'), ('ikke Excel', b'PK-ikke-en-zip', 'skidt.xlsx')]:
    try:
        subscriptions.save(DB, name, subscriptions.parse_file(blob, name)); err = None
    except Exception as e:   # noqa: BLE001 – enhver afvisning tæller, så længe intet gemmes
        err = f'{type(e).__name__}: {e}'
    check('SUB-10', bool(err), f'{label} afvises ({err})')
unexpected('SUB-10', b0, snapshot(DB), {})

# ---- SUB-11 ----
print('SUB-11  Samme indhold som CSV')
fresh()
subscriptions.save(DB, 'workbench.csv', subscriptions.parse_file(wb_csv(WB()), 'workbench.csv'))
csv_rows = {k: {f: v[f] for f in ('customer', 'offer', 'renewal', 'end', 'start', 'currency', 'monthly', 'po', 'cisco_status')} for k, v in subs().items()}
csv_lines = {SID[k]: lines(SID[k]) for k in ('SubA', 'SubB')}
fresh()
imp_wb(WB())
x_rows = {k: {f: v[f] for f in ('customer', 'offer', 'renewal', 'end', 'start', 'currency', 'monthly', 'po', 'cisco_status')} for k, v in subs().items()}
x_lines = {SID[k]: lines(SID[k]) for k in ('SubA', 'SubB')}
check('SUB-11', csv_rows == x_rows, 'CSV og .xlsx giver samme aftaler og felter' + ('' if csv_rows == x_rows else f' (CSV {csv_rows} / xlsx {x_rows})'))
check('SUB-11', csv_lines == x_lines, 'CSV og .xlsx giver samme linjedetaljer' + ('' if csv_lines == x_lines else f' ({csv_lines} / {x_lines})'))

# ---------------- opsummering ----------------
print()
n = {k: sum(1 for x in RESULTS if x[2] == k) for k in ('BESTÅET', 'FEJL', 'UAFKLARET')}
print(f'Resultat: {n["BESTÅET"]} bestået, {n["FEJL"]} fejl, {n["UAFKLARET"]} uafklaret')
out = os.environ.get('IMPORT_184_REPORT')
if out:
    Path(out).write_text(json.dumps(RESULTS, ensure_ascii=False, indent=1), encoding='utf-8')
if n['FEJL']:
    print('FEJL'); sys.exit(1)
print('OK')
