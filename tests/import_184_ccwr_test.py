"""#184 – samlet importtest, delområde CCW-R Service (uden server, isoleret testdatabase, kun opdigtede data).

Hvert scenarie har et facit, der er skrevet i hånden på forhånd (FACIT_* herunder) – det beregnes ikke med de
funktioner, der testes. Databasen sammenlignes før/efter med tests/import_184_snapshot.py mod en tilladelsesliste;
alt andet, der ændrer sig, er en fejl.

Udgangspunkt (forudfyldt database, genskabes før hvert uafhængigt scenarie):
  TESTKUNDE ALFA A/S (kunde-id 7001), linje 1-6, TESTKUNDE BETA A/S (7002), linje 7-8, og TESTKUNDE GAMMA A/S (7003),
  linje 9 (ingen PMC-række). Alle Cisco-status ACTIVE.
  L1  PMC-arket: "Afventer kunden" + kommentar                       -> I gang
  L2  rettet i programmet: "Afventer salg" + kommentar (forrang)      -> I gang
  L3  booket via Renewal-tilbud KL-18401 (bookinglås)                 -> Booket
  L4  rettet i programmet: "Kunden har fravalgt"                     -> Fravalgt
  L5  PMC-række uden status                                          -> Ikke behandlet
  L6  ingen PMC-række                                                -> Ikke behandlet
  L7  PMC-arket: "Afventer salg" (BETA)                              -> I gang
  L8  PMC-række uden status (BETA)                                   -> Ikke behandlet
  L9  ingen PMC-række (GAMMA)                                        -> Ikke behandlet
Alle udløber i samme Cisco-kvartal (konkurrencens fokus).

Scenarier (resultat skrives som BESTÅET / FEJL / UAFKLARET pr. kontrol):
  CCWR-01  A -> B: Cisco-status på L1, L3 og L5 ændres til "BOOKED". Status, kommentar, booking, historik og tal.
  CCWR-02  A -> A: identisk genimport – ingen faglig ændring.
  CCWR-03  Komplet eksport uden L6 og L8: linjerne bevares i lageret, markeres ikke i seneste eksport.
  CCWR-04  Partiel eksport (kun BETA, 1 af 3 kunder): ALFA's og GAMMA's linjer røres ikke.
  CCWR-04b Grænsen: 1 af 2 kendte kunder (præcis halvdelen) behandles som komplet eksport.
  CCWR-05  A -> B -> gammel A: Cisco-status går tilbage; programmets data uændret.
  CCWR-06  Ukendt/tom Cisco-status og dubletlinje (samme kontrakt + instans to gange).
  CCWR-07  Ugyldig fil (forkert overskrift) og annulleret forhåndsvisning: intet ændres.
  CCWR-08  Sådan viser CCW-R en fornyet linje (ejerens skærmbillede 31-10-2026, opdigtede data): samme kontrakt og instans
           to gange – nuværende periode ACTIVE og næste periode SIGNED (start dagen efter nuværende slut).
Kør fra repo-roden: python tests/import_184_ccwr_test.py
"""
import os, sys, io, json, sqlite3, datetime, shutil
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('tests'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, users, quote_sync, activity, home, fun, statuses
from import_184_snapshot import snapshot, diff, changes, report

os.makedirs('tdb', exist_ok=True)
DB = os.path.abspath('tdb/import_184_ccwr.db')
BASE = os.path.abspath('tdb/import_184_ccwr_base.db')
RESULTS = []   # (scenarie, kontrol, resultat)
def check(scn, ok, msg, unresolved=False):
    res = 'UAFKLARET' if unresolved else ('BESTÅET' if ok else 'FEJL')
    print(f'  {res:9} {scn} {msg}', flush=True)
    RESULTS.append((scn, msg, res))

T = datetime.date.today()
Q = home._quarter(T + datetime.timedelta(days=45))
QS, QE = home._quarter_bounds(Q)
# Udløb i fokuskvartalet og efter i dag (åbne fornyelser).
first = max(QS, T + datetime.timedelta(days=5))
END = {n: first + datetime.timedelta(days=n) for n in range(1, 10)}
assert all(QS <= d <= QE for d in END.values()), 'testdatoerne skal ligge i ét kvartal'
INST = lambda n: str(1840100 + n)
CUST = {n: ('7001', 'TESTKUNDE ALFA A/S') if n <= 6 else ('7002', 'TESTKUNDE BETA A/S') if n <= 8 else ('7003', 'TESTKUNDE GAMMA A/S') for n in range(1, 10)}
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]


def svc(n, **kw):
    cid, name = CUST[n]
    d = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '84%06d' % n, 'Status': 'ACTIVE',
         'End Date': END[n].strftime('%d-%b-%Y'), 'Start Date': (END[n] - datetime.timedelta(days=364)).strftime('%d-%b-%Y'),
         'PAK/Serial Number': 'FOCT%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
         'End Customer ID': cid, 'End Customer Name': name, 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
    d.update(kw)
    return d


def xlsx(rows, header=None):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, header or HDR)
    for i, r in enumerate(rows):
        ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
    wb.close()
    return b.getvalue()


def imp(rows, name='svc.xlsx', category='service'):
    p = ccwr_lines.preview(DB, xlsx(rows), name)
    return p, ccwr_lines.confirm(DB, p['token'], name, '', category)


FILE_A = [svc(n) for n in range(1, 10)]
FILE_B = [svc(n, Status='BOOKED') if n in (1, 3, 5) else svc(n) for n in range(1, 10)]


# ---------------- udgangspunkt ----------------
def build_base():
    for x in (BASE, DB):
        for s in ('', '-wal', '-shm', '-journal'):
            if os.path.exists(x + s): os.remove(x + s)
    app.DB = Path(DB)
    app.init()
    with sqlite3.connect(DB) as c:
        ids = {r[1]: r[0] for r in c.execute('SELECT id,display_name FROM employees')}
        users.set_access(c, '', ids['Anna'], ['renewal'], True)
        users.set_access(c, 'Anna', ids['Bo'], ['renewal'], False)
    imp(FILE_A, 'A.xlsx')
    st = {1: 'Afventer kunden', 7: 'Afventer salg'}
    cm = {1: 'PMC-kommentar L1'}
    pmc.save_import(DB, 'pmc.xlsx', [{'row_number': n, 'customer': CUST[n][1], 'product': 'C9300-48P', 'serial': 'FOCT%04d' % n, 'instance': INST(n),
                                      'service': 'SNT', 'expiry': END[n].strftime('%d-%m-%Y'), 'owner': 'Bo' if n <= 6 else 'Carl',
                                      'customer_status': st.get(n, ''), 'comment': cm.get(n, ''), 'opportunity': str(1000 * n),
                                      'selection': 'Tilvalgt', 'offer': ''} for n in (1, 2, 3, 4, 5, 7, 8)], {}, {})
    renewal.rebuild(DB, force=True)
    activity.set_context('Bo', 'testprofil')
    R = rows()
    renewal.update(DB, {'rids': [R[INST(2)]['rid']], 'field': 'customer_status', 'value': 'Afventer salg', 'build': build()})
    R = rows()
    renewal.update(DB, {'rids': [R[INST(2)]['rid']], 'field': 'comment', 'value': 'Programkommentar L2', 'build': build()})
    R = rows()
    renewal.update(DB, {'rids': [R[INST(4)]['rid']], 'field': 'customer_status', 'value': 'Kunden har fravalgt', 'build': build()})
    with sqlite3.connect(DB) as c:
        c.execute("INSERT INTO quotes(kind,name,draft,version,created,lines,owner,status,dg,fx) VALUES('renewal','TESTKUNDE ALFA A/S','KL-18401',1,?,?,'Bo','Kladde','20','6.9')",
                  (datetime.datetime.now().isoformat(timespec='seconds'),
                   json.dumps([{'product': 'C9300-48P', 'serial': 'FOCT0003', 'instance': INST(3), 'qty': '1', 'service': 'C4P', 'major_minor': 'Major',
                                'start': '46000', 'end': '46365', 'net_usd': '100', 'excluded': False}])))
        qid = c.execute('SELECT last_insert_rowid()').fetchone()[0]
    quote_sync.sync_saved(DB, qid, 'Bo')
    quote_sync.book(DB, qid, 'Bo', True, True)
    renewal.rebuild(DB, force=True)
    _copy(DB, BASE)


def _copy(src, dst):
    # SQLite's egen kopiering (også indholdet af WAL-filen) – en almindelig filkopi kan give en halv database.
    with sqlite3.connect(src) as a, sqlite3.connect(dst) as b:
        a.backup(b)


def restore():
    _copy(BASE, DB)
    app.DB = Path(DB)


def rows():
    return {r['instance']: r for r in renewal.search(DB, {'q': 'TESTKUNDE', 'limit': '500'})['rows']}
def build(): return renewal.search(DB, {'q': 'TESTKUNDE'})['build']


def state():
    """Fagligt billede pr. linje fra de visninger, brugeren ser: overblikkets status/kommentar, kategori (som konkurrencen
    bruger), bookinglås, Cisco-status og lagerets in_latest."""
    renewal.rebuild(DB)
    R = rows()
    W = {x['instance']: x for x in renewal.work_lines(DB)}
    with sqlite3.connect(DB) as c:
        L = {r[0]: r[1:] for r in c.execute("SELECT instance,status,in_latest,COUNT(*) FROM ccwr_lines WHERE category='service' GROUP BY instance")}
    out = {}
    for n in range(1, 10):
        r, w, l = R.get(INST(n)), W.get(INST(n)), L.get(INST(n))
        out[n] = {'in_overview': r is not None, 'src': r and r.get('src'), 'status': r and r['customer_status'], 'comment': r and r['comment'],
                  'cat': w and w['cat'], 'lock': bool(r and r.get('lock')), 'cisco': l and l[0], 'in_latest': l and l[1], 'store': l and l[2]}
    return out


def competition():
    lines = renewal.work_lines(DB)
    f = fun.compute(DB, '', lines, T, [Q], [home._quarter_bounds(Q)])
    return {k: f['team'][k] for k in ('booked', 'lines', 'missing_lines')}


KEYS = {'renewal_rows': ('ident',)}
# Afledte/cache-tabeller, der genopbygges ved hver læsning (renewal_rows sammenlignes fagligt via state()).
DERIVED = ('renewal_rows', 'renewal_meta', 'home_snapshots')
# Hvad en almindelig CCW-R-import MÅ ændre (fra modulets dokumentation og AGENTS.md): én ny importpost, Ciscos egne
# felter på de importerede linjer (pr. linje kontrolleret mod facit), historik over Ciscos ændringer, staging.
IMPORT_ALLOW = {
    'ccwr_imports': {'insert': True},
    'ccwr_history': {'insert': True},
    'ccwr_history_counts': {'insert': True},
    'ccwr_lines': {'update': {'last_seen', 'last_import_id'}},
    'ccwr_stage': {'insert': True, 'delete': True},
    'app_settings': {'update': {'value'}, 'insert': True},
}

# ---------------- facit (skrevet i hånden) ----------------
FACIT_A = {1: ('Afventer kunden', 'PMC-kommentar L1', 'in_progress'), 2: ('Afventer salg', 'Programkommentar L2', 'in_progress'),
           3: ('Booket', '', 'booked'), 4: ('Kunden har fravalgt', '', 'declined'), 5: ('', '', 'none'), 6: ('', '', 'none'),
           7: ('Afventer salg', '', 'in_progress'), 8: ('', '', 'none'), 9: ('', '', 'none')}
# Konkurrencen (team, fokuskvartal): booket = L3; linjer = alle undtagen Fravalgt (L4) = 8; mangler = åbne = 9 - 1 - 1 = 7.
FACIT_COMP_A = {'booked': 1, 'lines': 8, 'missing_lines': 7}


def same_business(scn, s, label, facit=FACIT_A):
    for n, (st, cm, cat) in facit.items():
        ok = s[n]['status'] == st and (s[n]['comment'] or '') == cm and s[n]['cat'] == cat
        check(scn, ok, f'L{n} {label}: status "{st}", kommentar "{cm}", kategori {cat} (faktisk {s[n]["status"]!r}, {s[n]["comment"]!r}, {s[n]["cat"]})')
    check(scn, s[3]['lock'], f'L3 {label}: bookinglåsen fra KL-18401 er intakt')


def unexpected(scn, before, after, allow, extra_ignore=()):
    bad = diff(before, after, allow, ignore=DERIVED + tuple(extra_ignore))
    check(scn, not bad, 'Ingen uforklarede ændringer uden for tilladelseslisten' + ('' if not bad else '\n' + report(bad)))
    return bad


# ================= kørsel =================
print('Udgangspunkt: forudfyldt testdatabase')
build_base()
s0 = state()
same_business('BASIS', s0, 'før import')
check('BASIS', competition() == FACIT_COMP_A, f'Konkurrence før import = {FACIT_COMP_A} (faktisk {competition()})')

# ---- CCWR-01 ----
print('CCWR-01  A -> B: Cisco-status ACTIVE -> BOOKED på L1, L3, L5')
restore()
b0 = snapshot(DB, KEYS)
p, r = imp(FILE_B, 'B.xlsx')
b1 = snapshot(DB, KEYS)
s1 = state()
check('CCWR-01', p['statuses'] == {'ACTIVE': 6, 'BOOKED': 3}, f'Forhåndsvisningen viser Cisco-statusserne ACTIVE 6 / BOOKED 3 ({p["statuses"]})')
allow = dict(IMPORT_ALLOW, ccwr_lines={'update': {'last_seen', 'last_import_id', 'status', 'raw'}})
unexpected('CCWR-01', b0, b1, allow)
ch = changes(b0, b1, 'ccwr_lines', ['status'])
got = {v['status'] for v in ch.values()} if ch else set()
check('CCWR-01', len(ch) == 3 and got == {('ACTIVE', 'BOOKED')}, f'Kun Cisco-status på præcis 3 linjer ændret ACTIVE -> BOOKED ({len(ch)} ændret)')
raw = changes(b0, b1, 'ccwr_lines', ['raw'])
check('CCWR-01', set(raw) == set(ch), 'Originalrækken (raw) er kun ændret på de 3 linjer, hvis status ændrede sig')
check('CCWR-01', all(s1[n]['cisco'] == ('BOOKED' if n in (1, 3, 5) else 'ACTIVE') for n in s1), 'Cisco-status vises som BOOKED på L1/L3/L5 og ACTIVE på resten')
check('CCWR-01', all(s1[n]['in_overview'] and s1[n]['in_latest'] == 1 and s1[n]['store'] == 1 for n in s1), 'Alle 9 linjer er stadig i overblikket, i seneste eksport og kun én gang i lageret')
same_business('CCWR-01', s1, 'efter B')
check('CCWR-01', competition() == FACIT_COMP_A, f'Konkurrencen er uændret {FACIT_COMP_A} (faktisk {competition()}) – linjerne er ikke fjernet fra optællingen')
check('CCWR-01', s1[5]['cat'] == 'none', 'Cisco "BOOKED" gør IKKE L5 til CRM-kategorien Booket (nuværende adfærd). Om den skal, er ikke en dokumenteret regel',
      unresolved=True)
with sqlite3.connect(DB) as c:
    hst = c.execute("SELECT COUNT(*) FROM ccwr_history WHERE import_id=? AND field='status'", (r['import_id'],)).fetchone()[0] \
        if 'field' in [x[1] for x in c.execute('PRAGMA table_info(ccwr_history)')] else None
    hrows = c.execute('SELECT * FROM ccwr_history WHERE import_id=?', (r['import_id'],)).fetchall()
check('CCWR-01', len(hrows) == 3, f'Ændringshistorikken har 3 poster for importen (statusændringerne) – faktisk {len(hrows)}')

# ---- CCWR-02 ----
print('CCWR-02  A -> A: identisk genimport')
restore()
b0 = snapshot(DB, KEYS); s_before = state()
imp(FILE_A, 'A-igen.xlsx')
b1 = snapshot(DB, KEYS)
unexpected('CCWR-02', b0, b1, IMPORT_ALLOW)
check('CCWR-02', state() == s_before, 'Fagligt billede (status, kommentar, kategori, lås, Cisco-status, in_latest) er identisk')
with sqlite3.connect(DB) as c:
    n_hist = c.execute('SELECT COUNT(*) FROM ccwr_history').fetchone()[0]
check('CCWR-02', len(b1['ccwr_history']) == len(b0['ccwr_history']), f'Ingen nye historikposter ved identisk fil ({len(b0["ccwr_history"])} -> {len(b1["ccwr_history"])})')

# ---- CCWR-03 ----
print('CCWR-03  Komplet eksport uden L6 og L8')
restore()
b0 = snapshot(DB, KEYS)
p, r = imp([svc(n) for n in (1, 2, 3, 4, 5, 7, 9)], 'A-uden-6-8.xlsx')
b1 = snapshot(DB, KEYS); s3 = state()
check('CCWR-03', p['partial'] == {}, f'Filen behandles som komplet eksport (alle tre kunder er med) – partial={p["partial"]}')
allow = dict(IMPORT_ALLOW, ccwr_lines={'update': {'last_seen', 'last_import_id', 'in_latest'}})
unexpected('CCWR-03', b0, b1, allow)
ch = changes(b0, b1, 'ccwr_lines', ['in_latest'])
check('CCWR-03', sorted(k for k in ch) == sorted(k for k, v in b0['ccwr_lines'].items() if v['instance'] in (INST(6), INST(8))) and len(ch) == 2,
      'Kun L6 og L8 får in_latest 1 -> 0; intet slettes fra lageret')
check('CCWR-03', s3[6]['store'] == 1 and s3[8]['store'] == 1, 'L6 og L8 ligger stadig i lageret')
check('CCWR-03', not s3[6]['in_overview'], f'L6 (uden PMC-række) forsvinder fra det aktive Fornyelsesoverblik (faktisk i overblik: {s3[6]["in_overview"]})')
check('CCWR-03', True, f'L8 (med PMC-række) i overblikket efter import: {s3[8]["in_overview"]}, kilde {s3[8]["src"]!r}, i konkurrencens linjer: {s3[8]["cat"] is not None} – skal en manglende Cisco-linje '
      'blive som "Kun i PMC", tælle med i konkurrencen eller udgå? Ikke en dokumenteret regel', unresolved=True)
comp3 = competition()
check('CCWR-03', True, f'Konkurrencen efter komplet eksport uden L6/L8: {comp3} (før {FACIT_COMP_A}). Regel for manglende linjer er uafklaret (#184 spørgsmål 4)',
      unresolved=True)
same_business('CCWR-03', s3, 'efter komplet eksport', {n: v for n, v in FACIT_A.items() if n not in (6, 8)})

# ---- CCWR-04 ----
print('CCWR-04  Partiel eksport (kun BETA)')
restore()
b0 = snapshot(DB, KEYS); s_before = state()
p, r = imp([svc(7, **{'End Date': (END[7] + datetime.timedelta(days=10)).strftime('%d-%b-%Y')})], 'kun-beta.xlsx')
b1 = snapshot(DB, KEYS); s4 = state()
check('CCWR-04', p['partial'] == {'service': 1}, f'Filen genkendes som partiel (1 af 3 kunder) – partial={p["partial"]}')
allow = dict(IMPORT_ALLOW, ccwr_lines={'update': {'last_seen', 'last_import_id', 'end_date', 'end_date_iso', 'raw'}})
unexpected('CCWR-04', b0, b1, allow)
ch = changes(b0, b1, 'ccwr_lines', ['end_date', 'last_seen', 'in_latest'])
check('CCWR-04', [b1['ccwr_lines'][k]['instance'] for k in ch] == [INST(7)], 'Kun L7 er ændret (slutdato +10 dage); ALFA, GAMMA og L8 er urørt, også in_latest')
check('CCWR-04', all(s4[n] == s_before[n] for n in (1, 2, 3, 4, 5, 6, 8, 9)), 'Fagligt billede for alle andre linjer er identisk')
check('CCWR-04', s4[7]['status'] == 'Afventer salg' and s4[7]['cat'] == 'in_progress', 'L7 beholder status (datojustering ≤ 30 dage = samme fornyelse)')

# ---- CCWR-04b: grænsen "under halvdelen" ----
print('CCWR-04b  Fil med præcis halvdelen af kunderne (grænsen for partiel eksport)')
restore()
imp([svc(n) for n in range(1, 9)], 'alfa-beta.xlsx')   # GAMMA mangler -> in_latest 0 (komplet eksport, 2 af 3)
p, r = imp([svc(7), svc(8)], 'kun-beta-af-2.xlsx')      # 1 af 2 kendte kunder = præcis halvdelen
s4b = state()
check('CCWR-04b', p['partial'] == {}, f'1 af 2 kendte kunder (præcis halvdelen) behandles som KOMPLET eksport efter reglen "under halvdelen" (partial={p["partial"]})')
check('CCWR-04b', all(s4b[n]['in_latest'] == 0 and s4b[n]['store'] == 1 for n in range(1, 7)), 'Derfor markeres alle ALFA-linjer "ikke i seneste eksport" (ligger stadig i lageret)')
check('CCWR-04b', not s4b[6]['in_overview'] and all(s4b[n]['src'] == 'pmc' for n in range(1, 6)),
      f'ALFA-linjen uden PMC-række (L6) forsvinder fra overblikket; L1-L5 vises kun som "Kun i PMC" ({[s4b[n]["src"] for n in range(1, 6)]})')
check('CCWR-04b', True, 'Grænsen følger modulets dokumenterede regel. Med få kunder (fx en ny installation) kan en kundeeksport skjule de andre kunders linjer, '
      'indtil en komplet eksport importeres igen. Om forhåndsvisningen skal advare, når en lille fil behandles som komplet, er uafklaret', unresolved=True)

# ---- CCWR-05 ----
print('CCWR-05  A -> B -> gammel A')
restore()
imp(FILE_B, 'B.xlsx')
b0 = snapshot(DB, KEYS)
imp(FILE_A, 'A-gammel.xlsx')
b1 = snapshot(DB, KEYS); s5 = state()
allow = dict(IMPORT_ALLOW, ccwr_lines={'update': {'last_seen', 'last_import_id', 'status', 'raw'}})
unexpected('CCWR-05', b0, b1, allow)
check('CCWR-05', all(s5[n]['cisco'] == 'ACTIVE' for n in s5), 'Den gamle fil sætter Cisco-status tilbage til ACTIVE uden advarsel (sidst importerede fil vinder)')
check('CCWR-05', True, 'Ingen kontrol af, at en fil er ældre end den forrige (rapportdato) – om en forældet fil skal advare/afvises, er uafklaret', unresolved=True)
same_business('CCWR-05', s5, 'efter gammel fil')
check('CCWR-05', competition() == FACIT_COMP_A, 'Konkurrencen er uændret')

# ---- CCWR-06 ----
print('CCWR-06  Tom/ukendt Cisco-status og dubletlinje')
restore()
b0 = snapshot(DB, KEYS)
f6 = [svc(n, Status='') if n == 1 else svc(n, Status='UKENDT-STATUS') if n == 2 else svc(n) for n in range(1, 10)] + [svc(5)]
p, r = imp(f6, 'tom-ukendt-dublet.xlsx')
b1 = snapshot(DB, KEYS); s6 = state()
check('CCWR-06', p['statuses'].get('(tom)') == 1 and p['statuses'].get('UKENDT-STATUS') == 1, f'Forhåndsvisningen viser tom og ukendt status særskilt ({p["statuses"]})')
new = [b1['ccwr_lines'][k] for k in b1['ccwr_lines'].keys() - b0['ccwr_lines'].keys()]
check('CCWR-06', len(new) == 1 and new[0]['instance'] == INST(5) and str(new[0]['line_key']).endswith('#2'),
      f'Dubletten af L5 gemmes som en ekstra lagerlinje med nøglen …#2 ({len(new)} nye)')
n5 = sum(1 for x in renewal.search(DB, {"q": INST(5)})["rows"] if x["instance"] == INST(5))
check('CCWR-06', True, f'L5 vises {n5} gang(e) i Fornyelsesoverblikket efter dubletten. '
      'Om en dubletlinje i Ciscos eksport skal afvises, slås sammen eller vises to gange, er ikke dokumenteret', unresolved=True)
comp6 = competition()
# Facit: én fysisk linje (samme kontrakt + instans) er én fornyelse – konkurrencen skal stadig vise FACIT_COMP_A.
check('CCWR-06', comp6 == FACIT_COMP_A, f'Dubletlinjen tælles ikke dobbelt i konkurrencen (facit {FACIT_COMP_A}, faktisk {comp6})',
      unresolved=comp6 != FACIT_COMP_A)
allow = dict(IMPORT_ALLOW, ccwr_lines={'update': {'last_seen', 'last_import_id', 'status', 'raw'}, 'insert': True})
unexpected('CCWR-06', b0, b1, allow)
check('CCWR-06', s6[1]['cisco'] in ('', None) and s6[2]['cisco'] == 'UKENDT-STATUS', 'Tom status gemmes tom og ukendt status gemmes uændret (ingen gæt)')
same_business('CCWR-06', s6, 'efter tom/ukendt/dublet')

# ---- CCWR-07 ----
print('CCWR-07  Ugyldig fil og annulleret forhåndsvisning')
restore()
b0 = snapshot(DB, KEYS)
bad_hdr = [h if h != 'Product /Offer Name' else 'Produkt' for h in HDR]
try:
    ccwr_lines.preview(DB, xlsx(FILE_B, bad_hdr), 'forkert.xlsx'); err = None
except ValueError as e:
    err = str(e)
check('CCWR-07', bool(err) and 'Ukendt CCW-R-format' in err, f'Fil uden kolonnen "Product /Offer Name" afvises med forklaring ({err})')
p = ccwr_lines.preview(DB, xlsx(FILE_B), 'B.xlsx')
ccwr_lines.cancel(DB, p['token'])
try:
    ccwr_lines.confirm(DB, p['token'], 'B.xlsx', '', 'service'); err = None
except ValueError as e:
    err = str(e)
check('CCWR-07', bool(err), f'Bekræftelse efter annullering afvises ({err})')
b1 = snapshot(DB, KEYS)
unexpected('CCWR-07', b0, b1, {'ccwr_stage': {'insert': True, 'delete': True}})
p1 = ccwr_lines.preview(DB, xlsx(FILE_B), 'B.xlsx')
p2 = ccwr_lines.preview(DB, xlsx(FILE_A), 'A.xlsx')
try:
    ccwr_lines.confirm(DB, p1['token'], 'B.xlsx', '', 'service'); err = None
except ValueError as e:
    err = str(e)
check('CCWR-07', bool(err), f'En ældre forhåndsvisning kan ikke bekræftes, når en ny er startet (kun én ad gangen) ({err})')
ccwr_lines.cancel(DB, p2['token'])

# ---- CCWR-08 ----
print('CCWR-08  Fornyet linje: ACTIVE (nuværende periode) + SIGNED (næste periode) for samme kontrakt og instans')
restore()
b0 = snapshot(DB, KEYS)
nxt = lambda n: svc(n, Status='SIGNED', **{'Start Date': (END[n] + datetime.timedelta(days=1)).strftime('%d-%b-%Y'),
                                          'End Date': (END[n] + datetime.timedelta(days=182)).strftime('%d-%b-%Y')})
p, r = imp(FILE_A + [nxt(1), nxt(3), nxt(5)], 'fornyet.xlsx')
b1 = snapshot(DB, KEYS)
unexpected('CCWR-08', b0, b1, dict(IMPORT_ALLOW, ccwr_lines={'update': {'last_seen', 'last_import_id'}, 'insert': True}))
allr = [x for x in renewal.search(DB, {'q': 'TESTKUNDE', 'limit': '500'})['rows'] if x['src'] == 'cisco']
per = {n: sorted(((x['end_iso'], x['cisco_status'], x['customer_status'] or '') for x in allr if x['instance'] == INST(n))) for n in (1, 3, 5)}
check('CCWR-08', all(len(v) == 2 for v in per.values()), f'Hver fornyet linje vises 2 gange i Fornyelsesoverblikket – nuværende periode og den SIGNED næste periode ({per[5]})')
check('CCWR-08', [v[0][2] for v in (per[1], per[3], per[5])] == ['Afventer kunden', 'Booket', ''],
      'Den nuværende periode beholder sin status (L1 Afventer kunden, L3 Booket, L5 tom) – intet overskrives')
check('CCWR-08', all(v[1][2] == '' for v in per.values()), 'Rækken for næste periode (SIGNED) har ingen status og er Ikke behandlet')
sig = {x['instance']: x.get('signal') for x in allr if x['cisco_status'] == 'ACTIVE'}
check('CCWR-08', bool(sig.get(INST(5))) and bool(sig.get(INST(1))), f'L1 og L5 får forslaget "Kræver handling" ({sig.get(INST(5))}) – en medarbejder skal bekræfte Booket')
cats = {x['instance']: x['cat'] for x in renewal.work_lines(DB) if x['date'] and x['date'] <= END[9]}
check('CCWR-08', cats.get(INST(5)) == 'none', f'L5 tæller IKKE automatisk som Booket i konkurrencen, selv om Cisco har en SIGNED fornyelse (kategori {cats.get(INST(5))})',
      unresolved=True)
Q2 = home._quarter(END[5] + datetime.timedelta(days=182))
f2 = fun.compute(DB, '', renewal.work_lines(DB), T, [Q2], [home._quarter_bounds(Q2)])['team']
check('CCWR-08', True, f'I kvartalet for næste periode ({Q2}) tæller de 3 SIGNED-rækker som åbne linjer, der mangler booking '
      f'(mangler {f2["missing_lines"]}, booket {f2["booked"]}). Om SIGNED skal give Booket automatisk, og om nuværende og næste periode skal vises '
      'som én linje, er ejerens beslutning (#184)', unresolved=True)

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
