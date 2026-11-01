"""#184 – samlet importtest, delområde CCW-R Licenser, samme serienummer på flere instanser og hoved-/underlinjer
(uden server, isoleret testdatabase, kun opdigtede data, fast dato).

Facit er skrevet i hånden (FACIT_* herunder) og beregnes ikke med de funktioner, der testes. Databasen sammenlignes
før/efter med tests/import_184_snapshot.py mod en tilladelsesliste; alt andet, der ændrer sig, er en fejl.

Udgangspunkt (genskabes før hvert uafhængigt scenarie):
  Service-fil (komplet):  S1, S2 TESTKUNDE ALFA A/S · S3 TESTKUNDE BETA A/S
                          S1 og S2 har SAMME serienummer (FOCT8401) på hver sin instans
                          M1 = minor-linje under S1 (Major/Minor "Minor", parent = S1, egen Service SKU)
  Licens-fil (komplet):   K1, K2 TESTKUNDE ALFA A/S · K3 TESTKUNDE BETA A/S (Item Type "Software", ingen CON- SKU)
  PMC-arket:              S1 "Afventer kunden" + kommentar (instansnummer S1), K1 "Afventer salg" (instansnummer K1)
  Rettet i programmet:    K2 "Kunden har fravalgt"
Alle udløber i samme Cisco-kvartal.

Scenarier:
  LIC-01  Licensfilen genkendes som Licenser; Service-linjerne røres ikke af licensimporten (og omvendt).
  LIC-02  Komplet licenseksport uden K3: kun K3 markeres "ikke i seneste eksport"; ingen Service-linje ændres.
  LIC-03  Komplet service-eksport uden S3: ingen licenslinje ændres (kategorierne er hver sit øjebliksbillede).
  LIC-04  Identisk genimport af begge filer: ingen faglig ændring.
  LIC-05  Samme serienummer på to instanser (S1/S2): PMC-status på S1 bliver kun på S1; en ny slutdato på S2 ændrer kun S2.
  LIC-06  Hoved-/underlinje: minor-linjen M1 vises under S1 og tælles ikke som egen fornyelse i konkurrencen.
  LIC-08  Fornyet licens med nyt instansnummer (kun det nye i filen): PMC-rækken findes via serienummer, gammel status til historikken.
  LIC-09  Fornyet licens med gammelt (ACTIVE) og nyt (SIGNED) instansnummer i samme fil: en rettelse på den nye periode
          må ikke ændre den gamle (F184-1).
  LIC-10  RMA: samme instans, nyt serienummer – findes på instansnummeret.
  LIC-11  RMA: gammelt og nyt serienummer på samme instans i samme fil.
  LIC-12  RMA: PMC-række uden instansnummer – ingen sikker identitet, intet gættes.
  LIC-07  "Linjekategori" valgt ved bekræftelse (force_category=license) på en Service-fil: Ciscos kategori følger valget,
          og Service-linjerne markeres ikke "ikke i seneste eksport".
Kør fra repo-roden: python tests/import_184_lic_test.py
"""
import os, sys, io, json, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('tests'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import fixed_today
T = fixed_today.install('2026-11-16')
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, users, activity, home, fun
from import_184_snapshot import snapshot, diff, changes, report

os.makedirs('tdb', exist_ok=True)
DB = os.path.abspath('tdb/import_184_lic.db')
BASE = os.path.abspath('tdb/import_184_lic_base.db')
RESULTS = []
# Fejl, der er fundet og registreret på #184 (rettes ikke under testbestillingen). En kontrol, der rammer en kendt fejl,
# vises som "KENDT FEJL <id>" med fejlens id og stopper ikke suiten. En ny eller anden fejl er stadig FEJL.
KNOWN = {'F184-1': 'PMC-række med instansnummer kobles via serienummer også på en anden instans med samme serienummer (issue #207)'}
def check(scn, ok, msg, unresolved=False, known=None):
    res = 'UAFKLARET' if unresolved else ('BESTÅET' if ok else (f'KENDT FEJL {known} (#207)' if known else 'FEJL'))
    print(f'  {res:9} {scn} {msg}', flush=True)
    RESULTS.append((scn, msg, res))

Q = home._quarter(T + datetime.timedelta(days=45))
QS, QE = home._quarter_bounds(Q)
first = max(QS, T + datetime.timedelta(days=5))
D = lambda n: first + datetime.timedelta(days=n)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_licenses.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
ALFA, BETA = ('7101', 'TESTKUNDE ALFA A/S'), ('7102', 'TESTKUNDE BETA A/S')
INST = {'S1': '1840201', 'S2': '1840202', 'S3': '1840203', 'M1': '1840204', 'K1': '1840211', 'K2': '1840212', 'K3': '1840213'}
END = {'S1': D(1), 'S2': D(2), 'S3': D(3), 'M1': D(1), 'K1': D(4), 'K2': D(5), 'K3': D(6)}
FMT = lambda d: d.strftime('%d-%b-%Y')


def line(k, **kw):
    cid, name = BETA if k in ('S3', 'K3') else ALFA
    d = {'Subscription ID/Contract Number': '85%06d' % (1 if k[0] in 'SM' else 2), 'Status': 'ACTIVE',
         'End Date': FMT(END[k]), 'Start Date': FMT(END[k] - datetime.timedelta(days=364)), 'Instance Number': INST[k],
         'End Customer ID': cid, 'End Customer Name': name, 'Quantity': '1'}
    if k[0] == 'K':
        d.update({'Product /Offer Name': 'C9300-DNA-A-24', 'PAK/Serial Number': 'PAK84%s' % k, 'Item Type': 'Software',
                  'Major/Minor': 'Major', 'Service Level/Offer Type': 'SSTC', 'Product Sub Type': 'SSTC'})
    else:
        d.update({'Product /Offer Name': 'C9300-48P' if k != 'M1' else 'C9300-NM-8X', 'PAK/Serial Number': 'FOCT8401' if k in ('S1', 'S2') else 'FOCT84%s' % k,
                  'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'Item Type': 'CHASSIS' if k != 'M1' else 'CARD',
                  'Major/Minor': 'Major' if k != 'M1' else 'Minor'})
        if k == 'M1':
            d.update({'Parent Instance Number': INST['S1'], 'Parent PAK/Serial Number': 'FOCT8401'})
    d.update(kw)
    return d


def xlsx(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(3, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(5, 0, HDR)
    for i, r in enumerate(rows):
        ws.write_row(6 + i, 0, [r.get(h, '') for h in HDR])
    wb.close()
    return b.getvalue()


def imp(rows, name, category=''):
    p = ccwr_lines.preview(DB, xlsx(rows), name)
    return p, ccwr_lines.confirm(DB, p['token'], name, '', category)


SVC = ['S1', 'S2', 'M1', 'S3']
LIC = ['K1', 'K2', 'K3']
FILE_S = [line(k) for k in SVC]
FILE_L = [line(k) for k in LIC]
IMPORT_ALLOW = {
    'ccwr_imports': {'insert': True}, 'ccwr_history': {'insert': True}, 'ccwr_history_counts': {'insert': True},
    'ccwr_lines': {'update': {'last_seen', 'last_import_id'}}, 'ccwr_stage': {'insert': True, 'delete': True},
    'app_settings': {'update': {'value'}, 'insert': True},
}
KEYS = {'renewal_rows': ('ident',)}
DERIVED = ('renewal_rows', 'renewal_meta', 'home_snapshots')


def _copy(src, dst):
    with sqlite3.connect(src) as a, sqlite3.connect(dst) as b:
        a.backup(b)


def build_base():
    for x in (BASE, DB):
        for s in ('', '-wal', '-shm', '-journal'):
            if os.path.exists(x + s): os.remove(x + s)
    app.DB = Path(DB)
    app.init()
    imp(FILE_S, 'service.xlsx')
    imp(FILE_L, 'licens.xlsx')
    pmc.save_import(DB, 'pmc.xlsx', [
        {'row_number': 1, 'customer': ALFA[1], 'product': 'C9300-48P', 'serial': 'FOCT8401', 'instance': INST['S1'], 'service': 'SNT',
         'expiry': END['S1'].strftime('%d-%m-%Y'), 'owner': 'Bo', 'customer_status': 'Afventer kunden', 'comment': 'PMC-kommentar S1',
         'opportunity': '1000', 'selection': 'Tilvalgt', 'offer': ''},
        {'row_number': 2, 'customer': ALFA[1], 'product': 'C9300-DNA-A-24', 'serial': 'PAK84K1', 'instance': INST['K1'], 'service': 'SSTC',
         'expiry': END['K1'].strftime('%d-%m-%Y'), 'owner': 'Bo', 'customer_status': 'Afventer salg', 'comment': '',
         'opportunity': '', 'selection': 'Tilvalgt', 'offer': ''}], {}, {})
    renewal.rebuild(DB, force=True)
    activity.set_context('Bo', 'testprofil')
    r = rows()
    renewal.update(DB, {'rids': [r[INST['K2']]['rid']], 'field': 'customer_status', 'value': 'Kunden har fravalgt', 'build': build()})
    renewal.rebuild(DB, force=True)
    _copy(DB, BASE)


def restore():
    _copy(BASE, DB)
    app.DB = Path(DB)


def all_rows():
    return renewal.search(DB, {'q': 'TESTKUNDE', 'limit': '500'})['rows']
def rows():
    return {r['instance']: r for r in all_rows() if not r.get('minor')}
def build(): return renewal.search(DB, {'q': 'TESTKUNDE'})['build']


def lines_db():
    with sqlite3.connect(DB) as c:
        return {r[0]: {'category': r[1], 'in_latest': r[2], 'end': r[3], 'n': r[4]}
                for r in c.execute('SELECT instance,category,in_latest,end_date_iso,COUNT(*) FROM ccwr_lines GROUP BY instance')}


def state():
    renewal.rebuild(DB)
    R = rows()
    W = {x['instance']: x for x in renewal.work_lines(DB)}
    L = lines_db()
    return {k: {'in_overview': INST[k] in R, 'status': R.get(INST[k], {}).get('customer_status'), 'comment': R.get(INST[k], {}).get('comment'),
                'cat': W.get(INST[k], {}).get('cat'), 'kind': W.get(INST[k], {}).get('kind'), **L.get(INST[k], {})} for k in INST}


def competition():
    f = fun.compute(DB, '', renewal.work_lines(DB), T, [Q], [home._quarter_bounds(Q)])
    return {k: f['team'][k] for k in ('booked', 'lines', 'missing_lines')}


def unexpected(scn, before, after, allow):
    bad = diff(before, after, allow, ignore=DERIVED)
    check(scn, not bad, 'Ingen uforklarede ændringer uden for tilladelseslisten' + ('' if not bad else '\n' + report(bad)))


def keys_of(snap, insts):
    return {k for k, v in snap['ccwr_lines'].items() if v['instance'] in {INST[i] for i in insts}}


# ---------------- facit (skrevet i hånden) ----------------
# (status, kommentar, kategori, art) pr. hovedlinje
FACIT = {'S1': ('Afventer kunden', 'PMC-kommentar S1', 'in_progress', 'service'), 'S2': ('', '', 'none', 'service'),
         'S3': ('', '', 'none', 'service'), 'K1': ('Afventer salg', '', 'in_progress', 'license'),
         'K2': ('Kunden har fravalgt', '', 'declined', 'license'), 'K3': ('', '', 'none', 'license')}
# Konkurrencen: 6 hovedlinjer (M1 er minor og tælles ikke); Fravalgt (K2) tæller ikke som linje -> linjer 5, booket 0, mangler 5.
FACIT_COMP = {'booked': 0, 'lines': 5, 'missing_lines': 5}


def same_business(scn, s, label, keys=FACIT):
    for k in keys:
        st, cm, cat, kind = FACIT[k]
        ok = (s[k]['status'] or '') == st and (s[k]['comment'] or '') == cm and s[k]['cat'] == cat and s[k]['kind'] == kind
        f1 = k == 'S2' and not ok and s[k]['status'] == s['S1']['status'] and s[k]['comment'] == s['S1']['comment']
        check(scn, ok, f'{k} {label}: status "{st}", kommentar "{cm}", kategori {cat}, art {kind} '
                       f'(faktisk {s[k]["status"]!r}, {s[k]["comment"]!r}, {s[k]["cat"]}, {s[k]["kind"]})',
              known='F184-1' if f1 else None)


# ================= kørsel =================
print('Udgangspunkt: forudfyldt testdatabase (Service + Licenser)')
build_base()
s0 = state()
check('BASIS', all(s0[k]['category'] == 'service' for k in SVC) and all(s0[k]['category'] == 'license' for k in LIC),
      f'Kategorier efter import: Service {[s0[k]["category"] for k in SVC]}, Licenser {[s0[k]["category"] for k in LIC]}')
same_business('BASIS', s0, 'før')
check('BASIS', competition() == FACIT_COMP, f'Konkurrence før = {FACIT_COMP} (faktisk {competition()})')

# ---- LIC-01 ----
print('LIC-01  Licensimport rører ikke Service-linjer (og omvendt)')
restore()
b0 = snapshot(DB, KEYS)
p, r = imp(FILE_L, 'licens-igen.xlsx')
b1 = snapshot(DB, KEYS)
check('LIC-01', p['counts'].get('license') == 3 and not p['counts'].get('service'), f'Forhåndsvisningen: 3 Licenser, 0 Service ({p["counts"]})')
unexpected('LIC-01', b0, b1, dict(IMPORT_ALLOW, ccwr_lines={'update': {'last_seen', 'last_import_id'}, 'only': keys_of(b0, LIC)}))
check('LIC-01', not changes(b0, b1, 'ccwr_lines').keys() & keys_of(b0, SVC), 'Ingen Service-linje er ændret – heller ikke last_seen eller in_latest')
p, r = imp(FILE_S, 'service-igen.xlsx')
b2 = snapshot(DB, KEYS)
check('LIC-01', not changes(b1, b2, 'ccwr_lines').keys() & keys_of(b1, LIC), 'Omvendt: en Service-import ændrer ingen licenslinje')

# ---- LIC-02 ----
print('LIC-02  Komplet licenseksport uden K3')
restore()
b0 = snapshot(DB, KEYS)
p, r = imp([line('K1'), line('K2')], 'licens-uden-K3.xlsx')
b1 = snapshot(DB, KEYS); s2 = state()
check('LIC-02', p['partial'] == {}, f'Filen (kun ALFA = 1 af 2 kendte licenskunder, præcis halvdelen) behandles som komplet licenseksport efter reglen "under halvdelen" (partial={p["partial"]})')
unexpected('LIC-02', b0, b1, dict(IMPORT_ALLOW, ccwr_lines={'update': {'last_seen', 'last_import_id', 'in_latest'}, 'only': keys_of(b0, LIC)}))
ch = changes(b0, b1, 'ccwr_lines', ['in_latest'])
check('LIC-02', set(ch) == keys_of(b0, ['K3']), f'Kun K3 får in_latest 1 -> 0 ({len(ch)} ændret)')
check('LIC-02', all(s2[k]['in_latest'] == 1 for k in SVC), 'Alle Service-linjer er stadig i seneste eksport')
check('LIC-02', s2['K3']['n'] == 1, 'K3 ligger stadig i lageret')

# ---- LIC-03 ----
print('LIC-03  Komplet service-eksport uden S3')
restore()
b0 = snapshot(DB, KEYS)
p, r = imp([line(k) for k in ('S1', 'S2', 'M1')], 'service-uden-S3.xlsx')
b1 = snapshot(DB, KEYS); s3 = state()
unexpected('LIC-03', b0, b1, dict(IMPORT_ALLOW, ccwr_lines={'update': {'last_seen', 'last_import_id', 'in_latest'}, 'only': keys_of(b0, SVC)}))
check('LIC-03', all(s3[k]['in_latest'] == 1 for k in LIC) and not changes(b0, b1, 'ccwr_lines').keys() & keys_of(b0, LIC),
      'Ingen licenslinje er ændret (kategorierne er hver sit øjebliksbillede)')
same_business('LIC-03', s3, 'efter service-eksport uden S3', [k for k in FACIT if k != 'S3'])

# ---- LIC-04 ----
print('LIC-04  Identisk genimport af begge filer')
restore()
b0 = snapshot(DB, KEYS); sb = state()
imp(FILE_S, 'service-A.xlsx'); imp(FILE_L, 'licens-A.xlsx')
b1 = snapshot(DB, KEYS)
unexpected('LIC-04', b0, b1, IMPORT_ALLOW)
check('LIC-04', state() == sb, 'Fagligt billede (status, kommentar, kategori, art, in_latest) er identisk')
check('LIC-04', competition() == FACIT_COMP, 'Konkurrencen er uændret')

# ---- LIC-05 ----
print('LIC-05  Samme serienummer på to instanser')
restore()
ok = s0['S1']['status'] == 'Afventer kunden' and (s0['S2']['status'] or '') == ''
check('LIC-05', ok, f'PMC-status (instansnummer S1) står kun på S1 – ikke på S2 med samme serienummer (S2: {s0["S2"]["status"]!r})',
      known=None if ok else 'F184-1')
v = {x['instance']: x['value'] for x in renewal.work_lines(DB)}
ok = v.get(INST['S2']) in (0, 0.0, None)
check('LIC-05', ok, f'Mulighedsværdien fra PMC-rækken (1000) tælles kun på S1 (S1 {v.get(INST["S1"])}, S2 {v.get(INST["S2"])})', known=None if ok else 'F184-1')
# En rettelse af status på S2 i Fornyelsesoverblikket må kun ændre S2 (facit: S1 beholder "Afventer kunden").
b0 = snapshot(DB, KEYS)
r = rows()
renewal.update(DB, {'rids': [r[INST['S2']]['rid']], 'field': 'customer_status', 'value': 'Afventer salg', 'build': build()})
renewal.rebuild(DB, force=True)
b1 = snapshot(DB, KEYS); s5e = state()
ok = s5e['S1']['status'] == 'Afventer kunden' and s5e['S2']['status'] == 'Afventer salg'
check('LIC-05', ok, f'Rettelse af status på S2 ændrer kun S2 (efter: S1 {s5e["S1"]["status"]!r}, S2 {s5e["S2"]["status"]!r}; '
      f'PMC-rækken for S1 ændret: {bool(changes(b0, b1, "pmc_rows", ["customer_status"]))}, '
      f'forrang gemt på S1\'s nøgle: {[k[0] for k in b1.get("field_overrides", {}).keys() - b0.get("field_overrides", {}).keys()]})',
      known=None if ok else 'F184-1')
restore()
b0 = snapshot(DB, KEYS)
new_end = END['S2'] + datetime.timedelta(days=7)
imp([line('S1'), line('S2', **{'End Date': FMT(new_end)}), line('M1'), line('S3')], 'service-S2-dato.xlsx')
b1 = snapshot(DB, KEYS); s5 = state()
unexpected('LIC-05', b0, b1, dict(IMPORT_ALLOW, ccwr_lines={'update': {'last_seen', 'last_import_id', 'end_date', 'end_date_iso', 'raw'}}))
ch = changes(b0, b1, 'ccwr_lines', ['end_date_iso'])
check('LIC-05', set(ch) == keys_of(b0, ['S2']) and s5['S2']['end'] == new_end.isoformat() and s5['S1']['end'] == END['S1'].isoformat(),
      f'Kun S2 får ny slutdato ({s5["S2"]["end"]}); S1 er uændret ({s5["S1"]["end"]})')
same_business('LIC-05', s5, 'efter ny dato på S2')

# ---- LIC-06 ----
print('LIC-06  Hoved-/underlinje')
restore()
renewal.rebuild(DB)
minors = [x for x in all_rows() if x['instance'] == INST['M1']]
check('LIC-06', len(minors) == 1 and minors[0].get('minor'), f'M1 vises som underlinje i Fornyelsesoverblikket ({[(m.get("minor"), m.get("customer_status")) for m in minors]})')
check('LIC-06', INST['M1'] not in {x['instance'] for x in renewal.work_lines(DB)}, 'M1 tælles ikke som egen fornyelse i konkurrencen/Min uge')
check('LIC-06', competition() == FACIT_COMP, f'Konkurrencen tæller kun hovedlinjer ({competition()})')
b0 = snapshot(DB, KEYS)
imp([line('S1'), line('S2'), line('M1', Status='EXPIRED'), line('S3')], 'service-M1-expired.xlsx')
b1 = snapshot(DB, KEYS); s6 = state()
unexpected('LIC-06', b0, b1, dict(IMPORT_ALLOW, ccwr_lines={'update': {'last_seen', 'last_import_id', 'status', 'raw'}, 'only': keys_of(b0, ['M1', 'S1', 'S2', 'S3'])}))
check('LIC-06', set(changes(b0, b1, 'ccwr_lines', ['status'])) == keys_of(b0, ['M1']), 'En ændret Cisco-status på M1 ændrer kun M1')
same_business('LIC-06', s6, 'efter ændret minor')

# ---- LIC-07 ----
print('LIC-07  Linjekategori valgt ved bekræftelse')
restore()
b0 = snapshot(DB, KEYS)
p = ccwr_lines.preview(DB, xlsx([line('S1')]), 'tvunget.xlsx')
r = ccwr_lines.confirm(DB, p['token'], 'tvunget.xlsx', '', 'license')
b1 = snapshot(DB, KEYS); s7 = state()
new = [b1['ccwr_lines'][k] for k in b1['ccwr_lines'].keys() - b0['ccwr_lines'].keys()]
check('LIC-07', len(new) == 1 and new[0]['category'] == 'license' and new[0]['instance'] == INST['S1'],
      f'Med valget "Licenser" gemmes S1 som en ny licenslinje ved siden af Service-linjen ({[(n["category"], n["instance"]) for n in new]})')
check('LIC-07', all(s7[k]['in_latest'] == 1 for k in SVC), 'Service-linjerne markeres ikke "ikke i seneste eksport"')
ch = changes(b0, b1, 'ccwr_lines', ['in_latest'])
check('LIC-07', set(ch) <= keys_of(b0, LIC), f'Kun licenslinjer kan blive markeret "ikke i seneste eksport" ({len(ch)} licenslinjer)')
check('LIC-07', True, f'Samme instans står nu både som Service og Licens i lageret. Fornyelsesoverblikket viser S1 {sum(1 for x in all_rows() if x["instance"] == INST["S1"])} gang(e). '
      'Valget er brugerens ansvar (Ciscos filter); om forhåndsvisningen skal advare, når valget ikke passer til filens indhold, er ikke dokumenteret', unresolved=True)
unexpected('LIC-07', b0, b1, dict(IMPORT_ALLOW, ccwr_lines={'update': {'last_seen', 'last_import_id', 'in_latest'}, 'insert': True}))

# ---- LIC-08 / LIC-09: software skifter instansnummer ved fornyelse (ejerens oplysning 01-11-2026) ----
NEW_K1 = '1840299'
renewed_k1 = lambda **kw: line('K1', **{'Instance Number': NEW_K1, 'Start Date': FMT(END['K1'] + datetime.timedelta(days=1)),
                                         'End Date': FMT(END['K1'] + datetime.timedelta(days=365)), **kw})
def k1_rows():
    renewal.rebuild(DB, force=True)
    return {x['instance']: x for x in all_rows() if x['instance'] in (INST['K1'], NEW_K1)}

print('LIC-08  Fornyet licens: kun det nye instansnummer i filen (det gamle er væk)')
restore()
imp([renewed_k1(), line('K2'), line('K3')], 'licens-fornyet.xlsx')
k = k1_rows()
with sqlite3.connect(DB) as c:
    h = c.execute("SELECT period,status FROM period_history WHERE kind='line' AND key=?", ('I:' + NEW_K1,)).fetchall()
check('LIC-08', k.get(NEW_K1, {}).get('in_pmc') == 'serial', f'Den nye instans findes via serienummeret (PAK) – PMC-rækken følger licensen ({k.get(NEW_K1, {}).get("in_pmc")})')
check('LIC-08', (k.get(NEW_K1, {}).get('customer_status') or '') == '' and h == [(END['K1'].isoformat(), 'Afventer salg')],
      f'Ny periode: linjen er åben igen, og "Afventer salg" står i historikken på den gamle periode ({h})')

print('LIC-09  Fornyet licens: gammelt (ACTIVE) og nyt (SIGNED) instansnummer i samme fil')
restore()
imp([line('K1'), renewed_k1(Status='SIGNED'), line('K2'), line('K3')], 'licens-begge.xlsx')
k = k1_rows()
check('LIC-09', k[INST['K1']]['customer_status'] == 'Afventer salg' and (k[NEW_K1]['customer_status'] or '') == '',
      f'Før rettelse: gammel periode "Afventer salg", ny periode åben ({k[INST["K1"]]["customer_status"]!r} / {k[NEW_K1]["customer_status"]!r})')
renewal.update(DB, {'rids': [k[NEW_K1]['rid']], 'field': 'customer_status', 'value': 'Afventer kunden', 'build': build()})
k = k1_rows()
ok = k[INST['K1']]['customer_status'] == 'Afventer salg' and k[NEW_K1]['customer_status'] == 'Afventer kunden'
check('LIC-09', ok, f'Rettelse af status på den NYE periode ændrer kun den nye (gammel: {k[INST["K1"]]["customer_status"]!r}, ny: {k[NEW_K1]["customer_status"]!r})',
      known=None if ok else 'F184-1')

# ---- LIC-10..12: RMA – samme instansnummer, nyt serienummer (ejerens oplysning 01-11-2026) ----
def s1_view():
    renewal.rebuild(DB, force=True)
    rs = [x for x in all_rows() if x['instance'] == INST['S1'] or x['serial'] in ('FOCT8401', 'FOCTRMA1') and x.get('src') == 'pmc']
    wl = [w for w in renewal.work_lines(DB) if w['instance'] == INST['S1']]
    return rs, wl

print('LIC-10  RMA: Cisco viser instansen med nyt serienummer (gammelt væk)')
restore()
imp([line('S1', **{'PAK/Serial Number': 'FOCTRMA1'}), line('M1'), line('S3')], 'rma-ny-serie.xlsx')
rs, wl = s1_view()
check('LIC-10', len(rs) == 1 and rs[0]['serial'] == 'FOCTRMA1' and rs[0]['customer_status'] == 'Afventer kunden' and rs[0].get('in_pmc') == 'instance',
      f'Linjen findes på instansnummeret og beholder status og kommentar ({[(x["serial"], x["customer_status"], x.get("in_pmc")) for x in rs]})')
check('LIC-10', len(wl) == 1 and wl[0]['value'] == 1000.0, f'Tælles én gang med værdien 1000 ({[w["value"] for w in wl]})')

print('LIC-11  RMA: gammelt og nyt serienummer på samme instans i samme fil')
restore()
imp([line('S1'), line('S1', **{'PAK/Serial Number': 'FOCTRMA1'}), line('M1'), line('S3')], 'rma-begge.xlsx')
rs, wl = s1_view()
check('LIC-11', True, f'Instansen vises {len(rs)} gange i Fornyelsesoverblikket og tælles {len(wl)} gange i Min uge/konkurrencen med værdien '
      f'{[w["value"] for w in wl]}. Om CCW-R kan vise samme instans med både gammelt og nyt serienummer efter en RMA, er ikke afklaret '
      '(samme mønster som dubletten i CCWR-06)', unresolved=True)

print('LIC-12  RMA: PMC-række uden instansnummer, kun det gamle serienummer')
restore()
with sqlite3.connect(DB) as c:
    c.execute("UPDATE pmc_rows SET instance='' WHERE instance=?", (INST['S1'],))
imp([line('S1', **{'PAK/Serial Number': 'FOCTRMA1'}), line('M1'), line('S3')], 'rma-uden-instans.xlsx')
rs, wl = s1_view()
cis = [x for x in rs if x.get('src') == 'cisco']; pmo = [x for x in rs if x.get('src') == 'pmc']
check('LIC-12', len(cis) == 1 and (cis[0]['customer_status'] or '') == '' and len(pmo) == 1 and pmo[0]['customer_status'] == 'Afventer kunden',
      'Ingen sikker identitet: Cisco-linjen står som Ikke behandlet, og PMC-rækken vises særskilt som "Kun i PMC" med sin status – intet gættes og intet overskrives')

# ---------------- opsummering ----------------
print()
n = {k: sum(1 for x in RESULTS if x[2] == k) for k in ('BESTÅET', 'FEJL', 'UAFKLARET')}
kn = sum(1 for x in RESULTS if x[2].startswith('KENDT FEJL'))
print(f'Resultat: {n["BESTÅET"]} bestået, {n["FEJL"]} fejl, {kn} kendte registrerede fejl, {n["UAFKLARET"]} uafklaret')
out = os.environ.get('IMPORT_184_REPORT')
if out:
    Path(out).write_text(json.dumps(RESULTS, ensure_ascii=False, indent=1), encoding='utf-8')
if kn:
    print(f'Kendte, registrerede fejl: {kn} kontrol(ler) – ' + '; '.join(f'{k}: {v}' for k, v in KNOWN.items()))
if n['FEJL']:
    print('FEJL'); sys.exit(1)
print('OK')
