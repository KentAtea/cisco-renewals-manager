"""#257 del 2: Ciscos egen kobling til en ny instans ("Renewed From Instance" / "Renewed To Instance").

Ejerens beslutning 3 (#253 issuecomment-6672009867), svaret på AFL-I253-6 afsnit 7 (#257 issuecomment-6745480035), designspec
del 2 (issuecomment-6745997077) og godkendelsen inkl. afsnit 8 (issuecomment-6746685022). Testkravene i #257:
  A  Koblet via "Renewed From" (kun på den nye) og via "Renewed To" (kun på den gamle): én linje (den gamle), Booket (Cisco), det
     nye instansnummer følger med til visningen, status/kommentar uændrede, intet skrevet, ingen bookinglås, intet "Kræver
     handling"; den nye række tæller ikke; ændret SKU, serie og antal forhindrer ikke koblingen.
  B  Søgning på det nye instansnummer (ét nummer, del af tekst, flere numre) finder den gamle linje; "fundet" i flere numre.
  C  Ingen automatisk kobling: 2 dage imellem, anden kontrakt, anden kunde (ID og navn), takeover-række, to nye peger på samme
     gamle, gammel instans med flere rækker, flere numre i feltet, felterne modsiger hinanden, ny række ikke SIGNED, minor og
     annulleret.
  D  "Kræver handling": automatisk koblet -> intet forslag; ikke koblet (anden afstand) -> "Fornyet til ny instans …" som i dag.
  E  Fravalgt vinder (Servicetilstand (E) og en Fravalgt-status): Fravalgt + konflikt, intet forslag.
  F  Gentagen import af identisk fil: intet i periodehistorikken, samme linjer.
  G  Periodeskift (den gamle række EXPIRED / helt væk): den gamle periode gemmes under den gamle instans som Booket (Cisco) med
     kommentaren og meta renewed_to; den nye linje starter tom, viser den gamle periode med det gamle instansnummer (↺ Tidligere);
     "Status i kvartalet" tæller den gamle periode én gang med ny instans og ny dækning; gentagne ombygninger/importer skriver
     intet nyt; uden dokumenteret kobling skiftes intet.
  H  PMC-rækken for den gamle instans følger den nye linje via Ciscos kobling (også med ændret serienummer): I PMC "via <gammel>",
     dens status/kommentar hører til den gamle periode (historikken), ikke den nye.
  I  En egen Fravalgt-status på den gamle linje gemmes ved skiftet som den gamle periodes status (kilde program) – én gang.
  J  Linjeoplysninger (cisco_link_info) før og efter skiftet; Datakontrol 1 uændret.
Uden server. Kun opdigtede data (TESTKUNDE …, Anna/Bo/Carl). Fast dato. Kør fra repo-roden:
python tests/fornyelse_instans_257_test.py"""
import os, sys, io, sqlite3, datetime, json
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import fixed_today
T = fixed_today.install('2026-11-16')
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, activity, period_status

os.makedirs('tdb', exist_ok=True)
DB = os.path.abspath('tdb/fornyelse_instans_257.db')
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_licenses.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
assert 'Renewed From Instance' in HDR and 'Renewed To Instance' in HDR and 'Potential Takeover' in HDR
D = lambda n: T + datetime.timedelta(days=n)
FMT = lambda x: x.strftime('%d-%b-%Y')
CUST = 'TESTKUNDE ALFA A/S'
I = lambda n: str(990000 + n)
END1 = D(20)
NEW_END = END1 + datetime.timedelta(days=365)


def lic(n, contract='209000111', end=END1, start=None, status='ACTIVE', **kw):
    r = {'Product /Offer Name': 'C9300-DNA-A-24-3Y', 'Subscription ID/Contract Number': contract, 'Status': status, 'End Date': FMT(end),
         'Start Date': FMT(start or end - datetime.timedelta(days=364)), 'Instance Number': I(n), 'PAK/Serial Number': 'PAK' + I(n),
         'End Customer ID': '7257', 'End Customer Name': CUST, 'Quantity': '1', 'Service SKU': 'C9300-DNA-A-24-3Y',
         'Service Level/Offer Type': 'SSTC', 'Item Type': 'Software', 'Major/Minor': 'Major'}
    r.update(kw)
    return r


def new(n, old, gap=1, end=NEW_END, status='SIGNED', frm=True, **kw):
    """Den nye instans' række: starter gap dage efter END1, "Renewed From Instance" = den gamle (frm=False: tomt)."""
    extra = {'Renewed From Instance': I(old)} if frm else {}
    extra.update(kw)
    return lic(n, end=end, start=END1 + datetime.timedelta(days=gap), status=status, **extra)


def file_bytes(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(3, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(5, 0, HDR)
    for i, r in enumerate(rows):
        ws.write_row(6 + i, 0, [r.get(h, '') for h in HDR])
    wb.close()
    return b.getvalue()


def imp(rows, name='license.xlsx'):
    p = ccwr_lines.preview(DB, file_bytes(rows), name)
    ccwr_lines.confirm(DB, p['token'], name, '', 'license')


def fresh(rows, pmc_rows=None):
    for s in ('', '-wal', '-shm', '-journal'):
        if os.path.exists(DB + s): os.remove(DB + s)
    app.DB = Path(DB)
    app.init()
    activity.set_context('Bo', 'testprofil')
    if pmc_rows:
        pmc.save_import(DB, 'pmc.xlsx', pmc_rows, {}, {})
    imp(rows)


def prow(n, num, end, status='', comment='', selection='Tilvalgt', serial=None):
    return {'row_number': n, 'customer': CUST, 'product': 'C9300-DNA-A-24-3Y', 'serial': serial or 'PAK' + I(num), 'instance': I(num),
            'service': '', 'expiry': end.strftime('%d-%m-%Y'), 'd_item_end': end.strftime('%d-%m-%Y'), 'owner': 'Bo',
            'customer_status': status, 'comment': comment, 'opportunity': '100', 'selection': selection, 'offer': ''}


def search(q):
    renewal.rebuild(DB, force=True)
    return renewal.search(DB, {'q': q, 'limit': '500'})


def lines(*ns):
    rows = [r for r in search(CUST)['rows'] if not r.get('minor')]
    return [r for r in rows if not ns or r['instance'] in {I(n) for n in ns}]


def q(sql, *a):
    with sqlite3.connect(DB) as c:
        return c.execute(sql, a).fetchall()
def hist(n=None):
    return q("SELECT key,period,status,comment,source FROM period_history WHERE kind='line'" + (' AND key=?' if n else '') + ' ORDER BY key,period',
             *(['I:' + I(n)] if n else []))
def build(): return renewal.current_build(DB)
def setv(r, field, value):
    renewal.update(DB, {'rids': [r['rid']], 'field': field, 'value': value, 'build': build()})
def window(lo, hi):
    return period_status.line_items(DB, period_status.ranges({'efrom': lo.isoformat(), 'eto': hi.isoformat()}))


print('A  Koblet via "Renewed From Instance" (kun på den nye række):')
fresh([lic(1), new(2, 1)])
L = lines()
setv(L[0], 'customer_status', 'Afventer kunden'); setv(L[0], 'comment', 'Egen kommentar')
L = lines()
check(len(L) == 1 and L[0]['instance'] == I(1), f'Én linje – den gamle instans; den nye række er ikke en linje ({[r["instance"] for r in L]})')
sg = L[0].get('cisco_signed') or {}
check(sg == {'start': (END1 + datetime.timedelta(days=1)).isoformat(), 'end': NEW_END.isoformat(), 'contract': '', 'instance': I(2)},
      f'Ciscos nye periode og det nye instansnummer følger med til visningen ({sg})')
check(L[0]['cisco_booked'] and L[0]['status_cat_key'] == 'booked' and L[0]['derived_status'] == 'Booket (Cisco)',
      f'Booket (Cisco) ({L[0]["status_cat_key"]}, {L[0]["derived_status"]!r})')
check(L[0]['customer_status'] == 'Afventer kunden' and L[0]['comment'] == 'Egen kommentar', 'Status på kunden og kommentar er uændrede')
check(hist() == [] and not L[0].get('lock') and not L[0].get('signal'), 'Intet i periodehistorikken, ingen bookinglås, intet forslag')
it = [x for x in window(END1 - datetime.timedelta(days=5), NEW_END + datetime.timedelta(days=5)) if x['key'] in ('I:' + I(1), 'I:' + I(2))]
check(len(it) == 1 and it[0]['key'] == 'I:' + I(1) and it[0]['cat'] == 'booked',
      f'"Status i kvartalet": den gamle linje tæller som Booket – den nye periode tæller ikke for sig selv ({[(x["key"], x["cat"]) for x in it]})')

print('A2 Koblet via "Renewed To Instance" (kun på den gamle række) – ændret SKU, serie og antal:')
fresh([lic(3, **{'Renewed To Instance': I(4)}),
       new(4, 3, frm=False, **{'Service SKU': 'C9300-DNA-E-24-3Y', 'Product /Offer Name': 'C9300-DNA-E-24-3Y', 'PAK/Serial Number': 'PAKNY4', 'Quantity': '2'})])
L = lines()
check(len(L) == 1 and L[0]['instance'] == I(3) and L[0]['cisco_booked'] and (L[0].get('cisco_signed') or {}).get('instance') == I(4),
      f'Én linje, Booket (Cisco) · ny instans {I(4)} ({[(r["instance"], r.get("cisco_signed")) for r in L]})')

print('B  Søgning på det nye instansnummer:')
fresh([lic(1), new(2, 1)])
r1 = search(I(2))
check([r['instance'] for r in r1['rows']] == [I(1)], f'Ét nummer: {I(2)} finder den gamle linje {I(1)} ({[r["instance"] for r in r1["rows"]]})')
r2 = search('99000')
check(I(1) in [r['instance'] for r in r2['rows']], 'Del af nummeret (fritekst) finder den gamle linje')
r3 = search(I(2) + '\n' + I(1) + '\n123456789')
check([r['instance'] for r in r3['rows']] == [I(1)] and r3['multi']['found'] == 2 and I(2) not in r3['multi']['not_found'],
      f'Flere numre: {I(2)} tæller som fundet ({r3["multi"]["found"]}, ikke fundet {r3["multi"]["not_found"]})')

print('C  Ingen automatisk kobling:')
CASES = [
    ('2 dage imellem', [lic(10), new(11, 10, gap=2)]),
    ('anden kontrakt', [lic(12), new(13, 12, **{'Subscription ID/Contract Number': '209000999'})]),
    ('anden kunde (ID)', [lic(14), new(15, 14, **{'End Customer ID': '7999'})]),
    ('anden kunde (navn)', [lic(16), new(17, 16, **{'End Customer Name': 'TESTKUNDE BETA A/S'})]),
    ('takeover-række (maskeret kunde-ID)', [lic(18), new(19, 18, **{'Potential Takeover': 'Yes'})]),
    ('to nye peger på samme gamle', [lic(20), new(21, 20), new(22, 20)]),
    ('gammel instans med to rækker', [lic(23), lic(23, contract='209000112'), new(24, 23)]),
    ('flere numre i feltet', [lic(25), new(26, 25, **{'Renewed From Instance': I(25) + ' / ' + I(99)})]),
    ('felterne modsiger hinanden', [lic(27, **{'Renewed To Instance': I(98)}), new(28, 27)]),
    ('ny række ikke SIGNED', [lic(29), new(30, 29, status='ACTIVE')]),
    ('annulleret gammel række', [lic(31, status='CANCELLED'), new(32, 31)]),
    ('minor-rækker', [lic(33, **{'Major/Minor': 'Minor'}), new(34, 33, **{'Major/Minor': 'Minor'})]),
]
fresh([r for _, rows in CASES for r in rows])
lines()
with sqlite3.connect(DB) as c:
    nx = {i: (s or '') for i, s in c.execute("SELECT instance,cisco_next FROM renewal_rows WHERE src='cisco'")}
    ninst = {i: n for i, n in c.execute("SELECT instance,COUNT(*) FROM renewal_rows WHERE src='cisco' GROUP BY instance")}
for label, rows in CASES:
    insts = sorted({r['Instance Number'] for r in rows})
    linked = [i for i in insts if '|' in nx.get(i, '')]
    shown = all(i in ninst for i in insts if not label.startswith(('annulleret', 'minor')))
    check(not linked and shown, f'{label}: intet Booket (Cisco), alle instanser står som i dag ({linked}, {[(i, ninst.get(i)) for i in insts]})')

print('D  "Kræver handling" (Ciscos signal "Fornyet til ny instans"):')
fresh([lic(40), lic(42)])
imp([lic(40, **{'Renewed To Instance': I(41)}), new(41, 40),            # koblet
     lic(42, **{'Renewed To Instance': I(43)}), new(43, 42, gap=5)], 'signal.xlsx')   # anden afstand – ikke koblet
L = {r['instance']: r for r in lines()}
check(L[I(40)]['cisco_booked'] and not L[I(40)].get('signal'), f'Automatisk koblet: intet forslag "Kræver handling" ({L[I(40)].get("signal")!r})')
check(not L[I(42)].get('cisco_signed') and 'Fornyet til ny instans ' + I(43) in (L[I(42)].get('signal') or '') and I(43) in L,
      f'Ikke koblet: forslaget som i dag, og den nye instans er sin egen linje ({L[I(42)].get("signal")!r})')

print('E  Fravalgt vinder:')
fresh([lic(50), new(51, 50), lic(52), new(53, 52)], [prow(1, 50, END1, selection='Fravalgt')])
L = {r['instance']: r for r in lines()}
setv(L[I(52)], 'customer_status', 'Kunden har fravalgt')
L = {r['instance']: r for r in lines()}
for i, label in ((I(50), 'Servicetilstand (E) = Fravalgt'), (I(52), 'status Kunden har fravalgt')):
    r = L[i]
    check(r['status_cat_key'] == 'declined' and not r['cisco_booked'] and r['cisco_conflict'] and (r.get('cisco_signed') or {}).get('instance')
          and not r.get('signal'), f'{label}: Fravalgt + konflikt, intet forslag ({r["status_cat_key"]}, {r.get("cisco_signed")})')
check(I(51) not in L and I(53) not in L, 'De nye rækker er ikke linjer')

print('F  Gentagen import af identisk fil:')
F = [lic(60), new(61, 60)]
fresh(F)
L = lines(); setv(L[0], 'comment', 'Uændret')
for i in range(2):
    imp(F, f'igen{i}.xlsx')
    L = lines()
check(len(L) == 1 and L[0]['cisco_booked'] and L[0]['comment'] == 'Uændret' and hist() == [],
      f'Samme linje og kommentar, intet i historikken ({[(r["instance"], r["comment"]) for r in L]}, {hist()})')

print('G  Periodeskift – den gamle række EXPIRED:')
fresh([lic(70), new(71, 70)])
L = lines(); setv(L[0], 'comment', 'Gammel periode')
check(L[0]['cisco_booked'], 'Før skiftet: Booket (Cisco)')
SHIFT = [lic(70, status='EXPIRED'), new(71, 70, status='ACTIVE')]
imp(SHIFT, 'skift.xlsx')
for i in range(3):
    L = lines()
    check(len(L) == 1 and L[0]['instance'] == I(71) and L[0]['status_cat_key'] == 'none' and L[0]['customer_status'] == '' and L[0]['comment'] == '',
          f'Ombygning {i + 1}: én linje – den nye instans med tomme felter ({[(r["instance"], r["status_cat_key"], r["comment"]) for r in L]})')
h = hist()
check(h == [('I:' + I(70), END1.isoformat(), 'Booket', 'Gammel periode', 'cisco')],
      f'Den gamle periode er gemt under den gamle instans som Booket (Cisco) med kommentaren – én gang ({h})')
meta = json.loads(q("SELECT meta FROM period_history WHERE key=?", 'I:' + I(70))[0][0])
check(meta.get('renewed_to') == I(71) and meta.get('instance') == I(70), f'Meta dokumenterer koblingen ({meta.get("renewed_to")}, {meta.get("instance")})')
check(L[0].get('cisco_from') == I(70) and (L[0].get('prev') or [{}])[0].get('instance') == I(70)
      and L[0]['prev'][0]['source'] == 'cisco' and L[0]['prev'][0]['period'] == END1.isoformat(),
      f'↺ Tidligere på den nye linje: den gamle periode med det gamle instansnummer ({L[0].get("prev")})')
it = [x for x in window(END1 - datetime.timedelta(days=5), END1 + datetime.timedelta(days=5)) if x['key'] in ('I:' + I(70), 'I:' + I(71))]
check(len(it) == 1 and it[0]['cat'] == 'booked' and it[0]['source'] == 'cisco' and it[0]['new_instance'] == I(71) and it[0]['new_end'] == NEW_END.isoformat(),
      f'"Status i kvartalet": den gamle periode én gang – Booket (Cisco), ny instans og ny dækning ({it})')
it2 = [x for x in window(NEW_END - datetime.timedelta(days=5), NEW_END + datetime.timedelta(days=5)) if x['key'] in ('I:' + I(70), 'I:' + I(71))]
check(len(it2) == 1 and it2[0]['key'] == 'I:' + I(71) and it2[0]['cat'] == 'none', f'Den nye periode er åben og tælles for sig ({it2})')
imp(SHIFT, 'skift-igen.xlsx'); lines()
check(len(hist()) == 1, 'Gentagen import efter skiftet: ingen ekstra historik')
check(renewal.cisco_link_info(DB, 'I:' + I(71)) == {'after': {'old': I(70), 'new': I(71), 'period': END1.isoformat(), 'pmc_follows': False}},
      f'Linjeoplysninger efter skiftet ({renewal.cisco_link_info(DB, "I:" + I(71))})')

print('G2 Periodeskift – den gamle instans helt væk, uden dokumenteret kobling skiftes intet:')
fresh([lic(72), new(73, 72)])
lines()
imp([new(73, 72, status='ACTIVE')], 'skift2.xlsx')
L = lines()
check(len(L) == 1 and L[0]['instance'] == I(73) and L[0].get('cisco_from') == I(72) and hist() == [('I:' + I(72), END1.isoformat(), 'Booket', '', 'cisco')],
      f'Den gamle periode gemt som Booket (Cisco); den nye linje kender den gamle ({[(r["instance"], r.get("cisco_from")) for r in L]}, {hist()})')
fresh([lic(74, status='EXPIRED'), new(75, 74, status='ACTIVE')])   # første import er allerede efter skiftet
L = lines()
check(hist() == [] and sorted(r['instance'] for r in L) == [I(74), I(75)] and not any(r.get('cisco_from') for r in L),
      f'Uden dokumenteret kobling: intet gemt, linjerne som i dag ({[(r["instance"], r.get("cisco_from")) for r in L]})')

print('H  PMC-rækken følger den nye instans via Ciscos kobling (ændret serienummer):')
fresh([lic(80), new(81, 80, **{'PAK/Serial Number': 'PAKNY81'})], [prow(1, 80, END1, 'Afventer kunden', 'PMC-note')])
L = lines()
check(len(L) == 1 and L[0]['instance'] == I(80) and L[0]['in_pmc'] == 'instance' and L[0]['cisco_booked'],
      'Før skiftet: PMC-rækken står på den gamle linje (Booket (Cisco))')
check(renewal.cisco_link_info(DB, 'I:' + I(80)).get('before', {}).get('new') == I(81), 'Linjeoplysninger før skiftet')
imp([new(81, 80, status='ACTIVE', **{'PAK/Serial Number': 'PAKNY81'})], 'skift3.xlsx')
L = lines()
check(len(L) == 1 and L[0]['instance'] == I(81) and L[0]['in_pmc'] == 'renewed' and L[0].get('pmc_via') == I(80) and L[0]['pmc_id'] is not None,
      f'Efter skiftet: den nye linje har PMC-rækken via {I(80)} ({[(r["instance"], r["in_pmc"], r.get("pmc_via")) for r in L]})')
check(L[0]['customer_status'] == '' and L[0]['comment'] == '' and L[0]['status_cat_key'] != 'booked',
      f'Den gamle periodes status og kommentar vises ikke som den nye periodes ({L[0]["customer_status"]!r}, {L[0]["comment"]!r})')
h = hist()
check(('I:' + I(80), END1.isoformat(), 'Booket', '', 'cisco') in h and any(x[0] == 'I:' + I(81) and x[2] == 'Afventer kunden' and x[3] == 'PMC-note' for x in h),
      f'Historikken: Booket (Cisco) under den gamle instans og PMC-rækkens status/kommentar for den gamle periode ({h})')
check(not q("SELECT 1 FROM renewal_rows WHERE src='pmc'"), 'PMC-rækken står ikke som "Kun i PMC"')
check(renewal.cisco_link_info(DB, 'I:' + I(81)).get('after', {}).get('pmc_follows') is True, 'Linjeoplysninger: PMC-rækken følger med')
n_hist = len(hist()); lines(); lines()
check(len(hist()) == n_hist, 'Gentagne ombygninger: intet nyt i historikken')

print('I  En egen Fravalgt-status på den gamle linje gemmes ved skiftet:')
fresh([lic(90), new(91, 90)])
L = lines(); setv(L[0], 'customer_status', 'Kunden har fravalgt')
imp([new(91, 90, status='ACTIVE')], 'skift4.xlsx')
L = lines()
h = hist()
check(h == [('I:' + I(90), END1.isoformat(), 'Kunden har fravalgt', '', 'program')] and L[0]['instance'] == I(91) and L[0]['customer_status'] == '',
      f'Den gamle periode: Kunden har fravalgt (rettet i programmet); den nye linje starter tom ({h})')
it = [x for x in window(END1 - datetime.timedelta(days=5), END1 + datetime.timedelta(days=5)) if x['key'] in ('I:' + I(90), 'I:' + I(91))]
check(len(it) == 1 and it[0]['cat'] == 'declined', f'Tælles én gang som Fravalgt ({it})')

print('J  Datakontrol 1 er uændret:')
fresh([lic(95), new(96, 95)])
lines()
import datakontrol
dk = datakontrol._data(DB, refresh=True)['cisco']['license']
check(dk['k1'] == [] and dk['k1_groups'] == 0, f'Ingen "samme instans flere gange" ({dk["k1"]})')

print('R1 Review AFL-293-2 fund 1: opgradering – en tabel uden de nye kolonner genbruges ikke:')
fresh([lic(140), new(141, 140)])
lines()
for label, fp_v15 in (('samme kontrolnøgle', False), ('kontrolnøgle fra før (v15)', True)):
    with sqlite3.connect(DB) as c:
        for (ix,) in c.execute("SELECT name FROM sqlite_master WHERE type='index' AND name LIKE 'renewal_nextn_idx%'").fetchall():
            c.execute(f'DROP INDEX {ix}')   # basens skema havde hverken kolonnerne eller indekset
        c.execute('ALTER TABLE renewal_rows DROP COLUMN next_n'); c.execute('ALTER TABLE renewal_rows DROP COLUMN cisco_from')
        if fp_v15:
            c.execute("UPDATE renewal_meta SET v='v15|'||substr(v,5) WHERE k='fp'")
    built = renewal.rebuild(DB)   # uden force – som ved opstart efter opdateringen
    cols = {x[1] for x in q('PRAGMA table_info(renewal_rows)')}
    ok = True
    try:
        m = renewal.search(DB, {'q': I(141) + '\n' + I(140), 'limit': '50'})
        info = renewal.cisco_link_info(DB, 'I:' + I(140))
    except sqlite3.OperationalError as e:
        ok, m, info = False, {'rows': [], 'multi': {}}, str(e)
    check(built and {'next_n', 'cisco_from'} <= cols and ok and [r['instance'] for r in m['rows']] == [I(140)]
          and m['multi'].get('found') == 2 and (info.get('before') or {}).get('new') == I(141),
          f'{label}: overblikket bygges om; massesøgning og linjeoplysninger virker ({built}, {ok}, {info})')

print('R2 Review AFL-293-2 fund 2: koblingen bevares efter egen Fravalgt-status og PMC-status Booket – gentagne ombygninger:')
fresh([lic(150), new(151, 150)])
L = lines(); setv(L[0], 'customer_status', 'Kunden har fravalgt')
imp([new(151, 150, status='ACTIVE')], 'r2.xlsx')
for i in range(3):
    L = lines()
    check(len(L) == 1 and L[0].get('cisco_from') == I(150) and any(x.get('instance') == I(150) for x in L[0].get('prev') or []),
          f'Egen Fravalgt – ombygning {i + 1}: cisco_from og den gamle periode under ↺ Tidligere ({L[0].get("cisco_from")!r})')
fresh([lic(152), new(153, 152)], [prow(1, 152, END1, 'Booket', 'PMC booket')])
lines()
imp([new(153, 152, status='ACTIVE')], 'r2b.xlsx')
for i in range(3):
    L = lines()
    check(len(L) == 1 and L[0].get('cisco_from') == I(152) and L[0]['in_pmc'] == 'renewed' and not q("SELECT 1 FROM renewal_rows WHERE src='pmc'"),
          f'PMC-status Booket – ombygning {i + 1}: PMC-rækken bliver på den nye linje, ingen "Kun i PMC" ({L[0]["in_pmc"]}, {L[0].get("cisco_from")!r})')
imp([new(153, 152, status='ACTIVE')], 'r2c.xlsx'); L = lines()
check(L[0].get('cisco_from') == I(152) and L[0]['in_pmc'] == 'renewed', 'Gentagen import efter skiftet: koblingen bevares')
it = [x for x in window(END1 - datetime.timedelta(days=5), END1 + datetime.timedelta(days=5)) if x['key'] in ('I:' + I(152), 'I:' + I(153))]
check(len(it) == 1 and it[0]['cat'] == 'booked', f'Den gamle periode tæller én gang som Booket ({[(x["key"], x["cat"]) for x in it]})')

print('R3 Review AFL-293-2 fund 3: den gamle EXPIRED-række vises ikke igen og mister ikke sin status:')
fresh([lic(160), new(161, 160)])
L = lines(); setv(L[0], 'customer_status', 'Kunden har fravalgt')
SH3 = [lic(160, status='EXPIRED'), new(161, 160, status='ACTIVE')]
imp(SH3, 'r3.xlsx')
for i in range(3):
    L = lines()
    it = [x for x in window(END1 - datetime.timedelta(days=5), END1 + datetime.timedelta(days=5)) if x['key'] in ('I:' + I(160), 'I:' + I(161))]
    check([r['instance'] for r in L] == [I(161)] and len(it) == 1 and it[0]['cat'] == 'declined',
          f'Ombygning {i + 1}: kun den nye linje; den gamle periode tæller én gang som Fravalgt ({[r["instance"] for r in L]}, {[(x["key"], x["cat"]) for x in it]})')
check(hist(160) == [('I:' + I(160), END1.isoformat(), 'Kunden har fravalgt', '', 'program')], f'Historikken én gang ({hist(160)})')
imp(SH3, 'r3b.xlsx'); L = lines()
check([r['instance'] for r in L] == [I(161)] and len(hist(160)) == 1, 'Gentagen import: samme resultat')
fresh([lic(162), new(163, 162)], [prow(1, 162, END1, 'Afventer kunden', 'PMC-note 162')])
lines()
imp([lic(162, status='EXPIRED'), new(163, 162, status='ACTIVE')], 'r3c.xlsx')
for i in range(2):
    L = lines()
    check([r['instance'] for r in L] == [I(163)] and L[0]['in_pmc'] == 'renewed' and L[0]['customer_status'] == ''
          and not q("SELECT 1 FROM renewal_rows WHERE src='pmc'"),
          f'Med PMC-række, ombygning {i + 1}: kun den nye linje, PMC-rækken via Ciscos kobling, tom status ({[(r["instance"], r["in_pmc"]) for r in L]})')

print('R4 Review AFL-293-2 fund 4: Servicetilstand følger PMC-rækken via Ciscos kobling:')
fresh([lic(170), new(171, 170, **{'PAK/Serial Number': 'PAKNY171'})], [prow(1, 170, END1, selection='Fravalgt')])
lines()
imp([new(171, 170, status='ACTIVE', **{'PAK/Serial Number': 'PAKNY171'})], 'r4.xlsx')
L = lines()
check(L[0]['in_pmc'] == 'renewed' and L[0]['nav'] == 'Fravalgt' and L[0]['status_cat_key'] == 'declined' and L[0]['rule'] == 'optout',
      f'Ændret serienummer: Fravalgt følger med ({L[0]["nav"]!r}, {L[0]["status_cat_key"]}, {L[0]["rule"]})')
fresh([lic(172), new(173, 172, **{'PAK/Serial Number': 'PAKNY173'})],
      [prow(1, 172, END1, selection='Fravalgt'), prow(2, 979, END1, selection='Tilvalgt', serial='PAKNY173')])
lines()
imp([new(173, 172, status='ACTIVE', **{'PAK/Serial Number': 'PAKNY173'})], 'r4b.xlsx')
L = lines(173)
pid = q('SELECT id FROM pmc_rows WHERE instance=?', I(172))[0][0]
check(L[0]['in_pmc'] == 'renewed' and L[0]['pmc_id'] == pid and L[0]['nav'] == 'Fravalgt' and L[0]['status_cat_key'] == 'declined',
      f'Ciscos kobling går forud for en anden PMC-række på serienummeret – også for Servicetilstand ({L[0]["pmc_id"]}, {L[0]["nav"]!r})')
check(q("SELECT instance FROM renewal_rows WHERE src='pmc'") == [(I(979),)], 'Serienummerets række står som "Kun i PMC"')
fresh([lic(174), new(175, 174)], [prow(1, 174, END1, selection='Fravalgt'), prow(2, 174, END1, selection='Tilvalgt')])
lines()
imp([new(175, 174, status='ACTIVE')], 'r4c.xlsx')
L = lines(175)
import navstate
check(L[0]['in_pmc'] == 'renewed' and L[0]['nav'] == navstate.MIXED and L[0]['rule'] != 'optout',
      f'Modstridende PMC-rækker: "{navstate.MIXED}" som i navstate.load ({L[0]["nav"]!r}, {L[0]["rule"]})')

print('R5 Review AFL-293-2 fund 5: konkurrerende henvisninger forhindrer koblingen:')
fresh([lic(180), new(181, 180),
       lic(182, contract='209000201', **{'Renewed From Instance': I(180)}), lic(182, contract='209000202', **{'Renewed From Instance': I(180)}),
       lic(184), new(185, 184), lic(186, **{'Renewed From Instance': I(184) + ' / ' + I(199)}),
       lic(188), new(189, 188), lic(190, **{'Renewed To Instance': I(189)})])
L = {r['instance']: r for r in lines()}
for old, label in ((180, 'dubletinstans peger også på den gamle'), (184, 'konkurrerende række med flere numre'),
                   (188, 'en anden række siger "Renewed To" = den nye')):
    check(not L[I(old)].get('cisco_signed') and I(old + 1) in L, f'{label}: intet Booket (Cisco), den nye er sin egen linje')

print('R6 Review AFL-293-4: ændret slutdato ved skiftet – den gamle periode er ikke gemt, så den gamle linje bliver stående:')
LATER = NEW_END + datetime.timedelta(days=60)
win = lambda *ns: [x for x in window(END1 - datetime.timedelta(days=5), END1 + datetime.timedelta(days=5)) if x['key'] in {'I:' + I(n) for n in ns}]
fresh([lic(200), new(201, 200)])
L = lines(); setv(L[0], 'customer_status', 'Kunden har fravalgt'); setv(L[0], 'comment', 'Gammel note')
SH6 = [lic(200, status='EXPIRED'), new(201, 200, status='ACTIVE', end=LATER)]
imp(SH6, 'r6.xlsx')
for i in range(3):
    L = {r['instance']: r for r in lines()}
    it = win(200, 201)
    check(sorted(L) == [I(200), I(201)] and L[I(200)]['customer_status'] == 'Kunden har fravalgt' and L[I(200)]['comment'] == 'Gammel note'
          and not L[I(201)].get('cisco_from') and hist() == [] and len(it) == 1 and it[0]['key'] == 'I:' + I(200) and it[0]['cat'] == 'declined',
          f'Egen status, ombygning {i + 1}: den gamle linje med status/kommentar, intet gemt, kvartalet = Fravalgt én gang '
          f'({sorted(L)}, {L.get(I(200), {}).get("customer_status")!r}, {hist()}, {[(x["key"], x["cat"]) for x in it]})')
imp(SH6, 'r6b.xlsx'); L = {r['instance']: r for r in lines()}
check(sorted(L) == [I(200), I(201)] and L[I(200)]['comment'] == 'Gammel note' and hist() == [], 'Gentagen import: samme resultat')
fresh([lic(202), new(203, 202)])
L = lines(); setv(L[0], 'comment', 'Booket af Cisco')
check(L[0]['cisco_booked'], 'Afledt Booket (Cisco) før skiftet')
imp([lic(202, status='EXPIRED'), new(203, 202, status='ACTIVE', end=LATER)], 'r6c.xlsx')
for i in range(2):
    L = {r['instance']: r for r in lines()}
    check(sorted(L) == [I(202), I(203)] and L[I(202)]['comment'] == 'Booket af Cisco' and hist() == [] and not L[I(203)].get('cisco_from'),
          f'Afledt Booket (Cisco), ombygning {i + 1}: ingen arkivering efter #204-reglen (slutdatoen passer ikke), den gamle linje bevarer kommentaren ({sorted(L)}, {hist()})')
fresh([lic(204), new(205, 204)], [prow(1, 204, END1, 'Afventer kunden', 'PMC 204')])
lines()
imp([lic(204, status='EXPIRED'), new(205, 204, status='ACTIVE', end=LATER)], 'r6d.xlsx')
for i in range(2):
    L = {r['instance']: r for r in lines()}
    check(sorted(L) == [I(204), I(205)] and L[I(204)]['in_pmc'] == 'instance' and L[I(204)]['customer_status'] == 'Afventer kunden'
          and L[I(205)]['in_pmc'] == '' and not q("SELECT 1 FROM renewal_rows WHERE src='pmc'") and hist() == [],
          f'PMC-række, ombygning {i + 1}: PMC-rækken bliver på den gamle linje med sin status, intet gemt ({[(k, v["in_pmc"]) for k, v in L.items()]}, {hist()})')

print()
print('ALLE TESTS OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
