"""#207 (F184-1): en PMC-række med instansnummer må ikke lånes via serienummeret af en anden Cisco-linje.

Ejerens regel 01-11-2026: opslaget på serienummer bevares (en fornyet licens får nyt instansnummer, men beholder
serienummer/PAK), men bruges kun, når PMC-rækken ikke har et instansnummer, eller når rækkens eget instansnummer ikke findes
i Ciscos seneste eksport. Ejerens beslutning 01-11-2026 (svar på spørgsmålet i #207): en rettelse på den nye linje gemmes
på den nye linje selv; når den gamle linje forsvinder, beholder den nye sin egen status, og PMC-rækkens gamle status går
til historikken.

  A  Samme serienummer på to instanser (S1/S2): S2 får hverken PMC-rækkens status, kommentar, ansvarlig eller værdi; en
     rettelse på S2 ændrer kun S2 (ingen forrang på S1's PMC-række).
  B  Fornyet licens, kun det nye instansnummer i filen: PMC-rækken findes via serienummeret, gammel status til historikken.
  C  Gammelt (ACTIVE) og nyt (SIGNED) instansnummer i samme fil: den nye låner ikke PMC-rækken; en rettelse på den nye
     ændrer kun den nye.
  D  Derefter forsvinder den gamle: den nye finder PMC-rækken via serienummeret og beholder sin egen status; PMC-rækkens
     gamle status står i historikken; et nyt PMC-ark ændrer ikke rettelsen; en ny rettelse virker som på en PMC-linje.
  E  PMC-række uden instansnummer: findes stadig via serienummeret.
  G  Review AFL-209-2 (P1): en bevidst tømt status bevares – også når PMC-rækkens status hører til samme periode.
  H  Review AFL-209-2 (P1): en rettelse gemt, mens ombygningen kører, vises og flyttes med (med og uden rettelse i forvejen);
     ændres PMC-rækken imens, tager næste almindelige ombygning rettelsen med.
  F  Servicetilstand (PMC kolonne E) følger samme regel: "Fravalgt" på den gamle instans gør ikke den nye Fravalgt, mens
     begge findes; når den gamle er væk, følger tilstanden licensen som før.
Uden server. Kun opdigtede data (TESTKUNDE …, Bo). Fast dato. Kør fra repo-roden: python tests/pmc_link_207_test.py"""
import os, sys, io, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import fixed_today
T = fixed_today.install('2026-11-16')
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, activity, navstate

os.makedirs('tdb', exist_ok=True)
DB = os.path.abspath('tdb/pmc_link_207.db')
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_licenses.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
D = lambda n: T + datetime.timedelta(days=n)
FMT = lambda d: d.strftime('%d-%b-%Y')
S1, S2, S3, K1, K1N = '2070101', '2070102', '2070103', '2070111', '2070199'
END = {S1: D(20), S2: D(21), S3: D(22), K1: D(25)}
END[K1N] = END[K1] + datetime.timedelta(days=365)


def svc(inst, serial):
    return {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '86000001', 'Status': 'ACTIVE', 'End Date': FMT(END[inst]),
            'Start Date': FMT(END[inst] - datetime.timedelta(days=364)), 'Instance Number': inst, 'PAK/Serial Number': serial,
            'End Customer ID': '7201', 'End Customer Name': 'TESTKUNDE KOBLING A/S', 'Quantity': '1', 'Service SKU': 'CON-SNT-C9300',
            'Service Level/Offer Type': 'SNT', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major'}


def lic(inst, status='ACTIVE'):
    return {'Product /Offer Name': 'C9300-DNA-A-24', 'Subscription ID/Contract Number': '86000002', 'Status': status, 'End Date': FMT(END[inst]),
            'Start Date': FMT(END[inst] - datetime.timedelta(days=364)), 'Instance Number': inst, 'PAK/Serial Number': 'PAK207K1',
            'End Customer ID': '7201', 'End Customer Name': 'TESTKUNDE KOBLING A/S', 'Quantity': '1', 'Item Type': 'Software',
            'Major/Minor': 'Major', 'Service Level/Offer Type': 'SSTC', 'Product Sub Type': 'SSTC'}


def imp(rows, name):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(3, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(5, 0, HDR)
    for i, r in enumerate(rows):
        ws.write_row(6 + i, 0, [r.get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(DB, b.getvalue(), name)
    ccwr_lines.confirm(DB, p['token'], name, '', '')


def pmc_sheet(k1_selection='Tilvalgt', k1_expiry=None):
    pmc.save_import(DB, 'pmc.xlsx', [
        {'row_number': 1, 'customer': 'TESTKUNDE KOBLING A/S', 'product': 'C9300-48P', 'serial': 'FOCT2071', 'instance': S1, 'service': 'SNT',
         'expiry': END[S1].strftime('%d-%m-%Y'), 'owner': 'Bo', 'customer_status': 'Afventer kunden', 'comment': 'PMC-kommentar S1',
         'opportunity': '1000', 'selection': 'Tilvalgt', 'offer': ''},
        {'row_number': 2, 'customer': 'TESTKUNDE KOBLING A/S', 'product': 'C9300-DNA-A-24', 'serial': 'PAK207K1', 'instance': K1, 'service': 'SSTC',
         'expiry': (k1_expiry or END[K1]).strftime('%d-%m-%Y'), 'owner': 'Bo', 'customer_status': 'Afventer salg', 'comment': 'PMC-kommentar K1',
         'opportunity': '', 'selection': k1_selection, 'offer': ''},
        {'row_number': 3, 'customer': 'TESTKUNDE KOBLING A/S', 'product': 'C9300-48P', 'serial': 'FOCT2073', 'instance': '', 'service': 'SNT',
         'expiry': END[S3].strftime('%d-%m-%Y'), 'owner': 'Bo', 'customer_status': 'Tilbud sendt', 'comment': '',
         'opportunity': '500', 'selection': 'Tilvalgt', 'offer': ''}], {}, {})


def fresh(k1_selection='Tilvalgt', k1_expiry=None):
    for s in ('', '-wal', '-shm', '-journal'):
        if os.path.exists(DB + s): os.remove(DB + s)
    app.DB = Path(DB)
    app.init()
    activity.set_context('Bo', 'testprofil')
    pmc_sheet(k1_selection, k1_expiry)


def rows():
    renewal.rebuild(DB, force=True)
    return {r['instance']: r for r in renewal.search(DB, {'q': 'TESTKUNDE KOBLING', 'limit': '500'})['rows'] if not r.get('minor')}


def build(): return renewal.search(DB, {'q': 'TESTKUNDE KOBLING'})['build']
def q(sql, *a):
    with sqlite3.connect(DB) as c:
        return c.execute(sql, a).fetchall()
def pmc_row(inst):
    return q('SELECT customer_status,comment FROM pmc_rows WHERE instance=? AND import_id=(SELECT MAX(id) FROM pmc_imports)', inst)[0]
def overrides(inst):
    return q("SELECT field,value FROM field_overrides WHERE line_key LIKE ?", f'%|{inst}')


print('A  Samme serienummer på to instanser (S1/S2):')
fresh()
imp([svc(S1, 'FOCT2071'), svc(S2, 'FOCT2071'), svc(S3, 'FOCT2073')], 'service.xlsx')
r = rows()
check(r[S1]['in_pmc'] == 'instance' and r[S1]['customer_status'] == 'Afventer kunden', f'S1 har sin PMC-række ({r[S1]["in_pmc"]}, {r[S1]["customer_status"]!r})')
check(r[S2]['in_pmc'] == '' and (r[S2]['customer_status'] or '') == '' and (r[S2]['comment'] or '') == '' and r[S2].get('value') is None,
      f'S2 låner ikke S1\'s PMC-række: ingen status, kommentar eller værdi ({r[S2]["in_pmc"]!r}, {r[S2]["customer_status"]!r}, {r[S2]["comment"]!r}, {r[S2].get("value")})')
wl = {x['instance']: x for x in renewal.work_lines(DB)}
check(wl[S1]['value'] == 1000.0 and wl[S2]['value'] != 1000.0, f'Værdien 1000 tælles kun på S1 (S1 {wl[S1]["value"]}, S2 {wl[S2]["value"]})')
renewal.update(DB, {'rids': [r[S2]['rid']], 'field': 'customer_status', 'value': 'Tilbud sendt', 'build': build()})
r = rows()
check(r[S2]['customer_status'] == 'Tilbud sendt' and r[S1]['customer_status'] == 'Afventer kunden' and pmc_row(S1)[0] == 'Afventer kunden',
      f'Rettelse på S2 ændrer kun S2 (S1 {r[S1]["customer_status"]!r}, S2 {r[S2]["customer_status"]!r}, PMC-række S1 {pmc_row(S1)[0]!r})')
check(overrides(S1) == [] and q("SELECT customer_status FROM renewal_edits WHERE ident=?", 'I:' + S2) == [('Tilbud sendt',)],
      f'Rettelsen står på S2 selv – ingen forrang på S1\'s PMC-række ({overrides(S1)})')
log = q("SELECT entity_key FROM activity_log WHERE action='line_status'")
check(any(S2 in str(k[0]) for k in log) and not any(S1 in str(k[0]) for k in log), f'Aktivitetsloggen nævner S2, ikke S1 ({log})')

print('E  PMC-række uden instansnummer:')
check(r[S3]['in_pmc'] == 'serial' and r[S3]['customer_status'] == 'Tilbud sendt', f'Findes via serienummeret som før ({r[S3]["in_pmc"]}, {r[S3]["customer_status"]!r})')

print('B  Fornyet licens, kun det nye instansnummer i filen:')
fresh()
imp([lic(K1N, 'SIGNED')], 'licens-ny.xlsx')
r = rows()
h = q("SELECT period,status FROM period_history WHERE kind='line' AND key=?", 'I:' + K1N)
check(r[K1N]['in_pmc'] == 'serial' and (r[K1N]['customer_status'] or '') == '' and h == [(END[K1].isoformat(), 'Afventer salg')],
      f'Findes via serienummeret; gammel status i historikken på den gamle periode ({r[K1N]["in_pmc"]}, {h})')

print('C  Gammelt (ACTIVE) og nyt (SIGNED) instansnummer i samme fil:')
fresh()
imp([lic(K1), lic(K1N, 'SIGNED')], 'licens-begge.xlsx')
r = rows()
check(r[K1]['in_pmc'] == 'instance' and r[K1]['customer_status'] == 'Afventer salg' and r[K1N]['in_pmc'] == '' and (r[K1N]['customer_status'] or '') == '',
      f'Den nye låner ikke PMC-rækken ({r[K1]["customer_status"]!r} / {r[K1N]["in_pmc"]!r}, {r[K1N]["customer_status"]!r})')
renewal.update(DB, {'rids': [r[K1N]['rid']], 'field': 'customer_status', 'value': 'Afventer kunden', 'build': build()})
renewal.update(DB, {'rids': [r[K1N]['rid']], 'field': 'comment', 'value': 'Ny periode', 'build': build()})
r = rows()
check(r[K1]['customer_status'] == 'Afventer salg' and r[K1N]['customer_status'] == 'Afventer kunden' and pmc_row(K1) == ('Afventer salg', 'PMC-kommentar K1'),
      f'Rettelse på den nye ændrer kun den nye (gammel {r[K1]["customer_status"]!r}, ny {r[K1N]["customer_status"]!r}, PMC-række {pmc_row(K1)})')
check(overrides(K1) == [] and r[K1]['end_iso'] == END[K1].isoformat(), f'Ingen forrang og ingen periodeflytning på den gamle ({overrides(K1)}, {r[K1]["end_iso"]})')

print('D  Den gamle forsvinder fra Cisco:')
imp([lic(K1N, 'ACTIVE')], 'licens-kun-ny.xlsx')
r = rows()
h = q("SELECT period,status,comment FROM period_history WHERE kind='line' AND key=?", 'I:' + K1N)
check(r[K1N]['in_pmc'] == 'serial' and r[K1N]['customer_status'] == 'Afventer kunden' and r[K1N]['comment'] == 'Ny periode',
      f'Den nye finder PMC-rækken og beholder sin egen status og kommentar ({r[K1N]["in_pmc"]}, {r[K1N]["customer_status"]!r}, {r[K1N]["comment"]!r})')
check(h == [(END[K1].isoformat(), 'Afventer salg', 'PMC-kommentar K1')], f'PMC-rækkens gamle status og kommentar står i historikken på den gamle periode ({h})')
check(pmc_row(K1) == ('Afventer kunden', 'Ny periode') and sorted(overrides(K1)) == [('comment', 'Ny periode'), ('customer_status', 'Afventer kunden')]
      and q("SELECT customer_status,comment FROM renewal_edits WHERE ident=?", 'I:' + K1N) == [(None, None)],
      f'Rettelsen er flyttet til PMC-rækken som programmets forrang – intet dobbelt ({pmc_row(K1)}, {overrides(K1)})')
r = rows()
check(r[K1N]['customer_status'] == 'Afventer kunden' and len(q("SELECT 1 FROM period_history WHERE kind='line' AND key=?", 'I:' + K1N)) == 1,
      'En ny ombygning ændrer intet (samme status, ingen ny historik)')
pmc_sheet()
r = rows()
check(r[K1N]['customer_status'] == 'Afventer kunden' and r[K1N]['comment'] == 'Ny periode', f'Et nyt PMC-ark ændrer ikke rettelsen ({r[K1N]["customer_status"]!r})')
renewal.update(DB, {'rids': [r[K1N]['rid']], 'field': 'customer_status', 'value': 'Tilbud sendt', 'build': build()})
r = rows()
check(r[K1N]['customer_status'] == 'Tilbud sendt' and pmc_row(K1)[0] == 'Tilbud sendt', f'En ny rettelse gemmes som på en PMC-linje ({r[K1N]["customer_status"]!r}, {pmc_row(K1)[0]!r})')

print('G  Bevidst tømt status bevares (PMC-rækkens status hører til samme periode som den nye linje):')
fresh(k1_expiry=END[K1N])
imp([lic(K1), lic(K1N, 'SIGNED')], 'licens-begge.xlsx')
r = rows()
renewal.update(DB, {'rids': [r[K1N]['rid']], 'field': 'customer_status', 'value': 'Afventer kunden', 'build': build()})
r = rows()
renewal.update(DB, {'rids': [r[K1N]['rid']], 'field': 'customer_status', 'value': '', 'build': build()})
renewal.update(DB, {'rids': [r[K1N]['rid']], 'field': 'comment', 'value': 'Kun kommentar', 'build': build()})
check(q("SELECT customer_status,comment FROM renewal_edits WHERE ident=?", 'I:' + K1N) == [('', 'Kun kommentar')],
      'Forudsætning: den tomme status står som rettet til tom (ikke NULL)')
imp([lic(K1N, 'ACTIVE')], 'licens-kun-ny.xlsx')
r = rows()
check(r[K1N]['in_pmc'] == 'serial' and (r[K1N]['customer_status'] or '') == '' and r[K1N]['comment'] == 'Kun kommentar',
      f'Den tomme status vinder over PMC-rækkens "Afventer salg" ({r[K1N]["customer_status"]!r}, {r[K1N]["comment"]!r})')
check(pmc_row(K1) == ('', 'Kun kommentar') and sorted(overrides(K1)) == [('comment', 'Kun kommentar'), ('customer_status', '')]
      and q("SELECT customer_status,comment FROM renewal_edits WHERE ident=?", 'I:' + K1N) == [(None, None)],
      f'Også den tomme status er flyttet til PMC-rækken som forrang ({pmc_row(K1)}, {overrides(K1)})')
r = rows()
check((r[K1N]['customer_status'] or '') == '', 'En ny ombygning ændrer intet')

print('H  Rettelse gemt, mens ombygningen kører:')
import qs
_overlay = qs.overlay
def during(fn):
    """Kør fn i en anden forbindelse, mens ombygningen regner (efter at den har læst rettelserne)."""
    def hook(*a, **kw):
        if hook.armed:
            hook.armed = False
            fn()
        return _overlay(*a, **kw)
    hook.armed = True
    qs.overlay = hook
def save_now(inst, value):
    """Samme skrivevej som fluebenet (renewal.write_c), på overblikkets nuværende (gamle) række."""
    def fn():
        c = sqlite3.connect(DB, timeout=30, isolation_level=None); c.row_factory = sqlite3.Row
        try:
            row = dict(c.execute('SELECT * FROM renewal_rows WHERE instance=?', (inst,)).fetchone())
            c.execute('BEGIN IMMEDIATE')
            renewal.write_c(c, row, 'customer_status', value, '2026-11-16T12:00:00')
            c.execute('COMMIT')
        finally:
            c.close()
    return fn
for label, before in (('med en rettelse i forvejen', 'Afventer kunden'), ('uden rettelse i forvejen', None)):
    fresh()
    imp([lic(K1), lic(K1N, 'SIGNED')], 'licens-begge.xlsx')
    r = rows()
    if before:
        renewal.update(DB, {'rids': [r[K1N]['rid']], 'field': 'customer_status', 'value': before, 'build': build()})
        r = rows()
    imp([lic(K1N, 'ACTIVE')], 'licens-kun-ny.xlsx')
    during(save_now(K1N, 'Tilbud sendt'))
    renewal.rebuild(DB, force=True)
    qs.overlay = _overlay
    with sqlite3.connect(DB) as c:
        shown = c.execute('SELECT customer_status,in_pmc FROM renewal_rows WHERE instance=?', (K1N,)).fetchone()
    check(shown == ('Tilbud sendt', 'serial') and pmc_row(K1)[0] == 'Tilbud sendt'
          and q("SELECT customer_status FROM renewal_edits WHERE ident=?", 'I:' + K1N) == [(None,)],
          f'{label}: rettelsen gemt under ombygningen vises og står på PMC-rækken ({shown}, {pmc_row(K1)[0]!r})')
fresh()
imp([lic(K1), lic(K1N, 'SIGNED')], 'licens-begge.xlsx')
r = rows()
renewal.update(DB, {'rids': [r[K1N]['rid']], 'field': 'customer_status', 'value': 'Afventer kunden', 'build': build()})
r = rows()
imp([lic(K1N, 'ACTIVE')], 'licens-kun-ny.xlsx')
def pmc_changed():
    with sqlite3.connect(DB) as c:
        c.execute("UPDATE pmc_rows SET comment='Ændret imens' WHERE instance=?", (K1,))
during(pmc_changed)
renewal.rebuild(DB, force=True)
qs.overlay = _overlay
check(q("SELECT customer_status FROM renewal_edits WHERE ident=?", 'I:' + K1N) == [('Afventer kunden',)],
      'PMC-rækken ændret under ombygningen: intet flyttes nu, og den egne rettelse er bevaret')
again = renewal.rebuild(DB)
with sqlite3.connect(DB) as c:
    shown = c.execute('SELECT customer_status,comment FROM renewal_rows WHERE instance=?', (K1N,)).fetchone()
check(again is True and shown[0] == 'Afventer kunden' and pmc_row(K1)[0] == 'Afventer kunden',   # kommentaren hører til den gamle periode
      f'Næste almindelige ombygning kører og tager rettelsen med ({again}, {shown})')

print('F  Servicetilstand (PMC kolonne E) følger samme regel:')
fresh('Fravalgt')
imp([lic(K1), lic(K1N, 'SIGNED')], 'licens-begge.xlsx')
r = rows()
check(r[K1]['nav'] == navstate.FRAVALGT and (r[K1N]['nav'] or '') == '', f'"Fravalgt" på den gamle gør ikke den nye Fravalgt ({r[K1]["nav"]!r} / {r[K1N]["nav"]!r})')
with sqlite3.connect(DB) as c:
    ni, ns = navstate.load(c)
check(navstate.lookup(ni, ns, K1N, 'PAK207K1') == '' and navstate.lookup(ni, ns, K1, 'PAK207K1') == navstate.FRAVALGT,
      'Samme regel i navstate.lookup (Find enhed, KAM-pakke, EA Finder, QS bruger den)')
imp([lic(K1N, 'ACTIVE')], 'licens-kun-ny.xlsx')
r = rows()
check(r[K1N]['nav'] == navstate.FRAVALGT, f'Når den gamle er væk, følger tilstanden licensen som før ({r[K1N]["nav"]!r})')

print()
if fails:
    print(f'FEJL: {len(fails)}'); [print('  - ' + f) for f in fails]; sys.exit(1)
print('ALLE OK')
