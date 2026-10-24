"""v1.35.1 (#80, gennemgang af PR #81): Ciscos Line Type NEW (ny dækning) må aldrig påvirke fornyelsen.
P1: NEW og RENEW med samme nummer i ét tilbud – filrækkefølgen må ikke afgøre tilvalg/fravalg eller booking.
P2: en NEW-linje på et nummer, der FINDES i Fornyelsesoverblikket, giver hverken afledt I gang, ansvarlig, overlap eller
    lås i tilbudsvisningen. Linjer uden Line Type (tilbud gemt før v1.35.1) virker som hidtil.
Uden server. Kun opdigtede data (TESTKUNDE NYD, Bo/Carl). Kør fra repo-roden: python tests/new_coverage_test.py"""
import os, sys, io, json, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, renewal, quote_sync, locks, activity, pmc

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/new_coverage.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
INST = lambda n: str(661100 + n)
activity.set_context('Bo', 'testprofil')

# Opdigtede Cisco-servicelinjer 1–8 (alle findes i Fornyelsesoverblikket, ubehandlede, uden ansvarlig)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def svc(n):
    return {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '5%07d' % n, 'Status': 'ACTIVE',
            'End Date': (T + datetime.timedelta(days=90 + n)).strftime('%d-%b-%Y'), 'PAK/Serial Number': 'FOCN%04d' % n, 'Instance Number': INST(n),
            'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '881', 'End Customer Name': 'TESTKUNDE NYD A/S',
            'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
NS = range(1, 9)
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(NS): ws.write_row(5 + i, 0, [svc(n).get(h, '') for h in HDR])
wb.close()
p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
renewal.rebuild(db, force=True)

def ln(n, lt, excluded=False):
    return {'product': 'C9300-24P', 'description': ('Ny enhed' if lt == 'NEW' else 'Switch') + ' (opdigtet)', 'serial': 'FOCN%04d' % n,
            'instance': INST(n), 'qty': '1', 'net_usd': '100', 'major_minor': 'Major', 'excluded': excluded, 'line_type': lt}
def save(draft, lines, owner='Bo'):
    with sqlite3.connect(db) as c:
        c.execute("INSERT INTO quotes(kind,name,draft,version,created,lines,owner,status,dg,fx) VALUES('renewal','TESTKUNDE NYD A/S',?,1,?,?,?,'Sendt til kunden','20','6.9')",
                  (draft, datetime.datetime.now().isoformat(timespec='seconds'), json.dumps(lines), owner))
        qid = c.execute('SELECT last_insert_rowid()').fetchone()[0]
    return qid, quote_sync.sync_saved(db, qid, owner)
def rows():
    return {r['instance']: r for r in renewal.search(db, {'q': 'TESTKUNDE NYD'})['rows']}
def plan_of(qid):
    return quote_sync.book(db, qid, 'Bo', False, False)['plan']
booked_keys = lambda pl: {x if isinstance(x, str) else (x.get('line') or x.get('instance') or '') for x in pl['to_book']}

print('1) [P1] Fravalgt RENEW før tilvalgt NEW på samme instans:')
qa, sa = save('KL-NYD-A', [ln(1, 'RENEW', excluded=True), ln(1, 'NEW')])
check(sa['new_coverage'] == [INST(1)], f"NEW-linjen står som ny dækning ({sa['new_coverage']})")
# v1.37.0 (#74): fravalget er foreløbigt ved gem (I gang) og bliver Fravalgt ved booking
check(sa['excluded'] == 1 and sa['declined_now'] == 0 and sa['pending'] == 1, f"RENEW-linjen er stadig fravalgt og foreløbigt fravalgt ({sa['excluded']}/{sa['pending']})")
check(rows()[INST(1)]['status_cat_key'] == 'in_progress' and rows()[INST(1)]['customer_status'] == '', f"Overblikket: foreløbigt fravalgt = I gang ({rows()[INST(1)]['status_cat_key']})")
pa = plan_of(qa)
check(INST(1) not in booked_keys(pa) and not pa['to_book'] and pa['to_decline'] == [INST(1)], f"Bookingplanen booker IKKE den fravalgte fornyelse – den fravælges ({pa['to_book']}, {pa['to_decline']})")

print('2) [P1] Samme linjer i omvendt rækkefølge (tilvalgt NEW før fravalgt RENEW):')
qb, sb = save('KL-NYD-B', [ln(2, 'NEW'), ln(2, 'RENEW', excluded=True)])
check(sb['new_coverage'] == [INST(2)] and sb['excluded'] == 1 and sb['pending'] == 1, f"Samme resultat som i 1) ({sb['new_coverage']}, {sb['excluded']}/{sb['pending']})")
check(rows()[INST(2)]['status_cat_key'] == 'in_progress', 'Overblikket: foreløbigt fravalgt (I gang)')
check(not plan_of(qb)['to_book'] and plan_of(qb)['to_decline'] == [INST(2)], 'Bookingplanen booker ikke den fravalgte fornyelse – den fravælges')

print('3) [P1] Tilvalgt NEW før tilvalgt RENEW – fornyelsen må ikke forsvinde fra bookingen:')
qc, sc = save('KL-NYD-C', [ln(3, 'NEW'), ln(3, 'RENEW')])
check(sc['new_coverage'] == [INST(3)] and sc['selected'] == 2, f"NEW som ny dækning, RENEW tilvalgt ({sc['new_coverage']}, {sc['selected']})")
pc = plan_of(qc)
check(len(pc['to_book']) == 1 and pc['new_coverage'] == [INST(3)], f"Fornyelsen er i bookingplanen ({pc['to_book']})")
qc2, sc2 = save('KL-NYD-C2', [ln(4, 'RENEW'), ln(4, 'NEW')])
check(len(plan_of(qc2)['to_book']) == 1, 'Omvendt rækkefølge: fornyelsen er også i bookingplanen')
r = quote_sync.book(db, qc, 'Bo', True, True)
check(r['booked_now'] == 1 and rows()[INST(3)]['customer_status'] == 'Booket', 'Booking af tilvalgt RENEW sammen med NEW virker')

print('4) [P2] Tilbud med KUN en NEW-linje på et nummer, der findes i overblikket:')
before = rows()[INST(5)]
check(before['status_cat_key'] == 'none' and not (before.get('owner') or '').strip(), f"Før: Ikke behandlet og ingen ansvarlig ({before['status_cat_key']}, {before.get('owner')!r})")
qd, sd = save('KL-NYD-NEW', [ln(5, 'NEW')], owner='Bo')
renewal.rebuild(db, force=True)
after = rows()[INST(5)]
check(sd['new_coverage'] == [INST(5)] and not sd['unmatched'], 'sync_saved: ny dækning, ingen advarsel')
check(after['status_cat_key'] == 'none', f"Efter: stadig Ikke behandlet – ingen afledt I gang ({after['status_cat_key']})")
check(not (after.get('owner') or '').strip() and not str(after.get('owner_src') or '').startswith('Tilbud'),
      f"Efter: ingen ansvarlig fra tilbuddet ({after.get('owner')!r}, {after.get('owner_src')!r})")
with sqlite3.connect(db) as c:
    ql = pmc.quote_links_c(c)
check(not any(m['draft'] == 'KL-NYD-NEW' for lst in ql.values() for m in lst), 'De fælles tilbudskoblinger indeholder ikke NEW-linjen')
qe, se = save('KL-NYD-REN5', [ln(5, 'RENEW')], owner='Carl')
check(not any(o['draft'] == 'KL-NYD-NEW' for o in se['overlaps']), f"Intet falsk overlap med NEW-tilbuddet ({[o['draft'] for o in se['overlaps']]})")
check(rows()[INST(5)]['status_cat_key'] == 'in_progress', 'Et rigtigt RENEW-tilbud på samme linje giver stadig I gang')

print('5) [P2] Låsevisningen: NEW-linje på en booket linje er ikke låst:')
qf, sf = save('KL-NYD-NEW3', [ln(3, 'NEW')])
with sqlite3.connect(db) as c:
    c.row_factory = sqlite3.Row
    q = dict(c.execute('SELECT * FROM quotes WHERE id=?', (qf,)).fetchone())
    lk = locks.quote_locks(c, q)
check(lk == [], f"NEW-linjen på den bookede linje 3 vises ikke som låst ({lk})")
qg, sg = save('KL-NYD-REN3', [ln(3, 'RENEW')])
with sqlite3.connect(db) as c:
    c.row_factory = sqlite3.Row
    lk2 = locks.quote_locks(c, dict(c.execute('SELECT * FROM quotes WHERE id=?', (qg,)).fetchone()))
check(len(lk2) == 1 and lk2[0]['instance'] == INST(3), 'Kontrol: en RENEW-linje på den bookede linje er stadig låst')

print('6) Linjer uden Line Type (tilbud fra før v1.35.1) virker som hidtil:')
old = ln(6, '')
qh, sh = save('KL-NYD-OLD', [old], owner='Carl')
renewal.rebuild(db, force=True)
r6 = rows()[INST(6)]
check(sh['new_coverage'] == [] and sh['selected'] == 1, 'Uden Line Type: behandles som fornyelse')
check(r6['status_cat_key'] == 'in_progress' and (r6.get('owner') or '') == 'Carl', f"I gang og ansvarlig fra tilbuddet som før ({r6['status_cat_key']}, {r6.get('owner')!r})")

print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
