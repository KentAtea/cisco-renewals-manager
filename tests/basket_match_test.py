"""#75 PR C (v1.38.0): sikker kobling af tilbud oprettet UDEN gentegningskladde (direkte fra en CCW-R-eksport). Ejerens beslutning
23-10-2026 (punkt 4) og AFL-I75-1 punkt 8:
* lægges de samme linjer i en gentegningskladde, vises tilbuddet på kladden – koblet på instans-/serienummer i samme fornyelse
  (samme sikre regel som ellers; aldrig kundenavn); usikre koblinger springes over;
* tilbuddet ændres ikke: koblingen er afledt og gemmes ikke – intet skrives til tilbud, linjer, status, historik eller log;
* kun tilbud uden kladde (tilbud fra en kladde vises som hidtil), kun Renewal, kun nyeste version, ikke papirkurven, kun
  hovedlinjer (ikke minor og ikke NEW), kun kladdelinjer i deres nuværende fornyelse;
* et tilbud uden kladde får aldrig kladdens foreløbige fravalg gjort endelige ved booking.
Uden server. Kun opdigtede data (TESTKUNDE MU A/S, Anna/Bo). Kør fra repo-roden: python tests/basket_match_test.py"""
import os, sys, io, json, sqlite3, datetime, hashlib, warnings
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
os.environ.pop('CRM_TEST_TODAY', None)
warnings.filterwarnings('ignore', category=UserWarning)
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, activity, baskets, basket_compare, quote_sync, users

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/basket_match_test.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
D = datetime.timedelta
INST = lambda n: str(993300 + n)
SERIAL = {n: 'FOCM%04d' % n for n in range(1, 11)}
SERIAL[8] = SERIAL[9] = 'FOCMDUP1'   # to hovedlinjer med samme serienummer (til usikker kobling)
CUST = 'TESTKUNDE MU A/S'
activity.set_context('Bo', 'testprofil')
with sqlite3.connect(db) as c:
    ids = {r[1]: r[0] for r in c.execute('SELECT id,display_name FROM employees')}
    users.set_access(c, '', ids['Anna'], ['renewal'], True)
    users.set_access(c, 'Anna', ids['Bo'], ['renewal'], False)

HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
END = {n: T + D(60 + n) for n in range(1, 11)}
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(sorted(END)):
    r = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '6%07d' % n, 'Status': 'ACTIVE', 'End Date': END[n].strftime('%d-%b-%Y'),
         'PAK/Serial Number': SERIAL[n], 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
         'End Customer ID': '773', 'End Customer Name': CUST, 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
    ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
r11 = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '6%07d' % 11, 'Status': 'ACTIVE', 'End Date': '',
       'PAK/Serial Number': 'FOCM0011', 'Instance Number': '993311', 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
       'End Customer ID': '773', 'End Customer Name': CUST, 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
ws.write_row(5 + len(END), 0, [r11.get(h, '') for h in HDR])   # enhed 11: Ciscos slutdato mangler (periode kan ikke afgøres)
wb.close()
p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
pmc.save_import(db, 'pmc.xlsx', [{'row_number': n, 'customer': CUST, 'product': 'C9300-48P', 'serial': SERIAL[n], 'instance': INST(n),
                                  'service': 'SNT', 'expiry': END[n].strftime('%d-%m-%Y'), 'owner': 'Bo', 'customer_status': '', 'comment': '',
                                  'opportunity': '100', 'selection': 'Tilvalgt', 'offer': ''} for n in range(1, 11)], {}, {})
renewal.rebuild(db, force=True)

def search(): return renewal.search(db, {'q': 'TESTKUNDE MU'})
def rows(): return {r['instance']: r for r in search()['rows']}
def st(n): return rows()[INST(n)]['customer_status']
def move(ns, target):
    R = rows()
    return baskets.move(db, {'source': 'overview', 'rids': [R[INST(n)]['rid'] for n in ns], 'build': search()['build'], 'target': target, 'confirm': True}, 'Bo')
def quote_file(spec):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet()
    ws.write(1, 1, 'Quote Number'); ws.write(1, 2, 'Q-SYN-75C')
    head = {0: 'Product Number', 1: 'Product Description', 3: 'PAK/Serial Number', 4: 'Instance Number', 5: 'Major/Minor', 9: 'Service Level',
            16: 'Start Date', 17: 'End Date', 18: 'Quantity', 25: 'Extended Net Price', 30: 'End Customer Name', 35: 'Line Type'}
    for col, t in head.items(): ws.write(26, col, t)
    for i, l in enumerate(spec):
        r = 27 + i
        ws.write(r, 0, 'C9300-48P'); ws.write(r, 1, 'Switch (opdigtet)'); ws.write(r, 3, l['serial']); ws.write(r, 4, l['instance'])
        ws.write(r, 5, 'Major'); ws.write(r, 9, 'C4P'); ws.write(r, 16, l['start']); ws.write(r, 17, l['end'])
        ws.write(r, 18, '1'); ws.write(r, 25, '100'); ws.write(r, 30, CUST); ws.write(r, 35, 'RENEW')
    wb.close()
    return b.getvalue()
def L(n, **kw):
    """Tilbudslinje for enhed n (Ciscos dato + 1 dag, som i en rigtig CCWR-eksport) – kw overskriver felter."""
    s = END[n] + D(1)
    base = {'serial': SERIAL[n], 'instance': INST(n), 'start': s.isoformat(), 'end': (s + D(364)).isoformat(), 'product': 'C9300-48P', 'qty': '1',
            'net_usd': '100', 'service': 'C4P', 'major_minor': 'Major'}
    return base | kw
def calc(lines): return [dict(x, excluded=False) for x in app.calculate(lines, '20', '6.9')]
def mid(p, n): return str({x['instance']: x for x in p['groups']['missing']}[INST(n)]['member_id'])
def save_quote(draft, lines, src=None, status='Sendt til kunden', name=CUST, kind='renewal', version=1, deleted=0, basket_id=None, sync=True):
    """Som /api/save: nyt tilbud. Uden src og basket_id er det et tilbud oprettet direkte fra en CCW-R-fil uden kladde."""
    with sqlite3.connect(db) as c:
        c.execute("INSERT INTO quotes(kind,name,draft,version,created,lines,owner,status,dg,fx,currency,language,deleted) "
                  "VALUES(?,?,?,?,?,?,'Bo',?,'20','6.9','DKK','da',?)",
                  (kind, name, draft, version, datetime.datetime.now().isoformat(timespec='seconds'), json.dumps(lines), status, deleted))
        qid = c.execute('SELECT last_insert_rowid()').fetchone()[0]
        if src:
            bid, cid = basket_compare.link_for_save(c, src['compare_id'])
            c.execute('UPDATE quotes SET basket_id=?,basket_compare_id=? WHERE id=?', (bid, cid, qid))
        elif basket_id:
            c.execute('UPDATE quotes SET basket_id=? WHERE id=?', (basket_id, qid))
    if sync and kind == 'renewal' and not deleted:
        quote_sync.sync_saved(db, qid, 'Bo')
    else:
        renewal.quotes_changed(db)
    return qid
def digest():
    """Fingeraftryk af alt, en visning ikke må ændre: tilbud, tilbudskoblinger, perioder, status- og aktivitetslog, kladdelinjer."""
    h = hashlib.sha256()
    with sqlite3.connect(db) as c:
        for t in ('quotes', 'quote_line_sync', 'quote_periods', 'quote_events', 'activity_log', 'pmc_status_events', 'basket_lines', 'basket_compares', 'field_overrides'):
            try: rows_ = c.execute(f'SELECT * FROM {t} ORDER BY 1').fetchall()
            except sqlite3.OperationalError: rows_ = []
            h.update((t + repr(rows_)).encode())
    return h.hexdigest()
def mq(bid):
    d = baskets.detail(db, bid)
    return {x['draft']: x for x in d['matched_quotes']}, d

print('1) Kladder og sammenholdning (dataopsætning):')
A = move([1, 2, 3, 4, 5, 6], {'new': {'name': 'MU kladde A (opdigtet)'}}); AID = A['target_id']
B_ = move([7, 8, 9], {'new': {'name': 'MU kladde B (opdigtet)'}}); BID = B_['target_id']
q0, d0 = mq(AID)
check(q0 == {} and d0['matched_skipped'] == [] and d0['matched_skipped_total'] == 0, 'Uden tilbud: ingen koblede tilbud og ingen sprungne koblinger')
p1 = basket_compare.preview(db, AID, app.compare_file(quote_file([L(1), L(2), L(4), L(5), L(6)]))[0], 'ccwr.xlsx', 'sha-test', 'Q-SYN-75C')
basket_compare.confirm(db, {'token': p1['token'], 'key': p1['key'], 'missing': {mid(p1, 3): {'action': 'decline', 'reason': 'Anden partner'}}, 'extra': {}}, 'Bo')
src = basket_compare.quote_source(db, AID)
check(sorted(x['instance'] for x in src['lines']) == [INST(n) for n in (1, 2, 4, 5, 6)], 'Sammenholdning med linje 3 som foreløbigt fravalgt (mangler i filen)')

print('2) Tilbud fra kladden og tilbud uden kladde:')
q_link = save_quote('KL-C-LINK', calc(src['lines']), src)
q1 = save_quote('KL-C-1', calc([L(1), L(2), L(8)]))
q2 = save_quote('KL-C-2', calc([L(2)]), name='ANDET NAVN (opdigtet) A/S')
q3 = save_quote('KL-C-3', calc([L(10)]))
q4 = save_quote('KL-C-4', calc([L(1)]), kind='ea', sync=False)
q5 = save_quote('KL-C-5', calc([L(1)]), basket_id=BID, sync=False)
q6a = save_quote('KL-C-6', calc([L(3)]), version=1)
q6b = save_quote('KL-C-6', calc([L(4)]), version=2)
q7 = save_quote('KL-C-7', calc([L(1)]), deleted=1)
q8 = save_quote('KL-C-8', calc([L(1, major_minor='Minor', instance='993391', serial='FOCMMIN1'), L(2, line_type='NEW')]))
q9 = save_quote('KL-C-9', calc([L(8, instance='', serial='FOCMDUP1')]))
q10 = save_quote('KL-C-10', calc([L(5)]))
q11 = save_quote('KL-C-11', calc([L(6)]))
q13 = save_quote('KL-C-13', calc([L(1), L(1, instance='', serial=SERIAL[1])]))
with sqlite3.connect(db) as c:   # tilbuddet blev koblet til en TIDLIGERE fornyelse (Cisco har forlænget linjen siden)
    c.execute('UPDATE quote_periods SET period=? WHERE quote_id=?', ((END[5] - D(300)).isoformat(), q10))
renewal.quotes_changed(db)

before = digest()
qa, da = mq(AID)
check(list(qa) == ['KL-C-1', 'KL-C-11', 'KL-C-13', 'KL-C-2', 'KL-C-6'], f'Kladde A: tilbud uden kladde med samme linjer ({list(qa)})')
check(qa['KL-C-1']['lines'] == 2 and qa['KL-C-1']['version'] == 1 and da['matched_basket_lines'] == 6, 'KL-C-1 har 2 af kladdens 6 linjer (1 og 2); linje 8 ligger i en anden kladde')
check(qa['KL-C-2']['lines'] == 1 and qa['KL-C-2']['name'].startswith('ANDET NAVN'), 'Match på nummer, ikke på kundenavn: et tilbud med et andet kundenavn kobles')
check('KL-C-3' not in qa, 'Samme kundenavn, men andre numre (enhed uden for kladden): ingen kobling')
check('KL-C-LINK' not in qa and [x['draft'] for x in da['quotes'] if x['latest']] == ['KL-C-LINK'], 'Tilbud fra kladden vises som hidtil – ikke også som "uden kladde"')
check('KL-C-4' not in qa, 'EA-tilbud kobles ikke')
check('KL-C-5' not in qa, 'Tilbud, der hører til en anden kladde, kobles ikke')
check(qa['KL-C-6']['lines'] == 1 and qa['KL-C-6']['id'] == q6b, 'Kun tilbuddets nyeste version tæller (v2 = linje 4, ikke v1 = linje 3)')
check('KL-C-7' not in qa, 'Tilbud i papirkurven kobles ikke')
check('KL-C-8' not in qa, 'Minor-linjer og NEW-linjer kobles aldrig')
check(qa['KL-C-13']['lines'] == 1, 'Samme enhed både med instans og med serienummer i ét tilbud tælles én gang')
check('KL-C-10' not in qa and any(x['draft'] == 'KL-C-10' and 'tidligere fornyelse' in x['reason'] for x in da['matched_skipped']),
      f"Tilbud for en tidligere fornyelse springes over og vises som sprunget over ({da['matched_skipped']})")
check(da['matched_skipped_total'] == 1, f"Kun den ene usikre kobling er sprunget over på kladde A ({da['matched_skipped_total']})")
qb, db_ = mq(BID)
check(list(qb) == ['KL-C-1'] and qb['KL-C-1']['lines'] == 1, f'Kladde B: samme tilbud vises også her for sin linje 8 ({list(qb)})')
check('KL-C-9' not in qb and db_['matched_skipped_total'] == 2 and all('flere linjer' in x['reason'] for x in db_['matched_skipped']),
      f"Serienummer, der findes på to hovedlinjer, er usikkert og springes over ({db_['matched_skipped']})")
check([x['draft'] for x in db_['quotes']] == ['KL-C-5'], 'Tilbuddet med henvisning til kladde B vises som tilbud fra kladden')
check(digest() == before, 'Visningen er afledt: intet er skrevet til tilbud, perioder, status, log eller kladder')
mq(AID); mq(BID)
check(digest() == before, 'Gentagen visning ændrer stadig intet')

print('3) Booking af tilbud uden kladde berører ikke kladdens foreløbige fravalg:')
check(st(3) == '' and st(6) == '', 'Før booking: linje 3 (foreløbigt fravalgt i kladden) og linje 6 uden status')
d = quote_sync.book(db, q11, 'Bo', ack_overlap=True)
check(d['plan']['to_decline'] == [], f"Planen: tilbuddet uden kladde fravælger intet fra kladden ({d['plan']['to_decline']})")
r = quote_sync.book(db, q11, 'Bo', confirm=True, ack_overlap=True)
check(r['booked_now'] == 1 and r['declined_now'] == 0, f"Booket 1 linje, intet endeligt fravalg ({r['booked_now']}, {r['declined_now']})")
check(st(6) == 'Booket' and st(3) == '', f'Linje 6 er Booket; linje 3 er uændret ({st(6)!r}, {st(3)!r})')
qa2, da2 = mq(AID)
check(qa2['KL-C-11']['booked'] is True and qa2['KL-C-1']['booked'] is False, 'Det bookede tilbud vises som Booket på kladden')
check(basket_compare.close_suggestion(db, AID) is None, 'Koblede tilbud giver ikke et forslag om at afslutte kladden')

print('4) Fjernet linje og fravalgte tilbudslinjer:')
with sqlite3.connect(db) as c:
    m2 = c.execute("SELECT id FROM basket_lines WHERE basket_id=? AND ident LIKE ? AND removed_at=''", (AID, '%' + INST(2) + '%')).fetchone()[0]
baskets.remove(db, {'basket_id': AID, 'member_ids': [m2], 'confirm': True}, 'Bo')
qa3, da3 = mq(AID)
check('KL-C-2' not in qa3 and qa3['KL-C-1']['lines'] == 1 and da3['matched_basket_lines'] == 5,
      f"Fjernet kladdelinje (2) tæller ikke: KL-C-2 forsvinder, KL-C-1 har 1 linje ({list(qa3)})")
q12 = save_quote('KL-C-12', calc([L(4)]))
with sqlite3.connect(db) as c:
    c.row_factory = sqlite3.Row
    row = dict(c.execute('SELECT * FROM quotes WHERE id=?', (q12,)).fetchone())
    lines = json.loads(row['lines']); lines[0]['excluded'] = True
    c.execute('UPDATE quotes SET lines=? WHERE id=?', (json.dumps(lines), q12))
renewal.quotes_changed(db)
qa4, _ = mq(AID)
check(qa4['KL-C-12']['lines'] == 1 and qa4['KL-C-12']['excluded'] == 1, 'En linje, der er fravalgt i tilbuddet, tælles med og markeres som fravalgt i tilbuddet')

print('4b) Perioden kan ikke afgøres (krav: samme fornyelse skal kunne bekræftes):')
q15 = save_quote('KL-C-15', calc([L(6)]))
q16 = save_quote('KL-C-16', calc([L(5)]))
with sqlite3.connect(db) as c:
    c.execute('DELETE FROM quote_periods WHERE quote_id=?', (q15,))                                  # tilbuddets periode mangler
    c.execute('UPDATE quote_periods SET period=? WHERE quote_id=?', ((END[5] + D(300)).isoformat(), q16))   # tilbuddet er til en SENERE fornyelse
renewal.quotes_changed(db)
before4 = digest()
qa7, da7 = mq(AID)
why = {x['draft']: x['reason'] for x in da7['matched_skipped']}
check('KL-C-15' not in qa7 and 'afgøres' in why.get('KL-C-15', ''), f"Manglende tilbudsperiode: tilbuddet springes over med forklaring ({why.get('KL-C-15')})")
check('KL-C-16' not in qa7 and 'senere fornyelse' in why.get('KL-C-16', ''), f"Tilbud til en senere fornyelse springes over ({why.get('KL-C-16')})")
C_ = move([11], {'new': {'name': 'MU kladde C (opdigtet)'}}); CID = C_['target_id']
q14 = save_quote('KL-C-14', calc([L(1, serial='FOCM0011', instance='993311', start='2027-01-01', end='2027-12-31')]))
with sqlite3.connect(db) as c:
    c.execute('UPDATE quote_periods SET period=? WHERE quote_id=?', ((T + D(100)).isoformat(), q14))   # tilbuddets periode kendes, kladdelinjens gør ikke
renewal.quotes_changed(db)
qc, dc = mq(CID)
check(dc['matched_basket_lines'] == 1 and 'KL-C-14' not in qc and any(x['draft'] == 'KL-C-14' and 'afgøres' in x['reason'] for x in dc['matched_skipped']),
      f"Manglende kladdeperiode: tilbuddet springes over med forklaring ({dc['matched_skipped']})")
digest_after = digest()
mq(AID); mq(CID)
check(digest() == digest_after, 'Visningen af usikre perioder skriver stadig intet')

print('5) Arkiveret og lukket kladde:')
with sqlite3.connect(db) as c:
    c.execute('UPDATE quotes SET archived=1 WHERE id=?', (q1,))
renewal.quotes_changed(db)
qa5, _ = mq(AID)
check(qa5['KL-C-1']['archived'] is True, 'Arkiverede tilbud tæller med (som ellers) og markeres som arkiveret')
with sqlite3.connect(db) as c:
    c.execute("UPDATE baskets SET state='closed' WHERE id=?", (AID,))
qa6, da6 = mq(AID)
check(da6['basket']['state'] == 'closed' and 'KL-C-1' in qa6, 'Lukket kladde viser stadig de koblede tilbud (kun visning)')

print()
print('ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
