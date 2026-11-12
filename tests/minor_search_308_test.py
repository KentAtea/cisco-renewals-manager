"""#308 (v1.59.2): minor-linjer vises kun ét sted ved søgning (ejerens krav 1–6, designspec afsnit 2–7 og 13). Kun opdigtede data.

Kontrollerer på serveren (renewal.search/facets/export_xlsx):
- søgningens antal, sider, beløb, dashboard og filterpanel tæller kun hovedlinjer (krav 4),
- en fundet minor-linje står under sin hovedlinje (r['found']), når hovedlinjen er i resultatet – på hovedlinjens side (krav 1),
- ellers i gruppen "hovedlinjen er ikke i resultatet" efter sidste hovedlinje, med hovedlinjens instans/serienummer (krav 2),
- samme kildelinje (rid) står aldrig to gange – heller ikke på tværs af sider/bidder eller ved "Vis minor-linjer" (krav 3, afsnit 13),
- eksporten har kolonnen "Hovedlinje (instansnummer)" lige efter Instansnummer (krav 5),
- minor-linjer kan stadig findes, og intet ændres i databasen (krav 6).
Kør fra repo-roden: python tests/minor_search_308_test.py"""
import os, sys, io, sqlite3, datetime, hashlib
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import ccwr_lines, pmc, renewal

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/minor308.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x):
        os.remove(x)
ccwr_lines.setup(db); pmc.setup(db); renewal.setup(db)
fails = []


def check(ok, msg):
    print(('  OK   ' if ok else '  FEJL ') + msg)
    if not ok:
        fails.append(msg)


HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
T = datetime.date.today()


def d(days):
    return (T + datetime.timedelta(days=days)).strftime('%d-%b-%Y')


def major(i, days, product='C9300-24H-A'):
    return {'Product /Offer Name': product, 'Subscription ID/Contract Number': '9200%d' % i, 'Status': 'ACTIVE', 'End Date': d(days),
            'PAK/Serial Number': 'FOCM%04d' % i, 'Instance Number': str(8000 + i), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
            'End Customer ID': '555', 'End Customer GU': '500', 'End Customer Name': 'TESTKUNDE SIGMA A/S', 'Item Type': 'CHASSIS',
            'Major/Minor': 'Major', 'Quantity': '1'}


def minor(i, parent, product, days=-700):
    return {'Product /Offer Name': product, 'Subscription ID/Contract Number': '', 'Status': 'ACTIVE', 'End Date': d(days),
            'PAK/Serial Number': '', 'Instance Number': str(9000 + i), 'Service SKU': 'CON-SNT-INCL', 'Service Level/Offer Type': '',
            'End Customer ID': '555', 'End Customer GU': '500', 'End Customer Name': 'TESTKUNDE SIGMA A/S', 'Item Type': 'MODULE',
            'Major/Minor': 'Minor', 'Parent Instance Number': parent, 'Quantity': '1'}


def imp(rows, name):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for n, r in enumerate(rows):
        ws.write_row(5 + n, 0, [r.get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), name)
    return ccwr_lines.confirm(db, p['token'], name, '', 'service')


# Tre hovedlinjer, der tæller (FYRR), hver med minor-linjer. 8001 og 8002 har "ZETA" i produktet; 8003's minor-linje 9004 har det også.
imp([major(1, 30, 'ZETA-ISR4331'), minor(1, '8001', 'PWR-C1-1100WAC-P'),
     major(2, 60, 'ZETA-ISR4351'), minor(2, '8002', 'CAB-TA-EU'), minor(3, '8002', 'STACK-T1-50CM'),
     major(3, 90), minor(4, '8003', 'ZETA-NM-8X')], 'svc308.xlsx')
renewal.rebuild(db, force=True)


def snapshot():
    with sqlite3.connect(db) as c:
        rows = c.execute('SELECT rid,customer_status,comment,owner,rule,minor,end_iso FROM renewal_rows ORDER BY rid').fetchall()
        hist = c.execute("SELECT COUNT(*) FROM sqlite_master WHERE name='period_history'").fetchone()[0] and \
            c.execute('SELECT COUNT(*) FROM period_history').fetchone()[0]
    return hashlib.sha256(repr((rows, hist)).encode()).hexdigest()


before = snapshot()
with sqlite3.connect(db) as c:
    RID = {inst: rid for rid, inst in c.execute('SELECT rid,instance FROM renewal_rows')}


def shown(res):
    """Alle rid'er, siden viser: hovedlinjer, minor-linjer under dem og gruppen sidst."""
    out = []
    for r in res['rows']:
        out.append(r['rid'])
        out += [m['rid'] for m in r.get('found') or []]
    out += [m['rid'] for m in res.get('orphans') or []]
    return out


print('A) Uden søgning: kun hovedlinjer, som før')
s = renewal.search(db, {})
check(s['total'] == 3 and all(not r['minor'] for r in s['rows']), 'Tre hovedlinjer, ingen minor-linjer')
check('minor_mode' not in s and 'orphans' not in s, 'Ingen minor-felter uden søgning og uden "Vis minor-linjer"')
base_dash = s['dashboard']['lines']

print('B) Søgning på kunden: minor-linjerne står kun under deres hovedlinje (krav 1, 3, 4)')
s = renewal.search(db, {'q': 'sigma'})
check(s['total'] == 3, f"Antal = 3 hovedlinjer, ikke 7 ({s['total']})")
check(len(s['rows']) == 3 and all(not r['minor'] for r in s['rows']), 'Listens rækker er kun hovedlinjer')
check(s['minor_mode'] == 'search' and s['minor_found'] == 4, f"4 fundne minor-linjer nævnes særskilt ({s.get('minor_found')})")
under = {r['instance']: sorted(m['instance'] for m in r.get('found') or []) for r in s['rows']}
check(under == {'8001': ['9001'], '8002': ['9002', '9003'], '8003': ['9004']}, f'Hver minor-linje står under sin hovedlinje ({under})')
check(s['orphans'] == [] and s['orphans_total'] == 0, 'Ingen minor-linjer i gruppen, når alle hovedlinjer er i resultatet')
ids = shown(s)
check(len(ids) == len(set(ids)) == 7, f'Samme rid står aldrig to gange ({len(ids)} rækker, {len(set(ids))} forskellige)')
check(s['dashboard']['lines'] == 3, f"Nøgletallene øverst tæller kun hovedlinjer ({s['dashboard']['lines']})")
check(all(m.get('status_cat') for r in s['rows'] for m in r.get('found') or []), 'Fundne minor-linjer har status som i dag (samme oplysninger)')
f = renewal.facets(db, {'q': 'sigma'})
check(f['total'] == 3 and sum(f['type'].values()) == 3 and sum(f['cat'].values()) == 3,
      f"Filterpanelet tæller kun hovedlinjer (total {f['total']}, type {sum(f['type'].values())}, status {sum(f['cat'].values())})")
check(f['udl']['exp90'] == 3, f"Udløbet eller inden 90 dage = 3 (ikke 7) ({f['udl']['exp90']})")
check(f['minor'] == 4, f"'Vis minor-linjer' viser antal fundne minor-linjer ved søgning ({f['minor']})")

print('C) Kun en minor-linje findes: den står i gruppen med hovedlinjens instans og serienummer (krav 2, 6)')
s = renewal.search(db, {'q': 'NM-8X'})
check(s['total'] == 0 and s['rows'] == [], 'Ingen hovedlinjer – "Viser 0 linjer"')
check(s['minor_found'] == 1 and s['orphans_total'] == 1 and [o['instance'] for o in s['orphans']] == ['9004'],
      'Minor-linjen kan stadig findes ved søgning og står i gruppen sidst')
o = s['orphans'][0]
check(o['parent_instance'] == '8003' and o['parent_serial'] == 'FOCM0003', f"Hovedlinjens instans og serienummer følger med ({o['parent_instance']}/{o.get('parent_serial')})")
check(s['dashboard']['lines'] == 0, 'Nøgletallene tæller ikke minor-linjen')

print('D) Blandet resultat og sideskift: gruppen følger efter sidste hovedlinje, minor-linjen på hovedlinjens side')
s = renewal.search(db, {'q': 'zeta'})
check(s['total'] == 2 and {r['instance'] for r in s['rows']} == {'8001', '8002'}, 'To hovedlinjer med ZETA i produktet')
check([o['instance'] for o in s['orphans']] == ['9004'] and all(not r.get('found') for r in s['rows']),
      'ZETA-minor-linjen under 8003 (ikke i resultatet) står i gruppen – ingen andre minor-linjer er fundet')
p1 = renewal.search(db, {'q': 'zeta', 'limit': '100', 'offset': '0'})
check(p1['orphans_total'] == 1, 'Gruppens antal er kendt på alle sider')
# sideskift med 1 linje pr. side (serveren tager 100/500/1.000 – her kaldes den indre regel direkte med en lille side)
with renewal._connect(db) as c:
    a = renewal._prep(c, {'q': 'sigma'})
    clause, params, _ = renewal._list_clause(c, a, db)
    lclause = f'({clause}) AND minor=0'
    order = "end_iso='', end_iso, customer, product, rid"
    pages = []
    for off in range(3):
        rows = [dict(r) for r in c.execute(f'SELECT * FROM renewal_rows WHERE {lclause} ORDER BY {order} LIMIT 1 OFFSET {off}', params)]
        pm = renewal._place_minors(c, clause, params, lclause, order, rows, off, 3)
        pages.append((rows, pm))
for i, (rows, pm) in enumerate(pages):
    for m in pm['found']:
        check(m['_main'] == rows[0]['rid'], f"Side {i + 1}: minor-linjen {m['instance']} står på hovedlinjens side ({rows[0]['instance']})")
    check(pm['last'] == (i == 2), f"Side {i + 1}: {'sidste' if i == 2 else 'ikke sidste'} side")
allr = [r['rid'] for rows, pm in pages for r in rows + pm['found'] + pm['orphans']]
check(len(allr) == len(set(allr)) == 7, f'Over alle sider står hver kildelinje præcis én gang ({len(allr)}/{len(set(allr))})')
with renewal._connect(db) as c:
    a = renewal._prep(c, {'q': 'zeta'})
    clause, params, _ = renewal._list_clause(c, a, db)
    lclause = f'({clause}) AND minor=0'
    p_first = renewal._place_minors(c, clause, params, lclause, order, [dict(c.execute(f'SELECT * FROM renewal_rows WHERE {lclause} ORDER BY {order} LIMIT 1', params).fetchone())], 0, 2)
    p_last = renewal._place_minors(c, clause, params, lclause, order, [dict(c.execute(f'SELECT * FROM renewal_rows WHERE {lclause} ORDER BY {order} LIMIT 1 OFFSET 1', params).fetchone())], 1, 2)
check(p_first['orphans'] == [] and p_first['orphans_total'] == 1, 'Første side: gruppen sendes ikke endnu (antallet kendes)')
check([x['instance'] for x in p_last['orphans']] == ['9004'], 'Sidste side/bid: gruppen sendes efter sidste hovedlinje')

print('E) "Vis minor-linjer" uden søgning (afsnit 13): samme grundregel, intet søgemærke')
s = renewal.search(db, {'view': 'all', 'minor': 'show'})
check(s['minor_mode'] == 'show' and s['total'] == 3, f"Sider følger hovedlinjerne ({s['total']})")
ids = shown(s)
check(len(ids) == len(set(ids)) == 7, 'Hver minor-linje står én gang – under sin hovedlinje')
check(s['vcounts'] == renewal.search(db, {})['vcounts'], 'Fanernes og kortenes tal er uændrede')

print('F) Udfoldning (＋) er uændret')
s = renewal.search(db, {'parent': '8002'})
check(s['total'] == 2 and sorted(r['instance'] for r in s['rows']) == ['9002', '9003'] and 'minor_mode' not in s, '＋ henter hovedlinjens minor-linjer som før')

print('G) Eksport: kolonnen "Hovedlinje (instansnummer)" (krav 5)')
wb = openpyxl.load_workbook(io.BytesIO(renewal.export_xlsx(db, {'q': 'sigma'})), read_only=True)
er = list(wb.active.iter_rows(values_only=True))
head = list(er[0])
check(head.index('Hovedlinje (instansnummer)') == head.index('Instansnummer') + 1, 'Kolonnen står lige efter Instansnummer')
col, ic = head.index('Hovedlinje (instansnummer)'), head.index('Instansnummer')
vals = {r[ic]: r[col] for r in er[1:]}
check(len(er) - 1 == 7, f'Samme rækker som før (7 ved søgning – {len(er) - 1})')
check(vals.get('9002') == '8002' and vals.get('9004') == '8003' and not vals.get('8001'), 'Minor-linjer har hovedlinjens instansnummer – hovedlinjer er tomme')
er0 = list(openpyxl.load_workbook(io.BytesIO(renewal.export_xlsx(db, {})), read_only=True).active.iter_rows(values_only=True))
check(len(er0) - 1 == 3 and all(r[col] in (None, '') for r in er0[1:]), 'Uden søgning: kun hovedlinjer med tom kolonne')

print('H) Intet ændres (krav 6)')
check(snapshot() == before, 'Status, kommentar, ansvarlig, regel, minor og perioder er uændrede efter søgning og udfoldning')
check(renewal.search(db, {})['dashboard']['lines'] == base_dash, 'Dashboardet uden søgning er uændret')

print()
print('ALLE TESTS BESTÅET' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
