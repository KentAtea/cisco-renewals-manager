"""#175: hastighed i Cisco Service, Cisco Licenser og Cisco Subscriptions ved teamets datamængde – åbning, søgning,
alle kolonnefiltre (også filterværdierne, "Henter værdier"), Kunde-filteret, sortering, sidevisning og Kundekartotekets
afgrænsning. Hver handling tages tid på, og resultatet gemmes, så to kørsler (fx før og efter en rettelse) kan sammenlignes.

Kør fra repo-roden:
  python tests/ccwr_speed_test.py                 lille kørsel (60.000 linjer, egen database i tdb/) med tidsgrænser
  python tests/ccwr_speed_test.py 800000          teamets størrelse (bygger ca. 4 GB i tdb/ – tager nogle minutter)
Måling på en eksisterende opdigtet database og/eller en anden kodemappe (før/efter):
  python tests/ccwr_speed_test.py --db <sti> --code <kodemappe> --out <resultat.json>
  python tests/ccwr_speed_test.py --compare <før.json> <efter.json>
Sammenligningen (--compare) skelner mellem "helt ens", "samme linjer og værdier – kun anden rækkefølge mellem linjer med ens
sorteringsværdier" og "ændret". Den anden gruppe kræver samme sorteringsværdier i samme rækkefølge OG samme linjer (identitet og
alle værdier) i hver gruppe af ens linjer; en gruppe ved sidens kant sammenlignes som hele gruppen i databasen (review AFL-179-2).
Resultatfiler fra før denne rettelse kan derfor ikke sammenlignes med nye – mål begge sider igen.
Kun opdigtede data (tests/ccwr_speed_data.py)."""
import os, sys, json, time, hashlib, argparse

ap = argparse.ArgumentParser()
ap.add_argument('n', nargs='?', type=int, default=60000)
ap.add_argument('--db'); ap.add_argument('--code', default='.'); ap.add_argument('--out')
ap.add_argument('--compare', nargs=2)
ap.add_argument('--limit', type=float, default=None, help='tidsgrænse pr. handling i sekunder (standard: 3 ved lille kørsel)')
a = ap.parse_args()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

if a.compare:
    A, B = (json.load(open(p, encoding='utf-8')) for p in a.compare)
    same = diff = ties = 0
    print(f'{"handling":58} {"før":>9} {"efter":>9}')
    for k in A['ops']:
        x, y = A['ops'][k], B['ops'].get(k)
        if not y: print('  mangler i efter:', k); diff += 1; continue
        ok = x['hash'] == y['hash']
        tie = not ok and x.get('khash') and x.get('khash') == y.get('khash')   # kun rækkefølgen mellem linjer med ens sorteringsværdier
        same += ok; ties += bool(tie); diff += not ok and not tie
        print(f'{k[:58]:58} {x["s"]:8.2f}s {y["s"]:8.2f}s {"" if ok else "  ens værdier – anden rækkefølge mellem ens linjer" if tie else "  RESULTAT ÆNDRET"}')
    print(f'\nSamlet tid: før {sum(v["s"] for v in A["ops"].values()):.1f} s · efter {sum(v["s"] for v in B["ops"].values()):.1f} s')
    print(f'Resultater: {same} helt ens · {ties} samme linjer og værdier, kun rækkefølgen mellem linjer med ens sorteringsværdier · {diff} ændret')
    sys.exit(1 if diff else 0)

sys.path.insert(0, os.path.abspath(a.code))
sys.path.insert(1, os.path.abspath('.'))
import ccwr_lines
if os.path.abspath(os.path.dirname(ccwr_lines.__file__)) != os.path.abspath(a.code):
    sys.exit('Forkert kodemappe')
import ccwr_speed_data
# Linjerne, som visningen viser dem (ccwr_lines.display). Kode fra før #175 (main ved før-målingen) har ikke funktionen; da bruges
# en kopi af den samme regel, som search() dér brugte (Excel-tal i datoer -> læsbar dato, x = ekstra Cisco-kolonner, #174).
import re as _re
DISPLAY_COLS = getattr(ccwr_lines, 'DISPLAY_COLS', ['line_key', 'category', *ccwr_lines.COLS, 'in_latest', 'last_seen', 'end_date_iso',
                                                    'last_date_of_support_iso', 'raw'])
def _display_old(r):
    for f in ccwr_lines.DATE_FIELDS:
        v = str(r.get(f) or '').strip()
        if _re.fullmatch(r'\d+(\.\d+)?', v):
            iso = ccwr_lines.iso_date(v)
            if iso:
                r[f] = iso[8:10] + '-' + iso[5:7] + '-' + iso[:4]
    r['x'] = ccwr_lines._extra(r.pop('raw', None))
    return r
display = getattr(ccwr_lines, 'display', _display_old)

db = os.path.abspath(a.db) if a.db else None
if not db:
    os.makedirs('tdb', exist_ok=True)
    db = os.path.abspath('tdb/ccwr_speed.db')
    print(f'Opbygning: {a.n:,} opdigtede service-linjer'.replace(',', '.'), flush=True)
    ccwr_speed_data.build(db, a.n, max(1000, a.n // 13), max(500, a.n // 40))
ccwr_lines.setup(db)   # som ved programstart (eventuelle nye indeks oprettes her)
limit = a.limit if a.limit is not None else (3.0 if a.n <= 100_000 and not a.db else None)

ops = {}
def sortkey(row, col):
    # sorteringsværdierne for en linje: den valgte kolonne (eller slutdato), derefter kunde og produkt
    e = ccwr_lines.CF_EXPR.get(col, 'end_date_iso')
    v = row.get(e) if e in row else (row.get('product_sub_type') or row.get('service_level') if col == 'licence_type' else None)
    return [str(v or '').strip(), str(row.get('end_customer_name') or ''), str(row.get('product') or '')]
def canon(x):
    return json.dumps(x, sort_keys=True, default=str, ensure_ascii=False)
def whole_group(args, col, k, page_rows):
    """Hele gruppen af linjer med sorteringsværdierne k (samme filter som visningen), slået op i databasen. Bruges for grupper ved
    sidens start og slut, der kan fortsætte på nabosiden: hvilke af dem der står på netop denne side, afhænger af rækkefølgen
    mellem ens linjer. Gruppen gives som antal og en hash af alle linjerne, som visningen viser dem (identitet og alle viste
    værdier, også de ekstra Cisco-kolonner x og datoerne efter visningens omregning – ccwr_lines.display), og det kontrolleres, at
    hver af sidens linjer er præcis sådan en linje (review AFL-179-5)."""
    import sqlite3
    clause, params = ccwr_lines._where(args, args['category'])
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        ccwr_lines._register(c)
        cand = [display(dict(x)) for x in c.execute(
            f"SELECT {','.join(DISPLAY_COLS)} FROM ccwr_lines WHERE {clause} AND COALESCE(end_customer_name,'')=? "
            "AND COALESCE(product,'')=?", params + [k[1], k[2]])]
    members = {m['line_key']: m for m in cand if sortkey(m, col) == k}   # sorteringsværdierne af de samme viste felter som sidens
    fits = all(x.get('line_key') in members and canon(x) == canon(members[x['line_key']]) for x in page_rows)
    return [len(members), hashlib.sha256(canon(sorted(members.values(), key=lambda m: m['line_key'])).encode()).hexdigest(), fits]
def tie_groups(args, r, col):
    """Siden som grupper af linjer med ens sorteringsværdier, i rækkefølge. En gruppe inde på siden sammenlignes med alle sine
    linjer (identitet og alle værdier) uafhængigt af den indbyrdes rækkefølge. En gruppe ved sidens start eller slut, der kan
    fortsætte på nabosiden, sammenlignes som hele gruppen i databasen (whole_group) og antallet af dens linjer på siden."""
    rows, out, i = r['rows'], [], 0
    while i < len(rows):
        k, j = sortkey(rows[i], col), i
        while j < len(rows) and sortkey(rows[j], col) == k:
            j += 1
        grp = rows[i:j]
        if (i == 0 and r['offset'] > 0) or (j == len(rows) and r['offset'] + len(rows) < r['total']):
            out.append([k, len(grp), whole_group(args, col, k, grp)])
        else:
            out.append([k, sorted(canon(x) for x in grp)])
        i = j
    return out
def run(name, fn, col=None):
    ccwr_lines._STATS.clear()   # som første visning efter en import: intet er husket
    t = time.perf_counter(); r = fn(); s = time.perf_counter() - t
    khash = None
    if isinstance(r, dict) and 'rows' in r:   # søgning: linjer i rækkefølge, antal og tallene
        base = {'total': r['total'], 'stats': r['stats'], 'statuses': r['statuses'], 'levels': r['levels'], 'subtypes': r['subtypes'],
                'raw_cols': r.get('raw_cols')}
        key = dict(base, keys=[x['line_key'] for x in r['rows']], rows=r['rows'])
        # samme antal og tal, samme sorteringsværdier i samme rækkefølge side for side, og samme linjer (identitet og alle
        # værdier) – kun rækkefølgen mellem linjer med ens sorteringsværdier må være anderledes (review AFL-179-2)
        khash = hashlib.sha256(canon(dict(base, sortkeys=[sortkey(x, col) for x in r['rows']],
                                          groups=tie_groups(fn.args, r, col))).encode()).hexdigest()
    else:
        key = r
    h = hashlib.sha256(canon(key).encode()).hexdigest()
    ops[name] = {'s': round(s, 3), 'hash': h, 'khash': khash}
    print(f'  {s:7.2f}s  {name}', flush=True)
    if limit:
        check(s <= limit, f'{name}: {s:.2f} s (grænse {limit} s)')
    return r

def S(**k):
    f = lambda: ccwr_lines.search(db, k)
    f.args = k
    return f
V = lambda **k: (lambda: ccwr_lines.column_values(db, k))
print('Måling:', db, flush=True)
# Som programmet gør i baggrunden ved opstart og efter en import: listen over Ciscos ekstra kolonner findes på forhånd
for cat in ('service', 'license', 'subscription'):
    t = time.perf_counter(); ccwr_lines.raw_headings(db, cat)
    print(f'  {time.perf_counter() - t:7.2f}s  {cat}: ekstra Cisco-kolonner (baggrund ved opstart – ikke en del af visningen)', flush=True)
first = None
for cat in ('service', 'license', 'subscription'):
    r = run(f'{cat}: åbning (side 1)', S(category=cat))
    if cat == 'service':
        first = r
    run(f'{cat}: side 2', S(category=cat, offset='50'))
    run(f'{cat}: sidste side', S(category=cat, offset=str(max(0, (r['total'] - 1) // 50 * 50))))
    run(f'{cat}: søg kundenavn', S(category=cat, q='TESTKUNDE ALFA 01'))
    run(f'{cat}: søg serie/instans', S(category=cat, q='10000000123'))
    run(f'{cat}: alle linjer', S(category=cat, stale='all'))
    run(f'{cat}: udløber inden 90 dage', S(category=cat, expiry='90'))
    for col in ccwr_lines.CF_EXPR:
        run(f'{cat}: filterværdier {col}', V(category=cat, col=col))
        if cat == 'service' or col in ('customer', 'end', 'status', 'contract'):
            run(f'{cat}: sortér {col} ↑', S(category=cat, sort=col, dir='asc'), col)
            run(f'{cat}: sortér {col} ↓', S(category=cat, sort=col, dir='desc'), col)
    run(f'{cat}: filterværdier customer, søg "alfa"', V(category=cat, col='customer', search='alfa'))
    run(f'{cat}: filterværdier customer, med statusfilter', V(category=cat, col='customer', cf=json.dumps({'status': {'in': ['ACTIVE']}})))
    run(f'{cat}: filterværdier status, med kundefilter', V(category=cat, col='status', cf=json.dumps({'customer': {'contains': 'alfa 00'}})))
    names = [v['v'] for v in ccwr_lines.column_values(db, {'category': cat, 'col': 'customer', 'search': 'beta 02'})['values']][:3]
    run(f'{cat}: kundefilter (3 kunder)', S(category=cat, cf=json.dumps({'customer': {'in': names}})))
    run(f'{cat}: kundefilter indeholder', S(category=cat, cf=json.dumps({'customer': {'contains': 'gamma 03'}})))
    run(f'{cat}: alle undtagen én status', S(category=cat, cf=json.dumps({'status': {'out': ['EXPIRED']}})))
    ids = sorted({x['end_customer_id'] for x in r['rows']})[:3]
    run(f'{cat}: Kundekartotek (3 selskaber)', S(category=cat, _scope={'ids': ids, 'names': []}))
    run(f'{cat}: Kundekartotek filterværdier', V(category=cat, col='status', _scope={'ids': ids, 'names': []}))
print(f'\nSamlet: {sum(v["s"] for v in ops.values()):.1f} s for {len(ops)} handlinger')

if not a.db:
    # Resultat-lighed: filterværdier, antal og sortering kontrolleres mod en uafhængig beregning i Python over alle linjer
    # (samme regler: trimmet værdi, tom værdi sidst, store/små bogstaver ens). Kun ved den lille kørsel (egen database).
    import sqlite3, collections
    print('\nResultat-lighed (uafhængig beregning):', flush=True)
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        every = [dict(r) for r in c.execute('SELECT * FROM ccwr_lines')]
    by_key = {r['line_key']: r for r in every}   # de viste linjer har ikke alle felter – slå dem op i den fulde række
    for cat in ('service', 'license'):
        mine = [r for r in every if r['category'] == cat and r['in_latest'] == 1]
        val = lambda r, col: str(r[ccwr_lines.CF_EXPR[col]] if ccwr_lines.CF_EXPR[col] in r else
                                 (r['product_sub_type'] or r['service_level'] if col == 'licence_type' else '') or '').strip()
        bad = []
        for col in ccwr_lines.CF_EXPR:
            cnt = collections.Counter(val(r, col) for r in mine)
            ref = sorted(cnt.items(), key=lambda kv: (kv[0] == '', kv[0].casefold()))
            got = ccwr_lines.column_values(db, {'category': cat, 'col': col})
            if [(v['v'], v['n']) for v in got['values']] != ref[:1000] or got['distinct'] != len(ref) or got['more'] != (len(ref) > 1000):
                bad.append(col)
        check(not bad, f'{cat}: filterværdier og antal for alle {len(ccwr_lines.CF_EXPR)} kolonner = uafhængig beregning {bad}')
        d = ccwr_lines.search(db, {'category': cat})
        check(d['total'] == len(mine), f'{cat}: antal linjer = {len(mine)}')
        bad = []
        for col in ('customer', 'serial', 'end', 'status', 'quantity', 'ship_date'):
            if cat == 'license' and col == 'serial':
                continue
            for direction in ('asc', 'desc'):
                key = lambda r: (val(r, col) == '', (float(val(r, col).replace(',', '.') or 0) if col in ccwr_lines.CF_NUMERIC else val(r, col).casefold()))
                ref = sorted(mine, key=key, reverse=False)
                if direction == 'desc':   # tomme værdier står altid sidst
                    ref = sorted([r for r in mine if val(r, col)], key=key, reverse=True) + [r for r in mine if not val(r, col)]
                for off in (0, 50, (len(mine) - 1) // 50 * 50):
                    page = ccwr_lines.search(db, {'category': cat, 'sort': col, 'dir': direction, 'offset': str(off)})['rows']
                    want = [key(r) for r in ref[off:off + 50]]
                    if [key(by_key[r['line_key']]) for r in page] != want:
                        bad.append(f'{col} {direction} {off}')
        check(not bad, f'{cat}: sortering og sideskift følger samme rækkefølge {bad}')
        q = 'alfa 00'
        d = ccwr_lines.search(db, {'category': cat, 'q': q})
        check(d['total'] == sum(1 for r in mine if any(q in str(r[k] or '').lower() for k in ('end_customer_name', 'end_customer_gu_name', 'product', 'description',
              'serial', 'instance', 'contract_id', 'po_number', 'smart_account', 'service_level', 'product_sub_type'))), f'{cat}: søgning "{q}" giver samme antal')
    # Sammenligningen selv (review AFL-179-2): en anden rækkefølge mellem ens linjer giver "ens værdier", men en udskiftet linje
    # eller en ændret værdi i en gruppe med ens sorteringsværdier giver "ændret" – også ved sidens kant
    import copy
    print('\nSammenligningens kontrol af ens sorteringsværdier:', flush=True)
    def kh(args, r, col):
        return canon([[sortkey(x, col) for x in r['rows']], tie_groups(dict(args, category='service'), r, col)])
    args = {'category': 'service', 'sort': 'status', 'dir': 'asc', 'offset': '50'}
    r0 = ccwr_lines.search(db, args)
    keys = [sortkey(x, 'status') for x in r0['rows']]
    inner = next(i for i in range(1, len(keys) - 2) if keys[i] == keys[i + 1] and keys[i] != keys[0] and keys[i] != keys[-1])
    other = next(x for x in ccwr_lines.search(db, dict(args, offset='5000'))['rows'] if sortkey(x, 'status') != keys[inner])
    def mutated(fn):
        r = copy.deepcopy(r0); fn(r['rows']); return kh(args, r, 'status')
    def swap(rows): rows[inner], rows[inner + 1] = rows[inner + 1], rows[inner]
    check(mutated(swap) == kh(args, r0, 'status'), 'To ens linjer i omvendt rækkefølge: samme linjer og værdier (ingen falsk forskel)')
    def other_key(rows): rows[inner]['line_key'] = other['line_key']
    check(mutated(other_key) != kh(args, r0, 'status'), 'En anden linje (line_key) med samme sorteringsværdier: ændret')
    def other_value(rows): rows[inner]['po_number'] = str(rows[inner]['po_number'] or '') + '-ændret'
    check(mutated(other_value) != kh(args, r0, 'status'), 'Samme linje med en anden værdi (PO): ændret')
    def edge_key(rows): rows[0]['line_key'] = other['line_key']
    check(mutated(edge_key) != kh(args, r0, 'status'), 'En anden linje i gruppen ved sidens start (kan fortsætte på forrige side): ændret')
    def edge_value(rows): rows[-1]['po_number'] = str(rows[-1]['po_number'] or '') + '-ændret'
    check(mutated(edge_value) != kh(args, r0, 'status'), 'En anden værdi i gruppen ved sidens slut (kan fortsætte på næste side): ændret')
    # Review AFL-179-5: viste værdier, der ikke er et felt i databasen – de ekstra Cisco-kolonner (x) og omregnede datoer
    first_x = next(h for h in r0['rows'][0]['x'])
    def edge_x(rows): rows[0]['x'][first_x] = str(rows[0]['x'][first_x]) + '-ændret'
    check(mutated(edge_x) != kh(args, r0, 'status'), f'En anden værdi i en ekstra Cisco-kolonne ({first_x}) ved sidens start: ændret')
    def edge_x_gone(rows): rows[-1]['x'].pop(next(iter(rows[-1]['x'])))
    check(mutated(edge_x_gone) != kh(args, r0, 'status'), 'En manglende ekstra Cisco-kolonne ved sidens slut: ændret')
    def edge_date(rows): rows[0]['ship_date'] = '01-01-1999'
    check(mutated(edge_date) != kh(args, r0, 'status'), 'En anden vist dato (Ship Date) ved sidens start: ændret')
    def edge_end(rows): rows[-1]['end_date'] = '31-12-2099'
    check(mutated(edge_end) != kh(args, r0, 'status'), 'En anden vist slutdato ved sidens slut: ændret')
    # En linje med en dato gemt som Excel-tal vises omregnet; gruppen ved kanten bruger samme omregning (ingen falsk forskel)
    with sqlite3.connect(db) as c:
        lk = r0['rows'][0]['line_key']
        old = c.execute('SELECT ship_date FROM ccwr_lines WHERE line_key=?', (lk,)).fetchone()[0]
        c.execute("UPDATE ccwr_lines SET ship_date='45000' WHERE line_key=?", (lk,))
    try:
        r1 = ccwr_lines.search(db, args)
        shown = next(x['ship_date'] for x in r1['rows'] if x['line_key'] == lk)
        check(shown == '15-03-2023' and json.loads(kh(args, r1, 'status'))[1][0][2][2] is True,
              f'Excel-tal i en dato vises omregnet ({shown}), og gruppen ved sidens kant genkender den viste værdi')
    finally:
        with sqlite3.connect(db) as c:
            c.execute('UPDATE ccwr_lines SET ship_date=? WHERE line_key=?', (old, lk))
if a.out:
    json.dump({'db': db, 'code': os.path.abspath(a.code), 'ops': ops}, open(a.out, 'w', encoding='utf-8'), indent=1)
    print('Gemt:', a.out)
if limit:
    print()
    if fails: print(f'{len(fails)} FEJL'); sys.exit(1)
    print('Alle kontroller bestået.')
