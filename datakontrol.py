"""Datakontrol (#208, v1.46.0, ejerens beslutninger 01-11-2026): viser, hvor dataene ser mærkelige ud. Kun aflæsning.

Siden ændrer, retter, sletter eller sammenlægger intet, og den har ingen egne forretningsregler:
* Cisco-linjerne er dem, Cisco-visningerne viser (`ccwr_lines`, kategorien og "i seneste eksport").
* Ciscos rækker for næste periode (#204) parres med den fælles regel `renewal._pair_periods`, så en fornyet linje (ACTIVE +
  SIGNED med samme kontrakt og instans) ikke ses som en dublet – den er én linje i overblikket.
* PMC-koblingen (kontrol 3) og "Kun i PMC" (kontrol 4) læses af det færdige Fornyelsesoverblik (`renewal_rows`), som bygges
  med #207-reglen (`navstate.serial_fallback_ok`).

Kontrollerne (første version: 1, 2, 3, 4 og 6 – kontrol 5 er udsat):
1. Samme instans flere gange i Ciscos seneste eksport (pr. visning: Service, Licenser, Subscriptions).
2. Samme serienummer/PAK med flere instansnumre i Ciscos seneste eksport (Service, Licenser).
3. Én PMC-række koblet til flere Cisco-linjer i Fornyelsesoverblikket.
4. Linjer "Forsvundet hos Cisco" (før #260: "Ikke i seneste eksport") (Service, Licenser), heraf dem, der skal afklares i
   Fornyelsesoverblikket (#260), og PMC-rækker "Kun i PMC".
6. Den seneste import blev brugt som komplet eksport, men kunder fra den forrige import mangler: deres linjer er nu markeret
   "Forsvundet hos Cisco".
Minor-linjer er ikke med i kontrol 1 og 2: de er ikke linjer i overblikket og tælles ikke selv (beslutning 14).

Et tal på siden er altid antallet i listen, man klikker sig ind til: listen afgrænses med `restriction()`, som bruger præcis
de samme linjer (rowid/id) eller den samme betingelse som optællingen. CCW-R-forhåndsvisningen (`preview()`) bruger de samme
funktioner på filens linjer, så advarslen for kontrol 1 og 6 giver samme tal som siden efter importen.
"""
import datetime
import json
import os
import sqlite3
import threading

import ccwr_lines
import history
import renewal

CHECKS = (1, 2, 3, 4, 6)
CISCO_CATS = ('service', 'license', 'subscription')
VIEW_LABEL = {'service': 'Cisco Service', 'license': 'Cisco Licenser', 'subscription': 'Cisco Subscriptions'}
VIEW_FUNC = {'service': 'renewal', 'license': 'renewal', 'subscription': 'subs'}   # som PANEL_FUNC i index.html
CAT_SHORT = {'service': 'Service', 'license': 'Licenser', 'subscription': 'Subscriptions'}
SHOW = 50   # så mange linjer/kunder vises i forhåndsvisningens advarsel; antallet er altid det fulde

NUM = renewal.SQL_NUM   # samme nummerregel som overblikket og Ciscos rå data (indekserne ccwr_instn_idx / ccwr_sern_idx)
INST = NUM.format('instance')
SER = NUM.format('serial')
NOT_MINOR = "lower(trim(COALESCE(major_minor,''))) NOT LIKE 'minor%'"


def _minor(v):
    return str(v or '').strip().casefold().startswith('minor')


# ---------------------------------------------------------------- kontrol 1 og 2 (fælles for siden og forhåndsvisningen)

def _overview_rows(c, rows, category):
    """De rækker, der er linjer i overblikket: Ciscos SIGNED-række for næste periode (#204) er ikke en linje for sig selv.
    rows: dicts med rid, line_key, instance, serial, product, contract, status, end, start. Kun service/licenser parres
    (som i overblikket)."""
    if category not in ('service', 'license'):
        return rows
    probe = [{'src': 'cisco', 'minor': 0, 'contract': r['contract'] or '', 'instance': r['instance'] or '', 'end_iso': r['end'] or '',
              'category': category, 'cisco_status': r['status'] or '', '_start': r['start'] or '', 'line_key': r['line_key'] or '',
              'service_level': r.get('service_level') or '',   # #257: parring på ny kontrakt bruger serviceniveauet
              'ident': history.ident(r['instance'], r['serial'], r['product']), '_row': r} for r in rows]
    kept = renewal._pair_periods(c, probe, links=False)[0]   # kun aflæsning – den fælles regel fra #204 (#257 del 2: uændret)
    return [p['_row'] for p in kept]


def _dup_instances(c, rows, category):
    """Kontrol 1: rækkerne i grupper med samme instansnummer, hvor mindst 2 er linjer i overblikket."""
    groups = {}
    for r in rows:   # rows er allerede linjer i overblikket (_check12)
        groups.setdefault(r['k'], []).append(r)
    out = [r for g in groups.values() if len(g) > 1 for r in g]
    return out, sum(1 for g in groups.values() if len(g) > 1)


def _dup_serials(c, rows, category):
    """Kontrol 2: rækkerne i grupper med samme serienummer og mindst 2 forskellige instansnumre (efter #204-parringen)."""
    groups = {}
    for r in rows:   # rows er allerede linjer i overblikket (_check12)
        groups.setdefault(r['k'], []).append(r)
    hit = [g for g in groups.values() if len({r['ik'] for r in g}) > 1]
    return [r for g in hit for r in g], len(hit)


_COLS = ('rid', 'line_key', 'instance', 'serial', 'product', 'contract', 'status', 'end', 'start', 'customer', 'service_level', 'k', 'ik')


def _select(src, key, group_sql, where_extra=''):
    """SQL for kandidaterne til kontrol 1/2 fra en kilde (tabel eller underforespørgsel med kolonnerne fra _COLS-navnene)."""
    return (f"SELECT rid,line_key,instance,serial,product,contract,status,end,start,customer,service_level,{key} AS k,{INST} AS ik FROM {src} "
            f"WHERE {where_extra}{key} IN ({group_sql})")


def _lines_src(category):
    """Cisco-visningens linjer i seneste eksport (kun hovedlinjer med instansnummer). Læser det smalle indeks (#175)."""
    return ("(SELECT rowid AS rid,line_key,instance,serial,product,contract_id AS contract,status,end_date_iso AS end,"
            "start_date_iso AS start,end_customer_name AS customer,COALESCE(service_level,'') AS service_level FROM ccwr_lines "
            "WHERE category IS NOT NULL AND category=? "
            f"AND in_latest=1 AND {NOT_MINOR} AND {INST}<>'')"), [category]


def _candidates(c, src, sp, check):
    if check == 1:
        sql = _select(src, INST, f'SELECT {INST} FROM {src} GROUP BY 1 HAVING COUNT(*)>1')
        return [dict(zip(_COLS, r)) for r in c.execute(sql, sp + sp)]
    sql = _select(src, SER, f"SELECT {SER} FROM {src} WHERE {SER}<>'' GROUP BY 1 HAVING COUNT(DISTINCT {INST})>1")
    return [dict(zip(_COLS, r)) for r in c.execute(sql, sp + sp)]


def _check12(c, src, sp, category, check):
    """Review AFL-212-2 fund 1: parringen (#204) sker på hele grundlaget – kandidaterne plus de øvrige rækker med samme
    instansnummer (fx ACTIVE-rækken til en SIGNED-kandidat med et andet serienummer). Derefter grupperes kun kandidater, der
    er linjer i overblikket."""
    rows = _candidates(c, src, sp, check)
    if category in ('service', 'license') and rows:
        extra = []
        if check == 2:   # kontrol 1 grupperer på instansnummeret, så alle rækker med samme instans er allerede kandidater
            have = {r['rid'] for r in rows}
            sql = (f"SELECT rid,line_key,instance,serial,product,contract,status,end,start,customer,service_level,'' AS k,{INST} AS ik FROM {src} "
                   f"WHERE {INST} IN (SELECT value FROM json_each(?))")
            extra = [x for x in (dict(zip(_COLS, r)) for r in c.execute(sql, sp + [json.dumps(sorted({r['ik'] for r in rows}))]))
                     if x['rid'] not in have]
        kept = {r['rid'] for r in _overview_rows(c, rows + extra, category)}
        rows = [r for r in rows if r['rid'] in kept]
    return (_dup_instances if check == 1 else _dup_serials)(c, rows, category)


# ---------------------------------------------------------------- kontrol 6

def _imports_with(c, category):
    """Id'er på de importer, der indeholdt kategorien, nyeste først (samme opslag som ccwr_lines.sources)."""
    return [r[0] for r in c.execute('SELECT id FROM ccwr_imports WHERE counts LIKE ? ORDER BY id DESC LIMIT 2', (f'%"{category}"%',))]


def _last_full(c, category):
    """Den seneste import, der blev brugt som KOMPLET eksport af kategorien og markerede linjer "Ikke i seneste eksport".
    Review AFL-212-4 fund A: afgøres ud fra importens egen dokumentation – kun en komplet import skriver forsvundne linjer
    ('gone') i ccwr_history (history.record kaldes med de komplette kategorier, ccwr_lines.confirm). Partielle importer
    skriver aldrig 'gone' og flytter derfor ikke fundet, uanset hvor mange der kommer. En komplet import, hvor intet forsvandt,
    afløser ikke et tidligere fund: dets linjer mangler stadig i seneste eksport. Kun aflæsning (ingen ny lagring)."""
    if not _table(c, 'ccwr_history'):
        return None
    return c.execute("SELECT MAX(import_id) FROM ccwr_history WHERE category=? AND field='gone'", (category,)).fetchone()[0]


def _k6_sql(c, category):
    """Betingelsen for kontrol 6 i en Cisco-visning: hovedlinjer, som den seneste komplette import markerede "Ikke i seneste
    eksport" (importens egen historik: ccwr_history 'gone', history.record), fordi hele kunden mangler i importen. Linjen kan
    være set sidst i en hvilken som helst tidligere import – også bevaret ved en partiel import. (None, [], import) uden fund."""
    full = _last_full(c, category)
    if full is None:
        return None, [], full
    sql = (f"in_latest=0 AND {NOT_MINOR} AND CCWR_IDENT(instance,serial,product) IN (SELECT ident FROM ccwr_history WHERE "
           "import_id=? AND category=? AND field='gone') AND COALESCE(end_customer_id,'') NOT IN (SELECT COALESCE(end_customer_id,'') "
           "FROM ccwr_lines WHERE category IS NOT NULL AND category=? AND in_latest=1)")
    return sql, [full, category, category], full


# ---------------------------------------------------------------- siden

_CACHE = {}
_LOCK = threading.Lock()
_CALC = threading.Lock()


def _stamp(c, db):
    parts = [os.path.abspath(db), datetime.date.today().isoformat()]
    for sql in ('SELECT MAX(id) FROM ccwr_imports', 'SELECT MAX(id) FROM pmc_imports', "SELECT v FROM renewal_meta WHERE k='build'"):
        try:
            row = c.execute(sql).fetchone()
            parts.append(str(row[0] if row else ''))
        except sqlite3.OperationalError:
            parts.append('-')
    return '|'.join(parts)


def _table(c, name):
    return c.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (name,)).fetchone() is not None


def _compute(db):
    """Alle tal og afgrænsninger. Kun aflæsning."""
    res = {'cisco': {}, 'pmc': None, 'imports': {}, 'pmc_import': '', 'has_ccwr': False}
    with sqlite3.connect(db) as c:
        ccwr_lines._register(c)
        if _table(c, 'ccwr_lines'):
            res['has_ccwr'] = c.execute('SELECT 1 FROM ccwr_lines LIMIT 1').fetchone() is not None
            for cat in CISCO_CATS:
                src, sp = _lines_src(cat)
                k1, n1 = _check12(c, src, sp, cat, 1)
                d = {'k1': sorted(r['rid'] for r in k1), 'k1_groups': n1}
                if cat != 'subscription':
                    k2, n2 = _check12(c, src, sp, cat, 2)
                    d['k2'], d['k2_groups'] = sorted(r['rid'] for r in k2), n2
                    d['k4'] = c.execute('SELECT COUNT(*) FROM ccwr_lines WHERE category IS NOT NULL AND category=? AND in_latest=0',
                                        (cat,)).fetchone()[0]
                sql, params, _ = _k6_sql(c, cat)
                d['k6'] = c.execute(f'SELECT COUNT(*) FROM ccwr_lines WHERE category IS NOT NULL AND category=? AND {sql}',
                                    [cat] + params).fetchone()[0] if sql else 0
                d['k6_customers'] = c.execute(f'SELECT COUNT(DISTINCT COALESCE(end_customer_id,\'\')) FROM ccwr_lines WHERE category IS NOT NULL '
                                              f'AND category=? AND {sql}', [cat] + params).fetchone()[0] if sql else 0
                date = lambda i: (c.execute('SELECT imported FROM ccwr_imports WHERE id=?', (i,)).fetchone() or [''])[0] if i else ''
                newest = _imports_with(c, cat)
                if newest:
                    res['imports'][cat] = date(newest[0])   # kildelinjen: den nyeste import af visningen
                res['cisco'][cat] = d
        has_pmc = _table(c, 'pmc_imports') and c.execute('SELECT 1 FROM pmc_imports LIMIT 1').fetchone() is not None
        if has_pmc:
            res['pmc_import'] = c.execute('SELECT imported FROM pmc_imports ORDER BY id DESC LIMIT 1').fetchone()[0] or ''
    if has_pmc or res['has_ccwr']:
        renewal.rebuild(db)   # samme liste som Fornyelsesoverblikket (bygges kun, hvis en kilde er ændret)
        with sqlite3.connect(db) as c:
            if _table(c, 'renewal_rows'):
                groups = c.execute("SELECT pmc_id,COUNT(*) FROM renewal_rows WHERE src='cisco' AND minor=0 AND pmc_id IS NOT NULL "
                                   'GROUP BY pmc_id HAVING COUNT(*)>1').fetchall()
                clause, params = renewal._where({'view': 'pmc_only'})
                only = c.execute(f'SELECT COUNT(*) FROM renewal_rows WHERE {clause}', params).fetchone()[0] if has_pmc else 0
                res['pmc'] = {'k3': sorted(g[0] for g in groups), 'k3_lines': sum(g[1] for g in groups), 'pmc_only': only,
                              'has_pmc': has_pmc}
    res['checked'] = datetime.datetime.now().isoformat(timespec='seconds')
    return res


def _data(db, refresh=False):
    with sqlite3.connect(db) as c:
        stamp = _stamp(c, db)
    with _LOCK:
        hit = _CACHE.get(os.path.abspath(db))
        if hit and hit[0] == stamp and not refresh:
            return hit[1]
    with _CALC:   # én beregning ad gangen
        with _LOCK:
            hit = _CACHE.get(os.path.abspath(db))
            if hit and hit[0] == stamp and not refresh:
                return hit[1]
        value = _compute(db)
        with sqlite3.connect(db) as c:   # overblikket kan være bygget undervejs – gem under den nye nøgle
            stamp = _stamp(c, db)
        with _LOCK:
            _CACHE[os.path.abspath(db)] = (stamp, value)
        return value


def _gone_open(db):
    """#260: antal linjer i Fornyelsesoverblikket med Kategori "Forsvundet hos Cisco" (renewal.VIEWS['gone'], hovedlinjer)."""
    with sqlite3.connect(db) as c:
        if not _table(c, 'renewal_rows') or 'gone' not in {x[1] for x in c.execute('PRAGMA table_info(renewal_rows)')}:
            return 0
        return c.execute(f"SELECT COUNT(*) FROM renewal_rows WHERE minor=0 AND ({renewal.VIEWS['gone']})").fetchone()[0]


def _link(view, n, **extra):
    return {'view': view, 'label': VIEW_LABEL.get(view, view), 'count': n, **extra}


def report(db, allow, refresh=False):
    """Svaret til siden. allow: {'renewal': bool, 'subs': bool} (Se-adgang, sat af serveren). Kontroller og links uden adgang
    er slet ikke med – heller ikke tal."""
    d = _data(db, refresh)
    cats = [cat for cat in CISCO_CATS if allow.get(VIEW_FUNC[cat])]
    cis = d['cisco']
    checks = []
    if cats:
        links = [_link(cat, len(cis[cat]['k1'])) for cat in cats if cat in cis]
        checks.append({'id': 1, 'count': sum(x['count'] for x in links),
                       'groups': sum(cis[cat]['k1_groups'] for cat in cats if cat in cis), 'links': [x for x in links if x['count']]})
    if allow.get('renewal'):
        links = [_link(cat, len(cis[cat]['k2'])) for cat in ('license', 'service') if cat in cis]
        checks.append({'id': 2, 'count': sum(x['count'] for x in links),
                       'groups': sum(cis[cat]['k2_groups'] for cat in ('service', 'license') if cat in cis), 'links': [x for x in links if x['count']]})
        p = d['pmc'] or {}
        checks.append({'id': 3, 'count': len(p.get('k3', [])), 'groups': p.get('k3_lines', 0), 'has_pmc': bool(p.get('has_pmc')),
                       'links': [{'view': 'pmc', 'label': 'PMC-arket', 'count': len(p.get('k3', []))}] if p.get('k3') else []})
        stale = [_link(cat, cis[cat]['k4'], part='stale') for cat in ('service', 'license') if cat in cis]
        only = {'view': 'renewal', 'label': 'Fornyelsesoverblik · Kun i PMC', 'count': p.get('pmc_only', 0), 'part': 'pmc_only'}
        # #260 (designspec afsnit 5): de forsvundne linjer, der skal afklares i Fornyelsesoverblikket (Kategori "Forsvundet hos
        # Cisco"). Tælles ved hvert kald (ikke gemt), fordi en status kan ændres uden en ny ombygning – tallet = listen.
        gone = {'view': 'renewal', 'label': 'Fornyelsesoverblik · Forsvundet hos Cisco – afklar', 'count': _gone_open(db), 'part': 'gone'}
        checks.append({'id': 4, 'count': sum(x['count'] for x in stale) + only['count'], 'stale': sum(x['count'] for x in stale),
                       'pmc_only': only['count'], 'has_pmc': bool(p.get('has_pmc')), 'gone': gone['count'],
                       'links': [x for x in stale + [gone, only] if x['count']]})
    if cats:
        links = [_link(cat, cis[cat]['k6']) for cat in cats if cat in cis]
        latest = [{'view': cat, 'label': CAT_SHORT[cat], 'imported': d['imports'].get(cat, '')} for cat in cats if d['imports'].get(cat)]
        checks.append({'id': 6, 'count': sum(x['count'] for x in links), 'groups': sum(cis[cat]['k6_customers'] for cat in cats if cat in cis),
                       'links': [x for x in links if x['count']], 'latest': latest})
    sources = [{'label': 'Ciscos eksport (' + CAT_SHORT[cat] + ')', 'imported': d['imports'][cat]} for cat in cats if d['imports'].get(cat)]
    if allow.get('renewal') and d['pmc_import']:
        sources.append({'label': 'PMC-arket', 'imported': d['pmc_import']})
    return {'checks': checks, 'checked': d['checked'], 'sources': sources,
            'has_data': bool(d['has_ccwr'] or (d['pmc'] or {}).get('has_pmc'))}


def restriction(db, check, category, allow):
    """Afgrænsningen af en liste til kontrollens linjer – samme linjer som tallet på siden. Kun serveren sætter den.
    Cisco-visninger: ('sql', params, order) til ccwr_lines._where. PMC-arket: ('ids', [pmc_rows.id]). ValueError ved et
    ukendt valg eller uden adgang."""
    try:
        check = int(check)
    except (TypeError, ValueError):
        raise ValueError('Ukendt datakontrol')
    func = 'renewal' if category == 'pmc' else VIEW_FUNC.get(category)
    if check not in (1, 2, 3, 6) or not func or not allow.get(func):
        raise ValueError('Ukendt datakontrol')
    d = _data(db)
    if category == 'pmc':
        if check != 3:
            raise ValueError('Ukendt datakontrol')
        return 'ids', (d['pmc'] or {}).get('k3', []), ''
    if check == 3 or (check == 2 and category == 'subscription'):
        raise ValueError('Ukendt datakontrol')
    if check in (1, 2):
        ids = d['cisco'].get(category, {}).get('k' + str(check), [])
        # linjer, der hører sammen (samme instans/serienummer), står efter hinanden
        order = (f'{INST}, {SER}, end_date_iso' if check == 1 else f'{SER}, {INST}, end_date_iso')
        return 'sql', ('rowid IN (SELECT value FROM json_each(?))', [json.dumps(ids)]), order
    with sqlite3.connect(db) as c:
        sql, params, _ = _k6_sql(c, category)
    return 'sql', ((sql, params) if sql else ('0', [])), 'end_customer_name, end_date_iso'


# ---------------------------------------------------------------- CCW-R-forhåndsvisningen (kontrol 1 og 6)

def _choices(stage_cats):
    """{valg: {kategori: hvilke af filens kategorier der lander dér}} – som confirm() med brugerens Line Category."""
    out = {'auto': {cat: (cat,) for cat in CISCO_CATS if cat in stage_cats}}
    real = tuple(sorted(k for k in stage_cats if k != 'uncovered'))
    for forced in CISCO_CATS:
        out[forced] = {forced: real} if real else {}
    return out


def preview(db, token, slot=None):
    """Advarslerne i CCW-R-forhåndsvisningen pr. valg af Line Category (auto/service/license/subscription). Intet ændres.
    #292: slot = forhåndsvisningens plads (ccwr_lines.preview_slot) – opgiver browseren, afbrydes aflæsningen (Stopped).
    Samme beregning som siden: kontrol 1 tæller linjerne i Cisco-visningen efter importen (filens linjer – og ved en partiel
    fil også de gemte linjer, der bliver stående), kontrol 6 de gemte linjer fra den seneste import, der bliver markeret
    "Ikke i seneste eksport", fordi hele kunden mangler i filen."""
    token = str(token or '')
    out = {}
    with sqlite3.connect(db) as c:
        ccwr_lines.watch(c, slot)
        ccwr_lines._register(c)
        c.create_function('CCWR_ISO', 1, ccwr_lines.iso_date, deterministic=True)
        stage_cats = {r[0] for r in c.execute('SELECT DISTINCT category FROM ccwr_stage WHERE token=?', (token,))}
        memo = {}
        for choice, targets in _choices(stage_cats).items():
            res = {'k1': [], 'k6': []}
            for cat, incl in targets.items():
                key = (cat, incl)
                if key not in memo:
                    memo[key] = _preview_cat(c, token, cat, incl)
                k1, k6 = memo[key]
                if k1['lines']:
                    res['k1'].append(k1)
                if k6 and k6['lines']:
                    res['k6'].append(k6)
            out[choice] = res
    return out


def _preview_cat(c, token, cat, incl):
    marks = ','.join('?' * len(incl))
    # #200: minor-linjer uden Service SKU indlæses ikke i Services – de er minor og er ikke med i kontrollen alligevel
    # Review AFL-212-2 fund 2: præcis de rækker, confirm() beholder – efter Line Category-valget fjernes Services' minor-linjer
    # uden Service SKU (#200, ccwr_lines.NULL_MINOR_SQL), før kundetallet (partiel/komplet) og de manglende kunder findes.
    keep = f"token=? AND category IN ({marks})" + (f" AND NOT ({ccwr_lines.NULL_MINOR_SQL})" if cat == 'service' else '')
    staged_where = f"{keep} AND {NOT_MINOR}"
    n_cust = c.execute(f'SELECT COUNT(DISTINCT end_customer_id) FROM ccwr_stage WHERE {keep}', [token, *incl]).fetchone()[0]
    # Review AFL-212-4 fund B: confirm() sletter (#200) gemte minor-linjer uden Service SKU i Services, FØR den afgør komplet/
    # partiel – men aldrig linjer med brugerdata (ccwr_lines.minor_plan) eller linjer, filen opdaterer. Samme grundlag her (kun
    # aflæsning): de kendte kunder tælles uden de linjer, importen vil slette.
    gone_keys = []
    if cat == 'service':
        staged_keys = {r[0] for r in c.execute(f"SELECT '{cat}|'||line_key FROM ccwr_stage WHERE {keep}", [token, *incl])}
        gone_keys = [k for k in ccwr_lines.minor_plan(c)[0] if k not in staged_keys]
    # #260: gemte linjer fra en anden fil (ingen fælles status med filen, ccwr_lines.protected_imports) røres ikke af importen:
    # de tæller ikke med i de kendte kunder, markeres ikke og bliver stående (som ccwr_lines.confirm).
    sc = sorted({st for v in ccwr_lines.scope(c, token, keep[len('token=? AND '):], incl).values() for st in v})
    prot = ccwr_lines.protected_imports(c, cat, sc)
    pj = json.dumps(prot)
    in_scope = f"NOT {ccwr_lines.PROT_SQL}"
    known = c.execute(f'SELECT COUNT(DISTINCT end_customer_id) FROM ccwr_lines WHERE category=? AND in_latest=1 AND {in_scope} '
                      'AND line_key NOT IN (SELECT value FROM json_each(?))', (cat, pj, json.dumps(gone_keys))).fetchone()[0]
    partial = bool(known and n_cust < 0.5 * known)   # samme grænse som ccwr_lines._partial
    # De gemte linjer, filen overskriver: filens nøgler efter ccwr_lines.rekey_plan (samme regel som confirm)
    moves = ccwr_lines.rekey_plan(c, token, prot, keep[len('token=? AND '):], incl, prefix=f'{cat}|')
    moved_to = sorted({f'{cat}|{k}' for k in moves.values()})
    moved_from = sorted({f'{cat}|{k}' for (k,) in c.execute(
        'SELECT line_key FROM ccwr_stage WHERE rowid IN (SELECT value FROM json_each(?))', (json.dumps(list(moves)),))} - set(moved_to))
    not_written = (f"((line_key NOT IN (SELECT '{cat}|'||line_key FROM ccwr_stage WHERE {keep}) OR line_key IN (SELECT value FROM json_each(?))) "
                   "AND line_key NOT IN (SELECT value FROM json_each(?)))")
    nw_params = [token, *incl, json.dumps(moved_from), json.dumps(moved_to)]
    staged = (f"SELECT -rowid AS rid,'{cat}|'||line_key AS line_key,instance,serial,product,contract_id AS contract,status,"
              f"CCWR_ISO(end_date) AS end,CCWR_ISO(start_date) AS start,end_customer_name AS customer,"
              f"COALESCE(service_level,'') AS service_level FROM ccwr_stage "
              f"WHERE {staged_where} AND {INST}<>''")
    sp = [token, *incl]
    # de gemte linjer, som filen ikke opdaterer, bliver stående i visningen: ved en partiel fil alle, ved en komplet fil dem fra en
    # anden fil (#260)
    src, lp = _lines_src(cat)
    kept = f"SELECT * FROM {src} WHERE {not_written}" + ('' if partial else
                                                         f" AND line_key IN (SELECT line_key FROM ccwr_lines WHERE category=? AND {ccwr_lines.PROT_SQL})")
    src_sql, params = f'({staged} UNION ALL {kept})', sp + lp + nw_params + ([] if partial else [cat, pj])
    rows, groups = _check12(c, src_sql, params, cat, 1)
    rows.sort(key=lambda r: (r['k'], str(r['serial'] or ''), r['end'] or ''))
    k1 = {'cat': cat, 'label': VIEW_LABEL[cat], 'lines': len(rows), 'instances': groups,
          'rows': [{'customer': r['customer'] or '', 'product': r['product'] or '', 'instance': r['instance'] or '',
                    'serial': r['serial'] or '', 'end': r['end'] or '', 'stored': r['rid'] > 0} for r in rows[:SHOW]]}
    if partial:
        return k1, None
    if not known:
        return k1, None
    # Kontrol 6 efter importen (_k6_sql): kategoriens nuværende hovedlinjer, hvis identitet (history.ident) ikke er i filen og
    # derfor bliver registreret som forsvundet ('gone'), og hvis kunde slet ikke er med i filen. Uanset hvilken import der sidst
    # så linjen (også én, der blev bevaret ved en partiel import).
    # #260: gemte linjer fra en anden fil markeres ikke, og en enhed, der stadig findes i en anden fil (beskyttet linje, som
    # bliver stående), er ikke forsvundet (history.after)
    miss = (f"FROM ccwr_lines WHERE category IS NOT NULL AND category=? AND in_latest=1 AND {NOT_MINOR} AND {in_scope} "
            "AND CCWR_IDENT(instance,serial,product)<>'' "
            f"AND COALESCE(end_customer_id,'') NOT IN (SELECT COALESCE(end_customer_id,'') FROM ccwr_stage WHERE {keep}) "
            f"AND CCWR_IDENT(instance,serial,product) NOT IN (SELECT CCWR_IDENT(instance,serial,product) FROM ccwr_stage WHERE {keep}) "
            f"AND CCWR_IDENT(instance,serial,product) NOT IN (SELECT CCWR_IDENT(instance,serial,product) FROM ccwr_lines WHERE "
            f"category IS NOT NULL AND category=? AND in_latest=1 AND NOT ({in_scope}) AND {not_written}) "
            # review AFL-299-2 (R6): en kunde med linjer fra en anden fil (beskyttet) er stadig i seneste eksport (som _k6_sql)
            f"AND COALESCE(end_customer_id,'') NOT IN (SELECT COALESCE(end_customer_id,'') FROM ccwr_lines WHERE "
            f"category IS NOT NULL AND category=? AND in_latest=1 AND NOT ({in_scope}) AND {not_written})")
    mp = [cat, pj, token, *incl, token, *incl, cat, pj, *nw_params, cat, pj, *nw_params]
    lines = c.execute(f'SELECT COUNT(*) {miss}', mp).fetchone()[0]
    custs = c.execute(f"SELECT COALESCE(end_customer_name,''),COUNT(*) {miss} GROUP BY COALESCE(end_customer_id,'') "
                      "ORDER BY 1 COLLATE NOCASE", mp).fetchall()
    k6 = {'cat': cat, 'label': VIEW_LABEL[cat], 'lines': lines, 'missing': len(custs), 'known': known,
          'customers': [{'name': n, 'lines': k} for n, k in custs[:SHOW]]}
    return k1, k6
