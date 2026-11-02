"""Excel-style column filters shared by the data tables (selected values, excluded values or text contains)."""
import json, collections

EMPTY = ''


def parse(raw, allowed):
    if not raw:
        return {}
    try:
        data = json.loads(raw)
    except ValueError:
        raise ValueError('Ugyldigt kolonnefilter')
    if not isinstance(data, dict):
        raise ValueError('Ugyldigt kolonnefilter')
    out = {}
    for col, f in data.items():
        if col not in allowed or not isinstance(f, dict):
            continue
        if isinstance(f.get('in'), list):
            out[col] = {'in': [str(x)[:500] for x in f['in'][:20000]]}
        elif isinstance(f.get('out'), list):
            out[col] = {'out': [str(x)[:500] for x in f['out'][:20000]]}
        elif str(f.get('contains', '')).strip():
            out[col] = {'contains': str(f['contains']).strip()[:200]}
    return out


# #222 del 2 (Linjer pr. side): de sidestørrelser, en liste med sideskift må hente ad gangen. "Alle" i brugerfladen henter
# flere sider à 1.000 efter hinanden (ingen skjult grænse). Uden (eller med ukendt) limit gælder listens hidtidige sidestørrelse.
PAGE_SIZES = (100, 500, 1000)


def page_limit(args, default):
    try:
        n = int((args or {}).get('limit') or 0)
    except (TypeError, ValueError):
        return default
    return n if n in PAGE_SIZES else default


def register(c):
    c.create_function('UNICODE_CASEFOLD', 1, lambda v: str(v or '').casefold(), deterministic=True)


def wrap(expr):
    return "COALESCE(TRIM(" + expr + "),'')"


def sql(filters, exprs, skip=None):
    """Return (clauses, params) for SQL tables. exprs maps column key -> SQL expression."""
    clauses, params = [], []
    for col, f in filters.items():
        if col == skip:
            continue
        e = wrap(exprs[col])
        if 'in' in f:
            if not f['in']:
                clauses.append('0')
                continue
            clauses.append(e + ' IN (SELECT value FROM json_each(?))')
            params.append(json.dumps(f['in']))
        elif 'out' in f:
            if f['out']:
                clauses.append(e + ' NOT IN (SELECT value FROM json_each(?))')
                params.append(json.dumps(f['out']))
        else:
            clauses.append('instr(UNICODE_CASEFOLD(' + e + '), ?) > 0')
            params.append(f['contains'].casefold())
    return clauses, params


def order(expr, direction, numeric=False):
    e = wrap(expr)
    d = 'DESC' if direction == 'desc' else 'ASC'
    if numeric:
        return f"{e}='', CAST(REPLACE({e},',','.') AS REAL) {d}"
    return f"{e}='', UNICODE_CASEFOLD({e}) {d}"


def sql_values(c, table_sql, params, expr, search):
    """Distinct values of expr over 'FROM ... WHERE ...' (table_sql)."""
    e = wrap(expr)
    inner = 'SELECT ' + e + ' AS v ' + table_sql
    # #175: antallet af forskellige værdier tælles i samme gennemløb (COUNT(*) OVER ()) – før blev hele forespørgslen kørt
    # en gang til, når der var flere end 1.000 værdier. Værdierne og rækkefølgen er de samme.
    grouped = 'SELECT v,COUNT(*) AS n FROM (' + inner + ')' + (' WHERE instr(UNICODE_CASEFOLD(v), ?) > 0' if search else '') + ' GROUP BY v'
    q = 'SELECT v,n,COUNT(*) OVER () FROM (' + grouped + ") ORDER BY v='', UNICODE_CASEFOLD(v) LIMIT 1001"
    args = list(params) + ([search.casefold()] if search else [])
    rows = c.execute(q, args).fetchall()
    distinct = rows[0][2] if rows else 0
    return {'values': [{'v': r[0], 'n': r[1]} for r in rows[:1000]], 'more': len(rows) > 1000, 'distinct': distinct}


def match(value, f):
    v = str(value if value is not None else '').strip()
    if 'in' in f:
        return v in f['in']
    if 'out' in f:
        return v not in f['out']
    return f['contains'].casefold() in v.casefold()


def py_values(values, search):
    cnt = collections.Counter(str(v if v is not None else '').strip() for v in values)
    s = (search or '').casefold()
    items = sorted(((v, n) for v, n in cnt.items() if not s or s in v.casefold()), key=lambda x: (x[0] == '', x[0].casefold()))
    return {'values': [{'v': v, 'n': n} for v, n in items[:1000]], 'more': len(items) > 1000, 'distinct': len(items)}


def num(v):
    try:
        return float(str(v or '').replace(',', '.'))
    except ValueError:
        return None
