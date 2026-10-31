"""#184: før/efter-værktøj til importtests i en isoleret testdatabase.

Tager et billede af ALLE tabeller i en SQLite-database og sammenligner to billeder mod en tilladelsesliste.
Alt, der ændrer sig uden at stå på listen, meldes som en uforklaret ændring. Bruges kun i tests – aldrig på
en rigtig `renewals.db`.

    before = snapshot(db)
    ... importér ...
    after = snapshot(db)
    bad = diff(before, after, allow={'ccwr_lines': {'update': {'status', 'raw', 'last_seen'}}, 'ccwr_imports': {'insert': True}})
    assert not bad, report(bad)

Tilladelseslisten pr. tabel:
    {'insert': True}            – nye rækker er tilladt
    {'delete': True}            – fjernede rækker er tilladt (bør næsten aldrig bruges ved import)
    {'update': {'kolonne', …}}  – disse kolonner må ændre sig i eksisterende rækker ('*' = alle)
    {'only': {nøgle, …}}        – opdatering (og indsættelse) er kun tilladt for disse nøgler
Tabeller i `ignore` sammenlignes ikke (fx rene cachetabeller). `keys` giver en tabel en anden nøgle end den primære
(fx `renewal_rows` efter `ident`, fordi rid ændres ved hver genopbygning).
"""
import sqlite3


def _tables(c):
    return [r[0] for r in c.execute("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name")]


def _key_cols(c, table):
    info = c.execute(f'PRAGMA table_info("{table}")').fetchall()
    pk = [r[1] for r in sorted(info, key=lambda r: r[5]) if r[5]]
    return pk


def snapshot(db, keys=None, ignore=()):
    """{tabel: {nøgle: {kolonne: værdi}}}. Nøglen er den primære nøgle, `keys[tabel]` eller rowid."""
    keys = keys or {}
    out = {}
    with sqlite3.connect(db) as c:
        for t in _tables(c):
            if t in ignore:
                continue
            cols = [r[1] for r in c.execute(f'PRAGMA table_info("{t}")')]
            kc = list(keys.get(t) or _key_cols(c, t))
            sel = ','.join(f'"{x}"' for x in cols)
            try:
                rows = c.execute(f'SELECT rowid AS __rowid__,{sel} FROM "{t}"').fetchall()
                names = ['__rowid__'] + cols
            except sqlite3.OperationalError:   # WITHOUT ROWID
                rows = c.execute(f'SELECT {sel} FROM "{t}"').fetchall()
                names = cols
            tab = {}
            for r in rows:
                d = dict(zip(names, r))
                k = tuple(d[x] for x in kc) if kc else (d['__rowid__'],)
                d.pop('__rowid__', None)
                n, base = 1, k
                while k in tab:   # samme nøgle to gange (fx ident i renewal_rows) – gøres entydig og meldes ved ændring
                    n += 1
                    k = base + (f'#{n}',)
                tab[k] = d
            out[t] = tab
    return out


def diff(before, after, allow=None, ignore=()):
    """Liste med uforklarede ændringer: (tabel, art, nøgle, detaljer)."""
    allow = allow or {}
    bad = []
    for t in sorted(set(before) | set(after)):
        if t in ignore:
            continue
        a, b = before.get(t, {}), after.get(t, {})
        rule = allow.get(t, {})
        upd = rule.get('update', set())
        only = rule.get('only')
        if t not in before:
            if not rule.get('insert'):
                bad.append((t, 'ny tabel', None, f'{len(b)} rækker'))
            continue
        if t not in after:
            bad.append((t, 'tabel fjernet', None, ''))
            continue
        for k in a.keys() - b.keys():
            if not rule.get('delete'):
                bad.append((t, 'slettet', k, a[k]))
        for k in b.keys() - a.keys():
            if not rule.get('insert') or (only is not None and k not in only):
                bad.append((t, 'indsat', k, b[k]))
        for k in a.keys() & b.keys():
            ch = {col: (a[k].get(col), b[k].get(col)) for col in set(a[k]) | set(b[k]) if a[k].get(col) != b[k].get(col)}
            if not ch:
                continue
            if only is not None and k not in only:
                bad.append((t, 'ændret (nøgle ikke tilladt)', k, ch))
                continue
            if upd == '*':
                continue
            extra = {col: v for col, v in ch.items() if col not in upd}
            if extra:
                bad.append((t, 'ændret', k, extra))
    return bad


def changes(before, after, table, cols=None):
    """{nøgle: {kolonne: (før, efter)}} for én tabel – til at kontrollere de TILLADTE ændringer mod facit."""
    a, b = before.get(table, {}), after.get(table, {})
    out = {}
    for k in a.keys() & b.keys():
        ch = {col: (a[k].get(col), b[k].get(col)) for col in (cols or set(a[k]) | set(b[k])) if a[k].get(col) != b[k].get(col)}
        if ch:
            out[k] = ch
    return out


def report(bad, limit=25):
    lines = [f'{len(bad)} uforklarede ændringer:']
    for t, kind, k, det in bad[:limit]:
        s = str(det)
        lines.append(f'  {t}: {kind} {k}: {s[:300]}')
    if len(bad) > limit:
        lines.append(f'  … og {len(bad) - limit} mere')
    return '\n'.join(lines)
