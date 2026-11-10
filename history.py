"""Change history for CCW-R imports (v1.18.0).

Cisco is the master data. To spot renewals that the team forgot to note, we must know what a line looked like
before the newest export. ccwr_lines only keeps the latest values, so every import now writes the differences to
ccwr_history (append-only):

  end_date      slutdato ændret (old -> new, ISO)
  status        status ændret (ACTIVE -> SIGNED ...)
  contract      kontrakt/subscription ID ændret
  renewed_to    "Renewed To ..." / "Replacement Instance Number" udfyldt eller ændret
  new           enheden er ny i denne eksport
  gone          enheden er ikke længere med i eksporten (kun ved fuld eksport af kategorien)

A device/licence is identified by category + instance number (the contract can change on renewal, so the
line_key is not stable). Without an instance number: serial + product.
History starts with the first import after installing v1.18.0 – older changes cannot be reconstructed.
"""
import json
import sqlite3

STATUS_RANK = ['ACTIVE', 'OVERDUE', 'SIGNED', 'RENEWED', 'EXPIRED', 'CANCELLED', 'CANCELED']
WATCH = ('end_date', 'status', 'contract', 'renewed_to')


def setup(c):
    c.execute('CREATE TABLE IF NOT EXISTS ccwr_history (id INTEGER PRIMARY KEY, import_id INTEGER, changed TEXT, category TEXT, '
              'ident TEXT, field TEXT, old TEXT, new TEXT)')
    c.execute('CREATE INDEX IF NOT EXISTS ccwr_history_ident_idx ON ccwr_history(category, ident)')
    c.execute('CREATE INDEX IF NOT EXISTS ccwr_history_import_idx ON ccwr_history(import_id)')
    # v1.20.2 (beslutning B): new / disappeared MINOR lines are only counted per import, not stored line by line.
    if not c.execute("SELECT 1 FROM sqlite_master WHERE name='ccwr_history_counts'").fetchone():
        c.execute('CREATE TABLE ccwr_history_counts (import_id INTEGER, field TEXT, n INTEGER, PRIMARY KEY(import_id, field))')
        # One time: rows already stored for new/gone minor lines are relabelled (kept, never deleted), so the totals
        # can show them separately from real changes.
        try:
            minor_idents = ("SELECT 'I:'||upper(trim(instance)) FROM ccwr_lines WHERE trim(COALESCE(instance,''))<>'' "
                            "AND lower(COALESCE(major_minor,'')) LIKE 'minor%'")
            c.execute(f"UPDATE ccwr_history SET field=field||'_minor' WHERE field IN ('new','gone') AND ident IN ({minor_idents})")
        except sqlite3.OperationalError:
            pass


def _norm(v):
    s = str(v or '').strip().upper()
    return s[:-2] if s.endswith('.0') and s[:-2].isdigit() else s


def ident(instance, serial, product):
    i = _norm(instance)
    if i:
        return 'I:' + i
    s = _norm(serial)
    return 'S:' + s + '|' + _norm(product) if s else ''


def renewed_to(raw):
    """Value of a 'Renewed To ...' or 'Replacement Instance Number' column in the raw CCW-R row, if present."""
    try:
        d = json.loads(raw or '{}')
    except ValueError:
        return ''
    vals = []
    for k, v in d.items():
        kl = str(k).casefold()
        if ('renewed to' in kl or kl.startswith('replacement instance')) and str(v or '').strip() not in ('', '-', '--'):
            vals.append(str(v).strip())
    return ' / '.join(sorted(set(vals)))


def _rank(status):
    s = str(status or '').strip().upper()
    return STATUS_RANK.index(s) if s in STATUS_RANK else len(STATUS_RANK)


def _collect(rows):
    """rows: (category, instance, serial, product, end_iso, status, contract, raw[, major_minor]) -> {(cat, ident): state}."""
    out = {}
    for row in rows:
        cat, inst, ser, prod, end, status, contract, raw = row[:8]
        minor = len(row) > 8 and str(row[8] or '').strip().casefold().startswith('minor')
        k = ident(inst, ser, prod)
        if not k:
            continue
        st = out.setdefault((cat, k), {'end_date': '', 'status': '', 'contract': set(), 'renewed_to': set(), 'minor': minor})
        st['minor'] = st['minor'] and minor  # a key that is a main line anywhere counts as a main line
        end = str(end or '')
        if end > st['end_date']:
            st['end_date'] = end
        if status and (not st['status'] or _rank(status) < _rank(st['status'])):
            st['status'] = str(status).strip().upper()
        if str(contract or '').strip():
            st['contract'].add(str(contract).strip())
        rt = renewed_to(raw) if raw and ('enewed' in raw or 'eplacement' in raw) else ''
        if rt:
            st['renewed_to'].add(rt)
    for st in out.values():
        st['contract'] = ', '.join(sorted(st['contract']))
        st['renewed_to'] = ', '.join(sorted(st['renewed_to']))
    return out


def before(c, cats):
    """State of the current (latest) lines of the given categories – read before the new import is applied."""
    if not cats:
        return {}
    # v1.20.2: rows are read one at a time (no fetchall), so a big export is never held in memory twice.
    rows = c.execute(f'SELECT category,instance,serial,product,end_date_iso,status,contract_id,raw,major_minor FROM ccwr_lines '
                     f'WHERE in_latest=1 AND category IN ({",".join("?" for _ in cats)})', list(cats))
    return _collect(rows)


def staged(c, token, iso):
    rows = ((cat, inst, ser, prod, iso(end), status, contract, raw, mm) for cat, inst, ser, prod, end, status, contract, raw, mm in
            c.execute('SELECT category,instance,serial,product,end_date,status,contract_id,raw,major_minor FROM ccwr_stage WHERE token=?', (token,)))
    return _collect(rows)


def after(c, token, iso, prots):
    """#260: tilstanden efter en import – filens rækker + de gemte linjer i seneste eksport fra en anden fil (prots: kategori ->
    beskyttede import-id'er, ccwr_lines.protected_imports), som filen ikke rører. Uden beskyttede linjer = staged()."""
    def rows():
        yield from ((cat, inst, ser, prod, iso(end), status, contract, raw, mm) for cat, inst, ser, prod, end, status, contract, raw, mm in
                    c.execute('SELECT category,instance,serial,product,end_date,status,contract_id,raw,major_minor FROM ccwr_stage WHERE token=?', (token,)))
        for cat, ids in prots.items():
            if not ids:
                continue
            yield from c.execute('SELECT category,instance,serial,product,end_date_iso,status,contract_id,raw,major_minor FROM ccwr_lines '
                                 'WHERE in_latest=1 AND category=? AND last_import_id IN (SELECT value FROM json_each(?)) '
                                 'AND line_key NOT IN (SELECT line_key FROM ccwr_stage WHERE token=?)', (cat, json.dumps(list(ids)), token))
    return _collect(rows())


def record(c, import_id, stamp, old, new, full_cats):
    """Write differences; returns counts per field. 'gone' only for categories imported as a full export."""
    out = []
    counts = {f: 0 for f in WATCH + ('new', 'gone', 'end_forward', 'new_minor', 'gone_minor')}
    seen_before = {cat for cat, _ in old}  # first import of a category: nothing to compare with, so no 'new' rows
    for key, st in new.items():
        cat, k = key
        prev = old.get(key)
        if prev is None:
            if cat in seen_before:
                if st.get('minor'):
                    counts['new_minor'] += 1  # beslutning B: only counted
                else:
                    out.append((import_id, stamp, cat, k, 'new', '', st['end_date']))
                    counts['new'] += 1
            continue
        for f in WATCH:
            if (st[f] or '') != (prev[f] or '') and (st[f] or prev[f]):
                out.append((import_id, stamp, cat, k, f, prev[f], st[f]))
                counts[f] += 1
                if f == 'end_date' and prev[f] and st[f] > prev[f]:
                    counts['end_forward'] += 1
    for key, prev in old.items():
        if key[0] in full_cats and key not in new:
            if prev.get('minor'):
                counts['gone_minor'] += 1
            else:
                out.append((import_id, stamp, key[0], key[1], 'gone', prev['end_date'], ''))
                counts['gone'] += 1
    c.executemany('INSERT INTO ccwr_history(import_id,changed,category,ident,field,old,new) VALUES(?,?,?,?,?,?,?)', out)
    for f in ('new_minor', 'gone_minor'):
        if counts[f]:
            c.execute('INSERT OR REPLACE INTO ccwr_history_counts(import_id,field,n) VALUES(?,?,?)', (import_id, f, counts[f]))
    return counts


def summary(db, limit=5):
    """Per import: number of changes per field (newest first)."""
    with sqlite3.connect(db) as c:
        setup(c)
        imports = c.execute('SELECT id,filename,imported FROM ccwr_imports ORDER BY id DESC LIMIT ?', (limit,)).fetchall()
        out = []
        for iid, fn, ts in imports:
            per = dict(c.execute('SELECT field,COUNT(*) FROM ccwr_history WHERE import_id=? GROUP BY field', (iid,)).fetchall())
            for f, n in c.execute('SELECT field,n FROM ccwr_history_counts WHERE import_id=?', (iid,)):
                per[f] = per.get(f, 0) + n
            fwd = c.execute("SELECT COUNT(*) FROM ccwr_history WHERE import_id=? AND field='end_date' AND old<>'' AND new>old", (iid,)).fetchone()[0]
            out.append({'import_id': iid, 'filename': fn, 'imported': ts, 'changes': per, 'end_forward': fwd})
        total = c.execute("SELECT COUNT(*) FROM ccwr_history WHERE field NOT LIKE '%\\_minor' ESCAPE '\\'").fetchone()[0]
        minor = (c.execute("SELECT COUNT(*) FROM ccwr_history WHERE field LIKE '%\\_minor' ESCAPE '\\'").fetchone()[0]
                 + c.execute('SELECT COALESCE(SUM(n),0) FROM ccwr_history_counts').fetchone()[0])
    return {'imports': out, 'total': total, 'minor_total': minor}
