"""v1.23.0 (TODO 33, besluttet 21-10-2026): Én fornyelse ad gangen.

Status og note hører til én fornyelse (én periode). Perioden er den dato, linjen havde, da status/note blev sat:
* subscriptions: Renewal Date (mangler den: End Date)
* service- og licenslinjer: Ciscos slutdato
* PMC-arket: arkets egen udløbsdato

Viser Cisco senere en dato, der ligger mere end NEW_PERIOD_DAYS efter, er det en ny periode. Den gamle status og note
flyttes til historikken (period_history), og linjen er åben igen. Intet slettes: historikken kan kun tilføjes til.
En booket eller tabt fornyelse fra en tidligere periode tæller fortsat i Min uge på sin egen dato (work_lines)."""
import datetime
import json
import sqlite3

NEW_PERIOD_DAYS = 30  # små rettelser af datoen hos Cisco er ikke en ny periode
ALL_FROM, ALL_TO = '0000-01-01', '9999-12-31'   # hele historikken (period er altid 'YYYY-MM-DD')


def _d(v):
    try:
        return datetime.date.fromisoformat(str(v or '')[:10])
    except ValueError:
        return None


def is_new(old, new):
    """True, hvis new ligger mere end NEW_PERIOD_DAYS efter old (begge 'YYYY-MM-DD'). Mangler en af dem: False."""
    a, b = _d(old), _d(new)
    return bool(a and b and (b - a).days > NEW_PERIOD_DAYS)


def same(a, b):
    """v1.39.6 (#153): True, hvis to periodedatoer er samme fornyelse (ingen af dem ligger mere end NEW_PERIOD_DAYS efter den
    anden). Bruges, så en tidligere periode i historikken og linjens nuværende periode aldrig tælles to gange."""
    return bool(_d(a) and _d(b)) and not is_new(a, b) and not is_new(b, a)


def collapse(entries, current=None):
    """v1.39.6 (#153, review AFL-156-2/-4): tidligere perioder (fra history_lines) som én post pr. fornyelse.
    1. Poster for samme nøgle, hvis datoer kun er rettet (højst NEW_PERIOD_DAYS fra hinanden, i kæde), er samme fornyelse.
       Kæden bygges af ALLE poster, før den nuværende periode inddrages, så en post, der binder kæden, aldrig mangler.
    2. Er en post i kæden samme fornyelse som en nuværende periode (current: {key: [datoer]}), gælder den nuværende – hele
       kæden udgår. Ellers bruges kædens post med den seneste dato (den rettede).
    Reelt forskellige fornyelser (fx hvert år) bevares hver for sig. Kun aflæsning – historikken ændres aldrig."""
    current = current or {}
    by = {}
    for h in entries:
        by.setdefault(h['key'], []).append(h)
    groups = []
    for lst in by.values():
        lst.sort(key=lambda h: h['date'])
        group = [lst[0]]
        for h in lst[1:]:
            if same(group[-1]['date'].isoformat(), h['date'].isoformat()):
                group.append(h)
            else:
                groups.append(group)
                group = [h]
        groups.append(group)
    out = []
    for group in groups:
        cur = current.get(group[0]['key'], ())
        if not any(same(h['date'].isoformat(), e) for h in group for e in cur):
            out.append(group[-1])
    return out


def setup(c):
    c.execute('CREATE TABLE IF NOT EXISTS period_history (id INTEGER PRIMARY KEY, kind TEXT NOT NULL, key TEXT NOT NULL, period TEXT NOT NULL, '
              'status TEXT NOT NULL DEFAULT "", comment TEXT NOT NULL DEFAULT "", source TEXT NOT NULL DEFAULT "", owner TEXT NOT NULL DEFAULT "", '
              'value REAL, category TEXT NOT NULL DEFAULT "", customer TEXT NOT NULL DEFAULT "", meta TEXT NOT NULL DEFAULT "{}", archived TEXT NOT NULL)')
    c.execute('CREATE UNIQUE INDEX IF NOT EXISTS period_history_uq ON period_history(kind,key,period)')
    c.execute('CREATE INDEX IF NOT EXISTS period_history_period ON period_history(period)')
    # Historikken kan kun tilføjes til – samme princip som kurshistorikken (v1.22.0).
    c.execute("CREATE TRIGGER IF NOT EXISTS period_history_no_update BEFORE UPDATE ON period_history BEGIN SELECT RAISE(ABORT,'Historikken kan ikke ændres'); END")
    c.execute("CREATE TRIGGER IF NOT EXISTS period_history_no_delete BEFORE DELETE ON period_history BEGIN SELECT RAISE(ABORT,'Historikken kan ikke slettes'); END")


def archive(c, kind, key, period, status='', comment='', source='', owner='', value=None, category='', customer='', meta=None):
    """Gem én tidligere periodes status og note. Intet gemmes, hvis begge er tomme. Samme periode gemmes kun én gang
    (den første værdi bevares). Returnerer 1, hvis der blev gemt noget."""
    status, comment = str(status or '').strip(), str(comment or '').strip()
    if not key or not (status or comment):
        return 0
    cur = c.execute('INSERT OR IGNORE INTO period_history(kind,key,period,status,comment,source,owner,value,category,customer,meta,archived) '
                    'VALUES(?,?,?,?,?,?,?,?,?,?,?,?)',
                    (kind, str(key), str(period or '')[:10], status[:200], comment[:3000], source, str(owner or '')[:120], value,
                     category, str(customer or '')[:200], json.dumps(meta or {}, ensure_ascii=False),
                     datetime.datetime.now().isoformat(timespec='seconds')))
    return cur.rowcount


def lookup(c, kind, keys, limit=5):
    """{key: [{'period','status','comment','source'}, ...]} – nyeste periode først."""
    keys = [str(k) for k in keys if k]
    out = {}
    try:
        for i in range(0, len(keys), 500):
            part = keys[i:i + 500]
            q = (f"SELECT key,period,status,comment,source FROM period_history WHERE kind=? AND key IN ({','.join('?' * len(part))}) "
                 'ORDER BY key,period DESC')
            for key, period, status, comment, source in c.execute(q, [kind] + part):
                lst = out.setdefault(key, [])
                if len(lst) < limit:
                    lst.append({'period': period, 'status': status, 'comment': comment, 'source': source})
    except sqlite3.OperationalError:
        return {}
    return out


def history_lines(c, kind, lo, hi, booked, lost):
    """Tidligere perioder, der var booket eller tabt, med periodens dato i [lo, hi] – til Min uge, prognose og
    konkurrence. Åbne statusser fra en tidligere periode tælles ikke (programmet gætter ikke på, hvad der skete)."""
    out = []
    try:
        rows = c.execute('SELECT key,period,status,owner,value,category,customer,meta,source FROM period_history WHERE kind=? AND period BETWEEN ? AND ?',
                         (kind, lo, hi)).fetchall()
    except sqlite3.OperationalError:
        return out
    for key, period, status, owner, value, category, customer, meta, source in rows:
        state = 'booked' if status in booked else 'lost' if status in lost else ''
        d = _d(period)
        if not state or not d:
            continue
        try:
            m = json.loads(meta or '{}')
        except ValueError:
            m = {}
        out.append({'key': key, 'date': d, 'state': state, 'status': status, 'owner': owner, 'value': float(value or 0),
                    'category': category, 'customer': customer or '(ukendt kunde)', 'meta': m, 'source': source or ''})   # #204: kilden ('cisco' = Booket (Cisco))
    return out
