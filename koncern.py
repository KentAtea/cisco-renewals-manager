"""Kundekartotek v2 (v1.13.0): koncern (Cisco End Customer GU) -> selskaber (End Customer ID).

Names from PMC, Subscriptions and quotes are linked to a selskab through Cisco keys (instance/serial,
subscription ID) – not by guessing on names. Exact name matches and approved aliases are used as fallback.
Anything that cannot be linked safely is listed as "Ikke koblet" for manual linking. Nothing is deleted.
Later, the Navision debitor number becomes the primary key per selskab; the GU stays as the Cisco link.
"""
import statuses
import sqlite3, json, datetime, collections, threading
import customers

_LOCK = threading.Lock()
_CACHE = {'key': None, 'data': None}


def setup(db):
    with sqlite3.connect(db) as c:
        c.execute("CREATE TABLE IF NOT EXISTS cust_groups (key TEXT PRIMARY KEY, name TEXT NOT NULL DEFAULT '', owner TEXT NOT NULL DEFAULT '', notes TEXT NOT NULL DEFAULT '', manual INTEGER NOT NULL DEFAULT 0, updated TEXT)")
        c.execute("CREATE TABLE IF NOT EXISTS cust_entity_moves (entity_key TEXT PRIMARY KEY, group_key TEXT NOT NULL, changed TEXT)")
        c.execute("CREATE TABLE IF NOT EXISTS cust_card_moves (name TEXT PRIMARY KEY COLLATE NOCASE, group_key TEXT, moved TEXT)")
        c.execute("CREATE TABLE IF NOT EXISTS cust_name_links (name TEXT PRIMARY KEY COLLATE NOCASE, group_key TEXT NOT NULL, entity_key TEXT NOT NULL DEFAULT '', source TEXT NOT NULL DEFAULT 'manual', changed TEXT)")
        cols = {r[1] for r in c.execute('PRAGMA table_info(customer_contacts)')}
        if cols:
            if 'group_key' not in cols:
                c.execute("ALTER TABLE customer_contacts ADD COLUMN group_key TEXT NOT NULL DEFAULT ''")
            if 'entity_key' not in cols:
                c.execute("ALTER TABLE customer_contacts ADD COLUMN entity_key TEXT NOT NULL DEFAULT ''")


def _now():
    return datetime.datetime.now().isoformat(timespec='seconds')


def _fingerprint(c):
    key = []
    for sql in ("SELECT COUNT(*), MAX(last_import_id) FROM ccwr_lines", "SELECT MAX(id) FROM pmc_imports", "SELECT MAX(id), COUNT(*) FROM sub_imports",
                "SELECT COUNT(*), MAX(id) FROM quotes", "SELECT COUNT(*), MAX(changed) FROM cust_name_links", "SELECT COUNT(*), MAX(changed) FROM cust_entity_moves",
                "SELECT COUNT(*), MAX(updated) FROM cust_groups", "SELECT COUNT(*) FROM customer_aliases", "SELECT COUNT(*) FROM customer_cards",
                "SELECT v FROM kundematch_meta WHERE k='rev'"):   # #230: debitornumre og aliaser (ændringsnummer)
        try:
            key += list(c.execute(sql).fetchone() or (None,))
        except sqlite3.OperationalError:
            key.append(None)
    return tuple(key)


def _build(db):
    """Return the directory: groups, entities, name links, unlinked names."""
    with sqlite3.connect(db) as c:
        fp = _fingerprint(c)
        with _LOCK:
            if _CACHE['key'] == fp:
                return _CACHE['data']
        groups, entities, by_inst, by_ser, by_sub, by_name = {}, {}, {}, {}, {}, {}
        try:
            rows = c.execute("SELECT end_customer_gu,end_customer_gu_name,end_customer_id,end_customer_name,instance,serial,contract_id,category FROM ccwr_lines WHERE in_latest=1").fetchall()
        except sqlite3.OperationalError:
            rows = []
        moves = {r[0]: r[1] for r in c.execute('SELECT entity_key,group_key FROM cust_entity_moves')}
        for gu, gun, ec, ecn, inst, ser, contract, cat in rows:
            gu, ec = str(gu or '').strip(), str(ec or '').strip()
            ecn = str(ecn or '').strip()
            ekey = 'EC:' + ec if ec else ('NAME:' + customers.normalize(ecn) if ecn else '')
            if not ekey:
                continue
            gkey = moves.get(ekey) or ('GU:' + gu if gu else ekey)
            e = entities.setdefault(ekey, {'key': ekey, 'id': ec, 'name': ecn, 'group': gkey, 'lines': 0, 'categories': collections.Counter()})
            e['lines'] += 1
            e['categories'][cat] += 1
            if ecn and not e['name']:
                e['name'] = ecn
            g = groups.setdefault(gkey, {'key': gkey, 'name': '', 'gu': gu if gkey.startswith('GU:') else '', 'entities': set(), 'names': set(), 'lines': 0})
            if gkey.startswith('GU:') and gun and not g['name']:
                g['name'] = str(gun).strip()
            g['entities'].add(ekey)
            g['lines'] += 1
            for d, k in ((by_inst, str(inst or '').strip().upper()), (by_ser, str(ser or '').strip().upper())):
                if k:
                    d.setdefault(k, ekey)
            contract = str(contract or '').strip()
            if contract:
                by_sub.setdefault(contract.upper(), ekey)
            for n in (ecn, gun if gu else ''):
                n = str(n or '').strip()
                if n:
                    by_name.setdefault(customers.normalize(n), ekey if n == ecn else None)
        for g in groups.values():
            if not g['name']:
                ent = max((entities[k] for k in g['entities']), key=lambda e: e['lines'])
                g['name'] = ent['name'] or g['key']
        # Manual groups (customers created by hand, e.g. only in Subscriptions)
        stored = {r[0]: dict(zip(('key', 'name', 'owner', 'notes', 'manual'), r)) for r in c.execute('SELECT key,name,owner,notes,manual FROM cust_groups')}
        for k, s in stored.items():
            if k not in groups and s['manual']:
                groups[k] = {'key': k, 'name': s['name'], 'gu': '', 'entities': set(), 'names': set(), 'lines': 0}

        # ---- Link names from PMC, Subscriptions, quotes and old customer cards ----
        votes = collections.defaultdict(collections.Counter)
        origins = collections.defaultdict(set)   # #230: hvor navnet kommer fra (vises som aliasets kilde på kundekortet)
        try:
            latest = c.execute('SELECT MAX(id) FROM pmc_imports').fetchone()[0]
            for cu, inst, ser in (c.execute('SELECT customer,instance,serial FROM pmc_rows WHERE import_id=?', (latest,)) if latest else []):
                n = str(cu or '').strip()
                if not n:
                    continue
                origins[n].add('PMC-arket')
                e = by_inst.get(str(inst or '').strip().upper()) or by_ser.get(str(ser or '').strip().upper())
                votes[n][e] += 1 if e else 0
                votes[n][None] += 0 if e else 1
        except sqlite3.OperationalError:
            pass
        try:
            for cu, sid in c.execute('SELECT customer,sub_id FROM sub_rows'):
                n = str(cu or '').strip()
                if n:
                    origins[n].add('Subscriptions')
                    e = by_sub.get(str(sid or '').strip().upper())
                    votes[n][e] += 1 if e else 0
                    votes[n][None] += 0 if e else 1
        except sqlite3.OperationalError:
            pass
        try:
            for name, lines in c.execute('SELECT name,lines FROM quotes WHERE COALESCE(deleted,0)=0'):
                n = str(name or '').strip()
                if not n:
                    continue
                origins[n].add('Tilbud')
                try:
                    items = json.loads(lines or '[]')
                except ValueError:
                    items = []
                hit = None
                for ln in items:
                    hit = by_inst.get(str(ln.get('instance') or '').strip().upper()) or by_ser.get(str(ln.get('serial') or '').strip().upper())
                    if hit:
                        break
                votes[n][hit] += 1 if hit else 0
                votes[n][None] += 0 if hit else 1
        except sqlite3.OperationalError:
            pass
        for (n,) in c.execute('SELECT name FROM customer_cards'):
            votes[str(n).strip()][None] += 0
            origins[str(n).strip()].add('Kundekort')
        # #230: debitornumre og aliaser fra Kundematch, QS-navneskift og brugere (kun tilføjelse – fjernede er markeret)
        import debitors
        debs, kaliases = debitors.load_cards(c)
        alias_to = collections.defaultdict(set)
        for gk, al in kaliases.items():
            for a in debitors.match_aliases(al):   # #259: visningsaliaset (Debitor Navn) kobler ikke – som før #259
                alias_to[a['name'].casefold()].add(gk)
        aliases = {r[0].casefold(): r[1] for r in c.execute('SELECT alias,customer FROM customer_aliases')}
        manual = {r[0].casefold(): (r[1], r[2]) for r in c.execute('SELECT name,group_key,entity_key FROM cust_name_links')}

        links, unlinked = {}, []
        for n, v in votes.items():
            if n.casefold() in manual:
                gk, ek = manual[n.casefold()]
                links[n] = {'group': gk, 'entity': ek, 'source': 'manuel'}
                continue
            keyed = [(e, cnt) for e, cnt in v.items() if e and cnt]
            if keyed:
                e = max(keyed, key=lambda t: t[1])[0]
                links[n] = {'group': entities[e]['group'], 'entity': e, 'source': 'Cisco-nøgle (instans/serie/subscription)'}
                continue
            target = aliases.get(n.casefold())
            nn = customers.normalize(target or n)
            if nn in by_name:
                e = by_name[nn]
                if e:
                    links[n] = {'group': entities[e]['group'], 'entity': e, 'source': 'navn' if not target else 'godkendt alias'}
                    continue
                g = next((g for g in groups.values() if customers.normalize(g['name']) == nn), None)
                if g:
                    links[n] = {'group': g['key'], 'entity': '', 'source': 'koncernnavn'}
                    continue
            # #230: et alias på ét kundekort kobler et navn, der ellers ikke kunne kobles (aldrig et andet navns kobling)
            ag = alias_to.get(n.casefold(), set())
            if len(ag) == 1 and next(iter(ag)) in groups:
                links[n] = {'group': next(iter(ag)), 'entity': '', 'source': 'alias på kundekortet'}
                continue
            unlinked.append(n)
        for n, l in links.items():
            l['origin_label'] = ', '.join(sorted(origins.get(n, ()))) or 'Kundenavn'
            if l['source'] == 'manuel':
                l['origin_label'] = 'Tilføjet af en bruger'
        # #230 (spec-svar 1): hovednavnet = hoveddebitorens Debitor Navn fra QS; ellers som før (Cisco-GU-navn / manuelt navn)
        # #259 (beslutning 8): hoveddebitorens Look-Up Customer Name går forud, når det er udfyldt – kun det viste navn
        for k, g in groups.items():
            s0 = stored.get(k, {})
            base = s0.get('name') if s0.get('manual') else g['name']
            g['display'] = debitors.display_name(debs.get(k, [])) or base
            g['debitors'] = [d['no'] for d in debs.get(k, [])]
            g['aliases'] = [a['name'] for a in kaliases.get(k, [])]
        for n, l in links.items():
            if l['group'] in groups:
                groups[l['group']]['names'].add(n)
        data = {'groups': groups, 'entities': entities, 'links': links, 'unlinked': sorted(unlinked, key=str.casefold), 'stored': stored, 'by_sub': by_sub,
                'debs': debs, 'kaliases': kaliases}
        with _LOCK:
            _CACHE['key'], _CACHE['data'] = fp, data
        return data


def migrate_old_cards(db):
    """Move old customer cards (owner/notes) and contacts onto their koncern once they can be linked.
    Runs on every list call; each card is moved only once (cust_card_moves). Nothing is deleted."""
    d = _build(db)
    moved = 0
    with sqlite3.connect(db) as c:
        done = {r[0].casefold() for r in c.execute('SELECT name FROM cust_card_moves')}
        lower = {k.casefold(): v for k, v in d['links'].items()}
        for name, owner, notes in c.execute('SELECT name,owner,notes FROM customer_cards').fetchall():
            if name.casefold() in done or name.casefold() not in lower:
                continue
            l = lower[name.casefold()]
            g = c.execute('SELECT owner,notes FROM cust_groups WHERE key=?', (l['group'],)).fetchone()
            gname = d['groups'].get(l['group'], {}).get('name', '')
            new_notes = g[1] if g else ''
            if notes and notes.strip():
                new_notes = (new_notes + '\n\n' if new_notes else '') + f'[Fra kundekort "{name}"] ' + notes.strip()
            c.execute("INSERT INTO cust_groups(key,name,owner,notes,updated) VALUES(?,?,?,?,?) ON CONFLICT(key) DO UPDATE SET "
                      "owner=CASE WHEN cust_groups.owner='' THEN excluded.owner ELSE cust_groups.owner END, notes=excluded.notes, updated=excluded.updated",
                      (l['group'], gname, owner or '', new_notes, _now()))
            c.execute('INSERT OR IGNORE INTO cust_card_moves(name,group_key,moved) VALUES(?,?,?)', (name, l['group'], _now()))
            moved += 1
        for cid, cu in c.execute("SELECT id,customer FROM customer_contacts WHERE group_key=''").fetchall():
            l = lower.get(str(cu).casefold())
            if l:
                c.execute('UPDATE customer_contacts SET group_key=? WHERE id=?', (l['group'], cid))
    if moved:
        with _LOCK:
            _CACHE['key'] = None
    return moved


def _has(c, table):
    return bool(c.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (table,)).fetchone())


def _pmc_stats(c, names):
    if not names:
        return {}
    import pmc, navstate, eastate
    today = datetime.date.today()
    out = {'lines': 0, 'booked': 0, 'open': 0, 'overdue': 0, 'next': None}
    try:
        latest = c.execute('SELECT MAX(id) FROM pmc_imports').fetchone()[0]
        ea = eastate.load(c)
        q = 'SELECT expiry,customer_status,selection,instance,serial,service FROM pmc_rows WHERE import_id=? AND customer IN (%s)' % ','.join('?' * len(names))
        for exp, st, sel, inst, ser, svc in c.execute(q, [latest] + list(names)):
            if eastate.lookup(ea[0], ea[1], inst, ser, svc):
                continue
            out['lines'] += 1
            st = (st or '').strip()
            iso = pmc.iso_date(exp)
            opt = statuses.is_optout(sel)   # v1.27.0 (#42): Fravalgt (E) går forud – også for Booket
            if statuses.is_booked(st, opt):
                out['booked'] += 1
            elif not statuses.is_closed(st, opt):
                out['open'] += 1
                if len(iso) == 10 and iso < today.isoformat():
                    out['overdue'] += 1
                elif len(iso) == 10 and (out['next'] is None or iso < out['next']):
                    out['next'] = iso
    except sqlite3.OperationalError:
        pass
    return out


def _renewal_stats(c, ids, gu):
    """v1.21.0: same numbers as _pmc_stats, but from the Fornyelsesoverblik (Cisco Service + Licenser, FYRR/PYRR) for the
    koncern's Cisco accounts – also lines that are not in the PMC sheet."""
    import renewal
    out = {'lines': 0, 'booked': 0, 'open': 0, 'overdue': 0, 'next': None, 'licenses': 0, 'source': 'Fornyelsesoverblik'}
    cond, params = [], []
    if ids:
        cond.append('customer_id IN (%s)' % ','.join('?' * len(ids)))
        params += list(ids)
    if gu:
        cond.append('gu=?')
        params.append(gu)
    if not cond:
        return out
    today = datetime.date.today().isoformat()
    try:
        for end, st, rule, cat, nav in c.execute(f"SELECT end_iso,customer_status,rule,category,nav FROM renewal_rows WHERE {renewal.work_where()} AND ({' OR '.join(cond)})", params):
            out['lines'] += 1
            out['licenses'] += cat == 'license'
            st = (st or '').strip()
            opt = statuses.is_optout(nav)   # v1.27.0 (#42)
            if statuses.is_booked(st, opt):
                out['booked'] += 1
            elif not statuses.is_closed(st, opt):
                out['open'] += 1
                if end and end < today:
                    out['overdue'] += 1
                elif end and (out['next'] is None or end < out['next']):
                    out['next'] = end
    except sqlite3.OperationalError:
        pass
    return out


def list_groups(db, q=''):
    migrate_old_cards(db)
    d = _build(db)
    q = str(q or '').strip().casefold()
    with sqlite3.connect(db) as c:
        contacts = collections.Counter(r[0] for r in c.execute("SELECT group_key FROM customer_contacts WHERE group_key<>''"))
    out = []
    for g in d['groups'].values():
        # #230: søgningen finder også debitornummer, hovednavn fra QS og aliaser
        hay = ' '.join([g['name'], g.get('display', ''), g['gu']] + [d['entities'][e]['name'] + ' ' + d['entities'][e]['id'] for e in g['entities']] +
                       list(g['names']) + list(g.get('debitors') or ()) + list(g.get('aliases') or ())).casefold()
        if q and q not in hay:
            continue
        stored = d['stored'].get(g['key'], {})
        debs = d.get('debs', {}).get(g['key'], [])
        new_qs = next((str(x['added'] or '')[:10] for x in debs if x['source'] == 'qs_new'), '')
        out.append({'key': g['key'], 'name': g.get('display') or (stored.get('name') if stored.get('manual') else g['name']), 'gu': g['gu'], 'entities': len(g['entities']),
                    'names': len(g['names']), 'contacts': contacts.get(g['key'], 0), 'lines': g['lines'], 'owner': stored.get('owner', ''), 'manual': bool(stored.get('manual')),
                    'debitors': list(g.get('debitors') or ()), 'new_from_qs': new_qs})
    out.sort(key=lambda x: (-x['lines'], x['name'].casefold()))
    return {'groups': out[:400], 'total': len(out), 'unlinked': len(d['unlinked'])}


def unlinked(db):
    d = _build(db)
    return {'names': d['unlinked'][:1000], 'total': len(d['unlinked']),
            'groups': sorted(({'key': g['key'], 'name': g['name']} for g in d['groups'].values()), key=lambda x: x['name'].casefold())}


def _sub_entity(d, sid, customer):
    """(group, entity) for a subscription: Cisco subscription ID first, then the customer name link."""
    e = d['by_sub'].get(str(sid or '').strip().upper())
    if e and e in d['entities']:
        return d['entities'][e]['group'], e
    link = d['links'].get(str(customer or '').strip())
    if link:
        return link['group'], link.get('entity') or ''
    return None, ''


def scope(db, key, entity=''):
    """v1.15.0: what belongs to a koncern – or to one selskab (Cisco End Customer ID) under it.
    Returns CCW-R keys (End Customer IDs and normalised names for lines without ID) and subscription IDs."""
    d = _build(db)
    g = d['groups'].get(key)
    if not g:
        raise ValueError('Koncernen blev ikke fundet')
    entity = str(entity or '').strip()
    if entity and entity not in g['entities']:
        raise ValueError('Selskabet hører ikke til koncernen')
    ents = {entity} if entity else set(g['entities'])
    ids = sorted({d['entities'][e]['id'] for e in ents if d['entities'][e]['id']})
    names = sorted({e[5:] for e in ents if e.startswith('NAME:')})
    subs = set()
    with sqlite3.connect(db) as c:
        try:
            for sid, cu in c.execute('SELECT sub_id,customer FROM sub_rows'):
                gk, ek = _sub_entity(d, sid, cu)
                if gk == key and (not entity or ek == entity):
                    subs.add(sid)
        except sqlite3.OperationalError:
            pass
    return {'group': key, 'entity': entity, 'ids': ids, 'names': names, 'subs': subs}


def detail(db, key):
    migrate_old_cards(db)
    d = _build(db)
    g = d['groups'].get(key)
    if not g:
        raise ValueError('Koncernen blev ikke fundet')
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        stored = c.execute('SELECT * FROM cust_groups WHERE key=?', (key,)).fetchone()
        names = sorted(g['names'], key=str.casefold)
        contacts = [dict(r) for r in c.execute("SELECT * FROM customer_contacts WHERE group_key=? ORDER BY entity_key<>'', name", (key,))]
        pmc_stats = _pmc_stats(c, names)
        try:
            import renewal
            if renewal.active(c):
                renewal.rebuild(db)
                pmc_stats = _renewal_stats(c, [d['entities'][e]['id'] for e in g['entities'] if d['entities'][e]['id']], g['gu'])
        except sqlite3.OperationalError:
            pass
        subs, sub_by_entity = [], collections.Counter()
        try:
            for r in c.execute('SELECT sub_id,customer,offer,agent,status,renewal,end FROM sub_rows ORDER BY renewal'):
                gk, ek = _sub_entity(d, r['sub_id'], r['customer'])
                if gk == key:
                    subs.append(dict(r))
                    sub_by_entity[ek] += 1
        except sqlite3.OperationalError:
            pass
        quotes = []
        try:
            quotes = [dict(r) for r in c.execute('SELECT id,name,draft,version,status,owner,created FROM quotes WHERE COALESCE(deleted,0)=0 AND name IN (%s) ORDER BY id DESC LIMIT 60' % ','.join('?' * len(names)), names)] if names else []
        except sqlite3.OperationalError:
            pass
        ccwr = collections.Counter()
        next_end = None
        ents = [d['entities'][e] for e in g['entities']]
        if ents:
            ids = [e['id'] for e in ents if e['id']]
            if ids:
                for cat, n, nxt in c.execute("SELECT category,COUNT(*),MIN(CASE WHEN end_date_iso>=? THEN end_date_iso END) FROM ccwr_lines WHERE in_latest=1 AND end_customer_id IN (%s) GROUP BY category" % ','.join('?' * len(ids)),
                                             [datetime.date.today().isoformat()] + ids):
                    ccwr[cat] = n
                    if nxt and (next_end is None or nxt < next_end):
                        next_end = nxt
    ea = None
    try:
        import ea_engine
        x = ea_engine.customer_detail(db, key)
        has = [x['archs'][k]['label'] for k in ea_engine.ARCHS if x['archs'][k]['has_ea']] + (['Services'] if x['services']['has_ea'] else [])
        best = sorted([(x['archs'][k]['label'] + ' EA', x['archs'][k]['score']) for k in ea_engine.ARCHS if not x['archs'][k]['has_ea']] +
                      ([('Services EA', x['services']['score'])] if not x['services']['has_ea'] else []), key=lambda t: -t[1])
        ea = {'has': has, 'best': [{'type': t, 'score': s} for t, s in best[:2] if s > 0], 'status': x.get('status', ''), 'note': x.get('note', '')}
    except Exception:
        ea = None
    import debitors
    disp = g.get('display') or (stored['name'] if stored and stored['manual'] else g['name'])
    km = debitors.card_info(None, key, g, d['links'], d['entities'], d.get('debs', {}), d.get('kaliases', {}), disp)
    km['base_name'] = stored['name'] if stored and stored['manual'] else g['name']
    return {'key': key, 'name': disp, 'gu': g['gu'], 'manual': bool(stored and stored['manual']), 'kundematch': km,
            'owner': stored['owner'] if stored else '', 'notes': stored['notes'] if stored else '',
            'entities': sorted(({'key': e['key'], 'id': e['id'], 'name': e['name'], 'lines': e['lines'], 'service': e['categories'].get('service', 0),
                                 'license': e['categories'].get('license', 0), 'subscription': e['categories'].get('subscription', 0),
                                 'subs': sub_by_entity.get(e['key'], 0)} for e in ents), key=lambda e: -e['lines']),
            'names': [{'name': n, 'source': d['links'][n]['source']} for n in names],
            'contacts': contacts, 'pmc': pmc_stats, 'ccwr': dict(ccwr), 'next_end': next_end, 'subscriptions': subs[:100], 'sub_total': len(subs),
            'subs_unassigned': sub_by_entity.get('', 0),
            'quotes': quotes, 'ea': ea}


def _clean(d, k, n):
    v = str(d.get(k, '') or '').strip()
    if len(v) > n:
        raise ValueError(k + ' er for lang')
    return v


def save_group(db, d):
    key = _clean(d, 'key', 200)
    if not key:
        raise ValueError('Koncern mangler')
    name = _clean(d, 'name', 160)
    with sqlite3.connect(db) as c:
        c.execute("INSERT INTO cust_groups(key,name,owner,notes,updated) VALUES(?,?,?,?,?) ON CONFLICT(key) DO UPDATE SET owner=excluded.owner,notes=excluded.notes,"
                  "name=CASE WHEN cust_groups.manual=1 AND excluded.name<>'' THEN excluded.name ELSE cust_groups.name END,updated=excluded.updated",
                  (key, name, _clean(d, 'owner', 100), _clean(d, 'notes', 10000), _now()))
    return {'ok': True}


def link_name(db, d):
    """Link an unlinked customer name to a koncern – or create a manual koncern for it."""
    name = _clean(d, 'name', 160)
    gkey = _clean(d, 'group_key', 200)
    if not name:
        raise ValueError('Kundenavn mangler')
    with sqlite3.connect(db) as c:
        if d.get('create'):
            n = c.execute("SELECT COUNT(*) FROM cust_groups WHERE manual=1").fetchone()[0] + 1
            gkey = f'MAN:{n}'
            while c.execute('SELECT 1 FROM cust_groups WHERE key=?', (gkey,)).fetchone():
                n += 1
                gkey = f'MAN:{n}'
            c.execute("INSERT INTO cust_groups(key,name,manual,updated) VALUES(?,?,1,?)", (gkey, name, _now()))
        if not gkey:
            raise ValueError('Vælg en koncern')
        c.execute("INSERT INTO cust_name_links(name,group_key,entity_key,source,changed) VALUES(?,?,?,'manual',?) ON CONFLICT(name) DO UPDATE SET group_key=excluded.group_key,entity_key=excluded.entity_key,changed=excluded.changed",
                  (name, gkey, _clean(d, 'entity_key', 200), _now()))
        c.execute("UPDATE customer_contacts SET group_key=? WHERE group_key='' AND customer=? COLLATE NOCASE", (gkey, name))
    return {'ok': True, 'group_key': gkey}


def move_entity(db, d):
    ekey, gkey = _clean(d, 'entity_key', 200), _clean(d, 'group_key', 200)
    if not ekey or not gkey:
        raise ValueError('Vælg selskab og koncern')
    with sqlite3.connect(db) as c:
        c.execute('INSERT INTO cust_entity_moves(entity_key,group_key,changed) VALUES(?,?,?) ON CONFLICT(entity_key) DO UPDATE SET group_key=excluded.group_key,changed=excluded.changed', (ekey, gkey, _now()))
    return {'ok': True}


def save_contact(db, d):
    gkey = _clean(d, 'group_key', 200)
    name = _clean(d, 'name', 120)
    if not gkey or not name:
        raise ValueError('Koncern og kontaktnavn er påkrævet')
    group_name = _clean(d, 'group_name', 160)
    vals = (group_name or gkey, gkey, _clean(d, 'entity_key', 200), name, _clean(d, 'email', 200), _clean(d, 'phone', 60), _clean(d, 'role', 100),
            _clean(d, 'product_area', 120), _clean(d, 'subscription_id', 100), _clean(d, 'notes', 2000))
    with sqlite3.connect(db) as c:
        if d.get('id'):
            row = c.execute('SELECT group_key FROM customer_contacts WHERE id=?', (int(d['id']),)).fetchone()
            if not row or row[0] != gkey:
                raise ValueError('Kontaktpersonen findes ikke på koncernen')
            c.execute('UPDATE customer_contacts SET customer=?,group_key=?,entity_key=?,name=?,email=?,phone=?,role=?,product_area=?,subscription_id=?,notes=? WHERE id=?', vals + (int(d['id']),))
        else:
            c.execute('INSERT INTO customer_contacts(customer,group_key,entity_key,name,email,phone,role,product_area,subscription_id,notes) VALUES(?,?,?,?,?,?,?,?,?,?)', vals)
    return {'ok': True}
