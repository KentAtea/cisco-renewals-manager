"""v1.37.0 (#74, PR 2): sammenhold en gentegningskladde med Ciscos CCWR-tilbudseksport.

Ejerens beslutninger 23-10-2026 (#74, kommentar 6358776945) og 24-10-2026 (foreløbigt fravalg, 6383065769/6383113239):
* Filen er den samme CCWR-tilbudseksport, som Renewal-tilbud oprettes fra (app.parse_xlsx genbruges).
* Forhåndsvisning før noget gemmes. Match kun på instansnummer, ellers serienummer + produkt – aldrig kundenavn.
* Fire grupper: Stemmer · I kurven, men ikke i filen · I filen, men ikke i kurven · Ændret dato.
* "I filen, men ikke i kurven": flueben sat på forhånd. Ligger linjen i en anden åben gentegningskladde, vælger brugeren
  "Flyt hertil" eller "Læg også her" (fristen følger baskets._new_deadline, TODO 47). Booket (låst) linje er gråtonet,
  ukendt linje viser "hent ny Cisco-import" – ingen af dem kan vælges.
* "I kurven, men ikke i filen": et valg pr. linje (intet forvalgt):
  - Fravælg (årsag fra den faste liste i statuses.py) – gemmes kun som FORELØBIGT på kladdelinjen. Der skrives ingen
    status; linjen er fortsat I gang (afledt, "Foreløbigt fravalgt i gentegningskladde GK-…"). Det endelige fravalg sker ved
    booking af tilbuddet fra kladden (#75, v1.38.0).
  - Fjern fra gentegningskladden (årsag "Ikke med i Cisco-eksporten") – kun tilknytningen fjernes, intet slettes.
  - Behold – markeres "Mangler i Cisco-eksporten".
  Bookede (låste) linjer kan ikke ændres.
* Flere runder: samme kladde kan sammenholdes flere gange; den NYESTE sammenholdning gælder (markeringerne), tidligere
  runder bevares som historik.
* Alt i én gemning med aktivitetslog. Fejler noget, gemmes intet. Ciscos data ændres ikke, og der skrives aldrig en status.

Modulet rører ikke quote_sync, booking, bookinglås eller "Annullér booking"."""
import datetime
import hashlib
import json
import secrets
import sqlite3
import threading
import time

import baskets
import history
import periods

GROUPS = ('match', 'missing', 'extra', 'date')
GROUP_LABELS = {'match': 'Stemmer', 'missing': 'I gentegningskladden, men ikke i filen', 'extra': 'I filen, men ikke i gentegningskladden',
                'date': 'Ændret dato'}
REMOVE_REASON = 'Ikke med i Cisco-eksporten'
KEEP_LABEL = 'Mangler i Cisco-eksporten'
PENDING_LABEL = 'Foreløbigt fravalgt i gentegningskladde'
MAX_FILE_LINES = 5000
STAGE_TTL = 1800          # en forhåndsvisning kan bekræftes i op til 30 minutter
_STAGE = {}
_LOCK = threading.Lock()


class Conflict(baskets.Conflict):
    """Data er ændret siden forhåndsvisningen (eller den er udløbet). Intet er ændret; den nye plan følger med."""


def setup(c):
    c.execute("CREATE TABLE IF NOT EXISTS basket_compares (id INTEGER PRIMARY KEY, basket_id INTEGER NOT NULL, run_no INTEGER NOT NULL, "
              "file_name TEXT NOT NULL DEFAULT '', file_sha TEXT NOT NULL DEFAULT '', quote_number TEXT NOT NULL DEFAULT '', "
              "created_at TEXT NOT NULL, created_by TEXT NOT NULL DEFAULT '', counts TEXT NOT NULL DEFAULT '{}')")
    c.execute('CREATE UNIQUE INDEX IF NOT EXISTS basket_compares_run ON basket_compares(basket_id, run_no)')
    c.execute("CREATE TABLE IF NOT EXISTS basket_compare_lines (id INTEGER PRIMARY KEY, compare_id INTEGER NOT NULL, grp TEXT NOT NULL, "
              "ident TEXT NOT NULL DEFAULT '', member_id INTEGER, instance TEXT NOT NULL DEFAULT '', serial TEXT NOT NULL DEFAULT '', "
              "product TEXT NOT NULL DEFAULT '', customer TEXT NOT NULL DEFAULT '', file_start TEXT NOT NULL DEFAULT '', "
              "file_end TEXT NOT NULL DEFAULT '', cisco_end TEXT NOT NULL DEFAULT '', state TEXT NOT NULL DEFAULT '', "
              "decision TEXT NOT NULL DEFAULT '', reason TEXT NOT NULL DEFAULT '', note TEXT NOT NULL DEFAULT '')")
    c.execute('CREATE INDEX IF NOT EXISTS basket_compare_lines_run ON basket_compare_lines(compare_id)')
    c.execute('CREATE INDEX IF NOT EXISTS basket_compare_lines_member ON basket_compare_lines(member_id)')
    # #75 PR B (v1.38.0): CCW-R-filens linjer (med Ciscos priser og datoer) gemmes på sammenholdningen, så et tilbud kan
    # oprettes fra kladden. members = kladdens aktive tilknytninger (id'er) lige efter sammenholdningen – ændres kladden
    # bagefter, skal den sammenholdes igen, før der oprettes et tilbud. Sammenholdninger fra før v1.38.0 har ingen fillinjer.
    c.execute("CREATE TABLE IF NOT EXISTS basket_compare_file_lines (id INTEGER PRIMARY KEY, compare_id INTEGER NOT NULL, seq INTEGER NOT NULL, "
              "line TEXT NOT NULL DEFAULT '{}')")
    c.execute('CREATE INDEX IF NOT EXISTS basket_compare_file_lines_run ON basket_compare_file_lines(compare_id, seq)')
    if 'members' not in {r[1] for r in c.execute('PRAGMA table_info(basket_compares)')}:
        c.execute("ALTER TABLE basket_compares ADD COLUMN members TEXT NOT NULL DEFAULT ''")
    # Kun tilføjelse: en sammenholdning er historik og kan hverken ændres eller slettes.
    for t in ('basket_compares', 'basket_compare_lines', 'basket_compare_file_lines'):
        c.execute(f"CREATE TRIGGER IF NOT EXISTS {t}_no_delete BEFORE DELETE ON {t} BEGIN SELECT RAISE(ABORT,'En sammenholdning kan ikke slettes'); END")
        c.execute(f"CREATE TRIGGER IF NOT EXISTS {t}_no_update BEFORE UPDATE ON {t} BEGIN SELECT RAISE(ABORT,'En sammenholdning kan ikke ændres'); END")


def _has(c):
    return bool(c.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='basket_compare_lines'").fetchone())


def _now():
    return datetime.datetime.now().isoformat(timespec='seconds')


def _d(v):
    try:
        return datetime.date.fromisoformat(str(v or '')[:10])
    except ValueError:
        return None


# ---------------------------------------------------------------- markeringer fra den nyeste sammenholdning
def latest_marks(c, basket_id=None):
    """{tilknytnings-id: {'decision','reason','grp','run_no','compared_at'}} fra hver kladdes NYESTE sammenholdning.
    Bruges af kladdesiden og Fornyelsesoverblikket (baskets.active_map). Kun linjer i den nyeste runde får en markering."""
    if not _has(c):
        return {}
    where, params = '', []
    if basket_id is not None:
        where, params = ' WHERE basket_id=?', [int(basket_id)]
    newest = c.execute('SELECT basket_id,MAX(id) FROM basket_compares' + where + ' GROUP BY basket_id', params).fetchall()
    out = {}
    for _bid, cid in newest:
        run = c.execute('SELECT run_no,created_at FROM basket_compares WHERE id=?', (cid,)).fetchone()
        for mid, grp, decision, reason in c.execute('SELECT member_id,grp,decision,reason FROM basket_compare_lines WHERE compare_id=? AND member_id IS NOT NULL', (cid,)):
            out[mid] = {'grp': grp, 'decision': decision, 'reason': reason, 'run_no': run[0], 'compared_at': run[1]}
    return out


def runs(c, basket_id):
    """Historikken: alle sammenholdninger af kladden (nyeste først)."""
    if not _has(c):
        return []
    out = []
    for r in c.execute('SELECT id,run_no,file_name,file_sha,quote_number,created_at,created_by,counts FROM basket_compares WHERE basket_id=? ORDER BY id DESC',
                       (int(basket_id),)):
        out.append({'id': r[0], 'run_no': r[1], 'file_name': r[2], 'file_sha': r[3][:12], 'quote_number': r[4], 'created_at': r[5],
                    'created_by': r[6], 'counts': json.loads(r[7] or '{}')})
    for i, r in enumerate(out):
        r['current'] = i == 0
    return out


def run_lines(c, compare_id):
    cur = c.cursor()
    cur.row_factory = sqlite3.Row
    return [dict(r) for r in cur.execute('SELECT * FROM basket_compare_lines WHERE compare_id=? ORDER BY grp, customer, product, id', (int(compare_id),))]


# ---------------------------------------------------------------- matchning
def _is_minor(ln):
    return 'minor' in str(ln.get('major_minor') or '').strip().casefold()


def _find_rows(c, ln):
    """Overbliks-hovedlinjer for en fillinje: instansnummer – ellers serienummer + produkt. Aldrig kundenavn."""
    import renewal
    cur = c.cursor()
    cur.row_factory = sqlite3.Row
    inst = renewal.num_key(ln.get('instance'))
    if inst:
        return [dict(r) for r in cur.execute('SELECT * FROM renewal_rows WHERE minor=0 AND instance_n=?', (inst,))], 'instance'
    ser = renewal.num_key(ln.get('serial'))
    if not ser:
        return [], 'none'
    prod = history._norm(ln.get('product'))
    rows = [dict(r) for r in cur.execute('SELECT * FROM renewal_rows WHERE minor=0 AND serial_n=?', (ser,))]
    return [r for r in rows if history._norm(r.get('product')) == prod], 'serial'


def _members(c, b):
    """Kladdens aktive tilknytninger i linjernes NUVÆRENDE fornyelse (tidligere fornyelser er historik og sammenholdes ikke)."""
    out = []
    for m in [dict(r) for r in c.execute("SELECT * FROM basket_lines WHERE basket_id=? AND removed_at='' ORDER BY id", (b['id'],))]:
        r = baskets._row_for_ident(c, m['ident'])
        cur = str((r or {}).get('end_iso') or '')[:10]
        ref = cur or baskets._known_newest_c(c, m['ident'])   # samme grundlag som visningen og flytning
        if r and ref and m['period'] and periods.is_new(m['period'], ref):
            continue
        m['_row'] = r
        out.append(m)
    return out


def _locked(r):
    import statuses
    return bool(r) and (r.get('customer_status') or '').strip() in statuses.BOOKED


def _date_changed(file_start, cisco_end):
    """Ændret dato (ejerens beslutning 25-10-2026, #74): CCWR-linjens start ligger mere end 1 dag fra dagen efter Ciscos
    nuværende slutdato (±1 dag tæller som Stemmer), fx tilpasset til en fælles udløbsdato i CCWR. Kun en markering. Mangler en af datoerne, kan det ikke afgøres (linjen tæller som Stemmer)."""
    a, b = _d(file_start), _d(cisco_end)
    return bool(a and b and abs((a - (b + datetime.timedelta(days=1))).days) > 1)


def _label(x):
    return x.get('instance') or x.get('serial') or x.get('product') or x.get('ident') or ''


def plan(c, b, lines):
    """Forhåndsvisningen: de fire grupper + linjer, der springes over. Skriver intet. 'key' er en kontrolnøgle over alt,
    der afgør handlingerne – bekræftelsen afvises, hvis den har ændret sig imens."""
    members = _members(c, b)
    by_ident = {m['ident']: m for m in members}
    groups = {g: [] for g in GROUPS}
    skipped, seen = [], {}
    for ln in lines:
        if _is_minor(ln):
            skipped.append({'line': _label(ln), 'reason': 'Minor-linje – følger sin hovedlinje'})
            continue
        rows, how = _find_rows(c, ln)
        base = {'instance': str(ln.get('instance') or '').strip(), 'serial': str(ln.get('serial') or '').strip(),
                'product': str(ln.get('product') or '').strip(), 'customer': str(ln.get('end_customer') or '').strip(),
                'file_start': ln.get('start_iso') or '', 'file_end': ln.get('end_iso') or '', 'line_type': ln.get('line_type') or ''}
        if how == 'none':
            skipped.append({'line': _label(base), 'reason': 'Linjen har hverken instans- eller serienummer'})
            continue
        if len(rows) == 1:
            r = rows[0]
            ident = r['ident']
        else:
            r = None
            ident = history.ident(base['instance'], base['serial'], base['product'])
        if base['line_type'] == 'NEW':
            # Gennemgang af PR #119 (P2): ny dækning holdes helt adskilt fra fornyelsesmatch og dubletnøgler. Den kan aldrig
            # matche et kladdemedlem eller "forbruge" en RENEW-linje med samme nummer – filrækkefølgen afgør intet.
            if ('N', ident) in seen:
                skipped.append({'line': _label(base), 'reason': 'Står flere gange i filen – første forekomst bruges'})
                continue
            seen[('N', ident)] = True
            groups['extra'].append(dict(base, ident=ident, member_id=None, cisco_end=str((r or {}).get('end_iso') or '')[:10],
                                        state='new_coverage', note='Ny dækning (NEW) – ikke en fornyelse i overblikket'))
            continue
        if ident in seen:
            skipped.append({'line': _label(base), 'reason': 'Står flere gange i filen – første forekomst bruges'})
            continue
        seen[ident] = True
        m = by_ident.get(ident)
        if m is not None:
            mr = m.get('_row') or r
            cisco_end = str((mr or {}).get('end_iso') or '')[:10] or m['period']
            item = dict(base, ident=ident, member_id=m['id'], cisco_end=cisco_end, customer=(mr or {}).get('customer') or m['customer'] or base['customer'])
            groups['date' if _date_changed(base['file_start'], cisco_end) else 'match'].append(item)
            continue
        item = dict(base, ident=ident, member_id=None, cisco_end=str((r or {}).get('end_iso') or '')[:10])
        if len(rows) > 1:
            item.update(state='ambiguous', note='Flere linjer i programmet passer – kan ikke afgøres sikkert')
        elif r is None:
            item.update(state='unknown', note='Ukendt i programmet – hent ny Cisco-import')
        elif _locked(r):
            item.update(state='locked', note='Booket (låst) – kan ikke lægges i gentegningskladden', customer=r.get('customer') or base['customer'])
        else:
            others = [dict(o) for o in c.execute("SELECT l.*,b.number,b.name AS bname FROM basket_lines l JOIN baskets b ON b.id=l.basket_id "
                                                 "WHERE l.ident=? AND l.removed_at='' AND b.state='open' AND l.basket_id<>?", (ident, b['id']))]
            others = baskets._current(others, str(r.get('end_iso') or '')[:10])
            item.update(state='selectable', customer=r.get('customer') or base['customer'], rid=r.get('rid'),
                        others=[{'member_id': o['id'], 'basket_id': o['basket_id'], 'number': o['number'], 'name': o['bname']} for o in others])
        groups['extra'].append(item)
    matched = {x['member_id'] for g in ('match', 'date') for x in groups[g]}
    for m in members:
        if m['id'] in matched:
            continue
        r = m.get('_row')
        item = {'ident': m['ident'], 'member_id': m['id'], 'instance': m['instance'], 'serial': m['serial'], 'product': m['product'],
                'customer': (r or {}).get('customer') or m['customer'], 'cisco_end': str((r or {}).get('end_iso') or '')[:10] or m['period'],
                'file_start': '', 'file_end': '', 'status': (r or {}).get('customer_status') or ''}
        if _locked(r):
            item.update(state='locked', note='Booket (låst) – kan ikke ændres')
        else:
            item['state'] = 'choice'
        groups['missing'].append(item)
    for g in GROUPS:
        groups[g].sort(key=lambda x: (x.get('customer') or '', x.get('product') or '', _label(x)))
    counts = {g: len(groups[g]) for g in GROUPS}
    counts['skipped'] = len(skipped)
    essence = {g: [(x['ident'], x.get('member_id'), x.get('state', ''), x.get('cisco_end', ''), x.get('file_start', ''),
                    [o['member_id'] for o in x.get('others') or []]) for x in groups[g]] for g in GROUPS}
    # Gennemgang af PR #119 (P2): kladdens seneste sammenholdning indgår, så en ny gemt runde (også én, der kun ændrer
    # markeringer) gør alle andre forhåndsvisninger forældede. Kontrolleres i confirm under samme skrivelås som gemningen.
    rev = c.execute('SELECT COALESCE(MAX(id),0) FROM basket_compares WHERE basket_id=?', (b['id'],)).fetchone()[0] if _has(c) else 0
    key = hashlib.sha256(json.dumps([b['id'], b['state'], rev, essence], sort_keys=True, default=str).encode()).hexdigest()[:24]
    return {'basket': {'id': b['id'], 'number': b['number'], 'name': b['name']}, 'groups': groups, 'counts': counts, 'skipped': skipped,
            'key': key, 'labels': GROUP_LABELS, 'reasons': list(_reasons()), 'remove_reason': REMOVE_REASON, 'keep_label': KEEP_LABEL}


def _reasons():
    import statuses
    return statuses.DECLINED_STATUSES


# ---------------------------------------------------------------- forhåndsvisning
def _stage_put(entry):
    now = time.time()
    with _LOCK:
        for k in [k for k, v in _STAGE.items() if now - v['at'] > STAGE_TTL]:
            _STAGE.pop(k, None)
        while len(_STAGE) >= 20:
            _STAGE.pop(min(_STAGE, key=lambda k: _STAGE[k]['at']), None)
        tok = secrets.token_urlsafe(18)
        _STAGE[tok] = dict(entry, at=now)
        return tok


def _stage_get(tok):
    with _LOCK:
        e = _STAGE.get(str(tok or ''))
        if not e or time.time() - e['at'] > STAGE_TTL:
            _STAGE.pop(str(tok or ''), None)
            return None
        return e


def preview(db, basket_id, lines, file_name='', file_sha='', quote_number=''):
    """Forhåndsvisning af sammenholdningen. Intet gemmes. Returnerer planen og en token til bekræftelsen."""
    import renewal
    if not isinstance(lines, list):
        raise ValueError('Filen kunne ikke læses som en CCWR-tilbudseksport')
    if len(lines) > MAX_FILE_LINES:
        raise ValueError(f'Filen har {len(lines):,} linjer. Højst {MAX_FILE_LINES:,} linjer kan sammenholdes ad gangen.'.replace(',', '.'))
    renewal.rebuild(db)
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        b = baskets._basket(c, basket_id)
        p = plan(c, b, lines)
    p['token'] = _stage_put({'basket_id': b['id'], 'lines': lines, 'file_name': str(file_name or '')[:200], 'file_sha': file_sha,
                             'quote_number': str(quote_number or '')[:80]})
    p['file_name'], p['quote_number'] = str(file_name or '')[:200], str(quote_number or '')[:80]
    return p


# ---------------------------------------------------------------- bekræft (alt eller intet)
def _choices(data, p):
    """Valider brugerens valg mod planen. Alle linjer i "I gentegningskladden, men ikke i filen" (undtagen låste) skal have et
    valg; "Fravælg" kræver en årsag fra den faste liste. En valgt fillinje, der ligger i en anden kladde, kræver Flyt/Læg også."""
    missing = {str(k): v for k, v in (data.get('missing') or {}).items()}
    extra = {str(k): v for k, v in (data.get('extra') or {}).items()}
    reasons = set(_reasons())
    todo_missing, todo_extra, errors = [], [], []
    selectable = {x['ident'] for x in p['groups']['extra'] if x.get('state') == 'selectable'}
    for x in p['groups']['missing']:
        if x['state'] != 'choice':
            continue
        ch = missing.get(str(x['member_id'])) or {}
        act = ch.get('action')
        if act not in ('decline', 'remove', 'keep'):
            errors.append(f"{_label(x)}: vælg Fravælg, Fjern eller Behold")
            continue
        reason = str(ch.get('reason') or '').strip()
        if act == 'decline' and reason not in reasons:
            errors.append(f"{_label(x)}: vælg en fravalgsårsag fra listen")
            continue
        todo_missing.append((x, act, reason if act == 'decline' else (REMOVE_REASON if act == 'remove' else KEEP_LABEL)))
    for x in p['groups']['extra']:
        ch = extra.get(x['ident'])
        if x.get('state') != 'selectable':
            if ch and ch.get('add') and x['ident'] not in selectable:   # en NEW-linje deler nøgle med sin fornyelse
                errors.append(f"{_label(x)}: kan ikke vælges ({x.get('note')})")
            continue
        if ch is None:
            ch = {'add': True}   # flueben sat på forhånd
        if not ch.get('add'):
            todo_extra.append((x, 'skip'))
            continue
        mode = ch.get('mode') or ''
        if x.get('others'):
            if mode not in ('move', 'also'):
                errors.append(f"{_label(x)}: ligger i {', '.join(o['number'] for o in x['others'])} – vælg Flyt hertil eller Læg også her")
                continue
        else:
            mode = 'add'
        todo_extra.append((x, mode))
    if errors:
        raise ValueError('Sammenholdningen kan ikke gemmes endnu: ' + '; '.join(errors[:8]) + (f' (og {len(errors) - 8} flere)' if len(errors) > 8 else '') + '. Intet er gemt.')
    return todo_missing, todo_extra


def confirm(db, data, actor=''):
    """Gem sammenholdningen og brugerens valg i ÉN transaktion med aktivitetslog. Fejler noget, gemmes intet.
    Der skrives aldrig en status, og Ciscos data ændres ikke."""
    import renewal
    st = _stage_get(data.get('token'))
    if not st:
        raise Conflict('Forhåndsvisningen er udløbet (eller programmet er genstartet). Læg filen ind igen. Intet er gemt.')
    renewal.rebuild(db)
    c = baskets._begin(db)
    ok = False
    try:
        b = baskets._basket(c, st['basket_id'])
        if data.get('basket_id') and int(data['basket_id']) != b['id']:
            raise ValueError('Forhåndsvisningen hører til en anden gentegningskladde. Intet er gemt.')
        p = plan(c, b, st['lines'])
        if str(data.get('key') or '') != p['key']:
            raise Conflict('Gentegningskladden eller Ciscos data er ændret siden forhåndsvisningen. Se den nye forhåndsvisning, og bekræft igen. Intet er gemt.',
                           plan=dict(p, token=data.get('token'), file_name=st['file_name'], quote_number=st['quote_number']))
        todo_missing, todo_extra = _choices(data, p)
        stamp = _now()
        who = str(actor or '')[:baskets.OWNER_MAX]
        run_no = (c.execute('SELECT COALESCE(MAX(run_no),0) FROM basket_compares WHERE basket_id=?', (b['id'],)).fetchone()[0] or 0) + 1
        done = {'added': 0, 'moved': 0, 'removed': 0, 'declined_pending': 0, 'kept': 0, 'skipped_extra': 0}
        decisions = {}
        # 1) I filen, men ikke i kladden: læg i kladden (flyt eller læg også) – samme regler som "Flyt til gentegningskladde"
        for x, mode in todo_extra:
            if mode == 'skip':
                decisions[x['ident']] = ('skip', 'Fravalgt i sammenholdningen (ikke lagt i)')
                done['skipped_extra'] += 1
                continue
            r = baskets._row_for_ident(c, x['ident'])
            ln = baskets._line_from_row(r)
            ln['period'] = baskets._anchor(c, ln['ident'], ln['cur'])
            rm = []
            if mode == 'move':
                rm = [dict(o) for o in c.execute("SELECT l.*,b.number,b.name AS bname FROM basket_lines l JOIN baskets b ON b.id=l.basket_id "
                                                 f"WHERE l.id IN ({','.join('?' * len(x['others']))}) AND l.removed_at=''",
                                                 [o['member_id'] for o in x['others']])]
            dl = baskets._new_deadline(c, b['id'], ln, rm, stamp)
            for o in rm:
                c.execute("UPDATE basket_lines SET removed_at=?,removed_by=?,removed_reason=? WHERE id=? AND removed_at=''",
                          (stamp, who, f"Flyttet til {b['number']} (sammenholdning med CCWR-eksport)"[:baskets.REASON_MAX], o['id']))
                baskets._log_basket(c, {'number': o['number'], 'name': o['bname'], 'gu_name': ''}, 'basket_line_removed', customer=ln['customer'],
                                    reason=f"Flyttet til {b['number']}", details=baskets._line_details(ln))
            cur = c.execute('INSERT INTO basket_lines(basket_id,ident,period,customer,customer_id,gu,product,serial,instance,added_at,added_by,deadline) '
                            'VALUES(?,?,?,?,?,?,?,?,?,?,?,?)',
                            (b['id'], ln['ident'], ln['period'], ln['customer'], ln['customer_id'], ln['gu'], ln['product'], ln['serial'], ln['instance'],
                             stamp, who, dl))
            x['_new_member'] = cur.lastrowid
            baskets._log_basket(c, b, 'basket_line_added', customer=ln['customer'],
                                reason=('Fra CCWR-eksporten' + (f" · flyttet fra {', '.join(o['number'] for o in rm)}" if rm else '')),
                                details=baskets._line_details(ln))
            if rm:
                baskets._log_line(c, ln, 'basket_line_moved', old=', '.join(o['number'] for o in rm), new=b['number'], ref=b['number'], details=baskets._line_details(ln))
                done['moved'] += 1
            else:
                baskets._log_line(c, ln, 'basket_line_added', new=b['number'], ref=b['number'], details=baskets._line_details(ln))
            done['added'] += 1
            decisions[x['ident']] = ({'move': 'move', 'also': 'also'}.get(mode, 'add'), '')
        # 2) I kladden, men ikke i filen: brugerens valg pr. linje
        for x, act, reason in todo_missing:
            m = c.execute('SELECT * FROM basket_lines WHERE id=?', (x['member_id'],)).fetchone()
            m = dict(m)
            if act == 'remove':
                c.execute("UPDATE basket_lines SET removed_at=?,removed_by=?,removed_reason=? WHERE id=? AND removed_at=''", (stamp, who, REMOVE_REASON, m['id']))
                baskets._log_basket(c, b, 'basket_line_removed', customer=m['customer'], reason=REMOVE_REASON, details=baskets._line_details(m))
                baskets._log_line(c, m, 'basket_line_removed', old=b['number'], ref=b['number'], reason=REMOVE_REASON, details=baskets._line_details(m))
                done['removed'] += 1
            elif act == 'decline':
                baskets._log_line(c, m, 'basket_line_pending_decline', new=reason, ref=b['number'], reason=reason,
                                  details=baskets._line_details(m) | {'gentegningskladde': b['number'], 'sammenholdning': run_no,
                                                                      'foreløbigt': 'ja – ingen status skrevet; endeligt ved booking af tilbuddet'})
                done['declined_pending'] += 1
            else:
                baskets._log_line(c, m, 'basket_line_kept_missing', new=KEEP_LABEL, ref=b['number'], reason=KEEP_LABEL,
                                  details=baskets._line_details(m) | {'gentegningskladde': b['number'], 'sammenholdning': run_no})
                done['kept'] += 1
            decisions[('m', x['member_id'])] = (act, reason)
        # 3) Sammenholdningen gemmes som historik (kun tilføjelse)
        counts = dict(p['counts'], **done)
        members = sorted(m['id'] for m in _members(c, b))   # #75 PR B: kladdens tilknytninger efter denne sammenholdning
        cid = c.execute('INSERT INTO basket_compares(basket_id,run_no,file_name,file_sha,quote_number,created_at,created_by,counts,members) '
                        'VALUES(?,?,?,?,?,?,?,?,?)',
                        (b['id'], run_no, st['file_name'], st['file_sha'], st['quote_number'], stamp, who, json.dumps(counts, ensure_ascii=False),
                         json.dumps(members))).lastrowid
        for seq, ln in enumerate(st['lines']):   # #75 PR B: filens linjer (samme felter som tilbudsimporten) til "Opret tilbud"
            c.execute('INSERT INTO basket_compare_file_lines(compare_id,seq,line) VALUES(?,?,?)', (cid, seq, json.dumps(ln, ensure_ascii=False)))
        for g in GROUPS:
            for x in p['groups'][g]:
                if g == 'missing':
                    dec, rsn = decisions.get(('m', x['member_id']), ('locked', '') if x['state'] == 'locked' else ('', ''))
                    mid = x['member_id']
                elif g == 'extra':
                    dec, rsn = decisions.get(x['ident'], ('', '')) if x.get('state') == 'selectable' else ('', '')
                    mid = x.get('_new_member')
                else:
                    dec, rsn, mid = '', '', x['member_id']
                c.execute('INSERT INTO basket_compare_lines(compare_id,grp,ident,member_id,instance,serial,product,customer,file_start,file_end,cisco_end,'
                          'state,decision,reason,note) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)',
                          (cid, g, x['ident'], mid, x.get('instance') or '', x.get('serial') or '', x.get('product') or '', x.get('customer') or '',
                           x.get('file_start') or '', x.get('file_end') or '', x.get('cisco_end') or '', x.get('state') or '', dec, rsn, x.get('note') or ''))
        baskets._log_basket(c, b, 'basket_compared', ref=st['quote_number'] or st['file_name'],
                            details={'sammenholdning': run_no, 'fil': st['file_name'], 'Cisco-tilbud': st['quote_number'],
                                     **{GROUP_LABELS[g]: p['counts'][g] for g in GROUPS},
                                     'lagt i': done['added'], 'heraf flyttet': done['moved'], 'fjernet': done['removed'],
                                     'foreløbigt fravalgt': done['declined_pending'], 'beholdt (mangler)': done['kept']})
        ok = True
        with _LOCK:
            _STAGE.pop(str(data.get('token') or ''), None)
        return {'ok': True, 'basket': b['number'], 'run_no': run_no, 'counts': counts}
    finally:
        baskets._end(c, ok)


# ---------------------------------------------------------------- #75 PR B: tilbud fra gentegningskladde
OLD_RUN_MSG = ('Den nyeste sammenholdning er fra før v1.38.0 og har ikke Cisco-filens linjer. Sammenhold gentegningskladden igen med en '
               'CCW-R-eksport, før der oprettes et tilbud. Intet er ændret.')


def quote_source(db, basket_id):
    """#75 PR B (ejerens beslutninger 23-10, 24-10 og 25-10-2026): linjerne til "Opret tilbud fra gentegningskladde" – fra
    CCW-R-filen i kladdens NYESTE sammenholdning. Skriver intet.
    * Fornyelseslinjer: filens linjer, hvis enhed (instans, ellers serie + produkt – aldrig kundenavn) er en aktiv kladdelinje.
    * NEW (ny dækning): alle filens NEW-linjer. Minor-linjer følger deres hovedlinje.
    * Ikke med: kladdelinjer, der mangler i filen (også de foreløbigt fravalgte), bookede (låste) linjer og filens øvrige linjer.
    * Kladden skal være åben og uændret siden sammenholdningen; en sammenholdning uden gemte fillinjer (fra før v1.38.0)
      kan ikke bruges (ejerens afklaring 25-10-2026: sammenhold igen)."""
    import renewal
    renewal.rebuild(db)
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        b = baskets._basket(c, basket_id)
        run = c.execute('SELECT * FROM basket_compares WHERE basket_id=? ORDER BY id DESC LIMIT 1', (b['id'],)).fetchone()
        if not run:
            raise Conflict('Sammenhold gentegningskladden med en CCW-R-eksport, før der oprettes et tilbud. Intet er ændret.')
        run = dict(run)
        file_lines = [json.loads(r[0]) for r in c.execute('SELECT line FROM basket_compare_file_lines WHERE compare_id=? ORDER BY seq', (run['id'],))]
        if not file_lines:
            raise Conflict(OLD_RUN_MSG, old_run=True)
        members = _members(c, b)
        try:
            snap = json.loads(run.get('members') or '[]')
        except ValueError:
            snap = None
        if snap != sorted(m['id'] for m in members):
            raise Conflict(f"Gentegningskladden er ændret siden sammenholdning {run['run_no']} (linjer er lagt i, fjernet eller flyttet). "
                           'Sammenhold igen med en CCW-R-eksport, før der oprettes et tilbud. Intet er ændret.', changed=True)
        idents = {m['ident'] for m in members}
        out, skipped, seen, keep_minor = [], [], set(), False
        for ln in file_lines:
            line = {k: v for k, v in ln.items() if k not in ('start_iso', 'end_iso')}
            if _is_minor(ln):
                if keep_minor:
                    out.append(line)
                continue
            keep_minor = False
            if str(ln.get('line_type') or '').upper() == 'NEW':
                out.append(line)
                keep_minor = True
                continue
            rows, _how = _find_rows(c, ln)
            if len(rows) != 1 or rows[0]['ident'] not in idents:
                skipped.append({'line': _label(ln), 'reason': 'Ikke i gentegningskladden'})
                continue
            r = rows[0]
            if r['ident'] in seen:
                skipped.append({'line': _label(ln), 'reason': 'Står flere gange i filen – første forekomst bruges'})
                continue
            seen.add(r['ident'])
            if _locked(r):
                skipped.append({'line': _label(ln), 'reason': 'Booket (låst) – kan ikke vælges'})
                continue
            out.append(line)
            keep_minor = True
        if not out:
            raise Conflict('Ingen af Cisco-filens linjer kan komme med i et tilbud fra gentegningskladden. ' +
                           '; '.join(f"{x['line']}: {x['reason']}" for x in skipped[:5]), skipped=skipped)
        return {'basket': {'id': b['id'], 'number': b['number'], 'name': b['name']}, 'compare_id': run['id'], 'run_no': run['run_no'],
                'file_name': run['file_name'], 'quote_number': run['quote_number'], 'lines': out, 'skipped': skipped,
                'end_customers': sorted({str(x.get('end_customer') or '').strip() for x in out if str(x.get('end_customer') or '').strip()})}


def link_for_save(c, compare_id):
    """#75 PR B: kontrol ved gem af et nyt tilbud fra kladden -> (basket_id, compare_id). Sammenholdningen skal findes og være
    kladdens nyeste, og kladden skal være åben."""
    r = c.execute('SELECT id,basket_id FROM basket_compares WHERE id=?', (int(compare_id),)).fetchone()
    if not r:
        raise ValueError('Sammenholdningen findes ikke. Opret tilbuddet fra gentegningskladden igen. Intet er gemt.')
    newest = c.execute('SELECT MAX(id) FROM basket_compares WHERE basket_id=?', (r[1],)).fetchone()[0]
    st = c.execute('SELECT state,number FROM baskets WHERE id=?', (r[1],)).fetchone()
    if newest != r[0]:
        raise baskets.Conflict(f'{st[1]} er sammenholdt igen, siden tilbuddet blev oprettet. Opret tilbuddet fra gentegningskladden igen. Intet er gemt.')
    if not st or st[0] != 'open':
        raise baskets.Conflict(f'{st[1] if st else "Gentegningskladden"} er ikke åben. Intet er gemt.')
    # Samme kontrol af kladdens linjer som ved hentning (quote_source): er der lagt linjer i, fjernet eller flyttet efter
    # hentningen, afvises gemningen – hele gemningen rulles tilbage af kalderens transaktion.
    old_rf = c.row_factory
    c.row_factory = sqlite3.Row
    try:
        members = _members(c, {'id': r[1]})
        snap_raw = c.execute('SELECT members,run_no FROM basket_compares WHERE id=?', (r[0],)).fetchone()
    finally:
        c.row_factory = old_rf
    try:
        snap = json.loads(snap_raw[0] or '[]')
    except ValueError:
        snap = None
    if snap != sorted(m['id'] for m in members):
        raise baskets.Conflict(f'{st[1]} er ændret siden sammenholdning {snap_raw[1]} (linjer er lagt i, fjernet eller flyttet). '
                               'Sammenhold igen, og opret tilbuddet fra gentegningskladden igen. Intet er gemt.', changed=True)
    return r[1], r[0]


def pending_declines(c, basket_id):
    """#75 PR B (ejerens beslutning 24-10-2026 punkt 3): kladdelinjer, der er foreløbigt fravalgt i kladdens NYESTE
    sammenholdning og stadig ligger i kladden -> [{'ident','reason','member_id','period'}]. Bruges af bookingen af et tilbud
    fra kladden (quote_sync), som gør dem endeligt fravalgt med de almindelige værn."""
    out = []
    for mid, mk in latest_marks(c, basket_id).items():
        if mk['decision'] != 'decline':
            continue
        m = c.execute("SELECT ident,period FROM basket_lines WHERE id=? AND basket_id=? AND removed_at=''", (mid, basket_id)).fetchone()
        if m:
            out.append({'ident': m[0], 'period': m[1], 'reason': mk['reason'], 'member_id': mid})
    return out


def close_suggestion(db, basket_id):
    """#75 PR B: alle kladdens aktuelle fornyelseslinjer er Booket eller Fravalgt -> forslag om at afslutte kladden (brugeren
    vælger selv). None, når kladden ikke er åben, eller noget stadig er åbent."""
    d = baskets.detail(db, basket_id)
    cur = [x for x in d['lines'] if x.get('state') == 'current']
    if d['basket']['state'] != 'open' or not cur or any(x.get('status_cat_key') not in ('booked', 'declined') for x in cur):
        return None
    return {'id': d['basket']['id'], 'number': d['basket']['number'], 'lines': len(cur)}
