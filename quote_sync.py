"""v1.28.0 (issue #50): Renewal-tilbud → Fornyelsesoverblik.

Ejerens beslutninger 22-10-2026 (issue #50). Kort fortalt:
* Gemt tilbud: tilvalgte, sikkert koblede linjer er I gang (afledt af tilbudsbehandlingen fra #42 – der skrives INGEN
  status, og der sættes aldrig "Tilbud sendt"). Fravalgte linjer får status "Kunden har fravalgt" (kategorien Fravalgt),
  og tilbudsreferencen kan ses på linjen.
* Booket (én fælles serverhandling bag begge knapper): kun sikkert koblede, tilvalgte linjer får status "Booket" for den
  aktuelle fornyelsesperiode. Fravalgte linjer forbliver Fravalgt.
* Genåbn: alle med Renewal-redigeringsadgang (Renewal tilbud) må genåbne alle Renewal-tilbud. Genåbning fjerner IKKE
  Booket fra linjerne. Vil man ændre en booket linje, sker det i Fornyelsesoverblikket (status på linjen).
* Flere tilbud på samme linje: vises med ⚠. Ved booking skal medarbejderen bekræfte, at overlappet er set.
* Intet overskrives stiltiende: Booket og andre Fravalgt-statusser røres ikke af et gem; Servicetilstand "Fravalgt" fra
  Navision har forrang og vises som konflikt; usikre koblinger (intet eller flere match, tidligere periode) springes over
  og vises.

Alle statusser skrives med renewal.write_c – den samme kode som fluebenet i Fornyelsesoverblikket bruger. Dermed følger de
reglerne for programmets forrang over PMC-arket (v1.22.0) og én fornyelse ad gangen (v1.23.0): en ny PMC-import ophæver
dem ikke, og en ny periode hos Cisco flytter dem til historikken.

Periode: Når et tilbud gemmes, huskes linjens slutdato hos Cisco (quote_periods). Har Cisco senere forlænget linjen
(ny periode), hører tilbuddet til den tidligere periode og påvirker ikke den nye. Tilbud gemt før v1.28.0 har ingen
gemt periode; de regnes som den aktuelle periode (som hidtil), indtil de gemmes eller bookes.

Tilbudsversioner: kun hvert tilbuds (kladdenummers) nyeste version uden for papirkurven tæller. Arkiverede tilbud tæller
med (de er lagt væk, ikke slettet). Ældre versioner er historik.
"""
import datetime
import json
import sqlite3

import activity
import pmc
import renewal
import statuses

DECLINE_STATUS = 'Kunden har fravalgt'
BOOK_STATUS = 'Booket'


class Conflict(ValueError):
    """Handlingen kræver en bekræftelse eller er allerede udført (svar 409). data følger med svaret."""

    def __init__(self, msg, **data):
        super().__init__(msg)
        self.data = data


def setup(c):
    cols = {r[1] for r in c.execute('PRAGMA table_info(quotes)')}
    for col in ('booked_at', 'booked_by', 'reopened_at', 'reopened_by'):
        if cols and col not in cols:
            c.execute(f"ALTER TABLE quotes ADD COLUMN {col} TEXT DEFAULT ''")
    c.execute('CREATE TABLE IF NOT EXISTS quote_periods (quote_id INTEGER NOT NULL, key TEXT NOT NULL, period TEXT NOT NULL, '
              'PRIMARY KEY(quote_id,key))')
    # Hvad tilbuddene har skrevet på linjerne – så et genvalg kan rulle netop tilbuddets eget fravalg tilbage (og intet andet).
    c.execute("CREATE TABLE IF NOT EXISTS quote_line_sync (id INTEGER PRIMARY KEY, kind TEXT NOT NULL DEFAULT 'renewal', draft TEXT NOT NULL, "
              "quote_id INTEGER NOT NULL, ident TEXT NOT NULL, period TEXT NOT NULL DEFAULT '', action TEXT NOT NULL, "
              "prev_status TEXT NOT NULL DEFAULT '', new_status TEXT NOT NULL, had_override INTEGER NOT NULL DEFAULT 0, "
              "at TEXT NOT NULL, actor TEXT NOT NULL DEFAULT '', undone_at TEXT NOT NULL DEFAULT '', undone_by TEXT NOT NULL DEFAULT '')")
    if 'ref_event' not in {r[1] for r in c.execute('PRAGMA table_info(quote_line_sync)')}:
        c.execute('ALTER TABLE quote_line_sync ADD COLUMN ref_event INTEGER')   # gennemgang af PR #56
    if 'ref_key' not in {r[1] for r in c.execute('PRAGMA table_info(quote_line_sync)')}:
        c.execute('ALTER TABLE quote_line_sync ADD COLUMN ref_key TEXT')   # opfølgende gennemgang af PR #56
    try:   # hurtigt opslag af seneste statushændelse pr. linje (kun et indeks – ingen data ændres)
        c.execute('CREATE INDEX IF NOT EXISTS pmc_status_events_key ON pmc_status_events(line_key)')
    except sqlite3.OperationalError:
        pass
    c.execute('CREATE INDEX IF NOT EXISTS quote_line_sync_ident ON quote_line_sync(ident)')
    # Tilbudshistorik (gemt, booket, genåbnet …) – kan kun tilføjes til, som kurshistorikken (v1.22.0).
    c.execute("CREATE TABLE IF NOT EXISTS quote_events (id INTEGER PRIMARY KEY, quote_id INTEGER NOT NULL, kind TEXT NOT NULL DEFAULT '', "
              "draft TEXT NOT NULL DEFAULT '', version INTEGER, action TEXT NOT NULL, actor TEXT NOT NULL DEFAULT '', at TEXT NOT NULL, "
              "details TEXT NOT NULL DEFAULT '{}')")
    c.execute("CREATE TRIGGER IF NOT EXISTS quote_events_no_update BEFORE UPDATE ON quote_events BEGIN SELECT RAISE(ABORT,'Tilbudshistorikken kan ikke ændres'); END")
    c.execute("CREATE TRIGGER IF NOT EXISTS quote_events_no_delete BEFORE DELETE ON quote_events BEGIN SELECT RAISE(ABORT,'Tilbudshistorikken kan ikke slettes'); END")


def _now():
    return datetime.datetime.now().isoformat(timespec='seconds')


def event(c, q, action, actor, details=None):
    c.execute('INSERT INTO quote_events(quote_id,kind,draft,version,action,actor,at,details) VALUES(?,?,?,?,?,?,?,?)',
              (q['id'], q.get('kind') or 'renewal', q.get('draft') or '', q.get('version'), action, str(actor or '')[:120], _now(),
               json.dumps(details or {}, ensure_ascii=False)))
    # v1.30.0: booking og genåbning står også i den fælles aktivitetslog (samme transaktion). "Gemt" logges allerede af
    # /api/save som "Tilbud oprettet/opdateret" – derfor ikke her (ingen dobbeltregistrering). Aktøren sættes af serveren.
    if action in ('booked', 'reopened', 'all_declined'):
        activity.log(c, 'quote_' + action, 'quote', f"{q.get('kind') or 'renewal'}:{q.get('draft') or ''}", customer=q.get('name') or '',
                     ref=_ref(q), details={'quote_id': q['id'], 'type': 'Renewal', **{k: v for k, v in (details or {}).items()
                                                                                     if k in ('booked_now', 'already', 'ack_overlap', 'booked_at', 'booked_by', 'previous_status', 'excluded', 'lines')}})


def _ref(q):
    return f"{q.get('draft') or ''} v{q.get('version')}"


def _quote(c, qid):
    cur = c.cursor()
    cur.row_factory = sqlite3.Row
    r = cur.execute('SELECT * FROM quotes WHERE id=?', (int(qid),)).fetchone()
    if not r:
        raise ValueError('Tilbud ikke fundet')
    q = dict(r)
    q['kind'] = q.get('kind') or 'renewal'
    return q


def _latest(c, q):
    """Tilbuddets nyeste version uden for papirkurven (samme kladdenummer og type)."""
    r = c.execute("SELECT id FROM quotes WHERE draft=? AND COALESCE(kind,'renewal')=? AND COALESCE(deleted,0)=0 ORDER BY version DESC, id DESC LIMIT 1",
                  (q['draft'], q['kind'])).fetchone()
    return r[0] if r else None


def is_booked(q):
    return bool(str(q.get('booked_at') or '').strip())


def _lines(q):
    try:
        lines = json.loads(q.get('lines') or '[]')
    except (ValueError, TypeError):
        return []
    out, seen = [], {}
    for line in lines:
        if not isinstance(line, dict):
            continue
        if str(line.get('major_minor') or '').strip().casefold().startswith('minor'):
            continue   # minor-linjer tæller aldrig selv (beslutning 14) – de følger hovedlinjen
        key = pmc.quote_key(line)
        if not key:
            continue
        excluded = line.get('excluded') is True
        if key in seen:   # samme nummer to gange: tilvalgt vinder
            if not excluded:
                seen[key]['excluded'] = False
            continue
        item = {'key': key, 'excluded': excluded, 'instance': str(line.get('instance') or ''), 'serial': str(line.get('serial') or ''),
                'product': str(line.get('product') or '')}
        seen[key] = item
        out.append(item)
    return out


def _rows(c, key):
    """Overbliks-linjer (hovedlinjer) for en tilbudslinje: instansnummer – eller serienummer, når tilbudslinjen ikke har
    et instansnummer. Aldrig kundenavn."""
    col = 'instance_n' if key.startswith('I:') else 'serial_n'
    cur = c.cursor()
    cur.row_factory = sqlite3.Row
    return [dict(r) for r in cur.execute(f'SELECT * FROM renewal_rows WHERE minor=0 AND {col}=?', (renewal.num_key(key[2:]),))]


def _anchor(c, qid, key):
    r = c.execute('SELECT period FROM quote_periods WHERE quote_id=? AND key=?', (qid, key)).fetchone()
    return r[0] if r else ''


def _same_period(a, b):
    return not (a and b and (pmc.periods.is_new(a, b) or pmc.periods.is_new(b, a)))


def _others(c, q):
    """Andre tilbud (nyeste version, ikke i papirkurven, Renewal og EA) på samme overbliks-linje: ident -> [poster].
    Gennemgang af PR #56: der sammenlignes på den sikkert fundne linje – ikke på nummeret – så en tilbudslinje med instans
    og en tilbudslinje med kun serienummer for samme enhed genkendes som overlap. Én post pr. tilbud (tilvalgt vinder)."""
    out = {}
    for lst in pmc.quote_links_c(c).values():
        for m in lst:
            if not m.get('ident') or not m.get('latest', True) or m.get('minor') or (m.get('kind') == q['kind'] and m['draft'] == q['draft']):
                continue
            per = out.setdefault(m['ident'], {})
            if m['id'] not in per or (per[m['id']].get('excluded') and not m.get('excluded')):
                per[m['id']] = m
    return {k: list(v.values()) for k, v in out.items()}


def _label(item):
    return item['instance'] or item['serial'] or item['product']


def _can_write(c, actor):
    import users
    return users.can(c, actor, 'renewal', users.EDIT)


def _had_override(c, r):
    if r['pmc_id'] is None:
        return 0
    key = pmc._line_key(c, r['pmc_id'])
    return 1 if c.execute("SELECT 1 FROM field_overrides WHERE line_key=? AND field='customer_status'", (key,)).fetchone() else 0


def _event_key(c, r):
    """Linjens nøgle i statusloggen (pmc_status_events): PMC-linjens nøgle – eller 'R|ident' for linjer uden for PMC-arket."""
    return pmc._line_key(c, r['pmc_id']) if r['pmc_id'] is not None else 'R|' + r['ident']


def _last_event(c, r):
    return c.execute('SELECT COALESCE(MAX(id),0) FROM pmc_status_events WHERE line_key=?', (_event_key(c, r),)).fetchone()[0]


def _record(c, q, r, action, prev, new, had_override, actor):
    # ref_event = den statushændelse, tilbuddets egen ændring gav. Gennemgang af PR #56: en senere hændelse på linjen betyder,
    # at nogen har ændret status siden – også hvis teksten bagefter er den samme som tilbuddets.
    key = _event_key(c, r)
    ev = c.execute('SELECT MAX(id) FROM pmc_status_events WHERE line_key=? AND new_status=?', (key, new)).fetchone()[0]
    c.execute('INSERT INTO quote_line_sync(kind,draft,quote_id,ident,period,action,prev_status,new_status,had_override,at,actor,ref_event,ref_key) '
              'VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)', (q['kind'], q['draft'], q['id'], r['ident'], r['end_iso'] or '', action, prev or '', new,
                                                     had_override, _now(), str(actor or '')[:120], ev, key))


def _still_ours(c, r, rec):
    """Opfølgende gennemgang af PR #56: tilbagerulning kræver POSITIV dokumentation for, at linjens status stadig er
    tilbuddets egen ændring: samme lognøgle som dengang, og den seneste statushændelse under nøglen er netop tilbuddets
    hændelse (samme id, samme status). Ændret nøgle (fx nyt kundenavn i PMC-arket), manglende hændelse eller en senere
    hændelse = ingen sikker forbindelse -> intet rulles tilbage; status, forrang og historik bevares."""
    ref_event, ref_key = rec[5], rec[6]
    if not ref_event or not ref_key or _event_key(c, r) != ref_key:
        return False
    ev = c.execute('SELECT line_key,new_status FROM pmc_status_events WHERE id=?', (ref_event,)).fetchone()
    if not ev or ev[0] != ref_key or ev[1] != rec[2]:
        return False
    return _last_event(c, r) == ref_event


def _active_decline(c, q, r):
    return c.execute("SELECT id,prev_status,new_status,had_override,period,ref_event,ref_key FROM quote_line_sync WHERE kind=? AND draft=? AND ident=? AND action='declined' "
                     "AND undone_at='' ORDER BY id DESC LIMIT 1", (q['kind'], q['draft'], r['ident'])).fetchone()


def _begin(db):
    c = sqlite3.connect(db, timeout=30, isolation_level=None)
    c.execute('BEGIN IMMEDIATE')
    return c


def _finish(db, c, ok):
    try:
        c.execute('COMMIT' if ok else 'ROLLBACK')
    finally:
        c.close()
    if ok:
        renewal._changed(db)
        renewal.quotes_changed(db)


def _match(c, q, item, summary):
    """(overbliks-linje, periode) for én tilbudslinje – eller None (og grunden noteres i summary)."""
    rows = _rows(c, item['key'])
    if not rows:
        summary['unmatched'].append(_label(item))
        return None
    if len(rows) > 1:
        summary['ambiguous'].append(_label(item))
        return None
    r = rows[0]
    anchor = _anchor(c, q['id'], item['key'])
    if anchor and r['end_iso'] and pmc.periods.is_new(anchor, r['end_iso']):
        summary['old_period'].append(_label(item))   # Cisco har forlænget linjen siden – tilbuddet hører til den tidligere periode
        return None
    if not anchor and r['end_iso']:
        c.execute('INSERT OR IGNORE INTO quote_periods(quote_id,key,period) VALUES(?,?,?)', (q['id'], item['key'], r['end_iso']))
        anchor = r['end_iso']
    return r, anchor


def _empty():
    return {'lines': 0, 'selected': 0, 'excluded': 0, 'declined_now': 0, 'reverted': 0, 'already_declined': 0, 'navision': 0,
            'unmatched': [], 'ambiguous': [], 'old_period': [], 'conflicts': [], 'overlaps': [], 'no_access': 0, 'kept': 0}


def sync_saved(db, quote_id, actor=''):
    """Efter gem af et Renewal-tilbud (ny eller opdateret version). Gentaget gem er sikkert: der skrives kun, når
    linjens status skal ændres, og hvert fravalg registreres én gang. Returnerer et sammendrag til brugerfladen."""
    renewal.rebuild(db)
    c = _begin(db)
    ok = False
    try:
        q = _quote(c, quote_id)
        if q['kind'] != 'renewal' or q.get('deleted'):
            ok = True
            return None
        eff = _latest(c, q)
        if eff != q['id']:
            q = _quote(c, eff)   # en ældre version blev opdateret – den nyeste version afgør linjerne
        s = _empty()
        can = _can_write(c, actor)
        others = _others(c, q)
        stamp = _now()
        done = set()
        for item in _lines(q):
            s['lines'] += 1
            s['excluded' if item['excluded'] else 'selected'] += 1
            m = _match(c, q, item, s)
            if not m:
                continue
            r, anchor = m
            st = (r['customer_status'] or '').strip()
            nav = statuses.is_optout(r['nav'])
            other = [o for o in others.get(r['ident'], []) if _same_period(o.get('period'), anchor)]
            for o in other:
                s['overlaps'].append({'line': _label(item), 'draft': o['draft'], 'version': o['version'], 'id': o['id'], 'kind': o['kind'],
                                      'excluded': o['excluded'], 'booked': o['booked']})
            if item['excluded']:
                if nav:
                    s['navision'] += 1   # allerede Fravalgt via Servicetilstand
                    continue
                if st in statuses.BOOKED:
                    s['conflicts'].append({'line': _label(item), 'reason': f'Linjen står som "{st}" – fravalget er ikke overført. Ret status i Fornyelsesoverblikket, hvis linjen ikke skal fornys.'})
                    continue
                if any(not o['excluded'] for o in other):
                    drafts = ', '.join(sorted({o['draft'] for o in other if not o['excluded']}))
                    s['conflicts'].append({'line': _label(item), 'reason': f'Tilvalgt i et andet tilbud ({drafts}) – fravalget er ikke overført.'})
                    continue
                if st in statuses.DECLINED_SET:
                    s['already_declined'] += 1
                    continue
                if not can:
                    s['no_access'] += 1
                    continue
                had = _had_override(c, r)
                if renewal.write_c(c, r, 'customer_status', DECLINE_STATUS, stamp, done, ref=_ref(q), reason='Fravalgt i tilbuddet'):
                    _record(c, q, r, 'declined', st, DECLINE_STATUS, had, actor)
                    s['declined_now'] += 1
                continue
            # tilvalgt: I gang afledes af tilbuddet (ingen status skrives). Genvalg: rul tilbuddets EGET fravalg tilbage.
            rec = _active_decline(c, q, r)
            # Gennemgang af PR #56: tilbuddet "ejer" kun fravalget, hvis linjen stadig er i samme periode, og ingen har
            # ændret status siden (ingen nyere statushændelse – samme tekst er ikke nok).
            if rec and rec[4] and r['end_iso'] and pmc.periods.is_new(rec[4], r['end_iso']):
                c.execute('UPDATE quote_line_sync SET undone_at=?,undone_by=? WHERE id=?', (stamp, '(ny periode hos Cisco)', rec[0]))
            elif rec and (st != rec[2] or not _still_ours(c, r, rec)):
                why = '(status ændret manuelt)' if st != rec[2] or (rec[6] == _event_key(c, r) and _last_event(c, r) != rec[5]) else '(ingen sikker forbindelse – status bevaret)'
                c.execute('UPDATE quote_line_sync SET undone_at=?,undone_by=? WHERE id=?', (stamp, why, rec[0]))
                s['kept'] += 1
            elif rec:
                if not can:
                    s['no_access'] += 1
                else:
                    # v1.30.0: genvalg kan bestå af to skrivninger – den samlede ændring logges som ÉN hændelse bagefter
                    renewal.write_c(c, r, 'customer_status', rec[1], stamp, done, log=False)   # status fra før fravalget
                    if rec[3] == 0 and r['pmc_id'] is not None:
                        # Før fravalget fulgte linjen PMC-arket: brug den eksisterende "Følg PMC-arket igen" (periode-rigtig;
                        # kun status – kommentaren og anden forrang bevares). Har arket ingen status, gælder den fra før fravalget.
                        renewal.follow_pmc_row_c(c, r, 'customer_status', log=False)
                    c.execute('UPDATE quote_line_sync SET undone_at=?,undone_by=? WHERE id=?', (stamp, str(actor or '')[:120], rec[0]))
                    s['reverted'] += 1
                    new_st = (c.execute('SELECT customer_status FROM renewal_rows WHERE rid=?', (r['rid'],)).fetchone() or [''])[0] or ''
                    if new_st != st:
                        renewal._alog(c, r, 'line_status', 'customer_status', st, new_st, None, _ref(q), 'Valgt til igen i tilbuddet')
                    st = new_st

            if nav:
                s['conflicts'].append({'line': _label(item), 'reason': 'Fravalgt i Navision (Servicetilstand) – linjen tæller som Fravalgt, selv om den er tilvalgt i tilbuddet.'})
            elif st in statuses.DECLINED_SET:
                s['conflicts'].append({'line': _label(item), 'reason': f'Linjen står som "{st}" (Fravalgt). Ret status i Fornyelsesoverblikket, hvis kunden alligevel vil forny.'})
            if any(o['excluded'] for o in other):
                drafts = ', '.join(sorted({o['draft'] for o in other if o['excluded']}))
                s['conflicts'].append({'line': _label(item), 'reason': f'Fravalgt i et andet tilbud ({drafts}).'})
        event(c, q, 'saved', actor, {k: (len(v) if isinstance(v, list) else v) for k, v in s.items()})
        ok = True
        return s
    finally:
        _finish(db, c, ok)


def _plan(c, q, can):
    """Bookingplan for tilbuddets nyeste version: hvilke linjer bliver Booket, og hvilke kan ikke."""
    import locks
    s = _empty()
    s.update(to_book=[], already=[], blocked=[], locked=[])
    others = _others(c, q)
    for item in _lines(q):
        s['lines'] += 1
        if item['excluded']:
            s['excluded'] += 1
            continue
        s['selected'] += 1
        m = _match(c, q, item, s)
        if not m:
            continue
        r, anchor = m
        st = (r['customer_status'] or '').strip()
        for o in others.get(r['ident'], []):
            if _same_period(o.get('period'), anchor):
                s['overlaps'].append({'line': _label(item), 'draft': o['draft'], 'version': o['version'], 'id': o['id'], 'kind': o['kind'],
                                      'excluded': o['excluded'], 'booked': o['booked']})
        if statuses.is_optout(r['nav']):
            s['blocked'].append({'line': _label(item), 'reason': 'Fravalgt i Navision (Servicetilstand) – bookes ikke'})
        elif st in statuses.BOOKED:
            # Leverance 3 (#63): første booking låser linjen for perioden. Kun en booking fra DETTE tilbud (samme kladdenummer,
            # fx efter Genåbn) tæller som "allerede booket"; en anden tilbudsbooking eller en manuel Booket blokerer.
            lk = locks.lock_for(c, r)
            if lk and lk['kind'] == 'quote' and lk['draft'] == q['draft'] and lk['quote_kind'] == q['kind']:
                s['already'].append({'line': _label(item), 'status': st})
            else:
                s['locked'].append({'line': _label(item), 'kind': (lk or {}).get('kind', 'manual'), 'ref': (lk or {}).get('ref', ''),
                                    'label': (lk or {}).get('label', f'Status "{st}"'),
                                    'reason': ((lk or {}).get('label', f'Status "{st}"')) + ' – fjern linjen fra dette tilbud (eller fravælg den), før tilbuddet kan bookes'})
        elif st in statuses.DECLINED_SET:
            s['blocked'].append({'line': _label(item), 'reason': f'Status "{st}" (Fravalgt) – ret status i Fornyelsesoverblikket først'})
        else:
            s['to_book'].append({'line': _label(item), 'row': r})
    for k in ('unmatched', 'ambiguous', 'old_period'):
        reason = {'unmatched': 'Ikke fundet i Fornyelsesoverblikket', 'ambiguous': 'Nummeret findes på flere linjer – usikker kobling',
                  'old_period': 'Linjen er forlænget hos Cisco siden tilbuddet – tidligere periode'}[k]
        s['blocked'] += [{'line': x, 'reason': reason} for x in s[k]]
    if not can:
        s['no_access'] = len(s['to_book'])
    return s


def _public(plan):
    out = {k: v for k, v in plan.items() if k != 'to_book'}
    out['to_book'] = [x['line'] for x in plan['to_book']]
    return out


def book(db, quote_id, actor='', confirm=False, ack_overlap=False):
    """Den ENE bookinghandling bag knappen i tilbudsoversigten og knappen i tilbuddet. Uden confirm returneres kun planen
    (intet gemmes). Overlap med andre tilbud kræver ack_overlap. Allerede booket -> Conflict (ingen dobbeltbooking)."""
    renewal.rebuild(db)
    c = _begin(db)
    ok = False
    try:
        q = _quote(c, quote_id)
        if q['kind'] != 'renewal':
            raise ValueError('Kun Renewal-tilbud kan bookes her')
        if q.get('deleted'):
            raise ValueError('Tilbuddet ligger i papirkurven')
        if is_booked(q):
            raise Conflict(f"Tilbuddet er allerede booket ({str(q['booked_at'])[:16].replace('T', ' ')}{' af ' + q['booked_by'] if q.get('booked_by') else ''}). "
                           'Intet er ændret.', already=True)
        eff = _latest(c, q)
        if eff != q['id']:
            v = c.execute('SELECT version FROM quotes WHERE id=?', (eff,)).fetchone()[0]
            raise ValueError(f'Kun tilbuddets nyeste version kan bookes (version {v}). Åbn den nyeste version.')
        can = _can_write(c, actor)
        if not can:
            import users
            users.require(c, actor, 'renewal', users.EDIT)   # samme besked som overalt (svar 403)
        plan = _plan(c, q, can)
        # Leverance 3 (#63): alle relevante linjer er aktivt fravalgt -> handlingen kan gennemføres; tilbuddets slutstatus er
        # Fravalgt. Ingen linje bliver Booket, ingen bookinglås og ingen bookingomsætning (der skrives ingen linjestatus).
        all_declined = plan['selected'] == 0 and plan['excluded'] > 0
        if not confirm:
            return {'dry_run': True, 'plan': _public(plan) | {'all_declined': all_declined}}
        if plan['locked']:
            raise Conflict(f"{len(plan['locked'])} linje(r) er allerede booket for denne fornyelse – en anden booking af samme linje er "
                           'ikke tilladt (heller ikke med overlap-bekræftelse). Fjern eller fravælg linjerne i dette tilbud. Intet er ændret.',
                           locked=plan['locked'], plan=_public(plan))
        if all_declined:
            n = plan['excluded']
            msg = f'Ingen linjer er booket. Alle {n} linjer i tilbuddet er fravalgt, og tilbuddet har status Fravalgt.'
            if (q.get('status') or '') == 'Fravalgt':
                return {'ok': True, 'unchanged': True, 'all_declined': True, 'booked_now': 0, 'message': msg + ' (Allerede registreret – intet ændret.)'}
            c.execute("UPDATE quotes SET status='Fravalgt' WHERE id=?", (q['id'],))
            event(c, q, 'all_declined', actor, {'excluded': n, 'lines': plan['lines'], 'previous_status': q.get('status') or ''})
            ok = True
            return {'ok': True, 'all_declined': True, 'booked_now': 0, 'status': 'Fravalgt', 'message': msg}
        if plan['overlaps'] and not ack_overlap:
            raise Conflict('Linjer i tilbuddet findes også i andre tilbud. Bekræft, at du har set overlappet.', need_ack=True, plan=_public(plan))
        if not plan['to_book'] and not plan['already']:
            raise ValueError('Ingen linjer kan bookes. ' + '; '.join(f"{b['line']}: {b['reason']}" for b in plan['blocked'][:5]))
        stamp, done = _now(), set()
        booked = 0
        for x in plan['to_book']:
            r = x['row']
            had = _had_override(c, r)
            prev = (r['customer_status'] or '').strip()
            if renewal.write_c(c, r, 'customer_status', BOOK_STATUS, stamp, done, ref=_ref(q), reason='Tilbud booket'):
                _record(c, q, r, 'booked', prev, BOOK_STATUS, had, actor)
                booked += 1
        # Godkendt = kunden har sagt ja; Booket er registreringen oven på (ingen konkurrerende betydning, se README).
        c.execute("UPDATE quotes SET booked_at=?,booked_by=?,status='Godkendt' WHERE id=?", (stamp, str(actor or '')[:120], q['id']))
        out = _public(plan)
        out.update(booked_now=booked, booked_at=stamp, booked_by=actor)
        event(c, q, 'booked', actor, {'booked_now': booked, 'already': len(plan['already']), 'blocked': plan['blocked'][:200],
                                      'overlaps': plan['overlaps'][:200], 'ack_overlap': bool(ack_overlap), 'previous_status': q.get('status') or ''})
        ok = True
        return out
    finally:
        _finish(db, c, ok)


def reopen(db, quote_id, actor=''):
    """Genåbn et booket tilbud. Linjerne beholder Booket (ejerens beslutning). Historikken bevares."""
    c = _begin(db)
    ok = False
    try:
        q = _quote(c, quote_id)
        if q['kind'] != 'renewal':
            raise ValueError('Kun Renewal-tilbud kan genåbnes her')
        if not is_booked(q):
            raise Conflict('Tilbuddet er ikke booket. Intet er ændret.', already=True)
        stamp = _now()
        c.execute("UPDATE quotes SET booked_at='',booked_by='',reopened_at=?,reopened_by=? WHERE id=?", (stamp, str(actor or '')[:120], q['id']))
        event(c, q, 'reopened', actor, {'booked_at': q.get('booked_at'), 'booked_by': q.get('booked_by') or ''})
        ok = True
        return {'ok': True, 'reopened_at': stamp, 'reopened_by': actor}
    finally:
        _finish(db, c, ok)


def draft_booked(c, kind, draft):
    """Er en version af tilbuddet (kladdenummeret) booket? -> (id, version, booked_at, booked_by) eller None."""
    try:
        return c.execute("SELECT id,version,booked_at,booked_by FROM quotes WHERE draft=? AND COALESCE(kind,'renewal')=? AND COALESCE(deleted,0)=0 "
                         "AND COALESCE(booked_at,'')<>'' ORDER BY version DESC LIMIT 1", (draft, kind)).fetchone()
    except sqlite3.OperationalError:
        return None


def overview_info(c):
    """Til tilbudsoversigten: id -> {'latest', 'overlaps': [andre tilbud med samme numre i samme periode]}."""
    links = pmc.quote_links_c(c)
    by_row = {}   # gennemgang af PR #56: overlap pr. overbliks-linje (instans og serie for samme enhed)
    for lst in links.values():
        for m in lst:
            if m.get('ident'):
                by_row.setdefault(m['ident'], []).append(m)
    info = {}
    for lst in links.values():
        for m in lst:
            info.setdefault(m['id'], {'latest': m.get('latest', True), 'overlaps': {}})
    for lst in by_row.values():
        for m in lst:
            i = info.setdefault(m['id'], {'latest': m.get('latest', True), 'overlaps': {}})
            if not m.get('latest', True) or m.get('minor'):
                continue
            for o in lst:
                if o['id'] == m['id'] or not o.get('latest', True) or o.get('minor') or (o['kind'], o['draft']) == (m['kind'], m['draft']):
                    continue
                if _same_period(o.get('period'), m.get('period')):
                    ov = i['overlaps'].setdefault(o['id'], {'id': o['id'], 'draft': o['draft'], 'version': o['version'], 'kind': o['kind'],
                                                            'booked': o['booked'], 'lines': 0})
                    ov['lines'] += 1
    return {k: {'latest': v['latest'], 'overlaps': sorted(v['overlaps'].values(), key=lambda x: -x['lines'])[:10]} for k, v in info.items()}


def history(c, quote_id):
    try:
        return [{'action': r[0], 'actor': r[1], 'at': r[2], 'details': json.loads(r[3] or '{}')}
                for r in c.execute('SELECT action,actor,at,details FROM quote_events WHERE quote_id=? ORDER BY id DESC LIMIT 50', (quote_id,))]
    except sqlite3.OperationalError:
        return []
