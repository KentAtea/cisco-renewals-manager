"""v1.28.0 (issue #50): Renewal-tilbud → Fornyelsesoverblik.

Ejerens beslutninger 22-10-2026 (issue #50). Kort fortalt:
* Gemt tilbud: tilvalgte, sikkert koblede linjer er I gang (afledt af tilbudsbehandlingen fra #42 – der skrives INGEN
  status, og der sættes aldrig "Tilbud sendt"). Tilbudsreferencen kan ses på linjen.
* v1.37.0 (#74, ejerens beslutninger 24-10-2026 – ERSTATTER v1.28.0-reglen "fravalgte linjer får 'Kunden har fravalgt'
  ved gem"): et fravalg i et UBOOKET tilbud er FORELØBIGT. Gem skriver ingen status; linjen er I gang (afledt
  'declined_pending', pmc._quote_link_for_row) med markeringen "Foreløbigt fravalgt i tilbud KL-… vN". Det ENDELIGE
  fravalg ("Kunden har fravalgt") skrives ved booking – eller ved "alle fravalgt" – i samme transaktion og registreres som
  action 'declined_booking' (DECLINE_ACTION). Fravalg skrevet ved gem før v1.37.0 (action 'declined') bevares uændret;
  et aktivt genvalg ruller dem tilbage med samme sikre regel som før (_still_ours). En manuel tilbudsstatus (Afvist,
  Fravalgt, Udløbet) gør ikke fravalgene endelige (beslutning A).
* Booket (én fælles serverhandling bag begge knapper): kun sikkert koblede, tilvalgte linjer får status "Booket" for den
  aktuelle fornyelsesperiode. Fravalgte linjer bliver Fravalgt (med samme værn som tidligere ved gem).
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
# v1.37.0 (#74): bookingens (og "alle fravalgt"s) endelige fravalg. Eget navn, så den gamle genvalgsregel for fravalg fra gem
# (action 'declined', _active_decline) aldrig rammer dem – Genåbn + genvalg ruller dem ikke tilbage. Kun "Annullér booking…".
DECLINE_ACTION = 'declined_booking'
LEGACY_DECLINE_ACTION = 'declined'   # fravalg skrevet ved gem før v1.37.0 (bevares; skrives ikke længere)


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
    # #77 (v1.35.0): annulleret booking – bookingposten slettes ikke; den markeres som fortrudt (undone_at) med årsag.
    if 'cancel_reason' not in {r[1] for r in c.execute('PRAGMA table_info(quote_line_sync)')}:
        c.execute("ALTER TABLE quote_line_sync ADD COLUMN cancel_reason TEXT NOT NULL DEFAULT ''")
    # #88 del 1 (v1.37.1): tilbuddets dækning (start/slut) fastfryses på bookingposten ved booking (ISO-dato; tom, når den
    # ikke kan aflæses entydigt). Kun tilføjelser – ingen eksisterende data ændres.
    lcols = {r[1] for r in c.execute('PRAGMA table_info(quote_line_sync)')}
    for col in ('cov_start', 'cov_end'):
        if col not in lcols:
            c.execute(f"ALTER TABLE quote_line_sync ADD COLUMN {col} TEXT NOT NULL DEFAULT ''")
    qcols = {r[1] for r in c.execute('PRAGMA table_info(quotes)')}
    for col in ('booking_cancelled_at', 'booking_cancelled_by', 'booking_cancel_reason'):
        if qcols and col not in qcols:
            c.execute(f"ALTER TABLE quotes ADD COLUMN {col} TEXT DEFAULT ''")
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
    if action in ('booked', 'reopened', 'all_declined', 'booking_cancelled'):
        activity.log(c, 'quote_' + action, 'quote', f"{q.get('kind') or 'renewal'}:{q.get('draft') or ''}", customer=q.get('name') or '',
                     ref=_ref(q), details={'quote_id': q['id'], 'type': 'Renewal', **{k: v for k, v in (details or {}).items()
                                                                                     if k in ('booked_now', 'already', 'ack_overlap', 'booked_at', 'booked_by', 'previous_status', 'excluded', 'lines',
                                                                                              'cancelled', 'declined', 'reset', 'reason', 'all', 'versions', 'declined_now', 'undeclined')}})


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
        line_type = str(line.get('line_type') or '').strip().upper()   # v1.35.1 (#80): RENEW / NEW fra Ciscos fil
        # Gennemgang af PR #81 (P1): NEW (ny dækning) holdes adskilt fra fornyelseslinjen med samme nummer, FØR dubletter
        # samles – ellers afgør filens rækkefølge, om en fravalgt fornyelse bliver booket, eller om en tilvalgt forsvinder.
        dkey = (key, line_type == 'NEW')
        cov = (cov_date(line.get('start')), cov_date(line.get('end')))   # #88 del 1: tilbuddets dækning (kun entydige datoer)
        if dkey in seen:   # samme nummer to gange (samme slags linje): tilvalgt vinder
            if not excluded:
                seen[dkey]['excluded'] = False
            if (seen[dkey]['cov_start'], seen[dkey]['cov_end']) != cov:
                seen[dkey]['cov_start'] = seen[dkey]['cov_end'] = ''   # forskellige datoer for samme nummer: ingen dato (intet gæt)
            continue
        item = {'key': key, 'excluded': excluded, 'instance': str(line.get('instance') or ''), 'serial': str(line.get('serial') or ''),
                'product': str(line.get('product') or ''), 'description': str(line.get('description') or '')[:200],
                'line_type': line_type, 'cov_start': cov[0], 'cov_end': cov[1]}
        seen[dkey] = item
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


def _record(c, q, r, action, prev, new, had_override, actor, cov=('', '')):
    # ref_event = den statushændelse, tilbuddets egen ændring gav. Gennemgang af PR #56: en senere hændelse på linjen betyder,
    # at nogen har ændret status siden – også hvis teksten bagefter er den samme som tilbuddets.
    key = _event_key(c, r)
    ev = c.execute('SELECT MAX(id) FROM pmc_status_events WHERE line_key=? AND new_status=?', (key, new)).fetchone()[0]
    c.execute('INSERT INTO quote_line_sync(kind,draft,quote_id,ident,period,action,prev_status,new_status,had_override,at,actor,ref_event,ref_key,'
              'cov_start,cov_end) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)',
              (q['kind'], q['draft'], q['id'], r['ident'], r['end_iso'] or '', action, prev or '', new, had_override, _now(),
               str(actor or '')[:120], ev, key, cov[0] or '', cov[1] or ''))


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
    """Tilbuddets aktive fravalg fra GEM (før v1.37.0) på linjen. v1.37.0 (#74): kun action 'declined' – bookingens
    fravalg (DECLINE_ACTION) rulles aldrig tilbage af et genvalg."""
    return c.execute("SELECT id,prev_status,new_status,had_override,period,ref_event,ref_key FROM quote_line_sync WHERE kind=? AND draft=? AND ident=? AND action=? "
                     "AND undone_at='' ORDER BY id DESC LIMIT 1", (q['kind'], q['draft'], r['ident'], LEGACY_DECLINE_ACTION)).fetchone()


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
    # declined_now: endelige fravalg skrevet i denne handling (ved gem altid 0 fra v1.37.0 – nøglen bevares for historikken).
    # pending: fravalgte, sikkert koblede linjer, der nu er foreløbigt fravalgt (I gang) og bliver Fravalgt ved booking.
    return {'lines': 0, 'selected': 0, 'excluded': 0, 'declined_now': 0, 'pending': 0, 'reverted': 0, 'already_declined': 0, 'navision': 0,
            'unmatched': [], 'ambiguous': [], 'old_period': [], 'conflicts': [], 'overlaps': [], 'no_access': 0, 'kept': 0,
            'new_coverage': [], 'line_info': {}}


def _info(s, item):
    """v1.35.1 (#80): oplysninger om en tilbudslinje til resultatvinduet og Excel-eksporten (kun det, der står i tilbuddet)."""
    d = {k: item.get(k, '') for k in ('instance', 'serial', 'product', 'description', 'line_type')}
    label = _label(item)
    if _is_new(item):   # gennemgang af PR #81: NEW og en fornyelseslinje med samme nummer må ikke overskrive hinanden
        s['line_info']['NEW|' + label] = d
        s['line_info'].setdefault(label, d)
    else:
        s['line_info'][label] = d


def _is_new(item):
    """Ny dækning (Ciscos Line Type NEW): ikke en fornyelse – kobles ikke til Fornyelsesoverblikket og giver ingen advarsel."""
    return item.get('line_type') == 'NEW'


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
            _info(s, item)
            if _is_new(item):
                s['new_coverage'].append(_label(item))
                continue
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
                # v1.37.0 (#74): gem skriver INGEN status – fravalget er foreløbigt, til tilbuddet bookes. Værnene vises som
                # oplysning, så medarbejderen ved, hvad bookingen vil (og ikke vil) gøre.
                if nav:
                    s['navision'] += 1   # allerede Fravalgt via Servicetilstand
                    continue
                if st in statuses.BOOKED:
                    s['conflicts'].append({'line': _label(item), 'reason': f'Linjen står som "{st}" – fravalget overføres ikke ved booking. Ret status i Fornyelsesoverblikket, hvis linjen ikke skal fornys.'})
                    continue
                if any(not o['excluded'] for o in other):
                    drafts = ', '.join(sorted({o['draft'] for o in other if not o['excluded']}))
                    s['conflicts'].append({'line': _label(item), 'reason': f'Tilvalgt i et andet tilbud ({drafts}) – fravalget overføres ikke ved booking.'})
                    continue
                if st in statuses.DECLINED_SET:
                    s['already_declined'] += 1
                    continue
                s['pending'] += 1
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
        # Kun antal i historikken. line_info tælles som antal tilbudslinjer (ikke opslagsnøgler – NEW har sin egen nøgle).
        event(c, q, 'saved', actor, {k: (s['lines'] if k == 'line_info' else len(v) if isinstance(v, (list, dict)) else v) for k, v in s.items()})
        ok = True
        return s
    finally:
        _finish(db, c, ok)


def _plan(c, q, can):
    """Bookingplan for tilbuddets nyeste version: hvilke linjer bliver Booket, og hvilke kan ikke."""
    import locks
    s = _empty()
    s.update(to_book=[], already=[], blocked=[], locked=[], to_decline=[], decline_skipped=[])
    others = _others(c, q)
    excluded_items, sel_idents = [], set()
    for item in _lines(q):
        s['lines'] += 1
        _info(s, item)
        if item['excluded']:
            s['excluded'] += 1
            excluded_items.append(item)
            continue
        s['selected'] += 1
        if _is_new(item):   # v1.35.1 (#80): ny dækning – ingen fornyelseslinje at booke; vises kun til orientering
            s['new_coverage'].append(_label(item))
            continue
        m = _match(c, q, item, s)
        if not m:
            continue
        r, anchor = m
        sel_idents.add(r['ident'])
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
            s['to_book'].append({'line': _label(item), 'row': r, 'cov': _valid_cov(item)})
    for k in ('unmatched', 'ambiguous', 'old_period'):
        reason = {'unmatched': 'Ikke fundet i Fornyelsesoverblikket', 'ambiguous': 'Nummeret findes på flere linjer – usikker kobling',
                  'old_period': 'Linjen er forlænget hos Cisco siden tilbuddet – tidligere periode'}[k]
        s['blocked'] += [{'line': x, 'reason': reason} for x in s[k]]
    _plan_declines(c, q, s, excluded_items, others, sel_idents)
    _plan_basket_declines(c, q, s, others, sel_idents)
    if not can:
        s['no_access'] = len(s['to_book'])
    return s


def _plan_declines(c, q, s, items, others, taken):
    """v1.37.0 (#74): hvilke fravalgte linjer bliver ENDELIGT fravalgt ("Kunden har fravalgt") ved bookingen – med de samme
    værn, som gem havde før v1.37.0. Usikre koblinger og værn noteres i decline_skipped (de blokerer ikke bookingen)."""
    seen = set()
    for item in items:
        if _is_new(item):
            continue   # ny dækning (NEW) – ingen fornyelseslinje at fravælge
        miss = {'unmatched': [], 'ambiguous': [], 'old_period': []}
        m = _match(c, q, item, miss)
        if not m:
            for k, lst in miss.items():
                why = {'unmatched': 'Ikke fundet i Fornyelsesoverblikket', 'ambiguous': 'Nummeret findes på flere linjer – usikker kobling',
                       'old_period': 'Linjen er forlænget hos Cisco siden tilbuddet – tidligere periode'}[k]
                s['decline_skipped'] += [{'line': x, 'reason': why + ' – fravælges ikke'} for x in lst]
            continue
        r, anchor = m
        if r['ident'] in taken or r['ident'] in seen:
            continue   # samme overbliks-linje er tilvalgt i dette tilbud (via et andet nummer): tilvalgt vinder
        seen.add(r['ident'])
        st = (r['customer_status'] or '').strip()
        other = [o for o in others.get(r['ident'], []) if _same_period(o.get('period'), anchor)]
        if statuses.is_optout(r['nav']):
            s['navision'] += 1   # allerede Fravalgt via Servicetilstand – intet skrives
        elif st in statuses.BOOKED:
            s['decline_skipped'].append({'line': _label(item), 'reason': f'Linjen står som "{st}" – fravalget overføres ikke. Ret status i Fornyelsesoverblikket, hvis linjen ikke skal fornys.'})
        elif any(not o['excluded'] for o in other):
            drafts = ', '.join(sorted({o['draft'] for o in other if not o['excluded']}))
            s['decline_skipped'].append({'line': _label(item), 'reason': f'Tilvalgt i et andet tilbud ({drafts}) – fravælges ikke.'})
        elif st in statuses.DECLINED_SET:
            s['already_declined'] += 1   # allerede Fravalgt – intet skrives (også fravalg fra gem før v1.37.0)
        else:
            s['to_decline'].append({'line': _label(item), 'row': r})


def _plan_basket_declines(c, q, s, others, taken):
    """#75 PR B (ejerens beslutning 24-10-2026 punkt 3): et tilbud oprettet fra en gentegningskladde gør ved booking de
    kladdelinjer endeligt fravalgt, der er foreløbigt fravalgt i kladdens nyeste sammenholdning (de mangler i Cisco-filen og
    er derfor ikke tilbudslinjer – de kommer heller ikke i Navision-udtrækket). Status = den valgte fravalgsårsag. Samme værn
    som tilbuddets egne fravalg: Navision-fravalg, Booket/låst, tilvalgt i et andet tilbud, allerede Fravalgt; kun linjens
    nuværende fornyelse."""
    bid = q.get('basket_id')
    if not bid:
        return
    import basket_compare
    have = {x['row']['ident'] for x in s['to_decline']}
    cur = c.cursor()
    cur.row_factory = sqlite3.Row
    s['basket_declines'] = 0
    for p in basket_compare.pending_declines(c, bid):
        if p['ident'] in taken or p['ident'] in have:
            continue
        rr = cur.execute('SELECT * FROM renewal_rows WHERE ident=? AND minor=0 ORDER BY rid LIMIT 1', (p['ident'],)).fetchone()
        label = p['ident'].split(':', 1)[-1].split('|', 1)[0]
        if not rr:
            s['decline_skipped'].append({'line': label, 'reason': 'Foreløbigt fravalgt i gentegningskladden – findes ikke længere i Fornyelsesoverblikket'})
            continue
        r = dict(rr)
        label = r.get('instance') or r.get('serial') or label
        anchor = str(r.get('end_iso') or '')[:10]
        if p['period'] and anchor and not _same_period(p['period'], anchor):
            s['decline_skipped'].append({'line': label, 'reason': 'Foreløbigt fravalgt i en tidligere fornyelse – fravælges ikke'})
            continue
        st = (r['customer_status'] or '').strip()
        other = [o for o in others.get(r['ident'], []) if _same_period(o.get('period'), anchor)]
        if statuses.is_optout(r['nav']):
            s['navision'] += 1
        elif st in statuses.BOOKED:
            s['decline_skipped'].append({'line': label, 'reason': f'Linjen står som "{st}" – det foreløbige fravalg i gentegningskladden overføres ikke.'})
        elif any(not o['excluded'] for o in other):
            drafts = ', '.join(sorted({o['draft'] for o in other if not o['excluded']}))
            s['decline_skipped'].append({'line': label, 'reason': f'Tilvalgt i et andet tilbud ({drafts}) – fravælges ikke.'})
        elif st in statuses.DECLINED_SET:
            s['already_declined'] += 1
        else:
            have.add(r['ident'])
            s['to_decline'].append({'line': label, 'row': r, 'status': p['reason'] if p['reason'] in statuses.DECLINED_STATUSES else DECLINE_STATUS,
                                    'basket': True})
            s['basket_declines'] += 1


def _write_declines(c, q, plan, stamp, done, actor):
    """Skriver bookingens endelige fravalg i den åbne transaktion (samme skrivevej og aktivitetslog som fluebenet)."""
    n = 0
    for x in plan['to_decline']:
        r = x['row']
        had = _had_override(c, r)
        prev = (r['customer_status'] or '').strip()
        new = x.get('status') or DECLINE_STATUS   # #75 PR B: kladdens fravalgsårsag
        why = 'Foreløbigt fravalgt i gentegningskladden – endeligt ved booking' if x.get('basket') else 'Fravalgt i tilbuddet'
        if renewal.write_c(c, r, 'customer_status', new, stamp, done, ref=_ref(q), reason=why):
            _record(c, q, r, DECLINE_ACTION, prev, new, had, actor)
            n += 1
    return n


def _public(plan):
    out = {k: v for k, v in plan.items() if k not in ('to_book', 'to_decline')}
    out['to_book'] = [x['line'] for x in plan['to_book']]
    out['to_decline'] = [x['line'] for x in plan.get('to_decline', [])]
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
        # Fravalgt. Ingen linje bliver Booket, ingen bookinglås og ingen bookingomsætning.
        # v1.37.0 (#74): "alle fravalgt" er en afsluttende handling – de fravalgte linjer får nu det endelige fravalg.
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
            if (q.get('status') or '') == 'Fravalgt' and not plan['to_decline']:
                return {'ok': True, 'unchanged': True, 'all_declined': True, 'booked_now': 0, 'declined_now': 0,
                        'message': msg + ' (Allerede registreret – intet ændret.)'}
            stamp, done = _now(), set()
            declined = _write_declines(c, q, plan, stamp, done, actor)
            c.execute("UPDATE quotes SET status='Fravalgt' WHERE id=?", (q['id'],))
            event(c, q, 'all_declined', actor, {'excluded': n, 'lines': plan['lines'], 'previous_status': q.get('status') or '',
                                                'declined_now': declined, 'decline_skipped': plan['decline_skipped'][:200]})
            ok = True
            if declined:
                msg += f' {declined} {"linje" if declined == 1 else "linjer"} er nu Fravalgt i Fornyelsesoverblikket.'
            return {'ok': True, 'all_declined': True, 'booked_now': 0, 'declined_now': declined, 'status': 'Fravalgt', 'message': msg,
                    'decline_skipped': plan['decline_skipped']}
        if plan['overlaps'] and not ack_overlap:
            raise Conflict('Linjer i tilbuddet findes også i andre tilbud. Bekræft, at du har set overlappet.', need_ack=True, plan=_public(plan))
        # #75 PR A (ejerens beslutning 25-10-2026): tilvalgt ny dækning (NEW) kan bookes – også uden tilvalgte fornyelseslinjer.
        # NEW indgår i tilbud og Navision-udtræk, men skrives aldrig som Booket i Fornyelsesoverblikket (ingen kobling, ingen lås).
        if not plan['to_book'] and not plan['already'] and not plan['new_coverage']:
            raise ValueError('Ingen linjer kan bookes. ' + '; '.join(f"{b['line']}: {b['reason']}" for b in plan['blocked'][:5]))
        stamp, done = _now(), set()
        booked = 0
        for x in plan['to_book']:
            r = x['row']
            had = _had_override(c, r)
            prev = (r['customer_status'] or '').strip()
            if renewal.write_c(c, r, 'customer_status', BOOK_STATUS, stamp, done, ref=_ref(q), reason='Tilbud booket'):
                _record(c, q, r, 'booked', prev, BOOK_STATUS, had, actor, x.get('cov') or ('', ''))   # #88: dækningen fastfryses
                booked += 1
        # v1.37.0 (#74): bookingen er den endelige handling – tilbuddets fravalgte linjer bliver Fravalgt i samme transaktion.
        declined = _write_declines(c, q, plan, stamp, done, actor)
        # Godkendt = kunden har sagt ja; Booket er registreringen oven på (ingen konkurrerende betydning, se README).
        c.execute("UPDATE quotes SET booked_at=?,booked_by=?,status='Godkendt' WHERE id=?", (stamp, str(actor or '')[:120], q['id']))
        out = _public(plan)
        out.update(booked_now=booked, declined_now=declined, booked_at=stamp, booked_by=actor, new_booked=len(plan['new_coverage']))
        event(c, q, 'booked', actor, {'booked_now': booked, 'declined_now': declined, 'decline_skipped': plan['decline_skipped'][:200],
                                      'new_coverage': len(plan['new_coverage']), 'new_lines': plan['new_coverage'][:2000],
                                      'already': len(plan['already']), 'blocked': plan['blocked'][:200],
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


# ---------------------------------------------------------------- #77 (v1.35.0): Annullér booking
CANCEL_REASONS = ('Fejlbooket', 'Cisco-ordre annulleret', 'Andet')
CANCEL_ACTIONS = {'decline': 'Fravælg', 'reset': 'Tilbage til ikke behandlet'}
# v1.37.0 (#74): valg for bookingens endelige fravalg – standard "Behold Fravalgt" (ejerens beslutning 2 og B)
DECLINE_CANCEL_ACTIONS = {'keep': 'Behold Fravalgt', 'reset': 'Tilbage til ikke behandlet'}


def _cancel_candidates(c, q):
    """Linjer, hvor tilbuddets (kladdenummerets) booking stadig er den aktive bookinglås i linjens nuværende fornyelse.
    -> (kan annulleres [{'ident','line','status','row','recs'}], springes over [{'line','reason'}])."""
    import locks
    items, skipped = [], []
    idents = [r[0] for r in c.execute("SELECT DISTINCT ident FROM quote_line_sync WHERE kind=? AND draft=? AND action='booked' AND undone_at='' "
                                      'ORDER BY ident', (q['kind'], q['draft']))]
    cur = c.cursor()
    cur.row_factory = sqlite3.Row
    for ident in idents:
        rr = cur.execute('SELECT * FROM renewal_rows WHERE ident=? ORDER BY minor, rid LIMIT 1', (ident,)).fetchone()
        if not rr:
            skipped.append({'line': ident.split(':', 1)[-1], 'reason': 'Findes ikke længere i Fornyelsesoverblikket'})
            continue
        r = dict(rr)
        line = r.get('instance') or r.get('serial') or r.get('product') or ident
        lk = locks.lock_for(c, r)
        if not lk or lk['kind'] != 'quote' or lk['draft'] != q['draft'] or lk['quote_kind'] != q['kind']:
            why = ('Booket i en anden registrering (' + lk['label'] + ')') if lk else (
                'Ikke længere Booket i den aktuelle fornyelse' if (r.get('customer_status') or '') not in statuses.BOOKED else 'Ikke længere tilbuddets booking')
            skipped.append({'line': line, 'reason': why})
            continue
        cur_end = str(r.get('end_iso') or '')[:10]
        recs = [x[0] for x in c.execute("SELECT id,period FROM quote_line_sync WHERE kind=? AND draft=? AND ident=? AND action='booked' AND undone_at=''",
                                        (q['kind'], q['draft'], ident)) if _same_period(x[1], cur_end)]
        items.append({'ident': ident, 'line': line, 'status': r.get('customer_status') or '', 'customer': r.get('customer') or '',
                      'product': r.get('product') or '', 'row': r, 'recs': recs, 'what': 'booked'})
    d_items, d_skipped = _cancel_decline_candidates(c, q)
    return items + d_items, skipped + d_skipped


def _active_bookings(c, q):
    """#75 PR A (gennemgang af PR #123): ALLE aktive bookinger på kladdenummeret (hver booket version) – uafhængigt af hvilken
    version der vises, og af tilbuddets nuværende (redigerbare) linjer. -> [(version-id, version, bookinghændelsens id,
    NEW-linjer fra bookingen)] sorteret efter version. Bookinghændelsen (quote_events, kun tilføjelse) er hver bookings stabile
    revision; NEW-grundlaget er det, der blev booket (gemt i hændelsen), ikke det, tilbuddet indeholder nu. "Annullér
    booking…" ophæver alle disse på én gang, når ingen fornyelsesbookinger er tilbage – derfor vises og kontrolleres de alle."""
    out = []
    for vid, ver in c.execute("SELECT id,version FROM quotes WHERE COALESCE(kind,'renewal')=? AND draft=? AND COALESCE(booked_at,'')<>'' "
                              'AND COALESCE(deleted,0)=0 ORDER BY version, id', (q.get('kind') or 'renewal', q.get('draft') or '')).fetchall():
        ev = c.execute("SELECT id,details FROM quote_events WHERE quote_id=? AND action='booked' ORDER BY id DESC LIMIT 1", (vid,)).fetchone()
        new = []
        if ev:
            try:
                new = list(json.loads(ev[1] or '{}').get('new_lines') or [])
            except ValueError:
                new = []
        out.append((vid, ver, ev[0] if ev else 0, new))
    return out


def _new_in_booking(c, q):
    """#75 PR A: NEW-linjer (ny dækning) i kladdenummerets aktive bookinger (alle bookede versioner, uden dubletter) – de har
    ingen bookinglås i Fornyelsesoverblikket, så bookingen af dem annulleres på selve tilbuddet."""
    return _new_union(_active_bookings(c, q))


def _new_union(bookings):
    seen, out = set(), []
    for b in bookings:
        for x in b[3]:
            if x not in seen:
                seen.add(x)
                out.append(x)
    return out


def _cancel_decline_candidates(c, q):
    """v1.37.0 (#74, ejerens beslutninger 2 og B): de endelige fravalg, som tilbuddets booking eller "alle fravalgt" skrev
    (action DECLINE_ACTION). Kun i linjens nuværende fornyelse og kun, når linjens status stadig er handlingens egen
    (samme tekst OG _still_ours – positiv dokumentation). Ellers bevares status, og linjen vises som sprunget over."""
    items, skipped = [], []
    cur = c.cursor()
    cur.row_factory = sqlite3.Row
    idents = [r[0] for r in c.execute('SELECT DISTINCT ident FROM quote_line_sync WHERE kind=? AND draft=? AND action=? AND undone_at=\'\' ORDER BY ident',
                                      (q['kind'], q['draft'], DECLINE_ACTION))]
    for ident in idents:
        rr = cur.execute('SELECT * FROM renewal_rows WHERE ident=? ORDER BY minor, rid LIMIT 1', (ident,)).fetchone()
        if not rr:
            skipped.append({'line': ident.split(':', 1)[-1], 'reason': 'Fravalgt ved bookingen – findes ikke længere i Fornyelsesoverblikket'})
            continue
        r = dict(rr)
        line = r.get('instance') or r.get('serial') or r.get('product') or ident
        cur_end = str(r.get('end_iso') or '')[:10]
        recs = [x for x in c.execute('SELECT id,prev_status,new_status,had_override,period,ref_event,ref_key FROM quote_line_sync '
                                     "WHERE kind=? AND draft=? AND ident=? AND action=? AND undone_at='' ORDER BY id DESC",
                                     (q['kind'], q['draft'], ident, DECLINE_ACTION)) if _same_period(x[4], cur_end)]
        if not recs:
            skipped.append({'line': line, 'reason': 'Fravalgt ved bookingen i en tidligere fornyelse – bevares'})
            continue
        st = (r.get('customer_status') or '').strip()
        if st != recs[0][2] or not _still_ours(c, r, recs[0]):
            skipped.append({'line': line, 'reason': f'Fravalgt ved bookingen, men status er ændret siden (nu "{st or "tom"}") – bevares'})
            continue
        items.append({'ident': ident, 'line': line, 'status': st, 'customer': r.get('customer') or '', 'product': r.get('product') or '',
                      'row': r, 'recs': [x[0] for x in recs], 'what': 'declined'})
    return items, skipped


def _cancel_key(q, items, booking=None):
    import hashlib
    # Gennemgang af PR #123: ALLE aktive bookingers stabile revision (version + bookinghændelsens id + NEW-grundlaget) – ikke
    # et sekundtidsstempel. En ny booking, en ny version eller en ændret NEW-booking giver en ny nøgle.
    raw = json.dumps([q['kind'], q['draft'], list(booking or ()), [[i['ident'], i['what'], i['recs'], i['status'], str(i['row'].get('end_iso') or '')[:10]] for i in items]],
                     ensure_ascii=False)
    return hashlib.sha256(raw.encode()).hexdigest()[:32]


def cancellable(c, q):
    """Antal linjer, hvor tilbuddets booking kan annulleres (til knappen i tilbuddet). Kun på tilbuddets NYESTE version
    (gennemgang af PR #78: en ældre version må ikke annullere bookinger fra en nyere)."""
    try:
        if _latest(c, q) != q['id']:
            return 0
        items = _cancel_candidates(c, q)[0]
        # #75 PR A: en booking uden aktive fornyelsesbookinger (fx kun NEW) kan stadig annulleres på tilbuddet
        return len(items) + (1 if _new_in_booking(c, q) and not any(i['what'] == 'booked' for i in items) else 0)
    except sqlite3.OperationalError:
        return 0


def _fresh(c):
    """Gennemgang af PR #78: overblikket er bygget af de nuværende kilder – kontrolleres INDE i skrivelåsen, så en Cisco-
    eller PMC-import mellem genopbygning og skrivelås ikke kan få en ændring til at ramme en forkert fornyelse."""
    try:
        have = c.execute("SELECT v FROM renewal_meta WHERE k='fp'").fetchone()
        return bool(have) and have[0] == renewal._fingerprint(c)
    except sqlite3.OperationalError:
        return False


def _version_refs(c, rec_ids):
    """{bookingpost-id: (quote_id, 'KL-… vN')} – den version, der faktisk bookede linjen."""
    out = {}
    for rid in rec_ids:
        r = c.execute('SELECT s.quote_id,q.draft,q.version FROM quote_line_sync s LEFT JOIN quotes q ON q.id=s.quote_id WHERE s.id=?', (rid,)).fetchone()
        if r:
            out[rid] = (r[0], f'{r[1]} v{r[2]}' if r[1] is not None else '')
    return out


def cancel(db, quote_id, data, actor=''):
    """"Annullér booking…" (#77, ejerens beslutninger 23-10-2026). Uden confirm: kun plan (intet gemmes).
    data: {lines (valgfri – idents; mangler den, gælder alle; en TOM liste er en fejl), reason ('Fejlbooket'|
           'Cisco-ordre annulleret'|'Andet'), text, action ('decline'|'reset'), decline_status,
           per_line {ident: {'action', 'status'}}, key, confirm}.
    * Programmet spørger, hvad der skal ske med linjerne: Fravælg (fravalgsårsag fra statuses.py) eller Tilbage til ikke
      behandlet (status tom – de almindelige regler afgør derefter kategorien). Intet sker automatisk.
    * Bookingposten slettes ikke: den markeres som fortrudt med årsag; låsen forsvinder for netop de linjer.
    * Kun bookinger i linjens nuværende fornyelse og kun fra tilbuddets NYESTE version (gennemgang af PR #78); hver linjes
      log og tilbagerulning af "Godkendt" følger den version, der faktisk bookede.
    * Overblikkets aktualitet og kontrolnøglen kontrolleres inde i skrivelåsen. Alt i én transaktion med aktivitetslog."""
    renewal.rebuild(db)
    c = _begin(db)
    ok = False
    try:
        q = _quote(c, quote_id)
        if q['kind'] != 'renewal':
            raise ValueError('Kun Renewal-tilbud kan annulleres her')
        if q.get('deleted'):
            raise ValueError('Tilbuddet ligger i papirkurven')
        eff = _latest(c, q)
        if eff != q['id']:
            v = c.execute('SELECT version FROM quotes WHERE id=?', (eff,)).fetchone()[0]
            raise ValueError(f'Bookingen annulleres fra tilbuddets nyeste version (version {v}). Åbn den nyeste version. Intet er ændret.')
        if not _can_write(c, actor):
            import users
            users.require(c, actor, 'renewal', users.EDIT)
        if not _fresh(c):
            raise Conflict('Data er ændret (fx en ny Cisco- eller PMC-import), siden oversigten blev hentet. Åbn annulleringen igen. '
                           'Intet er ændret.', stale=True)
        items, skipped = _cancel_candidates(c, q)
        # Gennemgang af PR #78 (ad1a139): kontrolnøglen dækker HELE den viste bookingrevision (alle kandidater med deres
        # bookingposter) – også når kun et udsnit annulleres. Så kan en annullering kun ske mod netop den revision, brugeren
        # så; er bookingen ændret imens (fx annulleret og genbooket af en anden), afvises den med en ny plan.
        bookings = _active_bookings(c, q)
        key = _cancel_key(q, items, bookings)
        refs = _version_refs(c, [rid for i in items for rid in i['recs']])
        for i in items:
            i['booked_in'] = sorted({refs[rid][1] for rid in i['recs'] if rid in refs and refs[rid][1]})
        # Planen viser altid HELE den aktuelle booking (alle linjer, der kan annulleres) – også i et 409-svar – så brugeren
        # kan vælge sit udsnit igen ud fra det, der faktisk gælder nu.
        plan = {'lines': [{k: i[k] for k in ('ident', 'line', 'status', 'customer', 'product', 'booked_in')} for i in items if i['what'] == 'booked'],
                'declined_lines': [{k: i[k] for k in ('ident', 'line', 'status', 'customer', 'product', 'booked_in')} for i in items if i['what'] == 'declined'],
                'skipped': skipped, 'decline_actions': DECLINE_CANCEL_ACTIONS,
                'key': key, 'reasons': list(CANCEL_REASONS), 'actions': CANCEL_ACTIONS, 'decline_statuses': list(statuses.DECLINED_STATUSES),
                'booked_at': q.get('booked_at') or '', 'ref': _ref(q)}
        # #75 PR A: ny dækning (NEW) i bookingen. Har bookingen ingen aktive fornyelsesbookinger, annulleres den på selve
        # tilbuddet ("new": true) – NEW-linjerne har ingen status eller lås i Fornyelsesoverblikket.
        # Gennemgang af PR #123: planen viser ALLE aktive NEW-bookinger på kladdenummeret (alle bookede versioner) – også når
        # der er fornyelsesbookinger, for så ophæves NEW-bookingerne sammen med den sidste fornyelsesbooking.
        new_lines = _new_union(bookings)
        new_only = bool(new_lines) and not any(i['what'] == 'booked' for i in items)
        plan.update(new_lines=new_lines, new_only=new_only,
                    new_bookings=[{'version': b[1], 'lines': b[3]} for b in bookings if b[3]])
        want_new = bool(data.get('new')) and new_only
        want = data.get('lines') if 'lines' in data else None
        missing = set()
        if want is not None and not (want == [] and want_new):
            if not isinstance(want, list) or not want:
                raise ValueError('Vælg mindst én linje, hvis booking skal annulleres. Intet er ændret.')
            want = {str(x) for x in want}
            missing = want - {i['ident'] for i in items}
            items = [i for i in items if i['ident'] in want]
        if not data.get('confirm'):
            return {'dry_run': True, 'plan': plan | ({'missing': len(missing)} if missing else {})}
        if str(data.get('key') or '') != key:
            raise Conflict('Bookingen er ændret, siden oversigten blev vist (fx annulleret eller booket igen af en anden). '
                           'Se den nye oversigt, og bekræft igen. Intet er ændret.', plan=plan)
        if missing:
            raise Conflict(f'{len(missing)} af de valgte linjer kan ikke længere annulleres. Se den nye oversigt. Intet er ændret.', plan=plan)
        if not items and not want_new:
            return {'ok': True, 'unchanged': True, 'cancelled': 0,
                    'message': 'Der er ingen aktiv booking (eller fravalg fra bookingen) fra dette tilbud at annullere. Intet er ændret.', 'plan': plan}
        kind = str(data.get('reason') or '').strip()
        if kind not in CANCEL_REASONS:
            raise ValueError('Vælg en årsag: ' + ', '.join(CANCEL_REASONS))
        text = str(data.get('text') or '').strip()
        if kind == 'Andet' and not text:
            raise ValueError('Skriv årsagen (Andet)')
        reason = kind + (f': {text}' if text else '')
        if len(reason) > 300:
            raise ValueError('Årsagen er for lang (højst 300 tegn)')
        default = {'action': str(data.get('action') or ''), 'status': str(data.get('decline_status') or '')}
        per = data.get('per_line') or {}
        choice = {}
        for i in items:
            if i['what'] == 'declined':
                # v1.37.0 (#74, beslutning 2/B): bookingens fravalg – standard er "Behold Fravalgt"; kun et aktivt valg pr.
                # linje ("Tilbage til ikke behandlet") fortryder det. Fællesvalget for de bookede linjer gælder ikke her.
                act = str((per.get(i['ident']) or {}).get('action') or 'keep')
                if act not in DECLINE_CANCEL_ACTIONS:
                    raise ValueError(f"Vælg Behold Fravalgt eller Tilbage til ikke behandlet for linjen {i['line']}")
                choice[i['ident']] = {'action': act, 'status': ''}
                continue
            ch = dict(default)
            ch.update({k: str(v) for k, v in (per.get(i['ident']) or {}).items() if k in ('action', 'status')})
            if ch['action'] not in CANCEL_ACTIONS:
                raise ValueError(f"Vælg, hvad der skal ske med linjen {i['line']}: Fravælg eller Tilbage til ikke behandlet")
            if ch['action'] == 'decline' and ch['status'] not in statuses.DECLINED_STATUSES:
                raise ValueError(f"Vælg en fravalgsårsag for linjen {i['line']}")
            choice[i['ident']] = ch
        b_items = [i for i in items if i['what'] == 'booked']
        d_items = [i for i in items if i['what'] == 'declined' and choice[i['ident']]['action'] == 'reset']
        if not b_items and not d_items and not want_new:
            raise ValueError('Intet at annullere: alle valgte fravalg beholdes. Vælg "Tilbage til ikke behandlet" for de linjer, der skal fortrydes. Intet er ændret.')
        stamp, done = _now(), set()
        declined = reset = 0
        why = f'Booking annulleret – {reason}'
        touched = set()   # versioner (quote_id), hvis bookinger annulleres
        for i in b_items + d_items:
            ch, r = choice[i['ident']], i['row']
            new = ch['status'] if ch['action'] == 'decline' else ''
            ref = ', '.join(i['booked_in']) or _ref(q)   # logges med den version, der faktisk bookede (fravalgte) linjen
            renewal.write_c(c, r, 'customer_status', new, stamp, done, ref=ref,
                            reason=why if i['what'] == 'booked' else f'Fravalg fra bookingen fortrudt – {reason}')
            for rid in i['recs']:
                c.execute("UPDATE quote_line_sync SET undone_at=?,undone_by=?,cancel_reason=? WHERE id=? AND undone_at=''",
                          (stamp, str(actor or '')[:120], reason, rid))
                if rid in refs and i['what'] == 'booked':
                    touched.add(refs[rid][0])
            if i['what'] == 'booked':
                declined += ch['action'] == 'decline'
                reset += ch['action'] == 'reset'
        undeclined = len(d_items)
        # Er der ingen aktive bookinger tilbage fra tilbuddet (alle versioner), er det ikke længere booket og kan bookes igen.
        after = _cancel_candidates(c, q)[0]
        left = sum(1 for i in after if i['what'] == 'booked')
        all_ = left == 0
        rolled = []
        if all_ and (b_items or want_new):
            booked_versions = [r[0] for r in c.execute("SELECT id FROM quotes WHERE COALESCE(kind,'renewal')=? AND draft=? AND COALESCE(booked_at,'')<>''",
                                                       (q['kind'], q['draft']))]
            for vid in sorted(set(booked_versions) | touched | {q['id']}):
                vq = c.execute('SELECT status,COALESCE(booked_at,\'\') FROM quotes WHERE id=?', (vid,)).fetchone()
                if not vq:
                    continue
                prev = ''
                for (d,) in c.execute("SELECT details FROM quote_events WHERE quote_id=? AND action='booked' ORDER BY id DESC LIMIT 1", (vid,)):
                    try:
                        prev = json.loads(d or '{}').get('previous_status') or ''
                    except ValueError:
                        prev = ''
                c.execute("UPDATE quotes SET booked_at='',booking_cancelled_at=?,booking_cancelled_by=?,booking_cancel_reason=? WHERE id=?",
                          (stamp, str(actor or '')[:120], reason, vid))
                # Bookingen satte "Godkendt" på den version, der blev booket – annulleringen ruller netop det tilbage.
                if (vq[0] or '') == 'Godkendt' and prev:
                    c.execute('UPDATE quotes SET status=? WHERE id=?', (prev, vid))
                    rolled.append(vid)
        elif all_ and d_items and not is_booked(q) and (q.get('status') or '') == 'Fravalgt':
            # v1.37.0 (beslutning B): "alle fravalgt" fortrudt. Er ingen af handlingens fravalg tilbage, er tilbuddet ikke
            # længere afsluttet som Fravalgt: status rulles tilbage til den forrige (fra handlingens egen hændelse).
            still = c.execute("SELECT 1 FROM quote_line_sync WHERE kind=? AND draft=? AND action=? AND undone_at='' LIMIT 1",
                              (q['kind'], q['draft'], DECLINE_ACTION)).fetchone()
            prev = ''
            for (d,) in c.execute("SELECT details FROM quote_events WHERE quote_id=? AND action='all_declined' ORDER BY id DESC LIMIT 1", (q['id'],)):
                try:
                    prev = json.loads(d or '{}').get('previous_status') or ''
                except ValueError:
                    prev = ''
            if not still and prev and prev != 'Fravalgt':
                c.execute('UPDATE quotes SET status=?,booking_cancelled_at=?,booking_cancelled_by=?,booking_cancel_reason=? WHERE id=?',
                          (prev, stamp, str(actor or '')[:120], reason, q['id']))
                rolled.append(q['id'])
        done_items = b_items + d_items
        event(c, q, 'booking_cancelled', actor, {'cancelled': len(b_items), 'declined': declined, 'reset': reset, 'undeclined': undeclined,
                                                 'new_lines': len(new_lines) if (all_ and (b_items or want_new)) else 0,
                                                 'new_versions': [b[1] for b in bookings if b[3]] if (all_ and (b_items or want_new)) else [],
                                                 'reason': reason, 'all': all_,
                                                 'versions': sorted({v for i in done_items for v in i['booked_in']}),
                                                 'lines': [{'line': i['line'], 'booked_in': i['booked_in'],
                                                            'action': (CANCEL_ACTIONS if i['what'] == 'booked' else DECLINE_CANCEL_ACTIONS)[choice[i['ident']]['action']],
                                                            'status': choice[i['ident']]['status'] if choice[i['ident']]['action'] == 'decline' else '',
                                                            'what': i['what']}
                                                           for i in done_items][:200]})
        ok = True
        parts = []
        if b_items:
            parts.append(f'Bookingen er annulleret for {len(b_items)} {"linje" if len(b_items) == 1 else "linjer"}'
                         f' ({declined} fravalgt, {reset} tilbage til ikke behandlet).' + ('' if all_ else f' {left} linjer er stadig booket.'))
        if new_lines and all_ and b_items:
            parts.append(f'Bookingen af {len(new_lines)} {"linje" if len(new_lines) == 1 else "linjer"} med ny dækning er også annulleret.')
        if want_new and all_:
            parts.append(f'Bookingen af tilbuddet er annulleret ({len(new_lines)} {"linje" if len(new_lines) == 1 else "linjer"} med ny dækning – '
                         'de har ingen status i Fornyelsesoverblikket). Tilbuddet kan bookes igen.')
        if undeclined:
            parts.append(f'{undeclined} {"fravalg" if undeclined == 1 else "fravalg"} fra bookingen er fortrudt (tilbage til ikke behandlet).')
        kept = sum(1 for i in items if i['what'] == 'declined' and choice[i['ident']]['action'] == 'keep')
        if kept:
            parts.append(f'{kept} {"linje" if kept == 1 else "linjer"} beholder Fravalgt.')
        return {'ok': True, 'cancelled': len(b_items), 'declined': declined, 'reset': reset, 'undeclined': undeclined, 'kept': kept,
                'new_cancelled': len(new_lines) if (all_ and (b_items or want_new)) else 0,
                'all': all_, 'remaining': left, 'reason': reason, 'message': ' '.join(parts)}
    finally:
        _finish(db, c, ok)


def cancelled_booking_events(c):
    """Statushændelser (pmc_status_events.id) fra bookinger, der senere er annulleret – tælles ikke som bookinger i
    Min uges highlights (#77)."""
    try:
        return {r[0] for r in c.execute("SELECT ref_event FROM quote_line_sync WHERE action='booked' AND cancel_reason<>'' AND ref_event IS NOT NULL")}
    except sqlite3.OperationalError:
        return set()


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


# ---------------------------------------------------------------- #88 del 1 (v1.37.1): bookede dækning – "afventer Cisco"
# Ejerens beslutning 24-10-2026 (#88 punkt 1): Fornyelsesoverblikket viser Ciscos slutdato og under den
# "Booket til <dato> – afventer Cisco". Kun ved en aktiv tilbudsbooking med dokumenteret dækning; en manuel Booket viser
# ingen ny dato. Ciscos dato ændres aldrig – den er stadig kildedatoen. Intet skrives ved visningen.
COV_GAP_DAYS = 30           # tilbuddets nye dækning skal starte 1–30 dage efter Ciscos slutdato ved bookingen
_MON = {m: i for i, m in enumerate(('jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'), 1)}


def cov_date(value):
    """Tilbudslinjens start/slut (kolonne Q/R i Ciscos fil) -> ISO-dato, kun når den er entydig: Excel-tal, ÅÅÅÅ-MM-DD eller
    DD-Mon-ÅÅÅÅ (fx 01-Dec-2026). Alt andet (fx 03/04/2027) giver '' – datoen gættes ikke."""
    import re
    raw = str(value if value is not None else '').strip()
    if not raw:
        return ''
    try:
        n = float(raw)
        if 20000 <= n <= 80000 and n == int(n):
            return (datetime.date(1899, 12, 30) + datetime.timedelta(days=int(n))).isoformat()
        return ''
    except ValueError:
        pass
    m = re.fullmatch(r'(\d{4})-(\d{2})-(\d{2})(?:[ T][0-9:.]*)?', raw)
    if m:
        y, mo, d = int(m[1]), int(m[2]), int(m[3])
    else:
        m = re.fullmatch(r'(\d{1,2})[- ]([A-Za-z]{3})[- ](\d{4})', raw)
        if not m or m[2].lower() not in _MON:
            return ''
        y, mo, d = int(m[3]), _MON[m[2].lower()], int(m[1])
    try:
        return datetime.date(y, mo, d).isoformat()
    except ValueError:
        return ''


def _valid_cov(item):
    """(start, slut) til bookingposten – kun når begge datoer er kendte, og slut ligger efter start. Ellers ('', '')."""
    a, b = item.get('cov_start') or '', item.get('cov_end') or ''
    return (a, b) if a and b and b > a else ('', '')


def _rec_cov(c, rec_id):
    """Bookingpostens dækning (start, slut). Fastfrosset ved booking fra v1.37.1. Ældre bookinger: aflæses af den bookede
    version – men KUN hvis tilbuddet ikke er gemt (opdateret) efter bookingen; ellers ('', '') (ingen gæt)."""
    try:
        rec = c.execute('SELECT cov_start,cov_end,quote_id,at,ident FROM quote_line_sync WHERE id=?', (rec_id,)).fetchone()
    except sqlite3.OperationalError:
        return '', ''
    if not rec:
        return '', ''
    if rec[1]:
        return rec[0] or '', rec[1]
    at = str(rec[3] or '')
    # Bookingens egen hændelse i tilbudshistorikken (samme transaktion som bookingposten). Findes den ikke, kan det ikke
    # dokumenteres, at linjerne er uændrede – så vises ingen dato.
    bk = c.execute("SELECT MIN(id) FROM quote_events WHERE quote_id=? AND action='booked' AND at>=?", (rec[2], at)).fetchone()[0] if at else None
    if not bk or c.execute("SELECT 1 FROM quote_events WHERE quote_id=? AND action='saved' AND id>?", (rec[2], bk)).fetchone():
        return '', ''   # tilbuddet er gemt igen efter bookingen – linjernes datoer kan være ændret siden
    try:
        q = _quote(c, rec[2])
    except ValueError:
        return '', ''
    found = set()
    for item in _lines(q):
        if _is_new(item) or item['excluded']:
            continue
        rows = _rows(c, item['key'])
        if len(rows) == 1 and rows[0]['ident'] == rec[4]:
            found.add(_valid_cov(item))
    return found.pop() if len(found) == 1 else ('', '')


def _dk(iso):
    return f'{iso[8:10]}-{iso[5:7]}-{iso[:4]}' if iso and len(iso) >= 10 else ''


def _seen(c, ident, rec_id, cisco):
    """Er netop DENNE afvigelse set: samme linje, samme booking og samme Cisco-dato (AFL-120-2 fund 1)? En ny Cisco-dato
    efter "Set" giver en ny afvigelse."""
    try:
        return bool(c.execute("SELECT 1 FROM activity_log WHERE action='booked_coverage_seen' AND entity_type='line' AND entity_key=? AND ref=? AND period=?",
                              (ident, f'booking:{rec_id}', cisco)).fetchone())
    except sqlite3.OperationalError:
        return False


def _deviation(c, r):
    """Cisco viser en ny fornyelse, men en anden slutdato end den bookede dækning: "Afvigelse: booket til X, Cisco viser Y",
    indtil en medarbejder har markeret den som set (aktivitetsloggen). Kun når linjens seneste tidligere fornyelse netop er
    den bookede (periodehistorikken står som Booket), og bookingen ikke er annulleret. Intet overskrives."""
    import locks
    import periods
    cur, ident = str(r.get('end_iso') or '')[:10], r.get('ident')
    if not cur or not ident:
        return None
    rec = c.execute("SELECT id,period,draft,quote_id FROM quote_line_sync WHERE ident=? AND action='booked' AND undone_at='' ORDER BY id DESC LIMIT 1",
                    (ident,)).fetchone()
    if not rec or not rec[1] or not periods.is_new(rec[1], cur):
        return None
    prev = (periods.lookup(c, 'line', [ident], limit=1).get(ident) or [None])[0]
    if not prev or not locks._same(prev['period'], rec[1]) or prev['status'] not in statuses.BOOKED:
        return None
    start, end = _rec_cov(c, rec[0])
    if not end or end == cur or _seen(c, ident, rec[0], cur):
        return None
    v = c.execute('SELECT version FROM quotes WHERE id=?', (rec[3],)).fetchone()
    ref = f'{rec[2]} v{v[0]}' if v else rec[2]
    return {'state': 'deviation', 'start': start, 'end': end, 'cisco': cur, 'booking': rec[0], 'ref': ref,
            'text': f'Afvigelse: booket til {_dk(end)}, Cisco viser {_dk(cur)}'}


def coverage(c, r, lk=None):
    """Den bookede dækning, der skal vises på overbliks-linjen r (dict fra renewal_rows) – eller None.
    lk: linjens bookinglås, hvis den allerede er beregnet (locks.lock_for); ellers beregnes den her."""
    import locks
    if not r or r.get('minor') or not r.get('ident'):
        return None
    cur = str(r.get('end_iso') or '')[:10]
    if lk is None and (r.get('customer_status') or '').strip() in statuses.BOOKED:
        lk = locks.lock_for(c, r)
    if lk and lk.get('kind') == 'quote' and lk.get('rec_id'):
        start, end = _rec_cov(c, lk['rec_id'])
        if not end or not cur or end <= cur:
            return None   # ingen dokumenteret dækning, eller Cisco viser allerede den bookede slutdato (eller senere)
        # Afstanden måles fra Ciscos slutdato ved bookingen (bookingpostens periode): en lille rettelse hos Cisco (≤ 30 dage,
        # samme fornyelse) ændrer ikke, at tilbuddet passede til fornyelsen.
        anchor = str(lk.get('period') or cur)[:10]
        try:
            gap = (datetime.date.fromisoformat(start) - datetime.date.fromisoformat(anchor)).days
        except ValueError:
            gap = None
        if gap is None or not 1 <= gap <= COV_GAP_DAYS:
            return {'state': 'mismatch', 'start': start, 'end': end, 'ref': lk.get('ref', ''),
                    'text': 'Datoerne i tilbuddet passer ikke med Ciscos slutdato'}
        return {'state': 'pending', 'start': start, 'end': end, 'ref': lk.get('ref', ''),
                'text': f'Booket til {_dk(end)} – afventer Cisco'}
    if lk:
        return None   # manuel Booket: ingen ny dato (ejerens beslutning)
    return _deviation(c, r)


def coverage_map(c, rows, locks_by_ident=None):
    """{ident: dækning} for de viste linjer. Kun linjer med en booking (aktiv i nuværende eller seneste fornyelse) undersøges."""
    idents = [r['ident'] for r in rows if r and r.get('ident') and not r.get('minor')]
    if not idents:
        return {}
    has = set()
    try:
        for i in range(0, len(idents), 500):
            part = idents[i:i + 500]
            has |= {x[0] for x in c.execute(f"SELECT DISTINCT ident FROM quote_line_sync WHERE action='booked' AND undone_at='' AND ident IN ({','.join('?' * len(part))})", part)}
    except sqlite3.OperationalError:
        return {}
    out = {}
    for r in rows:
        if r and r.get('ident') in has and r['ident'] not in out:
            booked = (r.get('customer_status') or '').strip() in statuses.BOOKED
            lk = locks_by_ident.get(r['ident']) if booked and locks_by_ident is not None else None
            cv = coverage(c, r, lk)   # lk=None: beregnes i coverage (Booket) – eller afvigelse (ikke Booket)
            if cv:
                out[r['ident']] = cv
    return out


COV_STALE = 'Oplysningerne er ændret, siden siden blev vist (fx en ny Cisco-import). Genindlæs og se afvigelsen igen. Intet er gemt.'


def coverage_seen(db, data):
    """"Set" på en afvigelse mellem bookede dækning og Ciscos nye dato. Kun en registrering i aktivitetsloggen – ingen status,
    dato eller booking ændres. AFL-120-2 fund 1: kvitteringen gælder den VISTE afvigelse (linje, booking og Cisco-dato).
    Under skrivelåsen kontrolleres, at overblikket er bygget af de aktuelle kilder, og at afvigelsen stadig er præcis den viste;
    ellers 409 (Conflict) uden log. Samme afvigelse sat én gang til giver ingen ny hændelse."""
    ident = str(data.get('ident') or '').strip()
    cisco = str(data.get('cisco') or '').strip()[:10]
    try:
        rec = int(data.get('booking'))
        datetime.date.fromisoformat(cisco)
    except (TypeError, ValueError):
        raise ValueError('Ugyldig forespørgsel')
    if not ident:
        raise ValueError('Ugyldig forespørgsel')
    renewal.rebuild(db)   # overblikket skal være bygget af de aktuelle kilder (fx efter en Cisco-import)
    c = sqlite3.connect(db, timeout=30, isolation_level=None)
    c.row_factory = sqlite3.Row
    try:
        c.execute('BEGIN IMMEDIATE')
        have = c.execute("SELECT v FROM renewal_meta WHERE k='fp'").fetchone()
        if not have or have[0] != renewal._fingerprint(c):
            raise Conflict(COV_STALE)
        r = c.execute('SELECT * FROM renewal_rows WHERE ident=? AND minor=0 ORDER BY rid LIMIT 2', (ident,)).fetchall()
        dv = _deviation(c, dict(r[0])) if len(r) == 1 else None
        if not dv:
            if _seen(c, ident, rec, cisco):
                c.execute('ROLLBACK')
                return {'ok': True, 'unchanged': True}   # netop denne afvigelse er allerede set
            raise Conflict(COV_STALE)
        if dv['booking'] != rec or dv['cisco'] != cisco:
            raise Conflict(COV_STALE)   # en ældre visning kvitterer aldrig en ny forskel
        r = r[0]
        activity.log(c, 'booked_coverage_seen', 'line', ident, field='booked_coverage', old=dv['end'], new=dv['cisco'],
                     period=dv['cisco'], customer=r['customer'] or '', ref=f'booking:{rec}',
                     details={'booket til': dv['end'], 'Cisco viser': dv['cisco'], 'tilbud': dv['ref']})   # aktøren sættes af serveren
        c.execute('COMMIT')
    except BaseException:
        if c.in_transaction:
            c.execute('ROLLBACK')
        raise
    finally:
        c.close()
    return {'ok': True}
