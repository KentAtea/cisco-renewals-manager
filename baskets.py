"""v1.31.0 (#59, første kodeleverance): fornyelseskurve.

En fornyelseskurv samler linjer fra Fornyelsesoverblikket, før de konfigureres og prissættes i Cisco CCWR. Den har sit
eget nummer (FK- + fem cifre, fortløbende fra FK-00001, genbruges aldrig).

Regler (ejerens beslutninger 22-10-2026, se FORNYELSESKURV_v1.31.0.md):
* Kurven skriver ALDRIG en status. En linje i en åben kurv giver den afledte behandling "I fornyelseskurv" (kategorien
  I gang), men kun når der ikke er en stærkere status – statuses.classify bestemmer rækkefølgen som hidtil.
* Fjernelse og flytning er aldrig et kundefravalg. Fra en bestemt kurv fjernes linjen kun fra den kurv. Fra
  Fornyelsesoverblikket vælger brugeren selv, hvilke kurve linjen skal fjernes fra (ingen er valgt på forhånd).
* En kurvtilknytning hører til linjens periode, da den blev lagt i kurven. Viser Cisco en ny periode (> 30 dage senere,
  periods.is_new), giver den gamle tilknytning ikke I gang i den nye periode, og dens historiske resultat hentes fra
  period_history/bookingposter – aldrig fra den nye periodes status.
* Intet slettes. Tilknytninger markeres som fjernet (tid, person, årsag). Kurve og tilknytninger kan ikke slettes.
* Alle ændringer og hændelser i aktivitetsloggen skrives i SAMME transaktion. Fejler noget, rulles det hele tilbage.

Ikke med i denne leverance: behandlingsfrist (tre kalendermåneder, #64), forlængelse, notifikationer, bookinglås,
afslutning/annullering/genåbning og Cisco-quoteimport (kommer i senere leverancer)."""
import datetime
import json
import sqlite3

import activity
import history
import periods

# #73 (ejerens beslutning 23-10-2026): nye gentegningskladder får GK- + fem cifre. Eksisterende FK-numre ændres aldrig.
# Nummerrækken er fælles: næste nummer fortsætter efter det højeste eksisterende nummer på tværs af FK og GK.
PREFIX = 'GK-'
PREFIXES = ('FK-', 'GK-')   # alle præfikser, der indgår i den fælles nummerrække (samme længde)
MAX_NUMBER = 99999
MAX_LINES = 2000
NAME_MAX, OWNER_MAX, NOTE_MAX, REASON_MAX = 200, 120, 3000, 300


class Conflict(ValueError):
    """Handlingen kan ikke udføres (fx lukket kurv). Intet er ændret. data følger med svaret (fx en ny optælling)."""

    def __init__(self, msg, **data):
        super().__init__(msg)
        self.data = data


def setup(c):
    c.execute("CREATE TABLE IF NOT EXISTS baskets (id INTEGER PRIMARY KEY, number TEXT NOT NULL UNIQUE, name TEXT NOT NULL DEFAULT '', "
              "gu TEXT NOT NULL DEFAULT '', gu_name TEXT NOT NULL DEFAULT '', owner TEXT NOT NULL DEFAULT '', note TEXT NOT NULL DEFAULT '', "
              "state TEXT NOT NULL DEFAULT 'open', created_at TEXT NOT NULL, created_by TEXT NOT NULL DEFAULT '', "
              "closed_at TEXT NOT NULL DEFAULT '', closed_by TEXT NOT NULL DEFAULT '', close_reason TEXT NOT NULL DEFAULT '', create_token TEXT)")
    c.execute('CREATE UNIQUE INDEX IF NOT EXISTS baskets_token ON baskets(create_token) WHERE create_token IS NOT NULL')
    c.execute("CREATE TABLE IF NOT EXISTS basket_lines (id INTEGER PRIMARY KEY, basket_id INTEGER NOT NULL, ident TEXT NOT NULL, "
              "period TEXT NOT NULL DEFAULT '', customer TEXT NOT NULL DEFAULT '', customer_id TEXT NOT NULL DEFAULT '', "
              "gu TEXT NOT NULL DEFAULT '', product TEXT NOT NULL DEFAULT '', serial TEXT NOT NULL DEFAULT '', instance TEXT NOT NULL DEFAULT '', "
              "added_at TEXT NOT NULL, added_by TEXT NOT NULL DEFAULT '', removed_at TEXT NOT NULL DEFAULT '', "
              "removed_by TEXT NOT NULL DEFAULT '', removed_reason TEXT NOT NULL DEFAULT '')")
    # Højst én aktiv tilknytning pr. kurv, linje og periode (sikkerhedsnet – koden tjekker også "samme periode" ±30 dage).
    c.execute("CREATE UNIQUE INDEX IF NOT EXISTS basket_lines_active ON basket_lines(basket_id, ident, period) WHERE removed_at=''")
    c.execute('CREATE INDEX IF NOT EXISTS basket_lines_ident ON basket_lines(ident)')
    c.execute('CREATE INDEX IF NOT EXISTS basket_lines_basket ON basket_lines(basket_id)')
    # Intet slettes, og en tilknytnings faste oplysninger kan ikke ændres bagefter (kun fjernmarkeringen sættes én gang).
    c.execute("CREATE TRIGGER IF NOT EXISTS baskets_no_delete BEFORE DELETE ON baskets BEGIN SELECT RAISE(ABORT,'Fornyelseskurve kan ikke slettes'); END")
    c.execute("CREATE TRIGGER IF NOT EXISTS baskets_fixed BEFORE UPDATE OF number,created_at,created_by ON baskets "
              "BEGIN SELECT RAISE(ABORT,'Kurvens nummer og oprettelse kan ikke ændres'); END")
    c.execute("CREATE TRIGGER IF NOT EXISTS basket_lines_no_delete BEFORE DELETE ON basket_lines BEGIN SELECT RAISE(ABORT,'Kurvtilknytninger kan ikke slettes'); END")
    c.execute("CREATE TRIGGER IF NOT EXISTS basket_lines_fixed BEFORE UPDATE OF basket_id,ident,period,added_at,added_by ON basket_lines "
              "BEGIN SELECT RAISE(ABORT,'En kurvtilknytning kan ikke ændres – kun fjernes'); END")
    # Leverance 4 (#64): intern behandlingsfrist pr. tilknytning (tom = lagt-i-dato + tre kalendermåneder). Kan kun gøres
    # senere (aktiv forlængelse) – aldrig kortere. Lagt-i-datoen ændres aldrig.
    if 'deadline' not in {r[1] for r in c.execute('PRAGMA table_info(basket_lines)')}:
        c.execute("ALTER TABLE basket_lines ADD COLUMN deadline TEXT NOT NULL DEFAULT ''")
    c.execute("CREATE TRIGGER IF NOT EXISTS basket_lines_deadline_later BEFORE UPDATE OF deadline ON basket_lines "
              "WHEN NEW.deadline<=COALESCE(NULLIF(OLD.deadline,''),'') BEGIN SELECT RAISE(ABORT,'En frist kan kun forlænges'); END")
    c.execute("CREATE TRIGGER IF NOT EXISTS basket_lines_remove_once BEFORE UPDATE OF removed_at ON basket_lines WHEN OLD.removed_at<>'' "
              "BEGIN SELECT RAISE(ABORT,'Tilknytningen er allerede fjernet'); END")


def _now():
    return datetime.datetime.now().isoformat(timespec='seconds')


def _s(v, n):
    return str(v or '').strip()[:n]


def fmt(n):
    return f'{PREFIX}{int(n):05d}'


def _has_tables(c):
    return bool(c.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='basket_lines'").fetchone())


# ---------------------------------------------------------------- opslag til visning og kategorisering
def same_period(a, b):
    """Samme fornyelse: ingen af datoerne ligger mere end 30 dage efter den anden (periods.is_new begge veje)."""
    return not periods.is_new(a, b) and not periods.is_new(b, a)


def active_map(c):
    """Aktive tilknytninger i ÅBNE kurve: {'ident': {...}, 'I': {...}, 'S': {...}} -> [tilknytning]. Bruges af
    pmc.link_for_row (samme regel i overblik, dashboard, eksport, Min uge, Min side og PMC-ark)."""
    out = {'ident': {}, 'I': {}, 'S': {}, 'P': {}, 'known': {}}
    if not _has_tables(c):
        return out
    # Grundlaget for den senest kendte fornyelse (gennemgang af PR #65): ALLE linjens tilknytninger – også fjernede og i
    # lukkede/annullerede kurve. Adskilt fra spørgsmålet om, hvilke kurve der aktuelt giver I gang (kun aktive i åbne kurve).
    out['known'] = dict(c.execute("SELECT ident,MAX(period) FROM basket_lines WHERE period<>'' GROUP BY ident"))
    import deadlines
    day = deadlines.today()
    out['expired'] = set()
    cols = {r[1] for r in c.execute('PRAGMA table_info(basket_lines)')}
    q = ("SELECT l.id,l.basket_id,b.number,b.name,l.ident,l.period,l.added_at," + ("l.deadline" if 'deadline' in cols else "''") +
         " FROM basket_lines l JOIN baskets b ON b.id=l.basket_id WHERE l.removed_at='' AND b.state='open'")
    import basket_compare
    marks = basket_compare.latest_marks(c)   # v1.37.0 (#74, PR 2): nyeste sammenholdning med CCWR-eksport pr. kladde
    for mid, bid, number, name, ident, period, added, dl in c.execute(q):
        m = {'member': mid, 'id': bid, 'number': number, 'name': name, 'period': period, 'added_at': added, 'ident': ident}
        mk = marks.get(mid)
        if mk and mk['decision'] == 'decline':
            m['pending'] = mk['reason']   # foreløbigt fravalgt i kladden – ingen status skrevet; linjen er fortsat I gang
        m['deadline'] = line_deadline({'deadline': dl, 'added_at': added})
        if deadlines.expired(m['deadline'], day):
            out['expired'].add(mid)   # #64: udløbet behandlingsfrist – tilknytningen giver ikke længere I gang
            continue
        out['ident'].setdefault(ident, []).append(m)
        if ident.startswith('I:'):
            out['I'].setdefault(ident[2:], []).append(m)
        elif ident.startswith('S:'):
            out['S'].setdefault(ident[2:].split('|', 1)[0], []).append(m)
        elif ident.startswith('P:'):
            out['P'].setdefault(ident[2:], []).append(m)
    return out


def line_deadline(m):
    """Tilknytningens interne behandlingsfrist (#64): gemt frist – ellers lagt-i-dato + tre kalendermåneder."""
    import deadlines
    return (m.get('deadline') or '') or deadlines.add_months(str(m.get('added_at') or '')[:10])


def known_newest(bmap, idents):
    """Senest kendte fornyelse for linjen: det nyeste anker blandt ALLE dens tilknytninger (også fjernede og i lukkede
    kurve). At fjerne eller lukke en tilknytning gør aldrig en kendt, nyere fornyelse ukendt igen."""
    known = (bmap or {}).get('known') or {}
    ps = [known.get(i) or '' for i in idents if i]
    return max(ps) if any(ps) else ''


def ref_period(ident, cur, bmap):
    """Den periode, en linjes tilknytninger vurderes imod: Ciscos aktuelle dato – eller, hvis den ikke kendes, den senest
    kendte fornyelse (known_newest). Gennemgang af PR #65: referencen kan derfor ikke gå baglæns, når den nyeste
    tilknytning fjernes, eller dens kurv lukkes."""
    return cur or known_newest(bmap, [ident])


def members_for(row, bmap, row_period):
    """Tilknytninger, der gælder linjens NUVÆRENDE periode (én pr. kurv). En tilknytning fra en tidligere periode
    (Cisco har forlænget linjen mere end 30 dage) giver ikke behandling i den nye periode."""
    if not bmap:
        return []
    ident = str(row.get('basket_ident') or row.get('ident') or '')
    if ident:
        found = bmap['ident'].get(ident, [])
    else:   # PMC-arket: rækken har ingen overbliks-nøgle – samme forsigtige regel som tilbuddene (instans, ellers serie)
        inst, ser = history._norm(row.get('instance')), history._norm(row.get('serial'))
        found = bmap['I'].get(inst, []) if inst else (bmap['S'].get(ser, []) if ser else [])
        if not found and row.get('import_id') is not None and row.get('id') is not None:
            found = bmap['P'].get(str(row['id']), [])
    out = {}
    # Gennemgang af PR #65: ukendt Cisco-dato -> vurder mod den senest kendte fornyelse (alle tilknytninger, også fjernede
    # og lukkede) – ikke kun de aktive, så en fjernelse aldrig genaktiverer en tidligere fornyelse.
    ref = row_period or known_newest(bmap, {m.get('ident') for m in found} | ({ident} if ident else set()))
    for m in found:
        if ref and m['period'] and periods.is_new(m['period'], ref):
            continue   # tidligere fornyelse
        out.setdefault(m['id'], m)
    return sorted(out.values(), key=lambda m: m['number'])


# ---------------------------------------------------------------- transaktion
def _begin(db):
    c = sqlite3.connect(db, timeout=30, isolation_level=None)
    c.row_factory = sqlite3.Row
    c.execute('BEGIN IMMEDIATE')
    return c


def _end(c, ok):
    try:
        if c.in_transaction:
            c.execute('COMMIT' if ok else 'ROLLBACK')
    finally:
        c.close()


def _basket(c, bid, need_open=True):
    b = c.execute('SELECT * FROM baskets WHERE id=?', (int(bid),)).fetchone()
    if not b:
        raise ValueError('Gentegningskladden findes ikke')
    if need_open and b['state'] != 'open':
        raise Conflict(f"{b['number']} er ikke åben. Intet er ændret.")
    return dict(b)


def _next_number(c):
    # #73: højeste nummer på tværs af FK- og GK- (kun numre med et kendt præfiks og fem cifre) – intet nummer genbruges
    assert len({len(p) for p in PREFIXES}) == 1
    k = len(PREFIX)
    marks = ','.join('?' * len(PREFIXES))
    n = c.execute(f"SELECT COALESCE(MAX(CAST(substr(number,{k + 1}) AS INTEGER)),0) FROM baskets "
                  f"WHERE substr(number,1,{k}) IN ({marks}) AND length(number)={k + 5} AND substr(number,{k + 1}) GLOB '[0-9][0-9][0-9][0-9][0-9]'",
                  PREFIXES).fetchone()[0] + 1
    if n > MAX_NUMBER:
        raise Conflict(f'Der kan ikke oprettes flere gentegningskladder ({fmt(MAX_NUMBER)} er nået). Kontakt administratoren.')
    return fmt(n)


def _log_basket(c, b, action, **kw):
    activity.log(c, action, 'basket', b['number'], customer=kw.pop('customer', b.get('gu_name') or b.get('name') or ''), **kw)


def _log_line(c, line, action, **kw):
    activity.log(c, action, 'line', line['ident'], period=(line.get('period') or '')[:10], customer=line.get('customer') or '', **kw)


def _members(c, bid, ident):
    return [dict(r) for r in c.execute("SELECT * FROM basket_lines WHERE basket_id=? AND ident=? AND removed_at=''", (bid, ident))]


def _current(members, cur, known=''):
    """Tilknytninger, der hører til linjens NUVÆRENDE fornyelse.
    * Ciscos dato kendt: ankeret er ikke mere end 30 dage før den (samme regel som members_for og visningen).
    * Ciscos dato ukendt (linjen mangler i overblikket eller har ingen slutdato) – gennemgang af PR #65: sammenlign med den
      KENDTE periode (den valgte tilknytnings anker) begge veje; ellers kun tilknytninger uden periode. Aldrig "alt er aktuelt"."""
    if cur:
        return [m for m in members if not m['period'] or not periods.is_new(m['period'], cur)]
    if known:
        return [m for m in members if m['period'] and same_period(m['period'], known)]
    return [m for m in members if not m['period']]


def _anchor(c, ident, cur, known=''):
    """Gennemgang af PR #65: ÉT periodeanker pr. linje og fornyelse. En ny tilknytning arver det tidligste anker blandt ALLE
    linjens tilknytninger (alle kurve – også fjernede/flyttede og lukkede), som stadig hører til den nuværende fornyelse.
    Findes ingen, er ankeret linjens aktuelle Cisco-dato. Så kan en flytning aldrig flytte ankeret, og alle kurve vurderer
    samme fornyelse ens (som v1.23.0, hvor en status også måles fra den dato, den blev sat)."""
    if not cur:
        # Gennemgang af PR #65: Ciscos aktuelle periode kan ikke fastslås – bevar den valgte tilknytnings kendte periode
        # (eller ingen). Arv aldrig et anker uden periodekontrol (det kunne blande to fornyelser sammen).
        return known or ''
    best = ''
    for (p,) in c.execute("SELECT DISTINCT period FROM basket_lines WHERE ident=? AND period<>''", (ident,)):
        if periods.is_new(p, cur):
            continue   # tidligere fornyelse
        if not best or p < best:
            best = p
    return best or cur


def _known_newest_c(c, ident):
    """Som known_newest – direkte i databasen (bruges i flyt/fjern inden for transaktionen)."""
    r = c.execute("SELECT MAX(period) FROM basket_lines WHERE ident=? AND period<>''", (ident,)).fetchone()
    return (r[0] or '') if r else ''


UNCERTAIN_NOTE = 'Ciscos aktuelle dato er ukendt – vurderet mod senest kendte fornyelse'


# ---------------------------------------------------------------- linjer fra overblikket
def _overview_lines(c, rids, build):
    import renewal
    sent = str(build or '').strip()
    if not sent:
        raise renewal.Stale(renewal.MISSING_MSG)
    if sent != renewal.build_id(c):
        raise renewal.Stale(renewal.STALE_MSG)
    rids = list(dict.fromkeys(int(x) for x in rids))
    if not rids:
        raise ValueError('Ingen linjer valgt')
    if len(rids) > MAX_LINES:
        raise ValueError(f'Du har valgt {len(rids):,} linjer. Højst {MAX_LINES:,} linjer pr. handling – del handlingen op. Intet er ændret.'.replace(',', '.'))
    rows = []
    for k in range(0, len(rids), 500):
        part = rids[k:k + 500]
        rows += [dict(r) for r in c.execute(f'SELECT * FROM renewal_rows WHERE rid IN ({",".join("?" * len(part))})', part)]
    lines, skipped, seen = [], [], set()
    for r in rows:
        label = r.get('instance') or r.get('serial') or r.get('product') or str(r['rid'])
        if r.get('minor'):
            skipped.append({'line': label, 'reason': 'Minor-linje – følger sin hovedlinje'})
            continue
        if not r.get('ident'):
            skipped.append({'line': label, 'reason': 'Linjen har hverken instans- eller serienummer'})
            continue
        if r['ident'] in seen:
            continue
        seen.add(r['ident'])
        lines.append(_line_from_row(r))
    return lines, skipped


def _member_ids(data):
    """Valgte tilknytninger fra en kurv. Gennemgang af PR #65: for mange valgte afvises HELT (ingen lydløs afkortning)."""
    ids = list(dict.fromkeys(int(x) for x in (data.get('member_ids') or [])))
    if not ids:
        raise ValueError('Ingen linjer valgt')
    if len(ids) > MAX_LINES:
        raise ValueError(f'Du har valgt {len(ids):,} linjer. Højst {MAX_LINES:,} linjer pr. handling – del handlingen op. Intet er ændret.'.replace(',', '.'))
    return ids


def _line_from_row(r):
    cur = str(r.get('end_iso') or '')[:10]
    return {'ident': r['ident'], 'period': cur, 'cur': cur, 'customer': r.get('customer') or '',
            'customer_id': str(r.get('customer_id') or ''), 'gu': str(r.get('gu') or ''), 'gu_name': r.get('gu_name') or '',
            'product': r.get('product') or '', 'serial': r.get('serial') or '', 'instance': r.get('instance') or ''}


def _row_for_ident(c, ident):
    r = c.execute('SELECT * FROM renewal_rows WHERE ident=? ORDER BY minor, rid LIMIT 1', (ident,)).fetchone()
    return dict(r) if r else None


# ---------------------------------------------------------------- flyt / tilføj
def move(db, data, actor=''):
    """Læg linjer i en kurv (ny eller åben) og fjern dem eventuelt fra valgte kildekurve – i ÉN transaktion.

    data:
      source: 'overview' (rids + build) eller 'basket' (basket_id + member_ids)
      target: {'basket_id': N} eller {'new': {'name': '...'}}; token (valgfri) gør oprettelse af en ny kurv gentagelsessikker
      remove_from: [kurv-id] (kun fra overblikket – brugerens aktive valg; intet er valgt på forhånd)
      confirm: False -> kun plan (intet gemmes); True -> udfør
    Fra en bestemt kurv fjernes linjen KUN fra denne kurv. Ligger linjen allerede i målet (samme fornyelse), oprettes den
    ikke igen. Intet skrives som status."""
    import renewal
    renewal.rebuild(db)
    c = _begin(db)
    ok = False
    try:
        source = str(data.get('source') or 'overview')
        target = data.get('target') or {}
        token = _s(data.get('token'), 80) or None
        stamp = _now()
        if source == 'basket':
            src = _basket(c, data.get('basket_id'))
            ids = _member_ids(data)
            lines, skipped = [], []
            for mid in dict.fromkeys(ids):
                m = c.execute("SELECT * FROM basket_lines WHERE id=? AND basket_id=?", (mid, src['id'])).fetchone()
                if not m or m['removed_at']:
                    skipped.append({'line': str(mid), 'reason': 'Ligger ikke længere i gentegningskladden'})
                    continue
                m = dict(m)
                r = _row_for_ident(c, m['ident'])
                cur = str(r.get('end_iso') or '')[:10] if r else ''
                ref = cur or _known_newest_c(c, m['ident'])   # samme grundlag som visningen (også ved ukendt Cisco-dato)
                if ref and m['period'] and periods.is_new(m['period'], ref):
                    skipped.append({'line': m['instance'] or m['serial'] or m['product'], 'reason': 'Tidligere fornyelse – bevares som historik i gentegningskladden'})
                    continue
                line = _line_from_row(r) if r else {k: m[k] for k in ('ident', 'period', 'customer', 'customer_id', 'gu', 'product', 'serial', 'instance')} | {'gu_name': '', 'cur': ''}
                line['_from_member'] = m['id']
                line['_known'] = m['period']   # den valgte tilknytnings kendte periode (bruges, hvis Ciscos dato mangler)
                lines.append(line)
            remove_from = [src['id']]
        else:
            lines, skipped = _overview_lines(c, data.get('rids') or [], data.get('build'))
            remove_from = list(dict.fromkeys(int(x) for x in (data.get('remove_from') or [])))
        # Mål
        new_name = ''
        if target.get('basket_id'):
            tgt = _basket(c, target['basket_id'])
            if source == 'basket' and tgt['id'] == remove_from[0]:
                raise ValueError('Vælg en anden gentegningskladde end den, linjerne ligger i nu')
        else:
            if token:
                ex = c.execute('SELECT * FROM baskets WHERE create_token=?', (token,)).fetchone()
                tgt = dict(ex) if ex else None
            else:
                tgt = None
            if tgt is None:
                first = lines[0] if lines else {}
                new_name = _s((target.get('new') or {}).get('name'), NAME_MAX) or _s(first.get('gu_name') or first.get('customer'), NAME_MAX) or 'Ny gentegningskladde'
        tid = tgt['id'] if tgt else None
        if tid in remove_from:
            remove_from = [x for x in remove_from if x != tid]   # målet er aldrig en kilde
        sources = {}
        for bid in remove_from:
            sources[bid] = _basket(c, bid)
        # Plan
        plan = {'lines': len(lines), 'add': 0, 'already': 0, 'remove': {}, 'keep': {}, 'skipped': skipped,
                'target': tgt['number'] if tgt else '(ny gentegningskladde)', 'target_name': (tgt['name'] if tgt else new_name), 'existing': []}
        existing = {}
        work = []
        for ln in lines:
            cur, known = ln['cur'], ln.get('_known', '')
            ln['period'] = _anchor(c, ln['ident'], cur, known)   # samme anker som linjens øvrige tilknytninger i denne fornyelse
            if not cur:
                known = ln['period']
            in_target = _current(_members(c, tid, ln['ident']), cur, known) if tid else []
            others = [dict(r) for r in c.execute("SELECT l.*,b.number,b.name AS bname FROM basket_lines l JOIN baskets b ON b.id=l.basket_id "
                                                  "WHERE l.ident=? AND l.removed_at='' AND b.state='open' AND l.basket_id<>?", (ln['ident'], tid or -1))]
            others = _current(others, cur, known)
            rm = [o for o in others if o['basket_id'] in sources] if source != 'basket' else [o for o in others if o['id'] == ln.get('_from_member')]
            keep = [o for o in others if o not in rm]
            for o in others:
                e = existing.setdefault(o['basket_id'], {'id': o['basket_id'], 'number': o['number'], 'name': o['bname'], 'n': 0})
                e['n'] += 1
            carry = None
            if in_target:
                plan['already'] += 1
                # Gennemgang af PR #71 (f3d1168), TODO 47: ligger linjen allerede i målet, overføres en dokumenteret SENERE
                # frist (fx en aktiv forlængelse i kildekurven) til den eksisterende tilknytning – ingen dublet, aldrig kortere,
                # aldrig en ny tremånedersfrist (_new_deadline bruger kun eksisterende tilknytningers frister).
                want = _new_deadline(c, tid, ln, rm, stamp)
                have = max(line_deadline(m) for m in in_target)
                if want > have:
                    carry = {'members': [m['id'] for m in in_target if line_deadline(m) < want], 'old': have, 'new': want}
                    plan['deadline_carry'] = plan.get('deadline_carry', 0) + 1
                    plan.setdefault('carry', []).append({'line': ln.get('instance') or ln.get('serial') or ln.get('product') or ln['ident'],
                                                         'old': have, 'new': want})
            else:
                plan['add'] += 1
            for o in rm:
                plan['remove'][o['number']] = plan['remove'].get(o['number'], 0) + 1
            for o in keep:
                plan['keep'][o['number']] = plan['keep'].get(o['number'], 0) + 1
            work.append((ln, bool(in_target), rm, carry))
        plan['existing'] = sorted(existing.values(), key=lambda e: e['number'])
        if not data.get('confirm'):
            ok = False
            return {'dry_run': True, 'plan': plan}
        if not lines:
            raise ValueError('Ingen af de valgte linjer kan lægges i en gentegningskladde. ' + '; '.join(f"{s['line']}: {s['reason']}" for s in skipped[:5]))
        # Udfør (alt eller intet)
        created = False
        if tgt is None:
            first = lines[0]
            number = _next_number(c)
            cur = c.execute('INSERT INTO baskets(number,name,gu,gu_name,owner,created_at,created_by,create_token) VALUES(?,?,?,?,?,?,?,?)',
                            (number, new_name, first.get('gu') or '', _s(first.get('gu_name'), NAME_MAX), _s(actor, OWNER_MAX), stamp, _s(actor, OWNER_MAX), token))
            tgt = _basket(c, cur.lastrowid)
            tid = tgt['id']
            created = True
            _log_basket(c, tgt, 'basket_created', new=tgt['name'], details={'navn': tgt['name'], 'ansvarlig': tgt['owner'], 'linjer': len(lines)})
        added = removed = 0
        carried = 0
        for ln, already, rm, carry in work:
            if created:
                already, carry = False, None
            for o in rm:
                c.execute("UPDATE basket_lines SET removed_at=?,removed_by=?,removed_reason=? WHERE id=? AND removed_at=''",
                          (stamp, _s(actor, OWNER_MAX), _s(f"Flyttet til {tgt['number']}", REASON_MAX), o['id']))
                removed += 1
                _log_basket(c, {'number': o['number'], 'name': o['bname'], 'gu_name': ''}, 'basket_line_removed', customer=ln['customer'],
                            reason=f"Flyttet til {tgt['number']}", details=_line_details(ln))
            if not already:
                dl = _new_deadline(c, tid, ln, rm, stamp)
                c.execute('INSERT INTO basket_lines(basket_id,ident,period,customer,customer_id,gu,product,serial,instance,added_at,added_by,deadline) '
                          'VALUES(?,?,?,?,?,?,?,?,?,?,?,?)',
                          (tid, ln['ident'], ln['period'], ln['customer'], ln['customer_id'], ln['gu'], ln['product'], ln['serial'], ln['instance'],
                           stamp, _s(actor, OWNER_MAX), dl))
                added += 1
                _log_basket(c, tgt, 'basket_line_added', customer=ln['customer'], reason=(f"Flyttet fra {', '.join(o['number'] for o in rm)}" if rm else ''),
                            details=_line_details(ln))
            if already and carry:
                for mid in carry['members']:
                    c.execute('UPDATE basket_lines SET deadline=? WHERE id=?', (carry['new'], mid))
                carried += 1
                src = ', '.join(o['number'] for o in rm) or 'linjens øvrige tilknytninger'
                _log_basket(c, tgt, 'deadline_carried', field='behandlingsfrist', old=carry['old'], new=carry['new'], customer=ln['customer'],
                            reason=f'Overført fra {src} ved flytning (eksisterende frist – ikke en ny forlængelse)',
                            details=_line_details(ln) | {'tidligere frist': carry['old'], 'ny frist': carry['new']})
            if rm:
                _log_line(c, ln, 'basket_line_moved', old=', '.join(o['number'] for o in rm), new=tgt['number'], ref=tgt['number'],
                          details=_line_details(ln))
            elif not already:
                _log_line(c, ln, 'basket_line_added', new=tgt['number'], ref=tgt['number'], details=_line_details(ln))
        plan.update(target=tgt['number'], target_name=tgt['name'], target_id=tid, created=created, added_now=added, removed_now=removed, deadline_carried_now=carried)
        ok = True
        return plan
    finally:
        _end(c, ok)


def _new_deadline(c, tid, ln, rm, stamp):
    """#64 – ejerens beslutning 23-10-2026 (TODO 47): samme linje i samme fornyelsesperiode BEHOLDER sin interne
    behandlingsfrist – ved flytning, ved fjernelse og genplacering og ved tilføjelse til en anden kurv. Ingen af disse
    handlinger giver tre nye måneder; kun aktiv "Forlæng" (årsag + aktivitetslog) gør fristen senere.
    Fristen er den seneste blandt ALLE linjens tilknytninger i den nuværende fornyelse (alle kurve, også fjernede/flyttede
    og i lukkede kurve) – så en aktiv forlængelse følger linjen. Findes ingen: lagt-i-dato + tre kalendermåneder.
    En ny Cisco-periode (v1.23.0) er en ny fornyelse og starter forfra."""
    import deadlines
    cur, known = ln.get('cur') or '', ln.get('period') or ''
    prior = _current([dict(r) for r in c.execute('SELECT * FROM basket_lines WHERE ident=?', (ln['ident'],))], cur, known)
    prior += [o for o in rm if o['id'] not in {p['id'] for p in prior}]
    if prior:
        return max(line_deadline(o) for o in prior)
    return deadlines.add_months(deadlines.today())   # = lagt-i-datoen (deadlines.today() er dagens dato; testene kan simulere en anden)


def _line_details(ln):
    return {'serial': ln.get('serial') or '', 'instance': ln.get('instance') or '', 'product': ln.get('product') or '',
            'cisco_konto': ln.get('customer_id') or ''}


# ---------------------------------------------------------------- fjern
def remove(db, data, actor=''):
    """Fjern linjer fra ÉN kurv (kun tilknytningen til denne kurv). Aldrig et kundefravalg – ingen status skrives."""
    c = _begin(db)
    ok = False
    try:
        b = _basket(c, data.get('basket_id'))
        ids = _member_ids(data)
        rows = []
        for mid in ids:
            m = c.execute('SELECT * FROM basket_lines WHERE id=? AND basket_id=?', (mid, b['id'])).fetchone()
            if m and not m['removed_at']:
                rows.append(dict(m))
        if not data.get('confirm'):
            return {'dry_run': True, 'plan': {'remove': len(rows), 'basket': b['number']}}
        stamp = _now()
        reason = _s(data.get('reason'), REASON_MAX) or 'Fjernet fra gentegningskladden'
        for m in rows:
            c.execute("UPDATE basket_lines SET removed_at=?,removed_by=?,removed_reason=? WHERE id=? AND removed_at=''",
                      (stamp, _s(actor, OWNER_MAX), reason, m['id']))
            _log_basket(c, b, 'basket_line_removed', customer=m['customer'], reason=reason, details=_line_details(m))
            _log_line(c, m, 'basket_line_removed', old=b['number'], ref=b['number'], reason=reason, details=_line_details(m))
        ok = True
        return {'ok': True, 'removed_now': len(rows), 'basket': b['number']}
    finally:
        _end(c, ok)


# ---------------------------------------------------------------- ret navn, ansvarlig, note
def update(db, data, actor=''):
    c = _begin(db)
    ok = False
    try:
        b = _basket(c, data.get('id'))
        changes = []
        for fld, n in (('name', NAME_MAX), ('owner', OWNER_MAX), ('note', NOTE_MAX)):
            if fld in data:
                v = str(data.get(fld) or '').strip()
                if len(v) > n:
                    raise ValueError(f'Teksten er for lang (højst {n} tegn)')
                if fld == 'name' and not v:
                    raise ValueError('Gentegningskladden skal have et navn')
                if v != (b[fld] or ''):
                    changes.append((fld, b[fld] or '', v))
        for fld, old, new in changes:
            c.execute(f'UPDATE baskets SET {fld}=? WHERE id=?', (new, b['id']))
            _log_basket(c, b, 'basket_updated', field={'name': 'navn', 'owner': 'ansvarlig', 'note': 'note'}[fld], old=old, new=new)
        ok = True
        return {'ok': True, 'changed': len(changes)}
    finally:
        _end(c, ok)


# ---------------------------------------------------------------- afslut, annullér og genåbn (v1.31.0 leverance 2, #62)
STATE_LABELS = {'open': 'Åben', 'closed': 'Afsluttet', 'cancelled': 'Annulleret'}
CLOSE_REASONS = ('Færdig', 'Andet')
CANCEL_REASON = 'Oprettet ved en fejl'


def _without(links, basket_id):
    """Tilbudskoblingerne, som om kurven basket_id ikke længere bidrager med I gang (øvrige åbne kurve bevares).
    Grundlaget for senest kendte fornyelse ('known') er uændret – det bygger på ALLE tilknytninger."""
    import pmc
    out = pmc.Links(links)
    bm = getattr(links, 'baskets', None)
    if bm:
        out.baskets = {k: ({i: [m for m in ms if m['id'] != basket_id] for i, ms in v.items()} if k not in ('known', 'expired') else v) for k, v in bm.items()}
    else:
        out.baskets = bm
    return out


def _fingerprint_ok(c):
    """Overblikket er bygget af de nuværende kilder (ellers kan optællingen bygge på forældede Cisco-data)."""
    import renewal
    try:
        have = c.execute("SELECT v FROM renewal_meta WHERE k='fp'").fetchone()
        return bool(have) and have[0] == renewal._fingerprint(c)
    except sqlite3.OperationalError:
        return False


def _close_plan(c, b, links, renewal):
    """Optælling før og efter afslutning/annullering – beregnet med hele statusforrangen, som om netop denne kurv ikke
    bidrager. Uafsluttet = aktuel linje, der nu hverken er Booket eller Fravalgt, samt manglende linjer (ukendt resultat).
    Kontrolnøglen dækker alle berørte data, så også ændringer med uændrede totaler opdages."""
    import hashlib
    import statuses
    members = [dict(r) for r in c.execute("SELECT * FROM basket_lines WHERE basket_id=? AND removed_at='' ORDER BY id", (b['id'],))]
    rows = {}
    for m in members:
        if m['ident'] not in rows:
            rows[m['ident']] = _row_for_ident(c, m['ident'])
    offers = renewal._offers(c, [r.get('pmc_id') for r in rows.values() if r])
    bmap = getattr(links, 'baskets', None)
    after_links = _without(links, b['id'])
    before = {k: 0 for k in statuses.ORDER}
    after = {k: 0 for k in statuses.ORDER}
    history = missing = unfinished = 0
    key_parts = []
    for m in members:
        r = rows.get(m['ident'])
        if not r:
            missing += 1
            unfinished += 1
            key_parts.append([m['id'], m['ident'], m['period'], 'missing'])
            continue
        cur = str(r.get('end_iso') or '')[:10]
        ref = ref_period(m['ident'], cur, bmap)
        if ref and m['period'] and periods.is_new(m['period'], ref):
            history += 1
            key_parts.append([m['id'], m['ident'], m['period'], cur, 'history'])
            continue
        cb, _, _, tb = renewal.classify_row(r, offers, links)
        ca, _, _, ta = renewal.classify_row(r, offers, after_links)
        before[cb] += 1
        after[ca] += 1
        if cb not in (statuses.BOOKED_CAT, statuses.DECLINED):
            unfinished += 1
        others = sorted(o['id'] for o in members_for(r, after_links.baskets, cur)) if after_links.baskets else []
        key_parts.append([m['id'], m['ident'], m['period'], cur, r.get('customer_status') or '', r.get('nav') or '', tb, ta, others, cb, ca])
    key = hashlib.sha256(json.dumps([b['id'], b['state'], key_parts], ensure_ascii=False, sort_keys=True).encode()).hexdigest()[:32]
    return {'lines': len(members), 'before': before, 'after': after, 'history': history, 'missing': missing,
            'unfinished': unfinished, 'key': key, 'labels': dict(statuses.LABELS)}


def close(db, data, actor=''):
    """Afslut eller annullér en åben kurv. data: {basket_id, action: 'close'|'cancel', reason (Færdig/Andet), text, note,
    confirm, ack_unfinished, key}. Uden confirm: kun plan (intet gemmes). Tilknytningerne røres ikke, og der skrives aldrig
    en status eller et fravalg – kurven holder blot op med at give I gang."""
    import renewal
    action = str(data.get('action') or 'close')
    if action not in ('close', 'cancel'):
        raise ValueError('Ukendt handling')
    target = 'closed' if action == 'close' else 'cancelled'
    renewal.rebuild(db)
    c = _begin(db)
    ok = False
    try:
        b = _basket(c, data.get('basket_id'), need_open=False)
        if b['state'] == target:   # gentaget kald / dobbeltklik: ingen ændring og ingen hændelse
            return {'ok': True, 'unchanged': True, 'state': b['state'],
                    'message': f"{b['number']} er allerede {STATE_LABELS[target].lower()}. Intet er ændret."}
        if b['state'] != 'open':
            raise Conflict(f"{b['number']} er {STATE_LABELS.get(b['state'], b['state']).lower()}. Genåbn den først. Intet er ændret.")
        if not _fingerprint_ok(c):
            raise Conflict('Data er ændret (fx en ny import), siden optællingen blev vist. Åbn dialogen igen. Intet er ændret.')
        import pmc
        plan = _close_plan(c, b, pmc.quote_links(db), renewal)
        plan.update(number=b['number'], action=action, target=target)
        if not data.get('confirm'):
            return {'dry_run': True, 'plan': plan}
        if str(data.get('key') or '') != plan['key']:
            raise Conflict('Linjerne er ændret, siden optællingen blev vist. Se den nye optælling, og bekræft igen. Intet er ændret.', plan=plan)
        if action == 'close':
            kind = str(data.get('reason') or '').strip()
            if kind not in CLOSE_REASONS:
                raise ValueError('Vælg en årsag: Færdig eller Andet')
            text = str(data.get('text') or '').strip()
            if kind == 'Andet' and not text:
                raise ValueError('Skriv en årsag')
            reason = kind if kind == 'Færdig' else f'Andet: {text}'
        else:
            note = str(data.get('note') or '').strip()
            reason = CANCEL_REASON + (f' – {note}' if note else '')
        if len(reason) > REASON_MAX:
            raise ValueError(f'Årsagen er for lang (højst {REASON_MAX} tegn)')
        if plan['unfinished'] and not data.get('ack_unfinished'):
            raise Conflict(f"{plan['unfinished']} linjer er hverken Booket eller Fravalgt (eller findes ikke længere). Bekræft, at du har set det.",
                           plan=plan, need_ack=True)
        stamp = _now()
        c.execute("UPDATE baskets SET state=?,closed_at=?,closed_by=?,close_reason=? WHERE id=? AND state='open'",
                  (target, stamp, _s(actor, OWNER_MAX), reason, b['id']))
        _log_basket(c, b, 'basket_closed' if action == 'close' else 'basket_cancelled', field='tilstand', old=STATE_LABELS['open'],
                    new=STATE_LABELS[target], reason=reason,
                    details={'før': plan['before'], 'efter': plan['after'], 'tidligere fornyelse': plan['history'],
                             'findes ikke længere': plan['missing'], 'uafsluttede': plan['unfinished'], 'linjer': plan['lines']})
        ok = True
        return {'ok': True, 'state': target, 'plan': plan}
    finally:
        _end(c, ok)


def reopen(db, data, actor=''):
    """Genåbn en afsluttet eller annulleret kurv. Kun tilknytninger, der ikke er fjernet eller flyttet, giver igen I gang –
    med deres oprindelige lagt-i-dato og anker – og kun i linjens nuværende fornyelse (tidligere perioder forbliver
    historik efter den fælles regel). Intet andet ændres."""
    import renewal
    reason = str(data.get('reason') or '').strip()
    renewal.rebuild(db)
    c = _begin(db)
    ok = False
    try:
        b = _basket(c, data.get('basket_id'), need_open=False)
        if b['state'] == 'open':
            return {'ok': True, 'unchanged': True, 'state': 'open', 'message': f"{b['number']} er allerede åben. Intet er ændret."}
        if not reason:
            raise ValueError('Skriv en kort årsag til genåbningen')
        if len(reason) > REASON_MAX:
            raise ValueError(f'Årsagen er for lang (højst {REASON_MAX} tegn)')
        c.execute("UPDATE baskets SET state='open',closed_at='',closed_by='',close_reason='' WHERE id=? AND state=?", (b['id'], b['state']))
        _log_basket(c, b, 'basket_reopened', field='tilstand', old=STATE_LABELS.get(b['state'], b['state']), new=STATE_LABELS['open'], reason=reason,
                    details={'tidligere tilstand': STATE_LABELS.get(b['state'], b['state']), 'tidligere årsag': b['close_reason'],
                             'afsluttet': b['closed_at'], 'afsluttet af': b['closed_by'],
                             'fjernede tilknytninger (forbliver fjernet)': c.execute("SELECT COUNT(*) FROM basket_lines WHERE basket_id=? AND removed_at<>''", (b['id'],)).fetchone()[0]})
        ok = True
        return {'ok': True, 'state': 'open', 'previous': b['state']}
    finally:
        _end(c, ok)


# ---------------------------------------------------------------- visning
def _classifier(db):
    import pmc
    import renewal
    # Gennemgang af PR #65: byg overblikket, hvis en kilde er ændret (fx ny Cisco-import), FØR kurven læses – ellers kan
    # periodevurderingen bygge på forældede Cisco-data.
    renewal.rebuild(db)
    links = pmc.quote_links(db)
    return links, renewal


def _history_result(c, ident, period):
    """Resultatet af en TIDLIGERE fornyelse – aldrig den nye periodes status. 1) period_history, 2) booking via tilbud,
    3) ukendt."""
    for h in periods.lookup(c, 'line', [ident], limit=20).get(ident, []):
        if h.get('period') and same_period(h['period'], period):
            return {'status': h.get('status') or '', 'source': 'Periodehistorik', 'known': bool(h.get('status'))}
    try:
        for draft, new_status, per in c.execute("SELECT draft,new_status,period FROM quote_line_sync WHERE ident=? AND action='booked' AND undone_at='' "
                                                'ORDER BY id DESC', (ident,)):
            if per and same_period(per, period):
                return {'status': new_status or 'Booket', 'source': f'Tilbud {draft}', 'known': True}
    except sqlite3.OperationalError:
        pass
    return {'status': '', 'source': 'Ukendt – ikke registreret', 'known': False}


SKIP_LIMIT = 20


def matched_quotes(c, links, current):
    """#75 PR C (ejerens beslutning 23-10-2026, punkt 4): Renewal-tilbud OPRETTET UDEN gentegningskladde (direkte fra en
    CCW-R-eksport), hvis linjer sikkert er de samme som kladdens linjer. Kun en AFLEDT visning på kladden – intet gemmes, og
    tilbuddet, linjerne og deres status ændres ikke. Reglen er den samme som overalt ellers (pmc.matches_for_row):
    * match kun på instansnummer, ellers serienummer – aldrig kundenavn;
    * kun kladdelinjer i deres NUVÆRENDE fornyelse (current = [(tilknytning, overbliks-række)]);
    * kun tilbuddets nyeste version, ikke papirkurven, kun Renewal (ikke EA) og kun hovedlinjer (ikke NEW eller minor);
    * kun tilbud uden kladde (quotes.basket_id tom) – tilbud fra en kladde vises som hidtil på den kladde, de er oprettet fra;
    * tilbuddets egen fornyelsesperiode skal være den nuværende (pmc.link_is_old) – ellers springes linjen over;
    * usikkert = springes over: nummeret findes på flere hovedlinjer i overblikket, eller peger ikke entydigt på kladdens linje.
    Returnerer {'quotes': [...], 'skipped': [...], 'skipped_total': n}."""
    import pmc
    out = {'quotes': [], 'skipped': [], 'skipped_total': 0}
    if not current:
        return out
    cols = {r[1] for r in c.execute('PRAGMA table_info(quotes)')}
    bound = {r[0] for r in c.execute('SELECT id FROM quotes WHERE basket_id IS NOT NULL')} if 'basket_id' in cols else set()
    found, seen_pairs, seen_skips = {}, set(), set()

    def skip(e, label, reason):
        key = (e['id'], label, reason)
        if key in seen_skips:
            return
        seen_skips.add(key)
        out['skipped_total'] += 1
        if len(out['skipped']) < SKIP_LIMIT:
            out['skipped'].append({'draft': e.get('draft') or '', 'version': e.get('version'), 'line': label, 'reason': reason})

    for m, r in current:
        per = pmc.row_period(r)
        keys = [(k, v) for k, v in (('I', pmc.history._norm(r.get('instance'))), ('S', pmc.history._norm(r.get('serial')))) if v]
        label = r.get('instance') or r.get('serial') or m.get('product') or ''
        for k in keys:
            for e in links.get(k, []):
                if (e.get('kind') or 'renewal') != 'renewal' or not e.get('latest', True) or e.get('minor') or e['id'] in bound:
                    continue
                if e.get('unsafe'):
                    skip(e, label, 'Nummeret findes på flere linjer i overblikket')
                    continue
                if e.get('ident') != r['ident']:
                    # Nummeret hører til en anden overbliks-linje (eller kan ikke fastslås): ingen sikker kobling til kladdens linje.
                    if e.get('ident'):
                        continue
                    skip(e, label, 'Kan ikke afgøres sikkert')
                    continue
                # Samme fornyelse skal kunne bekræftes: begge perioder kendes, og tilbuddets periode ligger ikke
                # mere end 30 dage før eller efter kladdelinjens. Ellers springes koblingen over.
                if not e.get('period') or not per:
                    skip(e, label, 'Perioden kan ikke afgøres')
                    continue
                if pmc.link_is_old(e, per):
                    skip(e, label, 'Tilbuddet hører til en tidligere fornyelse')
                    continue
                if pmc.periods.is_new(per, e['period']):
                    skip(e, label, 'Tilbuddet hører til en senere fornyelse')
                    continue
                if (e['id'], m['id']) in seen_pairs:
                    continue   # samme tilbud og tilknytning via både instans og serie – tælles én gang
                seen_pairs.add((e['id'], m['id']))
                q = found.setdefault(e['id'], {'id': e['id'], 'draft': e.get('draft') or '', 'version': e.get('version'), 'name': e.get('name') or '',
                                               'status': e.get('status') or 'Kladde', 'owner': e.get('owner') or '', 'booked': bool(e.get('booked')),
                                               'archived': bool(e.get('archived')), 'lines': 0, 'excluded': 0})
                q['lines'] += 1
                if e.get('excluded'):
                    q['excluded'] += 1
    out['quotes'] = sorted(found.values(), key=lambda q: (q['draft'], q['id']))
    out['basket_lines'] = len(current)
    return out


def detail(db, bid):
    import statuses
    links, renewal = _classifier(db)
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        b = _basket(c, bid, need_open=False)
        members = [dict(r) for r in c.execute('SELECT * FROM basket_lines WHERE basket_id=? ORDER BY removed_at<>\'\', customer, product, id', (b['id'],))]
        active = [m for m in members if not m['removed_at']]
        rows = {}
        for m in active:
            if m['ident'] not in rows:
                rows[m['ident']] = _row_for_ident(c, m['ident'])
        offers = renewal._offers(c, [r.get('pmc_id') for r in rows.values() if r])
        bmap = getattr(links, 'baskets', None)
        import basket_compare
        marks = basket_compare.latest_marks(c, b['id'])
        compares = basket_compare.runs(c, b['id'])
        out_lines, counts = [], {'none': 0, 'in_progress': 0, 'booked': 0, 'declined': 0, 'history': 0, 'missing': 0, 'uncertain': 0, 'expired': 0}
        current_pairs = []   # #75 PR C: kladdens linjer i deres nuværende fornyelse (til tilbud uden kladde)
        import deadlines
        day = deadlines.today()
        for m in active:
            r = rows.get(m['ident'])
            item = {k: m[k] for k in ('id', 'ident', 'period', 'customer', 'customer_id', 'gu', 'product', 'serial', 'instance', 'added_at', 'added_by')}
            item['deadline'] = line_deadline(m)   # #64
            item['deadline_expired'] = deadlines.expired(item['deadline'], day)
            if not r:
                item.update(state='missing', note='Findes ikke længere i overblikket')
                counts['missing'] += 1
            else:
                cur = str(r.get('end_iso') or '')[:10]
                item.update(current_end=cur, owner=r.get('owner') or '', customer=r.get('customer') or m['customer'],
                            # #295 A3 (E6): linjens debitor og koncern (kun visning – "Markér debitor" og hvem der overtager linjerne)
                            debitor=r.get('deb_no') or '', debitor_label=r.get('deb_label') or '', koncern=r.get('card_key') or '',
                            koncern_label=r.get('kon_label') or '', hk=r.get('hk') or '')   # #295 B2: linjens hovedkontrakt
                ref = ref_period(m['ident'], cur, bmap)
                if ref and m['period'] and periods.is_new(m['period'], ref):
                    hr = _history_result(c, m['ident'], m['period'])
                    item.update(state='history', history_status=hr['status'], history_source=hr['source'], history_known=hr['known'],
                                note=f'Tidligere fornyelse · aktuelt hos Cisco: {cur}' if cur else 'Tidligere fornyelse · Ciscos aktuelle dato er ukendt')
                    counts['history'] += 1
                else:
                    cat, derived, offer, treatment = renewal.classify_row(r, offers, links)
                    current_pairs.append((m, r))
                    item.update(state='current', customer_status=r.get('customer_status') or '', status_cat=statuses.LABELS[cat], status_cat_key=cat,
                                derived_status=derived, nav=r.get('nav') or '')
                    counts[cat] += 1
                    if cat not in (statuses.BOOKED_CAT, statuses.DECLINED):
                        item['open'] = True   # #64: uafsluttet – omfattes af forlængelse og varsler
                        if item['deadline_expired']:
                            counts['expired'] += 1
                            item['expired_note'] = 'Behandlingsfristen er udløbet – tæller ikke længere som I gang'
                    if not cur:   # utilstrækkelige oplysninger: vis usikkerheden
                        item.update(period_uncertain=True, note=UNCERTAIN_NOTE + (f' ({ref})' if ref else ' (ingen kendt)'))
                        counts['uncertain'] += 1
                    mk = marks.get(m['id'])
                    if mk and cat not in (statuses.BOOKED_CAT, statuses.DECLINED):   # v1.37.0 (#74, PR 2): nyeste sammenholdning
                        import basket_compare
                        item['compare'] = {'grp': mk['grp'], 'decision': mk['decision'], 'reason': mk['reason'], 'run_no': mk['run_no'],
                                           'label': (f"{basket_compare.PENDING_LABEL} ({mk['reason']})" if mk['decision'] == 'decline' else
                                                     basket_compare.KEEP_LABEL if mk['decision'] == 'keep' else
                                                     basket_compare.GROUP_LABELS['date'] if mk['grp'] == 'date' else '')}
                    others = [o for o in (renewal_members(r, bmap) or []) if o['id'] != b['id']]
                    item['other_baskets'] = [o['number'] for o in others]
                    if (r.get('customer_status') or '') in statuses.BOOKED:   # #63: bookinglås (reference/årsag)
                        import locks
                        lk = locks.lock_for(c, r)
                        if lk:
                            item['lock'] = {'kind': lk['kind'], 'label': lk['label']}
            out_lines.append(item)
        removed = [{k: m[k] for k in ('id', 'ident', 'customer', 'product', 'serial', 'instance', 'period', 'added_at', 'added_by',
                                      'removed_at', 'removed_by', 'removed_reason')} for m in members if m['removed_at']]
        opn = [i['deadline'] for i in out_lines if i.get('open')]
        ext = any(i.get('open') and i['deadline'] != deadlines.add_months(str(i['added_at'])[:10]) for i in out_lines)
        cur_dl = min(opn) if opn else ''
        dinfo = {'current': cur_dl, 'proposal': deadlines.proposal(cur_dl, day) if cur_dl else '', 'today': day, 'open_lines': len(opn),
                 'can_extend': b['state'] == 'open' and bool(opn), 'months': deadlines.MONTHS, 'extended': ext}
        # #75 PR B: tilbud oprettet fra gentegningskladden (alle versioner; nyeste pr. kladdenummer markeres)
        qs = []
        if 'basket_id' in {r[1] for r in c.execute('PRAGMA table_info(quotes)')}:
            for qid, draft, ver, st, bk, run in c.execute("SELECT q.id,q.draft,q.version,q.status,COALESCE(q.booked_at,''),COALESCE(r.run_no,0) FROM quotes q "
                                                         'LEFT JOIN basket_compares r ON r.id=q.basket_compare_id '
                                                         'WHERE q.basket_id=? AND COALESCE(q.deleted,0)=0 ORDER BY q.draft, q.version', (b['id'],)):
                qs.append({'id': qid, 'draft': draft, 'version': ver, 'status': st, 'booked': bool(bk), 'run_no': run})
            latest = {}
            for x in qs:
                latest[x['draft']] = x['id']
            for x in qs:
                x['latest'] = latest[x['draft']] == x['id']
        newest_run = compares[0] if compares else None
        can_quote = bool(newest_run) and c.execute('SELECT 1 FROM basket_compare_file_lines WHERE compare_id=? LIMIT 1', (newest_run['id'],)).fetchone() is not None
        mq = matched_quotes(c, links, current_pairs)   # #75 PR C: tilbud uden kladde med de samme linjer (afledt, intet gemmes)
        # #295 B2 (krav 16–17): forslaget til hovedkontrakt pr. debitor – kladdens debitorer og deres koncerner ("Saml alt på én
        # debitor" kan vælge den øverste debitor). Kun visning; intet gemmes, og Navision-udtrækket er uændret.
        import hovedkontrakt
        hk_nos = {x.get('debitor') for x in out_lines if x.get('debitor')} | {x.get('koncern') for x in out_lines if x.get('koncern')}
        main = {'known': hovedkontrakt.known(c), 'debitors': hovedkontrakt.suggest(c, hk_nos)}
        return {'basket': b, 'lines': out_lines, 'removed': removed, 'counts': counts, 'deadline': dinfo, 'compares': compares, 'quotes': qs, 'main': main,
                'quote_ready': can_quote, 'matched_quotes': mq['quotes'], 'matched_skipped': mq['skipped'],
                'matched_skipped_total': mq['skipped_total'], 'matched_basket_lines': mq.get('basket_lines', 0)}


def renewal_members(r, bmap):
    return members_for(r, bmap, str(r.get('end_iso') or '')[:10])


def listing(db, args=None):
    """Kurveliste med optælling pr. kategori (samme regel som overblikket)."""
    args = args or {}
    # 'all' = alle kurve (brugerfladen sender 'all'). Gennemgang af PR #67: en tom værdi ('state=') fjernes af serverens
    # parse_qs og blev derfor til standarden 'open' – brugerfladen sender nu den eksplicitte værdi 'all'. Mangler state, er
    # standarden fortsat åbne kurve.
    state = str(args['state'] if 'state' in args and args['state'] is not None else 'open')
    q = str(args.get('q') or '').strip().casefold()[:120]
    owner = str(args.get('owner') or '').strip()
    import deadlines
    import statuses
    day = deadlines.today()
    links, renewal = _classifier(db)
    bmap = getattr(links, 'baskets', None)
    out = []
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        if not _has_tables(c):
            return {'baskets': []}
        where, params = [], []
        if state in ('open', 'closed', 'cancelled'):
            where.append('state=?')
            params.append(state)
        if owner:
            where.append('owner=?')
            params.append(owner)
        bl = [dict(r) for r in c.execute('SELECT * FROM baskets' + (' WHERE ' + ' AND '.join(where) if where else '') + ' ORDER BY number DESC', params)]
        for b in bl:
            ms = [dict(r) for r in c.execute("SELECT ident,period,customer,customer_id,product,serial,instance,added_at,deadline FROM basket_lines WHERE basket_id=? AND removed_at=''", (b['id'],))]
            if q and q not in (b['number'] + ' ' + b['name'] + ' ' + b['gu_name'] + ' ' + b['owner'] + ' ' +
                               ' '.join(m['customer'] + ' ' + m['serial'] + ' ' + m['instance'] for m in ms)).casefold():
                continue
            counts = {'none': 0, 'in_progress': 0, 'booked': 0, 'declined': 0, 'history': 0, 'missing': 0, 'uncertain': 0, 'expired': 0}
            ends, dls = [], []
            rows = {}
            for m in ms:
                rows[m['ident']] = rows.get(m['ident']) or _row_for_ident(c, m['ident'])
            offers = renewal._offers(c, [r.get('pmc_id') for r in rows.values() if r])
            for m in ms:
                r = rows.get(m['ident'])
                if not r:
                    counts['missing'] += 1
                    continue
                cur = str(r.get('end_iso') or '')[:10]
                ref = ref_period(m['ident'], cur, bmap)
                if ref and m['period'] and periods.is_new(m['period'], ref):
                    counts['history'] += 1
                    continue
                cat = renewal.classify_row(r, offers, links)[0]
                counts[cat] += 1
                if cat not in (statuses.BOOKED_CAT, statuses.DECLINED):   # #64: uafsluttet linje – frist og udløb
                    dl = line_deadline(m)
                    dls.append(dl)
                    if deadlines.expired(dl, day):
                        counts['expired'] += 1
                if not cur:
                    counts['uncertain'] += 1
                if cur:
                    ends.append(cur)
            b.update(lines=len(ms), counts=counts, first_end=min(ends) if ends else '', last_end=max(ends) if ends else '',
                     deadline=min(dls) if dls and b['state'] == 'open' else '')
            b.pop('create_token', None)
            out.append(b)
    return {'baskets': out}


def open_for_dialog(db):
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        if not _has_tables(c):
            return []
        return [dict(r) for r in c.execute("SELECT b.id,b.number,b.name,b.gu,b.gu_name,b.owner,(SELECT COUNT(*) FROM basket_lines l WHERE l.basket_id=b.id AND l.removed_at='') AS n "
                                           "FROM baskets b WHERE b.state='open' ORDER BY b.number DESC")]


# ---------------------------------------------------------------- #64: behandlingsfrist og forlængelse
def _open_members(c, b, links, renewal):
    """Kurvens uafsluttede, aktuelle linjer: aktive tilknytninger i linjens nuværende fornyelse, der hverken er Booket eller
    Fravalgt. Det er dem, en forlængelse og et varsel gælder (bookede, fravalgte og tidligere perioder røres ikke)."""
    import statuses
    bmap = getattr(links, 'baskets', None)
    members = [dict(r) for r in c.execute("SELECT * FROM basket_lines WHERE basket_id=? AND removed_at='' ORDER BY id", (b['id'],))]
    rows = {}
    for m in members:
        if m['ident'] not in rows:
            rows[m['ident']] = _row_for_ident(c, m['ident'])
    offers = renewal._offers(c, [r.get('pmc_id') for r in rows.values() if r])
    out = []
    for m in members:
        r = rows.get(m['ident'])
        if not r:
            continue   # findes ikke længere i overblikket – ukendt resultat, ingen frist at forlænge
        cur = str(r.get('end_iso') or '')[:10]
        ref = ref_period(m['ident'], cur, bmap)
        if ref and m['period'] and periods.is_new(m['period'], ref):
            continue   # tidligere fornyelse
        cat = renewal.classify_row(r, offers, links)[0]
        if cat in (statuses.BOOKED_CAT, statuses.DECLINED):
            continue
        out.append(m)
    return out


def deadline_groups(c):
    """[(kurv, {frist: antal linjer})] for åbne kurve – grundlaget for varslet 21 dage før fristen (én besked pr. kurv og frist)."""
    import pmc
    import renewal
    links = pmc.links_c(c)
    out = []
    for b in [dict(r) for r in c.execute("SELECT * FROM baskets WHERE state='open' ORDER BY id")]:
        groups = {}
        for m in _open_members(c, b, links, renewal):
            dl = line_deadline(m)
            if dl:
                groups[dl] = groups.get(dl, 0) + 1
        if groups:
            out.append((b, groups))
    return out


def extend(db, data, actor=''):
    """Forlæng kurvens interne behandlingsfrist (#64). Gælder kurvens aktuelle, uafsluttede linjer – ikke bookede, fravalgte
    eller tidligere perioder. Den nuværende frist er den tidligste blandt disse linjer. Forslag: tre kalendermåneder oven i
    den. Ny dato skal ligge efter den nuværende frist og i fremtiden; årsag er obligatorisk. En linje med en senere frist
    bevarer sin frist (fristen gøres aldrig kortere). Lagt-i-datoen ændres aldrig. Aktivitetslog i samme transaktion."""
    import deadlines
    import pmc
    import renewal
    reason = deadlines._reason(data)
    renewal.rebuild(db)
    c = _begin(db)
    ok = False
    try:
        b = _basket(c, data.get('basket_id'), need_open=False)
        if b['state'] != 'open':
            raise Conflict(f"{b['number']} er {STATE_LABELS.get(b['state'], b['state']).lower()}. Genåbn gentegningskladden først (genåbning forlænger ikke fristen). Intet er ændret.")
        if not _fingerprint_ok(c):
            raise Conflict('Data er ændret (fx en ny import), siden gentegningskladden blev vist. Åbn gentegningskladden igen. Intet er ændret.')
        mem = _open_members(c, b, pmc.links_c(c), renewal)
        if not mem:
            raise ValueError('Gentegningskladden har ingen uafsluttede linjer i den nuværende fornyelse. Intet at forlænge.')
        cur = min(line_deadline(m) for m in mem)
        if str(data.get('expected') or cur) != cur:
            raise Conflict(f'Fristen er ændret i mellemtiden (nu {deadlines.dk(cur)}). Se gentegningskladden igen. Intet er ændret.', current=cur)
        day = deadlines.today()
        new = deadlines._validate_new(data.get('deadline'), cur, day)
        changed = 0
        for m in mem:
            if line_deadline(m) < new:
                c.execute('UPDATE basket_lines SET deadline=? WHERE id=?', (new, m['id']))
                changed += 1
        _log_basket(c, b, 'deadline_extended', field='behandlingsfrist', old=cur, new=new, reason=reason,
                    details={'tidligere frist': cur, 'ny frist': new, 'linjer forlænget': changed,
                             'linjer med senere frist (uændret)': len(mem) - changed, 'uafsluttede linjer': len(mem)})
        deadlines.sync(c)
        ok = True
        return {'ok': True, 'deadline': new, 'previous': cur, 'changed': changed, 'lines': len(mem)}
    finally:
        _end(c, ok)
