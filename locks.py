"""v1.31.x leverance 3 (#63): første booking låser – bookinglås pr. linje og fornyelsesperiode.

Ejerens beslutninger 22-10-2026 (#63, kommentarer på PR #61):
* Første booking låser den sikkert identificerede linje for dens aktuelle fornyelsesperiode. En anden booking af samme
  linje og periode afvises på serveren – også med overlap-bekræftelse.
* Manuel Booket (uden tilbud) låser også og kræver en ikke-tom årsag (person, tid og årsag i den fælles aktivitetslog).
* Eksisterende manuelle Booket-markeringer låser, når linje og periode kan identificeres sikkert. Mangler årsagen, vises
  "Tidligere manuel Booket – årsag ikke registreret". Historiske årsager og personer opfindes aldrig.
* "Ophæv manuel Booket" (redigeringsret + obligatorisk årsag) ophæver KUN en manuel markering – aldrig en tilbudsbooking.
  En tilbudsbooking kan ikke frigives i denne leverance (uafklaret – ejerens besked).
* En ny fornyelsesperiode følger v1.23.0: låsen fra den tidligere periode blokerer ikke den nye.

Låsen gemmes IKKE i en ny tabel (ingen parallel historik). Den udledes af eksisterende driftsdata:
* Låst = linjens status på kunden er en Booket-status (statuses.BOOKED) i linjens NUVÆRENDE periode. Status hører allerede
  til én periode (v1.23.0): viser Cisco en ny periode, flyttes den til periodehistorikken, og låsen er væk.
* Oprindelse = en aktiv bookingpost fra et Renewal-tilbud i samme periode (quote_line_sync, action 'booked'), som linjens
  status stadig stammer fra (samme kontrol som genvalg, quote_sync._still_ours). Ellers er låsen manuel.
* Årsag og person til en manuel markering hentes fra den fælles aktivitetslog (seneste hændelse, der satte statussen).
"""
import sqlite3

import activity
import periods
import statuses

BOOKED = statuses.BOOKED
UNKNOWN_REASON = 'Tidligere manuel Booket – årsag ikke registreret'


def _same(a, b):
    return not (a and b and (periods.is_new(a, b) or periods.is_new(b, a)))


def _booked_since(c, r, rec):
    """Gennemgang af PR #68: et tilladt skift MELLEM Booket-statusser (fx Booket -> Booket til EOS) bevarer bookingens
    oprindelse. Kræver positiv dokumentation: samme lognøgle som ved bookingen, tilbuddets egen statushændelse findes, og
    ALLE senere statushændelser på linjen er Booket-statusser (linjen har aldrig forladt Booket siden bookingen)."""
    import quote_sync
    ref_event, ref_key = rec[5], rec[6]
    if not ref_event or not ref_key or quote_sync._event_key(c, r) != ref_key:
        return False
    if (r.get('customer_status') or '').strip() not in BOOKED:
        return False
    ev = c.execute('SELECT line_key,new_status FROM pmc_status_events WHERE id=?', (ref_event,)).fetchone()
    if not ev or ev[0] != ref_key or ev[1] != rec[2]:
        return False
    later = [x[0] or '' for x in c.execute('SELECT new_status FROM pmc_status_events WHERE line_key=? AND id>?', (ref_key, ref_event))]
    return all(x in BOOKED for x in later)


def quote_booking(c, r):
    """Aktiv tilbudsbooking for linjen r i dens nuværende periode, som linjens status stadig stammer fra – eller None.
    Et senere skift mellem Booket-statusser bevarer oprindelsen (_booked_since)."""
    import quote_sync
    try:
        recs = c.execute("SELECT id,prev_status,new_status,had_override,period,ref_event,ref_key,kind,draft,quote_id,at,actor "
                         "FROM quote_line_sync WHERE ident=? AND action='booked' AND undone_at='' ORDER BY id DESC", (r['ident'],)).fetchall()
    except sqlite3.OperationalError:
        return None
    cur = str(r.get('end_iso') or '')[:10]
    for rec in recs:
        if rec[4] and cur and not _same(rec[4], cur):
            continue   # tidligere periode
        if quote_sync._still_ours(c, r, rec[:7]) or _booked_since(c, r, rec):
            return rec
    return None


def _period_ok(ev_period, cur):
    """Hændelsen hører dokumenteret til linjens NUVÆRENDE fornyelse. Mangler en af datoerne (eller begge), kan det ikke
    fastslås, og hændelsen regnes ikke med – årsagen står så som ikke registreret (gennemgang af PR #68, 8a83412)."""
    ev_period = str(ev_period or '')[:10]
    if not ev_period or not cur:
        return False
    return _same(ev_period, cur)


def _manual_source(c, r):
    """Den AKTUELLE registrering af linjens Booket-status: (årsag, person, tidspunkt, kilde).
    Gennemgang af PR #68: kun den seneste statusregistrering på linjen tæller, og kun hvis den hører til linjens nuværende
    periode og satte netop den nuværende status. En årsag fra en tidligere fornyelse (eller fra en registrering, der
    siden er afløst) vises aldrig – så står årsagen som ikke registreret."""
    keys = [('line', r['ident'])]
    if r.get('pmc_id') is not None:
        row = c.execute('SELECT customer,product,serial,instance FROM pmc_rows WHERE id=?', (r['pmc_id'],)).fetchone()
        if row:
            keys.append(('pmc_line', '|'.join(str(v or '') for v in row)))
    st = r.get('customer_status') or ''
    cur = str(r.get('end_iso') or '')[:10]
    best = None
    try:
        for et, key in keys:
            ev = c.execute("SELECT id,reason,actor,actor_kind,ts,new_value,period FROM activity_log WHERE entity_type=? AND entity_key=? "
                           "AND field='customer_status' ORDER BY id DESC LIMIT 1", (et, key)).fetchone()
            if ev and (best is None or ev[0] > best[0]):
                best = ev
    except sqlite3.OperationalError:
        best = None
    if best and not (best[5] == st and _period_ok(best[6], cur)):
        best = None   # seneste registrering satte en anden status eller hører til en anden fornyelse
    if best and (best[1] or '').strip():
        return best[1], best[2] or '', best[4] or '', 'program'
    if best:
        return UNKNOWN_REASON, best[2] or '', best[4] or '', 'program'
    if r.get('pmc_id') is not None:
        x = c.execute("SELECT COALESCE(xl_status,'') FROM pmc_rows WHERE id=?", (r['pmc_id'],)).fetchone()
        if x and x[0] == st:
            return UNKNOWN_REASON, '', '', 'pmc-ark'
    return UNKNOWN_REASON, '', '', 'ukendt'


def lock_for(c, r):
    """Bookinglåsen for én overbliks-linje (dict fra renewal_rows) – eller None, hvis linjen ikke er låst."""
    st = (r.get('customer_status') or '').strip()
    if st not in BOOKED or not r.get('ident'):
        return None
    rec = quote_booking(c, r)
    if rec:
        v = c.execute('SELECT version,name FROM quotes WHERE id=?', (rec[9],)).fetchone()
        ref = f"{rec[8]} v{v[0]}" if v else rec[8]
        return {'kind': 'quote', 'status': st, 'draft': rec[8], 'quote_kind': rec[7], 'quote_id': rec[9], 'ref': ref,
                'at': rec[10], 'by': rec[11] or '', 'period': rec[4] or str(r.get('end_iso') or '')[:10],
                'label': f'Booket i {ref}', 'rec_id': rec[0]}   # #88: bookingposten (dækningen står på den)
    reason, by, at, src = _manual_source(c, r)
    known = reason != UNKNOWN_REASON
    label = 'Manuelt markeret Booket' + (' (PMC-arket)' if src == 'pmc-ark' else '') + (f' – årsag: {reason}' if known else f' – {UNKNOWN_REASON[0].lower()}{UNKNOWN_REASON[1:]}')
    return {'kind': 'manual', 'status': st, 'reason': reason, 'reason_known': known, 'by': by, 'at': at, 'source': src,
            'period': str(r.get('end_iso') or '')[:10], 'label': label}


def locks_for(c, rows):
    """{ident: lås} for de låste linjer blandt rows."""
    out = {}
    for r in rows:
        if r and r.get('ident') and r['ident'] not in out:
            lk = lock_for(c, r)
            if lk:
                out[r['ident']] = lk
    return out


def quote_locks(c, q):
    """Til tilbudsredigeringen: tilbuddets linjer, der er låst af en booking (dette eller et andet tilbud, eller manuel).
    [{'instance','serial','label','own'}] – own=True, når låsen er dette tilbuds egen booking. Kun sikkert koblede linjer i
    tilbuddets periode (samme kobling som bookingen); læser kun – ingen skrivning."""
    import quote_sync
    out = []
    if (q.get('kind') or 'renewal') != 'renewal':
        return out
    try:
        for item in quote_sync._lines(q):
            if quote_sync._is_new(item):
                continue   # v1.35.1 (gennemgang af PR #81): ny dækning (NEW) er ikke fornyelsen – den er aldrig låst af en booking
            rows = quote_sync._rows(c, item['key'])
            if len(rows) != 1:
                continue
            r = rows[0]
            anchor = quote_sync._anchor(c, q['id'], item['key'])
            if anchor and r.get('end_iso') and periods.is_new(anchor, r['end_iso']):
                continue
            lk = lock_for(c, r)
            if lk:
                own = lk['kind'] == 'quote' and lk['draft'] == q.get('draft') and lk['quote_kind'] == (q.get('kind') or 'renewal')
                out.append({'instance': item['instance'], 'serial': item['serial'], 'label': lk['label'], 'own': own, 'kind': lk['kind']})
    except sqlite3.OperationalError:
        return []
    return out


def guard_status_change(c, r, new_value):
    """Serverkontrol ved en almindelig statusændring: en låst linje må ikke skifte væk fra Booket ad den vej.
    Manuel Booket ophæves med "Ophæv manuel Booket" (årsag); en tilbudsbooking kan ikke frigives her. Returnerer en
    forklaring (afvisning) – eller ''."""
    if (new_value or '') in BOOKED:
        return ''
    lk = lock_for(c, r)
    if not lk:
        return ''
    line = r.get('instance') or r.get('serial') or r.get('product') or r['ident']
    if lk['kind'] == 'quote':
        return f'{line}: linjen er booket i {lk["ref"]} og er låst for denne fornyelse. Brug "Annullér booking…" på tilbuddet (kræver årsag).'
    return f'{line}: linjen er manuelt markeret Booket og er låst. Brug "Ophæv manuel Booket" (kræver årsag).'


def release_manual(db, data):
    """"Ophæv manuel Booket" for valgte overbliks-linjer. data: {rids, build, reason}. Kun manuelle markeringer i linjens
    nuværende periode ophæves; tilbudsbookinger springes over med forklaring. Status genberegnes efter øvrige gyldige
    kilder: har PMC-arket en anden (ikke-Booket) status for samme periode, følger linjen arket igen; ellers bliver status
    tom, så tilbud, kurve og Servicetilstand afgør kategorien (statuses.classify). Én hændelse pr. linje i samme
    transaktion. Fejler loggen, rulles alt tilbage."""
    import datetime
    import renewal
    reason = str(data.get('reason') or '').strip()
    if not reason:
        raise ValueError('Skriv en årsag til at ophæve den manuelle Booket-markering. Intet er ændret.')
    if len(reason) > 1000:
        raise ValueError('Årsagen er for lang (højst 1000 tegn)')
    rids = [int(x) for x in (data.get('rids') or [])][:2000]
    if not rids:
        raise ValueError('Ingen linjer valgt')
    renewal.rebuild(db)
    c = sqlite3.connect(db, timeout=30, isolation_level=None)
    c.row_factory = sqlite3.Row
    released, skipped = [], []
    try:
        c.execute('BEGIN IMMEDIATE')
        sent = str(data.get('build') or '').strip()
        if not sent:
            raise renewal.Stale(renewal.MISSING_MSG)
        if sent != renewal.build_id(c):
            raise renewal.Stale(renewal.STALE_MSG)
        rows = []
        for k in range(0, len(rids), 500):
            part = rids[k:k + 500]
            rows += [dict(x) for x in c.execute(f'SELECT * FROM renewal_rows WHERE rid IN ({",".join("?" * len(part))})', part)]
        stamp = datetime.datetime.now().isoformat(timespec='seconds')
        done = set()
        for r in rows:
            line = r.get('instance') or r.get('serial') or r.get('product') or r['ident']
            if r['ident'] in done or (r['pmc_id'] is not None and ('pmc', r['pmc_id']) in done):
                continue
            lk = lock_for(c, r)
            if not lk:
                skipped.append({'line': line, 'reason': 'Ikke markeret Booket i den aktuelle fornyelse'})
                continue
            if lk['kind'] == 'quote':
                skipped.append({'line': line, 'reason': f'Booket i {lk["ref"]} – en tilbudsbooking kan ikke ophæves her (brug "Annullér booking…" på tilbuddet)'})
                continue
            done.add(r['ident'])
            if r['pmc_id'] is not None:
                done.add(('pmc', r['pmc_id']))
            old = r['customer_status'] or ''
            renewal.write_c(c, r, 'customer_status', '', stamp, set(), log=False)
            if r['pmc_id'] is not None:
                xl = c.execute("SELECT COALESCE(xl_status,'') FROM pmc_rows WHERE id=?", (r['pmc_id'],)).fetchone()
                if xl and xl[0] and xl[0] not in BOOKED:
                    renewal.follow_pmc_row_c(c, r, 'customer_status', log=False)   # periode-rigtig (v1.23.1): en ældre arkværdi gælder ikke
            new = (c.execute('SELECT customer_status FROM renewal_rows WHERE rid=?', (r['rid'],)).fetchone() or [''])[0] or ''
            activity.log(c, 'manual_booked_released', 'line', r['ident'], field='customer_status', old=old, new=new,
                         period=str(r.get('end_iso') or '')[:10], customer=r.get('customer') or '', reason=reason,
                         details={'tidligere årsag': lk['reason'], 'tidligere registreret af': lk['by'], 'kilde': lk['source'],
                                  'serial': r.get('serial') or '', 'instance': r.get('instance') or '', 'pmc_id': r.get('pmc_id')})
            released.append({'line': line, 'old': old, 'new': new})
        if not released:
            raise ValueError('Ingen af de valgte linjer har en manuel Booket-markering, der kan ophæves. Intet er ændret. '
                             + '; '.join(f"{s['line']}: {s['reason']}" for s in skipped[:5]))
        c.execute('COMMIT')
    except BaseException:
        if c.in_transaction:
            c.execute('ROLLBACK')
        raise
    finally:
        c.close()
    renewal._changed(db)
    return {'ok': True, 'released': len(released), 'lines': released, 'skipped': skipped}
