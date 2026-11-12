"""v1.39.6 (#153, ejerens beslutninger 27-10-2026): periodestatus og fælles optælling.

Status og optælling i et valgt vindue (datointerval eller ét/flere Cisco-kvartaler) følger den KONKRETE fornyelse, der
udløber i vinduet – ikke datoen, bookingen blev udført:
* En fornyelse = én linje (overblikkets ident) eller én aftale (subscription-ID) + dens periode (udløbsdato). Nøglen er
  (art, nøgle, periode), så samme fornyelse aldrig tælles to gange, og to fornyelser aldrig blandes sammen.
* Nuværende periode: linjens/aftalens nuværende udløb og status (den fælles regel: renewal.classify_row /
  subscriptions.period_cat -> statuses.py).
* Tidligere perioder: period_history (v1.23.0, kan kun tilføjes til – læses her, ændres aldrig). Kun Booket og Fravalgt
  tæller (som Min uge siden v1.23.0: programmet gætter ikke på, hvad der skete med en åben tidligere periode). Er den
  nuværende periode samme fornyelse (periods.same), gælder den nuværende.
* Ny dækningsslutdato vises særskilt: for en tidligere periode = linjens/aftalens nuværende udløb hos Cisco; for den
  nuværende periode = den bookede dækning fra en aktiv tilbudsbooking (#88 del 1, "Booket til … – afventer Cisco").
* En linje uden udløb i vinduet indgår ikke dér (heller ikke som "mangler booking").
* Målingerne kommer kun fra statuses.measure. "Vis fravalgte" er kun en visning og ændrer aldrig grundlaget.
Ren aflæsning: intet skrives. Ingen foreløbig næste periode (#88 del 2) og ingen beløb/bookingomsætning."""
import datetime
import sqlite3
import history

import periods
import statuses

# Overblikkets linjer, der er gyldige fornyelser i et vindue: de regler, der tæller i dag (FYRR/PYRR), de bookede/fravalgte
# PYRR-linjer, Fravalgt i Navision og linjer uden for de 12 måneder (et vindue kan ligge før eller efter). Ikke med: EA,
# opsagte (CANCELLED), Last Date of Support passeret og linjer uden slutdato – samme afgrænsning som i dag.
LINE_RULES = ('active', 'expired', 'pyrr_booked', 'pyrr_lost', 'optout', 'later', 'history')
LINE_SQL = (f"src='cisco' AND minor=0 AND category IN ('service','license') AND end_iso<>'' "
            f"AND rule IN ({','.join(repr(x) for x in LINE_RULES)})")
MAX_QUARTERS = 12
MAX_PREVIOUS = 500


def _iso(v):
    try:
        return datetime.date.fromisoformat(str(v or '').strip()[:10]).isoformat()
    except ValueError:
        return ''


def quarter_bounds(q):
    """'FY27-Q3' -> ('2027-02-01', '2027-04-30'). Ciscos regnskabsår (samme regel som Min side: Q1 = aug–okt)."""
    import home
    q = str(q or '').strip().upper()
    if not home._valid_quarter(q):
        raise ValueError('Ukendt Cisco-kvartal')
    lo, hi = home._quarter_bounds(q)
    return lo.isoformat(), hi.isoformat()


def ranges(args):
    """Vinduet fra argumenterne som sorterede, sammenlagte datointervaller [(fra, til), ...] – eller None, hvis der ikke er
    valgt et vindue. 'quarters' = ét eller flere Cisco-kvartaler ('FY27-Q2,FY27-Q3'); ellers 'efrom'/'eto' (datointerval,
    begge med). Et ugyldigt kvartal giver ValueError."""
    qs = [x for x in str(args.get('quarters', '') or '').replace(';', ',').split(',') if x.strip()]
    if qs:
        if len(qs) > MAX_QUARTERS:
            raise ValueError(f'Vælg højst {MAX_QUARTERS} kvartaler')
        rs = sorted(quarter_bounds(q) for q in qs)
    else:
        lo, hi = _iso(args.get('efrom')), _iso(args.get('eto'))
        if not lo and not hi:
            return None
        rs = [(lo or '0000-01-01', hi or '9999-12-31')]
    out = []
    for lo, hi in rs:
        if lo > hi:
            continue
        if out and lo <= (datetime.date.fromisoformat(out[-1][1]) + datetime.timedelta(days=1)).isoformat():
            out[-1] = (out[-1][0], max(out[-1][1], hi))
        else:
            out.append((lo, hi))
    return out


def quarter_options(today=None, before=4, after=4):
    """PR B (designspec #153, ejerens tillæg): kvartalerne, der kan vælges – de 4 forrige, det nuværende og de 4 næste.
    [{'key': 'FY27-Q1', 'label': 'FY27 Q1 (aug–okt)', 'current': True, 'from': ..., 'to': ...}, ...]"""
    import home
    cur = home._quarter(today or datetime.date.today())
    out = []
    for k in range(-before, after + 1):
        q = home._shift(cur, k)
        lo, hi = home._quarter_bounds(q)
        out.append({'key': q, 'label': home._quarter_label(q), 'current': k == 0, 'from': lo.isoformat(), 'to': hi.isoformat()})
    return out


def labels(rs):
    """Vinduet i klar tekst: hele Cisco-kvartaler som 'FY27 Q2 (nov–jan)', ellers 'dd-mm-åååå–dd-mm-åååå'."""
    import home
    out = []
    for lo, hi in rs or ():
        open_ended = lo == '0000-01-01' or hi == '9999-12-31'
        d, end, qs = (None, None, None) if open_ended else (datetime.date.fromisoformat(lo), datetime.date.fromisoformat(hi), [])
        while not open_ended and d <= end:
            q = home._quarter(d)
            qlo, qhi = home._quarter_bounds(q)
            if qlo != d or qhi > end:
                qs = None
                break
            qs.append(home._quarter_label(q))
            d = qhi + datetime.timedelta(days=1)
        if qs:
            out.extend(qs)
        elif open_ended:   # kun Fra eller kun Til
            out.append(' '.join(x for x in ('fra ' + _dk(lo) if lo != '0000-01-01' else '', 'til ' + _dk(hi) if hi != '9999-12-31' else '') if x))
        else:
            out.append(_dk(lo) + '–' + _dk(hi))
    return out


def inside(rs, d):
    d = str(d or '')[:10]
    return bool(d) and any(lo <= d <= hi for lo, hi in rs)


def sql(rs, col='end_iso'):
    """SQL-betingelse for vinduet (til overblikkets liste)."""
    if not rs:
        return '0', []
    return '(' + ' OR '.join(f'{col} BETWEEN ? AND ?' for _ in rs) + ')', [x for r in rs for x in r]


def _history(c, kind, rs, booked, lost, current=None):
    """Tidligere perioder i vinduet – én pr. fornyelse (periods.collapse). Hele historikken samles først (en kæde af
    datorettelser kan række ud over vinduet), og derefter afgør vinduet, om fornyelsens (rettede) dato er med."""
    seen, out = set(), []
    for h in periods.history_lines(c, kind, periods.ALL_FROM, periods.ALL_TO, booked, lost):
        k = (h['key'], h['date'])
        if k not in seen:
            seen.add(k)
            out.append(h)
    return [h for h in periods.collapse(out, current) if inside(rs, h['date'].isoformat())]


def _fmt(x):
    return dict(x, period_dk=_dk(x['period']), new_end_dk=_dk(x.get('new_end')))


def _dk(iso):
    iso = str(iso or '')[:10]
    return f'{iso[8:10]}-{iso[5:7]}-{iso[:4]}' if len(iso) == 10 else ''


def line_items(db, rs, owner_ok=None, types=None):
    """Fornyelser af service- og licenslinjer med udløb i vinduet: nuværende perioder + tidligere perioder (historik)."""
    import renewal, pmc, quote_sync, locks
    renewal.rebuild(db)
    items = []
    lo_all, hi_all = rs[0][0], rs[-1][1]
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        rows = [dict(r) for r in c.execute(
            'SELECT rid,ident,customer,gu_name,customer_id,owner,end_iso,rule,customer_status,nav,pmc_id,instance,serial,product,'
            f'description,category,value,minor,cisco_next FROM renewal_rows WHERE {LINE_SQL} AND end_iso BETWEEN ? AND ?', (lo_all, hi_all))]
        rows = [r for r in rows if inside(rs, r['end_iso']) and (owner_ok is None or owner_ok(r['owner']))
                and (not types or r['category'] in types)]
        offers, links = renewal._offers(c, [r['pmc_id'] for r in rows]), pmc.quote_links(db)
        booked_rows = [r for r in rows if (r['customer_status'] or '').strip() in statuses.BOOKED]
        cov = quote_sync.coverage_map(c, booked_rows, locks.locks_for(c, booked_rows)) if booked_rows else {}
        cur = {}
        for ident, end in c.execute("SELECT ident,end_iso FROM renewal_rows WHERE minor=0 AND src='cisco' AND COALESCE(ident,'')<>''"):
            cur.setdefault(ident, []).append(end or '')
        for r in rows:
            cat, derived, offer, _t = renewal.classify_row(r, offers, links)
            cv = cov.get(r['ident']) or {}
            items.append({'kind': 'line', 'key': r['ident'] or f"rid:{r['rid']}", 'period': r['end_iso'][:10], 'cat': cat,
                          # #204: Booket (Cisco) går forud for en I gang-status (afledt, status uændret)
                          'status': derived if derived == statuses.DERIVED_CISCO else (r['customer_status'] or '').strip() or derived,
                          'current': True, 'rid': r['rid'],
                          'new_end': cv.get('end', '') if cv.get('state') == 'pending' else '',
                          'customer': r['customer'] or '', 'owner': r['owner'] or '', 'product': r['product'] or '',
                          'instance': r['instance'] or '', 'serial': r['serial'] or '', 'category': r['category'],
                          'value': float(r['value'] or 0) if r['category'] == 'service' else 0.0})
        for h in _history(c, 'line', rs, statuses.BOOKED, statuses.LOST, cur):
            m = h['meta']
            if m.get('minor') or h['category'] not in ('service', 'license') or m.get('rule') in ('ea', 'viasub', 'cancelled', 'takeover'):
                continue   # samme afgrænsning som Min uge og overblikket
            if (owner_ok is not None and not owner_ok(h['owner'])) or (types and h['category'] not in types):
                continue
            per = h['date'].isoformat()   # samme fornyelse som linjens nuværende periode er allerede udeladt (collapse)
            newer = sorted(e for e in cur.get(h['key'], ()) if periods.is_new(per, e))
            # #257 del 2: perioden blev fornyet af Cisco til en ny instans – den nye dækning er den nye instans' slutdato
            nxi = str(m.get('renewed_to') or '').strip() if h.get('source') == 'cisco' else ''
            if nxi and not newer:
                newer = sorted(e for e in cur.get('I:' + history._norm(nxi), ()) if periods.is_new(per, e))
            items.append({'kind': 'line', 'key': h['key'], 'period': per, 'new_instance': nxi,
                          'cat': statuses.category(h['status'], statuses.is_optout(m.get('nav'))), 'status': h['status'],
                          'source': h.get('source', ''),   # #204: 'cisco' = perioden var Booket (Cisco)
                          'current': False, 'rid': None, 'new_end': newer[0] if newer else '',
                          'customer': h['customer'], 'owner': h['owner'], 'product': m.get('product', ''),
                          'instance': m.get('instance', ''), 'serial': m.get('serial', ''), 'category': h['category'],
                          'value': h['value'] if h['category'] == 'service' else 0.0})
    return _unique(items)


def sub_items(db, rs, owner_ok=None, only=None):
    """Subscriptions med fornyelse i vinduet – én pr. aftale (subscription-ID) og fornyelse. Underliggende service- og
    licenslinjer tælles ikke her (de hører til Fornyelsesoverblikket). only: serverens kundeafgrænsning (sæt af
    subscription-ID'er fra kundekartoteket, også et tomt sæt) – gælder både nuværende perioder og historikken."""
    import subscriptions
    items = []
    a = {'window': 'all', 'show_inactive': '1', 'show_declined': '1'}
    if only is not None:
        a['_subs'] = set(only)
    rows = subscriptions.search(db, a, _raw=True)
    cur = subscriptions.current_periods(db)   # alle aftalers nuværende periode – også opsagte (samme opslag som work_lines)
    for x in rows:
        if not inside(rs, x.get('renewal_iso')) or (owner_ok is not None and not owner_ok(x.get('agent'))):
            continue
        cat, reason = subscriptions.period_cat(x)
        if cat is None:
            continue   # opsagt (Cancelled) indgår aldrig i grundlaget
        items.append({'kind': 'sub', 'key': x.get('sub_id'), 'period': x['renewal_iso'], 'cat': cat,
                      'status': x.get('status') or '', 'reason': reason, 'current': True, 'new_end': '',
                      'customer': x.get('customer') or '', 'owner': x.get('agent') or '', 'product': x.get('offer') or ''})
    import home
    with sqlite3.connect(db) as c:
        hist = _history(c, 'sub', rs, {'Booket'}, {'Fravalgt'}, cur)
        mapping, _ = home._employees(c)   # samme navneopslag som aftalernes ansvarlig-kolonne
    for h in hist:
        if only is not None and h['key'] not in only:
            continue   # kundeafgrænsningen gælder også tidligere perioder
        h['owner'] = mapping.get(str(h['owner'] or '').strip().casefold(), str(h['owner'] or '').strip())
        if owner_ok is not None and not owner_ok(h['owner']):
            continue
        per = h['date'].isoformat()
        newer = sorted(e for e in cur.get(h['key'], ()) if periods.is_new(per, e))
        items.append({'kind': 'sub', 'key': h['key'], 'period': per, 'cat': {'booked': statuses.BOOKED_CAT, 'lost': statuses.DECLINED}[h['state']],
                      'status': h['status'], 'reason': '', 'current': False, 'new_end': newer[0] if newer else '',
                      'customer': h['customer'], 'owner': h['owner'], 'product': h['meta'].get('product', '')})
    return _unique(items)


def _unique(items):
    """Én post pr. (art, nøgle, periode) – den nuværende periode går forud for historikken."""
    seen, out = set(), []
    for x in sorted(items, key=lambda x: not x['current']):
        k = (x['kind'], str(x['key']), x['period'])
        if k not in seen:
            seen.add(k)
            out.append(x)
    return out


def window(db, rs, kind, owner_ok=None, show_declined=False, only=None, types=None, cats=None, keep=None):
    """Periodestatus for vinduet rs. kind: 'line' (Fornyelsesoverblik) eller 'sub' (Subscriptions).
    Returnerer målingerne (statuses.measure over HELE grundlaget – også Fravalgt) og de tidligere perioders resultater
    (skrivebeskyttet, med ny dækningsslutdato). show_declined styrer kun, om fravalgte tidligere perioder vises.
    types (PR B): kun linjer af disse typer ('service'/'license') – filterpanelets "Type"; None = alle.
    cats (review AFL-157-2): listens statusfilter/kort – kun tidligere perioder i disse kategorier vises (None = alle).
    Filteret gælder FØR visningsgrænsen MAX_PREVIOUS, og previous_total er antallet før afkortning. Målingerne følger
    aldrig cats.
    keep (#213): kun tidligere perioder, hvor keep(post) er sand, vises (listens kundeafgrænsning). Målingerne følger aldrig keep."""
    items = line_items(db, rs, owner_ok, types) if kind == 'line' else sub_items(db, rs, owner_ok, only)
    stats = statuses.measure(x['cat'] for x in items)
    want = (lambda c: True) if cats is None else (lambda c: c in cats)
    if keep is not None:
        items_shown = [x for x in items if x['current'] or keep(x)]
    else:
        items_shown = items
    prev = [x for x in items_shown if not x['current'] and want(x['cat']) and (show_declined or x['cat'] != statuses.DECLINED)]
    prev.sort(key=lambda x: (x['period'], x['customer'], str(x['key'])))
    return {'ranges': [{'from': lo, 'to': hi} for lo, hi in rs], 'stats': stats,
            'labels': labels(rs), 'previous_declined_hidden': 0 if show_declined else sum(
                1 for x in items_shown if not x['current'] and x['cat'] == statuses.DECLINED and want(x['cat'])),
            'current': sum(x['current'] for x in items), 'previous_total': len(prev),
            'previous': [_fmt(x) for x in prev[:MAX_PREVIOUS]],
            'pending_cov': sum(1 for x in items if x['current'] and x['new_end'])}
