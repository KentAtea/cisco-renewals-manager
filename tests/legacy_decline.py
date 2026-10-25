"""v1.37.0 (#74): testhjælper – skriver fravalg PRÆCIS som gem gjorde før v1.37.0 (action 'declined', status
"Kunden har fravalgt", samme værn). Bruges kun i tests til at lave "gamle" fravalg, så den bevarede tilbagerulning ved
genvalg (_still_ours) og markeringen "Fravalgt ved gem (før v1.37.0)" kan afprøves. Kun opdigtede data.

Brug: legacy_decline.apply(db, quote_id, actor) efter quote_sync.sync_saved(...)."""
import quote_sync as qs
import renewal
import statuses


def apply(db, quote_id, actor=''):
    """Returnerer antal skrevne fravalg (som 'declined_now' før v1.37.0)."""
    renewal.rebuild(db)
    c = qs._begin(db)
    ok = False
    try:
        q = qs._quote(c, quote_id)
        eff = qs._latest(c, q)
        if eff != q['id']:
            q = qs._quote(c, eff)
        others = qs._others(c, q)
        stamp, done, n = qs._now(), set(), 0
        miss = {'unmatched': [], 'ambiguous': [], 'old_period': []}
        for item in qs._lines(q):
            if not item['excluded'] or qs._is_new(item):
                continue
            m = qs._match(c, q, item, miss)
            if not m:
                continue
            r, anchor = m
            st = (r['customer_status'] or '').strip()
            other = [o for o in others.get(r['ident'], []) if qs._same_period(o.get('period'), anchor)]
            if statuses.is_optout(r['nav']) or st in statuses.BOOKED or any(not o['excluded'] for o in other) or st in statuses.DECLINED_SET:
                continue
            if not qs._can_write(c, actor):
                continue
            had = qs._had_override(c, r)
            if renewal.write_c(c, r, 'customer_status', qs.DECLINE_STATUS, stamp, done, ref=qs._ref(q), reason='Fravalgt i tilbuddet'):
                qs._record(c, q, r, qs.LEGACY_DECLINE_ACTION, st, qs.DECLINE_STATUS, had, actor)
                n += 1
        ok = True
        return n
    finally:
        qs._finish(db, c, ok)
