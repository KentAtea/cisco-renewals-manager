"""Min uge – friendly internal competition and today's joke (v1.12.0).

v1.21.2: the competition measures the renewal PIPELINE (lines by expiry date and their status), not actual
bookings by booking date. Actual bookings live in bookings.py and are not computed until verified data exists.

Everything is computed locally from the PMC data (all owners) and the status-change log in pmc_status_events.
Fair by design: rankings use percentages, only top 3 + your own position are shown, and the section can be hidden.
"""
import sqlite3, datetime, collections
import jokes
import bookings

import statuses
BOOKED = statuses.BOOKED  # v1.24.0: fælles statuskategorier

# v1.25.1 (issue #24): Dagens joke kommer fra jokes.py (lokal samling, ingen gentagelse inden for 90 dage).

# #222 del 3 (ejerens beslutning 02-11-2026): konkurrencen rangerer efter Booket % af de fornyelser, der udløber i de valgte
# kvartaler, med Fravalgt i grundlaget – samme formel som "Status i kvartalet" og #153 (statuses.measure). Grundlaget er
# deltagerens linjer (service og licenser) og aftaler (subscriptions – én pr. aftale og periode, som i Min uges kvartalstal).
# Deltageren findes på den fælles ansvarlig-identitet (canon), aldrig på et visningsnavn alene. Intet skrives ved aflæsning.
MIN_BASIS = 3


def _cat(x):
    return x.get('cat') or statuses.category(x.get('status'))


def _in_focus(bounds):
    return lambda d: bool(d) and any(a <= d <= b for a, b in bounds)


def basis(all_lines, owner, bounds):
    """Deltagerens grundlag: præcis de fornyelser, konkurrencens tal for deltageren bygger på."""
    f = _in_focus(bounds)
    return [x for x in all_lines if x['owner'] == owner and f(x['date'])]


def _row(owner, sel):
    m = statuses.measure(_cat(x) for x in sel)
    return {'owner': owner, 'booked': m['booked'], 'total': m['basis'], 'basis': m['basis'], 'declined': m['declined'], 'none': m['none'],
            'in_progress': m['in_progress'], 'missing': m['missing'], 'pct': m['booked_percent'],
            'lines': sum(x.get('kind') != 'subscription' for x in sel), 'subs': sum(x.get('kind') == 'subscription' for x in sel)}


def _canon_events(c, canon, since):
    try:
        import quote_sync
        gone = quote_sync.cancelled_booking_events(c)   # #77: annullerede bookinger tælles ikke som bookinger
        return [dict(zip(('owner', 'customer', 'old', 'new', 'expiry', 'value', 'changed'), r[1:])) | {'owner': canon(r[1]), 'cancelled': r[0] in gone}
                for r in c.execute('SELECT id,owner,customer,old_status,new_status,expiry,opportunity,changed FROM pmc_status_events WHERE changed>=?', (since,))]
    except sqlite3.OperationalError:
        return []


def _money(v):
    try:
        return float(str(v or '0').replace(',', '.'))
    except ValueError:
        return 0.0


def _date(v):
    import pmc
    iso = pmc.iso_date(v)
    try:
        return datetime.date.fromisoformat(iso) if len(iso) == 10 else None
    except ValueError:
        return None


def compute(db, me, all_lines, today, quarters, bounds, canon=lambda v: str(v or '').strip(), labels=None, source='PMC-ark',
            snapshot_lines=None):
    """quarters: Cisco quarter keys in focus (v1.21.2, e.g. ['FY27-Q2']); bounds: [(start, end)] for each.
    snapshot_lines (v1.25.0): det fulde datagrundlag, når all_lines er afgrænset efter profilens rettigheder. Teamets
    fælles øjebliksbillede skrives altid fra det fulde grundlag; streak (som bygger på øjebliksbilledet) vises da ikke."""
    if isinstance(quarters, str):  # older callers: one quarter
        quarters, bounds = [quarters], [bounds]
    in_focus = _in_focus(bounds)
    owners = sorted({x['owner'] for x in all_lines if x['owner']}, key=str.casefold)
    out = {'joke': jokes.today(), 'quarter': ' + '.join(labels or quarters), 'me': me, 'source': source}

    # 1) Top 3 – #222 del 3: Booket % efter #153 (Fravalgt tæller med i grundlaget; tidligere talt fra). Mindst 3 i grundlaget.
    board = []
    for o in owners:
        r = _row(o, basis(all_lines, o, bounds))
        if r['basis'] >= MIN_BASIS:
            board.append(r)
    board.sort(key=lambda r: (-r['pct'], -r['booked'], r['owner'].casefold()))
    for i, r in enumerate(board, 1):
        r['rank'] = i
    out['leaderboard'] = {'top': board[:3], 'me': next((r for r in board if r['owner'] == me), None), 'n': len(board), 'min_basis': MIN_BASIS,
                          'rule': 'booked_percent_153'}

    monday = today - datetime.timedelta(days=today.weekday())
    with sqlite3.connect(db) as c:
        # Daily snapshot per owner (and '' = team) – basis for streaks.
        snap = collections.defaultdict(lambda: [0, 0, 0])
        for x in (all_lines if snapshot_lines is None else snapshot_lines):
            for o in (x['owner'], ''):
                s = snap[o]
                if x['state'] == 'open' and x['date'] and x['date'] < today:
                    s[0] += 1
                s[1] += x['state'] == 'booked'
                s[2] += x['state'] == 'open'
        try:
            c.executemany('INSERT INTO home_snapshots(day,owner,overdue,booked,open) VALUES(?,?,?,?,?) ON CONFLICT(day,owner) DO UPDATE SET '
                          'overdue=excluded.overdue,booked=excluded.booked,open=excluded.open',
                          [(today.isoformat(), o, *v) for o, v in snap.items()])
            hist = c.execute('SELECT day,owner,overdue FROM home_snapshots ORDER BY day').fetchall()
        except sqlite3.OperationalError:
            hist = []
        week_events = _canon_events(c, canon, monday.isoformat())
        all_events = _canon_events(c, canon, '0000')
        try:
            qs = ','.join('?' * len(quarters))
            team_target = c.execute(f"SELECT SUM(amount) FROM home_targets WHERE owner='' AND quarter IN ({qs})", quarters).fetchone()[0]
            my_target = c.execute(f'SELECT SUM(amount) FROM home_targets WHERE owner=? AND quarter IN ({qs})', [me] + list(quarters)).fetchone()[0] if me else None
            kam_acts = c.execute("SELECT COUNT(*) FROM home_activity WHERE owner=? AND kind IN ('kam_xlsx','kam_mail')", (me,)).fetchone()[0] if me else 0
        except sqlite3.OperationalError:
            team_target, my_target, kam_acts = None, None, 0

    # 3) Streak – consecutive ISO weeks (up to this week) where the last snapshot had 0 overdue.
    weekly = collections.defaultdict(dict)
    for day, o, overdue in hist:
        d = datetime.date.fromisoformat(day)
        weekly[canon(o) if o else ''][tuple(d.isocalendar()[:2])] = overdue

    def streak(o):
        w = weekly.get(o, {})
        n, d = 0, today
        while True:
            k = tuple(d.isocalendar()[:2])
            if k not in w or w[k] != 0:
                return n
            n += 1
            d -= datetime.timedelta(days=7)
    streaks = sorted(({'owner': o, 'weeks': streak(o)} for o in owners), key=lambda r: -r['weeks'])
    out['streak'] = {'me': streak(me) if me else streak(''), 'best': streaks[0] if streaks and streaks[0]['weeks'] else None,
                     'team': streak('')}
    if snapshot_lines is not None:   # streak bygger på det fulde grundlag (inkl. subscriptions) – vises ikke for en afgrænset profil
        out['streak'] = {'me': 0, 'best': None, 'team': 0, 'hidden': True}

    # 2) Oprydningspokalen – blank status -> a real status this week.
    cleaned = collections.Counter(e['owner'] for e in week_events if not (e['old'] or '').strip() and (e['new'] or '').strip() and e['owner'])
    top = cleaned.most_common()
    out['cleanup'] = {'top': [{'owner': o, 'n': n} for o, n in top[:3]], 'me': cleaned.get(me, 0) if me else sum(cleaned.values()),
                      'rank': next((i for i, (o, _) in enumerate(top, 1) if o == me), None)}

    # 6) Ugens highlights – from bookings this week.
    def booked_ev(e):
        return e['new'] in BOOKED and e['old'] not in BOOKED and not e.get('cancelled')
    wb = [e for e in week_events if booked_ev(e)]
    biggest = max(wb, key=lambda e: _money(e['value']), default=None)
    rescues = [e for e in wb if (d := _date(e['expiry'])) and d < datetime.date.fromisoformat(e['changed'][:10])]
    most = collections.Counter(e['owner'] for e in wb if e['owner']).most_common(1)
    out['highlights'] = {
        'bookings': len(wb),
        'biggest': {'owner': biggest['owner'], 'customer': biggest['customer'], 'value': round(_money(biggest['value']))} if biggest and _money(biggest['value']) > 0 else None,
        'rescue': {'owner': rescues[0]['owner'], 'customer': rescues[0]['customer'], 'n': len(rescues)} if rescues else None,
        'most': {'owner': most[0][0], 'n': most[0][1]} if most else None}

    # 5) Teamtermometer – booked value of renewals expiring this quarter vs the team target.
    q_lines = [x for x in all_lines if in_focus(x['date'])]
    tb = sum(x['value'] for x in q_lines if x['state'] == 'booked')
    open_l = [x for x in q_lines if x['state'] == 'open']
    out['team'] = {'target': team_target, 'booked_value': round(tb), 'pct': round(100 * tb / team_target, 1) if team_target else None,
                   'booked': sum(x['state'] == 'booked' for x in q_lines), 'lines': sum(x['state'] != 'lost' for x in q_lines),
                   # v1.21.2: "Mangler at booke" i de valgte kvartaler (Helles fokus); licenser tælles som antal
                   'missing_lines': len(open_l), 'missing_value': round(sum(x['value'] for x in open_l)),
                   'missing_lic': sum(x.get('kind') == 'license' for x in open_l),
                   'missing_sub': sum(x.get('kind') == 'subscription' for x in open_l),
                   # #222 del 3: teamets linjer og aftaler efter #153 (Fravalgt i grundlaget) – vises i stedet for beløb
                   'measure': statuses.measure(_cat(x) for x in q_lines)}

    # v1.21.2: konkurrencen ovenfor er en FORNYELSESPIPELINE (udløbsdato + status). Faktiske bookinger (bookingdato
    # og -beløb) holdes adskilt og vises først, når der findes et verificeret datagrundlag – se bookings.py.
    out['basis'] = 'pipeline'
    out['bookings'] = bookings.summary(db, bounds, me)

    # 4) Badges (personal).
    mine = [x for x in all_lines if x['owner'] == me] if me else []
    my_ev = [e for e in all_events if e['owner'] == me] if me else []
    early = sum(1 for e in my_ev if booked_ev(e) and (d := _date(e['expiry'])) and (d - datetime.date.fromisoformat(e['changed'][:10])).days >= 60)
    rescued = sum(1 for e in my_ev if booked_ev(e) and (d := _date(e['expiry'])) and d < datetime.date.fromisoformat(e['changed'][:10]))
    booked_now = sum(x['state'] == 'booked' for x in mine)
    overdue_now = sum(1 for x in mine if x['state'] == 'open' and x['date'] and x['date'] < today)
    my_q_booked = sum(x['value'] for x in mine if in_focus(x['date']) and x['state'] == 'booked')
    badges = [
        ('✅', 'Rent bord', 'Ingen udløbne linjer uden status Booket lige nu', bool(mine) and overdue_now == 0),
        ('🔥', 'I flammer', '4 uger i træk uden udløbne linjer', out['streak']['me'] >= 4 if me else False),
        ('🧹', 'Oprydder', 'Sat status på 10 linjer i denne uge', cleaned.get(me, 0) >= 10 if me else False),
        ('🎯', '25 booket', '25 linjer med status Booket', booked_now >= 25),
        ('💯', '100 booket', '100 linjer med status Booket', booked_now >= 100),
        ('🐦', 'Tidlig fugl', '5 linjer sat til Booket mindst 60 dage før udløb', early >= 5),
        ('🦸', 'Redningsmand', 'Sat Booket på en linje, der allerede var udløbet', rescued >= 1),
        ('🏁', 'Mål nået', 'Personligt pipelinemål for de valgte kvartaler nået (booket af det, der udløber)', bool(my_target) and my_q_booked >= (my_target or 0)),
        ('🕵️', 'EA-jæger', 'Lavet en KAM-pakke eller mail i EA Finder', kam_acts >= 1),
    ]
    out['badges'] = [{'icon': i, 'name': n, 'desc': d, 'earned': bool(e)} for i, n, d, e in badges] if me else []
    return out


def log_activity(db, owner, kind, ref=''):
    owner = str(owner or '').strip()[:120]
    if not owner:
        return
    try:
        with sqlite3.connect(db) as c:
            c.execute('INSERT INTO home_activity(owner,kind,ref,ts) VALUES(?,?,?,?)', (owner, kind, str(ref)[:200], datetime.datetime.now().isoformat(timespec='seconds')))
    except sqlite3.OperationalError:
        pass
