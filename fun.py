"""Min uge – friendly internal competition and today's joke (v1.12.0).

v1.21.2: the competition measures the renewal PIPELINE (lines by expiry date and their status), not actual
bookings by booking date. Actual bookings live in bookings.py and are not computed until verified data exists.

Everything is computed locally from the PMC data (all owners) and the status-change log in pmc_status_events.
Fair by design: rankings use percentages, only top 3 + your own position are shown, and the section can be hidden.
"""
import sqlite3, datetime, collections
import bookings

import statuses
BOOKED = statuses.BOOKED  # v1.24.0: fælles statuskategorier

JOKES = [
    'Hvorfor tog switchen altid den første plads i køen? Den var født til at forwarde.',
    'Min kunde spurgte, om fornyelsen kunne vente til næste år. Jeg sagde ja – den hedder bare "udløbet" i mellemtiden.',
    'Hvad siger en router, når den er træt? "Jeg tager lige en hop mere og så går jeg i seng."',
    'Renewal-reglen nr. 1: Hvis det står i PMC, er det sandt. Indtil næste import.',
    'Hvorfor er Excel så god til konkurrencer? Den sorterer altid de bedste øverst.',
    'Jeg prøvede at fortælle en UDP-joke, men jeg er ikke sikker på, at du fik den.',
    'Hvad kalder man en kunde, der booker 90 dage før udløb? En myte. Men vi tror på den.',
    'Min kaffe og mine fornyelser har én ting til fælles: De skal begge bookes i god tid, ellers bliver de kolde.',
    'Hvorfor skilte firewallen sig fra routeren? Der var for mange regler i forholdet.',
    'Instansnummeret skiftede igen. Det må være i et vidneudskydelsesprogram.',
    'Hvad er en EA-specialists yndlingsmusik? Alt, der har et godt "True Forward"-beat.',
    'Status på kunden: "Afventer kunden". Status på mig: "Afventer kaffe".',
    'Hvorfor gik serienummeret til terapeut? Det følte, at ingen kunne finde det i Navision.',
    'Jeg har en TCP-joke. Jeg bliver ved med at fortælle den, indtil du siger, at du har fået den.',
    'Hvad sagde Wi-Fi-accesspointet til gæsten? "Du er velkommen – bare ikke 2,4 GHz."',
    'Booket til EOS er ligesom at aflevere opgaven klokken 23:59. Det tæller stadig!',
    'Hvorfor er renewal-folk gode til at danse? De har styr på alle datoer og trin.',
    'Et tilbud uden kundesvar i 14 dage er ikke glemt. Det modner bare, som en god ost.',
    'Hvad er forskellen på en LDoS-dato og min nytårsforsæt? LDoS-datoen bliver faktisk overholdt.',
    'Hvorfor tog kabelbakken fri? Den havde for meget at bære på.',
    'Ugens motivation: Hver booking er et lille "pling" i universet.',
    'Hvad siger man til en Cisco-switch på fødselsdagen? Tillykke med din uptime!',
    'Hvorfor elsker vi drag-and-drop? Fordi "drag-and-panik" lød mindre professionelt.',
    'Hvad kalder man en linje uden status? En åben invitation til oprydningspokalen.',
    'Min PC sagde "Opdatering klar". Jeg sagde: "Det samme, når jeg har fået kaffe."',
    'Hvorfor kom VLAN 10 altid for sent? Det var tagget i et andet møde.',
    'Den bedste co-term er den, kunden tror var deres egen idé.',
    'Hvad gør en netværkstekniker til Halloween? Klæder sig ud som en ubesvaret ping.',
    'Hvorfor er kvartalets sidste uge så hurtig? Den kører på 10 Gbit.',
    'Hvis en fornyelse udløber i skoven, og ingen ser det i PMC – er den så udløbet? Ja. Det er den.',
    'Hvad er en renewal-managers superkraft? At kunne læse Excel-datoer som 46200 uden at blinke.',
    'Hvorfor fik DHCP-serveren aldrig venner? Den gav bare alle en adresse og gik videre.',
    'En god fredag: alle tilbud sendt, alle statusser sat, og kagen er ikke spist endnu.',
    'Hvad sagde den udløbne licens til den nye? "Nyd det, mens det varer – vi ses om tre år."',
    'Hvorfor ringer kunden altid fredag kl. 15:55? For at se, om vi stadig er vågne. Det er vi!',
    'Hvad har en god KAM og en god router til fælles? De finder altid den bedste vej frem.',
    'Hvorfor er Smart Accounts så kloge? De har styr på hver eneste licens – i modsætning til kunden.',
    'Det er ikke en deadline. Det er en "Renewal Date" med selvtillid.',
    'Hvad er en "true forward"? Når man faktisk følger op på det, man lovede i sidste uge.',
    'Ugens visdom: Den hurtigste vej til booking går gennem en venlig opfølgningsmail.',
]


def _canon_events(c, canon, since):
    try:
        return [dict(zip(('owner', 'customer', 'old', 'new', 'expiry', 'value', 'changed'), r)) | {'owner': canon(r[0])}
                for r in c.execute('SELECT owner,customer,old_status,new_status,expiry,opportunity,changed FROM pmc_status_events WHERE changed>=?', (since,))]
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
    in_focus = lambda d: bool(d) and any(a <= d <= b for a, b in bounds)
    owners = sorted({x['owner'] for x in all_lines if x['owner']}, key=str.casefold)
    out = {'joke': JOKES[today.toordinal() % len(JOKES)], 'quarter': ' + '.join(labels or quarters), 'me': me, 'source': source}

    # 1) Top 3 – booked % of own lines expiring in the current quarter (lost/declined lines do not count).
    board = []
    for o in owners:
        sel = [x for x in all_lines if x['owner'] == o and in_focus(x['date']) and x['state'] != 'lost']
        if len(sel) >= 3:
            b = sum(x['state'] == 'booked' for x in sel)
            board.append({'owner': o, 'booked': b, 'total': len(sel), 'pct': round(100 * b / len(sel), 1)})
    board.sort(key=lambda r: (-r['pct'], -r['booked'], r['owner'].casefold()))
    for i, r in enumerate(board, 1):
        r['rank'] = i
    out['leaderboard'] = {'top': board[:3], 'me': next((r for r in board if r['owner'] == me), None), 'n': len(board)}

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
        return e['new'] in BOOKED and e['old'] not in BOOKED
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
                   'missing_sub': sum(x.get('kind') == 'subscription' for x in open_l)}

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
