"""'Min uge' – personal start page for a renewal manager. Local data only.

v1.21.0: from the switch date (Indstillinger, default today) the renewal lines come from the new Fornyelsesoverblik
(Cisco Service + Licenser, FYRR/PYRR, ansvarlig også for linjer der ikke er i PMC) instead of the PMC sheet.
Licences have no amount: they are counted as lines, service lines carry the list price (beslutning 4)."""
import jokes
import sqlite3, json, datetime, collections
import pmc, subscriptions, ccwr_lines, navstate, eastate, fun, statuses
import blanks   # #252

# v1.24.0: fælles statuskategorier (statuses.py). LOST = kategorien Fravalgt (ikke tabt omsætning).
BOOKED, LOST = statuses.BOOKED, statuses.LOST


def _cat(x):
    """v1.24.0: linjens statuskategori (none / in_progress / booked / declined)."""
    return x.get('cat') or statuses.category(x.get('status'))
OPEN_QUOTE_STATES = ('Sendt til kunden', 'Afventer svar')

# #178: "Kunder at tage fat i" – statusvalg Ikke behandlet / I gang (fælles beregnede kategorier, statuses.classify /
# subscriptions.period_cat). Tallene beregnes for hvert muligt valg, FØR kunderne grupperes og listen skæres til 12, og sendes
# alle med i samme svar – så et skift af statusvalg på siden ikke kræver et nyt datakald.
ACT_DAYS = 90
ACT_LIMIT = 12
ACT_PICKS = {'none': ('none',), 'in_progress': ('in_progress',), 'both': ('none', 'in_progress')}


def _act(items, today, unit, grouped=None):
    """{valg: {'customers': højst 12 kunder, 'total': antal kunder[, 'rest': de øvrige kunder]}} for åbne fornyelser (Ikke behandlet / I gang), der er
    udløbet eller udløber inden 90 dage. unit='lines' (Fornyelsesoverblikket: linjer og værdi) eller 'subs' (Subscriptions:
    aftaler pr. subscription-ID – samme aftale tælles kun én gang, intet beløb). Sortering som før: udløbne først, så
    tidligste dato, så højeste værdi.
    #222 del A: for Fornyelser (unit='lines') sendes også alle kunder én gang i kompakt form ('all', se _act_all), så "Vis alle
    kunder" kan folde kassen ud uden et nyt datakald. Subscriptions-kassen er uændret (ikke besluttet).
    Review AFL-223-2 (P2): før stod alle kunder tre gange (ét fuldt udsnit pr. statusvalg) – nu én række pr. kunde."""
    limit = today + datetime.timedelta(days=ACT_DAYS)
    base = sorted((x for x in items if x['state'] == 'open' and _cat(x) in ('none', 'in_progress') and x['date'] and x['date'] <= limit),
                  key=lambda x: x['date'])
    if unit == 'lines' and (_grouped(items) if grouped is None else grouped):
        return _act_grouped(base, today)
    out = {}
    for pick, cats in ACT_PICKS.items():
        groups, seen = collections.OrderedDict(), set()
        for x in base:
            cat = _cat(x)
            if cat not in cats:
                continue
            if unit == 'subs':
                key = str(x.get('sub_id') or '').strip().upper()
                if key and key in seen:
                    continue
                seen.add(key)
            g = groups.setdefault(x['customer'], {'customer': x['customer'], 'n': 0, 'none': 0, 'in_progress': 0, 'overdue': 0,
                                                  'value': 0.0, 'first': x['date'].isoformat()})
            g['n'] += 1
            g[cat] += 1
            g['overdue'] += x['date'] < today
            g['value'] += x.get('value') or 0.0
        rows = sorted(groups.values(), key=lambda g: (-(g['overdue'] > 0), g['first'], -g['value']))
        for g in rows:
            g['value'] = round(g['value'])
            if unit == 'subs':
                del g['value']
        out[pick] = {'customers': rows[:ACT_LIMIT], 'total': len(rows)}
    if unit == 'lines':
        out['all'] = _act_all(base, today)
    return out


# #222 del A (review AFL-223-2): én kompakt række pr. kunde i "Kunder at tage fat i · Fornyelser". Ud fra den regner siden selv
# hvert statusvalgs fulde liste med præcis samme tal og rækkefølge som _act (udløbne først, tidligste dato, højeste værdi; lige
# kunder i den rækkefølge, deres første linje i valget står i grundlaget = 'pos'). Testen i tests/home_222_del1_test.py
# sammenligner med _act's egne lister.
ACT_ALL_FIELDS = ('customer', 'none', 'in_progress', 'first_none', 'first_in_progress', 'overdue_none', 'overdue_in_progress',
                  'value_none', 'value_in_progress', 'pos_none', 'pos_in_progress', 'value_both')
# Review AFL-223-5 (P2): 'value_both' er kundens værdi for "begge valgt" lagt sammen linje for linje i grundlagets datoorden –
# præcis som _act gør. Siden må aldrig lægge de to delsummer sammen (flydende afrunding kan give en anden sum og dermed en
# anden rækkefølge, når værdierne ligger meget tæt).


def _grouped(items):
    """#295 A3: linjerne kommer fra Fornyelsesoverblikket og kender deres koncern (card_key) – så samles kunderne pr. koncern.
    Den gamle PMC-tilstand (ingen card_key) og et overblik helt uden debitorer (ingen QS-fil og ingen placerede Cisco-konti –
    så findes der ingen kundekort) grupperes som før pr. kundenavn."""
    return any(x.get('card_key') for x in items)


def _sort_key(g):
    return (-(g['overdue'] > 0), g['first'], -g['value'])


def _overview_has_koncern(db):
    """#295 A3 (review AFL-303-4): har mindst én linje i det byggede Fornyelsesoverblik en koncern (card_key)? Hele tabellen
    renewal_rows – alle regler og datoer – uafhængigt af arbejdslisten og af, hvem der er ansvarlig. Kun læsning."""
    try:
        with sqlite3.connect(db) as c:
            return c.execute("SELECT 1 FROM renewal_rows WHERE COALESCE(card_key,'')<>'' LIMIT 1").fetchone() is not None
    except sqlite3.OperationalError:
        return False


def _act_grouped(base, today):
    """#295 A3 (krav 28–30, spec afsnit 11): "Kunder at tage fat i · Fornyelser" pr. koncern (den øverste debitor). Samme grundlag,
    statusvalg og sortering som før (_act); koncernens tal = summen af dens debitorer (en linje har netop én debitor – ingen
    dobbelttælling). Top-12 og "Vis alle" regnes pr. koncern. Linjer uden debitor står i 'uden' (pr. Cisco-konto) – aldrig i
    top-12. 'all' er én kompakt række pr. koncern (som #222 del A) med debitorerne i 'debs', så siden kan folde ud uden nyt kald."""
    out = {'grouped': True}
    for pick, cats in ACT_PICKS.items():
        groups, uden = collections.OrderedDict(), {'n': 0, 'none': 0, 'in_progress': 0, 'overdue': 0, 'value': 0.0, 'first': '', 'accounts': collections.OrderedDict()}
        for x in base:
            cat = _cat(x)
            if cat not in cats:
                continue
            key = x.get('card_key') or ''
            if not key:
                g = uden
                a = g['accounts'].setdefault(x.get('customer_id') or x['customer'], {'customer_id': x.get('customer_id') or '', 'name': x['customer'], 'n': 0,
                                                                                       'none': 0, 'in_progress': 0, 'overdue': 0})
                a['n'] += 1
                a[cat] += 1
                a['overdue'] += x['date'] < today
            else:
                g = groups.setdefault(key, {'key': key, 'customer': x.get('kon_label') or key, 'kind': 'koncern', 'n': 0, 'none': 0, 'in_progress': 0,
                                            'overdue': 0, 'value': 0.0, 'first': x['date'].isoformat(), 'debs': set()})
                g['debs'].add(x.get('deb_no') or '')
            g['first'] = g['first'] or x['date'].isoformat()
            g['n'] += 1
            g[cat] += 1
            g['overdue'] += x['date'] < today
            g['value'] += x.get('value') or 0.0
        rows = sorted(groups.values(), key=_sort_key)
        for g in rows:
            g['value'] = round(g['value'])
            g['n_debs'] = len(g.pop('debs'))
        uden['value'] = round(uden['value'])
        uden['accounts'] = sorted(uden['accounts'].values(), key=lambda a: (-a['n'], a['name'].casefold()))
        out[pick] = {'customers': rows[:ACT_LIMIT], 'total': len(rows), 'uden': uden}
    out['all'] = _act_all_grouped(base, today)
    return out


ACT_DEB_FIELDS = ('no', 'name', 'none', 'in_progress', 'first_none', 'first_in_progress', 'overdue_none', 'overdue_in_progress',
                  'value_none', 'value_in_progress', 'value_both')


def _act_all_grouped(base, today):
    groups, debs = collections.OrderedDict(), {}
    for i, x in enumerate(base):
        key = x.get('card_key') or ''
        if not key:
            continue
        cat = _cat(x)
        k = 0 if cat == 'none' else 1
        g = groups.setdefault(key, [x.get('kon_label') or key, 0, 0, '', '', 0, 0, 0.0, 0.0, -1, -1, 0.0, key, []])
        if not g[1 + k]:
            g[3 + k], g[9 + k] = x['date'].isoformat(), i
        g[1 + k] += 1
        g[5 + k] += x['date'] < today
        g[7 + k] += x.get('value') or 0.0
        g[11] += x.get('value') or 0.0
        dn = x.get('deb_no') or ''
        d = debs.get((key, dn))
        if d is None:
            d = debs[(key, dn)] = [dn, x.get('deb_label') or dn, 0, 0, '', '', 0, 0, 0.0, 0.0, 0.0]
            g[13].append(d)
        if not d[2 + k]:
            d[4 + k] = x['date'].isoformat()
        d[2 + k] += 1
        d[6 + k] += x['date'] < today
        d[8 + k] += x.get('value') or 0.0
        d[10] += x.get('value') or 0.0
    return {'fields': ACT_ALL_FIELDS + ('key', 'debs'), 'deb_fields': ACT_DEB_FIELDS, 'rows': list(groups.values())}


def _act_all(base, today):
    groups = collections.OrderedDict()
    for i, x in enumerate(base):
        cat = _cat(x)
        g = groups.setdefault(x['customer'], [x['customer'], 0, 0, '', '', 0, 0, 0.0, 0.0, -1, -1, 0.0])
        k = 0 if cat == 'none' else 1
        if not g[1 + k]:
            g[3 + k], g[9 + k] = x['date'].isoformat(), i
        g[1 + k] += 1
        g[5 + k] += x['date'] < today
        g[7 + k] += x.get('value') or 0.0
        g[11] += x.get('value') or 0.0
    return {'fields': ACT_ALL_FIELDS, 'rows': list(groups.values())}


# #222 del 4 (designspec AFL-I222-2 afsnit 4–5): "Hvad mangler jeg?" og "Mine største åbne kunder" bygger på præcis samme
# grundlag som "Kunder at tage fat i" (_act: åbne fornyelser – Ikke behandlet / I gang – udløbet eller ≤ 90 dage; aftaler én gang).
# Intervaller uden overlap, i dag = dag 0: udløbet (før i dag) · næste 30 dage (dag 0–30) · 31–90 dage (dag 31–90).
TOP_N = 5


def _open_cards(items, today, unit, grouped=None):
    limit = today + datetime.timedelta(days=ACT_DAYS)
    base = sorted((x for x in items if x['state'] == 'open' and _cat(x) in ('none', 'in_progress') and x['date'] and x['date'] <= limit),
                  key=lambda x: x['date'])
    buckets = {k: {'none': 0, 'in_progress': 0} for k in ('overdue', 'd30', 'd90')}
    groups, seen = collections.OrderedDict(), set()
    grouped = unit == 'lines' and (_grouped(items) if grouped is None else grouped)
    for x in base:
        if unit == 'subs':
            key = str(x.get('sub_id') or '').strip().upper()
            if key and key in seen:
                continue
            seen.add(key)
        cat, days = _cat(x), (x['date'] - today).days
        buckets['overdue' if days < 0 else 'd30' if days <= 30 else 'd90'][cat] += 1
        if grouped:   # #295 A3 (krav 30): pr. koncern med debitorerne under; linjer uden debitor er ikke én kunde og er ikke med i top 5
            key = x.get('card_key') or ''
            if not key:
                continue
            g = groups.setdefault(key, {'key': key, 'customer': x.get('kon_label') or key, 'kind': 'koncern', 'n': 0, 'none': 0, 'in_progress': 0,
                                        'overdue': 0, 'first': x['date'].isoformat(), 'debs': collections.OrderedDict()})
            d = g['debs'].setdefault(x.get('deb_no') or '', {'no': x.get('deb_no') or '', 'name': x.get('deb_label') or '', 'n': 0, 'none': 0,
                                                             'in_progress': 0, 'overdue': 0})
            d['n'] += 1
            d[cat] += 1
            d['overdue'] += x['date'] < today
        else:
            g = groups.setdefault(x['customer'], {'customer': x['customer'], 'n': 0, 'none': 0, 'in_progress': 0, 'overdue': 0, 'first': x['date'].isoformat()})
        g['n'] += 1
        g[cat] += 1
        g['overdue'] += x['date'] < today
    # Rangering efter antal åbne (ingen beløb); lige mange: tidligste udløb, derefter navn
    top = sorted(groups.values(), key=lambda g: (-g['n'], g['first'], g['customer'].casefold()))[:TOP_N]
    for g in top:
        if grouped:
            g['debs'] = sorted(g['debs'].values(), key=lambda d: (-d['n'], d['name'].casefold()))
    total = sum(sum(b.values()) for b in buckets.values())
    return {'buckets': buckets, 'total': total, 'top': top, 'top_n': sum(g['n'] for g in top), 'customers': len(groups), 'grouped': grouped}


def setup(db):
    with sqlite3.connect(db) as c:
        c.execute('CREATE TABLE IF NOT EXISTS home_targets (owner TEXT NOT NULL, quarter TEXT NOT NULL, amount REAL NOT NULL, changed TEXT, PRIMARY KEY(owner, quarter))')
        c.execute('CREATE TABLE IF NOT EXISTS home_snapshots (day TEXT NOT NULL, owner TEXT NOT NULL, overdue INTEGER, booked INTEGER, open INTEGER, PRIMARY KEY(day, owner))')
        c.execute('CREATE TABLE IF NOT EXISTS home_activity (id INTEGER PRIMARY KEY, owner TEXT, kind TEXT, ref TEXT, ts TEXT)')


def _money(v):
    try:
        return float(str(v or '0').replace(',', '.'))
    except ValueError:
        return 0.0


# v1.21.2: Ciscos regnskabsår – Q1 = aug–okt, Q2 = nov–jan, Q3 = feb–apr, Q4 = maj–jul. Året opkaldes efter det år,
# det slutter i (aug 2026–jul 2027 = FY27). Nøgle: 'FY27-Q2'. Gamle kalenderkvartal-mål ('2026-Q4') bliver liggende.
MONTHS_DK = ['jan', 'feb', 'mar', 'apr', 'maj', 'jun', 'jul', 'aug', 'sep', 'okt', 'nov', 'dec']


def _quarter(d):
    fy = d.year + 1 if d.month >= 8 else d.year
    return f'FY{fy % 100:02d}-Q{(d.month - 8) % 12 // 3 + 1}'


def _quarter_bounds(q):
    fy, n = 2000 + int(q[2:4]), int(q[-1])
    m = 8 + 3 * (n - 1)  # 8, 11, 14, 17
    start = datetime.date(fy - 1 + (m - 1) // 12, (m - 1) % 12 + 1, 1)
    m2 = m + 3
    end = datetime.date(fy - 1 + (m2 - 1) // 12, (m2 - 1) % 12 + 1, 1) - datetime.timedelta(days=1)
    return start, end


def _quarter_label(q):
    start, end = _quarter_bounds(q)
    return f'FY{q[2:4]} Q{q[-1]} ({MONTHS_DK[start.month - 1]}–{MONTHS_DK[end.month - 1]})'


def _shift(q, n):
    start, _ = _quarter_bounds(q)
    m = start.month - 1 + 3 * n
    return _quarter(datetime.date(start.year + m // 12, m % 12 + 1, 1))


def _valid_quarter(q):
    return len(q) == 7 and q[:2] == 'FY' and q[2:4].isdigit() and q[4:6] == '-Q' and q[-1] in '1234'


def _employees(c):
    mapping, names = {}, []
    try:
        for name, initials, aliases in c.execute('SELECT display_name,initials,aliases FROM employees WHERE active=1 ORDER BY display_name COLLATE NOCASE'):
            names.append(name)
            try:
                extra = json.loads(aliases or '[]')
            except ValueError:
                extra = []
            for token in [name, initials, *extra]:
                if token and str(token).strip():
                    mapping[str(token).strip().casefold()] = name
    except sqlite3.OperationalError:
        pass
    return mapping, names


def overview(db, args, allow=None, _basis=None):
    """allow (v1.25.0): None = ingen rettigheder slået til (alt vises); ellers de funktioner, profilen må se. Kort uden
    adgang sendes tomme, og tilbud medtages kun for de tilbudstyper, profilen må se."""
    me = str(args.get('me', '')).strip()[:120]
    today = datetime.date.today()
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        mapping, names = _employees(c)
        canon = lambda v: mapping.get(str(v or '').strip().casefold(), str(v or '').strip())
        imp = c.execute('SELECT id,filename,imported FROM pmc_imports ORDER BY id DESC LIMIT 1').fetchone()
        import renewal
        renewal.setup(db)
        use_new = renewal.active(c)
        pmc_currency = renewal.currency(c)   # #256 (beslutning 7): beløbene vises med valutaen fra "Valuta for PMC-priser"
        # #84 (v1.35.3): med Fornyelsesoverblikket (use_new) erstattes PMC-grundlaget længere nede af renewal.work_lines().
        # PMC-rækkerne og EA-opslaget over alle Cisco-linjer bruges da ikke og hentes ikke – resultatet er det samme.
        rows = [blanks.clean_dict(dict(r)) for r in c.execute('SELECT customer,product,expiry,owner,customer_status,opportunity,selection,instance,serial,service,offer FROM pmc_rows WHERE import_id=?', (imp['id'],))] if imp and not use_new else []   # #252
        owners = sorted({canon(r['owner']) for r in rows if str(r['owner'] or '').strip()} | set(names), key=str.casefold)
        try:
            quotes = [dict(r) for r in c.execute("SELECT id,name,draft,version,owner,status,created,archived,deleted,COALESCE(kind,'renewal') AS kind FROM quotes ORDER BY id DESC LIMIT 3000")]
        except sqlite3.OperationalError:
            quotes = []
        targets = {r['quarter']: r['amount'] for r in c.execute('SELECT quarter,amount FROM home_targets WHERE owner=?', (me,))}
        ea_inst, ea_ser = eastate.load(c) if rows else ({}, {})

    _lc = {}
    def _links():   # gemte tilbud -> tilbudsbehandling (hentes én gang)
        if 'l' not in _lc:
            _lc['l'] = pmc.quote_links(db)
        return _lc['l']
    # ---- PMC lines (all owners – the competition needs everybody; the page itself shows me / team) ----
    all_lines = []
    ea_hidden = 0
    for r in rows:
        owner = canon(r['owner'])
        # v1.11.11: lines covered by an EA are renewed through the EA, not as ordinary renewals.
        if eastate.lookup(ea_inst, ea_ser, r['instance'], r['serial'], r['service']):
            if not me or owner == me:
                ea_hidden += 1
            continue
        iso = pmc.iso_date(r['expiry'])
        try:
            d = datetime.date.fromisoformat(iso) if len(iso) == 10 else None
        except ValueError:
            d = None
        st = (r['customer_status'] or '').strip()
        # v1.11.9: deselected in Navision (Servicetilstand = Fravalgt) counts as declined, never as outstanding.
        cat, derived = statuses.classify(st, statuses.is_optout(r['selection']), r.get('offer'), pmc.link_for_row(r, _links())['treatment'])   # v1.27.0 (#42)
        state = 'booked' if cat == statuses.BOOKED_CAT else 'lost' if cat == statuses.DECLINED else 'open'
        all_lines.append({'customer': r['customer'] or '(ukendt kunde)', 'owner': owner, 'date': d, 'state': state, 'status': st, 'cat': cat, 'value': _money(r['opportunity'])})
    source = 'PMC-ark'
    if use_new:
        source = 'Fornyelsesoverblik'
        all_lines = [dict(x, owner=canon(x['owner'])) for x in renewal.work_lines(db)]
        ea_hidden = renewal.ea_hidden(db, me)
        owners = sorted({x['owner'] for x in all_lines if x['owner']} | set(names), key=str.casefold)
    for x in all_lines:
        x.setdefault('kind', 'service')
    lines = [x for x in all_lines if not me or x['owner'] == me]
    # #295 A3 (review AFL-303-2 fund 3 og AFL-303-4): om Min uge samles pr. koncern, afgøres af HELE det aktuelle overblik – før
    # arbejdslistens regel-/datoafgrænsning (fx linjer langt ude eller under EA) og før medarbejderfilteret – ikke af det udsnit, der
    # tælles. Har blot én linje en koncern, står linjer uden debitor under "Uden debitor" (aldrig som Cisco-kunder i top-5) for både
    # Mine tal og Teamets tal. Kun et overblik helt uden debitorer vises pr. kunde som før (ejerens beslutning 11-11-2026). Den gamle
    # PMC-tilstand grupperes aldrig. Tallene ændres ikke.
    kk_grouped = bool(use_new) and _overview_has_koncern(db)
    # v1.22.0: subscriptions i tidsvinduet tæller med i prognose, kvartaler og konkurrence (som antal – intet beløb).
    # Kortene øverst og "Kunder at tage fat i" åbner Fornyelsesoverblikket og bygger derfor kun på service og licenser.
    sub_all = []
    # #178: kassen "Kunder at tage fat i · Subscriptions" bygger på Subscriptions-overblikkets aftaler (begge kilder samlet i
    # sub_rows) uden fradraget herunder – kassen åbner Subscriptions-overblikket, så tallene skal svare til dets liste.
    try:
        sub_work = [dict(x, owner=canon(x['owner'])) for x in subscriptions.work_lines(db, today)]
    except Exception:
        sub_work = []
    sub_box = [x for x in sub_work if x.get('period') != 'tidligere']   # kun nuværende perioder (tidligere er booket/fravalgt)
    if use_new:
        try:
            # Ingen dobbelttælling: en subscription med indbygget support, der allerede tæller som linje i
            # Fornyelsesoverblikket (samme kontrakt-/Subscription ID), tælles ikke igen som subscription.
            counted = {str(x.get('contract') or '').strip().upper() for x in all_lines if x.get('contract')}
            sub_all = [x for x in sub_work if str(x.get('sub_id') or '').strip().upper() not in counted]
        except Exception:
            sub_all = []
        owners = sorted(set(owners) | {x['owner'] for x in sub_all if x['owner']}, key=str.casefold)
    # v1.25.0 (gennemgang af PR #25): uden adgang til Subscription indgår subscriptions – også tidligere perioder – ikke i
    # nogen af Min sides fælles beregninger (prognose, kvartalskort og konkurrence). Teamets fælles øjebliksbillede
    # (home_snapshots, grundlag for streak) skrives fortsat kun ud fra det fulde datagrundlag.
    sub_full = sub_all
    subs_hidden = allow is not None and 'subs' not in allow
    if subs_hidden:
        sub_all = []
        sub_box = []
    plines = lines + [x for x in sub_all if not me or x['owner'] == me]

    def bucket(lo, hi):
        sel = [x for x in lines if x['state'] == 'open' and x['date'] and lo <= (x['date'] - today).days <= hi]
        return {'count': len(sel), 'value': round(sum(x['value'] for x in sel))}
    overdue = [x for x in lines if x['state'] == 'open' and x['date'] and x['date'] < today]
    no_status = [x for x in lines if x['state'] == 'open' and not x['status'] and x['date'] and (x['date'] - today).days <= 90]
    kpi = {'overdue': {'count': len(overdue), 'value': round(sum(x['value'] for x in overdue))},
           'd30': bucket(0, 30), 'd60': bucket(31, 60), 'd90': bucket(61, 90),
           'no_status': {'count': len(no_status), 'value': round(sum(x['value'] for x in no_status))}}

    # ---- Customers to act on: open lines overdue or due within 90 days ----
    # #178: pr. statusvalg (Ikke behandlet / I gang / begge) – tallene følger valget, før gruppering og top-12.
    # 'customers' (begge valgt) bevares til ældre kald; samme liste som act['renewal']['both'].
    act = {'to': (today + datetime.timedelta(days=ACT_DAYS)).isoformat(), 'days': ACT_DAYS, 'limit': ACT_LIMIT,
           'renewal': _act(lines, today, 'lines', kk_grouped), 'subs': _act([x for x in sub_box if not me or x['owner'] == me], today, 'subs')}
    customers = act['renewal']['both']['customers']
    # #222 del 4: tal til kortene "Hvad mangler jeg?" og "Mine største åbne kunder" (samme grundlag og afgrænsning som act)
    open_cards = {'today': today.isoformat(), 'overdue_to': (today - datetime.timedelta(days=1)).isoformat(),
                  'd30_to': (today + datetime.timedelta(days=30)).isoformat(), 'd90_from': (today + datetime.timedelta(days=31)).isoformat(),
                  'to': act['to'], 'renewal': _open_cards(lines, today, 'lines', kk_grouped),
                  'subs': _open_cards([x for x in sub_box if not me or x['owner'] == me], today, 'subs')}

    # ---- Forecast per month: 2 months back, 12 ahead ----
    first = datetime.date(today.year, today.month, 1)
    months = []
    for k in range(-2, 13):
        y, m = divmod(first.month - 1 + k, 12)
        months.append(datetime.date(first.year + y, m + 1, 1))
    idx = {(d.year, d.month): i for i, d in enumerate(months)}
    # v1.24.0: open = Ikke behandlet + I gang (none / in_progress vises hver for sig); lost = kategorien Fravalgt
    forecast = [{'month': d.isoformat()[:7], 'booked': 0, 'open': 0, 'lost': 0, 'booked_value': 0.0, 'open_value': 0.0, 'lost_value': 0.0,
                 'none': 0, 'in_progress': 0, 'lic': 0, 'sub': 0} for d in months]
    undated = 0
    for x in plines:
        if not x['date']:
            undated += 1
            continue
        i = idx.get((x['date'].year, x['date'].month))
        if i is None:
            continue
        f = forecast[i]
        f[x['state']] += 1
        f[x['state'] + '_value'] += x['value']
        if x['state'] == 'open':
            f['none' if _cat(x) == 'none' else 'in_progress'] += 1
        f['lic'] += x['kind'] == 'license'  # beslutning 4: licenser tælles som antal (intet beløb)
        f['sub'] += x['kind'] == 'subscription'
    for f in forecast:
        for k in ('booked_value', 'open_value', 'lost_value'):
            f[k] = round(f[k])

    # ---- Quarter targets: booked value of renewals expiring in the quarter ----
    cur = _quarter(today)
    nq_start = _quarter_bounds(cur)[1] + datetime.timedelta(days=1)
    quarters = []
    for q in (cur, _quarter(nq_start)):
        start, end = _quarter_bounds(q)
        sel = [x for x in plines if x['date'] and start <= x['date'] <= end]
        booked = sum(x['value'] for x in sel if x['state'] == 'booked')
        open_v = sum(x['value'] for x in sel if x['state'] == 'open')
        target = targets.get(q)
        m = statuses.measure(_cat(x) for x in sel)   # v1.39.6 (#153): samme formel som Fornyelsesoverblik og Subscriptions
        # v1.39.6 (PR B, designspec #153 afsnit 5): Min sides periodekort – linjer og aftaler hver for sig (lægges aldrig sammen)
        m_lines = statuses.measure(_cat(x) for x in sel if x['kind'] != 'subscription')
        m_subs = statuses.measure(_cat(x) for x in sel if x['kind'] == 'subscription')
        quarters.append({'measure_lines': m_lines, 'measure_subs': m_subs, 'missing': m['missing'], 'done_percent': m['done_percent'], 'quarter': q, 'label': _quarter_label(q), 'start': start.isoformat(), 'end': end.isoformat(),
                         'booked_value': round(booked), 'open_value': round(open_v),
                         'lost_value': round(sum(x['value'] for x in sel if x['state'] == 'lost')),
                         'booked': sum(x['state'] == 'booked' for x in sel), 'open': sum(x['state'] == 'open' for x in sel),
                         'none': sum(x['state'] == 'open' and _cat(x) == 'none' for x in sel),
                         'in_progress': sum(x['state'] == 'open' and _cat(x) != 'none' for x in sel),
                         'declined': sum(x['state'] == 'lost' for x in sel),
                         'lines': len(sel), 'target': target,
                         'progress': round(100 * booked / target, 1) if target else None,
                         'booked_percent': m['booked_percent'],
                         'lic_lines': sum(x['kind'] == 'license' for x in sel),
                         'lic_booked': sum(x['kind'] == 'license' and x['state'] == 'booked' for x in sel),
                         'lic_open': sum(x['kind'] == 'license' and x['state'] == 'open' for x in sel),
                         'sub_lines': sum(x['kind'] == 'subscription' for x in sel),
                         'sub_booked': sum(x['kind'] == 'subscription' and x['state'] == 'booked' for x in sel),
                         'sub_open': sum(x['kind'] == 'subscription' and x['state'] == 'open' for x in sel)})

    # ---- Subscriptions that need action (same rule as the Subscriptions focus card) ----
    try:
        s = subscriptions.search(db, {'agent': me, 'card': 'focus', 'window': 'counts' if use_new else 'all'})
        subs = {'total': s['focus_total'], 'expired': s['focus_expired_total'], 'next30': s['focus_next30_total'], 'all': s['stats']['total']}
    except Exception:
        subs = {'total': 0, 'expired': 0, 'next30': 0, 'all': 0}

    # ---- Quotes waiting for the customer (latest version per draft) ----
    latest = {}
    if allow is not None:
        quotes = [q for q in quotes if 'quotes_' + ('ea' if q.get('kind') == 'ea' else 'renewal') in allow]
    for q in quotes:
        key = (q.get('kind') or 'renewal', q['draft'] or '', q['name'] or '')
        if key not in latest:
            latest[key] = q
    waiting = []
    drafts = 0
    for q in latest.values():
        if q['deleted'] or q['archived']:
            continue
        if me and canon(q['owner']) != me:
            continue
        if (q['status'] or 'Kladde') == 'Kladde':
            drafts += 1
        if q['status'] in OPEN_QUOTE_STATES:
            try:
                age = (today - datetime.date.fromisoformat(str(q['created'])[:10])).days
            except ValueError:
                age = None
            waiting.append({'id': q['id'], 'name': q['name'], 'draft': q['draft'], 'version': q['version'], 'status': q['status'], 'owner': canon(q['owner']), 'created': str(q['created'] or '')[:10], 'age': age})
    waiting.sort(key=lambda q: -(q['age'] or 0))

    # ---- Data freshness: imported sources older than 8 days, or PMC missing ----
    try:
        src = ccwr_lines.sources(db)['sources']
    except Exception:
        src = []
    stale = [x for x in src if x['age_days'] is not None and x['age_days'] > 8]
    if not imp and not use_new:
        stale.insert(0, {'source': 'PMC / Renewal-ark', 'age_days': None, 'detail': 'Ikke importeret'})

    # v1.21.2: the competition focuses on the quarter we are in – or the quarters picked under "Fokus" (comma separated).
    cur_q = _quarter(today)
    options = [_shift(cur_q, k) for k in range(-1, 5)]
    # Only the six quarters shown can be picked; old or unknown values are ignored, and at least one quarter is always in focus.
    requested = {q.strip() for q in str(args.get('focus', '')).split(',') if q.strip()}
    focus = [q for q in options if q in requested] or [cur_q]
    if _basis is not None:   # #222 del 3: grundlaget bag én deltagers resultat (samme linjer som konkurrencen)
        return _fun_basis(all_lines + sub_all, _basis, focus, canon, allow, subs_hidden, today)
    try:
        fun_data = fun.compute(db, me, all_lines + sub_all, today, focus, [(_quarter_bounds(q)) for q in focus], canon,
                               labels=[_quarter_label(q) for q in focus], source=source,
                               snapshot_lines=(all_lines + sub_full) if subs_hidden else None)
        fun_data['focus_options'] = [{'key': q, 'label': _quarter_label(q), 'current': q == cur_q} for q in options]
        fun_data['focus'] = focus
        fun_data['focus_ignored'] = len(requested - set(focus))   # the page cleans up its saved choice when > 0
        fun_data['focus_default'] = not (requested & set(options))  # nothing valid picked -> the quarter we are in
    except Exception as exc:  # the fun part must never break the start page
        fun_data = {'error': str(exc)}
    # #244: boksen "Uden serviceansvarlig" – samme tal under Mine tal og Teamets tal (posterne har ingen ejer). Kun kilder med adgang.
    import renewal as _rn
    noowner = {'today': today.isoformat(), 'service': None, 'license': None, 'subs': None}
    if allow is None or 'renewal' in allow:
        try:
            noowner.update(_rn.noowner_counts(db, today))
        except Exception:
            pass
    if allow is None or 'subs' in allow:
        try:
            noowner['subs'] = subscriptions.noowner_counts(db, today)
        except Exception:
            pass
    # #329: kortet Cisco-prisstigning – kun med adgang til Fornyelsesoverblikket og kun fra Fornyelsesoverblikket som kilde
    pricerise = None
    if use_new and (allow is None or 'renewal' in allow):
        try:
            import prisstigning
            pricerise = prisstigning.card(db, me, today)
        except Exception as exc:   # kortet må aldrig vælte Min uge
            pricerise = {'state': 'error', 'error': str(exc)}
    access = {'renewal': allow is None or 'renewal' in allow, 'subs': allow is None or 'subs' in allow,
              'quotes': allow is None or bool({'quotes_renewal', 'quotes_ea'} & set(allow)),
              'quotes_renewal': allow is None or 'quotes_renewal' in allow}
    if not access['renewal']:   # v1.25.0: Fornyelsesoverblikkets tal sendes ikke til en profil uden adgang
        kpi = {k: {'count': 0, 'value': 0} for k in kpi}
        customers, forecast, undated, quarters, ea_hidden, lines = [], [], 0, [], 0, []
        fun_data = {'hidden': True}
        act['renewal'] = None   # #178: ingen oplysninger fra et modul uden adgang
        open_cards['renewal'] = None   # #222 del 4
    if not access['subs']:
        subs = {'total': 0, 'expired': 0, 'next30': 0, 'all': 0}
        act['subs'] = None
        open_cards['subs'] = None   # #222 del 4
    out = {'fun': fun_data, 'me': me, 'today': today.isoformat(), 'week': today.isocalendar()[1], 'owners': owners,
            'pmc_loaded': bool(imp) or (use_new and bool(all_lines)), 'source': source,
            'currency': pmc_currency,   # #256: '' = "Ikke bekræftet" – siden viser så beløbet uden valuta (ingen omregning)
            'lic_lines': sum(x['kind'] == 'license' for x in lines),
            'pmc_import': {'filename': imp['filename'], 'imported': imp['imported']} if imp else None,
            'lines': len(lines), 'ea_hidden': ea_hidden, 'kpi': kpi, 'customers': customers, 'act': act, 'open_cards': open_cards, 'noowner': noowner, 'pricerise': pricerise, 'forecast': forecast, 'undated': undated,
            'quarters': quarters, 'subscriptions': subs, 'quotes': {'waiting': waiting[:15], 'waiting_total': len(waiting), 'drafts': drafts},
            'stale': [{'source': x['source'], 'age_days': x['age_days'], 'detail': x.get('detail', '')} for x in stale],
            'access': access,
            'joke': jokes.today()}   # v1.25.1: dagens joke uafhængigt af adgang (ingen data)
    return out


def _fun_basis(lines, owner, focus, canon, allow, subs_hidden, today):
    """#222 del 3: "Grundlaget for <navn>" – præcis de fornyelser, deltagerens tal i konkurrencen bygger på (fun.basis), adskilt i
    Fornyelser (linjer) og Subscriptions (aftaler). Kun aflæsning. Uden adgang til Subscriptions er aftalerne heller ikke med i
    konkurrencens tal for profilen (home.overview), så tallene stemmer stadig – det siges i svaret."""
    owner = canon(owner)
    bounds = [_quarter_bounds(q) for q in focus]
    sel = fun.basis(lines, owner, bounds)
    row = fun._row(owner, sel)
    items = []
    for x in sorted(sel, key=lambda x: (x.get('kind') == 'subscription', x['date'] or datetime.date.max, str(x.get('customer') or '').casefold())):
        items.append({'kind': 'subscription' if x.get('kind') == 'subscription' else 'line', 'customer': x.get('customer') or '',
                      'product': x.get('product') or '', 'end': x['date'].isoformat() if x['date'] else '', 'cat': fun._cat(x),
                      'status': x.get('status') or '', 'sub_id': x.get('sub_id') or '', 'period': x.get('period') or ''})
    return {'owner': owner, 'focus': focus, 'quarter': ' + '.join(_quarter_label(q) for q in focus), 'row': row, 'items': items,
            'counted': row['basis'] >= fun.MIN_BASIS, 'min_basis': fun.MIN_BASIS, 'subs_hidden': bool(subs_hidden),
            'cat_labels': {k: statuses.LABELS[k] for k in statuses.ORDER}}


def fun_basis(db, args, allow=None):
    """#222 del 3: GET /api/home/fun-basis?owner=…&focus=… – kræver samme adgang som konkurrencen (Fornyelsesoverblik)."""
    owner = str(args.get('owner', '')).strip()[:120]
    if not owner:
        raise ValueError('Vælg en deltager')
    if allow is not None and 'renewal' not in allow:
        raise PermissionError('Konkurrencen kræver Se-adgang til Fornyelsesoverblik.')
    return overview(db, {'focus': args.get('focus', ''), 'me': ''}, allow, _basis=owner)


def set_target(db, data):
    owner = str(data.get('owner', '')).strip()[:120]
    quarter = str(data.get('quarter', '')).strip()
    if not _valid_quarter(quarter):
        raise ValueError('Ugyldigt kvartal')
    raw = data.get('amount')
    with sqlite3.connect(db) as c:
        if raw in (None, ''):
            c.execute('DELETE FROM home_targets WHERE owner=? AND quarter=?', (owner, quarter))
            return {'ok': True, 'amount': None}
        try:
            amount = float(str(raw).replace('.', '').replace(',', '.')) if isinstance(raw, str) else float(raw)
        except ValueError:
            raise ValueError('Målet skal være et beløb')
        if not 0 < amount < 1e12:
            raise ValueError('Målet skal være et positivt beløb')
        c.execute('INSERT INTO home_targets(owner,quarter,amount,changed) VALUES(?,?,?,?) ON CONFLICT(owner,quarter) DO UPDATE SET amount=excluded.amount,changed=excluded.changed',
                  (owner, quarter, amount, datetime.datetime.now().isoformat(timespec='seconds')))
    return {'ok': True, 'amount': amount}
