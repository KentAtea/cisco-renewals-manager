"""Nyt samlet Fornyelsesoverblik (v1.19.0).

One row per device/licence from Cisco (CCW-R Service + Licenser, latest export) cross-checked with the PMC sheet,
plus the PMC rows that cannot be found in Cisco ("Kun i PMC"). Decisions: see project doc
"Fornyelsesoverblik – beslutninger".

* Cisco is master data: end date, status, product, customer come from the newest CCW-R export.
* From PMC: Status på kunden (AE), Kommentar (AD), Servicetilstand (Navision) and value (Adjusted Opportunity).
* Responsible: PMC owner; otherwise the owner with most PMC lines on the same Cisco account -> koncern ->
  Kundekartotek (beslutning 1).
* Rules (beslutning 2): EA, Fravalgt, CANCELLED, LDoS passed and history (> 12 months) are hidden and do not count,
  but are searchable.
* Status/comment: lines in PMC are edited on the PMC row (same as the PMC-ark view, Excel wins on next upload –
  beslutning 8). Lines not in PMC are stored in renewal_edits.
* "Kræver handling" (beslutning 6): Cisco shows the line as renewed (end date moved forward, SIGNED/RENEWED, Renewed To)
  but the status is not booked. The user confirms or dismisses.

The combined table renewal_rows is rebuilt when a source changes (new CCW-R or PMC import, Kundekartotek owners).
"""
import collections
import datetime
import json
import sqlite3
import sys
import threading

import colfilter
import eastate
import history
import navstate
import pmc
import recon

_SHARED = ('category', 'customer', 'customer_id', 'gu', 'gu_name', 'product', 'description', 'contract', 'cisco_status',
           'end_iso', 'ldos_iso', 'service_level', 'rule', 'ea', 'nav', 'in_pmc', 'owner', 'owner_src', 'quantity', 'inelig',
           'parent_instance')
BOOKED = {'Booket', 'Booket til EOS'}
LOST = {'Kunden har fravalgt', 'Linje annulleret', 'AP’er fravalgt', 'Anden partner', 'Cisco Case Tabt'}
_LOCK = threading.Lock()

COLS = ['rid INTEGER PRIMARY KEY', 'ident TEXT', 'src TEXT', 'category TEXT', 'customer TEXT', 'customer_id TEXT', 'gu TEXT',
        'gu_name TEXT', 'product TEXT', 'description TEXT', 'serial TEXT', 'instance TEXT', 'parent_instance TEXT', 'minor INTEGER',
        'n_minor INTEGER', 'contract TEXT', 'cisco_status TEXT', 'end_iso TEXT', 'ldos_iso TEXT', 'service_level TEXT', 'rule TEXT',
        'counts INTEGER', 'ea TEXT', 'nav TEXT', 'in_pmc TEXT', 'pmc_id INTEGER', 'owner TEXT', 'owner_src TEXT', 'value REAL',
        'customer_status TEXT', 'comment TEXT', 'signal TEXT', 'signal_key TEXT', 'line_key TEXT', 'quantity TEXT',
        'value_est INTEGER', 'inelig TEXT', 'dear_optout INTEGER', 'value_est_amt REAL', 'est_note TEXT']
RULE_LABEL = dict(recon.LABELS, pmc_only='Kun i PMC (ikke i Ciscos eksport)')
CAT_LABEL = {'service': 'Service', 'license': 'Licens', 'pmc': 'Kun i PMC'}
CF_EXPR = {'customer': 'customer', 'gu_name': 'gu_name', 'product': 'product', 'description': 'description', 'serial': 'serial',
           'instance': 'instance', 'category': "CASE category WHEN 'service' THEN 'Service' WHEN 'license' THEN 'Licens' ELSE 'Kun i PMC' END",
           'contract': 'contract', 'end': 'end_iso', 'cisco_status': 'cisco_status', 'service_level': 'service_level',
           'in_pmc': "CASE WHEN src='pmc' THEN 'Kun i PMC' WHEN in_pmc<>'' THEN 'I PMC' ELSE 'Ikke i PMC' END",
           'owner': 'owner', 'owner_src': 'owner_src', 'customer_status': 'customer_status', 'comment': 'comment', 'nav': 'nav',
           'ea': 'ea', 'value': 'value', 'rule': 'rule_label'}
CF_NUMERIC = {'value'}
CF_DATES = {'end'}


def setup(db):
    with sqlite3.connect(db) as c:
        c.execute('CREATE TABLE IF NOT EXISTS renewal_edits (ident TEXT PRIMARY KEY, customer_status TEXT, comment TEXT, dismissed TEXT, changed TEXT)')
        c.execute('CREATE TABLE IF NOT EXISTS renewal_meta (k TEXT PRIMARY KEY, v TEXT)')
        history.setup(c)


def _fingerprint(c):
    parts = []
    for sql in ('SELECT MAX(id) FROM ccwr_imports', 'SELECT MAX(id) FROM pmc_imports',
                "SELECT COUNT(*)||'-'||COALESCE(MAX(updated),'') FROM cust_groups WHERE owner<>''",
                'SELECT COUNT(*) FROM employees'):
        try:
            parts.append(str(c.execute(sql).fetchone()[0]))
        except sqlite3.OperationalError:
            parts.append('-')
    parts.append(datetime.date.today().isoformat())  # v1.20.0: the 12-month window moves every day
    parts.append(str(threshold(c)))
    parts.append(currency(c))
    return 'v3|' + '|'.join(parts)


DEFAULT_THRESHOLD = 1000.0  # beslutning 17: fravalgte enheder med listepris over 1.000 USD markeres


def threshold(c):
    try:
        row = c.execute("SELECT v FROM renewal_meta WHERE k='dear_threshold'").fetchone()
        return float(row[0]) if row and str(row[0]).strip() else DEFAULT_THRESHOLD
    except (sqlite3.OperationalError, ValueError):
        return DEFAULT_THRESHOLD


def set_threshold(db, value):
    try:
        v = float(str(value).replace(' ', '').replace(',', '.'))
    except ValueError:
        raise ValueError('Angiv et beløb, fx 1000')
    if not 0 <= v <= 10_000_000:
        raise ValueError('Beløbet skal være mellem 0 og 10.000.000')
    setup(db)
    with sqlite3.connect(db) as c:
        c.execute("INSERT INTO renewal_meta(k,v) VALUES('dear_threshold',?) ON CONFLICT(k) DO UPDATE SET v=excluded.v", (str(v),))
    return {'ok': True, 'threshold': v}


CURRENCIES = ('USD', 'DKK', 'EUR')


def currency(c):
    """The currency of the PMC list prices as confirmed by the team; '' = not confirmed yet (H-5 i TODO)."""
    try:
        row = c.execute("SELECT v FROM renewal_meta WHERE k='pmc_currency'").fetchone()
    except sqlite3.OperationalError:
        return 'USD'
    if row is None:
        return 'USD'  # v1.21.0: bekræftet af ejeren 20-10-2026 (H-5) – kan stadig sættes til "Ikke bekræftet"
    v = str(row[0] or '').strip().upper()
    return v if v in CURRENCIES else ''


def set_currency(db, value):
    v = str(value or '').strip().upper()
    if v and v not in CURRENCIES:
        raise ValueError('Vælg USD, DKK, EUR eller "ikke bekræftet"')
    setup(db)
    with sqlite3.connect(db) as c:
        c.execute("INSERT INTO renewal_meta(k,v) VALUES('pmc_currency',?) ON CONFLICT(k) DO UPDATE SET v=excluded.v", (v,))
    return {'ok': True, 'currency': v}


DEFAULT_SWITCH = '2026-10-20'  # v1.21.0 (beslutning 20-10-2026): det nye overblik gælder med det samme; datoen kan flyttes


def switch_date(c):
    """The day Min uge, prognose, kvartalsmål, konkurrence, KAM-pakke, Kundekartotek og PMC-assistenten start using the
    new overview instead of the PMC sheet. Can be moved under Indstillinger (fx til i dag for at prøve)."""
    try:
        row = c.execute("SELECT v FROM renewal_meta WHERE k='switch_date'").fetchone()
    except sqlite3.OperationalError:
        return DEFAULT_SWITCH
    v = str(row[0] if row else '').strip()
    try:
        return datetime.date.fromisoformat(v).isoformat()
    except ValueError:
        return DEFAULT_SWITCH


def active(c, today=None):
    return (today or datetime.date.today()).isoformat() >= switch_date(c)


def set_switch_date(db, value):
    v = str(value or '').strip()
    try:
        v = datetime.date.fromisoformat(v).isoformat()
    except ValueError:
        raise ValueError('Angiv en dato, fx 2027-01-01')
    setup(db)
    with sqlite3.connect(db) as c:
        c.execute("INSERT INTO renewal_meta(k,v) VALUES('switch_date',?) ON CONFLICT(k) DO UPDATE SET v=excluded.v", (v,))
    return {'ok': True, 'switch_date': v, 'active': v <= datetime.date.today().isoformat()}


# Lines the other modules work with once the switch is active: main lines in the 12-month window (FYRR, PYRR incl.
# booked/lost PYRR) plus lines deselected in Navision inside the window (they count as lost, as in the PMC sheet).
WORK_RULES = ('active', 'expired', 'pyrr_booked', 'pyrr_lost')


def work_where(today=None):
    today = today or datetime.date.today()
    lo, hi = recon.add_months(today, -12).isoformat(), recon.add_months(today, 12).isoformat()
    return (f"minor=0 AND src='cisco' AND (rule IN ({','.join(repr(x) for x in WORK_RULES)}) "
            f"OR (rule='optout' AND end_iso BETWEEN '{lo}' AND '{hi}'))")


def work_lines(db, today=None):
    """[{customer, owner, date, state, status, value, kind, gu, customer_id, instance, serial, product, ea}] for the modules."""
    rebuild(db)
    today = today or datetime.date.today()
    out = []
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        for r in c.execute('SELECT customer,gu_name,gu,customer_id,owner,end_iso,rule,customer_status,value,category,instance,serial,product,'
                           f'description,service_level,nav FROM renewal_rows WHERE {work_where(today)}'):
            st = (r['customer_status'] or '').strip()
            state = 'booked' if st in BOOKED else ('lost' if (st in LOST or r['rule'] == 'optout') else 'open')
            try:
                d = datetime.date.fromisoformat(r['end_iso']) if r['end_iso'] else None
            except ValueError:
                d = None
            out.append({'customer': r['customer'] or '(ukendt kunde)', 'gu_name': r['gu_name'] or '', 'gu': r['gu'] or '', 'customer_id': r['customer_id'] or '',
                        'owner': r['owner'] or '', 'date': d, 'state': state, 'status': st,
                        # beslutning 4: licenser har intet beløb – de tælles som antal
                        'value': float(r['value'] or 0) if r['category'] == 'service' else 0.0,
                        'kind': 'license' if r['category'] == 'license' else 'service', 'instance': r['instance'] or '', 'serial': r['serial'] or '',
                        'product': r['product'] or '', 'description': r['description'] or '', 'service': r['service_level'] or '', 'nav': r['nav'] or ''})
    return out


def ea_hidden(db, owner=''):
    rebuild(db)
    today = datetime.date.today()
    lo, hi = recon.add_months(today, -12).isoformat(), recon.add_months(today, 12).isoformat()
    with sqlite3.connect(db) as c:
        q = "SELECT COUNT(*) FROM renewal_rows WHERE minor=0 AND rule='ea' AND end_iso BETWEEN ? AND ?"
        return c.execute(q + (' AND owner=?' if owner else ''), [lo, hi] + ([owner] if owner else [])).fetchone()[0]


def _restate(r):
    """PYRR-linjer der allerede er booket, er ikke åbne muligheder (review af v1.20.0). Forrang for status:
    teamets status (PMC-arket/programmet) afgør booket – Ciscos signaler er kun forslag under "Kræver handling".
    FYRR-linjer bliver i FYRR, også når de er booket (bruges til booket-procenten)."""
    if r['rule'] in ('expired', 'pyrr_booked', 'pyrr_lost'):
        st = r.get('customer_status') or ''
        # v1.21.0 (beslutning): PYRR-linjer med en tabt status er heller ikke åbne muligheder.
        r['rule'] = 'pyrr_booked' if st in BOOKED else ('pyrr_lost' if st in LOST else 'expired')
        r['counts'] = 1 if r['rule'] == 'expired' and not r['minor'] else 0
        r['rule_label'] = RULE_LABEL.get(r['rule'], r['rule'])
    return r


def _restate_rows(c, where, params):
    rows = [dict(zip(('rid', 'rule', 'minor', 'customer_status'), x))
            for x in c.execute(f"SELECT rid,rule,minor,customer_status FROM renewal_rows WHERE ({where}) "
                               "AND rule IN ('expired','pyrr_booked','pyrr_lost')", params)]  # v1.21.2: FYRR-linjer gav fejl
    for r in rows:
        _restate(r)
        c.execute('UPDATE renewal_rows SET rule=?,counts=?,rule_label=? WHERE rid=? AND rule IN (\'expired\',\'pyrr_booked\',\'pyrr_lost\')',
                  (r['rule'], r['counts'], r['rule_label'], r['rid']))


def _employees(c):
    import home
    mapping, _ = home._employees(c)
    return lambda v: mapping.get(str(v or '').strip().casefold(), str(v or '').strip())


def _signals(c):
    """ident -> (text, key) for the newest 'renewed' signal from the Cisco history (beslutning 6)."""
    out = {}
    try:
        rows = c.execute("SELECT ident,field,old,new,changed,import_id FROM ccwr_history WHERE field IN ('end_date','status','renewed_to') "
                         "ORDER BY import_id").fetchall()
    except sqlite3.OperationalError:
        return out
    for ident, field, old, new, changed, iid in rows:
        if field == 'end_date' and old and new and new > old:
            text = f"Slutdato flyttet {_dk(old)} → {_dk(new)}"
        elif field == 'status' and str(new).upper() in ('SIGNED', 'RENEWED'):
            text = f"Cisco-status {old or '–'} → {new}"
        elif field == 'renewed_to' and str(new).strip():
            text = f"Fornyet til ny instans {new}"
        else:
            continue
        out[ident] = (text + f" (upload {str(changed)[:10]})", f'{iid}:{field}')
    return out


def _dk(iso):
    s = str(iso or '')
    return f'{s[8:10]}-{s[5:7]}-{s[:4]}' if len(s) >= 10 else s


def _f(v):
    try:
        return float(str(v).replace(' ', '').replace(',', '.')) if str(v or '').strip() else None
    except ValueError:
        return None


EST_SPREAD = 1.5  # højeste stykpris må højst være 1,5 x den laveste, ellers er estimatet for usikkert
EST_MIN_REFS = 2


def _estimate(unit_prices, qty):
    """(amount, '') or (None, reason). unit_prices: PMC list price per unit for the same product and service level."""
    if not unit_prices:
        return None, 'Kan ikke anslås: ingen PMC-linjer med samme produkt og serviceniveau'
    if len(unit_prices) < EST_MIN_REFS:
        return None, 'Kan ikke anslås sikkert: kun én PMC-linje med samme produkt og serviceniveau'
    lo, hi = min(unit_prices), max(unit_prices)
    if hi > EST_SPREAD * lo:
        return None, 'Kan ikke anslås sikkert: PMC-priserne for samme produkt og serviceniveau er for forskellige'
    if qty is None or qty <= 0:
        return None, 'Kan ikke anslås: antal mangler i Ciscos eksport'
    v = sorted(unit_prices)
    n = len(v)
    med = v[n // 2] if n % 2 else (v[n // 2 - 1] + v[n // 2]) / 2
    return round(med * qty, 2), ''


def rebuild(db, force=False):
    """(Re)build renewal_rows when a source has changed. Returns True if rebuilt."""
    with _LOCK, sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        setup(db)
        fp = _fingerprint(c)
        have = c.execute("SELECT v FROM renewal_meta WHERE k='fp'").fetchone()
        exists = c.execute("SELECT name FROM sqlite_master WHERE name='renewal_rows'").fetchone()
        if not force and exists and have and have[0] == fp:
            return False
        today = datetime.date.today()
        canon = _employees(c)
        ea = eastate.load(c)
        nav = navstate.load(c)
        try:
            imp = c.execute('SELECT MAX(id) FROM pmc_imports').fetchone()[0]
        except sqlite3.OperationalError:
            imp = None
        prow = [dict(r) for r in c.execute('SELECT id,customer,product,serial,instance,expiry,owner,customer_status,comment,selection,'
                                            'opportunity,service,description,quantity FROM pmc_rows WHERE import_id=?', (imp,))] if imp else []
        p_inst, p_ser = {}, {}
        for r in prow:
            for d, k in ((p_inst, history._norm(r['instance'])), (p_ser, history._norm(r['serial']))):
                if k:
                    d.setdefault(k, r)
        try:
            # v1.20.2: read the Cisco lines one at a time (no list of all lines in memory)
            lines = (r for r in c.execute(
                'SELECT line_key,category,end_customer_name,end_customer_id,end_customer_gu,end_customer_gu_name,product,description,serial,'
                'instance,parent_instance,parent_serial,major_minor,contract_id,status,end_date_iso,last_date_of_support_iso,service_level,quantity,'
                "COALESCE(json_extract(raw,'$.\"Reason for ineligibility\"'),'') AS inelig "
                "FROM ccwr_lines WHERE in_latest=1 AND category IN ('service','license')"))
        except sqlite3.OperationalError:
            lines = []
        try:
            groups = {r[0]: r[1] for r in c.execute("SELECT key,owner FROM cust_groups WHERE owner<>''")}
        except sqlite3.OperationalError:
            groups = {}
        edits = {r['ident']: dict(r) for r in c.execute('SELECT * FROM renewal_edits')}
        signals = _signals(c)

        used_pmc = set()
        rows = []
        for ln in lines:
            ident = history.ident(ln['instance'], ln['serial'], ln['product'])
            i, s = history._norm(ln['instance']), history._norm(ln['serial'])
            p, how = (p_inst[i], 'instance') if i and i in p_inst else ((p_ser[s], 'serial') if s and s in p_ser else (None, ''))
            if p:
                used_pmc.add(p['id'])
            rule = recon.classify(ln, ea, nav, today)
            minor = 1 if str(ln['major_minor'] or '').strip().casefold().startswith('minor') else 0
            if minor and rule in recon.COUNTS:
                rule_counts = 0  # beslutning 14: minor-linjer vises kun under hovedenheden og tæller ikke selv
            else:
                rule_counts = 1 if rule in recon.COUNTS else 0
            rows.append({'ident': ident, 'src': 'cisco', 'category': ln['category'], 'customer': ln['end_customer_name'] or '',
                         'customer_id': str(ln['end_customer_id'] or ''), 'gu': str(ln['end_customer_gu'] or ''),
                         'gu_name': ln['end_customer_gu_name'] or '', 'product': ln['product'] or '', 'description': ln['description'] or '',
                         'serial': ln['serial'] or '', 'instance': ln['instance'] or '', 'parent_instance': ln['parent_instance'] or '',
                         'minor': minor, 'contract': ln['contract_id'] or '', 'cisco_status': ln['status'] or '', 'end_iso': ln['end_date_iso'] or '',
                         'ldos_iso': ln['last_date_of_support_iso'] or '', 'service_level': ln['service_level'] or '', 'rule': rule,
                         'counts': rule_counts,
                         'ea': eastate.lookup(ea[0], ea[1], ln['instance'], ln['serial'], ln['service_level']) or '',
                         'nav': navstate.lookup(nav[0], nav[1], ln['instance'], ln['serial']) or '', 'in_pmc': how,
                         'pmc_id': p['id'] if p else None, 'owner': canon(p['owner']) if p else '', 'owner_src': 'PMC' if p and str(p['owner'] or '').strip() else '',
                         'value': _f(p['opportunity']) if p else None, 'customer_status': (p['customer_status'] or '') if p else '',
                         'comment': (p['comment'] or '') if p else '', 'line_key': ln['line_key'], 'quantity': ln['quantity'] or '',
                         'value_est': 0, 'inelig': str(ln['inelig'] or '').strip(), 'dear_optout': 0, 'value_est_amt': None, 'est_note': ''})
            r = rows[-1]
            for k in _SHARED:  # v1.20.2: the same customer/product text is stored once, not once per line
                r[k] = sys.intern(r[k])
        # PMC rows that are not in Cisco's latest Service/Licenser export.
        for p in prow:
            if p['id'] in used_pmc:
                continue
            iso = pmc.iso_date(p['expiry'])
            end = iso if len(iso) == 10 else ''
            rows.append({'ident': history.ident(p['instance'], p['serial'], p['product']) or f"P:{p['id']}", 'src': 'pmc', 'category': 'pmc',
                         'customer': p['customer'] or '', 'customer_id': '', 'gu': '', 'gu_name': '', 'product': p['product'] or '',
                         'description': p['description'] or '', 'serial': p['serial'] or '', 'instance': p['instance'] or '', 'parent_instance': '',
                         'minor': 0, 'contract': '', 'cisco_status': '', 'end_iso': end, 'ldos_iso': '', 'service_level': p['service'] or '',
                         'rule': 'pmc_only', 'counts': 0, 'ea': '', 'nav': navstate.label(p['selection']), 'in_pmc': 'pmc', 'pmc_id': p['id'],
                         'owner': canon(p['owner']), 'owner_src': 'PMC' if str(p['owner'] or '').strip() else '', 'value': _f(p['opportunity']),
                         'customer_status': p['customer_status'] or '', 'comment': p['comment'] or '', 'line_key': '', 'quantity': '',
                         'value_est': 0, 'inelig': '', 'dear_optout': 0, 'value_est_amt': None, 'est_note': ''})

        # Responsible for lines not in PMC: most PMC lines on the same account -> koncern -> Kundekartotek (beslutning 1).
        by_acc, by_gu = collections.defaultdict(collections.Counter), collections.defaultdict(collections.Counter)
        for r in rows:
            if r['src'] == 'cisco' and r['owner']:
                if r['customer_id']:
                    by_acc[r['customer_id']][r['owner']] += 1
                if r['gu']:
                    by_gu[r['gu']][r['owner']] += 1
        for r in rows:
            if r['owner']:
                continue
            if r['customer_id'] and by_acc.get(r['customer_id']):
                r['owner'], r['owner_src'] = by_acc[r['customer_id']].most_common(1)[0][0], 'Samme Cisco-konto'
            elif r['gu'] and by_gu.get(r['gu']):
                r['owner'], r['owner_src'] = by_gu[r['gu']].most_common(1)[0][0], 'Samme koncern'
            elif groups.get('GU:' + r['gu']) or groups.get('EC:' + r['customer_id']):
                r['owner'], r['owner_src'] = canon(groups.get('GU:' + r['gu']) or groups.get('EC:' + r['customer_id'])), 'Kundekartotek'
        # Beslutning 15 (rettet efter review): anslået listepris for service-linjer i vinduet, som ikke er i PMC.
        # * Sammenligneligt grundlag: PMC-listepris pr. stk. (Adjusted Opportunity / Quantity) på samme produkt OG
        #   serviceniveau, ganget med Ciscos antal. Antagelse: PMC-beløbet er 12 måneders listepris i PMC-valutaen,
        #   og en fornyelse er 12 måneder – så serviceperioden er den samme.
        # * Kun når mindst 2 PMC-linjer giver næsten samme stykpris (højeste <= 1,5 x laveste). Ellers gemmes årsagen.
        # * Anslået beløb ligger i sin egen kolonne (value_est_amt) – value er kun kendte PMC-beløb.
        refs = collections.defaultdict(list)
        for p in prow:
            v, q = _f(p['opportunity']), _f(p.get('quantity'))
            if v is not None and v > 0 and q is not None and q > 0:
                refs[(history._norm(p['product']), history._norm(p['service']))].append(v / q)
        for r in rows:
            if r['src'] == 'cisco' and r['category'] == 'service' and r['pmc_id'] is None and r['counts'] and r['value'] is None:
                r['value_est_amt'], r['est_note'] = _estimate(refs.get((history._norm(r['product']), history._norm(r['service_level'])), []), _f(r['quantity']))
                r['value_est'] = 1 if r['value_est_amt'] is not None else 0
        # Beslutning 17: customers who have deselected (Fravalgt i Navision) units above the threshold. Only known PMC
        # amounts are compared. Until the PMC currency is confirmed, a match is only "mulig" (3), never confirmed (2).
        lim = threshold(c)
        cur = currency(c)
        dear_acc, dear_gu = set(), set()
        for r in rows:
            if r['nav'] == navstate.FRAVALGT and r['value'] is not None and r['value'] >= lim:
                r['dear_optout'] = 2 if cur else 3
                if cur and r['customer_id']:
                    dear_acc.add(r['customer_id'])
                if cur and r['gu']:
                    dear_gu.add(r['gu'])
        for r in rows:
            if not r['dear_optout'] and ((r['customer_id'] and r['customer_id'] in dear_acc) or (r['gu'] and r['gu'] in dear_gu)):
                r['dear_optout'] = 1  # same customer
        # Own status/comment for lines not in PMC; Cisco 'renewed' signals.
        minors = collections.Counter(history._norm(r['parent_instance']) for r in rows if r['minor'] and r['parent_instance'])
        for r in rows:
            e = edits.get(r['ident'])
            if e and r['pmc_id'] is None:
                r['customer_status'] = e['customer_status'] or ''
                r['comment'] = e['comment'] or ''
            sig = signals.get(r['ident'])
            r['signal'], r['signal_key'] = ('', '')
            if sig and r['customer_status'] not in BOOKED and r['customer_status'] not in LOST and not (e and e.get('dismissed') == sig[1]):
                r['signal'], r['signal_key'] = sig
            r['n_minor'] = minors.get(history._norm(r['instance']), 0) if not r['minor'] else 0
            r['rule_label'] = RULE_LABEL.get(r['rule'], r['rule'])
            _restate(r)
        # v1.20.2 (beslutning A): only the minor lines under a main line that counts (FYRR/PYRR) are kept in the
        # overview. Their own dates are not used (Cisco's minor dates can be older than the device's). Other minor
        # lines stay in Cisco's data (Cisco Service/Licenser, Find enhed) and are fetched directly when ＋ is pressed.
        counted = {history._norm(r['instance']) for r in rows if not r['minor'] and r['counts'] and r['instance']}
        rows = [r for r in rows if not r['minor'] or history._norm(r['parent_instance']) in counted]

        names = [x.split()[0] for x in COLS]
        c.execute('DROP TABLE IF EXISTS renewal_rows')
        c.execute(f'CREATE TABLE renewal_rows ({", ".join(COLS)}, rule_label TEXT)')
        ins = [n for n in names if n != 'rid'] + ['rule_label']
        c.executemany(f'INSERT INTO renewal_rows({",".join(ins)}) VALUES({",".join("?" for _ in ins)})', [[r.get(k) for k in ins] for r in rows])
        for idx, col in (('ident', 'ident'), ('end', 'end_iso'), ('owner', 'owner'), ('pmc', 'pmc_id'), ('rule', 'rule'), ('parent', 'parent_instance')):
            c.execute(f'CREATE INDEX IF NOT EXISTS renewal_{idx}_idx ON renewal_rows({col})')
        c.execute("INSERT INTO renewal_meta(k,v) VALUES('fp',?) ON CONFLICT(k) DO UPDATE SET v=excluded.v", (fp,))
        c.execute("INSERT INTO renewal_meta(k,v) VALUES('built',?) ON CONFLICT(k) DO UPDATE SET v=excluded.v",
                  (datetime.datetime.now().isoformat(timespec='seconds'),))
        return True


VIEWS = {  # quick filters from the cards (beslutning: click a number -> the list below is filtered)
    'counts': 'counts=1', 'all': '1', 'missing': "src='cisco' AND in_pmc='' AND counts=1", 'in_pmc': "in_pmc<>'' AND src='cisco' AND counts=1",
    'pmc_only': "src='pmc'", 'unassigned': "owner='' AND counts=1", 'action': "signal<>''",
    'expired': "rule='expired'", 'pyrr_booked': "rule='pyrr_booked'", 'pyrr_lost': "rule='pyrr_lost'", 'active': "rule='active'", 'ea': "rule='ea'", 'optout': "rule='optout'", 'cancelled': "rule='cancelled'",
    'ldos': "rule='ldos'", 'history': "rule='history'", 'nodate': "rule='nodate'", 'later': "rule='later'",
    'dear': 'dear_optout IN (2,3)', 'est': 'value_est=1 AND counts=1', 'noest': "est_note<>'' AND counts=1",
    # v1.21.0: datakvalitet – service-linjer der tæller, men hverken har kendt eller anslået listepris
    'dq_noprice': "counts=1 AND category='service' AND value IS NULL AND value_est_amt IS NULL",
    'svc': "category='service' AND counts=1", 'lic': "category='license' AND counts=1",
    'owner_konto': "owner_src='Samme Cisco-konto' AND counts=1", 'owner_koncern': "owner_src='Samme koncern' AND counts=1",
    'owner_kartotek': "owner_src='Kundekartotek' AND counts=1",
}


def _where(args, skip=None):
    view = str(args.get('view', 'counts'))
    where = [VIEWS.get(view, VIEWS['counts'])]
    params = []
    if str(args.get('minor', '')) != 'show' and not str(args.get('q', '')).strip():
        where.append('minor=0')
    q = str(args.get('q', '')).strip()[:120]
    if q:
        cols = ['customer', 'gu_name', 'product', 'description', 'serial', 'instance', 'contract', 'comment', 'owner']
        qn = ''.join(ch for ch in q.lower() if ch not in '- ')
        norm = [f"instr(replace(replace(lower({k}),'-',''),' ',''),?)>0" for k in ('serial', 'instance')] if len(qn) >= 4 else []
        where.append('(' + ' OR '.join([f'instr(lower({k}),?)>0' for k in cols] + norm) + ')')
        params.extend([q.lower()] * len(cols) + [qn] * len(norm))
        if view == 'counts':  # search finds hidden lines too (EA, fravalgt, historik …)
            where[0] = '1'
    owner = str(args.get('owner', '')).strip()
    if owner:
        where.append('owner=?')
        params.append(owner)
    # v1.21.1: links from Min uge (kunde, udløbsperiode, kun åbne / uden status)
    customer = str(args.get('customer', '')).strip()[:200]
    if customer:
        where.append('customer=?')
        params.append(customer)
    for key, op in (('efrom', '>='), ('eto', '<=')):
        v = str(args.get(key, '')).strip()[:10]
        if v:
            where.append(f"end_iso<>'' AND end_iso{op}?")
            params.append(v)
    state = str(args.get('state', ''))
    if state in ('open', 'none'):
        closed = sorted(BOOKED | LOST)
        where.append(f"COALESCE(customer_status,'') NOT IN ({','.join('?' * len(closed))}) AND COALESCE(nav,'')<>'Fravalgt'")
        params.extend(closed)
        if state == 'none':
            where.append("COALESCE(customer_status,'')=''")
    parent = str(args.get('parent', '')).strip()
    if parent:
        where = ['minor=1', 'parent_instance=?']
        params = [parent]
    cl, pa = colfilter.sql(colfilter.parse(args.get('cf', ''), CF_EXPR), CF_EXPR, skip)
    where.extend(cl)
    params.extend(pa)
    return ' AND '.join(where), params


def _connect(db):
    rebuild(db)
    c = sqlite3.connect(db)
    c.row_factory = sqlite3.Row
    colfilter.register(c)
    return c


def _cisco_minors(c, parent):
    """Minor lines of a main line that is not in the overview's working list – read straight from Cisco's data (read-only)."""
    p = history._norm(parent)
    rows = []
    for r in c.execute("SELECT category,end_customer_name,end_customer_gu_name,product,description,serial,instance,parent_instance,contract_id,"
                       "status,end_date_iso,service_level FROM ccwr_lines WHERE in_latest=1 AND category IN ('service','license') "
                       "AND lower(COALESCE(major_minor,'')) LIKE 'minor%' AND parent_instance IN (?,?) LIMIT 500", (str(parent).strip(), p)):
        rows.append({'rid': 0, 'readonly': 1, 'src': 'cisco', 'category': r[0], 'customer': r[1] or '', 'gu_name': r[2] or '', 'product': r[3] or '',
                     'description': r[4] or '', 'serial': r[5] or '', 'instance': r[6] or '', 'parent_instance': r[7] or '', 'contract': r[8] or '',
                     'cisco_status': r[9] or '', 'end_iso': r[10] or '', 'service_level': r[11] or '', 'minor': 1, 'n_minor': 0, 'rule': 'minor_part',
                     'counts': 0, 'in_pmc': '', 'owner': '', 'owner_src': '', 'customer_status': '', 'comment': '', 'value': None,
                     'value_est_amt': None, 'est_note': '', 'ea': '', 'nav': '', 'signal': '', 'inelig': '', 'dear_optout': 0})
    return rows


def search(db, args):
    clause, params = _where(args)
    try:
        offset = max(0, int(args.get('offset', '0') or 0))
    except ValueError:
        offset = 0
    sort = str(args.get('sort', ''))
    order_by = 'end_iso=\'\', end_iso, customer, product'
    if sort in CF_EXPR:
        order_by = colfilter.order(CF_EXPR[sort], str(args.get('dir', '')), sort in CF_NUMERIC) + ', end_iso, customer'
    with _connect(db) as c:
        total = c.execute(f'SELECT COUNT(*) FROM renewal_rows WHERE {clause}', params).fetchone()[0]
        value, value_est = c.execute(f'SELECT COALESCE(SUM(value),0),COALESCE(SUM(value_est_amt),0) FROM renewal_rows WHERE {clause}', params).fetchone()
        rows = [dict(r) for r in c.execute(f'SELECT * FROM renewal_rows WHERE {clause} ORDER BY {order_by} LIMIT 50 OFFSET ?', params + [offset])]
        cards = _cards(c)
        owners = [r[0] for r in c.execute("SELECT owner FROM renewal_rows WHERE owner<>'' GROUP BY owner ORDER BY owner COLLATE NOCASE")]
        built = (c.execute("SELECT v FROM renewal_meta WHERE k='built'").fetchone() or [''])[0]
        parent = str(args.get('parent', '')).strip()
        if parent and not rows:
            rows = _cisco_minors(c, parent)
            total = len(rows)
    for r in rows:
        r['category_label'] = CAT_LABEL.get(r['category'], r['category'])
    return {'rows': rows, 'total': total, 'value': round(value or 0), 'value_est': round(value_est or 0), 'offset': offset, 'cards': cards, 'owners': owners,
            'statuses': pmc.CUSTOMER_STATUSES, 'built': built}


def _cards(c):
    g = lambda sql: c.execute('SELECT COUNT(*) FROM renewal_rows WHERE minor=0 AND ' + sql).fetchone()[0]
    rules = dict(c.execute('SELECT rule,COUNT(*) FROM renewal_rows WHERE minor=0 GROUP BY rule').fetchall())
    out = {'rules': [{'key': k, 'label': RULE_LABEL[k], 'n': rules.get(k, 0), 'counts': k in recon.COUNTS} for k in recon.ORDER + ['pmc_only']]}
    for k in ('counts', 'missing', 'in_pmc', 'unassigned', 'action', 'svc', 'lic', 'owner_konto', 'owner_koncern', 'owner_kartotek', 'dear', 'est', 'noest', 'dq_noprice'):
        out[k] = g(VIEWS[k])
    out['minor'] = c.execute('SELECT COUNT(*) FROM renewal_rows WHERE minor=1').fetchone()[0]
    out['threshold'] = threshold(c)
    out['currency'] = currency(c)
    # Kendte og anslåede beløb holdes adskilt (review af v1.20.0).
    out['value_counts'] = round(c.execute('SELECT COALESCE(SUM(value),0) FROM renewal_rows WHERE counts=1').fetchone()[0] or 0)
    out['value_est'] = round(c.execute('SELECT COALESCE(SUM(value_est_amt),0) FROM renewal_rows WHERE counts=1').fetchone()[0] or 0)
    return out


def column_values(db, args):
    col = str(args.get('col', ''))
    if col not in CF_EXPR:
        raise ValueError('Ukendt kolonne')
    clause, params = _where(args, skip=col)
    with _connect(db) as c:
        return colfilter.sql_values(c, 'FROM renewal_rows WHERE ' + clause, params, CF_EXPR[col], str(args.get('search', '')).strip()[:200])


def _event(c, ident, row, old, new):
    try:
        c.execute('INSERT INTO pmc_status_events(line_key,owner,customer,old_status,new_status,expiry,opportunity,changed,source) VALUES(?,?,?,?,?,?,?,?,?)',
                  ('R|' + ident, row['owner'], row['customer'], old or '', new, row['end_iso'], row['value'] or '',
                   datetime.datetime.now().isoformat(timespec='seconds'), 'renewal'))
    except sqlite3.OperationalError:
        pass


def update(db, data):
    """Set status/comment on one or more rows (flueben -> masseopdatering). data: {rids:[...], field, value} or {rids, action}."""
    rids = [int(x) for x in (data.get('rids') or [])][:5000]
    if not rids:
        raise ValueError('Ingen linjer valgt')
    action = str(data.get('action', ''))
    field = str(data.get('field', ''))
    value = str(data.get('value', ''))
    if action in ('confirm', 'dismiss'):
        field, value = ('customer_status', 'Booket') if action == 'confirm' else ('', '')
    elif field not in ('customer_status', 'comment'):
        raise ValueError('Ugyldigt felt')
    if field == 'customer_status' and value and value not in pmc.CUSTOMER_STATUSES:
        raise ValueError('Ukendt kundestatus')
    if len(value) > 3000:
        raise ValueError('Teksten er for lang')
    stamp = datetime.datetime.now().isoformat(timespec='seconds')
    done = set()
    with _connect(db) as c:
        rows = [dict(r) for r in c.execute(f'SELECT * FROM renewal_rows WHERE rid IN ({",".join("?" for _ in rids)})', rids)]
    for r in rows:
        if action == 'dismiss':
            with sqlite3.connect(db) as c:
                c.execute('INSERT INTO renewal_edits(ident,dismissed,changed) VALUES(?,?,?) ON CONFLICT(ident) DO UPDATE SET dismissed=excluded.dismissed,changed=excluded.changed',
                          (r['ident'], r['signal_key'], stamp))
                c.execute("UPDATE renewal_rows SET signal='',signal_key='' WHERE ident=?", (r['ident'],))
            continue
        if r['pmc_id'] is not None:
            if r['pmc_id'] not in done:
                pmc.update_line(db, r['pmc_id'], field, value)
                done.add(r['pmc_id'])
            with sqlite3.connect(db) as c:
                c.execute(f'UPDATE renewal_rows SET {field}=? WHERE pmc_id=?', (value, r['pmc_id']))
        else:
            with sqlite3.connect(db) as c:
                if field == 'customer_status' and (r['customer_status'] or '') != value:
                    _event(c, r['ident'], r, r['customer_status'], value)
                c.execute(f'INSERT INTO renewal_edits(ident,{field},changed) VALUES(?,?,?) ON CONFLICT(ident) DO UPDATE SET {field}=excluded.{field},changed=excluded.changed',
                          (r['ident'], value, stamp))
                c.execute(f'UPDATE renewal_rows SET {field}=? WHERE ident=? AND pmc_id IS NULL', (value, r['ident']))
        if field == 'customer_status' and (value in BOOKED or value in LOST):
            with sqlite3.connect(db) as c:
                c.execute("UPDATE renewal_rows SET signal='',signal_key='' WHERE rid=?", (r['rid'],))
        if field == 'customer_status':
            with sqlite3.connect(db) as c:
                _restate_rows(c, 'pmc_id=?' if r['pmc_id'] is not None else 'ident=? AND pmc_id IS NULL',
                              (r['pmc_id'] if r['pmc_id'] is not None else r['ident'],))
    return {'ok': True, 'updated': len(rows)}


EXPORT_COLS = [('Kategori', 'category_label'), ('Kunde', 'customer'), ('Koncern', 'gu_name'), ('Cisco-konto', 'customer_id'),
               ('Produkt', 'product'), ('Beskrivelse', 'description'), ('Serienummer', 'serial'), ('Instansnummer', 'instance'),
               ('Kontrakt', 'contract'), ('Cisco-status', 'cisco_status'), ('Slutdato', 'end_iso'), ('Last Date of Support', 'ldos_iso'),
               ('Service level', 'service_level'), ('Regel', 'rule_label'), ('I PMC', 'in_pmc_label'), ('Ansvarlig', 'owner'),
               ('Ansvarlig fundet via', 'owner_src'), ('Listepris (PMC)', 'value'), ('Listepris anslået', 'value_est_amt'), ('Anslået – bemærkning', 'est_note'), ('Status på kunden', 'customer_status'), ('Kommentar', 'comment'),
               ('Servicetilstand', 'nav'), ('EA', 'ea'), ('Cisco viser fornyet', 'signal'),
               ('Kunden har fravalgt dyre enheder', 'dear_label'), ('Reason for ineligibility (Cisco)', 'inelig')]


def export_xlsx(db, args):
    import io
    import atea_style as A
    clause, params = _where(args)
    with _connect(db) as c:
        rows = [dict(r) for r in c.execute(f'SELECT * FROM renewal_rows WHERE {clause} ORDER BY end_iso=\'\', end_iso, customer LIMIT 200000', params)]
    out = io.BytesIO()
    wb = A.workbook(out)
    ws = wb.add_worksheet('Fornyelsesoverblik')
    head = wb.add_format({'bold': True, 'font_name': A.EXCEL_FONT, 'font_color': A.WHITE, 'bg_color': A.GREY_500, 'text_wrap': True, 'valign': 'top'})
    money = wb.add_format({'font_name': A.EXCEL_FONT, 'num_format': '#,##0'})
    for j, (label, _) in enumerate(EXPORT_COLS):
        ws.write(0, j, label, head)
    for i, r in enumerate(rows, 1):
        r['category_label'] = CAT_LABEL.get(r['category'], r['category'])
        r['in_pmc_label'] = 'Kun i PMC' if r['src'] == 'pmc' else ('Ja' if r['in_pmc'] else 'Nej')
        r['dear_label'] = {2: 'Denne enhed', 1: 'Ja', 3: 'Mulig – valuta for PMC-priser ikke bekræftet'}.get(r.get('dear_optout'), '')
        for j, (_, k) in enumerate(EXPORT_COLS):
            v = r.get(k)
            if k in ('value', 'value_est_amt') and v is not None:
                ws.write_number(i, j, v, money)
            elif v not in (None, ''):
                ws.write_string(i, j, str(v))
    ws.freeze_panes(1, 0)
    ws.autofilter(0, 0, max(1, len(rows)), len(EXPORT_COLS) - 1)
    for j, w in enumerate([10, 30, 26, 12, 20, 34, 16, 14, 14, 11, 11, 11, 12, 26, 9, 18, 18, 12, 12, 30, 18, 40, 12, 18, 34, 14, 30]):
        ws.set_column(j, j, w)
    wb.close()
    return out.getvalue()


def sync_pmc_row(db, pmc_id):
    """Status/comment edited in the PMC-ark view -> same values in the combined overview (no full rebuild)."""
    with sqlite3.connect(db) as c:
        if not c.execute("SELECT name FROM sqlite_master WHERE name='renewal_rows'").fetchone():
            return
        p = c.execute('SELECT customer_status,comment FROM pmc_rows WHERE id=?', (pmc_id,)).fetchone()
        if p:
            c.execute('UPDATE renewal_rows SET customer_status=?,comment=? WHERE pmc_id=?', (p[0] or '', p[1] or '', pmc_id))
            if (p[0] or '') in BOOKED or (p[0] or '') in LOST:
                c.execute("UPDATE renewal_rows SET signal='',signal_key='' WHERE pmc_id=?", (pmc_id,))
            _restate_rows(c, 'pmc_id=?', (pmc_id,))
