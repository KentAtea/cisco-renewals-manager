"""EA Finder v2 (v1.11.0): explainable EA screening across CCW-R, Subscriptions and PMC.

Local only. Customers are grouped by Cisco End Customer GU (koncern). For each koncern the
engine looks at licences (Term Software), devices with service (Services), subscriptions and
PMC, per architecture (Networking, Security, Collaboration, Data Center), and produces
transparent indicator scores with plain-Danish reasons.

v1.20.2: only main lines count for devices and licences (minor lines are parts of the main line).

The scores are leads, never a Cisco EA eligibility decision. Minimum spend, suite coverage and
programme rules must always be confirmed with Cisco.
"""
import sqlite3, datetime, re, io, json, os, threading
import blanks   # #252
import colfilter   # #222 del 2: fælles sidestørrelser
import navstate
import qs
import statuses

ARCHS = ('networking', 'security', 'collaboration', 'datacenter')
ARCH_LABEL = {'networking': 'Networking', 'security': 'Security', 'collaboration': 'Collaboration',
              'datacenter': 'Data Center', 'other': 'Øvrige'}
STATUSES = ['Ikke vurderet', 'Sendt til KAM', 'Under dialog', 'Kræver IB-validering', 'Ikke relevant', 'EA oprettet']

# Ordered: first match wins. Text = product + product sub type + description + service level (upper case).
ARCH_RULES = [
    ('security', r'\b(L-)?ISE\b|ISE-|SERCISE|\bAISE\b|UMBRELLA|\bUMB|DUO|SECURE ?ACC|SECURE ACCESS|\bFPR|FTD|\bASA|ASAV|ASAFP|\bAMP|XDR|'
                 r'STEALTHWATCH|SWATCH|FLOW COLL|THRGD|THREAT|CDOB|DEFENSE ORCH|SEC ADD ON|ADVSECLIC|FIREPOWER|SECURE ENDPOINT|'
                 r'SECURE EMAIL|\bESA\b|\bWSA\b|E2ACS|E2CDO|E2DNS|E2ESP|E2FMI|E2ISB|E2MFA|E2SIG|E2THG|E2UEDU|E2WSP|INDSECAPPL|CXSEC|\bDNS\b|ANYSL|ANYCONNECT|SER1CISE|E2ASL|FVLIC|FSLIC'),
    ('collaboration', r'WEBEX|\bWBX|WXINT|\bCP-|IP PHONE|\b88\d\d ?SER|\b98\d\d ?SER|\bBAR SER|BARPRO|BOARDPRO|DESK ?(MINI|27|PRO)|WEBEX DESK|'
                      r'ROOM ?KIT|KITPRO|KITEQ|SPKKIT|\bACC (CAM|MIC|NAV)|A-FLEX|COLLAB|CCVSUBSCRIPT|CLOUD CC|WEBEX CC|IPCCEXP|CCMD|'
                      r'UCM|BE6K|BE7H|UCMBE6K|\bVG\d|VG224|^VG$|\bVG\b|VOICE GATEWAY|\bATA ?19|ATA191|\bCAM\b|EXPRESSWAY|\bMPS\b|QS SER'),
    ('datacenter', r'\bUCS|UCSHX|HXDE|\bHX\b|\bN9K|N93\d\d|N9300|N9500|N7700|N7K|N5K|N3K|N3000|N3500|N2K|N2000|NEXUS|\bM9100|M9700|MDS|'
                   r'\bAPIC|ACI\b|INTERSIGHT|HYPERFLEX|\bDC SERIES|\bCML\b|DATA STORE|SERVER\b|APPLIANCE[67]K'),
    ('networking', r'DNA|D-DNAS|SPACES|THOUSANDEYES|\bTE-|C9[0-9]{3}|C9200|C9300|C9350|C9400|C9500|C9550|C9600|C98\d\d|C9800|CW9|\bIW\d|'
                   r'AIR-|AIRC|AIRCT|9[0-9]{3}AX|91\d\dAX|916\dSER|917\dSER|C2960|C3560|C3850|C1000|C1200|C1300|CBS\d|C6[58]\d\d|C6800|'
                   r'\bMR ?SERIES|\bMS ?SERIES|\bMX ?SERIES|\bMR\d|\bMS\d|\bMX\d|\bMG\d|\bZ4|MERAKI|\bISR|\b4[2-4][0-9]0 SERIES|\bASR|'
                   r'CAT8|C8[23]00|C8500|\bIR\d|IR1800|IR8300|\bIE\d|IE[2-9]000|IE9300|SDWAN|SD-WAN|UNX WAN|NCS|1[05][0-9]{2}ACSER|'
                   r'18\d\dACSER|\b200 SER|1100 ETH|900(DSL|E2E)|CA8500|C8500|28\d\dACSER|3[78]00ACSER|\b(1000|1010|1100|1200|2000|220|2520|3100|300|4000|810|890|900) ?SER|'
                   r'ROUTER|SWITCH|GATEWAY|GTWAY|LORA|CISCO.NETWORK|NETWORKING|E3-N-|CNS'),
]
ARCH_RX = [(a, re.compile(rx)) for a, rx in ARCH_RULES]

EA_SUB_RX = re.compile(r'^E3-|\bEA ?3|\bEA3\b|\bELA|ENTERPRISE AGREEMENT|^EA-|\bEA\b')
EA_ARCH_RX = [('networking', re.compile(r'^E3-N|NETWORK|DNA|\bN-')), ('security', re.compile(r'^E3-S|SECUR|\bS-')),
              ('collaboration', re.compile(r'^E3-C|COLLAB|WEBEX|FLEX')), ('datacenter', re.compile(r'^E3-D|DATA ?CENTER|\bDC\b'))]
NET_SUB_RX = re.compile(r'CISCO.NETWORK|NETWORKING.SOLUTION|NETWORKING SUB')


def classify_arch(*parts):
    text = ' '.join(str(p or '') for p in parts).upper()
    for arch, rx in ARCH_RX:
        if rx.search(text):
            return arch
    return 'other'


def _today():
    return datetime.date.today()


def _days(iso):
    if not iso:
        return None
    try:
        return (datetime.date.fromisoformat(iso[:10]) - _today()).days
    except ValueError:
        return None


def setup(db):
    with sqlite3.connect(db) as c:
        c.execute("CREATE TABLE IF NOT EXISTS ea_opportunities (customer TEXT PRIMARY KEY, status TEXT NOT NULL DEFAULT 'Ikke vurderet', note TEXT NOT NULL DEFAULT '', updated TEXT)")


def _load(db):
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        try:
            lines = [dict(r) for r in c.execute(
                "SELECT category,end_customer_gu,end_customer_gu_name,end_customer_id,end_customer_name,product,description,"
                "product_sub_type,service_level,service_sku,item_type,contract_id,instance,serial,status,end_date_iso,"
                "last_date_of_support_iso,quantity,major_minor FROM ccwr_lines WHERE in_latest=1 "
                # v1.20.2: devices and licences are counted on main lines only (as in Cisco's Commercial View). Minor
                # lines are parts of the main line (cables, power supplies, permanent network stack, the term part of a
                # DNA licence …) and would count the same device or licence 2-15 times. Subscriptions keep all lines.
                "AND NOT (category IN ('service','license','uncovered') AND lower(COALESCE(major_minor,'')) LIKE 'minor%' "
                "AND upper(COALESCE(contract_id,'')) NOT LIKE 'SUB%' AND upper(COALESCE(contract_id,'')) NOT LIKE 'SR%')")]
        except sqlite3.OperationalError:
            lines = []
        try:
            subs = {r['sub_id']: dict(r) for r in c.execute('SELECT sub_id,agent,status,notice FROM sub_rows')}
        except sqlite3.OperationalError:
            subs = {}
        pmc = {}
        try:
            latest = c.execute('SELECT MAX(id) FROM pmc_imports').fetchone()[0]
            if latest:
                for r in c.execute('SELECT instance,serial,owner,kam,customer_status,selection FROM pmc_rows WHERE import_id=?', (latest,)):
                    r = blanks.clean_dict(dict(r))   # #252: gemt "-" = tomt felt
                    for k in (('I', (r['instance'] or '').strip().upper()), ('S', (r['serial'] or '').strip().upper())):
                        if k[1]:
                            pmc[k] = (r['owner'] or '', r['kam'] or '', r['customer_status'] or '', r['selection'] or '')
        except sqlite3.OperationalError:
            pass
        nav = navstate.load(c)
        try:
            states = {r['customer']: dict(r) for r in c.execute('SELECT * FROM ea_opportunities')}
        except sqlite3.OperationalError:
            states = {}
        try:
            emps = {}
            for e in c.execute('SELECT display_name,initials,aliases FROM employees WHERE active=1'):
                for t in [e['display_name'], e['initials'], *json.loads(e['aliases'] or '[]')]:
                    if t and t.strip():
                        emps[t.strip().casefold()] = e['display_name']
        except (sqlite3.OperationalError, ValueError):
            emps = {}
    return lines, subs, pmc, states, emps, nav


def _group_key(r):
    gu = (r.get('end_customer_gu') or '').strip()
    if gu:
        return 'GU:' + gu, (r.get('end_customer_gu_name') or '').strip() or (r.get('end_customer_name') or '').strip()
    ec = (r.get('end_customer_id') or '').strip()
    if ec:
        return 'EC:' + ec, (r.get('end_customer_name') or '').strip()
    return 'NAME:' + (r.get('end_customer_name') or '(ukendt)').strip().upper(), (r.get('end_customer_name') or '(ukendt kunde)').strip()


def _blank_arch():
    return {'licenses': 0, 'license_qty': 0, 'license_end_dates': set(), 'license_contracts': set(), 'license_exp_365': 0,
            'devices': 0, 'device_contracts': set(), 'device_end_dates': set(), 'device_exp_365': 0, 'ldos_passed': 0,
            'subscriptions': set(), 'ea_subs': set(), 'ea_end': '', 'products': {}}


def _qs_kam(db):
    try:
        with sqlite3.connect(db) as c:
            return qs.kam_map(c)
    except sqlite3.Error:
        return {}


def analyse(db):
    lines, subs, pmc, states, emps, nav = _load(db)
    qkam = _qs_kam(db)   # #66: KAM fra QS for sikkert matchede linjer
    groups = {}
    for r in lines:
        key, name = _group_key(r)
        g = groups.get(key)
        if g is None:
            g = groups[key] = {'key': key, 'name': name, 'entities': {}, 'arch': {a: _blank_arch() for a in (*ARCHS, 'other')},
                               'eaemb': 0, 'net_subs': set(), 'agents': {}, 'owners': {}, 'kam': {}, 'pmc_matched': 0,
                               'pmc_booked': 0, 'next_end': None, 'contracts': set(), 'optout': 0}
        if name and (not g['name'] or g['name'] == '(ukendt kunde)'):
            g['name'] = name
        # v1.11.9: lines deselected in Navision (PMC Servicetilstand = Fravalgt) do not count towards an EA.
        if navstate.lookup(nav[0], nav[1], r.get('instance'), r.get('serial')) == navstate.FRAVALGT:
            g['optout'] += 1
            continue
        ent = (r.get('end_customer_id') or '') + '|' + (r.get('end_customer_name') or '')
        g['entities'][ent] = g['entities'].get(ent, 0) + 1
        cat = r['category']
        contract_up = (r.get('contract_id') or '').strip().upper()
        if cat == 'service' and (contract_up.startswith('SUB') or contract_up.startswith('SR')):
            # Subscriptions with built-in support also appear in the Services export; count them as subscriptions.
            cat = 'subscription'
        text_parts = (r['product'], r['product_sub_type'], r['description'], r['service_level'])
        arch = classify_arch(*text_parts)
        a = g['arch'][arch]
        end = r.get('end_date_iso') or ''
        d = _days(end)
        contract = (r.get('contract_id') or '').strip()
        if contract:
            g['contracts'].add(contract)
        if d is not None and d >= 0 and (g['next_end'] is None or end < g['next_end']):
            g['next_end'] = end
        level = (r.get('service_level') or '').upper()
        if level == 'EAEMB':
            g['eaemb'] += 1
        prod = (r.get('product') or '').strip()
        if prod:
            a['products'][prod] = a['products'].get(prod, 0) + 1
        if cat == 'license':
            a['licenses'] += 1
            try:
                a['license_qty'] += int(float(r.get('quantity') or 1))
            except ValueError:
                a['license_qty'] += 1
            if end:
                a['license_end_dates'].add(end)
            if contract:
                a['license_contracts'].add(contract)
            if d is not None and 0 <= d <= 365:
                a['license_exp_365'] += 1
        elif cat == 'service':
            a['devices'] += 1
            if contract:
                a['device_contracts'].add(contract)
            if end:
                a['device_end_dates'].add(end)
            if d is not None and 0 <= d <= 365:
                a['device_exp_365'] += 1
            ld = _days(r.get('last_date_of_support_iso'))
            if ld is not None and ld < 0:
                a['ldos_passed'] += 1
            qk = qs.kam_lookup(qkam, r.get('instance'), r.get('serial'), r.get('product'))   # #66: KAM fra QS (sikkert match) vinder
            for k in (('I', (r.get('instance') or '').strip().upper()), ('S', (r.get('serial') or '').strip().upper())):
                if k[1] and k in pmc:
                    owner, kam, cst, sel = pmc[k]
                    g['pmc_matched'] += 1
                    if statuses.is_booked(cst, statuses.is_optout(sel)):   # v1.27.0 (#42): fælles regel
                        g['pmc_booked'] += 1
                    if owner:
                        o = emps.get(owner.strip().casefold(), owner)
                        g['owners'][o] = g['owners'].get(o, 0) + 1
                    kam = qk or kam
                    if kam:
                        g['kam'][kam] = g['kam'].get(kam, 0) + 1
                    break
            else:
                if qk:
                    g['kam'][qk] = g['kam'].get(qk, 0) + 1
        elif cat == 'subscription':
            offer = ' '.join(str(x or '') for x in (r['product'], r['service_level'], r['description'])).upper()
            if EA_SUB_RX.search(offer) and (r.get('status') or '').upper() in ('ACTIVE', 'OVERDUE', 'SIGNED', ''):
                ea_arch = next((ar for ar, rx in EA_ARCH_RX if rx.search(offer)), arch if arch != 'other' else 'networking')
                ea = g['arch'][ea_arch]
                ea['ea_subs'].add(contract)
                if end and end > ea['ea_end']:
                    ea['ea_end'] = end
            elif NET_SUB_RX.search(offer):
                g['net_subs'].add(contract)
            else:
                a['subscriptions'].add(contract)
            sub = subs.get(contract)
            if sub and sub.get('agent'):
                ag = emps.get(sub['agent'].strip().casefold(), sub['agent'])
                g['agents'][ag] = g['agents'].get(ag, 0) + 1
    result = []
    for g in groups.values():
        x = _score(g, states.get(g['key'], {}))
        if g['optout']:
            x['flags'] = list(x.get('flags', [])) + [f"{g['optout']} linjer er fravalgt i Navision og tæller ikke med"]
        x['optout'] = g['optout']
        result.append(x)
    return result


_CACHE = {'key': None, 'rows': None}
_LOCK = threading.Lock()


def _cached(db):
    """Re-analyse only when the database file has changed (any import, edit or status save)."""
    key = (str(db), datetime.date.today().isoformat())
    with sqlite3.connect(db) as c:
        for sql in ("SELECT MAX(id) FROM ccwr_imports", "SELECT MAX(id) FROM pmc_imports", "SELECT MAX(id) FROM sub_imports",
                    "SELECT COUNT(*), SUM(LENGTH(COALESCE(agent,''))) FROM sub_edits",
                    "SELECT COUNT(*), SUM(LENGTH(display_name)+LENGTH(COALESCE(aliases,''))+active) FROM employees",
                    "SELECT COUNT(*) FROM ccwr_lines"):
            try:
                key += tuple(c.execute(sql).fetchone())
            except sqlite3.OperationalError:
                key += (None,)
    with _LOCK:
        if key is not None and _CACHE['key'] == key:
            return _CACHE['rows']
        rows = analyse(db)
        _CACHE['key'], _CACHE['rows'] = key, rows
        return rows


def _states(db):
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        try:
            return {r['customer']: dict(r) for r in c.execute('SELECT * FROM ea_opportunities')}
        except sqlite3.OperationalError:
            return {}


def _with_state(x, states):
    x = dict(x)
    st = states.get(x['key'], {})
    x['status'] = st.get('status', 'Ikke vurderet')
    x['note'] = st.get('note', '')
    x['updated'] = st.get('updated', '')
    return x


def _top(d, n=3):
    return [k for k, _ in sorted(d.items(), key=lambda kv: -kv[1])[:n]]


def _score(g, state):
    archs = {}
    reasons = []
    for arch in ARCHS:
        a = g['arch'][arch]
        has_ea = bool(a['ea_subs'])
        nd = len(a['license_end_dates'])
        nc = len(a['license_contracts'])
        n_subs = len(a['subscriptions'])
        score = 0
        why = []
        if a['licenses'] or n_subs:
            score += min(40, round(40 * a['licenses'] / 200))
            score += min(25, 5 * max(0, nd - 1))
            score += min(15, 3 * max(0, nc - 1))
            score += min(10, 2 * n_subs)
            if a['license_exp_365']:
                score += 10
            score = min(100, score)
            if a['licenses']:
                why.append(f"{a['licenses']} licenslinjer ({a['license_qty']} stk.) på {nd} slutdato{'er' if nd != 1 else ''} og {nc} kontrakt{'er' if nc != 1 else ''}")
            if n_subs:
                why.append(f"{n_subs} subscription{'s' if n_subs != 1 else ''} uden for EA")
            if a['license_exp_365']:
                why.append(f"{a['license_exp_365']} licenslinjer udløber inden for 12 mdr.")
        archs[arch] = {'label': ARCH_LABEL[arch], 'score': score, 'has_ea': has_ea, 'ea_end': a['ea_end'],
                       'ea_subs': sorted(x for x in a['ea_subs'] if x), 'licenses': a['licenses'], 'license_qty': a['license_qty'],
                       'license_end_dates': nd, 'license_contracts': nc, 'license_exp_365': a['license_exp_365'],
                       'devices': a['devices'], 'device_contracts': len(a['device_contracts']), 'ldos_passed': a['ldos_passed'],
                       'subscriptions': n_subs, 'top_products': _top(a['products']), 'reasons': why}
    # Services EA: support on the whole installed base
    devices = sum(g['arch'][x]['devices'] for x in (*ARCHS, 'other'))
    dev_contracts = set().union(*(g['arch'][x]['device_contracts'] for x in (*ARCHS, 'other')))
    dev_dates = set().union(*(g['arch'][x]['device_end_dates'] for x in (*ARCHS, 'other')))
    dev_exp = sum(g['arch'][x]['device_exp_365'] for x in (*ARCHS, 'other'))
    ldos = sum(g['arch'][x]['ldos_passed'] for x in (*ARCHS, 'other'))
    has_seaa = devices > 0 and g['eaemb'] >= 0.5 * devices
    s_score = 0
    s_why = []
    if devices:
        s_score += min(40, round(40 * devices / 1000))
        s_score += min(25, 2 * max(0, len(dev_contracts) - 1))
        s_score += min(20, 2 * max(0, len(dev_dates) - 1))
        if dev_exp >= 0.1 * devices:
            s_score += 15
        s_score = min(100, s_score)
        s_why.append(f"{devices} enheder/linjer med service på {len(dev_contracts)} kontrakter og {len(dev_dates)} slutdatoer")
        if dev_exp:
            s_why.append(f"{dev_exp} udløber inden for 12 mdr.")
        if g['eaemb']:
            s_why.append(f"{g['eaemb']} linjer har allerede EA-indlejret support (EAEMB)")
    ldos_share = round(100 * ldos / devices) if devices else 0
    services = {'score': 0 if has_seaa else s_score, 'raw_score': s_score, 'has_ea': has_seaa, 'devices': devices,
                'contracts': len(dev_contracts), 'end_dates': len(dev_dates), 'exp_365': dev_exp, 'eaemb': g['eaemb'],
                'ldos_passed': ldos, 'ldos_share': ldos_share, 'reasons': s_why}
    flags = []
    if any(archs[x]['has_ea'] for x in ARCHS):
        flags.append('Har EA: ' + ', '.join(f"{archs[x]['label']} (til {archs[x]['ea_end'] or '?'})" for x in ARCHS if archs[x]['has_ea']))
    if g['net_subs']:
        flags.append(f"{len(g['net_subs'])} Cisco Networking Subscription(s)")
    if ldos_share >= 30:
        flags.append(f"{ldos_share} % af enhederne har passeret Last Date of Support – overvej tech refresh før Services EA")
    if has_seaa:
        flags.append('Størstedelen af den installerede base har allerede EA-support (EAEMB)')
    entities = sorted(({'id': k.split('|', 1)[0], 'name': k.split('|', 1)[1], 'lines': v} for k, v in g['entities'].items()), key=lambda e: -e['lines'])
    return {'key': g['key'], 'customer': g['name'], 'entities': len(entities), 'entity_list': entities[:50],
            'archs': archs, 'services': services, 'flags': flags,
            'next_end': g['next_end'] or '', 'contracts': len(g['contracts']),
            'agents': _top(g['agents']), 'owners': _top(g['owners']), 'kam': _top(g['kam']),
            'pmc_matched': g['pmc_matched'], 'pmc_booked': g['pmc_booked'],
            'status': state.get('status', 'Ikke vurderet'), 'note': state.get('note', ''), 'updated': state.get('updated', '')}


def _int(v, default):
    try:
        return max(0, int(v))
    except (TypeError, ValueError):
        return default


def opportunities(db, args):
    types = [t for t in str(args.get('types', 'networking,security,collaboration,services')).split(',') if t in (*ARCHS, 'services')]
    min_lic = _int(args.get('min_licenses'), 25)
    min_dev = _int(args.get('min_devices'), 50)
    q = str(args.get('q', '')).strip().casefold()
    owner = str(args.get('owner', '')).strip()
    status = str(args.get('status', '')).strip()
    ea_filter = str(args.get('ea', ''))  # '', 'none', 'has'
    window = _int(args.get('window'), 0)  # only customers with a renewal within N days (0 = all)
    states = _states(db)
    rows = [_with_state(x, states) for x in _cached(db)]
    out = []
    people = set()
    by_type = {ARCH_LABEL[t] + ' EA': 0 for t in ARCHS}
    by_type['Services EA'] = 0
    with_ea_filtered = 0
    for x in rows:
        people.update(x['agents'] + x['owners'])
        all_relevant = {}
        for t in (*ARCHS, 'services'):
            if t == 'services':
                s = x['services']
                if s['devices'] >= min_dev and not s['has_ea']:
                    all_relevant['services'] = ('Services EA', s['score'])
            else:
                a = x['archs'][t]
                if not a['has_ea'] and (a['licenses'] >= min_lic or a['subscriptions'] >= 3):
                    all_relevant[t] = (a['label'] + ' EA', a['score'])
        relevant = [all_relevant[t] for t in types if t in all_relevant]
        has_ea = any(x['archs'][t]['has_ea'] for t in ARCHS) or x['services']['has_ea']
        # Counts for the clickable cards: independent of the selected EA types and the with/without-EA filter,
        # but respecting search, owner, status, renewal window and thresholds.
        base_ok = not (q and q not in (x['customer'] + ' ' + ' '.join(e['name'] for e in x['entity_list'])).casefold())
        base_ok = base_ok and not (owner and owner not in x['agents'] + x['owners']) and not (status and x['status'] != status)
        if base_ok and window:
            dd = _days(x['next_end'])
            base_ok = dd is not None and dd <= window
        if base_ok:
            for label, _ in all_relevant.values():
                by_type[label] += 1
            if has_ea:
                with_ea_filtered += 1
        if ea_filter == 'none' and has_ea:
            continue
        if ea_filter == 'has' and not has_ea:
            continue
        if not relevant and ea_filter != 'has':
            continue
        if q and q not in (x['customer'] + ' ' + ' '.join(e['name'] for e in x['entity_list'])).casefold():
            continue
        if owner and owner not in x['agents'] + x['owners']:
            continue
        if status and x['status'] != status:
            continue
        if window:
            d = _days(x['next_end'])
            if d is None or d > window:
                continue
        x['candidates'] = [{'type': t, 'score': s} for t, s in sorted(relevant, key=lambda r: -r[1])]
        x['best'] = max([s for _, s in relevant], default=0)
        out.append(x)
    out.sort(key=lambda x: (-x['best'], x['next_end'] or '9999', x['customer']))
    try:
        offset = max(0, int(args.get('offset', 0) or 0))
    except ValueError:
        offset = 0
    total_customers = len(rows)
    summary = {'customers_analysed': total_customers, 'candidates': len(out),
               'with_ea': with_ea_filtered, 'by_type': by_type}
    return {'customers': out[offset:offset + colfilter.page_limit(args, 40)], 'total': len(out), 'offset': offset, 'summary': summary,
            'people': sorted(p for p in people if p), 'statuses': STATUSES, 'min_licenses': min_lic, 'min_devices': min_dev,
            'has_data': bool(rows),
            'disclaimer': 'Indikative scorer ud fra CCW-R, Subscriptions og PMC. Ikke en afgørelse om Cisco EA-kvalifikation: '
                          'minimumsbeløb, suite-dækning og programregler skal bekræftes med Cisco.'}


def customer_detail(db, key):
    key = str(key or '')
    for x in _cached(db):
        if x['key'] == key:
            return _with_state(x, _states(db))
    raise ValueError('Kunden blev ikke fundet')


def update(db, key, status, note):
    key = str(key or '')
    if not key or len(key) > 200:
        raise ValueError('Ugyldig kunde')
    if status not in STATUSES:
        raise ValueError('Ugyldig EA-status')
    if len(note) > 3000:
        raise ValueError('Noten er for lang')
    with sqlite3.connect(db) as c:
        c.execute('INSERT INTO ea_opportunities(customer,status,note,updated) VALUES(?,?,?,?) ON CONFLICT(customer) DO UPDATE SET '
                  'status=excluded.status,note=excluded.note,updated=excluded.updated',
                  (key, status, note, datetime.datetime.now().isoformat(timespec='seconds')))
    return {'ok': True}


def export_xlsx(db, args):
    import xlsxwriter
    args = dict(args)
    args['offset'] = 0
    data = opportunities(db, args)
    rows = data['customers']
    if data['total'] > len(rows):
        rows = []
        off = 0
        while off < data['total']:
            args['offset'] = off
            rows += opportunities(db, args)['customers']
            off += 40
    out = io.BytesIO()
    import atea_style as A
    wb = A.workbook(out)  # v1.14.1: Arial + Atea-farver
    ws = wb.add_worksheet('EA-kandidater')
    head = wb.add_format({'bold': True, 'font_name': A.EXCEL_FONT, 'font_color': A.WHITE, 'bg_color': A.GREY_500, 'text_wrap': True, 'valign': 'top', 'bottom': 1, 'bottom_color': A.GREY_200})
    wrap = wb.add_format({'font_name': A.EXCEL_FONT, 'font_color': A.GREY_800, 'text_wrap': True, 'valign': 'top'})
    cols = ['Koncern', 'Cisco GU / ID', 'Selskaber', 'Bedste mulighed', 'Score', 'Networking', 'Security', 'Collaboration',
            'Data Center', 'Services EA', 'Har EA', 'Næste udløb', 'Kontrakter', 'Licenslinjer', 'Enheder med service',
            'LDoS passeret %', 'Agent / ansvarlig', 'KAM', 'Begrundelse', 'Status', 'Note']
    for i, c in enumerate(cols):
        ws.write(0, i, c, head)
    for r, x in enumerate(rows, 1):
        a = x['archs']
        reasons = []
        for t in ARCHS:
            if a[t]['reasons']:
                reasons.append(a[t]['label'] + ': ' + '; '.join(a[t]['reasons']))
        if x['services']['reasons']:
            reasons.append('Services: ' + '; '.join(x['services']['reasons']))
        reasons += x['flags']
        vals = [x['customer'], x['key'].split(':', 1)[1], x['entities'], x['candidates'][0]['type'] if x['candidates'] else '',
                x['best'], a['networking']['score'], a['security']['score'], a['collaboration']['score'], a['datacenter']['score'],
                x['services']['score'], ', '.join(a[t]['label'] for t in ARCHS if a[t]['has_ea']) + (' + Services (EAEMB)' if x['services']['has_ea'] else ''),
                x['next_end'], x['contracts'], sum(a[t]['licenses'] for t in ARCHS), x['services']['devices'],
                x['services']['ldos_share'], ', '.join(x['agents'] + [o for o in x['owners'] if o not in x['agents']]),
                ', '.join(x['kam']), '\n'.join(reasons), x['status'], x['note']]
        for i, v in enumerate(vals):
            ws.write(r, i, v, wrap if i in (18, 20) else None)
    ws.set_column(0, 0, 32)
    ws.set_column(1, 17, 13)
    ws.set_column(18, 18, 80)
    ws.set_column(19, 20, 24)
    ws.freeze_panes(1, 1)
    ws.autofilter(0, 0, max(1, len(rows)), len(cols) - 1)
    note = wb.add_worksheet('Forklaring')
    note.write(0, 0, data['disclaimer'])
    note.write(2, 0, 'Score 0–100 pr. arkitektur: volumen af licenser (op til 40), antal slutdatoer (25), antal kontrakter (15), subscriptions uden for EA (10), udløb inden 12 mdr. (10).')
    note.write(3, 0, 'Services EA: antal enheder med service (40), antal kontrakter (25), antal slutdatoer (20), mindst 10 % udløber inden 12 mdr. (15).')
    note.set_column(0, 0, 140)
    wb.close()
    return out.getvalue()
