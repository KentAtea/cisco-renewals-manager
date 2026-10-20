"""Afstemningsrapport PMC <-> Cisco (v1.18.0). Read-only – changes nothing.

Answers the questions the new Fornyelsesoverblik depends on, with the team's own data:
  * How do the Cisco lines (Service + Licenser, latest export) fall under the agreed rules?
    Under EA · Fravalgt i Navision · Opsagt (CANCELLED) · Last Date of Support passeret · Historik (udløbet > 12 mdr.)
    · Udløbet ≤ 12 mdr. (kan vindes tilbage) · Aktiv/kommende · Uden slutdato
  * How many of the lines that count can be found in the PMC sheet (instance number, then serial number)?
  * For lines not in PMC: can a responsible person be found (same Cisco customer account -> same koncern ->
    Kundekartotek)?
  * PMC rows that cannot be found in any Cisco export.
Only counts are returned – no customer names – so the numbers can be shared.
"""
import collections
import datetime
import sqlite3

import eastate
import history
import navstate

CATS = ('service', 'license')
ORDER = ['ea', 'optout', 'cancelled', 'ldos', 'history', 'expired', 'active', 'later', 'nodate']
LABELS = {'ea': 'Under EA', 'optout': 'Fravalgt i Navision', 'cancelled': 'Opsagt (CANCELLED)',
          'ldos': 'Last Date of Support passeret (tech refresh)', 'history': 'Historik – udløbet for mere end 12 mdr. siden',
          'expired': 'PYRR – udløbet de seneste 12 mdr., kan vindes tilbage', 'active': 'FYRR – udløber de næste 12 mdr.',
          'later': 'Senere – udløber om mere end 12 mdr.', 'nodate': 'Uden slutdato'}
# v1.20.0 (beslutning 13): only FYRR (next 12 months) and PYRR (last 12 months) count – the same window as the PMC sheet.
COUNTS = {'expired', 'active'}


def _n(v):
    return history._norm(v)


def classify(line, ea, nav, today):
    if eastate.lookup(ea[0], ea[1], line['instance'], line['serial'], line['service_level']):
        return 'ea'
    if navstate.lookup(nav[0], nav[1], line['instance'], line['serial']) == navstate.FRAVALGT:
        return 'optout'
    if str(line['status'] or '').strip().upper() in ('CANCELLED', 'CANCELED'):
        return 'cancelled'
    ldos = str(line['last_date_of_support_iso'] or '')
    if ldos and ldos < today.isoformat():
        return 'ldos'
    end = str(line['end_date_iso'] or '')
    if not end:
        return 'nodate'
    if end < (today - datetime.timedelta(days=365)).isoformat():
        return 'history'
    if end < today.isoformat():
        return 'expired'
    if end > (today + datetime.timedelta(days=365)).isoformat():
        return 'later'
    return 'active'


def _majority(counter):
    return counter.most_common(1)[0][0] if counter else ''


def report(db, canon=lambda v: str(v or '').strip()):
    today = datetime.date.today()
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        ea = eastate.load(c)
        nav = navstate.load(c)
        try:
            latest = c.execute('SELECT id,filename,imported FROM pmc_imports ORDER BY id DESC LIMIT 1').fetchone()
        except sqlite3.OperationalError:
            latest = None
        pmc = [dict(r) for r in c.execute('SELECT instance,serial,owner FROM pmc_rows WHERE import_id=?', (latest['id'],))] if latest else []
        try:
            lines = [dict(r) for r in c.execute(
                'SELECT category,instance,serial,parent_instance,parent_serial,major_minor,status,service_level,end_date_iso,'
                'last_date_of_support_iso,end_customer_id,end_customer_gu FROM ccwr_lines WHERE in_latest=1 AND category IN (?,?)', CATS)]
            all_keys = c.execute('SELECT instance,serial FROM ccwr_lines').fetchall()
        except sqlite3.OperationalError:
            lines, all_keys = [], []
        try:
            groups = {r[0]: r[1] for r in c.execute("SELECT key,owner FROM cust_groups WHERE owner<>''")}
        except sqlite3.OperationalError:
            groups = {}
        imports = {}
        for cat in CATS:
            try:
                row = c.execute('SELECT imported FROM ccwr_imports WHERE counts LIKE ? ORDER BY id DESC LIMIT 1', (f'%"{cat}"%',)).fetchone()
            except sqlite3.OperationalError:
                row = None
            imports[cat] = row[0][:16] if row else ''

    p_inst, p_ser = {}, {}
    for r in pmc:
        o = canon(r['owner'])
        for d, k in ((p_inst, _n(r['instance'])), (p_ser, _n(r['serial']))):
            if k:
                d.setdefault(k, o)

    def match(line):
        i, s = _n(line['instance']), _n(line['serial'])
        if i and i in p_inst:
            return 'instance', p_inst[i]
        if s and s in p_ser:
            return 'serial', p_ser[s]
        return '', ''

    # 1) rules
    rules = {cat: collections.Counter() for cat in CATS}
    counting = []
    for ln in lines:
        k = classify(ln, ea, nav, today)
        rules[ln['category']][k] += 1
        if k in COUNTS:
            counting.append(ln)

    # 2) matching (lines that count) + owner maps from matched lines
    m = {cat: collections.Counter() for cat in CATS}
    by_acc, by_gu = collections.defaultdict(collections.Counter), collections.defaultdict(collections.Counter)
    unmatched = []
    for ln in counting:
        how, owner = match(ln)
        minor = str(ln['major_minor'] or '').strip().casefold().startswith('minor')
        m[ln['category']][(how or 'none') + ('_minor' if minor else '')] += 1
        if how:
            if owner:
                if ln['end_customer_id']:
                    by_acc[str(ln['end_customer_id'])][owner] += 1
                if ln['end_customer_gu']:
                    by_gu[str(ln['end_customer_gu'])][owner] += 1
        else:
            unmatched.append((ln, minor))

    # 3) owner for lines not in PMC
    own = collections.Counter()
    parent_in_pmc = 0
    for ln, minor in unmatched:
        if minor and ((_n(ln['parent_instance']) in p_inst) or (_n(ln['parent_serial']) and _n(ln['parent_serial']) in p_ser)):
            parent_in_pmc += 1
        acc, gu = str(ln['end_customer_id'] or ''), str(ln['end_customer_gu'] or '')
        if acc and by_acc.get(acc):
            own['account'] += 1
        elif gu and by_gu.get(gu):
            own['koncern'] += 1
        elif (gu and groups.get('GU:' + gu)) or (acc and groups.get('EC:' + acc)):
            own['kartotek'] += 1
        else:
            own['none'] += 1
    split = sum(1 for d in list(by_acc.values()) if len(d) > 1)

    # 4) PMC rows not found in any Cisco export (all categories, also older exports)
    c_inst = {_n(i) for i, _ in all_keys if _n(i)}
    c_ser = {_n(s) for _, s in all_keys if _n(s)}
    pmc_found = pmc_nokey = 0
    for r in pmc:
        i, s = _n(r['instance']), _n(r['serial'])
        if not i and not s:
            pmc_nokey += 1
        elif (i and i in c_inst) or (s and s in c_ser):
            pmc_found += 1

    def cat_block(cat):
        mc = m[cat]
        total = sum(mc.values())
        found = sum(v for k, v in mc.items() if not k.startswith('none'))
        return {'lines': sum(rules[cat].values()), 'imported': imports[cat],
                'rules': [{'key': k, 'label': LABELS[k], 'n': rules[cat][k], 'counts': k in COUNTS} for k in ORDER],
                'counting': total, 'found': found, 'pct': round(100 * found / total, 1) if total else None,
                'by_instance': mc['instance'] + mc['instance_minor'], 'by_serial': mc['serial'] + mc['serial_minor'],
                'missing_major': mc['none'], 'missing_minor': mc['none_minor']}

    return {
        'generated': datetime.datetime.now().isoformat(timespec='minutes'),
        'pmc': {'file': latest['filename'] if latest else '', 'imported': (latest['imported'] or '')[:16] if latest else '',
                'rows': len(pmc), 'found_in_cisco': pmc_found, 'no_key': pmc_nokey, 'not_found': len(pmc) - pmc_found - pmc_nokey},
        'categories': {cat: cat_block(cat) for cat in CATS},
        'missing': {'total': len(unmatched), 'minor_with_parent_in_pmc': parent_in_pmc,
                    'owner': {'account': own['account'], 'koncern': own['koncern'], 'kartotek': own['kartotek'], 'none': own['none']},
                    'accounts_with_several_owners': split},
        'history': history.summary(db, 3),
    }


def as_text(r):
    """Plain-text summary (numbers only) to copy into a mail or chat."""
    out = [f"Afstemning PMC ↔ Cisco · {r['generated'].replace('T', ' ')}",
           f"PMC-ark: {r['pmc']['rows']} rækker · fundet i Cisco {r['pmc']['found_in_cisco']} · ikke fundet {r['pmc']['not_found']} · uden instans/serie {r['pmc']['no_key']}"]
    for cat, b in r['categories'].items():
        out.append(f"\nCisco {'Service' if cat == 'service' else 'Licenser'}: {b['lines']} linjer (eksport {b['imported'] or '–'})")
        for x in b['rules']:
            out.append(f"  {'*' if x['counts'] else ' '} {x['label']}: {x['n']}")
        out.append(f"  Tæller med (*): {b['counting']} · fundet i PMC {b['found']} ({str(b['pct']).replace('.', ',') if b['pct'] is not None else '–'} %) "
                   f"[instans {b['by_instance']}, serie {b['by_serial']}] · mangler i PMC: {b['missing_major']} major + {b['missing_minor']} minor")
    mi = r['missing']
    out.append(f"\nMangler i PMC i alt: {mi['total']} (heraf minor-linjer under en enhed, der er i PMC: {mi['minor_with_parent_in_pmc']})")
    o = mi['owner']
    out.append(f"  Ansvarlig kan findes via samme konto {o['account']} · samme koncern {o['koncern']} · kundekartotek {o['kartotek']} · ingen {o['none']}")
    out.append(f"  Konti med flere ansvarlige i PMC: {mi['accounts_with_several_owners']}")
    h = r['history']
    out.append(f"\nCisco-historik: {h['total']} registrerede ændringer")
    for i in h['imports']:
        ch = i['changes']
        out.append(f"  {i['imported'][:16].replace('T', ' ')} · slutdato flyttet frem {i['end_forward']} · status ændret {ch.get('status', 0)} · "
                   f"ny {ch.get('new', 0)} · forsvundet {ch.get('gone', 0)}")
    return '\n'.join(out)
