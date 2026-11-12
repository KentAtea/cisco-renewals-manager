"""Afstemningsrapport PMC <-> Cisco (v1.18.0, v1.20.0: same rules as Fornyelsesoverblikket). Read-only for user data.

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
import re
import sqlite3

import eastate
import history
import navstate

CATS = ('service', 'license')
ORDER = ['takeover', 'ea', 'viasub', 'optout', 'cancelled', 'ldos', 'history', 'expired', 'pyrr_booked', 'pyrr_lost', 'active', 'later', 'nodate']
LABELS = {'takeover': 'Takeover-mulighed', 'ea': 'Under EA', 'viasub': 'Fornyes via subscription', 'optout': 'Fravalgt i Navision', 'cancelled': 'Opsagt (CANCELLED)',
          'ldos': 'Last Date of Support passeret (tech refresh)', 'history': 'Historik – udløbet for mere end 12 mdr. siden',
          'expired': 'PYRR – udløbet de seneste 12 mdr., kan vindes tilbage',
          'pyrr_booked': 'PYRR – udløbet de seneste 12 mdr., allerede booket (ikke åben)',
          'pyrr_lost': 'PYRR – udløbet de seneste 12 mdr., fravalgt (ikke åben)', 'active': 'FYRR – udløber de næste 12 mdr.',
          'later': 'Senere – udløber om mere end 12 mdr.', 'nodate': 'Uden slutdato'}
# v1.20.0 (beslutning 13): only FYRR (next 12 months) and PYRR (last 12 months) count – the same window as the PMC sheet.
COUNTS = {'expired', 'active'}


# #258 (ejerens beslutning 4 på #255 og tillægget om L0SPT 08-11-2026): linjer, som Cisco selv har markeret "Do Not Renew",
# fordi de fornyes på anden vis, er ikke en almindelig fornyelse. De genkendes KUN på Ciscos egen tekst i "Reason for
# ineligibility" (ingen gæt) – og L0SPT-rækker på Ciscos felt "Related Subscription ID". Reglen gælder pr. linje: en anden
# kontrakt på samme enhed (fx en separat hardwarekontrakt) tæller som før. Kendte tekster og varianter: tests/dnr_258_test.py.
DNR_RX = re.compile(r'do\s*-?\s*not\s*-?\s*renew', re.I)
DNR_SBP_RX = re.compile(r'\bSBP\b', re.I)
DNR_EA_RX = re.compile(r'CXEA|enterprise\s*agreement|\bEA\b', re.I)
SUB_ID_RX = re.compile(r'\b(sub[-_]?\d{3,})\b', re.I)
VIA_SUB_LEVELS = ('L0SPT',)   # serviceniveauer, hvor Related Subscription ID betyder "fornyes via subscription"


# #261 (ejerens beslutning 5 på #255 og klargøringen 12-11-2026): en række er en takeover-mulighed, når Ciscos felt
# "Potential Takeover" = Yes. Intet gæt ud fra kunde-ID'ets form. Takeover-rækker er muligheder, ikke Ateas fornyelser: de
# tæller aldrig (reglen 'takeover' står hverken i COUNTS eller period_status.LINE_RULES), og deres maskerede kunde-ID/GU bruges
# aldrig til ansvarlig, kontoplacering, #229-kontoregler, aftaleplacering (E4) eller kundeportalen. Reglen står kun her.
TAKEOVER_VALUES = ('yes', 'y', 'true', '1', 'ja')
TAKEOVER_RULE = 'takeover'
# Samme regel i SQL for Ciscos rækker (ccwr_lines.raw): sand for en takeover-række.
TAKEOVER_SQL = ("lower(trim(COALESCE(json_extract(raw,'$.\"Potential Takeover\"'),''))) IN ("
                + ','.join(f"'{v}'" for v in TAKEOVER_VALUES) + ')')
NOT_TAKEOVER_SQL = f'NOT ({TAKEOVER_SQL})'


def is_takeover(value):
    """#261: Ciscos "Potential Takeover"-værdi betyder ja."""
    return str(value or '').strip().casefold() in TAKEOVER_VALUES


def inelig_kind(text):
    """#258: 'ea' (Do Not Renew – flyttet til EA, fx CXEA-TOV), 'sbp' (Do Not Renew – SBP, brug Subscription ID Sub…) eller ''."""
    t = str(text or '')
    if not DNR_RX.search(t):
        return ''
    if DNR_SBP_RX.search(t):
        return 'sbp'
    if DNR_EA_RX.search(t):
        return 'ea'
    return ''


def sub_ids(text):
    """Sub-ID'erne i Ciscos tekst, i rækkefølge og uden gentagelser (som de står, fx 'Sub0012345')."""
    out = []
    for m in SUB_ID_RX.findall(str(text or '')):
        if m.casefold() not in (x.casefold() for x in out):
            out.append(m)
    return out


def via_sub(line):
    """#258: Sub-ID'erne (kommasepareret) for en linje, der fornyes via en subscription – ellers ''. En SBP-tekst uden læseligt
    Sub-ID giver '-' (genkendt, Sub-ID mangler). L0SPT kræver Related Subscription ID; uden det er linjen uændret."""
    text = _get(line, 'inelig')
    if inelig_kind(text) == 'sbp':
        return ','.join(sub_ids(text)) or '-'
    rel = str(_get(line, 'related_sub') or '').strip()
    if rel in ('-', '--', '–') or rel.upper() == 'N/A':
        rel = ''
    if rel and str(_get(line, 'service_level') or '').strip().upper() in VIA_SUB_LEVELS:
        return rel
    return ''


def _get(line, k):
    try:
        return line[k]
    except (KeyError, IndexError):
        return ''


def _n(v):
    return history._norm(v)


def classify(line, ea, nav, today):
    if is_takeover(_get(line, 'takeover')):   # #261: takeover-mulighed – før alt andet (ingen af reglerne nedenfor gælder Atea)
        return TAKEOVER_RULE
    if eastate.lookup(ea[0], ea[1], line['instance'], line['serial'], line['service_level']):
        return 'ea'
    kind = inelig_kind(_get(line, 'inelig'))   # #258: Ciscos egen "Do Not Renew"-markering på netop denne linje
    if kind == 'ea':
        return 'ea'
    if via_sub(line):
        return 'viasub'
    if navstate.lookup_line(nav, _get(line, 'line_key'), line['instance'], line['serial']) == navstate.FRAVALGT:   # #257: pr. linje
        return 'optout'
    if str(line['status'] or '').strip().upper() in ('CANCELLED', 'CANCELED'):
        return 'cancelled'
    ldos = str(line['last_date_of_support_iso'] or '')
    if ldos and ldos < today.isoformat():
        return 'ldos'
    end = str(line['end_date_iso'] or '')
    if not end:
        return 'nodate'
    # v1.20.0: 12 kalendermåneder frem og tilbage (ikke 365 dage). Begge grænsedatoer er med i vinduet.
    if end < add_months(today, -12).isoformat():
        return 'history'
    if end < today.isoformat():
        return 'expired'
    if end > add_months(today, 12).isoformat():
        return 'later'
    return 'active'


def add_months(d, n):
    """Same day n calendar months away; clamped to the last day of the month (29-02-2024 + 12 -> 28-02-2025)."""
    m = d.month - 1 + n
    y, m = d.year + m // 12, m % 12 + 1
    last = (datetime.date(y + (m == 12), m % 12 + 1, 1) - datetime.timedelta(days=1)).day
    return datetime.date(y, m, min(d.day, last))


def _majority(counter):
    return counter.most_common(1)[0][0] if counter else ''


def report(db, canon=None):
    """v1.20.0: the numbers come from the same combined table as Fornyelsesoverblikket (renewal_rows), so the
    rules for FYRR/PYRR, minor-linjer and bookede PYRR-linjer are exactly the same in the overview, the report
    and the export. canon is kept for compatibility (the overview already maps initials to employees)."""
    import renewal  # lazy: renewal imports recon
    renewal.rebuild(db)
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        try:
            latest = c.execute('SELECT id,filename,imported FROM pmc_imports ORDER BY id DESC LIMIT 1').fetchone()
        except sqlite3.OperationalError:
            latest = None
        pmc = [dict(r) for r in c.execute('SELECT instance,serial FROM pmc_rows WHERE import_id=?', (latest['id'],))] if latest else []
        try:
            all_keys = c.execute('SELECT instance,serial FROM ccwr_lines').fetchall()
        except sqlite3.OperationalError:
            all_keys = []
        imports = {}
        for cat in CATS:
            try:
                row = c.execute('SELECT imported FROM ccwr_imports WHERE counts LIKE ? ORDER BY id DESC LIMIT 1', (f'%"{cat}"%',)).fetchone()
            except sqlite3.OperationalError:
                row = None
            imports[cat] = row[0][:16] if row else ''
        rows = [dict(r) for r in c.execute("SELECT category,rule,counts,minor,in_pmc,instance,parent_instance,owner,owner_src,customer_id "
                                           "FROM renewal_rows WHERE src='cisco'")]
        # v1.20.2: the overview only keeps the minor lines under main lines that count; all minor lines are counted here.
        try:
            minor_all = dict(c.execute("SELECT category,COUNT(*) FROM ccwr_lines WHERE in_latest=1 AND category IN ('service','license') "
                                       "AND lower(COALESCE(major_minor,'')) LIKE 'minor%' GROUP BY category").fetchall())
        except sqlite3.OperationalError:
            minor_all = {}

    majors_in_pmc = {_n(r['instance']) for r in rows if not r['minor'] and r['in_pmc'] and _n(r['instance'])}
    rules = {cat: collections.Counter() for cat in CATS}
    minors = {cat: collections.Counter() for cat in CATS}
    m = {cat: collections.Counter() for cat in CATS}
    own = collections.Counter()
    parent_in_pmc = 0
    missing_total = 0
    for r in rows:
        cat = r['category']
        if cat not in rules:
            continue
        if r['minor']:
            # beslutning 14: minor-linjer tæller ikke som egne fornyelser – de vises for sig
            minors[cat][r['rule']] += 1
            if not r['in_pmc']:  # v1.20.2: kept minors follow their main line, not their own date
                m[cat]['none_minor'] += 1
                missing_total += 1
                if _n(r['parent_instance']) in majors_in_pmc:
                    parent_in_pmc += 1
            continue
        rules[cat][r['rule']] += 1
        if not r['counts']:
            continue
        m[cat][r['in_pmc'] or 'none'] += 1
        if not r['in_pmc']:
            missing_total += 1
            own[{'Sat manuelt': 'manual',   # #229: kundens manuelle ansvarlig
                 'Samme Cisco-konto': 'account', 'Samme debitor': 'kunde', 'Samme Navision-koncern': 'koncern',   # #295 (E5)
                 'Kundekartotek': 'kartotek'}.get(r['owner_src'], 'none')] += 1
    by_acc = collections.defaultdict(set)
    for r in rows:
        if r['owner_src'] == 'PMC' and r['owner'] and r['customer_id'] and r['rule'] != TAKEOVER_RULE:   # #261
            by_acc[r['customer_id']].add(r['owner'])
    split = sum(1 for v in by_acc.values() if len(v) > 1)

    # PMC rows not found in any Cisco export (all categories, also older exports)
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
        total = mc['instance'] + mc['serial'] + mc['none']
        found = mc['instance'] + mc['serial']
        return {'lines': sum(rules[cat].values()), 'minor_lines': minor_all.get(cat, 0), 'imported': imports[cat],
                'rules': [{'key': k, 'label': LABELS[k], 'n': rules[cat][k], 'counts': k in COUNTS} for k in ORDER],
                'minor_in_window': sum(minors[cat].values()),  # minor lines under main lines that count
                'counting': total, 'found': found, 'pct': round(100 * found / total, 1) if total else None,
                'by_instance': mc['instance'], 'by_serial': mc['serial'],
                'missing_major': mc['none'], 'missing_minor': mc['none_minor']}

    return {
        'generated': datetime.datetime.now().isoformat(timespec='minutes'),
        'pmc': {'file': latest['filename'] if latest else '', 'imported': (latest['imported'] or '')[:16] if latest else '',
                'rows': len(pmc), 'found_in_cisco': pmc_found, 'no_key': pmc_nokey, 'not_found': len(pmc) - pmc_found - pmc_nokey},
        'categories': {cat: cat_block(cat) for cat in CATS},
        'missing': {'total': missing_total, 'minor_with_parent_in_pmc': parent_in_pmc,
                    'owner': {'manual': own['manual'], 'account': own['account'], 'kunde': own['kunde'], 'koncern': own['koncern'], 'kartotek': own['kartotek'], 'none': own['none']},
                    'accounts_with_several_owners': split},
        'history': history.summary(db, 3),
    }


def as_text(r):
    """Plain-text summary (numbers only) to copy into a mail or chat."""
    out = [f"Afstemning PMC ↔ Cisco · {r['generated'].replace('T', ' ')}",
           f"PMC-ark: {r['pmc']['rows']} rækker · fundet i Cisco {r['pmc']['found_in_cisco']} · ikke fundet {r['pmc']['not_found']} · uden instans/serie {r['pmc']['no_key']}"]
    for cat, b in r['categories'].items():
        out.append(f"\nCisco {'Service' if cat == 'service' else 'Licenser'}: {b['lines']} hovedlinjer + {b.get('minor_lines', 0)} minor-linjer (eksport {b['imported'] or '–'})")
        for x in b['rules']:
            out.append(f"  {'*' if x['counts'] else ' '} {x['label']}: {x['n']}")
        out.append(f"  Tæller med (*): {b['counting']} · fundet i PMC {b['found']} ({str(b['pct']).replace('.', ',') if b['pct'] is not None else '–'} %) "
                   f"[instans {b['by_instance']}, serie {b['by_serial']}] · mangler i PMC: {b['missing_major']} major + {b['missing_minor']} minor")
        out.append(f"  Minor-linjer under linjer der tæller med (tæller ikke selv, vises under hovedenheden): {b.get('minor_in_window', 0)}")
    mi = r['missing']
    out.append(f"\nMangler i PMC i alt: {mi['total']} (heraf minor-linjer under en enhed, der er i PMC: {mi['minor_with_parent_in_pmc']})")
    o = mi['owner']
    out.append(f"  Ansvarlig kan findes via samme konto {o['account']} · samme kunde (andre Cisco-konti) {o.get('kunde', 0)} · samme koncern {o['koncern']} · kundekartotek {o['kartotek']} · ingen {o['none']}")
    out.append(f"  Konti med flere ansvarlige i PMC: {mi['accounts_with_several_owners']}")
    h = r['history']
    out.append(f"\nCisco-historik: {h['total']} registrerede ændringer" + (f" (+ {h.get('minor_total', 0)} nye/forsvundne minor-linjer, kun antal)" if h.get('minor_total') else ''))
    for i in h['imports']:
        ch = i['changes']
        out.append(f"  {i['imported'][:16].replace('T', ' ')} · slutdato flyttet frem {i['end_forward']} · status ændret {ch.get('status', 0)} · "
                   f"ny {ch.get('new', 0)} · forsvundet {ch.get('gone', 0)}" + (f" · minor-linjer ny {ch.get('new_minor', 0)} / forsvundet {ch.get('gone_minor', 0)}" if ch.get('new_minor') or ch.get('gone_minor') else ''))
    return '\n'.join(out)
