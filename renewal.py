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
import itertools
import json
import re
import sqlite3
import blanks   # #252: tommarkører ("-", "--", "–", "N/A") = tomt felt i PMC/QS
import sys
import threading
import time

import activity
import colfilter
import debitors
import eastate
import history
import level_link   # #257: kobling på instans + serviceniveau (+ slutdato)
import period_status
import periods
import statuses
import navstate
import hovedkontrakt   # #295 B1: hovedkontrakten pr. linje
import kundekort
import owner_rules
import pmc
import qs
import recon

_SHARED = ('category', 'customer', 'customer_id', 'gu', 'gu_name', 'product', 'description', 'contract', 'cisco_status',
           'end_iso', 'ldos_iso', 'service_level', 'rule', 'ea', 'nav', 'in_pmc', 'owner', 'owner_src', 'quantity', 'inelig',
           'parent_instance')
BOOKED, LOST = statuses.BOOKED, statuses.LOST  # v1.24.0: fælles statuskategorier (statuses.py); LOST = kategorien Fravalgt
_LOCK = threading.Lock()

COLS = ['rid INTEGER PRIMARY KEY', 'ident TEXT', 'src TEXT', 'category TEXT', 'customer TEXT', 'customer_id TEXT', 'gu TEXT',
        'gu_name TEXT', 'product TEXT', 'description TEXT', 'serial TEXT', 'instance TEXT', 'parent_instance TEXT', 'minor INTEGER',
        'n_minor INTEGER', 'contract TEXT', 'cisco_status TEXT', 'end_iso TEXT', 'ldos_iso TEXT', 'service_level TEXT', 'rule TEXT',
        'counts INTEGER', 'ea TEXT', 'nav TEXT', 'in_pmc TEXT', 'pmc_id INTEGER', 'owner TEXT', 'owner_src TEXT', 'value REAL',
        'customer_status TEXT', 'comment TEXT', 'signal TEXT', 'signal_key TEXT', 'line_key TEXT', 'quantity TEXT',
        'value_est INTEGER', 'inelig TEXT', 'dear_optout INTEGER', 'value_est_amt REAL', 'est_note TEXT',
        'serial_n TEXT', 'instance_n TEXT', 'stext TEXT',  # v1.21.3: normaliserede numre og samlet søgetekst til hurtige opslag
        'owner_base TEXT', 'owner_base_src TEXT',  # v1.28.0 (#50): ansvarlig før tilbuddets ansvarlige (til genberegning)
        'qs_id INTEGER',  # #66: den sikkert matchede QS-linje (qs_lines.id), ellers tom
        'cisco_next TEXT',  # #204: se nedenfor
        'card_key TEXT', 'owner_auto TEXT', 'owner_auto_src TEXT',  # #229: kundekortet (#228) og ansvarlig uden manuel regel
        'via_sub TEXT',  # #258: Sub-ID'erne (kommasepareret, '-' = mangler), når linjen fornyes via en subscription
        'cisco_from TEXT', 'next_n TEXT',  # #257 del 2: se nedenfor
        'deb_no TEXT', 'deb_src TEXT', 'deb_row TEXT', 'owner_qp TEXT', 'owner_qp_src TEXT', 'start10 TEXT',  # #295: se nedenfor
        'kon_label TEXT', 'deb_label TEXT',  # #295 A3 (E9): koncernens navn og "<nr> <navn>" for linjens debitor (kolonnerne Koncern/Debitor)
        'gone TEXT',  # #260: se nedenfor
        'acc_id TEXT',  # #261: se nedenfor
        'hk TEXT']  # #295 B1: se nedenfor
# cisco_next (#204): Ciscos SIGNED-række for næste periode som 'start|slut' (giver afledt "Booket (Cisco)"), ellers tom.
# cisco_next (#257 del 2): 'start|slut|kontrakt|instans' – fjerde felt = den nye instans, når Cisco selv har fornyet linjen til en
# ny instans ("Renewed From/To Instance"). next_n = det nye instansnummer normaliseret (søgning på det nye nummer finder linjen).
# cisco_from (#257 del 2): på den nye instans' linje efter periodeskiftet – den gamle instans, Ciscos kobling er dokumenteret fra.
# card_key (#295, før #229/#228): koncernen = den øverste debitor (kundekort.State.top) for linjens debitor, ellers tom.
# deb_no/deb_src (#295, E7): linjens debitor – 'qs' (QS-linjens Debitor Nummer) eller 'placed' (Cisco-kontoens placering); deb_row =
# rækken (sammenlagte debitorer). owner_qp/owner_qp_src = ansvarlig efter QS/PMC-arket (før trin 4–7 og reglerne); start10 = startdato.
# owner_auto/owner_auto_src (#229): den automatiske ansvarlige (uden manuel regel og uden tilbud) – til "Brug automatisk ansvarlig".
# acc_id (#261): Cisco-kontoen, programmet må koble på (ansvarlig "Samme Cisco-konto", kontoplacering, #229-kontoregler, E4) –
# customer_id, men tom for en takeover-række (maskeret kunde-ID, recon.TAKEOVER_RULE). customer_id er Ciscos værdi og vises uændret.
# hk (#295 B1, krav 15): Navisions hovedkontrakt (kontraktnr.) fra den sikkert koblede QS-linje (qs_id), ellers tom. Kun visning,
# søgning, sortering og kolonnefilter (hovedkontrakt.py) – ingen regel, status eller tal afhænger af den.
# gone (#260): linjen er forsvundet fra Ciscos komplette eksport – 'sidst med (ÅÅÅÅ-MM-DD)|import-id, der registrerede det', ellers tom.
RULE_LABEL = dict(recon.LABELS, pmc_only='Kun i PMC (ikke i Ciscos eksport)')
CAT_LABEL = {'service': 'Service', 'license': 'Licens', 'pmc': 'Kun i PMC'}
CF_EXPR = {'customer': 'customer', 'gu_name': 'gu_name', 'product': 'product', 'description': 'description', 'serial': 'serial',
           'instance': 'instance', 'category': "CASE category WHEN 'service' THEN 'Service' WHEN 'license' THEN 'Licens' ELSE 'Kun i PMC' END",
           'contract': 'contract', 'end': 'end_iso', 'cisco_status': 'cisco_status', 'service_level': 'service_level',
           'in_pmc': "CASE WHEN src='pmc' THEN 'Kun i PMC' WHEN in_pmc<>'' THEN 'I PMC' ELSE 'Ikke i PMC' END",
           'owner': 'owner', 'owner_src': 'owner_src', 'customer_status': 'customer_status', 'comment': 'comment', 'nav': 'nav',
           'ea': 'ea', 'value': 'value', 'rule': 'rule_label',
           # #295 A3 (E9): Koncern = koncernens navn med nummeret (entydig værdi i filteret), Debitor = "<nr> <navn>" / "uden debitor"
           'koncern': "CASE WHEN COALESCE(card_key,'')='' THEN '' ELSE COALESCE(kon_label,'')||' ('||card_key||')' END",
           'debitor': "CASE WHEN COALESCE(deb_no,'')='' THEN 'uden debitor' ELSE COALESCE(deb_label,deb_no) END",
           'main': "COALESCE(hk,'')",   # #295 B1: Hovedkontrakt
           'account': "COALESCE(acc_id,'')"}   # #324: Cisco-kontoens ID (aldrig navnet; tom for takeover-rækker, #261) – kun landingen fra Kundekartoteket
CF_NUMERIC = {'value'}
# #158: kolonnerne i Fornyelsesoverblikkets kolonnevalg (nøglerne i index.html). Kun disse kan gemmes på en profil.
VIEW_COLS = ('sel', 'customer', 'koncern', 'debitor', 'product', 'serial', 'instance', 'service', 'start', 'category', 'end', 'cisco_status', 'in_pmc',
             'owner', 'kam', 'status', 'treatment', 'status_cat', 'comment', 'value', 'gpl', 'quote', 'nav', 'tags', 'main')   # #347: gpl = Listepris (GPL, 12 mdr.)
CF_DATES = {'end'}


def setup(db):
    with sqlite3.connect(db) as c:
        activity.setup(c)   # v1.30.0: ændringer logges i samme transaktion
        c.execute('CREATE TABLE IF NOT EXISTS renewal_edits (ident TEXT PRIMARY KEY, customer_status TEXT, comment TEXT, dismissed TEXT, changed TEXT)')
        c.execute('CREATE TABLE IF NOT EXISTS renewal_meta (k TEXT PRIMARY KEY, v TEXT)')
        c.execute('CREATE TABLE IF NOT EXISTS renewal_dirty (seq INTEGER PRIMARY KEY AUTOINCREMENT, kind TEXT, key TEXT, changed TEXT)')
        owner_rules.setup(c)   # #229: manuel ansvarlig pr. kunde (kun tilføjelse)
        history.setup(c)
        # v1.23.0: den periode (Ciscos slutdato), programmets status/kommentar blev sat for. Tom = før v1.23.0 – udfyldes
        # ved næste ombygning med linjens slutdato i dag (eksisterende værdier bevares og tilhører den nuværende periode).
        if 'period' not in {x[1] for x in c.execute('PRAGMA table_info(renewal_edits)')}:
            c.execute("ALTER TABLE renewal_edits ADD COLUMN period TEXT DEFAULT ''")
        periods.setup(c)


def _fingerprint(c):
    parts = []
    for sql in ('SELECT MAX(id) FROM ccwr_imports', 'SELECT MAX(id) FROM pmc_imports', 'SELECT MAX(id) FROM qs_imports',
                "SELECT COUNT(*)||'-'||COALESCE(MAX(updated),'') FROM cust_groups WHERE owner<>''",
                'SELECT COUNT(*) FROM employees',
                "SELECT v FROM kundematch_meta WHERE k='rev'",   # #228: debitornumre og aliaser afgør "samme kunde"
                "SELECT v FROM kk_meta WHERE k='rev'"):   # #295: debitorer, teamets struktur og placeringer
        try:
            row = c.execute(sql).fetchone()   # #228: kundematch_meta kan være tom (ingen række endnu)
            parts.append(str(row[0]) if row else '')
        except sqlite3.OperationalError:
            parts.append('-')
    parts.append(datetime.date.today().isoformat())  # v1.20.0: the 12-month window moves every day
    parts.append(str(threshold(c)))
    parts.append(currency(c))
    return 'v21|' + '|'.join(parts)  # v21 (#295 B1): hovedkontrakten (kolonnen hk, også i søgeteksten); v20 (#261): takeover-muligheder (reglen takeover) og kolonnen acc_id; v19 (#260 efter #295 A3): forsvundne linjer i overblikket, kolonnen gone; v18 (#295 A3): kolonnerne kon_label/deb_label; v17 (#295): ansvarlig på debitor/Navision-koncern og kolonnerne deb_no/owner_qp; v16 (#257 del 2): Ciscos kobling til en ny instans, kolonnerne cisco_from/next_n; v15 (#257): PMC-kobling på instans + serviceniveau; v14 (#258): Do Not Renew (EA/SBP) og L0SPT med Related Subscription ID; v13 (#234): "Ingen svar fra kunden" = Fravalgt -> regel/signal bygges om én gang (v12: #252, v11: #229)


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


# ---- v1.27.0 (issue #42): fælles kategori med Servicetilstand (E), Tilbudsnr. og tilbudsbehandling ----
def _offers(c, pmc_ids):
    """pmc_id -> PMC-kolonnen "Tilbuds nr." (bevares og vises – også på fravalgte linjer)."""
    ids = sorted({int(i) for i in pmc_ids if i is not None})
    out = {}
    for k in range(0, len(ids), 900):
        part = ids[k:k + 900]
        try:
            out.update({r[0]: blanks.clean((r[1] or '').strip()) for r in c.execute(f'SELECT id,offer FROM pmc_rows WHERE id IN ({",".join("?" * len(part))})', part)})   # #252
        except sqlite3.OperationalError:
            break
    return out


def _unlinked(r, links):
    """#84 (v1.35.3): True, når linjen hverken har en tilbudslinje (samme instans- eller serienummer) eller en aktiv
    kurvtilknytning. Så giver pmc.link_for_row altid 'not_started', og de dyre opslag kan springes over. Findes nøglen,
    bruges den fulde funktion uændret – genvejen tjekker kun, om der overhovedet er noget at slå op."""
    inst, ser = history._norm(r.get('instance')), history._norm(r.get('serial'))
    if (inst and ('I', inst) in links) or (ser and ('S', ser) in links):
        return False
    bm = getattr(links, 'baskets', None)
    if bm:
        ident = str(r.get('ident') or '')
        if ident:
            if bm['ident'].get(ident):
                return False
        elif (inst and bm['I'].get(inst)) or (not inst and ser and bm['S'].get(ser)):
            return False
    return True


def legacy_declines(c, rows):
    """v1.37.0 (#74): ident -> 'KL-… vN' for linjer, hvis Fravalgt stadig er et fravalg skrevet ved GEM før v1.37.0 (aktiv
    quote_line_sync-post med action 'declined', samme status og samme fornyelse). Kun til markeringen "Fravalgt ved gem
    (før v1.37.0)" – intet ændres."""
    out = {}
    by = {r['ident']: r for r in rows if r.get('ident')}
    ids = sorted(by)
    for k in range(0, len(ids), 900):
        part = ids[k:k + 900]
        try:
            res = c.execute(f"SELECT s.ident,s.new_status,s.period,q.draft,q.version FROM quote_line_sync s LEFT JOIN quotes q ON q.id=s.quote_id "
                            f"WHERE s.action='declined' AND s.undone_at='' AND s.ident IN ({','.join('?' * len(part))}) ORDER BY s.id DESC", part).fetchall()
        except sqlite3.OperationalError:
            return out
        for ident, new_status, per, draft, version in res:
            r = by[ident]
            if ident in out or (r.get('customer_status') or '').strip() != new_status:
                continue
            end = str(r.get('end_iso') or '')[:10]
            if per and end and (pmc.periods.is_new(per, end) or pmc.periods.is_new(end, per)):
                continue
            out[ident] = f'{draft} v{version}' if draft is not None else ''
    return out


def classify_row(r, offers, links):
    """(kategori, afledt status, tilbudsnr., tilbudsbehandling) for én linje i overblikket – samme regel overalt."""
    offer = offers.get(r.get('pmc_id'), '') if r.get('pmc_id') is not None else ''
    # v1.31.0 (#59): basket_ident = linjens overbliks-nøgle til fornyelseskurven (tilbudskoblingen er uændret)
    if links is None:
        treatment = ''
    elif _unlinked(r, links):   # #84: samme resultat som link_for_row, uden opslagene
        treatment = 'not_started'
    else:
        treatment = pmc.link_for_row({'instance': r.get('instance'), 'serial': r.get('serial'), 'end_iso': r.get('end_iso'), 'basket_ident': r.get('ident')}, links)['treatment']
    cat, derived = statuses.classify(r.get('customer_status'), statuses.is_optout(r.get('nav')), offer, treatment,
                                     cisco=bool(r.get('cisco_next')))   # #204: Ciscos SIGNED-række for næste periode
    return cat, derived, offer, treatment


def work_lines(db, today=None):
    """[{customer, owner, date, state, status, value, kind, gu, customer_id, instance, serial, product, ea}] for the modules."""
    rebuild(db)
    today = today or datetime.date.today()
    out = []
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        rows = c.execute('SELECT ident,customer,gu_name,gu,customer_id,owner,end_iso,rule,customer_status,value,category,instance,serial,product,'
                         'description,service_level,nav,contract,pmc_id,cisco_next,COALESCE(card_key,\'\') AS card_key,COALESCE(kon_label,\'\') AS kon_label,'
                         f'COALESCE(deb_no,\'\') AS deb_no,COALESCE(deb_label,\'\') AS deb_label FROM renewal_rows WHERE {work_where(today)}').fetchall()
        offers, links = _offers(c, [r['pmc_id'] for r in rows]), pmc.quote_links(db)
        for r in rows:
            st = (r['customer_status'] or '').strip()
            cat, derived, offer, _t = classify_row(dict(r), offers, links)   # v1.27.0 (#42): samme regel overalt
            state = 'booked' if cat == statuses.BOOKED_CAT else 'lost' if cat == statuses.DECLINED else 'open'
            try:
                d = datetime.date.fromisoformat(r['end_iso']) if r['end_iso'] else None
            except ValueError:
                d = None
            out.append({'customer': r['customer'] or '(ukendt kunde)', 'gu_name': r['gu_name'] or '', 'gu': r['gu'] or '', 'customer_id': r['customer_id'] or '',
                        'owner': r['owner'] or '', 'date': d, 'state': state, 'status': st, 'cat': cat,
                        'source': 'Navision' if statuses.is_optout(r['nav']) and cat == statuses.DECLINED and st not in LOST else '',
                        'quote_no': offer, 'derived': derived,
                        # beslutning 4: licenser har intet beløb – de tælles som antal
                        'value': float(r['value'] or 0) if r['category'] == 'service' else 0.0,
                        'kind': 'license' if r['category'] == 'license' else 'service', 'instance': r['instance'] or '', 'serial': r['serial'] or '',
                        'product': r['product'] or '', 'description': r['description'] or '', 'service': r['service_level'] or '', 'nav': r['nav'] or '',
                        'contract': r['contract'] or '',
                        # #295 A3 (krav 28–30): koncernen (øverste debitor) og linjens debitor – Min uge samler pr. koncern
                        'card_key': r['card_key'], 'kon_label': r['kon_label'], 'deb_no': r['deb_no'], 'deb_label': r['deb_label']})
        # v1.23.0: en tidligere periode, der blev booket eller tabt, tæller fortsat på sin egen dato i Min uge, prognose og
        # konkurrence – også når Cisco har forlænget linjen, og den nuværende periode er åben igen.
        lo, hi = recon.add_months(today, -12).isoformat(), recon.add_months(today, 12).isoformat()
        # v1.39.6 (#153): en tidligere periode tælles aldrig oven i linjens nuværende periode, når det er samme fornyelse
        # (fx hvis Cisco har rettet datoen tilbage) – samme regel som periodeopslaget (period_status).
        cur = {}
        for ident, end in c.execute("SELECT ident,end_iso FROM renewal_rows WHERE minor=0 AND src='cisco' AND COALESCE(ident,'')<>''"):
            cur.setdefault(ident, []).append(end or '')
        # Review AFL-156-2: historikposter med kun en rettet dato er også samme fornyelse (periods.collapse).
        # Review AFL-156-4: hele historikken samles først (kæder kan række ud over ±12 mdr.), derefter afgrænses til vinduet.
        for h in periods.collapse(periods.history_lines(c, 'line', periods.ALL_FROM, periods.ALL_TO, BOOKED, LOST), cur):
            if not lo <= h['date'].isoformat() <= hi:
                continue
            m = h['meta']
            if m.get('minor') or h['category'] not in ('service', 'license') or m.get('rule') in ('ea', 'viasub', 'cancelled', 'takeover'):
                continue  # samme afgrænsning som overblikket: minor-linjer, EA-linjer og annullerede tæller ikke
            hcat = statuses.category(h['status'], statuses.is_optout(m.get('nav')))   # v1.27.0 (#42): tidligere perioder følger samme regel
            hstate = 'booked' if hcat == statuses.BOOKED_CAT else 'lost' if hcat == statuses.DECLINED else 'open'
            out.append({'customer': h['customer'], 'gu_name': m.get('gu_name', ''), 'gu': m.get('gu', ''), 'customer_id': m.get('customer_id', ''),
                        'owner': h['owner'], 'date': h['date'], 'state': hstate, 'status': h['status'], 'cat': hcat,
                        'value': h['value'] if h['category'] == 'service' else 0.0, 'kind': h['category'], 'instance': m.get('instance', ''),
                        'serial': m.get('serial', ''), 'product': m.get('product', ''), 'description': m.get('description', ''),
                        'service': m.get('service_level', ''), 'nav': m.get('nav', ''), 'contract': m.get('contract', ''), 'period': 'tidligere'})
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
        # #204: Ciscos SIGNED-række for næste periode gør linjen booket (afledt) – medmindre den er Fravalgt.
        cisco = bool(r.get('cisco_next')) and st not in LOST and not statuses.is_optout(r.get('nav'))
        # v1.21.0 (beslutning): PYRR-linjer med en tabt status er heller ikke åbne muligheder.
        r['rule'] = 'pyrr_booked' if st in BOOKED or cisco else ('pyrr_lost' if st in LOST else 'expired')
        r['counts'] = 1 if r['rule'] == 'expired' and not r['minor'] else 0
        r['rule_label'] = RULE_LABEL.get(r['rule'], r['rule'])
    return r


# v1.21.3: hastighed. Kort cache for kort og ansvarlige (nulstilles ved hver ændring).
_CACHE, _VERSION = {}, collections.Counter()
MAX_NUMBERS = 1000
# Ændringer registreres i tabellen renewal_dirty i SAMME transaktion som selve ændringen (ikke kun i hukommelsen).
# En ombygning noterer det højeste løbenummer, FØR den læser data; ved ombytningen lægges alle ændringer med et
# højere løbenummer ind i den nye liste. Fejler en ombygning, er der ingen tilstand at rydde op i – den gamle liste
# bruges fortsat, og ændringerne ligger stadig i tabellen til næste ombygning.


class Stale(ValueError):
    """Markeringerne hører til en ældre udgave af overblikket."""


STALE_MSG = ('Overblikket er blevet opdateret, siden linjerne blev vist, så markeringerne kan pege på andre linjer. '
             'Intet er gemt. Listen hentes igen – markér linjerne og gem på ny.')


MISSING_MSG = ('Ændringen mangler oplysning om, hvilken udgave af overblikket linjerne blev vist i. Intet er gemt. '
               'Genindlæs siden (F5), markér linjerne og gem igen.')


def current_build(db):
    """Udgavenummeret for overblikket lige nu (bygger det først, hvis en kilde er ændret)."""
    rebuild(db)
    with sqlite3.connect(db) as c:
        return build_id(c)


def build_id(c):
    return (c.execute("SELECT v FROM renewal_meta WHERE k='build'").fetchone() or [''])[0]


def _dirty_start(c):
    return c.execute('SELECT COALESCE(MAX(seq),0) FROM renewal_dirty').fetchone()[0]


def _mark(c, kind, key):
    c.execute('INSERT INTO renewal_dirty(kind,key,changed) VALUES(?,?,?)', (kind, str(key), datetime.datetime.now().isoformat(timespec='seconds')))


def _reapply(c, start):
    for kind, key in c.execute('SELECT DISTINCT kind,key FROM renewal_dirty WHERE seq>?', (start,)).fetchall():
        if kind == 'owners':   # v1.28.0: et tilbud er gemt/booket/slettet under ombygningen
            apply_quote_owners(c)
            continue
        if kind == 'ownerrules':   # #229: en manuel ansvarlig er gemt/fjernet under ombygningen
            owner_rules.apply_table(c)
            continue
        if kind == 'pmc':
            p = c.execute('SELECT customer_status,comment FROM pmc_rows WHERE id=?', (int(key),)).fetchone()
            if p:
                c.execute('UPDATE renewal_rows SET customer_status=?,comment=? WHERE pmc_id=?', (blanks.clean(p[0] or ''), blanks.clean(p[1] or ''), int(key)))   # #252
                _restate_rows(c, 'pmc_id=?', (int(key),))
                _refresh_stext(c, 'pmc_id=?', (int(key),))
        else:
            # #207: linjen har i den nye liste fundet en anden instans' PMC-række via serienummeret – en rettelse gemt under
            # ombygningen flyttes til PMC-rækken (ellers ville den være usynlig, fordi rækken nu har pmc_id)
            for pid, end in c.execute("SELECT r.pmc_id,r.end_iso FROM renewal_rows r JOIN pmc_rows p ON p.id=r.pmc_id WHERE r.ident=? "
                                      "AND r.in_pmc IN ('serial','renewed') AND COALESCE(p.instance,'')<>''", (key,)).fetchall():
                _transfer(c, pid, key, end)
            e = c.execute('SELECT customer_status,comment,dismissed FROM renewal_edits WHERE ident=?', (key,)).fetchone()
            if e:
                c.execute('UPDATE renewal_rows SET customer_status=?,comment=? WHERE ident=? AND pmc_id IS NULL', (e[0] or '', e[1] or '', key))
                if e[2]:
                    c.execute("UPDATE renewal_rows SET signal='',signal_key='' WHERE ident=? AND signal_key=?", (key, e[2]))
                _restate_rows(c, 'ident=? AND pmc_id IS NULL', (key,))
                _refresh_stext(c, 'ident=? AND pmc_id IS NULL', (key,))
    c.execute('DELETE FROM renewal_dirty WHERE seq<=?', (start,))  # allerede med i den nye liste


def _changed(db):
    _VERSION[db] += 1


def _cached(c, db, name, fn):
    built = (c.execute("SELECT v FROM renewal_meta WHERE k='built'").fetchone() or [''])[0]
    stamp = (built, _VERSION[db])
    hit = _CACHE.get((db, name))
    if hit and hit[0] == stamp:
        return hit[1]
    value = fn()
    _CACHE[(db, name)] = (stamp, value)
    return value


def _meta(r):
    m = {k: r.get(k) or '' for k in ('gu_name', 'gu', 'customer_id', 'instance', 'serial', 'product', 'description', 'service_level', 'nav', 'contract', 'rule')} | {'minor': r.get('minor') or 0}
    if r.get('renewed_to'):   # #257 del 2: perioden blev fornyet af Cisco til en ny instans (dokumentationen af koblingen)
        m['renewed_to'] = r['renewed_to']
    return m


def _roll(c, roll_edit, roll_pmc, fill_period, cisco_roll=None):
    """v1.23.0: Én fornyelse ad gangen. Linjer, hvor Cisco viser en ny periode: den gamle status og kommentar gemmes i
    historikken (period_history), og programmets rettelse/forrang for den gamle periode ophører. Kun værdier, der ikke er
    ændret, siden ombygningen læste dem, røres (en rettelse gemt imens vinder). Intet slettes fra historikken.
    #204 (krav 6): cisco_roll {ident: (gammel periode, række)} = perioder, der var Booket (Cisco), da Cisco skiftede periode.
    De gemmes som Booket med kilden 'cisco' (vises "Booket (Cisco) · fra Ciscos eksport"); periodens kommentar bevares.
    _pair_periods har allerede sikret, at perioden ikke var Booket eller Fravalgt (de gemmes som før)."""
    cisco_roll = cisco_roll or {}
    done = set()

    def cisco_for(ident, per, st):
        cb = cisco_roll.get(ident)
        if cb and periods.same(per, cb[0]) and str(st or '').strip() not in BOOKED and str(st or '').strip() not in LOST:
            done.add(ident)
            return True
        return False
    for ident, (e, r) in roll_edit.items():
        cis = cisco_for(ident, e['period'], e['customer_status'])
        periods.archive(c, 'line', ident, e['period'], CISCO_BOOKED_STATUS if cis else e['customer_status'], e['comment'],
                        CISCO_SOURCE if cis else 'program', r['owner'],
                        r['value'] if r['category'] == 'service' else None, r['category'], r['customer'], _meta(r))
        c.execute('UPDATE renewal_edits SET customer_status=NULL,comment=NULL,period=? WHERE ident=? AND COALESCE(changed,\'\')=?',
                  (r['end_iso'], ident, e['changed'] or ''))
    for pid, (p, r, old_s, old_c) in roll_pmc.items():
        cur = c.execute("SELECT customer_status,comment,COALESCE(st_period,''),customer,product,serial,instance,COALESCE(cm_period,'') "
                        'FROM pmc_rows WHERE id=?', (pid,)).fetchone()
        if not cur or blanks.clean(cur[0] or '') != (p['customer_status'] or '') or blanks.clean(cur[1] or '') != (p['comment'] or ''):
            continue  # ændret imens – rør den ikke (#252: et gemt "-" er det samme som det tomme felt, ombygningen læste)
        key = '|'.join(str(v or '') for v in cur[3:7])
        exp = pmc._per(p['expiry'])
        # v1.23.1: status og kommentar hver for sig – kun det felt, der hører til en tidligere periode, flyttes til historikken.
        sp, cp = (cur[2] or exp), (cur[7] or cur[2] or exp)
        parts = {}
        if old_s:
            parts.setdefault(sp, ['', ''])[0] = cur[0] or ''
        if old_c:
            parts.setdefault(cp, ['', ''])[1] = cur[1] or ''
        for per, (st, cm) in parts.items():
            fields = (['customer_status'] if st else []) + (['comment'] if cm else [])
            ph = ','.join('?' * len(fields)) or "''"
            src = 'program' if c.execute(f'SELECT 1 FROM field_overrides WHERE line_key=? AND field IN ({ph})', [key] + fields).fetchone() else 'pmc-ark'
            if cisco_for(r['ident'], per, st):   # #204: perioden var Booket (Cisco)
                st, src = CISCO_BOOKED_STATUS, CISCO_SOURCE
            periods.archive(c, 'line', r['ident'], per, st, cm, src, r['owner'],
                            r['value'] if r['category'] == 'service' else None, r['category'], r['customer'], _meta(r))
        for flag, fld, col in ((old_s, 'customer_status', 'st_period'), (old_c, 'comment', 'cm_period')):
            if not flag:
                continue
            c.execute(f"UPDATE pmc_rows SET {fld}='',{col}=? WHERE id=?", (r['end_iso'], pid))
            c.execute('DELETE FROM field_overrides WHERE line_key=? AND field=?', (key, fld))  # forrangen gjaldt den gamle periode
            c.execute(f'UPDATE pmc_edits SET {fld}=NULL WHERE line_key=?', (key,))
    c.executemany("UPDATE renewal_edits SET period=? WHERE ident=? AND COALESCE(period,'')=''", [(v, k) for k, v in fill_period.items()])
    for ident, (per, r) in cisco_roll.items():   # #204: perioder uden status eller kommentar at flytte
        if ident not in done:
            periods.archive(c, 'line', ident, per, CISCO_BOOKED_STATUS, '', CISCO_SOURCE, r['owner'],
                            r['value'] if r['category'] == 'service' else None, r['category'], r['customer'], _meta(r))


def _own_fields(e):
    """#207: felterne i en egen rettelse (renewal_edits), der er rettet. NULL = ikke rettet; tom tekst = rettet til tom
    (fx en status, brugeren har fjernet) og er også en rettelse, der skal bevares."""
    return [f for f in ('customer_status', 'comment') if e and e[f] is not None]


def _transfer(c, pid, ident, end_iso):
    """#207 (ejerens beslutning 01-11-2026): flyt linjens NUVÆRENDE egne rettelser (læst nu, i skrivetransaktionen – også
    en rettelse gemt, mens ombygningen kørte) til PMC-rækken, som linjen har fundet via serienummeret, som programmets
    forrang (pmc.update_line_c – samme vej som en rettelse på en PMC-linje), og vis dem i overblikket. Kun rettelser for
    linjens nuværende periode. Den egne rettelse tømmes først, når værdien står på PMC-rækken. Returnerer felterne."""
    e = c.execute('SELECT customer_status,comment,COALESCE(period,\'\') FROM renewal_edits WHERE ident=?', (ident,)).fetchone()
    if not e:
        return []
    e = {'customer_status': e[0], 'comment': e[1], 'period': e[2]}
    fields = _own_fields(e)
    if not fields or (e['period'] and periods.is_new(e['period'], end_iso)):
        return []
    for f in fields:
        pmc.update_line_c(c, pid, f, e[f], end_iso or None)
        c.execute(f'UPDATE renewal_rows SET {f}=? WHERE pmc_id=?', (e[f], pid))
    c.execute(f"UPDATE renewal_edits SET {','.join(f + '=NULL' for f in fields)} WHERE ident=?", (ident,))
    _restate_rows(c, 'pmc_id=?', (pid,))
    _refresh_stext(c, 'pmc_id=?', (pid,))
    return fields


def _handover(c, handover, roll_pmc):
    """#207: kør _transfer for linjer, der i denne ombygning fandt en anden instans' PMC-række via serienummeret og har
    en egen rettelse. Er PMC-rækken ændret, siden ombygningen læste den (en ændring gemt imens), flyttes intet nu; så
    returneres False, og ombygningen markeres som ikke ajour, så næste ombygning tager rettelsen med (intet går tabt)."""
    ok = True
    for pid, (r, e, p) in handover.items():
        cur_p = c.execute('SELECT customer_status,comment FROM pmc_rows WHERE id=?', (pid,)).fetchone()
        if not cur_p:
            continue
        roll = roll_pmc.get(pid)   # felter, _roll har flyttet til historikken, er nu tomme på PMC-rækken
        exp_s = '' if roll and roll[2] else (p['customer_status'] or '')
        exp_c = '' if roll and roll[3] else (p['comment'] or '')
        if blanks.clean(cur_p[0] or '') != exp_s or blanks.clean(cur_p[1] or '') != exp_c:   # #252
            ok = False
            continue
        _transfer(c, pid, r['ident'], r['end_iso'])
    return ok


SEARCH_COLS = ('customer', 'gu_name', 'product', 'description', 'serial', 'instance', 'contract', 'comment', 'owner',
               'via_sub',   # #258: Sub-ID'et finder også linjen, der fornyes via subscriptionen
               'hk')   # #295 B1: søgning på hovedkontraktens nummer


def _stext(r):
    """Samlet søgetekst pr. linje (små bogstaver, også æ/ø/å) – én tekst at søge i i stedet for ni kolonner."""
    parts = [str(r.get(k) or '').lower() for k in SEARCH_COLS]
    parts += [str(r.get('serial_n') or num_key(r.get('serial'))).lower(), str(r.get('instance_n') or num_key(r.get('instance'))).lower()]
    nx = cisco_next_instance(r)   # #257 del 2 (designspec afsnit 4): Ciscos nye instansnummer finder den gamle linje
    if nx:
        parts += [nx.lower(), num_key(nx).lower()]
    return '\x1f'.join(parts)


def _refresh_stext(c, where, params):
    # #258: et overblik bygget af en ældre udgave har endnu ikke kolonnen via_sub (den kommer ved næste ombygning)
    have = {x[1] for x in c.execute('PRAGMA table_info(renewal_rows)')}
    cols = tuple(k for k in SEARCH_COLS + ('cisco_next',) if k in have)   # #257 del 2: Ciscos nye instans i søgeteksten
    rows = c.execute(f'SELECT rid,{",".join(cols)},serial_n,instance_n FROM renewal_rows WHERE {where}', params).fetchall()
    keys = ('rid',) + cols + ('serial_n', 'instance_n')
    c.executemany('UPDATE renewal_rows SET stext=? WHERE rid=?', [(_stext(dict(zip(keys, x))), x[0]) for x in rows])


def num_key(v):
    """Serie-/instansnummer til opslag – SAMME regel i overblikket, i Ciscos rå data og for indsatte numre:
    store bogstaver, uden bindestreger og mellemrum (også hårde mellemrum), og '.0' fra Excel fjernes."""
    return history._norm(str(v or '').replace('\xa0', '').replace('-', '').replace(' ', ''))


# Samme regel i SQL (uden '.0' – det håndteres ved at søge på begge former). Bruges også som indeks i ccwr_lines.
SQL_NUM = "replace(replace(replace(upper(trim({0})),'-',''),' ',''),char(160),'')"
SCI = re.compile(r'^\d(?:[.,]\d+)?[eE][+]?\d+$')            # 5,82262E+09 – Excel har afrundet tallet
THOUSANDS = re.compile(r'^\d{1,3}(?:\.\d{3})+$')             # 5.822.624.314 – tal med tusindtalspunktum


def clean_token(x):
    """Ét indsat nummer fra Excel: fjern anførselstegn og usynlige tegn; tusindtalspunktum fjernes."""
    x = str(x or '').strip().strip('"\'').replace('\u200b', '').replace('\ufeff', '')
    if THOUSANDS.match(x):
        x = x.replace('.', '')
    return x


def numbers(q):
    """Mange numre indsat fra Excel (linjeskift bliver til mellemrum). Returnerer (unikke numre, antal dubletter) eller None,
    hvis teksten ikke ligner en liste af numre – så bruges den almindelige søgning."""
    q = re.sub(r'(\d),(\d+[eE]\+?\d+)', r'\1.\2', str(q or ''))  # dansk Excel: 5,82262E+09 er ét (afrundet) tal
    parts = [clean_token(x) for x in re.split(r'[\s,;\u00a0]+', q) if clean_token(x)]
    if len(parts) < 2 or not all(len(x) >= 5 and any(ch.isdigit() for ch in x) and re.fullmatch(r'[A-Za-z0-9.\-/+]+', x) for x in parts):
        return None
    seen, out = set(), []
    for x in parts:
        k = num_key(x)
        if k and k not in seen:
            seen.add(k)
            out.append(k)
    if len(out) > MAX_NUMBERS:
        raise ValueError(f'Højst {MAX_NUMBERS:,} numre ad gangen – du indsatte {len(out):,}'.replace(',', '.'))
    return out, len(parts) - len(out)


def _restate_rows(c, where, params):
    rows = [dict(zip(('rid', 'rule', 'minor', 'customer_status', 'cisco_next', 'nav'), x))
            for x in c.execute(f"SELECT rid,rule,minor,customer_status,cisco_next,nav FROM renewal_rows WHERE ({where}) "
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


# ---- v1.45.0 (#204, ejerens beslutninger 01-11-2026): Booket (Cisco) ----
CISCO_SIGNED = 'SIGNED'
CISCO_GAP = (1, 30)        # krav 1: næste periode starter 1–30 dage efter den nuværende slutdato (luft som #88 del 1)
CISCO_SOURCE = 'cisco'     # periodehistorikkens kilde for en periode, der blev Booket (Cisco)
CISCO_BOOKED_STATUS = 'Booket'   # gemmes i historikken med kilden 'cisco' og vises som "Booket (Cisco)"


def _gap(end, start):
    try:
        return (datetime.date.fromisoformat(str(start)[:10]) - datetime.date.fromisoformat(str(end)[:10])).days
    except ValueError:
        return None


def _cancelled(r):
    return str(r.get('cisco_status') or '').strip().upper() in ('CANCELLED', 'CANCELED')


def cisco_next(r):
    """#204: (start, slut) for Ciscos SIGNED-række på linjen r – eller None. #257: 'start|slut|kontrakt' ved ny kontrakt."""
    v = str(r.get('cisco_next') or '')
    return tuple(v.split('|')[:2]) if '|' in v else None


def cisco_next_contract(r):
    """#257 del 1: den nye kontrakts nummer, når Ciscos næste periode (SIGNED) står på en ny kontrakt – ellers ''."""
    v = str(r.get('cisco_next') or '').split('|')
    return v[2] if len(v) > 2 else ''


def cisco_next_instance(r):
    """#257 del 2: den nye instans, når Cisco selv har fornyet linjen til en ny instans ("Renewed From/To Instance") – ellers ''."""
    v = str(r.get('cisco_next') or '').split('|')
    return v[3] if len(v) > 3 else ''


def cisco_booked(r):
    """#204: True, når linjen tæller som Booket (Cisco): SIGNED-række for næste periode, ingen Booket-/Fravalgt-status og ikke
    Servicetilstand (E) = Fravalgt. Samme regel som statuses.classify(cisco=True)."""
    st = str(r.get('customer_status') or '').strip()
    return bool(cisco_next(r)) and st not in BOOKED and st not in LOST and not statuses.is_optout(r.get('nav'))


def _documented_links(c):
    """#257 (review AFL-290-2, P1): de parringer på ny kontrakt, som den forrige udgave af overblikket viste (cisco_next med
    kontraktnummer): {ident: [(gammel slutdato, ny kontrakt, ny slutdato)]}. Ved periodeskiftet (den gamle række EXPIRED, den
    nye ACTIVE) genbruges netop den dokumenterede relation – også når serviceniveauet er ændret ved fornyelsen."""
    out = collections.defaultdict(list)   # ident -> [(gammel slutdato, ny kontrakt, ny slutdato, gammel kontrakt)]
    try:
        for ident, end, nx, k in c.execute("SELECT ident,end_iso,cisco_next,COALESCE(contract,'') FROM renewal_rows WHERE minor=0 "
                                           "AND src='cisco' AND cisco_next LIKE '%|%|%'"):
            v = str(nx or '').split('|')
            if len(v) > 2 and v[2].strip():
                out[ident].append((end or '', v[2].strip().upper(), v[1][:10], str(k).strip().upper() or None))
    except sqlite3.OperationalError:
        pass
    try:   # efter skiftet: den gamle periode er gemt som Booket (Cisco) – relationen er dokumenteret (kontrakt/slutdato ukendt)
        for key, per in c.execute("SELECT key,period FROM period_history WHERE kind='line' AND source=?", (CISCO_SOURCE,)):
            out[key].append((per or '', None, None, None))
    except sqlite3.OperationalError:
        pass
    return out


def _next_pairs(rows, documented=None):
    """#204: (drop, superseded) for Ciscos rækker for samme kontrakt + instans (og type), hvor den næste række starter 1–30
    dage efter den forriges slutdato. En næste SIGNED-række lægges på den nuværende som cisco_next og kommer i drop. Bruges af
    _pair_periods og (#257) af PMC-koblingen, så en SIGNED-række, der ikke er en linje, ikke kan få PMC-rækken."""
    groups = collections.defaultdict(list)
    for r in rows:
        if r['src'] == 'cisco' and not r['minor'] and r['contract'].strip() and history._norm(r['instance']) and r['end_iso'] and not _cancelled(r):
            groups[(r['contract'].strip().upper(), history._norm(r['instance']), r['category'])].append(r)
    drop, superseded = set(), []
    signed = lambda r: str(r.get('cisco_status') or '').strip().upper() == CISCO_SIGNED
    for g in groups.values():
        if len(g) < 2:
            continue
        g.sort(key=lambda r: (r['end_iso'], r['line_key']))
        for cur, nxt in zip(g, g[1:]):
            if id(cur) in drop or signed(cur):
                continue
            gap = _gap(cur['end_iso'], nxt.get('_start'))
            if gap is None or not CISCO_GAP[0] <= gap <= CISCO_GAP[1]:
                continue
            if signed(nxt):
                cur['cisco_next'] = f"{nxt['_start'][:10]}|{nxt['end_iso'][:10]}"
                drop.add(id(nxt))
            else:
                superseded.append((cur, nxt))
    _new_contract_pairs(rows, drop, superseded, signed, documented or {})
    _renewed_pairs(rows, drop, superseded, signed)
    return drop, superseded


def _new_contract_pairs(rows, drop, superseded, signed, documented):
    """#257 del 1 (ejerens beslutning 2 på #255 og præciseringen 09-11-2026): en række med samme instans (og type) på en NY
    kontrakt, der starter 1–30 dage efter en aktuel linjes slutdato, er linjens næste periode – kun når det er entydigt:
    1. Har instansen kun én aktuel linje (ikke SIGNED, ikke minor, ikke annulleret, ikke en ældre periode på samme kontrakt),
       er det den.
    2. Har instansen flere aktuelle linjer (samtidige kontrakter), er det kun den med samme serviceniveau.
    3. Ellers – eller hvis flere rækker peger på samme linje, eller linjen allerede har en næste periode på samme kontrakt
       (#204) – parres intet. Linjerne vises som i dag (Datakontrol 1).
    En SIGNED-række lægges på linjen som cisco_next 'start|slut|kontrakt' og er ikke selv en linje. En ikke-SIGNED række (Cisco
    har skiftet periode) bliver et "superseded"-par som på samme kontrakt (#204: den gamle periode vises ikke igen, når den er
    gemt som Booket (Cisco)).
    documented (_documented_links): en ikke-SIGNED række, som forrige udgave af overblikket allerede havde parret som næste
    periode på ny kontrakt (samme ident, samme nye kontrakt og slutdato, den gamle linje med samme slutdato), parres igen uden
    krav om samme serviceniveau (review AFL-290-2) – kun når netop én aktuel linje har den gamle slutdato."""
    old = {id(o) for o, _ in superseded}
    groups = collections.defaultdict(list)
    for r in rows:
        if (r['src'] == 'cisco' and not r['minor'] and history._norm(r['instance']) and r['end_iso'] and not _cancelled(r)
                and id(r) not in drop):
            groups[(history._norm(r['instance']), r['category'])].append(r)
    claims = collections.defaultdict(list)
    for g in groups.values():
        if len(g) < 2:
            continue
        current = [r for r in g if not signed(r) and id(r) not in old]
        for nxt in g:
            if id(nxt) in old:
                continue
            k = nxt['contract'].strip().upper()
            cand = [r for r in current if r is not nxt]
            lv = lambda r: level_link.norm(r.get('service_level') or r.get('level'))
            # Ikke-SIGNED (efter periodeskiftet): kræver altid samme serviceniveau, så en samtidig kontrakt aldrig ses som
            # næste periode. SIGNED: serviceniveauet afgør kun, når instansen har flere aktuelle linjer (punkt 2).
            ident = nxt.get('ident') or ('I:' + history._norm(nxt['instance']))
            doc = [d for d in documented.get(ident, ()) if (d[1] is None or d[1] == k)
                   and (d[2] is None or periods.same(d[2], nxt['end_iso']))] if not signed(nxt) else []
            if doc:   # den dokumenterede relation fra forrige udgave (også ved ændret serviceniveau)
                # Den gamle linje: samme slutdato og – når relationen kom fra cisco_next – præcis den gamle kontrakt. Er der
                # stadig flere (fx to kontrakter med samme udløb, og relationen kendes kun fra periodehistorikken), afgør
                # serviceniveauet som ellers (review AFL-290-4, P1). Intet gættes: ellers parres intet.
                cand = [r for r in cand if any(periods.same(r['end_iso'], d[0]) and (d[3] is None or r['contract'].strip().upper() == d[3])
                                               for d in doc)]
                if len(cand) > 1:
                    cand = [r for r in cand if lv(r) == lv(nxt)]
            elif len(cand) > 1 or not signed(nxt):
                cand = [r for r in cand if lv(r) == lv(nxt)]
            if len(cand) != 1:
                continue
            cur = cand[0]
            gap = _gap(cur['end_iso'], nxt.get('_start'))
            if (cur['contract'].strip().upper() == k or gap is None or not CISCO_GAP[0] <= gap <= CISCO_GAP[1]
                    or (signed(nxt) and cur.get('cisco_next'))):
                continue
            claims[id(cur)].append((cur, nxt))
    for lst in claims.values():
        if len(lst) != 1:   # flere rækker peger på samme linje – intet gættes
            continue
        cur, nxt = lst[0]
        if signed(nxt):
            cur['cisco_next'] = f"{nxt['_start'][:10]}|{nxt['end_iso'][:10]}|{nxt['contract'].strip()}"
            drop.add(id(nxt))
        else:
            superseded.append((cur, nxt))


CISCO_LINK_GAP = 1   # #257 del 2: "sammenhængende datoer" læst strengt – den nye starter dagen efter den gamles slutdato
_NO_INST = ('', '-', '--', '–', 'N/A')


def _one_inst(v):
    """#257 del 2: ét instansnummer fra Ciscos felt "Renewed From Instance"/"Renewed To Instance" (normaliseret). Tomt felt -> ''.
    Flere numre i feltet -> None (flertydigt – intet gættes)."""
    s = str(v or '').strip()
    if s.upper() in _NO_INST:
        return ''
    return None if re.search(r'[\s,;/|]', s) else history._norm(s)


def _all_inst(v):
    """Review AFL-293-2 fund 5: alle instansnumre i Ciscos felt (også når der står flere) – til entydighedskontrollen."""
    s = str(v or '').strip()
    if s.upper() in _NO_INST:
        return set()
    return {history._norm(x) for x in re.split(r'[\s,;/|]+', s) if x.strip() and x.strip().upper() not in _NO_INST}


def _takeover(r):
    """#257 del 2 / #255 beslutning 5: en takeover-række har maskeret kunde-ID og afgør aldrig "samme kunde"."""
    return recon.is_takeover(r.get('_takeover'))   # #261: reglen står kun i recon


def _renewed_pairs(rows, drop, superseded, signed):
    """#257 del 2 (beslutning 3 på #253 og ejerens svar 09-11-2026, issuecomment-6745480035): Cisco har selv fornyet en gammel
    instans til en ny – den nye rækkes "Renewed From Instance" er den gamle instans, eller den gamles "Renewed To Instance" er den
    nye. Automatisk kobling kun når ALT passer:
    * begge instanser har netop én række i Ciscos eksport (samme type), og ingen anden række peger på samme gamle eller nye,
    * Ciscos felter modsiger ikke hinanden (et udfyldt felt skal pege på den anden instans; flere numre i feltet = flertydigt),
    * samme kontrakt (udfyldt) og samme kunde: samme End Customer ID og End Customer Name – og ingen af rækkerne er en
      takeover-række (maskeret kunde-ID, #255 beslutning 5),
    * den nye starter dagen efter den gamles slutdato (CISCO_LINK_GAP), og den gamle har ikke allerede en næste periode.
    SIGNED: den nye periode lægges på den gamle linje som cisco_next 'start|slut||instans' (Booket (Cisco) · ny instans) og er
    ikke selv en linje. Ikke SIGNED (Cisco har skiftet periode): et "superseded"-par som #204 – den gamle periode vises ikke igen,
    når den er gemt som Booket (Cisco); den nye får _link_from (den gamle instans). Ændret SKU, serie eller antal forhindrer ikke
    koblingen. Ellers kobles intet (linjerne som i dag; forslag med bekræftelse er del 3)."""
    cisco = [r for r in rows if r['src'] == 'cisco' and history._norm(r['instance'])]
    if not any(r.get('_rfrom') or r.get('_rto') for r in cisco):
        return
    count = collections.Counter((history._norm(r['instance']), r['category']) for r in cisco)
    one = {(history._norm(r['instance']), r['category']): r for r in cisco
           if not r['minor'] and r['end_iso'] and not _cancelled(r) and id(r) not in drop}
    taken_old = {id(o) for o, _ in superseded}
    taken_new = {id(n) for _, n in superseded}
    # Review AFL-293-2 fund 5: ALLE henvisninger registreres først – også fra rækker, der ikke selv kan kobles (en instans med
    # flere rækker, minor, annulleret, flere numre i feltet). En gammel instans, som en anden instans også peger på, kobles ikke.
    to_old, to_new = collections.defaultdict(set), collections.defaultdict(set)   # (instans, type) -> instanser, der peger på den
    for r in cisco:
        me = history._norm(r['instance'])
        for fld, bucket in (('_rfrom', to_old), ('_rto', to_new)):
            for other in _all_inst(r.get(fld)):
                bucket[(other, r['category'])].add(me)
    pairs, amb = {}, set()
    for r in cisco:
        me = (history._norm(r['instance']), r['category'])
        for fld, is_new in (('_rfrom', True), ('_rto', False)):
            raw = r.get(fld)
            if not str(raw or '').strip():
                continue
            other = _one_inst(raw)
            if other is None:   # flere numre i feltet – rækken kobles ikke
                amb.add(id(r))
                continue
            if not other:
                continue
            o = one.get((other, r['category']))
            if o is None or o is r or count[(other, r['category'])] != 1 or count[me] != 1 or one.get(me) is not r:
                continue
            old, new = (o, r) if is_new else (r, o)
            pairs[(id(old), id(new))] = (old, new)
    for (io, inw), (old, new) in pairs.items():
        oi, ni = history._norm(old['instance']), history._norm(new['instance'])
        if (to_old[(oi, old['category'])] - {ni}) or (to_new[(ni, new['category'])] - {oi}) or io in amb or inw in amb:
            continue   # en anden instans peger på samme gamle eller nye, eller et felt har flere numre – intet gættes
        f, t = _one_inst(new.get('_rfrom')), _one_inst(old.get('_rto'))
        if (f and f != oi) or (t and t != ni):
            continue   # Ciscos felter modsiger hinanden
        k = old['contract'].strip().upper()
        if not k or k != new['contract'].strip().upper():
            continue
        cid, cname = str(old.get('customer_id') or '').strip(), str(old.get('customer') or '').strip().casefold()
        if (not cid or cid != str(new.get('customer_id') or '').strip() or not cname
                or cname != str(new.get('customer') or '').strip().casefold() or _takeover(old) or _takeover(new)):
            continue
        if signed(old) or old.get('cisco_next') or io in taken_old or inw in taken_new or id(new) in drop:
            continue
        if _gap(old['end_iso'], new.get('_start')) != CISCO_LINK_GAP:
            continue
        if signed(new):
            old['cisco_next'] = f"{new['_start'][:10]}|{new['end_iso'][:10]}||{new['instance'].strip()}"
            drop.add(id(new))
        else:
            superseded.append((old, new))
            new['_link_from'] = old['instance'].strip()


# #260 (ejerens beslutning 6 på #255 og svarene 10-11-2026): en Service-/Licenslinje, der er forsvundet fra Ciscos komplette eksport
# (in_latest=0, ccwr_lines.confirm), bliver i overblikket som "Forsvundet hos Cisco", så længe slutdatoen ligger højst 12 måneder
# tilbage (PYRR) – også med slutdato i fremtiden (FYRR). Den tæller med den fælles regel, til teamet sætter Booket eller Fravalgt.
# Samme definition som Datakontrol kontrol 6 (#208): enheden (history.ident) findes ikke i Ciscos seneste eksport. Ikke forsvundet:
# minor-linjer (også #200's nul-linjer), linjer med en efterfølger (samme enhed i seneste eksport – samme eller ny kontrakt, #204/#257
# del 1 – eller Ciscos kobling til en ny instans, #257 del 2, KUN når den fælles regel godkender koblingen eller den er dokumenteret –
# review AFL-299-2 fund 1) og takeover-linjer (#261). Pr. enhed bruges kun den seneste periode.
GONE_MONTHS = 12


def gone_cutoff(today=None):
    """Den tidligste slutdato, en forsvundet linje vises med (12 måneder tilbage – samme grænse som PYRR)."""
    return recon.add_months(today or datetime.date.today(), -GONE_MONTHS).isoformat()


def _takeover_text(v):
    return _takeover({'_takeover': v})


GONE_SELECT = ('SELECT line_key,category,end_customer_name,end_customer_id,end_customer_gu,end_customer_gu_name,product,description,serial,'
               'instance,parent_instance,parent_serial,major_minor,contract_id,status,end_date_iso,last_date_of_support_iso,service_level,quantity,'
               "COALESCE(start_date_iso,'') AS start_date_iso,"
               "COALESCE(json_extract(raw,'$.\"Reason for ineligibility\"'),'') AS inelig,"
               "COALESCE(related_sub_id,'') AS related_sub,"
               "COALESCE(json_extract(raw,'$.\"Renewed From Instance\"'),'') AS rfrom,"
               "COALESCE(json_extract(raw,'$.\"Renewed To Instance\"'),'') AS rto,"
               "COALESCE(json_extract(raw,'$.\"Potential Takeover\"'),'') AS takeover,"
               "COALESCE(last_seen,'') AS last_seen,last_import_id ")


def gone_lines(c, today=None):
    """#260: de forsvundne linjer, der vises i overblikket – [dict med samme felter som Ciscos linjer + 'gone']. Kun aflæsning."""
    lo = gone_cutoff(today)
    try:
        cand = [dict(r) for r in c.execute(GONE_SELECT + "FROM ccwr_lines WHERE in_latest=0 AND category IN ('service','license') "
                                           "AND COALESCE(end_date_iso,'')>=? AND lower(trim(COALESCE(major_minor,''))) NOT LIKE 'minor%'", (lo,))]
    except sqlite3.OperationalError:
        return []
    if not cand:
        return []
    live = {history.ident(inst, ser, prod) for inst, ser, prod in
            c.execute("SELECT instance,serial,product FROM ccwr_lines WHERE in_latest=1 AND category IN ('service','license')")}
    best = {}
    for r in cand:
        ident = history.ident(r['instance'], r['serial'], r['product'])
        if not ident or ident in live or _takeover_text(r['takeover']):
            continue
        # Ciscos kobling til en ny instans (#257 del 2) vurderes IKKE her på felterne alene (review AFL-299-2 fund 1): det sker i
        # _rebuild med den fælles regel (_renewed_pairs via _gone_renewed) og den dokumenterede kobling (_cisco_links).
        cur = best.get(ident)
        if cur is None or (r['end_date_iso'] or '', r['last_seen'] or '') > (cur['end_date_iso'] or '', cur['last_seen'] or ''):
            best[ident] = r
    if not best:
        return []
    marks = {}
    try:   # importen, der registrerede enheden som forsvundet (Datakontrol kontrol 6 bruger samme historik)
        for cat, ident, iid in c.execute("SELECT category,ident,MAX(import_id) FROM ccwr_history WHERE field='gone' GROUP BY category,ident"):
            marks[(cat, ident)] = iid
    except sqlite3.OperationalError:
        pass
    out = []
    for ident, r in best.items():
        iid = marks.get((r['category'], ident))
        if iid is None and r['last_import_id'] is not None:
            row = c.execute('SELECT MIN(id) FROM ccwr_imports WHERE id>? AND counts LIKE ?', (r['last_import_id'], f'%"{r["category"]}"%')).fetchone()
            iid = row[0] if row else None
        r['gone'] = f"{str(r['last_seen'] or '')[:10]}|{iid if iid is not None else ''}"
        out.append(r)
    out.sort(key=lambda r: r['line_key'])
    return out


def _gone_renewed(gone_rows, live_rows):
    """#260 (review AFL-299-2 fund 1): de forsvundne linjer, som Cisco har fornyet til en ny instans efter den FÆLLES regel
    (_renewed_pairs, #257 del 2: entydige henvisninger uden modsigelser, samme kontrakt og kunde, ingen takeover, start dagen efter).
    En henvisning i Ciscos felter alene er ikke nok. Reglen køres på kopier af de relevante rækker – intet på linjerne ændres.
    live_rows skal være HELE det levende grundlag fra før _pair_periods (review AFL-299-4), også rækker, der siden er skjult.
    Returnerer id'er på de forsvundne rækker (gone_rows), der er den gamle del af en godkendt kobling."""
    gi = {history._norm(r['instance']) for r in gone_rows if history._norm(r['instance'])}
    if not gi:
        return set()
    refs = lambda r: _all_inst(r.get('_rfrom')) | _all_inst(r.get('_rto'))
    rel = set(gi)
    for r in gone_rows:
        rel |= _all_inst(r.get('_rto'))
    live = [r for r in live_rows if r['src'] == 'cisco']
    for r in live:
        if refs(r) & gi:
            rel.add(history._norm(r['instance']))
    # alle rækker for de relevante instanser og alle rækker, der henviser til dem (til entydighedskontrollen)
    cand = [r for r in live if history._norm(r['instance']) in rel or refs(r) & rel]
    orig = list(gone_rows) + cand
    # Kopierne får tilstanden fra før parringen: _pair_periods sætter cisco_next/_link_from/_linked på de levende rækker
    copies = [dict(r) for r in gone_rows] + [{**{k: v for k, v in r.items() if k not in ('_link_from', '_linked')}, 'cisco_next': ''}
                                             for r in cand]
    drop, sup = set(), []
    _renewed_pairs(copies, drop, sup, lambda r: str(r.get('cisco_status') or '').strip().upper() == CISCO_SIGNED)
    olds = {id(o) for o, _ in sup}
    return {id(o) for o, cp in zip(orig, copies)
            if o.get('gone') and (id(cp) in olds or (cp.get('cisco_next') and not o.get('cisco_next')))}


def gone_info(c, gone):
    """#260: {'last_seen': ÅÅÅÅ-MM-DD, 'import': {'filename', 'imported'} eller None} for kolonnen gone. Kun aflæsning."""
    seen, _, iid = str(gone or '').partition('|')
    imp = None
    if iid.strip().isdigit():
        row = c.execute('SELECT filename,imported FROM ccwr_imports WHERE id=?', (int(iid),)).fetchone()
        if row:
            imp = {'filename': row[0] or '', 'imported': str(row[1] or '')[:10]}
    return {'last_seen': seen, 'import': imp}


def _cisco_links(c, shifted=None):
    """#257 del 2: Ciscos fornyelser til en ny instans, hvor periodeskiftet er gennemført – {ny instans (normaliseret): gammel
    instans}. Kilder: shifted (skiftet i denne ombygning, _link_shift), den forrige udgaves cisco_from på den nye linje (skiftet i en
    tidligere ombygning) og periodehistorikken (den gamle periode gemt med meta renewed_to – uanset kilde: Booket (Cisco), egen status
    eller PMC-status; review AFL-293-2 fund 2). Review AFL-293-4: forrige udgaves cisco_next ALENE er ikke nok – opfylder skiftet ikke
    periodereglen (fx en ændret slutdato), er den gamle periode ikke gemt, og så bliver den gamle linje stående. Peger flere gamle på
    samme nye, bruges ingen (intet gættes)."""
    found = collections.defaultdict(set)
    for new, old in (shifted or {}).items():
        found[new].add(old)
    try:   # efter skiftet: den nye linje bar koblingen i den forrige udgave (også når intet blev gemt i historikken)
        for inst, frm in c.execute("SELECT instance,cisco_from FROM renewal_rows WHERE minor=0 AND src='cisco' AND COALESCE(cisco_from,'')<>''"):
            if history._norm(inst):
                found[history._norm(inst)].add(str(frm).strip())
    except sqlite3.OperationalError:
        pass
    try:
        for key, meta in c.execute("SELECT key,meta FROM period_history WHERE kind='line' AND meta LIKE '%renewed_to%'"):
            try:
                m = json.loads(meta or '{}')
            except ValueError:
                continue
            if m.get('renewed_to') and str(key).startswith('I:'):
                found[history._norm(m['renewed_to'])].add(str(m.get('instance') or key[2:]).strip())
    except sqlite3.OperationalError:
        pass
    out = {}
    for new, olds in found.items():
        norm = {history._norm(o) for o in olds}
        if len(norm) == 1:
            out[new] = sorted(olds)[0]
    return out


def _link_shift(c, rows, drop, superseded):
    """#257 del 2: periodeskiftet efter Ciscos fornyelse til en ny instans. Den forrige udgave af overblikket viste den gamle linje
    med Ciscos nye instans (cisco_next med fjerde felt), og Cisco viser nu den nye instans' periode som nuværende (ikke SIGNED,
    slutdatoen = den tidligere SIGNED-periodes). Så gemmes den gamle periode under den gamle instans – som #204:
    * booked {gammel ident: (gammel periode, række)}: perioden var Booket (Cisco) -> Booket med kilden 'cisco',
    * edits {gammel ident: (egen rettelse, række)}: linjens egen status/kommentar for den gamle periode (uden PMC-række) flyttes til
      historikken (_roll) – også når perioden ikke var Booket (Cisco), fx en Booket- eller Fravalgt-status.
    Rækken er den gamle linje fra den forrige udgave (meta med renewed_to = den nye instans). Intet overføres til den nye periode.
    Står den gamle instans stadig som en linje, der ikke er parret med den nye (superseded), skiftes intet (#257 krav 2)."""
    prev = {}
    try:
        c2 = c.execute("SELECT * FROM renewal_rows WHERE minor=0 AND src='cisco' AND cisco_next LIKE '%|%|%|%'")
        names = [d[0] for d in c2.description]
        for x in c2:
            r = dict(zip(names, x))
            new = cisco_next_instance(r)
            if new:
                prev.setdefault(history._norm(new), []).append(r)
    except sqlite3.OperationalError:
        return {}, {}, {}
    if not prev:
        return {}, {}, {}
    booked, edits, shifted = {}, {}, {}
    live = collections.defaultdict(list)
    for x in rows:
        if x['src'] == 'cisco' and not x['minor'] and id(x) not in drop:
            live[x['ident']].append(x)
    for r in rows:
        olds = prev.get(history._norm(r['instance'])) if r['src'] == 'cisco' and not r['minor'] and id(r) not in drop else None
        if not olds or len(olds) != 1 or str(r.get('cisco_status') or '').strip().upper() == CISCO_SIGNED:
            continue
        o = olds[0]
        nx = cisco_next(o)
        if not nx or not periods.same(r['end_iso'], nx[1]) or o['ident'] == r.get('ident'):
            continue
        if any(not any(a is x and b is r for a, b in superseded) for x in live.get(o['ident'], ())):
            continue   # den gamle instans står stadig som en linje, der ikke er parret med den nye
        old = dict(o, renewed_to=cisco_next_instance(o), end_iso=r['end_iso'])
        shifted[history._norm(r['instance'])] = str(o.get('instance') or '').strip()   # skiftet er gennemført (review AFL-293-4)
        if cisco_booked(o):
            booked[o['ident']] = (o['end_iso'] or '', old)
        if o.get('pmc_id') is None:
            e = c.execute('SELECT * FROM renewal_edits WHERE ident=?', (o['ident'],)).fetchone()
            if e:
                e = dict(zip([d[0] for d in c.execute('SELECT * FROM renewal_edits LIMIT 0').description], e))
                per = str(e.get('period') or '')
                if (e.get('customer_status') or e.get('comment')) and (not per or periods.same(per, o['end_iso'])):
                    e['period'] = per or o['end_iso']
                    edits[o['ident']] = (e, old)
    return booked, edits, shifted


def _pair_periods(c, rows, links=True):
    """#204: Ciscos rækker for samme kontrakt + instans (og type), hvor den næste række starter 1–30 dage efter den forriges
    slutdato (krav 1). Returnerer (rows, cisco_booked):
    * Næste række er SIGNED: dens periode lægges på den nuværende række som cisco_next ('start|slut'), og SIGNED-rækken er
      ikke en linje i overblikket (krav 5 – den tæller aldrig selv og vises kun under hovedlinjen).
    * Periodeskift (krav 6): sidste udgave af overblikket viste linjen som Booket (Cisco), og Cisco viser nu den nye periode
      som nuværende (slutdatoen = den tidligere SIGNED-rækkes). Så er den gamle periode Booket (Cisco): cisco_booked
      {ident: (gammel periode, gammel række)} gemmes i periodehistorikken i samme transaktion som den nye liste (_roll).
      Står den gamle periode stadig i Ciscos eksport (ikke SIGNED), vises den ikke som egen linje, når den er gemt sådan –
      så tælles den kun én gang (via historikken).
    Forsvinder SIGNED-rækken før periodeskiftet, er der intet cisco_next, og intet er skrevet (krav 7). Minor-linjer og
    annullerede rækker parres ikke."""
    drop, superseded = _next_pairs(rows, _documented_links(c))
    for old, new in superseded:   # #257 krav 2: parrede perioder (samme eller ny kontrakt) – til _old_period_present
        old.setdefault('_linked', set()).add(id(new))
        new.setdefault('_linked', set()).add(id(old))
    # Periodeskift: den forrige udgave af overblikket (tabellen findes stadig, indtil den nye er bygget)
    prev = {}
    try:
        for ident, end, nx, st, nav in c.execute("SELECT ident,end_iso,cisco_next,customer_status,nav FROM renewal_rows "
                                                  "WHERE minor=0 AND src='cisco' AND COALESCE(cisco_next,'')<>''"):
            if cisco_booked({'cisco_next': nx, 'customer_status': st, 'nav': nav}):
                prev[ident] = (end or '', cisco_next({'cisco_next': nx})[1])
    except sqlite3.OperationalError:
        pass
    # links=False: Datakontrol (#208) – Ciscos rene data, uændret af del 2
    booked, link_edits, shifted = _link_shift(c, rows, drop, superseded) if links else ({}, {}, {})   # #257 del 2: periodeskift til en ny instans (gemmes under den gamle)
    for r in rows:
        pv = prev.get(r['ident'])
        # Periodeskiftet registreres, uanset om den nye periode selv har en SIGNED-række (cisco_next) for endnu en periode
        # (review af PR #206, P1) – ellers forsvinder den gamle Booket (Cisco)-periode af historikken og kvartalets tal.
        if (pv and id(r) not in drop and r['src'] == 'cisco' and not r['minor']
                and periods.is_new(pv[0], r['end_iso']) and periods.same(r['end_iso'], pv[1])):
            booked[r['ident']] = (pv[0], r)
    if superseded:
        saved = collections.defaultdict(list)
        try:
            for key, per in c.execute("SELECT key,period FROM period_history WHERE kind='line' AND source=?", (CISCO_SOURCE,)):
                saved[key].append(per)
        except sqlite3.OperationalError:
            pass
        for old, new in superseded:
            pers = saved.get(old['ident'], []) + ([booked[old['ident']][0]] if old['ident'] in booked else [])
            if any(periods.same(old['end_iso'], p) for p in pers):
                drop.add(id(old))
        # #257 del 2 (review AFL-293-2 fund 3 og AFL-293-4): Cisco har fornyet til en ny instans, den gamle række står stadig (fx
        # EXPIRED), og periodeskiftet er gennemført (i denne ombygning, eller tidligere: forrige udgaves cisco_from eller historikken)
        # – så er den gamle periode afsluttet og gemt (Booket (Cisco), egen status eller PMC-status via den nye linje). Den gamle
        # række vises ikke igen. Er skiftet IKKE gennemført (fx ændret slutdato), bliver den gamle linje stående med sine værdier.
        documented = _cisco_links(c, shifted) if links and any(n.get('_link_from') for _, n in superseded) else {}
        for old, new in superseded:
            if new.get('_link_from') and (old['ident'] in booked or old['ident'] in link_edits or
                                          history._norm(documented.get(history._norm(new['instance']), '')) == history._norm(old['instance'])):
                drop.add(id(old))
    return [r for r in rows if id(r) not in drop], booked, link_edits, shifted


def rebuild(db, force=False):
    """(Re)build renewal_rows when a source has changed. Returns True if rebuilt.
    v1.21.3: bygges overblikket allerede om i en anden tråd, venter søgning og gem ikke – de bruger den nuværende liste."""
    if not _LOCK.acquire(blocking=False):
        try:
            with sqlite3.connect(db) as c:
                # klar = listen findes og har de nye kolonner (ellers venter vi på første ombygning efter opdateringen)
                have = {x[1] for x in c.execute('PRAGMA table_info(renewal_rows)')}
                ready = 'stext' in have and 'cisco_next' in have and 'card_key' in have and 'next_n' in have and 'deb_no' in have and 'kon_label' in have and 'hk' in have   # #295 B1; #204/#229/#257: forespørgslerne læser dem
        except sqlite3.OperationalError:
            ready = None
        if ready and not force:
            return False
        _LOCK.acquire()
    try:
        return _rebuild(db, force)
    finally:
        _LOCK.release()


SRC_SAME_DEBITOR = kundekort.SRC_SAME_DEBITOR   # #295 (E5): afløser "Samme kunde (andre Cisco-konti)" (#228)
SRC_SAME_KONCERN = kundekort.SRC_SAME_KONCERN   # #295 (E5): afløser "Samme koncern" (Ciscos GU)
card_owner = kundekort.card_owner              # #228's uafgjort-regel (flest linjer -> seneste startdato -> tom)


def _merge_states(selections):
    """Servicetilstand for flere PMC-rækker – samme regel som navstate.load: tomme ignoreres, forskellige giver "Blandet"."""
    st = ''
    for sel in selections:
        v = navstate.label(sel)
        if v:
            st = v if st in ('', v) else navstate.MIXED
    return st


def _old_period_present(by_ident, cisco_roll, r, per):
    """#257 del 1, krav 2 (ejerens beslutning 2 på #255): et periodeskift på linjen r for den gamle periode per må kun ske, når
    den gamle række er væk fra Ciscos eksport eller parret med r. True = en anden linje med samme ident står stadig i eksporten
    med netop den periode og er ikke parret med r (fx en samtidig kontrakt eller en SIGNED-række på ny kontrakt, der ikke kunne
    parres entydigt). Så flyttes intet til periodehistorikken, og r viser ikke den gamle periodes værdi."""
    cb = cisco_roll.get(r['ident'])
    if cb and periods.same(cb[0], per):   # #204: perioden var Booket (Cisco), og Cisco har skiftet periode
        return False
    linked = r.get('_linked') or ()
    return any(o is not r and id(o) not in linked and periods.same(o['end_iso'], per) for o in by_ident.get(r['ident'], ()))


RESTORE_SOURCES = ('program', 'pmc-ark')   # #257 krav 3: kun værdier, et periodeskift har flyttet (ikke 'cisco')


def _restore_plan(c, by_ident, cisco_roll, roll_edit, roll_pmc):
    """#257 del 1, krav 3 (ejerens beslutning 2 på #255 og svaret 09-11-2026): status og kommentar, som et for tidligt
    periodeskift har flyttet til periodehistorikken, mens den gamle periode stadig er linjens nuværende, føres tilbage – kun i
    tomme felter, status og kommentar hver for sig. En ny værdi bliver stående. Intet slettes: historikposten bevares.
    En post genskabes, når netop én linje med samme ident har periodens slutdato som sin nuværende, linjen ikke er fortsat af
    en nyere, parret periode (så er historikken rigtig), og fejlens årsag findes: en anden, ikke-parret række med samme ident
    og senere periode, eller Ciscos næste periode på en ny kontrakt (nu parret). Hver genskabelse logges (period_restored) og sker kun
    én gang pr. ident og periode – også hvis brugeren senere tømmer feltet. Returnerer [(linje, historikpost, felter)]."""
    rolling = set(roll_edit) | {r['ident'] for _, r, _, _ in roll_pmc.values()}
    idents = [k for k in by_ident if k and k not in rolling]
    hist = collections.defaultdict(list)
    try:
        for i in range(0, len(idents), 500):
            part = idents[i:i + 500]
            for hid, key, per, st, cm, src in c.execute(
                    f"SELECT id,key,period,status,comment,source FROM period_history WHERE kind='line' AND key IN "
                    f"({','.join('?' * len(part))}) AND source IN ({','.join('?' * len(RESTORE_SOURCES))}) ORDER BY period DESC,id",
                    part + list(RESTORE_SOURCES)):
                hist[key].append({'id': hid, 'period': per, 'customer_status': st or '', 'comment': cm or '', 'source': src})
        done = {(k, p) for k, p in c.execute("SELECT entity_key,period FROM activity_log WHERE action='period_restored'")} if hist else set()
    except sqlite3.OperationalError:
        return []
    plan, used = [], set()
    for ident, entries in hist.items():
        rs = [r for r in by_ident[ident] if r['src'] == 'cisco' and not r['minor']]
        for h in entries:
            cb = cisco_roll.get(ident)
            if (ident, h['period']) in done or (cb and periods.same(cb[0], h['period'])):
                continue
            hits = [o for o in rs if periods.same(o['end_iso'], h['period'])]
            if len(hits) != 1:
                continue
            o = hits[0]
            if any(id(x) in (o.get('_linked') or ()) and x['end_iso'] > o['end_iso'] for x in rs):
                continue   # perioden er fortsat af en nyere, parret periode – historikken er rigtig
            # Kun når fejlens årsag findes: en anden række med samme ident og en senere periode, som ikke er parret med
            # linjen (samtidig kontrakt), eller Ciscos næste periode på en ny kontrakt, som nu er parret (cisco_next). Ellers
            # er historikposten ikke fra et for tidligt periodeskift og røres ikke.
            later = cisco_next(o)
            cause = (cisco_next_contract(o) and later and periods.is_new(h['period'], later[1])) or any(
                x is not o and id(x) not in (o.get('_linked') or ()) and periods.is_new(h['period'], x['end_iso']) for x in rs)
            if not cause:
                continue
            # Pr. felt (review AFL-290-2, P1): status og kommentar kan ligge i hver sin historikpost (v1.23.1: hver sin periode).
            # Nyeste post først; et felt genskabes højst én gang pr. linje.
            fields = [(f, h[f]) for f in ('customer_status', 'comment')
                      if h[f].strip() and not str(o.get(f) or '').strip() and (id(o), f) not in used]
            if fields:
                used.update((id(o), f) for f, _ in fields)
                plan.append((o, h, fields))
    return plan


def _restore_write(c, plan):
    """#257 krav 3: skriv genskabelsen (i ombygningens skrivetransaktion). Kun felter, der stadig er tomme (en rettelse gemt
    imens vinder). PMC-linjer: PMC-rækken med periodens dato (forrangen som før periodeskiftet, når værdien kom fra
    programmet). Andre linjer: linjens egen rettelse (renewal_edits). Returnerer False, hvis noget ikke kunne skrives (så
    gemmes intet fingeraftryk, og næste ombygning viser det rigtige)."""
    ok = True
    for o, h, fields in plan:
        per = h['period']
        for f, v in fields:
            if o.get('pmc_id') is not None:
                cur = c.execute(f'SELECT {f},customer,product,serial,instance FROM pmc_rows WHERE id=?', (o['pmc_id'],)).fetchone()
                if not cur or str(blanks.clean(cur[0] or '')).strip():
                    ok = False
                    continue
                col = 'st_period' if f == 'customer_status' else 'cm_period'
                c.execute(f'UPDATE pmc_rows SET {f}=?,{col}=? WHERE id=?', (v, per, o['pmc_id']))
                if h['source'] == 'program':   # forrangen gjaldt perioden, før den blev flyttet (_roll fjernede den)
                    key = '|'.join(str(x or '') for x in cur[1:5])
                    now = datetime.datetime.now().isoformat(timespec='seconds')
                    c.execute('INSERT INTO field_overrides(line_key,field,value,changed,period) VALUES(?,?,?,?,?) '
                              'ON CONFLICT(line_key,field) DO NOTHING', (key, f, v, now, per))
            else:
                cur = c.execute(f'SELECT {f} FROM renewal_edits WHERE ident=?', (o['ident'],)).fetchone()
                if cur and str(cur[0] or '').strip():
                    ok = False
                    continue
                c.execute(f'INSERT INTO renewal_edits(ident,{f},changed,period) VALUES(?,?,?,?) ON CONFLICT(ident) DO UPDATE SET '
                          f'{f}=excluded.{f},period=excluded.period', (o['ident'], v, datetime.datetime.now().isoformat(timespec='seconds'), per))
            activity.log(c, 'period_restored', 'line', o['ident'], field=f, new=v, period=per[:10], customer=o.get('customer') or '',
                         source='automatisk', details={'history_id': h['id'], 'source': h['source']})
    return ok


def _pmc_binding(c, prow):
    """#257 del 1 (ejerens beslutning 08-11-2026): PMC-rækker med serviceniveau kobles til den ene Cisco-linje med samme
    instansnummer og serviceniveau – er der flere, den med rækkens slutdato ([D Item End Date], ellers udløbsdatoen).
    Kandidaterne er Ciscos linjer i seneste eksport (Service/Licenser) med instansnummeret – undtagen en SIGNED-række, der
    lægges på en anden linje som næste periode (#204 – den er ingen linje og kan ikke få PMC-rækken). Rækker på samme kontrakt +
    instans, hvor den nyere fortsætter den ældre, er én fornyelse og vælges samlet (de får samme PMC-række som i dag).
    Returnerer (bound, free, nav_extra):
    * bound: line_key -> PMC-række (første række, hvis flere rækker peger på samme linje – som i dag),
    * free: instansnummer -> første række, der IKKE blev koblet sådan (uden serviceniveau, ingen eller flere mulige linjer):
      den følger instansnummeret som før til de linjer, der ikke har fået en koblet række,
    * nav_extra: Servicetilstand (E) for netop de linjer og instanser, reglen har ændret (navstate.lookup_line).
    Intet gættes, og intet gemmes."""
    lvl_rows = [r for r in prow if history._norm(r['instance']) and level_link.norm(r['service'])]
    by_inst = collections.defaultdict(list)
    if lvl_rows:
        want = {}
        for r in lvl_rows:
            n = history._norm(r['instance'])
            for k in {n, n + '.0', str(r['instance']).strip(), str(r['instance']).strip().upper()}:
                want[k] = n
        keys, cand = list(want), []
        try:
            for i in range(0, len(keys), 500):
                part = keys[i:i + 500]
                cand += [{'src': 'cisco', 'line_key': x[0], 'category': x[1], 'instance': x[2] or '', 'level': x[3] or '',
                          'end_iso': x[4] or '', 'cisco_status': x[5] or '', 'contract': x[6] or '', '_start': x[7] or '',
                          'minor': 1 if str(x[8] or '').strip().casefold().startswith('minor') else 0}
                         for x in c.execute('SELECT line_key,category,instance,service_level,end_date_iso,status,contract_id,'
                                            "COALESCE(start_date_iso,''),major_minor FROM ccwr_lines WHERE in_latest=1 "
                                            f"AND category IN ('service','license') AND instance IN ({','.join('?' * len(part))})", part)]
        except sqlite3.OperationalError:
            cand = []
        # En SIGNED-række for næste periode er ingen linje (#204). Rækker på samme kontrakt + instans, hvor den nyere fortsætter
        # den ældre 1–30 dage efter (_next_pairs' "superseded"), er samme fornyelse: de vælges som én enhed og får samme
        # PMC-række – som i dag. Den gamle periodes status/kommentar håndteres af den almindelige periodelogik (_roll).
        drop, superseded = _next_pairs(cand, _documented_links(c))
        root = {}
        def find(x):
            while root.get(id(x), x) is not x:
                x = root[id(x)]
            return x
        for old, new in superseded:
            a, b = find(old), find(new)
            if a is not b:
                root[id(a)] = b
        units, seen = {}, set()
        for x in cand:
            if id(x) in drop or x['line_key'] in seen:
                continue
            seen.add(x['line_key'])
            u = units.setdefault(id(find(x)), {'inst': history._norm(x['instance']), 'keys': [], 'levels': set(), 'ends': set()})
            u['keys'].append(x['line_key'])
            u['levels'].add(level_link.norm(x['level']))
            u['ends'].add(str(x['end_iso'] or '')[:10])
        for u in units.values():
            by_inst[u['inst']].append(u)
    bound, picked, free, nav_line = {}, set(), {}, {}
    for r in prow:
        i = history._norm(r['instance'])
        if not i:
            continue
        lv, end = level_link.norm(r['service']), pmc._per(r.get('d_item_end')) or pmc._per(r['expiry'])
        u = level_link.pick(by_inst.get(i, []), lv, end, lambda u: lv if lv in u['levels'] else '',
                            lambda u: end if end in u['ends'] else '') if lv else None
        if u:
            for lk in u['keys']:
                bound.setdefault(lk, r)   # status/kommentar/værdi: første række som hidtil
                # Servicetilstand: ALLE rækker, der vælger samme fornyelse (review AFL-289-2, P1)
                nav_line.setdefault(lk, []).append(r['selection'])
            picked.add(r['id'])
        else:
            free.setdefault(i, r)
    # Servicetilstand: en koblet linje får tilstanden fra de PMC-rækker, der er koblet til netop den – samme sammenfletning som
    # navstate.load (tomme værdier ignoreres, forskellige giver "Blandet"). De øvrige linjer på en instans med koblede rækker får
    # kun de ikke-koblede rækkers. Andre instanser følger navstate.load uændret.
    nav_line = {lk: _merge_states(sels) for lk, sels in nav_line.items()}
    nav_inst = {history._norm(r['instance']): '' for r in bound.values()}
    for r in prow:
        i = history._norm(r['instance'])
        if i in nav_inst and r['id'] not in picked:
            nav_inst[i] = _merge_states([nav_inst[i], r['selection']])
    return bound, free, {'line': nav_line, 'inst': nav_inst}


def _rebuild(db, force):
    with sqlite3.connect(db, timeout=30) as c:
        c.row_factory = sqlite3.Row
        setup(db)
        fp = _fingerprint(c)
        have = c.execute("SELECT v FROM renewal_meta WHERE k='fp'").fetchone()
        exists = c.execute("SELECT name FROM sqlite_master WHERE name='renewal_rows'").fetchone()
        # #257 del 2 (review AFL-293-2 fund 1): en tabel fra en ældre udgave uden de nye kolonner genbruges aldrig
        cols = {x[1] for x in c.execute('PRAGMA table_info(renewal_rows)')} if exists else set()
        if not force and exists and have and have[0] == fp and {'cisco_from', 'next_n', 'deb_no', 'owner_qp', 'kon_label', 'gone', 'acc_id', 'hk'} <= cols:
            return False
        started = _dirty_start(c)  # før data læses
        today = datetime.date.today()
        canon = _employees(c)
        ea = eastate.load(c)
        nav = navstate.load(c)
        try:
            imp = c.execute('SELECT MAX(id) FROM pmc_imports').fetchone()[0]
        except sqlite3.OperationalError:
            imp = None
        # #252: et gemt PMC-ark fra før reglen kan have "-"/"N/A" – de læses som tomme felter (intet omskrives)
        prow = [blanks.clean_dict(dict(r), skip=('id',)) for r in c.execute('SELECT id,customer,product,serial,instance,expiry,owner,customer_status,comment,selection,'
                                            "opportunity,service,description,quantity,COALESCE(st_period,'') AS st_period,COALESCE(cm_period,'') AS cm_period,"
                                            "COALESCE(d_item_end,'') AS d_item_end FROM pmc_rows WHERE import_id=?", (imp,))] if imp else []
        # #257 del 1: en PMC-række med serviceniveau kobles til den ene Cisco-linje med samme instans + serviceniveau (ellers
        # slutdato). Ellers gælder den hidtidige regel (instansnummeret, ellers serienummeret) uændret – se level_link.
        bound, p_free, nav_x = _pmc_binding(c, prow)
        nav = (nav[0], nav[1], nav_x)
        p_inst, p_ser = {}, {}
        # #207 (ejerens regel 01-11-2026): opslaget på serienummer bevares (en fornyet licens får nyt instansnummer, men
        # beholder serienummer/PAK), men kun for PMC-rækker uden instansnummer, eller hvis rækkens eget instansnummer ikke
        # findes i Ciscos seneste eksport. Findes det, hører rækken til den linje og må ikke lånes af en anden.
        cisco_inst = navstate.cisco_instances(c, [r['instance'] for r in prow if str(r['instance'] or '').strip()])
        for r in prow:
            if history._norm(r['instance']):
                p_inst.setdefault(history._norm(r['instance']), r)   # instansnummeret findes i PMC-arket (så bruges serien ikke)
            if history._norm(r['serial']) and navstate.serial_fallback_ok(r['instance'], cisco_inst):
                p_ser.setdefault(history._norm(r['serial']), r)
        try:
            # v1.20.2: read the Cisco lines one at a time (no list of all lines in memory)
            lines = (r for r in c.execute(
                'SELECT line_key,category,end_customer_name,end_customer_id,end_customer_gu,end_customer_gu_name,product,description,serial,'
                'instance,parent_instance,parent_serial,major_minor,contract_id,status,end_date_iso,last_date_of_support_iso,service_level,quantity,'
                "COALESCE(start_date_iso,'') AS start_date_iso,"
                "COALESCE(json_extract(raw,'$.\"Reason for ineligibility\"'),'') AS inelig,"
                "COALESCE(related_sub_id,'') AS related_sub,"   # #258: L0SPT med Related Subscription ID
                # #257 del 2: Ciscos egen kobling mellem gammel og ny instans og takeover-mærket (maskeret kunde-ID)
                "COALESCE(json_extract(raw,'$.\"Renewed From Instance\"'),'') AS rfrom,"
                "COALESCE(json_extract(raw,'$.\"Renewed To Instance\"'),'') AS rto,"
                "COALESCE(json_extract(raw,'$.\"Potential Takeover\"'),'') AS takeover "
                "FROM ccwr_lines WHERE in_latest=1 AND category IN ('service','license')"))
        except sqlite3.OperationalError:
            lines = []
        lines = itertools.chain(lines, gone_lines(c, today))   # #260: forsvundne linjer (Forsvundet hos Cisco)
        try:
            groups = {r[0]: r[1] for r in c.execute("SELECT key,owner FROM cust_groups WHERE owner<>''")}
        except sqlite3.OperationalError:
            groups = {}
        edits = {r['ident']: dict(r) for r in c.execute('SELECT * FROM renewal_edits')}
        signals = _signals(c)

        used_pmc = set()
        rows = []
        roll_pmc, roll_edit, fill_period = {}, {}, {}  # v1.23.0: ny periode -> gammel værdi til historikken
        handover = {}  # #207: pmc_id -> (linje, egen rettelse), der overtager PMC-rækken via serienummer
        for ln in lines:
            ident = history.ident(ln['instance'], ln['serial'], ln['product'])
            i, s = history._norm(ln['instance']), history._norm(ln['serial'])
            if ln['line_key'] in bound:   # #257: rækken med samme instans + serviceniveau (+ slutdato)
                p, how = bound[ln['line_key']], 'instance'
            elif i and i in p_inst:       # hidtidig regel – men kun rækker, der ikke er koblet til en anden linje (#257)
                p = p_free.get(i)
                how = 'instance' if p else ''
            else:
                p, how = (p_ser[s], 'serial') if s and s in p_ser else (None, '')
            if p:
                used_pmc.add(p['id'])
            # v1.23.0: PMC-linjens status/kommentar hører til en tidligere periode, hvis Ciscos slutdato ligger mere end
            # 30 dage efter den periode (arkets udløbsdato eller den dato, programmets rettelse blev lavet for).
            # v1.23.1: status og kommentar vurderes hver for sig (hver sin periode)
            exp_p = pmc._per(p['expiry']) if p else ''
            old_s = bool(p and p['customer_status'] and periods.is_new(p['st_period'] or exp_p, ln['end_date_iso']))
            old_c = bool(p and p['comment'] and periods.is_new(p['cm_period'] or p['st_period'] or exp_p, ln['end_date_iso']))
            rule = recon.classify(ln, ea, nav, today)
            minor = 1 if str(ln['major_minor'] or '').strip().casefold().startswith('minor') else 0
            if minor and rule in recon.COUNTS:
                rule_counts = 0  # beslutning 14: minor-linjer vises kun under hovedenheden og tæller ikke selv
            else:
                rule_counts = 1 if rule in recon.COUNTS else 0
            rows.append({'ident': ident, 'src': 'cisco', 'category': ln['category'], 'customer': ln['end_customer_name'] or '',
                         'customer_id': str(ln['end_customer_id'] or ''), 'gu': str(ln['end_customer_gu'] or ''),
                         'acc_id': '' if rule == recon.TAKEOVER_RULE else str(ln['end_customer_id'] or '').strip(),   # #261
                         'gu_name': ln['end_customer_gu_name'] or '', 'product': ln['product'] or '', 'description': ln['description'] or '',
                         'serial': ln['serial'] or '', 'instance': ln['instance'] or '', 'parent_instance': ln['parent_instance'] or '',
                         'minor': minor, 'contract': ln['contract_id'] or '', 'cisco_status': ln['status'] or '', 'end_iso': ln['end_date_iso'] or '',
                         'ldos_iso': ln['last_date_of_support_iso'] or '', 'service_level': ln['service_level'] or '', 'rule': rule,
                         'counts': rule_counts,
                         'ea': eastate.lookup(ea[0], ea[1], ln['instance'], ln['serial'], ln['service_level']) or '',
                         'nav': navstate.lookup_line(nav, ln['line_key'], ln['instance'], ln['serial']) or '', 'in_pmc': how,
                         'pmc_id': p['id'] if p else None, 'owner': canon(p['owner']) if p else '', 'owner_src': 'PMC' if p and str(p['owner'] or '').strip() else '',
                         'value': _f(p['opportunity']) if p else None, 'customer_status': (p['customer_status'] or '') if p and not old_s else '',
                         'comment': (p['comment'] or '') if p and not old_c else '', 'line_key': ln['line_key'], 'quantity': ln['quantity'] or '',
                         'value_est': 0, 'inelig': str(ln['inelig'] or '').strip(), 'dear_optout': 0, 'value_est_amt': None, 'est_note': '',
                         'cisco_next': '', '_start': ln['start_date_iso'] or '',
                         'via_sub': recon.via_sub(ln) if rule == 'viasub' else '',   # #258
                         'cisco_from': '', '_rfrom': ln['rfrom'], '_rto': ln['rto'], '_takeover': ln['takeover'],   # #257 del 2
                         'gone': ln['gone'] if isinstance(ln, dict) else '',   # #260
                         '_p': p, '_ln': ln})
            r = rows[-1]
            if old_s or old_c:
                r['_roll'] = (p, old_s, old_c)   # #204: registreres først, når Ciscos perioder er parret (_pair_periods)
            # #207 (ejerens beslutning 01-11-2026): linjen fik sin egen rettelse, mens PMC-rækken hørte til en anden instans
            # (gammel og ny instans i samme fil). Når linjen nu finder PMC-rækken via serienummeret (den gamle instans er
            # væk), beholder den sin egen status/kommentar for sin nuværende periode. Rettelsen flyttes til PMC-rækken som
            # programmets forrang i _handover (samme sted, som en rettelse på en PMC-linje gemmes) – intet går tabt.
            # Kun når PMC-rækken har et (andet) instansnummer – det fornyede licens-tilfælde. NULL/tom tekst: se _own_fields.
            e = edits.get(ident) if p and how in ('serial', 'renewed') and history._norm(p['instance']) else None
            if _own_fields(e) and not (e.get('period') and periods.is_new(e['period'], ln['end_date_iso'])):
                if handover.setdefault(p['id'], (r, e, p))[0] is r:
                    for f in _own_fields(e):
                        r[f] = e[f]
            for k in _SHARED:  # v1.20.2: the same customer/product text is stored once, not once per line
                r[k] = sys.intern(r[k])
        # #204: Ciscos SIGNED-række for næste periode lægges på linjens nuværende periode (cisco_next) og er ikke en linje for
        # sig selv. Efter periodeskiftet gemmes den gamle periode som Booket (Cisco) i periodehistorikken (_roll).
        # #260: en forsvundet linje parres ikke (den har ingen efterfølger i seneste eksport – se gone_lines)
        gone_rows = [r for r in rows if r.get('gone')]
        rows = [r for r in rows if not r.get('gone')]
        all_rows = rows
        rows, cisco_roll, link_edits, shifted = _pair_periods(c, rows)
        rows = rows + gone_rows
        roll_edit.update(link_edits)   # #257 del 2: den gamle instans' egne værdier for den gamle periode -> historikken
        kept = {id(r) for r in rows}   # #204 + #207: en SIGNED-række er ingen linje og overtager ingen PMC-række
        handover = {k: v for k, v in handover.items() if id(v[0]) in kept}
        # #257 del 2: Ciscos egen kobling efter periodeskiftet. Den nye instans' linje får cisco_from (den gamle instans), når
        # koblingen er dokumenteret (parret nu, i forrige udgave af overblikket eller i periodehistorikken), og den gamle instans
        # ikke selv er en linje i overblikket. PMC-rækken for den gamle instans følger linjen via Ciscos kobling – den går forud
        # for serienummeret (#207). Dens status/kommentar hører til den gamle periode (_roll); Servicetilstand følger #207 uændret.
        links = _cisco_links(c, shifted)
        live = {history._norm(r['instance']) for r in rows if r['src'] == 'cisco' and not r['minor'] and r['instance'] and not r.get('gone')}
        # #260: en forsvundet linje, Cisco har fornyet til en ny instans (dokumenteret kobling), er ikke forsvundet
        # (review AFL-299-2 fund 1: kun en dokumenteret kobling eller en kobling, den fælles regel godkender – aldrig Ciscos felter alene)
        renewed_old = {history._norm(v) for v in links.values()}
        # Review AFL-299-4: hele det levende grundlag fra FØR parringen (all_rows) – også SIGNED-rækker, som _pair_periods har lagt
        # under en anden periode – så entydighedskontrollen ser alle henvisninger.
        renewed_ids = _gone_renewed(gone_rows, all_rows)
        out = {id(r) for r in gone_rows if history._norm(r['instance']) in renewed_old or id(r) in renewed_ids}
        if out:
            rows = [r for r in rows if id(r) not in out]
            kept = {id(r) for r in rows}
            handover = {k: v for k, v in handover.items() if id(v[0]) in kept}
        holders = collections.Counter(r['pmc_id'] for r in rows if r.get('pmc_id') is not None)
        dropped_p = {history._norm(r['instance']): r['_p'] for r in all_rows + gone_rows
                     if id(r) not in kept and r['src'] == 'cisco' and not r['minor'] and r.get('_p')}   # gammel linje, der ikke vises
        for r in rows:
            if r['src'] != 'cisco' or r['minor'] or r.get('gone'):
                continue
            frm = r.get('_link_from') or links.get(history._norm(r['instance']), '')
            f = history._norm(frm)
            mine = _one_inst(r.get('_rfrom'))
            if not f or f in live or (mine and mine != f) or mine is None:
                continue
            r['cisco_from'] = frm
            if r['pmc_id'] is not None and r['in_pmc'] != 'serial':
                continue   # linjens egen PMC-række (samme instans) gælder
            p = dropped_p.get(f) or (p_free.get(f) if f in p_inst else None)
            if not p or (p['id'] != r['pmc_id'] and holders[p['id']]):
                continue   # ingen PMC-række, eller en anden linje viser den allerede
            if r['pmc_id'] is not None and r['pmc_id'] != p['id']:
                holders[r['pmc_id']] -= 1
                if not holders[r['pmc_id']]:
                    used_pmc.discard(r['pmc_id'])   # serienummerets række bliver "Kun i PMC" (Ciscos kobling går forud)
                handover.pop(r['pmc_id'], None)
            exp_p = pmc._per(p['expiry'])
            old_s = bool(p['customer_status'] and periods.is_new(p['st_period'] or exp_p, r['end_iso']))
            old_c = bool(p['comment'] and periods.is_new(p['cm_period'] or p['st_period'] or exp_p, r['end_iso']))
            r.update(in_pmc='renewed', pmc_id=p['id'], owner=canon(p['owner']), owner_src='PMC' if str(p['owner'] or '').strip() else '',
                     value=_f(p['opportunity']), customer_status=(p['customer_status'] or '') if not old_s else '',
                     comment=(p['comment'] or '') if not old_c else '')
            r.pop('_roll', None)
            if old_s or old_c:
                r['_roll'] = (p, old_s, old_c)
            holders[p['id']] += 1
            used_pmc.add(p['id'])
            # Review AFL-293-2 fund 4 (designspec afsnit 8): Servicetilstand følger den PMC-række, linjen nu har – samme sammenfletning
            # som navstate.load for alle PMC-rækker med den gamle instans (tomme ignoreres, forskellige = "Blandet"). Reglen (fx
            # Fravalgt i Navision) regnes igen med den tilstand.
            st = _merge_states([x['selection'] for x in prow if history._norm(x['instance']) == f]) or navstate.label(p['selection'])
            nav[2]['line'][r['line_key']] = st
            r['nav'] = st
            r['rule'] = recon.classify(r['_ln'], ea, nav, today)
            r['counts'] = 1 if r['rule'] in recon.COUNTS else 0
            e = edits.get(r['ident']) if history._norm(p['instance']) else None   # #207: egen rettelse -> PMC-rækken
            if _own_fields(e) and not (e.get('period') and periods.is_new(e['period'], r['end_iso'])):
                if handover.setdefault(p['id'], (r, e, p))[0] is r:
                    for fld in _own_fields(e):
                        r[fld] = e[fld]
        by_ident = collections.defaultdict(list)   # #257 krav 2: Ciscos linjer pr. ident (efter parringen)
        for r in rows:
            by_ident[r['ident']].append(r)
        for r in rows:
            if r.get('_roll'):
                p, old_s, old_c = r['_roll']
                exp_p = pmc._per(p['expiry'])
                # #257 krav 2: står den gamle periode stadig som en anden, ikke-parret linje, flyttes intet (linjen viser
                # fortsat ikke den gamle periodes værdi – den hører til den anden linje)
                if old_s and _old_period_present(by_ident, cisco_roll, r, p['st_period'] or exp_p):
                    old_s = False
                if old_c and _old_period_present(by_ident, cisco_roll, r, p['cm_period'] or p['st_period'] or exp_p):
                    old_c = False
                if old_s or old_c:
                    roll_pmc.setdefault(p['id'], (p, r, old_s, old_c))
        # PMC rows that are not in Cisco's latest Service/Licenser export.
        for p in prow:
            if p['id'] in used_pmc:
                continue
            iso = pmc.iso_date(p['expiry'])
            end = iso if len(iso) == 10 else ''
            rows.append({'ident': history.ident(p['instance'], p['serial'], p['product']) or f"P:{p['id']}", 'src': 'pmc', 'category': 'pmc',
                         'customer': p['customer'] or '', 'customer_id': '', 'acc_id': '', 'gu': '', 'gu_name': '', 'product': p['product'] or '',
                         'description': p['description'] or '', 'serial': p['serial'] or '', 'instance': p['instance'] or '', 'parent_instance': '',
                         'minor': 0, 'contract': '', 'cisco_status': '', 'end_iso': end, 'ldos_iso': '', 'service_level': p['service'] or '',
                         'rule': 'pmc_only', 'counts': 0, 'ea': '', 'nav': navstate.label(p['selection']), 'in_pmc': 'pmc', 'pmc_id': p['id'],
                         'owner': canon(p['owner']), 'owner_src': 'PMC' if str(p['owner'] or '').strip() else '', 'value': _f(p['opportunity']),
                         'customer_status': p['customer_status'] or '', 'comment': p['comment'] or '', 'line_key': '', 'quantity': '',
                         'value_est': 0, 'inelig': '', 'dear_optout': 0, 'value_est_amt': None, 'est_note': '', 'cisco_next': '', 'via_sub': ''})

        # #66 (ejerens beslutning 22-10-2026): QS må bestemme den sikkert matchede linjes serviceansvarlige. Sættes efter
        # PMC-arket og før ansvarlig udledes fra konto/koncern/kundekartotek og tilbud. Tom QS-celle ændrer intet.
        qs.overlay(c, rows, canon)
        # #295 (E5, ejerens beslutning 10-11-2026): rækkefølgen for ansvarlig, når linjen ikke har en fast ansvarlig:
        # fast regel (#229: Kun debitor -> Hele koncernen -> Cisco-konto) -> QS -> PMC-arket -> samme Cisco-konto -> samme debitor
        # -> samme Navision-koncern -> Kundekartotek (den øverste debitors ansvarlige) -> tilbud (nedenfor). Ciscos GU bruges ikke
        # længere (krav 8). Linjens debitor: QS-linjens Debitor Nummer, ellers Cisco-kontoens placering (E7). Hele beregningen
        # står i kundekort.derive, som også bruges af forhåndsvisningen "n linjer får en anden ansvarlig".
        kundekort.line_debitors(c, rows)
        for r in rows:
            r['owner_qp'], r['owner_qp_src'] = r.get('owner') or '', r.get('owner_src') or ''
            r['start10'] = str(r.get('_start') or '')[:10]
        kst = kundekort.load(c)
        kundekort.derive(rows, kst, owner_rules.rules(c), kundekort.deb_owners(c), canon)
        hkv = hovedkontrakt.line_values(c) if any(r.get('qs_id') for r in rows) else {}
        for r in rows:   # #295 B1 (krav 15): hovedkontrakten kun fra den sikkert koblede QS-linje
            r['hk'] = (hkv.get(r.get('qs_id')) or ('',))[0] if r.get('src') == 'cisco' and r.get('qs_id') else ''
        for r in rows:   # #295 A3 (E9): kolonnerne Koncern og Debitor (kun visning, sortering og kolonnefilter)
            r['kon_label'] = (kst.name(r['card_key']) or r['card_key']) if r.get('card_key') else ''
            r['deb_label'] = f"{r['deb_no']} {kst.name(r['deb_no'])}".strip() if r.get('deb_no') else ''
        # v1.28.0 (issue #50, ejerens beslutning 22-10-2026): Renewal-tilbuddets ansvarlige (tilbuddets egen – ikke den, der
        # gemte) bruges KUN som sidste udvej: når hverken PMC-arket, samme Cisco-konto, samme koncern eller kundekartoteket
        # giver en ansvarlig. Eksisterende ansvarlige ændres aldrig. owner_base er ansvarlig uden tilbud, så linjen bliver
        # tom igen, hvis tilbuddet slettes eller hører til en tidligere periode.
        qlinks = pmc.annotate(pmc.quote_links_c(c), pmc.rows_resolver(rows))   # sikker kobling ud fra den nye liste
        for r in rows:
            r['owner_base'], r['owner_base_src'] = r['owner'], r['owner_src']
            if not r['owner'] and not r.get('minor'):   # ejerens beslutning 22-10-2026: kun som sidste udvej
                qo = quote_owner(r, qlinks)
                if qo:
                    r['owner'], r['owner_src'] = canon(qo[0]), 'Tilbud ' + qo[1]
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
                if cur and r['acc_id']:   # #261: aldrig en takeover-rækkes maskerede kunde-ID/GU
                    dear_acc.add(r['acc_id'])
                if cur and r['gu'] and r['rule'] != recon.TAKEOVER_RULE:
                    dear_gu.add(r['gu'])
        for r in rows:
            if not r['dear_optout'] and r['rule'] != recon.TAKEOVER_RULE and ((r['acc_id'] and r['acc_id'] in dear_acc) or (r['gu'] and r['gu'] in dear_gu)):
                r['dear_optout'] = 1  # same customer
        # Own status/comment for lines not in PMC; Cisco 'renewed' signals.
        minors = collections.Counter(history._norm(r['parent_instance']) for r in rows if r['minor'] and r['parent_instance'])
        for r in rows:
            e = edits.get(r['ident'])
            if e and r['pmc_id'] is None:
                per = str(e.get('period') or '')
                if per and (e['customer_status'] or e['comment']) and periods.is_new(per, r['end_iso']):
                    # #257 krav 2: kun når den gamle periodes linje er væk eller parret med r
                    if r['src'] != 'cisco' or not _old_period_present(by_ident, cisco_roll, r, per):
                        roll_edit.setdefault(r['ident'], (e, r))  # v1.23.0: ny periode – den gamle værdi gemmes i historikken
                else:
                    r['customer_status'] = e['customer_status'] or ''
                    r['comment'] = e['comment'] or ''
                    if not per and r['end_iso'] and r['src'] == 'cisco':
                        fill_period[r['ident']] = max(fill_period.get(r['ident'], ''), r['end_iso'])
            sig = signals.get(r['ident'])
            r['signal'], r['signal_key'] = ('', '')
            # #204: Booket (Cisco) er allerede booket – intet forslag "Kræver handling" (designspec afsnit 2)
            if sig and not r.get('cisco_next') and r['customer_status'] not in BOOKED and r['customer_status'] not in LOST and not (e and e.get('dismissed') == sig[1]):
                r['signal'], r['signal_key'] = sig
            r['n_minor'] = minors.get(history._norm(r['instance']), 0) if not r['minor'] else 0
            r['rule_label'] = RULE_LABEL.get(r['rule'], r['rule'])
            _restate(r)
        # #257 krav 3: genskab status/kommentar, som et for tidligt periodeskift har flyttet (kun tomme felter)
        restore = _restore_plan(c, by_ident, cisco_roll, roll_edit, roll_pmc)
        for o, h, fields in restore:
            for f, v in fields:
                o[f] = v
            if o['customer_status'] in BOOKED or o['customer_status'] in LOST:
                o['signal'], o['signal_key'] = ('', '')
            _restate(o)
        # v1.20.2 (beslutning A): only the minor lines under a main line that counts (FYRR/PYRR) are kept in the
        # overview. Their own dates are not used (Cisco's minor dates can be older than the device's). Other minor
        # lines stay in Cisco's data (Cisco Service/Licenser, Find enhed) and are fetched directly when ＋ is pressed.
        counted = {history._norm(r['instance']) for r in rows if not r['minor'] and r['counts'] and r['instance']}
        rows = [r for r in rows if not r['minor'] or history._norm(r['parent_instance']) in counted]

        names = [x.split()[0] for x in COLS]
        for r in rows:  # v1.21.3: normaliserede numre til hurtige opslag (også når mange numre indsættes på én gang)
            r['serial_n'], r['instance_n'] = num_key(r.get('serial')), num_key(r.get('instance'))
            r['next_n'] = num_key(cisco_next_instance(r))   # #257 del 2: søgning på Ciscos nye instans finder den gamle linje
            r['stext'] = _stext(r)
        # v1.21.3: byg i en ny tabel og byt om til sidst. Søgninger ser hele tiden den gamle (komplette) liste, og
        # skrivelåsen holdes kun, mens rækkerne indsættes – ikke mens overblikket regnes ud.
        c.commit()
        c.execute('DROP TABLE IF EXISTS renewal_rows_new')
        c.execute(f'CREATE TABLE renewal_rows_new ({", ".join(COLS)}, rule_label TEXT)')
        ins = [n for n in names if n != 'rid'] + ['rule_label']
        c.executemany(f'INSERT INTO renewal_rows_new({",".join(ins)}) VALUES({",".join("?" for _ in ins)})', [[r.get(k) for k in ins] for r in rows])
        tag = str(time.time_ns())
        for idx, col in (('ident', 'ident'), ('end', 'end_iso'), ('owner', 'owner'), ('pmc', 'pmc_id'), ('rule', 'rule'), ('parent', 'parent_instance'),
                         ('sern', 'serial_n'), ('instn', 'instance_n'), ('counts', 'counts,minor'),
                         ('card', 'card_key'), ('acct', 'customer_id'), ('accid', 'acc_id'), ('deb', 'deb_no'),
                         ('nextn', 'next_n')):   # #257 del 2: søgning på Ciscos nye instans   # #229: kundens linjer i "Ret serviceansvarlig"
            c.execute(f'CREATE INDEX renewal_{idx}_idx_{tag} ON renewal_rows_new({col})')
        c.commit()
        c.isolation_level = None
        c.execute('BEGIN IMMEDIATE')
        try:
            c.execute('DROP TABLE IF EXISTS renewal_rows')
            c.execute('ALTER TABLE renewal_rows_new RENAME TO renewal_rows')
            _roll(c, roll_edit, roll_pmc, fill_period, cisco_roll)  # før _reapply: ændringer gemt under ombygningen vinder
            restored = _restore_write(c, restore)   # #257 krav 3
            ajour = _handover(c, handover, roll_pmc) and restored  # #207: efter _roll (PMC-rækkens gamle periode er flyttet til historikken)
            _reapply(c, started)  # ændringer gemt, mens overblikket blev regnet ud, går ikke tabt
            # #207: kunne en egen rettelse ikke flyttes nu, gemmes intet fingeraftryk – næste ombygning tager den med
            c.execute("INSERT INTO renewal_meta(k,v) VALUES('fp',?) ON CONFLICT(k) DO UPDATE SET v=excluded.v", (fp if ajour else '',))
            c.execute("INSERT INTO renewal_meta(k,v) VALUES('built',?) ON CONFLICT(k) DO UPDATE SET v=excluded.v",
                      (datetime.datetime.now().isoformat(timespec='seconds'),))
            # Linje-ID'er (rid) gælder kun for én udgave af listen. Udgavens nummer følger med søgeresultatet og
            # kontrolleres, når der gemmes – så gamle markeringer aldrig kan ramme forkerte linjer.
            c.execute("INSERT INTO renewal_meta(k,v) VALUES('build',?) ON CONFLICT(k) DO UPDATE SET v=excluded.v", (tag,))
            c.execute('COMMIT')
        except BaseException:
            c.execute('ROLLBACK')
            raise
        _changed(db)
        return True


VIEWS = {  # quick filters from the cards (beslutning: click a number -> the list below is filtered)
    'counts': 'counts=1', 'all': '1', 'missing': "src='cisco' AND in_pmc='' AND counts=1", 'in_pmc': "in_pmc<>'' AND src='cisco' AND counts=1",
    'pmc_only': "src='pmc'", 'unassigned': "owner='' AND counts=1", 'action': "signal<>''",
    'expired': "rule='expired'", 'pyrr_booked': "rule='pyrr_booked'", 'pyrr_lost': "rule='pyrr_lost'", 'active': "rule='active'", 'ea': "rule='ea'", 'viasub': "rule='viasub'", 'optout': "rule='optout'", 'cancelled': "rule='cancelled'",
    'ldos': "rule='ldos'", 'history': "rule='history'", 'nodate': "rule='nodate'", 'later': "rule='later'",
    'dear': 'dear_optout IN (2,3)', 'est': 'value_est=1 AND counts=1', 'noest': "est_note<>'' AND counts=1",
    # v1.21.0: datakvalitet – service-linjer der tæller, men hverken har kendt eller anslået listepris
    'dq_noprice': "counts=1 AND category='service' AND value IS NULL AND value_est_amt IS NULL",
    'svc': "category='service' AND counts=1", 'lic': "category='license' AND counts=1",
    'owner_konto': "owner_src='Samme Cisco-konto' AND counts=1", 'owner_koncern': "owner_src='Samme Navision-koncern' AND counts=1",
    'owner_kartotek': "owner_src='Kundekartotek' AND counts=1",
    # v1.39.3 (#146, B1): fanen "Skal rettes" = de tre datakvalitetstal samlet (samme regler som kortene før)
    'fix': "((counts=1 AND category='service' AND value IS NULL AND value_est_amt IS NULL) OR (owner='' AND counts=1) OR rule='nodate')",
    # v1.39.6 (#153): alle gyldige fornyelser (også bookede/fravalgte PYRR-linjer og linjer uden for de 12 måneder) – til et
    # valgt periodevindue. Samme afgrænsning som periodens målinger (period_status.LINE_SQL).
    'period': period_status.LINE_SQL,
}
# #260 (designspec afsnit 1): Kategori -> "Forsvundet hos Cisco" = forsvundne linjer, der tæller (FYRR/PYRR) og endnu ikke er afklaret
# (ikke Booket eller Fravalgt). Samme regel som statuses.classify for Booket/Fravalgt: Servicetilstand (E) = Fravalgt, en Booket- eller
# Fravalgt-status, Booket (Cisco). Tilbudsnr./tilbudsbehandling giver kun I gang, så de ændrer ikke, om linjen er afklaret.
_SETTLED = ','.join("'" + x.replace("'", "''") + "'" for x in sorted(statuses.BOOKED | statuses.LOST))
GONE_OPEN_SQL = ("COALESCE(gone,'')<>'' AND counts=1 AND lower(trim(COALESCE(nav,'')))<>'fravalgt' AND COALESCE(cisco_next,'')='' "
                 f"AND trim(COALESCE(customer_status,'')) NOT IN ({_SETTLED})")
VIEWS['gone'] = GONE_OPEN_SQL
# #261 (designspec afsnit 1): Kategori -> "Takeover-muligheder" = alle takeover-rækker (de tæller aldrig, recon.TAKEOVER_RULE).
VIEWS['takeover'] = "rule='takeover'"
# #244 (ejerens krav 04-11-2026, designspec issuecomment-6638214378): boksen "Uden serviceansvarlig" på Min uge og dens klikliste.
# Alle aktuelle Service- og Licenslinjer uden ansvarlig – samme gyldige fornyelser som periodens grundlag (period_status.LINE_RULES:
# også linjer uden for de 12 måneder) + linjer uden slutdato (de skal også fordeles og vises for sig selv). Ingen periodehistorik,
# ikke EA, opsagte, LDoS passeret eller Kun i PMC. Ansvarlig = den udledte ansvarlig i renewal_rows.owner (efter #228/#229) – ingen
# egen regel. "Mangler ansvarlig" (fanen Skal rettes, VIEWS['unassigned']) er den samme regel, kun i 12-månedersvinduet (counts=1).
NOOWNER_RULES = period_status.LINE_RULES + ('nodate',)
NOOWNER_SQL = ("src='cisco' AND minor=0 AND category IN ('service','license') AND owner='' "
               f"AND rule IN ({','.join(repr(x) for x in NOOWNER_RULES)})")
VIEWS['noowner'] = NOOWNER_SQL
# v1.39.3 (#146, B1): opgavekortet "Udløber inden 90 dage" (Kents svar 26-10-2026: 90 dage) – linjer, der tæller, udløber
# fra i dag til og med om 90 dage og ikke har en status (samme regel som "uden status" fra Min uge). Datoen er dagens, så
# visningen står ikke i VIEWS.
SOON_DAYS = 90
SOON_SQL = ("counts=1 AND end_iso<>'' AND end_iso BETWEEN ? AND ? AND COALESCE(customer_status,'')='' "
            "AND COALESCE(nav,'')<>'Fravalgt' AND COALESCE(cisco_next,'')=''")   # #204: Booket (Cisco) er ikke uden behandling
# Filterpanelets gruppe "Udløb" (vælg én): værdi -> regel. '90' er den samme regel som udløbsfilteret 90 dage.
UDL = {'12m': 'active', 'expired': 'expired', 'later': 'later'}
# #241 (designspec AFL-I241-2): "Udløbet eller inden 90 dage" = udløb til og med i dag + 90 dage uden fra-dato – samme grænse som
# "Kunder at tage fat i" på Min uge (home.ACT_DAYS) og kundeklikkets landing. Kun en periode; rører aldrig status.
UDL_EXP90 = 'exp90'
UDL_VALUES = ('90', UDL_EXP90, '12m', 'expired', 'later')
TYPES = ('service', 'license')


def _soon_params(today=None):
    t = today or datetime.date.today()
    return [t.isoformat(), (t + datetime.timedelta(days=SOON_DAYS)).isoformat()]


def my_owners(c, me):
    """v1.39.3 (#146): "Min arbejdsliste" = linjer, hvor brugeren er ansvarlig (Kents svar 26-10-2026). Ansvarlig står som
    tekst (navn, initialer eller alias fra PMC/QS/tilbud); samme opslag som Min uge (home._employees) afgør, hvilke
    værdier der er brugerens. Uden profil: ingen linjer."""
    me = str(me or '').strip()
    if not me:
        return []
    import home
    mapping, _ = home._employees(c)
    canon = lambda v: mapping.get(str(v or '').strip().casefold(), str(v or '').strip())
    me_c = canon(me)
    owners = [r[0] for r in c.execute("SELECT DISTINCT owner FROM renewal_rows WHERE owner<>''")]
    return sorted({o for o in owners if canon(o) == me_c} | {me})


def _where(args, skip=None, exact=False, dash=False):
    view = str(args.get('view', 'counts'))
    where = [VIEWS.get(view, VIEWS['counts'])]
    params = []
    # v1.39.3 (#146, review AFL-148-2): en søgning gælder alle linjer – også skjulte – uanset fane, opgavekort og kategori.
    # Fanens/kortets grundafgrænsning ophæves derfor ved søgning (som før kun for standardvisningen); de øvrige filtre gælder.
    searching = bool(str(args.get('q', '')).strip())
    if view == 'soon90' and not searching:   # opgavekortet "Udløber inden 90 dage"
        where[0] = '(' + SOON_SQL + ')'
        params = _soon_params()
    if str(args.get('minor', '')) != 'show' and not str(args.get('q', '')).strip():
        where.append('minor=0')
    raw = str(args.get('q', '')).strip()[:40000]
    nums = numbers(raw)
    q = '' if nums else raw[:120]
    if nums:  # v1.21.3: mange numre indsat fra Excel – præcist opslag i indekset
        where.append('(serial_n IN (SELECT value FROM json_each(?)) OR instance_n IN (SELECT value FROM json_each(?)) '
                     'OR next_n IN (SELECT value FROM json_each(?)))')   # #257 del 2: Ciscos nye instans
        params.extend([json.dumps(nums[0])] * 3)
        where[0] = '1'
    elif q and exact:  # ét helt nummer: præcist opslag først (hurtigt); search() falder tilbage til delsøgning
        where.append('(serial_n=? OR instance_n=? OR next_n=?)')   # #257 del 2: Ciscos nye instans
        params.extend([num_key(q)] * 3)
        where[0] = '1'
    elif q:  # v1.21.3: samme felter som før, men i én forudberegnet søgetekst (kunde, koncern, produkt, beskrivelse, numre, kontrakt, kommentar, ansvarlig)
        qn = ''.join(ch for ch in q.lower() if ch not in '- ')
        where.append('(instr(stext,?)>0' + (' OR instr(stext,?)>0' if len(qn) >= 4 and qn != q.lower() else '') + ')')
        params.append(q.lower())
        if len(qn) >= 4 and qn != q.lower():
            params.append(qn)
        where[0] = '1'   # search finds hidden lines too (EA, fravalgt, historik …) – i alle visninger
    if q and not exact:  # v1.27.0 (#42): søg også på tilbudsnr. fra PMC-arket
        where[-1] = where[-1][:-1] + " OR pmc_id IN (SELECT id FROM pmc_rows WHERE instr(lower(COALESCE(offer,'')),?)>0))"
        params.append(q.lower())
    ea = str(args.get('ea', ''))   # v1.27.0 (#42): EA-filter som i PMC-arket (standard: skjul linjer under EA)
    if where[0] == VIEWS['counts']:
        # Standardvisningen. EA-linjer har counts=0, så "kun EA" må ikke også kræve counts=1 (gennemgang af PR #44).
        parts = ['counts=1']
        if ea == 'show':
            parts.append("rule='ea'")
        if dash:
            # v1.27.0 (#42): dashboardet bruger samme grundlag som Min uge: også linjer fravalgt i Navision (±12 mdr.),
            # så Booket % og antal stemmer på tværs af visninger – også når EA-linjer vises. Listen viser dem fortsat
            # under "Fravalgt i Navision".
            t = datetime.date.today()
            lo, hi = recon.add_months(t, -12).isoformat(), recon.add_months(t, 12).isoformat()
            parts.append(f"(rule='optout' AND src='cisco' AND minor=0 AND end_iso BETWEEN '{lo}' AND '{hi}')")
        if ea == 'only':
            parts = ["rule='ea'"]
        where[0] = '(' + ' OR '.join(parts) + ')'
    elif ea == 'only':
        where.append("rule='ea'")
    try:
        days = int(args.get('expiry', '') or 0)   # v1.27.0 (#42): udløb inden 30/90/365 dage
    except ValueError:
        days = 0
    if days in (30, 90, 365):
        t = datetime.date.today()
        where.append("end_iso<>'' AND end_iso BETWEEN ? AND ?")
        params.extend([t.isoformat(), (t + datetime.timedelta(days=days)).isoformat()])
    owner = str(args.get('owner', '')).strip()
    if owner:
        where.append('owner=?')
        params.append(owner)
    # v1.39.3 (#146): fanen "Min arbejdsliste" (scope=me). Søgning gælder alle linjer som hidtil (også skjulte), så en
    # søgning eller indsatte numre fra Excel finder linjen uanset fane. Navnet sættes af serveren (profilen), ikke browseren.
    if str(args.get('scope', '')) == 'me' and not raw:
        mine = args.get('_mine')
        if not isinstance(mine, list):
            mine = [str(args.get('me', '')).strip()] if str(args.get('me', '')).strip() else []
        if mine:
            where.append('owner IN (SELECT value FROM json_each(?))')
            params.append(json.dumps(mine))
        else:
            where.append('0')
    if str(args.get('nexp', '')) == '1':   # #244: "Medtag udløbne" slået fra – udløb i dag eller senere + linjer uden slutdato
        where.append("(end_iso='' OR end_iso>=?)")
        params.append(datetime.date.today().isoformat())
    udl = str(args.get('udl', ''))   # v1.39.3 (#146): filterpanelets "Udløb"
    if udl == '90':
        t = datetime.date.today()
        where.append("end_iso<>'' AND end_iso BETWEEN ? AND ?")
        params.extend([t.isoformat(), (t + datetime.timedelta(days=SOON_DAYS)).isoformat()])
    elif udl == UDL_EXP90:   # #241: "Udløbet eller inden 90 dage" – samme regel som kassen på Min uge (ingen fra-dato)
        where.append("end_iso<>'' AND end_iso<=?")
        params.append((datetime.date.today() + datetime.timedelta(days=SOON_DAYS)).isoformat())
    elif udl in UDL:
        where.append('rule=?')
        params.append(UDL[udl])
    types = [x for x in str(args.get('type', '')).split(',') if x in TYPES]   # "Type": Service · Licenser
    if types and len(types) < len(TYPES):
        where.append(f"category IN ({','.join('?' * len(types))})")
        params.extend(types)
    cstat = str(args.get('cstat', '')).strip()[:80]   # "Mere": Cisco-status
    if cstat:
        where.append("COALESCE(cisco_status,'')=?")
        params.append('' if cstat == '__none' else cstat)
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
    if str(args.get('quarters', '')).strip():   # v1.39.6 (#153): ét eller flere Cisco-kvartaler (efter Ciscos slutdato)
        qc, qp = period_status.sql(period_status.ranges({'quarters': args.get('quarters')}))
        where.append(qc)
        params.extend(qp)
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


_ISO_DATE = re.compile(r'\d{4}-\d{2}-\d{2}')


def line_extras(c, rows):
    """#158: Startdato og KAM på de viste linjer – kun aflæsning, intet gemmes.
    Startdato = start_date_iso på netop den Cisco-linje (line_key, nuværende eksport), som slutdatoen kommer fra. Linjer
    uden Cisco-linje (Kun i PMC) eller uden dato får tom startdato – der opfindes ingen dato.
    KAM = QS ved sikkert match (renewal_rows.qs_id, #66), ellers PMC-arkets KAM for den matchede PMC-linje (samme forrang
    som KAM-pakken, kam.py)."""
    keys = [r['line_key'] for r in rows if r.get('line_key') and not r.get('start_iso')]
    start, qkam, pkam = {}, {}, {}
    try:
        for i in range(0, len(keys), 500):
            part = keys[i:i + 500]
            start.update(c.execute(f"SELECT line_key,COALESCE(start_date_iso,'') FROM ccwr_lines WHERE line_key IN ({','.join('?' * len(part))})", part).fetchall())
    except sqlite3.OperationalError:
        pass
    qids = [r['qs_id'] for r in rows if r.get('qs_id')]
    pids = [r['pmc_id'] for r in rows if r.get('pmc_id') is not None]
    try:
        if qids:
            qkam = {k: blanks.clean(v) for k, v in c.execute(f"SELECT id,TRIM(COALESCE(kam,'')) FROM qs_lines WHERE id IN ({','.join('?' * len(qids))})", qids)}   # #252
    except sqlite3.OperationalError:
        pass
    try:
        if pids:
            pkam = {k: blanks.clean(v) for k, v in c.execute(f"SELECT id,TRIM(COALESCE(kam,'')) FROM pmc_rows WHERE id IN ({','.join('?' * len(pids))})", pids)}   # #252
    except sqlite3.OperationalError:
        pass
    for r in rows:
        if not r.get('start_iso'):
            s = start.get(r.get('line_key') or '', '')
            r['start_iso'] = s if _ISO_DATE.fullmatch(s or '') else ''
        r['kam'] = qkam.get(r.get('qs_id')) or pkam.get(r.get('pmc_id')) or ''
    return rows


def cisco_link_info(db, ident):
    """#257 del 2 (designspec afsnit 5): boksen "Fornyelse hos Cisco" i linjens historik (🕘) – kun aflæsning, intet gemmes.
    before: linjen er fornyet af Cisco til en ny instans (cisco_next med fjerde felt). after: linjen er den nye instans, og Ciscos
    kobling fra den gamle er dokumenteret (cisco_from) – med den gamle periodes slutdato fra periodehistorikken og om PMC-rækken
    følger med fra den gamle instans. #260: gone = linjen er forsvundet fra Ciscos komplette eksport (gone_info). Ellers {}."""
    ident = str(ident or '').strip()
    if not ident:
        return {}
    c = _connect(db)
    try:
        rows = [dict(r) for r in c.execute("SELECT instance,contract,cisco_next,cisco_from,in_pmc,COALESCE(gone,'') AS gone FROM renewal_rows "
                                           "WHERE ident=? AND src='cisco' AND minor=0 ORDER BY end_iso DESC", (ident,))]
        gone = next((r['gone'] for r in rows if r['gone']), '')
        if gone:   # #260 (designspec afsnit 1): boksen "Forsvundet hos Cisco"
            return {'gone': gone_info(c, gone)}
        for r in rows:
            new = cisco_next_instance(r)
            if new:
                nx = cisco_next(r)
                return {'before': {'old': r['instance'] or '', 'new': new, 'contract': r['contract'] or '', 'start': nx[0], 'end': nx[1]}}
        for r in rows:
            if r.get('cisco_from'):
                per = ''
                for p, meta in c.execute("SELECT period,meta FROM period_history WHERE kind='line' AND key=? AND source=? "
                                         'ORDER BY period DESC', ('I:' + history._norm(r['cisco_from']), CISCO_SOURCE)):
                    try:
                        m = json.loads(meta or '{}')
                    except ValueError:
                        m = {}
                    if history._norm(m.get('renewed_to')) == history._norm(r['instance']):
                        per = p or ''
                        break
                return {'after': {'old': r['cisco_from'], 'new': r['instance'] or '', 'period': per,
                                  'pmc_follows': r.get('in_pmc') == 'renewed'}}
    finally:
        c.close()
    return {}


def _cisco_minors(c, parent):
    """Minor lines of a main line that is not in the overview's working list – read straight from Cisco's data (read-only)."""
    p = history._norm(parent)
    rows = []
    for r in c.execute("SELECT category,end_customer_name,end_customer_gu_name,product,description,serial,instance,parent_instance,contract_id,"
                       "status,end_date_iso,service_level,start_date_iso FROM ccwr_lines WHERE in_latest=1 AND category IN ('service','license') "
                       "AND lower(COALESCE(major_minor,'')) LIKE 'minor%' AND parent_instance IN (?,?) LIMIT 500", (str(parent).strip(), p)):
        rows.append({'rid': 0, 'readonly': 1, 'src': 'cisco', 'category': r[0], 'customer': r[1] or '', 'gu_name': r[2] or '', 'product': r[3] or '',
                     'description': r[4] or '', 'serial': r[5] or '', 'instance': r[6] or '', 'parent_instance': r[7] or '', 'contract': r[8] or '',
                     'cisco_status': r[9] or '', 'end_iso': r[10] or '', 'service_level': r[11] or '', 'minor': 1, 'n_minor': 0, 'rule': 'minor_part',
                     'start_iso': r[12] if _ISO_DATE.fullmatch(r[12] or '') else '',   # #158
                     'counts': 0, 'in_pmc': '', 'owner': '', 'owner_src': '', 'customer_status': '', 'comment': '', 'value': None,
                     'value_est_amt': None, 'est_note': '', 'ea': '', 'nav': '', 'signal': '', 'inelig': '', 'dear_optout': 0, 'via_sub': ''})
    return rows


def _looks_like_number(q):
    q = str(q or '').strip()
    return 5 <= len(q) <= 40 and ' ' not in q and any(ch.isdigit() for ch in q) and re.fullmatch(r'[A-Za-z0-9.\-/]+', q) is not None


def _multi(c, keys, dupes, clause, params):
    """Opsummering for mange indsatte numre: fundne, ikke fundne, numre på flere linjer, skjulte linjer."""
    hit = collections.Counter()
    hidden, rids = 0, []
    want = set(keys)
    for rid, sn, inn, nn, counts in c.execute(f'SELECT rid,serial_n,instance_n,next_n,counts FROM renewal_rows WHERE {clause}', params):
        if len(rids) < 5000:
            rids.append(rid)
        hidden += 0 if counts else 1
        for k in {sn, inn, nn} & want:   # #257 del 2: Ciscos nye instans tæller som fundet
            hit[k] += 1
    missing = [k for k in keys if k not in hit]
    in_cisco = set()
    if missing:  # findes nummeret i Ciscos data, men ikke i overblikket (fx en del under en linje, der ikke tæller)?
        forms = missing + [k + '.0' for k in missing if k.isdigit()]   # instansnummer gemt som '123.0'
        js = json.dumps(forms)
        sn_e, in_e = SQL_NUM.format('serial'), SQL_NUM.format('instance')
        for sn, inn in c.execute(f"SELECT {sn_e},{in_e} FROM ccwr_lines WHERE in_latest=1 AND "
                                 f"({sn_e} IN (SELECT value FROM json_each(?)) OR {in_e} IN (SELECT value FROM json_each(?)))", (js, js)):
            in_cisco |= {num_key(sn), num_key(inn)} & set(missing)
    sci = [k for k in missing if k not in in_cisco and SCI.match(k)]
    return {'asked': len(keys), 'dupes': dupes, 'found': len(hit), 'not_found': [k for k in missing if k not in in_cisco and k not in sci],
            'only_cisco': [k for k in missing if k in in_cisco], 'several': sorted(k for k, n in hit.items() if n > 1),
            'rounded': sci, 'hidden': hidden, 'rids': rids}


def _prep(c, args):
    """v1.39.3 (#146): kopi af argumenterne med brugerens ansvarlig-værdier til fanen "Min arbejdsliste" (scope=me)."""
    a = dict(args)
    a.pop('_mine', None)   # kun serveren sætter listen
    a.pop('_declined_hidden', None)   # v1.39.6 (PR B): kun serveren tæller de skjulte fravalgte
    if str(a.get('scope', '')) == 'me' or 'me' in a:
        a['_mine'] = my_owners(c, a.get('me', ''))
    return a


def _cats(args):
    cats = [x for x in str(args.get('cat', '')).split(',') if x in statuses.ORDER]
    return cats if 0 < len(set(cats)) < len(statuses.ORDER) else []


def _cat_clause(c, db, clause, params, args, links=None):
    """v1.39.3 (#146): filterpanelets "Status på kunden" (Ikke behandlet / I gang / Booket / Fravalgt). Kategorien findes
    kun med den fælles regel (classify_row -> statuses.classify), så filteret afgrænser til de linjer, reglen placerer i de
    valgte kategorier – samme kategori, som listen, dashboardet og eksporten viser."""
    cats = _cats(args)
    if not cats:
        return clause, params
    links = pmc.quote_links(db) if links is None else links
    rows = [dict(r) for r in c.execute(f'SELECT rid,ident,customer_status,nav,pmc_id,instance,serial,end_iso,cisco_next FROM renewal_rows WHERE {clause}', params)]
    offers = _offers(c, [r['pmc_id'] for r in rows])
    keep = [r['rid'] for r in rows if classify_row(r, offers, links)[0] in cats]
    return f'({clause}) AND rid IN (SELECT value FROM json_each(?))', list(params) + [json.dumps(keep)]


def _list_clause(c, args, db=None, links=None):
    """Den fælles søgeregel for liste, Excel-eksport og "Kopiér alle filtrerede" (gennemgang af PR #44): ét helt nummer
    giver præcist opslag, hvis det har hits – ellers delsøgning. Returnerer (clause, params, præcist_opslag_brugt).
    v1.39.3 (#146): statusfilteret gælder også her, så liste, eksport og kopiering altid viser de samme linjer."""
    clause, params = _where(args)
    raw = str(args.get('q', '')).strip()
    exact = False
    if not numbers(raw[:40000]) and _looks_like_number(raw):
        ec, ep = _where(args, exact=True)
        if c.execute(f'SELECT 1 FROM renewal_rows WHERE {ec} LIMIT 1', ep).fetchone():
            clause, params, exact = ec, ep, True
    if db is not None:
        clause, params = _cat_clause(c, db, clause, params, args, links)
        # v1.39.6 (PR B): et valgt statusfilter med Fravalgt viser altid de fravalgte (skærmen slår "Vis fravalgte" til)
        if str(args.get('declined', '')) == 'hide' and not raw and statuses.DECLINED not in _cats(args):
            clause, params = _hide_declined(c, db, clause, params, links, args)
    return clause, params, exact


def _hide_declined(c, db, clause, params, links=None, args=None):
    """v1.39.6 (#153): "Vis fravalgte" fra = linjer i kategorien Fravalgt vises ikke i listen. Kun en visning: dashboardet,
    periodens målinger og linjens status/historik er uændrede. En søgning viser altid alle linjer.
    PR B: antallet af skjulte linjer gemmes i args['_declined_hidden'] (til "· 12 fravalgte skjult · Vis dem")."""
    links = pmc.quote_links(db) if links is None else links
    rows = [dict(r) for r in c.execute(f'SELECT rid,ident,customer_status,nav,pmc_id,instance,serial,end_iso,cisco_next FROM renewal_rows WHERE {clause}', params)]
    offers = _offers(c, [r['pmc_id'] for r in rows])
    keep = [r['rid'] for r in rows if classify_row(r, offers, links)[0] != statuses.DECLINED]
    if isinstance(args, dict):
        args['_declined_hidden'] = len(rows) - len(keep)
    return f'({clause}) AND rid IN (SELECT value FROM json_each(?))', list(params) + [json.dumps(keep)]


def noowner_counts(db, today=None):
    """#244: tallene i boksen "Uden serviceansvarlig" pr. type (service/license) – præcis de linjer, kliklisten viser
    (view=noowner, type, nexp=1 når udløbne er fravalgt). with = alle, without = uden udløbne (udløb i dag eller senere + uden
    slutdato), expired = udløbet før i dag, nodate = uden slutdato (tælles altid med). Ren aflæsning."""
    t = (today or datetime.date.today()).isoformat()
    out = {k: {'with': 0, 'without': 0, 'expired': 0, 'nodate': 0} for k in TYPES}
    with _connect(db) as c:
        for cat, n, exp, nod in c.execute("SELECT category,COUNT(*),COALESCE(SUM(end_iso<>'' AND end_iso<?),0),COALESCE(SUM(end_iso=''),0) "
                                          f'FROM renewal_rows WHERE {NOOWNER_SQL} GROUP BY category', (t,)):
            if cat in out:
                out[cat] = {'with': n, 'without': n - exp, 'expired': exp, 'nodate': nod}
    return out


def search(db, args):
    raw = str(args.get('q', '')).strip()
    nums = numbers(raw[:40000])
    single = not nums and _looks_like_number(raw)
    try:
        offset = max(0, int(args.get('offset', '0') or 0))
    except ValueError:
        offset = 0
    sort = str(args.get('sort', ''))
    order_by = 'end_iso=\'\', end_iso, customer, product'
    if sort in CF_EXPR:
        order_by = colfilter.order(CF_EXPR[sort], str(args.get('dir', '')), sort in CF_NUMERIC) + ', end_iso, customer'
    parent = str(args.get('parent', '')).strip()
    mode = minor_mode(args)   # #308: søgning eller "Vis minor-linjer" – listen deles efter hovedlinjer
    with _connect(db) as c:
        args = _prep(c, args)
        links = pmc.quote_links(db)
        clause, params, _ = _list_clause(c, args, db, links)   # ét nummer: præcist opslag, hvis det giver hits
        lclause = f'({clause}) AND minor=0' if mode else clause   # #308: sider, antal og beløb følger kun hovedlinjerne
        if mode:
            order_by += ', rid'   # fast rækkefølge, så en minor-linje følger sin hovedlinje på præcis én side/bid
        total, value, value_est = c.execute(f'SELECT COUNT(*),COALESCE(SUM(value),0),COALESCE(SUM(value_est_amt),0) FROM renewal_rows WHERE {lclause}', params).fetchone()
        limit = colfilter.page_limit(args, 50)
        rows = [dict(r) for r in c.execute(f'SELECT * FROM renewal_rows WHERE {lclause} ORDER BY {order_by} LIMIT ? OFFSET ?', params + [limit, offset])]   # #222 del 2
        minors = _place_minors(c, clause, params, lclause, order_by, rows, offset, total) if mode else None
        if not single:
            dclause, dparams = _where(args, dash=True)
            dclause, dparams = _cat_clause(c, db, dclause, dparams, args, links)
        else:
            dclause, dparams = clause, params
        if mode == 'search':   # #308 krav 4: søgningens nøgletal tæller kun hovedlinjer (beslutning 14)
            dclause = f'({dclause}) AND minor=0'
        dash = _dashboard(c, dclause, dparams, links)
        # v1.39.6 (PR B, designspec #153 afsnit 5): kortene øverst følger ikke statusfilteret og "Vis fravalgte" (tallet hopper
        # ikke, når man klikker et kort) – samme grundlag som dashboardet, blot uden statusfilteret.
        if _cats(args) and not single:
            kclause, kparams = _where(args, dash=True)
            if mode == 'search':
                kclause = f'({kclause}) AND minor=0'
            kpi = _dashboard(c, kclause, kparams, links)
        else:
            kpi = dash
        cards = _cached(c, db, 'cards', lambda: _cards(c))
        # v1.39.3 (#146): tal til faner og opgavekort. Teamets tal (alle ansvarlige) og – med en profil – brugerens egne.
        today = datetime.date.today().isoformat()
        vcounts = _cached(c, db, 'vcounts:' + today, lambda: view_counts(c))
        vcounts_me = view_counts(c, args.get('_mine') or []) if 'me' in args else None   # uden profil: 0
        owners = _cached(c, db, 'owners', lambda: [r[0] for r in c.execute("SELECT owner FROM renewal_rows WHERE owner<>'' GROUP BY owner ORDER BY owner COLLATE NOCASE")])
        multi = _multi(c, nums[0], nums[1], clause, params) if nums else None
        built = (c.execute("SELECT v FROM renewal_meta WHERE k='built'").fetchone() or [''])[0]
        build = build_id(c)
        parent = str(args.get('parent', '')).strip()
        if parent and not rows:
            rows = _cisco_minors(c, parent)
            total = len(rows)
    main_rows = rows
    if minors:   # #308: de viste minor-linjer får samme oplysninger som hovedlinjerne (status, låse, tidligere perioder …)
        rows = rows + minors['found'] + minors['orphans']
    if rows:  # v1.22.0: felter, hvor programmets værdi har forrang over PMC-arket (og om arket siger noget andet)
        with sqlite3.connect(db) as c2:
            info = pmc.override_info(c2, [r['pmc_id'] for r in rows if r.get('pmc_id') is not None])
            prev = periods.lookup(c2, 'line', [r.get('ident') for r in rows])  # v1.23.0: tidligere perioder
            # #257 del 2 (designspec afsnit 3): den nye instans viser den gamle instans' perioder med det gamle instansnummer
            prev_from = periods.lookup(c2, 'line', ['I:' + history._norm(r['cisco_from']) for r in rows if r.get('cisco_from')])
            line_extras(c2, rows)   # #158: Startdato og KAM til kolonnevalget
            if args.get('_gpl') is True:   # #347 (K4, K7): Ciscos listepris (GPL) – kun visning, kun med Se på Fornyelsesoverblik
                import gpl
                gpl.annotate_renewal(c2, rows)
        for r in rows:
            if r.get('pmc_id') in info:
                r['ov'] = info[r['pmc_id']]
            lst = list(prev.get(r.get('ident')) or [])
            if r.get('cisco_from'):
                old = [dict(x, instance=r['cisco_from']) for x in prev_from.get('I:' + history._norm(r['cisco_from']), [])]
                lst = sorted(lst + old, key=lambda x: (str(x.get('period') or ''), bool(x.get('instance'))), reverse=True)[:5]
                if r.get('in_pmc') == 'renewed':
                    r['pmc_via'] = r['cisco_from']   # "Ja · via <gammel instans>" i kolonnen I PMC
            if lst:
                r['prev'] = lst
    with sqlite3.connect(db) as c3:
        offers = _offers(c3, [r.get('pmc_id') for r in rows])
        import locks   # #63: bookinglås på de viste linjer (reference eller årsag)
        lk = locks.locks_for(c3, [r for r in rows if (r.get('customer_status') or '') in BOOKED])
        legacy = legacy_declines(c3, [r for r in rows if (r.get('customer_status') or '') in statuses.DECLINED_SET])
        import quote_sync   # #88 del 1: "Booket til <dato> – afventer Cisco" (kun aktiv tilbudsbooking med dokumenteret dækning)
        cov = quote_sync.coverage_map(c3, rows, lk)
    for r in rows:
        if r.get('ident') in lk:
            r['lock'] = {k: lk[r['ident']][k] for k in ('kind', 'label', 'ref', 'reason', 'by', 'at') if k in lk[r['ident']]}
        if r.get('ident') in cov:
            r['booked_cov'] = cov[r['ident']]
    for r in rows:
        r['category_label'] = CAT_LABEL.get(r['category'], r['category'])
        r.pop('stext', None)
        cat, derived, offer, treatment = classify_row(r, offers, links)   # v1.27.0 (#42)
        r.update(status_cat=statuses.LABELS[cat], status_cat_key=cat, derived_status=derived, quote_no=offer,
                 treatment=pmc.TREATMENT_LABELS.get(treatment, ''), nav_label=r.get('nav') or '')
        nx = cisco_next(r)   # #204: Ciscos SIGNED-række vises altid under hovedlinjen (designspec afsnit 3)
        if nx:
            r['cisco_signed'] = {'start': nx[0], 'end': nx[1], 'contract': cisco_next_contract(r),   # #257: ny kontrakt
                                 'instance': cisco_next_instance(r)}   # #257 del 2: ny instans
            r['cisco_booked'] = derived == statuses.DERIVED_CISCO
            r['cisco_conflict'] = cat == statuses.DECLINED   # krav 3: Fravalgt vinder – Cisco siger noget andet
        lf = pmc.link_for_row(r, links)   # v1.28.0 (#50): tilbud i programmet – kan åbnes fra linjen; ⚠ ved flere tilbud
        if treatment == 'declined_pending' and lf.get('pending'):   # v1.37.0 (#74): "Foreløbigt fravalgt i tilbud KL-… vN"
            r['treatment'] = pmc.TREATMENT_LABELS['declined_pending'] + ' ' + ', '.join(lf['pending'])
        if treatment == 'in_basket' and lf.get('basket_pending'):   # v1.37.0 (#74, PR 2): "Foreløbigt fravalgt i gentegningskladde GK-… (årsag)"
            r['treatment'] = pmc.BASKET_PENDING_LABEL + ' ' + ', '.join(lf['basket_pending'])
        if r.get('ident') in legacy:   # v1.37.0 (#74): fravalg skrevet ved gem før v1.37.0 – kun en markering
            r['legacy_decline'] = legacy[r['ident']]
        r['quotes'] = [{k: q.get(k) for k in ('id', 'draft', 'version', 'status', 'kind', 'booked', 'excluded', 'archived')} for q in lf['quote_links']]
        r['quote_conflict'] = lf['quote_conflict']
        r['baskets'] = lf.get('baskets') or []   # v1.31.0 (#59): fornyelseskurve (nuværende periode); ⚠ ved flere
    rows = main_rows
    if minors:
        under = collections.defaultdict(list)
        for m in minors['found']:
            under[m.pop('_main')].append(m)
        for r in rows:
            if r['rid'] in under:
                r['found'] = under[r['rid']]
    out = {'rows': rows,'total': total, 'value': round(value or 0), 'value_est': round(value_est or 0), 'offset': offset, 'cards': cards, 'owners': owners,
           'statuses': pmc.CUSTOMER_STATUSES, 'built': built, 'build': build, 'multi': multi, 'dashboard': dash,
           'vcounts': vcounts, 'vcounts_me': vcounts_me, 'me': str(args.get('me', '') or ''), 'mine': len(args.get('_mine') or [])}
    out['kpi'] = kpi
    out['quarter_options'] = period_status.quarter_options()   # v1.39.6 (PR B): kvartalerne i "Udløb" og chips ved kortene
    out['declined_hidden'] = int(args.get('_declined_hidden') or 0)
    out['period'] = period_window(db, args)
    if mode:   # #308: minor-linjerne står ét sted – under hovedlinjen (r['found']) eller i gruppen sidst (orphans)
        out['minor_mode'] = mode
        out['minor_found'] = minors['n']
        out['orphans_total'] = minors['orphans_total']
        out['orphans'] = minors['orphans'] if minors['last'] else []
    return out


def minor_mode(args):
    """#308 (ejerens krav 1–6, designspec afsnit 2 og 13): 'search' ved fritekst-/nummersøgning, 'show' ved "Vis minor-linjer"
    uden søgning, ellers None (listen indeholder ingen minor-linjer). Gælder ikke udfoldningen af én hovedlinje (parent=)."""
    if str(args.get('parent', '')).strip():
        return None
    if str(args.get('q', '')).strip():
        return 'search'
    return 'show' if str(args.get('minor', '')) == 'show' else None


ATTACH_ORDER = "end_iso='', end_iso, customer, product, rid"   # samme rækkefølge som ＋ (udfoldningen) bruger


def _place_minors(c, clause, params, lclause, order_by, rows, offset, total):
    """#308 grundregel (designspec afsnit 2): én række pr. kildelinje. En minor-linje i resultatet står under sin hovedlinje,
    når hovedlinjen også er i resultatet – på hovedlinjens side/bid og kun under dens første forekomst i listens rækkefølge.
    Ellers står den i gruppen "hovedlinjen er ikke i resultatet", som følger efter sidste hovedlinje (sidste side/bid).
    Kun visning: ingen linje ændres, og sidernes antal ("Linjer pr. side", total) følger kun hovedlinjerne.
    Returnerer {'n', 'found' (minor-rækker på denne side, r['_main'] = hovedlinjens rid), 'orphans', 'orphans_total', 'last'}."""
    minors = [(rid, history._norm(p)) for rid, p in c.execute(
        f'SELECT rid,parent_instance FROM renewal_rows WHERE ({clause}) AND minor=1 ORDER BY {ATTACH_ORDER}', params)]
    last = offset + len(rows) >= total
    res = {'n': len(minors), 'found': [], 'orphans': [], 'orphans_total': 0, 'last': last}
    if not minors:
        return res
    first = {}   # hovedlinjens første plads i hele resultatet (alle sider) pr. instans
    for i, (inst,) in enumerate(c.execute(f'SELECT instance FROM renewal_rows WHERE {lclause} ORDER BY {order_by}', params)):
        first.setdefault(history._norm(inst), i)
    on_page = {offset + i: r for i, r in enumerate(rows)}
    want, orphan_ids = {}, []
    for rid, p in minors:
        pos = first.get(p) if p else None
        if pos is None:
            orphan_ids.append(rid)
        elif pos in on_page:
            want[rid] = on_page[pos]['rid']
    res['orphans_total'] = len(orphan_ids)
    if want:
        got = {r['rid']: dict(r) for r in c.execute('SELECT * FROM renewal_rows WHERE rid IN (SELECT value FROM json_each(?))', (json.dumps(list(want)),))}
        for rid, _ in minors:   # ATTACH_ORDER
            if rid in got:
                got[rid]['_main'] = want[rid]
                res['found'].append(got[rid])
    if orphan_ids and last:
        res['orphans'] = [dict(r) for r in c.execute(f'SELECT * FROM renewal_rows WHERE rid IN (SELECT value FROM json_each(?)) ORDER BY {order_by}',
                                                    (json.dumps(orphan_ids),))]
        pars = {history._norm(r['parent_instance']) for r in res['orphans'] if r.get('parent_instance')}
        serial = {}
        if pars:
            for inst, ser in c.execute("SELECT instance,serial FROM renewal_rows WHERE minor=0 AND src='cisco' AND COALESCE(serial,'')<>'' "
                                       'AND instance IN (SELECT value FROM json_each(?))',
                                       (json.dumps(sorted({r['parent_instance'] for r in res['orphans'] if r.get('parent_instance')} | pars)),)):
                serial.setdefault(history._norm(inst), ser)
        for r in res['orphans']:
            r['parent_serial'] = serial.get(history._norm(r.get('parent_instance')), '')
    return res


def _period_filters(args):
    """v1.39.6 (#153): det, periodens grundlag følger ud over vinduet – fanen "Min arbejdsliste"/ansvarlig (owner_ok) og
    (PR B) filterpanelets "Type" (types). args skal være forberedt med _prep (scope=me -> _mine)."""
    owner = str(args.get('owner', '')).strip()
    owner_ok = None
    if str(args.get('scope', '')) == 'me':
        mine = set(args.get('_mine') or [])
        owner_ok = lambda o: (o or '') in mine
    elif owner:
        owner_ok = lambda o: (o or '') == owner
    types = {x for x in str(args.get('type', '')).split(',') if x in TYPES}
    return owner_ok, (types if types and len(types) < len(TYPES) else None)


def period_window(db, args):
    """v1.39.6 (#153): periodestatus for det valgte vindue (Cisco-kvartaler, eller datointerval efrom/eto med period=1) – eller
    None uden vindue og ved en søgning. Grundlaget følger fornyelsen, der udløber i vinduet (nuværende og tidligere perioder), og ansvarlig/
    fanen "Min arbejdsliste"; øvrige filtre i listen ændrer ikke periodens grundlag."""
    if str(args.get('q', '')).strip() or not (str(args.get('quarters', '')).strip() or str(args.get('period', '')) == '1'):
        return None   # kun når et periodevindue er valgt (kvartaler, eller datointerval med period=1)
    rs = period_status.ranges(args)
    if not rs:
        return None
    owner_ok, types = _period_filters(args)
    cats = set(_cats(args))
    # PR B: de skrivebeskyttede rækker fra tidligere perioder følger listens statusfilter (målingerne gør ikke). Review
    # AFL-157-2: filteret anvendes i period_status.window før visningsgrænsen, så intet match og intet antal går tabt.
    # #213: de skrivebeskyttede rækker følger også listens kolonnefilter Kunde, så et firmaklik kun viser det firma.
    # Kun visning: målingerne følger aldrig dette.
    cf = colfilter.parse(args.get('cf', ''), CF_EXPR).get('customer')
    keep = (lambda x: colfilter.match(x.get('customer'), cf)) if cf else None
    return period_status.window(db, rs, 'line', owner_ok, show_declined=str(args.get('declined', '')) != 'hide' or statuses.DECLINED in cats,
                                types=types, cats=cats or None, keep=keep)


def view_counts(c, mine=None):
    """v1.39.3 (#146): antal pr. visning (de tidligere tal-kasser, fanerne og opgavekortene) – samme regler som VIEWS og
    som kortene før (hovedlinjer, minor=0). mine=None: alle ansvarlige; ellers kun linjer med disse ansvarlig-værdier."""
    oc, op = '1', []
    if mine is not None:
        if not mine:   # ingen profil eller intet ansvar: alle tal er 0 (ingen opslag)
            return dict.fromkeys(list(VIEWS) + ['soon90'], 0)
        oc, op = 'owner IN (SELECT value FROM json_each(?))', [json.dumps(list(mine))]
    out = {}
    for k, sql in VIEWS.items():
        out[k] = c.execute(f'SELECT COUNT(*) FROM renewal_rows WHERE minor=0 AND ({sql}) AND {oc}', op).fetchone()[0]
    out['soon90'] = c.execute(f'SELECT COUNT(*) FROM renewal_rows WHERE minor=0 AND ({SOON_SQL}) AND {oc}', _soon_params() + op).fetchone()[0]
    return out


def _dashboard(c, clause, params, links):
    """v1.27.0 (#42): teamets fornyelsesdashboard for de aktuelle filtre – samme regel og grundlag som PMC-arket:
    antal linjer og kendt listepris (PMC); booket procent = bookede linjer / alle linjer i filteret (antal, ikke beløb).
    Fravalgt tæller hverken som udestående eller booket. Anslåede beløb lægges ikke sammen med de kendte."""
    rows = [dict(r) for r in c.execute(f'SELECT ident,customer_status,nav,pmc_id,instance,serial,value,rule,end_iso,cisco_next FROM renewal_rows WHERE {clause}', params)]
    offers = _offers(c, [r['pmc_id'] for r in rows])
    d = {k: {'count': 0, 'value': 0.0} for k in statuses.ORDER}
    cats = []
    for r in rows:
        cat = classify_row(r, offers, links)[0]
        cats.append(cat)
        d[cat]['count'] += 1
        d[cat]['value'] += r['value'] or 0
    lines = len(rows)
    booked = d[statuses.BOOKED_CAT]
    hidden = sum(1 for r in rows if r.get('rule') == 'optout')
    m = statuses.measure(cat for cat in cats)   # v1.39.6 (#153): samme formel som periodens målinger
    out = {'lines': lines, 'optout_hidden': hidden, 'total_value': round(sum(x['value'] for x in d.values())),
           'declined': m['declined'], 'missing': m['missing'], 'done_percent': m['done_percent'],
           'booked': booked['count'], 'booked_value': round(booked['value']),
           'outstanding': d[statuses.NONE]['count'] + d[statuses.IN_PROGRESS]['count'],
           'outstanding_value': round(d[statuses.NONE]['value'] + d[statuses.IN_PROGRESS]['value']),
           'booked_percent': m['booked_percent'],
           'categories': {statuses.LABELS[k]: {'count': v['count'], 'value': round(v['value'])} for k, v in d.items()}}
    return out


def facets(db, args):
    """v1.39.3 (#146): antal ved hvert valg i filterpanelet, regnet ud fra de øvrige valg (fane, kort, søgning, datoer,
    ansvarlig og de andre grupper). Ren aflæsning – samme regler som listen (_where/_list_clause og classify_row)."""
    with _connect(db) as c:
        args = _prep(c, args)
        links = pmc.quote_links(db)
        base = {k: v for k, v in args.items() if k not in ('udl', 'type', 'cat', 'cstat')}
        clause, params, _ = _list_clause(c, base)
        if minor_mode(args) == 'search':   # #308 krav 4: filterpanelets antal ved søgning tæller kun hovedlinjer
            clause = f'({clause}) AND minor=0'
        rows = [dict(r) for r in c.execute('SELECT rid,ident,customer_status,nav,pmc_id,instance,serial,end_iso,rule,category,cisco_next,'
                                           f"COALESCE(cisco_status,'') AS cs FROM renewal_rows WHERE {clause}", params)]
        offers = _offers(c, [r['pmc_id'] for r in rows])
        for r in rows:
            r['cat'] = classify_row(r, offers, links)[0]
        t = datetime.date.today()
        lo, hi = t.isoformat(), (t + datetime.timedelta(days=SOON_DAYS)).isoformat()

        def in_udl(r, v):
            if v == '90':
                return bool(r['end_iso']) and lo <= r['end_iso'] <= hi
            if v == UDL_EXP90:
                return bool(r['end_iso']) and r['end_iso'] <= hi
            return r['rule'] == UDL.get(v)
        udl = str(args.get('udl', ''))
        udl = udl if udl in UDL_VALUES else ''
        types = {x for x in str(args.get('type', '')).split(',') if x in TYPES}
        types = types if types and len(types) < len(TYPES) else set()
        cats = set(_cats(args))
        cstat = str(args.get('cstat', '')).strip()[:80]
        ok = {
            'udl': lambda r: not udl or in_udl(r, udl),
            'type': lambda r: not types or r['category'] in types,
            'cat': lambda r: not cats or r['cat'] in cats,
            'cstat': lambda r: not cstat or r['cs'] == ('' if cstat == '__none' else cstat),
        }

        def others(r, skip):
            return all(f(r) for k, f in ok.items() if k != skip)
        out = {'udl': {v: 0 for v in UDL_VALUES}, 'type': {v: 0 for v in TYPES},
               'cat': {k: 0 for k in statuses.ORDER}, 'cstat': collections.Counter()}
        for r in rows:
            if others(r, 'udl'):
                for v in out['udl']:
                    out['udl'][v] += in_udl(r, v)
            if others(r, 'type') and r['category'] in out['type']:
                out['type'][r['category']] += 1
            if others(r, 'cat'):
                out['cat'][r['cat']] += 1
            if others(r, 'cstat'):
                out['cstat'][r['cs']] += 1
        out['cstat'] = [{'value': k or '__none', 'label': k or '(tom)', 'n': n} for k, n in sorted(out['cstat'].items(), key=lambda x: (x[0] == '', x[0].casefold()))][:200]
        out['total'] = sum(1 for r in rows if others(r, ''))
        # Visning: hvor mange linjer under EA / minor-linjer de øvrige valg giver
        ec, ep, _ = _list_clause(c, dict(args, ea='only'), db, links)
        out['ea'] = c.execute(f'SELECT COUNT(*) FROM renewal_rows WHERE {ec}', ep).fetchone()[0]
        mc, mp, _ = _list_clause(c, dict(args, minor='show'), db, links)
        out['minor'] = c.execute(f'SELECT COUNT(*) FROM renewal_rows WHERE ({mc}) AND minor=1', mp).fetchone()[0]
    # v1.39.6 (PR B, ejerens tillæg #153): antal ved hvert Cisco-kvartal i "Udløb" = periodens grundlag (nuværende og
    # tidligere perioder, samme tal som kortene) for fanen/ansvarlig og type – ét periodeopslag for alle ni kvartaler.
    opts = period_status.quarter_options()
    owner_ok, types = _period_filters(args)
    items = period_status.line_items(db, [(opts[0]['from'], opts[-1]['to'])], owner_ok, types)
    out['quarters'] = [dict(o, n=sum(1 for x in items if o['from'] <= x['period'] <= o['to'])) for o in opts]
    return out


def numbers_for(db, args, kind='instance'):
    """v1.27.0 (#42): alle filtrerede instans- eller serienumre (til "Kopiér alle filtrerede instansnumre")."""
    col = 'instance' if kind == 'instance' else 'serial'
    rids = [int(x) for x in str(args.get('rids', '')).split(',') if x.strip().isdigit()][:200000]
    if rids:   # markerede linjer (også på andre sider) – uafhængigt af filtrene
        clause, params = 'rid IN (SELECT value FROM json_each(?))', [json.dumps(rids)]
    with _connect(db) as c:
        if not rids:   # alle filtrerede linjer – samme søgeregel som listen og eksporten
            clause, params, _ = _list_clause(c, _prep(c, args), db)
        vals = [r[0] for r in c.execute(f"SELECT {col} FROM renewal_rows WHERE {clause} AND COALESCE({col},'')<>'' ORDER BY end_iso, customer LIMIT 200000", params)]
    return {'kind': col, 'values': list(dict.fromkeys(vals)), 'total': len(vals)}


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
    with _connect(db) as c:
        args = _prep(c, args)
        clause, params = _where(args, skip=col)
        clause, params = _cat_clause(c, db, clause, params, args)
        return colfilter.sql_values(c, 'FROM renewal_rows WHERE ' + clause, params, CF_EXPR[col], str(args.get('search', '')).strip()[:200])


def _event(c, ident, row, old, new):
    try:
        c.execute('INSERT INTO pmc_status_events(line_key,owner,customer,old_status,new_status,expiry,opportunity,changed,source) VALUES(?,?,?,?,?,?,?,?,?)',
                  ('R|' + ident, row['owner'], row['customer'], old or '', new, row['end_iso'], row['value'] or '',
                   datetime.datetime.now().isoformat(timespec='seconds'), 'renewal'))
    except sqlite3.OperationalError:
        pass


def _alog(c, r, action, fld='', old='', new='', batch=None, ref='', reason=''):
    """v1.30.0: én hændelse pr. linje i aktivitetsloggen – i samme transaktion som ændringen. ref/reason bruges, når
    ændringen kommer fra et Renewal-tilbud (v1.28.0): fx ref "KL-1001 v2", reason "Fravalgt i tilbuddet"."""
    activity.log(c, action, 'line', r['ident'], field=fld, old=old, new=new, period=(r.get('end_iso') or '')[:10],
                 customer=r.get('customer') or '', ref=ref or (batch['ref'] if batch and batch['n'] > 1 else ''), reason=reason,
                 details={'pmc_id': r.get('pmc_id'), 'serial': r.get('serial') or '', 'instance': r.get('instance') or '',
                          'product': r.get('product') or '', 'mass': batch['n'] if batch and batch['n'] > 1 else 0})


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
    elif action == 'follow_pmc':  # v1.22.0: ophæv programmets forrang (felt eller begge)
        if field not in ('', 'customer_status', 'comment'):
            raise ValueError('Ugyldigt felt')
    elif field not in ('customer_status', 'comment'):
        raise ValueError('Ugyldigt felt')
    if field == 'customer_status' and value and value not in pmc.CUSTOMER_STATUSES:
        raise ValueError('Ukendt kundestatus')
    if len(value) > 3000:
        raise ValueError('Teksten er for lang')
    stamp = datetime.datetime.now().isoformat(timespec='seconds')
    done = set()
    rebuild(db)
    # v1.21.3: alle linjer gemmes i ÉN kort transaktion – enten gemmes alt, eller intet (ingen delvise skrivninger).
    c = sqlite3.connect(db, timeout=30, isolation_level=None)
    c.row_factory = sqlite3.Row
    try:
        c.execute('BEGIN IMMEDIATE')
        # Linje-ID'er (rid) gælder kun for én udgave af listen – udgavenummeret er derfor obligatorisk og
        # tjekkes inde i skrivelåsen (manglende, tomt eller forældet nummer afvises; intet gemmes).
        sent = str(data.get('build') or '').strip()
        if not sent:
            raise Stale(MISSING_MSG)
        if sent != build_id(c):
            raise Stale(STALE_MSG)
        rows = []
        for k in range(0, len(rids), 500):
            part = rids[k:k + 500]
            rows += [dict(r) for r in c.execute(f'SELECT * FROM renewal_rows WHERE rid IN ({",".join("?" for _ in part)})', part)]
        followed = skipped = locked = 0
        batch = {'n': len(rows), 'ref': f'Massehandling {stamp} ({len(rows)} linjer)'}
        # Leverance 3 (#63): manuel Booket kræver en ikke-tom årsag, og en låst linje (bookinglås) kan ikke skifte væk fra
        # Booket ad denne vej (manuel: "Ophæv manuel Booket"; tilbudsbooking: kan ikke frigives her). Alt eller intet.
        import locks
        reason = str(data.get('reason') or '').strip()
        if len(reason) > 1000:
            raise ValueError('Årsagen er for lang (højst 1000 tegn)')
        if field == 'customer_status' and action not in ('follow_pmc', 'dismiss'):
            if value in BOOKED and not reason and any((r['customer_status'] or '') != value for r in rows):
                raise ValueError('Skriv en årsag til den manuelle Booket-markering. Intet er gemt.')
            blocked = [m for m in (locks.guard_status_change(c, r, value) for r in rows if (r['customer_status'] or '') != value) if m]
            if blocked:
                raise ValueError('Bookinglås – intet er gemt. ' + ' '.join(blocked[:5]) + (f' (+{len(blocked) - 5} flere)' if len(blocked) > 5 else ''))
        for r in rows:
            if action == 'follow_pmc':
                if r['pmc_id'] is None:
                    skipped += 1  # linjer uden for PMC-arket har ingen PMC-værdi at følge
                    continue
                if r['pmc_id'] in done:
                    continue
                if field in ('', 'customer_status'):
                    xl = c.execute("SELECT COALESCE(xl_status,'') FROM pmc_rows WHERE id=?", (r['pmc_id'],)).fetchone()
                    if xl and xl[0] != (r['customer_status'] or '') and locks.guard_status_change(c, r, xl[0]):
                        locked += 1   # #63: "Følg PMC-arket igen" frigiver ikke en bookinglås
                        continue
                done.add(r['pmc_id'])
                followed += follow_pmc_row_c(c, r, field, batch=batch)
                continue
            if action == 'dismiss':
                # Gennemgang af PR #57: kun en faktisk afvisning af et eksisterende signal – én gang pr. linje i handlingen
                # (også når samme linje optræder flere gange eller i flere grupper á 500). En linje uden signal røres ikke,
                # så en tidligere afvisning ikke overskrives med en tom værdi.
                if not r['signal_key'] or ('dismiss', r['ident']) in done:
                    continue
                done.add(('dismiss', r['ident']))
                c.execute('INSERT INTO renewal_edits(ident,dismissed,changed) VALUES(?,?,?) ON CONFLICT(ident) DO UPDATE SET dismissed=excluded.dismissed,changed=excluded.changed',
                          (r['ident'], r['signal_key'], stamp))
                c.execute("UPDATE renewal_rows SET signal='',signal_key='' WHERE ident=?", (r['ident'],))
                _mark(c, 'ident', r['ident'])
                _alog(c, r, 'line_dismiss', '', r.get('signal') or '', '', batch)
                continue
            write_c(c, r, field, value, stamp, done, batch=batch, reason=reason if field == 'customer_status' else '')
        c.execute('COMMIT')
    except BaseException:
        if c.in_transaction:
            c.execute('ROLLBACK')
        raise
    finally:
        c.close()
    _changed(db)
    if action == 'follow_pmc':
        return {'ok': True, 'updated': followed, 'skipped': skipped, 'locked': locked}
    return {'ok': True, 'updated': len(rows)}


def write_c(c, r, field, value, stamp, done=None, batch=None, log=True, ref='', reason=''):
    """Én linjes status eller kommentar – den ENE skrivevej for flueben/masseopdatering og (v1.28.0) Renewal-tilbud.
    Linjer i PMC-arket gemmes på PMC-linjen med programmets forrang (overlever ny PMC-import); andre linjer i
    renewal_edits. Værdien hører til linjens nuværende fornyelsesperiode (Ciscos slutdato, v1.23.0). Kaldes inde i en
    åben skrivetransaktion. Returnerer False, hvis linjen allerede er skrevet i samme handling (samme PMC-linje).
    v1.30.0: aktivitetsloggen skrives HER (samme transaktion) – én hændelse pr. linje og faktisk ændring, uanset om ændringen
    kommer fra fluebenet, masseændring eller et tilbud. log=False bruges kun, når kalderen selv logger det samlede resultat
    (genvalg: status fra før fravalget + "Følg PMC-arket igen" = én hændelse)."""
    done = set() if done is None else done
    if r['pmc_id'] is not None:
        if r['pmc_id'] in done:
            return False
        pmc.update_line_c(c, r['pmc_id'], field, value, r['end_iso'] or None)
        done.add(r['pmc_id'])
        _mark(c, 'pmc', r['pmc_id'])
        c.execute(f'UPDATE renewal_rows SET {field}=? WHERE pmc_id=?', (value, r['pmc_id']))
        where, key = 'pmc_id=?', r['pmc_id']
    else:
        if r['ident'] in done:
            return False
        done.add(r['ident'])
        _mark(c, 'ident', r['ident'])
        if field == 'customer_status' and (r['customer_status'] or '') != value:
            _event(c, r['ident'], r, r['customer_status'], value)
        # v1.23.0: værdien hører til linjens nuværende periode (Ciscos slutdato)
        c.execute(f'INSERT INTO renewal_edits(ident,{field},changed,period) VALUES(?,?,?,?) ON CONFLICT(ident) DO UPDATE SET {field}=excluded.{field},changed=excluded.changed,'
                  "period=CASE WHEN excluded.period<>'' THEN excluded.period ELSE renewal_edits.period END",
                  (r['ident'], value, stamp, r['end_iso'] or ''))
        c.execute(f'UPDATE renewal_rows SET {field}=? WHERE ident=? AND pmc_id IS NULL', (value, r['ident']))
        where, key = 'ident=? AND pmc_id IS NULL', r['ident']
    if log and (r[field] or '') != value:
        _alog(c, r, 'line_status' if field == 'customer_status' else 'line_comment', field, r[field] or '', value, batch, ref, reason)
    if field == 'comment':
        _refresh_stext(c, where, (key,))
    if field == 'customer_status':
        if value in BOOKED or value in LOST:
            c.execute(f"UPDATE renewal_rows SET signal='',signal_key='' WHERE {where}", (key,))
        _restate_rows(c, where, (key,))
    return True


def follow_pmc_row_c(c, r, field='customer_status', batch=None, log=True, ref='', reason=''):
    """v1.22.0-reglen "Følg PMC-arket igen" for én overbliks-linje i PMC-arket (samme kode som fluebenet).
    v1.30.0: logger én hændelse pr. felt, der følger arket igen (med værdien før og efter)."""
    _mark(c, 'pmc', r['pmc_id'])
    before = c.execute('SELECT customer_status,comment FROM pmc_rows WHERE id=?', (r['pmc_id'],)).fetchone()
    got = pmc.follow_pmc_c(c, r['pmc_id'], field)
    done = bool(got)
    p = c.execute('SELECT customer_status,comment FROM pmc_rows WHERE id=?', (r['pmc_id'],)).fetchone()
    if log:
        for fld in got:
            i = 0 if fld == 'customer_status' else 1
            _alog(c, r, 'line_follow_pmc', fld, before[i] or '', p[i] or '', batch, ref, reason)
    c.execute('UPDATE renewal_rows SET customer_status=?,comment=? WHERE pmc_id=?', (p[0] or '', p[1] or '', r['pmc_id']))
    _restate_rows(c, 'pmc_id=?', (r['pmc_id'],))
    _refresh_stext(c, 'pmc_id=?', (r['pmc_id'],))
    return done


def quote_owner(r, qlinks):
    """(ansvarlig, tilbudsnr.) fra det nyeste Renewal-tilbud i linjens nuværende periode – eller None."""
    best = None
    for m in pmc.matches_for_row(r, qlinks):
        if m.get('kind') != 'renewal' or not m.get('latest', True) or not str(m.get('owner') or '').strip():
            continue
        if pmc.link_is_old(m, pmc.row_period(r)):
            continue
        if best is None or m['id'] > best['id']:
            best = m
    return (best['owner'], best['draft']) if best else None


def apply_quote_owners(c, qlinks=None):
    """v1.28.0: genberegn ansvarlig fra Renewal-tilbud uden fuld ombygning (efter gem, booking, papirkurv m.m.).
    Kun linjer, der kan være påvirket: linjer med ansvarlig fra et tilbud og linjer med et tilbudsnummer."""
    if qlinks is None:
        qlinks = pmc.quote_links_c(c)
    canon = _employees(c)
    inst = sorted({num_key(k[1]) for k in qlinks if k[0] == 'I'})
    ser = sorted({num_key(k[1]) for k in qlinks if k[0] == 'S'})   # serie kun fra tilbudslinjer uden instansnummer
    try:
        rows = [dict(zip(('rid', 'instance', 'serial', 'end_iso', 'owner', 'owner_src', 'owner_base', 'owner_base_src'), x)) for x in c.execute(
            "SELECT rid,instance,serial,end_iso,owner,owner_src,COALESCE(owner_base,owner),COALESCE(owner_base_src,owner_src) FROM renewal_rows "
            "WHERE minor=0 AND (owner_src LIKE 'Tilbud %' OR instance_n IN (SELECT value FROM json_each(?)) OR serial_n IN (SELECT value FROM json_each(?)))",
            (json.dumps(inst), json.dumps(ser)))]
    except sqlite3.OperationalError:
        return 0
    changed = []
    for r in rows:
        owner, src = r['owner_base'] or '', r['owner_base_src'] or ''
        if not owner:   # kun som sidste udvej – PMC, konto, koncern og kundekartotek går forrest
            qo = quote_owner(r, qlinks)
            if qo:
                owner, src = canon(qo[0]), 'Tilbud ' + qo[1]
        if (owner, src) != (r['owner'] or '', r['owner_src'] or ''):
            c.execute('UPDATE renewal_rows SET owner=?,owner_src=? WHERE rid=?', (owner, src, r['rid']))
            changed.append(r['rid'])
    if changed:
        _refresh_stext(c, 'rid IN (SELECT value FROM json_each(?))', (json.dumps(changed),))
    return len(changed)


def quotes_changed(db):
    """v1.28.0: kaldes efter alle ændringer af Renewal-tilbud (gem, booking, genåbning, status, papirkurv, arkiv)."""
    with sqlite3.connect(db, timeout=30) as c:
        if not c.execute("SELECT name FROM sqlite_master WHERE name='renewal_rows'").fetchone():
            return
        if 'owner_base' not in {x[1] for x in c.execute('PRAGMA table_info(renewal_rows)')}:
            return   # bygges om ved næste søgning (fingeraftryk v7)
        _mark(c, 'owners', 'quotes')   # ombygning i gang: genberegnes efter ombytningen
        apply_quote_owners(c)
    _changed(db)


EXPORT_COLS = [('Kategori', 'category_label'), ('Kunde', 'customer'), ('Koncern', 'gu_name'), ('Cisco-konto', 'customer_id'),
               ('Produkt', 'product'), ('Beskrivelse', 'description'), ('Serienummer', 'serial'), ('Instansnummer', 'instance'),
               ('Hovedlinje (instansnummer)', 'main_instance'),   # #308 krav 5: hovedlinjens instansnummer for minor-linjer
               ('Kontrakt', 'contract'), ('Cisco-status', 'cisco_status'), ('Slutdato', 'end_iso'), ('Last Date of Support', 'ldos_iso'),
               ('Service level', 'service_level'), ('Regel', 'rule_label'), ('I PMC', 'in_pmc_label'), ('Ansvarlig', 'owner'),
               ('Ansvarlig fundet via', 'owner_src'), ('Listepris (PMC)', 'value'), ('Listepris anslået', 'value_est_amt'), ('Anslået – bemærkning', 'est_note'), ('Status på kunden', 'customer_status'), ('Statuskategori', 'status_cat'), ('Kommentar', 'comment'),
               ('Servicetilstand (E)', 'nav'), ('Tilbudsnr. (PMC)', 'quote_no'), ('Afledt status', 'derived_status'), ('Tilbudsbehandling', 'treatment'),
               ('EA', 'ea'), ('Cisco viser fornyet', 'signal'),
               ('Kunden har fravalgt dyre enheder', 'dear_label'), ('Reason for ineligibility (Cisco)', 'inelig'),
               ('Tilbud i programmet', 'quote_refs'), ('Gentegningskladde', 'basket_refs'),   # v1.28.0 (#50), v1.31.0 (#59)
               ('Booket dækning til', 'booked_cov_end')]   # v1.37.1 (#88 del 1): kun en aktiv tilbudsbooking, der afventer Cisco


def export_xlsx(db, args):
    import io
    import atea_style as A
    with _connect(db) as c:
        clause, params, _ = _list_clause(c, _prep(c, args), db)   # samme søgeregel som listen
        rows = [dict(r) for r in c.execute(f'SELECT * FROM renewal_rows WHERE {clause} ORDER BY end_iso=\'\', end_iso, customer LIMIT 200000', params)]
        offers = _offers(c, [r.get('pmc_id') for r in rows])
        import quote_sync   # #88 del 1: samme regel som visningen; kun den bookede dato, der afventer Cisco
        cov = {k: v['end'] for k, v in quote_sync.coverage_map(c, rows).items() if v.get('state') == 'pending'}
    links = pmc.quote_links(db)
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
        cat, derived, offer, treatment = classify_row(r, offers, links)   # v1.27.0 (#42): samme regel som overalt
        r.update(status_cat=statuses.LABELS[cat], derived_status=derived, quote_no=offer, treatment=pmc.TREATMENT_LABELS.get(treatment, ''))
        lf = pmc.link_for_row(r, links)
        if treatment == 'declined_pending' and lf.get('pending'):   # v1.37.0 (#74)
            r['treatment'] += ' ' + ', '.join(lf['pending'])
        if treatment == 'in_basket' and lf.get('basket_pending'):   # v1.37.0 (#74, PR 2)
            r['treatment'] = pmc.BASKET_PENDING_LABEL + ' ' + ', '.join(lf['basket_pending'])
        r['quote_refs'] = ', '.join(f"{q['draft']} v{q['version']}" + (' (fravalgt)' if q.get('excluded') else ' (booket)' if q.get('booked') else '')
                                    for q in lf['quote_links'])
        r['basket_refs'] = ', '.join(b['number'] for b in lf.get('baskets') or [])
        r['booked_cov_end'] = quote_sync._dk(cov.get(r.get('ident'), ''))
        r['main_instance'] = (r.get('parent_instance') or '') if r.get('minor') else ''   # tom for hovedlinjer og PMC-rækker
        for j, (_, k) in enumerate(EXPORT_COLS):
            v = r.get(k)
            if k in ('value', 'value_est_amt') and v is not None:
                ws.write_number(i, j, v, money)
            elif v not in (None, ''):
                ws.write_string(i, j, str(v))
    ws.freeze_panes(1, 0)
    ws.autofilter(0, 0, max(1, len(rows)), len(EXPORT_COLS) - 1)
    for j, w in enumerate([10, 30, 26, 12, 20, 34, 16, 14, 16, 14, 11, 11, 11, 12, 26, 9, 18, 18, 12, 12, 30, 18, 14, 40, 14, 14, 14, 16, 12, 18, 34, 14, 30, 30, 16]):
        ws.set_column(j, j, w)
    wb.close()
    return out.getvalue()


def sync_pmc_row(db, pmc_id):
    """Status/comment edited in the PMC-ark view -> same values in the combined overview (no full rebuild)."""
    with sqlite3.connect(db) as c:
        if not c.execute("SELECT name FROM sqlite_master WHERE name='renewal_rows'").fetchone():
            return
        _mark(c, 'pmc', pmc_id)
        p = c.execute('SELECT customer_status,comment FROM pmc_rows WHERE id=?', (pmc_id,)).fetchone()
        if p:
            c.execute('UPDATE renewal_rows SET customer_status=?,comment=? WHERE pmc_id=?', (p[0] or '', p[1] or '', pmc_id))
            if (p[0] or '') in BOOKED or (p[0] or '') in LOST:
                c.execute("UPDATE renewal_rows SET signal='',signal_key='' WHERE pmc_id=?", (pmc_id,))
            _restate_rows(c, 'pmc_id=?', (pmc_id,))
            _refresh_stext(c, 'pmc_id=?', (pmc_id,))
    _changed(db)
