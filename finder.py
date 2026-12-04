"""'Find enhed' (v1.15.1): one search for a serial or instance number across ALL data.

Searches every CCW-R line (Service, Licenser and Subscriptions – also lines not in the latest export and lines
deselected in Navision), PMC and saved quotes, and explains why a line may be hidden in the normal views.
Dashes and spaces are ignored, so Q2MW-GJUN-RXLB and Q2MWGJUNRXLB match each other. Read-only.
"""
import sqlite3, json
import navstate, eastate, recon
import stp   # #348 (K5): serviceforslag på udækkede enheder – kun visning

# #258 (designspec AFL-I258-2 afsnit 5): forklaringen på linjer, der ikke tæller med i tallene
WHY_DNR_EA = "Tæller ikke med i tallene – Cisco har markeret linjen 'Do Not Renew', fordi den er flyttet til en EA."
WHY_EA = 'Tæller ikke med i tallene – under EA ({}).'
WHY_SUB = 'Tæller ikke med i tallene – fornyes via subscription {}, som tælles i Subscriptions.'
# #261 (designspec afsnit 5): Find enhed – takeover-mulighed (samme regel som overblikket, recon.is_takeover)
WHY_TAKEOVER = ('Tæller ikke med i tallene – Cisco viser linjen som en mulig overtagelse (Potential Takeover). '
                'Kundenummeret på linjen bruges ikke til ansvarlig, kundekort eller kundeportal.')
WHY_SUB_NONE = 'Tæller ikke med i tallene – fornyes via subscription (Sub-ID mangler i Ciscos tekst).'


def dnr_info(ea_label, inelig, related_sub, service_level):
    """#258: ('ea' | 'viasub' | '', Sub-ID'er, forklaring) med samme regel som overblikket (recon.classify): EA-data først,
    så Ciscos "Do Not Renew"-tekst, så SBP/L0SPT med Related Subscription ID."""
    if ea_label:
        return 'ea', [], WHY_EA.format(ea_label)
    if recon.inelig_kind(inelig) == 'ea':
        return 'ea', [], WHY_DNR_EA
    v = recon.via_sub({'inelig': inelig, 'related_sub': related_sub, 'service_level': service_level})
    if v:
        subs = [x for x in v.split(',') if x and x != '-']
        return 'viasub', subs, WHY_SUB.format(' og '.join(subs)) if subs else WHY_SUB_NONE
    return '', [], ''


LABEL = {'service': 'Service', 'license': 'Licenser', 'subscription': 'Subscriptions', 'uncovered': 'Udækkede enheder'}


def _n(v):
    return ''.join(ch for ch in str(v or '').upper() if ch not in '- ')


def find(db, q):
    qn = _n(q)
    if len(qn) < 4:
        raise ValueError('Skriv mindst 4 tegn af serie- eller instansnummeret')
    out = {'q': q, 'ccwr': [], 'pmc': [], 'quotes': []}
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        nav = navstate.load(c)
        ea = eastate.load(c)
        expr = lambda col: f"replace(replace(upper({col}),'-',''),' ','')"
        try:
            rows = c.execute(
                'SELECT category,product,description,serial,instance,parent_serial,parent_instance,contract_id,status,end_date,end_date_iso,'
                'end_customer_name,end_customer_id,end_customer_gu_name,in_latest,last_seen,service_level,COALESCE(quantity,\'\') AS quantity,COALESCE(related_sub_id,\'\') AS related_sub,'
                "COALESCE(json_extract(raw,'$.\"Reason for ineligibility\"'),'') AS inelig,"
                "COALESCE(json_extract(raw,'$.\"Potential Takeover\"'),'') AS takeover FROM ccwr_lines WHERE "
                + ' OR '.join(f'instr({expr(k)},?)>0' for k in ('serial', 'instance', 'parent_serial', 'parent_instance'))
                + ' ORDER BY in_latest DESC, end_date_iso DESC LIMIT 60', [qn] * 4).fetchall()
        except sqlite3.OperationalError:
            rows = []
        for r in rows:
            nv = navstate.lookup(nav[0], nav[1], r['instance'], r['serial'])
            ev = eastate.lookup(ea[0], ea[1], r['instance'], r['serial'], r['service_level'])
            why = []
            if r['category'] == 'uncovered':
                why.append(f"Udækket enhed ({r['status'] or 'ingen kontrakt'}) fra CCW-R → Assets – installeret uden servicekontrakt. Mulighed for at tilbyde service")
            if r['category'] == 'subscription':
                why.append('Ligger under Subscriptions i CCW-R (fx Meraki-hardware) – vises ikke i Service/Licenser, og Subscriptions-visningen søger ikke på serienummer')
            if not r['in_latest']:
                why.append(f"Ikke med i seneste CCW-R-eksport (sidst set {str(r['last_seen'] or '')[:10]}) – vælg 'Alle linjer'")
            # #174: et fravalg i PMC skjuler ikke længere linjen i Cisco-visningerne – det vises kun som mærket "Fravalgt via PMC"
            if qn not in _n(r['serial']) and qn not in _n(r['instance']):
                why.append('Fundet som overordnet enhed (Parent) på denne linje')
            dnr, subs = '', []
            takeover = r['category'] in ('service', 'license') and recon.is_takeover(r['takeover'])   # #261: reglen kommer før EA/Do Not Renew
            if takeover:
                why.insert(0, WHY_TAKEOVER)
            elif r['category'] in ('service', 'license'):   # #258: reglen gælder kun Service og Licenser (som overblikket)
                dnr, subs, w = dnr_info(ev, r['inelig'], r['related_sub'], r['service_level'])
                if w:
                    why.insert(0, w)
            out['ccwr'].append({'category': r['category'], 'view': LABEL.get(r['category'], r['category']), 'product': r['product'], 'description': r['description'],
                                'serial': r['serial'], 'instance': r['instance'], 'contract': r['contract_id'], 'status': r['status'], 'end': r['end_date'],
                                'customer': r['end_customer_name'], 'customer_id': r['end_customer_id'], 'gu_name': r['end_customer_gu_name'],
                                'in_latest': bool(r['in_latest']), 'nav': nv, 'ea': ev, 'why': why,
                                'dnr': dnr, 'subs': subs, 'takeover': takeover})
            if r['category'] == 'uncovered':   # #348 (K5): antal forslag og tilstand – ingen priser (de hentes med /api/find/serviceforslag)
                try:
                    out['ccwr'][-1]['stp'] = stp.summary(c, r['product'])
                except sqlite3.OperationalError:
                    out['ccwr'][-1]['stp'] = {'state': 'nofile', 'count': 0, 'programs': 0}
                out['ccwr'][-1]['quantity'] = r['quantity']
        try:
            latest = c.execute('SELECT MAX(id) FROM pmc_imports').fetchone()[0]
            prow = c.execute('SELECT id,customer,product,serial,instance,expiry,owner,customer_status,selection,service FROM pmc_rows WHERE import_id=? AND ('
                             + ' OR '.join(f'instr({expr(k)},?)>0' for k in ('serial', 'instance')) + ') LIMIT 40', (latest, qn, qn)).fetchall() if latest else []
        except sqlite3.OperationalError:
            prow = []
        # #258: PMC-rækkens linje i overblikket (samme regel som der) – kun aflæsning af det senest byggede overblik
        try:
            ov = {x[0]: (x[1], x[2] or '') for x in c.execute(
                "SELECT pmc_id,rule,via_sub FROM renewal_rows WHERE src='cisco' AND pmc_id IN (SELECT value FROM json_each(?))",
                (json.dumps([x['id'] for x in prow]),))} if prow else {}
        except sqlite3.OperationalError:
            ov = {}
        for r in prow:
            ev = eastate.lookup(ea[0], ea[1], r['instance'], r['serial'], r['service'])
            rule, vs = ov.get(r['id'], ('', ''))
            dnr, subs, why = '', [], []
            if ev:
                dnr, why = 'ea', [WHY_EA.format(ev)]
            elif rule == 'ea':
                dnr, why = 'ea', [WHY_DNR_EA]
            elif rule == 'viasub':
                subs = [x for x in vs.split(',') if x and x != '-']
                dnr, why = 'viasub', [WHY_SUB.format(' og '.join(subs)) if subs else WHY_SUB_NONE]
            out['pmc'].append({'customer': r['customer'], 'product': r['product'], 'serial': r['serial'], 'instance': r['instance'], 'expiry': r['expiry'],
                               'owner': r['owner'], 'status': r['customer_status'], 'selection': navstate.label(r['selection']), 'ea': ev, 'why': why,
                               'dnr': dnr, 'subs': subs})
        try:
            quotes = c.execute('SELECT id,name,draft,version,status,lines FROM quotes WHERE COALESCE(deleted,0)=0 ORDER BY id DESC LIMIT 3000').fetchall()
        except sqlite3.OperationalError:
            quotes = []
        for qrow in quotes:
            try:
                lines = json.loads(qrow['lines'] or '[]')
            except ValueError:
                continue
            if any(qn in _n(ln.get('serial')) or qn in _n(ln.get('instance')) for ln in lines if isinstance(ln, dict)):
                out['quotes'].append({'id': qrow['id'], 'name': qrow['name'], 'draft': qrow['draft'], 'version': qrow['version'], 'status': qrow['status'] or 'Kladde'})
                if len(out['quotes']) >= 20:
                    break
    _booked_cov(db, out['ccwr'] + out['pmc'])
    out['total'] = len(out['ccwr']) + len(out['pmc']) + len(out['quotes'])
    return out


def _booked_cov(db, items):
    """#88 del 1 (v1.37.1): "Booket til <dato> – afventer Cisco" (eller en afvigelse) på de fundne linjer – samme regel som
    Fornyelsesoverblikket. Læser kun.
    AFL-120-2: (fund 2) overblikket bringes først up to date med de aktuelle kilder (samme genberegning som de øvrige
    visninger – fx efter en Cisco-import); (fund 3) samme sikre identifikation som overblikket og bookingen: instansnummer,
    ellers serienummer + produkt (history.ident). Kun når identen svarer til præcis én hovedlinje – ved tvivl ingen dato."""
    try:
        import history, renewal, quote_sync
        for it in items:
            it['_ident'] = (history.ident(it.get('instance') or '', it.get('serial') or '', it.get('product') or ''),
                            renewal.num_key(it.get('instance') or ''))
        if not any(any(it['_ident']) for it in items):
            return
        renewal.rebuild(db)
        with sqlite3.connect(db) as c:
            c.row_factory = sqlite3.Row
            cache = {}
            for it in items:
                key = it['_ident']
                if not any(key):
                    continue
                if key not in cache:
                    rows = [dict(r) for r in c.execute('SELECT * FROM renewal_rows WHERE minor=0 AND ident=? LIMIT 2', (key[0],))] if key[0] else []
                    if not rows and key[1]:   # som før: instansnummeret efter overblikkets opslagsregel (fx med bindestreg i PMC-arket)
                        rows = [dict(r) for r in c.execute('SELECT * FROM renewal_rows WHERE minor=0 AND instance_n=? LIMIT 2', (key[1],))]
                    cache[key] = quote_sync.coverage(c, rows[0]) if len(rows) == 1 else None
                if cache[key]:
                    it['booked_cov'] = cache[key]
    except sqlite3.OperationalError:
        pass
    finally:
        for it in items:
            it.pop('_ident', None)
