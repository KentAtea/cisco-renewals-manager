"""'Find enhed' (v1.15.1): one search for a serial or instance number across ALL data.

Searches every CCW-R line (Service, Licenser and Subscriptions – also lines not in the latest export and lines
deselected in Navision), PMC and saved quotes, and explains why a line may be hidden in the normal views.
Dashes and spaces are ignored, so Q2MW-GJUN-RXLB and Q2MWGJUNRXLB match each other. Read-only.
"""
import sqlite3, json
import navstate, eastate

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
                'end_customer_name,end_customer_id,end_customer_gu_name,in_latest,last_seen,service_level FROM ccwr_lines WHERE '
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
            if nv == navstate.FRAVALGT:
                why.append("Fravalgt i Navision (PMC Servicetilstand) – skjult som standard; vælg 'Vis også fravalgte'")
            if qn not in _n(r['serial']) and qn not in _n(r['instance']):
                why.append('Fundet som overordnet enhed (Parent) på denne linje')
            out['ccwr'].append({'category': r['category'], 'view': LABEL.get(r['category'], r['category']), 'product': r['product'], 'description': r['description'],
                                'serial': r['serial'], 'instance': r['instance'], 'contract': r['contract_id'], 'status': r['status'], 'end': r['end_date'],
                                'customer': r['end_customer_name'], 'customer_id': r['end_customer_id'], 'gu_name': r['end_customer_gu_name'],
                                'in_latest': bool(r['in_latest']), 'nav': nv, 'ea': ev, 'why': why})
        try:
            latest = c.execute('SELECT MAX(id) FROM pmc_imports').fetchone()[0]
            prow = c.execute('SELECT customer,product,serial,instance,expiry,owner,customer_status,selection,service FROM pmc_rows WHERE import_id=? AND ('
                             + ' OR '.join(f'instr({expr(k)},?)>0' for k in ('serial', 'instance')) + ') LIMIT 40', (latest, qn, qn)).fetchall() if latest else []
        except sqlite3.OperationalError:
            prow = []
        for r in prow:
            ev = eastate.lookup(ea[0], ea[1], r['instance'], r['serial'], r['service'])
            why = ["Under EA – skjult som standard i Fornyelsesoverblik; vælg 'Vis også linjer under EA'"] if ev else []
            out['pmc'].append({'customer': r['customer'], 'product': r['product'], 'serial': r['serial'], 'instance': r['instance'], 'expiry': r['expiry'],
                               'owner': r['owner'], 'status': r['customer_status'], 'selection': navstate.label(r['selection']), 'ea': ev, 'why': why})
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
