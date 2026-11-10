"""KAM package for one koncern from EA Finder (v1.11.8): internal Excel workbook + ready e-mail text.

Local only. The workbook contains customer data and is marked INTERNAL – it is meant for an Atea KAM,
not for the customer. Scores are indications, never Cisco EA eligibility.
"""
import sqlite3, datetime, io, re
import blanks   # #252
import ea_engine
import navstate
import qs

INTERNAL = 'INTERNT – må ikke videresendes til kunden'
DISCLAIMER = ('Indikationer fra Ateas egne data (Cisco CCW-R, PMC og Subscriptions). Scorerne er ikke Ciscos vurdering af '
              'EA-berettigelse. Minimumsforbrug, suite-dækning, Installed Base og gældende programregler skal altid bekræftes '
              'med Cisco. Beløb fra PMC (Adjusted Opportunity) er ikke verificeret mod kildevaluta.')
CAT_LABEL = {'service': 'Service', 'license': 'Licens', 'subscription': 'Subscription'}


def _money(v):
    try:
        return float(str(v or '').replace(',', '.'))
    except ValueError:
        return None


def _date(iso):
    try:
        return datetime.date.fromisoformat(str(iso or '')[:10])
    except ValueError:
        return None


def _dk(iso):
    d = _date(iso)
    return d.strftime('%d-%m-%Y') if d else ''


def _lines(db, key):
    kind, _, val = key.partition(':')
    where = {'GU': 'end_customer_gu=?', 'EC': "COALESCE(end_customer_gu,'')='' AND end_customer_id=?",
             'NAME': "COALESCE(end_customer_gu,'')='' AND COALESCE(end_customer_id,'')='' AND UPPER(TRIM(end_customer_name))=?"}.get(kind)
    if not where:
        raise ValueError('Ugyldig kunde')
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        rows = [dict(r) for r in c.execute(
            'SELECT category,end_customer_id,end_customer_name,product,description,product_sub_type,service_level,contract_id,'
            'instance,serial,quantity,status,start_date_iso,end_date_iso,last_date_of_support_iso,po_number FROM ccwr_lines '
            f'WHERE in_latest=1 AND {where} ORDER BY end_date_iso,product', (val,))]
        pmc = {}
        try:
            latest = c.execute('SELECT MAX(id) FROM pmc_imports').fetchone()[0]
            if latest:
                for r in c.execute('SELECT instance,serial,owner,kam,customer_status,opportunity FROM pmc_rows WHERE import_id=?', (latest,)):
                    r = blanks.clean_dict(dict(r))   # #252: gemt "-" = tomt felt
                    for k in (('I', (r['instance'] or '').strip().upper()), ('S', (r['serial'] or '').strip().upper())):
                        if k[1] and k not in pmc:
                            pmc[k] = dict(r)
        except sqlite3.OperationalError:
            pass
        try:
            agents = {r[0]: r[1] for r in c.execute('SELECT sub_id,agent FROM sub_rows')}
        except sqlite3.OperationalError:
            agents = {}
        nav = navstate.load(c)
        qkam = qs.kam_map(c)   # #66
        # v1.21.0: after the switch date the responsible person also comes from the Fornyelsesoverblik (fallback via
        # same Cisco account / koncern / Kundekartotek) for lines that are not in the PMC sheet.
        rn_owner = {}
        try:
            import renewal
            if renewal.active(c):
                for inst, ser, own, src in c.execute("SELECT instance,serial,owner,owner_src FROM renewal_rows WHERE src='cisco' AND minor=0 AND owner<>''"):
                    for k in (('I', (inst or '').strip().upper()), ('S', (ser or '').strip().upper())):
                        if k[1] and k not in rn_owner:
                            rn_owner[k] = (own, src)
        except sqlite3.OperationalError:
            rn_owner = {}
        emps = {}
        try:
            import json
            for name, ini, al in c.execute('SELECT display_name,initials,aliases FROM employees WHERE active=1'):
                for t in [name, ini, *json.loads(al or '[]')]:
                    if t and str(t).strip():
                        emps[str(t).strip().casefold()] = name
        except (sqlite3.OperationalError, ValueError):
            pass
    canon = lambda v: emps.get(str(v or '').strip().casefold(), str(v or '').strip())
    for r in rows:
        contract = (r['contract_id'] or '').strip()
        cat = r['category']
        if cat == 'service' and contract.upper().startswith(('SUB', 'SR')):
            cat = 'subscription'
        r['cat'] = cat
        r['arch'] = ea_engine.ARCH_LABEL[ea_engine.classify_arch(r['product'], r['product_sub_type'], r['description'], r['service_level'])]
        hit = None
        for k in (('I', (r['instance'] or '').strip().upper()), ('S', (r['serial'] or '').strip().upper())):
            if k[1] and k in pmc:
                hit = (('instans' if k[0] == 'I' else 'serie'), pmc[k])
                break
        r['pmc'] = hit
        r['qs_kam'] = qs.kam_lookup(qkam, r['instance'], r['serial'], r['product'])   # #66: KAM fra QS (sikkert match)
        r['rn_owner'] = next((rn_owner[k] for k in (('I', (r['instance'] or '').strip().upper()), ('S', (r['serial'] or '').strip().upper()))
                              if k[1] and k in rn_owner), ('', ''))
        r['nav'] = navstate.lookup(nav[0], nav[1], r['instance'], r['serial'])
        r['ea_type'] = _ea_type(r['cat'], r['arch'])
        r['agent'] = canon(agents.get(contract, '')) if cat == 'subscription' else ''
        if hit:
            hit[1]['owner'] = canon(hit[1].get('owner'))
    return rows


def _detail(db, key):
    """Customer record with candidates for every EA type the koncern does not already have (score > 0)."""
    x = dict(ea_engine.customer_detail(db, key))
    cands = [(x['archs'][t]['label'] + ' EA', x['archs'][t]['score']) for t in ea_engine.ARCHS
             if not x['archs'][t]['has_ea'] and x['archs'][t]['score'] > 0]
    if not x['services']['has_ea'] and x['services']['score'] > 0:
        cands.append(('Services EA', x['services']['score']))
    x['candidates'] = [{'type': t, 'score': sc} for t, sc in sorted(cands, key=lambda c: -c[1])]
    x['best'] = max((sc for _, sc in cands), default=0)
    return x


EA_TYPES = ['Networking EA', 'Security EA', 'Collaboration EA', 'Data Center EA', 'Services EA']
OTHER_TYPE = 'Ingen EA-type (øvrige)'


def _ea_type(cat, arch_label):
    """Which EA a line belongs to: service contracts -> Services EA; licences/subscriptions -> the architecture's EA."""
    if cat == 'service':
        return 'Services EA'
    t = arch_label + ' EA'
    return t if t in EA_TYPES else OTHER_TYPE


def _type_info(x, t):
    """(score, has_ea text) for an EA type from the EA Finder record."""
    if t == 'Services EA':
        s = x['services']
        return s['score'], 'Ja (EAEMB)' if s['has_ea'] else 'Nej'
    for k in ea_engine.ARCHS:
        a = x['archs'][k]
        if a['label'] + ' EA' == t:
            return a['score'], ('Ja, til ' + _dk(a['ea_end'])) if a['has_ea'] else 'Nej'
    return None, ''


def _first(name):
    return (name or '').strip().split(' ')[0]


def _arguments(x):
    """Up to three short, plain reasons, best opportunity first."""
    out = []
    for cand in x['candidates'][:2]:
        t = cand['type']
        if t == 'Services EA':
            out += x['services']['reasons'][:2]
        else:
            arch = next((k for k in ea_engine.ARCHS if ea_engine.ARCH_LABEL[k] + ' EA' == t), None)
            if arch:
                out += x['archs'][arch]['reasons'][:2]
    seen, res = set(), []
    for r in out:
        if r not in seen:
            seen.add(r)
            res.append(r)
    return res[:3]


def _next_steps(x):
    steps = ['Kort intern afstemning: kundens strategi, Cisco-forbrug og hvem der ejer relationen.']
    nd = _date(x.get('next_end'))
    if nd:
        meet = nd - datetime.timedelta(days=60)
        if meet <= datetime.date.today():
            steps.append(f'Kundedialog hurtigst muligt – næste udløb er allerede {nd.strftime("%d-%m-%Y")}.')
        else:
            steps.append(f'Kundemøde senest {meet.strftime("%d-%m-%Y")} (60 dage før næste udløb {nd.strftime("%d-%m-%Y")}) om at samle aftalerne (co-term/EA).')
    else:
        steps.append('Kundemøde om at samle aftalerne (co-term/EA).')
    steps.append('Validér Installed Base, minimumsforbrug og EA-krav med Cisco, før der gives tilsagn til kunden.')
    if any(ea_engine.ARCH_LABEL[k] for k in ea_engine.ARCHS if x['archs'][k]['has_ea']) or x['services']['has_ea']:
        steps.append('Kunden har allerede EA på et område – undersøg udvidelse eller fælles slutdato.')
    return steps


def package(db, key, author=''):
    import xlsxwriter
    x = _detail(db, key)
    rows = _lines(db, key)
    today = datetime.date.today()
    out = io.BytesIO()
    import atea_style as A
    wb = A.workbook(out)  # v1.14.1: Arial + Atea-farver
    wb.set_properties({'title': 'EA-overblik ' + x['customer'], 'subject': INTERNAL, 'comments': DISCLAIMER})
    F = lambda **k: wb.add_format(k)
    red = F(bold=True, font_color=A.WHITE, bg_color=A.RED_600, font_size=11)
    title = F(bold=True, font_size=16, font_color=A.GREY_800)
    h2 = F(bold=True, font_size=12, font_color=A.GREY_800, bottom=1, bottom_color=A.GREY_200)
    head = F(bold=True, font_color=A.WHITE, bg_color=A.GREY_500, text_wrap=True, valign='top', border=1, border_color=A.GREY_200)
    lab = F(bold=True, font_color=A.GREY_600, valign='top')
    wrap = F(text_wrap=True, valign='top')
    datef = F(num_format='dd-mm-yyyy', valign='top')
    # #265 (beslutning 7, som Min uge i #256): PMC-beløbene er ikke kroner. Talformatet viser valutaen fra "Valuta for
    # PMC-priser" (renewal.currency) – ingen omregning, beløbet er stadig et tal. "Ikke bekræftet" ('') = uden valuta.
    import renewal
    with sqlite3.connect(db) as c:
        cur = renewal.currency(c)
    pmc_money = F(num_format=f'#,##0 "{cur}"' if cur else '#,##0', valign='top')
    num = F(num_format='#,##0', valign='top')
    good = F(bg_color=A.STATUS['booked'][0], font_color=A.STATUS['booked'][1], bold=True, valign='top')
    bad = F(bg_color=A.STATUS['lost'][0], font_color=A.STATUS['lost'][1], valign='top')

    # ---- Overblik ----
    ws = wb.add_worksheet('Overblik')
    ws.set_column(0, 0, 30)
    ws.set_column(1, 1, 16)
    ws.set_column(2, 9, 14)
    ws.set_column(10, 10, 70)
    ws.merge_range(0, 0, 0, 10, '  ' + INTERNAL, red)
    for sh in (ws,):
        sh.set_landscape()
        sh.fit_to_pages(1, 0)
        sh.set_header('&L&"Arial,Bold"&KAB1D21' + INTERNAL)
    ws.write(2, 0, 'EA-overblik: ' + x['customer'], title)
    people = list(dict.fromkeys(x['agents'] + x['owners']))
    info = [('Cisco koncern (GU)', x['key'].split(':', 1)[1]),
            ('Selskaber', ', '.join(f"{e['name']} ({e['id']})" for e in x.get('entity_list', [])) or str(x['entities'])),
            ('Bedste mulighed', ', '.join(f"{c['type']} ({c['score']})" for c in x['candidates'][:3]) or '–'),
            ('Næste udløb', _dk(x['next_end']) or '–'),
            ('Kontrakter', x['contracts']),
            ('Renewal-ansvarlig', ', '.join(people) or '–'),
            ('KAM', ', '.join(x['kam']) or '–'),
            ('Linjer også i PMC', f"{x['pmc_matched']} ({x['pmc_booked']} booket)"),
            ('EA-status i værktøjet', x['status'] + (f" – {x['note']}" if x.get('note') else '')),
            ('Udarbejdet', today.strftime('%d-%m-%Y') + (f' af {author}' if author else ''))]
    r = 4
    for k, v in info:
        ws.write(r, 0, k, lab)
        ws.merge_range(r, 1, r, 10, str(v), wrap)
        r += 1
    r += 1
    # EA types in this koncern – the quick overview for the KAM (one sheet per type further on).
    counts = {}
    for ln in rows:
        if ln['nav'] == navstate.FRAVALGT:
            continue
        c_ = counts.setdefault(ln['ea_type'], {'lines': 0, 'lic': 0, 'dev': 0, 'next': None, 'value': 0.0, 'contracts': set()})
        c_['lines'] += 1
        c_['lic'] += ln['cat'] != 'service'
        c_['dev'] += ln['cat'] == 'service'
        if ln['contract_id']:
            c_['contracts'].add(ln['contract_id'])
        d = _date(ln['end_date_iso'])
        if d and d >= today and (c_['next'] is None or d < c_['next']):
            c_['next'] = d
        if ln['pmc']:
            c_['value'] += _money(ln['pmc'][1].get('opportunity')) or 0
    type_order = sorted(((t, _type_info(x, t)[0] or 0, counts[t]['lines']) for t in EA_TYPES if t in counts), key=lambda z: (-z[1], -z[2]))
    ws.write(r, 0, 'EA-typer i koncernen', h2)
    r += 1
    tcols = ['EA-type', 'Score (0-100)', 'Har EA', 'Linjer', 'Licens-/sub.-linjer', 'Enheder m. service', 'Kontrakter', 'Næste udløb', 'PMC-værdi', 'Fane i arket']
    for i_, c in enumerate(tcols):
        ws.write(r, i_, c, head)
    r += 1
    for t, sc, n in type_order:
        c_ = counts[t]
        has = _type_info(x, t)[1]
        vals = [t, sc, has, c_['lines'], c_['lic'], c_['dev'], len(c_['contracts']), c_['next'].strftime('%d-%m-%Y') if c_['next'] else '–', c_['value'] or None, t[:31]]
        for i_, v in enumerate(vals):
            ws.write(r, i_, v, good if (i_ == 1 and sc >= 60) else pmc_money if i_ == 8 else lab if i_ == 0 else None)
        r += 1
    if OTHER_TYPE in counts:
        ws.write(r, 0, OTHER_TYPE, lab)
        ws.write(r, 3, counts[OTHER_TYPE]['lines'])
        ws.write(r, 9, 'Data')
        r += 1
    r += 1
    ws.write(r, 0, 'Vigtigste argumenter', h2)
    r += 1
    for a in _arguments(x) or ['Ingen nye EA-signaler ud over eksisterende aftale.']:
        ws.merge_range(r, 0, r, 10, '• ' + a, wrap)
        r += 1
    for f in x['flags']:
        ws.merge_range(r, 0, r, 10, '⚑ ' + f, wrap)
        r += 1
    r += 1
    ws.write(r, 0, 'Forslag til næste skridt', h2)
    r += 1
    for s in _next_steps(x):
        ws.merge_range(r, 0, r, 10, '• ' + s, wrap)
        r += 1
    r += 1
    ws.write(r, 0, 'Detaljer pr. EA-område', h2)
    r += 1
    cols = ['Område', 'Score (0-100)', 'Har EA', 'Licenslinjer', 'Slutdatoer', 'Kontrakter', 'Udløber ≤ 12 mdr.', 'Enheder m. service', 'LDoS passeret', 'Subscriptions', 'Begrundelse']
    for i, c in enumerate(cols):
        ws.write(r, i, c, head)
    r += 1
    for k in ea_engine.ARCHS:
        a = x['archs'][k]
        vals = [a['label'], a['score'], ('Ja, til ' + _dk(a['ea_end'])) if a['has_ea'] else 'Nej', a['licenses'], a['license_end_dates'],
                a['license_contracts'], a['license_exp_365'], a['devices'], a['ldos_passed'], a['subscriptions'], '\n'.join(a['reasons'])]
        for i, v in enumerate(vals):
            ws.write(r, i, v, good if (i == 1 and v >= 60) else wrap if i == 10 else None)
        r += 1
    s = x['services']
    vals = ['Services EA', s['score'], 'Ja (EAEMB)' if s['has_ea'] else 'Nej', '', s['end_dates'], s['contracts'], s['exp_365'], s['devices'],
            f"{s['ldos_passed']} ({s['ldos_share']}%)", '', '\n'.join(s['reasons'])]
    for i, v in enumerate(vals):
        ws.write(r, i, v, good if (i == 1 and v >= 60) else wrap if i == 10 else None)
    r += 2
    ws.merge_range(r, 0, r + 2, 10, DISCLAIMER, wrap)

    # ---- Udløbskalender ----
    cal = wb.add_worksheet('Udløbskalender')
    labels = ['Networking', 'Security', 'Collaboration', 'Data Center', 'Øvrige']
    cal.merge_range(0, 0, 0, 8, '  ' + INTERNAL, red)
    cal.set_landscape()
    cal.fit_to_pages(1, 0)
    cal.write(2, 0, 'Udløb pr. måned og område (antal linjer i CCW-R, uden linjer fravalgt i Navision)', title)
    hdr = ['Måned'] + labels + ['I alt', 'Heraf i PMC', 'PMC-værdi (Adj. Opportunity)']
    for i, c in enumerate(hdr):
        cal.write(4, i, c, head)
    first = datetime.date(today.year, today.month, 1)
    months = []
    for k in range(24):
        y, m = divmod(first.month - 1 + k, 12)
        months.append((first.year + y, m + 1))
    buckets = {'Udløbet': [0] * 8, **{f'{y}-{m:02d}': [0] * 8 for y, m in months}, 'Senere': [0] * 8, 'Ukendt': [0] * 8}
    for ln in rows:
        if ln['nav'] == navstate.FRAVALGT:
            continue
        d = _date(ln['end_date_iso'])
        b = 'Ukendt' if not d else 'Udløbet' if d < today else f'{d.year}-{d.month:02d}' if f'{d.year}-{d.month:02d}' in buckets else 'Senere'
        v = buckets[b]
        v[labels.index(ln['arch'])] += 1
        v[5] += 1
        if ln['pmc']:
            v[6] += 1
            v[7] += _money(ln['pmc'][1].get('opportunity')) or 0
    names = {f'{y}-{m:02d}': datetime.date(y, m, 1).strftime('%m-%Y') for y, m in months}
    rr = 5
    for b, v in buckets.items():
        if b in ('Udløbet', 'Senere', 'Ukendt') and not v[5]:
            continue
        cal.write(rr, 0, names.get(b, b), lab)
        for i in range(7):
            cal.write(rr, i + 1, v[i] or None, num)
        cal.write(rr, 8, v[7] or None, pmc_money)
        rr += 1
    cal.set_column(0, 0, 12)
    cal.set_column(1, 7, 13)
    cal.set_column(8, 8, 26)
    cal.freeze_panes(5, 1)
    if rr > 5:
        ch = wb.add_chart({'type': 'column', 'subtype': 'stacked'})
        colors = list(A.CHART_SERIES)  # Ateas sekundærfarver
        for i, l in enumerate(labels):
            ch.add_series({'name': ['Udløbskalender', 4, i + 1], 'categories': ['Udløbskalender', 5, 0, rr - 1, 0],
                           'values': ['Udløbskalender', 5, i + 1, rr - 1, i + 1], 'fill': {'color': colors[i]}, 'gap': 60})
        ch.set_title({'name': 'Udløb pr. måned', 'name_font': {'size': 11}})
        ch.set_legend({'position': 'bottom'})
        ch.set_size({'width': 900, 'height': 340})
        cal.insert_chart(rr + 2, 0, ch)

    # ---- Data + one sheet per EA type ----
    cols = ['EA-type', 'Kategori', 'Område', 'Selskab', 'End Customer ID', 'Produkt', 'Beskrivelse', 'Produktgruppe / licenstype', 'Serviceniveau',
            'Kontrakt / Subscription', 'Instans', 'Serienummer', 'Antal', 'Start', 'Slut', 'Udløber om (dage)', 'Last Date of Support',
            'Cisco-status', 'PO', 'Subscription-agent', 'I PMC', 'PMC ansvarlig', 'KAM (QS, ellers PMC)', 'PMC status på kunden', 'PMC Adj. Opportunity', 'Navision (Servicetilstand)']
    widths = [16, 12, 13, 28, 14, 22, 36, 18, 13, 18, 14, 16, 8, 11, 11, 10, 11, 11, 14, 16, 12, 14, 14, 18, 16, 16]

    def write_lines(sheet, lines):
        for i, c in enumerate(cols):
            sheet.write(0, i, c, head)
        for r_, ln in enumerate(lines, 1):
            p = ln['pmc'][1] if ln['pmc'] else {}
            end = _date(ln['end_date_iso'])
            vals = [ln['ea_type'], CAT_LABEL.get(ln['cat'], ln['cat']), ln['arch'], ln['end_customer_name'], ln['end_customer_id'], ln['product'],
                    ln['description'], ln['product_sub_type'], ln['service_level'], ln['contract_id'], ln['instance'], ln['serial']]
            for i, v in enumerate(vals):
                sheet.write_string(r_, i, str(v or ''))
            q = _money(ln['quantity'])
            sheet.write(r_, 12, q if q is not None else ln['quantity'] or None, num)
            for i, f in ((13, 'start_date_iso'), (14, 'end_date_iso'), (16, 'last_date_of_support_iso')):
                d = _date(ln[f])
                if d:
                    sheet.write_datetime(r_, i, datetime.datetime(d.year, d.month, d.day), datef)
            if end:
                sheet.write(r_, 15, (end - today).days, bad if end < today else num)
            sheet.write_string(r_, 17, ln['status'] or '')
            sheet.write_string(r_, 18, ln['po_number'] or '')
            sheet.write_string(r_, 19, ln['agent'] or '')
            sheet.write_string(r_, 20, ('Ja (' + ln['pmc'][0] + ')') if ln['pmc'] else 'Nej')
            sheet.write_string(r_, 21, p.get('owner') or (ln['rn_owner'][0] + (f" (via {ln['rn_owner'][1].lower()})" if ln['rn_owner'][0] and ln['rn_owner'][1] != 'PMC' else '')))
            sheet.write_string(r_, 22, ln.get('qs_kam') or p.get('kam') or '')   # #66: QS' KAM vinder ved sikkert match
            sheet.write_string(r_, 23, p.get('customer_status') or '')
            mv = _money(p.get('opportunity'))
            if mv is not None:
                sheet.write(r_, 24, mv, pmc_money)
            sheet.write_string(r_, 25, ln['nav'] or '', bad if ln['nav'] == navstate.FRAVALGT else None)
        for i, w in enumerate(widths):
            sheet.set_column(i, i, w)
        sheet.freeze_panes(1, 1)
        sheet.set_landscape()
        sheet.fit_to_pages(1, 0)
        sheet.repeat_rows(0)
        sheet.set_header('&L&"Arial,Bold"&KAB1D21' + INTERNAL)
        sheet.autofilter(0, 0, max(1, len(lines)), len(cols) - 1)
        sheet.write(len(lines) + 2, 0, INTERNAL, F(bold=True, font_color=A.RED_600))

    write_lines(wb.add_worksheet('Data'), rows)
    for t, _sc, n in type_order:
        sel = sorted((ln for ln in rows if ln['ea_type'] == t and ln['nav'] != navstate.FRAVALGT), key=lambda ln: (ln['end_date_iso'] or '9999', ln['product'] or ''))
        if sel:
            write_lines(wb.add_worksheet(t[:31]), sel)

    # ---- Forbehold ----
    fb = wb.add_worksheet('Forbehold')
    fb.set_column(0, 0, 110)
    fb.write(0, 0, INTERNAL, red)
    for i, t in enumerate([DISCLAIMER,
                           'Data: CCW-R-linjer i seneste eksport (Service, Licenser, Subscriptions), PMC-arket (match på instansnummer, ellers serienummer) og Subscriptions-listen.',
                           'Kunder samles på Cisco End Customer GU (koncern). Selskaber uden GU vises på End Customer ID.',
                           'Linjer med Servicetilstand “Fravalgt” i PMC (fravalgt i Navision) tæller ikke med i EA-scoren og udløbskalenderen, men står i fanen Data med markering.',
                           'Arkitektur (Networking, Security, Collaboration, Data Center) er bestemt ud fra produktnavn, produktgruppe og beskrivelse – kontrollér tvivlstilfælde.',
                           'Arket indeholder kunde- og kontraktdata og er kun til intern brug hos Atea.'], 2):
        fb.write(i, 0, t, wrap)
    wb.close()
    safe = re.sub(r'[^A-Za-z0-9ÆØÅæøå _-]+', '', x['customer']).strip().replace(' ', '_')[:60] or 'kunde'
    return f'EA-KAM_{safe}_{today.isoformat()}_INTERNT.xlsx', out.getvalue()


def mail(db, key, author=''):
    x = _detail(db, key)
    best = x['candidates'][0] if x['candidates'] else None
    kam = x['kam'][0] if x['kam'] else ''
    subject = f"EA-mulighed: {x['customer']}" + (f" – {best['type']}" if best else '')
    lines = [f'Hej {_first(kam)},' if kam else 'Hej,', '']
    if best:
        others = [c['type'] for c in x['candidates'][1:3] if c['score'] >= 40]
        lines.append(f"Vi har kigget på {x['customer']} på tværs af vores Cisco-data (CCW-R, PMC og subscriptions), og koncernen ligner en "
                     f"kandidat til en {best['type']} (indikativ score {best['score']}/100)" + (f", og muligvis også {' og '.join(others)}." if others else '.'))
    else:
        lines.append(f"Vi har kigget på {x['customer']} på tværs af vores Cisco-data (CCW-R, PMC og subscriptions).")
    args = _arguments(x)
    if args:
        lines += ['', 'Hvorfor nu:'] + ['• ' + a for a in args]
    if x['next_end']:
        lines.append(f"• Næste udløb: {_dk(x['next_end'])}")
    has = [ea_engine.ARCH_LABEL[k] for k in ea_engine.ARCHS if x['archs'][k]['has_ea']] + (['Services'] if x['services']['has_ea'] else [])
    if has:
        lines.append('• Kunden har allerede EA på: ' + ', '.join(has))
    lines += ['', 'Forslag til næste skridt:'] + ['• ' + s for s in _next_steps(x)]
    lines += ['', 'Jeg vedhæfter et Excel-ark med overblik, udløbskalender og alle linjer (fanen Data har filtre, så du selv kan sortere).',
              '', 'Bemærk: Tallene er indikationer fra vores egne data og ikke Ciscos vurdering af EA-berettigelse. '
              'Arket er internt og må ikke sendes videre til kunden.', '', 'Skal vi tage en kort snak om det?', '', 'Venlig hilsen', author or '']
    return {'subject': subject, 'body': '\n'.join(lines).rstrip() + '\n', 'kam': x['kam'], 'customer': x['customer']}
