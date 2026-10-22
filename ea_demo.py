"""v1.26.0 (issue #32): fuldt syntetiske EA-arbejdsbøger til demodatasæt og tests.

Kun opdigtede firmaer (TESTKUNDE …), opdigtede personer (Anna, Bo, Carl, Dorthe), example.com-kontakter og syntetiske beløb.
Layoutet efterligner de to formater fra EA-teamet (EA Account Mapping og Kunde attackliste FY27) med de svære tilfælde fra
issue #32: skjult Salg-fane, skjulte/filtrerede rækker, gentagne Subscription ID'er på tværs af faner, flere muligheder pr.
kunde, totalrække, tom skabelon, ukendte felter, beløb som tekst, Next TF som månedsnavn og generiske "Kolonne"-overskrifter.

Demodata indlæses kun i datasættet 'demo' – aldrig i brugerens rigtige data – og kan ryddes igen.
"""
import datetime
import io
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent / 'xlsxwriter_vendor.zip'))

import dktime
import ea_accounts as eaa

MONTHS_DA = ['januar', 'februar', 'marts', 'april', 'maj', 'juni', 'juli', 'august', 'september', 'oktober', 'november', 'december']


def _d(today, days):
    return today + datetime.timedelta(days=days)


def _write(ws, row, values, fmt=None, date_fmt=None):
    for col, v in enumerate(values):
        if isinstance(v, datetime.date):
            ws.write_datetime(row, col, datetime.datetime(v.year, v.month, v.day), date_fmt)
        elif v is None:
            continue
        else:
            ws.write(row, col, v, fmt)


def build_mapping(today=None, variant='base'):
    """Format A – EA Account Mapping. variant='updated' giver en senere version af filen (til genimport-tests)."""
    import xlsxwriter
    today = today or dktime.today()
    b = io.BytesIO()
    wb = xlsxwriter.Workbook(b, {'in_memory': True})
    bold = wb.add_format({'bold': True})
    df = wb.add_format({'num_format': 'dd-mm-yyyy'})
    hdr_acc = ['Account Owner', 'End Customer', 'End Date', 'Contract Status', 'Next TF', 'Activity Status', 'Upsell Opportunities',
               'Next QBR/meeting', 'Next Step', 'Info', 'Adoption stage', 'License Manager', 'Atea KAM', 'Cisco KAM', 'Renewal Teaming',
               'Digital Consent', 'Kolonne1']
    hdr_pipe = ['Ansvarlig', 'Kunde', 'Segment', 'Type', 'Noter', 'Portfolio', 'Lead Type', 'Salgspris', 'Booket værdi', 'DB', 'DG',
                'Kickback USD', 'Status', 'Cisco KAM']
    staff = {
        'Anna': [('TESTKUNDE ALFA A/S', 200, 'Active – Networking', 'Opfølgning planlagt', 'QBR i næste kvartal'),
                 ('TESTKUNDE BETA ApS', 400, 'Active – Security', '', '')],
        'Bo': [('TESTKUNDE GAMMA A/S', 120, 'Renewal pending', 'Afventer kunde', 'Afklar Smart Account')],
    }
    pipes = {
        'Anna': [('TESTKUNDE ALFA A/S', 'Enterprise', 'Expand', 'Udvidelse med flere licenser', 'Security', 'Inbound', '125.000 kr', '', '', '', '', 'Åben'),
                 ('TESTKUNDE ALFA A/S', 'Enterprise', 'Convert', 'Konvertering af ældre aftale', 'Networking', 'Kampagne', '80000', '', '', '', '', ''),
                 ('TESTKUNDE BETA ApS', 'Mid-market', 'Convert/Expand', 'Blandet type i kilden', 'Collaboration', 'Partner', 'ca. 50.000', '', '', '', '', 'I gang')],
        'Bo': [('', 'Enterprise', 'Nyt logo', 'Ny kunde uden aftale', 'Networking', 'Outbound', '30000', '', '', '', '', '')],
    }
    if variant == 'updated':
        staff['Anna'][0] = ('TESTKUNDE ALFA A/S', 200, 'Active – Networking', 'Møde afholdt', 'Send forslag')
        pipes['Anna'].append(('TESTKUNDE ALFA A/S', 'Enterprise', 'Renewal', 'Fornyelse næste år', 'Networking', 'Inbound', '60000', '', '', '', '', ''))
    for name, accounts in staff.items():
        ws = wb.add_worksheet(name)
        ws.write(0, 0, 'Active Target Accounts', bold)
        _write(ws, 1, hdr_acc, bold)
        r = 2
        for cust, end_days, cstatus, astatus, step in accounts:
            end = _d(today, end_days)
            _write(ws, r, [name, cust, end, cstatus, MONTHS_DA[end.month - 1], astatus, 'Mulig udvidelse', None, step, 'Syntetisk note',
                           'Adoption 2', 'license.manager@example.com', name, 'cisco.kam@example.com', 'Ja', 'Afventer'], None, df)
            r += 1
        ws.autofilter(1, 0, r - 1, len(hdr_acc) - 1)
        r += 2
        ws.write(r, 0, 'Pipeline', bold)
        _write(ws, r + 1, hdr_pipe, bold)
        for i, (cust, seg, typ, note, port, lead, price, bv, db, dg, kb, st) in enumerate(pipes[name]):
            _write(ws, r + 2 + i, [name if i % 2 == 0 else '', cust or 'TESTKUNDE DELTA A/S', seg, typ, note, port, lead, price, bv, db, dg, kb, st, ''])
        ws.write(0, 16383, 'Referencetabel (til XFD)')   # en referencetabel, der fejlagtigt går til kolonne XFD
    ws = wb.add_worksheet('Umbrella Attack')
    _write(ws, 0, ['SAV Name', 'Produktbeskrivelse', 'FY/FQ', 'Partner', 'Antal'], bold)
    _write(ws, 1, ['TESTKUNDE ALFA A/S', 'Umbrella DNS Essentials', 'FY27 Q3', 'Atea', 250])
    _write(ws, 2, ['TESTKUNDE ALFA A/S', 'Umbrella SIG Add-on', 'FY27 Q3', 'Atea', 250])
    _write(ws, 3, ['TESTKUNDE GAMMA A/S', 'Umbrella Support', 'FY28 Q1', 'Atea', 75])
    _write(ws, 4, ['Total TESTKUNDE', None, None, None, 575])
    ws = wb.add_worksheet('Attackliste DATA')
    hdr = ['Subscription ID', 'Kundenavn', 'Ansvarlig', 'Offer Name', 'Next True Forward', 'Status', 'Start Date', 'End Date', 'Renewal Date',
           'Initial Term', 'Currency', 'Monthly Charge', 'Days Until Renewal', 'Udløb minus 18 måneder', 'Smart Account', 'Ukendt testfelt']
    _write(ws, 0, hdr, bold)
    rows = [('Sub900001', 'TESTKUNDE ALFA A/S', 'Anna', 'Cisco EA 3.0 Networking', _d(today, 30), 'ACTIVE', _d(today, -900), _d(today, 200), _d(today, 200), '36', 'USD', '1.250,00', 999),
            ('Sub900002', 'TESTKUNDE BETA ApS', 'Anna', 'Cisco EA 3.0 Security', _d(today, 150), 'ACTIVE', _d(today, -700), _d(today, 400), _d(today, 400), '36', 'USD', '2000', 5),
            ('Sub900003', 'TESTKUNDE GAMMA A/S', 'Bo', 'Cisco EA 3.0 Collaboration', None, 'ACTIVE', _d(today, -300), _d(today, 120), _d(today, 120), '12', 'USD', '800', 120)]
    for i, (sid, cust, own, offer, tf, st, start, end, ren, term, cur, monthly, days) in enumerate(rows, 1):
        e18 = eaa.add_months(end, -18)
        _write(ws, i, [sid, cust, own, offer, tf, st, start, end, ren, term, cur, monthly, days, e18, 'sa-test@example.com', 'x'], None, df)
    wb.add_worksheet('Template overview')
    wb.close()
    return b.getvalue()


def build_attack(today=None, variant='base'):
    """Format B – Kunde attackliste FY27 (skjult Salg, Farming og Renewal prio overlapper på Subscription ID)."""
    import xlsxwriter
    today = today or dktime.today()
    b = io.BytesIO()
    wb = xlsxwriter.Workbook(b, {'in_memory': True})
    bold = wb.add_format({'bold': True})
    df = wb.add_format({'num_format': 'dd-mm-yyyy'})
    ws = wb.add_worksheet('Samlet overblik FY27')
    _write(ws, 0, ['Kunde', 'Ansvarlig', 'Activity Status', 'Next Step', 'Atea KAM', 'Kolonne2'], bold)
    _write(ws, 1, ['TESTKUNDE ALFA A/S', 'Anna', 'Opfølgning planlagt', 'QBR i næste kvartal', 'Anna'])
    _write(ws, 2, ['TESTKUNDE EPSILON A/S', 'Carl', 'Ny kontakt', 'Book introduktionsmøde', 'Carl'])
    ws = wb.add_worksheet('Salg')
    _write(ws, 0, ['Kunde', 'Beløb', 'Dato'], bold)
    _write(ws, 1, ['TESTKUNDE ALFA A/S', '12.000 kr', _d(today, -40)], None, df)
    _write(ws, 2, ['TESTKUNDE GAMMA A/S', '4500', _d(today, -10)], None, df)
    ws.hide()
    hdr = ['Subscription ID', 'Kunde', 'Ansvarlig', 'Offer Name', 'Next TF', 'End Date', 'Monthly Charge', 'Renewal Teaming deal', 'Kolonne1']
    ws = wb.add_worksheet('Farming FY27')
    _write(ws, 0, hdr, bold)
    _write(ws, 1, ['Sub900001', 'TESTKUNDE ALFA A/S', 'Anna', 'Cisco EA 3.0 Networking', _d(today, 30), _d(today, 200), '1250', 'Afventer afklaring'], None, df)
    _write(ws, 2, ['Sub900004', 'TESTKUNDE EPSILON A/S', 'Carl', 'Cisco EA 3.0 Security', 'marts', _d(today, 500), '900', ''], None, df)
    ws.set_row(2, None, None, {'hidden': True})            # skjult række skal stadig læses
    ws.autofilter(0, 0, 2, len(hdr) - 1)
    ws = wb.add_worksheet('Renewal prio')
    _write(ws, 0, ['Subscription ID', 'Kunde', 'Ansvarlig', 'End Date', 'Status'], bold)
    gamma_end = _d(today, 120 if variant == 'base' else 125)
    _write(ws, 1, ['Sub900001', 'TESTKUNDE ALFA A/S', 'Dorthe', _d(today, 200), 'ACTIVE'], None, df)   # konflikt: anden ansvarlig end i Farming
    _write(ws, 2, ['Sub900003', 'TESTKUNDE GAMMA A/S', 'Bo', gamma_end, 'ACTIVE'], None, df)   # 'updated': modstrid mod Attackliste
    wb.close()
    return b.getvalue()


def load(db, actor=''):
    """Indlæser demodatasættet (kun scope 'demo'). Bruger den rigtige import, så demoen viser samme regler."""
    import ea_import
    import sqlite3
    today = dktime.today()
    res = []
    for fn, blob in (('DEMO_EA_Account_Mapping.xlsx', build_mapping(today)), ('DEMO_Kunde_attackliste_FY27.xlsx', build_attack(today))):
        p = ea_import.preview(db, blob, fn, scope='demo')
        choices = {x['id']: 0 for x in p['conflicts']}
        # Demo: kunder med præcis samme navn kobles (syntetiske data), alt andet oprettes som nyt. Ukendte testkolonner accepteres.
        choices.update({x['id']: next((c['id'] for c in x['candidates'] if c.get('same_name')), 'new') for x in p['doubts']})
        choices['ack:columns'] = True
        res.append(ea_import.confirm(db, p['token'], choices, actor=actor))
    with sqlite3.connect(db) as c:
        ids = {r[1]: r[0] for r in c.execute("SELECT id,name FROM eaa_customers WHERE scope='demo'")}
        ny = eaa.create_customer(c, {'scope': 'demo', 'name': 'TESTKUNDE ZETA (potentiel)', 'owner': 'Carl'}, actor)['id']
        for cid, kind, text, due in ((ids.get('TESTKUNDE ALFA A/S'), 'opgave', 'Ring til kunden om udvidelse', _d(today, -3)),
                                     (ids.get('TESTKUNDE GAMMA A/S'), 'opgave', 'Send fornyelsesoverblik', _d(today, 5)),
                                     (ny, 'opgave', 'Første kontakt', None),
                                     (ids.get('TESTKUNDE ALFA A/S'), 'note', 'Syntetisk note: kunden er interesseret i Security', None)):
            if cid:
                eaa.add_activity(c, {'customer_id': cid, 'kind': kind, 'text': text, 'due': due.isoformat() if due else ''}, actor)
    return {'ok': True, 'imports': res}
