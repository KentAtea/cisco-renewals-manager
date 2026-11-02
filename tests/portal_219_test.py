"""#219 (v1.47.0): kundeportalens login-forhåndsvisning og Overblik fra kundekartoteket – serverdelen.
Kun opdigtede data (tests/portal_fixtures.py + egne syntetiske rækker). Kontrollerer:
- kontolisten kommer KUN fra GU'en: konti alene under GU'en; konto under to GU'er og konto under anden GU udelades,
- manipuleret GU/konto i forespørgslen giver ikke andre kunders data,
- kategoriregel (AFL-I95-19): Subscription Number → Subscriptions; licenslinje → Licenser; servicelinje (også med serie-
  og instansnummer) → Enheder og service,
- ingen prisfelter eller interne felter i svaret (kun OVERVIEW_FIELDS),
- Kræver din opmærksomhed, nøgletal, faner, filtre og sortering,
- intet i portal_users/portal_grants; handlingen står i aktivitetsloggen (kun ID'er); allowed_accounts er uændret.
Kør fra repo-roden: python tests/portal_219_test.py"""
import os, sys, json, sqlite3
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('tests'))
import portal_fixtures as F
import portal

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

PRICE = '987654.32'   # opdigtet pris i Ciscos kolonner – må aldrig stå i svaret


def extra_service():
    """Konto 1005 ligger under både GU100 og GU200 (udelades). Konto 1001 får en servicelinje med Sub-kontrakt og en
    linje uden servicelevel; en Collaboration- og en Security-enhed; en enhed udløbet for 20 dage siden og en om 10 dage."""
    rows = []
    r = F._row('1005', 'FOCX0001', '50000061', 'C9300-48P', 60); r['End Customer GU'] = 'GU100'; rows.append(r)
    r = F._row('1005', 'FOCX0002', '50000062', 'C9300-48P', 60); r['End Customer GU'] = 'GU200'; rows.append(r)
    r = F._row('1001', 'FOCS0001', '50000071', 'CP-8851-K9', 10); rows.append(r)                        # Collaboration
    r = F._row('1001', 'FOCS0002', '50000072', 'FPR1010-NGFW-K9', -20); rows.append(r)                  # Security, udløbet
    r = F._row('1001', 'FOCS0003', '50000073', 'C9200-24T', 400, contract='SUB7777'); rows.append(r)    # Sub-nummer
    r = F._row('1001', 'FOCS0004', '50000074', 'C9200-48T', 400); r['Service Level/Offer Type'] = ''; rows.append(r)
    for r in rows:
        r['Monthly Cost'] = PRICE
    return rows


def run():
    os.makedirs('tdb', exist_ok=True)
    db = os.path.abspath('tdb/portal_219.db')
    F.build(db)
    svc = F.service_rows() + F.uncovered_rows() + extra_service()
    for r in svc:
        r.setdefault('Monthly Cost', PRICE)
    F._import(db, svc, 'service')
    c = sqlite3.connect(db, isolation_level=None)
    users_before = c.execute('SELECT COUNT(*) FROM portal_users').fetchone()[0]
    grants_before = c.execute('SELECT COUNT(*) FROM portal_grants').fetchone()[0]

    print('1) Kontolisten kommer kun fra GU\'en:')
    accs = [a['account'] for a in portal.preview_accounts(c, 'GU100')]
    check(accs == ['1001', '1002', '1003', '1004'], f'GU100: 1001–1004 ({accs})')
    check('1005' not in accs, 'Konto 1005 (under både GU100 og GU200) udelades')
    check('2001' not in accs, 'Konto 2001 (under GU200) er ikke med under GU100')
    v = portal.overview(c, 'GU100')
    serials = {d['serial'] for d in v['rows']}
    check(not {'FOCX0001', 'FOCX0002', 'FOCE0001', 'FOCN0001'} & serials,
          'Overblik: ingen linjer fra konto under to GU\'er, anden GU eller uden konto (ingen navnekobling)')
    check('FOCA0002' not in serials and 'FOCU0001' not in serials, 'Minor-linje og udækket enhed vises ikke')
    check(v['user'] == {'name': 'Kundeadministrator (forhåndsvisning)'}, 'Fiktiv bruger: Kundeadministrator (forhåndsvisning)')
    check([a['account'] for a in portal.overview(c, 'GU200')['accounts']] == ['2001'], 'GU200: kun 2001')

    print('2) Manipuleret GU/konto i forespørgslen:')
    m = portal.overview(c, 'GU100', {'accounts': ['2001', '1005']})
    check(m['rows'] == [] and m['total'] == 0 and m['shown'] == [], 'Kontovalg med fremmede konti giver ingen linjer')
    m = portal.overview(c, 'GU100', {'accounts': ['1002', '2001']})
    check({d['account'] for d in m['rows']} == {'1002'} and m['shown'] == ['1002'], 'Blandet valg: kun den tilladte konto')
    for bad in ("GU100' OR '1'='1", 'GU%', '', '   ', 'FINDES-IKKE'):
        try:
            x = portal.start_preview(c, 'Anna', 'sess-A', bad)
            ok = x['rows'] == [] and x['accounts'] == []
        except portal.NotFound:
            ok = True
        check(ok, f'GU "{bad}" giver ingen data')

    print('2b) Review AFL-221-2 (P1): GU\'en bindes til den startede forhåndsvisning:')
    portal.end_previews()
    st = portal.start_preview(c, 'Anna', 'sess-A', 'GU100')
    tok = st['preview']
    gu200_serials = {'FOCE0001'}
    v = portal.preview_view(c, 'sess-A', tok, {'gu': 'GU200', 'limit': 5000})
    check(v['gu'] == 'GU100' and [a['account'] for a in v['accounts']] == ['1001', '1002', '1003', '1004'],
          'Nøgle for GU100 + forespørgsel med GU200: stadig kun GU100\'s konti')
    check(not gu200_serials & {d['serial'] for d in v['rows']} and '2001' not in {d['account'] for d in v['rows']},
          'Ingen GU200-linjer eller -konti')
    m = portal.preview_view(c, 'sess-A', tok, {'accounts': ['2001', '1005']})
    check(m['rows'] == [] and m['shown'] == [], 'Manipulerede konti (GU200 / to GU\'er) med GU100-nøglen: ingen linjer')
    for who, t, why in (('sess-B', tok, 'en anden login-sessions nøgle'), ('sess-A', 'opdigtet', 'en opdigtet nøgle'),
                        ('sess-A', '', 'ingen nøgle'), ('', tok, 'ingen session')):
        try:
            portal.preview_view(c, who, t)
            ok = False
        except portal.NotFound:
            ok = True
        check(ok, f'Afvist: {why}')
    old_ttl = portal.PREVIEW_TTL
    portal.PREVIEW_TTL = -1
    try:
        portal.preview_view(c, 'sess-A', tok); ok = False
    except portal.NotFound:
        ok = True
    portal.PREVIEW_TTL = old_ttl
    check(ok, 'En udløbet nøgle afvises')
    # Ejerens beslutning 02-11-2026 (review AFL-221-5): en ny, logget start må vælge enhver GU – men kun den GU
    tok = portal.start_preview(c, 'Anna', 'sess-A', 'GU100')['preview']
    n_log = c.execute("SELECT COUNT(*) FROM activity_log WHERE action='portal_login_preview' AND entity_key='GU200'").fetchone()[0]
    s2 = portal.start_preview(c, 'Anna', 'sess-A', 'GU200')
    check([a['account'] for a in s2['accounts']] == ['2001'] and not {'1001', '1002', '1003', '1004'} & {d['account'] for d in s2['rows']},
          'Ny start for GU200: kun GU200\'s konti (ingen GU100-linjer)')
    ev = c.execute("SELECT actor, entity_type, entity_key, ts FROM activity_log WHERE action='portal_login_preview' AND entity_key='GU200'").fetchall()
    check(len(ev) == n_log + 1 and ev[-1][:3] == ('Anna', 'portal_gu', 'GU200') and ev[-1][3],
          f'Starten for GU200 giver én hændelse med medarbejder, GU og tidspunkt ({ev[-1:]})')
    v1 = portal.preview_view(c, 'sess-A', tok, {'gu': 'GU200'})
    check(v1['gu'] == 'GU100', 'Den første nøgle (GU100) er uændret efter en start for GU200')
    portal.end_previews()
    q = portal.overview(c, 'GU100', {'q': 'FOCE'})
    check(q['total'] == 0, 'Søgning på anden kundes serienummer: intet')

    print('3) Kategoriregel (AFL-I95-19):')
    by = {d['serial'] or d['sub_number']: d for d in portal.overview(c, 'GU100', {'limit': 5000})['rows']}
    check(by['FOCA0001']['kind'] == 'Enheder og service' and by['FOCA0001']['instance'] == '50000001',
          'Servicelinje med serie- og instansnummer → Enheder og service')
    check(by['LICA0001']['kind'] == 'Licenser', 'Licenslinje uden Subscription Number → Licenser')
    check(by['SUB0001']['kind'] == 'Subscriptions' and by['SUB0001']['sub_number'] == 'SUB0001', 'Subscription → Subscriptions')
    check(by['FOCS0003']['kind'] == 'Subscriptions' and by['FOCS0003']['sub_number'] == 'SUB7777',
          'Servicelinje med Subscription Number → Subscriptions (forrang)')
    check(portal.kind_of('license', 'SUB1') == 'Subscriptions' and portal.kind_of('license', '12345') == 'Licenser'
          and portal.kind_of('service', '12345') == 'Enheder og service', 'kind_of: forrang og standard')
    check(by['FOCS0001']['area'] == 'Collaboration' and by['FOCS0002']['area'] == 'Security' and by['FOCA0001']['area'] == 'Network',
          'Område: Collaboration / Security / Network')
    check(by['SUB0001']['ea'] and by['SUB0001']['status'] == 'Under EA', 'EA-subscription: Under EA')

    print('4) Ingen priser eller interne felter:')
    full = portal.start_preview(c, 'Anna', 'sess-A', 'GU100', {'limit': 5000})
    full.pop('preview')
    txt = json.dumps(full, ensure_ascii=False)
    check(PRICE not in txt, 'Ciscos pris (Monthly Cost) står ikke i svaret')
    leaks = [s for s in F.SECRET_TEXTS if s in txt] + [s for s in ('TESTPARTNER', 'intern.xlsx', 'example.com', 'CON-SNT-TEST') if s in txt]
    check(not leaks, f'Ingen interne tekster, forhandler, Service SKU eller e-mail ({leaks})')
    check(all(set(d) == set(portal.OVERVIEW_FIELDS) for d in full['rows']), 'Linjer: præcis de tilladte kundefelter')
    bad_keys = [k for d in full['rows'] for k in d if any(w in k.lower() for w in ('price', 'cost', 'dg', 'pmc', 'qs', 'owner', 'comment'))]
    check(not bad_keys, f'Ingen pris-/interne nøgler ({bad_keys})')
    check(set(full) == {'user', 'gu', 'accounts', 'shown', 'counts', 'attention', 'tabs', 'tab', 'sort', 'rows', 'total', 'limit',
                        'contact', 'updated', 'today'}, f'Svarets nøgler ({sorted(full)})')

    print('5) Kræver din opmærksomhed, nøgletal, faner og filtre:')
    att = {a['key']: a for a in full['attention']}
    check(att.get('u30', {}).get('n') == 1 and att['u30']['days'] == 10, f"Udløber inden 30 dage: 1 linje om 10 dage ({att.get('u30')})")
    exp90 = {d['serial'] for d in portal.overview(c, 'GU100', {'expiry': 'x90'})['rows']}
    check(exp90 == {'FOCB0001', 'FOCS0002'} and att['x90']['n'] == 2, f'Udløbet seneste 90 dage: 2 ({exp90})')
    miss = {d['serial'] for d in portal.overview(c, 'GU100', {'expiry': 'missing'})['rows']}
    check(miss == {'FOCB0002', 'FOCS0004'} and att['missing']['n'] == 2, f'Mangler serviceoplysninger: uden slutdato / uden servicelevel ({miss})')
    check(all(a['key'] != 'quote' for a in full['attention']), '"Afventer dit svar" vises ikke i trin 1')
    k = full['counts']
    check(k['devices'] == sum(1 for d in full['rows'] if d['kind'] == 'Enheder og service') and k['licenses'] == 1 and
          k['subscriptions'] == sum(1 for d in full['rows'] if d['kind'] == 'Subscriptions'), f'Nøgletal = listen ({k})')
    check(k['ea'] == 2, f'EA-aftaler: SUB0001 og SUB0002 (begge E3-subscriptions i Ciscos data) ({k["ea"]})')
    t = full['tabs']
    check(t['all'] == full['total'] and t['collaboration'] == 1 and t['security'] == 1 and t['subscriptions'] == k['subscriptions'],
          f'Faner tæller ({t})')
    check({d['serial'] for d in portal.overview(c, 'GU100', {'tab': 'security'})['rows']} == {'FOCS0002'}, 'Fanen Security')
    check(portal.overview(c, 'GU100', {'tab': 'ukendt'})['tab'] == 'all', 'Ukendt fane → Alle')
    st = portal.overview(c, 'GU100', {'status': 'Udløbet'})['rows']
    check(st and all(d['status'] == 'Udløbet' for d in st), 'Statusfilter Udløbet')
    one = portal.overview(c, 'GU100', {'accounts': ['1002']})
    check(one['counts']['devices'] == 2 and one['shown'] == ['1002'], 'Nøgletal følger kontovalget')
    ends = [d['end'] or '9999' for d in full['rows']]
    check(ends == sorted(ends), 'Sorteret efter slutdato (stigende)')
    desc = [d['end'] or '9999' for d in portal.overview(c, 'GU100', {'sort': '-end'})['rows']]
    check(desc == sorted(desc, reverse=True), 'Sortering faldende')

    print('6) Intet gemt som kundebruger; handlingen logges (kun ID\'er):')
    check(c.execute('SELECT COUNT(*) FROM portal_users').fetchone()[0] == users_before and
          c.execute('SELECT COUNT(*) FROM portal_grants').fetchone()[0] == grants_before, 'Intet i portal_users/portal_grants')
    n0 = c.execute("SELECT COUNT(*) FROM activity_log WHERE action='portal_login_preview'").fetchone()[0]
    t = portal.start_preview(c, 'Anna', 'sess-A', 'GU100')['preview']
    portal.preview_view(c, 'sess-A', t, {'q': 'x'})
    rows = c.execute("SELECT actor, entity_type, entity_key, ts FROM activity_log WHERE action='portal_login_preview'").fetchall()
    check(len(rows) == n0 + 1 and rows[-1][:3] == ('Anna', 'portal_gu', 'GU100') and rows[-1][3],
          f'Én hændelse ved Log ind med medarbejder, GU og tidspunkt – filtre logger ikke ({rows})')
    a1 = portal.create_user(c, 'Anna', 'Kunde A1', 'a1@example.com', 'GU100')
    check(portal.allowed_accounts(c, a1) == [], 'En rigtig kundebruger under GU100 har stadig ingen adgang uden tildeling')
    c.close()


if __name__ == '__main__':
    run()
    print('\n' + ('ALLE OK' if not fails else f'{len(fails)} FEJL: ' + '; '.join(fails)))
    sys.exit(1 if fails else 0)
