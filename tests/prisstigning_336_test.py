"""#336 (v1.64.1): perioden for udløb på kortet "Cisco-prisstigning", i "Grundlaget for …" og i det interne Excel-udtræk (uden server,
isoleret testdatabase, kun opdigtede data). Fast "i dag" = 31-08-2026 (tests/fixed_today.py), så standardperioden er 31-08-2026 –
28-02-2027 (krav 1). Facit er skrevet i hånden herunder – det regnes ikke med de funktioner, der testes.

Opdigtet prisfil: TEST-A 100 -> 125. Ikrafttrædelse 01-10-2026. Alle linjer er TEST-A ×1 hos hver sin opdigtede kunde (ingen kundekort,
så kortet grupperer pr. kundenavn):
  FOER    slut 20-08-2026 (udløbet, åben)      BOOKET  slut 25-08-2026 (status Booket – tæller aldrig)
  IDAG    slut 31-08-2026 (i dag)              JAN     slut 15-01-2027 (Anna)       JANBO slut 31-01-2027 (Bo)
  FEB     slut 28-02-2027 (sidste dag i standardperioden)                          MAR1  slut 01-03-2027
  MAR31   slut 31-03-2027                      APR1    slut 01-04-2027              APR   slut 30-04-2027
  SKUD    slut 29-02-2028
Kør fra repo-roden: python tests/prisstigning_336_test.py
"""
import os, sys, io, json, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('tests'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import fixed_today
T = fixed_today.install('2026-08-31')
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, activity, prisstigning as ps

os.makedirs('tdb', exist_ok=True)
DB = os.path.abspath('tdb/prisstigning_336.db')
fails = []


def check(ok, msg):
    print(('  OK   ' if ok else '  FEJL ') + msg, flush=True)
    if not ok:
        fails.append(msg)


if T != datetime.date(2026, 8, 31):
    # datoskift_203_test kan sætte en anden dag – facit herunder er skrevet til 31-08-2026
    print(f'(Testen er skrevet til 31-08-2026 og springes over på {T.isoformat()})')
    sys.exit(0)

d = lambda y, m, dd: datetime.date(y, m, dd)
EFF = d(2026, 10, 1)
F = lambda x: x.strftime('%d-%b-%Y')
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
LINES, PMC = [], []
K = lambda s: 'TESTKUNDE %s 336 A/S' % s


def svc(name, end, owner='Bo', status=''):
    n = len(LINES) + 1
    inst = str(3360000 + n)
    LINES.append({'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9336%04d' % n, 'Status': 'ACTIVE', 'End Date': F(end),
                  'Start Date': F(end - datetime.timedelta(days=364)), 'PAK/Serial Number': 'FEXQ%04d' % n, 'Instance Number': inst,
                  'Service SKU': 'TEST-A', 'Service Level/Offer Type': 'SNT', 'End Customer ID': str(83600 + n), 'End Customer Name': K(name),
                  'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'})
    PMC.append({'row_number': n, 'customer': K(name), 'product': 'C9300-48P', 'serial': 'FEXQ%04d' % n, 'instance': inst, 'service': 'SNT',
                'expiry': end.strftime('%d-%m-%Y'), 'owner': owner, 'customer_status': status, 'comment': '', 'opportunity': '1000',
                'selection': 'Tilvalgt', 'offer': ''})


svc('FOER', d(2026, 8, 20))
svc('BOOKET', d(2026, 8, 25), status='Booket')
svc('IDAG', d(2026, 8, 31))
svc('JAN', d(2027, 1, 15), owner='Anna')
svc('JANBO', d(2027, 1, 31))
svc('FEB', d(2027, 2, 28))
svc('MAR1', d(2027, 3, 1))
svc('MAR31', d(2027, 3, 31))
svc('APR1', d(2027, 4, 1))
svc('APR', d(2027, 4, 30))
svc('SKUD', d(2028, 2, 29))


def xlsx(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, r in enumerate(rows):
        ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
    wb.close()
    return b.getvalue()


def pricefile(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True})
    ws = wb.add_worksheet('Services'); ws.write_row(0, 0, ['Published'])
    ws.write_row(1, 0, ['Service SKU', 'EMEA Current GPL', 'EMEA Future GPL'])
    for i, r in enumerate(rows):
        ws.write_row(2 + i, 0, list(r))
    wb.close(); return b.getvalue()


def tx(fn):
    c = sqlite3.connect(DB, isolation_level=None)
    try:
        c.execute('BEGIN IMMEDIATE'); r = fn(c); c.execute('COMMIT'); return r
    except BaseException:
        if c.in_transaction:
            c.execute('ROLLBACK')
        raise
    finally:
        c.close()


for s in ('', '-wal', '-shm', '-journal'):
    if os.path.exists(DB + s):
        os.remove(DB + s)
app.DB = Path(DB)
app.init()
pv = ccwr_lines.preview(DB, xlsx(LINES), 'svc.xlsx')
ccwr_lines.confirm(DB, pv['token'], 'svc.xlsx', '', 'service')
pmc.save_import(DB, 'pmc.xlsx', PMC, {}, {})
renewal.rebuild(DB, force=True)
activity.set_context('Anna', 'testprofil')
blob = pricefile([('TEST-A', 100, 125)])
with sqlite3.connect(DB) as c:
    pre = ps.preview(c, blob, EFF.strftime('%d-%m-%Y'))
tx(lambda c: ps.save(c, activity, blob, EFF.strftime('%d-%m-%Y'), pre['token'], 'prisfil.xlsx', 'Anna'))


def names(card):
    return sorted(card['customers'][k]['customer'].replace('TESTKUNDE ', '').replace(' 336 A/S', '') for k in
                  (card['order'].get('total') or card['tops']['total']))


def state():
    with sqlite3.connect(DB) as c:
        return tuple(c.execute(f'SELECT COUNT(*) FROM {t}').fetchone()[0] for t in ('user_prefs', 'activity_log', 'price_lists'))


print('1  Reglen for perioden (krav 1, 2 og 6)')
check(ps.period(None, None, T) == (d(2026, 8, 31), d(2027, 2, 28), False), 'Standard: 31-08-2026 – 28-02-2027 (i dag + 6 kalendermåneder)')
check(ps.period('01-01-2027', '31-03-2027', T) == (d(2027, 1, 1), d(2027, 3, 31), True), '01-01-2027 – 31-03-2027 er en valgt periode')
check(ps.period('29-02-2028', '29-02-2028', T) == (d(2028, 2, 29), d(2028, 2, 29), True), 'Samme dato i begge felter = én dag (29-02-2028)')
check(ps.period('31-08-2026', '28-02-2027', T)[2] is False, 'Standardperiodens datoer skrevet ind = ikke "valgt periode"')
check(ps.period('2027-01-01', '2027-01-31', T)[:2] == (d(2027, 1, 1), d(2027, 1, 31)), 'ISO-datoer (fra siden) accepteres')
for frm, to, field, msg in [('', '31-03-2027', 'from', 'Skriv en fra-dato.'), ('01-01-2027', '', 'to', 'Skriv en til-dato.'),
                            ('1/3', '31-03-2027', 'from', 'Skriv datoen som dd-mm-åååå, fx 01-03-2027.'),
                            ('31-02-2027', '31-03-2027', 'from', '31-02-2027 findes ikke. Februar 2027 har 28 dage.'),
                            ('01-01-2027', '31-04-2027', 'to', '31-04-2027 findes ikke. April 2027 har 30 dage.'),
                            ('29-02-2027', '01-03-2027', 'from', '29-02-2027 findes ikke. Februar 2027 har 28 dage.'),
                            ('02-04-2027', '01-04-2027', 'to', 'Til-datoen skal være samme dag som fra-datoen eller senere.')]:
    try:
        ps.period(frm, to, T); check(False, f'{frm!r} – {to!r} afvises')
    except ps.PeriodError as e:
        check(e.field == field and str(e) == msg, f'{frm!r} – {to!r}: "{e}" under {e.field}')

print('2  Kortet med standardperioden og en valgt periode (krav 1–3)')
before = state()
C = ps.card(DB, '', T)
check(C['from'] == '2026-08-31' and C['to'] == '2027-02-28' and C['chosen'] is False and C['default_from'] == '2026-08-31'
      and C['default_to'] == '2027-02-28', f'Standard ved åbning: fra/til og "i dag + 6 måneder" ({C["from"]} – {C["to"]}, {C["chosen"]})')
check(names(C) == ['FEB', 'IDAG', 'JAN', 'JANBO'], f'Standard: i dag og 28-02-2027 med, 01-03-2027 og udløbne ude ({names(C)})')
Q = ps.card(DB, '', T, '01-01-2027', '31-03-2027')
check(Q['from'] == '2027-01-01' and Q['to'] == '2027-03-31' and Q['chosen'] is True, 'Valgt periode i svaret')
check(names(Q) == ['FEB', 'JAN', 'JANBO', 'MAR1', 'MAR31'], f'01-01 – 31-03-2027: 31-03 med, 01-04 ude ({names(Q)})')
check(names(ps.card(DB, '', T, '29-02-2028', '29-02-2028')) == ['SKUD'], 'Én dag: 29-02-2028')
P = ps.card(DB, '', T, '01-08-2026', '31-08-2026')
check(names(P) == ['FOER', 'IDAG'], f'Tidligere fra-dato: udløbne åbne fornyelser med, Booket aldrig ({names(P)})')
check(ps.card(DB, '', T, '01-05-2027', '31-05-2027')['state'] == 'none', 'Periode uden linjer = "Ingen kunder får en prisstigning i perioden"')
JT, JA = ps.card(DB, '', T, '01-01-2027', '31-01-2027'), ps.card(DB, 'Anna', T, '01-01-2027', '31-01-2027')
check(names(JT) == ['JAN', 'JANBO'] and names(JA) == ['JAN'] and JA['from'] == JT['from'] and JA['to'] == JT['to'],
      'Januar: Teamets tal = JAN + JANBO; Mine tal (Anna) = kun egne linjer med udløb i januar')
W = ps.card(DB, '', T, '01-08-2026', '31-12-2028')
check(W['total'] == 10 and all(len(W['tops'][s]) == 5 and len(W['order'][s]) == 10 for s in ps.SORTS),
      f'Se alle og de fire sorteringer følger perioden (top 5 af {W["total"]})')
check(names(ps.card(DB, '', T, '01-09-2026', '28-02-2027')) == ['FEB', 'JAN', 'JANBO'], 'Fra-datoen er inklusive og udelukker dagen før')
check(Q['customers'][Q['tops']['first'][0]]['next'] == '2027-01-15', 'Næste udløb regnes i den valgte periode')
check(Q['customers'][Q['tops']['total'][0]]['before'] is False and P['customers'][P['tops']['first'][0]]['before'] is True,
      'Markeringen "før ikrafttræden" følger linjerne i perioden (#329 uændret)')
dump = json.dumps([C, Q, P, W])
check(not any(w in dump for w in ('"inc"', '"base"', '"cur"', '"fut"', '125')), 'Ingen beløb eller priser i kortets svar (#329)')

print('3  "Grundlaget for …" (krav 3)')
key = next(k for k, v in JT['customers'].items() if 'JANBO' in v['customer'])
B = ps.basis(DB, key, '', T, '2027-01-01', '2027-01-31')
check(B['from'] == '2027-01-01' and B['to'] == '2027-01-31' and B['chosen'] is True and [x['end'] for x in B['items']] == ['2027-01-31'],
      'Grundlaget har kortets periode og linjerne i perioden')
try:
    ps.basis(DB, key, '', T, '2027-02-01', '2027-02-27'); check(False, 'Kunde uden linjer i perioden')
except LookupError:
    check(True, 'En kunde uden linjer i perioden giver "ingen linjer med prisstigning i perioden"')
try:
    ps.basis(DB, key, 'Anna', T, '2027-01-01', '2027-01-31'); check(False, 'Mine tal: Bos kunde er ikke med')
except LookupError:
    check(True, 'Mine tal (Anna) for januar: Bos kunde er ikke med i grundlaget')
check(ps.basis(DB, key, '', T)['from'] == '2026-08-31', 'Uden periode = standardperioden')
try:
    ps.basis(DB, key, '', T, '31-02-2027', '31-03-2027'); check(False, 'Ugyldig periode i grundlaget afvises')
except ps.PeriodError as e:
    check(e.field == 'from', 'Ugyldig periode i grundlaget afvises med feltet')

print('4  Kortet ved ugyldig periode (krav 6)')
for frm, to in [('', '31-03-2027'), ('31-02-2027', '31-03-2027'), ('02-04-2027', '01-04-2027')]:
    try:
        ps.card(DB, '', T, frm, to); check(False, f'Kortet afviser {frm!r} – {to!r}')
    except ps.PeriodError:
        check(True, f'Kortet afviser {frm!r} – {to!r} (ingen ny visning)')

print('5  Excel med egen periode (krav 4 og 5)')
data, fname, counts = ps.export_xlsx(DB, 'team', '', T, '01-04-2027', '30-04-2027')
check(fname == 'Cisco-prisstigning_2026-10-01_team_2027-04-01_2027-04-30.xlsx', f'Filnavn med periodens datoer, uden kundenavne ({fname})')
check(counts['fra'] == '2027-04-01' and counts['til'] == '2027-04-30' and counts['kunder'] == 2, f'Loggens optælling har perioden ({counts})')
wb = openpyxl.load_workbook(io.BytesIO(data))
ku = [r for r in wb['Kunder'].iter_rows(min_row=2, values_only=True)]
om = {r[0]: r[1] for r in wb['Om udtrækket'].iter_rows(min_row=4, values_only=True) if r[0]}
check(sorted(r[2] for r in ku) == [K('APR'), K('APR1')], f'Hele filen er beregnet for april ({[r[2] for r in ku]})')
check(om['Periode fra'].date() == d(2027, 4, 1) and om['Periode til (inklusive)'].date() == d(2027, 4, 30) and om['Periode valgt'] == 'Valgt ved eksporten',
      'Om udtrækket: 01-04-2027 og 30-04-2027, "Valgt ved eksporten"')
check(any('når kortet viser samme periode' in str(r[0]) for r in wb['Om udtrækket'].iter_rows(values_only=True) if r[0]), 'Noten om afstemning med kortet')
data2, fname2, _ = ps.export_xlsx(DB, 'team', '', T)
om2 = {r[0]: r[1] for r in openpyxl.load_workbook(io.BytesIO(data2))['Om udtrækket'].iter_rows(min_row=4, values_only=True) if r[0]}
check(om2['Periode fra'].date() == T and om2['Periode til (inklusive)'].date() == d(2027, 2, 28) and om2['Periode valgt'] == 'Standard (i dag + 6 måneder)'
      and fname2.endswith('_team_2026-08-31_2027-02-28.xlsx'), 'Uden valgt periode: standardperioden og "Standard (i dag + 6 måneder)"')
for scope, me in (('team', ''), ('mine', 'Anna')):
    ex = ps.export_data(DB, scope, me, T, '01-01-2027', '31-03-2027')
    cd = ps.card(DB, me, T, '01-01-2027', '31-03-2027')
    cn = sorted(cd['customers'][k]['customer'] for k in (cd['order'].get('total') or cd['tops']['total']))
    check(sorted(k['kunde'] for k in ex['kunder']) == cn and ex['about']['customers'] == cd['total'],
          f'{scope}: samme datoer og valg = samme kunder som kortet ({len(cn)})')
check(ps.export_data(DB, 'mine', 'Anna', T, '01-02-2027', '28-02-2027')['kunder'] == [], 'Mine tal for januar på kortet, februar i filen: Anna har ingen kunder i februar')
check(ps.card(DB, '', T)['to'] == '2027-02-28', 'Kortet er uændret efter en eksport med en anden periode')
for frm, to in [('', ''), ('31-02-2027', '31-03-2027'), ('02-04-2027', '01-04-2027')]:
    try:
        ps.export_xlsx(DB, 'team', '', T, frm, to); check(False, f'Ingen fil for {frm!r} – {to!r}')
    except ps.PeriodError:
        check(True, f'Ingen fil for {frm!r} – {to!r}')

print('6  Intet gemmes (valg A, krav 4)')
check(state() == before, f'Kort, grundlag og eksport skriver intet (profil, log og prislister uændret: {state()})')

print('7  Serveren og siden')
src = open('app.py', encoding='utf-8').read()
admin = src.split('ADMIN_POST={')[1].split('}')[0]
view_ok = src.split('VIEW_POST_OK={')[1].split('}')[0]
check("'/api/prisliste/eksport'" in admin and '/api/prisliste/eksport' not in view_ok, 'Eksporten er stadig kun for administrator og spærret under "Se som …"')
check("elif p=='/api/home/prisstigning-kort':" in src and '/api/home/prisstigning-kort' not in admin, 'Kortet for en periode er en GET-rute (kun aflæsning)')
check(src.count("except prisstigning.PeriodError as e:self.respond(400,{'error':str(e),'field':e.field})") == 3, 'Ugyldig periode = 400 med feltet (kort, grundlag, eksport)')
st = ps.status(DB)
check(st['default_from'] == '2026-08-31' and st['default_to'] == '2027-02-28', 'Data og import får standardperioden fra serveren')
html = open('index.html', encoding='utf-8').read()
check('id="crmi-download"' in html and "'upload','download'" in html, 'Nyt ikon crmi-download i ikonsættet')
check('id="homePriceExp" aria-label="Eksportér til Excel" aria-haspopup="dialog"' in html, 'Ikonknappen "Eksportér til Excel" på kortet')
check(all(f'id="{i}"' in html for i in ('prPerFrom', 'prPerTo', 'prPerShow', 'prPerDef', 'prPerHelp', 'prPerStill')), 'Periodevalget på kortet')
check('Ændrer du datoerne her, gælder de kun filen – kortet ændres ikke.' in html and 'Der er ikke dannet nogen fil.' in html, 'Eksportvalgets tekster')

print()
if fails:
    print(f'{len(fails)} FEJL')
    sys.exit(1)
print('Alle kontroller bestået.')
