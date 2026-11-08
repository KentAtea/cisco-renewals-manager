"""#252 (ejerens beslutninger 05- og 06-11-2026): "-", "--", "–" og "N/A" (uanset store/små bogstaver og mellemrum)
betyder et tomt felt i ALLE felter i PMC-arket og QS-filen. En tom celle sletter fortsat aldrig en gemt værdi, og ægte
ugyldige datoer giver stadig fejl. CCW-R er ikke omfattet.

  1  Den fælles funktion (blanks): de fire markører i alle skrivemåder – og hvad der IKKE er en markør.
  2  PMC-arket: markører i Tilbuds nr., Status på kunden, Status, Kommentar, KAM, Service Ansvarlig, datoer, Servicetilstand
     og instansnummer gemmes som tomme felter; ingen afledt "Tilbud sendt"; ingen KAM/ansvarlig "-".
  3  PMC-arket: en tommarkør sletter ikke programmets status/kommentar (samme som en tom celle) og giver ingen statushændelse.
  4  PMC-arket gemt FØR reglen (rå "-" i databasen): læses som tomt i overblikket, PMC-arket (visning, filtre, tal),
     KAM-opslag, Servicetilstand og "Følg PMC-arket igen" – intet omskrives i databasen.
  5  QS-filen: markører i alle fem datofelter er manglende datoer (ingen datofejl, sikkert match), i Debitor Nummer, KAM,
     Tilbuds nr., Status, Line Cancelled og Service Ansvarlig er de tomme. Ægte ugyldige datoer er stadig fejl;
     mangler [D Item End Date], bliver linjen "slutdato mangler"; andre datoer bruges ikke som erstatning.
  6  QS-genimport: en markør sletter ikke en gemt værdi og giver ingen feltændring eller dublet.
  7  QS-linjer gemt FØR reglen (rå "-"): læses som tomme i overblikket (overlay), QS-listen, QS-oversigten, KAM-opslag,
     linjeoplysninger og Kundematch – intet omskrives.
  8  En forhåndsvisning gemt før reglen (qs_stage) bekræftes efter reglen.
  9  Dubletter i QS-filen: en række med "-" og en med tom celle er ens (ingen konflikt).
 10  Review AFL-263-2/Codex: PMC-assistenten i den gamle PMC-tilstand, PMC-arkets fritekstsøgning, en gemt QS-linje med
     InstansId "-" genkendes ved genimport (ingen dublet; tvetydigt = ingen præcis nøgle), og overblikket bygges om én gang
     efter opdateringen (ny regelversion i kontrolnøglen).
Uden server. Kun opdigtede data (TESTKUNDE …, Anna/Bo/Carl). Fast dato. Kør fra repo-roden: python tests/tommarkoer_252_test.py"""
import os, sys, io, json, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import fixed_today
T = fixed_today.install('2026-11-16')
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, qs, statuses, debitors, navstate, activity, blanks, pmc_assistant

os.makedirs('tdb', exist_ok=True)
DB = os.path.abspath('tdb/tommarkoer_252.db')
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
def q(sql, *a):
    with sqlite3.connect(DB) as c:
        return c.execute(sql, a).fetchall()

MARKS = ['-', '--', '–', 'N/A', 'n/a', 'N/a', ' - ', '  N/A  ', '\t--\t']
INST = lambda n: str(252100 + n)
SER = lambda n: 'FOC252%03d' % n
END = {n: T + datetime.timedelta(days=40 + n) for n in range(1, 13)}
xd = lambda d: (d - datetime.date(1899, 12, 30)).days

HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]


def fresh():
    for s in ('', '-wal', '-shm', '-journal'):
        if os.path.exists(DB + s): os.remove(DB + s)
    app.DB = Path(DB)
    app.init()
    activity.set_context('Bo', 'testprofil')
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, n in enumerate(sorted(END)):
        row = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '86%06d' % n, 'Status': 'ACTIVE',
               'End Date': END[n].strftime('%d-%b-%Y'), 'Start Date': (END[n] - datetime.timedelta(days=364)).strftime('%d-%b-%Y'),
               'PAK/Serial Number': SER(n), 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
               'End Customer ID': '7252', 'End Customer Name': 'TESTKUNDE MARKØR A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
        ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(DB, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(DB, p['token'], 'svc.xlsx', '', 'service')


PMC_HDR = list(qs.HEADERS.values()) + ['Kommentar', 'Status på kunden']
def pmc_row(n, **kw):
    r = {'TableName': 'Service', '[D Item Name]': 'C9300-48P', 'SerieNummer': SER(n), 'InstansId': INST(n), 'D Service Level': 'SNT',
         '[D Item End Date]': xd(END[n]), 'Debitor Navn': 'TESTKUNDE MARKØR A/S', 'Service Ansvarlig': 'Bo', 'KAM': 'Carl',
         'Servicetilstand': 'Tilvalgt', '[Adjusted Opportunity]': 100, 'Status på kunden': '', 'Tilbuds nr.': '', 'Kommentar': '', 'Status': ''}
    r.update(kw)
    return r
def pmc_import(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Data'); ws.write_row(0, 0, PMC_HDR)
    for i, r in enumerate(rows):
        for j, h in enumerate(PMC_HDR):
            v = r.get(h, ''); ws.write_number(1 + i, j, v) if isinstance(v, (int, float)) else ws.write_string(1 + i, j, str(v))
    wb.close()
    items, meta = pmc.import_pmc(b.getvalue()); pmc.save_import(DB, 'PMC test.xlsx', items, meta, {})
    renewal.rebuild(DB, force=True)


def rows():
    renewal.rebuild(DB, force=True)
    return {r['instance']: r for r in renewal.search(DB, {'q': 'TESTKUNDE MARKØR', 'limit': '500'})['rows'] if not r.get('minor')}


def qs_row(n, **kw):
    d = {h: '' for h in qs.HEADERS.values()}
    d.update({'TableName': 'Service', '[D Item Name]': 'C9300-48P', 'D Service Level': 'SNT', 'Debitor Navn': 'TESTKUNDE MARKØR A/S',
              'Debitor Nummer': '25201', 'Look-Up Customer Name': 'TESTKUNDE MARKØR A/S', 'Quantity': 1, 'InstansId': INST(n), 'SerieNummer': SER(n),
              '[D Item End Date]': xd(END[n]), 'Service Ansvarlig': 'Anna', 'KAM': 'Carl', 'Servicetilstand': 'Tilvalgt'})
    d.update(kw)
    return d
def qs_file(rs):
    hdr = list(qs.HEADERS.values())
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Sheet1'); ws.write_row(0, 0, hdr)
    for i, r in enumerate(rs):
        for j, h in enumerate(hdr):
            v = r.get(h, ''); ws.write_number(1 + i, j, v) if isinstance(v, (int, float)) else ws.write_string(1 + i, j, str(v))
    wb.close()
    return b.getvalue()


print('1  Den fælles funktion:')
check(all(blanks.clean(m) == '' for m in MARKS), f'De fire markører i alle skrivemåder er tomme ({MARKS})')
NOT = ['', '0', '-1', '1-2', 'x-', '—', '---', 'NA', 'N/A/', 'N / A', 'Ingen', 'KL-12345', None, 7]
check([blanks.clean(v) for v in NOT] == NOT, f'Andre værdier ændres ikke – også em-dash "—", "---", "NA" og tal ({NOT})')
check(statuses.classify('-', False, 'N/A') == (statuses.NONE, '') and statuses.classify('', False, ' – ') == (statuses.NONE, '')
      and statuses.classify('', False, 'KL-1') == (statuses.IN_PROGRESS, statuses.DERIVED_OFFER),
      'statuses.classify: "-"/"N/A" er hverken status eller tilbudsnr.; et rigtigt tilbudsnr. giver fortsat "Tilbud sendt"')
check(debitors.clean_no(' N/A ') == '' and debitors.clean_no('-') == '' and debitors.clean_no(' 25201 ') == '25201',
      'debitors.clean_no: en markør er intet debitornummer')
check(qs.iso('-') == '' and qs.iso(' n/a ') == '' and qs.iso('31-02-2027') is None and qs.iso('not-a-date') is None and qs.iso('2027-01-31') == '2027-01-31',
      'qs.iso: markør = manglende dato; ægte ugyldige datoer er stadig ugyldige')

print('2  PMC-arket med markører:')
fresh()
pmc_import([pmc_row(1, **{'Tilbuds nr.': '-'}), pmc_row(2, **{'Tilbuds nr.': 'N/A', 'Status på kunden': '--', 'Kommentar': '–', 'Status': 'n/a'}),
            pmc_row(3, **{'KAM': '-', 'Service Ansvarlig': 'N/A', '[N Item End Date]': '-', 'ContractExpirationDate': 'N/A'}),
            pmc_row(4, **{'Servicetilstand': '-'}), pmc_row(5, **{'Tilbuds nr.': 'KL-25205'}), pmc_row(6, **{'Status på kunden': 'Afventer kunden'})])
stored = {r[0]: r[1:] for r in q("SELECT instance,offer,customer_status,comment,status,kam,owner,n_item_end,selection FROM pmc_rows")}
check(stored[INST(1)][0] == '' and stored[INST(2)][:4] == ('', '', '', '') and stored[INST(3)][3:6] == ('', '', '') and stored[INST(4)][6] == '',
      f'Markørerne er gemt som tomme felter ({stored[INST(2)]}, {stored[INST(3)]})')
r = rows()
cat = {i: (x['status_cat_key'], x['derived_status']) for i, x in r.items()}
check(cat[INST(1)] == ('none', '') and cat[INST(2)] == ('none', '') and cat[INST(5)] == ('in_progress', 'Tilbud sendt')
      and cat[INST(6)][0] == 'in_progress', f'Ingen afledt "Tilbud sendt" for "-"/"N/A"; et rigtigt tilbudsnr. giver det stadig ({cat})')
check((r[INST(3)].get('kam') or '') == '' and (r[INST(3)]['owner'] or '') != 'N/A' and (r[INST(2)]['comment'] or '') == '',
      f'Ingen KAM, ansvarlig eller kommentar "-"/"N/A" ({r[INST(3)].get("kam")!r}, {r[INST(3)]["owner"]!r})')
check((r[INST(4)].get('nav') or '') == '', 'Servicetilstand "-" er ingen servicetilstand')

print('3  PMC-arket: en markør sletter ikke programmets rettelse:')
renewal.update(DB, {'rids': [r[INST(1)]['rid']], 'field': 'customer_status', 'value': 'Afventer salg', 'build': renewal.search(DB, {'q': 'TESTKUNDE MARKØR'})['build']})
renewal.update(DB, {'rids': [r[INST(1)]['rid']], 'field': 'comment', 'value': 'Ringet op', 'build': renewal.search(DB, {'q': 'TESTKUNDE MARKØR'})['build']})
ev0 = q('SELECT COUNT(*) FROM pmc_status_events')[0][0]
pmc_import([pmc_row(1, **{'Status på kunden': '-', 'Kommentar': 'N/A', 'Tilbuds nr.': '–'})] + [pmc_row(n) for n in range(2, 7)])
r = rows()
check(r[INST(1)]['customer_status'] == 'Afventer salg' and r[INST(1)]['comment'] == 'Ringet op',
      f'Programmets status og kommentar er bevaret ({r[INST(1)]["customer_status"]!r}, {r[INST(1)]["comment"]!r})')
check(q("SELECT xl_status,xl_comment FROM pmc_rows WHERE instance=?", INST(1)) == [('', '')], 'Arkets værdi står som tom (ingen "Excel: -"-forskel)')
ev = q("SELECT old_status,new_status,source FROM pmc_status_events WHERE line_key LIKE ?", f'%|{INST(1)}')
check(not [e for e in ev if e[2] == 'import'], f'Ingen statushændelse fra importen ({ev})')

print('4  PMC-ark gemt før reglen (rå "-" i databasen):')
fresh()
pmc_import([pmc_row(n) for n in range(1, 7)])
with sqlite3.connect(DB) as c:   # som en database fra før reglen: rå markører i det gemte ark
    c.execute("UPDATE pmc_rows SET offer='-',customer_status='N/A',comment='--',xl_status='N/A',xl_comment='--' WHERE instance=?", (INST(1),))
    c.execute("UPDATE pmc_rows SET kam='-',owner='n/a',selection='–' WHERE instance=?", (INST(2),))
    c.execute("UPDATE pmc_rows SET offer=' N/A ' WHERE instance=?", (INST(3),))
raw = q("SELECT offer,customer_status,comment FROM pmc_rows WHERE instance=?", INST(1))
r = rows()
check(all((r[INST(n)]['status_cat_key'], r[INST(n)]['derived_status']) == ('none', '') for n in (1, 3)) and (r[INST(1)]['customer_status'] or '') == ''
      and (r[INST(1)]['comment'] or '') == '', f'Overblikket: gemt "-"/"N/A" giver hverken status, kommentar eller "Tilbud sendt" ({r[INST(1)]["customer_status"]!r})')
check((r[INST(2)].get('kam') or '') == '' and (r[INST(2)]['owner'] or '') != 'n/a' and (r[INST(2)].get('nav') or '') == '',
      f'Overblikket: gemt KAM/ansvarlig/Servicetilstand "-" er tomme ({r[INST(2)].get("kam")!r}, {r[INST(2)]["owner"]!r})')
ps = pmc.search(DB, {'all': '1'})
prow = {x['instance']: x for x in ps['rows']}
check(prow[INST(1)]['offer'] == '' and prow[INST(1)]['customer_status'] == '' and prow[INST(2)]['kam'] == '' and prow[INST(2)]['owner'] == '',
      'PMC-arket viser de gemte markører som tomme felter')
check(ps['dashboard']['outstanding'] == 6 and 'n/a' not in ps['owners'], f'PMC-arkets tal og ansvarlige ser markørerne som tomme ({ps["dashboard"]}, {ps["owners"]})')
vals = {v['v']: v['n'] for v in pmc.column_values(DB, {'col': 'offer'})['values']}
check('-' not in vals and 'N/A' not in vals and vals.get('') == 6, f'Kolonnefiltret på Tilbuds nr. viser kun "(tomt)" ({vals})')
only_blank = pmc.search(DB, {'cf': json.dumps({'kam': {'in': ['']}}), 'all': '1'})['total']
check(only_blank == 1, f'Filtret "(tomt)" på KAM finder den gemte "-" ({only_blank})')
ni, ns = navstate.load(sqlite3.connect(DB))
check(navstate.lookup(ni, ns, INST(2), SER(2)) == '', 'Servicetilstand "–" i et gemt ark er ingen tilstand')
check(q("SELECT offer,customer_status,comment FROM pmc_rows WHERE instance=?", INST(1)) == raw == [('-', 'N/A', '--')],
      'Intet er omskrevet i databasen (de rå markører står der stadig)')
lid = q("SELECT id FROM pmc_rows WHERE instance=?", INST(1))[0][0]
renewal.update(DB, {'rids': [r[INST(1)]['rid']], 'field': 'customer_status', 'value': 'Afventer kunden', 'build': renewal.search(DB, {'q': 'TESTKUNDE MARKØR'})['build']})
pmc.follow_pmc(DB, lid, 'customer_status')
r = rows()
check(r[INST(1)]['customer_status'] == 'Afventer kunden', f'"Følg PMC-arket igen": arkets "N/A" er en tom celle og sletter ikke status ({r[INST(1)]["customer_status"]!r})')

print('5  QS-filen med markører:')
fresh()
pmc_import([pmc_row(n) for n in range(1, 13)])
QS = [qs_row(1, **{'[D End of Support Date]': '-', '[N Item End Date]': '-'}),
      qs_row(2, **{'[D End of Support Date]': ' N/A ', '[N Item End Date]': '–', '[D Item Begin Date]': '--', 'ContractExpirationDate': 'n/a'}),
      qs_row(3, **{'[N Item End Date]': '-'}),
      qs_row(4, **{'[D End of Support Date]': '-'}),
      qs_row(5, **{'Debitor Nummer': '-', 'KAM': 'N/A', 'Tilbuds nr.': '–', 'Status': 'n/a', 'Line Cancelled': 'N/A', 'Service Ansvarlig': '--'}),
      qs_row(6, **{'[N Item End Date]': 'not-a-date'}),
      qs_row(7, **{'[N Item End Date]': '31-02-2027'}),
      qs_row(8, **{'[D Item End Date]': '-', '[N Item End Date]': xd(END[8])}),
      qs_row(9, **{'[D End of Support Date]': '', '[N Item End Date]': ''}),
      qs_row(10, **{'[N Item End Date]': xd(END[10]), '[D End of Support Date]': '2030-01-31'}),
      qs_row(11, **{'Debitor Nummer': ' N/A ', 'Debitor Navn': '-'}),
      qs_row(12, **{'InstansId': '-', 'SerieNummer': SER(12)})]
BLANK = [{k: ('' if isinstance(v, str) and blanks.is_marker(v) else v) for k, v in x.items()} for x in QS]   # samme fil med tomme celler
pb = qs.preview(DB, qs_file(BLANK), 'qs-tom.xlsx', 'Anna'); qs.cancel(DB, pb['token'])
p = qs.preview(DB, qs_file(QS), 'qs.xlsx', 'Anna')
cnt = p['counts']
check(cnt == pb['counts'] and p['debitors'] == pb['debitors'],
      f'Forhåndsvisningen er præcis den samme som for filen med tomme celler (alle tal og debitorer: {p["debitors"]})')
check(cnt['invalid'] == 2, f'Kun de to ægte ugyldige datoer er fejl ({cnt["invalid"]} fejl)')
recs = {r['row_number']: r for r in json.loads(q('SELECT payload FROM qs_stage WHERE token=?', p['token'])[0][0])['records']}
errs = {n: recs[n + 1]['errors'] for n in range(1, 13)}
check(all(not errs[n] for n in (1, 2, 3, 4, 5, 8, 9, 10, 11)) and errs[6] and errs[7],
      f'Markører i de fem datofelter (hvert for sig og sammen, med mellemrum) er manglende datoer ({errs})')
check(recs[9]['end_iso'] == '' and not recs[9]['errors'], 'Markør i [D Item End Date]: ingen slutdato – [N Item End Date] bruges ikke i stedet')
check(cnt['period_unknown'] == 1 and cnt['matched'] == 9, f'Sikkert match for de gyldige linjer; manglende slutdato = "slutdato mangler" ({cnt["matched"]}, {cnt["period_unknown"]})')
check(all(recs[6][f] == '' for f in ('debitor_no', 'kam', 'offer', 'qs_status', 'cancelled', 'owner')),
      f'Debitor Nummer, KAM, Tilbuds nr., Status, Line Cancelled og Service Ansvarlig er tomme ({[recs[6][f] for f in ("debitor_no","kam","offer","qs_status","cancelled","owner")]})')
check(recs[13]['instance'] == '' and recs[13]['serial'] == SER(12), 'InstansId "-" er intet instansnummer (serienummeret bruges)')
qs.confirm(DB, p['token'], 'Anna')
st = {r[0]: r[1:] for r in q('SELECT instance,eos_date,n_item_end,debitor_no,kam,offer,owner,match_state FROM qs_lines')}
check(st[INST(1)][:2] == ('', '') and st[INST(5)][2:6] == ('', '', '', '') and st[INST(1)][6] == 'matched',
      f'Gemt som tomme felter og sikkert matchet ({st[INST(1)]}, {st[INST(5)]})')
check(q("SELECT COUNT(*) FROM cust_debitors WHERE debitor_no IN ('-','N/A','n/a','–','--')")[0][0] == 0, 'Intet kundekort med debitornummeret "-"')
r = rows()
check(r[INST(5)]['owner'] == 'Bo' and (r[INST(5)].get('owner_src') or '') != 'QS', f'Ansvarlig "--" i QS ændrer ikke ansvarlig ({r[INST(5)]["owner"]})')
check(r[INST(1)]['owner'] == 'Anna' and r[INST(1)].get('owner_src') == 'QS', 'En rigtig QS-ansvarlig bruges fortsat')

print('6  QS-genimport: en markør sletter ikke en gemt værdi:')
before_lines = q('SELECT COUNT(*) FROM qs_lines')[0][0]
log_before = q('SELECT COUNT(*) FROM qs_field_log')[0][0]
QS2 = [qs_row(1, **{'KAM': '-', 'Debitor Nummer': 'N/A', 'Service Ansvarlig': '–', '[N Item End Date]': ' -- ', '[D End of Support Date]': 'N/A'})] + QS[1:]
QS2[9] = qs_row(10, **{'[N Item End Date]': '-', '[D End of Support Date]': '-'})
p2 = qs.preview(DB, qs_file(QS2), 'qs2.xlsx', 'Anna')
check(p2['counts']['changed'] == 0 and p2['counts']['new'] == 0, f'Ingen ændrede og ingen nye linjer ({p2["counts"]["changed"]}, {p2["counts"]["new"]})')
qs.confirm(DB, p2['token'], 'Anna')
check(q('SELECT kam,debitor_no,owner FROM qs_lines WHERE instance=?', INST(1)) == [('Carl', '25201', 'Anna')],
      'KAM, Debitor Nummer og ansvarlig er bevaret')
iso10 = END[10].isoformat()
check(q('SELECT n_item_end,eos_date FROM qs_lines WHERE instance=?', INST(10))[0][1] == '2030-01-31' and qs.iso(q('SELECT n_item_end FROM qs_lines WHERE instance=?', INST(10))[0][0]) == iso10,
      'En tidligere gyldig QS-dato er bevaret')
check(q('SELECT COUNT(*) FROM qs_lines')[0][0] == before_lines and q('SELECT COUNT(*) FROM qs_field_log')[0][0] == log_before,
      'Ingen dubletter og ingen feltændringer i historikken')

print('7  QS-linjer gemt før reglen (rå "-"):')
with sqlite3.connect(DB) as c:
    c.execute("UPDATE qs_lines SET eos_date='-',n_item_end='N/A',kam='-',owner='--',debitor_no='-',offer='N/A' WHERE instance=?", (INST(2),))
r = rows()
check(r[INST(2)]['owner'] == 'Bo' and (r[INST(2)].get('kam') or '') == 'Carl', f'Overblikket: QS-ansvarlig/KAM "-" bruges ikke; PMC-arkets bruges ({r[INST(2)]["owner"]}, {r[INST(2)].get("kam")})')
check(r[INST(2)].get('qs_id'), 'Linjen er stadig sikkert matchet (ingen datofejl)')
ov = qs.overview(DB)
check(ov['counts'].get('invalid', 0) == 2, f'QS-oversigten: ingen ekstra datofejl ({ov["counts"].get("invalid", 0)})')
lst = qs.list_lines(DB, {'q': INST(2)})
row2 = lst['rows'][0] if lst.get('rows') else {}
check(row2.get('match') == 'matched' and row2.get('kam') == '' and row2.get('offer') == '' and row2.get('debitor_no') == '' and row2.get('eos_date') == '',
      f'QS-listen: tomme felter og "Sikkert matchet" ({ {k: row2.get(k) for k in ("match","kam","offer","debitor_no","eos_date")} })')
with sqlite3.connect(DB) as c:
    km = qs.kam_map(c)
check(not any(v in ('-', 'N/A') for v in km.values()), 'KAM-opslaget giver ingen KAM "-"')
li = qs.line_info(DB, r[INST(2)]['ident'])['qs']
check(li and li['kam'] == '' and li['owner'] == '' and li['offer'] == '', f'Linjeoplysninger viser tomme felter ({li and {k: li[k] for k in ("kam","owner","offer")}})')
check(q('SELECT eos_date,kam FROM qs_lines WHERE instance=?', INST(2)) == [('-', '-')], 'Intet er omskrevet i databasen')
rep = debitors.report(DB, 'pending', '', 0, 1000)
check(not any(str(x.get('debitor_no') or '') in ('-', 'N/A') for x in rep['rows']), 'Kundematch viser ingen debitor "-"')

print('8  Forhåndsvisning gemt før reglen:')
p3 = qs.preview(DB, qs_file([qs_row(3, **{'KAM': 'Anna'})]), 'qs3.xlsx', 'Anna')
with sqlite3.connect(DB) as c:   # som en forhåndsvisning lavet af den gamle version: rå "-" og den gamle datofejl
    pl = json.loads(c.execute('SELECT payload FROM qs_stage WHERE token=?', (p3['token'],)).fetchone()[0])
    pl['records'][0].update({'n_item_end': '-', 'eos_date': 'N/A', 'debitor_no': '-', 'errors': ['Ugyldig dato i [N Item End Date]']})
    c.execute('UPDATE qs_stage SET payload=? WHERE token=?', (json.dumps(pl), p3['token']))
qs.confirm(DB, p3['token'], 'Anna')
check(q('SELECT kam,debitor_no,match_state FROM qs_lines WHERE instance=?', INST(3)) == [('Anna', '25201', 'matched')],
      'Bekræftelsen læser markørerne som tomme: ingen datofejl, gemt nummer bevaret, ny KAM gemt')

print('9  Dubletter i QS-filen:')
p4 = qs.preview(DB, qs_file([qs_row(4, **{'[N Item End Date]': '-'}), qs_row(4, **{'[N Item End Date]': ''})]), 'qs4.xlsx', 'Anna')
check(p4['counts']['duplicate_rows'] == 0 and p4['counts']['duplicate_same'] == 1, f'"-" og tom celle er ens – ingen konflikt ({p4["counts"]["duplicate_rows"]}, {p4["counts"]["duplicate_same"]})')
qs.cancel(DB, p4['token'])

print('10 Review AFL-263-2 og Codex:')
fresh()
pmc_import([pmc_row(n) for n in range(1, 7)])
with sqlite3.connect(DB) as c:   # gemt ark fra før reglen
    c.execute("UPDATE pmc_rows SET owner='-',customer='N/A',customer_status='--' WHERE instance IN (?,?)", (INST(1), INST(2)))
    c.execute("UPDATE pmc_rows SET description='N/A' WHERE instance=?", (INST(3),))
renewal.set_switch_date(DB, '2099-01-01')   # den gamle PMC-tilstand (Fornyelsesoverblikket ikke aktivt)
a = pmc_assistant.ask(DB, 'hvad er ikke booket for hele teamet')
names = [r['customer'] for r in a['rows']]
check(a['count'] == 6 and a['customers'] == 2 and 'N/A' not in names, f'PMC-assistenten: gemt "N/A"/"-" er hverken kunde eller ansvarlig, og "--" tæller som ikke booket ({a["count"]}, {names})')
a2 = pmc_assistant.ask(DB, 'hvad er ikke booket agent -')
check('ansvarlig: -' not in a2['answer'], 'PMC-assistenten: "-" kan ikke vælges som ansvarlig')
renewal.set_switch_date(DB, '2026-10-01')
hits = pmc.search(DB, {'q': 'N/A', 'all': '1'})['total']
check(hits == 0 and pmc.search(DB, {'q': 'TESTKUNDE MARKØR', 'all': '1'})['total'] == 4,
      f'PMC-arkets fritekstsøgning finder ikke gemte markører (søgning og visning er enige: {hits})')
# QS-linje gemt før reglen med InstansId "-": nøglen er "I:-#…"
pmc_import([pmc_row(n) for n in range(1, 13)])
p5 = qs.preview(DB, qs_file([qs_row(1)]), 'q5.xlsx', 'Anna'); qs.confirm(DB, p5['token'], 'Anna')
with sqlite3.connect(DB) as c:
    c.execute("UPDATE qs_lines SET instance='-',ident='I:-',uid=? WHERE instance=?", ('I:-#' + END[1].isoformat(), INST(1)))
n0 = q('SELECT COUNT(*) FROM qs_lines')[0][0]
p6 = qs.preview(DB, qs_file([qs_row(1, InstansId='')]), 'q6.xlsx', 'Anna')
check(p6['counts']['new'] == 0 and p6['counts']['unchanged'] == 1 and p6['counts']['not_in_file'] == 0,
      f'Gemt linje med InstansId "-" genkendes på serienummeret ({ {k: p6["counts"][k] for k in ("new","unchanged","not_in_file")} })')
qs.confirm(DB, p6['token'], 'Anna')
check(q('SELECT COUNT(*) FROM qs_lines')[0][0] == n0 and q("SELECT instance FROM qs_lines WHERE serial=?", SER(1)) == [('-',)],
      'Ingen dublet, og den gemte linje er ikke slettet eller omskrevet (instans "-" står der stadig)')
p6b = qs.preview(DB, qs_file([qs_row(1, InstansId='')]), 'q6b.xlsx', 'Anna'); qs.cancel(DB, p6b['token'])
check(p6b['counts']['new'] == 0, 'Også ved næste genimport')
with sqlite3.connect(DB) as c:   # to gemte linjer, som begge renses til samme enhed og periode -> tvetydigt
    c.execute("INSERT INTO qs_lines(uid,ident,end_iso,instance,serial,product,d_item_end,first_import,last_import) VALUES(?,?,?,?,?,?,?,1,1)",
              ('I:N/A#' + END[2].isoformat(), 'I:N/A', END[2].isoformat(), 'N/A', SER(2), 'C9300-48P', END[2].isoformat()))
    c.execute("INSERT INTO qs_lines(uid,ident,end_iso,instance,serial,product,d_item_end,first_import,last_import) VALUES(?,?,?,?,?,?,?,1,1)",
              ('I:--#' + END[2].isoformat(), 'I:--', END[2].isoformat(), '--', SER(2), 'C9300-48P', END[2].isoformat()))
p7 = qs.preview(DB, qs_file([qs_row(2, InstansId='')]), 'q7.xlsx', 'Anna'); qs.cancel(DB, p7['token'])
check(p7['counts']['new'] == 1, f'To gemte linjer passer: ingen gættes – linjen gemmes som ny, de gamle røres ikke ({p7["counts"]["new"]})')
# Regelversionen: et overblik bygget af den forrige version bygges om én gang uden force
fresh()
pmc_import([pmc_row(n) for n in range(1, 4)])
with sqlite3.connect(DB) as c:
    c.execute("UPDATE pmc_rows SET owner='-' WHERE instance=?", (INST(1),))
    c.execute("UPDATE renewal_rows SET owner='-' WHERE instance=?", (INST(1),))   # som bygget af den forrige version
    fp = c.execute("SELECT v FROM renewal_meta WHERE k='fp'").fetchone()[0]
    c.execute("UPDATE renewal_meta SET v=? WHERE k='fp'", ('v11|' + fp.split('|', 1)[1],))
check(int(fp.split('|')[0][1:]) >= 12, f'Kontrolnøglen har den nye regelversion ({fp[:4]})')   # #234: v13 er senere
renewal.rebuild(DB)
check(q("SELECT owner FROM renewal_rows WHERE instance=?", INST(1))[0][0] != '-', 'Et overblik fra den forrige version bygges om ved næste almindelige ombygning')

print()
if fails:
    print(f'FEJL: {len(fails)}'); [print('  - ' + f) for f in fails]; sys.exit(1)
print('ALLE OK')
