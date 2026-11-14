"""#295 afsnit B, PR B1 (krav 13 og 15): hovedkontrakten fra QS-filens fem SP_MainContract…-kolonner.

Testplanen (Project Manager issuecomment-6849858688 med udviklerens tilføjelser issuecomment-6861825233). Kontrollerer:
 1. Import: en fil uden kolonnerne virker som før (krav 24); de fem felter gemmes pr. QS-linje (kolonnerne tilføjes, kun
    tilføjelse); Kontraktnr. og Faktureres til som tekst (foranstillede nuller bevares); datoer som Excel-dato og som dd/mm/åååå.
 2. Forhåndsvisningen: de nye felter tæller IKKE som "ændret" første gang (linjens seneste import havde ikke kolonnen), men gør
    det ved en senere ændring; en tom celle sletter ikke en gemt hovedkontrakt; tommarkører (#252) er tomme.
 3. qs.CALC er talt op: en ældre forhåndsvisning afvises ved Gem (409) og "Vis flere" (410).
 4. Rækker med samme enhed og forskellig hovedkontrakt: gruppen bliver ikke en konflikt; den gemte linje får ingen hovedkontrakt.
 5. Overblikket: hovedkontrakten (renewal_rows.hk) kun fra den sikkert koblede QS-linje; søgning på kontraktnummeret; kolonne-
    filter og sortering på Hovedkontrakt; regelversion v21.
 6. Reglen: åben = Ændringsstatus "Åben"; nyeste = seneste startdato, ved samme startdato højeste nummer (som tal); en kontrakt med
    modstridende startdato/Faktureres til/Ændringsstatus bruges ikke (og kan ikke blive nyeste); forskellig udløbsdato er tilladt.
 7. Kundekortet: linjerne pr. hovedkontrakt med den nyeste øverst, "Ingen hovedkontrakt" sidst, højst 10 linjer pr. gruppe og antal
    i alt, åbne pr. gruppe; uden hovedkontrakter én liste som før. Søgning på kontraktnummeret giver koncernen ("Fundet: …").
 8. QS-listen: kolonnerne og søgning på kontraktnummeret.
 9. Krav 22: status, kommentarer, periodehistorik og #229-regler er uændrede efter importerne.
Uden server. Kun opdigtede data (TESTKUNDE …, debitor 100xx, hovedkontrakt 4xxxx). Fast dato.
Kør fra repo-roden: python tests/hovedkontrakt_295_b1_test.py"""
import os, sys, io, json, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('tests'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import fixed_today
T = fixed_today.install('2026-11-16')
import openpyxl, xlsxwriter
import app, qs, ccwr_lines, renewal, kundekort, hovedkontrakt, owner_rules

os.makedirs('tdb', exist_ok=True)
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

db = os.path.abspath('tdb/hovedkontrakt_295_b1.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()

F = lambda d: d.strftime('%d-%b-%Y')
X = lambda d: (d - datetime.date(1899, 12, 30)).days
END = T + datetime.timedelta(days=60)
def end_of(inst): return END + datetime.timedelta(days=int(inst[-2:]))
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
MAIN_H = ['SP_MainContractNo', 'SP_MainContractBilltoCustomerNo', 'SP_MainContractStartingDate', 'SP_MainContractExpirationDate', 'SP_MainContractChangeStatus']
H_ALL = list(qs.HEADERS.values())
H_OLD = [h for h in H_ALL if h not in MAIN_H]
check(all(h in H_ALL for h in MAIN_H), 'De fem SP_MainContract…-kolonner er kendte QS-kolonner')
D1, D2 = datetime.date(2026, 4, 1), datetime.date(2025, 4, 1)

# QS-linjer: instans -> (debitor, kontrakt, Faktureres til, startdato (dato eller tekst), udløb, Ændringsstatus)
QS = {}
for k in range(1, 13):   # 12 linjer på 40012 (højst 10 vises pr. gruppe), én med startdatoen som tekst dd/mm/åååå
    QS['2954%02d' % k] = ('10001', '40012', '10001', '01/04/2026' if k == 3 else D1, datetime.date(2027, 3, 31) + datetime.timedelta(days=k), 'Åben')
QS['295413'] = ('10001', '39877', '10001', D2, datetime.date(2026, 3, 31), 'Åben')
QS['295414'] = ('10001', '39877', '10001', D2, datetime.date(2026, 3, 31), 'Åben')
QS['295415'] = ('10001', '40030', '10001', D1, datetime.date(2027, 3, 31), 'Låst')      # samme start, højere nummer – men ikke åben
QS['295416'] = ('10001', '', '', '', '', '')                                             # ingen hovedkontrakt (ny enhed)
QS['295421'] = ('10002', '040099', '010002', datetime.date(2026, 5, 1), '', 'Åben')     # foranstillede nuller
QS['295422'] = ('10002', '40020', '10002', datetime.date(2026, 6, 1), '', 'Åben')       # Faktureres til modstridende
QS['295423'] = ('10002', '40020', '10003', datetime.date(2026, 6, 1), '', 'Åben')
QS['295431'] = ('10003', '40050', '10003', D1, '', 'Åben')
QS['295432'] = ('10003', '40051', '10003', D1, '', ' åben ')                            # samme start -> højeste nummer; store/små bogstaver
QS['295433'] = ('10003', 'N/A', '-', '-', '-', '-')                                      # tommarkører (#252)
NAMES = {'10001': 'TESTKUNDE ALFA HOLDING A/S', '10002': 'TESTKUNDE ALFA DANMARK A/S', '10003': 'TESTKUNDE ALFA SVERIGE AB'}
ACC = {'10001': ('7201', 'TESTKUNDE ALFA HOLDING'), '10002': ('7202', 'TESTKUNDE ALFA DK'), '10003': ('7203', 'TESTKUNDE ALFA SE')}
SPLIT = '295441'   # Architecture-opdeling med forskellig hovedkontrakt i de to rækker
CISCO = sorted(QS) + [SPLIT, '295451']   # 295451: Cisco-linje uden QS-linje


def ccwr_file():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', F(T)]); ws.write_row(4, 0, HDR)
    for i, inst in enumerate(CISCO):
        no = QS[inst][0] if inst in QS else '10003'
        cid, cn = ACC[no]
        row = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9295%03d' % i, 'Status': 'ACTIVE', 'End Date': F(end_of(inst)),
               'Start Date': F(end_of(inst) - datetime.timedelta(days=364)), 'PAK/Serial Number': 'HK' + inst, 'Instance Number': inst, 'Service SKU': 'CON-SNT-C9300',
               'Service Level/Offer Type': 'SNT', 'End Customer ID': cid, 'End Customer Name': cn, 'End Customer GU': '9' + cid, 'End Customer GU Name': cn,
               'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
        ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
    wb.close(); return b.getvalue()


def qs_file(headers, change=None):
    change = change or {}
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Sheet1'); ws.write_row(0, 0, headers)
    rows = []
    for inst, (no, kno, bill, start, exp, status) in sorted(QS.items()):
        kno, bill, start, exp, status = change.get(inst, (kno, bill, start, exp, status))
        rows.append((inst, no, kno, bill, start, exp, status, ''))
    rows.append((SPLIT, '10003', '40060', '10003', D1, '', 'Åben', 'Collaboration'))
    rows.append((SPLIT, '10003', '40061', '10003', D1, '', 'Åben', 'Security'))
    rows.append(('295499', '10003', '49999', '10003', D1, '', 'Åben', ''))   # QS-linje uden Cisco-linje (Kun i QS)
    for i, (inst, no, kno, bill, start, exp, status, arch) in enumerate(rows):
        d = {'TableName': 'Service', '[D Item Name]': 'C9300-48P', 'D Service Level': 'SNT', 'Debitor Navn': NAMES[no], 'Debitor Nummer': no,
             'Quantity': 0.5 if arch else 1, 'Architecture': arch, 'InstansId': inst, 'SerieNummer': 'HK' + inst, '[D Item End Date]': X(end_of(inst)),
             'Servicetilstand': 'Tilvalgt', 'SP_MainContractNo': kno, 'SP_MainContractBilltoCustomerNo': bill,
             'SP_MainContractStartingDate': X(start) if isinstance(start, datetime.date) else start,
             'SP_MainContractExpirationDate': X(exp) if isinstance(exp, datetime.date) else exp, 'SP_MainContractChangeStatus': status}
        for j, h in enumerate(headers):
            v = d.get(h, '')
            (ws.write_number if isinstance(v, (int, float)) else ws.write_string)(1 + i, j, v if isinstance(v, (int, float)) else str(v))
    wb.close(); return b.getvalue()


def q(sql, *a):
    with sqlite3.connect(db) as c:
        return c.execute(sql, a).fetchall()


def hk():
    return dict(q("SELECT instance,COALESCE(hk,'') FROM renewal_rows WHERE src='cisco' AND minor=0"))


def snapshot():
    """Krav 22: det, der ikke må ændres af hovedkontrakten."""
    return (q("SELECT instance,customer_status,comment,owner,owner_src,deb_no,card_key,rule,counts FROM renewal_rows WHERE src='cisco' ORDER BY instance"),
            q('SELECT * FROM renewal_edits ORDER BY ident'), q('SELECT * FROM period_history ORDER BY id'), q('SELECT * FROM owner_rules ORDER BY id'))


print('0) Opdigtede data')
p = ccwr_lines.preview(db, ccwr_file(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
renewal.rebuild(db, force=True)
check(len(hk()) == len(CISCO), f'{len(CISCO)} Cisco-linjer i overblikket')

print('1) Fil uden hovedkontrakt-kolonnerne (krav 24)')
p1 = qs.preview(db, qs_file(H_OLD), 'qs1.xlsx', 'Anna')
check(all(h in p1['missing_columns'] for h in MAIN_H) and not set(MAIN_H) & set(p1['extra_columns']),
      'Forhåndsvisning: de fem kolonner står som manglende (ikke krævet) – ingen fejl')
qs.confirm(db, p1['token'], 'Anna')
renewal.rebuild(db, force=True)
check(not any(hk().values()), 'Uden kolonnerne har ingen linje en hovedkontrakt')
with sqlite3.connect(db) as c:
    check(not hovedkontrakt.contracts(c), 'Ingen hovedkontrakter kendes')
r = kundekort.row_lines(db, '10001')
check(r['main'] is False and len(r['groups']) == 1 and r['total'] == 16 and len(r['lines']) == 10,
      f'Kundekortet uden Navision-data: én liste som før (10 af {r["total"]})')
# Krav 22: en status, en kommentar og en fast ansvarlig (#229) før hovedkontrakten kommer
ov = renewal.search(db, {'limit': '100'})
rid = {x['instance']: x['rid'] for x in ov['rows']}
renewal.update(db, {'rids': [rid['295401']], 'field': 'customer_status', 'value': 'Tilbud sendt', 'build': ov['build']})
ov = renewal.search(db, {'limit': '100'})
renewal.update(db, {'rids': [rid['295402']], 'field': 'comment', 'value': 'Opdigtet kommentar', 'build': ov['build']})
with sqlite3.connect(db) as c:
    pl = owner_rules.plan(c, db, {'rid': rid['295421'], 'scope': 'debitor', 'action': 'set', 'owner': 'Bo'})
owner_rules.save(db, {'rid': rid['295421'], 'scope': 'debitor', 'action': 'set', 'owner': 'Bo', 'key_check': pl['key_check']}, 'Anna')
renewal.rebuild(db, force=True)
before = snapshot()
check(any(x[1] == 'Tilbud sendt' for x in before[0]) and any(x[2] == 'Opdigtet kommentar' for x in before[0]) and before[3],
      'Status, kommentar og en fast ansvarlig er sat før hovedkontrakten')

print('2) Fil med kolonnerne: første gang tæller ikke som ændret')
p2 = qs.preview(db, qs_file(H_ALL), 'qs2.xlsx', 'Anna')
c2 = p2['counts']
check(c2['changed'] == 0 and c2['new'] == 0, f'Forhåndsvisning: 0 ændrede og 0 nye linjer, selv om alle får en hovedkontrakt ({c2["changed"]}, {c2["new"]})')
check(not set(MAIN_H) & set(p2['missing_columns'] + p2['extra_columns']), 'De fem kolonner er hverken manglende eller ekstra')
qs.confirm(db, p2['token'], 'Anna')
stored = {r[0]: r[1:] for r in q('SELECT instance,main_no,main_billto,main_start,main_expiry,main_status FROM qs_lines')}
check(stored['295421'][:2] == ('040099', '010002'), f'Kontraktnr. og Faktureres til som tekst med foranstillede nuller ({stored["295421"][:2]})')
check(qs.iso(stored['295401'][2]) == '2026-04-01' and qs.iso(stored['295403'][2]) == '2026-04-01',
      f'Startdato som Excel-dato og som dd/mm/åååå = samme dato ({stored["295401"][2]!r}, {stored["295403"][2]!r})')
check(stored['295433'] == ('', '', '', '', ''), f'Tommarkører (N/A, -) er tomme felter ({stored["295433"]})')
check(stored[SPLIT][0] == '', f'Architecture-opdeling med forskellig hovedkontrakt: ingen hovedkontrakt på linjen ({stored[SPLIT][0]!r})')
grp = [g for g in qs.groups(qs.parse(qs_file(H_ALL))[0]) if g['recs'][0]['instance'] == SPLIT][0]
check(grp['kind'] == 'split' and 'main_no' not in grp['diff'], f'… og gruppen er stadig en opdeling, ikke en konflikt ({grp["kind"]})')
logged = q("SELECT COUNT(*) FROM qs_field_log WHERE field='main_no'")[0][0]
check(logged >= 15, f'Første udfyldning er gemt i feltloggen ({logged})')
renewal.rebuild(db)
H2 = hk()
check(H2['295401'] == '40012' and H2['295421'] == '040099' and H2['295413'] == '39877', 'Overblikket: linjerne har deres hovedkontrakt')
check(H2['295416'] == '' and H2['295451'] == '' and H2[SPLIT] == '', 'Uden hovedkontrakt, uden QS-linje og opdelingen: tom')
check(not any(v == '49999' for v in H2.values()), 'En QS-linje uden Cisco-linje giver ingen linje en hovedkontrakt')
with sqlite3.connect(db) as c:
    ver = renewal._fingerprint(c)
check(ver.startswith('v21|'), f'Overblikkets regelversion er v21 ({ver[:4]})')

print('3) En senere ændring tæller – en tom celle sletter intet')
p3 = qs.preview(db, qs_file(H_ALL, {'295402': ('39877', '10001', D2, datetime.date(2026, 3, 31), 'Åben'),
                                    '295403': ('', '', '', '', '')}), 'qs3.xlsx', 'Anna')
check(p3['counts']['changed'] == 1, f'Forhåndsvisning: 1 ændret linje (295402 skifter hovedkontrakt) ({p3["counts"]["changed"]})')
ex = [e for e in p3['examples'].get('changed', []) if e['instance'] == '295402']
check(ex and any(ch['field'] == 'SP_MainContractNo' and ch['old'] == '40012' and ch['new'] == '39877' for ch in ex[0]['changes']),
      'Eksemplet viser SP_MainContractNo 40012 → 39877')
# Review AFL-268-5-mønstret: en forhåndsvisning med en ældre beregningsmarkør afvises – intet gemmes
with sqlite3.connect(db) as c:
    raw = c.execute('SELECT payload FROM qs_stage WHERE token=?', (p3['token'],)).fetchone()[0]
    data = json.loads(raw); data['calc'] = 'qs-groups-8'
    c.execute('UPDATE qs_stage SET payload=? WHERE token=?', (json.dumps(data), p3['token']))
try:
    qs.confirm(db, p3['token'], 'Anna'); check(False, 'En forhåndsvisning fra før B1 (qs-groups-8) afvises ved Gem')
except qs.Stale as e:
    check(str(e) == qs.OLD_CALC_MSG, 'En forhåndsvisning fra før B1 (qs-groups-8) afvises ved Gem (409)')
try:
    qs.stage_groups(db, p3['token'], 'split', 0); check(False, '"Vis 25 grupper mere" med qs-groups-8 afvises')
except (qs.Gone, qs.Stale):
    check(True, '"Vis 25 grupper mere" med qs-groups-8 afvises (410)')
check(q("SELECT main_no FROM qs_lines WHERE instance='295402'")[0][0] == '40012', 'Intet er gemt fra den afviste forhåndsvisning')
check(int(qs.CALC.rsplit('-', 1)[1]) >= 9, f'qs.CALC er talt op ({qs.CALC})')
p3 = qs.preview(db, qs_file(H_ALL, {'295402': ('39877', '10001', D2, datetime.date(2026, 3, 31), 'Åben'),
                                    '295403': ('', '', '', '', '')}), 'qs3.xlsx', 'Anna')
qs.confirm(db, p3['token'], 'Anna')
st3 = dict(q("SELECT instance,main_no FROM qs_lines WHERE instance IN ('295402','295403')"))
check(st3 == {'295402': '39877', '295403': '40012'}, f'295402 har skiftet; 295403 beholder 40012 trods tom celle ({st3})')
renewal.rebuild(db)
after = snapshot()
check(after == before, 'Krav 22: status, kommentarer, ansvarlige, regler, periodehistorik og #229-regler er uændrede')

print('4) Reglen for kontraktens felter og "nyeste"')
with sqlite3.connect(db) as c:
    K = hovedkontrakt.contracts(c)
check(K['40012']['start'] == '2026-04-01' and K['40012']['open'] and not K['40012']['conflict'],
      'Forskellig udløbsdato på samme kontrakt er tilladt (40012 åben, start 01-04-2026, ingen modstrid)')
check(K['40020']['conflict'] == ['main_billto'] and K['40020']['billto'] == '' and K['40020']['start'] == '2026-06-01',
      f'Modstridende Faktureres til bruges ikke (40020: {K["40020"]["conflict"]})')
check('forskellig Faktureres til' in hovedkontrakt.conflict_text(K['40020']), 'Forklaringen nævner feltet')
check(K['40030']['open'] is False and K['40051']['open'] is True, 'Åben = Ændringsstatus "Åben" (Låst er ikke åben; " åben " er)')
check(hovedkontrakt.newest(['40012', '39877', '40030'], K) == '40012', 'Nyeste: seneste startdato blandt de åbne (40030 er låst)')
check(hovedkontrakt.newest(['40050', '40051'], K) == '40051', 'Samme startdato -> højeste nummer (40051)')
check(hovedkontrakt.newest(['040099', '40020'], K) == '040099', 'En kontrakt med modstridende felter kan ikke blive nyeste (40020 springes over)')
check(hovedkontrakt.newest(['40030'], K) == '', 'Ingen åben kontrakt -> intet forslag')
check(hovedkontrakt.num_value('040099') == 40099 and hovedkontrakt.newest(['40099', '040100'], {
    '40099': {'no': '40099', 'open': True, 'start': '2026-01-01', 'conflict': []},
    '040100': {'no': '040100', 'open': True, 'start': '2026-01-01', 'conflict': []}}) == '040100', 'Nummeret sammenlignes som tal (040100 > 40099)')

print('5) Fornyelsesoverblikket: søgning, kolonnefilter og sortering')
s = renewal.search(db, {'q': '39877', 'limit': '100'})
check(sorted(x['instance'] for x in s['rows']) == ['295402', '295413', '295414'], f'Søgning på 39877 finder de tre linjer ({s.get("total")})')
s = renewal.search(db, {'q': '040099', 'limit': '100'})
check([x['instance'] for x in s['rows']] == ['295421'] and s['rows'][0]['hk'] == '040099', 'Søgning på 040099 (foranstillet nul)')
s = renewal.search(db, {'cf': json.dumps({'main': {'in': ['40050', '40051']}}), 'limit': '100'})
check(sorted(x['instance'] for x in s['rows']) == ['295431', '295432'], 'Kolonnefilteret Hovedkontrakt')
s = renewal.search(db, {'cf': json.dumps({'main': {'in': ['']}, 'debitor': {'in': ['10001 TESTKUNDE ALFA HOLDING A/S']}}), 'limit': '100'})
check([x['instance'] for x in s['rows']] == ['295416'], 'Kolonnefilteret (tom) = Ingen hovedkontrakt')
v = renewal.column_values(db, {'col': 'main'})
vals = [x['v'] for x in (v.get('values') or [])]
check({'40012', '39877', '040099', '40051'} <= set(vals), f'Værdierne i filteret ({len(vals)})')
s = renewal.search(db, {'sort': 'main', 'dir': 'desc', 'limit': '100'})
nums = [x['hk'] for x in s['rows'] if x['hk']]
check(nums == sorted(nums, key=str.casefold, reverse=True), 'Sortering på Hovedkontrakt')
check('main' in renewal.VIEW_COLS, 'Hovedkontrakt kan vælges i kolonnevalget (renewal.VIEW_COLS)')

print('6) Kundekortet pr. hovedkontrakt')
r = kundekort.row_lines(db, '10001')
g = r['groups']
check(r['main'] and [x['no'] for x in g] == ['40012', '40030', '39877', ''], f'Rækkefølge: nyeste øverst, så startdato, Ingen sidst ({[x["no"] for x in g]})')
check(g[0]['newest'] and not any(x['newest'] for x in g[1:]) and r['newest'] == '40012' and r['n_contracts'] == 3, 'Kun 40012 er "nyeste"; 3 hovedkontrakter')
check(g[0]['total'] == 11 and len(g[0]['lines']) == 10 and g[0]['start'] == '2026-04-01', f'40012: 11 linjer, 10 vist ({g[0]["total"]}, {len(g[0]["lines"])})')
check(g[2]['total'] == 3 and g[3]['total'] == 1 and sum(x['total'] for x in g) == r['total'] == 16, 'Gruppernes antal = debitorens linjer i alt')
check(g[0]['open'] == 11 and g[2]['open'] == 3, f'Åbne pr. gruppe (Ikke behandlet + I gang; Tilbud sendt = I gang) ({g[0]["open"]}, {g[2]["open"]})')
check(g[0]['lines'][0]['main_expiry'] and g[1]['status'] == 'Låst' and not g[1]['open_contract'], 'Udløb i Navision pr. linje og Ændringsstatus for en låst kontrakt')
n_db = q("SELECT COUNT(*) FROM renewal_rows WHERE src='cisco' AND minor=0 AND deb_no='10001' AND hk='40012'")[0][0]
check(n_db == g[0]['total'], 'Gruppens antal = linjerne med samme debitor og hovedkontrakt i overblikket')
r2 = kundekort.row_lines(db, '10002')
check([x['no'] for x in r2['groups']] == ['040099', '40020'] and r2['groups'][1]['conflict'] and r2['newest'] == '040099',
      'Debitor 10002: 040099 er nyeste; 40020 med modstrid vises med forklaring')
r3 = kundekort.row_lines(db, '10003')
check(r3['groups'][0]['no'] == '40051' and r3['groups'][-1]['no'] == '' and r3['groups'][-1]['total'] == 2,
      f'Debitor 10003: 40051 øverst; Ingen hovedkontrakt = tommarkøren og opdelingen (linjen uden QS har ingen debitor) ({[x["no"] for x in r3["groups"]]})')
lc = kundekort.list_cards(db, q='40050')
check([x['key'] for x in lc['cards']] == ['10003'], f'Søgning på kontraktnummeret giver koncernen ({[x["key"] for x in lc["cards"]]})')
lc = kundekort.list_cards(db, q='99999')
check(not lc['cards'], 'Et ukendt nummer giver ingen kort')
with sqlite3.connect(db) as c:   # læg 10002 under 10001 -> søgningen giver koncernen og "Fundet: debitor 10002"
    kundekort.setup(c)
kundekort.act(db, {'action': 'under', 'debitor': '10002', 'target': '10001'}, 'Anna')
renewal.rebuild(db)
lc = kundekort.list_cards(db, q='040099')
check([x['key'] for x in lc['cards']] == ['10001'] and (lc['cards'][0]['found'] or {}).get('no') == '10002',
      f'Underdebitor: koncernen med "Fundet: debitor 10002" ({lc["cards"][0].get("found") if lc["cards"] else None})')

print('7) QS-listen')
qs._LIST.update(stamp=None)
L_ = qs.list_lines(db, {'q': '40012'})
check(L_['total'] == 11, f'Søgning på kontraktnummeret i QS-listen ({L_["total"]})')
L_ = qs.list_lines(db, {'cf': json.dumps({'main_no': {'in': ['040099']}})})
check(L_['total'] == 1 and L_['rows'][0]['main_no'] == '040099' and L_['rows'][0]['main_billto'] == '010002', 'Kolonnefilter og kolonner i QS-listen')
row = [x for x in qs.list_lines(db, {'q': '295401'})['rows']][0]
check(row['main_start'] == '2026-04-01' and row['main_status'] == 'Åben', f'Startdatoen vises som dato ({row["main_start"]})')
check(all(k in qs.VIEW_COLS for k in qs.MAIN_FIELDS), 'Alle fem felter kan vælges i QS-listen')

print()
if fails:
    print(f'{len(fails)} FEJL'); sys.exit(1)
print('ALLE #295 B1-TESTS OK')
