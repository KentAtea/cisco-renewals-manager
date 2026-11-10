"""#229 (v1.52.0) med #295 (v1.58.0, E3): serviceansvarlig sat manuelt for en kunde i Fornyelsesoverblikket.

#295: kunden er nu koncernen (den øverste Navision-debitor). Kontiene uden QS-linje placeres på debitoren i fanen Uden debitor
(E7) i stedet for #228's navnekobling. "Hele koncernen" afløser kortreglen; kontoreglen (valg A) er uændret. En kontoregel
under en koncern uden egen regel vises og fjernes med "Brug automatisk" (AFL-247-2); koncernens regel vinder over den.

Ejerens beslutninger (issue #229): 7 (regel for kunden, øverst i rækkefølgen, "Brug automatisk ansvarlig"), 8 (Se og rette,
log) og valg A 04-11-2026 (usikkert kundematch -> kun den ene Cisco-konto). Designspec issuecomment-6639214565.
Kontrollerer: forhåndsvisning = det, der gemmes (også linjer på andre Cisco-konti, minor og licenser), andre kunder urørte
(også med lignende navn), usikker konto, reglen overlever genimport af PMC, QS og Cisco og gælder nye linjer, kortets regel
vinder over kontoens, "Brug automatisk ansvarlig" = forhåndsvisningen, ændret imens (409), status/kommentar/historik uændret,
aktivitetslog, kun tilføjelse. Uden server. Kun opdigtede data (TESTKUNDE …, Anna, Bo, Carl, Dorthe).
Kør fra repo-roden: python tests/serviceansvarlig_229_test.py"""
import os, sys, io, sqlite3, datetime, json
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import fixed_today
T = fixed_today.install('2026-11-16')
import openpyxl, xlsxwriter
import app, ccwr_lines, pmc, renewal, qs, owner_rules, activity, kundekort

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/serviceansvarlig_229_test.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
MAN = owner_rules.SRC

END = T + datetime.timedelta(days=80)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
ST = datetime.date(2026, 3, 1)
# (instans, serie, GU, konto-ID, kontonavn, ansvarlig i PMC-arket, debitornummer i QS, minor-forælder)
SVC = [
    # Kundekort ALFA (debitor 22901): konto 7001 (QS-match), 7002 (samme debitor i QS, anden konto) og 7003 (præcis Debitor Navn)
    ('229001', 'FOC2291', '9001', '7001', 'TESTKUNDE ALFA A/S', 'Bo', '22901', ''),
    ('229002', 'FOC2292', '9001', '7001', 'TESTKUNDE ALFA A/S', 'Bo', '', ''),
    ('229003', 'FOC2293', '9001', '7001', 'TESTKUNDE ALFA A/S', 'Anna', '', ''),
    ('229004', 'FOC2294', '9001', '7001', 'TESTKUNDE ALFA A/S', '', '', '229001'),   # minor-linje under 229001
    ('229011', 'FOC22911', '9002', '7002', 'TESTKUNDE ALFA SYD A/S', '', '22901', ''),
    ('229021', 'FOC22921', '9003', '7003', 'TESTKUNDE ALFA A/S', '', '', ''),
    # Usikker konto (intet kundekort) og en anden kunde med lignende navn
    ('229101', 'FOC229101', '9101', '7101', 'TESTKUNDE BETA ApS', 'Anna', '', ''),
    ('229102', 'FOC229102', '9101', '7101', 'TESTKUNDE BETA ApS', '', '', ''),
    ('229111', 'FOC229111', '9102', '7102', 'TESTKUNDE BETA APS DANMARK', 'Bo', '', ''),
    # En helt anden kunde
    ('229201', 'FOC229201', '9201', '7201', 'TESTKUNDE OMEGA A/S', 'Carl', '', ''),
]
LIC = [('229501', 'PAK229501', '9001', '7001', 'TESTKUNDE ALFA A/S', '', '', '')]   # licens på kundekortet ALFA
CARD = '22901'   # #295: koncernen = den øverste debitor


def ccwr(lines, cat, extra=()):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, (inst, ser, gu, ec, ecn, _, _, parent) in enumerate(list(lines) + list(extra)):
        row = {'Product /Offer Name': 'C9300-48P' if cat == 'service' else 'DNA-E-T', 'Subscription ID/Contract Number': '8%07d' % i,
               'Status': 'ACTIVE', 'Start Date': ST.strftime('%d-%b-%Y'), 'End Date': END.strftime('%d-%b-%Y'), 'PAK/Serial Number': ser,
               'Instance Number': inst, 'Service SKU': 'CON-SNT-C9300' if cat == 'service' else '', 'Service Level/Offer Type': 'SNT',
               'End Customer ID': ec, 'End Customer Name': ecn, 'End Customer GU': gu, 'End Customer GU Name': ecn, 'Item Type': 'CHASSIS',
               'Major/Minor': 'Minor' if parent else 'Major', 'Parent Instance Number': parent, 'Quantity': '1'}
        ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), cat + '.xlsx'); ccwr_lines.confirm(db, p['token'], cat + '.xlsx', '', cat)


H = list(qs.HEADERS.values())
def xdate(d): return (d - datetime.date(1899, 12, 30)).days
def qs_import(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Sheet1')
    ws.write_row(0, 0, H)
    for i, (inst, ser, no, name, owner) in enumerate(rows):
        d = {h: '' for h in H}
        d.update({'TableName': 'Service', '[D Item Name]': 'C9300-48P', 'D Service Level': 'SNT', 'Debitor Navn': name,
                  'Debitor Nummer': no, 'Quantity': 1, 'InstansId': inst, 'SerieNummer': ser, '[D Item End Date]': xdate(END),
                  'Service Ansvarlig': owner, 'KAM': '', 'Servicetilstand': 'Tilvalgt'})
        for j, h in enumerate(H):
            v = d.get(h, '')
            if isinstance(v, (int, float)): ws.write_number(1 + i, j, v)
            else: ws.write_string(1 + i, j, str(v))
    wb.close()
    p = qs.preview(db, b.getvalue(), 'qs.xlsx', 'Anna')
    qs.confirm(db, p['token'], 'Anna')


def pmc_import(owner_override=None):
    pmc.save_import(db, 'pmc.xlsx', [
        {'row_number': i + 1, 'customer': ecn, 'product': 'C9300-48P', 'serial': ser, 'instance': inst, 'service': 'SNT',
         'expiry': END.strftime('%d-%m-%Y'), 'owner': (owner_override or {}).get(inst, own), 'customer_status': '', 'comment': '',
         'opportunity': '', 'selection': 'Tilvalgt', 'offer': ''}
        for i, (inst, ser, gu, ec, ecn, own, _, _) in enumerate(SVC) if own], {}, {})


def place(account, no):
    """#295 (E7): Cisco-kontoens linjer uden QS-debitor placeres på debitoren (teamets valg i fanen Uden debitor)."""
    kundekort.act(db, {'action': 'place_account', 'customer_id': account, 'debitor': no}, 'Anna')


def new_debitor(no, name):
    with sqlite3.connect(db) as c:
        kundekort.setup(c)
        c.execute("INSERT INTO kk_debitors(debitor_no,name,first_seen,updated) VALUES(?,?,?,?)", (no, name, T.isoformat(), T.isoformat()))
        kundekort._bump(c)


def owners():
    with sqlite3.connect(db) as c:
        return {r[0]: (r[1] or '', r[2] or '') for r in c.execute("SELECT instance,owner,owner_src FROM renewal_rows WHERE src='cisco'")}


def snap(sql):
    with sqlite3.connect(db) as c:
        return c.execute(sql).fetchall()


def preview(cid, action='set', owner=''):
    renewal.rebuild(db)
    with sqlite3.connect(db) as c:
        return owner_rules.plan(c, db, {'customer_id': cid, 'action': action, 'owner': owner})


def save(p, actor='Anna'):
    return owner_rules.save(db, {'customer_id': p['accounts'][0]['id'], 'action': p['action'], 'owner': p['owner'], 'key_check': p['key_check']}, actor)


ccwr(SVC, 'service')
ccwr(LIC, 'license')
pmc_import()
qs_import([('229001', 'FOC2291', '22901', 'TESTKUNDE ALFA A/S', ''), ('229011', 'FOC22911', '22901', 'TESTKUNDE ALFA A/S', '')])
place('7001', '22901')
place('7003', '22901')
renewal.rebuild(db, force=True)
O0 = owners()
check(set(O0) >= {i[0] for i in SVC + LIC}, f'Forudsætning: alle opdigtede linjer står i overblikket (mangler {sorted({i[0] for i in SVC + LIC} - set(O0))})')
with sqlite3.connect(db) as c:
    ck = dict(c.execute("SELECT customer_id,COALESCE(card_key,'') FROM renewal_rows WHERE src='cisco' GROUP BY customer_id").fetchall())
check(ck.get('7001') == CARD and ck.get('7002') == CARD and ck.get('7003') == CARD, f'Forudsætning: konto 7001, 7002 og 7003 hører til koncernen 22901 (QS og placering) (fik {ck})')
check(ck.get('7101') == '' and ck.get('7102') == '', 'Forudsætning: BETA-kontiene har ingen debitor')
check(O0['229001'] == ('Bo', 'PMC') and O0['229003'] == ('Anna', 'PMC'), 'Forudsætning: PMC-arkets ansvarlige før rettelsen')

# status og kommentar på en linje, der ændres – må ikke røres
with sqlite3.connect(db) as c:
    rid = c.execute("SELECT rid FROM renewal_rows WHERE instance='229021'").fetchone()[0]
renewal.update(db, {'rids': [rid], 'field': 'comment', 'value': 'Opdigtet note', 'build': renewal.current_build(db)})
renewal.update(db, {'rids': [rid], 'field': 'customer_status', 'value': 'Tilbud sendt', 'build': renewal.current_build(db)})
STATE_SQL = "SELECT instance,customer_status,comment FROM renewal_rows ORDER BY instance"
state0 = snap(STATE_SQL)
edits0 = snap('SELECT * FROM renewal_edits ORDER BY ident')
pmc0 = snap('SELECT id,owner,customer_status,comment FROM pmc_rows ORDER BY id')
hist0 = snap('SELECT COUNT(*) FROM period_history')

print('1) Forhåndsvisning for kundekortet – også andre Cisco-konti, minor og licenser')
P = preview('7003', 'set', 'Carl')
check(P['scope'] == 'koncern' and P['key'] == CARD and not P['unsure'], 'Standard: Hele koncernen (linjen har en debitor)')
check([x['no'] for x in P['debitors']] == ['22901'] and P['n_accounts'] == 3, f'Viser koncernens debitor og 3 Cisco-konti (fik {P["debitors"]}, {P["n_accounts"]})')
alfa = [i for i in O0 if i in {'229001', '229002', '229003', '229004', '229011', '229021', '229501'}]
check(P['total'] == len(alfa) == 7, f'Alle 7 linjer på kortet tælles, også minor og licens (fik {P["total"]})')
check(P['change']['n'] == 7 and P['change']['service'] == 6 and P['change']['license'] == 1, f'7 linjer ændres: 6 service, 1 licens (fik {P["change"]})')
check({x['owner']: x['n'] for x in P['now']} == {'Bo': 2, 'Anna': 1, '': 4} or {x['owner'] for x in P['now']} >= {'Bo', 'Anna'},
      f'"Nu" viser ansvarlige med antal (fik {P["now"]})')
check(P['after'] == [{'owner': 'Carl', 'n': 7, 'src': [MAN]}], 'Bagefter: Carl på alle 7 (sat manuelt)')
check(P['rule'] is None and not P['nothing'], 'Ingen regel endnu; der er noget at gemme')
check(sorted(l['instance'] for l in P['lines']) == sorted(alfa), '"Vis de N linjer" = netop de linjer, der ændres')
check(owners() == O0, 'Forhåndsvisningen skriver intet')
for bad, msg in (({'owner': 'Ukendt Person'}, 'ukendt medarbejder'), ({'customer_id': ''}, 'linje uden Cisco-konto'),
                 ({'customer_id': '9999'}, 'ukendt Cisco-konto'), ({'action': 'slet'}, 'ugyldig handling'), ({'action': 'auto'}, '"Brug automatisk" uden regel')):
    try:
        with sqlite3.connect(db) as c:
            owner_rules.plan(c, db, dict({'customer_id': '7003', 'action': 'set', 'owner': 'Carl'}, **bad)); ok = False
    except ValueError:
        ok = True
    check(ok, 'Afvises: ' + msg)

print('2) Gem for hele kunden')
R = save(P)
O1 = owners()
check(R['changed'] == 7 and R['scope'] == 'koncern', 'Svaret: 7 linjer ændret for hele koncernen')
check(all(O1[i] == ('Carl', MAN) for i in alfa), 'Alle kundens linjer (3 konti, minor, licens) har Carl – sat manuelt')
check(all(O1[i] == O0[i] for i in O0 if i not in alfa), 'Andre kunders linjer er urørte (også BETA og OMEGA)')
check(snap(STATE_SQL) == state0 and snap('SELECT * FROM renewal_edits ORDER BY ident') == edits0, 'Status og kommentar er uændrede')
check(snap('SELECT id,owner,customer_status,comment FROM pmc_rows ORDER BY id') == pmc0, 'PMC-arkets data er uændrede (kilden overskrives ikke)')
check(snap('SELECT COUNT(*) FROM period_history') == hist0, 'Periodehistorikken er uændret')
ev = snap("SELECT action,entity_type,entity_key,field,old_value,new_value,customer,details,actor FROM activity_log WHERE action='owner_rule_set'")
check(len(ev) == 1 and ev[0][2] == 'koncern:' + CARD and ev[0][5] == 'Carl' and 'Bo (' in ev[0][4] and 'Anna (1)' in ev[0][4] and ev[0][8] == 'Anna'
      and json.loads(ev[0][7])['lines'] == 7, f'Aktivitetsloggen: kunde, tidligere og ny ansvarlig, antal linjer, hvem (fik {ev})')
with sqlite3.connect(db) as c:
    check(renewal.search(db, {'limit': 1, 'q': 'TESTKUNDE ALFA'})['total'] >= 1, 'Søgning virker efter gemning')
    check(c.execute("SELECT COUNT(*) FROM renewal_rows WHERE stext LIKE '%carl%' AND instance IN ('229001','229021')").fetchone()[0] == 2,
          'Søgeteksten følger den nye ansvarlige')

print('3) Samme person igen: intet at gemme')
P2 = preview('7001', 'set', 'Carl')
check(P2['nothing'] and P2['change']['n'] == 0 and P2['rule']['owner'] == 'Carl' and P2['rule']['set_by'] == 'Anna', 'Carl er allerede reglen: Gem er grå (nothing)')
try:
    save(P2); ok = False
except ValueError:
    ok = True
check(ok and len(snap("SELECT 1 FROM activity_log WHERE action='owner_rule_set'")) == 1, 'Gem afvises, og intet logges')

print('4) Reglen overlever genimport af PMC, QS og Cisco – og gælder nye linjer')
pmc_import({'229001': 'Dorthe', '229003': 'Dorthe'})
qs_import([('229001', 'FOC2291', '22901', 'TESTKUNDE ALFA A/S', 'Dorthe'), ('229011', 'FOC22911', '22901', 'TESTKUNDE ALFA A/S', 'Dorthe')])
ccwr(SVC, 'service', extra=[('229031', 'FOC22931', '9003', '7003', 'TESTKUNDE ALFA A/S', '', '', '')])   # ny linje på kundens konto
ccwr(LIC, 'license')
renewal.rebuild(db, force=True)
O2 = owners()
check(all(O2[i] == ('Carl', MAN) for i in alfa), 'Efter ny PMC (Dorthe), QS (Dorthe) og CCW-R: stadig Carl på alle kundens linjer')
check(O2.get('229031') == ('Carl', MAN), f'En ny linje ved senere import får reglens ansvarlige (fik {O2.get("229031")})')
check(O2['229101'] == ('Anna', 'PMC') and O2['229201'] == ('Carl', 'PMC'), 'Andre kunder følger fortsat de automatiske regler')
with sqlite3.connect(db) as c:
    auto = dict(c.execute("SELECT instance,owner_auto FROM renewal_rows WHERE instance IN ('229001','229003')").fetchall())
check(auto == {'229001': 'Dorthe', '229003': 'Dorthe'}, f'Den automatiske ansvarlige huskes ved siden af (fik {auto})')

print('5) Usikkert kundematch (valg A): kun den ene Cisco-konto')
PB = preview('7101', 'set', 'Dorthe')
check(PB['scope'] == 'account' and PB['key'] == '7101' and PB['unsure'] and PB['n_accounts'] == 1, 'Kontoen er ikke koblet sikkert: kun konto 7101')
check(PB['total'] == 2 and PB['change']['n'] == 2, f'"Gem for kontoen (2 linjer)" (fik {PB["total"]}/{PB["change"]["n"]})')
save(PB)
O3 = owners()
check(O3['229101'] == ('Dorthe', MAN) and O3['229102'] == ('Dorthe', MAN), 'Kontoens linjer har Dorthe')
check(O3['229111'] == O2['229111'] and O3['229201'] == O2['229201'], 'Konto med lignende navn (BETA APS DANMARK) og andre kunder er urørte')
check(all(O3[i] == ('Carl', MAN) for i in alfa), 'Kundekortets regel er urørt')

print('6) Kontoen placeres senere på en debitor (review AFL-247-2, P1 – stadig gældende)')
new_debitor('23901', 'TESTKUNDE BETA ApS')
place('7101', '23901')      # koncern uden regel: kontoens regel bliver stående (valg A)
renewal.rebuild(db)
O4 = owners()
check(O4['229101'] == ('Dorthe', MAN), 'Koncern uden regel: kontoens regel (Dorthe) bliver stående (valg A)')
P6 = preview('7101', 'set', '')
check(P6['scope'] == 'koncern' and P6['key'] == '23901' and not P6['unsure'], 'Nu rettes for hele koncernen')
check(P6['rule'] is None and P6['account_rules'] == [{'account': '7101', 'owner': 'Dorthe', 'set_by': 'Anna', 'set_at': P6['account_rules'][0]['set_at'], 'active': True}],
      f'Vinduet viser kontoreglen, der stadig gælder (fik {P6.get("account_rules")})')
P6a = preview('7101', 'auto')
check(P6a['after'] == [{'owner': 'Anna', 'n': 2, 'src': ['PMC', 'Samme Cisco-konto']}], f'"Brug automatisk": automatisk ansvarlig igen (fik {P6a["after"]})')
save(P6a)
O5a = owners()
check(O5a['229101'] == ('Anna', 'PMC') and O5a['229102'] == ('Anna', 'Samme Cisco-konto'), f'Kontoreglen er fjernet – automatisk ansvarlig (fik {O5a["229101"]}, {O5a["229102"]})')
check(all(O5a[i] == O4[i] for i in O4 if i not in ('229101', '229102')), 'Øvrige konti er urørte')
check(snap("SELECT COUNT(*) FROM owner_rules WHERE removed_at IS NULL AND scope='account' AND key='7101'") == [(0,)], 'Kontoreglen er markeret fjernet (ikke slettet)')
ev6 = snap("SELECT entity_key,old_value FROM activity_log WHERE action='owner_rule_removed' AND entity_key='koncern:23901'")
check(len(ev6) == 1 and 'Dorthe (sat manuelt for Cisco-konto 7101)' in ev6[0][1], f'Fjernelsen er logget med den tidligere ansvarlige (fik {ev6})')
renewal.rebuild(db, force=True)
check(owners() == O5a, 'Genopbygning: kontoreglen kommer ikke tilbage')
try:
    preview('7101', 'auto'); ok = False
except ValueError:
    ok = True
check(ok, 'Ingen manuel regel tilbage: "Brug automatisk" afvises')

print('6b) Hele koncernen over en kontoregel (E3: Kun debitor -> Hele koncernen -> Cisco-konto)')
save(preview('7102', 'set', 'Erik'))   # konto 7102 uden debitor: kontoregel
check(owners()['229111'] == ('Erik', MAN), 'Konto 7102 uden debitor får kontoreglen Erik')
new_debitor('23902', 'TESTKUNDE BETA APS DANMARK')
place('7102', '23902')
renewal.rebuild(db)
P6b = preview('7102', 'set', 'Erik')
check(P6b['scope'] == 'koncern' and not P6b['nothing'] and P6b['account_rules'][0]['owner'] == 'Erik',
      'Samme person som kontoreglen kan gemmes som koncernens regel')
save(preview('7102', 'set', 'Gustav'))
check(owners()['229111'] == ('Gustav', MAN), 'Koncernens regel (Gustav) vinder over kontoreglen')
check(snap("SELECT COUNT(*) FROM owner_rules WHERE removed_at IS NULL AND scope='account' AND key='7102'") == [(1,)],
      'Kontoreglen bevares – den gælder igen, hvis kontoen mister sin debitor')
P6d = preview('7102', 'auto')
check(P6d['after'] == [{'owner': 'Erik', 'n': 1, 'src': [MAN]}], f'"Brug automatisk" for koncernen: kontoreglen gælder igen, og forhåndsvisningen siger det (fik {P6d["after"]})')
save(P6d)
check(owners()['229111'] == ('Erik', MAN), 'Efter fjernelse: kontoreglen Erik (rækkefølgen E3)')
P6e = preview('7102', 'auto')
check(P6e['account_rules'] and P6e['after'] == [{'owner': 'Bo', 'n': 1, 'src': ['PMC']}], f'Næste "Brug automatisk" fjerner kontoreglen (fik {P6e["after"]})')
save(P6e)
renewal.rebuild(db, force=True)
check(owners()['229111'] == ('Bo', 'PMC') and owners()['229101'] == ('Anna', 'PMC'), 'Også efter genopbygning')

print('7) Ændret imens (409): intet gemmes')
Pa = preview('7001', 'set', 'Bo')
Pb = preview('7001', 'set', 'Anna')
save(Pb)
before = owners()
try:
    save(Pa); ok = False
except owner_rules.Conflict as e:
    ok = e.data.get('owner') == 'Bo' and e.data.get('rule', {}).get('owner') == 'Anna'
check(ok, 'Forældet forhåndsvisning afvises med den nye forhåndsvisning')
check(owners() == before and len(snap("SELECT 1 FROM owner_rules WHERE removed_at IS NULL AND scope='koncern' AND key='22901'")) == 1,
      'Intet er ændret, og der er stadig præcis én gældende regel')

print('8) Brug automatisk ansvarlig = forhåndsvisningen')
PX = preview('7002', 'auto')
expect = {x['owner']: x['n'] for x in PX['after']}
check(PX['rule']['owner'] == 'Anna' and PX['change']['n'] == 8, f'Alle 8 linjer får automatisk ansvarlig (fik {PX["change"]["n"]})')
save(PX)
O5 = owners()
got = {}
for i in alfa + ['229031']:
    got[O5[i][0]] = got.get(O5[i][0], 0) + 1
check(got == expect, f'Resultatet = forhåndsvisningen "Forventet bagefter" (forventet {expect}, fik {got})')
check(O5['229001'] == ('Dorthe', 'QS') and O5['229011'] == ('Dorthe', 'QS'), f'De automatiske kilder gælder igen (QS før PMC) (fik {O5["229001"]}, {O5["229011"]})')
check(all(O5[i][1] != MAN for i in alfa), 'Ingen af kundens linjer står som sat manuelt')
ev2 = snap("SELECT old_value,new_value FROM activity_log WHERE action='owner_rule_removed' AND entity_key='koncern:22901'")
check(len(ev2) == 1 and ev2[0][0] == 'Anna (sat manuelt)', f'Fjernelsen er logget med tidligere og ny ansvarlig (fik {ev2})')
renewal.rebuild(db, force=True)
check(owners() == O5, 'En ombygning giver samme resultat som fjernelsen')

print('9) Kun tilføjelse')
rules = snap('SELECT scope,key,owner,removed_at IS NOT NULL FROM owner_rules ORDER BY id')
check(len(rules) == 5 and sum(r[3] for r in rules) == 5, f'Ændrede og fjernede regler bevares som historik (fik {rules})')
try:
    with sqlite3.connect(db) as c: c.execute('DELETE FROM owner_rules')
    ok = False
except sqlite3.DatabaseError:
    ok = True
check(ok, 'Reglerne kan ikke slettes')

print('10) En ombygning, der kører imens, lægger reglen på bagefter (renewal._reapply)')
save(preview('7201', 'set', 'Anna'))
with sqlite3.connect(db) as c:
    c.execute("UPDATE renewal_rows SET owner='Carl',owner_src='PMC',owner_base='Carl',owner_base_src='PMC' WHERE customer_id='7201'")  # gammel liste
    owner_rules.apply_table(c)
check(owners()['229201'] == ('Anna', MAN), 'apply_table lægger reglen på det nuværende overblik')
with sqlite3.connect(db) as c:
    check(c.execute("SELECT COUNT(*) FROM renewal_dirty WHERE kind='ownerrules'").fetchone()[0] >= 1, 'Gem markerer ombygningen (renewal_dirty)')

print('11) Subscriptions og tidligere perioder røres ikke')
check(snap("SELECT COUNT(*) FROM renewal_rows WHERE src<>'cisco' AND owner_src=?".replace('?', "'" + MAN + "'")) == [(0,)], 'Kun Cisco-linjer får reglen')

print()
print('ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
