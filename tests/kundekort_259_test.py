"""#259 (v1.55.0): Kundekortets navn – Look-Up Customer Name fra QS som visningsnavn.
Kontrollerer kravene 1–7 i issuet (ejerens beslutning 8, 06-11-2026) uden server:
 1. Look-Up Customer Name læses på kolonnenavnet (også i en flyttet kolonne); tommarkører ("-", "N/A") er tomme (#252)
 2. visningsnavn = hoveddebitorens Look-Up Customer Name, når det er udfyldt – ellers Debitor Navn (som #230)
 3. Debitor Navn gemmes som alias (kun tilføjelse)
 4. Look-Up Customer Name er KUN visningsnavn: indgår ikke i Kundematchs forslag, #228's navneregel eller koncernens
    alias-kobling; Debitor Navn indgår som i dag
 5. ændret Look-Up Customer Name ved genimport: kun visningsnavnet ændres og logges – nøgle, kontakter, noter, koblinger og
    ansvarlig-regler (#229) urørte; en tom celle sletter ikke et gemt navn
 6. forhåndsvisningens tal "nyt visningsnavn" = tallet efter gem; aflæsning skriver intet
 7. kort med flere debitorer (hoveddebitorens navn, "Brug som hovednavn"), database fra før feltet, forhåndsvisning fra
    en ældre udgave afvises
Kun opdigtede data (TESTKUNDE …, debitor 20001 …). Kør fra repo-roden: python tests/kundekort_259_test.py"""
import os, sys, io, json, sqlite3, datetime, hashlib
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, renewal, qs, koncern, debitors, owner_rules

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/kundekort_259_test.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db)
app.init()
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
END = T + datetime.timedelta(days=80)

HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
CISCO = [('887001', 'FOCB0001', '901100', 'TESTKUNDE ALFA A/S', '883100', 'TESTKUNDE ALFA A/S')]
def ccwr():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, (inst, ser, gu, gun, ec, ecn) in enumerate(CISCO):
        row = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9%07d' % i, 'Status': 'ACTIVE',
               'End Date': END.strftime('%d-%b-%Y'), 'PAK/Serial Number': ser, 'Instance Number': inst, 'Service SKU': 'CON-SNT-C9300',
               'Service Level/Offer Type': 'SNT', 'End Customer ID': ec, 'End Customer Name': ecn, 'End Customer GU': gu,
               'End Customer GU Name': gun, 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
        ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
ccwr()
renewal.rebuild(db, force=True)

H = list(qs.HEADERS.values())
check('Look-Up Customer Name' in H, 'QS-feltet Look-Up Customer Name findes (læses på kolonnenavnet)')
def xdate(d): return (d - datetime.date(1899, 12, 30)).days
def qrow(inst, ser, debno, name, lookup=''):
    d = {h: '' for h in H}
    d.update({'TableName': 'Service', '[D Item Name]': 'C9300-48P', 'D Service Level': 'SNT', 'Debitor Navn': name, 'Debitor Nummer': debno,
              'Look-Up Customer Name': lookup, 'Quantity': 1, 'InstansId': inst, 'SerieNummer': ser, '[D Item End Date]': xdate(END),
              'Service Ansvarlig': 'Anna', 'KAM': 'Carl', 'Servicetilstand': 'Tilvalgt'})
    return d
def qs_file(rows, order=None):
    cols = order or H
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Sheet1')
    ws.write_row(0, 0, cols)
    for i, r in enumerate(rows):
        for j, h in enumerate(cols):
            v = r.get(h, '')
            if isinstance(v, (int, float)): ws.write_number(1 + i, j, v)
            else: ws.write_string(1 + i, j, str(v))
    wb.close()
    return b.getvalue()
def imp(rows, name='qs.xlsx', order=None):
    p = qs.preview(db, qs_file(rows, order), name, 'Anna')
    r = qs.confirm(db, p['token'], 'Anna')
    return p, r
def q1(sql, *a):
    with sqlite3.connect(db) as c: return c.execute(sql, a).fetchone()
def qa(sql, *a):
    with sqlite3.connect(db) as c: return c.execute(sql, a).fetchall()
def card(key): return koncern.detail(db, key)
def card_of(no): return (q1('SELECT group_key FROM cust_debitors WHERE debitor_no=? AND removed IS NULL', no) or [None])[0]
def alias_names(gk, src=None):
    return sorted(r[0] for r in qa('SELECT alias FROM cust_name_aliases WHERE group_key=? AND removed IS NULL' + (' AND source=?' if src else ''),
                                   *((gk, src) if src else (gk,))))
def dbhash(tables=('cust_debitors', 'cust_name_aliases', 'cust_match_decisions', 'cust_groups', 'customer_contacts', 'activity_log',
                   'owner_rules', 'qs_lines', 'qs_imports', 'kundematch_meta')):
    out = {}
    with sqlite3.connect(db) as c:
        for t in tables:
            try: out[t] = hashlib.sha256(json.dumps(c.execute(f'SELECT * FROM {t} ORDER BY rowid').fetchall(), default=str).encode()).hexdigest()
            except sqlite3.OperationalError: out[t] = None
    return out

# Fil 1 ------------------------------------------------------------------------------------------------------------------
print('1) Første QS-fil: udfyldt, tomt og tommarkør')
F1 = [qrow('887101', 'FOCZ1101', '20001', 'TESTKUNDE OMEGA ApS', 'Omega (visningsnavn)'),
      qrow('887102', 'FOCZ1102', '20001', 'TESTKUNDE OMEGA ApS', 'Omega (visningsnavn)'),
      qrow('887103', 'FOCZ1103', '20002', 'TESTKUNDE SIGMA ApS', ''),       # tom celle -> Debitor Navn
      qrow('887104', 'FOCZ1104', '20003', 'TESTKUNDE KAPPA ApS', '-'),      # tommarkør -> Debitor Navn
      qrow('887105', 'FOCZ1105', '20004', 'TESTKUNDE LAMBDA ApS', 'N/A'),   # tommarkør -> Debitor Navn
      qrow('887106', 'FOCZ1106', '20005', 'TESTKUNDE MY ApS', 'TESTKUNDE MY ApS')]   # samme navn -> intet ekstra alias
# Kolonnen flyttes til en anden plads – den læses på navnet, ikke på kolonnebogstavet
order = [h for h in H if h != 'Look-Up Customer Name']
order.insert(2, 'Look-Up Customer Name')
pre = dbhash()
p1 = qs.preview(db, qs_file(F1, order), 'qs1.xlsx', 'Anna')
check(dbhash() == pre, 'Forhåndsvisningen skriver intet i kundekort, aliaser, afgørelser, log eller QS-linjer')
r1 = qs.confirm(db, p1['token'], 'Anna')
check(p1['debitors'] == r1['debitors'], f'Forhåndsvisning = gemt ({p1["debitors"]} / {r1["debitors"]})')
check(r1['debitors']['created'] == 5 and r1['debitors']['display'] == 0, 'Fem nye kundekort; nye kort tælles ikke som "nyt visningsnavn"')
g1, g2, g3, g4, g5 = (card_of(n) for n in ('20001', '20002', '20003', '20004', '20005'))
c1 = card(g1)
check(c1['name'] == 'Omega (visningsnavn)', f'Udfyldt Look-Up Customer Name er kortets visningsnavn ({c1["name"]})')
check(c1['kundematch']['name_source'] == 'lookup', 'Kortet viser, at navnet er Look-Up Customer Name fra QS')
check(card(g2)['name'] == 'TESTKUNDE SIGMA ApS', 'Tom celle: Debitor Navn er visningsnavnet (som #230)')
check(card(g3)['name'] == 'TESTKUNDE KAPPA ApS' and card(g4)['name'] == 'TESTKUNDE LAMBDA ApS', 'Tommarkør "-" og "N/A": Debitor Navn er visningsnavnet (#252)')
check(card(g2)['kundematch']['name_source'] == 'debitor', 'Uden Look-Up Customer Name er kilden Debitor Navn')
check(q1('SELECT lookup_name FROM cust_debitors WHERE debitor_no=?', '20003')[0] == '', 'Tommarkøren gemmes ikke som navn')
check(alias_names(g1, 'debitor') == ['TESTKUNDE OMEGA ApS'], 'Debitor Navn er gemt som alias på kortet (krav 3)')
al1 = {a['name']: a for a in c1['kundematch']['aliases']}
check('TESTKUNDE OMEGA ApS' in al1 and al1['TESTKUNDE OMEGA ApS']['label'] == 'Debitor Navn (QS)' and not al1['TESTKUNDE OMEGA ApS']['removable'],
      'Kortet viser Debitor Navn som alias "Debitor Navn (QS)" (kan ikke fjernes)')
check(alias_names(g5) == [] and card(g5)['name'] == 'TESTKUNDE MY ApS', 'Samme navn i begge felter: intet ekstra alias')
check(q1("SELECT name FROM cust_groups WHERE key=?", g1)[0] == 'TESTKUNDE OMEGA ApS', 'Kortets gemte navn (cust_groups) er Debitor Navn – uændret regel')
lst = {x['key']: x['name'] for x in koncern.list_groups(db)['groups']}
check(lst.get(g1) == 'Omega (visningsnavn)', 'Kundelisten viser visningsnavnet')
check(any(x['key'] == g1 for x in koncern.list_groups(db, 'visningsnavn')['groups']), 'Søgning i Kundekartoteket finder visningsnavnet')
check(any(x['key'] == g1 for x in koncern.list_groups(db, 'testkunde omega')['groups']), 'Søgning finder fortsat Debitor Navn')

# Aflæsning skriver intet -------------------------------------------------------------------------------------------------
print('2) Aflæsning skriver intet')
pre = dbhash()
card(g1); koncern.list_groups(db); debitors.report(db, 'pending', '', 0, 100); debitors.report(db, 'done', '', 0, 100)
with sqlite3.connect(db) as c:
    debitors.preview_counts(c, db, [])
check(dbhash() == pre, 'Kundekort, Kundematch og forhåndsvisningens beregning skriver intet')

# Krav 4: kun visningsnavn ------------------------------------------------------------------------------------------------
print('3) Look-Up Customer Name kobler aldrig (krav 4)')
with sqlite3.connect(db) as c:
    m = debitors.account_cards(c, [{'src': 'cisco', 'customer_id': 'X1', 'customer': 'Omega (visningsnavn)'},
                                   {'src': 'cisco', 'customer_id': 'X2', 'customer': 'TESTKUNDE OMEGA ApS'}])
check('X1' not in m, '#228: en Cisco-konto med Look-Up Customer Name som navn kobles ikke til kortet')
check(m.get('X2') == g1, '#228: en Cisco-konto med Debitor Navn (nu alias) kobles som før')
kd = koncern._build(db)
cards = debitors.Cards(kd, *debitors.load_cards(sqlite3.connect(db)))
check(not cards.similar('Omega (visningsnavn)'), 'Kundematch: Look-Up Customer Name giver intet forslag')
check(any(k == g1 for k, _ in cards.similar('TESTKUNDE OMEGA ApS')), 'Kundematch: Debitor Navn giver forslag som før')
check(g1 not in {gk for n, l in kd['links'].items() for gk in [l['group']] if n.casefold() == 'omega (visningsnavn)'},
      'Koncernens navnekobling bruger ikke Look-Up Customer Name')

# Ansvarlig-regel, kontakt og note på kortet før genimport (krav 5) --------------------------------------------------------
koncern.save_group(db, {'key': g1, 'owner': 'Bo', 'notes': 'Opdigtet note til test'})
koncern.save_contact(db, {'group_key': g1, 'name': 'Anna Testkontakt', 'email': 'anna@example.com'})
with sqlite3.connect(db) as c:
    owner_rules.setup(c)
    c.execute("INSERT INTO owner_rules(scope,key,owner,name,set_at,set_by) VALUES('card',?,?,?,?,?)", (g1, 'Bo', 'TESTKUNDE OMEGA ApS', T.isoformat(), 'Anna'))
before_card = (q1('SELECT key,name,owner,notes,manual FROM cust_groups WHERE key=?', g1),
               qa('SELECT * FROM customer_contacts WHERE group_key=?', g1), qa('SELECT * FROM owner_rules ORDER BY rowid'),
               qa('SELECT id,debitor_no,group_key,qs_name,is_primary FROM cust_debitors ORDER BY id'))

# Fil 2: ændret navn ved genimport ----------------------------------------------------------------------------------------
print('4) Genimport: ændret, nyt og tomt Look-Up Customer Name')
F2 = [qrow('887101', 'FOCZ1101', '20001', 'TESTKUNDE OMEGA ApS', 'Omega Gruppen'),
      qrow('887102', 'FOCZ1102', '20001', 'TESTKUNDE OMEGA ApS', 'Omega Gruppen'),
      qrow('887103', 'FOCZ1103', '20002', 'TESTKUNDE SIGMA ApS', 'Sigma Holding'),   # nyt
      qrow('887104', 'FOCZ1104', '20003', 'TESTKUNDE KAPPA ApS', ''),
      qrow('887105', 'FOCZ1105', '20004', 'TESTKUNDE LAMBDA ApS', '–'),
      qrow('887106', 'FOCZ1106', '20005', 'TESTKUNDE MY ApS', 'TESTKUNDE MY ApS')]
log0 = q1('SELECT MAX(id) FROM activity_log')[0]
p2, r2 = imp(F2, 'qs2.xlsx')
check(p2['debitors'] == r2['debitors'] and r2['debitors']['display'] == 2,
      f'Forhåndsvisning = gemt: 2 kort får nyt visningsnavn ({p2["debitors"]} / {r2["debitors"]})')
check(card(g1)['name'] == 'Omega Gruppen' and card(g2)['name'] == 'Sigma Holding', 'Visningsnavnene er skiftet')
after_card = (q1('SELECT key,name,owner,notes,manual FROM cust_groups WHERE key=?', g1),
              qa('SELECT * FROM customer_contacts WHERE group_key=?', g1), qa('SELECT * FROM owner_rules ORDER BY rowid'),
              qa('SELECT id,debitor_no,group_key,qs_name,is_primary FROM cust_debitors ORDER BY id'))
check(after_card == before_card, 'Kortets nøgle, gemte navn, ansvarlig, noter, kontakter, ansvarlig-regler og debitorkoblinger er uændrede')
logs = qa("SELECT entity_key,field,old_value,new_value FROM activity_log WHERE id>? AND action='debitor_display_renamed' ORDER BY id", log0)
check(sorted((l[0], l[2] or '', l[3]) for l in logs) == sorted([(g1, 'Omega (visningsnavn)', 'Omega Gruppen'), (g2, '', 'Sigma Holding')]),
      f'Hvert nyt Look-Up Customer Name er logget med gammelt og nyt navn ({logs})')
check(all(l[1] == 'Look-Up Customer Name' for l in logs), 'Hændelsen nævner feltet Look-Up Customer Name')
check(not qa("SELECT 1 FROM activity_log WHERE id>? AND action='debitor_renamed'", log0), 'Intet Debitor Navn er skiftet')
check('Omega (visningsnavn)' not in alias_names(g1) and 'Omega Gruppen' not in alias_names(g1),
      'Look-Up Customer Name (gammelt og nyt) er aldrig et alias (krav 4)')
check(alias_names(g2, 'debitor') == ['TESTKUNDE SIGMA ApS'], 'Debitor Navn er gemt som alias, da kortet fik et visningsnavn')
check(card(g1)['kundematch']['rename'] is None, 'Ingen navneskift-boks for et nyt visningsnavn (kun visningsnavnet ændres)')

print('5) Tom celle sletter ikke et gemt navn')
F3 = [dict(r, **{'Look-Up Customer Name': ''}) for r in F2]
p3, r3 = imp(F3, 'qs3.xlsx')
check(p3['debitors'] == r3['debitors'] and r3['debitors']['display'] == 0, f'Ingen nye visningsnavne ({r3["debitors"]})')
check(card(g1)['name'] == 'Omega Gruppen' and card(g2)['name'] == 'Sigma Holding', 'Tom celle og tommarkør beholder det gemte visningsnavn')

print('6) Nyt Debitor Navn på et kort, der vises med Look-Up Customer Name')
F4 = [dict(r, **{'Debitor Navn': 'TESTKUNDE OMEGA A/S'}) if r['Debitor Nummer'] == '20001' else r for r in F3]
log0 = q1('SELECT MAX(id) FROM activity_log')[0]
p4, r4 = imp(F4, 'qs4.xlsx')
check(p4['debitors'] == r4['debitors'] and r4['debitors']['renamed'] == 1 and r4['debitors']['display'] == 0,
      f'Debitor Navn skiftet (1), visningsnavnet uændret (0) ({r4["debitors"]})')
check(card(g1)['name'] == 'Omega Gruppen', 'Visningsnavnet er stadig Look-Up Customer Name')
check({'TESTKUNDE OMEGA ApS', 'TESTKUNDE OMEGA A/S'} <= set(alias_names(g1)), 'Både det gamle og det nye Debitor Navn står som aliaser')
check('TESTKUNDE OMEGA ApS' in alias_names(g1, 'previous'), 'Det gamle Debitor Navn er "Tidligere hovednavn" som i #230 (bruges af navnereglerne)')
check(card(g1)['kundematch']['rename'] is None, 'Ingen boks "Kunden hed før …" – kortets viste navn er ikke skiftet')
with sqlite3.connect(db) as c:
    m = debitors.account_cards(c, [{'src': 'cisco', 'customer_id': 'X3', 'customer': 'TESTKUNDE OMEGA ApS'},
                                   {'src': 'cisco', 'customer_id': 'X4', 'customer': 'TESTKUNDE OMEGA A/S'}])
check(m.get('X3') == g1 and m.get('X4') == g1, '#228: gammelt og nyt Debitor Navn kobler som før')

print('7) Kort med flere debitorer')
F5 = F4 + [qrow('887107', 'FOCZ1107', '20009', 'TESTKUNDE OMEGA A/S', 'Omega Nord (visningsnavn)')]   # præcis kortets navn -> kø
p5, r5 = imp(F5, 'qs5.xlsx')
it = next((x for x in debitors.report(db, 'pending', '', 0, 100)['rows'] if x['key'] == 'D:20009'), None)
check(it is not None and it['kind'] == 'like1' and any(x['key'] == g1 for x in it['candidates']),
      'Ny debitor med kortets Debitor Navn står i Kundematch med kortet som forslag')
check(it and next(x for x in it['candidates'] if x['key'] == g1)['name'] == 'Omega Gruppen', 'Kundematch viser kortets visningsnavn')
debitors.decide(db, {'action': 'link', 'key': 'D:20009', 'kind': 'like1', 'group_key': g1}, 'Anna')
check(card_of('20009') == g1 and card(g1)['name'] == 'Omega Gruppen', 'Knyttet: hoveddebitorens Look-Up Customer Name er stadig visningsnavnet')
check(q1('SELECT lookup_name FROM cust_debitors WHERE debitor_no=? AND removed IS NULL', '20009')[0] == 'Omega Nord (visningsnavn)',
      'Den knyttede debitors Look-Up Customer Name er gemt')
debitors.card_action(db, {'action': 'primary', 'group_key': g1, 'debitor_no': '20009'}, 'Anna')
check(card(g1)['name'] == 'Omega Nord (visningsnavn)', '"Brug som hovednavn": den nye hoveddebitors Look-Up Customer Name vises')
debitors.card_action(db, {'action': 'primary', 'group_key': g1, 'debitor_no': '20001'}, 'Anna')
check(card(g1)['name'] == 'Omega Gruppen', 'Tilbage til første hoveddebitor')
p6, r6 = imp(F5, 'qs6.xlsx')
check(p6['debitors'] == r6['debitors'] and r6['debitors']['display'] == 0, 'Gentagen import af samme fil: 0 nye visningsnavne')

print('8) Flere forskellige Look-Up Customer Name på samme debitor i samme fil')
F7 = [dict(r, **{'Look-Up Customer Name': 'Sigma A'}) if r['InstansId'] == '887103' else r for r in F5] + \
     [qrow('887108', 'FOCZ1108', '20002', 'TESTKUNDE SIGMA ApS', 'Sigma B')]
p7, r7 = imp(F7, 'qs7.xlsx')
check(p7['debitors'] == r7['debitors'] and r7['debitors']['display'] == 0 and card(g2)['name'] == 'Sigma Holding',
      'Ikke entydigt: det gemte visningsnavn beholdes (intet gættes)')

print('8b) Tom celle i den nye fil: kun filens egne navne tæller (review af PR #277, AFL-277-2 og Codex P1)')
def rho(inst, lookup): return qrow(inst, 'FOCZ' + inst[-4:], '20020', 'TESTKUNDE RHO ApS', lookup)
pa, ra = imp([rho('887201', 'Rho Gammel'), rho('887202', 'Rho Gammel')], 'qs_rho1.xlsx')
g9 = card_of('20020')
check(card(g9)['name'] == 'Rho Gammel', 'Udgangspunkt: to QS-linjer med samme Look-Up Customer Name')
pb, rb = imp([rho('887201', ''), rho('887202', 'Rho Ny')], 'qs_rho2.xlsx')
check(pb['debitors'] == rb['debitors'] and rb['debitors']['display'] == 1 and card(g9)['name'] == 'Rho Ny',
      f'Tom celle på den ene linje + nyt navn på den anden: nyt visningsnavn i forhåndsvisning og gem ({pb["debitors"]} / {rb["debitors"]})')
check(q1("SELECT lookup_customer FROM qs_lines WHERE instance=?", '887201')[0] == 'Rho Gammel', 'QS-linjen bevarer sit gamle navn ved tom celle (uændret QS-regel)')
pc, rc = imp([rho('887201', '')], 'qs_rho3.xlsx')   # kun linjen med det bevarede gamle navn, og cellen er tom
check(pc['debitors'] == rc['debitors'] and rc['debitors']['display'] == 0 and card(g9)['name'] == 'Rho Ny',
      f'Kun tom celle: visningsnavnet går ikke tilbage til det gamle navn ({rc["debitors"]})')
pd, rd = imp([rho('887201', 'Rho X'), rho('887202', 'Rho Y')], 'qs_rho4.xlsx')
check(pd['debitors'] == rd['debitors'] and rd['debitors']['display'] == 0 and card(g9)['name'] == 'Rho Ny',
      f'To forskellige udfyldte navne i filen: intet ændres ({rd["debitors"]})')
pe, re_ = imp([rho('887201', '-'), rho('887202', 'N/A')], 'qs_rho5.xlsx')
check(pe['debitors'] == re_['debitors'] and re_['debitors']['display'] == 0 and card(g9)['name'] == 'Rho Ny',
      'Kun tommarkører i filen: intet ændres')

print('8c) Konfliktgruppe i filen: også rækker, der ikke gemmes, tæller i entydigheden (review af PR #277, AFL-277-4)')
def tau(inst, lookup, owner='Anna'): return dict(qrow(inst, 'FOCZ' + inst[-4:], '20030', 'TESTKUNDE TAU ApS', lookup), **{'Service Ansvarlig': owner})
imp([tau('887301', 'Tau Gammel')], 'qs_tau1.xlsx')
g10 = card_of('20030')
check(card(g10)['name'] == 'Tau Gammel', 'Udgangspunkt: kortet vises med "Tau Gammel"')
# 887302 står to gange med forskellig serviceansvarlig -> konfliktgruppe (gemmes ikke); den har et andet Look-Up-navn
F_tau = [tau('887301', 'Tau Ny'), tau('887302', 'Tau Anden', 'Anna'), tau('887302', 'Tau Anden', 'Bo')]
ptau = qs.preview(db, qs_file(F_tau), 'qs_tau2.xlsx', 'Anna')
check(any(g['kind'] == 'conflict' for g in qs.groups(qs.parse(qs_file(F_tau))[0])), 'Testfilen har en konfliktgruppe for samme debitor')
rtau = qs.confirm(db, ptau['token'], 'Anna')
check(ptau['debitors'] == rtau['debitors'] and rtau['debitors']['display'] == 0 and card(g10)['name'] == 'Tau Gammel',
      f'Gyldig række "Tau Ny" + konfliktgruppe "Tau Anden": intet ændres – forhåndsvisning = gem ({ptau["debitors"]} / {rtau["debitors"]})')
check(not q1("SELECT 1 FROM qs_lines WHERE instance='887302'"), 'Konfliktgruppen er ikke gemt (uændret #253-regel)')
pt3, rt3 = imp([tau('887301', 'Tau Ny'), tau('887302', 'Tau Ny', 'Anna'), tau('887302', 'Tau Ny', 'Bo')], 'qs_tau3.xlsx')
check(pt3['debitors'] == rt3['debitors'] and rt3['debitors']['display'] == 1 and card(g10)['name'] == 'Tau Ny',
      f'Samme navn i den gyldige række og konfliktgruppen: navnet skiftes ({rt3["debitors"]})')

print('9) Database fra før feltet og forhåndsvisning fra en ældre udgave')
old = os.path.abspath('tdb/kundekort_259_old.db')
if os.path.exists(old): os.remove(old)
with sqlite3.connect(old) as c:
    c.execute("CREATE TABLE cust_debitors (id INTEGER PRIMARY KEY, debitor_no TEXT NOT NULL, group_key TEXT NOT NULL, qs_name TEXT NOT NULL DEFAULT '', "
              "is_primary INTEGER NOT NULL DEFAULT 0, source TEXT NOT NULL DEFAULT '', added TEXT, actor TEXT NOT NULL DEFAULT '', removed TEXT, "
              "removed_by TEXT NOT NULL DEFAULT '', removed_reason TEXT NOT NULL DEFAULT '')")
    c.execute("INSERT INTO cust_debitors(debitor_no,group_key,qs_name,is_primary) VALUES('30001','MAN:1','TESTKUNDE GAMMEL ApS',1)")
    debs, _ = debitors.load_cards(c)
    check(debs['MAN:1'][0]['lookup'] == '' and debitors.display_name(debs['MAN:1']) == 'TESTKUNDE GAMMEL ApS',
          'Uden kolonnen (før opstart): kortet læses med Debitor Navn, intet skrives')
    check('lookup_name' not in {r[1] for r in c.execute('PRAGMA table_info(cust_debitors)')}, 'Aflæsningen tilføjede ikke kolonnen')
    debitors.setup(c)
    check('lookup_name' in {r[1] for r in c.execute('PRAGMA table_info(cust_debitors)')} and
          c.execute('SELECT qs_name FROM cust_debitors').fetchone()[0] == 'TESTKUNDE GAMMEL ApS', 'Opstart tilføjer kolonnen uden at ændre data')
check(int(qs.CALC.rsplit('-', 1)[1]) >= 5, f'Beregningsmarkøren er qs-groups-5 eller nyere (v1.55.2, #253; #257: -6) ({qs.CALC})')
# En forhåndsvisning fra før #259 (qs-groups-2) og fra før rettelsen af konfliktgrupperne (qs-groups-3, f45a37f) må ikke gemmes:
# tallet "nyt visningsnavn" kan være regnet med en anden regel. Afvises uden at skrive noget.
for old in ('qs-groups-2', 'qs-groups-3', 'qs-groups-4'):
    p8 = qs.preview(db, qs_file(F_tau), f'qs8_{old}.xlsx', 'Anna')
    with sqlite3.connect(db) as c:
        pl = json.loads(c.execute('SELECT payload FROM qs_stage WHERE token=?', (p8['token'],)).fetchone()[0])
        pl['calc'] = old
        c.execute('UPDATE qs_stage SET payload=? WHERE token=?', (json.dumps(pl), p8['token']))
    pre = dbhash()
    try:
        qs.confirm(db, p8['token'], 'Anna'); ok = False
    except qs.Stale:
        ok = True
    check(ok and dbhash() == pre, f'En forhåndsvisning med {old} afvises ved Gem, og intet skrives (kundekort, aliaser, log, QS-linjer)')

print()
print('ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
