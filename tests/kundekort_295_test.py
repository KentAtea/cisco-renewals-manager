"""#295 (v1.58.0, PR A1): kundekort på Navision-debitorer – model, import, handlinger, ansvarlig, Subscriptions og opgradering.

Ejerens krav 1–30 og beslutningerne E1–E9 (10-11-2026), designet (spec + tillæg 1–3). Afløser testene for #228 (samme kunde på
tværs af Cisco-konti), #230/#270 (Kundematch) og #259 (kundekortets navn), hvis regler er afløst af #295.
Dækker:
 1. Import: hvert debitornummer sit eget kort; ingen sammenlægning/flytning; KoncernRelation/Spærret/Look-Up registreres;
    forhåndsvisningens tal = tallene efter gem; uden Navision-kolonnerne virker alt (krav 24).
 2. Forslag: Navisions koncernrelation, samme Look-Up Customer Name, mulig dublet; fejl i koncernrelationen giver intet forslag;
    Spærret ændrer intet; et forslag ændrer intet, før det vælges; afvist forslag kommer ikke igen efter ny import.
 3. Rækkefølgen for ansvarlig (E5): samme Cisco-konto, samme debitor, samme Navision-koncern, uafgjort springer trin 6 over,
    Kundekartotek = den øverste debitors ansvarlige, Ciscos GU bruges ikke.
 4. Handlinger: Læg under (to niveauer), Læg sammen, Del op, Løsn, Flyt, Læg alle under (kun Navision, fejl-debitorer udelades),
    fortryd (afvist, hvis den ville give en ring eller tre niveauer – review AFL-298-2), afvis/fortryd afvisning – én hændelse pr. debitor, intet slettes, "n linjer får en anden ansvarlig" = de linjer,
    der faktisk skifter.
 5. #229 (E3): Kun debitor -> Hele koncernen -> Cisco-konto; ny regel via forhåndsvisning/gem; Løsn ændrer ansvarlig med det
    viste antal.
 6. Linjer uden debitor (E7): kontoens placering gælder nye linjer; QS vinder for den enkelte linje; debitor uden linjer bliver.
 7. Subscriptions (E4): entydig konto, spredt konto, konto uden linjer med debitor, placér/knyt/fortryd, ingen aftale to gange.
 8. Opgraderingen (E2/E3, krav 21–22): gamle kort med debitornumre -> hoveddebitoren; kortregel -> Hele koncernen; øvrige
    kortregler ophører uden sletning; #228-kontoafgørelse -> placering; anden opstart ændrer intet; status, kommentarer,
    bookinger og periodehistorik er uændrede.
Uden server. Kun opdigtede data (TESTKUNDE …, debitor 100xx/200xx, Anna, Bo, Carl …). Fast dato.
Kør fra repo-roden: python tests/kundekort_295_test.py"""
import os, sys, io, json, sqlite3, datetime
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import fixed_today
T = fixed_today.install('2026-11-16')
import openpyxl, xlsxwriter
import app, ccwr_lines, renewal, qs, kundekort, owner_rules, activity, subscriptions, flere_ansvarlige

os.makedirs('tdb', exist_ok=True)
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

END = T + datetime.timedelta(days=80)
S_OLD, S_NEW = datetime.date(2026, 3, 1), datetime.date(2026, 9, 1)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
SHDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_subscriptions.xlsx', read_only=True).active.iter_rows(values_only=True)
                        if r and 'Product /Offer Name' in r) if h]
H_ALL = list(qs.HEADERS.values())
H_OLD = [h for h in H_ALL if h not in ('KoncernRelation', 'Spærret')]   # en QS-fil uden de nye Navision-kolonner


def fresh(name):
    db = os.path.abspath(f'tdb/{name}.db')
    for x in (db, db + '-wal', db + '-shm', db + '-journal'):
        if os.path.exists(x): os.remove(x)
    app.DB = Path(db)
    app.init()
    return db


def ccwr(db, lines):
    """lines: (instans, konto-ID, kontonavn, GU, startdato)"""
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, (inst, ec, ecn, gu, st) in enumerate(lines):
        row = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9%07d' % int(inst), 'Status': 'ACTIVE',
               'Start Date': st.strftime('%d-%b-%Y'), 'End Date': END.strftime('%d-%b-%Y'), 'PAK/Serial Number': 'FOC' + inst,
               'Instance Number': inst, 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': ec,
               'End Customer Name': ecn, 'End Customer GU': gu, 'End Customer GU Name': 'GU ' + gu, 'Item Type': 'CHASSIS',
               'Major/Minor': 'Major', 'Quantity': '1'}
        ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')


def ccwr_subs(db, subs):
    """subs: (Subscription ID, konto-ID, kontonavn)"""
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, SHDR)
    for i, (sid, ec, ecn) in enumerate(subs):
        r = {'Product /Offer Name': 'E3-N-AIR', 'Subscription ID/Contract Number': sid, 'Status': 'ACTIVE', 'Renewal Date': END.strftime('%d-%b-%Y'),
             'End Date': END.strftime('%d-%b-%Y'), 'End Customer ID': ec, 'End Customer Name': ecn, 'Item Type': 'Software', 'Major/Minor': 'Major',
             'Quantity': '1', 'Currency': 'USD'}
        ws.write_row(5 + i, 0, [r.get(h, '') for h in SHDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), 'subs.xlsx'); ccwr_lines.confirm(db, p['token'], 'subs.xlsx', '', 'subscription')


def xdate(d): return (d - datetime.date(1899, 12, 30)).days


def qs_file(rows, headers):
    """rows: (instans, debitornr., debitornavn, Service Ansvarlig, Look-Up, KoncernRelation, Spærret)"""
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Sheet1')
    ws.write_row(0, 0, headers)
    for i, (inst, no, name, owner, look, rel, blocked) in enumerate(rows):
        d = {h: '' for h in headers}
        d.update({'TableName': 'Service', '[D Item Name]': 'C9300-48P', 'D Service Level': 'SNT', 'Debitor Navn': name, 'Debitor Nummer': no,
                  'Quantity': 1, 'InstansId': inst, 'SerieNummer': 'FOC' + inst, '[D Item End Date]': xdate(END), 'Service Ansvarlig': owner,
                  'KAM': '', 'Servicetilstand': 'Tilvalgt', 'Look-Up Customer Name': look, 'KoncernRelation': rel, 'Spærret': blocked})
        for j, h in enumerate(headers):
            v = d.get(h, '')
            if isinstance(v, (int, float)): ws.write_number(1 + i, j, v)
            else: ws.write_string(1 + i, j, str(v))
    wb.close()
    return b.getvalue()


def qs_import(db, rows, headers=H_ALL):
    p = qs.preview(db, qs_file(rows, headers), 'qs.xlsx', 'Anna')
    r = qs.confirm(db, p['token'], 'Anna')
    return p, r


def owners(db):
    renewal.rebuild(db)
    with sqlite3.connect(db) as c:
        return {r[0]: (r[1] or '', r[2] or '', r[3] or '', r[4] or '') for r in c.execute(
            "SELECT instance,owner,owner_src,COALESCE(deb_no,''),COALESCE(card_key,'') FROM renewal_rows WHERE src='cisco'")}


def kk_events(db, action=None):
    with sqlite3.connect(db) as c:
        q = "SELECT action,entity_key FROM activity_log WHERE action LIKE 'kk_%'" + (" AND action=?" if action else '')
        return c.execute(q, (action,) if action else ()).fetchall()


def counts(db, tables):
    with sqlite3.connect(db) as c:
        out = {}
        for t in tables:
            try: out[t] = c.execute(f'SELECT COUNT(*) FROM {t}').fetchone()[0]
            except sqlite3.OperationalError: out[t] = None
        return out


KK_TABLES = ('kk_debitors', 'kk_links', 'kk_rejects', 'kk_acc_places', 'kk_sub_links', 'owner_rules')

print('0) Uafgjort-reglen (kundekort.card_owner – uændret fra #228)')
C = kundekort.card_owner
check(C({'Bo': 2, 'Anna': 1}, {}) == 'Bo', 'Flest linjer vinder')
check(C({'Bo': 2, 'Anna': 2}, {'Anna': '2026-09-01', 'Bo': '2026-03-01'}) == 'Anna', 'Lige mange: seneste startdato vinder')
check(C({'Bo': 2, 'Anna': 2}, {'Anna': '2026-09-01', 'Bo': '2026-09-01'}) is None, 'Lige mange og samme startdato: tom')

db = fresh('kundekort_295_test')
# (instans, konto, kontonavn, GU, start)
LINES = [('295001', '7001', 'TESTKUNDE ALFA HOLDING A/S', '9001', S_OLD), ('295002', '7001', 'TESTKUNDE ALFA HOLDING A/S', '9001', S_OLD),
         ('295003', '7002', 'TESTKUNDE ALFA DANMARK A/S', '9001', S_OLD), ('295004', '7002', 'TESTKUNDE ALFA DANMARK A/S', '9001', S_NEW),
         ('295005', '7003', 'TESTKUNDE ALFA SVERIGE AB', '9001', S_OLD),
         ('295006', '7004', 'TESTKUNDE ALFA UDEN DEBITOR A/S', '9001', S_OLD),           # ingen QS-linje (uden debitor), samme GU
         ('295007', '7005', 'TESTKUNDE EPSILON A/S', '9005', S_OLD), ('295008', '7005', 'TESTKUNDE EPSILON A/S', '9005', S_OLD),
         ('295009', '7006', 'TESTKUNDE ALFA NORGE AS', '9001', S_OLD),
         ('295010', '7007', 'TESTKUNDE BETA A/S', '9007', S_OLD), ('295011', '7008', 'TESTKUNDE BETA A/S', '9007', S_OLD),
         ('295012', '7009', 'TESTKUNDE BETA A/S', '9007', S_OLD),
         ('295013', '7010', 'TESTKUNDE ALFA SVERIGE AB', '9001', S_OLD)]
ccwr(db, LINES)
# (instans, debitor, navn, ansvarlig, Look-Up, KoncernRelation, Spærret)
QS = [('295001', '10001', 'TESTKUNDE ALFA HOLDING A/S', 'Bo', 'ALFA-GRUPPEN', '', ''),
      ('295002', '10001', 'TESTKUNDE ALFA HOLDING A/S', '', 'ALFA-GRUPPEN', '', ''),
      ('295003', '10002', 'TESTKUNDE ALFA DANMARK A/S', '', '', '10001', ''),
      ('295004', '10002', 'TESTKUNDE ALFA DANMARK A/S', 'Carl', '', '10001', ''),
      ('295005', '10003', 'TESTKUNDE ALFA SVERIGE AB', '', '', '10001', ''),
      ('295007', '10021', 'TESTKUNDE EPSILON A/S', '', '', '', 'Alle'),
      ('295009', '10005', 'TESTKUNDE ALFA NORGE AS', '', '', '10001', ''),
      ('295010', '10040', 'TESTKUNDE BETA A/S', 'Anna', 'ALFA-GRUPPEN', '', ''),
      ('295011', '10040', 'TESTKUNDE BETA A/S', 'Bo', 'ALFA-GRUPPEN', '', ''),
      ('295012', '10040', 'TESTKUNDE BETA A/S', '', 'ALFA-GRUPPEN', '', ''),
      ('295013', '10013', 'TESTKUNDE ALFA SVERIGE AB', '', '', '10001', ''),
      # fejl i Navisions koncernrelation (krav 3): 10031 -> 10030 -> 10032 (ingen Cisco-linjer – debitoren findes kun i QS)
      ('295901', '10031', 'TESTKUNDE FEJL A/S', '', '', '10030', ''), ('295902', '10030', 'TESTKUNDE FEJL TOP A/S', '', '', '10032', ''),
      ('295903', '10032', 'TESTKUNDE FEJL TRE A/S', '', '', '', '')]

print('1) Import uden beslutninger (krav 6, 24)')
p0 = qs.preview(db, qs_file(QS[:3], H_OLD), 'qs.xlsx', 'Anna')
check(p0['debitors']['nav_columns'] is False and p0['debitors']['nav_errors'] == 0, 'Fil uden Navision-kolonnerne: kortet virker uden Navision-forslag')
qs.cancel(db, p0['token'])
p1 = qs.preview(db, qs_file(QS, H_ALL), 'qs.xlsx', 'Anna')
pd = p1['debitors']
check(pd['debitors'] == 10 and pd['new'] == 10 and pd['nav_columns'] is True, f'Forhåndsvisning: 10 debitorer i filen, 10 nye (fik {pd})')
check(pd['nav_errors'] == 2, f'Forhåndsvisning: 2 med fejl i Navisions koncernrelation (10031 og 10030) (fik {pd["nav_errors"]})')
r1 = qs.confirm(db, p1['token'], 'Anna')
rd = r1['debitors'] if 'debitors' in r1 else json.loads(sqlite3.connect(db).execute('SELECT counts FROM qs_imports ORDER BY id DESC').fetchone()[0])['debitors']
check({k: rd[k] for k in ('debitors', 'new', 'suggestions_new', 'nav_errors', 'moved')} ==
      {k: pd[k] for k in ('debitors', 'new', 'suggestions_new', 'nav_errors', 'moved')}, f'Tallene i forhåndsvisningen = tallene efter gem ({rd})')
check(counts(db, ['kk_links'])['kk_links'] == 0, 'Importen lægger intet sammen og intet under (ingen koblinger)')
with sqlite3.connect(db) as c:
    st = kundekort.load(c)
    check(len(st.members()) == 10 and all(st.top(n) == n for n in st.reg), 'Hvert debitornummer står på sit eget kundekort')
    check(st.reg['10021']['blocked'] == 'Alle' and st.reg['10002']['koncern_rel'] == '10001' and st.reg['10001']['lookup_name'] == 'ALFA-GRUPPEN',
          'Spærret, KoncernRelation og Look-Up Customer Name er registreret pr. debitor')
    check(set(st.errors) == {'10031', '10030'}, f'Fejl i koncernrelationen: 10031 (kæde) og 10030 (øverste med egen relation) (fik {sorted(st.errors)})')
    sugs = kundekort.suggestions(st)
nav = {(s['subject'], s['target']) for s in sugs if 'nav' in s['sources']}
check(nav == {('10002', '10001'), ('10003', '10001'), ('10005', '10001'), ('10013', '10001')}, f'Navision-forslag: 10002, 10003, 10005 og 10013 under 10001 (fik {sorted(nav)})')
check(not any(s['subject'] in ('10031', '10030') for s in sugs), 'Debitorer med fejl i koncernrelationen får intet forslag')
look = [s for s in sugs if 'lookup' in s['sources']]
check(len(look) == 1 and look[0]['subject'] == '10040' and look[0]['target'] == '10001', f'Samme Look-Up Customer Name: 10040 foreslås samlet med 10001 (fik {look})')
check(r1.get('debitors', rd)['suggestions_new'] == len(sugs), f'"Nye forslag" i importen = forslagene på kortene ({len(sugs)})')
o = owners(db)
check(o['295006'][:2] == ('', ''), f'Ciscos GU bruges ikke til ansvarlig: linje uden debitor under samme GU som Bo/Carl får ingen (fik {o["295006"]})')
check(o['295002'][:2] == ('Bo', 'Samme Cisco-konto'), f'Trin 4: samme Cisco-konto går forud (fik {o["295002"]})')
check(o['295005'][:2] == ('', ''), f'10003 alene: ingen ansvarlig (fik {o["295005"]})')
check(o['295012'][:2] == ('', ''), f'Trin 5 uafgjort (Anna/Bo samme startdato) giver tom (fik {o["295012"]})')
check(o['295003'][2:] == ('10002', '10002') and o['295006'][2] == '', 'Linjens debitor og koncern står i overblikket (uden debitor = tom)')
check(int(qs.CALC.rsplit('-', 1)[1]) >= 8, 'Forhåndsvisningens regnemarkør er talt op (en ældre forhåndsvisning afvises ved Gem)')

print('2) Læg under: to niveauer, ansvarlig på samme Navision-koncern, antal = de linjer, der skifter (E3, E5)')
with sqlite3.connect(db) as c:
    _, pv = kundekort.plan_action(c, {'action': 'under', 'debitor': '10003', 'target': '10001'})
check(pv['owner_change']['n'] == 1 and pv['owner_change']['changes'] == [{'from': '', 'to': 'Bo', 'n': 1}],
      f'Forhåndsvisning: 1 linje får en anden ansvarlig ( -> Bo, samme Navision-koncern; 10002 med Carl ligger ikke i koncernen endnu) (fik {pv["owner_change"]})')
before = owners(db)
res = kundekort.act(db, {'action': 'under', 'debitor': '10003', 'target': '10001', 'check': pv['check']}, 'Bo')
after = owners(db)
changed = [k for k in after if before[k][0] != after[k][0]]
check(changed == ['295005'] and after['295005'][:2] == ('Bo', kundekort.SRC_SAME_KONCERN), f'Efter handlingen: præcis den viste linje skifter (fik {changed}, {after["295005"]})')
check(after['295005'][3] == '10001', 'Linjens koncern er nu 10001')
try:
    kundekort.act(db, {'action': 'under', 'debitor': '10002', 'target': '10003'}, 'Bo'); ok = False
except ValueError as e:
    ok = 'øverste' in str(e)
check(ok, 'Man kan ikke lægge en debitor under en underdebitor (to niveauer, krav 3)')
kundekort.act(db, {'action': 'under', 'debitor': '10040', 'target': '10005'}, 'Bo')    # 10040 lægges under 10005 …
kundekort.act(db, {'action': 'under', 'debitor': '10005', 'target': '10001'}, 'Bo')    # … og 10005 under 10001: 10040 følger med
with sqlite3.connect(db) as c:
    st = kundekort.load(c)
check(st.top('10040') == '10001' and st.links['10040']['target'] == '10001', 'To niveauer: debitoren under 10005 følger med og står direkte under 10001')
o = owners(db)
check(o['295012'][:2] == ('', ''), f'Trin 5 uafgjort springer trin 6 over – også i en koncern med ansvarlige (fik {o["295012"]})')
with sqlite3.connect(db) as c:
    c.execute("INSERT INTO cust_groups(key,name,owner,notes,updated) VALUES('DEB:10001','TESTKUNDE ALFA HOLDING A/S','Dorthe','',?)", (T.isoformat(),))
o = owners(db)
check(o['295012'][:2] == ('Dorthe', 'Kundekartotek'), f'Trin 7: den øverste debitors ansvarlige (Kundekartotek) (fik {o["295012"]})')
check(o['295009'][:2] == ('Bo', kundekort.SRC_SAME_KONCERN), f'10005 (ingen egne ansvarlige) får samme Navision-koncern: Bo står på flest (Bo 2, Anna 1) (fik {o["295009"]})')
kundekort.act(db, {'action': 'under', 'debitor': '10002', 'target': '10001'}, 'Bo')
o = owners(db)
check(o['295009'][:2] == ('Bo', kundekort.SRC_SAME_KONCERN) and o['295003'][:2] == ('Carl', 'Samme Cisco-konto'), 'Lægges 10002 (Carl) ind, regnes koncernens tal om (Bo 2, Anna 1, Carl 1 -> Bo)')
kundekort.act(db, {'action': 'release', 'debitor': '10002'}, 'Bo')

print('3) Læg alle under (E8): kun Navision-forslag, én bekræftelse, Fortryd lægger alle tilbage')
with sqlite3.connect(db) as c:
    _, pa = kundekort.plan_action(c, {'action': 'under_all', 'debitor': '10001'})
subj = sorted(e['debitor'] for e in pa['events'])
check(subj == ['10002', '10013'], f'Kun Navision-forslagene til 10001 tages med (fik {subj})')
n_ev = len(kk_events(db))
ra = kundekort.act(db, {'action': 'under_all', 'debitor': '10001', 'check': pa['check']}, 'Bo')
check(len(kk_events(db, 'kk_under')) >= 5 and len(kk_events(db)) == n_ev + 2, 'Én hændelse pr. debitor i aktivitetsloggen')
with sqlite3.connect(db) as c:
    st = kundekort.load(c)
check(st.top('10002') == '10001' and st.top('10013') == '10001', 'Begge ligger under 10001')
ru = kundekort.act(db, {'action': 'undo', 'op': ra['op']}, 'Bo')
with sqlite3.connect(db) as c:
    st = kundekort.load(c)
check(st.top('10002') == '10002' and st.top('10013') == '10013', 'Fortryd lægger alle tilbage i ét trin')
kundekort.act(db, {'action': 'under_all', 'debitor': '10001'}, 'Bo')

print('4) Mulig dublet, Læg sammen og Del op (krav 12)')
with sqlite3.connect(db) as c:
    st = kundekort.load(c)
    dub = [s for s in kundekort.suggestions(st, kundekort._rejected(c)) if 'dub' in s['sources']]
check(len(dub) == 1 and {dub[0]['subject'], dub[0]['target']} == {'10003', '10013'}, f'10003 og 10013 har samme navn i samme koncern -> forslag Læg sammen (fik {dub})')
rm = kundekort.act(db, {'action': 'merge', 'debitor': '10013', 'target': '10003'}, 'Bo')
with sqlite3.connect(db) as c:
    st = kundekort.load(c)
check(st.head('10013') == '10003' and st.top('10013') == '10001', 'Sammenlagt: 10013 står på 10003s række i samme koncern')
kundekort.act(db, {'action': 'split', 'debitor': '10013'}, 'Bo')
with sqlite3.connect(db) as c:
    st = kundekort.load(c)
check(st.head('10013') == '10013' and st.top('10013') == '10001', 'Del op: 10013 er sin egen række igen i samme koncern')
try:
    kundekort.act(db, {'action': 'merge', 'debitor': '10021', 'target': '10003'}, 'Bo'); ok = False
except ValueError as e:
    ok = 'samme koncern' in str(e)
check(ok, 'Læg sammen kun inden for samme koncern')

print('5) Afvis forslag – kommer ikke igen efter ny import, før afvisningen fortrydes')
with sqlite3.connect(db) as c:
    s = next(x for x in kundekort.suggestions(kundekort.load(c), kundekort._rejected(c)) if 'dub' in x['sources'])
kundekort.act(db, {'action': 'reject', 'key': s['key']}, 'Bo')
qs_import(db, QS)
with sqlite3.connect(db) as c:
    left = [x for x in kundekort.suggestions(kundekort.load(c), kundekort._rejected(c)) if 'dub' in x['sources']]
    rid = c.execute('SELECT id FROM kk_rejects WHERE removed IS NULL').fetchone()[0]
check(left == [], 'Det afviste forslag kommer ikke igen efter ny import')
check(counts(db, ['kk_links'])['kk_links'] > 0 and kundekort.load(sqlite3.connect(db)).top('10002') == '10001', 'Ny import ændrer ikke teamets sammenlægninger')
kundekort.act(db, {'action': 'unreject', 'id': rid}, 'Bo')
with sqlite3.connect(db) as c:
    back = [x for x in kundekort.suggestions(kundekort.load(c), kundekort._rejected(c)) if 'dub' in x['sources']]
check(len(back) == 1, 'Fortryd afvisning: forslaget vises igen')

print('6) Faste regler (#229, E3): Kun debitor -> Hele koncernen -> Cisco-konto')
with sqlite3.connect(db) as c:
    rid5 = c.execute("SELECT rid FROM renewal_rows WHERE instance='295005'").fetchone()[0]
    rid6 = c.execute("SELECT rid FROM renewal_rows WHERE instance='295006'").fetchone()[0]
    p = owner_rules.plan(c, db, {'rid': rid5, 'scope': 'koncern', 'action': 'set', 'owner': 'Erik'})
check(p['scope'] == 'koncern' and p['key'] == '10001' and p['total'] >= 6, f'Hele koncernen: alle koncernens linjer (fik {p["scope"]} {p["key"]} {p["total"]})')
owner_rules.save(db, {'rid': rid5, 'scope': 'koncern', 'action': 'set', 'owner': 'Erik', 'key_check': p['key_check']}, 'Bo')
with sqlite3.connect(db) as c:
    p2 = owner_rules.plan(c, db, {'rid': rid5, 'scope': 'debitor', 'action': 'set', 'owner': 'Frida'})
check(p2['scope'] == 'debitor' and p2['key'] == '10003' and p2['total'] == 1, f'Kun debitor 10003: debitorens linjer (fik {p2["key"]} {p2["total"]})')
owner_rules.save(db, {'rid': rid5, 'scope': 'debitor', 'action': 'set', 'owner': 'Frida', 'key_check': p2['key_check']}, 'Bo')
with sqlite3.connect(db) as c:
    p3 = owner_rules.plan(c, db, {'rid': rid6, 'action': 'set', 'owner': 'Gustav'})
check(p3['scope'] == 'account' and p3['key'] == '7004', 'Linje uden debitor: kun Cisco-kontoen (valg A)')
owner_rules.save(db, {'rid': rid6, 'action': 'set', 'owner': 'Gustav', 'key_check': p3['key_check']}, 'Bo')
o = owners(db)
check(o['295005'][:2] == ('Frida', 'Sat manuelt') and o['295003'][:2] == ('Erik', 'Sat manuelt') and o['295006'][:2] == ('Gustav', 'Sat manuelt'),
      f'Kun debitor vinder over Hele koncernen; kontoreglen gælder linjen uden debitor (fik {o["295005"]}, {o["295003"]}, {o["295006"]})')
with sqlite3.connect(db) as c:
    _, pr = kundekort.plan_action(c, {'action': 'release', 'debitor': '10002'})
before = owners(db)
kundekort.act(db, {'action': 'release', 'debitor': '10002'}, 'Bo')
after = owners(db)
changed = sorted(k for k in after if before[k][0] != after[k][0])
check(pr['owner_change']['n'] == len(changed) == 2 and changed == ['295003', '295004'],
      f'Løsn: "Hele koncernen"-reglen gælder ikke længere – det viste antal = de linjer, der skifter (fik {pr["owner_change"]["n"]}, {changed})')

print('7) Linjer uden debitor (E7): kontoens placering, nye linjer, QS vinder')
kundekort.act(db, {'action': 'place_account', 'customer_id': '7005', 'debitor': '10001'}, 'Bo')
o = owners(db)
check(o['295008'][2] == '10001' and o['295007'][2] == '10021', 'Placeringen gælder kontoens linjer uden QS-debitor; linjen med QS-debitor følger QS')
ccwr(db, LINES + [('295014', '7005', 'TESTKUNDE EPSILON A/S', '9005', S_OLD)])
o = owners(db)
check(o['295014'][2] == '10001', 'En ny linje på kontoen står også under placeringen')
qs_import(db, QS + [('295008', '10021', 'TESTKUNDE EPSILON A/S', '', '', '', 'Alle')])
o = owners(db)
check(o['295008'][2] == '10021', 'QS vinder for den enkelte linje over placeringen')
qs_import(db, QS + [('295008', '10022', 'TESTKUNDE EPSILON SYD A/S', '', '', '', '')])
with sqlite3.connect(db) as c:
    moved = c.execute("SELECT counts FROM qs_imports ORDER BY id DESC").fetchone()[0]
check(json.loads(moved)['debitors']['moved'] == 1, f'"Linjer, der skifter debitor ved seneste QS-fil" = 1 (fik {json.loads(moved)["debitors"]})')
check(kundekort.struktur(db)['moved_last_qs'] == 1, 'Kundestruktur viser samme tal')
with sqlite3.connect(db) as c:
    st = kundekort.load(c)
check('10021' in st.reg and st.top('10021') == '10021', 'En debitor uden linjer bliver stående på sit kort')
kundekort.act(db, {'action': 'release_account', 'customer_id': '7005'}, 'Bo')
check(owners(db)['295014'][2] == '', 'Løsn placeringen: linjen er uden debitor igen')

print('8) Subscriptions (E4)')
ccwr_subs(db, [('SUB-100046', '7002', 'TESTKUNDE ALFA DANMARK A/S'), ('SUB-100047', '7005', 'TESTKUNDE EPSILON A/S'),
               ('SUB-100048', '7999', 'TESTKUNDE UDEN LINJER A/S')])
kundekort.act(db, {'action': 'under', 'debitor': '10002', 'target': '10001'}, 'Bo')
kundekort.act(db, {'action': 'place_account', 'customer_id': '7005', 'debitor': '10001'}, 'Bo')
renewal.rebuild(db)
with sqlite3.connect(db) as c:
    sx = kundekort.subs(c)
check(set(sx) >= {'SUB-100046', 'SUB-100047', 'SUB-100048'}, f'Aftalerne findes (fik {sorted(sx)})')
check(sx['SUB-100046']['how'] == 'auto' and sx['SUB-100046']['koncern'] == '10001' and sx['SUB-100046']['suggest_debitor'] == '10002',
      f'Entydig konto: aftalen står på koncernens kort, debitoren som forslag – aldrig automatisk (fik {sx["SUB-100046"]})')
check(sx['SUB-100047']['how'] == 'unsure' and sx['SUB-100047']['reason'] == 'spread', f'Spredt konto: uden sikker kunde (fik {sx["SUB-100047"]})')
check(sx['SUB-100048']['how'] == 'unsure' and sx['SUB-100048']['reason'] == 'no_debitor', 'Konto uden linjer med debitor: uden sikker kunde')
rs1 = kundekort.act(db, {'action': 'sub_place', 'sub_id': 'SUB-100047', 'target': '10021'}, 'Bo')
rs2 = kundekort.act(db, {'action': 'sub_link', 'sub_id': 'SUB-100046', 'debitor': '10002'}, 'Bo')
with sqlite3.connect(db) as c:
    sx = kundekort.subs(c)
check(sx['SUB-100047']['how'] == 'placed' and sx['SUB-100047']['koncern'] == '10021', 'Placér: aftalen står på den valgte koncern')
check(sx['SUB-100046']['how'] == 'linked' and sx['SUB-100046']['debitor'] == '10002', 'Knyt til debitor: debitornummeret står på aftalen')
check(len(sx) == len({x['sub_id'] for x in sx.values()}), 'Ingen aftale står to gange')
kundekort.act(db, {'action': 'undo', 'op': rs2['op']}, 'Bo')
with sqlite3.connect(db) as c:
    check(kundekort.subs(c)['SUB-100046']['how'] == 'auto', 'Fortryd: aftalen er ikke længere knyttet')

print('9) Fortryd efter en senere ændring afvises – intet slettes')
r_a = kundekort.act(db, {'action': 'move', 'debitor': '10002', 'target': '10021'}, 'Bo')
kundekort.act(db, {'action': 'move', 'debitor': '10002', 'target': '10001'}, 'Bo')
try:
    kundekort.act(db, {'action': 'undo', 'op': r_a['op']}, 'Bo'); ok = False
except kundekort.Conflict:
    ok = True
check(ok, 'Fortryd af en handling, der siden er ændret, afvises (intet gættes)')
with sqlite3.connect(db) as c:
    for t in ('kk_links', 'kk_debitors', 'kk_acc_places', 'kk_sub_links', 'kk_rejects'):
        try:
            c.execute(f'DELETE FROM {t}'); ok = False
        except sqlite3.DatabaseError:
            ok = True
        check(ok, f'{t} kan ikke slettes (kun tilføjelse)')
check(len(kk_events(db, 'kk_move')) == 2 and all(k for _, k in kk_events(db)), 'Hver handling står i aktivitetsloggen med debitoren/kontoen/aftalen')
with sqlite3.connect(db) as c:
    check(activity.verify(c)['ok'], 'Aktivitetsloggen er intakt')

print('9b) Fortryd må ikke give en ugyldig struktur (review AFL-298-2): A under B -> løsn A -> B under A -> fortryd løsningen')
A, B = '10031', '10032'      # to debitorer uden koblinger
kundekort.act(db, {'action': 'under', 'debitor': A, 'target': B}, 'Bo')
r_rel = kundekort.act(db, {'action': 'release', 'debitor': A}, 'Bo')
kundekort.act(db, {'action': 'under', 'debitor': B, 'target': A}, 'Bo')
def dump_links():
    with sqlite3.connect(db) as c:
        return c.execute('SELECT id,debitor_no,kind,target_no,removed FROM kk_links ORDER BY id').fetchall()
snap = dump_links()
n_ev = len(kk_events(db))
try:
    kundekort.act(db, {'action': 'undo', 'op': r_rel['op']}, 'Bo'); ok, why = False, ''
except kundekort.Conflict as e:
    ok, why = True, str(e)
check(ok and 'ugyldig struktur' in why, f'Fortrydelsen afvises (Conflict = 409 på serveren), fordi B nu ligger under A (fik {why or "ingen afvisning"})')
check(dump_links() == snap and len(kk_events(db)) == n_ev, 'Intet er gemt: koblingerne og aktivitetsloggen er uændrede')
with sqlite3.connect(db) as c:
    st = kundekort.load(c)
    mem = st.members()
check(st.top(B) == A and st.top(A) == A and all(st.top(k) == k for k in mem), 'Strukturen er stadig gyldig: B under A, og hver koncern har én øverste debitor')
check(sorted(n for v in mem.values() for n in v) == sorted(st.reg), 'Hver debitor står i præcis én koncern')
C3 = '10030'
kundekort.act(db, {'action': 'release', 'debitor': B}, 'Bo')
kundekort.act(db, {'action': 'under', 'debitor': C3, 'target': A}, 'Bo')    # tre niveauer: C under A, og A ville komme under B
try:
    kundekort.act(db, {'action': 'undo', 'op': r_rel['op']}, 'Bo'); ok = False
except kundekort.Conflict:
    ok = True
check(ok, 'Fortryd afvises også, når den ville give tre niveauer (C under A under B)')
kundekort.act(db, {'action': 'release', 'debitor': C3}, 'Bo')
kundekort.act(db, {'action': 'undo', 'op': r_rel['op']}, 'Bo')              # nu er fortrydelsen gyldig igen
with sqlite3.connect(db) as c:
    st = kundekort.load(c)
check(st.top(A) == B and st.top(B) == B, 'Når strukturen igen tillader det, kan løsningen fortrydes (A under B)')
kundekort.act(db, {'action': 'release', 'debitor': A}, 'Bo')

print('10) Flere serviceansvarlige (#235) tæller pr. koncern')
R = flere_ansvarlige.report(db)
check(all(r['key'] in kundekort.load(sqlite3.connect(db)).members() for r in R['rows']), 'Kunden i kontrollen er koncernen (den øverste debitor)')
check(R['has_cards'] is True, 'Kontrollen har kundekort (linjer med debitor)')

print('11) Opgraderingen (E2, E3, krav 21–22)')
db2 = fresh('kundekort_295_upgrade_test')
L2 = [('295101', '7101', 'TESTKUNDE GAMMA A/S', '9101', S_OLD), ('295102', '7102', 'TESTKUNDE GAMMA SYD A/S', '9101', S_OLD),
      ('295103', '7103', 'TESTKUNDE GAMMA UDEN QS A/S', '9101', S_OLD), ('295104', '7104', 'TESTKUNDE DELTA A/S', '9104', S_OLD),
      ('295105', '7105', 'TESTKUNDE ZETA A/S', '9105', S_OLD), ('295106', '7106', 'TESTKUNDE ETA A/S', '9106', S_OLD)]
ccwr(db2, L2)
qs_import(db2, [('295101', '20001', 'TESTKUNDE GAMMA A/S', '', '', '', ''), ('295102', '20002', 'TESTKUNDE GAMMA SYD A/S', '', '', '', ''),
                ('295104', '20004', 'TESTKUNDE DELTA A/S', '', '', '', '')], H_OLD)
renewal.rebuild(db2, force=True)
now = T.isoformat()
with sqlite3.connect(db2) as c:   # data som i v1.56.0: kort med debitornumre (Kundematch), manuelt kort uden, regler og afgørelser
    c.execute("INSERT INTO cust_debitors(debitor_no,group_key,qs_name,is_primary,source,added,actor) VALUES('20001','GU:9101','TESTKUNDE GAMMA A/S',1,'qs_new',?,'Anna')", (now,))
    c.execute("INSERT INTO cust_debitors(debitor_no,group_key,qs_name,is_primary,source,added,actor) VALUES('20002','GU:9101','TESTKUNDE GAMMA SYD A/S',0,'kundematch',?,'Bo')", (now,))
    c.execute("INSERT INTO cust_debitors(debitor_no,group_key,qs_name,is_primary,source,added,actor) VALUES('20004','GU:9104','TESTKUNDE DELTA A/S',1,'qs_new',?,'Anna')", (now,))
    c.execute("INSERT INTO cust_groups(key,name,owner,notes,manual,updated) VALUES('GU:9101','','Bo','Note om GAMMA',0,?)", (now,))
    c.execute("INSERT INTO cust_groups(key,name,owner,notes,manual,updated) VALUES('MAN:1','TESTKUNDE MANUEL A/S','Carl','Note om manuel',1,?)", (now,))
    c.execute("INSERT INTO customer_contacts(customer,group_key,name,email) VALUES('TESTKUNDE GAMMA A/S','GU:9101','Kontakt Alfa','alfa@example.com')")
    c.execute("INSERT INTO customer_contacts(customer,group_key,name,email) VALUES('TESTKUNDE MANUEL A/S','MAN:1','Kontakt Beta','beta@example.com')")
    c.execute("INSERT INTO cust_name_links(name,group_key,entity_key,source,changed) VALUES('TESTKUNDE GAMMA PMC A/S','GU:9101','','manual',?)", (now,))
    c.execute("INSERT INTO cust_name_aliases(group_key,alias,source,added,actor) VALUES('GU:9101','TESTKUNDE GAMA A/S','user',?,'Bo')", (now,))
    c.execute("INSERT INTO owner_rules(scope,key,owner,name,set_at,set_by) VALUES('card','GU:9101','Anna','TESTKUNDE GAMMA A/S','2026-11-04T10:00:00','Bo')")
    c.execute("INSERT INTO owner_rules(scope,key,owner,name,set_at,set_by) VALUES('card','MAN:1','Carl','TESTKUNDE MANUEL A/S','2026-11-04T10:00:00','Bo')")
    c.execute("INSERT INTO owner_rules(scope,key,owner,name,set_at,set_by) VALUES('account','7106','Frida','TESTKUNDE ETA A/S','2026-11-04T10:00:00','Bo')")
    c.execute("INSERT INTO cust_match_decisions(item_key,action,group_key,details,at,actor) VALUES('A:7105','link','GU:9104','{}',?,'Bo')", (now,))
    # krav 22: status, kommentar, booking og periodehistorik
    c.execute("INSERT INTO renewal_edits(ident,customer_status,comment,changed) VALUES('I:295101','Tilbud sendt','Kommentar GAMMA',?)", (now,))
    c.execute("INSERT INTO renewal_edits(ident,customer_status,comment,changed) VALUES('I:295104','Booket','Kommentar DELTA',?)", (now,))
    c.execute("INSERT INTO period_history(kind,key,period,status,comment,source,owner,category,customer,meta,archived) "
              "VALUES('line','I:295101','2025-11-30','Booket','Tidligere periode','program','Bo','service','TESTKUNDE GAMMA A/S','{}',?)", (now,))
    c.execute("INSERT INTO quote_line_sync(kind,draft,quote_id,ident,period,action,prev_status,new_status,had_override,at,actor,undone_at,undone_by,"
              "cancel_reason,cov_start,cov_end) VALUES('renewal','KL-29510',1,'I:295104',?,'booked','','Booket',0,?,'Bo','','','','','')", (END.isoformat(), now))
    c.execute("DELETE FROM kk_meta WHERE k='upgraded'")    # databasen er fra før #295 (opgraderingen har ikke kørt)
OLD = ('cust_debitors', 'cust_groups', 'customer_contacts', 'cust_name_links', 'cust_name_aliases', 'cust_match_decisions', 'owner_rules',
       'renewal_edits', 'period_history', 'quote_line_sync', 'activity_log')
def dump(dbx, t, cols='*'):
    with sqlite3.connect(dbx) as c:
        try: return c.execute(f'SELECT {cols} FROM {t} ORDER BY 1').fetchall()
        except sqlite3.OperationalError: return None
renewal.rebuild(db2, force=True)   # overblikket er bygget "dagen før" (fylder fx periode på nye rettelser – uændret adfærd)
before_counts = counts(db2, OLD)
keep = {t: dump(db2, t) for t in ('renewal_edits', 'period_history', 'quote_line_sync', 'cust_debitors', 'cust_name_links', 'cust_name_aliases', 'cust_match_decisions')}
res = kundekort.upgrade(db2)
check(res and res['cards'] == 2 and res['under'] == 1, f'Opgraderingen: 2 kort med debitornumre, 1 debitor lagt under hoveddebitoren (fik {res})')
with sqlite3.connect(db2) as c:
    st = kundekort.load(c)
    link = st.links.get('20002')
    deb = c.execute("SELECT owner,notes FROM cust_groups WHERE key='DEB:20001'").fetchone()
    ct = dict(c.execute("SELECT name,debitor_no FROM customer_contacts").fetchall())
    rules = c.execute('SELECT scope,key,owner,set_at,set_by,removed_at,removed_by FROM owner_rules ORDER BY id').fetchall()
    acc = kundekort.account_places(c)
    up = dict(c.execute('SELECT old_key,debitor_no FROM kk_upgrade').fetchall())
check(link and link['kind'] == 'under' and link['target'] == '20001' and link['source'] == 'kundematch', 'Kortets øvrige debitor står "lagt under" hoveddebitoren (fra Kundematch)')
check(deb == ('Bo', 'Note om GAMMA'), f'Kortets ansvarlige og note hører nu til hoveddebitoren (fik {deb})')
check(ct == {'Kontakt Alfa': '20001', 'Kontakt Beta': ''}, f'Kontakten flyttes til hoveddebitoren; kort uden debitornummer flyttes ikke (fik {ct})')
check(up == {'GU:9101': '20001', 'GU:9104': '20004'}, 'Navnekoblinger og aliaser følger via kortets hoveddebitor (kk_upgrade)')
check(rules[0][5] and rules[0][6] == kundekort.UPGRADE_TAG and rules[1][5] and rules[2][5] is None,
      'Gamle kortregler ophører (markeret, ikke slettet); kontoreglen er uændret')
new_rule = [r for r in rules if r[0] == 'koncern']
check(new_rule == [('koncern', '20001', 'Anna', '2026-11-04T10:00:00', 'Bo', None, '')], f'Kortreglen bliver "Hele koncernen" med samme person, dato og person (fik {new_rule})')
check(not any(r[0] == 'koncern' and r[2] == 'Carl' for r in rules), 'Kortregel på et kort uden debitornumre bliver ikke til en ny regel')
check(acc.get('7105', {}).get('no') == '20004' and acc['7105']['source'] == 'kundematch', '#228 "Knyt til" for en Cisco-konto bliver kontoens placering')
after_counts = counts(db2, OLD)
check(all((after_counts[t] or 0) >= (before_counts[t] or 0) for t in OLD), f'Ingen gammel tabel har færre rækker ({before_counts} -> {after_counts})')
check(all(dump(db2, t) == v for t, v in keep.items()), 'Gamle afgørelser, debitorkoblinger, aliaser, navnekoblinger, status, kommentarer, bookinger og periodehistorik er uændrede')
o2 = owners(db2)
check(o2['295101'][:2] == ('Anna', 'Sat manuelt') and o2['295102'][:2] == ('Anna', 'Sat manuelt'), f'Linjerne under koncernen har stadig reglens person (fik {o2["295101"]}, {o2["295102"]})')
check(o2['295106'][:2] == ('Frida', 'Sat manuelt'), 'Kontoreglen gælder stadig')
check(o2['295105'][2] == '20004', 'Kontoen fra #228 står under debitoren')
with sqlite3.connect(db2) as c:
    st_ = c.execute("SELECT customer_status,comment FROM renewal_rows WHERE instance='295101'").fetchone()
check(st_ == ('Tilbud sendt', 'Kommentar GAMMA'), f'Status og kommentar på linjen er uændrede efter opgradering og ombygning (fik {st_})')
with sqlite3.connect(db2) as c:
    bk = c.execute("SELECT customer_status FROM renewal_rows WHERE instance='295104'").fetchone()
check(bk == ('Booket',), f'Den bookede linje er stadig Booket (fik {bk})')
check(all(dump(db2, t) == v for t, v in keep.items()), 'Også efter ombygningen: status, kommentarer, bookinger og periodehistorik er uændrede')
check(kundekort.upgrade(db2) is None and counts(db2, KK_TABLES) == counts(db2, KK_TABLES), 'Anden opstart ændrer intet')
snap = counts(db2, KK_TABLES + OLD)
app.init()
check(counts(db2, KK_TABLES + OLD) == snap, 'Genstart af programmet ændrer intet')
with sqlite3.connect(db2) as c:
    ch = kundekort.upgrade_owner_changes(c)
check(ch is not None and isinstance(ch['n'], int), f'Antal linjer med anden ansvarlig efter opgraderingen kan aflæses (fik {ch})')
check(len(kk_events(db2, 'kk_upgraded')) == 1, 'Opgraderingen står én gang i aktivitetsloggen')

print()
print('ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
