"""v1.26.3: import af EA-teamets rigtige "EA team - Account Mapping FY27"-format – uden server.
Testfilen (ea_demo.build_mapping_fy27) har samme faner, sektioner og overskrifter som den rigtige fil, men KUN opdigtede data.
Kør fra repo-roden: python tests/ea_fy27_import_test.py"""
import os, sys, io, json, sqlite3
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import xlsxwriter
import dktime, ea_accounts as eaa, ea_import as imp, ea_demo

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = dktime.today()
os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/ea_fy27.db')
def fresh():
    for x in (db, db + '-wal', db + '-shm'):
        if os.path.exists(x): os.remove(x)
    with sqlite3.connect(db) as c:
        eaa.setup(c)
def q(sql, *a):
    with sqlite3.connect(db) as c: return c.execute(sql, a).fetchall()
def wb(sheets):
    b = io.BytesIO(); w = xlsxwriter.Workbook(b, {'in_memory': True})
    for name, rows in sheets.items():
        ws = w.add_worksheet(name)
        for i, r in enumerate(rows):
            for j, v in enumerate(r):
                if v is not None: ws.write(i, j, v)
    w.close(); return b.getvalue()
def choose(p, cust='new', opp='new'):
    ch, used = {x['id']: 0 for x in p['conflicts']}, set()
    for d in p['doubts']:
        if d['kind'] == 'kunde':
            ch[d['id']] = next((c['id'] for c in d['candidates'] if c.get('same_name')), 'new') if cust == 'same' else 'new'
        elif opp == 'same':      # genimport: samme mulighed – "same" i filen, ellers en endnu ikke brugt eksisterende mulighed
            ids = [c['id'] for c in d['candidates'] if c['id'] == 'same' or c['id'] not in used]
            ch[d['id']] = ids[0] if ids else 'new'
            used.add(ch[d['id']])
        else:
            ch[d['id']] = opp
    return ch

F = ea_demo.build_mapping_fy27(T)

print('1) De rigtige overskrifter genkendes:')
fresh()
found, info = imp.tables(imp.read_workbook(F))
unknown = {(t['sheet'], u) for t in found for u in t.get('unknown', [])}
check(not unknown, f'Ingen ukendte kolonner – kontaktfelter, Smart Account Name, Renewal Teaming-deal, Atea Netværk SA, Status :: info m.fl. ({sorted(unknown)[:6]})')
data = next(t for t in found if t['sheet'] == 'Attackliste DATA' and t['type'] == 'agreement')
want = {'smart_account', 'renewal_teaming_deal', 'end_minus_18', 'service_contact_name', 'service_contact_email', 'service_contact_phone', 'contact_name',
        'contact_email', 'contact_phone', 'order_submitted', 'renewal_manager_email', 'eg_anniversary', 'customer_focus'}
check(want <= set(data['map'].values()), f'Attackliste DATA: alle aftalefelter har et kendt felt ({sorted(want - set(data["map"].values()))})')
pipe = [t for t in found if t['type'] == 'opp' and t['sheet'].startswith('Account Mapping')]
check(pipe and all(not t['missing'] for t in pipe) and all({'attack_prio', 'ea_status', 'agreement_today', 'status_info'} <= set(t['map'].values()) for t in pipe),
      'Pipelineområder: Attack Prio tæller som type/fokus – intet "mangler"; EA Status, Agreement today og Status :: info genkendes')
mp = [t for t in found if t['type'] == 'mapping' and t['sheet'].startswith('Account Mapping')]
check(mp and all({'status_info2', 'atea_network_sa'} <= set(t['map'].values()) for t in mp), 'Kundeoplysninger: Status :: info2 og Atea Netværk SA genkendes')
att = next(t for t in found if t['sheet'] == 'Attackliste DATA' and t['type'] == 'opp')
check(not att['unknown'] and att['dups'] == ['Kommentar'], f'ATTACK LISTE: "Kunde fokus" genkendes; "Kommentar" ved siden af "Info" er ikke ukendt ({att["unknown"]}, {att["dups"]})')

print('2) Ufarlige bemærkninger skilles fra reelle problemer:')
p = imp.preview(db, F, 'EA team - Account Mapping FY27 TEST.xlsx')
check(not p['needs_ack'] and not [x for x in p['columns'] if x['level'] == 'vigtig'], f'Ingen røde fejl/bekræftelse for den fuldt genkendte fil ({[(x["sheet"], x["header"]) for x in p["columns"]]})')
check(not any(t['type'] == 'loose' for t in found) and p['blank_rows'] >= 20, f'Tomme skabelonrækker med afkrydsningsfelter bliver ikke løse rækker – de tælles ({p["blank_rows"]})')
tmpl = next(s for s in p['sheets'] if s['name'] == 'Template overview')
check(all(t['rows'] == 0 and not t['missing_fields'] for t in tmpl['tables']) and 'skabelonrækker' in tmpl['note'], f'Template overview: tomme tabeller giver ingen fejl ({tmpl["note"]})')
check(not any('uden kunde' in w for w in p['warnings']), 'Skabelonrækker uden kunde giver ingen bemærkning om "uden kunde"')
odd = wb({'Account Mapping - Anna': [
    ['• ACTIVE TARGET ACCOUNTS', '• ACTIVITIES'],
    ['Account Owner', 'End Customer', 'Attack Prio', 'End Date', 'Helt ny kolonne', 'Tom ny kolonne'],
    ['Anna', 'TESTKUNDE NY A/S', 'A', '15-03-2028', 'vigtig værdi', None],
    ['Anna', None, 'B', None, 'tekst uden kunde', None],
    [None, None, None, None, False, False]]})
pO = imp.preview(db, odd, 'odd.xlsx')
lv = {x['header']: x for x in pO['columns']}
check(lv.get('Helt ny kolonne', {}).get('level') == 'vigtig' and 'række 3' in lv['Helt ny kolonne']['explain'] and pO['needs_ack'],
      f'En ukendt kolonne med indhold er et reelt problem, forklares konkret og skal bekræftes ({lv.get("Helt ny kolonne")})')
check(lv.get('Tom ny kolonne', {}).get('level') == 'info', 'En tom ukendt kolonne er kun en ufarlig bemærkning')
check(any('række 4' in w and 'uden kunde' in w for w in pO['warnings']), 'En række med tekst, men uden kunde, nævnes stadig')
imp.cancel(pO['token'])

print('3) Flere aftaler på samme kunde bevares:')
multi = [c for c in p['conflicts'] if 'MULTI' in c['label']]
check(not multi, f'Ingen tvungen konflikt mellem udløbsdatoer, Next TF eller rækkens øvrige felter for samme kunde ({[c["label"] for c in multi]})')
check(any('MULTI' in g and 'forskellige udløb' in g for g in p['good_to_know']), 'Forhåndsvisningen forklarer, at datoerne gemmes hver for sig')
owner = [c for c in p['conflicts'] if 'SIGMA' in c['label'] and 'Ansvarlig' in c['label']]
check(len(owner) == 1, 'Forskellig ansvarlig på to faner er fortsat en reel konflikt, der skal vælges')
r = imp.confirm(db, p['token'], choose(p))
regs = q("SELECT r.end,r.link,r.sub_id,r.next_tf_raw,json_extract(r.data,'$.notes') FROM eaa_mapregs r JOIN eaa_customers c ON c.id=r.customer_id "
         "WHERE c.name='TESTKUNDE MULTI A/S' ORDER BY r.end")
check(len(regs) == 2 and regs[0][0] != regs[1][0], f'Begge udløbsdatoer er gemt som hver sin registrering ({regs})')
check(regs[0][1] == 'slutdato' and regs[0][2] == 'Sub910001', 'Rækken med samme slutdato som Sub910001 kobles til den aftale')
check(regs[1][1] == 'uafklaret' and regs[1][2] == '', 'Rækken uden matchende aftale står med koblingen uafklaret – den forsvinder ikke')
check(regs[0][4] == 'Fornyelse 1' and regs[1][4] == 'Aftale 2', 'Info pr. række bevares på den enkelte registrering')
check(regs[0][3] and not regs[0][3][0].isdigit(), 'Next TF som månedsnavn gemmes som original tekst, ikke som dato')
cmap = json.loads(q("SELECT mapping FROM eaa_customers WHERE name='TESTKUNDE MULTI A/S'")[0][0])
check('notes' not in cmap and 'end' not in cmap and cmap.get('attack_prio', {}).get('value') == 'A', 'Kunden får kun de fælles oplysninger – ikke én valgt dato')
a = dict(q("SELECT sub_id,raw FROM eaa_agreements WHERE sub_id='Sub910001'"))
raw = json.loads(a['Sub910001'])
check(raw.get('smart_account') == 'TESTKUNDE SA 1' and raw.get('contact_email') == 'kontakt1@example.com' and raw.get('renewal_teaming_deal') == 'DEAL-TEST-1'
      and len(raw.get('order_submitted', '')) == 10, f'Aftalens kontaktfelter, Smart Account og deal-ID gemmes i navngivne felter ({sorted(raw)[:8]} …)')
det = eaa.detail(db, q("SELECT id FROM eaa_customers WHERE name='TESTKUNDE MULTI A/S'")[0][0])
check(len(det['mapregs']) == 2, 'Kundevisningen viser begge registreringer')
p2 = imp.preview(db, F, 'EA team - Account Mapping FY27 TEST.xlsx')
r2 = imp.confirm(db, p2['token'], choose(p2, cust='same', opp='same'))
check(q("SELECT COUNT(*) FROM eaa_mapregs")[0][0] == r['mapregs'], f'Genimport af samme fil giver ingen nye registreringer ({q("SELECT COUNT(*) FROM eaa_mapregs")[0][0]} = {r["mapregs"]})')
two = wb({'Attackliste DATA': [['Subscription ID', 'Kundenavn', 'End Date'], ['Sub920001', 'TESTKUNDE TO A/S', '01-06-2028'], ['Sub920002', 'TESTKUNDE TO A/S', '01-06-2028']],
          'Account Mapping - Bo': [['• ACTIVE TARGET ACCOUNTS'], ['Account Owner', 'End Customer', 'End Date'], ['Bo', 'TESTKUNDE TO A/S', '01-06-2028']]})
pT = imp.preview(db, two, 'to.xlsx')
imp.confirm(db, pT['token'], choose(pT))
g = q("SELECT link,json_extract(data,'$.mulige_aftaler') FROM eaa_mapregs r JOIN eaa_customers c ON c.id=r.customer_id WHERE c.name='TESTKUNDE TO A/S'")
check(g == [('uafklaret', 'Sub920001, Sub920002')], f'To aftaler med samme slutdato: intet gæt – uafklaret med de mulige aftaler ({g})')

print('4) Forståelige valg ved dubletter:')
fresh()
p = imp.preview(db, F, 'EA team - Account Mapping FY27 TEST.xlsx')
dup = [d for d in p['doubts'] if d['kind'] == 'mulighed']
check(len(dup) == 1 and 'Mulighed "Mulighed"' not in dup[0]['label'] and 'TESTKUNDE MULTI A/S' in dup[0]['label'], f'Dubletten har en forståelig titel med kunde ({dup and dup[0]["label"]})')
cmp = dup[0]['compare'] if dup else []
labels = [f[0] for f in cmp[0]['fields']] if cmp else []
check(len(cmp) == 2 and labels[:5] == ['Kunde', 'Fokus', 'Produktområde', 'Ansvarlig', 'Status'] and 'Kilde' in labels,
      f'Begge rækker vises med kunde, fokus, produktområde, ansvarlig, status og kilde ({labels})')
vals = {c['label']: dict(c['fields']) for c in cmp}
check(all(v['Fokus'] == 'Expand' and v['Ansvarlig'] == 'Anna' for v in vals.values()) and len({v['Kilde'] for v in vals.values()}) == 2,
      'Fokus kommer fra Attack Prio, og de to kilder er forskellige rækker')
imp.confirm(db, p['token'], choose(p))
check(q("SELECT COUNT(*) FROM eaa_opps WHERE focus_raw='Expand' AND focus='Expand'")[0][0] == 2, 'Attack Prio gemmes som mulighedens fokus')
oid = q("SELECT id FROM eaa_opps WHERE focus_raw='Convert' AND customer_id=(SELECT id FROM eaa_customers WHERE name='TESTKUNDE OMEGA A/S') LIMIT 1")[0][0]
with sqlite3.connect(db) as c:   # manuel ændring af status på en importeret mulighed
    c.execute("UPDATE eaa_opps SET status='Vundet',manual='[\"status\"]' WHERE id=?", (oid,))
    cid = c.execute("SELECT id FROM eaa_customers WHERE name='TESTKUNDE OMEGA A/S'").fetchone()[0]
    c.execute("INSERT INTO eaa_opps(scope,customer_id,title,focus,focus_raw,status,owner,source,created,updated) VALUES('real',?,'Manuel mulighed','Expand','Expand','Åben','Anna','manual','x','x')", (cid,))
    c.execute("INSERT INTO eaa_activities(scope,customer_id,kind,text,day,created) VALUES('real',?,'note','Manuel note','2026-10-01','x')", (cid,))
changed = wb({'Attackliste DATA': [['• x'], ['Kunde', 'Ansvarlig', 'Type', 'Portfolio', 'Status'], ['TESTKUNDE OMEGA A/S', 'Bo', 'Expand', 'Security', 'Åben']]})
pC = imp.preview(db, changed, 'ny.xlsx')
dc = [d for d in pC['doubts'] if d['kind'] == 'mulighed']
check(dc and len(dc[0]['compare']) >= 2 and any('i programmet' in c['label'] for c in dc[0]['compare'])
      and any(dict(c['fields']).get('Kilde') == 'oprettet manuelt' for c in dc[0]['compare']),
      'Ved en mulig dublet mod eksisterende data vises den eksisterende mulighed med samme oplysninger og kilde')
imp.cancel(pC['token'])

print('5) Eksisterende data og manuelle registreringer bevares:')
p3 = imp.preview(db, F, 'EA team - Account Mapping FY27 TEST.xlsx')
imp.confirm(db, p3['token'], choose(p3, cust='same', opp='same'))
check(q("SELECT status FROM eaa_opps WHERE id=?", oid) == [('Vundet',)], 'Manuelt ændret status på en mulighed bevares ved genimport')
check(q("SELECT COUNT(*) FROM eaa_opps WHERE title='Manuel mulighed'")[0][0] == 1 and q("SELECT COUNT(*) FROM eaa_activities WHERE text='Manuel note'")[0][0] == 1,
      'Manuelle muligheder og noter røres ikke')
with sqlite3.connect(db) as c:
    ea_demo  # demodatasættet ryddes uden at røre rigtige registreringer
    c.execute("INSERT INTO eaa_mapregs(scope,rkey,customer_id) VALUES('demo','demo|1',1)")
    eaa.demo_clear(c)
check(q("SELECT COUNT(*) FROM eaa_mapregs WHERE scope='demo'")[0][0] == 0 and q("SELECT COUNT(*) FROM eaa_mapregs WHERE scope='real'")[0][0] > 0,
      'Rydning af demodata fjerner kun demo-registreringer')

print('6) Review af PR #51 – Kommentar pr. række, identitet ved genimport og kobling efter valgene:')
MH = ['Account Owner', 'End Customer', 'End Date', 'Next TF', 'Contract Status', 'Info', 'Kommentar']
def mapfile(rows, extra_sheets=None):
    return wb({'Account Mapping - Anna': [['• ACTIVE TARGET ACCOUNTS'], MH] + rows, **(extra_sheets or {})})
fresh()
k1 = mapfile([['Anna', 'TESTKUNDE KOMMENTAR A/S', '01-03-2028', 'marts', 'Active', 'Info 1', 'Kommentar 1'],
              ['Anna', 'TESTKUNDE KOMMENTAR A/S', '01-09-2029', 'september', 'Active', 'Info 2', 'Kommentar 2']],
             {'Account Mapping - Bo': [['• ACTIVE TARGET ACCOUNTS'], MH, ['Bo', 'TESTKUNDE KOMMENTAR A/S', None, None, None, None, 'Kommentar fra Bo']]})
pk = imp.preview(db, k1, 'k1.xlsx'); imp.confirm(db, pk['token'], choose(pk))
kom = sorted(x[0] for x in q("SELECT json_extract(data,'$.Kommentar') FROM eaa_mapregs WHERE json_extract(data,'$.Kommentar') IS NOT NULL"))
check(kom == ['Kommentar 1', 'Kommentar 2'], f'"Kommentar" bevares på hver af de to aftalerækker ({kom})')
cm = json.loads(q("SELECT mapping FROM eaa_customers WHERE name='TESTKUNDE KOMMENTAR A/S'")[0][0])
ek = cm.get('_ekstra Kommentar') or {}
check(all(x in ek.get('value', '') for x in ('Kommentar 1', 'Kommentar 2', 'Kommentar fra Bo')) and 'Account Mapping - Bo række 3' in ek.get('src', ''),
      f'På kunden vælges ingen Kommentar i stilhed – alle værdier bevares med kilde ({ek})')

fresh()
R1 = ['Anna', 'TESTKUNDE ID A/S', '01-06-2028', 'juni', 'Active', 'Første aftale', 'K1']
R2 = ['Anna', 'TESTKUNDE ID A/S', '01-06-2028', 'juni', 'Active', 'Anden aftale', 'K2']
p1 = imp.preview(db, mapfile([R1, R2]), 'id1.xlsx'); imp.confirm(db, p1['token'], choose(p1))
before = sorted(q("SELECT id,json_extract(data,'$.notes') FROM eaa_mapregs"))
p2 = imp.preview(db, mapfile([R2]), 'id2.xlsx')
check(not [d for d in p2['doubts'] if d['kind'] == 'registrering'],
      'Genimport af kun den anden række genkender den på indholdet – ikke på placering/løbenummer')
imp.confirm(db, p2['token'], choose(p2, cust='same'))
after = sorted(q("SELECT id,json_extract(data,'$.notes') FROM eaa_mapregs"))
check(after == before, f'Den første registrering overskrives ikke, og der opstår ingen kopi ({before} → {after})')
R1b = ['Anna', 'TESTKUNDE ID A/S', '01-06-2028', 'juni', 'Active', 'Første aftale – opdateret', 'K1']
p3 = imp.preview(db, mapfile([R1b]), 'id3.xlsx')
dr = [d for d in p3['doubts'] if d['kind'] == 'registrering']
check(len(dr) == 1 and len(dr[0]['candidates']) == 2 and len(dr[0]['compare']) == 3 and dr[0].get('when', {}).get('doubt', '').startswith('cust:'),
      'Ændret indhold med samme udløb: brugeren vælger mellem de eksisterende registreringer og ny – med begge rækkers oplysninger '
      '(under valget "samme kunde")')
n_before = q("SELECT COUNT(*) FROM eaa_mapregs")[0][0]
ch_missing = {k: v for k, v in choose(p3, cust='same').items() if k != dr[0]['id']}
try:
    imp.confirm(db, p3['token'], ch_missing); err = ''
except ValueError as e:
    err = str(e)
check('Vælg en værdi' in err and q("SELECT COUNT(*) FROM eaa_mapregs")[0][0] == n_before,
      'Vælges "samme kunde", skal rækken også afgøres – ellers gemmes intet')
ch3 = choose(p3, cust='same'); ch3[dr[0]['id']] = 'new'
imp.confirm(db, p3['token'], ch3)
check(q("SELECT COUNT(*) FROM eaa_mapregs")[0][0] == 3 and sorted(q("SELECT id,json_extract(data,'$.notes') FROM eaa_mapregs"))[:2] == before,
      'Vælges "ny", bevares de eksisterende registreringer uændrede')
p4 = imp.preview(db, mapfile([R1b]), 'id4.xlsx')
check(not [d for d in p4['doubts'] if d['kind'] == 'registrering'], 'Samme ændrede række igen genkendes nu på indholdet (ingen ny tvivl)')
imp.cancel(p4['token'])
R1c = ['Anna', 'TESTKUNDE ID A/S', '01-06-2028', 'juni', 'Active', 'Første aftale – rettet igen', 'K1']
p5 = imp.preview(db, mapfile([R1c]), 'id5.xlsx')
d5 = [d for d in p5['doubts'] if d['kind'] == 'registrering'][0]
target = before[0][0]
ch5 = choose(p5, cust='same'); ch5[d5['id']] = target
imp.confirm(db, p5['token'], ch5)
t5 = json.loads(q("SELECT data FROM eaa_mapregs WHERE id=?", target)[0][0])
check(t5['notes'] == 'Første aftale – rettet igen' and t5['_tidligere'][0]['data']['notes'] == 'Første aftale', 'Vælges "samme", gemmes de gamle oplysninger som tidligere værdier')

fresh()
AD = ['Subscription ID', 'Kundenavn', 'End Date']
conf = mapfile([['Anna', 'TESTKUNDE DATO A/S', '01-04-2028', None, 'Active', None, None]],
               {'Attackliste DATA': [AD, ['Sub940001', 'TESTKUNDE DATO A/S', '01-04-2028']], 'Farming': [AD, ['Sub940001', 'TESTKUNDE DATO A/S', '01-10-2028']]})
pc = imp.preview(db, conf, 'konflikt.xlsx')
ce = next(x for x in pc['conflicts'] if x['id'].endswith(':end'))
other = next(i for i, o in enumerate(ce['options']) if o['value'] == '2028-10-01')
chc = choose(pc); chc[ce['id']] = other
imp.confirm(db, pc['token'], chc)
check(q("SELECT link,sub_id FROM eaa_mapregs") == [('uafklaret', '')],
      'Vælges en anden slutdato i aftalekonflikten, står rækken ikke koblet via "samme slutdato"')
fresh()
pc = imp.preview(db, conf, 'konflikt.xlsx')
ce = next(x for x in pc['conflicts'] if x['id'].endswith(':end'))
chc = choose(pc); chc[ce['id']] = next(i for i, o in enumerate(ce['options']) if o['value'] == '2028-04-01')
imp.confirm(db, pc['token'], chc)
check(q("SELECT link,sub_id FROM eaa_mapregs") == [('slutdato', 'Sub940001')], 'Vælges den samme slutdato, kobles rækken til aftalen')

fresh()
base = wb({'Attackliste DATA': [AD, ['Sub950001', 'TESTKUNDE KAPPA A/S', '01-05-2028']]})
pb = imp.preview(db, base, 'base.xlsx'); imp.confirm(db, pb['token'], choose(pb))
only = mapfile([['Anna', 'TESTKUNDE KAPPA A/S', '01-05-2028', None, 'Active', None, None]])
ps = imp.preview(db, only, 'kun_mapping.xlsx')
check(any(d['kind'] == 'kunde' for d in ps['doubts']), 'Kunden uden sikker reference giver et koblingsvalg')
imp.confirm(db, ps['token'], choose(ps, cust='same'))
check(q("SELECT link,sub_id FROM eaa_mapregs") == [('slutdato', 'Sub950001')],
      'Vælges "samme kunde" som en eksisterende kunde med præcis én aftale på datoen, kobles rækken til den aftale')
fresh()
pb = imp.preview(db, base, 'base.xlsx'); imp.confirm(db, pb['token'], choose(pb))
ps = imp.preview(db, only, 'kun_mapping.xlsx'); imp.confirm(db, ps['token'], choose(ps, cust='new'))
check(q("SELECT link,sub_id FROM eaa_mapregs") == [('uafklaret', '')], 'Vælges "ny kunde", står koblingen som uafklaret')

fresh()   # samme forløb, når kunden er koblet sikkert via Subscription ID (intet kundevalg)
S = {'Attackliste DATA': [AD, ['Sub960001', 'TESTKUNDE LAMBDA A/S', '01-06-2028']]}
L1 = ['Anna', 'TESTKUNDE LAMBDA A/S', '01-07-2028', 'juli', 'Active', 'Lambda 1', None]
L2 = ['Anna', 'TESTKUNDE LAMBDA A/S', '01-07-2028', 'juli', 'Active', 'Lambda 2', None]
pl = imp.preview(db, mapfile([L1, L2], S), 'l1.xlsx'); imp.confirm(db, pl['token'], choose(pl))
b0 = sorted(q("SELECT id,json_extract(data,'$.notes') FROM eaa_mapregs"))
pl2 = imp.preview(db, mapfile([L2], S), 'l2.xlsx')
check(pl2['counts']['mapregs']['update'] == 1 and not [d for d in pl2['doubts'] if d['kind'] == 'registrering'],
      'Via Subscription ID: kun den anden række genkendes på indholdet')
imp.confirm(db, pl2['token'], choose(pl2))
check(sorted(q("SELECT id,json_extract(data,'$.notes') FROM eaa_mapregs")) == b0, 'Via Subscription ID: den første registrering er intakt')
pl3 = imp.preview(db, mapfile([['Anna', 'TESTKUNDE LAMBDA A/S', '01-07-2028', 'juli', 'Active', 'Lambda 1 ændret', None]], S), 'l3.xlsx')
d3 = [d for d in pl3['doubts'] if d['kind'] == 'registrering']
check(len(d3) == 1 and not d3[0].get('when') and len(d3[0]['candidates']) == 2, 'Via Subscription ID: ændret række med samme udløb kræver et valg')
imp.cancel(pl3['token'])

print('7) Review af PR #51 (2. runde) – historik og sammenligning efter feltnavn:')
fresh()
def same_reg(p, choice):
    ch = choose(p, cust='same')
    for d in p['doubts']:
        if d['kind'] == 'registrering':
            ch[d['id']] = choice
    return ch
H = lambda note: mapfile([['Anna', 'TESTKUNDE HIST A/S', '01-08-2028', 'august', 'Active', note, None]], S2)
S2 = {'Attackliste DATA': [AD, ['Sub970001', 'TESTKUNDE HIST A/S', '01-02-2029']]}    # sikker kundekobling via Subscription ID
ph = imp.preview(db, H('Note 1'), 'h1.xlsx'); imp.confirm(db, ph['token'], choose(ph))
rid = q("SELECT id FROM eaa_mapregs")[0][0]
hist = lambda: json.loads(q("SELECT data FROM eaa_mapregs WHERE id=?", rid)[0][0]).get('_tidligere', [])
ph = imp.preview(db, H('Note 2'), 'h2.xlsx'); imp.confirm(db, ph['token'], same_reg(ph, rid))
check([x['data']['notes'] for x in hist()] == ['Note 1'], f'Ændret note + "samme registrering": den gamle note gemmes ({hist()})')
ph = imp.preview(db, H('Note 2'), 'h2.xlsx')
check(ph['counts']['mapregs']['update'] == 1 and not [d for d in ph['doubts'] if d['kind'] == 'registrering'], 'Uændret genimport genkendes uden spørgsmål')
imp.confirm(db, ph['token'], choose(ph))
check([x['data']['notes'] for x in hist()] == ['Note 1'], f'Uændret genimport bevarer historikken ({hist()})')
ph = imp.preview(db, H('Note 3'), 'h3.xlsx'); imp.confirm(db, ph['token'], same_reg(ph, rid))
check([x['data']['notes'] for x in hist()] == ['Note 2', 'Note 1'], f'Flere rettelser i træk: hele historikken bevares, nyeste først ({[x["data"]["notes"] for x in hist()]})')
ph = imp.preview(db, H('Note 3'), 'h3.xlsx'); imp.confirm(db, ph['token'], choose(ph))
ph = imp.preview(db, H('Note 3'), 'h3.xlsx'); imp.confirm(db, ph['token'], choose(ph))
check([x['data']['notes'] for x in hist()] == ['Note 2', 'Note 1'] and all(x.get('src', {}).get('file') for x in hist()),
      'To uændrede genimporter efter rettelserne: historikken er uændret og har kilde')
check(json.loads(q("SELECT data FROM eaa_mapregs WHERE id=?", rid)[0][0])['notes'] == 'Note 3', 'Den nuværende note er den seneste')

fresh()   # sammenligning: rækkerne har forskellige felter
CH = ['Account Owner', 'End Customer', 'End Date', 'Next TF', 'Contract Status', 'Info', 'Atea KAM']
c1 = wb({'Account Mapping - Anna': [['• ACTIVE TARGET ACCOUNTS'], CH, ['Anna', 'TESTKUNDE CMP A/S', '01-09-2028', None, 'Active', 'Gammel info', 'Anna']], **S2})
c2 = wb({'Account Mapping - Bo': [['• ACTIVE TARGET ACCOUNTS'], ['End Customer', 'End Date', 'Contract Status', 'Kommentar'],
                                  ['TESTKUNDE CMP A/S', '01-09-2028', 'Active', 'Ny kommentar']],
         'Attackliste DATA': [AD, ['Sub970002', 'TESTKUNDE CMP A/S', '01-02-2029']]})
with sqlite3.connect(db) as c:
    pass
pc1 = imp.preview(db, c1, 'c1.xlsx'); imp.confirm(db, pc1['token'], choose(pc1))
with sqlite3.connect(db) as c:   # samme kunde i begge filer: kobl aftalen i fil 2 til kunden, så kunden kendes sikkert
    c.execute("INSERT INTO eaa_agreements(scope,sub_id,customer_id) VALUES('real','Sub970002',(SELECT id FROM eaa_customers WHERE name='TESTKUNDE CMP A/S'))")
pc2 = imp.preview(db, c2, 'c2.xlsx')
dcmp = [d for d in pc2['doubts'] if d['kind'] == 'registrering']
cards = dcmp[0]['compare'] if dcmp else []
heads = [[f[0] for f in cd['fields']] for cd in cards]
check(len(cards) == 2 and heads[0] == heads[1] and heads[0][-1] == 'Kilde', f'Begge kort har de samme overskrifter i samme rækkefølge, Kilde sidst ({heads[:1]})')
fileC, progC = (dict(cd['fields']) for cd in cards) if len(cards) == 2 else ({}, {})
check(progC.get('Ansvarlig i filen') == 'Anna' and progC.get('Contract Status') == 'Active' and progC.get('Slutdato') == '2028-09-01'
      and progC.get('Info/noter') == 'Gammel info' and progC.get('Atea KAM') == 'Anna',
      f'Den eksisterende registrering: hver værdi står under sin egen overskrift ({progC})')
check(fileC.get('Info/noter') == 'Ny kommentar' and fileC.get('Atea KAM') == '' and fileC.get('Ansvarlig i filen') == ''
      and fileC.get('Contract Status') == 'Active' and fileC.get('Slutdato') == '2028-09-01',
      f'Felter, en række ikke har, står tomme – intet rykker til en forkert overskrift ({fileC})')
check('c2.xlsx' in fileC.get('Kilde', '') and 'c1.xlsx' in progC.get('Kilde', ''), 'Kilden står under "Kilde" for begge rækker')
imp.cancel(pc2['token'])

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
