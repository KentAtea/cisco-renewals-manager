"""#230 (v1.50.0): Kundematch – debitornummer og -navn fra QS som kundekort og aliasgrundlag.
Kontrollerer ejerens beslutning 1–4 og designspec'en (afsnit 4, 6, 7 og 10) uden server:
 1. helt nyt debitornummer uden mulig kunde -> nyt kundekort med QS-navnet som hovednavn (automatisk ved import)
 2. et debitornummer hører kun til ét kort; flere numre pr. kort; første nummer = hoveddebitor; "Brug som hovednavn"
 3. nyt Debitor Navn på kendt nummer -> nyt hovednavn, gammelt navn som alias, logget; kontakter, noter og koblinger bevaret
    (kortets nøgle ændres ikke); ligner det nye navn præcis en ANDEN kunde -> køen, intet skiftes
 4. køen: én række pr. debitor (eller pr. navn uden nummer), årsagerne, afgørelser genbruges ved næste import, afvist
    forslag kommer ikke igen, Fortryd, Fjern debitornummer, tal i forhåndsvisning = tal i Kundematch efter gemning
 + aflæsning skriver intet, QS-linjer kobles aldrig til Cisco på navn, intet slettes (triggere), forældet afgørelse -> 409.
Kun opdigtede data (TESTKUNDE …, debitor 10001 …). Kør fra repo-roden: python tests/kundematch_230_test.py"""
import os, sys, io, json, sqlite3, datetime, hashlib
from pathlib import Path
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import app, ccwr_lines, renewal, qs, koncern, debitors

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/kundematch_230_test.db')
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
CISCO = [  # (instans, serie, GU, GU-navn, selskab-ID, selskabsnavn)
    ('886001', 'FOCA0001', '900100', 'TESTKUNDE ALFA A/S', '882100', 'TESTKUNDE ALFA A/S'),
    ('886002', 'FOCA0002', '900100', 'TESTKUNDE ALFA A/S', '882100', 'TESTKUNDE ALFA A/S'),
    ('886003', 'FOCA0003', '900200', 'TESTKUNDE DELTA A/S', '882200', 'TESTKUNDE DELTA A/S'),
    ('886004', 'FOCA0004', '900300', 'TESTKUNDE BETA A/S', '882300', 'TESTKUNDE BETA A/S'),
]
def ccwr():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, (inst, ser, gu, gun, ec, ecn) in enumerate(CISCO):
        row = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '8%07d' % i, 'Status': 'ACTIVE',
               'End Date': END.strftime('%d-%b-%Y'), 'PAK/Serial Number': ser, 'Instance Number': inst, 'Service SKU': 'CON-SNT-C9300',
               'Service Level/Offer Type': 'SNT', 'End Customer ID': ec, 'End Customer Name': ecn, 'End Customer GU': gu,
               'End Customer GU Name': gun, 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
        ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
    wb.close()
    p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
ccwr()
renewal.rebuild(db, force=True)

H = list(qs.HEADERS.values())
def xdate(d): return (d - datetime.date(1899, 12, 30)).days
def qrow(inst, ser, debno, name):
    d = {h: '' for h in H}
    d.update({'TableName': 'Service', '[D Item Name]': 'C9300-48P', 'D Service Level': 'SNT', 'Debitor Navn': name, 'Debitor Nummer': debno,
              'Quantity': 1, 'InstansId': inst, 'SerieNummer': ser, '[D Item End Date]': xdate(END), 'Service Ansvarlig': 'Anna',
              'KAM': 'Carl', 'Servicetilstand': 'Tilvalgt'})
    return d
def qs_file(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Sheet1')
    ws.write_row(0, 0, H)
    for i, r in enumerate(rows):
        for j, h in enumerate(H):
            v = r.get(h, '')
            if isinstance(v, (int, float)): ws.write_number(1 + i, j, v)
            else: ws.write_string(1 + i, j, str(v))
    wb.close()
    return b.getvalue()
def imp(rows, name='qs.xlsx'):
    p = qs.preview(db, qs_file(rows), name, 'Anna')
    r = qs.confirm(db, p['token'], 'Anna')
    return p, r
def q1(sql, *a):
    with sqlite3.connect(db) as c: return c.execute(sql, a).fetchone()
def rep(tab='pending', q=''): return debitors.report(db, tab, q, 0, 1000)
def item(key, tab='pending'): return next((r for r in rep(tab)['rows'] if r['key'] == key), None)
def card(key): return koncern.detail(db, key)
def decide(**d): return debitors.decide(db, d, 'Anna')
def snapshot():
    """Tabeller uden for kundekortene, som Kundematch aldrig må ændre."""
    out = {}
    with sqlite3.connect(db) as c:
        for t in ('qs_lines', 'ccwr_lines', 'renewal_rows', 'pmc_rows', 'quotes', 'sub_rows'):
            # #229: renewal_rows.card_key er overblikkets afledte kobling konto -> kundekort (følger Kundematch med vilje)
            cols = '*' if t != 'renewal_rows' else ','.join(x[1] for x in c.execute('PRAGMA table_info(renewal_rows)') if x[1] != 'card_key') or '*'
            try: out[t] = hashlib.sha256(json.dumps(c.execute(f'SELECT {cols} FROM {t} ORDER BY rowid').fetchall(), default=str).encode()).hexdigest()
            except sqlite3.OperationalError: out[t] = None
    return out

# Fil 1 ------------------------------------------------------------------------------------------------------------------
F1 = [qrow('886001', 'FOCA0001', '10001', 'TESTKUNDE ALFA A/S'),      # ligner kortet ALFA (præcis) -> kø
      qrow('886002', 'FOCA0002', '10001', 'TESTKUNDE ALFA A/S'),
      qrow('886099', 'FOCZ0099', '10003', 'TESTKUNDE OMEGA ApS'),     # helt nyt, ingen mulig kunde -> nyt kundekort
      qrow('886097', 'FOCZ0097', '10007', 'TESTKUNDE EPSILON A/S'),   # to navne på samme nummer -> kø
      qrow('886096', 'FOCZ0096', '10007', 'TESTKUNDE ZETA A/S'),
      qrow('886095', 'FOCZ0095', '', 'TESTKUNDE BETTA A/S'),          # mangler nummer -> kø (ligner BETA)
      qrow('886094', 'FOCZ0094', '', 'TESTKUNDE BETTA A/S'),
      qrow('886004', 'FOCA0004', '10009', 'TESTKUNDE BETAA A/S')]     # stavefejl -> ligner BETA -> kø
print('1) Første QS-fil: forhåndsvisning = Kundematch efter gemning')
before = card('GU:900100')
check(before['name'] == 'TESTKUNDE ALFA A/S' and not before['kundematch']['debitors'], 'Før: kortet ALFA har Ciscos navn og intet debitornummer')
p, r = imp(F1)
check(p['debitors'] == {'known': 0, 'created': 1, 'renamed': 0, 'display': 0, 'pending': 4}, f'Forhåndsvisning: 0 kendte · 1 nyt kort · 4 til afklaring (fik {p["debitors"]})')
check(r['debitors'] == p['debitors'], f'Tallene efter gemning = forhåndsvisningen ({r["debitors"]})')
R = rep()
check(R['counts']['pending'] == 4 and R['total'] == 4, 'Kundematch viser 4 rækker – én pr. debitor/navn, ikke pr. QS-linje (8 linjer)')
kinds = {x['key']: x['kind'] for x in R['rows']}
check(kinds.get('D:10001') == 'like1', 'Debitor 10001 (navnet = kortet ALFA): "Ligner en kunde" – intet knyttet automatisk')
check(kinds.get('D:10007') == 'names', 'Debitor 10007 med to navne: "Forskellige navne på samme nummer"')
check(kinds.get('D:10009') == 'like1' and item('D:10009')['candidates'][0]['key'] == 'GU:900300', 'Stavefejl "BETAA" foreslår BETA (ligner)')
check(kinds.get(debitors.name_key('TESTKUNDE BETTA A/S')) == 'missing', 'Navn uden nummer: "Mangler debitornummer" (én række for 2 linjer)')
check(item('D:10001')['lines'] == 2 and R['rows'][0]['lines'] == 2, 'Antal QS-linjer pr. række, flest linjer øverst')
omega = q1("SELECT group_key,is_primary,source FROM cust_debitors WHERE debitor_no='10003' AND removed IS NULL")
check(omega and omega[0].startswith('MAN:') and omega[1] == 1 and omega[2] == 'qs_new', 'Debitor 10003 fik et nyt kundekort (beslutning 1) som hoveddebitor')
oc = card(omega[0])
check(oc['name'] == 'TESTKUNDE OMEGA ApS' and oc['kundematch']['name_from_qs'], 'Det nye kort har Debitor Navn fra QS som hovednavn')
check(q1("SELECT COUNT(*) FROM activity_log WHERE action='debitor_card_created' AND source='import'")[0] == 1, 'Oprettelsen står i aktivitetsloggen (import)')
check(not q1("SELECT 1 FROM cust_debitors WHERE debitor_no IN ('10001','10007','10009')"), 'Usikre debitorer er ikke knyttet til noget kort')
check(q1("SELECT COUNT(*) FROM qs_lines WHERE match_state='matched'")[0] == 3, 'QS-linjerne kobles stadig kun til Cisco på instans/serie (navne ændrer intet)')
lg = [x for x in koncern.list_groups(db, '10003')['groups']]
check(len(lg) == 1 and lg[0]['key'] == omega[0] and lg[0]['debitors'] == ['10003'] and lg[0]['new_from_qs'], 'Kundelisten finder kortet på debitornummer og viser "ny fra QS"')

print('2) Aflæsning skriver intet')
s0 = snapshot(); r0 = q1("SELECT v FROM kundematch_meta WHERE k='rev'")
for _ in range(2):
    rep(); rep('done'); rep('rejected'); card('GU:900100'); debitors.pending_total(db); koncern.list_groups(db, '')
check(snapshot() == s0 and q1("SELECT v FROM kundematch_meta WHERE k='rev'") == r0, 'Liste, kort og tal ændrer ingen data')

print('3) Afgørelser')
with sqlite3.connect(db) as c:
    c.execute("INSERT INTO customer_contacts(customer,group_key,name,email) VALUES('TESTKUNDE ALFA A/S','GU:900100','Anna Testsen','anna@example.com')")
koncern.save_group(db, {'key': 'GU:900100', 'owner': 'Bo', 'notes': 'Testnote ALFA'})
s1 = snapshot()
try:
    decide(key='D:10001', action='link', group_key='GU:900100', kind='like1')
    ok = True
except Exception as e:
    ok = False; print(e)
check(ok and not item('D:10001'), 'Knyt 10001 til ALFA: rækken forsvinder fra Kræver afklaring')
a = card('GU:900100')
check(a['kundematch']['debitors'] == [{'no': '10001', 'name': 'TESTKUNDE ALFA A/S', 'primary': True, 'source': 'kundematch', 'added': T.isoformat()}],
      'Kortet ALFA har debitor 10001 som hoveddebitor')
check(any(x['decision']['action'] == 'link' and x['debitor_no'] == '10001' for x in rep('done')['rows']), 'Afgørelsen står under Afgjort')
try:
    decide(key='D:10001', action='link', group_key='GU:900100', kind='like1'); ok = False
except debitors.Conflict:
    ok = True
check(ok, 'Samme afgørelse igen (fx i to faner) afvises (409) – intet gemmes to gange')
decide(key='D:10009', action='reject', group_key='GU:900300', kind='like1')
check(item('D:10009')['kind'] == 'none' and not item('D:10009')['candidates'], '"Ikke samme kunde": forslaget kommer ikke igen; rækken står som "Ingen kunde valgt"')
check(not q1("SELECT 1 FROM cust_debitors WHERE debitor_no='10009'"), '… og der oprettes intet automatisk')
decide(key=debitors.name_key('TESTKUNDE BETTA A/S'), action='leave', kind='missing')
check(not item(debitors.name_key('TESTKUNDE BETTA A/S')) and len(rep('rejected')['rows']) == 2, '"Lad stå": rækken flyttes til Afvist')
decide(key='D:10007', action='create', name='TESTKUNDE EPSILON A/S', kind='names')
ep = q1("SELECT group_key FROM cust_debitors WHERE debitor_no='10007' AND removed IS NULL")[0]
ec = card(ep)
check(ec['name'] == 'TESTKUNDE EPSILON A/S', '"Opret som ny kunde" med det valgte navn som hovednavn')
check(not item('D:10007'), 'Rækken med to navne er afgjort')
check(snapshot() == s1, 'Afgørelser ændrer hverken QS-linjer, Cisco-linjer, overblikket, PMC, tilbud eller subscriptions')
check(q1("SELECT COUNT(*) FROM activity_log WHERE action='kundematch_decided'")[0] == 4, 'Hver afgørelse står i aktivitetsloggen')
try:
    decide(key='D:10009', action='link', group_key='FINDES:IKKE', kind='none'); ok = False
except ValueError:
    ok = True
check(ok, 'En ukendt kunde afvises')

print('4) Anden QS-fil: navneskift, konflikt og genbrug af afgørelser')
F2 = [qrow('886001', 'FOCA0001', '10001', 'TESTKUNDE ALFA HOLDING A/S'),   # kendt nummer, nyt navn -> automatisk
      qrow('886002', 'FOCA0002', '10001', 'TESTKUNDE ALFA HOLDING A/S'),
      qrow('886099', 'FOCZ0099', '10003', 'TESTKUNDE DELTA A/S'),           # kendt nummer, navnet = en ANDEN kunde -> kø
      qrow('886097', 'FOCZ0097', '10007', 'TESTKUNDE EPSILON A/S'),
      qrow('886096', 'FOCZ0096', '10007', 'TESTKUNDE ZETA A/S'),
      qrow('886095', 'FOCZ0095', '', 'TESTKUNDE BETTA A/S'),
      qrow('886004', 'FOCA0004', '10009', 'TESTKUNDE BETAA A/S')]
p2, r2 = imp(F2, 'qs2.xlsx')
check(p2['debitors'] == r2['debitors'] == {'known': 2, 'created': 0, 'renamed': 1, 'display': 0, 'pending': 2}, f'Forhåndsvisning = gemt: 2 kendte · 1 nyt hovednavn · 2 til afklaring ({r2["debitors"]})')
a2 = card('GU:900100')
check(a2['key'] == 'GU:900100' and a2['name'] == 'TESTKUNDE ALFA HOLDING A/S', 'Beslutning 3: kortet ALFA har nu det nye QS-navn som hovednavn (samme nøgle)')
check(any(x['name'] == 'TESTKUNDE ALFA A/S' and x['source'] == 'previous' for x in a2['kundematch']['aliases']), 'Det gamle hovednavn er gemt som alias ("Tidligere hovednavn")')
check(a2['kundematch']['rename'] == {'old': 'TESTKUNDE ALFA A/S', 'date': T.isoformat()}, 'Kortet viser det automatiske navneskift (30 dage)')
check(len(a2['contacts']) == 1 and a2['owner'] == 'Bo' and a2['notes'] == 'Testnote ALFA' and len(a2['entities']) == 1,
      'Kontakter, ansvarlig, noter og selskaber er uændrede efter navneskiftet')
lg = koncern.list_groups(db, 'TESTKUNDE ALFA A/S')['groups']
check(lg and lg[0]['key'] == 'GU:900100', 'Søgning på det gamle navn finder stadig kortet')
lr = q1("SELECT old_value,new_value,source FROM activity_log WHERE action='debitor_renamed'")
check(lr == ('TESTKUNDE ALFA A/S', 'TESTKUNDE ALFA HOLDING A/S', 'import'), 'Navneskiftet er logget med gammelt og nyt navn')
check(item('D:10003') and item('D:10003')['kind'] == 'conflict' and item('D:10003')['current']['key'] == omega[0],
      'Nyt navn = en ANDEN kunde (DELTA): "Nummer på en anden kunde" – intet skiftet eller flyttet')
check(card(omega[0])['name'] == 'TESTKUNDE OMEGA ApS', '… kortet OMEGA beholder sit navn')
check(not item('D:10007') and not item(debitors.name_key('TESTKUNDE BETTA A/S')), 'Afgørelser genbruges ved næste import (10007 og navnet uden nummer)')
check(item('D:10009')['kind'] == 'none', 'Det afviste forslag kommer ikke igen ved næste import')
decide(key='D:10003', action='keep', kind='conflict')
check(not item('D:10003') and card(omega[0])['name'] == 'TESTKUNDE OMEGA ApS', '"Behold hos OMEGA": rækken går til Afvist, navnet skiftes ikke')
p3, r3 = imp(F2, 'qs3.xlsx')
check(r3['debitors']['pending'] == 1 and r3['debitors']['renamed'] == 0, 'Tredje import: "Behold" huskes – kun 10009 står i køen')

print('5) Kundekortet: flere debitornumre, hovednavn og Fjern')
decide(key='D:10009', action='link', group_key='GU:900100', kind='none')
a3 = card('GU:900100')
check([d['no'] for d in a3['kundematch']['debitors']] == ['10001', '10009'] and a3['name'] == 'TESTKUNDE ALFA HOLDING A/S',
      'Et kort kan have flere debitornumre; det første er stadig hoveddebitor (hovednavnet ændres ikke)')
try:
    decide(key='D:10009', action='link', group_key='GU:900300', kind='none'); ok = False
except debitors.Conflict:
    ok = True
check(ok, 'Et debitornummer kan ikke knyttes til to kort')
debitors.card_action(db, {'action': 'primary', 'group_key': 'GU:900100', 'debitor_no': '10009'}, 'Anna')
check(card('GU:900100')['name'] == 'TESTKUNDE BETAA A/S', '"Brug som hovednavn" skifter hovedNAVNET til den anden debitors navn')
debitors.card_action(db, {'action': 'primary', 'group_key': 'GU:900100', 'debitor_no': '10001'}, 'Anna')
debitors.card_action(db, {'action': 'remove', 'group_key': 'GU:900100', 'debitor_no': '10009'}, 'Anna')
check([d['no'] for d in card('GU:900100')['kundematch']['debitors']] == ['10001'] and item('D:10009'), '"Fjern…": nummeret går tilbage til Kundematch')
check(q1("SELECT removed_by FROM cust_debitors WHERE debitor_no='10009' AND removed IS NOT NULL")[0] == 'Anna', 'Den fjernede kobling er bevaret som historik (tid og person)')
debitors.card_action(db, {'action': 'alias_add', 'group_key': 'GU:900100', 'alias': 'ALFA Koncern'}, 'Anna')
al = [x for x in card('GU:900100')['kundematch']['aliases'] if x['name'] == 'ALFA Koncern']
check(al and al[0]['removable'] and al[0]['label'] == 'Tilføjet af en bruger', 'Tilføj alias: vises med kilden "Tilføjet af en bruger" og kan fjernes')
prev = [x for x in card('GU:900100')['kundematch']['aliases'] if x['source'] == 'previous']
try:
    debitors.card_action(db, {'action': 'alias_remove', 'group_key': 'GU:900100', 'id': prev[0]['id']}, 'Anna'); ok = False
except ValueError:
    ok = True
check(ok, 'Et alias fra programmet (tidligere hovednavn) kan ikke fjernes')
debitors.card_action(db, {'action': 'alias_remove', 'group_key': 'GU:900100', 'id': al[0]['id']}, 'Anna')
check(not [x for x in card('GU:900100')['kundematch']['aliases'] if x['name'] == 'ALFA Koncern'], 'Brugerens alias er fjernet (markeret)')

print('6) Fortryd')
d1 = next(x for x in rep('done')['rows'] if x['debitor_no'] == '10001')
decide(action='undo', decision=d1['decision']['id'])
check(item('D:10001') and not card('GU:900100')['kundematch']['debitors'], 'Fortryd i Afgjort: koblingen fjernes, og debitoren står igen i Kræver afklaring')
check(card('GU:900100')['name'] == 'TESTKUNDE ALFA A/S' and card('GU:900100')['contacts'], 'Kortet har igen Ciscos navn – kontakten er der stadig')
check(debitors.pending_for_group(db, 'GU:900100') == 1 and debitors.pending_for_group(db, 'GU:900200') == 0,
      'Antal i Kundematch, der ligner kortet (til advarslen på kortet): ALFA 1, DELTA 0')
rj = next(x for x in rep('rejected')['rows'] if x['decision']['action'] == 'keep')
decide(action='undo', decision=rj['decision']['id'])
check(item('D:10003') and item('D:10003')['kind'] == 'conflict', 'Fortryd afvisning: rækken står igen i Kræver afklaring')
try:
    decide(action='undo', decision=rj['decision']['id']); ok = False
except debitors.Conflict:
    ok = True
check(ok, 'En afgørelse kan kun fortrydes én gang')
decide(key='D:10003', action='move', group_key='GU:900200', kind='conflict')
check(q1("SELECT group_key FROM cust_debitors WHERE debitor_no='10003' AND removed IS NULL")[0] == 'GU:900200', '"Flyt til anden kunde": nummeret hører nu til DELTA')
check(card(omega[0])['key'] == omega[0] and not card(omega[0])['kundematch']['debitors'], 'Det tidligere kort bevares (intet slettes) – uden nummeret')

print('7) Intet slettes')
for t in ('cust_debitors', 'cust_name_aliases', 'cust_match_decisions'):
    try:
        with sqlite3.connect(db) as c: c.execute(f'DELETE FROM {t}')
        ok = False
    except sqlite3.DatabaseError:
        ok = True
    check(ok, f'{t} kan ikke slettes (trigger)')

print('8) Sammenligning af navne')
check(debitors.core('TESTKUNDE ALFA A/S') == debitors.core('Testkunde Alfa ApS') == 'testkunde alfa', 'Juridisk form og store/små bogstaver tæller ikke')
check(debitors.core('Ærø Østkyst A/S') == 'aeroe ostkyst' or debitors.core('Ærø Østkyst A/S') == debitors.core('aero ostkyst as'), 'Æ, ø og å sammenlignes ens')

print('9) Review af PR #237')
# Codex P1: et navn med én stavefejl i sit eneste betydende ord skal findes som mulig kunde – ikke give et nyt kundekort
kd = {'groups': {'GU:1': {'name': 'ALFA A/S', 'gu': '1', 'entities': set(), 'names': set()}}, 'stored': {}, 'entities': {}}
res = debitors.analyze(kd, [('20001', 'ALFAA ApS', 1)], {}, set(), [], {}, {})
check([(i['key'], i['kind']) for i in res['items']] == [('D:20001', 'like1')] and not res['auto'],
      'Ét ord med stavefejl ("ALFAA ApS" ~ "ALFA A/S"): forslag i Kundematch, intet nyt kundekort')
res = debitors.analyze(kd, [('20002', 'OMEGA ApS', 1)], {}, set(), [], {}, {})
check(not res['items'] and [a['kind'] for a in res['auto']] == ['create'], 'Et navn uden lighed får stadig et nyt kundekort')
# Forudvalget (hastighed) må aldrig udelade et kort, som close() ville foreslå – sammenlignet med en fuld gennemgang
import random, time
rnd = random.Random(230)
W = ['testkunde', 'nordisk', 'service', 'teknik', 'region', 'data', 'byg', 'energi', 'it', 'net']
fake = lambda: ' '.join(rnd.choice(W) for _ in range(rnd.randint(1, 3))) + ' ' + ''.join(rnd.choice('abcdefghijklmnop') for _ in range(rnd.randint(2, 7))) + ' A/S'
kd2 = {'groups': {f'GU:{i}': {'name': fake(), 'gu': str(i), 'entities': set(), 'names': set()} for i in range(400)}, 'stored': {}, 'entities': {}}
cards = debitors.Cards(kd2, {}, {})
t0, miss = time.time(), 0
for _ in range(400):
    n = fake(); cr = debitors.core(n)
    full = {k for k, cs in cards.cores.items() if any(c == cr or debitors.close(cr, c) for c in cs)}
    miss += len(full - {k for k, _ in cards.similar(n)})
check(miss == 0, f'Forudvalget af kandidater udelader intet forslag i forhold til en fuld gennemgang (400 × 400 opdigtede navne, {miss} mangler)')
# AFL-237-4 (P1): stavefejl i begge ender af ordet ('abcdefghij' ~ 'xbcdefghix', forhold 0,8) – ingen fælles kant
kd3 = {'groups': {'GU:9': {'name': 'ABCDEFGHIJ A/S', 'gu': '9', 'entities': set(), 'names': set()}}, 'stored': {}, 'entities': {}}
check(debitors.close('abcdefghij', 'xbcdefghix'), 'close() godkender parret "abcdefghij" / "xbcdefghix" (forhold 0,8)')
res = debitors.analyze(kd3, [('20003', 'XBCDEFGHIX ApS', 1)], {}, set(), [], {}, {})
check([(i['key'], i['kind']) for i in res['items']] == [('D:20003', 'like1')] and not res['auto'],
      'Stavefejl i begge ender ("XBCDEFGHIX ApS" ~ "ABCDEFGHIJ A/S"): forslag i Kundematch, intet nyt kundekort')
# Samme sammenligning med fuld gennemgang – nu med stavefejl i begge ender og midt i ordene (de svære tilfælde for et indeks)
def typo(w):
    w = list(w)
    for _ in range(rnd.randint(1, 2)):
        i = rnd.choice([0, len(w) - 1, rnd.randrange(len(w))])
        w[i] = rnd.choice('abcdefghijklmnopqrstuvwxyz')
    return ''.join(w)
base = [''.join(rnd.choice('abcdefghijklmnop') for _ in range(rnd.randint(4, 12))) for _ in range(300)]
kd4 = {'groups': {f'GU:{i}': {'name': rnd.choice(['', 'nordisk ', 'region ']) + b + ' A/S', 'gu': str(i), 'entities': set(), 'names': set()}
                  for i, b in enumerate(base)}, 'stored': {}, 'entities': {}}
cards4 = debitors.Cards(kd4, {}, {})
miss = found = 0
for b in base:
    n = rnd.choice(['', 'nordisk ', 'region ']) + typo(b) + ' ApS'; cr = debitors.core(n)
    full = {k for k, cs in cards4.cores.items() if any(c == cr or debitors.close(cr, c) for c in cs)}
    got = {k for k, _ in cards4.similar(n)}
    miss += len(full - got); found += len(full)
check(miss == 0 and found > 100, f'Stavefejl i ender og midt i ord: forudvalget = fuld gennemgang ({found} forslag, {miss} mangler)')
# AFL-237-2 (P2): kendt nummer med to navne – et andet kort vælges = flytning (link afvises, move lykkes og genbruges)
F3 = [r for r in F2 if r['InstansId'] != '886099'] + [qrow('886099', 'FOCZ0099', '10003', 'TESTKUNDE DELTA A/S'),
                                                        qrow('886098', 'FOCZ0098', '10003', 'TESTKUNDE DELTA SYD A/S')]
imp(F3, 'qs4.xlsx')
it = item('D:10003')
check(it and it['kind'] == 'names' and it['current']['key'] == 'GU:900200', 'Debitor 10003 (hos DELTA) med to navne: "Forskellige navne på samme nummer"')
try:
    decide(key='D:10003', action='link', group_key='GU:900300', name='TESTKUNDE DELTA SYD A/S', kind='names'); ok = False
except debitors.Conflict:
    ok = True
check(ok, '"Knyt" til et andet kort afvises – nummeret hører allerede til DELTA (intet flyttes stiltiende)')
decide(key='D:10003', action='move', group_key='GU:900300', name='TESTKUNDE DELTA SYD A/S', kind='names')
check(q1("SELECT group_key,qs_name FROM cust_debitors WHERE debitor_no='10003' AND removed IS NULL") == ('GU:900300', 'TESTKUNDE DELTA SYD A/S')
      and not item('D:10003'), 'Bekræftet flytning: nummeret og det valgte navn hører nu til BETA, rækken er afgjort')
check(any(a['name'] == 'TESTKUNDE DELTA A/S' and a['source'] == 'kundematch' for a in card('GU:900300')['kundematch']['aliases']),
      'Det andet navn er alias på det nye kort')
p5, r5 = imp(F3, 'qs5.xlsx')
check(not item('D:10003') and r5['debitors'] == p5['debitors'], 'Afgørelsen genbruges ved næste import')

print()
if fails:
    print(f'{len(fails)} FEJL'); sys.exit(1)
print('ALLE OK')
