"""#54 (v1.40.0): fjern importerede EA-data sikkert – uden server. Kun syntetiske data (ea_demo.py: TESTKUNDE …, example.com).
Kontrollerer: kun poster, der med sikkerhed udelukkende stammer fra de valgte importer, fjernes; manuelle rettelser,
noter/opgaver og andre kilder bevares med årsag; intet uden for EA-tabellerne ændres; kontrolnøgle, alt eller intet,
gentagelse, genimport, ventende import gøres ugyldig, kilder uden entydig import bevares.
Kør fra repo-roden: python tests/ea_remove_test.py"""
import os, sys, json, sqlite3, time
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import dktime, ea_accounts as eaa, ea_import as imp, ea_demo, ea_remove as rem, activity

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
def raises(fn, exc=ValueError):
    try:
        fn(); return ''
    except exc as e:
        return str(e) or 'fejl'
T = dktime.today()
os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/ea_remove.db')
ACK = {'ack:columns': True}
A, B = ea_demo.build_mapping(T), ea_demo.build_attack(T)
EATABLES = ('eaa_customers', 'eaa_agreements', 'eaa_opps', 'eaa_mapregs', 'eaa_umbrella', 'eaa_raw', 'eaa_activities')


def fresh():
    for x in (db, db + '-wal', db + '-shm'):
        if os.path.exists(x): os.remove(x)
    with sqlite3.connect(db) as c:
        eaa.setup(c); activity.setup(c)
        # Fælles data uden for EA, som aldrig må ændres
        c.execute('CREATE TABLE sub_rows (sub_id TEXT PRIMARY KEY,customer TEXT,offer TEXT,agent TEXT,status TEXT,notice TEXT,renewal TEXT,end TEXT,start TEXT,currency TEXT,monthly TEXT,po TEXT,cisco_status TEXT)')
        c.execute("INSERT INTO sub_rows(sub_id,customer,offer,status) VALUES('Sub900001','TESTKUNDE ALFA A/S','Cisco EA 3.0 Networking','Booket')")
        c.execute('CREATE TABLE quotes (id INTEGER PRIMARY KEY, kind TEXT, name TEXT, draft TEXT, lines TEXT)')
        c.execute("INSERT INTO quotes(kind,name,draft,lines) VALUES('ea','TESTKUNDE EPSILON A/S','EA-1','[]')")
        c.execute('CREATE TABLE ccwr_lines (line_key TEXT, contract_id TEXT, end_customer_name TEXT)')
        c.execute("INSERT INTO ccwr_lines VALUES('L1','Sub900004','TESTKUNDE EPSILON A/S')")
        c.execute('CREATE TABLE app_settings (key TEXT PRIMARY KEY, value TEXT NOT NULL)')
        c.execute("INSERT INTO app_settings VALUES('x','y')")


def q(sql, *a):
    with sqlite3.connect(db) as c: return c.execute(sql, a).fetchall()
def counts():
    return {t: q(f"SELECT COUNT(*) FROM {t} WHERE scope='real'")[0][0] for t in EATABLES}
def others():
    with sqlite3.connect(db) as c:
        return {t: c.execute(f'SELECT * FROM {t} ORDER BY 1').fetchall() for t in ('sub_rows', 'quotes', 'ccwr_lines', 'app_settings')}
def run(blob, fn, scope='real', link=True, choices=None):
    p = imp.preview(db, blob, fn, scope)
    ch = {x['id']: 0 for x in p['conflicts']}
    ch.update({x['id']: next((c['id'] for c in x['candidates'] if c.get('same_name')), 'new') if link and x['kind'] == 'kunde' else 'new' for x in p['doubts']})
    ch.update(ACK); ch.update(choices or {})
    r = imp.confirm(db, p['token'], ch)
    time.sleep(1.1)        # importer i hvert sit sekund (tidspunktet er en del af kilden)
    return r
def cust(name):
    r = q("SELECT id FROM eaa_customers WHERE scope='real' AND name=?", name)
    return r[0][0] if r else None
def agr(sid):
    return bool(q("SELECT 1 FROM eaa_agreements WHERE scope='real' AND UPPER(sub_id)=?", sid.upper()))
def tbl(pv, t):
    return next(x for x in pv['tables'] if x['table'] == t)
def reasons(pv, t):
    return {r['reason']: r['examples'] for r in tbl(pv, t)['kept_reasons']}


print('1) Importlisten: filtype, filnavn, tidspunkt – og filtypen gemmes fra v1.40.0:')
fresh()
ra = run(A, 'A.xlsx'); rb = run(B, 'B.xlsx')
L = rem.imports(db)['imports']
check([i['filename'] for i in L] == ['B.xlsx', 'A.xlsx'] and [i['format_label'] for i in L] == ['Kunde attackliste FY27', 'EA Account Mapping'],
      f'Nyeste først med filtype ({[(i["filename"], i["format_label"]) for i in L]})')
src = json.loads(q("SELECT src FROM eaa_customers WHERE name='TESTKUNDE EPSILON A/S'")[0][0])
check(src.get('import_id') == rb['import_id'], 'Nye kilder kender deres import (import_id)')
prov = json.loads(q("SELECT prov FROM eaa_agreements WHERE UPPER(sub_id)='SUB900001'")[0][0])
check(sorted({p['import_id'] for p in prov}) == sorted([ra['import_id'], rb['import_id']]), 'Aftalens kilder har begge importers id')

print('2) Fjern kun B (attackliste) – kun det, der udelukkende stammer fra B:')
before_c, before_o = counts(), others()
pv = rem.preview(db, 'real', [rb['import_id']])
check(counts() == before_c and others() == before_o, 'Forhåndsvisningen ændrer intet')
check('TESTKUNDE EPSILON A/S' in tbl(pv, 'eaa_customers')['remove_examples'], 'EPSILON (kun i B) fjernes')
rc = reasons(pv, 'eaa_customers')
check('TESTKUNDE ALFA A/S' in rc.get('Oprettet af en anden import', []), f'ALFA (oprettet af A) bevares med årsag ({rc})')
ra_ = reasons(pv, 'eaa_agreements')
check(any('Sub900001' in e for e in ra_.get('Stammer også fra en anden import', [])), f'Sub900001 (i begge filer) bevares ({ra_})')
check(any(e.startswith('Sub900004') for e in tbl(pv, 'eaa_agreements')['remove_examples']), 'Sub900004 (kun i B) fjernes')
check(pv['raw'] == 2 and not pv['all_imports'], f'B\'s rå salgsrækker fjernes ({pv["raw"]}); ikke alle importer')
check('Angiv' in raises(lambda: rem.execute(db, 'real', [rb['import_id']], pv['key'], '')) or 'årsag' in raises(lambda: rem.execute(db, 'real', [rb['import_id']], pv['key'], '')),
      'Fjernelse kræver en årsag')
r = rem.execute(db, 'real', [rb['import_id']], pv['key'], 'Testdata ud', actor='Anna')
after = counts()
check(cust('TESTKUNDE EPSILON A/S') is None and cust('TESTKUNDE ALFA A/S') and agr('Sub900001') and not agr('Sub900004'),
      'EPSILON og Sub900004 er væk; ALFA og Sub900001 er bevaret')
check(after['eaa_raw'] == before_c['eaa_raw'] - 2 and r['removed']['eaa_raw'] == 2, 'Rå rækker fra B er fjernet')
check(others() == before_o, 'Intet uden for EA-tabellerne er ændret (subscriptions, tilbud, Cisco-linjer, indstillinger)')
imps = {i['id']: i for i in rem.imports(db)['imports']}
check(imps[rb['import_id']]['removed'] and imps[rb['import_id']]['removed_by'] == 'Anna' and imps[rb['import_id']]['remove_reason'] == 'Testdata ud'
      and not imps[ra['import_id']]['removed'], 'Importen er markeret som fjernet (ikke slettet) med person og årsag')
lg = q("SELECT actor,reason,details FROM activity_log WHERE action='ea_import_removed'")
check(len(lg) == 1 and lg[0][0] == 'Anna' and lg[0][1] == 'Testdata ud' and '"fjernet"' in lg[0][2], 'Én hændelse i aktivitetsloggen med omfang og resultat')

print('3) Gentagelse og genimport:')
check('allerede fjernet' in raises(lambda: rem.preview(db, 'real', [rb['import_id']])), 'Samme import kan ikke fjernes igen')
rb2 = run(B, 'B.xlsx')
check(cust('TESTKUNDE EPSILON A/S') and agr('Sub900004') and len(rem.imports(db)['imports']) == 3, 'Samme fil kan importeres igen bagefter')

print('4) Ventende EA-import gøres ugyldig ved fjernelse:')
pend = imp.preview(db, B, 'B-igen.xlsx')
pv = rem.preview(db, 'real', [rb2['import_id']])
rem.execute(db, 'real', [rb2['import_id']], pv['key'], 'Test')
check('udløbet' in raises(lambda: imp.confirm(db, pend['token'], {**ACK, **{x['id']: 0 for x in pend['conflicts']}})), 'Den ventende import skal vælges igen')
rb3 = run(B, 'B3.xlsx')

print('5) Manuelle rettelser, noter og opgaver bevares – også når alle importer fjernes:')
eps = cust('TESTKUNDE EPSILON A/S')
with sqlite3.connect(db) as c:
    eaa.add_activity(c, {'customer_id': eps, 'kind': 'note', 'text': 'Syntetisk note', 'scope': 'real'}, 'Anna')
gam = cust('TESTKUNDE GAMMA A/S')
with sqlite3.connect(db) as c:
    eaa.update_customer(c, {'id': gam, 'owner': 'Bo', 'scope': 'real'}, 'Anna')
opp = q("SELECT id FROM eaa_opps WHERE scope='real' AND source='import' ORDER BY id LIMIT 1")[0][0]
with sqlite3.connect(db) as c:
    eaa.save_opp(c, {'id': opp, 'status': 'Vundet', 'scope': 'real'}, 'Anna')
with sqlite3.connect(db) as c:
    man = eaa.create_customer(c, {'name': 'TESTKUNDE MANUEL A/S', 'scope': 'real'}, 'Anna')
live = [i['id'] for i in rem.imports(db)['imports'] if not i['removed']]
pv = rem.preview(db, 'real', live)
rc = reasons(pv, 'eaa_customers')
check(pv['all_imports'], 'Alle tilbageværende importer er valgt')
check('TESTKUNDE EPSILON A/S' in rc.get('Har noter eller opgaver', []), f'Kunde med note bevares ({rc})')
check(any('GAMMA' in n for n in rc.get('Rettet manuelt', [])), 'Kunde rettet manuelt bevares')
check(any('Rettet manuelt' == r for r in reasons(pv, 'eaa_opps')), f'Mulighed rettet manuelt bevares ({reasons(pv, "eaa_opps")})')
check(tbl(pv, 'eaa_mapregs')['kept'] == 0 and tbl(pv, 'eaa_umbrella')['kept'] == 0 and tbl(pv, 'eaa_umbrella')['remove'] > 0,
      'Registreringer og umbrella fjernes, når alle importer fjernes')
ex_acts = q("SELECT COUNT(*) FROM eaa_activities WHERE scope='real'")[0][0]
rem.execute(db, 'real', live, pv['key'], 'Alt ud')
check(cust('TESTKUNDE EPSILON A/S') and cust('TESTKUNDE GAMMA A/S') and cust('TESTKUNDE MANUEL A/S') and q("SELECT COUNT(*) FROM eaa_activities WHERE scope='real'")[0][0] == ex_acts,
      'Kunder med note/manuelle rettelser og manuelt oprettede kunder samt alle noter er bevaret')
check(q('SELECT COUNT(*) FROM eaa_opps WHERE id=?', opp)[0][0] == 1, 'Den manuelt rettede mulighed er bevaret')
left_c = {r[0] for r in q("SELECT name FROM eaa_customers WHERE scope='real'")}
opp_cust = q('SELECT c.name FROM eaa_opps o JOIN eaa_customers c ON c.id=o.customer_id WHERE o.id=?', opp)[0][0]
check(any(opp_cust == n for n in rc.get('Har bevarede muligheder', [])), f'Kunden bag den bevarede mulighed bevares ({opp_cust})')
check(left_c == {'TESTKUNDE EPSILON A/S', 'TESTKUNDE GAMMA A/S', 'TESTKUNDE MANUEL A/S', opp_cust},
      f'Alle øvrige importerede kunder er væk ({sorted(left_c)})')
cards = eaa.cards(db, 'real')
check(cards['cards'][0]['count'] == len(left_c), 'EA-forsidens tal følger med')
check(others() == before_o, 'Stadig intet ændret uden for EA')

print('6) Forældet forhåndsvisning (409) og alt eller intet:')
fresh()
ra = run(A, 'A.xlsx'); rb = run(B, 'B.xlsx')
pv = rem.preview(db, 'real', [rb['import_id']])
with sqlite3.connect(db) as c:
    eaa.add_activity(c, {'customer_id': cust('TESTKUNDE EPSILON A/S'), 'kind': 'note', 'text': 'Ny note imens', 'scope': 'real'}, 'Bo')
b0 = counts()
check('ændret siden forhåndsvisningen' in raises(lambda: rem.execute(db, 'real', [rb['import_id']], pv['key'], 'Test'), rem.Stale) and counts() == b0,
      'En ændring imellem giver "vis igen" – intet ændret')
pv = rem.preview(db, 'real', [rb['import_id']])
check('TESTKUNDE EPSILON A/S' in reasons(pv, 'eaa_customers').get('Har noter eller opgaver', []), 'Ny forhåndsvisning: kunden bevares nu')
check(raises(lambda: rem.execute(db, 'real', [rb['import_id']], pv['key'], 'Test', fail_after=3), RuntimeError) and counts() == b0
      and not any(i['removed'] for i in rem.imports(db)['imports']) and not q("SELECT 1 FROM activity_log WHERE action='ea_import_removed'"),
      'Fejl midt i fjernelsen: intet er ændret, importen er ikke markeret, ingen hændelse')
check('findes ikke' in raises(lambda: rem.preview(db, 'real', [999])) and 'mindst én' in raises(lambda: rem.preview(db, 'real', [])), 'Ukendt eller ingen import afvises')

print('7) Demodatasættet og andre datasæt røres ikke:')
ea_demo.load(db, 'Anna')
demo0 = {t: q(f"SELECT COUNT(*) FROM {t} WHERE scope='demo'")[0][0] for t in EATABLES}
pv = rem.preview(db, 'real', [ra['import_id'], rb['import_id']])
rem.execute(db, 'real', [ra['import_id'], rb['import_id']], pv['key'], 'Alt ud')
check({t: q(f"SELECT COUNT(*) FROM {t} WHERE scope='demo'")[0][0] for t in EATABLES} == demo0, 'Demodata er urørt')
check('findes ikke' in raises(lambda: rem.preview(db, 'demo', [ra['import_id']])), 'En rigtig import kan ikke vælges i demodatasættet')

print('8) Ældre import: kilde uden import_id og uden entydigt (filnavn, tidspunkt) bevares:')
fresh()
ra = run(A, 'A.xlsx'); ra2 = run(A, 'A.xlsx')        # samme fil to gange (genimport)
with sqlite3.connect(db) as c:   # som før v1.40.0: ingen import_id og ingen filtype; begge importer får samme tidspunkt
    for t, col in (('eaa_customers', 'src'), ('eaa_opps', 'src'), ('eaa_mapregs', 'src'), ('eaa_umbrella', 'src')):
        for rid, v in c.execute(f'SELECT id,{col} FROM {t}').fetchall():
            d = json.loads(v or '{}'); d.pop('import_id', None)
            c.execute(f'UPDATE {t} SET {col}=? WHERE id=?', (json.dumps(d), rid))
    for rid, v in c.execute('SELECT id,prov FROM eaa_agreements').fetchall():
        c.execute('UPDATE eaa_agreements SET prov=? WHERE id=?', (json.dumps([{k: x for k, x in p.items() if k != 'import_id'} for p in json.loads(v)]), rid))
    c.execute("UPDATE eaa_imports SET format=''")
L = rem.imports(db)['imports']
check(all('udledt af fanenavnene' in i['format_label'] for i in L), f'Filtypen udledes for ældre importer ({[i["format_label"] for i in L]})')
pv = rem.preview(db, 'real', [ra2['import_id']])
check(tbl(pv, 'eaa_mapregs')['remove'] == 0 and 'Kan også stamme fra en tidligere gemt import' in ' '.join(reasons(pv, 'eaa_mapregs')),
      f'Registreringer fra genimporten bevares – en ældre import kan have leveret dem ({reasons(pv, "eaa_mapregs")})')
check(tbl(pv, 'eaa_customers')['remove'] == 0, 'Kunder oprettet af den første import bevares ved fjernelse af genimporten')
with sqlite3.connect(db) as c:
    t0 = c.execute('SELECT imported FROM eaa_imports WHERE id=?', (ra['import_id'],)).fetchone()[0]
    c.execute('UPDATE eaa_imports SET imported=? WHERE id=?', (t0, ra2['import_id']))
pv = rem.preview(db, 'real', [ra['import_id']])
check(pv['total_remove'] == pv['raw'], f'Uden entydig kilde fjernes intet (kun rå rækker med importens id: {pv["total_remove"]})')

print('9) Afkortet kildeliste (50) bevares:')
fresh()
ra = run(A, 'A.xlsx')
with sqlite3.connect(db) as c:
    rid, v = c.execute("SELECT id,prov FROM eaa_agreements WHERE UPPER(sub_id)='SUB900002'").fetchone()
    p0 = json.loads(v)[0]
    c.execute('UPDATE eaa_agreements SET prov=? WHERE id=?', (json.dumps([p0] * 50), rid))
pv = rem.preview(db, 'real', [ra['import_id']])
check(any('Sub900002' in e for e in reasons(pv, 'eaa_agreements').get('Kildelisten er afkortet – ældre kilder kendes ikke', [])),
      'En aftale med 50 kilder bevares (ældre kilder kan være skåret af)')

print('10) Mellemliggende import, der bliver tilbage (review AFL-106-2 fund 1):')
for legacy in (False, True):
    fresh()
    ia, ib, ic = run(A, 'A.xlsx'), run(A, 'B.xlsx'), run(A, 'C.xlsx')     # samme fil tre gange; B skal blive
    if legacy:   # som før v1.40.0: ingen import_id på kilderne
        with sqlite3.connect(db) as c:
            for t in ('eaa_customers', 'eaa_opps', 'eaa_mapregs', 'eaa_umbrella'):
                for rid, v in c.execute(f'SELECT id,src FROM {t}').fetchall():
                    d = json.loads(v or '{}'); d.pop('import_id', None)
                    c.execute(f'UPDATE {t} SET src=? WHERE id=?', (json.dumps(d), rid))
            for rid, v in c.execute('SELECT id,prov FROM eaa_agreements').fetchall():
                c.execute('UPDATE eaa_agreements SET prov=? WHERE id=?', (json.dumps([{k: x for k, x in p.items() if k != 'import_id'} for p in json.loads(v)]), rid))
    tag = ' (ældre kilder uden import_id)' if legacy else ''
    c0 = counts()
    pv = rem.preview(db, 'real', [ia['import_id'], ic['import_id']])
    check(tbl(pv, 'eaa_customers')['remove'] == 0 and tbl(pv, 'eaa_opps')['remove'] == 0,
          f'Forhåndsvisning: ingen kunder eller muligheder fjernes, når B også kan have leveret dem{tag} ({tbl(pv, "eaa_customers")["remove"]}, {tbl(pv, "eaa_opps")["remove"]})')
    why = set(reasons(pv, 'eaa_customers')) | set(reasons(pv, 'eaa_opps'))
    check(any('import, der ikke fjernes' in w for w in why), f'Begrundelsen nævner den import, der bliver tilbage{tag} ({why})')
    rem.execute(db, 'real', [ia['import_id'], ic['import_id']], pv['key'], 'Test')
    c1 = counts()
    check(c1['eaa_customers'] == c0['eaa_customers'] and c1['eaa_opps'] == c0['eaa_opps'],
          f'Efter fjernelse: B\'s kunder og muligheder er bevaret{tag} ({c0["eaa_customers"]}→{c1["eaa_customers"]}, {c0["eaa_opps"]}→{c1["eaa_opps"]})')
    check(not [i for i in rem.imports(db)['imports'] if i['id'] == ib['import_id'] and i['removed']], f'B er stadig aktiv{tag}')
    opp_c = {r[0] for r in q("SELECT customer_id FROM eaa_opps WHERE scope='real'")}
    check(opp_c <= {r[0] for r in q("SELECT id FROM eaa_customers WHERE scope='real'")}, f'Bevarede muligheder har deres kunde{tag}')

print('11) Markér som fjernet, selv om alt bevares (review AFL-106-2 fund 2):')
fresh()
ia, ib = run(A, 'A.xlsx'), run(A, 'B.xlsx')
c0 = counts()
pv = rem.preview(db, 'real', [ia['import_id']])
check(pv['total_remove'] == 0 and pv['total_kept'] > 0, f'A: intet kan fjernes sikkert, alt bevares ({pv["total_remove"]}, {pv["total_kept"]})')
r = rem.execute(db, 'real', [ia['import_id']], pv['key'], 'Kun markering')
st = {i['id']: i['removed'] for i in rem.imports(db)['imports']}
check(st[ia['import_id']] and not st[ib['import_id']] and counts() == c0 and sum(r['removed'].values()) == 0,
      'A er markeret som fjernet, B er aktiv, og alle data er uændrede')

print('12) Forhåndsvisning gemt senere end en anden import (review AFL-106-4):')
def confirm_plan(p, link=True):
    ch = {x['id']: 0 for x in p['conflicts']}
    ch.update({x['id']: next((c['id'] for c in x['candidates'] if c.get('same_name')), 'new') if link and x['kind'] == 'kunde' else 'new' for x in p['doubts']})
    ch.update(ACK)
    return imp.confirm(db, p['token'], ch)
for legacy in (False, True):
    fresh()
    ia = run(A, 'A.xlsx')
    pc = imp.preview(db, A, 'C.xlsx'); time.sleep(1.1)       # C forhåndsvises – men gemmes først efter B
    ib = run(A, 'B.xlsx')                                     # B forhåndsvises og gemmes
    ic = confirm_plan(pc)                                     # gemmerækkefølge A→B→C, tidsstempler A→C→B
    if legacy:
        with sqlite3.connect(db) as c:
            for t in ('eaa_customers', 'eaa_opps', 'eaa_mapregs', 'eaa_umbrella'):
                for rid, v in c.execute(f'SELECT id,src FROM {t}').fetchall():
                    d = json.loads(v or '{}'); d.pop('import_id', None)
                    c.execute(f'UPDATE {t} SET src=? WHERE id=?', (json.dumps(d), rid))
            for rid, v in c.execute('SELECT id,prov FROM eaa_agreements').fetchall():
                c.execute('UPDATE eaa_agreements SET prov=? WHERE id=?', (json.dumps([{k: x for k, x in p.items() if k != 'import_id'} for p in json.loads(v)]), rid))
    tag = ' (ældre kilder uden import_id)' if legacy else ''
    c0 = counts()
    pv = rem.preview(db, 'real', [ia['import_id'], ic['import_id']])
    gone = {t: tbl(pv, t)['remove'] for t in ('eaa_customers', 'eaa_opps', 'eaa_mapregs', 'eaa_umbrella')}
    check(not any(gone.values()), f'Forhåndsvisning: B\'s kunder, muligheder, registreringer og umbrella bevares{tag} ({gone})')
    rem.execute(db, 'real', [ia['import_id'], ic['import_id']], pv['key'], 'Test')
    c1 = counts()
    check(all(c1[t] == c0[t] for t in ('eaa_customers', 'eaa_opps', 'eaa_mapregs', 'eaa_umbrella')),
          f'Efter fjernelse er B\'s bidrag intakt{tag} ({c0} → {c1})')

print('13) Igangværende importbekræftelse under en fjernelse (review AFL-106-6):')
import threading, zipfile, io
def rename(blob, pairs):
    """Ny, særskilt syntetisk fil: tekster erstattes i arbejdsbogens XML (fx TESTKUNDE → TESTKUNDE NY)."""
    zi, out = zipfile.ZipFile(io.BytesIO(blob)), io.BytesIO()
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zo:
        for n in zi.namelist():
            d = zi.read(n)
            if n.endswith('.xml'):
                for a, b in pairs:
                    d = d.replace(a.encode(), b.encode())
            zo.writestr(n, d)
    return out.getvalue()
Dblob = rename(A, [('TESTKUNDE ', 'TESTKUNDE NY '), ('Sub900', 'Sub800')])
SNAP = ('eaa_customers', 'eaa_agreements', 'eaa_opps', 'eaa_mapregs', 'eaa_umbrella', 'eaa_raw', 'eaa_imports', 'activity_log')
def snap():
    with sqlite3.connect(db) as c:
        return {t: c.execute(f'SELECT * FROM {t} ORDER BY 1').fetchall() for t in SNAP}

class Gate:
    """Stopper confirm-tråden lige før dens BEGIN IMMEDIATE (planen er hentet og valgene kontrolleret)."""
    def __init__(self):
        self.reached, self.release = threading.Event(), threading.Event()
        gate = self
        class Conn(sqlite3.Connection):
            def execute(self, sql, *a):
                if sql == 'BEGIN IMMEDIATE' and threading.current_thread().name == 'confirm-C':
                    gate.reached.set(); gate.release.wait(30)
                return super().execute(sql, *a)
        class Shim:
            def __getattr__(self, k): return getattr(sqlite3, k)
            def connect(self, *a, **kw): return sqlite3.connect(*a, factory=Conn, **kw)
        self.shim = Shim()

for reuse in (False, True):
    tag = ' (D genbruger de ledige kunde-id\'er)' if reuse else ' (uden genbrug af id\'er)'
    fresh()
    ia = run(A, 'A.xlsx')
    a_ids = sorted(r[0] for r in q("SELECT id FROM eaa_customers WHERE scope='real'"))
    pc = imp.preview(db, A, 'C.xlsx')
    g, res = Gate(), {}
    imp.sqlite3 = g.shim
    def go():
        try: res['r'] = confirm_plan(pc)
        except Exception as e: res['e'] = e
    th = threading.Thread(target=go, name='confirm-C'); th.start()
    check(g.reached.wait(30), f'C\'s bekræftelse har hentet planen og venter på skrivelåsen{tag}')
    pv = rem.preview(db, 'real', [ia['import_id']])
    rem.execute(db, 'real', [ia['import_id']], pv['key'], 'Test')
    check(counts()['eaa_customers'] == 0, f'A er fjernet, og C\'s token er droppet fra cachen{tag}')
    if reuse:
        time.sleep(1.1)
        run(Dblob, 'D.xlsx', link=False)
        d_ids = sorted(r[0] for r in q("SELECT id FROM eaa_customers WHERE scope='real'"))
        check(set(d_ids) & set(a_ids), f'Forudsætning: D har fået mindst ét af A\'s gamle kunde-id\'er ({a_ids} → {d_ids})')
    before = snap()
    g.release.set(); th.join(30)
    imp.sqlite3 = sqlite3
    err = str(res.get('e') or '')
    check('r' not in res and 'Vælg filen igen' in err and 'Intet er gemt' in err, f'C afvises sikkert{tag} ({res.get("r") or err})')
    after = snap()
    check(after == before, f'Intet er ændret: kunder, mapping, aftaler, muligheder, registreringer, rå rækker, importhistorik og log{tag}')
    check(not agr('Sub900001'), f'C\'s aftaler er ikke oprettet{tag}')
    if reuse:
        rows = q("SELECT a.sub_id, c.name FROM eaa_agreements a JOIN eaa_customers c ON c.id=a.customer_id WHERE a.scope='real'")
        check(rows and all(sid.upper().startswith('SUB800') and 'TESTKUNDE NY' in name for sid, name in rows),
              f'D\'s aftaler er fortsat koblet til D\'s kunder ({rows[:3]})')

# Vinduet mellem fjernelsens commit og drop_previews: cachen er endnu ikke ryddet, men databasen afviser
fresh()
ia = run(A, 'A.xlsx')
pc = imp.preview(db, A, 'C.xlsx')
orig, imp.drop_previews = imp.drop_previews, (lambda scope: None)    # simulerer en confirm, der når frem før cache-sletningen
pv = rem.preview(db, 'real', [ia['import_id']])
rem.execute(db, 'real', [ia['import_id']], pv['key'], 'Test')
imp.drop_previews = orig
before = snap()
err = raises(lambda: confirm_plan(pc))
check('Vælg filen igen' in err and snap() == before, f'Bekræftelse mellem commit og cache-sletning afvises, intet gemt ({err})')
r = run(A, 'C2.xlsx')
check(r.get('ok') and cust('TESTKUNDE ALFA A/S'), 'En ny forhåndsvisning efter fjernelsen kan importeres normalt')
# en import uden fjernelse ind imellem gør ikke en ventende forhåndsvisning forældet (uændret adfærd)
pend = imp.preview(db, B, 'B.xlsx'); run(A, 'A2.xlsx')
check(confirm_plan(pend).get('ok'), 'En samtidig import (uden fjernelse) gør ikke forhåndsvisningen forældet')

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
