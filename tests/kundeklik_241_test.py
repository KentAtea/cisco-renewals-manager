"""#241 (v1.51.1): kundeklik fra Min uge ("Kunder at tage fat i · Fornyelser") til Fornyelsesoverblikket – uden server.
1) Den nye værdi under Udløb "Udløbet eller inden 90 dage" (udl=exp90) = udløb til og med i dag + 90 dage uden fra-dato.
2) Landingen med synligt kundemærke (kolonnefilteret Kunde) + exp90 + statusflueben giver præcis de samme linjer som den
   tidligere skjulte afgrænsning (customer + eto) og samme antal som kassen på Min uge (home._act) – for alle tre statusvalg.
3) Andet valg under Udløb gælder med kunden bevaret (også fremtidige linjer); status ændres aldrig af perioden.
4) Filterpanelets antal for exp90 = listens antal. Intet skrives ved aflæsning.
5) Brugerfladen (index.html): kundeklikket bruger ikke S.go, radioknappen står lige under "Inden 90 dage", antal-linjen
   siger "fra Min uge", og #222-landinger og de øvrige Min uge-links er uændrede.
Kun opdigtede data (TESTKUNDE … A/S; Anna, Bo). Kør fra repo-roden: python tests/kundeklik_241_test.py"""
import os, sys, io, json, re, sqlite3, datetime, hashlib
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import ccwr_lines, pmc, renewal, home, subscriptions

os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/kundeklik_241.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
ccwr_lines.setup(db); pmc.setup(db); renewal.setup(db); home.setup(db); subscriptions.setup(db)
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
TO = (T + datetime.timedelta(days=90)).isoformat()
A, B = 'TESTKUNDE ALFA 241 A/S', 'TESTKUNDE BRAVO 241 A/S'
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
# n: (kunde, udløb om dage, ansvarlig, Status på kunden, Tilbuds nr.)
CASES = {1: (A, -40, 'Anna', '', ''),                 # udløbet, Ikke behandlet
         2: (A, 0, 'Anna', '', ''),                   # i dag
         3: (A, 30, 'Anna', 'Afventer kunden', ''),    # I gang
         4: (A, 90, 'Bo', '', 'KL-24101'),             # dag 90 (med), afledt I gang
         5: (A, 91, 'Anna', '', ''),                   # dag 91 (ikke med ved landing)
         6: (A, 200, 'Anna', '', ''),                  # næste 12 mdr.
         7: (A, 500, 'Bo', '', ''),                    # senere end 12 mdr.
         8: (A, 20, 'Anna', 'Booket', ''),             # Booket – kun med, når Booket vælges under Status
         9: (B, 10, 'Bo', '', ''),                     # anden kunde
         10: (B, -5, 'Bo', 'Afventer kunden', '')}
def svc(n, c):
    return {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '9%07d' % n, 'Status': 'ACTIVE',
            'End Date': (T + datetime.timedelta(days=c[1])).strftime('%d-%b-%Y'), 'PAK/Serial Number': 'FOCK%04d' % n,
            'Instance Number': str(824100 + n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
            'End Customer ID': '241%d' % (c[0] == B), 'End Customer Name': c[0], 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, (n, c) in enumerate(CASES.items()): ws.write_row(5 + i, 0, [svc(n, c).get(h, '') for h in HDR])
wb.close()
p = ccwr_lines.preview(db, b.getvalue(), 'svc.xlsx'); ccwr_lines.confirm(db, p['token'], 'svc.xlsx', '', 'service')
pmc.save_import(db, 'pmc.xlsx', [{'row_number': n, 'customer': c[0], 'product': 'C9300-24P', 'serial': 'FOCK%04d' % n, 'instance': str(824100 + n),
                                  'service': 'SNT', 'expiry': (T + datetime.timedelta(days=c[1])).strftime('%d-%m-%Y'), 'owner': c[2],
                                  'customer_status': c[3], 'comment': '', 'opportunity': str(100 * n), 'selection': 'Tilvalgt', 'offer': c[4]}
                                 for n, c in CASES.items()], {}, {})
renewal.rebuild(db, force=True)
renewal.search(db, {})

def snapshot():
    with sqlite3.connect(db) as c:
        h = hashlib.sha256()
        for t in ('pmc_rows', 'renewal_rows', 'field_overrides', 'activity_log', 'period_history'):
            try:
                for r in c.execute(f'SELECT * FROM {t} ORDER BY 1'): h.update(repr(r).encode())
            except sqlite3.OperationalError:
                pass
        return h.hexdigest()
before = snapshot()
S = lambda **a: renewal.search(db, dict({'view': 'counts', 'limit': '1000'}, **a))
nums = lambda res: sorted(int(r['instance']) - 824100 for r in res['rows'])
cf = lambda name: json.dumps({'customer': {'in': [name]}})

print('1) "Udløbet eller inden 90 dage":')
r = S(udl='exp90')
check(nums(r) == [1, 2, 3, 4, 8, 9, 10], f'Udløb til og med i dag + 90 dage, ingen fra-dato – udløbne er med, dag 91 ikke ({nums(r)})')
check(nums(S(udl='90')) == [2, 3, 4, 8, 9], f'"Inden 90 dage" er uændret (fra i dag) ({nums(S(udl="90"))})')
check(nums(r) == nums(S(eto=TO)), 'Samme linjer som den tidligere skjulte grænse eto = i dag + 90')

print('2) Landingen = samme linjer som før og samme antal som kassen på Min uge:')
act = home._act([x for x in renewal.work_lines(db)], T, 'lines')
for pick, cats in home.ACT_PICKS.items():
    want = {g['customer']: g['n'] for g in act[pick]['customers']}
    for name in (A, B):
        new = S(cf=cf(name), udl='exp90', cat=','.join(cats))
        old = S(customer=name, eto=TO, cat=','.join(cats))
        check(nums(new) == nums(old) and new['total'] == want.get(name, 0),
              f'{pick} · {name}: kundemærke + exp90 = gammel afgrænsning = kassen ({new["total"]} / {old["total"]} / {want.get(name, 0)})')

print('3) Andet valg under Udløb – kunden bliver, perioden gælder, status uændret:')
open_ = 'none,in_progress'
check(nums(S(cf=cf(A), cat=open_)) == [1, 2, 3, 4, 5, 6], f'"Alle": alle kundens åbne linjer, også fremtidige – Booket kun med Status ({nums(S(cf=cf(A), cat=open_))})')
check(nums(S(cf=cf(A), udl='12m', cat=open_)) == nums(S(udl='12m', cat=open_, customer=A)), 'Næste 12 mdr. med kunden')
# Krav 7: samme regler som i dag pr. fane – linjer senere end 12 mdr. tæller ikke i arbejdslisterne, men vises i "Alle linjer"
check(nums(S(cf=cf(A), udl='later', cat=open_)) == [] and nums(S(view='all', cf=cf(A), udl='later', cat=open_)) == [7],
      f'Senere end 12 mdr.: tom i arbejdslisten (som i dag), kundens linje i "Alle linjer" ({nums(S(view="all", cf=cf(A), udl="later", cat=open_))})')
check(nums(S(view='all', cf=cf(A), cat=open_)) == [1, 2, 3, 4, 5, 6, 7], '"Alle linjer" + Alle: også linjen om 500 dage')
check(nums(S(cf=cf(A), udl='exp90', cat='none,in_progress,booked')) == [1, 2, 3, 4, 8], 'Booket slås til under Status: den bookede linje kommer med')
check(nums(S(udl='exp90', cat=open_)) == [1, 2, 3, 4, 9, 10], '✕ på kundemærket: alle kunders linjer med samme periode og status')

print('4) Filterpanelets antal = listen, intet skrevet:')
f = renewal.facets(db, {'view': 'counts', 'cf': cf(A), 'cat': open_})
check(set(f['udl']) == {'90', 'exp90', '12m', 'expired', 'later'}, f'Udløb har den nye værdi ({sorted(f["udl"])})')
check(all(f['udl'][v] == S(cf=cf(A), cat=open_, udl=v)['total'] for v in f['udl']), f'Antal ved hvert Udløb-valg = listens antal ({f["udl"]})')
check(renewal.facets(db, {'view': 'counts', 'udl': 'exp90'})['cat']['booked'] == 1, 'Status-tallene følger exp90')
check(S(udl='bogus')['total'] == S()['total'], 'Ukendt udl-værdi ignoreres som før')
check(snapshot() == before, 'Intet er skrevet i databasen')

print('5) Brugerfladen (index.html):')
html = open('index.html', encoding='utf-8').read()
check('Inden 90 dage <span class="crm-n" data-fc="udl:90"></span></label><label class="crm-opt"><input type="radio" name="rnUdl" value="exp90"> Udløbet eller inden 90 dage <span class="crm-n" data-fc="udl:exp90"></span></label>' in html,
      'Radioknappen står lige under "Inden 90 dage" med sit antal')
check("goPmc({to:data.act.to,status:'open',customer:cust,cats,kc:true})" in html and html.count('kc:true') == 1, 'Kun kundeklikket i "Kunder at tage fat i · Fornyelser" er markeret som kundeklik')
m = re.search(r"if\(kc&&customer&&!n222\)\{(.*?)return\}", html, re.S)
check(m and "S.go=null" in m.group(1) and "S.cf.f.customer={in:[customer]}" in m.group(1) and "setUdl('exp90')" in m.group(1) and 'S.go={}' not in m.group(1),
      'Kundeklik: kundemærket (#213) + exp90, ingen skjult S.go')
check("S.goFirm=customer" in html and "if(S.goFirm)parts.push('fra Min uge')" in html and "if(S.goFirm&&fm!==S.goFirm)S.goFirm=null" in html,
      '"fra Min uge" står kun, mens kundemærket er kundens fra Min uge')
for k in ("window.rnSearch=q=>{S.go=null;S.goFirm=null;", "window.rnDkGo=dk=>{S.go=null;S.goFirm=null;", "E('rnReset').onclick=()=>{S.go=null;S.goFirm=null;"):
    check(k in html, 'Oprindelsen ryddes: ' + k.split('=')[0])
check("exp90:'udløbet eller inden 90 dage'" in html and "else if(UDL_TXT[udl()])parts.push(UDL_TXT[udl()])" in html, 'Antal-linjen viser perioden, når Udløb ikke er Alle')
check(html.count("goPmc({to:y,status:'open'})") == 1 and "S.go={};if(customer)S.go.customer=customer" in html, 'De øvrige Min uge-links og #222-landingen bruger fortsat den hidtidige vej')
check(html.count('window.rnGo=') == 1, 'Én rnGo')

print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
