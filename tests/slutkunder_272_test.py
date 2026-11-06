"""#272 (ejerens beslutning 06-11-2026): slutkundevalget ved import af en CCW-R-tilbudsfil – kernetest uden server.
* Antal linjer pr. End Customer Name = de linjer, der faktisk kommer med ved det valg (linjer med antal 0 tæller ikke).
* "Alle slutkunder i koncernen": kun når ALLE linjer har samme End Customer GU (ID, ellers navn) og der er mindst to
  slutkunder. Mangler GU på én linje, eller er der flere GU'er, er der intet fælles valg (reglen fra v1.11.7 gælder).
* GU findes på overskriften – ikke på placering.
* import_scope: koncernvalget giver alle linjer med hver sin egen slutkunde; én slutkunde giver kun dens linjer; serveren
  afviser et koncernvalg, filen ikke har, og et valg af både én slutkunde og koncernen. Uden valg som før.
* Forhåndsvisningen (preview_xlsx) sender antal pr. slutkunde og den fælles koncern; Price Protection = den tidligste.
* AFL-273-2: koncernvalgets Price Protection = tidligste af topfelt og linjer (P1); valglisten = importerbare linjer (P2).
* Siden: koncernvalget øverst, antal ved hvert navn, værdier med præfiks, og importen sender X-End-Customer-Group.
Kun opdigtede data. Kør fra repo-roden: python tests/slutkunder_272_test.py"""
import os, sys
sys.path.insert(0, os.path.abspath('.')); sys.path.insert(0, os.path.abspath('tests'))
import app
from pathlib import Path
# AFL-273-2: preview_xlsx slår én slutkunde op i kundekartoteket – derfor en egen tom testdatabase
os.makedirs('tdb', exist_ok=True)
db = os.path.abspath('tdb/slutkunder_272.db')
for x in (db, db + '-wal', db + '-shm', db + '-journal'):
    if os.path.exists(x): os.remove(x)
app.DB = Path(db); app.init()

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

from ccwr_quote_272 import ccwr, A, B_, C, G, SAME   # opdigtede filer (fælles med brugerfladetesten)

print('1) Samme koncern (GU) på alle linjer:')
raw = ccwr(SAME)
L = app.parse_xlsx(raw)
ci = L.customer_info
check(len(L) == 5, f'5 linjer kommer med (antal 0 springes over) ({len(L)})')
check(ci['counts'] == {A: 2, B_: 2, C: 1}, f'Antal pr. slutkunde = linjerne, der kommer med ({ci["counts"]})')
g = ci['group']
check(g == {'key': 'id:700001', 'name': G, 'lines': 5, 'customers': 3},
      f'Fælles koncern: nøgle på GU ID, navnet der står flest gange, 5 linjer, 3 slutkunder ({g})')
lines, sc = app.import_scope(L, '', 'id:700001')
check(len(lines) == 5 and sc == {'end_customer': G, 'end_customer_scope': 'group', 'end_customer_count': 3},
      f'Koncernvalget: alle linjer ({len(lines)}, {sc})')
check(sorted({x['end_customer'] for x in lines}) == sorted([A, B_, C]) and [x['end_customer'] for x in lines] == [A, A, B_, C, B_],
      'Hver linje beholder sin egen slutkunde (End Customer Name)')
check(lines == list(L) and isinstance(lines, list), 'Linjerne er de samme som filens (intet ændres)')
lines, sc = app.import_scope(L, B_, '')
check([x['instance'] for x in lines] == ['272002', '272004'] and sc == {'end_customer': B_}, f'Én slutkunde: kun dens linjer ({sc})')
for args, txt in ((('', 'id:700002'), 'ikke én fælles koncern'), ((A, 'id:700001'), 'ikke begge'),
                  (('', 'name:testkoncern a/s'), 'ikke én fælles koncern'), (('', ''), 'flere slutkunder'),
                  (('TESTKUNDE UKENDT', ''), 'findes ikke')):
    try: app.import_scope(L, *args); ok = False
    except ValueError as e: ok = txt in str(e)
    check(ok, f'Afvises: {args!r} ({txt})')

print('2) Forhåndsvisningen:')
pv = app.preview_xlsx(raw)
check(pv['customer_status'] == 'multiple' and pv['customer_candidates'] == sorted([A, B_, C]), 'Flere slutkunder – valg påkrævet som før')
check(pv['customer_counts'] == {A: 2, B_: 2, C: 1}, f'Antal pr. slutkunde i svaret ({pv["customer_counts"]})')
check(pv['customer_group'] == g, 'Den fælles koncern i svaret')
check(pv['price_protection'] == '2030-01-20', f'Price Protection = den tidligste linje, der kommer med ({pv["price_protection"]})')
check(pv['quote_number'] == 'Q-SYN-272', 'Tilbudsnummeret læses som før')
check(pv['price_protection_group'] == '2030-01-20', f'Koncernvalget: Price Protection = den tidligste ({pv["price_protection_group"]})')
# AFL-273-2 (P2): valglisten bygger på de linjer, der kan importeres – samme linjer som import_scope.
only0 = ccwr(SAME + [('TESTKUNDE NUL', '700001', G, 0, '')])
p0 = app.preview_xlsx(only0)
check('TESTKUNDE NUL' not in p0['customer_candidates'] and 'TESTKUNDE NUL' not in p0['customer_counts']
      and p0['customer_candidates'] == sorted([A, B_, C]),
      f'Et navn kun på linjer med antal 0 tilbydes ikke ({p0["customer_candidates"]})')
check(all(app.import_scope(app.parse_xlsx(only0), c, '')[0] for c in p0['customer_candidates']),
      'Hvert navn i valglisten accepteres af importen')
one0 = ccwr([(A, '700001', G, 1, ''), (A, '700001', G, 1, ''), ('TESTKUNDE NUL', '700001', G, 0, '')])
p1 = app.preview_xlsx(one0)
check(p1['customer_status'] != 'multiple' and p1['customer_raw'] == A and p1['customer_group'] is None,
      f'Kun én kunde med importerbare linjer: intet unødvendigt valg ({p1["customer_status"]}, {p1["customer_raw"]})')
check(app.import_scope(app.parse_xlsx(one0))[1] == {'end_customer': A}, 'Importen uden valg accepterer samme fil')

print('2b) Price Protection med topfelt (AFL-273-2, P1):')
top = ccwr(SAME, pp_top='10-Mar-2030')
pt = app.preview_xlsx(top)
check(pt['price_protection_group'] == '2030-01-20',
      f'Koncernvalget: tidligste dato, selv om topfeltet er senere (topfelt 10.03.2030, linje 20.01.2030) ({pt["price_protection_group"]})')
check(pt['price_protection'] == '2030-03-10', f'Det hidtidige felt er uændret: topfeltet ({pt["price_protection"]})')
check(pt['price_protection_by_customer'] == {A: '2030-03-05', B_: '2030-01-20', C: '2030-03-05'},
      f'Enkeltkunde: datovalget er uændret ({pt["price_protection_by_customer"]})')
early = app.preview_xlsx(ccwr(SAME, pp_top='01-Dec-2029'))
check(early['price_protection_group'] == '2029-12-01', f'Topfeltet bruges, når det er tidligst ({early["price_protection_group"]})')
nopp = app.preview_xlsx(ccwr([(A, '700001', G, 1, ''), (B_, '700001', G, 1, '')]))
check(nopp['price_protection_group'] == '' and nopp['price_protection'] == '', 'Ingen datoer: tomt felt som før')

print('3) Ingen fælles koncern:')
diff = app.parse_xlsx(ccwr([(A, '700001', G, 1, ''), (B_, '700009', 'TESTKONCERN ANDEN', 1, '')]))
check(diff.customer_info['group'] is None and diff.customer_info['counts'] == {A: 1, B_: 1}, 'To GU\'er: intet fælles valg, men antal pr. navn')
try: app.import_scope(diff, '', 'id:700001'); ok = False
except ValueError: ok = True
check(ok, 'Koncernvalget afvises, når filen har flere GU\'er')
miss = app.parse_xlsx(ccwr([(A, '700001', G, 1, ''), (B_, '', G, 1, '')]))
check(miss.customer_info['group'] is None, 'GU ID mangler på én linje: intet fælles valg (heller ikke via navnet)')
nogu = app.parse_xlsx(ccwr([(A, '700001', G, 1, ''), (B_, '700001', G, 1, '')], gid_col=None, gname_col=None))
check(nogu.customer_info['group'] is None and app.preview_xlsx(ccwr([(A, '', '', 1, ''), (B_, '', '', 1, '')], gid_col=None, gname_col=None))['customer_group'] is None,
      'Uden GU-kolonner: intet fælles valg')
one = app.parse_xlsx(ccwr([(A, '700001', G, 1, ''), (A, '700001', G, 1, '')]))
check(one.customer_info['group'] is None and one.customer_info['counts'] == {A: 2}, 'Kun én slutkunde: intet valg (som før)')
lines, sc = app.import_scope(one)
check(len(lines) == 2 and sc == {'end_customer': A}, f'Én slutkunde uden valg: alle linjer som før ({sc})')

print('4) GU findes på overskriften – ikke på placering:')
moved = app.parse_xlsx(ccwr(SAME, gid_col=80, gname_col=81))
check(moved.customer_info['group'] == g, 'GU-kolonner flyttet: samme fælles koncern')
odd = app.parse_xlsx(ccwr(SAME, gid_head=' end customer\nGU id ', gname_head='End Customer GU​Name'))
check(odd.customer_info['group'] == g, 'Overskrift med store/små bogstaver, linjeskift og usynlige tegn genkendes')
byname = app.parse_xlsx(ccwr([(A, '', G, 1, ''), (B_, '', G.lower(), 1, ''), (C, '', G, 1, '')], gid_col=None))
check(byname.customer_info['group'] == {'key': 'name:testkoncern a/s', 'name': G, 'lines': 3, 'customers': 3},
      f'Kun GU-navn: fælles koncern på navnet (uden forskel på store/små bogstaver) ({byname.customer_info["group"]})')
idonly = app.parse_xlsx(ccwr([(A, '700001', '', 1, ''), (B_, '700001', '', 1, '')], gname_col=None))
check(idonly.customer_info['group'] == {'key': 'id:700001', 'name': 'GU 700001', 'lines': 2, 'customers': 2}, 'Kun GU ID: navnet bliver "GU <id>"')

print('5) Andre filer og importvejen:')
ea = [{'end_customer': G, 'site': A}, {'end_customer': G, 'site': B_}]
try: app.import_scope(ea, '', 'id:700001'); ok = False
except ValueError: ok = True
check(ok and app.import_scope(ea)[1] == {'end_customer': G}, 'EA-filens linjer (uden koncernoplysning): koncernvalget afvises; uden valg som før')
cl, qn = app.compare_file(raw)
check(len(cl) == 5 and qn == 'Q-SYN-272', '"Sammenhold med CCWR-eksport" læser filen som før')
src = open('app.py', encoding='utf-8').read()
i0 = src.index("if p=='/api/import':"); route = src[i0:src.index("if p=='/api/settings/proxy':", i0)]
check('import_scope(' in route and 'X-End-Customer-Group' in route and "X-End-Customer'" in route, '/api/import bruger import_scope med begge valg')

print('6) Siden:')
page = open('index.html', encoding='utf-8').read()
check("'Alle slutkunder i koncernen '+(grp.name||'')" in page and "opt.value='gu:'+grp.key" in page and "opt.value='ec:'+name" in page,
      'Koncernvalget øverst og navnene med præfiks (et navn kan ikke forveksles med koncernvalget)')
check("const ppc=isGroup?(meta.price_protection_group||meta.price_protection||''):((meta.price_protection_by_customer||{})[chosenEndCustomer]||meta.price_protection||'')" in page,
      'Koncernvalget bruger den tidligste dato; enkeltkunde som før (AFL-273-2)')
check("name+' ('+nl(cnt[name])+')'" in page and "toLocaleString('da-DK')" in page, 'Antal linjer ved hvert navn')
check("'X-End-Customer-Group':encodeURIComponent(chosenEndGroup||'')" in page and "chosenEndGroup?'':(chosenEndCustomer||'')" in page,
      'Importen sender koncernvalget – og ikke samtidig et navn')
check(page.count("chosenEndGroup=''") >= 3, 'Valget nulstilles ved nyt tilbud, ny fil og fil med én slutkunde')
check("x.end_customer_scope==='group'?' for alle '+x.end_customer_count+' slutkunder i koncernen '" in page, 'Kvitteringen nævner alle slutkunder i koncernen')

print('\nALLE OK' if not fails else f'\n{len(fails)} FEJL')
sys.exit(1 if fails else 0)
