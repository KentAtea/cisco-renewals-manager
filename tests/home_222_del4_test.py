"""#222 del 4: kortene Kvartalets fremdrift, Hvad mangler jeg? og Mine største åbne kunder – serverdelen uden server.
Kontrollerer home._open_cards: samme grundlag som "Kunder at tage fat i" (summen = antal linjer bag kassen), intervaller uden overlap
(udløbet før dag 0 · dag 0–30 · dag 31–90 · dag 91 er ikke med), Booket og Fravalgt er ikke åbne, aftaler tælles én gang, top 5 efter
antal åbne (lige mange: tidligste udløb, så navn – aldrig beløb); at de tre kort står i Tilpas siden (#186) lige efter Status i
kvartalet som halve kort med adgang som specens afsnit 7, og som "Nyt" nederst hos en bruger med eget layout; og at siden har kortene.
Kun opdigtede data. Kør fra repo-roden: python tests/home_222_del4_test.py"""
import sys, os, re, json, sqlite3, datetime
sys.path.insert(0, os.path.abspath('.'))
import home, users

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date(2026, 11, 3)
D = lambda n: T + datetime.timedelta(days=n)
def it(c, days, cat, value=0.0, sid=None):
    state = {'booked': 'booked', 'declined': 'lost'}.get(cat, 'open')
    return {'customer': c, 'date': D(days) if days is not None else None, 'state': state, 'cat': cat, 'value': value, 'sub_id': sid, 'owner': ''}

print('1) Hvad mangler jeg? – intervaller uden overlap:')
items = [it('TESTKUNDE A A/S', -1, 'none'), it('TESTKUNDE A A/S', -40, 'in_progress'), it('TESTKUNDE B A/S', 0, 'none'), it('TESTKUNDE B A/S', 30, 'in_progress'),
         it('TESTKUNDE C A/S', 31, 'none'), it('TESTKUNDE C A/S', 90, 'none'), it('TESTKUNDE D A/S', 91, 'none'), it('TESTKUNDE E A/S', 5, 'booked', 9e6),
         it('TESTKUNDE F A/S', 5, 'declined'), it('TESTKUNDE G A/S', None, 'none')]
O = home._open_cards(items, T, 'lines')
check(O['buckets'] == {'overdue': {'none': 1, 'in_progress': 1}, 'd30': {'none': 1, 'in_progress': 1}, 'd90': {'none': 2, 'in_progress': 0}},
      f"Udløbet (før i dag) · dag 0–30 · dag 31–90 ({O['buckets']})")
A = home._act(items, T, 'lines')['both']
check(O['total'] == 6 == sum(g['n'] for g in A['customers']) and O['customers'] == A['total'], 'Samme grundlag som "Kunder at tage fat i" (dag 91, Booket, Fravalgt og uden dato er ikke med)')

print('2) Mine største åbne kunder:')
many = []
for i, (n, first) in enumerate([(3, 10), (5, 50), (3, 5), (1, 1), (5, 50), (2, 80), (4, 70)]):
    many += [it('TESTKUNDE %s A/S' % chr(75 + i), first + k, 'none' if k % 2 else 'in_progress', 1e6 * (7 - i)) for k in range(n)]
O = home._open_cards(many, T, 'lines')
top = [(g['customer'][10], g['n']) for g in O['top']]
check(top == [('L', 5), ('O', 5), ('Q', 4), ('M', 3), ('K', 3)], f'Top 5 efter antal; lige mange: tidligste udløb, så navn – ikke beløb ({top})')
check(O['top_n'] == 20 and O['total'] == 23 and all(g['n'] == g['none'] + g['in_progress'] for g in O['top']), f"Top 5 · {O['top_n']} af {O['total']}")
check(all('value' not in g for g in O['top']), 'Ingen beløb i svaret')

print('3) Subscriptions – én gang pr. aftale:')
S = home._open_cards([it('TESTKUNDE S A/S', 3, 'none', sid='SUB1'), it('TESTKUNDE S A/S', 3, 'none', sid='sub1'), it('TESTKUNDE S A/S', 40, 'in_progress', sid='SUB2')], T, 'subs')
check(S['total'] == 2 and S['top'][0]['n'] == 2 and S['buckets']['d30']['none'] == 1 and S['buckets']['d90']['in_progress'] == 1, 'Samme aftale tælles kun én gang')
E = home._open_cards([], T, 'lines')
check(E['total'] == 0 and E['top'] == [] and E['top_n'] == 0, 'Ingen åbne: tomme tal (siden viser "Intet åbent" / "Ingen åbne kunder")')

print('4) Tilpas siden (#186):')
H = users.LAYOUT_CARDS['home']
keys = [k for k, *_x in H]
NO244 = lambda ks: [k for k in ks if k not in ('noowner', 'pricerise')]   # #329: Cisco-prisstigning testes i tests/prisstigning_329_test.py   # #244: kortet Uden serviceansvarlig testes i tests/noowner_244_test.py
check(NO244(keys)[:5] == ['tasks', 'period', 'progress', 'missing', 'topcust'], f'Standard: lige efter Status i kvartalet ({keys[:5]})')
W = {k: (w, f) for k, _l, w, f in H}
check(W['progress'] == ('half', ('renewal',)) and W['missing'] == ('half', ('renewal', 'subs')) and W['topcust'] == ('full', ('renewal', 'subs')),
      'Kort 1 og 2 halve, kort 3 fuld bredde indtil kurven findes; adgang: Fornyelsesoverblik (kort 1) eller mindst én af kilderne (kort 2 og 3)')
os.makedirs('tdb', exist_ok=True)
DB = os.path.join('tdb', 'home_222_del4.db')
for x in (DB, DB + '-wal', DB + '-shm'):
    if os.path.exists(x): os.remove(x)
c = sqlite3.connect(DB)
c.execute('CREATE TABLE employees (id INTEGER PRIMARY KEY, display_name TEXT, initials TEXT, aliases TEXT, active INTEGER DEFAULT 1)')
c.executemany('INSERT INTO employees(id,display_name,initials,aliases) VALUES(?,?,?,?)', [(1, 'Anna', 'ANDA', '[]'), (2, 'Bo', 'BO', '[]')])
users.setup(c); c.commit()
OLD = ['tasks', 'period', 'act_r', 'act_s', 'quotes', 'forecast', 'targets', 'fun']
# Et layout gemt før v1.48.0 (uden de tre kort) – som det ligger i databasen
c.execute("INSERT INTO user_prefs(employee_id,key,value) VALUES(1,'layout.home',?)", (json.dumps({'order': ['fun'] + OLD[:-1], 'hidden': ['quotes'], 'new_since': {}}),))
L = users.get_layout(c, 'Anna', 'home', today=T)
# #227: Snart fredag står også nederst, men skjult og uden "Nyt" (tests/home_227_test.py)
check(NO244(L['order']) == ['fun'] + OLD[:-1] + ['progress', 'missing', 'topcust', 'friday'] and NO244(L['new']) == ['progress', 'missing', 'topcust'] and L['hidden'] == ['quotes', 'friday'],
      f'Eget layout: de tre står nederst og synlige med "Nyt"; brugerens layout er uændret ({L["order"]})')
L = users.get_layout(c, 'Bo', 'home', today=T)
check(L['order'] == keys and L['new'] == [], 'Uden eget layout: standardpladsen uden "Nyt"')

print('5) Siden:')
html = open('index.html', encoding='utf-8').read()
for k in ('progress', 'missing'):
    check(f'data-hcard="{k}" data-w="half"' in html, f'Kortet "{k}" findes som halvt kort')
check('data-hcard="topcust" id="homeTopCard"' in html, 'Kortet "topcust" findes (fuld bredde)')
check(html.count('Tryk på et tal') >= 3 and 'class="home-num"' in html and 'aria-label' in html, 'Tal kan trykkes på (rigtige knapper med oplæsning)')
check('‹ Tilbage til Min uge' in html, 'Tilbage til Min uge')

print()
print('ALT OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
