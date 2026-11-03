"""#222 del 1 (A + C): "Kunder at tage fat i · Fornyelser" kan foldes ud (Vis alle kunder / Fold sammen), og prognosen starter
på Antal linjer. Kontrollerer uden server: home._act sender alle kunder én gang i kompakt form ('all') for Fornyelser; sidens beregning
(JavaScript fra index.html, køres med node) giver for hvert statusvalg præcis serverens fulde liste (tal, værdi og rækkefølge –
også lige kunder); svaret er mindst halveret mod tre fulde lister (review AFL-223-2); præcis 12 / færre / ingen; Subscriptions-kassen er uændret (ingen 'rest'); og
index.html har knappen (aria-expanded/aria-controls) og prognosens standard Antal linjer (aria-pressed).
Kun opdigtede data (TESTKUNDE …). Kør fra repo-roden: python tests/home_222_del1_test.py"""
import os, sys, re, json, datetime
sys.path.insert(0, os.path.abspath('.'))
import home

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date(2026, 11, 2)
D = lambda n: T + datetime.timedelta(days=n)
def it(c, days, cat, value=0.0, sid=None):
    state = {'booked': 'booked', 'declined': 'lost'}.get(cat, 'open')
    return {'customer': c, 'date': D(days) if days is not None else None, 'state': state, 'cat': cat, 'value': value, 'sub_id': sid, 'owner': ''}

def full(items, unit='lines'):
    """Reference: _act's egne, fulde lister (uden loftet på 12)."""
    old = home.ACT_LIMIT
    home.ACT_LIMIT = 10 ** 9
    try:
        return home._act(items, T, unit)
    finally:
        home.ACT_LIMIT = old
CATS = {'none': ['none'], 'in_progress': ['in_progress'], 'both': ['none', 'in_progress']}

print('1) Flere end 12 kunder: én kompakt række pr. kunde, top 12 uændret:')
items = []
for i in range(20):
    items.append(it('TESTKUNDE %02d A/S' % i, i * 4 - 10, 'none' if i % 2 else 'in_progress', 100 * i))
items += [it('TESTKUNDE UDE A/S', 91, 'none'), it('TESTKUNDE BOOKET A/S', 5, 'booked'), it('TESTKUNDE FRAVALGT A/S', 5, 'declined')]
A = home._act(items, T, 'lines'); F = full(items)
check(all(A[p]['customers'] == F[p]['customers'][:12] and A[p]['total'] == F[p]['total'] for p in CATS) and all('rest' not in A[p] for p in CATS),
      'Top 12 og antal pr. statusvalg er som før; ingen gentagne fulde lister')
rows = A['all']['rows']
check(list(A['all']['fields']) == list(home.ACT_ALL_FIELDS) and len(rows) == 20 and len({r[0] for r in rows}) == 20,
      f'Én række pr. kunde i afgrænsningen ({len(rows)})')
check(not {'TESTKUNDE UDE A/S', 'TESTKUNDE BOOKET A/S', 'TESTKUNDE FRAVALGT A/S'} & {r[0] for r in rows}, 'Samme afgrænsning (ikke dag 91, Booket, Fravalgt)')

print('2) Sidens beregning (JavaScript fra index.html) = serverens fulde lister:')
import random, subprocess, shutil
html = open('index.html', encoding='utf-8').read()
js = re.search(r"const pyRound=.*?\n(function actAllRows\(A,cats\)\{.*?\n return out\.map\(.*?\)\)\})", html, re.S)
check(js is not None, 'actAllRows og pyRound findes i index.html')
src = html[js.start():js.end()] if js else ''
def datasets():
    yield 'eksemplet ovenfor', items
    rnd = random.Random(222)
    for n in (40, 300):
        its = []
        for c in range(n):   # mange lige datoer, værdier med halve kroner og ens værdier, så rækkefølgen ved lige kunder prøves
            for k in range(rnd.randint(1, 6)):
                cat = rnd.choice(['none', 'none', 'in_progress', 'booked', 'declined'])
                its.append(it('TESTKUNDE %04d A/S' % rnd.randint(0, n), rnd.choice([-20, -5, 0, 3, 3, 30, 31, 60, 90, 91]), cat, rnd.choice([0, 0.5, 1.5, 2.5, 100, 100])))
        yield f'{n} tilfældige kunder', its
node = shutil.which('node')
if not node:
    print('  NOTE node findes ikke på denne pc – sidens JavaScript-beregning sammenlignes ikke her (det sker i CI)')
for label, its in datasets():
    A, F = home._act(its, T, 'lines'), full(its)
    want = {p: [[g['customer'], g['n'], g['none'], g['in_progress'], g['overdue'], g['value'], g['first']] for g in F[p]['customers']] for p in CATS}
    if node and src:
        prog = src + '\nconst A=' + json.dumps({'all': A['all']}) + ';const C=' + json.dumps(CATS) + ';const o={};for(const p in C)o[p]=actAllRows(A,C[p]).map(g=>[g.customer,g.n,g.none,g.in_progress,g.overdue,g.value,g.first]);console.log(JSON.stringify(o))'
        got = json.loads(subprocess.run([node, '-e', prog], capture_output=True, text=True, check=True).stdout)
        check(got == want, f'{label}: alle tre statusvalg – samme kunder, tal, værdi og rækkefølge som serveren')
    check(all(want[p][:12] == [[g['customer'], g['n'], g['none'], g['in_progress'], g['overdue'], g['value'], g['first']] for g in A[p]['customers']] for p in CATS),
          f'{label}: serverens top 12 = begyndelsen af den fulde liste')

print('2b) Review AFL-223-5: blandede statusser og decimalværdier – udfoldet liste = serverens rækkefølge:')
# X: Ikke behandlet 0,1 · I gang 0,1 · Ikke behandlet 1,1 (i datoorden) – serverens sum er 1,3, men delsummerne lagt sammen giver
# 1,3000000000000003. Y har én linje på 1,3 og samme første dato og står først i grundlaget. Serveren: Y før X (lige værdi ->
# grundlagets rækkefølge). Lagde siden delsummerne sammen, kom X forkert først.
check((0.1 + 0.1) + 1.1 != (0.1 + 1.1) + 0.1, 'Forudsætning: summen afhænger af rækkefølgen (flydende tal)')
mix = [it('TESTKUNDE Y A/S', 5, 'none', 1.3), it('TESTKUNDE X A/S', 5, 'none', 0.1), it('TESTKUNDE X A/S', 6, 'in_progress', 0.1),
       it('TESTKUNDE X A/S', 7, 'none', 1.1)]
rnd2 = random.Random(2235)
for c in range(60):   # flere kunder med blandede statusser og værdier med decimaler, tæt på hinanden
    for k in range(rnd2.randint(2, 5)):
        mix.append(it('TESTKUNDE M%02d A/S' % c, rnd2.choice([-3, 2, 2, 9]), rnd2.choice(['none', 'in_progress']), rnd2.choice([0.1, 0.2, 0.3, 1.1, 0.7, 2.675, 0.15])))
F = full(mix)
order = [g['customer'] for g in F['both']['customers']]
check(order.index('TESTKUNDE X A/S') == order.index('TESTKUNDE Y A/S') + 1, 'Serveren: Y lige før X (lige værdi, grundlagets rækkefølge)')
A = home._act(mix, T, 'lines')
ix = {f: i for i, f in enumerate(A['all']['fields'])}
rx = next(r for r in A['all']['rows'] if r[0] == 'TESTKUNDE X A/S')
check(rx[ix['value_both']] == 1.3 and rx[ix['value_none']] + rx[ix['value_in_progress']] != 1.3,
      'value_both = serverens sum i datoorden (1,3) – summen af delsummerne ville afvige')
if node and src:
    prog = src + '\nconst A=' + json.dumps({'all': A['all']}) + ';const C=' + json.dumps(CATS) + ';const o={};for(const p in C)o[p]=actAllRows(A,C[p]).map(g=>[g.customer,g.n,g.none,g.in_progress,g.overdue,g.value,g.first]);console.log(JSON.stringify(o))'
    got = json.loads(subprocess.run([node, '-e', prog], capture_output=True, text=True, check=True).stdout)
    want = {p: [[g['customer'], g['n'], g['none'], g['in_progress'], g['overdue'], g['value'], g['first']] for g in F[p]['customers']] for p in CATS}
    check(got == want, 'Sidens udfoldede liste har præcis serverens rækkefølge og tal for alle tre statusvalg')

print('3) Svarstørrelse (review AFL-223-2):')
rnd = random.Random(5)
big = []
for c in range(3000):
    for k in range(rnd.randint(1, 20)):
        cat = rnd.choice(['none', 'none', 'in_progress', 'booked', 'declined'])
        big.append(it('TESTKUNDE %05d A/S' % c, rnd.randint(-60, 200), cat, rnd.random() * 5000))
A, F = home._act(big, T, 'lines'), full(big)
before = len(json.dumps({p: F[p] for p in CATS}, ensure_ascii=False))
after = len(json.dumps(A, ensure_ascii=False))
print(f'       {A["both"]["total"]} kunder: før {before // 1024} KB (tre fulde lister) · nu {after // 1024} KB')
check(after < 0.5 * before, f'Mindst halveret ({after * 100 // before} % af før)')

print('3b) Præcis 12 / færre / ingen og Subscriptions:')
for n, label in ((12, 'præcis 12'), (3, 'færre'), (0, 'ingen')):
    A = home._act([it('TESTKUNDE N%02d A/S' % i, i, 'none') for i in range(n)], T, 'lines')
    check(A['both']['total'] == n and len(A['both']['customers']) == n and len(A['all']['rows']) == n, f'{label}: {n} kunder (ingen knap på siden)')
S = home._act([it('TESTKUNDE S%02d A/S' % i, i, 'none', sid='SUB%02d' % i) for i in range(15)], T, 'subs')
check('all' not in S and all('rest' not in S[p] for p in S) and len(S['both']['customers']) == 12 and S['both']['total'] == 15 and 'value' not in S['both']['customers'][0],
      'Subscriptions uændret: ingen ekstra kunder, højst 12 aftalekunder, intet beløb')

print('4) Brugerfladen (index.html):')
html = open('index.html', encoding='utf-8').read()
m = re.search(r'<button[^>]*id="homeActRMore"[^>]*>', html)
check(m and 'aria-expanded="false"' in m.group(0) and 'aria-controls="homeCustomers"' in m.group(0) and 'hidden' in m.group(0),
      'Knappen Vis alle kunder: aria-expanded, aria-controls, skjult indtil der er flere end 12')
check('id="homeActSMore"' not in html, 'Ingen knap i Subscriptions-kassen')
seg = re.search(r'<div class="home-seg"[^>]*>(.*?)</div>', html).group(1)
check('data-mode="count" aria-pressed="true"' in seg and 'data-mode="value" aria-pressed="false"' in seg, 'Prognosen: Antal linjer valgt som standard, Værdi kan vælges')
check("let data=null,mode='count'" in html, 'Prognosens startværdi i scriptet er antal')

print()
print('ALT OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
