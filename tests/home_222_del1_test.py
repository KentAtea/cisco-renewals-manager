"""#222 del 1 (A + C): "Kunder at tage fat i · Fornyelser" kan foldes ud (Vis alle kunder / Fold sammen), og prognosen starter
på Antal linjer. Kontrollerer uden server: home._act sender de øvrige kunder ('rest') for Fornyelser med samme sortering og
afgrænsning – customers + rest = alle kunder, total = antallet, ingen dobbelte, ingen kunder uden for 90 dage / lukkede –
for hvert statusvalg; præcis 12 / færre / ingen giver tom 'rest'; Subscriptions-kassen er uændret (ingen 'rest'); og
index.html har knappen (aria-expanded/aria-controls) og prognosens standard Antal linjer (aria-pressed).
Kun opdigtede data (TESTKUNDE …). Kør fra repo-roden: python tests/home_222_del1_test.py"""
import os, sys, re, datetime
sys.path.insert(0, os.path.abspath('.'))
import home

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date(2026, 11, 2)
D = lambda n: T + datetime.timedelta(days=n)
def it(c, days, cat, value=0.0, sid=None):
    state = {'booked': 'booked', 'declined': 'lost'}.get(cat, 'open')
    return {'customer': c, 'date': D(days) if days is not None else None, 'state': state, 'cat': cat, 'value': value, 'sub_id': sid, 'owner': ''}

print('1) Flere end 12 kunder: customers + rest = alle, samme rækkefølge:')
items = []
for i in range(20):
    items.append(it('TESTKUNDE %02d A/S' % i, i * 4 - 10, 'none' if i % 2 else 'in_progress', 100 * i))
items += [it('TESTKUNDE UDE A/S', 91, 'none'), it('TESTKUNDE BOOKET A/S', 5, 'booked'), it('TESTKUNDE FRAVALGT A/S', 5, 'declined')]
A = home._act(items, T, 'lines')
for pick in ('none', 'in_progress', 'both'):
    R = A[pick]
    allc = R['customers'] + R['rest']
    names = [g['customer'] for g in allc]
    check(len(R['customers']) == min(12, R['total']) and len(allc) == R['total'] and len(set(names)) == len(names),
          f'{pick}: {len(R["customers"])} + {len(R["rest"])} = total {R["total"]}, ingen dobbelte')
    key = lambda g: (-(g['overdue'] > 0), g['first'], -g['value'])
    check([key(g) for g in allc] == sorted(key(g) for g in allc), f'{pick}: samme sortering hele vejen (udløbne, dato, værdi)')
    check(not {'TESTKUNDE UDE A/S', 'TESTKUNDE BOOKET A/S', 'TESTKUNDE FRAVALGT A/S'} & set(names), f'{pick}: samme afgrænsning (ikke dag 91, Booket, Fravalgt)')
check(A['both']['total'] == 20 and len(A['both']['rest']) == 8, f"Begge valgt: 20 kunder, 8 i 'rest' ({A['both']['total']}, {len(A['both']['rest'])})")
check(A['none']['total'] == 10 and A['none']['rest'] == [], 'Kun Ikke behandlet: 10 kunder, ingen ekstra')

print('2) Præcis 12 / færre / ingen:')
for n, label in ((12, 'præcis 12'), (3, 'færre'), (0, 'ingen')):
    R = home._act([it('TESTKUNDE N%02d A/S' % i, i, 'none') for i in range(n)], T, 'lines')['both']
    check(R['total'] == n and len(R['customers']) == n and R['rest'] == [], f'{label}: {n} kunder, tom rest')

print('3) Subscriptions-kassen er uændret:')
S = home._act([it('TESTKUNDE S%02d A/S' % i, i, 'none', sid='SUB%02d' % i) for i in range(15)], T, 'subs')
check(all('rest' not in S[p] for p in S) and len(S['both']['customers']) == 12 and S['both']['total'] == 15 and 'value' not in S['both']['customers'][0],
      'Ingen rest, højst 12 aftalekunder, intet beløb')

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
