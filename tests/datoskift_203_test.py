"""#203: testene må ikke afhænge af, hvilken dag de køres.
1) Kvartalsvalget (period_status.quarter_options) kontrolleres direkte på kvartalsskift, månedsskift og i skudår:
   4 forrige + nuværende + 4 næste kvartaler, uden huller, og det ældste starter præcis 12 måneder før det nuværende
   kvartals start (på kvartalets første dag præcis 12 måneder tilbage, ellers mere).
2) subs_window_test og period_status_test køres med en fast dato (CRM_TEST_TODAY via tests/fixed_today.py) på de
   samme kritiske dage. period_status_test bruger faste eksempeldatoer fra nov. 2026 og køres derfor kun på dage
   omkring kvartalsskiftet 31-10/01-11-2026 og i FY27-Q2.
Uden server. Kun opdigtede data. Kør fra repo-roden: python tests/datoskift_203_test.py"""
import os, sys, subprocess, datetime, re
sys.path.insert(0, os.path.abspath('.'))
import fixed_today, period_status, home

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
d = datetime.date.fromisoformat
DAY = datetime.timedelta(days=1)

print('1) Kvartalsvalget på kritiske dage:')
for day in ('2026-10-31', '2026-11-01', '2026-11-02', '2026-11-30', '2026-12-01', '2027-01-31', '2027-02-01', '2027-04-30',
            '2027-05-01', '2027-07-31', '2027-08-01', '2028-02-01', '2028-02-29', '2028-03-01', '2028-05-01'):
    t = d(day)
    opts = period_status.quarter_options(today=t)
    q0 = fixed_today.cisco_quarter_start(t)
    cur = [o for o in opts if o['current']]
    ok = (len(opts) == 9 and len(cur) == 1 and opts[4] is cur[0] and d(cur[0]['from']) == q0 and d(cur[0]['from']) <= t <= d(cur[0]['to'])
          and all(d(b['from']) == d(a['to']) + DAY for a, b in zip(opts, opts[1:]))
          and all(o['key'] == home._quarter(d(o['from'])) == home._quarter(d(o['to'])) for o in opts)
          and d(opts[0]['from']) == fixed_today.add_quarters(q0, -4) and d(opts[-1]['to']) == fixed_today.add_quarters(q0, 5) - DAY)
    first = d(opts[0]['from'])
    back = (first == datetime.date(t.year - 1, t.month, 1)) if t == q0 else (first < datetime.date(t.year - 1, t.month, 1) or
                                                                         (first == datetime.date(t.year - 1, t.month, 1) and t.day > 1))
    check(ok and back, f'{day}: nuværende {cur[0]["key"] if cur else "?"}, ældste {opts[0]["key"]} fra {first} '
                       f'({"præcis" if t == q0 else "mere end"} 12 måneder tilbage), 9 kvartaler uden huller')

print('2) Testene med fast dato på kritiske dage:')
RUNS = {'subs_window_test': ('2026-10-31', '2026-11-01', '2026-11-02', '2026-11-30', '2026-12-01', '2027-01-31', '2027-02-01',
                             '2027-08-01', '2028-02-29', '2028-03-01'),
        'period_status_test': ('2026-10-28', '2026-10-31', '2026-11-01', '2026-11-02', '2026-11-30', '2026-12-01')}
FEJL = re.compile(r'^\s*FEJL\b.*$', re.M)
for test, days in RUNS.items():
    for day in days:
        env = dict(os.environ, CRM_TEST_TODAY=day)
        r = subprocess.run([sys.executable, os.path.join('tests', test + '.py')], env=env, capture_output=True, text=True, timeout=900)
        out = r.stdout + r.stderr
        bad = FEJL.findall(out)
        check(r.returncode == 0 and not bad and f'Fast dato i testen: {day}' in out,
              f'{test} den {day}: ' + ('alle kontroller bestået' if r.returncode == 0 and not bad else
                                       f'exitkode {r.returncode}; ' + ' | '.join(x.strip() for x in bad[:5]) + ('' if bad else out[-400:])))

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
