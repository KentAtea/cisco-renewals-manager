"""Timekontrol-workflowet (#139, review af PR #140): højst én kommentar pr. mærkeperiode, også over flere sider,
og et fejlet GitHub-opslag giver en fejlet kørsel uden kommentar på sagen (aldrig "ingen kommentar"/"allerede kommenteret").

Kører scriptet fra .github/workflows/timekontrol.yml mod et falsk `gh`, der svarer som GitHubs REST-API med sider
(per_page/page/since) og gemmer kommentarer i stedet for at skrive. Intet sendes til GitHub, og workflowet aktiveres ikke.
Kræver bash og jq (findes på Linux og i GitHub Actions). Kun opdigtede data.

    python tests/timekontrol_test.py
"""
import datetime as dt
import json
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
WORKFLOW = ROOT / '.github' / 'workflows' / 'timekontrol.yml'

FAKE_GH = r'''#!/usr/bin/env python3
import json, os, sys, subprocess, urllib.parse as up
a = sys.argv[1:]
assert a[0] == 'api', a
a = a[1:]
jq = body = url = None
i = 0
while i < len(a):
    if a[i] == '--jq': jq = a[i + 1]; i += 2
    elif a[i] == '-f': body = a[i + 1].split('=', 1)[1]; i += 2
    elif a[i] == '--silent': i += 1
    elif a[i].startswith('-'): sys.exit('ukendt flag: ' + a[i])
    else: url = a[i]; i += 1
st = json.load(open(os.environ['TK_STATE']))
p = up.urlparse(url); q = dict(up.parse_qsl(p.query)); parts = p.path.split('/')
if body is not None:
    with open(os.environ['TK_POSTS'], 'a') as f:
        f.write(json.dumps({'issue': parts[4], 'body': body}) + '\n')
    sys.exit(0)
page, per = int(q.get('page', 1)), int(q.get('per_page', 30))
fail = os.environ.get('TK_FAIL', '')   # fx "comments:2" = kommentarer, side 2 fejler (HTTP 503)
if fail and fail.split(':')[0] == parts[-1] and int(fail.split(':')[1]) == page:
    sys.stderr.write('gh: HTTP 503 simulated %s failure\n' % parts[-1])
    sys.exit(1)
if parts[-1] == 'issues':
    items = [{'number': int(n)} for n, iss in st.items() if q['labels'] in iss['labels']]
elif parts[-1] == 'events':
    items = st[parts[4]]['events']
else:
    items = [c for c in st[parts[4]]['comments'] if c['updated_at'] >= q.get('since', '')]
out = json.dumps(items[(page - 1) * per: page * per])
if jq:
    out = subprocess.run(['jq', '-r', jq], input=out, capture_output=True, text=True, check=True).stdout.rstrip('\n')
print(out)
'''


def run_block():
    """Scriptet under `run: |` i workflowet (uden YAML-bibliotek)."""
    lines = WORKFLOW.read_text(encoding='utf-8').splitlines()
    start = next(i for i, l in enumerate(lines) if l.strip() == 'run: |') + 1
    indent = len(lines[start]) - len(lines[start].lstrip())
    out = []
    for l in lines[start:]:
        if l.strip() and len(l) - len(l.lstrip()) < indent:
            break
        out.append(l[indent:])
    return '\n'.join(out) + '\n'


NOW = dt.datetime.now(dt.timezone.utc)


def t(days):
    return (NOW - dt.timedelta(days=days)).strftime('%Y-%m-%dT%H:%M:%SZ')


def com(days, marker=False):
    return {'created_at': t(days), 'updated_at': t(days),
            'body': '<!-- timekontrol -->\nTidligere kontrol' if marker else 'Almindelig kommentar'}


def ev(days, name='i-gang', event='labeled'):
    return {'event': event, 'created_at': t(days), 'label': {'name': name}}


def run_raw(tmp, script, state, fail=''):
    """Kør scriptet; returnér (exitkode, kommentarer). Timeout fanger et script, der hænger."""
    sp, pp = tmp / 'state.json', tmp / 'posts.jsonl'
    sp.write_text(json.dumps(state)); pp.touch()
    env = dict(os.environ, PATH=f'{tmp}{os.pathsep}' + os.environ['PATH'], TK_STATE=str(sp), TK_POSTS=str(pp),
               REPO='test/repo', TK_FAIL=fail)
    try:
        r = subprocess.run(['bash', '-c', script], env=env, capture_output=True, text=True, timeout=60)
        code = r.returncode
    except subprocess.TimeoutExpired:
        code = 'timeout'
    return code, [json.loads(l) for l in pp.read_text().splitlines()]


def run(tmp, script, state):
    code, posts = run_raw(tmp, script, state)
    if code != 0:
        raise AssertionError(f'scriptet fejlede (exit {code})')
    return posts


def main():
    for tool in ('bash', 'jq'):
        if not shutil.which(tool):
            print(f'FEJL: {tool} mangler – testen kræver bash og jq.')
            return 1
    script = run_block()
    cases = [
        ('100 kommentarer i perioden + markør på side 2 → ingen ny kommentar',
         {'1': {'labels': ['i-gang'], 'events': [ev(5)], 'comments': [com(4.9) for _ in range(100)] + [com(1, True)]}}, 0),
        ('Ingen markør, 150 kommentarer (to sider) → præcis én',
         {'1': {'labels': ['i-gang'], 'events': [ev(5)], 'comments': [com(4.5) for _ in range(150)]}}, 1),
        ('Markør fra tidligere mærkeperiode → ny kommentar',
         {'1': {'labels': ['i-gang'], 'events': [ev(10), ev(9, event='unlabeled'), ev(4)], 'comments': [com(8, True)]}}, 1),
        ('150 hændelser, seneste mærkning (1 dag) på side 2 → ingen kommentar',
         {'1': {'labels': ['i-gang'], 'events': [ev(5)] + [ev(4, 'andet') for _ in range(148)] + [ev(1)], 'comments': []}}, 0),
        ('til-review sat for 1 dag siden → ingen kommentar',
         {'2': {'labels': ['til-review'], 'events': [ev(1, 'til-review')], 'comments': []}}, 0),
        ('til-review sat for 3 dage siden → præcis én',
         {'3': {'labels': ['til-review'], 'events': [ev(3, 'til-review')], 'comments': []}}, 1),
    ]
    fails = 0
    with tempfile.TemporaryDirectory() as d:
        tmp = Path(d)
        gh = tmp / 'gh'
        gh.write_text(FAKE_GH); gh.chmod(0o755)
        for name, state, want in cases:
            (tmp / 'posts.jsonl').unlink(missing_ok=True)
            got = len(run(tmp, script, state))
            ok = got == want
            fails += not ok
            print(f"{'OK  ' if ok else 'FEJL'} {name}: forventet {want}, fik {got}")
        # To kørsler i træk: den første kommentar lander på side 2 og skal ses ved næste kørsel.
        state = {'1': {'labels': ['i-gang'], 'events': [ev(5)], 'comments': [com(4) for _ in range(120)]}}
        (tmp / 'posts.jsonl').unlink(missing_ok=True)
        first = run(tmp, script, state)
        state['1']['comments'].append({'created_at': t(0), 'updated_at': t(0), 'body': first[0]['body']})
        total = len(run(tmp, script, state))
        ok = total == 1 and first[0]['body'].startswith('<!-- timekontrol -->') and 'Til PA & Stabschef: #1' in first[0]['body']
        fails += not ok
        print(f"{'OK  ' if ok else 'FEJL'} To kørsler i træk (markør på side 2): forventet 1 i alt, fik {total}")

        # API-fejl (review af PR #140): kørslen skal fejle (exit ≠ 0) og må ikke skrive på den berørte sag.
        stale = {'labels': ['i-gang'], 'events': [ev(5)], 'comments': []}
        errors = [
            ('Kommentarer fejler (side 1)', {'1': dict(stale)}, 'comments:1', '1'),
            ('Kommentarer fejler på side 2 (100 uden markør på side 1)',
             {'1': dict(stale, comments=[com(4.5) for _ in range(100)])}, 'comments:2', '1'),
            ('Hændelser fejler på side 2 (100 hændelser på side 1)',
             {'1': dict(stale, events=[ev(5)] + [ev(4, 'andet') for _ in range(99)])}, 'events:2', '1'),
            ('Listen over sager fejler', {'1': dict(stale)}, 'issues:1', None),
        ]
        for name, state, fail, issue in errors:
            (tmp / 'posts.jsonl').unlink(missing_ok=True)
            code, posts = run_raw(tmp, script, state, fail)
            on_issue = [p for p in posts if issue is None or p['issue'] == issue]
            ok = code not in (0, 'timeout') and not on_issue
            fails += not ok
            print(f"{'OK  ' if ok else 'FEJL'} {name}: forventet exit ≠ 0 og 0 kommentarer, fik exit {code} og {len(on_issue)}")
    print('Alle bestået.' if not fails else f'FEJL: {fails} tilfælde fejlede.')
    return 1 if fails else 0


if __name__ == '__main__':
    sys.exit(main())
