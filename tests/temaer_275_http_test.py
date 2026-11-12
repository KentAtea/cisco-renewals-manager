"""#275 (v1.60.0, del 1 · PR A): sæsontemaernes ruter på serveren – rettigheder, "Se som …", 409, billedruten og log.

T8: upload/kontrol, Gem tema, perioder, Automatisk, pladser, Stop og Fjern kræver administrator og er spærret under
"Se som …". Det aktive tema og billederne kan ses af alle, der er logget ind. "Vis sæsonpynt" gemmes pr. profil (ikke
under "Se som …"). T3: billedruten sender Content-Security-Policy: default-src 'none' og nosniff. T10: hver ændring logges
uden filer. Kræver kørende program med tom database (python tools/run_tests.py starter det). Kun opdigtede data.
Kør fra repo-roden: python tests/temaer_275_http_test.py"""
import datetime
import json
import os
import sqlite3
import sys
import urllib.request
sys.path.insert(0, os.path.abspath('tests'))
import crm_login as L   # noqa: E402
import temaer_275_data as D   # noqa: E402

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
DB = os.path.abspath('renewals.db')


def raw_post(path, body, profile='', headers=None):
    sid = L.admin_sid() if not profile else L.sid(profile)
    st, js, _, _ = L.raw('POST', path, sid=sid, body=body, headers=dict({'Content-Type': 'application/zip'}, **(headers or {})))
    return st, js


def get_raw(path, profile=''):
    sid = L.admin_sid() if not profile else L.sid(profile)
    req = urllib.request.Request(L.B + path, headers={'X-CRM-Token': L.token(), 'Cookie': f'{L.COOKIE}={sid}'})
    try:
        r = L.op.open(req, timeout=60)
        return r.status, r.headers, r.read()
    except urllib.error.HTTPError as e:
        return e.code, e.headers, e.read()


print('0) Opdigtede brugere')
L.admin_sid()
st, emps = L.call('GET', '/api/employees')
EMP = {e['display_name']: e['id'] for e in emps['employees']}
st, r = L.call('POST', '/api/users/access', {'id': EMP['Bo'], 'teams': ['renewal'], 'is_admin': False, 'perms': {'home': 'view', 'renewal': 'edit'}})
check(st == 200, f'Bo: almindelig medarbejder ({st})')

print('1) Uden tema: programmet ser ud som i dag')
st, ov = L.call('GET', '/api/temaer', profile='Bo')
check(st == 200 and [t['key'] for t in ov['themes']] == ['jul'] and ov['themes'][0]['bundled'] and ov['can_edit'] is False,
      f'Bo kan se temalisten (kun den medfølgende Jul) uden ret til at ændre ({st})')
check(ov['themes'][0]['auto'], 'PR B: den medfølgende Jul har Automatisk fra start')
st, av = L.call('GET', '/api/temaer/aktivt', profile='Bo')
TODAY = datetime.date.fromisoformat(av['today'])
st, ov = L.call('GET', '/api/temaer')
check(st == 200 and ov['can_edit'] is True, 'Administratoren må ændre')
# Testen skal give samme resultat hele året: Jul slås fra, så testtemaet med perioden omkring i dag kan få Automatisk
st, r = L.call('POST', '/api/temaer/indstillinger', {'rev': ov['rev'], 'themes': [{'key': 'jul', 'auto': False}]})
check(st == 200 and r['changed'] == ['jul'], f'Administratoren slår Automatisk fra for Jul ({st})')
st, av = L.call('GET', '/api/temaer/aktivt', profile='Bo')
check(st == 200 and av['active'] is None and av['show'] is True, 'Intet aktivt tema; pynten vises som standard')

print('2) Kontrol og Gem tema – kun administrator')
start, end = TODAY - datetime.timedelta(days=2), TODAY + datetime.timedelta(days=3)
if (start.month, start.day) == (2, 29) or (end.month, end.day) == (2, 29):
    start, end = start - datetime.timedelta(days=1), end + datetime.timedelta(days=1)
fm = lambda d: f'{d.day}-{d.month}'
PKG = D.pack(periode={'fra': fm(start), 'til': fm(end)}, nedtaelling=None)
st, r = raw_post('/api/temaer/kontrol', PKG, profile='Bo')
check(st == 403, f'Bo: kontrol afvises ({st})')
st, rep = raw_post('/api/temaer/kontrol', PKG)
check(st == 200 and rep['ok'] and rep['info']['texts']['title'] == 'Glædelig jul, Anna' and rep['token'], f'Kontrol: ok med administratorens fornavn ({st})')
with sqlite3.connect(DB) as c:
    n0 = c.execute('SELECT COUNT(*) FROM theme_packages').fetchone()[0]
check(n0 == 0, 'Kontrollen gemmer intet')
st, r = raw_post('/api/temaer/kontrol', D.pack(files={'figur.svg': D.svg(70, 62, '<script>alert(1)</script>')}))
check(st == 200 and not r['ok'] and any(p['check'] == 'kode' for p in r['problems']), 'Usikker pakke: kontrollen viser årsagen')
st, r = raw_post('/api/temaer/kontrol', b'x' * (5 * 1024 * 1024 + 10))
check(st == 400 and r.get('too_big') and 'Intet er gemt' in r['error'], f'Over 5 MB afvises, før filen læses ({st})')
st, r = raw_post('/api/temaer/gem', PKG, profile='Bo', headers={'X-Theme-Check': rep['token']})
check(st == 403, f'Bo: Gem tema afvises ({st})')
st, r = raw_post('/api/temaer/gem', PKG, headers={'X-Theme-Check': 'forkert'})
check(st == 409 and r.get('stale') and r['report']['ok'], f'Forældet kontrol: 409 med en ny kontrol ({st})')
st, r = raw_post('/api/temaer/gem', D.pack(files={'figur.svg': D.svg(70, 62, '<script/>')}), headers={'X-Theme-Check': rep['token']})
check(st == 409, f'En anden fil end den kontrollerede afvises ({st})')
st, saved = raw_post('/api/temaer/gem', PKG, headers={'X-Theme-Check': rep['token']})
check(st == 200 and saved['ok'] and saved['auto'], f'Gem tema: gemt med Automatisk ({st}, {saved})')
with sqlite3.connect(DB) as c:
    ev = c.execute("SELECT action,entity_type,entity_key,actor,details FROM activity_log WHERE entity_type='theme' AND entity_key='testjul'").fetchall()
check(len(ev) == 1 and ev[0][:4] == ('theme_uploaded', 'theme', 'testjul', 'Anna') and '<svg' not in (ev[0][4] or ''),
      f'Aktivitetslog: tema uploadet af Anna – uden filer ({ev[:1]})')

print('3) Det aktive tema og billederne – for alle, der er logget ind')
st, av = L.call('GET', '/api/temaer/aktivt', profile='Bo')
check(st == 200 and av['active'] and av['active']['key'] == 'testjul' and av['active']['band']['title'] == 'Glædelig jul, Bo',
      f'Bo ser det aktive tema med sit eget fornavn ({st})')
url = av['active']['images']['band_wide']
st, h, b = get_raw(url, profile='Bo')
check(st == 200 and h['Content-Type'] == 'image/svg+xml' and b.startswith(b'<svg'), f'Billedet kan hentes ({st})')
check("default-src 'none'" in (h['Content-Security-Policy'] or '') and h['X-Content-Type-Options'] == 'nosniff',
      f"Billedruten: Content-Security-Policy default-src 'none' og nosniff ({h['Content-Security-Policy']})")
st, h, b = get_raw('/api/temaer/billede/999/hat', profile='Bo')
check(st == 404, 'Ukendt billede: 404')
req = urllib.request.Request(L.B + url, headers={'X-CRM-Token': L.token()})
try:
    st = L.op.open(req, timeout=30).status
except urllib.error.HTTPError as e:
    st = e.code
check(st == 401, f'Uden login: billedet kan ikke hentes ({st})')
st, r = L.call('GET', '/api/temaer/aktivt?preview=testjul', profile='Bo')
check(st == 403, f'Bo kan ikke forhåndsvise ({st})')
st, r = L.call('GET', '/api/temaer/aktivt?preview=testjul')
check(st == 200 and r['preview']['key'] == 'testjul', 'Administratoren kan forhåndsvise')

print('4) Indstillinger, Stop og Fjern')
st, ov = L.call('GET', '/api/temaer')
rev = ov['rev']
st, r = L.call('POST', '/api/temaer/indstillinger', {'rev': rev, 'themes': [{'key': 'testjul', 'places': ['band', 'hat']}]}, profile='Bo')
check(st == 403, f'Bo: indstillinger afvises ({st})')
st, r = L.call('POST', '/api/temaer/indstillinger', {'rev': 'gammel', 'themes': []})
check(st == 409, f'Forældet side: 409 ({st})')
st, r = L.call('POST', '/api/temaer/indstillinger', {'rev': rev, 'themes': [{'key': 'testjul', 'period': {'from': '29-2', 'to': '3-3'}}]})
check(st == 400 and r.get('field') == 'testjul' and '29-02' in r['error'], f'29-02 afvises med feltet ({st})')
st, r = L.call('POST', '/api/temaer/indstillinger', {'rev': rev, 'themes': [{'key': 'testjul', 'places': ['band', 'hat']}]})
check(st == 200 and r['ok'] and r['changed'] == ['testjul'], f'Pladser gemt ({st})')
st, av = L.call('GET', '/api/temaer/aktivt', profile='Bo')
check(av['active']['places'] == ['band', 'hat'] and 'menu_top' not in av['active']['images'], 'Kun de valgte pladser vises')
st, r = L.call('POST', '/api/temaer/fjern', {'key': 'testjul', 'rev': r['rev']})
check(st == 409, f'Et aktivt tema kan ikke fjernes ({st})')
st, ov = L.call('GET', '/api/temaer')
st, r = L.call('POST', '/api/temaer/stop', {'key': 'testjul', 'rev': ov['rev']}, profile='Bo')
check(st == 403, f'Bo: Stop afvises ({st})')
st, r = L.call('POST', '/api/temaer/stop', {'key': 'testjul', 'rev': ov['rev']})
check(st == 200 and r['ok'], f'Stop Testjul nu ({st})')
st, av = L.call('GET', '/api/temaer/aktivt', profile='Bo')
check(av['active'] is None, 'Efter Stop er der intet aktivt tema')
st, r = L.call('POST', '/api/temaer/fjern', {'key': 'testjul', 'rev': r['rev']})
check(st == 200 and [t['key'] for t in r['themes']] == ['jul'], f'Fjern: temaet vises ikke længere ({st})')
with sqlite3.connect(DB) as c:
    acts = [x[0] for x in c.execute("SELECT action FROM activity_log WHERE entity_type='theme' AND entity_key='testjul' ORDER BY id")]
    kept = c.execute('SELECT COUNT(*), COUNT(removed_at) FROM theme_packages').fetchone()
check(acts == ['theme_uploaded', 'theme_places', 'theme_stopped', 'theme_removed'], f'Log: uploadet, pladser, stoppet, fjernet ({acts})')
check(kept == (1, 1), 'Den fjernede pakke er markeret – intet er slettet')

print('5) "Vis sæsonpynt" og "Se som …"')
st, r = L.call('POST', '/api/me/saesonpynt', {'show': False}, profile='Bo')
check(st == 200 and r['show'] is False, f'Bo slår pynten fra for sig selv ({st})')
st, av = L.call('GET', '/api/temaer/aktivt', profile='Bo')
check(av['show'] is False, 'Valget er gemt på Bos profil')
st, av = L.call('GET', '/api/temaer/aktivt')
check(av['show'] is True, 'Administratorens valg er uændret')
with sqlite3.connect(DB) as c:
    n = c.execute("SELECT COUNT(*) FROM activity_log WHERE entity_type='theme'").fetchone()[0]
check(n == 5, '"Vis sæsonpynt" logges ikke')
st, r = L.call('POST', '/api/auth/view-as', {'employee_id': EMP['Bo']})
check(st == 200, 'Administratoren ser programmet som Bo')
st, av = L.call('GET', '/api/temaer/aktivt')
check(st == 200 and av['show'] is False, '"Se som …": Bos valg vises')
st, ov = L.call('GET', '/api/temaer')
check(st == 200 and ov['can_edit'] is False, '"Se som …": temaerne kan ses, men ikke ændres')
st, r = L.call('POST', '/api/me/saesonpynt', {'show': True})
check(st == 403 and r.get('read_only'), f'"Se som …": "Vis sæsonpynt" gemmes ikke ({st})')
for path in ('/api/temaer/kontrol', '/api/temaer/gem'):
    st, r = raw_post(path, PKG)
    check(st == 403 and r.get('read_only'), f'"Se som …": {path} afvises ({st})')
for path in ('/api/temaer/indstillinger', '/api/temaer/stop', '/api/temaer/fjern'):
    st, r = L.call('POST', path, {'rev': '', 'themes': []})
    check(st == 403 and r.get('read_only'), f'"Se som …": {path} afvises ({st})')
L.call('POST', '/api/auth/view-as/stop')

print('\nResultat:', 'ALT OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
