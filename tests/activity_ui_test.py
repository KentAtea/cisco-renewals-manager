"""v1.30.0: aktivitetslog via serveren – aktør, rettigheder og brugerflade. Kræver kørende server (python app.py) i en mappe
uden rigtig renewals.db (tom database). Kun opdigtede profiler (Anna = administrator, Bo = Renewal, Carl = EA).
Kør fra repo-roden: python tests/activity_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import urllib.request, urllib.parse, json, sys, re, os

B = 'http://127.0.0.1:8765'
op = crm_login.opener()
TOKEN = re.search(r"const T='([^']+)'", op.open(B + '/').read().decode()).group(1)
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
def call(method, path, data=None, profile=''):
    h = {'X-CRM-Token': TOKEN}
    if profile: h['X-CRM-Profile'] = urllib.parse.quote(profile)
    req = urllib.request.Request(B + path, data=json.dumps(data).encode() if data is not None else None, headers=h, method=method)
    try:
        with op.open(req, timeout=60) as r: return r.status, json.loads(r.read())
    except urllib.error.HTTPError as e: return e.code, json.loads(e.read() or b'{}')

emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
ADMIN, REN, EA = 'Anna', 'Bo', 'Carl'
print('1) Opsætning af testprofiler:')
st, _ = call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, profile=ADMIN)
st2, _ = call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False}, profile=ADMIN)
st3, _ = call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False}, profile=ADMIN)
check(st == st2 == st3 == 200, 'Administrator og to testprofiler sat op')
st, log = call('GET', '/api/activity/log?action=user_access', profile=ADMIN)
check(st == 200 and log['total'] >= 2 and all(r['actor'] == ADMIN for r in log['rows']), f'Ændring af rettigheder logges med administratoren ({log.get("total")})')

print('2) Tilbud: oprettet, opdateret og status – aktøren sættes af serveren:')
line = {'row': 28, 'product': 'CON-SNT-C9300', 'description': 'Test', 'net_usd': '100', 'qty': '1', 'tier': 'Basic', 'line_dg': '20', 'excluded': False}
q = {'kind': 'renewal', 'lines': [line], 'name': 'TESTKUNDE ALFA A/S', 'draft': 'KL-7301', 'owner': 'Bo', 'dg': '20', 'fx': '6.9', 'fx_date': '2026-10-20',
     'currency': 'DKK', 'language': 'da', 'save_mode': 'new_version', 'fx_meta': {'mode': 'manual', 'reason': 'Testkurs'}, 'actor': 'Snyder', 'activity_actor': 'Snyder'}
st, r = call('POST', '/api/save', q, profile=REN)
check(st == 200, f'Renewal-profil gemmer tilbud ({st} {r})')
qid = r.get('id')
st, r = call('POST', '/api/save', dict(q, save_mode='update', quote_id=qid, dg='25'), profile=REN)
st, r = call('POST', '/api/quote-action', {'id': qid, 'action': 'status', 'value': 'Sendt til kunden'}, profile=REN)
st, r = call('POST', '/api/quote-action', {'id': qid, 'action': 'status', 'value': 'Sendt til kunden'}, profile=REN)   # samme igen
st, h = call('GET', '/api/activity?' + urllib.parse.urlencode({'type': 'quote', 'key': 'renewal:KL-7301'}), profile=REN)
acts = [x['action'] for x in h.get('rows', [])]
check(st == 200 and acts == ['quote_status', 'quote_updated', 'quote_created'], f'Historik på tilbuddet: oprettet → opdateret → status (nyeste først) ({acts})')
check(all(x['actor'] == REN and x['actor_kind'] == 'testprofil' for x in h['rows']), 'Personen er den valgte testprofil – et navn sendt fra browseren ("Snyder") bruges aldrig')
upd = next(x for x in h['rows'] if x['action'] == 'quote_updated')
check(json.loads(upd['old_value'])['DG'] == '20' and json.loads(upd['new_value'])['DG'] == '25', 'Opdatering viser før/efter-sammendrag (DG)')
check(h['rows'][0]['old_value'] == 'Kladde' and h['rows'][0]['new_value'] == 'Sendt til kunden', 'Statusskift med før/efter; samme status igen giver ingen ny hændelse')

print('2b) Gennemgang af PR #57 – fund 3: alle gemte tilbudsfelter logges:')
hq = lambda: call('GET', '/api/activity?' + urllib.parse.urlencode({'type': 'quote', 'key': 'renewal:KL-7301'}), profile=REN)[1]['rows']
n0 = len(hq())
st, _ = call('POST', '/api/save', dict(q, save_mode='update', quote_id=qid, dg='25', status='Sendt til kunden', price_protection='2026-12-01'), profile=REN)
h = hq()
check(st == 200 and len(h) == n0 + 1 and h[0]['action'] == 'quote_updated' and json.loads(h[0]['old_value']) == {'prisbeskyttelse': ''}
      and json.loads(h[0]['new_value']) == {'prisbeskyttelse': '2026-12-01'}, f'Kun prisbeskyttelse ændret: logges med før/efter for netop det felt ({h[0]["old_value"]} → {h[0]["new_value"]})')
st, _ = call('POST', '/api/save', dict(q, save_mode='update', quote_id=qid, dg='25', status='Sendt til kunden', price_protection='2026-12-01', debtor_number='D-1001'), profile=REN)
h = hq()
check(st == 200 and len(h) == n0 + 2 and json.loads(h[0]['new_value']) == {'debitornummer': 'D-1001'}, 'Kun debitornummer ændret: logges med før/efter')
st, _ = call('POST', '/api/save', dict(q, save_mode='update', quote_id=qid, dg='25', status='Sendt til kunden', price_protection='2026-12-01', debtor_number='D-1001'), profile=REN)
check(len(hq()) == n0 + 2, 'Gem uden ændringer: ingen ny hændelse')

print('3) Hvem må se loggen:')
st, _ = call('GET', '/api/activity?' + urllib.parse.urlencode({'type': 'quote', 'key': 'renewal:KL-7301'}), profile=EA)
check(st == 200, 'EA må se historikken på et Renewal-tilbud (EA har se-adgang til Renewal-tilbud)')
st, _ = call('GET', '/api/activity?' + urllib.parse.urlencode({'type': 'line', 'key': 'I:1'}), profile=EA)
check(st == 403, 'EA uden adgang til Fornyelsesoverblikket kan ikke se en linjes historik (403)')
for who in (REN, EA, ''):
    st, _ = call('GET', '/api/activity/log', profile=who)
    check(st == 403, f'Hele loggen kun for administratoren – {who or "uden profil"} afvises (403)')
st, v = call('GET', '/api/activity/verify', profile=ADMIN)
check(st == 200 and v['ok'], f'Administratoren kan kontrollere loggen: {v.get("message")}')
st, _ = call('GET', '/api/activity?type=ukendt&key=x', profile=ADMIN)
check(st == 400, 'Ukendt type afvises')

print('4) Eksport logges:')
op.open(urllib.request.Request(B + f'/api/export/customer/{qid}', headers={'X-CRM-Token': TOKEN, 'X-CRM-Profile': REN})).read()
st, h = call('GET', '/api/activity?' + urllib.parse.urlencode({'type': 'quote', 'key': 'renewal:KL-7301'}), profile=REN)
check(h['rows'][0]['action'] == 'export' and h['rows'][0]['details'].get('eksport') == 'Kundetilbud (Excel)', 'Kundetilbud (Excel) står i tilbuddets historik')

print('5) Brugerflade:')
try:
    from playwright.sync_api import sync_playwright
except ImportError:
    # Gennemgang af PR #57: et overspring må ikke ligne en bestået test.
    print('  IKKE TESTET Brugerfladen: Playwright mangler (pip install playwright; playwright install chromium)')
    print('\nAPI-delen ' + ('OK' if not fails else f'{len(fails)} FEJL') + ' · brugerfladen IKKE TESTET'); sys.exit(1 if fails else 2)
os.makedirs('shots', exist_ok=True)
with sync_playwright() as p:
    b = p.chromium.launch(); pg = crm_login.browser_page(b, viewport={'width': 1400, 'height': 900})
    errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.add_init_script("try{localStorage.setItem('crm_me','Anna');localStorage.setItem('crm_settings_tab','log')}catch(e){}")
    pg.goto(B + '/'); pg.wait_for_timeout(1200)
    pg.locator('.sidebar a[href="#settingsPanel"]').first.click(); pg.wait_for_timeout(800)
    tab = pg.locator('#settingsTabs [data-tab="log"]')
    check(tab.count() == 1, 'Fanen "Aktivitetslog" vises for administratoren')
    tab.click(); pg.wait_for_timeout(900)
    txt = pg.locator('#actResult').inner_text()
    check('Tilbudsstatus ændret' in txt and 'Bo · testprofil' in txt, 'Loggen viser hændelse og "Bo · testprofil"')
    pg.click('#actVerify'); pg.wait_for_timeout(500)
    check('intakt' in pg.locator('#actVerifyMsg').inner_text(), 'Knappen "Kontrollér loggen" viser, at loggen er intakt')
    pg.screenshot(path='shots/activity_log.png', full_page=False)
    pg.locator('.sidebar a[href="#managePanel"]').first.click()
    pg.wait_for_timeout(500)
    btn = pg.locator('#history [data-hist-type="quote"]').first
    if btn.count():
        btn.click(force=True); pg.wait_for_timeout(700)
        check(pg.locator('#histDialog').is_visible() and 'Tilbud oprettet' in pg.locator('#histBody').inner_text(), 'Knappen 🕘 i tilbudslisten åbner historikken')
        pg.screenshot(path='shots/activity_quote_history.png'); pg.click('#histClose')
    else:
        check(False, 'Knappen 🕘 findes i tilbudslisten')
    check(not errs, f'Ingen JS-fejl ({errs[:2]})')
    b.close()
print('\nALLE OK' if not fails else f'\n{len(fails)} FEJL')
sys.exit(1 if fails else 0)
