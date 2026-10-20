"""v1.22.0 (TODO 31): valutakurs i tilbud = ECB's dagskurs + tillæg; manuel kurs = endelig kurs med begrundelse.
Kræver kørende server (python app.py) i en mappe uden rigtig renewals.db. Kun opdigtede data; kursen fra ECB simuleres.
Kør fra repo-roden: python tests/fx_test.py"""
import json, re, sys, os, urllib.request, urllib.error
sys.path.insert(0, os.path.abspath('.'))
from playwright.sync_api import sync_playwright

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
op = urllib.request.build_opener()
tok = re.search(r"'X-CRM-Token',\s*'([^']+)'|const T='([^']+)'", op.open('http://127.0.0.1:8765/').read().decode())
op.addheaders = [('X-CRM-Token', [g for g in tok.groups() if g][0]), ('Origin', 'http://127.0.0.1:8765'), ('Content-Type', 'application/json')]
def call(path, body=None):
    req = urllib.request.Request('http://127.0.0.1:8765' + path, data=None if body is None else json.dumps(body).encode(), method='GET' if body is None else 'POST')
    try:
        r = op.open(req); return r.status, json.loads(r.read())
    except urllib.error.HTTPError as e:
        return e.code, json.loads(e.read() or b'{}')

print('1) Tillæg under Indstillinger:')
s, d = call('/api/fx/markup'); check(s == 200 and d['markup'] == '2', f"Standard er 2 % ({d.get('markup')})")
s, d = call('/api/fx/markup', {'markup': '2,5'}); check(s == 200 and d['markup'] == '2.5', 'Tillæg kan ændres (2,5 %)')
s, d = call('/api/fx/markup', {'markup': '35'}); check(s == 400, 'Tillæg over 20 % afvises')
call('/api/fx/markup', {'markup': '2'})

import app
w = app.with_markup({'date': '2026-10-20', 'source': 'ECB', 'usd_dkk': '6.586100', 'rates': {'DKK': '6.586100', 'EUR': '0.880000', 'USD': '1'}}, '2')
check(w['usd_dkk'] == '6.586100' and w['with_markup']['usd_dkk'] == '6.717822', f"ECB 6,5861 + 2 % = {w['with_markup']['usd_dkk']} (kildekursen bevares)")
check(w['with_markup']['rates']['USD'] == '1' and w['with_markup']['rates']['EUR'] == '0.897600', 'Tillæg på øvrige valutaer, ikke på USD')

print('2) Gem tilbud – kontrol af kursen:')
line = {'row': 28, 'product': 'CON-SNT-C9300', 'description': 'Test', 'net_usd': '100', 'qty': '1', 'tier': 'Basic', 'line_dg': '20', 'excluded': False}
base = {'kind': 'renewal', 'lines': [line], 'name': 'TESTKUNDE ALFA A/S', 'draft': 'KL-9001', 'owner': 'Anna', 'dg': '20', 'fx_date': '2026-10-20', 'currency': 'DKK', 'language': 'da', 'save_mode': 'update'}
ok_auto = dict(base, fx='6.717822', fx_meta={'mode': 'auto', 'source_rate': '6.586100', 'markup': '2', 'source': 'ECB', 'history': []})
s, d = call('/api/save', ok_auto); check(s == 200, f'Automatisk kurs (ECB + 2 %) gemmes ({d})')
qid = d.get('id')
s, d = call('/api/save', dict(ok_auto, draft='KL-9002', fx='6.852179')); check(s == 400 and 'passer ikke' in d.get('error', ''), 'Dobbelt tillæg (kurs med tillæg brugt som kildekurs) afvises')
man = dict(base, draft='KL-9003', fx='6.70', fx_meta={'mode': 'manual', 'reason': '', 'by': 'Anna'})
s, d = call('/api/save', man); check(s == 400 and 'begrundelse' in d.get('error', ''), 'Manuel kurs uden begrundelse afvises')
man['fx_meta'] = {'mode': 'manual', 'reason': 'Aftalt kurs med kunden', 'by': 'Anna', 'history': [{'at': '2026-10-20T10:00:00', 'by': 'Anna', 'type': 'manual', 'from': '6.717822', 'to': '6.70', 'reason': 'Aftalt kurs med kunden'}]}
s, d = call('/api/save', man); check(s == 200, 'Manuel kurs med begrundelse gemmes')
mid = d.get('id')
ea = dict(man, kind='ea', draft='EA-9004')
s, d = call('/api/save', ea); check(s == 200, 'Manuel kurs virker også på EA-tilbud')
s, q = call(f'/api/quotes/{mid}')
meta = json.loads(q.get('fx_meta') or '{}')
check(q.get('fx') == '6.70' and meta.get('mode') == 'manual' and meta.get('markup') == '0' and meta.get('reason') == 'Aftalt kurs med kunden', 'Manuel kurs gemmes som den endelige kurs (intet tillæg) med begrundelse')
check(meta.get('history') and meta['history'][0]['from'] == '6.717822' and meta['history'][0]['by'] == 'Anna', 'Historik: hvem, hvornår, fra/til og hvorfor')
s, q = call(f'/api/quotes/{qid}')
check(json.loads(q.get('fx_meta') or '{}').get('source_rate') == '6.586100', 'Automatisk kurs gemmer kildekurs og tillæg hver for sig')
s, d = call('/api/save', dict(base, draft='KL-9005', fx='6.60')); check(s == 200, 'Tilbud uden kursoplysninger (fra før v1.22.0) kan stadig gemmes')

print('3) Brugerflade:')
with sync_playwright() as p:
    b = p.chromium.launch(); pg = b.new_page(viewport={'width': 1400, 'height': 1000})
    errs, dialogs = [], []
    pg.on('pageerror', lambda e: errs.append(str(e))); pg.on('dialog', lambda dl: (dialogs.append(dl.message), dl.accept()))
    pg.route('**/api/fx/latest', lambda r: r.fulfill(status=200, content_type='application/json', body=json.dumps(
        app.with_markup({'date': '2026-10-20', 'source': 'ECB – referencekurser (ikke Navision-kurser)', 'usd_dkk': '6.586100',
                         'rates': {'DKK': '6.586100', 'EUR': '0.880000', 'NOK': '10.900000', 'SEK': '10.500000', 'USD': '1'}}, '2'))))
    pg.goto('http://127.0.0.1:8765/#createPanel'); pg.wait_for_timeout(1500)
    pg.click('a.nav-item[href="#createPanel"]'); pg.wait_for_timeout(800)
    pg.click('#retryFx'); pg.wait_for_timeout(800)
    st = pg.inner_text('#fxStatus')
    check(pg.input_value('#fx') == '6.717822' and 'ECB 6,5861 + 2 % tillæg = 6,7178' in st, f'Tilbuddet viser kildekurs + tillæg = brugt kurs ({st[:70]})')
    check(pg.is_visible('#unlock'), '"Ret kurs manuelt" er altid tilgængelig')
    pg.click('#unlock'); pg.fill('#fx', '6.7'); pg.click('#relock'); pg.wait_for_timeout(300)
    check(any('begrundelse' in m for m in dialogs) and pg.is_visible('#fxManualBox'), 'Manuel kurs kræver begrundelse')
    pg.fill('#fxReason', 'Aftalt kurs med kunden'); pg.click('#relock'); pg.wait_for_timeout(300)
    st = pg.inner_text('#fxStatus')
    check('Manuel kurs 6,7000 DKK pr. USD (intet tillæg)' in st and 'Aftalt kurs med kunden' in st, f'Manuel kurs vises som endelig kurs uden tillæg ({st[:80]})')
    pg.click('#unlock'); pg.fill('#fx', '9'); pg.click('#fxCancel'); pg.wait_for_timeout(200)
    check(pg.input_value('#fx') == '6.7', 'Annullér genskaber den forrige kurs')
    pg.click('a.nav-item[href="#settingsPanel"]') if pg.locator('a.nav-item[href="#settingsPanel"]').count() else pg.goto('http://127.0.0.1:8765/#settingsPanel')
    pg.wait_for_timeout(600)
    check(pg.input_value('#fxMarkup') == '2', 'Tillægget vises under Indstillinger')
    check(not errs, f'Ingen JS-fejl ({errs[:2]})')
    b.close()

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
