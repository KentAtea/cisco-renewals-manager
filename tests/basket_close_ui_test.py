"""v1.31.0 leverance 2 (#62): afslut, annullér og genåbn fornyelseskurve – rettigheder på serveren og skærmtest af
knapper, årsag, bekræftelse (flueben), optælling og historik.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE OMEGA, Anna = administrator, Bo = Renewal, Carl = EA). Kør fra repo-roden: python tests/basket_close_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import sys, os, io, json, re, datetime, urllib.request, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter

B = 'http://127.0.0.1:8765'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
op = crm_login.opener()
TOKEN = re.search(r"const T='([^']+)'", op.open(B + '/').read().decode()).group(1)
def call(method, path, data=None, profile='', raw=None, headers=None):
    h = {'X-CRM-Token': TOKEN, **(headers or {})}
    if profile: h['X-CRM-Profile'] = urllib.parse.quote(profile)
    body = raw if raw is not None else (json.dumps(data).encode() if data is not None else None)
    req = urllib.request.Request(B + path, data=body, headers=h, method=method)
    try:
        with op.open(req, timeout=300) as r: return r.status, json.loads(r.read())
    except urllib.error.HTTPError as e: return e.code, json.loads(e.read() or b'{}')
ADMIN, REN, EA = 'Anna', 'Bo', 'Carl'
T = datetime.date.today()
INST = lambda n: str(770100 + n)

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'reset': True}, ADMIN)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def svc(n):
    return {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '7%07d' % n, 'Status': 'ACTIVE',
            'End Date': (T + datetime.timedelta(days=50 + n)).strftime('%d-%b-%Y'), 'PAK/Serial Number': 'FOCO%04d' % n, 'Instance Number': INST(n),
            'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '996', 'End Customer Name': 'TESTKUNDE OMEGA A/S',
            'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(range(1, 5)): ws.write_row(5 + i, 0, [svc(n).get(h, '') for h in HDR])
wb.close()
st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
st2, cf = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'}, ADMIN)
check(st == 200 and st2 == 200, f'CCW-R-eksport indlæst ({st}/{st2})')
def overview(): return {r['instance']: r for r in call('GET', '/api/renewal?' + urllib.parse.urlencode({'q': 'TESTKUNDE OMEGA'}), profile=REN)[1]['rows']}
O = overview()
build = call('GET', '/api/renewal?q=TESTKUNDE+OMEGA', profile=REN)[1]['build']
st, r = call('POST', '/api/baskets/move', {'source': 'overview', 'rids': [O[INST(n)]['rid'] for n in (1, 2, 3)], 'build': build,
                                           'target': {'new': {'name': 'Omega – UI'}}, 'confirm': True}, REN)
check(st == 200 and r.get('target') == 'GK-00001', f'Kurv GK-00001 oprettet med 3 linjer ({st})')
bid = r['target_id']
st, r = call('POST', '/api/renewal/edit', {'rids': [O[INST(2)]['rid']], 'field': 'customer_status', 'value': 'Booket', 'reason': 'Testårsag (opdigtet)', 'build': build}, REN)
check(st == 200, 'Linje 2 er Booket')

print('1) Rettigheder på serveren:')
for path, data in (('/api/baskets/close', {'basket_id': bid, 'action': 'close'}), ('/api/baskets/close', {'basket_id': bid, 'action': 'cancel'}),
                   ('/api/baskets/reopen', {'basket_id': bid, 'reason': 'x'})):
    st, x = call('POST', path, data, EA)
    check(st == 403 and x.get('forbidden'), f'{path} ({data.get("action", "genåbn")}) uden redigeringsret til overblikket: afvist (403)')
st, x = call('POST', '/api/baskets/close', {'basket_id': bid, 'action': 'close'}, REN)
check(st == 200 and x.get('dry_run') and x['plan']['after'] == {'none': 2, 'in_progress': 0, 'booked': 1, 'declined': 0} and x['plan']['unfinished'] == 2,
      f"Bo får planen: efter afslutning 2 Ikke behandlet, 1 Booket – 2 uafsluttede ({x.get('plan', {}).get('after')})")
st, x = call('POST', '/api/baskets/close', {'basket_id': bid, 'action': 'close', 'confirm': True, 'key': x['plan']['key'], 'reason': 'Færdig'}, REN)
check(st == 409 and x.get('need_ack') and x.get('plan'), 'Bekræftelse uden flueben: 409 med optællingen')

from playwright.sync_api import sync_playwright
print('2) Brugerflade:')
os.makedirs('shots', exist_ok=True)
with sync_playwright() as p:
    br = p.chromium.launch(); pg = crm_login.browser_page(br, viewport={'width': 1500, 'height': 1000})
    errs = []
    pg.on('pageerror', lambda e: errs.append(str(e)))
    def use(profile):
        pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(profile)})"); pg.reload(); pg.wait_for_timeout(1500)
    pg.goto(B + '/'); use(REN)
    pg.click('a.nav-item[href="#basketPanel"]'); pg.wait_for_timeout(1500)
    pg.click('#bkList tr[data-bk] >> text=GK-00001'); pg.wait_for_selector('#bkDetail h3')
    check(pg.locator('#bkClose').is_visible() and pg.locator('#bkCancel').is_visible() and pg.locator('#bkReopen').count() == 0,
          'Åben kurv: knapperne "Afslut kurv…" og "Annullér…" vises (ikke "Genåbn")')
    pg.click('#bkClose'); pg.wait_for_selector('#bkCRGo')
    txt = pg.inner_text('#bkCDBody')
    check('Efter afslutning' in txt and '2 Ikke behandlet' in txt and '1 Booket' in txt, 'Dialogen viser faktiske antal efter afslutningen')
    check(pg.locator('#bkCRGo').is_disabled() and pg.locator('#bkCRAck').count() == 1, 'Uafsluttede linjer: knappen er låst, indtil fluebenet er sat')
    pg.check('input[name="bkCR"][value="Andet"]'); pg.check('#bkCRAck'); pg.click('#bkCRGo'); pg.wait_for_timeout(700)
    check('Skriv en årsag' in pg.inner_text('#bkCRMsg') and pg.locator('#bkCloseDlg').is_visible(), '"Andet" uden tekst: dialogen bliver åben med en besked')
    pg.locator('#basketPanel').page.screenshot(path='shots/basket_close_dialog.png')
    # Noget ændres imens (linje 3 Booket) – bekræftelsen viser den nye optælling
    st, r = call('POST', '/api/renewal/edit', {'rids': [O[INST(3)]['rid']], 'field': 'customer_status', 'value': 'Booket', 'reason': 'Testårsag (opdigtet)',
                                               'build': call('GET', '/api/renewal?q=TESTKUNDE+OMEGA', profile=REN)[1]['build']}, REN)
    pg.fill('#bkCRText', 'Overgået til tilbud'); pg.click('#bkCRGo'); pg.wait_for_timeout(1200)
    txt = pg.inner_text('#bkCDBody')
    check(pg.locator('#bkCloseDlg').is_visible() and 'ændret' in txt and '2 Booket' in txt, 'Ændret imens: dialogen viser den nye optælling og beder om ny bekræftelse')
    pg.check('input[name="bkCR"][value="Andet"]'); pg.fill('#bkCRText', 'Overgået til tilbud'); pg.check('#bkCRAck'); pg.click('#bkCRGo'); pg.wait_for_timeout(1500)
    check(not pg.locator('#bkCloseDlg').is_visible() and 'Afsluttet' in pg.inner_text('#bkDetail h3'), 'Kurven er afsluttet – mærket "Afsluttet" vises')
    info = pg.inner_text('#bkDetail .bk-closed')
    check('Bo' in info and 'Andet: Overgået til tilbud' in info, f'Afslutningen vises med person og årsag ({info[:80]})')
    check(pg.locator('#bkReopen').is_visible() and pg.locator('#bkClose').count() == 0 and pg.locator('#bkRemove').count() == 0 and pg.locator('#bkName').is_disabled(),
          'Afsluttet kurv: kun "Genåbn" – ingen fjern/flyt, og felterne kan ikke rettes')
    pg.locator('#basketPanel').screenshot(path='shots/basket_closed.png')
    pg.select_option('#bkState', 'closed'); pg.wait_for_timeout(900)
    check(pg.locator('#bkList tr[data-bk]').count() == 1 and 'Afsluttet' in pg.inner_text('#bkList'), 'Filtret "Afsluttede kurve" viser kurven med mærke')
    pg.select_option('#bkState', 'open'); pg.wait_for_timeout(900)
    check(pg.locator('#bkList tr[data-bk]').count() == 0, 'Filtret "Åbne kurve" viser den ikke')
    pg.click('#bkDetail [data-hist-type="basket"]'); pg.wait_for_timeout(900)
    h = pg.inner_text('#histBody')
    check('Gentegningskladde afsluttet' in h and 'Bo · testprofil' in h, 'Historikken viser afslutningen med person')
    pg.click('#histClose')
    pg.click('#bkReopen'); pg.wait_for_selector('#bkROGo'); pg.click('#bkROGo'); pg.wait_for_timeout(400)
    check('Skriv en kort årsag' in pg.inner_text('#bkROMsg'), 'Genåbn uden årsag: besked, intet sker')
    pg.fill('#bkROText', 'Kunden vendte tilbage'); pg.click('#bkROGo'); pg.wait_for_timeout(1500)
    check('Åben' in pg.inner_text('#bkDetail h3') and pg.locator('#bkClose').is_visible(), 'Kurven er åben igen')
    st, d = call('GET', f'/api/baskets/detail?id={bid}', profile=REN)
    check(len(d['lines']) == 3 and d['basket']['close_reason'] == '', 'Alle tre tilknytninger er aktive igen; afslutningsfelterne er nulstillet')
    # Gennemgang af PR #67: "Alle kurve" gennem hele forløbet – filtervalg i browseren → HTTP → viste liste.
    st, r = call('POST', '/api/baskets/move', {'source': 'overview', 'rids': [O[INST(4)]['rid']],
                                               'build': call('GET', '/api/renewal?q=TESTKUNDE+OMEGA', profile=REN)[1]['build'],
                                               'target': {'new': {'name': 'Omega – fejl'}}, 'confirm': True}, REN)
    bid2 = r['target_id']
    st, x = call('POST', '/api/baskets/close', {'basket_id': bid2, 'action': 'cancel'}, REN)
    st, x = call('POST', '/api/baskets/close', {'basket_id': bid2, 'action': 'cancel', 'confirm': True, 'key': x['plan']['key'], 'ack_unfinished': True}, REN)
    check(st == 200 and x.get('state') == 'cancelled', 'GK-00002 er annulleret (ved siden af den åbne GK-00001)')
    sent = []
    pg.on('request', lambda rq: sent.append(rq.url) if '/api/baskets?' in rq.url else None)
    pg.select_option('#bkState', label='Alle gentegningskladder'); pg.wait_for_timeout(1000)   # som brugeren vælger det (teksten)
    q = urllib.parse.parse_qs(urllib.parse.urlparse(sent[-1]).query, keep_blank_values=True) if sent else {}
    check(q.get('state') == ['all'], f'Filtret "Alle kurve" sender state=all til serveren ({q.get("state")})')
    shown = pg.inner_text('#bkList')
    check(pg.locator('#bkList tr[data-bk]').count() == 2 and 'GK-00001' in shown and 'GK-00002' in shown and 'Annulleret' in shown,
          f'Listen viser begge kurve – den åbne og den annullerede med mærke ({pg.locator("#bkList tr[data-bk]").count()})')
    pg.select_option('#bkState', 'open'); pg.wait_for_timeout(900)
    check(pg.locator('#bkList tr[data-bk]').count() == 1 and 'GK-00001' in pg.inner_text('#bkList'), '"Åbne kurve" viser kun den åbne')
    pg.select_option('#bkState', 'cancelled'); pg.wait_for_timeout(900)
    check(pg.locator('#bkList tr[data-bk]').count() == 1 and 'GK-00002' in pg.inner_text('#bkList'), '"Annullerede kurve" viser kun den annullerede')
    st, a = call('GET', '/api/baskets?state=all', profile=REN)
    st2, o = call('GET', '/api/baskets', profile=REN)
    check(len(a['baskets']) == 2 and [b['number'] for b in o['baskets']] == ['GK-00001'], 'Serveren: state=all giver alle; uden state er standarden åbne kurve (uændret)')
    use(EA)
    check(pg.locator('a.nav-item[href="#basketPanel"]').is_hidden(), 'Profil uden adgang til overblikket (EA): siden Fornyelseskurve vises ikke')
    # Carl får KUN se-ret til Fornyelsesoverblikket: kan se kurven, men ikke afslutte eller genåbne
    st, _ = call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'perms': {'home': 'view', 'renewal': 'view'}}, ADMIN)
    use(EA)
    pg.click('a.nav-item[href="#basketPanel"]'); pg.wait_for_timeout(1200)
    pg.click('#bkList tr[data-bk] >> text=GK-00001'); pg.wait_for_selector('#bkDetail h3')
    check(st == 200 and pg.locator('#bkClose').count() == 0 and pg.locator('#bkCancel').count() == 0 and pg.locator('#bkReopen').count() == 0,
          'Profil med se-ret: kurven kan ses, men der er ingen afslut-/annullér-/genåbn-knapper')
    st, x = call('POST', '/api/baskets/close', {'basket_id': bid, 'action': 'close'}, EA)
    check(st == 403, 'Se-ret giver heller ikke adgang via serveren (403)')
    check(not errs, f'Ingen JS-fejl ({errs[:2]})')
    br.close()
st, v = call('GET', '/api/activity/verify', profile=ADMIN)
check(st == 200 and v['ok'], f'Aktivitetsloggen er intakt ({v.get("message")})')
print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
