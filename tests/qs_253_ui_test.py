"""#253 + #254 i brugerfladen: gruppen "Samme enhed og slutdato i flere rækker" i QS-forhåndsvisningen – rækker og
grupper, regnestykket, gruppekortene (kun forskellige felter, årsager, (tom), ikke et tal, står 2 gange, sikret mod HTML),
summen på en Architecture-opdeling med dansk komma, "Vis 25 grupper mere" (fokus, oplæsning, alle er vist), for gammel
forhåndsvisning, fejl + Prøv igen, Vis alle N rækker, advarslen over knapperne, tastatur og 375 px. Rettigheder på
/api/qs/groups (kun administrator). Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database).
Kun opdigtede data (instans 9901xx, SYNTH-0…3, TESTKUNDE ALFA A/S, Anna = administrator, Carl = EA).
Kør fra repo-roden: python tests/qs_253_ui_test.py"""
import crm_login
import sys, os, io, json, datetime, sqlite3
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
from playwright.sync_api import sync_playwright
import qs

B = 'http://127.0.0.1:8765'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
call = crm_login.call
ADMIN, EA = 'Anna', 'Carl'
T = datetime.date.today()
END = T + datetime.timedelta(days=90)
INST = lambda n: str(990100 + n)
SER = lambda n: 'SYNTH-U%d' % n
PROD = 'SYNTH-P2'
QS_H = list(qs.HEADERS.values())
def xd(d): return (d - datetime.date(1899, 12, 30)).days
def xlsx(sheet, headers, rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet(sheet); ws.write_row(0, 0, headers)
    for i, r in enumerate(rows):
        for j, h in enumerate(headers):
            v = r.get(h, '')
            ws.write_number(1 + i, j, v) if isinstance(v, (int, float)) else ws.write_string(1 + i, j, str(v))
    wb.close(); return b.getvalue()
def q(n, **kw):
    d = {'TableName': 'FYRR', 'InstansId': INST(n), 'SerieNummer': SER(n), '[D Item Name]': PROD, 'D Service Level': 'SNT',
         '[D Item End Date]': xd(END), 'Debitor Navn': 'TESTKUNDE ALFA A/S', 'Service Ansvarlig': 'Bo', 'KAM': 'Carl', 'Servicetilstand': 'Tilvalgt',
         'Architecture': 'SYNTH-0', 'Quantity': 1, '[Adjusted Opportunity]': 100}
    d.update(kw); return d

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[EA], 'teams': ['ea'], 'is_admin': False, 'reset': True}, ADMIN)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(range(1, 41)):
    row = {'Product /Offer Name': PROD, 'Subscription ID/Contract Number': '7%07d' % n, 'Status': 'ACTIVE', 'End Date': END.strftime('%d-%b-%Y'),
           'PAK/Serial Number': SER(n), 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-SYNTH', 'Service Level/Offer Type': 'SNT',
           'End Customer ID': '9902', 'End Customer Name': 'TESTKUNDE ALFA A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
    ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
wb.close()
st, pv = call('POST', '/api/ccwr/preview', headers={'X-Filename': 'svc.xlsx'}, body=b.getvalue(), profile=ADMIN)
st2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'}, ADMIN)
check(st == 200 and st2 == 200, f'CCW-R-eksport indlæst ({st}/{st2})')

ROWS = [q(1), q(1),                                                                       # ens gentagelse (rækker 2–3)
        q(2, Architecture='SYNTH-0', Quantity=0.55, **{'[Adjusted Opportunity]': 55, 'OTRR Adjusted Renewed': 56}), q(2, Architecture='SYNTH-1', Quantity=0.36, **{'[Adjusted Opportunity]': 36}),
        q(2, Architecture='SYNTH-0', Quantity=0.08, **{'[Adjusted Opportunity]': 8}), q(2, Architecture='SYNTH-3', Quantity=0.01, **{'[Adjusted Opportunity]': 1234.5}),   # v1.55.2: SYNTH-0 to gange + OTRR
        q(3, **{'Service Ansvarlig': '<b>Anna</b>'}), q(3, **{'Service Ansvarlig': ''}),     # konflikt: HTML og (tom)  (rækker 8–9)
        q(4, Architecture='SYNTH-0', Quantity='abc'), q(4, Architecture='SYNTH-1', Quantity='1e400')]   # konflikt: ikke et tal + for stort tal (rækker 10–11, P2-1)
ROWS += [q(5, Architecture='SYNTH-0', Quantity=k, **{'Line Cancelled': 'Yes' if k == 1 else 'No'}) for k in range(1, 23)]   # konflikt med 22 rækker (Vis alle 22 rækker)
ROWS += [r for n in range(6, 33) for r in (q(n, **{'Service Ansvarlig': 'Anna'}), q(n, **{'Service Ansvarlig': 'Bo'}))]   # 27 konflikter mere
ROWS += [q(40)]
BLOB = xlsx('Sheet1', QS_H, ROWS)
os.makedirs('tdb', exist_ok=True); os.makedirs('shots', exist_ok=True)
FILE = os.path.abspath('tdb/QS_253_UI.xlsx'); open(FILE, 'wb').write(BLOB)
N_CONF = 30

print('1) /api/qs/groups – kun administrator, kun læsning:')
st, p1 = call('POST', '/api/pmc/import', headers={'X-Filename': 'QS.xlsx'}, body=BLOB, profile=ADMIN)
check(st == 200 and p1.get('kind') == 'qs' and p1['groups']['conflict']['total'] == N_CONF, f"Forhåndsvisningen har {N_CONF} konfliktgrupper ({st}, {p1.get('groups', {}).get('conflict', {}).get('total')})")
st, g = call('GET', '/api/qs/groups?token=%s&kind=conflict&offset=25' % p1['token'], profile=ADMIN)
check(st == 200 and len(g['items']) == 5 and g['total'] == N_CONF, f'Administrator henter de næste grupper ({st}, {len(g.get("items", []))})')
st, g = call('GET', '/api/qs/groups?token=%s&kind=conflict&offset=25' % p1['token'], profile=EA)
check(st == 403, f'Uden administratorret: afvist ({st})')
st, g = call('GET', '/api/qs/groups?token=findes-ikke&kind=conflict&offset=0', profile=ADMIN)
check(st == 410 and g.get('stale'), f'Ukendt/for gammel forhåndsvisning: 410 ({st})')
st, g = call('GET', '/api/qs/groups?token=%s&kind=alt&offset=0' % p1['token'], profile=ADMIN)
check(st == 400, f'Ukendt slags: 400 ({st})')
call('POST', '/api/qs/cancel', {'token': p1['token']}, ADMIN)
# Review AFL-268-5 (P2): en forhåndsvisning fra en ældre udgave (uden beregningsmarkør og _xnum) afvises af serveren
st, pl = call('POST', '/api/pmc/import', headers={'X-Filename': 'QS.xlsx'}, body=BLOB, profile=ADMIN)
with sqlite3.connect('renewals.db') as c:
    payload = json.loads(c.execute('SELECT payload FROM qs_stage WHERE token=?', (pl['token'],)).fetchone()[0])
    payload.pop('calc', None)
    for r in payload['records']: r.pop('_xnum', None)
    c.execute('UPDATE qs_stage SET payload=? WHERE token=?', (json.dumps(payload), pl['token']))
st, g = call('GET', '/api/qs/groups?token=%s&kind=conflict&offset=25' % pl['token'], profile=ADMIN)
check(st == 410 and 'ældre udgave' in g.get('error', ''), f'Ældre forhåndsvisning: "Vis 25 grupper mere" giver 410 ({st})')
st, x = call('POST', '/api/qs/confirm', {'token': pl['token']}, ADMIN)
check(st == 409 and x.get('stale') and 'ældre udgave' in x.get('error', ''), f'Ældre forhåndsvisning: Gem giver 409 forældet ({st})')
st, ov = call('GET', '/api/qs/overview', profile=ADMIN)
check(st == 200 and not ov.get('import'), 'Ældre forhåndsvisning: intet QS-data er gemt')
call('POST', '/api/qs/cancel', {'token': pl['token']}, ADMIN)

with sync_playwright() as p:
    br = p.chromium.launch(); pg = crm_login.browser_page(br, ADMIN, viewport={'width': 1400, 'height': 1000})
    errs = []; pg.on('pageerror', lambda e: errs.append(str(e))); pg.on('dialog', lambda d: d.accept())
    pg.goto(B); pg.wait_for_timeout(1200)
    pg.click('a.nav-item[href="#settingsPanel"]'); pg.click('#settingsTabs [data-tab="data"]'); pg.wait_for_timeout(400)
    pg.set_input_files('#pmcFile', FILE); pg.wait_for_selector('#qsPreviewBox #qs253', timeout=30000)
    print('2) Tallene: rækker og grupper, regnestykket og advarslen:')
    box = pg.inner_text('#qsPreviewBox')
    check('Samme enhed og slutdato i flere rækker' in box, 'Overskriften "Samme enhed og slutdato i flere rækker"')
    check('Dubletter med forskellige værdier' not in box and 'Ens dubletter' not in box, 'De gamle dubletrækker er fjernet fra hovedtabellen')
    cell = lambda k, a: pg.inner_text(f'#qs253 tr[data-qs-group="{k}"] [data-qs253-{a}]').strip()
    check((cell('same', 'rows'), cell('same', 'groups')) == ('2', '1'), 'Ens gentagelser: 2 rækker · 1 gruppe')
    check((cell('split', 'rows'), cell('split', 'groups')) == ('4', '1'), '4 rækker i 1 gruppe vises som 4 · 1 (ikke 4 grupper)')
    nconf_rows = 2 + 2 + 22 + 27 * 2
    check((cell('conflict', 'rows'), cell('conflict', 'groups')) == (str(nconf_rows), str(N_CONF)), f'Konflikter: {nconf_rows} rækker · {N_CONF} grupper')
    check('Gemmes ikke' in pg.inner_text('#qs253 tr[data-qs-group="conflict"]') and '1 QS-linjer' in pg.inner_text('#qs253 tr[data-qs-group="split"]'), 'Bliver til: "Gemmes ikke" / "1 QS-linjer"')
    s = pg.inner_text('#qs253 [data-qs253-sum]')
    check(f'Sådan bliver {len(ROWS)} rækker til 3 QS-linjer: 1 enkeltstående rækker + 1 ens gentagelser + 1 samlede opdelinger. De {nconf_rows} rækker i konflikt gemmes ikke.' in s, f'Regnestykket går op ({s})')
    w = pg.inner_text('#qsPreviewBox [data-qs253-warn]')
    check(f'{N_CONF} konfliktgrupper ({nconf_rows} rækker) gemmes ikke.' in w and 'Resten af filen kan gemmes nu' in w, 'Advarslen over knapperne')
    check(pg.locator('#qsPreviewBox [data-qs253-warn] ~ .ccwr-actions #qsConfirm').count() == 1, 'Advarslen står lige over Gem QS-data')

    print('3) Konfliktgrupper (#254): udfoldning, kort, sikkerhed og "Vis 25 grupper mere":')
    tg = pg.locator('#qs253 [data-qs253-toggle="conflict"]')
    check(tg.inner_text().strip() == f'▸ Vis konfliktgrupper (25 af {N_CONF})' and tg.get_attribute('aria-expanded') == 'false', 'Knappen "Vis konfliktgrupper (25 af 30)"')
    tg.focus(); pg.keyboard.press('Enter'); pg.wait_for_timeout(150)
    reg = pg.locator('#qs253-conflict')
    check(tg.get_attribute('aria-expanded') == 'true' and reg.is_visible() and tg.inner_text().strip() == '▾ Skjul konfliktgrupper', 'Tastatur: Enter folder ud (aria-expanded) og knappen hedder "Skjul konfliktgrupper"')
    check(pg.evaluate("document.activeElement.dataset.qs253Toggle") == 'conflict', 'Fokus bliver på knappen')
    check('Sådan løser du en konflikt' in reg.inner_text(), 'Info-beskeden "Sådan løser du en konflikt"')
    check(f'Viser 25 af {N_CONF} konfliktgrupper · i filens rækkefølge' in reg.inner_text(), 'Grænsen "Viser 25 af 30 konfliktgrupper"')
    c3 = reg.locator('[data-qs253-card]').filter(has_text='Rækkerne 8 og 9 i filen').first
    t3 = c3.inner_text()
    check('Kræver afklaring' in t3 and 'Hvorfor:' in t3 and 'Service Ansvarlig er forskellig.' in t3, 'Kortet: mærke, "Hvorfor:" og årsagen')
    check(f'Instans {INST(3)} · Serie {SER(3)} · Produkt {PROD} · Slut {END.strftime("%d-%m-%Y")} · TableName FYRR' in t3, 'Nøglelinjen med dansk dato og TableName')
    check('Kunde i QS: TESTKUNDE ALFA A/S' in t3, 'Kunde i QS')
    check('<b>Anna</b>' in t3 and c3.locator('td b').count() == 0, 'HTML i en celle vises som tekst (sikret mod HTML)')
    check(c3.locator('.qs253-empty').inner_text() == '(tom)', 'Tom celle vises som "(tom)"')
    heads = [x.strip() for x in c3.locator('thead th').all_inner_texts()]
    check(heads == ['Række', 'Service Ansvarlig Årsag'], f'Kun feltet, der er forskelligt, med mærket Årsag ({heads})')
    check(c3.get_attribute('role') == 'group' and c3.locator('caption').count() == 1, 'Kortet er role="group" med en skjult caption')
    c4 = reg.locator('[data-qs253-card]').filter(has_text='Rækkerne 10 og 11 i filen').first
    check('abc' in c4.inner_text() and 'ikke et tal' in c4.inner_text() and 'kan ikke læses som tal i række 10' in c4.inner_text(), '"ikke et tal" under værdien og årsagen')
    check('1e400' in c4.inner_text() and 'for stort tal' in c4.inner_text() and '0000000000' not in c4.inner_text(),
          '"for stort tal" under et tal uden for grænsen – vist som i filen, ingen lange nulrækker (P2-1)')
    c5 = reg.locator('[data-qs253-card]').filter(has_text='(22 rækker)').first
    check(c5.count() == 0, 'Sammenhængende rækker skrives som interval (ikke "… (22 rækker)")')
    c5 = reg.locator('[data-qs253-card]').filter(has_text='Rækkerne 12–33 i filen').first
    check(c5.locator('tbody tr').count() == 20 and 'Line Cancelled er forskellig.' in c5.inner_text() and 'gange' not in c5.inner_text(),
          'Over 20 rækker: de første 20 vises; årsagen Line Cancelled (ingen "står N gange", v1.55.2)')
    c5.locator('[data-qs253-all]').click(); pg.wait_for_timeout(100)
    check(c5.locator('tbody tr').count() == 22 and c5.locator('[data-qs253-all]').count() == 0, '"Vis alle 22 rækker" viser alle rækker')
    more = reg.locator('[data-qs253-more]')
    more.click(); pg.wait_for_function("document.querySelectorAll('#qs253-conflict [data-qs253-card]').length===30", timeout=10000)
    check(f'Viser {N_CONF} af {N_CONF} konfliktgrupper · alle er vist' in reg.inner_text() and reg.locator('[data-qs253-more]').count() == 0, '"Vis 25 grupper mere": alle er vist, ingen knap')
    check(pg.evaluate("document.activeElement.id") == 'qsg-conflict-25', 'Fokus flyttes til overskriften i det første nye kort')
    check(reg.locator('[data-qs253-showing]').get_attribute('aria-live') == 'polite', 'Antallet oplæses (aria-live)')

    print('4) Architecture-opdeling: summen med dansk komma og tusindtalspunktum:')
    pg.locator('#qs253 [data-qs253-toggle="split"]').click(); pg.wait_for_timeout(100)
    sc = pg.locator('#qs253-split [data-qs253-card]').first
    tx = sc.inner_text()
    check('Rækkerne 4–7 i filen' in tx and 'Samles til 1 linje' in tx, 'Kortet "Rækkerne 4–7 i filen" med mærket "Samles til 1 linje"')
    foot = sc.locator('tfoot').inner_text()
    check('QS-linjen · sum af 4 rækker' in foot and '1,00' in foot and '1.333,5' in foot, f'Sumrækken: 1,00 og 1.333,5 ({foot!r})')
    check('0,55' in tx and 'SYNTH-3' in tx and 'Delrækkerne gemmes uændret' in tx, 'Delrækkerne med dansk komma og teksten om, at de gemmes')
    check('OTRR Adjusted Renewed' in tx and '56' in tx and 'lægges ikke sammen' in foot and 'gange' not in tx and 'Hvorfor' not in tx,
          'v1.55.2: samme Architecture to gange er en opdeling; OTRR vises pr. række og "lægges ikke sammen" i sumrækken')
    pg.locator('#qs253 [data-qs253-toggle="same"]').click(); pg.wait_for_timeout(100)
    check('2 og 3' in pg.inner_text('#qs253-same') and '1 QS-linje' in pg.inner_text('#qs253-same'), 'Ens gentagelser: enkel tabel med "1 QS-linje"')
    pg.screenshot(path='shots/qs_253_preview.png', full_page=True)
    pg.locator('#qs253 .qs253-sumtbl').screenshot(path='shots/qs_253_tabel.png')
    sc.screenshot(path='shots/qs_253_opdeling.png'); c3.screenshot(path='shots/qs_253_konflikt.png')

    print('5) For gammel forhåndsvisning og fejl + Prøv igen:')
    pg.locator('#qs253 [data-qs253-toggle="conflict"]').click(); pg.locator('#qs253 [data-qs253-toggle="conflict"]').click()   # ind og ud igen (bevaret)
    check(reg.locator('[data-qs253-card]').count() == 30, 'Ind- og udfoldning bevarer de hentede grupper')
    pg.click('#qsCancel'); pg.wait_for_timeout(300)
    pg.set_input_files('#pmcFile', FILE); pg.wait_for_selector('#qsPreviewBox #qs253', timeout=30000)
    pg.locator('#qs253 [data-qs253-toggle="conflict"]').click()
    pg.route('**/api/qs/groups*', lambda r: r.fulfill(status=500, body='{"error":"x"}', content_type='application/json'))
    pg.locator('#qs253-conflict [data-qs253-more]').click(); pg.wait_for_selector('#qs253-conflict .qs253-err', timeout=5000)
    check('Grupperne kunne ikke hentes.' in pg.inner_text('#qs253-conflict .qs253-err'), 'Fejl: "Grupperne kunne ikke hentes." + Prøv igen')
    pg.unroute('**/api/qs/groups*')
    pg.locator('#qs253-conflict [data-qs253-retry]').click()
    pg.wait_for_function("document.querySelectorAll('#qs253-conflict [data-qs253-card]').length===30", timeout=10000)
    check(pg.locator('#qs253-conflict .qs253-err').count() == 0, 'Prøv igen henter grupperne')
    pg.click('#qsCancel'); pg.wait_for_timeout(300)
    pg.set_input_files('#pmcFile', FILE); pg.wait_for_selector('#qsPreviewBox #qs253', timeout=30000)
    tok = pg.evaluate('qsPending.token')
    with sqlite3.connect('renewals.db') as c:
        c.execute('UPDATE qs_stage SET created=? WHERE token=?', ((datetime.datetime.now() - datetime.timedelta(hours=3)).isoformat(timespec='seconds'), tok))
    pg.locator('#qs253 [data-qs253-toggle="conflict"]').click()
    pg.locator('#qs253-conflict [data-qs253-more]').click(); pg.wait_for_selector('#qs253-conflict [data-qs253-msg] .qs253-warn', timeout=5000)
    check('Forhåndsvisningen er for gammel (over 2 timer)' in pg.inner_text('#qs253-conflict [data-qs253-msg]') and pg.locator('#qs253-conflict [data-qs253-more]').count() == 0,
          'For gammel: gul besked "Indlæs filen igen … Intet er gemt." og ingen knap')
    pg.click('#qsCancel'); pg.wait_for_timeout(300)

    print('6) 375 px:')
    pg.set_viewport_size({'width': 375, 'height': 800}); pg.wait_for_timeout(200)
    pg.set_input_files('#pmcFile', FILE); pg.wait_for_selector('#qsPreviewBox #qs253', timeout=30000)
    pg.locator('#qs253 [data-qs253-toggle="conflict"]').click(); pg.locator('#qs253 [data-qs253-toggle="split"]').click(); pg.wait_for_timeout(200)
    over = pg.evaluate('document.documentElement.scrollWidth - document.documentElement.clientWidth')
    check(over <= 1, f'Siden ruller ikke vandret ({over} px)')
    mline = pg.inner_text('#qs253 tr[data-qs-group="conflict"] .qs253-m')
    check(f'{nconf_rows} rækker · {N_CONF} grupper → gemmes ikke' in mline, f'Smal skærm: "{nconf_rows} rækker · {N_CONF} grupper → gemmes ikke" på én linje')
    hb = pg.locator('#qs253-conflict [data-qs253-more]').bounding_box()
    check(hb and hb['height'] >= 44, f'"Vis 25 grupper mere" er mindst 44 px høj ({hb and hb["height"]})')
    pg.screenshot(path='shots/qs_253_375.png', full_page=True)
    pg.locator('#qs253').screenshot(path='shots/qs_253_375_boks.png')
    pg.click('#qsCancel')

    print('7) QS-listen (PR 2, designspec afsnit 8): samlet linje, delrækker, sum, tidligere importer, kolonnen Delrækker, 375 px:')
    SPL = lambda q0: [q(2, Architecture='SYNTH-0', Quantity=q0, **{'[Adjusted Opportunity]': 55, 'OTRR Adjusted Renewed': 651}), q(2, Architecture='SYNTH-1', Quantity=0.36, **{'[Adjusted Opportunity]': 36}),
                      q(2, Architecture='SYNTH-2', Quantity=0.08, **{'[Adjusted Opportunity]': 8}), q(2, Architecture='SYNTH-3', Quantity=0.01, **{'[Adjusted Opportunity]': 1234.5}), q(40)]
    for q0, name in ((0.47, 'QS_A.xlsx'), (0.55, 'QS_B.xlsx')):   # to importer: den anden er den seneste (summen 1,00)
        st, pv2 = call('POST', '/api/pmc/import', headers={'X-Filename': name}, body=xlsx('Sheet1', QS_H, SPL(q0)), profile=ADMIN)
        st2, cf2 = call('POST', '/api/qs/confirm', {'token': pv2.get('token')}, ADMIN)
        check(st == 200 and st2 == 200, f'{name} gemt ({st}/{st2})')
    st, lst = call('GET', '/api/qs/lines?limit=100', profile=ADMIN)
    sp = next((r for r in lst.get('rows', []) if r['instance'] == INST(2)), None)
    check(sp and sp['parts'] == 4 and sp['quantity'] == '1.00' and sp['architecture'] == qs.SPLIT_LABEL, f'Listen: samlet linje med summen 1.00 ({sp and (sp["parts"], sp["quantity"])})')
    st, x = call('GET', '/api/qs/parts?id=%s' % sp['qs_id'], profile=EA)
    check(st == 403, f'/api/qs/parts uden se-ret til Fornyelsesoverblikket: afvist ({st})')
    st, x = call('GET', '/api/qs/parts?id=abc', profile=ADMIN)
    check(st == 400, f'/api/qs/parts med ugyldig linje: 400 ({st})')
    pg.set_viewport_size({'width': 1400, 'height': 1000}); pg.wait_for_timeout(100)
    pg.evaluate("qsListOpen('')"); pg.wait_for_function("document.querySelector('#qsRows') && document.querySelector('#qsRows').dataset.state==='ready'", timeout=20000)
    meta = pg.inner_text('#qsImpMeta')
    check('· 2 linjer · heraf 1 samlet af flere delrækker' in meta, f'Importlinjen: "… · 2 linjer · heraf 1 samlet af flere delrækker" ({meta})')
    row = pg.locator('#qsRows tr').filter(has_text=INST(2)).first
    check('Samlet af 4 delrækker' in row.inner_text(), 'Matchtilstand: mærket "Samlet af 4 delrækker"')
    btn = row.locator('[data-qs-parts]')
    check(btn.get_attribute('aria-expanded') == 'false' and btn.inner_text().strip() == '▸ Vis delrækker', 'Knappen "▸ Vis delrækker"')
    btn.focus(); pg.keyboard.press('Enter'); pg.wait_for_selector('#qsRows .qs-parts table', timeout=10000)
    panel = pg.locator('#qsRows tr.qs-parts-row .qs-parts')
    pt = panel.inner_text()
    check(btn.get_attribute('aria-expanded') == 'true' and btn.inner_text().strip() == '▾ Skjul delrækker' and pg.evaluate("document.activeElement.dataset.qsParts") == str(sp['qs_id']),
          'Tastatur: Enter folder ud (aria-expanded), knappen hedder "Skjul delrækker", fokus bliver på knappen')
    check('Delrækker fra QS-filen' in pt and 'samlet af 4 delrækker fra den seneste QS-import (QS_B.xlsx' in pt, 'Panelet: overskrift og tekst med filnavn og dato')
    check(panel.locator('table').first.locator('tbody tr').count() == 4 and '0,55' in pt and '1.234,5' in pt and 'SYNTH-3' in pt, 'Delrækkerne med dansk komma og tusindtalspunktum')
    foot = panel.locator('tfoot').first.inner_text()
    check('Sum på QS-linjen' in foot and '1,00' in foot and '1.333,5' in foot, f'Sumrækken "Sum på QS-linjen" ({foot!r})')
    check('OTRR Adjusted Renewed' in pt and '651' in pt and 'Lægges ikke sammen' in foot, 'v1.55.2: delrækkernes OTRR vises; sumrækken siger "Lægges ikke sammen"')
    check('Tidligere QS-importer: 1' in pt and panel.locator('[data-qs-earlier-box]').is_hidden(), 'Tidligere importer: 1 (skjult indtil Vis)')
    eb = panel.locator('[data-qs-earlier]'); eb.click(); pg.wait_for_timeout(100)
    ebox = panel.locator('[data-qs-earlier-box]')
    check(ebox.is_visible() and 'QS_A.xlsx' in ebox.inner_text() and '0,47' in ebox.inner_text() and eb.get_attribute('aria-expanded') == 'true',
          'Vis delrækker fra tidligere importer: QS_A.xlsx med 0,47 (kun sporbarhed)')
    check('Delrækker' in (pg.locator('#qsColsMenu').text_content() or ''), 'Kolonnen "Delrækker" kan vælges i Kolonner …')
    pg.screenshot(path='shots/qs_253_liste.png')
    btn.click(); pg.wait_for_timeout(100)
    check(pg.locator('#qsRows tr.qs-parts-row').count() == 0 and btn.get_attribute('aria-expanded') == 'false', 'Skjul delrækker folder ind igen')
    pg.set_viewport_size({'width': 375, 'height': 800}); pg.wait_for_timeout(200)
    row.locator('[data-qs-parts]').click(); pg.wait_for_selector('#qsRows .qs-parts table', timeout=10000)
    over = pg.evaluate('document.documentElement.scrollWidth - document.documentElement.clientWidth')
    pw = pg.locator('#qsRows .qs-parts').bounding_box()
    check(over <= 1 and pw and pw['width'] <= 375, f'375 px: siden ruller ikke vandret, og panelet er højst skærmbredt ({over} px, {pw and pw["width"]})')
    hb = row.locator('[data-qs-parts]').bounding_box()
    check(hb and hb['height'] >= 44, f'375 px: "Vis delrækker" er mindst 44 px høj ({hb and hb["height"]})')
    pg.screenshot(path='shots/qs_253_liste_375.png', full_page=True)
    check(not errs, f'Ingen JavaScript-fejl ({errs[:2]})')
    br.close()

print()
if fails:
    print(f'{len(fails)} FEJL'); sys.exit(1)
print('ALLE #253-UI-TESTS OK')
