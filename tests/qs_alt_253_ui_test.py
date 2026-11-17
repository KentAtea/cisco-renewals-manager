"""#253 tilbudsalternativer i brugerfladen (v1.63.0, designspec issuecomment-6959143721 afsnit 4–6, 9–11 og testplanen i
afsnit 14): rækken "Tilbudsalternativer" i QS-forhåndsvisningen (rækker · grupper · "N QS-linjer", 0-tilstand, regnestykket
med fire slags grupper), gruppekortet (én række pr. alternativ, tilbudsfelterne altid vist, "forskellig" kun på forskellige
felter, Status som tekst – aldrig et statusmærke, fodrækken, E3 med delrækker og "her ville det give 2,0 og 350,00", E9 "helt
ens – tælles én gang", "(uden beskrivelse)", over 20 alternativer, sikret mod HTML), konfliktkortene E5–E8 ("Årsag" kun på
årsagsfeltet og den ekstra forklaring), tastatur, fokus, oplæsning og 375 px. Gem = forhåndsvisningen.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database).
Kun opdigtede data (instans 9902xx, SYNTH-…, TQ-…, TESTKUNDE ALFA A/S, Anna = administrator).
Kør fra repo-roden: python tests/qs_alt_253_ui_test.py"""
import crm_login
import sys, os, io, datetime
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
from playwright.sync_api import sync_playwright
import qs

B = 'http://127.0.0.1:8765'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
call = crm_login.call
ADMIN = 'Anna'
T = datetime.date.today()
END = T + datetime.timedelta(days=90)
INST = lambda n: str(990200 + n)
SER = lambda n: 'SYNTH-V%d' % n
PROD = 'SYNTH-P3'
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
         'Architecture': 'SYNTH-A', 'Quantity': 1, '[Adjusted Opportunity]': 1200, 'Line Cancelled': 'No', 'Tilbuds nr.': 'TQ-1000'}
    d.update(kw); return d
D = lambda v: {'Beskrivelse': v}

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(range(1, 41)):
    row = {'Product /Offer Name': PROD, 'Subscription ID/Contract Number': '6%07d' % n, 'Status': 'ACTIVE', 'End Date': END.strftime('%d-%b-%Y'),
           'PAK/Serial Number': SER(n), 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-SYNTH', 'Service Level/Offer Type': 'SNT',
           'End Customer ID': '9902', 'End Customer Name': 'TESTKUNDE ALFA A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
    ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
wb.close()
st, pv = call('POST', '/api/ccwr/preview', headers={'X-Filename': 'svc.xlsx'}, body=b.getvalue(), profile=ADMIN)
st2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'}, ADMIN)
check(st == 200 and st2 == 200, f'CCW-R-eksport indlæst ({st}/{st2})')

ROWS = [
    q(1, **D('Tilbud 1 år')), q(1, **D('Tilbud 3 år')),                                                     # E1 (rækker 2–3)
    q(2, **D('Tilbud 1 år'), **{'Tilbuds nr.': 'TQ-1'}), q(2, **D('Tilbud 2 år'), **{'Tilbuds nr.': 'TQ-2'}),
    q(2, **D('Tilbud 3 år'), **{'Tilbuds nr.': 'TQ-3'}), q(2, **D('Tilbud 5 år'), **{'Tilbuds nr.': 'TQ-4'}),  # E2 (4–7)
    q(3, **D('Tilbud 1 år'), Architecture='SYNTH-A', Quantity=0.6, **{'[Adjusted Opportunity]': 60}),
    q(3, **D('Tilbud 1 år'), Architecture='SYNTH-B', Quantity=0.4, **{'[Adjusted Opportunity]': 40}),
    q(3, **D('Tilbud 3 år'), Architecture='SYNTH-A', Quantity=0.6, **{'[Adjusted Opportunity]': 150}),
    q(3, **D('Tilbud 3 år'), Architecture='SYNTH-B', Quantity=0.4, **{'[Adjusted Opportunity]': 100}),       # E3 (8–11)
    q(4, Status='Åben'), q(4, Status=''),                                                                     # E4 (12–13)
    q(5, **D('Tilbud 1 år')), q(5, **D('Tilbud 3 år'), **{'Line Cancelled': 'Yes'}),                          # E5 (14–15)
    q(6, **D('Tilbud 1 år')), q(6, **D('Tilbud 3 år'), **{'Debitor Nummer': '100300'}),                       # E6 (16–17)
    q(7, **D('Tilbud 1 år'), Architecture='SYNTH-A', Quantity=0.6), q(7, **D('Tilbud 1 år'), Architecture='', Quantity=0.4),
    q(7, **D('Tilbud 3 år')),                                                                                 # E7 (18–20)
    q(8, **D('Tilbud 1 år'), TableName='PYRR'), q(8, **D('Tilbud 3 år'), TableName='FYRR'),                   # E8 (21–22)
    q(9, **D('Tilbud 3 år')), q(9, **D('Tilbud 1 år')), q(9, **D('Tilbud 3 år')),                             # E9 (23–25)
    q(10, **D(''), **{'Tilbuds nr.': 'TQ-1001'}), q(10, **D('<b>Tilbud</b> 3 år'), **{'Tilbuds nr.': 'TQ-1001'}),   # E10a + HTML (26–27)
    *[q(11, **D(f'Tilbud {i} md.'), **{'Tilbuds nr.': f'TQ-11{i:02d}'}) for i in range(1, 23)],               # 22 alternativer (28–49)
    q(12, Architecture='SYNTH-A', Quantity=0.5), q(12, Architecture='SYNTH-B', Quantity=0.5),                  # almindelig opdeling (50–51)
    q(13),                                                                                                     # enkeltstående (52)
    # Review AFL-326-2 P3: 2 af 3 tilbud delt, Quantity tom i alle rækker (53–57)
    q(14, **D('Tilbud 1 år'), Architecture='SYNTH-A', Quantity='', **{'[Adjusted Opportunity]': 10}),
    q(14, **D('Tilbud 1 år'), Architecture='SYNTH-B', Quantity='', **{'[Adjusted Opportunity]': 20}),
    q(14, **D('Tilbud 2 år'), Architecture='SYNTH-A', Quantity='', **{'[Adjusted Opportunity]': 30}),
    q(14, **D('Tilbud 2 år'), Architecture='SYNTH-B', Quantity='', **{'[Adjusted Opportunity]': 40}),
    q(14, **D('Tilbud 3 år'), Quantity='', **{'[Adjusted Opportunity]': 50}),
]
BLOB = xlsx('Sheet1', QS_H, ROWS)
ZERO = xlsx('Sheet1', QS_H, [q(20), q(21), q(21)])
os.makedirs('tdb', exist_ok=True); os.makedirs('shots', exist_ok=True)
FILE = os.path.abspath('tdb/QS_ALT_253_UI.xlsx'); open(FILE, 'wb').write(BLOB)
ZFILE = os.path.abspath('tdb/QS_ALT_253_UI_0.xlsx'); open(ZFILE, 'wb').write(ZERO)
N_ALT, ALT_ROWS = 8, 2 + 4 + 4 + 2 + 3 + 2 + 22 + 5

with sync_playwright() as p:
    br = p.chromium.launch(); pg = crm_login.browser_page(br, ADMIN, viewport={'width': 1400, 'height': 1000})
    errs = []; pg.on('pageerror', lambda e: errs.append(str(e))); pg.on('dialog', lambda d: d.accept())
    pg.goto(B); pg.wait_for_timeout(1200)
    pg.click('a.nav-item[href="#settingsPanel"]'); pg.click('#settingsTabs [data-tab="data"]'); pg.wait_for_timeout(400)

    print('1) 0-tilstanden: ingen tilbudsalternativer i filen:')
    pg.set_input_files('#pmcFile', ZFILE); pg.wait_for_selector('#qsPreviewBox #qs253', timeout=30000)
    zr = pg.locator('#qs253 tr[data-qs-group="offers"]')
    check(zr.count() == 1 and zr.locator('[data-qs253-rows]').inner_text().strip() == '0' and zr.locator('.qs253-to').inner_text().strip() == '–',
          'Rækken "Tilbudsalternativer" står med 0 · 0 · "–"')
    check('Flere tilbud på samme enhed' in zr.inner_text() and pg.locator('[data-qs253-toggle="offers"]').count() == 0, 'Hjælpeteksten står, intet link')
    check('tilbudsalternativer' not in pg.inner_text('#qs253 [data-qs253-sum]'), 'Regnestykket uden led for tilbudsalternativer, når N = 0')
    pg.click('#qsCancel'); pg.wait_for_timeout(300)

    print('2) Tallene: rækken "Tilbudsalternativer" og regnestykket:')
    pg.set_input_files('#pmcFile', FILE); pg.wait_for_selector('#qsPreviewBox #qs253', timeout=30000)
    rows = [x.get_attribute('data-qs-group') for x in pg.locator('#qs253 tr[data-qs-group]').all()]
    check(rows == ['same', 'split', 'offers', 'conflict'], f'Rækken står mellem Architecture-opdelinger og Konflikter ({rows})')
    cell = lambda k, a: pg.inner_text(f'#qs253 tr[data-qs-group="{k}"] [data-qs253-{a}]').strip()
    check((cell('offers', 'rows'), cell('offers', 'groups')) == (str(ALT_ROWS), str(N_ALT)), f'Tilbudsalternativer: {ALT_ROWS} rækker · {N_ALT} grupper')
    ro = pg.inner_text('#qs253 tr[data-qs-group="offers"]')
    check(f'{N_ALT} QS-linjer' in ro and 'Tilbudsalternativer' in ro, f'"Bliver til": {N_ALT} QS-linjer')
    check('Intet tilbud vælges, og antal og beløb lægges ikke sammen på tværs af tilbuddene.' in ro, 'Hjælpeteksten (designspec 4.1)')
    s = pg.inner_text('#qs253 [data-qs253-sum]')
    lines = 1 + 0 + 1 + N_ALT
    check(f'Sådan bliver {len(ROWS)} rækker til {lines} QS-linjer: 1 enkeltstående rækker + 0 ens gentagelser + 1 samlede opdelinger + {N_ALT} linjer med tilbudsalternativer.' in s,
          f'Regnestykket med fire slags grupper ({s})')
    check(pg.locator('#qsPreviewBox [data-qs253-warn]').count() == 1 and '4 konfliktgrupper' in pg.inner_text('#qsPreviewBox [data-qs253-warn]'),
          'Advarslen tæller kun konflikterne (4)')

    print('3) Gruppekortet (designspec 5):')
    tg = pg.locator('#qs253 [data-qs253-toggle="offers"]')
    check(tg.inner_text().strip() == f'▸ Vis eksempler ({N_ALT} grupper)' and tg.get_attribute('aria-controls') == 'qs253-offers', f'Knappen "Vis eksempler ({N_ALT} grupper)" med aria-controls')
    tg.focus(); pg.keyboard.press('Enter'); pg.wait_for_timeout(150)
    reg = pg.locator('#qs253-offers')
    check(tg.get_attribute('aria-expanded') == 'true' and reg.is_visible() and pg.evaluate("document.activeElement.dataset.qs253Toggle") == 'offers',
          'Tastatur: Enter folder ud, fokus bliver på knappen')
    card = lambda r: reg.locator('[data-qs253-card]').filter(has_text=f'Rækkerne {r} i filen').first
    c1 = card('2 og 3'); t1 = c1.inner_text()
    check('2 tilbudsalternativer' in t1 and 'Flere tilbud på samme enhed. Programmet vælger ikke et af dem.' in t1, 'E1: mærket "2 tilbudsalternativer" og første linje')
    check(c1.locator('.crm-status').count() == 0 and 'Hvorfor:' not in t1, 'Ingen gul farve og ingen "Hvorfor:"')
    heads = [x.strip() for x in c1.locator('thead th').all_inner_texts()]
    check(heads == ['Alternativ', 'Rækker i filen', 'Tilbuds nr.', 'Status', 'Beskrivelse forskellig', 'Quantity', '[Adjusted Opportunity]'],
          f'Kolonnerne – tilbudsfelterne altid, "forskellig" kun på Beskrivelse ({heads})')
    check(c1.locator('thead th', has_text='Beskrivelse').get_attribute('aria-label') == 'Beskrivelse, forskellig', 'Oplæsning: "Beskrivelse, forskellig"')
    check([x.strip() for x in c1.locator('tbody th[scope=row]').all_inner_texts()] == ['Alternativ 1', 'Alternativ 2'], 'Én række pr. alternativ (th scope="row")')
    foot = c1.locator('tfoot').inner_text()
    check('QS-linjen' in foot and 'Tom på linjen – intet tilbud vælges' in foot and '1.200' in foot and 'ens i alle 2' in foot,
          f'Fodrækken: tom på linjen, beløb én gang med "ens i alle 2" ({foot!r})')
    check(c1.locator('tfoot td[aria-label="1.200, ens i alle 2 tilbudsalternativer"]').count() == 1, 'Oplæsning: "1.200, ens i alle 2 tilbudsalternativer"')
    check('Forskelligt i gruppen: Beskrivelse. Alle andre felter er ens i de 2 rækker.' in t1, 'Teksten under tabellen')
    check(c1.get_attribute('role') == 'group' and 'tilbudsalternativer' in c1.locator('caption').inner_text(), 'Kortet er role="group" med skjult caption')
    c4 = card('12 og 13')
    check(c4.locator('[class*="status--"]').count() == 0 and 'Åben' in c4.inner_text(), 'E4: Status (QS) som almindelig tekst – aldrig statusmærke')
    check(c4.locator('tbody tr').nth(1).locator('td').nth(2).inner_text().strip() == '(tom)', 'E4: tom Status = "(tom)"')
    c3 = card('8–11'); t3 = c3.inner_text()
    check('Hvert tilbud er delt på flere Architecture-rækker.' in t3, 'E3: "Hvert tilbud er delt på flere Architecture-rækker."')
    check(c3.locator('tr.qs253-part').count() == 4 and 'delrække' in c3.locator('tr.qs253-part').first.inner_text(), 'E3: delrækkerne under hvert alternativ')
    check(c3.locator('tr.qs253-part .crm-sr').first.inner_text() == 'Delrække til alternativ 1, række 8', 'Oplæsning: "Delrække til alternativ 1, række 8"')
    a2 = c3.locator('tr[data-qs253-alt="2"]').inner_text()
    check('Opdelt på 2' in a2 and '250' in a2 and 'sum af 2' in a2, f'E3: alternativ 2 "Opdelt på 2" og summen 250 ("sum af 2") ({a2!r})')
    check('Står kun på alternativerne' in c3.locator('tfoot').inner_text() and '1,0' in c3.locator('tfoot').inner_text(), 'E3: Quantity 1,0 ens, beløbet "Står kun på alternativerne"')
    check('Antal og beløb lægges kun sammen inden for hvert alternativ – aldrig på tværs (her ville det give 2,0 og 350).' in t3, 'E3: "her ville det give 2,0 og 350"')
    c9 = card('23–25'); r9 = c9.locator('tr[data-qs253-alt="1"]').inner_text()
    check('23 og 25' in r9 and 'helt ens – tælles én gang' in r9, f'E9: "23 og 25" + "helt ens – tælles én gang" ({r9!r})')
    c10 = card('26 og 27')
    check('(uden beskrivelse)' in c10.inner_text() and '<b>Tilbud</b> 3 år' in c10.inner_text() and c10.locator('td b').count() == 0,
          'E10a: "(uden beskrivelse)"; HTML vises som tekst')
    c11 = reg.locator('[data-qs253-card]').filter(has_text='22 tilbudsalternativer').first
    check(c11.locator('tbody tr[data-qs253-alt]').count() == 20, 'Over 20 alternativer: de første 20')
    all_b = c11.locator('[data-qs253-alts]')
    check(all_b.inner_text().strip() == 'Vis alle 22 alternativer', 'Knappen "Vis alle 22 alternativer"')
    all_b.focus(); pg.keyboard.press('Enter'); pg.wait_for_timeout(100)
    check(c11.locator('tbody tr[data-qs253-alt]').count() == 22 and pg.evaluate('document.activeElement.tagName') == 'H4',
          '"Vis alle" viser alle 22 og flytter fokus til kortets overskrift')

    c14 = card('53–57'); t14 = c14.inner_text()
    check('2 af tilbuddene er delt på flere Architecture-rækker.' in t14, 'Review AFL-326-2 P3: "2 af tilbuddene er delt …" (ikke "Et af")')
    check('(her ville [Adjusted Opportunity] give 150).' in t14, 'Review AFL-326-2 P3: tom Quantity vises ikke som 0 – kun beløbet nævnes')
    check('give 0 og' not in t14, 'Ingen "0" for det tomme felt')
    print('4) Konfliktkort med tilbudsforskel (designspec 6):')
    pg.locator('#qs253 [data-qs253-toggle="conflict"]').click(); pg.wait_for_timeout(150)
    creg = pg.locator('#qs253-conflict')
    k5 = creg.locator('[data-qs253-card]').filter(has_text='Rækkerne 14 og 15 i filen').first
    heads = [x.strip() for x in k5.locator('thead th').all_inner_texts()]
    check(heads == ['Række', 'Line Cancelled Årsag', 'Beskrivelse'], f'E5: "Årsag" kun på Line Cancelled; Beskrivelse efter uden Årsag ({heads})')
    check('Tilbuds nr., Beskrivelse og Status må gerne være forskellige (tilbudsalternativer). Alle andre felter skal være ens.' in k5.inner_text(),
          'E5: den ekstra forklaring')
    k6 = creg.locator('[data-qs253-card]').filter(has_text='Rækkerne 16 og 17 i filen').first
    check('Debitor Nummer er forskellig.' in k6.inner_text(), 'E6: Debitor Nummer')
    k7 = creg.locator('[data-qs253-card]').filter(has_text='Rækkerne 18–20 i filen').first
    check('Architecture er tom i række 19.' in k7.inner_text(), 'E7: "Architecture er tom i række 19."')
    k8 = creg.locator('[data-qs253-card]').filter(has_text='Rækkerne 21 og 22 i filen').first
    check('PYRR og FYRR har samme slutdato.' in k8.inner_text() and k8.locator('[data-qs253-offernote]').count() == 1, 'E8: PYRR og FYRR + forklaringen')

    print('5) 375 px:')
    pg.set_viewport_size({'width': 375, 'height': 800}); pg.wait_for_timeout(200)
    over = pg.evaluate('document.documentElement.scrollWidth - document.documentElement.clientWidth')
    check(over <= 1, f'Siden ruller ikke vandret ({over} px)')
    m = pg.locator('#qs253 tr[data-qs-group="offers"] .qs253-m')
    check(m.is_visible() and m.inner_text().strip() == f'{ALT_ROWS} rækker · {N_ALT} grupper → {N_ALT} QS-linjer', f'Rækken som blok ({m.inner_text().strip()})')
    tb = tg.bounding_box()
    check(tb and tb['height'] >= 44, f'"Vis eksempler" mindst 44 px høj ({tb and tb["height"]})')
    cb = c3.bounding_box()
    check(cb and cb['width'] <= 375, f'Gruppekortet fylder højst skærmbredden ({cb and cb["width"]})')
    pg.screenshot(path='shots/qs_alt_253_375.png', full_page=True)
    pg.set_viewport_size({'width': 1400, 'height': 1000}); pg.wait_for_timeout(100)
    c3.screenshot(path='shots/qs_alt_253_kort.png')

    print('6) Gem = forhåndsvisningen:')
    pg.click('#qsConfirm'); pg.wait_for_timeout(2500)
    st, ov = call('GET', '/api/qs/overview', profile=ADMIN)
    last = (ov.get('import') or {}).get('counts') or ov.get('counts') or {}
    st, L = call('GET', '/api/qs/lines?q=' + INST(1), profile=ADMIN)
    r1 = next((x for x in L.get('rows', []) if x.get('instance') == INST(1)), None)
    check(r1 is not None and not r1.get('offer') and r1.get('match') == 'matched', 'E1 er gemt som én sikkert matchet QS-linje med tom QS-tilbudsnr.')
    st, L = call('GET', '/api/qs/lines?q=' + INST(5), profile=ADMIN)
    check(not [x for x in L.get('rows', []) if x.get('instance') == INST(5)], 'E5 (konflikt) er ikke gemt')
    st, L = call('GET', '/api/qs/lines', profile=ADMIN)
    check(L.get('total') == lines, f"QS-linjer i alt = forhåndsvisningens {lines} ({L.get('total')})")
    check(not errs, f'Ingen JavaScript-fejl ({errs[:2]})')
    br.close()

print()
if fails:
    print(f'{len(fails)} FEJL'); sys.exit(1)
print('ALLE #253-TILBUDSALTERNATIV-UI-TESTS OK')
