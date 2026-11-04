"""#230 (v1.50.0): Kundematch i brugerfladen og på serveren – designspec issuecomment-6616944396 (afsnit 2–8) med ejerens svar.
Kontrollerer: QS-forhåndsvisningens gruppe "Kunder (debitornummer)" = tallene efter gemning, statuslinjen med link til
Kundematch, kassen Kundematch under Datakontrol (valgknapper, søgning, rækker, årsager, Vis i QS-listen), afgørelser (Knyt,
Vælg kunde…-dialogen med fokus/Escape, Opret, Fortryd), rettigheder (Se på Kundekartotek = liste uden knapper; afgøre kræver
Koncernstruktur – rette; serveren afviser; "Se som …" er kun visning), Kundekartoteket (advarsel øverst, debitornummer i
listen og søgningen, "Navne og debitornumre", navneskift efter ny QS-fil) og 375 px uden vandret rulning.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data:
Anna = administrator, Bo = kun Se på Kundekartotek, Carl = Se på Kundekartotek + Koncernstruktur (rette), Dorthe = intet.
Kør fra repo-roden: python tests/kundematch_230_ui_test.py"""
import crm_login as L
import sys, os, io, json, datetime
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
from playwright.sync_api import sync_playwright
import qs

B = L.B
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
END = T + datetime.timedelta(days=80)
F = lambda d: d.strftime('%d-%b-%Y')
os.makedirs('tdb', exist_ok=True); os.makedirs('shots', exist_ok=True)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
CISCO = [('230001', 'FOCK1', '900100', 'TESTKUNDE ALFA A/S', '882100'), ('230002', 'FOCK2', '900100', 'TESTKUNDE ALFA A/S', '882100'),
         ('230003', 'FOCK3', '900200', 'TESTKUNDE DELTA A/S', '882200'), ('230004', 'FOCK4', '900300', 'TESTKUNDE BETA A/S', '882300')]
def ccwr_file():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, (inst, ser, gu, gun, ec) in enumerate(CISCO):
        row = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9230%03d' % i, 'Status': 'ACTIVE', 'End Date': F(END),
               'Start Date': F(END - datetime.timedelta(days=364)), 'PAK/Serial Number': ser, 'Instance Number': inst, 'Service SKU': 'CON-SNT-C9300',
               'Service Level/Offer Type': 'SNT', 'End Customer ID': ec, 'End Customer Name': gun, 'End Customer GU': gu, 'End Customer GU Name': gun,
               'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
        ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
    wb.close(); return b.getvalue()
H = list(qs.HEADERS.values())
def qrow(inst, ser, debno, name):
    d = {h: '' for h in H}
    d.update({'TableName': 'Service', '[D Item Name]': 'C9300-48P', 'D Service Level': 'SNT', 'Debitor Navn': name, 'Debitor Nummer': debno, 'Quantity': 1,
              'InstansId': inst, 'SerieNummer': ser, '[D Item End Date]': (END - datetime.date(1899, 12, 30)).days, 'Service Ansvarlig': 'Anna',
              'KAM': 'Carl', 'Servicetilstand': 'Tilvalgt'})
    return d
def qs_file(rows):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Sheet1'); ws.write_row(0, 0, H)
    for i, r in enumerate(rows):
        for j, h in enumerate(H):
            v = r.get(h, '')
            (ws.write_number if isinstance(v, (int, float)) else ws.write_string)(1 + i, j, v if isinstance(v, (int, float)) else str(v))
    wb.close(); return b.getvalue()
F1 = [qrow('230001', 'FOCK1', '10001', 'TESTKUNDE ALFA A/S'), qrow('230002', 'FOCK2', '10001', 'TESTKUNDE ALFA A/S'),
      qrow('230091', 'FOCZ91', '10003', 'TESTKUNDE OMEGA ApS'),       # nyt nummer uden mulig kunde -> nyt kundekort
      qrow('230092', 'FOCZ92', '10012', 'TESTKUNDE BETTA A/S'),       # ligner BETA
      qrow('230093', 'FOCZ93', '10013', 'TESTKUNDE SIGMA A/S'),       # ingen mulig kunde -> nyt kundekort
      qrow('230094', 'FOCZ94', '', 'TESTKUNDE DELTTA A/S')]           # mangler nummer (ligner DELTA)
F2 = [dict(r) for r in F1]
F2[0]['Debitor Navn'] = F2[1]['Debitor Navn'] = 'TESTKUNDE ALFA NORD A/S'   # kendt nummer, nyt navn -> automatisk nyt hovednavn

print('0) Opdigtede data og brugere')
L.admin_sid()
st, emps = L.call('GET', '/api/employees')
EMP = {e['display_name']: e['id'] for e in emps['employees']}
for name, perms in (('Bo', {'home': 'view', 'customers': 'view'}), ('Carl', {'home': 'view', 'customers': 'view', 'koncern': 'edit'}), ('Dorthe', {'home': 'view'})):
    st, r = L.call('POST', '/api/users/access', {'id': EMP[name], 'teams': ['ea'], 'is_admin': False, 'perms': perms})
    assert st == 200, r
st, pv = L.call('POST', '/api/ccwr/preview', body=ccwr_file(), headers={'X-Filename': 'svc.xlsx'})
st2, _ = L.call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'})
assert st == 200 and st2 == 200
L.call('GET', '/api/renewal?limit=100')
open('tdb/km230_qs1.xlsx', 'wb').write(qs_file(F1)); open('tdb/km230_qs2.xlsx', 'wb').write(qs_file(F2))

with sync_playwright() as p:
    br = p.chromium.launch()
    errs = []
    def page(profile, **kw):
        pg = L.browser_page(br, profile, viewport=kw.get('viewport', {'width': 1440, 'height': 1000}))
        pg.on('pageerror', lambda e: errs.append(str(e)))
        pg.goto(B); pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(profile or 'Anna')})"); pg.reload(); pg.wait_for_timeout(1200)
        return pg
    def data_tab(pg):
        L.nav(pg, '#settingsPanel'); pg.click('#settingsTabs [data-tab="data"]'); pg.wait_for_timeout(300)

    print('1) Administrator: QS-forhåndsvisningen viser kunderne (debitornummer) – kun tal')
    pg = page('')
    data_tab(pg)
    pg.wait_for_selector('#kmBlock .km-empty', timeout=20000)
    check('Der er ikke indlæst en QS-fil endnu' in pg.inner_text('#kmBlock'), 'Kundematch uden QS-fil: tom tilstand')
    order = pg.evaluate("[...document.querySelectorAll('#settingsPanel [data-stab=data]')].filter(x=>!x.hidden).slice(0,2).map(x=>x.id)")
    check(order == ['dkBlock', 'kmBlock'], f'Kundematch står lige under Datakontrol og før importfelterne ({order})')
    pg.set_input_files('#pmcFile', 'tdb/km230_qs1.xlsx'); pg.wait_for_selector('#qsConfirm', timeout=30000)
    deb = {k: pg.inner_text(f'#qsPreview [data-qs-deb="{k}"] td:last-child') for k in ('known', 'created', 'pending')}
    check(deb == {'known': '0', 'created': '2', 'pending': '3'}, f'Kendte 0 · nye kort 2 · kræver afklaring 3 ({deb})')
    check(pg.locator('#qsPreview [data-qs-deb="renamed"]').count() == 0, '"Nyt hovednavn" vises kun, når tallet er over 0')
    check('Tjek' in pg.inner_text('#qsPreview [data-qs-deb="pending"]') and 'Tallene tæller debitorer, ikke rækker' in pg.inner_text('#qsPreview'),
          'Mærket Tjek og hjælpeteksten')
    check(pg.locator('#qsPreview [data-km-open]').count() == 0, 'Intet link til Kundematch før gemning')
    pg.click('#qsConfirm'); pg.wait_for_selector('#settingsPmcStatus [data-km-open]', timeout=30000)
    stt = pg.inner_text('#settingsPmcStatus')
    check('Kunder: 0 koblet automatisk · 2 nye kundekort · 3 kræver afklaring – åbn Kundematch' in stt, f'Statuslinjen efter gemning ({stt[-120:]!r})')
    pg.click('#settingsPmcStatus [data-km-open]'); pg.wait_for_timeout(800)
    check(pg.evaluate('document.activeElement.id') == 'kmTitle', 'Linket ruller til Kundematch og sætter fokus på overskriften')

    print('2) Kundematch: liste, valgknapper, søgning og Vis i QS-listen')
    pg.wait_for_selector('#kmList .km-item', timeout=20000)
    check(pg.locator('#kmList .km-item').count() == 3 and pg.inner_text('#kmBlock [data-km-n="pending"]') == '3', 'Tre rækker – én pr. debitor/navn')
    check(pg.inner_text('#kmBadge') == '3 kræver afklaring', 'Mærket "3 kræver afklaring" i kassehovedet')
    check('2 debitorer koblet automatisk' not in pg.inner_text('#kmMeta') and '2 nye kundekort oprettet' in pg.inner_text('#kmMeta'), f'Metalinjen ({pg.inner_text("#kmMeta")!r})')
    first = pg.locator('#kmList .km-item').first
    check('TESTKUNDE ALFA A/S' in first.inner_text() and 'Ligner en kunde' in first.inner_text() and first.locator('.km-n b').inner_text() == '2',
          'Flest QS-linjer øverst: ALFA (2 linjer) med årsagen "Ligner en kunde"')
    txt = pg.inner_text('#kmList')
    check('Mangler debitornummer' in txt and 'Uden debitornummer' in txt, 'Navn uden nummer: "Mangler debitornummer"')
    check(first.locator('button', has_text='✓ Knyt til TESTKUNDE ALFA A/S').count() == 1 and first.locator('button', has_text='Ikke samme kunde').count() == 1,
          'Handlinger: ✓ Knyt til <kunde> · Vælg anden kunde… · Ikke samme kunde')
    check(pg.locator('#kmList .km-item button.primary').count() == 0, 'Ingen grønne knapper i rækkerne')
    pg.fill('#kmQ', '10012'); pg.wait_for_timeout(900)
    check(pg.locator('#kmList .km-item').count() == 1 and 'BETTA' in pg.inner_text('#kmList'), 'Søgning på debitornummer')
    pg.fill('#kmQ', 'findes ikke'); pg.wait_for_timeout(900)
    check("Ingen debitorer passer til ’findes ikke’" in pg.inner_text('#kmBody'), 'Ingen søgeresultater: besked og Ryd søgning')
    pg.click('#kmBody [data-km-clear]'); pg.wait_for_timeout(900)
    check(pg.locator('#kmList .km-item').count() == 3, 'Ryd søgning viser alle igen')
    pg.locator('#kmList .km-item').first.locator('[data-km-qs]').click(); pg.wait_for_timeout(1500)
    check(pg.input_value('#qsQ2') == '10001' and 'af 2' in pg.inner_text('#qsCount') or pg.inner_text('#qsCount').startswith('Viser 1–2 af 2'),
          f'Vis i QS-listen: QS-listen afgrænset til debitoren ({pg.inner_text("#qsCount")!r})')
    data_tab(pg); pg.wait_for_selector('#kmList .km-item', timeout=20000)

    print('3) Afgørelser og tastatur')
    pg.locator('#kmList .km-item').first.locator('button', has_text='✓ Knyt til').click(); pg.wait_for_timeout(1200)
    check(pg.locator('#kmList .km-item').count() == 2 and pg.inner_text('#kmBlock [data-km-n="done"]') == '1', 'Knyt: rækken forsvinder, Afgjort (1)')
    check(pg.evaluate('document.activeElement.id') == 'kmH0', 'Fokus flyttes til næste rækkes overskrift')
    row = pg.locator('#kmList .km-item', has_text='BETTA')
    opener = row.locator('[data-km-act="choose"]'); opener.click(); pg.wait_for_selector('#kmChoose[open]')
    check(pg.evaluate('document.activeElement.id') == 'kmChQ', 'Dialogen "Vælg kunde": fokus i søgefeltet')
    check('Vælg kunde til debitor 10012' in pg.inner_text('#kmChH') and pg.is_disabled('#kmChOk'), 'Overskrift og grå primærknap, indtil en kunde er valgt')
    check(pg.locator('#kmChL .km-sug').count() >= 1, 'Foreslåede kunder står øverst')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(300)
    check(not pg.locator('#kmChoose[open]').count() and pg.evaluate("document.activeElement.dataset.kmAct") == 'choose', 'Escape lukker, og fokus går tilbage til knappen')
    opener.click(); pg.wait_for_selector('#kmChoose[open]')
    pg.fill('#kmChQ', 'BETA'); pg.wait_for_timeout(900)
    pg.locator('#kmChL label', has_text='TESTKUNDE BETA A/S').first.click(); pg.wait_for_timeout(200)
    info = pg.inner_text('#kmChInfo')
    check('Debitor 10012 og navnet TESTKUNDE BETTA A/S bliver tilføjet TESTKUNDE BETA A/S' in info and 'hovednavnet bliver TESTKUNDE BETTA A/S' in info,
          f'Infoboksen beskriver følgen (kortets første debitornummer) ({info!r})')
    check(pg.inner_text('#kmChOk') == 'Knyt til TESTKUNDE BETA A/S', 'Primærknappen nævner kunden')
    pg.locator('#kmChoose').screenshot(path='shots/kundematch_230_dialog.png')
    pg.click('#kmChOk'); pg.wait_for_timeout(1500)
    check(not pg.locator('#kmChoose[open]').count() and pg.locator('#kmList .km-item').count() == 1, 'Knyt fra dialogen: rækken er afgjort')
    pg.locator('#kmBlock').screenshot(path='shots/kundematch_230_liste.png')
    pg.click('#kmBlock [data-km-tab="done"]'); pg.wait_for_timeout(900)
    done = pg.inner_text('#kmList')
    check('Knyttet til TESTKUNDE ALFA A/S' in done and 'Anna' in done and pg.locator('#kmList [data-km-act="undo"]').count() == 2, 'Afgjort: "Knyttet til <kunde> · dato · bruger" og Fortryd')
    pg.locator('#kmList .km-item', has_text='BETTA').locator('[data-km-act="undo"]').click(); pg.wait_for_selector('#kmConfirm[open]')
    pg.click('#kmConfirm button[type=submit]'); pg.wait_for_timeout(1200)
    check(pg.inner_text('#kmBlock [data-km-n="pending"]') == '2', 'Fortryd: debitoren står igen i Kræver afklaring')
    pg.click('#kmBlock [data-km-tab="pending"]'); pg.wait_for_timeout(900)

    print('4) Serveren: rettigheder')
    st, d = L.call('GET', '/api/kundematch'); check(st == 200 and d['can_decide'], 'Anna: listen og retten til at afgøre')
    st, d = L.call('GET', '/api/kundematch', profile='Bo'); check(st == 200 and not d['can_decide'], 'Bo (Se på Kundekartotek): listen uden ret til at afgøre')
    st, d = L.call('POST', '/api/kundematch/decide', {'key': 'D:10012', 'action': 'leave'}, profile='Bo'); check(st == 403, f'Bo kan ikke afgøre (403 fra serveren: {st})')
    st, d = L.call('POST', '/api/kundematch/card', {'group_key': 'GU:900100', 'action': 'alias_add', 'alias': 'X'}, profile='Bo'); check(st == 403, 'Bo kan ikke rette kundekortets navne')
    st, d = L.call('GET', '/api/kundematch', profile='Dorthe'); check(st == 403, f'Dorthe (uden Kundekartotek): 403 ({st})')
    st, d = L.call('GET', '/api/kundematch', profile='Carl'); check(st == 200 and d['can_decide'], 'Carl (Koncernstruktur – rette): må afgøre')
    st, _ = L.call('POST', '/api/auth/view-as', {'employee_id': EMP['Carl']})
    st2, d = L.call('GET', '/api/kundematch'); st3, _ = L.call('POST', '/api/kundematch/decide', {'key': 'D:10012', 'action': 'reject', 'group_key': 'GU:900300'})
    L.call('POST', '/api/auth/view-as/stop')
    check(st == 200 and st2 == 200 and not d['can_decide'] and st3 == 403, '"Se som Carl": kun visning – afgørelser afvises')
    st, d = L.call('POST', '/api/kundematch/decide', {'key': 'D:FINDES-IKKE', 'action': 'leave'}, profile='Carl'); check(st == 409, 'En række, der ikke (længere) findes: 409')

    print('5) Bo: kun Kundematch i Data og import, uden knapper')
    pb = page('Bo'); data_tab(pb); pb.wait_for_selector('#kmList .km-item', timeout=20000)
    vis = pb.evaluate("[...document.querySelectorAll('#settingsPanel [data-stab=data]')].filter(x=>!x.hidden).map(x=>x.id||x.className)")
    check(vis == ['kmBlock'] and not pb.is_visible('#pmcDrop'), f'Bo ser kun kassen Kundematch – ingen Datakontrol eller importfelter ({vis})')
    check(pb.is_visible('#kmRo') and pb.locator('#kmList [data-km-act]').count() == 0, 'Teksten om retten Koncernstruktur og ingen knapper')
    check(pb.locator('#kmList [data-km-qs]').count() == 0, 'Uden Fornyelsesoverblik: intet link til QS-listen')
    pb.close()
    pd = page('Dorthe'); L.nav(pd, '#settingsPanel')
    check(pd.locator('#settingsTabs [data-tab="data"]').count() == 0, 'Dorthe: ingen fane Data og import'); pd.close()

    print('6) Kundekartoteket')
    L.nav(pg, '#customerPanel'); pg.wait_for_selector('#kcList .kc-item', timeout=20000)
    ban = pg.inner_text('#kcKmBanner')
    check('2 debitorer fra QS kræver afklaring. Åbn Kundematch' in ban, f'Advarsel øverst med antal og link ({ban!r})')
    pg.fill('#kcSearch', '10013'); pg.wait_for_timeout(900)
    check(pg.locator('#kcList .kc-item').count() == 1 and 'TESTKUNDE SIGMA A/S' in pg.inner_text('#kcList') and 'Debitor 10013' in pg.inner_text('#kcList')
          and 'ny fra QS' in pg.inner_text('#kcList'), 'Søgning på debitornummer; listen viser "Debitor 10013 · … · ny fra QS"')
    pg.fill('#kcSearch', 'ALFA'); pg.wait_for_timeout(900); pg.locator('#kcList .kc-item', has_text='ALFA').first.click(); pg.wait_for_timeout(1500)
    det = pg.inner_text('#kcDetail')
    check('Hovednavn fra QS (debitor 10001)' in det and 'Navne og debitornumre' in det and 'Fra QS' in det, 'Kortet: hovednavn fra QS og sektionen "Navne og debitornumre"')
    check(pg.locator('#kcDetail .km-chip', has_text='10001').count() == 1, 'Debitornummeret som brik')
    pg.fill('#kcSearch', 'TESTKUNDE'); pg.wait_for_timeout(900)   # åbn et andet kort og ALFA igen (lytteren må ikke lægges på flere gange)
    pg.locator('#kcList .kc-item', has_text='SIGMA').first.click(); pg.wait_for_timeout(1200)
    pg.locator('#kcList .kc-item', has_text='ALFA').first.click(); pg.wait_for_timeout(1500)
    pg.fill('#kcAliasNew', 'ALFA Testgruppe'); pg.click('#kcAliasAdd'); pg.wait_for_timeout(1500)
    check('ALFA Testgruppe' in pg.inner_text('#kcDetail') and 'Tilføjet af en bruger' in pg.inner_text('#kcDetail'), 'Tilføj alias: vises med kilden')
    st, lg = L.call('GET', '/api/activity/log?action=customer_alias_added')
    n_alias = sum(1 for x in lg.get('rows', []) if x.get('action') == 'customer_alias_added') if st == 200 else -1
    check(n_alias == 1 and not pg.inner_text('#kcKmMsg').strip(), f'Efter at have skiftet kort sendes handlingen kun én gang ({n_alias}, besked {pg.inner_text("#kcKmMsg")!r})')
    pg.locator('#kcDetail').screenshot(path='shots/kundematch_230_kort.png')

    print('7) Ny QS-fil: automatisk nyt hovednavn')
    data_tab(pg); pg.set_input_files('#pmcFile', 'tdb/km230_qs2.xlsx'); pg.wait_for_selector('#qsConfirm', timeout=30000)
    check(pg.inner_text('#qsPreview [data-qs-deb="renamed"] td:last-child') == '1' and pg.inner_text('#qsPreview [data-qs-deb="known"] td:last-child') == '3',
          'Forhåndsvisning: 3 kendte · 1 nyt hovednavn')
    pg.click('#qsConfirm'); pg.wait_for_selector('#settingsPmcStatus [data-km-open]', timeout=30000)
    L.nav(pg, '#customerPanel'); pg.wait_for_timeout(800); pg.fill('#kcSearch', '10001'); pg.wait_for_timeout(900)
    pg.locator('#kcList .kc-item').first.click(); pg.wait_for_timeout(1500)
    det = pg.inner_text('#kcDetail')
    check('TESTKUNDE ALFA NORD A/S' in pg.inner_text('#kcDetail h3') and 'Kunden hed før TESTKUNDE ALFA A/S' in det and 'Tidligere hovednavn' in det,
          'Nyt hovednavn, infoboksen om navneskiftet og det gamle navn som alias')
    check('Se i aktivitetsloggen' in det, 'Administratoren har linket "Se i aktivitetsloggen"')
    pg.close()

    print('8) 375 px')
    ps = page('Carl', viewport={'width': 375, 'height': 800}); data_tab(ps); ps.wait_for_selector('#kmList .km-item', timeout=20000); ps.wait_for_timeout(300)
    sw = ps.evaluate('document.scrollingElement.scrollWidth'); check(sw <= 375, f'Kundematch: ingen vandret rulning ({sw})')
    h = ps.evaluate("Math.min(...[...document.querySelectorAll('#kmList .km-act button')].map(b=>b.getBoundingClientRect().height))")
    check(h >= 44, f'Knapperne er mindst 44 px høje ({h})')
    check(ps.inner_text('#kmBlock [data-km-tab="pending"]').startswith('Afklar'), 'Valgknappen forkortes til "Afklar (n)"')
    ps.screenshot(path='shots/kundematch_230_375.png', full_page=True)
    ps.locator('#kmList [data-km-act="choose"]').first.click(); ps.wait_for_selector('#kmChoose[open]')
    w = ps.evaluate("document.getElementById('kmChoose').getBoundingClientRect().width")
    check(w <= 375 and ps.evaluate('document.scrollingElement.scrollWidth') <= 375, f'Dialogen fylder skærmen uden vandret rulning ({w})')
    ps.keyboard.press('Escape'); ps.close()

    print('9) Review AFL-237-2 (P2): kendt nummer med to navne – et andet kort = bekræftet flytning')
    F3 = F2 + [qrow('230095', 'FOCZ95', '10013', 'TESTKUNDE SIGMA NORD A/S')]   # 10013 (kortet SIGMA) får to navne
    st, pv = L.call('POST', '/api/pmc/import', body=qs_file(F3), headers={'X-Filename': 'QS3.xlsx'})
    st2, _ = L.call('POST', '/api/qs/confirm', {'token': pv.get('token')})
    check(st == 200 and st2 == 200, 'Tredje QS-fil gemt')
    pg = page(''); data_tab(pg); pg.wait_for_selector('#kmList .km-item', timeout=20000)
    row = pg.locator('#kmList .km-item', has_text='Debitor 10013')
    check(row.count() == 1 and 'Forskellige navne på samme nummer' in row.inner_text() and 'TESTKUNDE SIGMA A/S' in row.inner_text(),
          'Rækken "Forskellige navne" for debitor 10013, der hører til SIGMA')
    row.locator('[data-km-act="choose"]').click(); pg.wait_for_selector('#kmChoose[open]')
    pg.locator('#kmChL label', has_text='TESTKUNDE SIGMA A/S').first.click(); pg.wait_for_timeout(200)
    check(pg.inner_text('#kmChOk') == 'Knyt til TESTKUNDE SIGMA A/S' and pg.is_hidden('#kmMoveWarn'), 'Det nuværende kort: "Knyt til" uden advarsel')
    pg.fill('#kmChQ', 'BETA'); pg.wait_for_timeout(900)
    pg.locator('#kmChL label', has_text='TESTKUNDE BETA A/S').first.click(); pg.wait_for_timeout(200)
    warn = pg.inner_text('#kmMoveWarn') if pg.is_visible('#kmMoveWarn') else ''
    check(pg.inner_text('#kmChOk') == 'Flyt til TESTKUNDE BETA A/S' and 'flyttes fra TESTKUNDE SIGMA A/S' in warn,
          f'Et andet kort: knappen hedder "Flyt til …", og advarslen om flytningen vises ({warn!r})')
    pg.click('#kmChOk'); pg.wait_for_timeout(1500)
    err = pg.inner_text('#kmChErr') if pg.locator('#kmChoose[open]').count() else ''
    st, beta = L.call('GET', '/api/koncern/detail?key=GU:900300')
    own = pg.evaluate("[...document.querySelectorAll('#kmList .km-item .km-sub')].filter(x=>x.textContent.startsWith('Debitor 10013')).length")
    check(not pg.locator('#kmChoose[open]').count() and own == 0
          and '10013' in [x['no'] for x in beta['kundematch']['debitors']], f'Flytningen lykkes: 10013 hører nu til BETA, rækken er afgjort ({err!r})')
    pg.close()

    print('10) Codex P2: "Alle" i bidder – knapperne virker også på rækkerne fra første bid')
    F4 = F3 + [qrow('24%04d' % i, 'FOCY%04d' % i, str(30000 + i), 'TESTKUNDE BETA A/S') for i in range(1010)]   # 1.010 forslag til BETA
    st, pv = L.call('POST', '/api/pmc/import', body=qs_file(F4), headers={'X-Filename': 'QS4.xlsx'})
    st2, _ = L.call('POST', '/api/qs/confirm', {'token': pv.get('token')})
    check(st == 200 and st2 == 200, 'Fjerde QS-fil med over 1.000 debitorer gemt')
    pg = page(''); data_tab(pg); pg.wait_for_selector('#kmList .km-item', timeout=60000)
    pg.select_option('#kmBlock [data-pagebar="kundematch"] select', 'all'); pg.wait_for_timeout(2500)
    for _ in range(30):
        if pg.locator('#kmList .km-item').count() > 1000:
            break
        pg.locator('#kmFoot').scroll_into_view_if_needed(); pg.mouse.wheel(0, 4000); pg.wait_for_timeout(700)
    n = pg.locator('#kmList .km-item').count()
    before = int(pg.inner_text('#kmBlock [data-km-n="pending"]').replace('.', ''))
    check(n == before and n > 1000, f'Alle rækker er hentet i bidder ({n} af {before})')
    btn = pg.locator('#kmList .km-item [data-km-act="reject"]').first
    pos = btn.evaluate("b=>[...document.querySelectorAll('#kmList .km-item')].indexOf(b.closest('.km-item'))")
    check(0 <= pos < 1000, f'Rækken, der klikkes på, kom med i første bid (nr. {pos + 1})')
    btn.scroll_into_view_if_needed(); btn.click(); pg.wait_for_timeout(2500)
    after = int(pg.inner_text('#kmBlock [data-km-n="rejected"]').replace('.', ''))
    check(after >= 1 and int(pg.inner_text('#kmBlock [data-km-n="pending"]').replace('.', '')) == before,
          f'"Ikke samme kunde" på en række fra første bid virker (Afvist {after}; rækken står som "Ingen kunde valgt")')
    pg.close()
    br.close()

check(not errs, f'ingen JavaScript-fejl ({errs[:3]})')
print()
print(('FEJL: %d' % len(fails)) if fails else 'Alle Kundematch-UI-tests (#230) bestået')
sys.exit(1 if fails else 0)
