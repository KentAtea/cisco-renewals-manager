"""v1.26.3: brugerflade for import af det rigtige Account Mapping FY27-format (Playwright). Kræver kørende server (python app.py)
i en mappe uden rigtig renewals.db (tom database). Kun opdigtede data (ea_demo.build_mapping_fy27).
Kør fra repo-roden: python tests/ea_fy27_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import sys, os, json, re, urllib.request, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
import dktime, ea_demo
from playwright.sync_api import sync_playwright

B = 'http://127.0.0.1:8765'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
op = crm_login.opener()
TOKEN = re.search(r"const T='([^']+)'", op.open(B + '/').read().decode()).group(1)
def call(method, path, data=None, profile=''):
    h = {'X-CRM-Token': TOKEN}
    if profile: h['X-CRM-Profile'] = urllib.parse.quote(profile)
    req = urllib.request.Request(B + path, data=json.dumps(data).encode() if data is not None else None, headers=h, method=method)
    with op.open(req, timeout=120) as r: return r.status, json.loads(r.read())
ADMIN = 'Anna'
os.makedirs('tdb', exist_ok=True)
F = os.path.abspath('tdb/EA_team_Account_Mapping_FY27_TEST.xlsx')
open(F, 'wb').write(ea_demo.build_mapping_fy27(dktime.today()))
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal', 'ea'], 'is_admin': True}, ADMIN)

with sync_playwright() as p:
    b = p.chromium.launch(); pg = crm_login.browser_page(b, viewport={'width': 1500, 'height': 1000})
    errs = []; pg.on('pageerror', lambda e: errs.append(str(e))); pg.on('dialog', lambda d: d.accept())
    pg.goto(B)
    pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(ADMIN)});localStorage.setItem('crm_eaa_scope','real');localStorage.setItem('crm_eaa_me','team')")
    pg.reload(); pg.wait_for_timeout(1300)
    pg.click('a.nav-item[href="#settingsPanel"]'); pg.click('#settingsTabs [data-tab="data"]'); pg.wait_for_timeout(400)

    print('1) Forhåndsvisning af en fuldt genkendt fil:')
    pg.set_input_files('#eaaFile', F); pg.wait_for_timeout(1800)
    prev = pg.inner_text('#eaaPreview')
    check(pg.locator('#eaaPreview .eaa-cols').count() == 0 and not pg.is_visible('#eaaAckCols'), 'Ingen rød liste og ingen kolonnebekræftelse, når alle overskrifter genkendes')
    check('tomme skabelonrækker' in prev and 'ufarligt' in prev, 'Tomme skabelonrækker nævnes kort som ufarlige')
    check('Godt at vide' in prev and 'gemmes hver for sig' in prev, 'Flere aftaler på samme kunde forklares under "Godt at vide"')
    check('Rækker fra Account Mapping' in prev and 'kobling uafklaret' in prev, 'Tællertabellen viser rækkerne fra Account Mapping og hvor mange der er uafklarede')
    cmp = pg.locator('#eaaPreview [data-kind="mulighed"] table.eaa-cmp')
    check(cmp.count() == 1, 'Dubletvalget for en mulighed viser en sammenligningstabel')
    ct = cmp.first.inner_text() if cmp.count() else ''
    check(all(x in ct for x in ('Kunde', 'Fokus', 'Produktområde', 'Ansvarlig', 'Status', 'Kilde', 'TESTKUNDE MULTI A/S', 'Expand', 'række 14', 'række 15')),
          'Begge rækker vises med kunde, fokus, produktområde, ansvarlig, status og kilde')
    pg.screenshot(path='tdb/ea_fy27_preview.png', full_page=True)
    n = pg.locator('#eaaPreview [data-conf]:visible').count()
    for i in range(n):
        pg.locator('#eaaPreview [data-conf]:visible').nth(i).locator('input[type=radio]').last.check()
        pg.wait_for_timeout(100)
    for _ in range(3):   # koblingskonflikter kan dukke op efter et valg
        more = pg.locator('#eaaPreview [data-conf]:visible').filter(has_not=pg.locator('input:checked'))
        for i in range(more.count()):
            more.nth(0).locator('input[type=radio]').first.check(); pg.wait_for_timeout(100)
    check(not pg.is_disabled('#eaaConfirm'), 'Når konflikter og tvivlstilfælde er valgt, kan importen bekræftes')
    pg.click('#eaaConfirm'); pg.wait_for_timeout(2500)
    check('Importeret' in pg.inner_text('#eaaImportMsg'), f'Importen gennemføres ({pg.inner_text("#eaaImportMsg")[:80]})')

    print('2) Kundevisning med flere aftaler:')
    pg.click('a.nav-item[href="#eaaPanel"]'); pg.wait_for_timeout(1500)
    pg.fill('#eaaQ', 'multi'); pg.wait_for_timeout(800); pg.click('#eaaRows tr[data-id] >> nth=0'); pg.wait_for_timeout(1200)
    dl = pg.inner_text('#eaaCustDlg')
    check('Rækker fra Account Mapping (2)' in dl and 'Sub910001' in dl and 'Kobling uafklaret' in dl,
          'Begge udløb vises: det ene koblet til Sub910001, det andet med uafklaret kobling')
    pg.screenshot(path='tdb/ea_fy27_customer.png', full_page=True)
    pg.click('#eaaCustDlg [data-close]')

    print('3) Rækkespørgsmål under kundevalget (review af PR #51):')
    import io, datetime, xlsxwriter
    end = dktime.today() + datetime.timedelta(days=400)
    bio = io.BytesIO(); w = xlsxwriter.Workbook(bio, {'in_memory': True}); ws = w.add_worksheet('Account Mapping - Anna')
    for i, r in enumerate([['• ACTIVE TARGET ACCOUNTS'], ['Account Owner', 'End Customer', 'End Date', 'Next TF', 'Contract Status', 'Info'],
                           ['Anna', 'TESTKUNDE OMEGA A/S', end.strftime('%d-%m-%Y'), ea_demo.MONTHS_DA[end.month - 1], 'Active', 'Ny oplysning']]):
        ws.write_row(i, 0, r)
    w.close()
    F2 = os.path.abspath('tdb/EA_mapping_aendret_TEST.xlsx'); open(F2, 'wb').write(bio.getvalue())
    pg.click('a.nav-item[href="#settingsPanel"]'); pg.click('#settingsTabs [data-tab="data"]'); pg.wait_for_timeout(400)
    pg.set_input_files('#eaaFile', F2); pg.wait_for_timeout(1800)
    reg = pg.locator('#eaaPreview [data-kind="registrering"]')
    check(reg.count() == 1 and not reg.first.is_visible(), 'Rækkespørgsmålet er skjult, så længe kundevalget ikke er "samme kunde"')
    pg.locator('#eaaPreview [data-kind="kunde"] input[type=radio]').first.check(); pg.wait_for_timeout(300)
    check(reg.first.is_visible() and reg.first.locator('table.eaa-cmp').count() == 1 and 'Ny oplysning' in reg.first.inner_text(),
          'Efter "samme kunde" vises rækkespørgsmålet med begge rækkers oplysninger')
    rowv = lambda lbl: pg.eval_on_selector(f'#eaaPreview [data-kind="registrering"] table.eaa-cmp',
        f"t=>{{const r=[...t.querySelectorAll('tbody tr')].find(r=>r.cells[0].textContent==={json.dumps(lbl)});return r?[...r.cells].slice(1).map(c=>c.textContent):null}}")
    check(rowv('Info/noter') == ['Ny oplysning', '–'] and rowv('Atea KAM') == ['–', 'Anna'] and rowv('Ansvarlig i filen') == ['Anna', 'Anna'],
          f'Sammenligningen står efter feltnavn: hver værdi under sin egen overskrift, tomt hvor rækken ikke har feltet '
          f'({rowv("Info/noter")}, {rowv("Atea KAM")}, {rowv("Ansvarlig i filen")})')
    check(pg.is_disabled('#eaaConfirm'), '... og skal besvares, før importen kan bekræftes')
    reg.first.locator('input[value="new"]').check(); pg.wait_for_timeout(200)
    for x in range(pg.locator('#eaaPreview [data-conf]:visible').count()):
        el = pg.locator('#eaaPreview [data-conf]:visible').nth(x)
        if el.locator('input:checked').count() == 0: el.locator('input[type=radio]').first.check(); pg.wait_for_timeout(100)
    check(not pg.is_disabled('#eaaConfirm'), 'Når rækken er afgjort, kan importen bekræftes')
    pg.click('#eaaCancel'); pg.wait_for_timeout(400)
    check(not errs, f'Ingen JS-fejl ({errs})')
    b.close()

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
