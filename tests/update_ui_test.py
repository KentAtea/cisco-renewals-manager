"""Fejlrettelse 22-10-2026: programmet viser resultatet af den seneste ZIP-opdatering forståeligt. Kræver kørende server
(python app.py) startet fra repo-roden i en mappe uden rigtig renewals.db. Kør: python tests/update_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import sys, os, json, urllib.request
from pathlib import Path
from playwright.sync_api import sync_playwright

B = 'http://127.0.0.1:8765'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
op = crm_login.opener()
ST, HELP = Path('update_status.json'), Path('OPDATERING_FEJLEDE_LÆS_MIG.txt')
def status(d): ST.write_text(json.dumps(d, ensure_ascii=False), encoding='utf-8')
try:
    print('1) API uden status:')
    if ST.exists(): ST.unlink()
    d = json.loads(op.open(B + '/api/update/status').read())
    check(d['status'] == {} and d['version'] and d['help_file'] is False, 'Ingen opdatering endnu: tom status')
    with sync_playwright() as p:
        b = p.chromium.launch(); pg = crm_login.browser_page(b); errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
        print('2) Fejlet opdatering – gendannet:')
        status({'time': '2026-10-22 07:40:00', 'from': '1.25.1', 'to': '1.26.0', 'state': 'rolled_back', 'backup': 'C:/x_backup',
                'message': 'Opdateringen fejlede, og den tidligere version er lagt tilbage. Dine data er ikke rørt. Windows nægtede adgang til "assets/fonts/Inter.woff2".',
                'detail': 'TEKNISK DETALJE', 'failed_files': []})
        pg.goto(B); pg.wait_for_timeout(1200)
        txt = pg.inner_text('#crmUpdateBanner') if pg.locator('#crmUpdateBanner').count() else ''
        check('Fejlet – tidligere version lagt tilbage' in txt and 'Windows nægtede adgang' in txt and 'v1.26.0' in txt, 'Tydelig besked øverst ved start')
        check('TEKNISK DETALJE' not in json.dumps(json.loads(op.open(B + '/api/update/status').read())), 'Den tekniske fejltekst sendes ikke til siden')
        pg.click('#crmUpdateOk'); pg.reload(); pg.wait_for_timeout(1200)
        check(pg.locator('#crmUpdateBanner').count() == 0, '"OK, forstået" skjuler beskeden – også efter genindlæsning')
        pg.click('a.nav-item[href="#settingsPanel"]'); pg.click('#settingsTabs [data-tab="system"]'); pg.wait_for_timeout(400)
        check('Seneste opdatering' in pg.inner_text('#updateLast') and 'OneDrive på pause' in pg.inner_text('#settingsPanel'), 'Resultatet og OneDrive-rådet står under System og opdatering')
        print('3) Gendannelsen blev ikke færdig:')
        status({'time': '2026-10-22 07:45:00', 'to': '1.26.0', 'state': 'rollback_incomplete', 'message': 'Opdateringen fejlede …',
                'failed_files': ['assets/fonts/Inter.woff2']})
        HELP.write_text('vejledning', encoding='utf-8')
        pg.goto(B); pg.wait_for_timeout(1200)
        txt = pg.inner_text('#crmUpdateBanner') if pg.locator('#crmUpdateBanner').count() else ''
        check('gendannelsen blev ikke færdig' in txt and 'Inter.woff2' in txt and 'OPDATERING_FEJLEDE_LÆS_MIG.txt' in txt, 'Ny fejl vises igen med filnavn og henvisning til vejledningen')
        print('4) Gennemført opdatering:')
        status({'time': '2026-10-22 07:50:00', 'to': '1.26.0', 'state': 'ok', 'message': 'Opdateret til v1.26.0.'}); HELP.unlink()
        pg.goto(B); pg.wait_for_timeout(1200)
        check(pg.locator('#crmUpdateBanner').count() == 0, 'Ingen advarsel ved en gennemført opdatering')
        check(not errs, f'Ingen JS-fejl ({errs[:2]})')
        b.close()
finally:
    for f in (ST, HELP):
        if f.exists(): f.unlink()
print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
