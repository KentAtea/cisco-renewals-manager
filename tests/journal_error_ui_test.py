"""v1.24.2: Navision-knappen viser eksportfejl (fx servicekode uden Navision-varenummer) som besked med de berørte linjer
i stedet for en rå fejlside, og henter filen som før, når eksporten lykkes. Kræver kørende server (python app.py) i en
mappe uden rigtig renewals.db. Serverens svar simuleres (opdigtede data). Kør fra repo-roden: python tests/journal_error_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import json, sys
from playwright.sync_api import sync_playwright

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
ERR = ("Eksport fejlede: Navision-varenummer mangler for 1 linje. Servicekoden skal have en verificeret mapping til Navision, før der kan "
       "eksporteres (gælder også fravalgte linjer):\nLinje 7: C9300-48P, serienr. FOCJ0007, instans 660007 (fravalgt) – Cisco-servicekode 'XYZ'")

with sync_playwright() as p:
    b = p.chromium.launch(); ctx = crm_login.browser_context(b, accept_downloads=True); pg = ctx.new_page()
    errs, dialogs = [], []; pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.on('dialog', lambda d: (dialogs.append((d.type, d.message)), d.accept()))
    mode = ['fejl']
    def route(r):
        if mode[0] == 'fejl':
            r.fulfill(status=400, content_type='application/json', body=json.dumps({'error': ERR, 'hint': ''}))
        else:
            r.fulfill(status=200, headers={'Content-Disposition': 'attachment; filename="KL-1001_Journal.xlsx"'},
                      content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', body=b'PK\x03\x04test')
    pg.route('**/api/export/journal/*', route)
    pg.goto('http://127.0.0.1:8765/'); pg.wait_for_timeout(1000)
    pg.evaluate('activeId = 42')
    print('Fejl ved eksport:')
    url0 = pg.url
    pg.evaluate("document.getElementById('downloadJournal').onclick()"); pg.wait_for_timeout(800)
    alerts = [m for t, m in dialogs if t == 'alert']
    check(alerts and "Linje 7: C9300-48P, serienr. FOCJ0007, instans 660007 (fravalgt) – Cisco-servicekode 'XYZ'" in alerts[-1],
          'Beskeden med den berørte linje og servicekoden vises i en dialog')
    check(pg.url == url0, 'Programmet bliver på siden (ingen rå fejlside)')
    print('Vellykket eksport:')
    mode[0] = 'ok'
    with pg.expect_download() as dl:
        pg.evaluate("document.getElementById('downloadJournal').onclick()")
    check(dl.value.suggested_filename == 'KL-1001_Journal.xlsx', f'Filen hentes med serverens filnavn ({dl.value.suggested_filename})')
    check(len([t for t, m in dialogs if t == 'confirm']) == 2, 'Advarslen "Journal er ikke valideret" vises stadig før eksport')
    check(not errs, f'Ingen JS-fejl ({errs[:2]})')
    b.close()

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
