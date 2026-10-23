"""#84 (v1.35.3): PMC-arkets liste hentes ikke ved hver opstart, men først når PMC-siden eller Indstillinger åbnes.
Forsiden (Min side) og de andre sider virker som før. Kræver en kørende server (python app.py) – helst med tom database.
Kun opdigtede data. Kør fra repo-roden: python tests/home_speed_ui_test.py"""
import sys
from playwright.sync_api import sync_playwright

B = 'http://127.0.0.1:8765/'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

with sync_playwright() as pw:
    br = pw.chromium.launch(); pg = br.new_page(viewport={'width': 1500, 'height': 900})
    errors, reqs = [], []
    pg.on('pageerror', lambda e: errors.append(str(e)))
    pg.on('request', lambda r: reqs.append(r.url.split('8765')[1]) if '/api/' in r.url else None)
    pmc_calls = lambda: [u for u in reqs if u.startswith('/api/pmc?')]
    pg.goto(B); pg.evaluate("localStorage.setItem('crm_show_collection_modules','1')")

    print('Opstart på forsiden:')
    reqs.clear(); pg.goto(B); pg.wait_for_load_state('networkidle'); pg.wait_for_timeout(500)
    check(any(u.startswith('/api/home') for u in reqs), 'Forsiden henter /api/home')
    check(not pmc_calls(), f'PMC-arkets liste hentes ikke ved opstart ({pmc_calls()})')
    check(pg.locator('#homePanel').is_visible(), 'Min side vises')

    print('PMC-siden via menuen:')
    reqs.clear(); pg.click('a.nav-item[href="#pmcPanel"]'); pg.wait_for_load_state('networkidle'); pg.wait_for_timeout(300)
    check(len(pmc_calls()) == 1, f'Første besøg henter listen én gang ({len(pmc_calls())})')
    check(pg.inner_text('#pmcRows').strip() != '', 'PMC-tabellen er udfyldt (eller viser, at der ingen data er)')
    reqs.clear(); pg.click('a.nav-item[href="#homePanel"]'); pg.wait_for_timeout(300); pg.click('a.nav-item[href="#pmcPanel"]'); pg.wait_for_timeout(500)
    check(not pmc_calls(), f'Andet besøg genbruger listen, som før ({pmc_calls()})')

    print('Indstillinger viser PMC-status:')
    reqs.clear(); pg.goto(B); pg.wait_for_load_state('networkidle')
    pg.click('a.nav-item[href="#settingsPanel"]'); pg.wait_for_load_state('networkidle'); pg.wait_for_timeout(300)
    check(len(pmc_calls()) == 1, f'Indstillinger henter PMC-status ({len(pmc_calls())})')

    print('Direkte adresse:')
    for h in ('#pmcPanel', '#settingsPanel'):
        reqs.clear(); pg.goto(B + h); pg.reload(); pg.wait_for_load_state('networkidle'); pg.wait_for_timeout(300)
        check(len(pmc_calls()) == 1, f'{h} ved opstart henter listen ({len(pmc_calls())})')
    reqs.clear(); pg.goto(B + '#homePanel'); pg.reload(); pg.wait_for_load_state('networkidle'); pg.wait_for_timeout(300)
    check(not pmc_calls(), f'#homePanel ved opstart henter ikke listen ({pmc_calls()})')
    check(not errors, f'Ingen JavaScript-fejl ({errors[:2]})')
    br.close()
print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
