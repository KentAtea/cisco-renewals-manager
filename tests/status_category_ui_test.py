"""v1.24.0 (issue #18): brugerfladen bruger de fælles statuskategorier fra serveren. Kræver kørende server (python app.py)
i en mappe uden rigtig renewals.db. Kør fra repo-roden: python tests/status_category_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import sys
from playwright.sync_api import sync_playwright

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

with sync_playwright() as p:
    b = p.chromium.launch(); pg = crm_login.browser_page(b, viewport={'width': 1500, 'height': 1000})
    errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.goto('http://127.0.0.1:8765/'); pg.wait_for_timeout(1200)
    cs = pg.evaluate('window.CRM_STATUS')
    check(cs and 'SFC/SEA' in cs['booked'] and 'Take Over' in cs['declined'] and 'Tech refresh' in cs['declined'] and 'Cisco Case Vundet' in cs['in_progress'],
          'Siden får de fælles kategorier fra serveren (SFC/SEA = Booket, Take Over/Tech refresh = Fravalgt)')
    check(cs and cs['labels'] == {'none': 'Ikke behandlet', 'in_progress': 'I gang', 'booked': 'Booket', 'declined': 'Fravalgt'}, 'De fire kategorinavne')
    legend = pg.evaluate("document.querySelector('.home-legend') ? document.querySelector('.home-legend').innerText : ''")
    check('Fravalgt' in legend and 'tabt' not in legend.lower(), f'Min uge-forklaringen siger Fravalgt, ikke tabt ({legend!r})')
    kind = pg.evaluate("""() => { const s = document.createElement('select'); s.className = 'pmc-status-edit';
        for (const v of ['SFC/SEA', 'Tech refresh', 'Cisco Case Vundet', '']) { const o = document.createElement('option'); o.value = v; o.textContent = v || '-'; s.appendChild(o); }
        document.body.appendChild(s); const out = [];
        for (const v of ['SFC/SEA', 'Tech refresh', 'Cisco Case Vundet', '']) { s.value = v; s.dispatchEvent(new Event('change', {bubbles: true})); out.push(s.dataset.statusKind || ''); }
        return out; }""")
    check(kind == ['booked', 'lost', 'pending', 'none'], f'Statusfeltets farve følger kategorierne ({kind})')
    badge = pg.evaluate("subDeadline({cat_reason:'Udløbet uden booking',grace_left:null,status:'Expired'})")
    check('Fravalgt · Udløbet uden booking' in badge and 'ikke det samme som tabt omsætning' in badge,
          'Subscriptions: udløbet over 30 dage vises tydeligt som "Fravalgt · Udløbet uden booking"')
    check(pg.evaluate("subDeadline({cat_reason:'',grace_left:null,status:'Fravalgt'})") == '', 'Intet mærke, når teamet selv har valgt Fravalgt')
    check(not errs, f'Ingen JS-fejl ({errs[:2]})')
    b.close()

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
