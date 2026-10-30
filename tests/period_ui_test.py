"""v1.23.0: brugerfladen viser tidligere perioders status og note (Fornyelsesoverblik og Subscriptions-overblik).
Kræver kørende server (python app.py) i en mappe uden rigtig renewals.db. Serverens svar simuleres (opdigtede data).
Kør fra repo-roden: python tests/period_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import json, sys
from playwright.sync_api import sync_playwright

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

PREV = [{'period': '2026-11-10', 'status': 'Booket', 'comment': 'Aftalt med <b>kunden</b>', 'source': 'program'},
        {'period': '2025-11-10', 'status': 'Kunden har fravalgt', 'comment': '', 'source': 'pmc-ark'}]
ROW = {'rid': 1, 'customer': 'TESTKUNDE ALFA A/S', 'gu_name': '', 'product': 'C9300-48P', 'description': '', 'serial': 'FOCAAA00001', 'instance': '1001',
       'category': 'service', 'category_label': 'Service', 'end_iso': '2027-11-10', 'cisco_status': 'ACTIVE', 'src': 'cisco', 'in_pmc': '', 'owner': 'Bo',
       'owner_src': '', 'customer_status': '', 'comment': '', 'value': None, 'value_est_amt': None, 'est_note': '', 'rule': 'active', 'counts': 1,
       'minor': 0, 'n_minor': 0, 'parent_instance': '', 'ea': '', 'nav': '', 'signal': '', 'inelig': '', 'dear_optout': 0, 'rule_label': 'FYRR', 'prev': PREV}
REN = {'rows': [ROW, dict(ROW, rid=2, instance='1002', serial='FOCAAA00002', prev=None)], 'total': 2, 'value': 0, 'value_est': 0, 'offset': 0,
       'cards': {'rules': []}, 'owners': ['Bo'], 'statuses': ['Booket'], 'built': '2026-10-21T08:00:00', 'build': 'b1', 'multi': None}
SUB = {'sub_id': 'Sub1000001', 'customer': 'TESTKUNDE BETA A/S', 'offer': 'C9K-NETWORK-SUB', 'agent': 'Anna', 'status': '', 'notice': '', 'renewal': '10 Nov 2027',
       'end': '09 Nov 2027', 'renewal_iso': '2027-11-10', 'monthly': '1', 'currency': 'USD', 'po': '', 'cisco_status': 'ACTIVE', 'auto_renew_term': '12',
       'window': 'later', 'deadline_days': None, 'grace_left': None, 'prev': [{'period': '2026-11-10', 'status': 'Booket', 'comment': 'Ordre modtaget', 'source': 'ark'}]}
SUBS = {'rows': [SUB], 'total': 1, 'agents': ['Anna'], 'card': '', 'focus': False, 'focus_total': 0, 'focus_expired_total': 0, 'focus_next30_total': 0,
        'focus_expired': 0, 'focus_next30': 0, 'stats': {k: 0 for k in ('total', 'booked', 'in_progress', 'declined', 'unhandled', 'cancelled', 'expired')},
        'show_declined': False, 'show_inactive': False, 'window': 'counts', 'window_counts': {}}

with sync_playwright() as p:
    b = p.chromium.launch(); pg = crm_login.browser_page(b, viewport={'width': 1500, 'height': 1000})
    errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.route('**/api/renewal?*', lambda r: r.fulfill(status=200, content_type='application/json', body=json.dumps(REN)))
    pg.route('**/api/subscriptions?*', lambda r: r.fulfill(status=200, content_type='application/json', body=json.dumps(SUBS)))
    pg.goto('http://127.0.0.1:8765/')
    pg.evaluate("localStorage.setItem('crm_show_collection_modules','1')")
    pg.reload(); pg.wait_for_timeout(800)

    print('Fornyelsesoverblik:')
    pg.click('a.nav-item[href="#renewalPanel"]'); pg.wait_for_timeout(1200)
    tags = pg.locator('#rnRows .prev-tag')
    check(tags.count() == 1, f'Kun linjen med en tidligere periode får mærket ({tags.count()})')
    txt = tags.first.inner_text(); title = tags.first.get_attribute('title') or ''
    check('Tidligere (10-11-2026): Booket' in txt, f'Mærket viser seneste tidligere periode: {txt}')
    check('Aftalt med <b>kunden</b>' in title and 'rettet i programmet' in title and '10-11-2025: Kunden har fravalgt' in title and 'fra PMC-arket' in title,
          'Holdes musen over, vises alle tidligere perioder med note og kilde (tekst vises som tekst, ikke HTML)')
    check(pg.locator('#rnRows b').count() == 0, 'Noten kan ikke indsætte HTML')

    print('Subscriptions-overblik:')
    pg.click('a.nav-item[href="#subPanel"]'); pg.wait_for_timeout(1200)
    st = pg.locator('#subRows .prev-tag')
    check(st.count() == 1 and 'Tidligere (10-11-2026): Booket' in st.first.inner_text() and 'fra teamets ark' in (st.first.get_attribute('title') or ''),
          'Subscription viser tidligere periode under status')
    check(not errs, f'Ingen JS-fejl ({errs[:2]})')
    b.close()

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
