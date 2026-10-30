"""v1.21.3: brugerfladen i Fornyelsesoverblikket – nyeste søgning vinder, massesøgning og Find enhed med flere numre.
Kræver kørende server (python app.py) i en mappe uden rigtig renewals.db. Svarene fra serveren simuleres (opdigtede data).
Kør fra repo-roden: python tests/speed_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import json, sys, time
from urllib.parse import urlparse, parse_qs
from playwright.sync_api import sync_playwright

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

def row(rid, customer, serial):
    return {'rid': rid, 'customer': customer, 'gu_name': '', 'product': 'C9300-48P', 'description': '', 'serial': serial, 'instance': str(1000 + rid),
            'category': 'service', 'category_label': 'Service', 'end_iso': '2027-01-15', 'cisco_status': 'ACTIVE', 'src': 'cisco', 'in_pmc': '', 'owner': 'Bo',
            'owner_src': '', 'customer_status': '', 'comment': '', 'value': None, 'value_est_amt': None, 'est_note': '', 'rule': 'active', 'counts': 1,
            'minor': 0, 'n_minor': 0, 'parent_instance': '', 'ea': '', 'nav': '', 'signal': '', 'inelig': '', 'dear_optout': 0, 'rule_label': 'FYRR'}
def reply(rows, multi=None):
    return {'rows': rows, 'total': len(rows), 'value': 0, 'value_est': 0, 'offset': 0, 'cards': {'rules': []}, 'owners': ['Bo'],
            'statuses': ['Booket', 'Tilbud sendt'], 'built': '2026-10-20T08:00:00', 'build': BUILD[0], 'multi': multi}
BUILD = ['b1']

with sync_playwright() as p:
    b = p.chromium.launch(); pg = crm_login.browser_page(b, viewport={'width': 1400, 'height': 1000})
    errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    def handle(route):
        q = parse_qs(urlparse(route.request.url).query).get('q', [''])[0]
        if q == 'TESTKUNDE A':  # gammel, langsom søgning
            time.sleep(1.5)
            route.fulfill(status=200, content_type='application/json', body=json.dumps(reply([row(1, 'GAMMELT RESULTAT', 'FOCAAA00001')])))
        elif q.startswith('TESTKUNDE ALFA'):
            route.fulfill(status=200, content_type='application/json', body=json.dumps(reply([row(2, 'TESTKUNDE ALFA A/S', 'FOCAAA00002')])))
        elif ' ' in q.strip():
            m = {'asked': 3, 'dupes': 1, 'found': 2, 'not_found': ['FOCZZZ99999'], 'only_cisco': [], 'several': ['FOCAAA00003'], 'hidden': 1, 'rids': [3, 4, 5]}
            route.fulfill(status=200, content_type='application/json', body=json.dumps(reply([row(3, 'TESTKUNDE BETA A/S', 'FOCAAA00003'), row(4, 'TESTKUNDE BETA A/S', 'FOCAAA00004')], m)))
        else:
            route.fulfill(status=200, content_type='application/json', body=json.dumps(reply([row(9, 'TESTKUNDE GAMMA A/S', 'FOCAAA00009')])))
    pg.route('**/api/renewal?*', handle)
    pg.goto('http://127.0.0.1:8765/')
    pg.evaluate("localStorage.setItem('crm_show_collection_modules','1')")
    pg.reload(); pg.wait_for_timeout(800); pg.click('a.nav-item[href="#renewalPanel"]'); pg.wait_for_timeout(1200)

    print('Serveren afviser gem uden udgavenummer:')
    res = pg.evaluate("""async()=>{const out=[];for(const b of [undefined,'','forkert']){const body={rids:[1],field:'comment',value:'x'};if(b!==undefined)body.build=b;
      const r=await fetch('/api/renewal/edit',{method:'POST',body:JSON.stringify(body)});out.push([r.status,(await r.json()).error||''])}return out}""")
    check(all(st == 409 and 'Intet er gemt' in msg for st, msg in res), f'Mangler / tomt / forkert udgavenummer -> 409 med dansk besked ({[x[0] for x in res]})')

    print('Nyeste søgning vinder:')
    pg.fill('#rnQ', 'TESTKUNDE A'); pg.wait_for_timeout(450)      # den langsomme søgning starter
    pg.fill('#rnQ', 'TESTKUNDE ALFA'); pg.wait_for_timeout(2500)  # den nye svarer straks; den gamle svarer senere
    body = pg.inner_text('#rnRows')
    check('TESTKUNDE ALFA A/S' in body and 'GAMMELT RESULTAT' not in body, 'Et sent svar fra en ældre søgning overskriver ikke den nyeste')

    print('Massesøgning:')
    pg.fill('#rnQ', 'FOCAAA00003\nFOCAAA00004 FOCZZZ99999 FOCAAA00003'); pg.wait_for_timeout(800)
    txt = pg.inner_text('#rnMulti')
    check(pg.is_visible('#rnMulti') and '2 fundet' in txt and '1 ikke fundet' in txt and '1 dubletter fjernet' in txt, f'Opsummering vises: {txt.splitlines()[0][:110]}')
    check('på flere linjer' in txt and 'skjulte/historiske' in txt, 'Numre på flere linjer og skjulte linjer nævnes')
    pg.click('#rnMultiAll'); pg.wait_for_timeout(200)
    check(pg.inner_text('#rnSel').startswith('3 af'), f"Vælg alle fundne linjer: {pg.inner_text('#rnSel')}")
    pg.fill('#rnQ', ''); pg.wait_for_timeout(800)
    check(not pg.is_visible('#rnMulti'), 'Opsummeringen forsvinder ved almindelig søgning')

    print('Find enhed med flere numre:')
    pg.click('a.nav-item[href="#homePanel"]'); pg.wait_for_timeout(800)
    pg.fill('#findInput', 'FOCAAA00003 FOCAAA00004'); pg.press('#findInput', 'Enter'); pg.wait_for_timeout(900)
    check(pg.is_visible('#renewalPanel') and pg.input_value('#rnQ') == 'FOCAAA00003 FOCAAA00004', 'Flere numre i Find enhed åbner Fornyelsesoverblikket med numrene')
    check(pg.is_visible('#rnMulti'), 'Massesøgningen vises')

    print('Gamle markeringer efter ombygning:')
    sent, dialogs, loads = [], [], [0]
    pg.on('dialog', lambda d: (dialogs.append(d.message), d.accept('Testårsag (opdigtet)') if d.type == 'prompt' else d.accept()))   # #63: manuel Booket kræver årsag
    def edit(route):
        body = json.loads(route.request.post_data or '{}'); sent.append(body)
        if body.get('build') != BUILD[0]:
            route.fulfill(status=409, content_type='application/json', body=json.dumps({'error': 'Overblikket er blevet opdateret ... Intet er gemt.', 'stale': True}))
        else:
            route.fulfill(status=200, content_type='application/json', body=json.dumps({'ok': True, 'updated': len(body['rids'])}))
    pg.route('**/api/renewal/edit', edit)
    pg.click('#rnMultiAll'); pg.wait_for_timeout(200)
    BUILD[0] = 'b2'  # serveren har bygget overblikket om, siden listen blev vist
    pg.select_option('#rnBulkStatus', 'Booket'); pg.click('#rnBulkApply'); pg.wait_for_timeout(1200)
    check(sent and sent[-1].get('build') == 'b1', 'Gem sender udgavenummeret for den viste liste')
    check(any('Intet er gemt' in m for m in dialogs), 'Afvist gem viser en tydelig besked')
    check(pg.inner_text('#rnSel').startswith('0 af') and pg.is_hidden('#rnBulk'), 'Markeringerne ryddes, og listen hentes igen')
    pg.click('#rnMultiAll'); pg.wait_for_timeout(200); pg.select_option('#rnBulkStatus', 'Booket'); pg.click('#rnBulkApply'); pg.wait_for_timeout(1000)
    check(sent[-1].get('build') == 'b2' and len(sent[-1]['rids']) == 3, 'Efter ny visning gemmes med den nye udgave')
    check(not errs, f'Ingen JS-fejl ({errs[:2]})')
    b.close()

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
