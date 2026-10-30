"""v1.25.0 (issue #6, gennemgang af PR #25): Min side følger fluebenene – for både EA- og Renewal-forsiden.
Hvert kort, dets datahentning og knapper vises kun med "se"-adgang. Adgang fjernes enkeltvis og samlet.
Kræver kørende server (python app.py) i en mappe uden rigtig renewals.db (tom database). Kun opdigtede data.
Kør fra repo-roden: python tests/home_access_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import sys, json, sqlite3, datetime, urllib.request, urllib.parse, re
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
    try:
        with op.open(req, timeout=60) as r: return r.status, json.loads(r.read())
    except urllib.error.HTTPError as e: return e.code, json.loads(e.read() or b'{}')

ADMIN, REN, EA = 'Anna', 'Bo', 'Carl'
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
def access(name, teams, perms=None):
    body = {'id': emps[name], 'teams': teams, 'is_admin': False}
    body.update({'perms': perms} if perms is not None else {'reset': True})
    st, r = call('POST', '/api/users/access', body, ADMIN); assert st == 200, r
access(REN, ['renewal']); access(EA, ['ea'])

# to opdigtede tilbud, der afventer kunden: ét Renewal-tilbud og ét EA-tilbud
today = datetime.date.today().isoformat()
with sqlite3.connect('renewals.db') as c:
    for kind, name, draft, owner in (('renewal', 'TESTKUNDE ALFA A/S', 'R-TEST-1', REN), ('ea', 'TESTKUNDE BETA A/S', 'EA-TEST-1', EA)):
        c.execute("INSERT INTO quotes(name,draft,dg,fx,fx_date,version,created,source,lines,owner,status,kind) VALUES(?,?,?,?,?,1,?,'test','[]',?,'Sendt til kunden',?)",
                  (name, draft, '20', '6.9', today, today, owner, kind))

print('1) Serveren sender kun de kort, profilen må se (Min side for Renewal):')
def home(profile): return call('GET', '/api/home?me=', profile=profile)
st, d = home(REN)
drafts = lambda d: sorted(q['draft'] for q in d['quotes']['waiting'])
check(st == 200 and all(d['access'].values()) and drafts(d) == ['EA-TEST-1', 'R-TEST-1'], f"Forvalg: alle kort, begge tilbudstyper ({drafts(d)})")
access(REN, ['renewal'], {'home': 'view', 'renewal': 'edit', 'subs': 'edit', 'quotes_renewal': 'edit'})
st, d = home(REN)
check(drafts(d) == ['R-TEST-1'], f'Uden EA-team-tilbud: kun Renewal-tilbuddet sendes ({drafts(d)})')
access(REN, ['renewal'], {'home': 'view', 'quotes_ea': 'view'})
st, d = home(REN)
check(drafts(d) == ['EA-TEST-1'] and not d['access']['renewal'] and not d['access']['subs'] and not d['access']['quotes_renewal'],
      'Kun EA-team-tilbud: kun EA-tilbuddet, ingen Fornyelsesoverblik eller subscriptions')
check(not d['customers'] and not d['forecast'] and not d['quarters'] and all(v['count'] == 0 for v in d['kpi'].values()) and d['fun'] == {'hidden': True},
      'Fornyelsesoverblikkets tal (kunder, prognose, kvartalsmål, konkurrence) sendes ikke uden adgang')
access(REN, ['renewal'], {'home': 'view'})
st, d = home(REN)
check(st == 200 and not any(d['access'].values()) and not d['quotes']['waiting'], 'Kun Min side: ingen kort med data')
access(REN, ['renewal'], {'renewal': 'edit'})
st, d = home(REN)
check(st == 403 and d.get('forbidden'), 'Uden "Min side" afvises siden (403)')
access(REN, ['renewal'])

with sync_playwright() as p:
    b = p.chromium.launch(); pg = crm_login.browser_page(b, viewport={'width': 1500, 'height': 1000})
    errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    reqs = []; pg.on('request', lambda r: reqs.append(r.url))
    home_reqs = lambda: [u for u in reqs if 'from=ea-home' in u]   # EA-forsidens egne hentninger
    pg.goto(B + '/')
    def open_home(profile):
        pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(profile)});localStorage.setItem('crm_home_scope','team')")
        pg.reload(); pg.wait_for_timeout(1200); reqs.clear()
        pg.click('a.nav-item[href="#homePanel"]'); pg.wait_for_timeout(1500)
    vis = lambda sel: pg.is_visible(sel)
    kpi = lambda g: vis(f'#homePanel [data-go="{g}"]')   # v1.39.5 (#146 Del C): kort, chips og antallet ved tilbuddene

    print("2) EA's Min side: kort, datahentning og knapper følger fluebenene:")
    access(EA, ['ea'], {'home': 'view'})
    open_home(EA)
    check(not vis('#crmEaQuotesCard') and not vis('#crmEaFinderCard') and vis('#crmEaNone'), 'Kun Min side: ingen datakort, tydelig besked')
    check(not home_reqs(), f'Kun Min side: hverken EA-tilbud eller EA Finder hentes ({home_reqs()})')
    check(not vis('#crmEaQuotes') and not vis('#crmEaFinder'), 'Kun Min side: ingen knapper til EA-tilbud eller EA Finder')
    access(EA, ['ea'], {'home': 'view', 'quotes_ea': 'view'})
    open_home(EA)
    check(vis('#crmEaQuotesCard') and 'TESTKUNDE BETA' in pg.inner_text('#crmEaQuotesCard') and vis('#crmEaQuotes'), 'Med EA-team-tilbud: EA-tilbudskortet og dets knap vises')
    check(not vis('#crmEaFinderCard') and not any('/api/ea2' in u for u in home_reqs()), 'Uden EA Finder: kortet vises ikke og data hentes ikke')
    access(EA, ['ea'], {'home': 'view', 'ea_finder': 'view'})
    open_home(EA)
    check(vis('#crmEaFinderCard') and vis('#crmEaFinder'), 'Med EA Finder: udsnittet og knappen vises')
    check(not vis('#crmEaQuotesCard') and not any('/api/quotes' in u for u in home_reqs()), 'Uden EA-team-tilbud: kortet vises ikke og tilbud hentes ikke')
    access(EA, ['ea'])
    open_home(EA)
    check(vis('#crmEaQuotesCard') and vis('#crmEaFinderCard') and not vis('#crmEaNone'), 'EA-forvalg: begge kort vises')

    print('3) Renewal Min side: kort og knapper følger fluebenene:')
    open_home(REN)
    allk = ['overdue', 'd30', 'd60', 'd90', 'nostatus', 'subs', 'quotes']
    check(all(kpi(g) for g in allk) and vis('#homeCustomers') and vis('#homeChart') and vis('#homeTargets') and vis('#homeAllQuotes'), 'Renewal-forvalg: alle kort vises')
    q = pg.inner_text('#homeQuotes'); check('TESTKUNDE ALFA' in q and 'TESTKUNDE BETA' in q, 'Forvalg: begge tilbudstyper afventer kunden')
    access(REN, ['renewal'], {'home': 'view', 'subs': 'edit', 'quotes_renewal': 'edit', 'quotes_ea': 'view'})
    open_home(REN)
    check(not any(kpi(g) for g in allk[:5]) and kpi('subs') and kpi('quotes'), 'Uden Fornyelsesoverblik: kun subscription- og tilbudstal vises')
    check(not vis('#homeCustomers') and not vis('#homeChart') and not vis('#homeTargets') and not vis('#homeFun'), '... og kunder, prognose, kvartalsmål og konkurrence er skjult')
    access(REN, ['renewal'], {'home': 'view', 'renewal': 'edit', 'quotes_renewal': 'edit', 'quotes_ea': 'view'})
    open_home(REN)
    check(not kpi('subs') and kpi('overdue') and kpi('quotes'), 'Uden Subscription: subscription-kortet er skjult')
    access(REN, ['renewal'], {'home': 'view', 'renewal': 'edit', 'subs': 'edit'})
    open_home(REN)
    check(not kpi('quotes') and not vis('#homeQuotes') and kpi('overdue'), 'Uden tilbud: tilbudskortene er skjult')
    access(REN, ['renewal'], {'home': 'view', 'quotes_ea': 'view'})
    open_home(REN)
    q = pg.inner_text('#homeQuotes')
    check('TESTKUNDE BETA' in q and 'TESTKUNDE ALFA' not in q and not vis('#homeAllQuotes'), 'Kun EA-team-tilbud: kun EA-tilbuddet, ingen "Se alle tilbud" (Renewal)')
    access(REN, ['renewal'], {'home': 'view'})
    open_home(REN)
    check(vis('#homeNoAccess') and not any(kpi(g) for g in allk) and not vis('#homeQuotes') and not vis('#homeCustomers'), 'Al adgang fjernet: ingen kort, tydelig besked')
    access(REN, ['renewal'])
    open_home(REN)
    check(all(kpi(g) for g in allk) and not vis('#homeNoAccess'), 'Forvalg igen: alle kort vises igen')
    check(not errs, f'Ingen JS-fejl ({errs[:2]})')
    b.close()

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
