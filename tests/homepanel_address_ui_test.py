"""#34 (v1.37.1): adressen åbner sin egen side ved direkte åbning og genindlæsning.
Ejerens regel 24-10-2026: når rettighederne er slået til, åbner programmet altid den side, adressen peger på – uanset
den gamle indstilling "Vis datamoduler" (crm_show_collection_modules). Kun sider, profilen har adgang til; ellers den
nuværende omdirigering. Uden aktiverede rettigheder bevares den gamle opførsel.
Matrix: #homePanel og #renewalPanel · direkte og genindlæsning · administrator, Renewal, EA og en profil uden Min side ·
"Vis datamoduler" til/fra/ikke sat · rettigheder fra/til. Kontrollerer panel, menu og JS-fejl.
Kræver kørende server (python app.py) i en mappe uden rigtig renewals.db (tom database). Kun opdigtede brugere.
Kør fra repo-roden: python tests/homepanel_address_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import sys, json, re, urllib.request, urllib.parse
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

VIEW = {'#homePanel': 'home', '#renewalPanel': 'renewal'}
STATE = """()=>({hash:location.hash,view:document.body.dataset.view,
  visible:[...document.querySelectorAll('main > section.panel')].filter(s=>s.offsetParent!==null).map(s=>s.id),
  active:[...document.querySelectorAll('.sidebar .nav-item.active')].filter(a=>!a.hidden).map(a=>a.getAttribute('href')),
  nav:[...document.querySelectorAll('.sidebar .nav-item')].filter(a=>!a.hidden&&a.offsetParent!==null).map(a=>a.getAttribute('href')),
  ea:document.getElementById('homePanel').classList.contains('crm-ea-mode')})"""


def open_page(b, addr, coll, profile):
    """Ny browser (tom localStorage); indstillingerne sættes før første indlæsning. Returnerer (direkte, genindlæst, JS-fejl)."""
    ctx = crm_login.browser_context(b, viewport={'width': 1400, 'height': 900}); errs = []
    init = []
    if profile: init.append(f"localStorage.setItem('crm_me',{json.dumps(profile)})")
    if coll is not None: init.append(f"localStorage.setItem('crm_show_collection_modules',{json.dumps(coll)})")
    if init: ctx.add_init_script('try{' + ';'.join(init) + '}catch(e){}')
    pg = ctx.new_page(); pg.on('pageerror', lambda e: errs.append(str(e)))
    def settle():
        pg.wait_for_function('()=>window.CRM_ME!==undefined', timeout=30000); pg.wait_for_timeout(700)
        return pg.evaluate(STATE)
    pg.goto(B + '/' + addr); s1 = settle()
    pg.reload(); s2 = settle()
    ctx.close()
    return s1, s2, errs


def expect_page(s, addr, tag, ea=None):
    v = VIEW[addr]
    ok = s['hash'] == addr and s['view'] == v and s['visible'] == [addr[1:]] and s['active'] == [addr] and addr in s['nav']
    if ea is not None and addr == '#homePanel':
        ok = ok and s['ea'] == ea
    check(ok, f'{tag}: {addr} vises, menupunktet er synligt og markeret ({s})')


coll_cases = (('1', 'til'), ('0', 'fra'), (None, 'ikke sat'))
with sync_playwright() as p:
    b = p.chromium.launch()

    print('1) Rettigheder ikke slået til (ingen administrator) – den gamle opførsel bevares:')
    st, me = call('GET', '/api/me')
    check(st == 200 and me.get('admin_missing'), 'Forudsætning: ingen administrator i den tomme database')
    for addr in VIEW:
        for coll, cl in coll_cases:
            for i, s in enumerate(open_page(b, addr, coll, '')[:2]):
                tag = f'uden rettigheder · Vis datamoduler {cl} · {addr} · {"direkte" if i == 0 else "genindlæst"}'
                if coll == '1':
                    expect_page(s, addr, tag)
                else:
                    check(s['view'] == 'quotes' and addr[1:] not in s['visible'] and addr not in s['nav'],
                          f'{tag}: tilbudssiden, datamenuen er skjult (tilsigtet) ({s})')

    print('2) Rettigheder slået til – adressen åbner sin egen side, når profilen har adgang:')
    emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
    st, r = call('POST', '/api/users/access', {'id': emps['Anna'], 'teams': ['renewal'], 'is_admin': True}, 'Anna'); assert st == 200, r
    for name, teams, perms in (('Bo', ['renewal'], None), ('Carl', ['ea'], None), ('Dorthe', ['renewal'], {'renewal': 'edit'})):
        body = {'id': emps[name], 'teams': teams, 'is_admin': False}
        body.update({'perms': perms} if perms is not None else {'reset': True})
        st, r = call('POST', '/api/users/access', body, 'Anna'); assert st == 200, (name, r)
    # hvem har adgang til hvad (fra serveren – ikke gættet i testen)
    access = {}
    for n in ('Anna', 'Bo', 'Carl', 'Dorthe'):
        perms = call('GET', '/api/me', profile=n)[1]['profile']['perms']
        access[n] = {'#homePanel': bool(perms.get('home')), '#renewalPanel': bool(perms.get('renewal'))}
    check(access['Dorthe'] == {'#homePanel': False, '#renewalPanel': True} and not access['Carl']['#renewalPanel']
          and all(access[n]['#homePanel'] for n in ('Anna', 'Bo', 'Carl')), f'Forudsætning: adgangene er som forventet ({access})')
    first_ok = {'Dorthe': '#renewalPanel', 'Carl': '#homePanel'}     # første synlige side i menuen for profilen
    for prof in ('Anna', 'Bo', 'Carl', 'Dorthe'):
        for addr in VIEW:
            for coll, cl in coll_cases:
                s1, s2, errs = open_page(b, addr, coll, prof)
                for i, s in enumerate((s1, s2)):
                    tag = f'{prof} · Vis datamoduler {cl} · {addr} · {"direkte" if i == 0 else "genindlæst"}'
                    if access[prof][addr]:
                        expect_page(s, addr, tag, ea=(prof == 'Carl'))
                    else:
                        dest = first_ok[prof]
                        check(addr[1:] not in s['visible'] and addr not in s['nav'] and s['hash'] == dest and s['view'] == VIEW[dest]
                              and s['visible'] == [dest[1:]], f'{tag}: ingen adgang → nuværende omdirigering til {dest} ({s})')
                check(not errs, f'{prof} · Vis datamoduler {cl} · {addr}: ingen JS-fejl ({errs})')
    b.close()

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
