"""#183 (v1.40.0): fælles login for testene – ingen genvej uden om login i programmet.

Testene logger ind som de opdigtede medarbejdere (Anna, Bo, Carl …) gennem de rigtige ruter:
* Første gang (ingen konti): førstegangsopsætningen gør ADMIN (Anna) til administrator med TEST_PASSWORD.
* En anden profil: administratoren opretter login (startkode), testen logger ind med startkoden og vælger TEST_PASSWORD.
* Sessionen (cookien) gemmes pr. profil i testprocessen. Genstartes programmet, logges der ind igen.

Brug i HTTP-test:   import crm_login as L;  L.call('GET', '/api/me', profile='Bo')  →  (status, json)
Brug i Playwright:  L.use(page, 'Bo')  (sætter cookien i browserens kontekst og åbner siden)
Profil '' betyder administratoren (svarer til den tidligere "ingen profil", hvor alt var åbent uden administrator).
Kun opdigtede brugere og en opdigtet testadgangskode."""
import json
import re
import time
import urllib.error
import urllib.parse
import urllib.request

B = 'http://127.0.0.1:8765'
ADMIN = 'Anna'
TEST_PASSWORD = 'opdigtet testadgangskode til #183'
COOKIE = 'crm_session'
op = urllib.request.build_opener(urllib.request.ProxyHandler({}))
_token = None
_sids = {}


def token(refresh=False):
    global _token
    if _token is None or refresh:
        _token = re.search(r"const T='([^']+)'", op.open(B + '/', timeout=60).read().decode()).group(1)
    return _token


def reset():
    """Glem token og sessioner (fx efter en genstart af programmet)."""
    global _token
    _token = None
    _sids.clear()


def raw(method, path, data=None, sid=None, headers=None, body=None):
    """Ét kald. Returnerer (status, json-svar eller {}, ny cookie-værdi eller None, rå bytes)."""
    h = {'X-CRM-Token': token(), 'Content-Type': 'application/json'}
    if sid:
        h['Cookie'] = f'{COOKIE}={sid}'
    h.update(headers or {})
    payload = body if body is not None else (None if data is None else json.dumps(data).encode())
    req = urllib.request.Request(B + path, data=payload, headers=h, method=method)
    try:
        r = op.open(req, timeout=120)
        status, blob, hdrs = r.status, r.read(), r.headers
    except urllib.error.HTTPError as e:
        status, blob, hdrs = e.code, e.read(), e.headers
    new = None
    for v in hdrs.get_all('Set-Cookie') or []:
        m = re.match(COOKIE + r'=([^;]*)', v)
        if m:
            new = m.group(1)
    try:
        js = json.loads(blob or b'{}')
    except ValueError:
        js = {}
    return status, js, new, blob


def _login(initials, password):
    st, js, new, _ = raw('POST', '/api/auth/login', {'initials': initials, 'password': password})
    return st, js, new


def _employees(sid):
    st, js, _, _ = raw('GET', '/api/employees', sid=sid)
    assert st == 200, f'/api/employees: {st} {js}'
    return js['employees']


def admin_sid(name=ADMIN):
    """Log ind som administratoren. Findes der ingen konti, sættes programmet op med ADMIN som første administrator."""
    if name in _sids:
        return _sids[name]
    st, state, _, _ = raw('POST', '/api/auth/state', {})
    assert st == 200, f'/api/auth/state: {st} {state}'
    if state['setup_needed']:
        emp = next(e for e in state['employees'] if e['name'] == name)
        st, js, new, _ = raw('POST', '/api/auth/setup', {'employee_id': emp['id'], 'password': TEST_PASSWORD, 'password2': TEST_PASSWORD})
        assert st == 200 and new, f'Førstegangsopsætning: {st} {js}'
        _sids[name] = new
        return new
    emp = next((e for e in _all_initials() if e[1] == name), None)
    st, js, new = _login(emp[0] if emp else name, TEST_PASSWORD)
    assert st == 200 and new and not js.get('temporary'), f'Login som administrator {name}: {st} {js}'
    _sids[name] = new
    return new


def _all_initials():
    """Opdigtede standardmedarbejdere i en ny installation (app.init) – navn → initialer uden login."""
    return [('ANDA', 'Anna'), ('BOHE', 'Bo'), ('CAMO', 'Carl'), ('DOLU', 'Dorthe'), ('ERMA', 'Erik'), ('FRPE', 'Frida'), ('GUSO', 'Gustav')]


def ensure_login(name, password=TEST_PASSWORD):
    """Sørg for, at medarbejderen `name` har login med `password`, og returnér en ny session."""
    adm = admin_sid() if name != ADMIN else None
    emps = _employees(adm or admin_sid())
    e = next((x for x in emps if x['display_name'] == name or x['initials'] == name), None)
    assert e, f'Ukendt testprofil: {name}'
    st, js, new = _login(e['initials'], password)
    if st == 200 and not js.get('temporary'):
        return new
    adm = admin_sid()
    st, js, _, _ = raw('POST', '/api/auth/accounts/create', {'employee_id': e['id']}, sid=adm)
    if st == 409:   # har allerede login (med en anden kode): ny startkode
        st, js, _, _ = raw('POST', '/api/auth/accounts/reset', {'employee_id': e['id'], 'password': TEST_PASSWORD}, sid=adm)
    assert st == 200, f'Login til {name}: {st} {js}'
    st, js2, tmp = _login(e['initials'], js['code'])
    assert st == 200 and js2.get('temporary'), f'Startkode for {name}: {st} {js2}'
    st, js3, new, _ = raw('POST', '/api/auth/password', {'new': password, 'new2': password}, sid=tmp)
    assert st == 200 and new, f'Ny adgangskode for {name}: {st} {js3}'
    return new


_checked = {}


def _valid(s):
    st, js, _, _ = raw('POST', '/api/auth/state', {}, sid=s)
    return st == 200 and js.get('logged_in') and not js.get('temporary')


def sid(profile=''):
    """Session for profilen (navn eller initialer). '' = administratoren. En gemt session kontrolleres højst hvert 2. sekund
    (den kan være lukket af serveren, fx ved deaktivering, ny startkode eller kodeskift). En deaktiveret eller ukendt
    medarbejder får en ugyldig session, så kaldet afvises (401) som for en bruger uden login."""
    name = profile or ADMIN
    now = time.time()
    if name in _sids and now - _checked.get(name, 0) > 2:
        _checked[name] = now
        if not _valid(_sids[name]):
            _sids.pop(name)
    if name not in _sids:
        if name == ADMIN:
            return admin_sid()
        try:
            _sids[name] = ensure_login(name)
        except AssertionError:
            return 'ugyldig-testsession'
        _checked[name] = now
    return _sids[name]


def forget(profile=''):
    _sids.pop(profile or ADMIN, None)


def call(method, path, data=None, profile='', headers=None, body=None):
    """Som testenes tidligere call(): (status, json). Logger ind som profilen ('' = administratoren)."""
    st, js, _, _ = raw(method, path, data, sid=sid(profile), headers=headers, body=body)
    return st, js


def fetch(method, path, data=None, profile='', headers=None, body=None):
    """(status, rå bytes) – til eksport og filer."""
    st, _, _, blob = raw(method, path, data, sid=sid(profile), headers=headers, body=body)
    return st, blob


def cookie(profile=''):
    return {'name': COOKIE, 'value': sid(profile), 'url': B}


def use(page, profile='', url=None):
    """Playwright: log browserens kontekst ind som profilen og åbn siden (url eller den aktuelle/forsiden)."""
    ctx = page.context
    ctx.clear_cookies()
    ctx.add_cookies([cookie(profile)])
    target = url or (page.url if page.url.startswith(B) else B + '/')
    page.goto(target)
    return page


def login_context(ctx, profile=''):
    """Playwright: sæt profilens cookie i en kontekst uden at åbne en side."""
    ctx.clear_cookies()
    ctx.add_cookies([cookie(profile)])
    return ctx


# --------------------------------------------------------------------------------------------------- Playwright
_INIT = """(()=>{try{const set=Storage.prototype.setItem,rem=Storage.prototype.removeItem;
Storage.prototype.setItem=function(k,v){if(this===window.localStorage&&k==='crm_me'){const S=window.CRM_SESSION;
 if(!(S&&String(v)===String((S.view_as||S).name)&&document.readyState==='loading')){window.crmTestProfile(String(v));try{sessionStorage.setItem('crmWant',String(v))}catch(e){}}
 else{let w=null;try{w=sessionStorage.getItem('crmWant')}catch(e){}
  if(w&&w!==String(v)&&!window.__crmReloaded&&document.readyState==='loading'){window.__crmReloaded=1;window.crmTestProfile(w);set.call(this,k,w);setTimeout(()=>location.reload(),300);return}
  try{sessionStorage.removeItem('crmWant')}catch(e){}}}return set.call(this,k,v)};
Storage.prototype.removeItem=function(k){if(this===window.localStorage&&k==='crm_me')window.crmTestProfile('');return rem.call(this,k)};
const f=window.fetch.bind(window);window.fetch=(u,o)=>{let p='';try{p=localStorage.getItem('crm_me')||'';const S=window.CRM_SESSION;
 if(S&&S.view_as&&p===S.view_as.name)p=S.name}catch(e){}o=Object.assign({},o||{});const h=new Headers(o.headers||{});
 h.set('X-CRM-Test-Profile',encodeURIComponent(p));o.headers=h;return f(u,o)};
}catch(e){}})();"""


def browser(ctx, profile=''):
    """Playwright-kontekst: testen vælger stadig profil som før (localStorage 'crm_me' eller profilskifteren), men hvert kald
    til programmet får profilens RIGTIGE login-cookie (logget ind gennem login-ruterne ovenfor). Serveren afgør identiteten ud
    fra cookien – profilnavnet bruges ikke af serveren. Kaldes lige efter new_context() (før testens egne init-scripts).
    Returnerer en funktion, der skifter profil direkte (fx ved en ny side)."""
    state = {'profile': profile}

    def pick(source, name):
        state['profile'] = name or ''

    def route(r):
        # Chromium ignorerer en Cookie-header sat her, men en cookie lagt i konteksten, mens kaldet venter, sendes med.
        hp = r.request.headers.get('x-crm-test-profile')
        if hp is not None:   # kald fra siden: profilen står i selve kaldet (ingen kapløb med profilskiftet)
            state['profile'] = urllib.parse.unquote(hp)
        want = sid(state['profile'])
        if state.get('sent') != want:
            ctx.add_cookies([{'name': COOKIE, 'value': want, 'url': B}])
            state['sent'] = want
        r.continue_()

    ctx.expose_binding('crmTestProfile', pick)
    ctx.add_init_script(_INIT)
    ctx.route(B + '/**', route)
    return lambda name='': pick(None, name)


def browser_page(br, profile='', **kw):
    """Ny kontekst + side med browser() koblet på. kw sendes til new_context (fx viewport)."""
    ctx = br.new_context(**kw)
    browser(ctx, profile)
    return ctx.new_page()


# --------------------------------------------------------------------------------------------------- urllib
class _LoginHandler(urllib.request.BaseHandler):
    """Tilføjer profilens login-cookie til kald til programmet. Testens X-CRM-Profile-header vælger HVILKEN testbruger der
    logges ind som (ingen header = administratoren) og fjernes, før kaldet sendes – serveren bruger kun cookien."""
    handler_order = 400

    def http_request(self, req):
        if req.full_url.startswith(B) and not req.has_header('Cookie'):
            prof = req.get_header('X-crm-profile') or ''
            for d in (req.headers, req.unredirected_hdrs):
                d.pop('X-crm-profile', None)
            req.add_unredirected_header('Cookie', f'{COOKIE}={sid(urllib.parse.unquote(prof))}')
        return req


def opener():
    """Som urllib.request.build_opener(ProxyHandler({})), men logget ind (se _LoginHandler)."""
    return urllib.request.build_opener(urllib.request.ProxyHandler({}), _LoginHandler())


def browser_context(br, profile='', **kw):
    """Ny kontekst med browser() koblet på (erstatter br.new_context(**kw))."""
    ctx = br.new_context(**kw)
    browser(ctx, profile)
    return ctx


# --------------------------------------------------------------------------------------------------- menu (#190)
def nav(page, href, kind=None):
    """Klik et menupunkt som en bruger. #190 (stil B): under 768 px står menuen i en skuffe bag knappen Menu, som åbnes først."""
    sel = f'.sidebar a.nav-item[href="{href}"]' + (f'[data-qkind="{kind}"]' if kind else '')
    if page.is_visible('#crmMenuBtn') and not page.is_visible(sel):
        page.click('#crmMenuBtn')
        page.wait_for_selector(sel, state='visible', timeout=5000)
    page.click(sel)
