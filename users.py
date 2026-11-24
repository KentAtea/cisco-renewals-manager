"""v1.25.0 (issue #6): teams og administrator på medarbejderlisten – grundlag for teamvisningerne.

TESTSIMULERING: Den valgte profil kommer fra profilskifteren i browseren (header X-CRM-Profile). Den giver IKKE reel
adgangsbeskyttelse – den, der sidder ved pc'en, kan vælge en anden profil. Rigtigt login (Entra ID) kommer før fælles drift.
Rettighederne kontrolleres alligevel på serveren, så adfærden er den samme, når rigtigt login kommer.

Regler (ejerens beslutninger 20.–21-10-2026):
* En bruger kan være i Renewal, EA eller begge. Teamtilknytning og administratorret er adskilt: begge teams giver ikke
  administratorret.
* Kun en administrator må ændre brugere, teams og rettigheder.
* Den sidste aktive administrator kan ikke fjernes eller deaktiveres.
* En bruger i begge teams har en teamskifter; seneste valg huskes pr. bruger (på serveren).
"""
import json
import sqlite3
import threading

TEAMS = ('renewal', 'ea')
TEAM_LABELS = {'renewal': 'Renewal', 'ea': 'EA'}

# v1.25.0 (ejerens beslutning 21-10-2026): administratoren sætter flueben for, hvilke funktioner hver bruger har adgang
# til – "se" og (hvor man kan ændre data) "rette". Teamet giver et forvalg, som administratoren kan tilpasse.
# (nøgle, navn, kan rettes, særskilt tilladelse – ikke i teamenes forvalg)
FUNCTIONS = (
    ('home', 'Min side', False, False),
    ('renewal', 'Fornyelsesoverblik (med PMC-ark og Cisco-kilder)', True, False),
    ('subs', 'Subscription', True, False),
    ('quotes_renewal', 'Renewal tilbud', True, False),
    ('quotes_ea', 'EA-team-tilbud', True, False),
    ('ea_finder', 'EA Opportunity Finder', True, False),
    ('ea_accounts', 'EA-kunder og muligheder (EA-test)', True, False),
    ('customers', 'Kundekartotek (kontakter og noter)', True, False),
    ('koncern', 'Koncernstruktur (flytte selskaber, koble navne)', True, True),
    # #95 fase B (v1.39.0, ejerens beslutning 24-10-2026): "se" = Vis som kunde og se kundebrugere; "rette" = oprette,
    # tilbagekalde og tildele kundekonti. Særskilt tilladelse – ikke i noget teams forvalg.
    ('portal', 'Kundeportal – administrér adgang (Vis som kunde)', True, True),
)
FUNC_KEYS = tuple(f[0] for f in FUNCTIONS)
EDITABLE = {f[0] for f in FUNCTIONS if f[2]}
SPECIAL = {f[0] for f in FUNCTIONS if f[3]}
VIEW, EDIT = 'view', 'edit'
# Teamenes forvalg (ejerens beslutning 21-10-2026). Import og koncernstruktur er ikke med i noget forvalg.
# v1.26.0 (#32): EA-teamet får EA-kunder og muligheder (EA-test) i forvalget; Renewal-teamet ikke (kan gives med flueben).
TEAM_DEFAULTS = {
    'renewal': {'home': VIEW, 'renewal': EDIT, 'subs': EDIT, 'quotes_renewal': EDIT, 'quotes_ea': VIEW, 'customers': EDIT},
    'ea': {'home': VIEW, 'quotes_ea': EDIT, 'ea_finder': EDIT, 'ea_accounts': EDIT, 'quotes_renewal': VIEW, 'subs': VIEW, 'customers': EDIT},
}
_RANK = {'': 0, VIEW: 1, EDIT: 2}


def team_defaults(teams):
    out = {}
    for t in teams:
        for k, v in TEAM_DEFAULTS.get(t, {}).items():
            if _RANK[v] > _RANK[out.get(k, '')]:
                out[k] = v
    return out


def clean_perms(perms):
    out = {}
    for k, v in (perms or {}).items():
        if k in FUNC_KEYS and v in (VIEW, EDIT):
            out[k] = EDIT if (v == EDIT and k in EDITABLE) else VIEW
    return out


class Forbidden(Exception):
    """Handlingen kræver en anden profil (svar 403)."""


def _legacy_setup(c):
    cols = {r[1] for r in c.execute('PRAGMA table_info(employees)')}
    if 'teams' not in cols:
        # Eksisterende medarbejdere er Renewal-teamets (programmet har hidtil kun været til Renewal-teamet).
        c.execute("ALTER TABLE employees ADD COLUMN teams TEXT NOT NULL DEFAULT '[\"renewal\"]'")
    if 'is_admin' not in cols:
        c.execute('ALTER TABLE employees ADD COLUMN is_admin INTEGER NOT NULL DEFAULT 0')
    if 'perms' not in cols:
        c.execute('ALTER TABLE employees ADD COLUMN perms TEXT')   # NULL = teamets forvalg
    c.execute('CREATE TABLE IF NOT EXISTS user_prefs (employee_id INTEGER NOT NULL, key TEXT NOT NULL, value TEXT NOT NULL, '
              'PRIMARY KEY(employee_id, key))')


def _teams(raw):
    try:
        v = json.loads(raw or '[]')
    except ValueError:
        v = []
    return [t for t in TEAMS if t in v]


# #183 (v1.40.0): profile_name(headers) – navnet fra profilskifteren (X-CRM-Profile) – er fjernet. Identiteten kommer kun fra
# login-sessionen (app.Handler.profile_name); intet i serveren må læse et profilnavn fra browseren.


_bound = threading.local()


def bind(eid=None, name=''):
    """#183: forespørgslens medarbejder fra login-sessionen. Når navnet slås op (profile), findes præcis denne medarbejder ud
    fra id – aldrig en anden med samme navn, initialer eller alias. Kaldes af serveren ved starten af hver forespørgsel."""
    _bound.v = (int(eid), str(name or '').strip().casefold()) if eid is not None else None


def has_admin(c):
    return bool(c.execute('SELECT 1 FROM employees WHERE active=1 AND is_admin=1 LIMIT 1').fetchone())


def _legacy_profile(c, name):
    """{'id','name','teams','is_admin','team'} for en aktiv medarbejder med dette navn/initialer/alias, ellers None."""
    key = str(name or '').strip().casefold()
    if not key:
        return None
    for r in c.execute('SELECT id,display_name,initials,aliases,teams,is_admin,perms FROM employees WHERE active=1'):
        tokens = [r[1], r[2], *(json.loads(r[3] or '[]') if r[3] else [])]
        if any(str(t or '').strip().casefold() == key for t in tokens):
            teams = _teams(r[4])
            pref = c.execute("SELECT value FROM user_prefs WHERE employee_id=? AND key='team'", (r[0],)).fetchone()
            team = pref[0] if pref and pref[0] in teams else (teams[0] if teams else '')
            custom = r[6] is not None
            try:
                perms = clean_perms(json.loads(r[6])) if custom else team_defaults(teams)
            except ValueError:
                perms, custom = team_defaults(teams), False
            if r[5]:
                perms = {k: (EDIT if k in EDITABLE else VIEW) for k in FUNC_KEYS}   # administrator må alt
            return {'id': r[0], 'name': r[1], 'teams': teams, 'is_admin': bool(r[5]), 'team': team, 'perms': perms, 'custom_perms': custom}
    return None


def active(c):
    """Rettighederne er slået til, når der findes mindst én aktiv administrator. Før det (ny installation eller
    opdatering fra før v1.25.0) er programmet åbent som hidtil, og brugerfladen viser, at der mangler en administrator."""
    return has_admin(c)


def can(c, name, func, level=VIEW):
    if not active(c):
        return True
    p = profile(c, name)
    return bool(p) and _RANK[p['perms'].get(func, '')] >= _RANK[level]


def require(c, name, func, level=VIEW):
    if can(c, name, func, level):
        return True
    label = next((f[1] for f in FUNCTIONS if f[0] == func), func)
    p = profile(c, name)
    who = f'Profilen "{p["name"]}"' if p else 'Uden valgt profil'
    raise Forbidden(f'{who} har ikke adgang til at {"rette i" if level == EDIT else "se"} {label}. Administratoren kan give adgang under '
                    'Indstillinger → Brugere og adgang (testsimulering).')


def me(c, name):
    """Svar til brugerfladen: profil, valgt team, og om der mangler en administrator (opstart)."""
    p = profile(c, name)
    return {'profile': p, 'admin_missing': not has_admin(c), 'teams': [{'key': t, 'label': TEAM_LABELS[t]} for t in TEAMS],
            'functions': [{'key': f[0], 'label': f[1], 'editable': f[2], 'special': f[3]} for f in FUNCTIONS], 'simulation': True,
            'menu_hidden': get_menu(c, name)['hidden']}


def require_admin(c, name):
    """Kun administrator. Undtagelse: findes der ingen aktiv administrator (ny installation/opstart), må den første sættes."""
    p = profile(c, name)
    if p and p['is_admin']:
        return p
    if not has_admin(c):
        return p
    raise Forbidden('Kun en administrator må gøre dette. Vælg en administratorprofil (testsimulering).')


def require_team(c, name, team, action='gøre dette'):
    p = profile(c, name)
    if p and (p['is_admin'] or team in p['teams']):
        return p
    raise Forbidden(f'Kun {TEAM_LABELS.get(team, team)}-teamet må {action}. Den valgte profil er ikke i teamet (testsimulering).')


def set_team(c, name, team):
    """Teamskifter: husk seneste valg for en bruger i flere teams."""
    p = profile(c, name)
    if not p:
        raise Forbidden('Vælg en profil først.')
    if team not in p['teams']:
        raise ValueError('Profilen er ikke i det team')
    c.execute("INSERT INTO user_prefs(employee_id,key,value) VALUES(?, 'team', ?) ON CONFLICT(employee_id,key) DO UPDATE SET value=excluded.value",
              (p['id'], team))
    return team


# #158 (ejerens beslutning 28-10-2026): kolonnevalg pr. medarbejderprofil og visning – Fornyelsesoverblikket.
# #161 (28-10-2026): også Subscriptions (egen nøgle, eget udvalg). Serveren afgør profilen (aldrig et ID fra browseren).
# #165 (28-10-2026): også de fem kildevisninger PMC-ark, Cisco Service, Cisco Licenser, Cisco Subscriptions og
# Subscriptions-ark – hver sin nøgle. Ingen række = standardudvalget (også efter "Gendan standard").
VIEW_PREFS = {'renewal': 'cols.renewal', 'subs': 'cols.subs', 'pmc': 'cols.pmc', 'ccwr_service': 'cols.ccwr_service',
              'ccwr_license': 'cols.ccwr_license', 'ccwr_subscription': 'cols.ccwr_subscription', 'subsheet': 'cols.subsheet',
              'quote': 'cols.quote', 'qs': 'cols.qs'}   # #214: QS-listen under Fornyelsesoverblik
# #187 (ejerens beslutninger 31-10-2026): tilbudsgeneratorens linjetabel (arbejdslisten). Kun visning – ændrer aldrig
# kundetilbud, forhåndsvisning, PDF, Excel eller Navision. Nøglerne svarer til QCOLS i index.html; ✓ står fast og gemmes ikke.
# Et nyt felt tilføjes her og i QCOLS (slået fra som standard), så det automatisk kan vælges i kolonnelisten.
QUOTE_COLS = ('status', 'product', 'serial', 'instance', 'desc', 'ldos', 'address', 'city', 'qty', 'mm', 'level', 'start',
              'end', 'service', 'list', 'disc', 'dg', 'cost', 'sales')


def get_cols(c, name, view):
    """{'profile': navn eller '', 'saved': bool, 'cols': [...] eller None} for den valgte profil."""
    if view not in VIEW_PREFS:
        raise ValueError('Ukendt visning')
    p = profile(c, name)
    if not p:
        return {'profile': '', 'saved': False, 'cols': None}
    r = c.execute('SELECT value FROM user_prefs WHERE employee_id=? AND key=?', (p['id'], VIEW_PREFS[view])).fetchone()
    try:
        cols = json.loads(r[0]) if r else None
    except ValueError:
        cols = None
    ok = isinstance(cols, list) and all(isinstance(k, str) for k in cols)
    return {'profile': p['name'], 'saved': ok, 'cols': cols if ok else None}


def set_cols(c, name, view, cols, allowed, reset=False):
    """Gem (eller fjern ved reset) den valgte profils kolonnevalg. Kun kendte kolonnenøgler gemmes."""
    if view not in VIEW_PREFS:
        raise ValueError('Ukendt visning')
    p = profile(c, name)
    if not p:
        raise Forbidden('Vælg din profil først. Kolonnevalget gemmes på profilen.')
    if reset:
        c.execute('DELETE FROM user_prefs WHERE employee_id=? AND key=?', (p['id'], VIEW_PREFS[view]))
    else:
        # #174: grænsen følger visningens antal kolonner (Cisco-visningerne har alle CCW-R-kolonner), mindst 60 som før
        if not isinstance(cols, list) or len(cols) > max(60, len(allowed)):
            raise ValueError('Ugyldigt kolonnevalg')
        keep = list(dict.fromkeys(k for k in cols if isinstance(k, str) and k in allowed))
        c.execute('INSERT INTO user_prefs(employee_id,key,value) VALUES(?,?,?) ON CONFLICT(employee_id,key) DO UPDATE SET value=excluded.value',
                  (p['id'], VIEW_PREFS[view], json.dumps(keep)))
    return get_cols(c, name, view)


# #167 (ejerens beslutning 28-10-2026): Min menu – de menupunkter, profilen selv har valgt at skjule i venstremenuen. Kun et
# visningsvalg: giver og fjerner aldrig adgang, og administratorstatus tvinger intet frem igen. Nøglen er menupunktets
# adresse (+ tilbudstype for tilbudsskærmene) som i index.html. Indstillinger kan aldrig skjules. Serveren afgør profilen.
MENU_KEYS = ('homePanel', 'renewalPanel', 'pmcPanel', 'ciscoServicePanel', 'ciscoLicensePanel', 'qsPanel', 'subPanel', 'subSheetPanel',
             'ciscoSubPanel', 'eaPanel', 'customerPanel', 'createPanel@renewal', 'servicePanel@renewal', 'managePanel@renewal',
             'basketPanel', 'eaaPanel', 'createPanel@ea', 'servicePanel@ea', 'managePanel@ea',
             'hwcalcPanel')   # #291: Beregning HW Support
MENU_PREF = 'menu.hidden'


def get_menu(c, name):
    """{'profile': navn eller '', 'hidden': [...]} – uden profil eller gemt valg er intet skjult (standardmenuen)."""
    p = profile(c, name)
    if not p:
        return {'profile': '', 'hidden': []}
    r = c.execute('SELECT value FROM user_prefs WHERE employee_id=? AND key=?', (p['id'], MENU_PREF)).fetchone()
    try:
        hidden = json.loads(r[0]) if r else []
    except ValueError:
        hidden = []
    if not isinstance(hidden, list):
        hidden = []
    return {'profile': p['name'], 'hidden': [k for k in hidden if k in MENU_KEYS]}


def set_menu(c, name, hidden, reset=False):
    """Gem (eller fjern ved reset = Gendan standard) den valgte profils skjulte menupunkter. Kun kendte punkter gemmes."""
    p = profile(c, name)
    if not p:
        raise Forbidden('Vælg din profil først. Menuvalget gemmes på profilen.')
    if reset:
        c.execute('DELETE FROM user_prefs WHERE employee_id=? AND key=?', (p['id'], MENU_PREF))
    else:
        if not isinstance(hidden, list) or len(hidden) > 60:
            raise ValueError('Ugyldigt menuvalg')
        keep = list(dict.fromkeys(k for k in hidden if isinstance(k, str) and k in MENU_KEYS))
        c.execute('INSERT INTO user_prefs(employee_id,key,value) VALUES(?,?,?) ON CONFLICT(employee_id,key) DO UPDATE SET value=excluded.value',
                  (p['id'], MENU_PREF, json.dumps(keep)))
    return get_menu(c, name)


# #222 del 2 (ejerens beslutning 02-11-2026): Linjer pr. side – profilens valg pr. liste med sideskift (100 · 500 · 1.000 · Alle).
# Kun et visningsvalg: ændrer aldrig filtre, rettigheder, markeringer eller handlingers omfang. Ingen række = standard 100.
# Én nøgle pr. liste ('pagesize.<liste>'), så to lister aldrig overskriver hinandens valg. Serveren afgør profilen.
PAGE_LISTS = ('renewal', 'pmc', 'ccwr_service', 'ccwr_license', 'ccwr_subscription', 'kc_service', 'kc_license', 'kc_subscription',
              'subs', 'kc_subs', 'subsheet', 'qs', 'ea', 'kundekort',   # #295 A2: Kundekartotekets liste (afløser #230's Kundematch)
              'flere_ansvarlige')   # #235: Flere serviceansvarlige
PAGE_CHOICES = (100, 500, 1000, 'all')
PAGE_DEFAULT = 100


def get_pagesizes(c, name):
    """{'profile': navn eller '', 'sizes': {liste: 100|500|1000|'all'}} – kun gemte valg; resten følger standarden 100."""
    p = profile(c, name)
    if not p:
        return {'profile': '', 'sizes': {}, 'default': PAGE_DEFAULT}
    sizes = {}
    for k, v in c.execute("SELECT key,value FROM user_prefs WHERE employee_id=? AND key LIKE 'pagesize.%'", (p['id'],)):
        lst = k[len('pagesize.'):]
        try:
            val = json.loads(v)
        except ValueError:
            continue
        if lst in PAGE_LISTS and val in PAGE_CHOICES:
            sizes[lst] = val
    return {'profile': p['name'], 'sizes': sizes, 'default': PAGE_DEFAULT}


def set_pagesize(c, name, lst, size):
    """Gem profilens Linjer pr. side for én liste. Standardvalget (100) fjerner den gemte række."""
    if lst not in PAGE_LISTS:
        raise ValueError('Ukendt liste')
    if size not in PAGE_CHOICES:
        raise ValueError('Ugyldigt antal linjer pr. side')
    p = profile(c, name)
    if not p:
        raise Forbidden('Vælg din profil først. Linjer pr. side gemmes på profilen.')
    if size == PAGE_DEFAULT:
        c.execute('DELETE FROM user_prefs WHERE employee_id=? AND key=?', (p['id'], 'pagesize.' + lst))
    else:
        c.execute('INSERT INTO user_prefs(employee_id,key,value) VALUES(?,?,?) ON CONFLICT(employee_id,key) DO UPDATE SET value=excluded.value',
                  (p['id'], 'pagesize.' + lst, json.dumps(size)))
    return get_pagesizes(c, name)


# #186 (ejerens beslutninger 31-10-2026, designspec forslag A): personligt layout på Min side – rækkefølge og skjulte kort
# pr. profil og side (Min uge = 'home', EA – Min side = 'ea'). Kun et visningsvalg: rører aldrig tal, regler eller adgang.
# Kort uden adgang findes hverken i svaret eller tæller med; deres gemte plads bevares, så de kommer tilbage på samme sted.
# Et kort, der ikke står i den gemte rækkefølge (et nyt kort), lægges nederst og synligt med mærket "Nyt" (14 dage).
# Uden gemt layout (eller efter Gendan standard) gælder standardrækkefølgen. Serveren afgør profilen.
# (nøgle, navn, bredde, funktioner – adgang til mindst én; tom = alle med adgang til Min side). Rækkefølgen = standard.
LAYOUT_CARDS = {
    'home': (('tasks', 'Dine opgaver', 'full', ('renewal', 'subs')),
             ('period', 'Status i kvartalet', 'full', ('renewal',)),
             # #222 del 4 (designspec AFL-I222-2 afsnit 7): tre nye halve kort lige efter "Status i kvartalet"
             ('progress', 'Kvartalets fremdrift', 'half', ('renewal',)),
             # #244 (designspec afsnit 2, review AFL-250-2): fuld bredde umiddelbart efter Kvartalets fremdrift
             ('noowner', 'Uden serviceansvarlig', 'full', ('renewal', 'subs')),
             ('missing', 'Hvad mangler jeg?', 'half', ('renewal', 'subs')),
             # Fuld bredde, indtil kurven (kort 4) findes – ellers står kortet alene og forskyder parrene af halve kort herunder.
             # Ejerens beslutning 03-11-2026 (review AFL-226-2): afvigelsen fra skitsens halve kort er godkendt, indtil kurven findes.
             ('topcust', 'Mine største åbne kunder', 'full', ('renewal', 'subs')),
             # #329 (designspec godkendt 24-11-2026): fuld bredde lige efter "Mine største åbne kunder"
             ('pricerise', 'Cisco-prisstigning', 'full', ('renewal',)),
             ('act_r', 'Kunder at tage fat i · Fornyelser', 'half', ('renewal',)),
             ('act_s', 'Kunder at tage fat i · Subscriptions', 'half', ('subs',)),
             ('quotes', 'Tilbud der afventer kunden', 'full', ('quotes_renewal', 'quotes_ea')),
             ('forecast', 'Prognose', 'half', ('renewal',)),
             ('targets', 'Kvartalsmål', 'half', ('renewal',)),
             ('fun', 'Konkurrence og dagens joke', 'full', ()),
             # #227: valgfrit kort uden data – skjult som standard (LAYOUT_HIDDEN)
             ('friday', 'Snart fredag', 'half', ())),
    'ea': (('ea_quotes', 'EA-tilbud', 'half', ('quotes_ea',)),
           ('ea_finder', 'EA Opportunity Finder – udsnit', 'half', ('ea_finder',)),
           ('ea_joke', 'Dagens joke', 'full', ()),
           ('ea_friday', 'Snart fredag', 'half', ())),
}
# #227 (ejerens beslutninger 03-11-2026): kort, der er skjult som standard hos alle profiler – både uden gemt layout og hos
# profiler med et gemt layout, hvor kortet endnu ikke står. De slås til under Tilpas siden → Skjulte kort → Vis og får hverken
# mærket "Nyt" eller besked øverst (bevidst undtagelse fra reglen om nye kort). Gendan standard skjuler dem igen.
LAYOUT_HIDDEN = {'home': ('friday',), 'ea': ('ea_friday',)}
# Kort med fast plads: kan skjules, men ikke flyttes (Ugens postmand i sidehovedet – kun Min uge).
LAYOUT_FIXED = {'home': (('postman', 'Ugens postmand'),), 'ea': ()}
LAYOUT_PAGE_NAMES = {'home': 'Min uge', 'ea': 'EA – Min side'}
LAYOUT_NEW_DAYS = 14


def _layout_page(page):
    if page not in LAYOUT_CARDS:
        raise ValueError('Ukendt side')
    return page


def _layout_allowed(c, name, page):
    """Kortnøgler (flytbare + faste), profilen har adgang til, i standardrækkefølge."""
    ok = lambda funcs: not funcs or any(can(c, name, f) for f in funcs)
    return [k for k, _l, _w, funcs in LAYOUT_CARDS[page] if ok(funcs)], [k for k, _l in LAYOUT_FIXED[page]]


def _layout_stored(c, emp_id, page):
    r = c.execute('SELECT value FROM user_prefs WHERE employee_id=? AND key=?', (emp_id, 'layout.' + page)).fetchone()
    try:
        v = json.loads(r[0]) if r else None
    except ValueError:
        v = None
    if not isinstance(v, dict) or not isinstance(v.get('order'), list):
        return None
    known = {k for k, *_x in LAYOUT_CARDS[page]}
    fixed = {k for k, _l in LAYOUT_FIXED[page]}
    order = list(dict.fromkeys(k for k in v['order'] if isinstance(k, str) and k in known))
    hidden = [k for k in (v.get('hidden') or []) if isinstance(k, str) and (k in known or k in fixed)]
    since = v.get('new_since') if isinstance(v.get('new_since'), dict) else {}
    since = {k: d for k, d in since.items() if k in known and isinstance(d, str) and len(d) == 10}
    return {'order': order, 'hidden': list(dict.fromkeys(hidden)), 'new_since': since}


def _today(today=None):
    import datetime as _dt
    import os as _os
    if today:
        return today
    t = _os.environ.get('CRM_TEST_TODAY', '')   # kun til test (som behandlingsfristen #64)
    try:
        return _dt.date.fromisoformat(t) if t else _dt.date.today()
    except ValueError:
        return _dt.date.today()


def get_layout(c, name, page, today=None):
    """{'profile','page','saved','cards':[{key,label,width}],'fixed':[{key,label}],'order','hidden','new','notice','default'}.
    order = de flytbare kort, profilen har adgang til, i profilens rækkefølge (nye kort nederst). new = kort med mærket "Nyt";
    notice = nye kort, hvis besked ikke er vist endnu (vises én gang). default_hidden = kort, der er skjult i standarden (#227)."""
    import datetime as _dt
    _layout_page(page)
    allowed, fixed = _layout_allowed(c, name, page)
    labels = {k: (lbl, w) for k, lbl, w, _f in LAYOUT_CARDS[page]}
    out = {'page': page, 'page_name': LAYOUT_PAGE_NAMES[page], 'profile': '', 'saved': False,
           'cards': [{'key': k, 'label': labels[k][0], 'width': labels[k][1]} for k in allowed],
           'fixed': [{'key': k, 'label': lbl} for k, lbl in LAYOUT_FIXED[page]],
           'default': list(allowed), 'order': list(allowed), 'hidden': [], 'new': [], 'notice': []}
    off = [k for k in LAYOUT_HIDDEN[page] if k in allowed]   # #227: skjult som standard
    out['default_hidden'] = list(off)
    out['hidden'] = list(off)
    p = profile(c, name)
    if not p:
        return out
    out['profile'] = p['name']
    st = _layout_stored(c, p['id'], page)
    if not st:
        return out
    t = _today(today)
    order = [k for k in st['order'] if k in allowed]
    fresh = [k for k in allowed if k not in st['order']]
    quiet = [k for k in fresh if k in off]   # #227: et nyt kort, der er skjult som standard – skjult, uden "Nyt" og uden besked
    new = []
    for k in fresh:
        if k in quiet:
            continue
        d = st['new_since'].get(k)
        try:
            age = (t - _dt.date.fromisoformat(d)).days if d else 0
        except ValueError:
            age = 0
        if age < LAYOUT_NEW_DAYS:
            new.append(k)
    out.update(saved=True, order=order + fresh, hidden=list(dict.fromkeys([k for k in st['hidden'] if k in allowed or k in fixed] + quiet)),
               new=new, notice=[k for k in fresh if k not in st['new_since'] and k not in quiet])
    return out


def _layout_write(c, emp_id, page, order, hidden, since):
    c.execute('INSERT INTO user_prefs(employee_id,key,value) VALUES(?,?,?) ON CONFLICT(employee_id,key) DO UPDATE SET value=excluded.value',
              (emp_id, 'layout.' + page, json.dumps({'order': order, 'hidden': hidden, 'new_since': since})))


def set_layout(c, name, page, order, hidden, reset=False):
    """Gem profilens layout (Færdig). Kun kendte kort med adgang tages fra browseren; kort uden adgang beholder deres gemte
    plads og skjult-markering. Svarer layoutet til standarden (Gendan standard + Færdig), fjernes det gemte valg."""
    _layout_page(page)
    p = profile(c, name)
    if not p:
        raise Forbidden('Vælg din profil først. Layoutet gemmes på profilen.')
    if reset:
        c.execute('DELETE FROM user_prefs WHERE employee_id=? AND key=?', (p['id'], 'layout.' + page))
        return get_layout(c, name, page)
    if not isinstance(order, list) or not isinstance(hidden, list) or len(order) > 50 or len(hidden) > 50:
        raise ValueError('Ugyldigt layout')
    allowed, fixed = _layout_allowed(c, name, page)
    new_order = list(dict.fromkeys(k for k in order if isinstance(k, str) and k in allowed))
    new_order += [k for k in allowed if k not in new_order]   # et kort med adgang, som browseren ikke sendte, står nederst
    new_hidden = [k for k in dict.fromkeys(hidden) if isinstance(k, str) and (k in allowed or k in fixed)]
    st = _layout_stored(c, p['id'], page) or {'order': [], 'hidden': [], 'new_since': {}}
    # kort uden adgang: samme plads efter det nærmeste kort foran dem i den gamle rækkefølge
    prev = None
    for k in st['order']:
        if k not in allowed:
            new_order.insert(new_order.index(prev) + 1 if prev in new_order else 0, k)
        prev = k
    new_hidden += [k for k in st['hidden'] if k not in allowed and k not in fixed and k not in new_hidden]
    since = {k: d for k, d in st['new_since'].items() if k not in new_order}
    # = standard: HELE rækkefølgen (også kort uden adgang med en bevaret plads) står som standard, og intet er skjult.
    # Review AFL-197-2 (P2): et kort uden adgang med en personlig plads må ikke miste den, fordi de synlige står som standard.
    default = [k for k, *_x in LAYOUT_CARDS[page] if k in new_order]
    # #227: standarden har kortene i LAYOUT_HIDDEN skjult
    if new_order == default and set(new_hidden) == {k for k in LAYOUT_HIDDEN[page] if k in new_order}:
        c.execute('DELETE FROM user_prefs WHERE employee_id=? AND key=?', (p['id'], 'layout.' + page))
    else:
        _layout_write(c, p['id'], page, new_order, new_hidden, since)
    return get_layout(c, name, page)


def note_new_cards(c, name, page, today=None):
    """Beskeden om nye kort er vist: husk datoen (mærket "Nyt" forsvinder efter 14 dage). Ændrer ikke rækkefølgen."""
    _layout_page(page)
    p = profile(c, name)
    if not p:
        raise Forbidden('Vælg din profil først. Layoutet gemmes på profilen.')
    st = _layout_stored(c, p['id'], page)
    lay = get_layout(c, name, page, today)
    if st and lay['notice']:
        since = dict(st['new_since'])
        for k in lay['notice']:
            since[k] = _today(today).isoformat()
        _layout_write(c, p['id'], page, st['order'], st['hidden'], since)
    return get_layout(c, name, page, today)


def _legacy_set_access(c, actor_name, employee_id, teams, is_admin, perms=None, reset=False):
    """Administrator sætter teams og administratorret for én medarbejder. Den sidste aktive administrator kan ikke
    fjernes. Køres i én skrivetransaktion, så to samtidige ændringer ikke kan fjerne den sidste administrator."""
    teams = [t for t in TEAMS if t in (teams or [])]
    c.execute('BEGIN IMMEDIATE') if not c.in_transaction else None
    require_admin(c, actor_name)
    row = c.execute('SELECT id,active,is_admin FROM employees WHERE id=?', (int(employee_id),)).fetchone()
    if not row:
        raise ValueError('Medarbejder findes ikke')
    if row[2] and not is_admin:
        others = c.execute('SELECT COUNT(*) FROM employees WHERE active=1 AND is_admin=1 AND id<>?', (row[0],)).fetchone()[0]
        if row[1] and not others:
            raise ValueError('Den sidste aktive administrator kan ikke fjernes. Gør en anden til administrator først.')
    stored = None if (reset or perms is None) else json.dumps(clean_perms(perms))
    if perms is None and not reset:   # kun teams/administrator ændret: behold eventuelle tilpassede flueben
        stored = c.execute('SELECT perms FROM employees WHERE id=?', (row[0],)).fetchone()[0]
    c.execute('UPDATE employees SET teams=?,is_admin=?,perms=? WHERE id=?', (json.dumps(teams), int(bool(is_admin)), stored, row[0]))
    return {'id': row[0], 'teams': teams, 'is_admin': bool(is_admin)}


def _legacy_access_list(c):
    """Til Brugeradministration: alle medarbejdere med teams, administrator og flueben."""
    out = []
    for r in c.execute('SELECT id,display_name,initials,active,teams,is_admin,perms FROM employees ORDER BY display_name COLLATE NOCASE'):
        teams = _teams(r[4])
        try:
            perms = clean_perms(json.loads(r[6])) if r[6] is not None else team_defaults(teams)
        except ValueError:
            perms = team_defaults(teams)
        out.append({'id': r[0], 'name': r[1], 'initials': r[2], 'active': bool(r[3]), 'teams': teams, 'is_admin': bool(r[5]),
                    'perms': perms, 'custom_perms': r[6] is not None})
    return {'users': out, 'functions': [{'key': f[0], 'label': f[1], 'editable': f[2], 'special': f[3]} for f in FUNCTIONS],
            'team_defaults': TEAM_DEFAULTS, 'teams': [{'key': t, 'label': TEAM_LABELS[t]} for t in TEAMS], 'active': has_admin(c)}


def guard_deactivate(c, employee_id):
    """Kaldes, før en medarbejder deaktiveres: den sidste aktive administrator kan ikke deaktiveres."""
    row = c.execute('SELECT active,is_admin FROM employees WHERE id=?', (int(employee_id),)).fetchone()
    if row and row[0] and row[1]:
        others = c.execute('SELECT COUNT(*) FROM employees WHERE active=1 AND is_admin=1 AND id<>?', (int(employee_id),)).fetchone()[0]
        if not others:
            raise ValueError('Den sidste aktive administrator kan ikke deaktiveres. Gør en anden til administrator først.')


def home_allow(c, name):
    """Min side (v1.25.0): None, når rettighederne ikke er slået til; ellers de funktioner, profilen må se.
    Uden "Min side" afvises siden."""
    if not active(c):
        return None
    p = profile(c, name)
    if not p or not p['perms'].get('home'):
        require(c, name, 'home', VIEW)
    return set(p['perms'])


# =====================================================================================================================
# v1.36.0 (#55, ejerens beslutninger 23-10-2026): teams, roller, medlemskaber og personlige undtagelser.
#
# * Team = tilhørsforhold. Medlemskab giver INGEN adgang i sig selv.
# * Rolle = genbrugelig pakke af rettigheder ({funktion: view/edit}). Startroller = de hidtidige forvalg (TEAM_DEFAULTS).
# * Undtagelse = én funktion for én bruger (edit/view/none) med en påkrævet årsag. Vinder over rollerne (giver og fjerner).
# * Effektiv adgang: administrator -> alt; ellers højeste niveau fra brugerens roller; derefter undtagelser; "rette" kun
#   hvor funktionen kan rettes. Beregnes KUN her (effective/_compute).
# * Flytning (migration) pr. medarbejder: medlemskab = nuværende teams, roller = medarbejderrollen for hvert team,
#   undtagelser = forskellen mellem de tilpassede flueben og rollerne. Før noget gemmes, kontrolleres det for hver
#   medarbejder, at den effektive adgang er præcis den samme (med og uden administratorret) – ellers rulles alt tilbage.
#   En medarbejder, der endnu ikke er flyttet (fx oprettet efter opstart), følger de gamle regler uændret.
# * Tilbagevej: efter hver gemning skrives den effektive adgang også i de gamle kolonner employees.teams/perms (den gamle
#   model kan udtrykke enhver effektiv adgang nøjagtigt som tilpassede flueben). En ældre version læser derfor adgangen,
#   som den var ved seneste gemning. Nye teams uden moduler og rollestrukturen kendes ikke af ældre versioner.
# =====================================================================================================================
import datetime

NONE = 'none'
LEVELS = (EDIT, VIEW, NONE)
MODEL_KEY, REV_KEY, REPORT_KEY, ERROR_KEY = 'access_model', 'access_rev', 'access_migration_report', 'access_migration_error'
# Gennemgang AFL-92-4 (P1 nr. 2): sat, når afstemningen med en ældre version fejlede ved opstart. Så længe den står, følger ALLE
# medarbejdere de gamle kolonner (den ældre versions gyldige adgang), og adgang kan ikke ændres – intet skrives tilbage.
RECONCILE_FAIL_KEY = 'access_reconcile_failed'
RECONCILE_BLOCKED = ('Adgangen kunne ikke afstemmes med en ældre version af programmet ved opstart. Indtil det lykkes, gælder '
                     'adgangen fra den ældre version, og rettigheder kan ikke ændres. Genstart programmet. Intet er ændret.')
MODULE_TEAMS = TEAMS   # teams med egne visninger i programmet (teamskifter og forside)
TEAM_COLORS = {'renewal': '#2e7d5b', 'ea': '#3b6ea8'}
BUILTIN_ROLES = (   # (nøgle, navn, team, teamansvarlig)
    ('renewal_member', 'Renewal-medarbejder', 'renewal', 0),
    ('ea_member', 'EA-medarbejder', 'ea', 0),
    ('renewal_lead', 'Teamansvarlig – Renewal', 'renewal', 1),
    ('ea_lead', 'Teamansvarlig – EA', 'ea', 1),
)
MIGRATION_REASON = 'Overført fra tilpassede flueben ved v1.36.0'
OLD_PAGE_REASON = 'Sat med flueben i Brugeradministration'
REASON_MAX, LABEL_MAX, MAX_OPS = 300, 80, 500
# Vises i adgangsmatrixen – kan IKKE tildeles i første udgave (ejerens beslutning 4) og håndhæves med den nuværende regel.
NOT_ASSIGNABLE = (
    {'key': 'import', 'label': 'Importere', 'rule': 'Kun administrator'},
    {'key': 'export', 'label': 'Eksportere', 'rule': 'Følger "se" på funktionen'},
    {'key': 'delete', 'label': 'Slette', 'rule': 'Tilbud: ansvarlig og administrator; endelig sletning kun administrator'},
    {'key': 'admin', 'label': 'Administration', 'rule': 'Kun administrator (brugere, teams, roller og indstillinger)'},
)
NOT_ENFORCED_NOTE = ('"Se" kontrolleres på serveren på Min side og ved handlinger, der ændrer data. Mange lister og søgninger '
                     'skjules kun i menuen og kontrolleres endnu ikke af serveren (#27).')


class Stale(Exception):
    """Redigeringsgrundlaget er forældet – en anden har gemt imens (svar 409). Intet er ændret."""
    def __init__(self, msg, **data):
        super().__init__(msg)
        self.data = data


def _now():
    return datetime.datetime.now().isoformat(timespec='seconds')


def _has_table(c, name):
    return bool(c.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (name,)).fetchone())


def _get(c, key, default=''):
    if not _has_table(c, 'app_settings'):
        return default
    r = c.execute('SELECT value FROM app_settings WHERE key=?', (key,)).fetchone()
    return r[0] if r else default


def _put(c, key, value):
    c.execute('INSERT INTO app_settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value', (key, str(value)))


def setup(c):
    _legacy_setup(c)
    c.execute('CREATE TABLE IF NOT EXISTS app_settings (key TEXT PRIMARY KEY, value TEXT NOT NULL)')
    c.execute("CREATE TABLE IF NOT EXISTS access_teams (key TEXT PRIMARY KEY, label TEXT NOT NULL, color TEXT NOT NULL DEFAULT '', "
              "sort INTEGER NOT NULL DEFAULT 100, has_module INTEGER NOT NULL DEFAULT 0, active INTEGER NOT NULL DEFAULT 1, "
              "created_at TEXT NOT NULL DEFAULT '', created_by TEXT NOT NULL DEFAULT '')")
    c.execute("CREATE TABLE IF NOT EXISTS access_roles (id INTEGER PRIMARY KEY, key TEXT NOT NULL UNIQUE, label TEXT NOT NULL, "
              "team_key TEXT NOT NULL DEFAULT '', perms TEXT NOT NULL DEFAULT '{}', is_lead INTEGER NOT NULL DEFAULT 0, "
              "builtin INTEGER NOT NULL DEFAULT 0, archived INTEGER NOT NULL DEFAULT 0, created_at TEXT NOT NULL DEFAULT '', "
              "created_by TEXT NOT NULL DEFAULT '', updated_at TEXT NOT NULL DEFAULT '', updated_by TEXT NOT NULL DEFAULT '')")
    for t, col in (('access_members', 'team_key TEXT NOT NULL'), ('access_user_roles', 'role_id INTEGER NOT NULL')):
        c.execute(f"CREATE TABLE IF NOT EXISTS {t} (id INTEGER PRIMARY KEY, employee_id INTEGER NOT NULL, {col}, "
                  "added_at TEXT NOT NULL DEFAULT '', added_by TEXT NOT NULL DEFAULT '', removed_at TEXT NOT NULL DEFAULT '', "
                  "removed_by TEXT NOT NULL DEFAULT '', reason TEXT NOT NULL DEFAULT '')")
        c.execute(f'CREATE INDEX IF NOT EXISTS {t}_emp ON {t}(employee_id)')
    c.execute("CREATE TABLE IF NOT EXISTS access_exceptions (id INTEGER PRIMARY KEY, employee_id INTEGER NOT NULL, func TEXT NOT NULL, "
              "level TEXT NOT NULL, reason TEXT NOT NULL, created_at TEXT NOT NULL DEFAULT '', created_by TEXT NOT NULL DEFAULT '', "
              "removed_at TEXT NOT NULL DEFAULT '', removed_by TEXT NOT NULL DEFAULT '')")
    c.execute('CREATE INDEX IF NOT EXISTS access_exceptions_emp ON access_exceptions(employee_id)')
    # Hvilke medarbejdere der er flyttet til den nye model (resten følger de gamle regler uændret)
    c.execute("CREATE TABLE IF NOT EXISTS access_users (employee_id INTEGER PRIMARY KEY, migrated_at TEXT NOT NULL, source TEXT NOT NULL DEFAULT '')")
    for t in ('access_members', 'access_user_roles', 'access_exceptions', 'access_users'):
        c.execute(f"CREATE TRIGGER IF NOT EXISTS {t}_no_delete BEFORE DELETE ON {t} BEGIN SELECT RAISE(ABORT,'Adgangshistorik kan ikke slettes'); END")
    # Gennemgang AFL-92-4 (P1 nr. 1): afstemningen med en ældre version sker KUN her ved opstart – aldrig midt i en ændringsliste
    reconcile(c)
    migrate(c)


def reconcile_failed(c):
    return bool(_has_table(c, 'app_settings') and _get(c, RECONCILE_FAIL_KEY))


def _guard_writable(c):
    if reconcile_failed(c):
        raise ValueError(RECONCILE_BLOCKED)


def reconcile(c, actor='system'):
    """Opstart: afstem flyttede medarbejdere med ændringer fra en ældre version (se _reconcile_legacy). Alt eller intet.
    Fejler den (også i logningen), rulles den tilbage, og RECONCILE_FAIL_KEY sættes: så gælder de gamle kolonner for alle
    (effective), og ændringer afvises (_guard_writable), indtil en senere opstart lykkes. En ældre versions tilbagekaldte
    adgang kan derfor aldrig komme igen ad den vej."""
    if not _has_table(c, 'employees') or _get(c, MODEL_KEY) != '2':
        return {'reconciled': []}
    c.execute('SAVEPOINT access_reconcile')
    try:
        done = _reconcile_legacy(c, actor)
    except Exception as e:
        c.execute('ROLLBACK TO access_reconcile')
        c.execute('RELEASE access_reconcile')
        msg = f'{_now()}: Afstemning med en ældre version fejlede – adgangen fra den ældre version gælder indtil videre: {e}'[:500]
        _put(c, RECONCILE_FAIL_KEY, msg)
        _put(c, ERROR_KEY, msg)
        return {'reconciled': [], 'error': str(e)}
    c.execute("DELETE FROM app_settings WHERE key=?", (RECONCILE_FAIL_KEY,))
    c.execute('RELEASE access_reconcile')
    return {'reconciled': done}


# --------------------------------------------------------------------------------------------------- opslag
def _role_map(c):
    out = {}
    for r in c.execute('SELECT id,key,label,team_key,perms,is_lead,builtin,archived FROM access_roles'):
        try:
            perms = clean_perms(json.loads(r[4] or '{}'))
        except ValueError:
            perms = {}
        out[r[0]] = {'id': r[0], 'key': r[1], 'label': r[2], 'team': r[3], 'perms': perms, 'is_lead': bool(r[5]),
                     'builtin': bool(r[6]), 'archived': bool(r[7])}
    return out


def _team_map(c):
    return {r[0]: {'key': r[0], 'label': r[1], 'color': r[2], 'sort': r[3], 'has_module': bool(r[4]), 'active': bool(r[5])}
            for r in c.execute('SELECT key,label,color,sort,has_module,active FROM access_teams ORDER BY sort,label')}


def _migrated(c, eid):
    return bool(c.execute('SELECT 1 FROM access_users WHERE employee_id=?', (int(eid),)).fetchone())


def _state(c, eid):
    """Medlemskaber, roller og undtagelser for en flyttet medarbejder (kun aktive)."""
    members = [r[0] for r in c.execute("SELECT team_key FROM access_members WHERE employee_id=? AND removed_at='' ORDER BY id", (eid,))]
    roles = [r[0] for r in c.execute("SELECT role_id FROM access_user_roles WHERE employee_id=? AND removed_at='' ORDER BY id", (eid,))]
    exc = {r[0]: {'level': r[1], 'reason': r[2], 'at': r[3], 'by': r[4]} for r in
           c.execute("SELECT func,level,reason,created_at,created_by FROM access_exceptions WHERE employee_id=? AND removed_at='' ORDER BY id", (eid,))}
    return {'teams': members, 'roles': roles, 'exceptions': exc}


def _compute(role_list, exceptions):
    """Effektiv adgang (uden administratorret) og forklaring pr. funktion. role_list: [{'label','perms'}]."""
    perms, explain = {}, {}
    for f in FUNC_KEYS:
        best, srcs = '', []
        for r in role_list:
            lv = r['perms'].get(f, '')
            if _RANK[lv] > _RANK[best]:
                best, srcs = lv, [r['label']]
            elif lv and lv == best:
                srcs.append(r['label'])
        level, info = best, {'roles': srcs, 'role_level': best, 'source': 'role' if best else 'none'}
        e = exceptions.get(f)
        if e:
            level = '' if e['level'] == NONE else e['level']
            info.update(source='exception', reason=e['reason'], exception=e['level'])
        if level == EDIT and f not in EDITABLE:
            level = VIEW
        if level:
            perms[f] = level
        explain[f] = dict(info, level=level or NONE)
    return perms, explain


def _legacy_nonadmin(teams_raw, perms_raw):
    """Den gamle models effektive adgang uden administratorret: (perms, status) – status 'default'/'custom'/'invalid'."""
    teams = _teams(teams_raw)
    if perms_raw is None:
        return team_defaults(teams), 'default'
    try:
        return clean_perms(json.loads(perms_raw)), 'custom'
    except (ValueError, TypeError, AttributeError):
        return team_defaults(teams), 'invalid'


def effective(c, eid, roles=None, model=False):
    """{'perms','explain','is_admin','migrated', ...} for én medarbejder. perms er UDEN administratorret (administratoren må
    alt – det lægges på i profile()). model=True: altid den nye models beregning for en flyttet medarbejder (bruges af
    afstemning, flytning og tilbagevej) – ellers gælder de gamle kolonner, mens en afstemning mangler (reserve)."""
    row = c.execute('SELECT id,teams,is_admin,perms FROM employees WHERE id=?', (int(eid),)).fetchone()
    if not row:
        return None
    if not _migrated(c, eid) or (not model and reconcile_failed(c)):
        perms, status = _legacy_nonadmin(row[1], row[3])
        return {'perms': perms, 'explain': {f: {'level': perms.get(f, NONE), 'source': 'legacy', 'roles': []} for f in FUNC_KEYS},
                'is_admin': bool(row[2]), 'migrated': False, 'teams': _teams(row[1]), 'roles': [], 'exceptions': {}, 'legacy_status': status}
    roles = roles if roles is not None else _role_map(c)
    st = _state(c, eid)
    rl = [roles[r] for r in st['roles'] if r in roles and not roles[r]['archived']]
    perms, explain = _compute(rl, st['exceptions'])
    return {'perms': perms, 'explain': explain, 'is_admin': bool(row[2]), 'migrated': True, 'teams': st['teams'],
            'roles': [r['id'] for r in rl], 'exceptions': st['exceptions']}


# --------------------------------------------------------------------------------------------------- flytning
def _member_role(roles, team, lead=False):
    return next((r['id'] for r in roles.values() if r['team'] == team and r['is_lead'] == lead and r['builtin'] and not r['archived']), None)


def _diff_exceptions(target, role_perms):
    """Undtagelser, der får rollernes adgang til at blive præcis target."""
    out = {}
    for f in FUNC_KEYS:
        want, got = target.get(f, ''), role_perms.get(f, '')
        if want != got:
            out[f] = want or NONE
    return out


def migrate(c, actor='system'):
    """Flyt medarbejdere, der endnu ikke er flyttet. Idempotent. Kontrol før gem; ved forskel rulles alt tilbage."""
    if not _has_table(c, 'employees'):
        return {'migrated': 0}
    pending = [r for r in c.execute('SELECT id,teams,is_admin,perms,active FROM employees WHERE id NOT IN (SELECT employee_id FROM access_users) ORDER BY id')]
    first = _get(c, MODEL_KEY) != '2'
    if reconcile_failed(c):   # ingen flytning, mens afstemningen mangler – nye medarbejdere følger de gamle regler som alle andre
        return {'migrated': 0, 'error': RECONCILE_BLOCKED}
    stamp = _now()
    c.execute('SAVEPOINT access_migration')
    try:
        for i, (key, label) in enumerate((('renewal', 'Renewal'), ('ea', 'EA'))):
            c.execute('INSERT OR IGNORE INTO access_teams(key,label,color,sort,has_module,active,created_at,created_by) VALUES(?,?,?,?,1,1,?,?)',
                      (key, label, TEAM_COLORS[key], 10 * (i + 1), stamp, actor))
        for key, label, team, lead in BUILTIN_ROLES:
            c.execute('INSERT OR IGNORE INTO access_roles(key,label,team_key,perms,is_lead,builtin,created_at,created_by) VALUES(?,?,?,?,?,1,?,?)',
                      (key, label, team, json.dumps(TEAM_DEFAULTS[team], sort_keys=True), lead, stamp, actor))
        roles = _role_map(c)
        report, bad = [], []
        for eid, teams_raw, is_admin, perms_raw, act in pending:
            teams = _teams(teams_raw)
            target, status = _legacy_nonadmin(teams_raw, perms_raw)
            try:
                raw_list = json.loads(teams_raw or '[]')
                unknown = [str(t) for t in raw_list if t not in TEAMS] if isinstance(raw_list, list) else ['(ulæselig)']
            except ValueError:
                unknown = ['(ulæselig)']
            # Gennemgang AFL-92-2 (P2): undtagelserne beregnes mod de roller, der FAKTISK tildeles (databasens indhold –
            # kan være rettet af administratoren). Mangler eller er en standardrolle arkiveret, gives ingen rolle, og
            # undtagelserne dækker hele adgangen (ingen blokering).
            role_ids = [rid for rid in (_member_role(roles, t) for t in teams) if rid]
            role_perms, _ = _compute([roles[r] for r in role_ids], {})
            exc = _diff_exceptions(target, role_perms)
            c.execute('INSERT INTO access_users(employee_id,migrated_at,source) VALUES(?,?,?)', (eid, stamp, 'v1.36.0'))
            for t in teams:
                c.execute('INSERT INTO access_members(employee_id,team_key,added_at,added_by,reason) VALUES(?,?,?,?,?)', (eid, t, stamp, actor, 'Overført'))
            for rid in role_ids:
                c.execute('INSERT INTO access_user_roles(employee_id,role_id,added_at,added_by,reason) VALUES(?,?,?,?,?)', (eid, rid, stamp, actor, 'Overført'))
            for f, lv in exc.items():
                c.execute('INSERT INTO access_exceptions(employee_id,func,level,reason,created_at,created_by) VALUES(?,?,?,?,?,?)',
                          (eid, f, lv, MIGRATION_REASON, stamp, actor))
            # Kontrol før gem: præcis samme effektive adgang (uden administratorret – med administratorret er den altid "alt")
            new = effective(c, eid, roles, model=True)
            if new['perms'] != target or new['is_admin'] != bool(is_admin):
                bad.append(eid)
            kinds = []
            if status == 'custom':
                kinds.append('custom' if exc else 'custom_equal')
            if status == 'invalid':
                kinds.append('invalid')
            if not teams:
                kinds.append('no_team')
            if is_admin:
                kinds.append('admin')
            if unknown:
                kinds.append('unknown_team')
            if kinds:
                report.append({'employee_id': eid, 'active': bool(act), 'kinds': kinds, 'teams': teams, 'unknown_teams': unknown,
                               'exceptions': exc, 'role_perms': role_perms, 'target': target})
        if bad:
            raise RuntimeError('Kontrollen af den effektive adgang fejlede for medarbejder-ID ' + ', '.join(map(str, bad)))
        if not pending and not first:
            if _get(c, ERROR_KEY):
                c.execute("DELETE FROM app_settings WHERE key=?", (ERROR_KEY,))
            c.execute('RELEASE access_migration')
            return {'migrated': 0}
        old = json.loads(_get(c, REPORT_KEY) or '{}') if not first else {}
        rep = {'migrated_at': old.get('migrated_at', stamp), 'runs': (old.get('runs') or []) + [{'at': stamp, 'migrated': len(pending)}],
               'items': (old.get('items') or []) + report}
        _put(c, REPORT_KEY, json.dumps(rep, ensure_ascii=False))
        _put(c, MODEL_KEY, '2')
        if not _get(c, REV_KEY):
            _put(c, REV_KEY, '1')
        c.execute("DELETE FROM app_settings WHERE key=?", (ERROR_KEY,))
        if pending and _has_table(c, 'activity_log'):
            import activity
            activity.log(c, 'access_migrated', 'user', '', customer='', details={
                'medarbejdere': len(pending), 'undtagelser': sum(len(r['exceptions']) for r in report),
                'afvigelser': len(report)}, source='system', actor='', actor_kind='system')
        c.execute('RELEASE access_migration')
        return {'migrated': len(pending), 'report': report}
    except Exception as e:
        c.execute('ROLLBACK TO access_migration')
        c.execute('RELEASE access_migration')
        _put(c, ERROR_KEY, f'{_now()}: {e}'[:500])
        return {'migrated': 0, 'error': str(e)}


RECONCILE_REASON = 'Ændret i en ældre version af programmet (nedgradering) – afstemt ved opstart'


def _reconcile_legacy(c, actor='system'):
    """Gennemgang AFL-92-2 (P1): efter hver gemning skriver den nye model den effektive adgang i employees.teams/perms.
    Afviger de gamle felter for en flyttet medarbejder, er de derfor ændret af en ældre version (nedgradering). Den ændring
    er gyldig og skal gælde – ellers kunne en tilbagekaldt rettighed komme igen. Medlemskab (Renewal/EA), roller og
    undtagelser afstemmes, så den effektive adgang bliver præcis den gamle versions, og ændringen logges pr. bruger.
    Teams uden moduler kender den ældre version ikke – de bevares. Administratorret ligger i employees.is_admin (fælles)."""
    roles, teams = _role_map(c), _team_map(c)
    done = []
    rows = c.execute('SELECT e.id,e.display_name,e.teams,e.is_admin,e.perms FROM employees e JOIN access_users a ON a.employee_id=e.id ORDER BY e.id').fetchall()
    for eid, name, teams_raw, is_admin, perms_raw in rows:
        legacy, _ = _legacy_nonadmin(teams_raw, perms_raw)
        lteams = _teams(teams_raw)
        e = effective(c, eid, roles, model=True)
        module_now = [t for t in MODULE_TEAMS if t in e['teams']]
        if legacy == e['perms'] and lteams == module_now:
            continue
        # Gennemgang AFL-92-6: loggen viser modellens faktiske før/efter (roller, undtagelser, årsager) – også når reserven
        # (de gamle kolonner) håndhæves, fordi en tidligere afstemning fejlede. Reserven fjernes først efter vellykket afslutning.
        before = _labels(_snap_user(c, eid, roles, model=True), roles, teams)
        for t in MODULE_TEAMS:
            if t in lteams and t not in module_now:
                _add_member(c, eid, t, actor, RECONCILE_REASON)
                rid = _member_role(roles, t)
                if rid:
                    _add_role(c, eid, rid, actor, RECONCILE_REASON)
            elif t not in lteams and t in module_now:
                _remove_member(c, eid, t, actor, RECONCILE_REASON)
                for rid in e['roles']:
                    if roles.get(rid, {}).get('team') == t:
                        _remove_role(c, eid, rid, actor, RECONCILE_REASON)
        _reset_to(c, eid, legacy, actor, RECONCILE_REASON)
        if effective(c, eid, model=True)['perms'] != legacy:
            raise RuntimeError(f'Afstemningen med den ældre version fejlede for medarbejder-ID {eid}')
        after = _labels(_snap_user(c, eid, roles, model=True), roles, teams)
        if _has_table(c, 'activity_log'):
            import activity
            activity.log(c, 'user_access', 'user', str(eid), old=json.dumps(before, ensure_ascii=False, sort_keys=True),
                         new=json.dumps(after, ensure_ascii=False, sort_keys=True), customer='', ref=name, reason=RECONCILE_REASON,
                         source='system', actor='', actor_kind='system')
        done.append(eid)
    return done


def _snap_user(c, eid, roles=None, model=False):
    """model=True: den nye models faktiske struktur og adgang, også mens reserven gælder (bruges af afstemningens log)."""
    r = c.execute('SELECT id,display_name,initials,active,is_admin FROM employees WHERE id=?', (eid,)).fetchone()
    e = effective(c, eid, roles, model=model)
    return {'id': r[0], 'name': r[1], 'initials': r[2], 'active': bool(r[3]), 'is_admin': bool(r[4]), 'migrated': e['migrated'],
            'teams': e['teams'], 'roles': e['roles'], 'exceptions': e['exceptions'], 'perms': e['perms'], 'explain': e['explain']}


def register_new(c, eid, actor=''):
    """v1.36.1 (#99): en NY medarbejder (Opret bruger) hører straks til den nye model – uden teams, roller og undtagelser,
    altså ingen adgang, præcis som de gamle regler giver for en bruger uden team. Kun når den nye model er i brug og
    afstemningen ikke har fejlet; ellers følger brugeren de gamle regler som alle andre (migrate tager den ved opstart)."""
    if not _has_table(c, 'access_users') or _get(c, MODEL_KEY) != '2' or reconcile_failed(c):
        return False
    c.execute('INSERT OR IGNORE INTO access_users(employee_id,migrated_at,source) VALUES(?,?,?)', (int(eid), _now(), 'oprettet'))
    return True


# --------------------------------------------------------------------------------------------------- profil (alle kald)
def profile(c, name):
    """{'id','name','teams','is_admin','team','perms','custom_perms', 'all_teams'} for en aktiv medarbejder med dette
    navn/initialer/alias, ellers None. 'teams' = teams med egne visninger (teamskifteren); 'all_teams' = alle medlemskaber."""
    key = str(name or '').strip().casefold()
    if not key:
        return None
    b = getattr(_bound, 'v', None)
    by_id = b is not None and b[1] == key   # #183: sessionens medarbejder slås op på id
    for r in c.execute('SELECT id,display_name,initials,aliases,is_admin FROM employees WHERE active=1' + (' AND id=?' if by_id else ''),
                       (b[0],) if by_id else ()):
        tokens = [r[1], r[2], *(json.loads(r[3] or '[]') if r[3] else [])]
        if not any(str(t or '').strip().casefold() == key for t in tokens):
            continue
        if not _has_table(c, 'access_users'):
            return _legacy_profile(c, name)
        e = effective(c, r[0])
        teams = [t for t in MODULE_TEAMS if t in e['teams']]
        pref = c.execute("SELECT value FROM user_prefs WHERE employee_id=? AND key='team'", (r[0],)).fetchone()
        team = pref[0] if pref and pref[0] in teams else (teams[0] if teams else '')
        perms = {k: (EDIT if k in EDITABLE else VIEW) for k in FUNC_KEYS} if r[4] else e['perms']   # administrator må alt
        custom = bool(e['exceptions']) if e['migrated'] else e.get('legacy_status') == 'custom'
        return {'id': r[0], 'name': r[1], 'teams': teams, 'all_teams': list(e['teams']), 'is_admin': bool(r[4]), 'team': team,
                'perms': perms, 'custom_perms': custom}
    return None


# --------------------------------------------------------------------------------------------------- tilbagevej
def _sync_legacy(c, eids=None):
    """Skriv den effektive adgang i de gamle kolonner, så en ældre version (nedgradering/gendannelse) læser adgangen, som
    den er nu. Den gamle model kan udtrykke enhver effektiv adgang nøjagtigt: forvalg (NULL) eller tilpassede flueben."""
    if reconcile_failed(c):   # skriv aldrig den nye models (muligvis forældede) adgang over den ældre versions
        return
    ids = eids if eids is not None else [r[0] for r in c.execute('SELECT employee_id FROM access_users')]
    roles = _role_map(c)
    for eid in ids:
        if not _migrated(c, eid):
            continue
        e = effective(c, eid, roles, model=True)
        module = [t for t in MODULE_TEAMS if t in e['teams']]
        perms = None if e['perms'] == team_defaults(module) else json.dumps(e['perms'], sort_keys=True)
        c.execute('UPDATE employees SET teams=?,perms=? WHERE id=?', (json.dumps(module), perms, eid))


def _rev(c):
    try:
        return int(_get(c, REV_KEY) or '1')
    except ValueError:
        return 1


def _bump(c):
    n = _rev(c) + 1
    _put(c, REV_KEY, n)
    return n


# --------------------------------------------------------------------------------------------------- skrivninger
def _emp(c, eid):
    r = c.execute('SELECT id,display_name,active,is_admin FROM employees WHERE id=?', (int(eid),)).fetchone()
    if not r:
        raise ValueError('Medarbejder findes ikke')
    return r


def _ensure(c, eid, actor):
    """Flyt en medarbejder, der endnu ikke er flyttet – UDEN afstemning (den sker kun ved opstart). Midt i en ændringsliste
    er de gamle kolonner for andre medarbejdere endnu ikke opdateret, så en afstemning her ville ophæve ændringerne."""
    _guard_writable(c)
    if not _migrated(c, eid):
        res = migrate(c, actor)
        if res.get('error') or not _migrated(c, eid):
            raise ValueError('Medarbejderens rettigheder kunne ikke overføres til den nye model. Intet er ændret.')


def _add_member(c, eid, team, actor, reason=''):
    if not c.execute("SELECT 1 FROM access_members WHERE employee_id=? AND team_key=? AND removed_at=''", (eid, team)).fetchone():
        c.execute('INSERT INTO access_members(employee_id,team_key,added_at,added_by,reason) VALUES(?,?,?,?,?)', (eid, team, _now(), actor, reason))


def _remove_member(c, eid, team, actor, reason=''):
    c.execute("UPDATE access_members SET removed_at=?,removed_by=?,reason=? WHERE employee_id=? AND team_key=? AND removed_at=''",
              (_now(), actor, reason, eid, team))


def _add_role(c, eid, rid, actor, reason=''):
    if not c.execute("SELECT 1 FROM access_user_roles WHERE employee_id=? AND role_id=? AND removed_at=''", (eid, rid)).fetchone():
        c.execute('INSERT INTO access_user_roles(employee_id,role_id,added_at,added_by,reason) VALUES(?,?,?,?,?)', (eid, rid, _now(), actor, reason))


def _remove_role(c, eid, rid, actor, reason=''):
    c.execute("UPDATE access_user_roles SET removed_at=?,removed_by=?,reason=? WHERE employee_id=? AND role_id=? AND removed_at=''",
              (_now(), actor, reason, eid, rid))


def _set_exception(c, eid, func, level, reason, actor):
    cur = c.execute("SELECT level,reason FROM access_exceptions WHERE employee_id=? AND func=? AND removed_at=''", (eid, func)).fetchone()
    if cur and cur[0] == level and cur[1] == reason:
        return
    _remove_exception(c, eid, func, actor)
    c.execute('INSERT INTO access_exceptions(employee_id,func,level,reason,created_at,created_by) VALUES(?,?,?,?,?,?)',
              (eid, func, level, reason, _now(), actor))


def _remove_exception(c, eid, func, actor):
    c.execute("UPDATE access_exceptions SET removed_at=?,removed_by=? WHERE employee_id=? AND func=? AND removed_at=''", (_now(), actor, eid, func))


def _reset_to(c, eid, target, actor, reason):
    """Sæt undtagelserne, så den effektive adgang bliver præcis target. Uændrede undtagelser (samme niveau) bevares."""
    roles = _role_map(c)
    st = _state(c, eid)
    role_perms, _ = _compute([roles[r] for r in st['roles'] if r in roles and not roles[r]['archived']], {})
    want = _diff_exceptions(target, role_perms)
    for f in FUNC_KEYS:
        cur = st['exceptions'].get(f)
        if f in want:
            if not cur or cur['level'] != want[f]:
                _set_exception(c, eid, f, want[f], reason, actor)
        elif cur:
            _remove_exception(c, eid, f, actor)


def _reason(v):
    r = str(v or '').strip()[:REASON_MAX]
    if not r:
        raise ValueError('En personlig undtagelse kræver en årsag.')
    return r


# --------------------------------------------------------------------------------------------------- den gamle side
def set_access(c, actor_name, employee_id, teams, is_admin, perms=None, reset=False):
    """Brugeradministrationens hidtidige side (flueben pr. bruger). Fra v1.36.0 omsættes den til den nye model:
    teams -> medlemskab + medarbejderrolle; flueben -> undtagelser i forhold til rollerne; "nulstil" -> ingen undtagelser.
    Den sidste aktive administrator kan ikke fjernes. Køres i én skrivetransaktion."""
    if not _has_table(c, 'access_users'):
        return _legacy_set_access(c, actor_name, employee_id, teams, is_admin, perms, reset)
    teams = [t for t in TEAMS if t in (teams or [])]
    c.execute('BEGIN IMMEDIATE') if not c.in_transaction else None
    require_admin(c, actor_name)
    _guard_writable(c)
    row = _emp(c, employee_id)
    eid = row[0]
    if row[3] and not is_admin:
        others = c.execute('SELECT COUNT(*) FROM employees WHERE active=1 AND is_admin=1 AND id<>?', (eid,)).fetchone()[0]
        if row[2] and not others:
            raise ValueError('Den sidste aktive administrator kan ikke fjernes. Gør en anden til administrator først.')
    actor = str(actor_name or '')[:120]
    _ensure(c, eid, actor)
    before = effective(c, eid)
    had_exceptions = bool(before['exceptions'])
    roles = _role_map(c)
    for t in TEAMS:
        rid = _member_role(roles, t)
        if t in teams and t not in before['teams']:
            _add_member(c, eid, t, actor, 'Brugeradministration')
            if rid:
                _add_role(c, eid, rid, actor, 'Brugeradministration')
        elif t not in teams and t in before['teams']:
            _remove_member(c, eid, t, actor, 'Brugeradministration')
            for r in roles.values():
                if r['team'] == t:
                    _remove_role(c, eid, r['id'], actor, 'Brugeradministration')
    if reset:
        for f in list(_state(c, eid)['exceptions']):
            _remove_exception(c, eid, f, actor)
    elif perms is not None:
        _reset_to(c, eid, clean_perms(perms), actor, OLD_PAGE_REASON)
    elif had_exceptions:   # kun teams/administrator ændret: behold de tilpassede flueben (som før v1.36.0)
        _reset_to(c, eid, before['perms'], actor, OLD_PAGE_REASON)
    c.execute('UPDATE employees SET is_admin=? WHERE id=?', (int(bool(is_admin)), eid))
    _sync_legacy(c, [eid])
    _bump(c)
    return {'id': eid, 'teams': teams, 'is_admin': bool(is_admin)}


def access_list(c):
    """Til den hidtidige Brugeradministration: alle medarbejdere med teams, administrator og flueben (samme svar som før)."""
    if not _has_table(c, 'access_users'):
        return _legacy_access_list(c)
    roles = _role_map(c)
    out = []
    for r in c.execute('SELECT id,display_name,initials,active,is_admin FROM employees ORDER BY display_name COLLATE NOCASE'):
        e = effective(c, r[0], roles)
        custom = bool(e['exceptions']) if e['migrated'] else e.get('legacy_status') == 'custom'
        out.append({'id': r[0], 'name': r[1], 'initials': r[2], 'active': bool(r[3]), 'teams': [t for t in TEAMS if t in e['teams']],
                    'is_admin': bool(r[4]), 'perms': e['perms'], 'custom_perms': custom})
    tdef = {t: (roles[_member_role(roles, t)]['perms'] if _member_role(roles, t) else TEAM_DEFAULTS[t]) for t in TEAMS}
    return {'users': out, 'functions': [{'key': f[0], 'label': f[1], 'editable': f[2], 'special': f[3]} for f in FUNCTIONS],
            'team_defaults': tdef, 'teams': [{'key': t, 'label': TEAM_LABELS[t]} for t in TEAMS], 'active': has_admin(c)}


# --------------------------------------------------------------------------------------------------- den nye side (API)
def _snapshot(c):
    roles, teams = _role_map(c), _team_map(c)
    out = {}
    for (eid,) in c.execute('SELECT id FROM employees ORDER BY display_name COLLATE NOCASE').fetchall():
        out[eid] = _snap_user(c, eid, roles)
    return {'users': out, 'roles': roles, 'teams': teams}


def overview(c, actor_name):
    """GET /api/access – kun administrator. Alt, de tre visninger skal bruge (samme data)."""
    require_admin(c, actor_name)
    snap = _snapshot(c)
    rep = _get(c, REPORT_KEY)
    try:
        report = json.loads(rep) if rep else {}
    except ValueError:
        report = {}
    return {'rev': _rev(c), 'users': list(snap['users'].values()), 'roles': list(snap['roles'].values()), 'teams': list(snap['teams'].values()),
            'functions': [{'key': f[0], 'label': f[1], 'editable': f[2], 'special': f[3]} for f in FUNCTIONS],
            'not_assignable': NOT_ASSIGNABLE, 'not_enforced': NOT_ENFORCED_NOTE, 'migration': report,
            'migration_error': _get(c, RECONCILE_FAIL_KEY) or _get(c, ERROR_KEY), 'reconcile_failed': reconcile_failed(c),
            'active': has_admin(c), 'simulation': True}


def _slug(c, label, table, prefix):
    base = ''.join(ch if ch.isalnum() else '_' for ch in label.casefold().replace('æ', 'ae').replace('ø', 'oe').replace('å', 'aa')).strip('_')[:30] or prefix
    key, n = f'{prefix}_{base}', 1
    while c.execute(f'SELECT 1 FROM {table} WHERE key=?', (key,)).fetchone():
        n += 1
        key = f'{prefix}_{base}_{n}'
    return key


def _apply(c, actor, ops):
    """Udfør en kladde (liste af ændringer) i den igangværende transaktion. Returnerer (berørte brugere, rolle-, teamlog)."""
    if not isinstance(ops, list) or not ops:
        raise ValueError('Ingen ændringer')
    if len(ops) > MAX_OPS:
        raise ValueError(f'For mange ændringer på én gang (højst {MAX_OPS}). Del dem op. Intet er ændret.')
    touched, role_log, team_log = set(), [], []
    for op in ops:
        if not isinstance(op, dict):
            raise ValueError('Ugyldig ændring')
        kind = str(op.get('op') or '')
        teams, roles = _team_map(c), _role_map(c)
        if kind == 'save_team':
            t = op.get('team') or {}
            label = str(t.get('label') or '').strip()[:LABEL_MAX]
            if not label:
                raise ValueError('Teamet skal have et navn')
            color = str(t.get('color') or '')[:20]
            if t.get('key'):
                old = teams.get(t['key'])
                if not old:
                    raise ValueError('Teamet findes ikke')
                c.execute('UPDATE access_teams SET label=?,color=? WHERE key=?', (label, color or old['color'], t['key']))
                team_log.append((t['key'], old, dict(old, label=label, color=color or old['color'])))
            else:
                key = _slug(c, label, 'access_teams', 'team')
                c.execute('INSERT INTO access_teams(key,label,color,sort,has_module,active,created_at,created_by) VALUES(?,?,?,?,0,1,?,?)',
                          (key, label, color, 100 + len(teams), _now(), actor))
                team_log.append((key, {}, {'key': key, 'label': label, 'color': color, 'has_module': False}))
            continue
        if kind == 'save_role':
            r = op.get('role') or {}
            label = str(r.get('label') or '').strip()[:LABEL_MAX]
            if not label:
                raise ValueError('Rollen skal have et navn')
            team = str(r.get('team') or '')
            if team and team not in teams:
                raise ValueError('Ukendt team')
            perms = clean_perms(r.get('perms') or {})
            lead = 1 if r.get('is_lead') else 0
            if r.get('id'):
                old = roles.get(int(r['id']))
                if not old or old['archived']:
                    raise ValueError('Rollen findes ikke')
                c.execute('UPDATE access_roles SET label=?,team_key=?,perms=?,is_lead=?,updated_at=?,updated_by=? WHERE id=?',
                          (label, team, json.dumps(perms, sort_keys=True), lead, _now(), actor, old['id']))
                role_log.append((old['key'], old, dict(old, label=label, team=team, perms=perms, is_lead=bool(lead))))
                touched |= {e for (e,) in c.execute("SELECT employee_id FROM access_user_roles WHERE role_id=? AND removed_at=''", (old['id'],))}
            else:
                key = _slug(c, label, 'access_roles', 'role')
                c.execute('INSERT INTO access_roles(key,label,team_key,perms,is_lead,builtin,created_at,created_by) VALUES(?,?,?,?,?,0,?,?)',
                          (key, label, team, json.dumps(perms, sort_keys=True), lead, _now(), actor))
                role_log.append((key, {}, {'key': key, 'label': label, 'team': team, 'perms': perms, 'is_lead': bool(lead)}))
            continue
        if kind == 'archive_role':
            old = roles.get(int(op.get('role_id') or 0))
            if not old or old['archived']:
                raise ValueError('Rollen findes ikke')
            n = c.execute("SELECT COUNT(*) FROM access_user_roles WHERE role_id=? AND removed_at=''", (old['id'],)).fetchone()[0]
            if n:
                raise ValueError(f'Rollen "{old["label"]}" er tildelt {n} brugere. Fjern den fra brugerne først.')
            c.execute('UPDATE access_roles SET archived=1,updated_at=?,updated_by=? WHERE id=?', (_now(), actor, old['id']))
            role_log.append((old['key'], old, dict(old, archived=True)))
            continue
        eid = _emp(c, op.get('employee_id'))[0]
        _ensure(c, eid, actor)
        touched.add(eid)
        st = _state(c, eid)
        if kind in ('add_member', 'remove_member', 'move_member'):
            team = str(op.get('team') or op.get('to') or '')
            if kind == 'move_member':
                src = str(op.get('from') or '')
                if src not in st['teams']:
                    raise ValueError('Brugeren er ikke i det team, der flyttes fra')
                if team not in teams or not teams[team]['active']:
                    raise ValueError('Ukendt team')
                mode = op.get('roles')
                if mode not in ('swap', 'keep'):
                    raise ValueError('Vælg, om rollerne skal skiftes eller beholdes ved flytning')
                _remove_member(c, eid, src, actor, f'Flyttet til {teams[team]["label"]}')
                _add_member(c, eid, team, actor, f'Flyttet fra {teams.get(src, {}).get("label", src)}')
                if mode == 'swap':
                    for rid in st['roles']:
                        r = roles.get(rid)
                        if r and r['team'] == src:
                            _remove_role(c, eid, rid, actor, 'Teamflytning')
                            new = _member_role(roles, team, r['is_lead']) or _member_role(roles, team)
                            if new:
                                _add_role(c, eid, new, actor, 'Teamflytning')
                continue
            if team not in teams or (kind == 'add_member' and not teams[team]['active']):
                raise ValueError('Ukendt team')
            if kind == 'add_member':
                _add_member(c, eid, team, actor, str(op.get('reason') or '')[:REASON_MAX])
            else:
                mode = op.get('roles')
                if mode not in ('keep', 'remove'):
                    raise ValueError('Vælg, om teamets roller skal beholdes eller fjernes')
                _remove_member(c, eid, team, actor, str(op.get('reason') or '')[:REASON_MAX])
                if mode == 'remove':
                    for rid in st['roles']:
                        if roles.get(rid, {}).get('team') == team:
                            _remove_role(c, eid, rid, actor, 'Fjernet fra teamet')
        elif kind in ('add_role', 'remove_role'):
            rid = int(op.get('role_id') or 0)
            if rid not in roles or roles[rid]['archived']:
                raise ValueError('Rollen findes ikke')
            (_add_role if kind == 'add_role' else _remove_role)(c, eid, rid, actor, str(op.get('reason') or '')[:REASON_MAX])
        elif kind == 'set_exception':
            func, level = str(op.get('func') or ''), str(op.get('level') or '')
            if func not in FUNC_KEYS or level not in LEVELS:
                raise ValueError('Ugyldig undtagelse')
            if level == EDIT and func not in EDITABLE:
                raise ValueError('Funktionen kan ikke rettes – vælg "se" eller "ingen"')
            _set_exception(c, eid, func, level, _reason(op.get('reason')), actor)
        elif kind == 'remove_exception':
            _remove_exception(c, eid, str(op.get('func') or ''), actor)
        elif kind == 'set_admin':
            c.execute('UPDATE employees SET is_admin=? WHERE id=?', (int(bool(op.get('is_admin'))), eid))
        else:
            raise ValueError('Ukendt ændring: ' + kind[:40])
    return touched, role_log, team_log


def _labels(snap_user, roles, teams):
    return {'teams': [teams.get(t, {}).get('label', t) for t in snap_user['teams']],
            'roller': [roles[r]['label'] for r in snap_user['roles'] if r in roles],
            # Gennemgang AFL-92-2 (P3): årsagen er en del af før/efter – en ændret årsag vises og logges
            'undtagelser': {f: {'niveau': e['level'], 'årsag': e['reason']} for f, e in snap_user['exceptions'].items()},
            'administrator': snap_user['is_admin'],
            # den faktiske adgang (administrator = alt); adgang uden administratorret vises kun for ikke-administratorer
            'rettigheder': 'alt (administrator)' if snap_user['is_admin'] else snap_user['perms']}


def _diff(before, after):
    """Før/efter pr. bruger: adgang tilføjet/fjernet pr. funktion (effektiv, med administratorret) og ændret struktur."""
    out = []
    for eid, b in before['users'].items():
        a = after['users'].get(eid)
        if not a:
            continue
        def eff(u):
            return {k: (EDIT if k in EDITABLE else VIEW) for k in FUNC_KEYS} if u['is_admin'] else u['perms']
        pb, pa = eff(b), eff(a)
        added = {f: pa[f] for f in FUNC_KEYS if _RANK[pa.get(f, '')] > _RANK[pb.get(f, '')]}
        removed = {f: pa.get(f, NONE) for f in FUNC_KEYS if _RANK[pa.get(f, '')] < _RANK[pb.get(f, '')]}
        lb, la = _labels(b, before['roles'], before['teams']), _labels(a, after['roles'], after['teams'])
        if added or removed or lb != la:
            out.append({'id': eid, 'name': a['name'], 'active': a['active'], 'added': added, 'removed': removed,
                        'before': lb, 'after': la})
    return out


def _check_admin(c, had_admin):
    if had_admin and not c.execute('SELECT 1 FROM employees WHERE active=1 AND is_admin=1').fetchone():
        raise ValueError('Den sidste aktive administrator kan ikke fjernes. Gør en anden til administrator først.')


def preview(c, actor_name, rev, ops):
    """POST /api/access/preview – før/efter uden at gemme. Køres og rulles tilbage i samme kode som gem."""
    require_admin(c, actor_name)
    _guard_writable(c)
    actor = str(actor_name or '')[:120]
    before, had_admin = _snapshot(c), has_admin(c)
    c.execute('SAVEPOINT access_preview')
    try:
        _apply(c, actor, ops)
        _check_admin(c, had_admin)
        after = _snapshot(c)
    finally:
        c.execute('ROLLBACK TO access_preview')
        c.execute('RELEASE access_preview')
    # v1.36.0 del B: kladdens tilstand (samme format som oversigten), så brugerfladen viser kladden uden at beregne adgang selv –
    # effektiv adgang beregnes kun her på serveren (users.effective).
    return {'rev': _rev(c), 'stale': str(rev) != str(_rev(c)), 'changes': _diff(before, after),
            'after': {'users': list(after['users'].values()), 'roles': list(after['roles'].values()), 'teams': list(after['teams'].values())}}


def save(c, actor_name, rev, ops):
    """POST /api/access/save – alt eller intet i den igangværende skrivetransaktion (BEGIN IMMEDIATE hos kalderen).
    Forældet rev -> Stale (409). Logger før/efter i samme transaktion. Skriver den effektive adgang i de gamle kolonner."""
    require_admin(c, actor_name)
    _guard_writable(c)
    if str(rev) != str(_rev(c)):
        raise Stale('Rettighederne er ændret af en anden, siden siden blev hentet. Genindlæs, før du gemmer. Intet er ændret.', rev=_rev(c))
    actor = str(actor_name or '')[:120]
    before, had_admin = _snapshot(c), has_admin(c)
    touched, role_log, team_log = _apply(c, actor, ops)
    _check_admin(c, had_admin)
    after = _snapshot(c)
    changes = _diff(before, after)
    import activity
    for key, old, new in team_log:
        activity.log(c, 'access_team_changed', 'team', key, old=json.dumps(old, ensure_ascii=False, sort_keys=True) if old else '',
                     new=json.dumps(new, ensure_ascii=False, sort_keys=True), customer='', ref=new.get('label', ''))
    for key, old, new in role_log:
        affected = [ch['name'] for ch in changes if ch['added'] or ch['removed']]
        activity.log(c, 'access_role_changed', 'role', key, old=json.dumps(old, ensure_ascii=False, sort_keys=True) if old else '',
                     new=json.dumps(new, ensure_ascii=False, sort_keys=True), customer='', ref=new.get('label', ''),
                     details={'berørte_brugere': len(affected)})
    reasons = {}
    for op in ops:
        if isinstance(op, dict) and op.get('op') == 'set_exception':
            reasons.setdefault(int(op.get('employee_id') or 0), []).append(f"{op.get('func')}: {str(op.get('reason') or '').strip()[:REASON_MAX]}")
    for ch in changes:
        activity.log(c, 'user_access', 'user', str(ch['id']), old=json.dumps(ch['before'], ensure_ascii=False, sort_keys=True),
                     new=json.dumps(ch['after'], ensure_ascii=False, sort_keys=True), customer='', ref=ch['name'],
                     reason='; '.join(reasons.get(ch['id'], []))[:REASON_MAX * 3])
    _sync_legacy(c, None if role_log else sorted(touched))
    return {'ok': True, 'rev': _bump(c), 'changes': changes}
