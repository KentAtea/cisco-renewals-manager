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
import urllib.parse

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


def setup(c):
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


def profile_name(headers):
    """Navnet fra profilskifteren (URL-kodet, så æ/ø/å kan sendes i en header)."""
    raw = headers.get('X-CRM-Profile') or ''
    try:
        return urllib.parse.unquote(raw).strip()[:120]
    except Exception:
        return ''


def has_admin(c):
    return bool(c.execute('SELECT 1 FROM employees WHERE active=1 AND is_admin=1 LIMIT 1').fetchone())


def profile(c, name):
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
                    'Indstillinger → Brugeradministration (testsimulering).')


def me(c, name):
    """Svar til brugerfladen: profil, valgt team, og om der mangler en administrator (opstart)."""
    p = profile(c, name)
    return {'profile': p, 'admin_missing': not has_admin(c), 'teams': [{'key': t, 'label': TEAM_LABELS[t]} for t in TEAMS],
            'functions': [{'key': f[0], 'label': f[1], 'editable': f[2], 'special': f[3]} for f in FUNCTIONS], 'simulation': True}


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


def set_access(c, actor_name, employee_id, teams, is_admin, perms=None, reset=False):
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


def access_list(c):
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
