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


class Forbidden(Exception):
    """Handlingen kræver en anden profil (svar 403)."""


def setup(c):
    cols = {r[1] for r in c.execute('PRAGMA table_info(employees)')}
    if 'teams' not in cols:
        # Eksisterende medarbejdere er Renewal-teamets (programmet har hidtil kun været til Renewal-teamet).
        c.execute("ALTER TABLE employees ADD COLUMN teams TEXT NOT NULL DEFAULT '[\"renewal\"]'")
    if 'is_admin' not in cols:
        c.execute('ALTER TABLE employees ADD COLUMN is_admin INTEGER NOT NULL DEFAULT 0')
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
    for r in c.execute('SELECT id,display_name,initials,aliases,teams,is_admin FROM employees WHERE active=1'):
        tokens = [r[1], r[2], *(json.loads(r[3] or '[]') if r[3] else [])]
        if any(str(t or '').strip().casefold() == key for t in tokens):
            teams = _teams(r[4])
            pref = c.execute("SELECT value FROM user_prefs WHERE employee_id=? AND key='team'", (r[0],)).fetchone()
            team = pref[0] if pref and pref[0] in teams else (teams[0] if teams else '')
            return {'id': r[0], 'name': r[1], 'teams': teams, 'is_admin': bool(r[5]), 'team': team}
    return None


def me(c, name):
    """Svar til brugerfladen: profil, valgt team, og om der mangler en administrator (opstart)."""
    p = profile(c, name)
    return {'profile': p, 'admin_missing': not has_admin(c), 'teams': [{'key': t, 'label': TEAM_LABELS[t]} for t in TEAMS],
            'simulation': True}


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


def set_access(c, actor_name, employee_id, teams, is_admin):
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
    c.execute('UPDATE employees SET teams=?,is_admin=? WHERE id=?', (json.dumps(teams), int(bool(is_admin)), row[0]))
    return {'id': row[0], 'teams': teams, 'is_admin': bool(is_admin)}


def guard_deactivate(c, employee_id):
    """Kaldes, før en medarbejder deaktiveres: den sidste aktive administrator kan ikke deaktiveres."""
    row = c.execute('SELECT active,is_admin FROM employees WHERE id=?', (int(employee_id),)).fetchone()
    if row and row[0] and row[1]:
        others = c.execute('SELECT COUNT(*) FROM employees WHERE active=1 AND is_admin=1 AND id<>?', (int(employee_id),)).fetchone()[0]
        if not others:
            raise ValueError('Den sidste aktive administrator kan ikke deaktiveres. Gør en anden til administrator først.')
