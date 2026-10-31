"""#183 (v1.40.0): lokal login – konti, adgangskoder, sessioner og administratorens skrivebeskyttede brugerskift.

Ejerens beslutninger 30-10-2026 (registreret på #183): brugernavn = medarbejderens initialer · mindst 15 tegn (højst 128) ·
udløb efter 1 time uden brug og højst 8 timer pr. login · startkode fra administratoren (gyldig 7 dage, skal skiftes ved
første login) · kun administratoren kan skifte bruger, og kun til visning ("Se som …") – serveren afviser alle ændringer,
mens skiftet er aktivt, og administratoren kommer altid tilbage med ét klik.

Regler:
* Login lægges OVEN PÅ den eksisterende beskyttelse (kun 127.0.0.1 og nøglen X-CRM-Token pr. opstart) – ikke i stedet.
* Adgangskoder gemmes kun som PBKDF2-HMAC-SHA256 med unik salt (600.000 gentagelser, standardbiblioteket). Metode og
  antal gentagelser gemmes ved hver kode, så de kan skærpes senere. Koder skrives aldrig i loggen eller aktivitetsloggen.
* Sessionerne ligger kun i serverens hukommelse: genstart af programmet = log ind igen. Ingen "Husk mig".
* Identiteten kommer KUN fra sessionen. Profilnavnet fra browseren (X-CRM-Profile) bruges ikke længere.
* Kun brugerens egne handlinger holder sessionen i live (login, kodeskift og /api/auth/touch, som brugerfladen sender ved
  tastatur/mus) – ikke automatiske opdateringer i baggrunden. Den samlede grænse på 8 timer nulstilles aldrig.
* Hver konto har en generation (gen). Nulstilling og kodeskift tæller den op, så alle andre sessioner for kontoen holder
  op med at virke – også når nulstillingen er lavet med tools/nulstil_admin.py, mens programmet kører.
* Login beskytter ikke databasefilen renewals.db, backups eller eksporterede filer mod en person, der allerede kan læse
  pc'ens filer. Det kræver diskkryptering (BitLocker/FileVault) – særskilt sag.
"""
import datetime
import hashlib
import hmac
import json
import secrets
import sqlite3
import threading
import time

METHOD = 'pbkdf2_sha256'
ITERATIONS = 600_000
MIN_LEN = 15
MAX_LEN = 128
IDLE = 3600               # 1 time uden brug (ejerens beslutning 30-10-2026)
ABSOLUTE = 8 * 3600       # højst 8 timer pr. login (ejerens beslutning 30-10-2026)
WARN = 120                # advarsel 2 minutter før udløb ved inaktivitet (brugerfladen)
START_DAYS = 7            # startkoden udløber efter 7 dage
FREE_TRIES = 5            # 5 forkerte forsøg, derefter ventetid
LOCK_FIRST = 60           # 1 minut, derefter dobbelt op til 15 minutter
LOCK_MAX = 15 * 60
COOKIE = 'crm_session'
PUBLIC_EXTRA = ('wait', 'code_expired', 'rules', 'field', 'duplicate', 'read_only', 'must_change')   # felter, der må stå i et afslag
CODE_ALPHABET = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789'   # uden tegn, der kan forveksles (0/O, 1/l/I)

LOGIN_ERROR = 'Initialerne eller adgangskoden passer ikke. Prøv igen.'
WAIT_ERROR = 'For mange forkerte forsøg. Vent lidt, og prøv igen.'
CODE_EXPIRED = 'Startkoden er udløbet. Bed en administrator om en ny.'
READ_ONLY = 'Du kan ikke ændre noget, mens du ser programmet som {name}. Vælg Tilbage til mig øverst for at arbejde som dig selv.'

# Almindelige adgangskoder (lokal liste; mindstelængden afviser allerede de korte). Sammenlignes uden store/små bogstaver
# og mellemrum.
COMMON = {
    '123456789012345', '1234567890123456', '12345678901234567890', '111111111111111', '000000000000000',
    'passwordpassword', 'password12345678', 'password123456789', 'passwordpassword1', 'adgangskode12345',
    'adgangskodeadgangskode', 'qwertyuiopasdfgh', 'qwertyuiopasdfghjkl', 'qwertyqwertyqwerty', 'qwerty123456789',
    'asdfghjklasdfghjkl', 'iloveyouiloveyou', 'abcdefghijklmnop', 'abcdefghijklmnopqrstuvwxyz', 'abc123abc123abc123',
    'letmeinletmein123', 'welcomewelcome123', 'velkommenvelkommen', 'velkommen1234567', 'sommer2026sommer2026',
    'atea12345678901', 'ateaatea12345678', 'ateaateaateaatea', 'ciscocisco123456', 'ciscociscocisco1', 'ciscorenewals123',
    'ciscorenewalsmanager', 'renewalsmanager1', 'administrator123', 'administratoradministrator', 'changemechangeme',
    'skiftmigskiftmig', 'trustno1trustno1', 'dragondragondragon', 'monkeymonkeymonkey', 'football12345678',
}

_lock = threading.Lock()
_attempt_lock = threading.Lock()   # reservation af loginforsøg (læs–tæl–skriv i ét trin)
_sessions = {}            # sid -> dict(eid, gen, created, last, temp, view_as)
_expired = {}             # sid -> 'idle'/'absolute' (kun til beskeden på login-siden; begrænset størrelse)
_unknown = {}             # initialer uden konto -> (forsøg, låst til) – samme ventetid som for rigtige konti


class Denied(Exception):
    """Login/handling afvist. status = HTTP-status, extra = felter til svaret."""
    def __init__(self, msg, status=401, **extra):
        super().__init__(msg)
        self.status = status
        self.extra = extra


def now():
    return time.time()


def _iso(ts=None):
    return datetime.datetime.fromtimestamp(now() if ts is None else ts, datetime.timezone.utc).isoformat(timespec='seconds').replace('+00:00', 'Z')


def setup(c):
    c.execute("CREATE TABLE IF NOT EXISTS login_accounts (employee_id INTEGER PRIMARY KEY, hash TEXT NOT NULL, salt TEXT NOT NULL, "
              "method TEXT NOT NULL, iterations INTEGER NOT NULL, temporary INTEGER NOT NULL DEFAULT 0, temp_expires TEXT NOT NULL DEFAULT '', "
              "failed INTEGER NOT NULL DEFAULT 0, locked_until REAL NOT NULL DEFAULT 0, gen INTEGER NOT NULL DEFAULT 1, "
              "created_at TEXT NOT NULL DEFAULT '', created_by TEXT NOT NULL DEFAULT '', changed_at TEXT NOT NULL DEFAULT '')")


# --------------------------------------------------------------------------------------------------- adgangskoder
def hash_password(pw, salt=None, iterations=ITERATIONS):
    salt = salt or secrets.token_bytes(16)
    return hashlib.pbkdf2_hmac('sha256', pw.encode('utf-8'), salt, iterations).hex(), salt.hex()


def _verify(row, pw):
    if row['method'] != METHOD:
        return False
    h, _ = hash_password(pw, bytes.fromhex(row['salt']), int(row['iterations']))
    return hmac.compare_digest(h, row['hash'])


_DUMMY = None


def _dummy_verify(pw):
    """Samme regnetid, når initialerne ikke findes – svaret må ikke afsløre, om de findes."""
    global _DUMMY
    if _DUMMY is None:
        h, s = hash_password('ikke-en-rigtig-kode')
        _DUMMY = {'method': METHOD, 'hash': h, 'salt': s, 'iterations': ITERATIONS}
    _verify(_DUMMY, pw)


def check_rules(pw, initials=''):
    """Regler for en ny adgangskode (designspec afsnit 7). Returnerer en liste med danske fejltekster (tom = i orden)."""
    pw = pw if isinstance(pw, str) else ''
    errs = []
    if len(pw) > MAX_LEN:
        errs.append(f'Højst {MAX_LEN} tegn.')
    elif len(pw) < MIN_LEN:
        errs.append(f'Mindst {MIN_LEN} tegn (du har {len(pw)}).')
    norm = ''.join(pw.split()).casefold()
    ini = str(initials or '').strip().casefold()
    if norm in COMMON or len(set(norm)) <= 1 or (ini and not norm.replace(ini, '')):
        errs.append('Ikke en almindelig adgangskode og ikke dine initialer.')
    return errs


def new_start_code():
    raw = ''.join(secrets.choice(CODE_ALPHABET) for _ in range(16))
    return '-'.join(raw[i:i + 4] for i in range(0, 16, 4))


def _norm_code(code):
    return ''.join(ch for ch in str(code or '') if ch.isalnum()).upper()


# --------------------------------------------------------------------------------------------------- konti
def _row(c, eid):
    c.row_factory = sqlite3.Row
    r = c.execute('SELECT * FROM login_accounts WHERE employee_id=?', (int(eid),)).fetchone()
    return dict(r) if r else None


def has_accounts(c):
    try:
        return bool(c.execute('SELECT 1 FROM login_accounts LIMIT 1').fetchone())
    except sqlite3.OperationalError:
        return False


def _employees(c):
    return [{'id': r[0], 'name': r[1], 'initials': str(r[2] or '').strip(), 'active': bool(r[3]), 'is_admin': bool(r[4])}
            for r in c.execute('SELECT id,display_name,initials,active,COALESCE(is_admin,0) FROM employees ORDER BY initials COLLATE NOCASE, id')]


def duplicate_initials(c):
    """Initialer (casefold), som flere aktive medarbejdere har – de kan ikke få login, før administratoren har rettet dem."""
    seen = {}
    for e in _employees(c):
        if e['active'] and e['initials']:
            k = e['initials'].casefold()
            seen[k] = seen.get(k, 0) + 1
    return {k for k, n in seen.items() if n > 1}


def employee(c, eid):
    return next((e for e in _employees(c) if e['id'] == int(eid)), None)


def _loginable(c, eid):
    e = employee(c, eid)
    if not e or not e['active']:
        raise Denied('Medarbejderen findes ikke eller er deaktiveret.', 400)
    if not e['initials']:
        raise Denied('Medarbejderen har ingen initialer. Tilføj initialer først.', 400)
    if e['initials'].casefold() in duplicate_initials(c):
        raise Denied(f'Initialerne {e["initials"]} bruges to gange – ret dem først.', 400, duplicate=True)
    return e


def _store(c, eid, secret, temporary, actor, created=False):
    h, s = hash_password(secret)
    exp = _iso(now() + START_DAYS * 86400) if temporary else ''
    ts = _iso()
    if created:
        c.execute('INSERT INTO login_accounts(employee_id,hash,salt,method,iterations,temporary,temp_expires,failed,locked_until,gen,'
                  'created_at,created_by,changed_at) VALUES(?,?,?,?,?,?,?,0,0,1,?,?,?)',
                  (int(eid), h, s, METHOD, ITERATIONS, int(temporary), exp, ts, str(actor or '')[:120], ts))
    else:
        c.execute('UPDATE login_accounts SET hash=?,salt=?,method=?,iterations=?,temporary=?,temp_expires=?,failed=0,locked_until=0,'
                  'gen=gen+1,changed_at=? WHERE employee_id=?', (h, s, METHOD, ITERATIONS, int(temporary), exp, ts, int(eid)))
    return _row(c, eid)['gen']


def account_status(c):
    """Login-status pr. medarbejder til Brugeradministration (kolonnen Login)."""
    dup = duplicate_initials(c)
    acc = {r[0]: r for r in c.execute('SELECT employee_id,temporary,temp_expires FROM login_accounts')}
    out = []
    t = _iso()
    for e in _employees(c):
        a = acc.get(e['id'])
        if not e['active']:
            st = 'deactivated'
        elif e['initials'] and e['initials'].casefold() in dup:
            st = 'duplicate'
        elif not a:
            st = 'none'
        elif a[1]:
            st = 'code_expired' if a[2] and a[2] < t else 'waiting'
        else:
            st = 'active'
        out.append({'id': e['id'], 'name': e['name'], 'initials': e['initials'], 'status': st, 'has_login': bool(a)})
    return out


def setup_first_admin(c, eid, password):
    """Førstegangsopsætning: kun når der ingen konti er. Medarbejderen vælger selv sin kode og bliver administrator."""
    if has_accounts(c):
        raise Denied('Programmet er allerede sat op. Log ind.', 409)
    e = _loginable(c, eid)
    errs = check_rules(password, e['initials'])
    if errs:
        raise Denied(' '.join(errs), 400, rules=errs)
    _store(c, eid, password, False, e['name'], created=True)
    c.execute('UPDATE employees SET is_admin=1 WHERE id=?', (int(eid),))
    return e


def create_login(c, eid, actor):
    """Administratoren opretter login: tilfældig startkode, vises én gang, gemmes kun som hash."""
    e = _loginable(c, eid)
    if _row(c, eid):
        raise Denied('Medarbejderen har allerede login. Brug Ny startkode.', 409)
    code = new_start_code()
    _store(c, eid, _norm_code(code), True, actor, created=True)
    return e, code


def reset_login(c, eid, actor):
    e = _loginable(c, eid)
    if not _row(c, eid):
        raise Denied('Medarbejderen har intet login. Brug Opret login.', 409)
    code = new_start_code()
    gen = _store(c, eid, _norm_code(code), True, actor)
    drop_employee(eid)
    return e, code, gen


def verify_own(c, eid, password):
    r = _row(c, eid)
    return bool(r) and isinstance(password, str) and 0 < len(password) <= MAX_LEN and _verify(r, password)


def change_password(c, eid, current, new, temp_session):
    """Skift egen kode. Med en startkode-session kræves den nuværende kode ikke igen (den er lige brugt)."""
    r = _row(c, eid)
    e = employee(c, eid)
    if not r or not e or not e['active']:
        raise Denied('Log ind igen.', 401)
    if not temp_session and not verify_own(c, eid, current):
        raise Denied('Den nuværende adgangskode passer ikke.', 400, field='current')
    errs = check_rules(new, e['initials'])
    if errs:
        raise Denied(' '.join(errs), 400, rules=errs)
    if r['temporary'] and _verify(r, _norm_code(new)) or not r['temporary'] and _verify(r, new):
        raise Denied('Vælg en ny adgangskode – ikke den, du har nu.', 400)
    return _store(c, eid, new, False, e['name'])


def _lock_for(failed):
    return min(LOCK_FIRST * 2 ** max(failed - FREE_TRIES, 0), LOCK_MAX)


def login(c, initials, password):
    """Returnerer (medarbejder, konto). Samme fejltekst for ukendte initialer, forkert kode, deaktiveret og låst konto.
    Ventetid efter 5 forkerte forsøg gælder ens for kendte og ukendte initialer."""
    ini = str(initials or '').strip()[:30]
    pw = password if isinstance(password, str) else ''
    key = ini.casefold()
    t = now()
    dup = duplicate_initials(c)
    match = [e for e in _employees(c) if e['active'] and e['initials'] and e['initials'].casefold() == key] if key else []
    e = match[0] if len(match) == 1 and key not in dup else None
    # Forsøget reserveres (tælles) ATOMISK, før den langsomme kodekontrol: samtidige forsøg kan ikke læse samme gamle tæller
    # (review AFL-191-2, fund 1). Når 5. forsøg reserveres, låses kontoen straks for andre; lykkes netop det forsøg, låses op.
    with _attempt_lock:
        r = _row(c, e['id']) if e else None
        if r is None:
            with _lock:
                n, until = _unknown.get(key, (0, 0))
                if until > t:
                    raise Denied(WAIT_ERROR, 429, wait=int(until - t + 0.999))
                n += 1
                if len(_unknown) > 5000:
                    _unknown.clear()
                _unknown[key] = (n, t + _lock_for(n) if n >= FREE_TRIES else 0)
        else:
            if r['locked_until'] > t:
                raise Denied(WAIT_ERROR, 429, wait=int(r['locked_until'] - t + 0.999))
            n = r['failed'] + 1
            c.execute('UPDATE login_accounts SET failed=?,locked_until=? WHERE employee_id=?',
                      (n, t + _lock_for(n) if n >= FREE_TRIES else 0, e['id']))
    if r is None:
        _dummy_verify(pw)
        if n >= FREE_TRIES:
            raise Denied(WAIT_ERROR, 429, wait=_lock_for(n), known=False)
        raise Denied(LOGIN_ERROR, 401, known=False)
    ok = 0 < len(pw) <= MAX_LEN + 20 and _verify(r, _norm_code(pw) if r['temporary'] else pw)
    if not ok:
        if n >= FREE_TRIES:
            raise Denied(WAIT_ERROR, 429, wait=_lock_for(n), known=True, eid=e['id'])
        raise Denied(LOGIN_ERROR, 401, known=True, eid=e['id'])
    with _attempt_lock:
        c.execute('UPDATE login_accounts SET failed=0,locked_until=0 WHERE employee_id=?', (e['id'],))
    if r['temporary'] and r['temp_expires'] and r['temp_expires'] < _iso(t):
        raise Denied(CODE_EXPIRED, 403, code_expired=True, eid=e['id'])
    return e, r


# --------------------------------------------------------------------------------------------------- sessioner
def create_session(eid, gen, temp=False):
    sid = secrets.token_urlsafe(32)
    t = now()
    with _lock:
        _sessions[sid] = {'eid': int(eid), 'gen': int(gen), 'created': t, 'last': t, 'temp': bool(temp), 'view_as': None}
    return sid


def _expire(sid, why):
    _sessions.pop(sid, None)
    if len(_expired) > 2000:
        _expired.clear()
    _expired[sid] = why


def lookup(c, sid):
    """Gyldig session for sid (dict-kopi med 'name', 'initials', 'is_admin' og evt. 'view') eller None. Udløbne,
    nulstillede og deaktiverede sessioner fjernes her – serveren afgør alt ved hvert kald."""
    if not sid:
        return None
    t = now()
    with _lock:
        s = _sessions.get(sid)
        if not s:
            return None
        if t - s['created'] >= ABSOLUTE:
            _expire(sid, 'absolute')
            return None
        if t - s['last'] >= IDLE:
            _expire(sid, 'idle')
            return None
        s = dict(s)
    r = c.execute('SELECT gen FROM login_accounts WHERE employee_id=?', (s['eid'],)).fetchone()
    e = employee(c, s['eid'])
    if not r or r[0] != s['gen'] or not e or not e['active']:
        with _lock:
            _sessions.pop(sid, None)
        return None
    s.update(sid=sid, name=e['name'], initials=e['initials'], is_admin=e['is_admin'])
    s['view'] = None
    if s['view_as'] is not None:
        v = employee(c, s['view_as'])
        if e['is_admin'] and v and v['active']:
            s['view'] = v
        else:   # administratorretten er fjernet, eller den viste medarbejder er deaktiveret: tilbage til sig selv
            set_view(sid, None)
    return s


def expired_reason(sid):
    with _lock:
        return _expired.get(sid, '')


def touch(sid):
    with _lock:
        s = _sessions.get(sid)
        if s:
            s['last'] = now()


def times(s):
    t = now()
    return {'idle_left': max(0, int(IDLE - (t - s['last']))), 'absolute_left': max(0, int(ABSOLUTE - (t - s['created']))),
            'idle': IDLE, 'absolute': ABSOLUTE, 'warn': WARN}


def drop(sid):
    with _lock:
        _sessions.pop(sid, None)


def drop_employee(eid, keep=None):
    with _lock:
        for k in [k for k, s in _sessions.items() if s['eid'] == int(eid) and k != keep]:
            _sessions.pop(k, None)


def rotate(sid, gen, temp=False):
    """Nyt sessions-id efter kodeskift (samme login-tidspunkt, så de 8 timer ikke nulstilles)."""
    with _lock:
        s = _sessions.pop(sid, None)
        if not s:
            return None
        new = secrets.token_urlsafe(32)
        s.update(gen=int(gen), temp=bool(temp), last=now())
        _sessions[new] = s
    return new


def set_view(sid, eid):
    with _lock:
        s = _sessions.get(sid)
        if s:
            s['view_as'] = None if eid is None else int(eid)


def view_options(c, own_eid):
    """Aktive medarbejdere undtagen en selv – til "Se som …" (sorteret efter initialer)."""
    roles = {}
    try:
        for eid, label in c.execute('SELECT ur.employee_id, r.label FROM access_user_roles ur JOIN access_roles r ON r.id=ur.role_id '
                                    "WHERE ur.removed_at='' ORDER BY r.label"):
            roles.setdefault(eid, []).append(label)
    except sqlite3.OperationalError:
        pass
    return [{'id': e['id'], 'initials': e['initials'], 'name': e['name'],
             'role': 'Administrator' if e['is_admin'] else ', '.join(roles.get(e['id'], []))}
            for e in _employees(c) if e['active'] and e['id'] != int(own_eid)]


def cookie_header(sid, clear=False):
    if clear:
        return f'{COOKIE}=; Path=/; HttpOnly; SameSite=Strict; Max-Age=0'
    return f'{COOKIE}={sid}; Path=/; HttpOnly; SameSite=Strict'


def cookie_sid(headers):
    raw = headers.get('Cookie') or ''
    for part in raw.split(';'):
        k, _, v = part.strip().partition('=')
        if k == COOKIE:
            return v.strip()[:100]
    return ''


def public_state(c, sid):
    """Svar til login-siden – uden data fra programmet. Medarbejderlisten sendes KUN før første opsætning."""
    setup_needed = not has_accounts(c)
    out = {'setup_needed': setup_needed, 'logged_in': False, 'temporary': False, 'expired': '', 'min_len': MIN_LEN, 'max_len': MAX_LEN,
           'idle': IDLE, 'absolute': ABSOLUTE}
    s = lookup(c, sid) if not setup_needed else None
    if s:
        # Resterende tid for den fælles session (uden at forlænge den): andre faner bruger den, før de viser advarsel eller
        # logger ud (review AFL-192-2, fund 1)
        out.update(logged_in=True, temporary=s['temp'], name=s['name'], initials=s['initials'], **{k: v for k, v in times(s).items() if k.endswith('_left')})
    elif sid:
        out['expired'] = expired_reason(sid)
    if setup_needed:
        dup = duplicate_initials(c)
        out['employees'] = [{'id': e['id'], 'initials': e['initials'], 'name': e['name'],
                             'duplicate': bool(e['initials']) and e['initials'].casefold() in dup}
                            for e in _employees(c) if e['active']]
    return out


def to_json(obj):
    return json.dumps(obj, ensure_ascii=False)


def html_json(obj):
    """JSON, der trygt kan stå inde i et <script> i HTML (review AFL-191-2, fund 4): < > & og linjeskift U+2028/2029 skrives
    som unicode-escapes, så fx et medarbejdernavn med "</script>" aldrig kan afslutte scriptet."""
    out = json.dumps(obj, ensure_ascii=True)
    for ch, esc in (('<', '\\u003c'), ('>', '\\u003e'), ('&', '\\u0026')):
        out = out.replace(ch, esc)
    return out
