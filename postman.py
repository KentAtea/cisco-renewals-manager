"""v1.25.1 (issue #26): Ugens postmand – postfordeler for sager uden ejer i FocalScope.

Ejerens beslutning 21-10-2026: administratoren vælger personer, rækkefølge og billeder under Indstillinger →
Brugeradministration. Navne og billeder gemmes kun lokalt i renewals.db (aldrig i repoet). Tests bruger opdigtede personer.

Rotation: skifter mandag kl. 00:00 dansk tid. Ugen beregnes som antal kalenderuger fra startugen (mandag), så rotationen
fortsætter over årsskifte og uge 53 uden at nulstilles. Samme person vises for alle.
"""
import base64
import datetime
import json
import sqlite3

import dktime

DEFAULT_ANCHOR = datetime.date(2026, 10, 19)   # mandag i uge 43, 2026 (aftalt startuge)
MAX_PHOTO = 400_000                              # bytes – små profilbilleder
_TYPES = {b'\xff\xd8\xff': 'image/jpeg', b'\x89PNG\r\n\x1a\n': 'image/png', b'RIFF': 'image/webp'}


def setup(c):
    c.execute('CREATE TABLE IF NOT EXISTS postman_rotation (pos INTEGER PRIMARY KEY, employee_id INTEGER NOT NULL)')
    c.execute('CREATE TABLE IF NOT EXISTS postman_settings (key TEXT PRIMARY KEY, value TEXT NOT NULL)')
    c.execute('CREATE TABLE IF NOT EXISTS employee_photos (employee_id INTEGER PRIMARY KEY, mime TEXT NOT NULL, data BLOB NOT NULL, updated TEXT)')


def anchor(c):
    r = c.execute("SELECT value FROM postman_settings WHERE key='anchor'").fetchone()
    try:
        return dktime.monday(datetime.date.fromisoformat(r[0])) if r else DEFAULT_ANCHOR
    except ValueError:
        return DEFAULT_ANCHOR


def order(c):
    return [r[0] for r in c.execute('SELECT employee_id FROM postman_rotation ORDER BY pos')]


def index_for(day, anchor_day, n):
    """Plads i rotationen for en dansk dato (0..n-1), eller None uden personer."""
    if not n:
        return None
    weeks = (dktime.monday(day) - dktime.monday(anchor_day)).days // 7
    return weeks % n


def _photo(c, eid):
    r = c.execute('SELECT mime,data FROM employee_photos WHERE employee_id=?', (eid,)).fetchone()
    return f'data:{r[0]};base64,' + base64.b64encode(r[1]).decode('ascii') if r else ''


def _who(c, eid, with_photo=True):
    r = c.execute('SELECT id,display_name,initials,active FROM employees WHERE id=?', (eid,)).fetchone()
    if not r:
        return None
    return {'id': r[0], 'name': r[1], 'initials': r[2] or '', 'active': bool(r[3]), 'photo': _photo(c, r[0]) if with_photo else ''}


# ------------------------------------------------------------------ v1.36.1 (#102): rotation fra brugerprofiler
# Ejerens beslutning 24-10-2026 – regler 1–7 (planen på #102):
# 1. Kun AKTIVE brugere med "Deltager i Ugens postmand" (= med i postman_rotation) er med. Rækkefølgen er rotationens.
# 2. Alle ændringer (tilføj, fjern, deaktivér, genaktivér, omrokér) gælder fra NÆSTE mandag. Denne uges postmand ændres aldrig
#    (gemmes som "pin" for ugen).
# 3. Næste uge = personen efter denne uges postmand i den NYE rækkefølge. Er denne uges postmand selv fjernet, gælder den
#    første efter vedkommendes gamle plads, som stadig deltager. Startugen (anchor) flyttes, så det passer.
# 4. Nye deltagere kommer nederst. 5. Visning før Gem (8 uger) – intet gemmes ved visning. 6. Hver gemning logges.
# 7. Ingen deltagere: ingen postmand. Én deltager: samme person hver uge.
WEEKS = 8


def _get(c, key, default=''):
    r = c.execute('SELECT value FROM postman_settings WHERE key=?', (key,)).fetchone()
    return r[0] if r else default


def _put(c, key, value):
    c.execute("INSERT INTO postman_settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value", (key, str(value)))


def rev(c):
    try:
        return int(_get(c, 'rev', '1') or 1)
    except ValueError:
        return 1


def _active(c):
    return {r[0] for r in c.execute('SELECT id FROM employees WHERE active=1')}


def effective(c, members=None, active=None):
    """Rotationen, som den gælder: aktive deltagere i rækkefølge (regel 1)."""
    act = _active(c) if active is None else active
    return [e for e in (order(c) if members is None else members) if e in act]


def _pin(c):
    try:
        return datetime.date.fromisoformat(_get(c, 'pin_week')), int(_get(c, 'pin_id') or 0)
    except (ValueError, TypeError):
        return None, 0


def _state(c):
    return {'members': order(c), 'anchor': anchor(c), 'pin': _pin(c), 'active': _active(c)}


def person_for(state, day):
    """Medarbejder-ID for en dansk dato i en given tilstand (pin for netop den uge går forrest – regel 2)."""
    mon = dktime.monday(day)
    pw, pid = state['pin']
    if pw and pw == mon:   # også "ingen" er fastholdt for ugen (pin_id 0)
        return pid or None
    eff = effective(None, state['members'], state['active'])
    i = index_for(day, state['anchor'], len(eff))
    return eff[i] if i is not None else None


def plan(c, members, day=None, active=None, this_person='keep', old_active=None):
    """Den nye tilstand efter en ændring af deltagere/rækkefølge (regel 2–3). Skriver intet.
    active: aktive ID'er EFTER ændringen (fx ved deaktivering). this_person: denne uges postmand FØR ændringen.
    old_active: aktive ID'er FØR ændringen, når medarbejderen allerede er opdateret i samme transaktion (deaktivering)."""
    day = day or dktime.today()
    mon = dktime.monday(day)
    nxt = mon + datetime.timedelta(days=7)
    old = _state(c)
    if old_active is not None:
        old['active'] = set(old_active)
    p = person_for(old, day) if this_person == 'keep' else this_person
    act = old['active'] if active is None else active
    eff = [e for e in members if e in act]
    a = old['anchor']
    if eff:
        if p in eff:
            x = eff[(eff.index(p) + 1) % len(eff)]
        else:
            # Denne uges postmand deltager ikke (længere): den første efter vedkommendes gamle plads, som stadig deltager.
            # Gennemgang AFL-105-6 (P2): den gamle plads må ikke findes i den nuværende deltagerliste – efter en første
            # ændring i ugen er personen allerede fjernet derfra. Den gemte tilstand har til gengæld allerede beregnet
            # "første efter den gamle plads" som næste uges postmand. Den person (og dem efter i den gemte rækkefølge)
            # bruges derfor som reference ved hver ændring i ugen – også efter flere ændringer i træk.
            oe = effective(None, old['members'], old['active'])
            q = person_for(old, nxt)
            x = eff[0]
            if q in oe:
                k = oe.index(q)
                x = next((e for e in oe[k:] + oe[:k] if e in eff), eff[0])
        a = nxt - datetime.timedelta(days=7 * eff.index(x))
    return {'members': list(members), 'anchor': a, 'pin': (mon, p or 0), 'active': act}


MIGRATED_KEY = 'migrated_1361'


def migrate_from_old(c, day=None):
    """Engangsoverførsel ved opstart af v1.36.1 (#115, acceptkriterie 5: postmandsrotationen bevares; regel 2).
    Før v1.36.1 talte rotationen ALLE i rækkefølgen med – også deaktiverede. Fra v1.36.1 tæller kun aktive (regel 1).
    Står en deaktiveret person i en gammel rotation, ville denne uges postmand derfor skifte ved opdateringen. Denne uges
    postmand (beregnet som den gamle version gjorde) fastholdes derfor for ugen, og fra næste mandag følger rotationen de
    nye regler: den første efter vedkommendes plads, som stadig deltager (som ved deaktivering, regel 2–3).
    Kører kun én gang og kun for data fra før v1.36.1 (ingen pin endnu). Er alle aktive, er planen uændret."""
    if _get(c, MIGRATED_KEY):
        return False
    ids = order(c)
    done = False
    if ids and not _get(c, 'pin_week'):
        day = day or dktime.today()
        mon = dktime.monday(day)
        nxt = mon + datetime.timedelta(days=7)
        a = anchor(c)
        i = index_for(day, a, len(ids))
        p = ids[i]                                   # som v1.36.0 viste denne uge
        eff = effective(c, ids)
        if eff:
            x = next(e for e in ids[i + 1:] + ids[:i + 1] if e in eff)
            a = nxt - datetime.timedelta(days=7 * eff.index(x))
        names = {r[0]: r[1] for r in c.execute('SELECT id,display_name FROM employees')}
        # Før-planen er den, v1.36.0 faktisk viste: ALLE i den gemte rækkefølge tæller med (gennemgang AFL-116-2, P2)
        before = schedule(c, {'members': ids, 'anchor': anchor(c), 'pin': (None, 0), 'active': set(ids)}, day)
        _put(c, 'anchor', a.isoformat())
        _put(c, 'pin_week', mon.isoformat())
        _put(c, 'pin_id', p)
        after = schedule(c, _state(c), day)
        if [w['id'] for w in before] != [w['id'] for w in after] and c.execute(
                "SELECT 1 FROM sqlite_master WHERE type='table' AND name='activity_log'").fetchone():
            import activity
            activity.log(c, 'postman_changed', 'postman', 'rotation', customer='',
                         old=json.dumps([w['name'] for w in before], ensure_ascii=False),
                         new=json.dumps([w['name'] for w in after], ensure_ascii=False),
                         reason='Overført ved opdatering til v1.36.1: denne uges postmand bevaret, deaktiverede springes over fra næste mandag',
                         details={'denne uge': names.get(p, '')}, source='system', actor='', actor_kind='system')
        done = True
    _put(c, MIGRATED_KEY, '1')
    return done


def schedule(c, state, day=None, weeks=WEEKS):
    day = day or dktime.today()
    mon = dktime.monday(day)
    names = {r[0]: (r[1], bool(r[2])) for r in c.execute('SELECT id,display_name,active FROM employees')}
    out = []
    for w in range(weeks):
        d = mon + datetime.timedelta(days=7 * w)
        pid = person_for(state, d)
        iso = d.isocalendar()
        out.append({'week': iso[1], 'year': iso[0], 'monday': d.isoformat(), 'id': pid, 'name': names.get(pid, ('', False))[0] if pid else ''})
    return out


def _write(c, st, actor='', reason='', before=None):
    import activity
    old = before or _state(c)
    c.execute('DELETE FROM postman_rotation')
    c.executemany('INSERT INTO postman_rotation(pos,employee_id) VALUES(?,?)', list(enumerate(st['members'])))
    _put(c, 'anchor', st['anchor'].isoformat())
    _put(c, 'pin_week', st['pin'][0].isoformat() if st['pin'][0] else '')
    _put(c, 'pin_id', st['pin'][1] or 0)
    n = rev(c) + 1
    _put(c, 'rev', n)
    names = {r[0]: r[1] for r in c.execute('SELECT id,display_name FROM employees')}
    fmt = lambda s: json.dumps({'rækkefølge': [names.get(e, str(e)) for e in s['members']], 'startuge': s['anchor'].isoformat()}, ensure_ascii=False)
    # Gennemgang AFL-105-6 (P2): en fejl i loggen afbryder gemningen, så den omgivende transaktion ruller alt tilbage
    # (rækkefølge, startuge, pin og rev). Kun når tabellen slet ikke findes (meget gammel database uden aktivitetslog)
    # gemmes rotationen uden hændelse.
    if c.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='activity_log'").fetchone():
        activity.log(c, 'postman_changed', 'postman', 'rotation', old=fmt(old), new=fmt(st), customer='', reason=reason[:200],
                     details={'denne uge': names.get(st['pin'][1], '') if st['pin'][1] else '', 'gælder fra': (dktime.monday(dktime.today()) + datetime.timedelta(days=7)).isoformat()})
    return n


def _check_rev(c, data):
    if str(data.get('rev')) != str(rev(c)):
        raise Stale('Ugens postmand er ændret af en anden, siden siden blev hentet. Genindlæs, før du gemmer. Intet er ændret.')


class Stale(ValueError):
    """Forældet kladde (svar 409)."""


def _ids(c, raw):
    out = []
    for x in raw or []:
        try:
            eid = int(x)
        except (TypeError, ValueError):
            raise ValueError('Ugyldig medarbejder i rotationen')
        if not c.execute('SELECT 1 FROM employees WHERE id=?', (eid,)).fetchone():
            raise ValueError('Medarbejder findes ikke')
        if eid in out:
            raise ValueError('Samme person står to gange i rotationen')
        out.append(eid)
    if len(out) > 60:
        raise ValueError('For mange personer i rotationen')
    return out


def _target(c, data):
    """Den ønskede deltagerliste: {'order': [...]} (kun ny rækkefølge af de samme deltagere) eller
    {'participant': id, 'on': bool} (tilføj nederst / fjern – regel 4)."""
    cur = order(c)
    if 'participant' in data:
        eid = _ids(c, [data.get('participant')])[0]
        if data.get('on'):
            if eid in cur:
                raise ValueError('Brugeren deltager allerede')
            if eid not in _active(c):
                raise ValueError('En deaktiveret bruger kan ikke deltage')
            return cur + [eid]
        if eid not in cur:
            raise ValueError('Brugeren deltager ikke')
        return [e for e in cur if e != eid]
    new = _ids(c, data.get('order'))
    if sorted(new) != sorted(cur):
        raise ValueError('Rækkefølgen skal indeholde præcis de nuværende deltagere. Deltagelse sættes på brugerens profil.')
    return new


def preview(c, data, day=None):
    """POST /api/postman/preview – før/efter for de kommende 8 uger. Skriver intet (regel 5)."""
    before = _state(c)
    after = plan(c, _target(c, data), day)
    return {'rev': rev(c), 'stale': 'rev' in data and str(data.get('rev')) != str(rev(c)),
            'before': schedule(c, before, day), 'after': schedule(c, after, day), 'order': after['members']}


def save(c, data, actor='', day=None):
    """POST /api/postman/save – gem ny rækkefølge eller deltagelse (kun administrator, 409 ved forældet rev, log i samme
    transaktion – regel 6)."""
    _check_rev(c, data)
    before = _state(c)
    st = plan(c, _target(c, data), day)
    reason = 'Deltager tilføjet' if data.get('participant') and data.get('on') else 'Deltager fjernet' if 'participant' in data else 'Ny rækkefølge'
    n = _write(c, st, actor, reason, before)
    return {'ok': True, 'rev': n, 'schedule': schedule(c, st, day)}


def active_change(c, eid, active_after, this_person, actor='', day=None):
    """Kaldes, når en deltager deaktiveres eller genaktiveres (samme transaktion som ændringen). Regel 2–3: denne uges
    postmand bevares (this_person = beregnet FØR ændringen), og næste uge følger den nye tilstand."""
    members = order(c)
    if int(eid) not in members:
        return False
    act = _active(c)
    act = (act | {int(eid)}) if active_after else (act - {int(eid)})
    was = (act - {int(eid)}) if active_after else (act | {int(eid)})   # som før ændringen (medarbejderen er allerede opdateret)
    before = _state(c)
    before['active'] = was
    st = plan(c, members, day, active=act, this_person=this_person, old_active=was)
    _write(c, st, actor, 'Deltager deaktiveret' if not active_after else 'Deltager genaktiveret', before)
    return True


def current(db, utc_now=None):
    """Til Min side: denne uges postmand (samme for alle) og næste uges."""
    day = dktime.today(utc_now)
    with sqlite3.connect(db) as c:
        setup(c)
        st = _state(c)
        iso = day.isocalendar()
        out = {'week': iso[1], 'year': iso[0], 'configured': bool(effective(c)), 'person': None, 'next': None}
        p = person_for(st, day)
        if p:
            out['person'] = _who(c, p)
            nx = person_for(st, day + datetime.timedelta(days=7))
            out['next'] = _who(c, nx, with_photo=False) if nx else None
        return out


def config(db, utc_now=None):
    """Til Indstillinger: deltagere (fra brugerprofilerne), rækkefølge, startuge, rev og de kommende 8 uger."""
    day = dktime.today(utc_now)
    with sqlite3.connect(db) as c:
        setup(c)
        photos = {r[0] for r in c.execute('SELECT employee_id FROM employee_photos')}
        a = anchor(c)
        st = _state(c)
        people = {r[0]: {'id': r[0], 'name': r[1], 'initials': r[2] or '', 'active': bool(r[3])} for r in c.execute('SELECT id,display_name,initials,active FROM employees')}
        return {'order': order(c), 'anchor': a.isoformat(), 'anchor_week': a.isocalendar()[1], 'anchor_year': a.isocalendar()[0],
                'photos': sorted(photos), 'rev': rev(c), 'members': [dict(people[e], photo=e in photos) for e in order(c) if e in people],
                'schedule': schedule(c, st, day), 'this_week': person_for(st, day)}


def save_config(c, data):
    ids = []
    for x in data.get('order') or []:
        try:
            eid = int(x)
        except (TypeError, ValueError):
            raise ValueError('Ugyldig medarbejder i rotationen')
        if not c.execute('SELECT 1 FROM employees WHERE id=?', (eid,)).fetchone():
            raise ValueError('Medarbejder findes ikke')
        ids.append(eid)
    if len(ids) > 60:
        raise ValueError('For mange personer i rotationen')
    try:
        a = dktime.monday(datetime.date.fromisoformat(str(data.get('anchor') or DEFAULT_ANCHOR.isoformat())[:10]))
    except ValueError:
        raise ValueError('Ugyldig startuge')
    c.execute('DELETE FROM postman_rotation')
    c.executemany('INSERT INTO postman_rotation(pos,employee_id) VALUES(?,?)', list(enumerate(ids)))
    c.execute("INSERT INTO postman_settings(key,value) VALUES('anchor',?) ON CONFLICT(key) DO UPDATE SET value=excluded.value", (a.isoformat(),))
    return {'order': ids, 'anchor': a.isoformat()}


def save_photo(c, data):
    """Billede som data-URL (fra browseren). Kun JPEG/PNG/WebP, højst 400 kB. remove=True sletter billedet."""
    try:
        eid = int(data.get('id'))
    except (TypeError, ValueError):
        raise ValueError('Ugyldig medarbejder')
    if not c.execute('SELECT 1 FROM employees WHERE id=?', (eid,)).fetchone():
        raise ValueError('Medarbejder findes ikke')
    if data.get('remove'):
        c.execute('DELETE FROM employee_photos WHERE employee_id=?', (eid,))
        return {'id': eid, 'photo': False}
    raw = str(data.get('data') or '')
    if ',' in raw:
        raw = raw.split(',', 1)[1]
    try:
        blob = base64.b64decode(raw, validate=True)
    except ValueError:
        raise ValueError('Billedet kunne ikke læses')
    if not blob or len(blob) > MAX_PHOTO:
        raise ValueError('Billedet skal være mindre end 400 kB. Brug et lille profilbillede (fx 300 × 300 px).')
    mime = next((m for sig, m in _TYPES.items() if blob.startswith(sig)), '')
    if mime == 'image/webp' and blob[8:12] != b'WEBP':
        mime = ''
    if not mime:
        raise ValueError('Kun JPEG-, PNG- eller WebP-billeder')
    c.execute('INSERT INTO employee_photos(employee_id,mime,data,updated) VALUES(?,?,?,?) ON CONFLICT(employee_id) DO UPDATE SET '
              'mime=excluded.mime,data=excluded.data,updated=excluded.updated',
              (eid, mime, blob, datetime.datetime.now().isoformat(timespec='seconds')))
    return {'id': eid, 'photo': True}
