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


def current(db, utc_now=None):
    """Til Min side: denne uges postmand (samme for alle) og næste uges."""
    day = dktime.today(utc_now)
    with sqlite3.connect(db) as c:
        setup(c)
        ids, a = order(c), anchor(c)
        iso = day.isocalendar()
        out = {'week': iso[1], 'year': iso[0], 'configured': bool(ids), 'person': None, 'next': None}
        i = index_for(day, a, len(ids))
        if i is not None:
            out['person'] = _who(c, ids[i])
            out['next'] = _who(c, ids[(i + 1) % len(ids)], with_photo=False)
        return out


def config(db):
    """Til Brugeradministration: rotation, startuge og hvem der har billede."""
    with sqlite3.connect(db) as c:
        setup(c)
        photos = {r[0] for r in c.execute('SELECT employee_id FROM employee_photos')}
        a = anchor(c)
        return {'order': order(c), 'anchor': a.isoformat(), 'anchor_week': a.isocalendar()[1], 'anchor_year': a.isocalendar()[0],
                'photos': sorted(photos)}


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
