"""#183 (v1.40.0): ny startkode til en administrator, der har glemt sin adgangskode.

Køres på selve pc'en fra programmets mappe:
    python tools/nulstil_admin.py ANDA            (initialerne på administratoren)
    python tools/nulstil_admin.py ANDA --db <sti til renewals.db>

Værktøjet kræver adgang til pc'ens filer – samme grænse som for databasen selv: login beskytter ikke data mod en person,
der allerede kan læse pc'ens filer. Den gamle adgangskode holder op med at virke, og administratorens åbne sessioner lukkes
ved næste kald (også mens programmet kører). Startkoden vises kun her og udløber efter 7 dage. Ændringen skrives i
aktivitetsloggen (aldrig selve koden). Kun administratorer kan nulstilles her; andre får ny startkode af en administrator.
"""
import argparse
import sqlite3
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
import activity  # noqa: E402
import auth  # noqa: E402


def main(argv=None):
    ap = argparse.ArgumentParser(description='Ny startkode til en administrator (lokal login, #183).')
    ap.add_argument('initialer')
    ap.add_argument('--db', default=str(ROOT / 'renewals.db'))
    a = ap.parse_args(argv)
    db = Path(a.db)
    if not db.is_file():
        print(f'Databasen findes ikke: {db}')
        return 2
    c = sqlite3.connect(str(db), timeout=30, isolation_level=None)
    try:
        auth.setup(c)
        key = a.initialer.strip().casefold()
        match = [e for e in auth._employees(c) if e['active'] and e['initials'].casefold() == key]
        if len(match) != 1:
            print('Ingen entydig aktiv medarbejder med de initialer.')
            return 1
        e = match[0]
        if not e['is_admin']:
            print(f'{e["initials"]} er ikke administrator. Bed en administrator om en ny startkode i Brugeradministration.')
            return 1
        c.execute('BEGIN IMMEDIATE')
        try:
            activity.set_context('nulstil_admin.py', 'system')
            if auth._row(c, e['id']):
                e, code, _ = auth.reset_login(c, e['id'], 'nulstil_admin.py')
            else:
                e, code = auth.create_login(c, e['id'], 'nulstil_admin.py')
            activity.log(c, 'login_reset', 'user', str(e['id']), ref=e['initials'], source='system', details={'værktøj': 'tools/nulstil_admin.py'})
            c.execute('COMMIT')
        except Exception:
            if c.in_transaction:
                c.execute('ROLLBACK')
            raise
    finally:
        c.close()
    print(f'Ny startkode til {e["name"]} ({e["initials"]}): {code}')
    print(f'Koden vises kun nu og udløber om {auth.START_DAYS} dage. Log ind med den, og vælg en ny adgangskode.')
    return 0


if __name__ == '__main__':
    sys.exit(main())
