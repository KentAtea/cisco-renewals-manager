"""Navision service state per Cisco instance/serial (v1.11.9).

Source: PMC column E 'Servicetilstand', set by the team's data analyst when merging Cisco data with Navision:
  Fravalgt  – deselected in Navision (customer declined / not to be used). Must be excluded everywhere.
  Tilvalgt  – active in Navision.
  PMC       – seen in Cisco data but not found in Navision.
Cisco data itself cannot be deselected, so this state follows the instance number (preferred) or serial
number into Service, Licenser, EA Finder, KAM package, Min uge and the PMC dashboard.
"""
import sqlite3
import blanks   # #252

FRAVALGT, TILVALGT, NOT_IN_NAV = 'Fravalgt', 'Tilvalgt', 'Ikke i Navision'
MIXED = 'Blandet'
LABELS = {'fravalgt': FRAVALGT, 'tilvalgt': TILVALGT, 'pmc': NOT_IN_NAV}


def label(selection):
    """PMC 'Servicetilstand' value -> display label ('' when empty/unknown)."""
    v = str(selection or '').strip()
    return LABELS.get(v.casefold(), v)


def is_optout(selection):
    return str(selection or '').strip().casefold() == 'fravalgt'


def load(c):
    """Return (by_instance, by_serial) from the latest PMC import. Conflicting states on one key -> 'Blandet'."""
    by_inst, by_ser = {}, {}
    try:
        latest = c.execute('SELECT MAX(id) FROM pmc_imports').fetchone()[0]
        if not latest:
            return by_inst, by_ser
        rows = c.execute('SELECT instance,serial,selection FROM pmc_rows WHERE import_id=?', (latest,)).fetchall()
        cisco_inst = cisco_instances(c, [r[0] for r in rows if blanks.clean(r[2]) and str(blanks.clean(r[0]) or '').strip()])
        for inst, ser, sel in rows:
            inst, ser, sel = blanks.clean(inst), blanks.clean(ser), blanks.clean(sel)   # #252: gemt "-" = tomt felt
            st = label(sel)
            if not st:
                continue
            # #207: the serial number is only a key for rows that may be found via the serial number
            ser_k = str(ser or '').strip().upper() if serial_fallback_ok(inst, cisco_inst) else ''
            for d, k in ((by_inst, str(inst or '').strip().upper()), (by_ser, ser_k)):
                if k:
                    d[k] = st if d.get(k, st) == st else MIXED
    except sqlite3.OperationalError:
        pass
    return by_inst, by_ser


def _norm(v):
    """Same normalisation as history._norm (an instance number read from Excel can end in '.0')."""
    s = str(v or '').strip().upper()
    return s[:-2] if s.endswith('.0') and s[:-2].isdigit() else s


def cisco_instances(c, instances):
    """#207 (ejerens regel 01-11-2026): which of these PMC instance numbers belong to a line in Cisco's latest Service/
    Licenser export. Returns the normalised numbers. Only the given numbers are looked up (index on instance)."""
    want = {}
    for v in instances:
        n = _norm(v)
        if n:
            for k in {n, n + '.0', str(v).strip(), str(v).strip().upper()}:
                want[k] = n
    found, keys = set(), list(want)
    try:
        for i in range(0, len(keys), 500):
            part = keys[i:i + 500]
            found.update(want[r[0]] for r in c.execute(
                f"SELECT DISTINCT instance FROM ccwr_lines WHERE instance IN ({','.join('?' * len(part))}) "
                "AND in_latest=1 AND category IN ('service','license')", part) if r[0] in want)
    except sqlite3.OperationalError:
        return set()
    return found


def serial_fallback_ok(instance, cisco_inst):
    """#207: a PMC row may be found via its serial number only when it has no instance number, or when its own instance
    number is not in Cisco's latest export. Otherwise the row belongs to that instance, and another line with the same
    serial number (e.g. a renewed licence with a new instance number) must not borrow it."""
    i = _norm(instance)
    return not (i and i in cisco_inst)


def lookup_line(nav, line_key, instance, serial):
    """#257 del 1: Servicetilstand for netop én Cisco-linje. nav = (by_instance, by_serial[, extra]); extra kommer fra
    renewal._pmc_binding: {'line': {line_key: tilstand}, 'inst': {instansnummer: tilstand}} for de linjer og instanser, hvor
    PMC-rækken er koblet på instans + serviceniveau. Uden extra (eller for andre linjer) gælder lookup uændret. En tom tilstand
    falder tilbage til serienummeret som i lookup (instansnummeret har så ingen tilstand)."""
    extra = nav[2] if len(nav) > 2 else None
    if extra:
        if line_key in extra['line']:
            st = extra['line'][line_key]
        elif _norm(instance) in extra['inst']:
            st = extra['inst'][_norm(instance)]
        else:
            return lookup(nav[0], nav[1], instance, serial)
        if st:
            return st
        s = str(serial or '').strip().upper()
        return nav[1].get(s, '') if s else ''
    return lookup(nav[0], nav[1], instance, serial)


def lookup(by_inst, by_ser, instance, serial):
    """State for a Cisco line: the instance number wins, the serial number is the fallback."""
    i = str(instance or '').strip().upper()
    if i and i in by_inst:
        return by_inst[i]
    s = str(serial or '').strip().upper()
    if s and s in by_ser:
        return by_ser[s]
    return ''
