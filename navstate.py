"""Navision service state per Cisco instance/serial (v1.11.9).

Source: PMC column E 'Servicetilstand', set by the team's data analyst when merging Cisco data with Navision:
  Fravalgt  – deselected in Navision (customer declined / not to be used). Must be excluded everywhere.
  Tilvalgt  – active in Navision.
  PMC       – seen in Cisco data but not found in Navision.
Cisco data itself cannot be deselected, so this state follows the instance number (preferred) or serial
number into Service, Licenser, EA Finder, KAM package, Min uge and the PMC dashboard.
"""
import sqlite3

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
        for inst, ser, sel in c.execute('SELECT instance,serial,selection FROM pmc_rows WHERE import_id=?', (latest,)):
            st = label(sel)
            if not st:
                continue
            for d, k in ((by_inst, str(inst or '').strip().upper()), (by_ser, str(ser or '').strip().upper())):
                if k:
                    d[k] = st if d.get(k, st) == st else MIXED
    except sqlite3.OperationalError:
        pass
    return by_inst, by_ser


def lookup(by_inst, by_ser, instance, serial):
    """State for a Cisco line: the instance number wins, the serial number is the fallback."""
    i = str(instance or '').strip().upper()
    if i and i in by_inst:
        return by_inst[i]
    s = str(serial or '').strip().upper()
    if s and s in by_ser:
        return by_ser[s]
    return ''
