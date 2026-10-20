"""Which Cisco lines are covered by an Enterprise Agreement (v1.11.11).

A line covered by an EA is renewed through the EA (True Forward / EA renewal), so it must not show up as an
ordinary renewal in Fornyelsesoverblik (PMC), Min uge or 'Spørg Renewal-data'.

Signals, all from the latest CCW-R import (strongest first):
  1. The line itself is an EA subscription   (Product /Offer Name like 'E3-N-…', 'Enterprise Agreement').
  2. Related Subscription ID points to an EA subscription.
  3. Service Level/Offer Type = EAEMB          (support embedded in an EA – Services EA).
  4. 'Next True Forward' has a value           (True Forward exists only in EA).
A PMC line is matched on instance number, then serial number; PMC's own 'D Service Level' = EAEMB also counts.
"""
import sqlite3, json, re

EA_SUB_RX = re.compile(r'^E3-|\bEA ?3|\bEA3\b|\bELA|ENTERPRISE AGREEMENT|^EA-|\bEA\b')
EA_TYPE_RX = [('Networking EA', re.compile(r'^E3-N|NETWORK|DNA|\bN-')), ('Security EA', re.compile(r'^E3-S|SECUR|\bS-')),
              ('Collaboration EA', re.compile(r'^E3-C|COLLAB|WEBEX|FLEX')), ('Data Center EA', re.compile(r'^E3-D|DATA ?CENTER|\bDC\b'))]
ACTIVE = ('ACTIVE', 'OVERDUE', 'SIGNED', '')
SERVICES = 'Services EA (EAEMB)'


def _ea_type(text):
    return next((t for t, rx in EA_TYPE_RX if rx.search(text)), 'EA')


def load(c):
    """Return (by_instance, by_serial): key -> short label such as 'Networking EA · Sub123'."""
    by_inst, by_ser = {}, {}
    try:
        rows = c.execute("SELECT category,product,service_level,description,contract_id,related_sub_id,status,instance,serial,"
                         "COALESCE(json_extract(raw,'$.\"Next True Forward\"'),'') FROM ccwr_lines WHERE in_latest=1").fetchall()
    except sqlite3.OperationalError:
        return by_inst, by_ser
    subs = {}
    for cat, prod, lvl, desc, contract, rel, status, inst, ser, ntf in rows:
        contract = str(contract or '').strip()
        offer = ' '.join(str(x or '') for x in (prod, lvl, desc)).upper()
        is_sub = cat == 'subscription' or contract.upper().startswith(('SUB', 'SR'))
        if contract and is_sub and EA_SUB_RX.search(offer) and str(status or '').upper() in ACTIVE:
            subs.setdefault(contract, _ea_type(offer))
    for cat, prod, lvl, desc, contract, rel, status, inst, ser, ntf in rows:
        contract = str(contract or '').strip()
        rel = str(rel or '').strip()
        label = ''
        if contract in subs:
            label = f'{subs[contract]} · {contract}'
        elif rel in subs:
            label = f'{subs[rel]} · {rel}'
        elif str(lvl or '').strip().upper() == 'EAEMB':
            label = SERVICES
        elif str(ntf or '').strip() not in ('', '-', '--'):
            label = 'EA (True Forward)'
        if not label:
            continue
        for d, k in ((by_inst, str(inst or '').strip().upper()), (by_ser, str(ser or '').strip().upper())):
            if k and k not in d:
                d[k] = label
    return by_inst, by_ser


def lookup(by_inst, by_ser, instance, serial, service_level=''):
    if str(service_level or '').strip().upper() == 'EAEMB':
        return SERVICES
    i = str(instance or '').strip().upper()
    if i and i in by_inst:
        return by_inst[i]
    s = str(serial or '').strip().upper()
    if s and s in by_ser:
        return by_ser[s]
    return ''
