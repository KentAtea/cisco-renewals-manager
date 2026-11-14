"""Hovedkontrakter fra Navision (#295 afsnit B, B1 – krav 13 og 15; reglen for "nyeste" genbruges af B2, krav 16).

Kilden er reserveløsningen i issuet: QS-filens fem `SP_MainContract…`-kolonner pr. linje (qs.MAIN_FIELDS). Modulet skriver
intet; det læser kun de gemte QS-linjer.

- En Cisco-linje har hovedkontrakten fra den QS-linje, den er sikkert koblet til (renewal_rows.qs_id, #214 Valg A). Aldrig
  ud fra navn eller debitornummer.
- Kontraktens egne felter (startdato, Faktureres til, Ændringsstatus) regnes af de QS-linjer fra den NYESTE QS-import, der har
  kontraktnummeret. Står der forskellige værdier for samme kontrakt, bruges feltet ikke (intet gættes) – kontraktnummeret vises
  stadig. Udløbsdatoen hører til linjen (ejerens fund 12-11-2026) og må være forskellig.
- Åben = Ændringsstatus "Åben" (afklaret 12-11-2026). Nyeste = blandt de åbne kontrakter den seneste startdato, ved samme
  startdato det højeste kontraktnummer (som tal). En kontrakt med modstridende felter eller uden startdato kan ikke blive nyeste.
"""
import collections
import re
import sqlite3

import blanks

OPEN_STATUS = 'åben'
CONTRACT_FIELDS = ('main_start', 'main_billto', 'main_status')
FIELD_LABELS = {'main_start': 'startdato', 'main_billto': 'Faktureres til', 'main_status': 'Ændringsstatus'}
NONE_LABEL = 'Ingen hovedkontrakt'


def clean(v):
    return str(blanks.clean(str(v or '').strip()) or '')


def _iso(v):
    import qs
    x = qs.iso(v)
    return x or ''   # tom eller ulæselig dato = ukendt (gør aldrig linjen ugyldig)


def num_value(no):
    """Kontraktnummeret som tal til "højeste nummer" (foranstillede nuller tæller ikke). Uden cifre: -1."""
    d = re.sub(r'\D', '', str(no or ''))
    return int(d) if d else -1


def _has(c):
    try:
        cols = {r[1] for r in c.execute('PRAGMA table_info(qs_lines)')}
    except sqlite3.OperationalError:
        return False
    return 'main_no' in cols


def line_values(c):
    """{qs_lines.id: (kontraktnr., udløbsdato ISO)} for de QS-linjer, der har et kontraktnummer."""
    if not _has(c):
        return {}
    out = {}
    for i, no, exp in c.execute("SELECT id,main_no,main_expiry FROM qs_lines WHERE COALESCE(main_no,'')<>''"):
        no = clean(no)
        if no:
            out[i] = (no, _iso(exp))
    return out


def contracts(c):
    """{kontraktnr.: {'no', 'start', 'billto', 'status', 'open', 'conflict': [felter], 'known': bool}} – kontraktens felter
    fra den nyeste QS-import. 'known' = kontrakten står i den nyeste import."""
    if not _has(c):
        return {}
    try:
        top = c.execute('SELECT MAX(id) FROM qs_imports').fetchone()[0]
    except sqlite3.OperationalError:
        top = None
    vals = collections.defaultdict(lambda: {f: set() for f in CONTRACT_FIELDS})
    allno = set()
    for no, last, start, billto, status in c.execute(
            "SELECT main_no,last_import,main_start,main_billto,main_status FROM qs_lines WHERE COALESCE(main_no,'')<>''"):
        no = clean(no)
        if not no:
            continue
        allno.add(no)
        if top is None or last != top:
            continue
        v = vals[no]
        for f, x in (('main_start', _iso(start)), ('main_billto', clean(billto)), ('main_status', clean(status))):
            if x:
                v[f].add(x)
    out = {}
    for no in allno:
        v = vals.get(no)
        d = {'no': no, 'start': '', 'billto': '', 'status': '', 'conflict': [], 'known': v is not None}
        if v is not None:
            for f, key in (('main_start', 'start'), ('main_billto', 'billto'), ('main_status', 'status')):
                if len(v[f]) > 1:
                    d['conflict'].append(f)
                elif v[f]:
                    d[key] = next(iter(v[f]))
        d['open'] = d['status'].casefold() == OPEN_STATUS
        out[no] = d
    return out


def newest(nos, info):
    """Den nyeste åbne kontrakt blandt `nos` (krav 16) – eller '' (ingen åben kontrakt med kendt startdato)."""
    cand = [info[n] for n in set(nos) if n in info and info[n]['open'] and info[n]['start'] and not info[n]['conflict']]
    if not cand:
        return ''
    return max(cand, key=lambda d: (d['start'], num_value(d['no']), d['no']))['no']


def order(nos, info):
    """Kontrakterne i visningsrækkefølge: nyeste først, derefter seneste startdato og højeste nummer; ukendte sidst."""
    def key(n):
        d = info.get(n) or {}
        return (bool(d.get('start')), d.get('start') or '', num_value(n), n)
    return sorted(set(nos), key=key, reverse=True)


def conflict_text(d):
    if not d or not d.get('conflict'):
        return ''
    names = [FIELD_LABELS[f] for f in d['conflict']]
    what = names[0] if len(names) == 1 else ', '.join(names[:-1]) + ' og ' + names[-1]
    return f'QS-linjerne har forskellig {what} for hovedkontrakt {d["no"]} – feltet bruges ikke.'


# ---------------------------------------------------------------- B2: forslaget på gentegningskladde og tilbud (krav 16–17)
# Kun visning. Brugeren skriver selv nummeret i Navision; Navision-udtrækket er uændret (krav 17). Ejerens beslutning
# 10-11-2026: ligger linjerne på flere hovedkontrakter, er forslaget stadig DEBITORENS nyeste. Ejerens beslutning AFL-I295-16
# (14-11-2026, krav 11): en spærret debitor får forslaget med en tydelig advarsel – det blokerer intet og flytter intet.
# Kendt begrænsning (reserveløsningen): kun kontrakter med mindst én QS-linje kan blive "nyeste".

def debitor_contracts(c):
    """{debitornr.: {kontraktnr., …}} – de kontrakter, der står på debitorens QS-linjer i den nyeste QS-import."""
    if not _has(c):
        return {}
    try:
        top = c.execute('SELECT MAX(id) FROM qs_imports').fetchone()[0]
    except sqlite3.OperationalError:
        return {}
    out = collections.defaultdict(set)
    for no, kno in c.execute("SELECT debitor_no,main_no FROM qs_lines WHERE last_import=? AND COALESCE(main_no,'')<>''", (top,)):
        no, kno = clean(no), clean(kno)
        if no and kno:
            out[no].add(kno)
    return out


def suggest(c, nos):
    """Forslaget pr. debitor: {debitornr.: {'debitor', 'name', 'newest', 'start', 'blocked', 'contracts', 'reason'}}.
    'newest' er tom, når debitoren ingen åben hovedkontrakt med kendt startdato har; 'reason' forklarer så hvorfor.
    'blocked' er Navisions Spærret-tekst (tom = ikke spærret, kundekort.blocked_value). Kun læsning."""
    import kundekort
    info = contracts(c)
    per = debitor_contracts(c)
    reg = kundekort._registry(c)
    out = {}
    for no in sorted({clean(n) for n in nos if clean(n)}):
        mine = per.get(no, set())
        new = newest(mine, info)
        if new:
            reason = ''
        elif not mine:
            reason = f'Debitor {no} har ingen hovedkontrakt i QS-filen.'
        else:
            reason = (f'Debitor {no} har ingen åben hovedkontrakt i QS-filen (Ændringsstatus "Åben" med kendt startdato). '
                      'Skriv selv nummeret i Navision.')
        d = reg.get(no) or {}
        out[no] = {'debitor': no, 'name': d.get('name', ''), 'newest': new, 'start': (info.get(new) or {}).get('start', '') if new else '',
                   'blocked': d.get('blocked', ''), 'contracts': len(mine), 'reason': reason}
    return out


def known(c):
    """True, når QS-filen har givet mindst én hovedkontrakt (ellers "Hovedkontrakt kommer, når Navision-data er indlæst")."""
    if not _has(c):
        return False
    return c.execute("SELECT 1 FROM qs_lines WHERE COALESCE(main_no,'')<>'' LIMIT 1").fetchone() is not None
