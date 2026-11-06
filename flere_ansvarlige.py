"""#235 (v1.53.0): Datakontrol – kunder med flere serviceansvarlige. Kun aflæsning.

Ejerens beslutninger 04-11-2026 (issue #235, krav 1–8 og linjegrundlaget) og designspec issuecomment-6641808414:

* Grundlaget er alle kundens AKTUELLE Service- og Licenslinjer i Fornyelsesoverblikket (renewal_rows med src='cisco' –
  bygget af Ciscos seneste eksport, også minor, EA og fravalgte og også udløb mere end 12 måneder fremme). Samme linjer,
  som #229's vindue retter. Periodehistorik og Subscriptions er ikke med.
* "Samme kunde" = samme kundekort som #228/#229 (renewal_rows.card_key fra debitors.account_cards: debitornummer via sikkert
  QS-match, kortets navne/godkendte aliaser). Konti, der ikke er koblet sikkert til et kort, indgår ikke. Aldrig navnelighed.
* En kunde vises, når linjerne har mindst to FORSKELLIGE NAVNGIVNE serviceansvarlige. Linjer uden ansvarlig tæller ikke som
  en ekstra ansvarlig, men vises særskilt.
* Rettelse sker kun med #229's fælles funktion (owner_rules / window.crmOwner) – intet rettes her.
* Læser det senest byggede overblik og skriver aldrig i databasen (en GET-rute bygger ikke overblikket – som Kundematch).
"""
import collections
import datetime
import sqlite3

CATS = ('service', 'license')


def _ro(db):
    """Skrivebeskyttet forbindelse (som qs._ro): listen kan aldrig skrive i databasen."""
    return sqlite3.connect('file:' + str(db) + '?mode=ro', uri=True, timeout=30)


def _card_names(db):
    import owner_rules
    return owner_rules._card_names(db)


def _debitors(c):
    out = collections.defaultdict(list)
    try:
        for g, no in c.execute('SELECT group_key,debitor_no FROM cust_debitors WHERE removed IS NULL ORDER BY is_primary DESC,id'):
            out[g].append(no)
    except sqlite3.OperationalError:
        pass
    return out


def _order(owners):
    """Navngivne ansvarlige med antal linjer – flest først, så navn."""
    return [{'owner': o, 'n': n} for o, n in sorted(owners.items(), key=lambda x: (-x[1], x[0].casefold()))]


def _qs_saved(c):
    """#256: er der gemt en QS-fil? (Kun en gemt import tæller – ikke en forhåndsvisning.)"""
    try:
        return c.execute('SELECT 1 FROM qs_imports LIMIT 1').fetchone() is not None
    except sqlite3.OperationalError:
        return False


def customers(db, _info=None):
    """Alle kunder med mindst to forskellige navngivne serviceansvarlige. Returnerer (rækker, har_data, forældet).
    _info (#256): en dict, der får has_cards (mindst én linje er koblet sikkert til et kundekort) og qs_saved."""
    info = _info if _info is not None else {}
    info.update(has_cards=False, qs_saved=False)
    try:
        c = _ro(db)
    except sqlite3.OperationalError:
        return [], False, False
    try:
        try:
            rows = c.execute("SELECT COALESCE(card_key,''),COALESCE(customer_id,''),COALESCE(customer,''),category,TRIM(COALESCE(owner,'')) "
                             "FROM renewal_rows WHERE src='cisco' AND category IN ('service','license')").fetchall()
        except sqlite3.OperationalError:
            return [], False, False
        has_data = bool(rows)
        info['qs_saved'] = _qs_saved(c)
        stale = False
        try:
            import debitors
            stale = bool(debitors.overview_stale(c))
        except Exception:
            stale = False
        debs = _debitors(c)
    finally:
        c.close()
    cards = {}
    info['has_cards'] = any(r[0] for r in rows)   # uden kundekort kan kontrollen ikke finde nogen kunde (#256, krav 4)
    for ck, cid, cname, cat, owner in rows:
        if not ck:
            continue   # kontoen er ikke koblet sikkert til et kundekort – indgår ikke (krav 4)
        g = cards.setdefault(ck, {'owners': collections.Counter(), 'none': 0, 'service': 0, 'license': 0,
                                  'accounts': collections.OrderedDict()})
        if owner:
            g['owners'][owner] += 1
        else:
            g['none'] += 1
        g[cat] += 1
        g['accounts'].setdefault(cid, cname)
    names = None
    out = []
    for ck, g in cards.items():
        if len(g['owners']) < 2:
            continue   # højst én navngiven ansvarlig – "uden ansvarlig" tæller aldrig som en ekstra (krav 3)
        if names is None:
            names = _card_names(db)
        accs = [{'id': a, 'name': n} for a, n in sorted(g['accounts'].items(), key=lambda x: (x[1].casefold(), x[0]))]
        out.append({'key': ck, 'name': names.get(ck) or (accs[0]['name'] if accs else ck), 'debitors': debs.get(ck, []),
                    'accounts': accs, 'n_accounts': len(accs), 'customer_id': accs[0]['id'] if accs else '',
                    'owners': _order(g['owners']), 'none': g['none'], 'total': g['service'] + g['license'],
                    'service': g['service'], 'license': g['license']})
    out.sort(key=lambda r: (-r['total'], r['name'].casefold(), r['key']))
    return out, has_data, stale


def _match(r, q):
    q = q.casefold()
    hay = [r['name']] + r['debitors'] + [a['name'] for a in r['accounts']] + [a['id'] for a in r['accounts']] + [o['owner'] for o in r['owners']]
    return any(q in str(x).casefold() for x in hay)


def report(db, q='', offset=0, limit=100):
    """Svaret til siden: count = antal kunder i kontrollen (mærket), total = antal efter søgning, rows = siden."""
    info = {}
    rows, has_data, stale = customers(db, info)
    q = str(q or '').strip()
    shown = [r for r in rows if _match(r, q)] if q else rows
    offset = max(0, int(offset or 0))
    return {'count': len(rows), 'total': len(shown), 'offset': offset, 'rows': shown[offset:offset + limit], 'q': q,
            'has_data': has_data, 'stale': stale, 'checked': datetime.datetime.now().isoformat(timespec='seconds'),
            'has_cards': info['has_cards'], 'qs_saved': info['qs_saved']}   # #256: uden kundekort siger siden, at kontrollen kræver QS
