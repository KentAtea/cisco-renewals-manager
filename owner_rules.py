"""#229 (v1.52.0): serviceansvarlig sat manuelt for en kunde i Fornyelsesoverblikket.

Ejerens beslutninger 03-11-2026 (7 og 8) og 04-11-2026 (valg A), designspec issuecomment-6639214565:

* En manuel ansvarlig gemmes som en REGEL – ikke pr. linje. Den gælder alle kundens nuværende og fremtidige Service- og
  Licenslinjer (også minor, EA og fravalgte), indtil den ændres eller fjernes ("Brug automatisk ansvarlig").
* Reglen ligger øverst i rækkefølgen for ansvarlig: over PMC-arket, QS, samme Cisco-konto, samme kunde (#228), samme
  koncern, Kundekartoteket og tilbud. Import overskriver den aldrig (den gemmes ikke i en importeret kilde).
* "Kunde" = samme kundekort som #228 (debitors.account_cards: debitornummer via sikkert QS-match eller kortets navne/
  aliaser – aldrig navnelighed). Kan kontoen ikke kobles sikkert til et kort (valg A), gælder reglen kun den ene Cisco-
  konto (End Customer ID). Kobles kontoen senere sikkert til et kort, gælder kortets regel, hvis kortet har én; ellers
  bliver kontoens regel stående.
* Status, kommentarer, bookinger, periodehistorik og Subscriptions røres ikke. Kun renewal_rows.owner/owner_src ændres
  (afledt visning, som bygges af reglerne).
* Tabellen owner_rules kan kun tilføjes til: en ændring eller fjernelse markerer den gamle regel fjernet med tid og
  person; en trigger forhindrer sletning. Hver rettelse og fjernelse logges i aktivitetsloggen i samme transaktion.
"""
import collections
import datetime
import hashlib
import json
import sqlite3

import activity

SRC = 'Sat manuelt'          # kildeteksten ved ansvarlig (designspec afsnit 6)
SCOPES = ('card', 'account')
LINES_MAX = 1000             # højst så mange linjer i "Vis de N linjer" (antallet er altid det fulde)


class Conflict(Exception):
    """Ændret imens: forhåndsvisningen passer ikke længere (409). data = den nye forhåndsvisning."""
    def __init__(self, msg, data=None):
        super().__init__(msg)
        self.data = data or {}


STALE_MSG = 'Nogen har ændret ansvarlig for kunden, mens du havde vinduet åbent. Se den nye forhåndsvisning, og gem igen.'


def _now():
    return datetime.datetime.now().isoformat(timespec='seconds')


def setup(c):
    c.execute('CREATE TABLE IF NOT EXISTS owner_rules (id INTEGER PRIMARY KEY, scope TEXT NOT NULL, key TEXT NOT NULL, '
              "owner TEXT NOT NULL, name TEXT NOT NULL DEFAULT '', set_at TEXT, set_by TEXT NOT NULL DEFAULT '', "
              "removed_at TEXT, removed_by TEXT NOT NULL DEFAULT '')")
    # højst én gældende regel pr. kunde/konto (fjernede regler bevares som historik)
    c.execute('CREATE UNIQUE INDEX IF NOT EXISTS owner_rules_one ON owner_rules(scope,key) WHERE removed_at IS NULL')
    c.execute("CREATE TRIGGER IF NOT EXISTS owner_rules_no_delete BEFORE DELETE ON owner_rules BEGIN "
              "SELECT RAISE(ABORT,'Reglerne for serviceansvarlig kan ikke slettes'); END")


def active(c):
    """({kortnøgle: regel}, {End Customer ID: regel}) for de gældende regler. Tomt, hvis tabellen ikke findes."""
    cards, accs = {}, {}
    try:
        for r in c.execute('SELECT id,scope,key,owner,name,set_at,set_by FROM owner_rules WHERE removed_at IS NULL'):
            rule = {'id': r[0], 'scope': r[1], 'key': r[2], 'owner': r[3], 'name': r[4], 'set_at': r[5] or '', 'set_by': r[6] or ''}
            (cards if r[1] == 'card' else accs)[r[2]] = rule
    except sqlite3.OperationalError:
        pass
    return cards, accs


def effective(card_key, customer_id, cards, accs):
    """Den regel, der gælder for en Cisco-linje: kortets regel; ellers kontoens regel (valg A); ellers ingen."""
    if card_key and card_key in cards:
        return cards[card_key]
    if customer_id and customer_id in accs:
        return accs[customer_id]
    return None


def apply_rows(c, rows, acc_card, canon):
    """Til renewal._rebuild (efter den automatiske ansvarlig, før tilbuddets ansvarlige): gemmer den automatiske ansvarlige
    i owner_auto og kortets nøgle i card_key, og lægger reglerne øverst. Kun Cisco-linjer med en Cisco-konto."""
    cards, accs = active(c)
    for r in rows:
        r['owner_auto'], r['owner_auto_src'] = r.get('owner') or '', r.get('owner_src') or ''
        cid = str(r.get('customer_id') or '') if r.get('src') == 'cisco' else ''
        r['card_key'] = acc_card.get(cid, '') if cid else ''
        rule = effective(r['card_key'], cid, cards, accs) if cid else None
        if rule:
            r['owner'], r['owner_src'] = canon(rule['owner']), SRC


def apply_table(c):
    """Læg de gældende regler på det nuværende overblik (renewal_rows) uden fuld ombygning – efter gem/fjern og efter en
    ombygning, der var i gang imens (renewal._reapply). Linjer uden regel får den automatiske ansvarlige tilbage; tilbuddets
    ansvarlige (sidste udvej) genberegnes bagefter. Kaldes i en åben skrivetransaktion. Returnerer antal ændrede linjer."""
    import renewal
    cards, accs = active(c)
    try:
        rows = c.execute(
            "SELECT rid,card_key,customer_id,owner,owner_src,COALESCE(owner_base,owner),COALESCE(owner_base_src,owner_src),"
            "COALESCE(owner_auto,''),COALESCE(owner_auto_src,'') FROM renewal_rows WHERE src='cisco' AND COALESCE(customer_id,'')<>'' AND "
            "(owner_src=? OR owner_base_src=? OR card_key IN (SELECT value FROM json_each(?)) OR customer_id IN (SELECT value FROM json_each(?)))",
            (SRC, SRC, json.dumps(sorted(cards)), json.dumps(sorted(accs)))).fetchall()
    except sqlite3.OperationalError:
        return 0
    canon = renewal._employees(c)
    changed = []
    for rid, ck, cid, owner, src, base, base_src, auto, auto_src in rows:
        rule = effective(ck or '', cid or '', cards, accs)
        want = (canon(rule['owner']), SRC) if rule else (auto or '', auto_src or '')
        if want != (base or '', base_src or '') or (rule and want != (owner or '', src or '')):
            c.execute('UPDATE renewal_rows SET owner=?,owner_src=?,owner_base=?,owner_base_src=? WHERE rid=?', (want[0], want[1], want[0], want[1], rid))
            changed.append(rid)
    if changed:
        renewal.apply_quote_owners(c)   # tom igen -> tilbuddets ansvarlige som sidste udvej (som ved ombygning)
        renewal._refresh_stext(c, 'rid IN (SELECT value FROM json_each(?))', (json.dumps(changed),))
    return len(changed)


# ---------------------------------------------------------------- kunden bag en linje

def _card_names(db):
    try:
        import koncern
        return {k: g.get('display') or g.get('name') or '' for k, g in koncern._build(db)['groups'].items()}
    except Exception:
        return {}


def _employees(c):
    import home
    return home._employees(c)[1]


def target(c, db, customer_id):
    """Kunden bag en Cisco-konto: kundekortet, når kontoen er sikkert koblet (#228), ellers kun kontoen (valg A).
    Returnerer {scope, key, name, unsure, accounts, debitors} eller rejser ValueError."""
    cid = str(customer_id or '').strip()
    if not cid:
        raise ValueError('Linjen har ingen Cisco-konto. Ansvarlig kan kun rettes for linjer fra Ciscos data.')
    row = c.execute("SELECT COALESCE(card_key,''),customer FROM renewal_rows WHERE src='cisco' AND customer_id=? LIMIT 1", (cid,)).fetchone()
    if not row:
        raise ValueError('Cisco-kontoen findes ikke i Fornyelsesoverblikket.')
    ck = row[0]
    if ck:
        name = _card_names(db).get(ck) or row[1] or ''
        try:
            debs = [r[0] for r in c.execute('SELECT debitor_no FROM cust_debitors WHERE group_key=? AND removed IS NULL ORDER BY is_primary DESC,id', (ck,))]
        except sqlite3.OperationalError:
            debs = []
        return {'scope': 'card', 'key': ck, 'name': name, 'unsure': False, 'debitors': debs}
    return {'scope': 'account', 'key': cid, 'name': row[1] or '', 'unsure': True, 'debitors': []}


def _scope_rows(c, t):
    col = 'card_key' if t['scope'] == 'card' else 'customer_id'
    cols = ('rid', 'ident', 'customer', 'customer_id', 'card_key', 'category', 'product', 'serial', 'instance', 'end_iso', 'minor',
            'owner', 'owner_src', 'owner_auto', 'owner_auto_src')
    q = (f"SELECT rid,ident,customer,customer_id,COALESCE(card_key,''),category,product,serial,instance,end_iso,minor,owner,owner_src,"
         f"COALESCE(owner_auto,''),COALESCE(owner_auto_src,'') FROM renewal_rows WHERE src='cisco' AND {col}=? ORDER BY customer_id,end_iso,rid")
    return [dict(zip(cols, r)) for r in c.execute(q, (t['key'],))]


def _auto_after(c, rows, accs, cards, drop):
    """Forventet ansvarlig, når reglerne i `drop` fjernes (review AFL-247-2: for et kundekort både kortets regel og de
    kontoregler, der ligger under kortet). Øvrige regler gælder fortsat; ellers den automatiske ansvarlige; tom ->
    tilbuddets ansvarlige som sidste udvej (samme funktion som ombygningen)."""
    import pmc
    import renewal
    canon = renewal._employees(c)
    gone = {r['id'] for r in drop}
    cards = {k: v for k, v in cards.items() if v['id'] not in gone}
    accs = {k: v for k, v in accs.items() if v['id'] not in gone}
    qlinks = None
    out = []
    for r in rows:
        rule = effective(r['card_key'], r['customer_id'], cards, accs)
        if rule:
            out.append((canon(rule['owner']), SRC))
            continue
        o, s = r['owner_auto'], r['owner_auto_src']
        if not o and not r['minor']:
            if qlinks is None:
                qlinks = pmc.quote_links_c(c)
            qo = renewal.quote_owner(r, qlinks)
            if qo:
                o, s = canon(qo[0]), 'Tilbud ' + qo[1]
        out.append((o, s))
    return out


def _count(pairs):
    n = collections.Counter(o for o, _ in pairs)
    return [{'owner': o, 'n': k} for o, k in sorted(n.items(), key=lambda x: (-x[1], x[0] == '', x[0].casefold()))]


def _key(t, rules, rows, action, owner):
    h = hashlib.sha256()
    h.update(json.dumps([t['scope'], t['key'], action, owner, [[r['id'], r['owner']] for r in rules],
                         [(r['ident'], r['customer_id'], r['owner'], r['owner_src'], r['owner_auto'], r['owner_auto_src']) for r in rows]],
                        ensure_ascii=False).encode())
    return h.hexdigest()[:24]


def plan(c, db, d):
    """Forhåndsvisningen – den samme beregning, som gem bruger. d: {customer_id, action: 'set'|'auto', owner}.
    Skriver intet."""
    action = str(d.get('action') or 'set')
    if action not in ('set', 'auto'):
        raise ValueError('Ugyldig handling')
    t = target(c, db, d.get('customer_id'))
    cards, accs = active(c)
    rule = (cards if t['scope'] == 'card' else accs).get(t['key'])
    rows = _scope_rows(c, t)
    # Review AFL-247-2 (P1): en kontoregel fra før kontoen blev koblet sikkert til kortet gælder fortsat (valg A), når kortet
    # ingen regel har. Den hører nu til kunden: den vises, fjernes med "Brug automatisk ansvarlig" og erstattes af en kortregel.
    sub = []
    if t['scope'] == 'card':
        sub = [accs[cid] for cid in sorted({r['customer_id'] for r in rows}) if cid in accs]
    rules = ([rule] if rule else []) + sub
    employees = _employees(c)
    owner = str(d.get('owner') or '').strip()
    accounts = collections.OrderedDict()
    for r in rows:
        a = accounts.setdefault(r['customer_id'], {'id': r['customer_id'], 'name': r['customer'] or '', 'n': 0, 'now': collections.Counter()})
        a['n'] += 1
        a['now'][r['owner'] or ''] += 1
    out = {'scope': t['scope'], 'key': t['key'], 'name': t['name'], 'unsure': t['unsure'], 'debitors': t['debitors'],
           'rule': rule and {'owner': rule['owner'], 'set_by': rule['set_by'], 'set_at': rule['set_at']},
           'account_rules': [{'account': r['key'], 'owner': r['owner'], 'set_by': r['set_by'], 'set_at': r['set_at'],
                              'active': rule is None} for r in sub],
           'employees': employees, 'total': len(rows), 'now': _count([(r['owner'] or '', r['owner_src']) for r in rows]),
           'action': action, 'owner': owner}
    after = None
    if action == 'set' and owner:
        if owner not in employees:
            raise ValueError('Vælg en medarbejder fra listen.')
        after = [(owner, SRC) for _ in rows]
    elif action == 'auto':
        if not rules:
            raise ValueError('Kunden har ingen manuel ansvarlig.')
        after = _auto_after(c, rows, accs, cards, rules)
    if after is not None:
        change = [r for r, a in zip(rows, after) if (r['owner'] or '') != a[0] or (action == 'auto' and (r['owner_src'] or '') != a[1])]
        for r, a in zip(rows, after):
            accounts[r['customer_id']].setdefault('after', collections.Counter())[a[0]] += 1
        out['change'] = {'n': len(change), 'service': sum(1 for r in change if r['category'] == 'service'),
                         'license': sum(1 for r in change if r['category'] == 'license'),
                         'rids': [r['rid'] for r in change]}
        out['after'] = [dict(x, src=sorted({s for (o, s) in after if o == x['owner']})) for x in _count(after)]
        # samme person allerede gældende regel, eller allerede på alle linjer (designspec afsnit 3) -> intet at gemme
        # En kontoregel under kortet (AFL-247-2) kan altid gøres til kundens regel – også med samme person.
        out['nothing'] = action == 'set' and (not change) and not sub and (rule is None or rule['owner'] == owner)
        if action == 'set' and rule and rule['owner'] == owner:
            out['nothing'] = True
        src = {r['rid']: r for r in change}
        out['lines'] = [{'rid': r['rid'], 'customer': r['customer'], 'customer_id': r['customer_id'], 'category': r['category'],
                         'product': r['product'], 'serial': r['serial'], 'instance': r['instance'], 'end_iso': r['end_iso'],
                         'owner': r['owner'] or '', 'minor': r['minor']} for r in list(src.values())[:LINES_MAX]]
    out['accounts'] = [{'id': a['id'], 'name': a['name'], 'n': a['n'], 'now': _count([(o, '') for o, k in a['now'].items() for _ in range(k)]),
                        'after': _count([(o, '') for o, k in a.get('after', {}).items() for _ in range(k)]) if after is not None else None}
                       for a in accounts.values()]
    out['n_accounts'] = len(accounts)
    out['key_check'] = _key(t, rules, rows, action, owner)
    out['_rule_ids'] = [r['id'] for r in rules]
    return out


def _summary(counts):
    return ', '.join(f"{x['owner'] or 'ingen'} ({x['n']})" for x in counts)


def save(db, d, actor=''):
    """Gem (action 'set') eller fjern (action 'auto') kundens regel. Planen beregnes igen inde i skrivelåsen; passer
    kontrolnøglen ikke (ændret imens), gemmes intet (Conflict med den nye forhåndsvisning). Alt eller intet: regel,
    overblik og aktivitetslog i samme transaktion."""
    import renewal
    renewal.rebuild(db)
    action = str(d.get('action') or 'set')
    c = sqlite3.connect(db, timeout=30, isolation_level=None)
    try:
        c.execute('BEGIN IMMEDIATE')
        p = plan(c, db, d)
        ids = p.pop('_rule_ids')
        if p['key_check'] != str(d.get('key_check') or ''):
            raise Conflict(STALE_MSG, p)
        if action == 'set' and (not p['owner'] or p.get('nothing')):
            raise ValueError('Der er intet at gemme.' if p['owner'] else 'Vælg en ny serviceansvarlig.')
        now = _now()
        old = ([p['rule']['owner'] + ' (sat manuelt)'] if p['rule'] else []) + \
              [f"{a['owner']} (sat manuelt for Cisco-konto {a['account']})" for a in p['account_rules']]
        # Kundens gældende regel og – for et kundekort – kontoreglerne under kortet (review AFL-247-2) fjernes/erstattes samlet
        c.execute('UPDATE owner_rules SET removed_at=?,removed_by=? WHERE removed_at IS NULL AND id IN (SELECT value FROM json_each(?))',
                  (now, actor or '', json.dumps(ids)))
        if action == 'set':
            c.execute('INSERT INTO owner_rules(scope,key,owner,name,set_at,set_by) VALUES(?,?,?,?,?,?)',
                      (p['scope'], p['key'], p['owner'], p['name'], now, actor or ''))
        renewal._mark(c, 'ownerrules', p['key'])   # en ombygning, der kører imens, lægger reglerne på bagefter
        n = apply_table(c)
        activity.log(c, 'owner_rule_set' if action == 'set' else 'owner_rule_removed', 'customer',
                     ('card:' if p['scope'] == 'card' else 'account:') + p['key'], field='owner',
                     old=('; '.join(old) if old else _summary(p['now'])),
                     new=(p['owner'] if action == 'set' else _summary(p['after'])), customer=p['name'],
                     details={'scope': p['scope'], 'lines': p['change']['n'], 'total': p['total'], 'accounts': p['n_accounts'],
                              'removed_rules': len(ids)},
                     actor=actor or None)
        c.execute('COMMIT')
    except BaseException:
        if c.in_transaction:
            c.execute('ROLLBACK')
        raise
    finally:
        c.close()
    renewal._changed(db)
    return {'ok': True, 'scope': p['scope'], 'name': p['name'], 'owner': p['owner'], 'changed': p['change']['n'], 'applied': n,
            'rids': p['change']['rids'], 'after': p.get('after')}
