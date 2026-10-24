"""#54 (v1.40.0): fjern importerede EA-data sikkert – uden at påvirke resten af databasen.

Ejerens beslutning 24-10-2026 (afgrænsning godkendt efter Fejlretterens kontrol af sporbarheden):
* Man kan fjerne alt importeret EA-data i et datasæt eller udvalgte importer – men KUN poster, der med sikkerhed
  udelukkende stammer fra dem. Alt med manuelle rettelser, noter, opgaver eller andre kilder bevares og vises som
  "bevaret" med en begrundelse. Der gættes ikke, og intet matches på navn.
* En post, der bevares, ændres ikke (ingen delvis tilbagerulning af felter). Der findes ingen feltvis historik, så en
  tidligere værdi kan ikke genskabes sikkert.

Sporbarheden (kun eaa_-tabellerne; Cisco/Renewal, tilbud, statusser, brugere og indstillinger røres aldrig):
* eaa_imports: én række pr. import (filnavn, tidspunkt). Fjernede importer markeres (removed) – rækken slettes ikke.
* Kilden på en post (src/prov) = {'file', 'imported', ...} og fra v1.40.0 også 'import_id'. Kilde → import sker på
  import_id eller på (filnavn + tidspunkt) – aldrig på filnavn eller kundenavn alene. Er parret ikke entydigt, er kilden
  ukendt, og posten bevares.
* eaa_customers/eaa_opps: created = den import, der oprettede posten; updated = seneste ændring (import eller manuel).
  manual = felter rettet i programmet.
* eaa_agreements: prov = alle kilder på tværs af importer (højst 50 – en afkortet liste bevares altid).
* eaa_mapregs/eaa_umbrella: kun seneste import (src). En tidligere import kan have leveret samme post uden at efterlade
  spor. Posten fjernes derfor kun, når ingen anden (ikke valgt, ikke fjernet) import er ældre end kildeimporten.
* eaa_activities: oprettes kun manuelt – fjernes aldrig.
* eaa_raw: præcis pr. import (import_id).

Udførelse: forhåndsvisning med kontrolnøgle → (sikkerhedskopi i app.py) → én transaktion med ny beregning og kontrol af
nøglen → markering af importerne og én hændelse i aktivitetsloggen i samme transaktion. Alt eller intet."""
import datetime
import hashlib
import json
import sqlite3

import activity
import ea_accounts as eaa
import ea_import

TABLES = ('eaa_customers', 'eaa_agreements', 'eaa_opps', 'eaa_mapregs', 'eaa_umbrella')
LABELS = {'eaa_customers': 'Kunder', 'eaa_agreements': 'Aftaler', 'eaa_opps': 'Muligheder', 'eaa_mapregs': 'Registreringer (Account Mapping)',
          'eaa_umbrella': 'Umbrella-rækker', 'eaa_raw': 'Rå kilderækker (salg og ikke-importerede rækker)'}
SHOW = 25          # eksempler pr. liste i forhåndsvisningen
PROV_MAX = 50      # ea_import gemmer højst 50 kilder pr. aftale


class Stale(ValueError):
    """Grundlaget er ændret siden forhåndsvisningen (svar 409). Intet er ændret."""


def setup(c):
    """Kolonnerne format/removed/removed_by/remove_reason på eaa_imports oprettes i ea_accounts.setup (kun tilføjelser)."""
    eaa.setup(c)


def _j(v, default):
    try:
        x = json.loads(v) if isinstance(v, str) else v
        return default if x is None else x
    except (ValueError, TypeError):
        return default


def _now():
    return datetime.datetime.now().isoformat(timespec='seconds')


# ---------------------------------------------------------------- importer
def _imports(c, scope):
    rows = c.execute('SELECT id,filename,imported,by_profile,summary,format,removed,removed_by,remove_reason FROM eaa_imports WHERE scope=? '
                     'ORDER BY id', (scope,)).fetchall()
    return [{'id': r[0], 'filename': r[1], 'imported': r[2], 'by': r[3], 'summary': _j(r[4], {}), 'format': r[5] or '',
             'removed': r[6] or '', 'removed_by': r[7] or '', 'remove_reason': r[8] or ''} for r in rows]


class _Resolver:
    """Kilde → import. Kun import_id eller et entydigt (filnavn, tidspunkt)-par; ellers None (ukendt)."""

    def __init__(self, imps):
        self.ids = {i['id'] for i in imps}
        pairs = {}
        for i in imps:
            pairs.setdefault((i['filename'], i['imported']), []).append(i['id'])
        self.pairs = {k: v[0] for k, v in pairs.items() if len(v) == 1}

    def __call__(self, src):
        s = _j(src, {})
        if not isinstance(s, dict):
            return None
        iid = s.get('import_id')
        if isinstance(iid, int) and iid in self.ids:
            return iid
        return self.pairs.get((s.get('file'), s.get('imported')))


def _format_label(c, scope, imp, resolve):
    """Filtypen: gemt ved importen (fra v1.40.0) – ellers udledt af fanenavnene i postenes kilder (samme genkendelse som
    importen). Kan den ikke udledes, står den som ukendt."""
    if imp['format']:
        return {'A': 'EA Account Mapping', 'B': 'Kunde attackliste FY27'}.get(imp['format'], imp['format'])
    sheets = set()
    for t, col in (('eaa_customers', 'src'), ('eaa_opps', 'src'), ('eaa_mapregs', 'src'), ('eaa_umbrella', 'src'), ('eaa_agreements', 'prov')):
        for (v,) in c.execute(f'SELECT {col} FROM {t} WHERE scope=?', (scope,)):
            for s in (_j(v, []) if col == 'prov' else [_j(v, {})]):
                if isinstance(s, dict) and resolve(s) == imp['id'] and s.get('sheet'):
                    sheets.add(s['sheet'])
    for (sh,) in c.execute('SELECT DISTINCT sheet FROM eaa_raw WHERE scope=? AND import_id=?', (scope, imp['id'])):
        sheets.add(sh)
    if not sheets:
        return 'Ukendt filtype'
    fmt, label = ea_import.detect_format([{'name': s} for s in sheets])
    return f'{label} (udledt af fanenavnene)' if fmt else 'Ukendt filtype'


def imports(db, scope='real'):
    """Listen til brugeren: alle importer i datasættet med filtype, filnavn, tidspunkt, profil og om de er fjernet."""
    scope = eaa._scope(scope)
    with sqlite3.connect(db) as c:
        setup(c)
        imps = _imports(c, scope)
        resolve = _Resolver(imps)
        out = []
        for i in reversed(imps):
            out.append({'id': i['id'], 'filename': i['filename'], 'imported': i['imported'], 'by': i['by'],
                        'format_label': _format_label(c, scope, i, resolve), 'removed': i['removed'], 'removed_by': i['removed_by'],
                        'remove_reason': i['remove_reason'], 'summary': {k: v for k, v in i['summary'].items() if isinstance(v, int)}})
    return {'scope': scope, 'imports': out}


# ---------------------------------------------------------------- vurdering
def _classify(c, scope, ids):
    """Hvad der fjernes, og hvad der bevares (med årsag), når importerne ids fjernes. Ændrer intet."""
    imps = _imports(c, scope)
    by_id = {i['id']: i for i in imps}
    ids = sorted({int(x) for x in ids})
    if not ids:
        raise ValueError('Vælg mindst én import')
    for i in ids:
        if i not in by_id:
            raise ValueError('En valgt import findes ikke i datasættet')
        if by_id[i]['removed']:
            raise ValueError(f'Importen "{by_id[i]["filename"]}" er allerede fjernet')
    S = set(ids)
    R = {i['id'] for i in imps if i['removed']}                 # tidligere fjernede importer tæller som "væk"
    gone = S | R
    others = [i for i in imps if i['id'] not in gone]            # importer, der bliver tilbage
    resolve = _Resolver(imps)
    times_gone = {by_id[i]['imported'] for i in gone}
    times_other = {i['imported'] for i in others}
    t_gone = times_gone - times_other                            # et tidspunkt delt med en anden import er ikke entydigt

    # Review AFL-106-4: tidsstemplet på en import (og på posterne) er tidspunktet for FORHÅNDSVISNINGEN – ikke for
    # gemningen. En forhåndsvisning kan gemmes efter en anden import. Rækkefølgen vurderes derfor efter importens
    # løbenummer (eaa_imports.id = gemmerækkefølgen); et tidsstempel oversættes kun til de importer, der har netop det.
    ids_at = {}
    for i in imps:
        ids_at.setdefault(i['imported'], []).append(i['id'])

    def overlap(*times):
        """Review AFL-106-2/-4: kun oprettelse (created) og seneste ændring (updated/src) er gemt. En import, der bliver
        tilbage, og som er GEMT mellem den første og den sidste import, der rørte posten, kan have leveret samme post uden
        at efterlade spor. Kan et tidspunkt ikke føres tilbage til en import, kan det heller ikke udelukkes."""
        ids = []
        for t in times:
            hit = ids_at.get(t) if t else None
            if not hit:
                return bool(others)
            ids += hit
        lo, hi = min(ids), max(ids)
        return any(lo <= o['id'] <= hi for o in others)

    def earliest_ok(iid):
        """Ingen import, der bliver tilbage, er GEMT før kildeimporten (lavere løbenummer) – så kan ingen af dem have
        leveret posten først. En import gemt senere, der rørte posten, ville have overskrevet kilden (src)."""
        return iid in by_id and not any(o['id'] < iid for o in others)

    remove = {t: [] for t in TABLES}
    kept, labels = [], {}

    def keep(table, rid, label, reason):
        kept.append({'table': table, 'id': rid, 'label': label, 'reason': reason})

    c.row_factory = sqlite3.Row
    custs = {r['id']: dict(r) for r in c.execute('SELECT id,name,source,src,created,updated,manual,card,mapping FROM eaa_customers WHERE scope=?', (scope,))}
    cname = lambda cid: (custs.get(cid) or {}).get('name') or f'kunde #{cid}'

    # Registreringer og umbrella: kun seneste kilde er kendt
    for table, label_of in (('eaa_mapregs', lambda r: f"{cname(r['customer_id'])} · registrering{(' (slut ' + r['end'] + ')') if r['end'] else ''}"),
                            ('eaa_umbrella', lambda r: f"{cname(r['customer_id']) if r['customer_id'] else (r['customer_raw'] or 'uden kunde')} · {r['product']}")):
        cols = 'id,customer_id,src,data,end' if table == 'eaa_mapregs' else 'id,customer_id,src,customer_raw,product'
        for r in c.execute(f'SELECT {cols} FROM {table} WHERE scope=?', (scope,)):
            src = resolve(r['src'])
            if src not in gone:
                continue
            label = label_of(r)
            hist = (_j(r['data'], {}) or {}).get('_tidligere') if table == 'eaa_mapregs' else []
            hist = [hist] if isinstance(hist, dict) else (hist or [])
            hist_src = [resolve(h.get('src')) for h in hist if isinstance(h, dict)]
            if any(h not in gone for h in hist_src):
                keep(table, r['id'], label, 'Har tidligere værdier fra en anden import')
            elif not earliest_ok(src):
                keep(table, r['id'], label, 'Kan også stamme fra en tidligere gemt import, der ikke fjernes (kun seneste kilde er gemt)')
            else:
                remove[table].append(r['id'])
            labels[(table, r['id'])] = label

    # Muligheder: oprettet og senest ændret af fjernede importer, ingen manuelle rettelser
    for r in c.execute("SELECT id,customer_id,title,source,src,created,updated,manual FROM eaa_opps WHERE scope=?", (scope,)):
        src = resolve(r['src'])
        touched = src in gone or r['created'] in t_gone or r['updated'] in t_gone
        if not touched:
            continue
        label = f"{cname(r['customer_id'])} · {r['title'] or 'mulighed'}"
        if r['source'] != 'import':
            keep('eaa_opps', r['id'], label, 'Oprettet manuelt')
        elif _j(r['manual'], []):
            keep('eaa_opps', r['id'], label, 'Rettet manuelt')
        elif src not in gone:
            keep('eaa_opps', r['id'], label, 'Senest opdateret af en anden import' if src else 'Kilden kan ikke afgøres sikkert')
        elif r['created'] not in t_gone:
            keep('eaa_opps', r['id'], label, 'Oprettet af en anden import')
        elif r['updated'] not in t_gone:
            keep('eaa_opps', r['id'], label, 'Ændret efter importen')
        elif overlap(r['created'], r['updated']):   # gemmerækkefølge, ikke tidsstempel
            keep('eaa_opps', r['id'], label, 'Kan også stamme fra en import, der ikke fjernes (gemt mellem oprettelse og seneste opdatering)')
        else:
            remove['eaa_opps'].append(r['id'])

    # Aftaler: alle kilder skal være fjernede importer; en bevaret registrering må ikke miste sin aftale
    kept_reg_subs = {str(s or '').strip().upper() for (s,) in c.execute(
        f"SELECT sub_id FROM eaa_mapregs WHERE scope=? AND TRIM(COALESCE(sub_id,''))<>'' "
        f"AND id NOT IN ({','.join('?' * len(remove['eaa_mapregs'])) or 'NULL'})", (scope, *remove['eaa_mapregs']))}
    for r in c.execute('SELECT id,sub_id,customer_id,prov FROM eaa_agreements WHERE scope=?', (scope,)):
        prov = _j(r['prov'], [])
        srcs = [resolve(p) for p in prov if isinstance(p, dict)]
        if not any(s in gone for s in srcs):
            continue
        label = f"{r['sub_id']} · {cname(r['customer_id']) if r['customer_id'] else 'uden kunde'}"
        if len(prov) >= PROV_MAX:
            keep('eaa_agreements', r['id'], label, 'Kildelisten er afkortet – ældre kilder kendes ikke')
        elif any(s not in gone for s in srcs):
            keep('eaa_agreements', r['id'], label, 'Stammer også fra en anden import' if all(s is not None for s in srcs) else 'En af kilderne kan ikke afgøres sikkert')
        elif str(r['sub_id'] or '').strip().upper() in kept_reg_subs:
            keep('eaa_agreements', r['id'], label, 'En bevaret registrering henviser til aftalen')
        else:
            remove['eaa_agreements'].append(r['id'])

    # Kunder: oprettet af en fjernet import, ikke ændret siden, ingen manuelle rettelser og intet tilbage, der peger på dem
    rm = {t: set(v) for t, v in remove.items()}
    refs = {}
    for t in ('eaa_opps', 'eaa_agreements', 'eaa_mapregs', 'eaa_umbrella'):
        for rid, cid in c.execute(f'SELECT id,customer_id FROM {t} WHERE scope=? AND customer_id IS NOT NULL', (scope,)):
            if rid not in rm[t]:
                refs.setdefault(cid, set()).add(t)
    acts = {cid for (cid,) in c.execute('SELECT DISTINCT customer_id FROM eaa_activities WHERE scope=?', (scope,))}
    REF = {'eaa_opps': 'muligheder', 'eaa_agreements': 'aftaler', 'eaa_mapregs': 'registreringer', 'eaa_umbrella': 'umbrella-rækker'}
    for cid, x in custs.items():
        src = resolve(x['src'])
        mp = _j(x['mapping'], {})
        map_times = {v.get('imported') for v in mp.values() if isinstance(v, dict) and v.get('imported')}
        touched = src in gone or x['created'] in t_gone or x['updated'] in t_gone or bool(map_times & times_gone)
        if not touched:
            continue
        label = x['name']
        if x['source'] != 'import':
            keep('eaa_customers', cid, label, 'Oprettet manuelt')
        elif _j(x['manual'], []) or (x['card'] or '').strip():
            keep('eaa_customers', cid, label, 'Rettet manuelt' + (' (koblet til kundekartoteket)' if (x['card'] or '').strip() else ''))
        elif cid in acts:
            keep('eaa_customers', cid, label, 'Har noter eller opgaver')
        elif src not in gone or x['created'] not in t_gone:
            keep('eaa_customers', cid, label, 'Oprettet af en anden import' if src else 'Kilden kan ikke afgøres sikkert')
        elif x['updated'] not in t_gone or any(t not in t_gone for t in map_times):
            keep('eaa_customers', cid, label, 'Opdateret af en anden import eller ændret efter importen')
        elif overlap(x['created'], x['updated'], *sorted(t for t in map_times if t)):
            keep('eaa_customers', cid, label, 'Kan også stamme fra en import, der ikke fjernes (gemt mellem oprettelse og seneste opdatering)')
        elif refs.get(cid):
            keep('eaa_customers', cid, label, 'Har bevarede ' + ', '.join(sorted(REF[t] for t in refs[cid])))
        else:
            remove['eaa_customers'].append(cid)

    raw = c.execute(f"SELECT COUNT(*) FROM eaa_raw WHERE scope=? AND import_id IN ({','.join('?' * len(ids))})", (scope, *ids)).fetchone()[0]
    c.row_factory = None
    for t in remove:
        remove[t].sort()
    kept.sort(key=lambda k: (TABLES.index(k['table']), k['reason'], k['label'], k['id']))
    return {'scope': scope, 'ids': ids, 'all_imports': not others, 'remove': remove, 'raw': raw, 'kept': kept,
            'imports': [{'id': i, 'filename': by_id[i]['filename'], 'imported': by_id[i]['imported']} for i in ids], '_custs': custs}


def _key(cl):
    """Kontrolnøgle: præcis hvad der fjernes og bevares. Ændres noget relevant imellem (import, manuel rettelse, en anden
    fjernelse), giver en ny beregning en anden nøgle."""
    body = json.dumps({'ids': cl['ids'], 'remove': cl['remove'], 'raw': cl['raw'],
                       'kept': [(k['table'], k['id'], k['reason']) for k in cl['kept']]}, sort_keys=True)
    return hashlib.sha256(body.encode()).hexdigest()[:20]


def _public(c, cl):
    custs = cl['_custs']
    names = {}

    def lbl(t, rid):
        if t == 'eaa_customers':
            return custs.get(rid, {}).get('name') or f'#{rid}'
        if (t, rid) not in names:
            if t == 'eaa_agreements':
                r = c.execute('SELECT sub_id,customer_id FROM eaa_agreements WHERE id=?', (rid,)).fetchone()
                names[(t, rid)] = f"{r[0]} · {custs.get(r[1], {}).get('name') or 'uden kunde'}" if r else f'#{rid}'
            elif t == 'eaa_opps':
                r = c.execute('SELECT title,customer_id FROM eaa_opps WHERE id=?', (rid,)).fetchone()
                names[(t, rid)] = f"{custs.get(r[1], {}).get('name') or 'kunde'} · {r[0] or 'mulighed'}" if r else f'#{rid}'
            elif t == 'eaa_mapregs':
                r = c.execute('SELECT customer_id,end FROM eaa_mapregs WHERE id=?', (rid,)).fetchone()
                names[(t, rid)] = f"{custs.get(r[0], {}).get('name') or 'kunde'} · registrering{(' (slut ' + r[1] + ')') if r and r[1] else ''}" if r else f'#{rid}'
            else:
                r = c.execute('SELECT customer_raw,product FROM eaa_umbrella WHERE id=?', (rid,)).fetchone()
                names[(t, rid)] = f'{r[0] or "uden kunde"} · {r[1]}' if r else f'#{rid}'
        return names[(t, rid)]

    tables = []
    for t in TABLES:
        k = [x for x in cl['kept'] if x['table'] == t]
        reasons = {}
        for x in k:
            reasons.setdefault(x['reason'], []).append(x['label'])
        tables.append({'table': t, 'label': LABELS[t], 'remove': len(cl['remove'][t]),
                       'remove_examples': [lbl(t, i) for i in cl['remove'][t][:SHOW]],
                       'kept': len(k), 'kept_reasons': [{'reason': r, 'count': len(v), 'examples': v[:SHOW]} for r, v in reasons.items()]})
    return {'scope': cl['scope'], 'imports': cl['imports'], 'all_imports': cl['all_imports'], 'tables': tables,
            'raw': cl['raw'], 'raw_label': LABELS['eaa_raw'], 'key': _key(cl),
            'total_remove': sum(len(v) for v in cl['remove'].values()) + cl['raw'], 'total_kept': len(cl['kept']),
            'untouched': 'Cisco-/CCW-R-data, subscriptions, Fornyelsesoverblik/PMC, Renewal- og EA-tilbud, statusser, brugere, '
                         'rettigheder, indstillinger, aktivitetsloggen og EA-noter/-opgaver ændres ikke.'}


def preview(db, scope, ids):
    """Forhåndsvisning – ændrer intet."""
    scope = eaa._scope(scope)
    with sqlite3.connect(db) as c:
        setup(c)
        return _public(c, _classify(c, scope, ids))


def execute(db, scope, ids, key, reason, actor='', fail_after=None):
    """Fjern – alt eller intet. Kræver forhåndsvisningens kontrolnøgle og en årsag. Sikkerhedskopien laves af kalderen
    FØR dette kald (app.py). fail_after (kun tests): fejl midt i skrivningen for at bevise, at intet halvt gemmes."""
    scope = eaa._scope(scope)
    reason = str(reason or '').strip()
    if not reason:
        raise ValueError('Skriv en årsag til at fjerne importen. Intet er ændret.')
    if len(reason) > 1000:
        raise ValueError('Årsagen er for lang (højst 1000 tegn)')
    c = sqlite3.connect(db, timeout=30, isolation_level=None)
    try:
        setup(c)
        c.execute('BEGIN IMMEDIATE')                       # importlås: en samtidig EA-import eller rettelse venter
        cl = _classify(c, scope, ids)
        if not key or str(key) != _key(cl):
            raise Stale('EA-data er ændret siden forhåndsvisningen (fx en ny import eller en rettelse). Vis forhåndsvisningen igen. Intet er ændret.')
        steps = [0]

        def step():
            steps[0] += 1
            if fail_after is not None and steps[0] > fail_after:
                raise RuntimeError('Testfejl midt i fjernelsen')
        counts = {}
        for t in ('eaa_opps', 'eaa_agreements', 'eaa_mapregs', 'eaa_umbrella', 'eaa_customers'):   # kunder sidst
            ids_t = cl['remove'][t]
            n = 0
            for k in range(0, len(ids_t), 500):
                part = ids_t[k:k + 500]
                n += c.execute(f"DELETE FROM {t} WHERE scope=? AND id IN ({','.join('?' * len(part))})", (scope, *part)).rowcount
            counts[t] = n
            step()
        counts['eaa_raw'] = c.execute(f"DELETE FROM eaa_raw WHERE scope=? AND import_id IN ({','.join('?' * len(cl['ids']))})",
                                      (scope, *cl['ids'])).rowcount
        step()
        stamp = _now()
        for i in cl['ids']:
            c.execute("UPDATE eaa_imports SET removed=?,removed_by=?,remove_reason=? WHERE id=? AND scope=? AND removed=''",
                      (stamp, str(actor or '')[:120], reason, i, scope))
        kept_by = {}
        for k in cl['kept']:
            kept_by[k['table']] = kept_by.get(k['table'], 0) + 1
        activity.log(c, 'ea_import_removed', 'import', ','.join(f'ea:{i}' for i in cl['ids'])[:300], reason=reason, source='manuel',
                     details={'datasæt': scope, 'importer': [{'id': x['id'], 'fil': x['filename'], 'importeret': x['imported']} for x in cl['imports']],
                              'fjernet': counts, 'bevaret': kept_by, 'alle importer': cl['all_imports']}, actor=actor)
        c.execute('COMMIT')
    except BaseException:
        if c.in_transaction:
            c.execute('ROLLBACK')
        raise
    finally:
        c.close()
    ea_import.drop_previews(scope)    # en ventende EA-import kan pege på poster, der nu er fjernet – den skal vises igen
    return {'ok': True, 'removed': counts, 'kept': sum(kept_by.values()), 'kept_by': kept_by, 'imports': cl['imports']}
