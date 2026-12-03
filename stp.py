"""#348 (v1.66.0) – Ciscos liste "Service til produkt" (Service to Product) og serviceforslag på udækkede enheder.

Krav K3 og K5 (#347), ejerens beslutninger 03-12-2026 på #348 (prisreglen issuecomment-7393717885, flere serviceprogrammer AFL-I348-1,
punkt 1–2 issuecomment-7393939843), designspec #347 afsnit 4 og 6 med tillægget issuecomment-7394241615 og Project Managers afgørelser
issuecomment-7394770616:
- K3: én fil pr. serviceprogram (.xlsx, højst gpl.MAX_MB MB, alle faner læses i strømme). Programnavnet og Ciscos dato læses i rækkerne
  før overskriften (Ciscos forklaringsrækker); overskriftsrækken findes på Product SKU, Service SKU og Service Level; de to priskolonner
  har samme overskrift ("Global Price List - EMEA") og læses på placering: første = produktets pris (bruges aldrig), anden = servicens
  pris. Ciscos markører (MARKERS) betyder tomt felt. Gruppefelterne er tomme på gentagne rækker: en tom celle i Product SKU (og i
  Service Level for samme produkt) arver værdien fra rækken over – en markør gør ikke. En række uden Service SKU giver intet forslag.
  Gemmes: Product SKU, Service SKU, Service Level og servicens pris.
- Flere programmer: programmet afgøres af navnet i filen (aldrig filnavnet), sammenlignet uden forskel på store/små bogstaver og
  mellemrum (prog_key). En ny fil for samme program afløser kun det programs aktive fil; et nyt program lægges ved siden af. Det viste
  navn er navnet fra den første gemte fil for programmet.
- Forhåndsvisningen gemmer intet i programmets database (mellemlager i en midlertidig fil, som "Gem serviceliste" bruger – filen sendes
  én gang). Én tung import ad gangen: pladsen deles med GPL (gpl.slot, box='stp'). Gemningen sker i korte transaktioner; filens række
  skrives til sidst, så en halvt gemt fil aldrig bliver aktiv. Samme fil som den aktive giver 0 ændringer og ingen ny fil.
- Lageret er kun tilføjelse (triggere): gpl_stp_programs, gpl_stp_files og gpl_service_map. gpl_service_map gemmer kun ændringer i forhold
  til programmets forrige fil (ny, ændret eller fjernet kobling); en koblings værdi i fil F = dens nyeste række for programmet med
  file_id <= F.
- K5 og prisreglen: forslagene er kun visning – intet skrives. Prisen er GPL for den præcise service-SKU; mangler den (også "kom til
  efter GPL-indlæsningen") eller har GPL modstridende priser (punkt 2), Service til produkts servicepris med teksten »Pris fra Service
  til produkt«; uden gyldig servicepris intet beløb (aldrig 0 USD). Produktprisen bruges aldrig. Priser sendes kun til profiler med
  Se på Fornyelsesoverblik (app.gpl_ok).
"""
import datetime
import decimal
import hashlib
import json
import os
import re
import sqlite3
import uuid
import threading

import blanks
import ccwr_lines
import gpl

AGE_DAYS = gpl.AGE_DAYS
BATCH = 5000
SAVE_BATCH = 5000
ALIVE_EVERY = 2000
DETECT_ROWS = 40              # overskriften står efter Ciscos forklaringsrækker (13 i den rigtige fil)
SHOW = 20
MAX_ROWS = 3_000_000
# Ciscos markører (forklaret i filens første rækker) = tomt felt (K3). Sammenlignes uden forskel på store/små bogstaver.
MARKERS = ('Not Mapped', 'NONORD', 'N/A', 'Not Present', 'Not Available')
_MARKERS = {m.casefold() for m in MARKERS}
PRICE_TEXT = 'Pris fra Service til produkt'          # ejerens prisregel 03-12-2026 – præcis denne tekst
NOPRICE_TEXT = 'Pris ikke oplyst af Cisco'
SITUATIONS = ('first', 'new', 'replace', 'same')

TEXT_XLSX = 'Vælg Ciscos fil Service til produkt som .xlsx-fil.'
TEXT_EMPTY = gpl.TEXT_EMPTY
TEXT_BIG = 'Filen fylder {mb} MB – maks. ' + str(gpl.MAX_MB) + ' MB. Hent filen for ét serviceprogram ad gangen i Ciscos Service to Product.'
MAX_BYTES = gpl.MAX_BYTES
TEXT_GPL = 'Det ligner Ciscos prisliste (Products & Services). Træk den i kassen Ciscos listepriser (GPL) ovenfor.'
TEXT_PRICECHANGE = gpl.TEXT_PRICECHANGE
TEXT_OTHER = ('Filen ligner ikke Ciscos Service to Product-liste. Overskrifterne Product SKU, Service SKU og Service Level blev ikke '
              'fundet.')
TEXT_PRICES = ('Filen ligner Ciscos Service to Product-liste, men de to priskolonner ("Global Price List - EMEA") blev ikke fundet efter '
               'Service SKU. Hent filen igen i Ciscos Service to Product.')
TEXT_NOPROGRAM = "Serviceprogrammets navn blev ikke fundet i filens første rækker. Hent filen igen i Ciscos Service to Product."
TEXT_NOITEMS = 'Filen har ingen koblinger mellem produkt og service. Kontrollér, at du har hentet hele listen.'
TEXT_ROWS = 'Filen har flere end {n} rækker. Hent listen for ét serviceprogram ad gangen i Ciscos Service to Product.'
STALE_TEXT = 'Service til produkt er ændret, siden forhåndsvisningen blev lavet. Træk filen ind igen.'
SAVING_CANCEL_TEXT = 'Filen gemmes lige nu og kan ikke annulleres. Vent, til den er gemt.'
GONE_TEXT = 'Forhåndsvisningen findes ikke længere – den er annulleret, gemt eller erstattet af en ny. Træk filen ind igen. Intet er gemt.'

Busy, Conflict, Gone, Stopped = gpl.Busy, gpl.Conflict, gpl.Gone, gpl.Stopped


# ------------------------------------------------------------------------------------------------ lager (kun tilføjelse)
def setup(c):
    c.execute('CREATE TABLE IF NOT EXISTS gpl_stp_programs (id INTEGER PRIMARY KEY, key TEXT NOT NULL UNIQUE, name TEXT NOT NULL, created TEXT NOT NULL)')
    c.execute('CREATE TABLE IF NOT EXISTS gpl_stp_files (id INTEGER PRIMARY KEY, pid INTEGER NOT NULL, imported TEXT NOT NULL, imported_by TEXT, '
              'filename TEXT, file_program TEXT, cisco_date TEXT, sha TEXT NOT NULL, counts TEXT NOT NULL, base_id INTEGER NOT NULL DEFAULT 0)')
    # Kun ændringer i forhold til programmets forrige fil. removed=1: koblingen står ikke i filen.
    c.execute('CREATE TABLE IF NOT EXISTS gpl_service_map (pid INTEGER NOT NULL, product TEXT NOT NULL, service TEXT NOT NULL, level TEXT NOT NULL, '
              'file_id INTEGER NOT NULL, price TEXT, conflict INTEGER NOT NULL DEFAULT 0, removed INTEGER NOT NULL DEFAULT 0, '
              'PRIMARY KEY(pid, product, service, level, file_id)) WITHOUT ROWID')
    for t, what in (('gpl_stp_programs', 'Serviceprogrammer'), ('gpl_stp_files', 'Filer fra Service til produkt')):
        c.execute(f"CREATE TRIGGER IF NOT EXISTS {t}_no_delete BEFORE DELETE ON {t} BEGIN SELECT RAISE(ABORT, '{what} slettes aldrig'); END")
        c.execute(f"CREATE TRIGGER IF NOT EXISTS {t}_no_update BEFORE UPDATE ON {t} BEGIN SELECT RAISE(ABORT, '{what} ændres aldrig'); END")
    # En gemt fil er låst. Rækker fra en gemning, der aldrig blev færdig (ingen filrække), må ryddes (_cleanup).
    c.execute("CREATE TRIGGER IF NOT EXISTS gpl_service_map_no_delete BEFORE DELETE ON gpl_service_map WHEN EXISTS (SELECT 1 FROM gpl_stp_files "
              "WHERE id=OLD.file_id) BEGIN SELECT RAISE(ABORT, 'Service til produkt slettes aldrig'); END")
    c.execute("CREATE TRIGGER IF NOT EXISTS gpl_service_map_no_update BEFORE UPDATE ON gpl_service_map BEGIN SELECT RAISE(ABORT, 'Service til produkt ændres aldrig'); END")
    c.execute("CREATE TRIGGER IF NOT EXISTS gpl_service_map_no_insert BEFORE INSERT ON gpl_service_map WHEN EXISTS (SELECT 1 FROM gpl_stp_files "
              "WHERE id=NEW.file_id) BEGIN SELECT RAISE(ABORT, 'En gemt fil fra Service til produkt kan ikke ændres'); END")


def prog_key(name):
    """Programmet afgøres af navnet i filen: uden forskel på store/små bogstaver og mellemrum (PM-afgørelse 2, trin 6)."""
    return ' '.join(str(name or '').split()).casefold()


def max_file(c):
    try:
        return c.execute('SELECT COALESCE(MAX(id),0) FROM gpl_stp_files').fetchone()[0]
    except sqlite3.OperationalError:
        return 0


def actives(c):
    """De aktive filer – én pr. program – sorteret efter programnavn (tillæg 1.3): [{pid, name, key, file_id, ...}]."""
    try:
        rows = c.execute('SELECT p.id,p.name,p.key,f.id,f.imported,f.filename,f.cisco_date,f.counts,f.sha,f.file_program FROM gpl_stp_programs p '
                         'JOIN gpl_stp_files f ON f.id=(SELECT MAX(id) FROM gpl_stp_files WHERE pid=p.id)').fetchall()
    except sqlite3.OperationalError:
        return []
    out = [{'pid': r[0], 'name': r[1], 'key': r[2], 'file_id': r[3], 'imported': r[4], 'filename': r[5] or '', 'cisco_date': r[6] or '',
            'counts': json.loads(r[7] or '{}'), 'sha': r[8], 'file_program': r[9] or ''} for r in rows]
    out.sort(key=lambda a: (a['name'].casefold(), a['pid']))
    return out


def _public(a, today=None):
    age = gpl.age_days(a['cisco_date'], a['imported'], today)
    k = a['counts']
    return {'program': a['name'], 'file_id': a['file_id'], 'filename': a['filename'], 'cisco_date': a['cisco_date'], 'imported': a['imported'],
            'products': k.get('products', 0), 'services': k.get('services', 0), 'levels': k.get('levels', 0), 'mappings': k.get('mappings', 0),
            'age': age, 'old': age > AGE_DAYS, 'age_from': 'cisco' if a['cisco_date'] else 'imported'}


# ------------------------------------------------------------------------------------------------ felter
def _marker(v):
    s = ' '.join(str(v or '').split())
    return bool(s) and (s.casefold() in _MARKERS or blanks.is_marker(s))


def _cell(v):
    """(tekst, var markør). En markør eller tommarkør = tomt felt."""
    s = str(v or '').strip()
    if not s:
        return '', False
    if _marker(s):
        return '', True
    return s, False


def _norm(v):
    return gpl._norm_head(v)


# ------------------------------------------------------------------------------------------------ genkendelse
_LABEL_PROGRAM = re.compile(r'^\s*service\s*program(?:\s*name)?\s*[:\-–]?\s*(.*)$', re.I)
_LABEL_DATE = re.compile(r'^\s*(?:price\s*list\s*)?(?:effective\s*date|effective|date|as\s*of)\s*[:\-–]?\s*(.*)$', re.I)


def _cols(vals):
    return sorted(vals, key=lambda k: (len(k), k))


def _header(vals):
    """{'product','service','level','svc_price','prod_price'} -> kolonnebogstav for en overskriftsrække, ellers None. Kræver Product SKU,
    Service SKU og Service Level. Priskolonnerne: de to kolonner efter Service SKU, hvis overskrift indeholder "price" – første =
    produktets, anden = servicens (læst på placering, K3). Hedder de "Product … Price" / "Service … Price", bruges navnene."""
    found = {}
    for k in _cols(vals):
        h = _norm(vals[k])
        for key, want in (('product', 'product sku'), ('service', 'service sku'), ('level', 'service level')):
            if key not in found and (h == want or h.startswith(want + ' ')):
                found[key] = k
    if len(found) < 3:
        return None
    prices = [k for k in _cols(vals) if 'price' in _norm(vals[k])]
    named = {('svc_price' if _norm(vals[k]).startswith('service') else 'prod_price'): k for k in prices
             if _norm(vals[k]).startswith(('service', 'product'))}
    if 'svc_price' in named:
        found.update(named)
    elif len(prices) >= 2:
        found['prod_price'], found['svc_price'] = prices[0], prices[1]
    else:
        found['svc_price'] = None
    return found


def _preamble(rows):
    """(programnavn, Ciscos dato, prislistens navn) fra rækkerne før overskriften. Navnet står efter en etiket "Service Program" – i
    samme celle efter kolon eller i cellen til højre."""
    program, date, plist = '', '', ''
    for _rn, vals in rows:
        keys = _cols(vals)
        for i, k in enumerate(keys):
            v = vals[k]
            nxt = vals[keys[i + 1]] if i + 1 < len(keys) else ''
            m = _LABEL_PROGRAM.match(v)
            if m and not program:
                program = (m.group(1) or '').strip() or str(nxt).strip()
                continue
            m = _LABEL_DATE.match(v)
            if m and not date:
                date = gpl.parse_date((m.group(1) or '').strip()) or gpl.parse_date(str(nxt).strip())
                if date:
                    continue
            if _norm(v).startswith(gpl.TITLE) and not plist:
                plist = v
                dd = gpl.title_date(v)
                if dd and not date:
                    date = dd
    if not date:   # en dato alene i en celle (fx "26-NOV-2026")
        for _rn, vals in rows:
            for k in _cols(vals):
                d = gpl.parse_date(vals[k]) if re.fullmatch(r'[\w\s,./-]{6,24}', vals[k] or '') and re.search(r'\d{4}', vals[k] or '') else ''
                if d:
                    date = d
                    break
            if date:
                break
    if program and _marker(program):
        program = ''
    return program[:120], date, plist[:200]


def _detect(z, sheets, strings):
    """(kolonnekort, overskriftens rækkenummer, programnavn, Ciscos dato) for første fane – ellers ValueError med den rigtige besked."""
    first = list(gpl._rows(z, sheets[0][1], strings, limit=DETECT_ROWS))
    for i, (rn, vals) in enumerate(first):
        hm = _header(vals)
        if hm is None:
            continue
        if not hm.get('svc_price'):
            raise ValueError(TEXT_PRICES)
        program, date, _pl = _preamble(first[:i])
        if not program:
            raise ValueError(TEXT_NOPROGRAM)
        return hm, rn, program, date
    for rn, vals in first[:gpl.HEAD_ROWS]:   # Ciscos prisliste (Products & Services): titel + overskrifterne Product og Price in USD
        if gpl._header_map(vals) is not None:
            raise ValueError(TEXT_GPL)
    names = [n for n, _p in sheets]
    if any(_norm(n) == gpl.prisstigning.SHEET for n in names):
        raise ValueError(TEXT_PRICECHANGE)
    raise ValueError(TEXT_OTHER)


# ------------------------------------------------------------------------------------------------ mellemlager og forhåndsvisning
_stage_lock = threading.Lock()
_stages = {}   # token -> {'path', 'base', 'filename', 'sha', 'preview', 'program', 'key', 'cisco_date'}


def _stage_prefix(db):
    return 'crm_stp_' + hashlib.sha256(os.path.abspath(db).encode('utf-8', 'replace')).hexdigest()[:12] + '_'


def clear_stages(db):
    pre = _stage_prefix(db)
    try:
        for f in os.listdir(gpl._stage_dir()):
            if f.startswith(pre):
                gpl._remove(os.path.join(gpl._stage_dir(), f))
    except OSError:
        pass


def cancel(token):
    """Annullér en forhåndsvisning: mellemlageret fjernes. Intet er gemt. Afvises, mens filen gemmes (samme lås som Gem)."""
    with _stage_lock:
        st = _stages.get(str(token or ''))
        if st and st.get('saving'):
            raise ValueError(SAVING_CANCEL_TEXT)
        if st:
            del _stages[str(token)]
    if st:
        gpl._remove(st['path'])
    return {'ok': True, 'cancelled': bool(st)}


_UPSERT = ('INSERT INTO map(product,service,level,price,loc) VALUES(?,?,?,?,?) '
           'ON CONFLICT(product,service,level) DO UPDATE SET dup=dup+1, '
           'conflict=conflict OR (excluded.price IS NOT map.price), '
           "prices=CASE WHEN excluded.price IS NOT map.price AND length(prices)<200 THEN prices||','||COALESCE(excluded.price,'(tom)') ELSE prices END")


def preview(db, path, filename, slot_=None, today=None):
    """Læs filen (sti til en midlertidig fil) ind i et mellemlager. Programmets database ændres ikke. Resultat med kontrolnøgle."""
    if slot_ is None:
        with gpl.slot('preview', filename, box='stp') as own:
            return preview(db, path, filename, own, today)
    token = uuid.uuid4().hex
    spath = os.path.join(gpl._stage_dir(), _stage_prefix(db) + token + '.sqlite')
    try:
        res = _preview(db, path, filename, slot_, spath, today or gpl._today())
    except BaseException:
        gpl._remove(spath)
        raise
    with _stage_lock:   # kun den nyeste forhåndsvisning gemmes
        for t in [t for t, st in _stages.items() if not st.get('saving')]:
            gpl._remove(_stages.pop(t)['path'])
        _stages[token] = {'path': spath, 'base': res['base_id'], 'filename': str(filename or '')[:200], 'sha': res.pop('_sha'),
                          'preview': res, 'program': res['program']['file_name'], 'key': res['program']['key'],
                          'cisco_date': res['cisco_date']}
    res['token'] = token
    return res


def _preview(db, path, filename, slot_, spath, today):
    z, names = gpl._open(path)
    with z:
        sheets = gpl._sheets(z, names)
        strings = gpl._strings(z, names)
        hmap, head_rn, program, cdate = _detect(z, sheets, strings)
        total_bytes = sum(z.getinfo(p).file_size for _n, p in sheets) or 1
        done = [0]

        def meter(n):
            done[0] += n

        s = gpl._stage_connect(spath)
        try:
            s.execute('CREATE TABLE map (product TEXT NOT NULL, service TEXT NOT NULL, level TEXT NOT NULL, price TEXT, conflict INTEGER NOT NULL DEFAULT 0, '
                      "dup INTEGER NOT NULL DEFAULT 0, prices TEXT NOT NULL DEFAULT '', loc TEXT, PRIMARY KEY(product,service,level))")
            n = {'read': 0, 'rows': 0, 'no_service': 0, 'no_product': 0, 'markers': 0, 'bad_price': 0, 'sheets': 0}
            carry = {'product': '', 'level': ''}   # gruppefelterne arves på tværs af faner (listen fortsætter på næste fane)
            bad_rows = []
            batch = []

            def flush():
                if batch:
                    s.execute('BEGIN')
                    s.executemany(_UPSERT, batch)
                    s.execute('COMMIT')
                    batch.clear()

            for si, (sname, spth) in enumerate(sheets, 1):
                n['sheets'] += 1
                gpl._set_prog(sheet=si, sheets=len(sheets))
                cmap = hmap
                for rn, vals in _sheet_rows(gpl._rows(z, spth, strings, meter), si, head_rn):
                    n['read'] += 1
                    if n['read'] > MAX_ROWS:
                        raise ValueError(TEXT_ROWS.format(n=f'{MAX_ROWS:,}'.replace(',', '.')))
                    hm = _header(vals)
                    if hm is not None:   # en fane (eller et sted i en fane) med egne overskrifter: rækkerne læses efter DEM
                        if not hm.get('svc_price'):
                            raise ValueError(TEXT_PRICES)
                        cmap = hm
                        continue
                    _row(vals, rn, sname, cmap, n, carry, bad_rows, batch)
                    if len(batch) >= BATCH:
                        flush()
                    if n['read'] % ALIVE_EVERY == 0:
                        ccwr_lines.check(slot_)
                        gpl._set_prog(rows=n['read'], pct=min(99, int(done[0] * 100 / total_bytes)))
            flush()
            ccwr_lines.check(slot_)
            gpl._set_prog(rows=n['read'], pct=100)
            mappings, conflicts, dups = s.execute('SELECT COUNT(*),COALESCE(SUM(conflict),0),COALESCE(SUM(dup),0) FROM map').fetchone()
            if not mappings:
                raise ValueError(TEXT_NOITEMS)
            products = s.execute('SELECT COUNT(DISTINCT product) FROM map').fetchone()[0]
            services = s.execute('SELECT COUNT(DISTINCT service) FROM map').fetchone()[0]
            levels = s.execute("SELECT COUNT(DISTINCT level) FROM map WHERE level<>''").fetchone()[0]
            priced = s.execute('SELECT COUNT(*) FROM map WHERE price IS NOT NULL AND conflict=0').fetchone()[0]
            conf_rows = [{'product': r[0], 'service': r[1], 'level': r[2], 'prices': [p for p in r[3].split(',') if p], 'loc': r[4]} for r in
                         s.execute('SELECT product,service,level,prices,loc FROM map WHERE conflict=1 ORDER BY product,service LIMIT ?', (SHOW,))]
        finally:
            s.close()
    sha = gpl._sha(path)
    key = prog_key(program)
    with sqlite3.connect(db) as c:
        setup(c)
        acts = actives(c)
        base = max_file(c)
        mine = next((a for a in acts if a['key'] == key), None)
        others = [a for a in acts if a['key'] != key]
        cov = coverage(c, stage=spath, replace_key=key)
    if not acts:
        situation = 'first'
    elif mine is None:
        situation = 'new'
    elif mine['sha'] == sha:
        situation = 'same'
    else:
        situation = 'replace'
    counts = dict(n, mappings=mappings, products=products, services=services, levels=levels, priced=priced, conflicts=conflicts, dups=dups)
    age = gpl.age_days(cdate, today.isoformat(), today)
    return {'counts': counts, 'filename': str(filename or '')[:200], 'cisco_date': cdate, 'age': age, 'old': age > AGE_DAYS, 'age_limit': AGE_DAYS,
            'program': {'file_name': program, 'key': key, 'name': mine['name'] if mine else program,
                        'name_differs': bool(mine) and mine['name'] != program, 'situation': situation,
                        'active': _public(mine, today) if mine else None,
                        'older': bool(mine and cdate and mine['cisco_date'] and cdate < mine['cisco_date'])},
            'others': [a['name'] for a in others], 'markers': list(MARKERS), 'bad_rows': bad_rows, 'conflict_rows': conf_rows,
            'conflicts_more': max(0, conflicts - len(conf_rows)), 'coverage': cov, 'base_id': base, 'unchanged': situation == 'same', '_sha': sha}


def _sheet_rows(it, si, head_rn):
    """Fanens rækker efter overskriften. Første fane: efter den fundne overskrift. En senere fane kan begynde med Ciscos forklaringsrækker
    og egne overskrifter: står der en overskrift blandt de første DETECT_ROWS rækker, springes rækkerne før den over."""
    if si == 1:
        for rn, vals in it:
            if rn > head_rn:
                yield rn, vals
        return
    buf = []
    for rn, vals in it:
        buf.append((rn, vals))
        if len(buf) >= DETECT_ROWS:
            break
    hi = next((i for i, (_r, v) in enumerate(buf) if _header(v) is not None), 0)
    yield from buf[hi:]
    yield from it


def _row(vals, rn, sname, cmap, n, st, bad_rows, batch):
    """Én række efter overskriften. st = arven af gruppefelterne (Product SKU og – for samme produkt – Service Level): en tom celle arver
    værdien fra rækken over; en markør er et tomt felt og arver ikke."""
    raw_prod = vals.get(cmap['product'], '')
    prod, pm = _cell(raw_prod)
    svc, sm = _cell(vals.get(cmap['service'], ''))
    raw_level = vals.get(cmap['level'], '')
    level, lm = _cell(raw_level)
    raw_price = vals.get(cmap['svc_price'], '')
    _p, prm = _cell(raw_price)
    n['markers'] += sum(_marker(v) for v in vals.values())
    if str(raw_prod).strip():
        st['product'] = gpl.norm_sku(prod) if prod else ''
        st['level'] = ''
    if str(raw_level).strip():
        st['level'] = level
    product = st['product']
    if not svc:
        n['no_service'] += 1
        return
    service = gpl.norm_sku(svc)
    n['rows'] += 1
    if not product:
        n['no_product'] += 1
        return
    lvl = st['level'] if not lm else ''
    if prm:
        price = None
    else:
        kind, price = gpl.parse_price(raw_price)
        if kind == 'bad':
            n['bad_price'] += 1
            if len(bad_rows) < SHOW:
                bad_rows.append({'service': service, 'sheet': sname, 'row': rn})
            price = None
    batch.append((product, service, ' '.join(lvl.split())[:120], price, f'{sname} · række {rn}'))


# ------------------------------------------------------------------------------------------------ gem
def _cleanup(c):
    top = max_file(c)
    while True:
        c.execute('BEGIN IMMEDIATE')
        try:
            k = c.execute('DELETE FROM gpl_service_map WHERE (pid,product,service,level,file_id) IN (SELECT pid,product,service,level,file_id '
                          'FROM gpl_service_map WHERE file_id>? LIMIT ?)', (top, SAVE_BATCH)).rowcount
            c.execute('COMMIT')
        except BaseException:
            c.execute('ROLLBACK')
            raise
        if k < SAVE_BATCH:
            return


def save(db, token, who='', activity=None):
    token = str(token or '')
    with gpl.slot('save', box='stp'):
        with _stage_lock:
            st = _stages.get(token)
            if not st:
                raise Gone(GONE_TEXT)
            st['saving'] = True
        try:
            res = _save(db, st, who, activity)
        except BaseException:
            with _stage_lock:
                if token in _stages:
                    _stages[token]['saving'] = False
            raise
        with _stage_lock:
            _stages.pop(token, None)
        gpl._remove(st['path'])
        return res


_CUR = ('SELECT m.price,m.conflict,m.removed FROM gpl_service_map m WHERE m.pid=? AND m.product=? AND m.service=? AND m.level=? '
        'AND m.file_id<=? ORDER BY m.file_id DESC LIMIT 1')


def _save(db, st, who, activity):
    c = sqlite3.connect(db, timeout=30, isolation_level=None)
    s = sqlite3.connect(st['path'])
    try:
        setup(c)
        if max_file(c) != st['base']:
            raise Conflict(STALE_TEXT)
        _cleanup(c)
        acts = actives(c)
        mine = next((a for a in acts if a['key'] == st['key']), None)
        if mine and mine['sha'] == st['sha']:   # samme fil som den aktive: 0 ændringer, ingen ny fil (testplan trin 5)
            return {'ok': True, 'unchanged': True, 'changes': 0, 'program': mine['name'], 'programs': status_programs(c)}
        new_id = st['base'] + 1
        pid = mine['pid'] if mine else None
        if pid is None:
            r = c.execute('SELECT id FROM gpl_stp_programs WHERE key=?', (st['key'],)).fetchone()
            pid = r[0] if r else (c.execute('SELECT COALESCE(MAX(id),0)+1 FROM gpl_stp_programs').fetchone()[0])
        base_file = mine['file_id'] if mine else 0
        total = s.execute('SELECT COUNT(*) FROM map').fetchone()[0]
        gpl._set_prog(phase='save', done=0, total=total)
        changes = 0
        last = 0
        while True:
            part = s.execute('SELECT rowid,product,service,level,price,conflict FROM map WHERE rowid>? ORDER BY rowid LIMIT ?', (last, SAVE_BATCH)).fetchall()
            if not part:
                break
            last = part[-1][0]
            rows = []
            for _rid, prod, svc, lvl, price, conf in part:
                price = None if conf else price
                cur = c.execute(_CUR, (pid, prod, svc, lvl, base_file)).fetchone() if base_file else None
                if cur is None or cur[2] or cur[0] != price or cur[1] != int(bool(conf)):
                    rows.append((pid, prod, svc, lvl, new_id, price, int(bool(conf)), 0))
            if rows:
                c.execute('BEGIN IMMEDIATE')
                try:
                    c.executemany('INSERT INTO gpl_service_map(pid,product,service,level,file_id,price,conflict,removed) VALUES(?,?,?,?,?,?,?,?)', rows)
                    c.execute('COMMIT')
                except BaseException:
                    c.execute('ROLLBACK')
                    raise
                changes += len(rows)
            gpl._set_prog(done=min(total, last), pct=min(95, int(len(part) and last * 95 / max(1, total))))
        if base_file:   # koblinger i programmets forrige fil, der ikke står i den nye, markeres som fjernet
            prods = [r[0] for r in c.execute('SELECT DISTINCT product FROM gpl_service_map WHERE pid=? AND file_id<=?', (pid, base_file))]
            for i in range(0, len(prods), 200):
                chunk = prods[i:i + 200]
                gone = []
                for prod, svc, lvl in _active_keys(c, pid, chunk, base_file):
                    if not s.execute('SELECT 1 FROM map WHERE product=? AND service=? AND level=?', (prod, svc, lvl)).fetchone():
                        gone.append((pid, prod, svc, lvl, new_id, None, 0, 1))
                if gone:
                    c.execute('BEGIN IMMEDIATE')
                    try:
                        c.executemany('INSERT INTO gpl_service_map(pid,product,service,level,file_id,price,conflict,removed) VALUES(?,?,?,?,?,?,?,?)', gone)
                        c.execute('COMMIT')
                    except BaseException:
                        c.execute('ROLLBACK')
                        raise
                    changes += len(gone)
        counts = dict(st['preview']['counts'])
        counts['changes'] = changes
        now = datetime.datetime.now().isoformat(timespec='seconds')
        c.execute('BEGIN IMMEDIATE')
        try:
            if max_file(c) != st['base']:
                raise Conflict(STALE_TEXT)
            if not c.execute('SELECT 1 FROM gpl_stp_programs WHERE id=?', (pid,)).fetchone():
                c.execute('INSERT INTO gpl_stp_programs(id,key,name,created) VALUES(?,?,?,?)', (pid, st['key'], st['program'], now))
            c.execute('INSERT INTO gpl_stp_files(id,pid,imported,imported_by,filename,file_program,cisco_date,sha,counts,base_id) VALUES(?,?,?,?,?,?,?,?,?,?)',
                      (new_id, pid, now, str(who or '')[:120], st['filename'], st['program'], st['cisco_date'], st['sha'], json.dumps(counts), base_file))
            name = c.execute('SELECT name FROM gpl_stp_programs WHERE id=?', (pid,)).fetchone()[0]
            if activity is not None:   # hændelse uden priser – kun program, dato og antal
                activity.log(c, 'stp_file_imported', 'import', 'stp-%d' % new_id, ref=st['filename'], source='import',
                             details={'serviceprogram': name, 'cisco_dato': st['cisco_date'], 'koblinger': counts.get('mappings', 0),
                                      'produkter': counts.get('products', 0), 'service_skus': counts.get('services', 0),
                                      'erstatter_fil': base_file or None, 'aendringer': changes})
            c.execute('COMMIT')
        except BaseException:
            c.execute('ROLLBACK')
            raise
        return {'ok': True, 'id': new_id, 'program': name, 'counts': counts, 'changes': changes, 'programs': status_programs(c)}
    except Conflict:
        try:
            _cleanup(c)
        except sqlite3.Error:
            pass
        raise
    finally:
        s.close()
        c.close()


def _active_keys(c, pid, products, file_id):
    """De koblinger, der er aktive i programmets fil file_id for de givne produkter: [(product, service, level)]."""
    out = []
    for prod in products:
        rows = c.execute('SELECT service,level,removed,file_id FROM gpl_service_map WHERE pid=? AND product=? AND file_id<=? ORDER BY service,level,file_id DESC',
                         (pid, prod, file_id)).fetchall()
        seen = set()
        for svc, lvl, rem, _f in rows:
            if (svc, lvl) in seen:
                continue
            seen.add((svc, lvl))
            if not rem:
                out.append((prod, svc, lvl))
    return out


# ------------------------------------------------------------------------------------------------ opslag
def mappings(c, product, acts=None):
    """De aktive koblinger for et produkt i alle indlæste programmer: [{'pid','program','service','level','price','conflict'}]."""
    acts = actives(c) if acts is None else acts
    out = []
    if not product:
        return out
    for a in acts:
        for svc, lvl, price, conf, rem, _f in _newest(c, a['pid'], product, a['file_id']):
            if not rem:
                out.append({'pid': a['pid'], 'program': a['name'], 'service': svc, 'level': lvl, 'price': price, 'conflict': bool(conf)})
    return out


def _newest(c, pid, product, file_id):
    rows = c.execute('SELECT service,level,price,conflict,removed,file_id FROM gpl_service_map WHERE pid=? AND product=? AND file_id<=? '
                     'ORDER BY service,level,file_id DESC', (pid, product, file_id)).fetchall()
    seen, out = set(), []
    for r in rows:
        if (r[0], r[1]) in seen:
            continue
        seen.add((r[0], r[1]))
        out.append(r)
    return out


def _has(c, pid, product, file_id):
    return any(not r[4] for r in _newest(c, pid, product, file_id))


def uncovered_products(c, latest=True):
    """{produkt-SKU: antal udækkede enheder} fra CCW-R (seneste eksport, når latest)."""
    out = {}
    try:
        q = "SELECT COALESCE(product,'') FROM ccwr_lines WHERE category='uncovered'" + (' AND in_latest=1' if latest else '')
        for p, in c.execute(q):
            k = gpl.line_sku(p)
            if k:
                out[k] = out.get(k, 0) + 1
    except sqlite3.OperationalError:
        pass
    return out


def suggested_services(c):
    """#348 punkt 1: de service-SKU'er, som de aktive filer foreslår til produkterne på udækkede enheder (alle perioder i CCW-R)."""
    setup(c)
    out = set()
    acts = actives(c)
    if not acts:
        return out
    for prod in uncovered_products(c, latest=False):
        for m in mappings(c, prod, acts):
            out.add(m['service'])
    return out


def coverage(c, stage=None, replace_key=None):
    """Hvor mange udækkede enheder (seneste eksport) der får mindst ét serviceforslag: nu ('before') og – med en forhåndsvisning – efter
    Gem ('after'), hvor programmet replace_key's aktive fil er erstattet af mellemlageret."""
    acts = actives(c)
    prods = uncovered_products(c)
    try:   # alle udækkede enheder i seneste eksport – også dem uden produkt-SKU (de kan ikke få forslag)
        units = c.execute("SELECT COUNT(*) FROM ccwr_lines WHERE category='uncovered' AND in_latest=1").fetchone()[0]
    except sqlite3.OperationalError:
        units = 0

    def has_now(p, skip=None):
        return any(_has(c, a['pid'], p, a['file_id']) for a in acts if a['key'] != skip)
    before = sum(n for p, n in prods.items() if has_now(p))
    out = {'units': units, 'products': len(prods), 'before': before}
    if stage:
        s = sqlite3.connect(stage)
        try:
            after = sum(n for p, n in prods.items()
                        if s.execute('SELECT 1 FROM map WHERE product=? LIMIT 1', (p,)).fetchone() or has_now(p, replace_key))
        finally:
            s.close()
        out['after'] = after
    return out


def status_programs(c, today=None):
    return [_public(a, today) for a in actives(c)]


def status(db, today=None):
    """GET /api/stp – kun administrator: indlæste programmer (én række pr. program), historik og dækning. Ingen priser."""
    with sqlite3.connect(db) as c:
        setup(c)
        progs = status_programs(c, today)
        act_ids = {p['file_id'] for p in progs}
        hist = [{'id': r[0], 'program': r[1], 'cisco_date': r[2] or '', 'filename': r[3] or '', 'imported': r[4], 'active': r[0] in act_ids}
                for r in c.execute('SELECT f.id,p.name,f.cisco_date,f.filename,f.imported FROM gpl_stp_files f JOIN gpl_stp_programs p ON p.id=f.pid')]
        cov = coverage(c) if progs else None
    # tillæg 3.4: sorteret efter program (som tabellen) og derefter nyeste indlæst først
    out_hist = sorted(hist, key=lambda h: (h['imported'], h['id']), reverse=True)
    out_hist.sort(key=lambda h: h['program'].casefold())
    return {'programs': progs, 'history': out_hist, 'coverage': cov, 'max_mb': gpl.MAX_MB, 'age_limit': AGE_DAYS,
            'old': [p['program'] for p in progs if p['old']]}


# ------------------------------------------------------------------------------------------------ prisreglen og serviceforslag (K5)
def price_rule(entry, stp_price, has_list=True):
    """Ejerens prisregel 03-12-2026: (Decimal, 'gpl'|'stp') eller (None, None).
    GPL for den præcise service-SKU; mangler den, er den kommet til efter indlæsningen (LATER), har den modstridende priser (punkt 2)
    eller er der ingen aktiv GPL-liste, Service til produkts servicepris; ingen gyldig servicepris = intet beløb (aldrig 0 som erstatning)."""
    if has_list and entry not in (None, gpl.LATER) and not entry['conflict'] and entry['price'] is not None:
        return entry['price'], 'gpl'
    if stp_price not in (None, ''):
        return decimal.Decimal(stp_price), 'stp'
    return None, None


def summary(c, product):
    """Til rækken i Find enhed: {'state': 'nofile'|'noproduct'|'notfound'|'ok', 'count': n, 'programs': n}. Ingen priser."""
    acts = actives(c)
    p = gpl.line_sku(product)
    if not acts:
        return {'state': 'nofile', 'count': 0, 'programs': 0}
    if not p:
        return {'state': 'noproduct', 'count': 0, 'programs': len(acts)}
    n = len(mappings(c, p, acts))
    return {'state': 'ok' if n else 'notfound', 'count': n, 'programs': len(acts), 'product': p}


def _level_key(v):
    return (v == '', str(v).casefold())


def suggestions(db, product, quantity='', prices=False, today=None):
    """GET /api/find/serviceforslag – forslagene til ét produkt (designspec afsnit 6 og tillæg 1–2). Kun visning: intet skrives.
    prices=False (uden Se på Fornyelsesoverblik): ingen priser, prisspænd eller pristekst i svaret."""
    with sqlite3.connect(db) as c:
        setup(c)
        acts = actives(c)
        p = gpl.line_sku(product)
        out = {'product': p or str(product or '')[:80], 'prices': bool(prices), 'programs': [], 'rows': [], 'state': 'ok'}
        if not acts:
            out['state'] = 'nofile'
            return out
        if not p:
            out['state'] = 'noproduct'
            return out
        maps = mappings(c, p, acts)
        lid = gpl.active_id(c) if prices else 0
        entries = gpl.items(c, [m['service'] for m in maps], lid) if lid else {}
        gl = gpl.public(gpl.active(c), today) if prices and lid else None
    q = gpl.qty(quantity)
    per = {a['pid']: 0 for a in acts}
    rows = []
    for m in maps:
        per[m['pid']] += 1
        r = {'program': m['program'], 'level': m['level'], 'sku': m['service']}
        if prices:
            unit, src = price_rule(entries.get(m['service']) if lid else None, None if m['conflict'] else m['price'], bool(lid))
            r['unit'] = gpl.fmt_dec(unit) if unit is not None else None
            r['src'] = src
            r['text'] = PRICE_TEXT if src == 'stp' else (NOPRICE_TEXT if src is None else '')
            if unit is not None and q is not None and q > 1:
                r['total'] = gpl.fmt_dec(unit * q)
        rows.append(r)
    big = decimal.Decimal('1e30')
    rows.sort(key=lambda r: (r['program'].casefold(), _level_key(r['level']),
                             (decimal.Decimal(r['unit']) if r.get('unit') is not None else big), r['sku']))
    out['rows'] = rows
    out['state'] = 'ok' if rows else 'notfound'
    out['count'] = len(rows)
    out['services'] = len({r['sku'] for r in rows})
    out['levels'] = len({r['level'] for r in rows if r['level']})
    out['qty'] = gpl.fmt_dec(q) if q is not None else ''
    out['multi'] = len(acts) > 1
    out['programs'] = [dict(_public(a, today), count=per[a['pid']]) for a in acts]
    for pr in out['programs']:
        for k in ('products', 'services', 'levels', 'mappings', 'file_id'):
            pr.pop(k, None)
    if prices:
        vals = [decimal.Decimal(r['unit']) for r in rows if r.get('unit') is not None]
        out['range'] = [gpl.fmt_dec(min(vals)), gpl.fmt_dec(max(vals))] if vals else None
        out['gpl'] = {'has': bool(gl), 'cisco_date': gl['cisco_date'] if gl else '', 'imported': gl['imported'] if gl else ''}
        out['price_text'] = PRICE_TEXT
    return out
