"""#329 (v1.62.2): Ciscos varslede prisstigning på servicevarer – prislisten og kortet "Cisco-prisstigning" på Min uge.

Ejerens beslutninger 24-11-2026 (kommentarerne på #329 og den samlede spec i AFL-I329-3):
- Prislisten er Ciscos fil "… Price Change Announcement …" (.xlsx). Kun fanen Services bruges. Overskrifterne står i en af de
  første 5 rækker (i Ciscos fil række 2); påkrævet: Service SKU, EMEA Current GPL og EMEA Future GPL – mellemrum og store/små
  bogstaver ignoreres. Ekstra kolonner (fx "Prisstigning i %") bruges ikke – programmet regner selv.
- Ikrafttrædelsesdatoen står ikke i filen og skrives ind ved import (påkrævet).
- Forhåndsvisning før gem (gemmer intet). Gem kontrollerer filen igen (kontrolnøgle = filens sha256 + dato + aktiv liste; ellers
  409). Den nye liste bliver den aktive i én transaktion; tidligere lister bevares (kun tilføjelse, triggere mod sletning og
  ændring). Genimport af samme fil giver samme tal – intet lægges sammen.
- Grundlaget (B3): Ciscos Service-linjer i Fornyelsesoverblikket (renewal_rows, src 'cisco', hovedlinjer), der tæller med som i
  "Status i kvartalet" (period_status.LINE_RULES) og hverken er Booket (også Booket (Cisco)) eller Fravalgt efter den fælles regel
  (renewal.classify_row). Slutdato fra og med i dag til og med samme dato seks måneder frem (recon.add_months). Én gang pr. enhed og
  periode (ident + slutdato). Minor-linjer med egen Service SKU regnes med i stigningen under hovedlinjen, men tæller ikke som ekstra
  berørt enhed.
- Match kun på præcis Service SKU (store bogstaver, uden mellemrum) – intet gæt fra hardwaremodel. Ikke vurderet (med årsag): ingen
  Service SKU på linjen, SKU ikke i prislisten, modstridende dublet i prislisten, antal tomt/0/ikke et tal.
- INGEN beløb eller priser vises nogen steder (ejerens beslutning 10:31). Beløbet bruges kun bag kortet til sorteringen "Størst
  samlet stigning" og sendes aldrig til browseren. Fire sorteringer (10:33); ved lighed højeste %, så kundenavn.
- Kun aflæsning af overblikket – intet skrives, når kortet vises.
"""
import datetime
import decimal
import hashlib
import json
import re
import sqlite3

import history
import period_status
import pmc
import recon

MONTHS = 6
TOP_N = 5
MAX_FILE = 30 * 1024 * 1024
HEAD_ROWS = 5
SHEET = 'services'
COL_SKU, COL_CUR, COL_FUT = 'service sku', 'emea current gpl', 'emea future gpl'
REQUIRED = ((COL_SKU, 'Service SKU'), (COL_CUR, 'EMEA Current GPL'), (COL_FUT, 'EMEA Future GPL'))
INVALID_LABELS = {'sku': 'Tom Service SKU', 'price': 'Tom eller ulæselig pris', 'zero': 'Nuværende pris er 0'}
REASON_LABELS = {'nosku': 'Linjen har ingen Service SKU', 'unknown': 'Service SKU findes ikke i prislisten',
                 'conflict': 'Service SKU står flere gange i prislisten med forskellige priser', 'qty': 'Antal mangler eller er 0'}
SORTS = ('total', 'units', 'pct', 'first')
SORT_LABELS = {'total': 'Størst samlet stigning', 'units': 'Flest berørte enheder', 'pct': 'Højeste stigning i %', 'first': 'Udløber først'}
NOT_RATED_KEY = '__ikke_vurderet'
DEC_PREC = 80   # cifre i decimalberegningen – rigeligt til summen af alle linjers stigning uden afrunding


class Conflict(Exception):
    """Forhåndsvisningen er forældet (filen, datoen eller den aktive prisliste er ændret siden)."""


def setup(c):
    c.execute('CREATE TABLE IF NOT EXISTS price_lists (id INTEGER PRIMARY KEY, imported TEXT NOT NULL, imported_by TEXT, filename TEXT, '
              'effective TEXT NOT NULL, sha TEXT NOT NULL, counts TEXT NOT NULL)')
    c.execute('CREATE TABLE IF NOT EXISTS price_items (list_id INTEGER NOT NULL, sku TEXT NOT NULL, current REAL, future REAL, '
              'conflict INTEGER NOT NULL DEFAULT 0, PRIMARY KEY(list_id, sku))')
    for t in ('price_lists', 'price_items'):   # kun tilføjelse: tidligere prislister bevares til sporbarhed
        c.execute(f"CREATE TRIGGER IF NOT EXISTS {t}_no_delete BEFORE DELETE ON {t} BEGIN SELECT RAISE(ABORT, 'Prislister slettes aldrig'); END")
        c.execute(f"CREATE TRIGGER IF NOT EXISTS {t}_no_update BEFORE UPDATE ON {t} BEGIN SELECT RAISE(ABORT, 'Prislister ændres aldrig'); END")


def _norm_head(v):
    return ' '.join(str(v or '').split()).casefold()


def norm_sku(v):
    return re.sub(r'\s+', '', str(v or '')).upper()


def _price(v):
    s = str(v or '').strip().replace('\xa0', '').replace(' ', '')
    if not s:
        return None
    if ',' in s and '.' not in s:
        s = s.replace(',', '.')
    try:
        x = float(s)
    except ValueError:
        return None
    if x != x or x in (float('inf'), float('-inf')) or x < 0:
        return None
    return x


def parse_date(v):
    """dd-mm-åååå (også dd.mm.åååå, dd/mm/åååå) eller åååå-mm-dd -> ISO. Ellers ValueError."""
    s = str(v or '').strip()
    m = re.fullmatch(r'(\d{1,2})[-./](\d{1,2})[-./](\d{4})', s)
    try:
        if m:
            return datetime.date(int(m.group(3)), int(m.group(2)), int(m.group(1))).isoformat()
        return datetime.date.fromisoformat(s).isoformat()
    except ValueError:
        raise ValueError('Skriv ikrafttrædelsesdatoen som dd-mm-åååå.')


# ------------------------------------------------------------------------------------------------ #336: perioden for udløb
# Ejerens valg A og krav 1–7 af 25-11-2026: kortet, "Grundlaget for …", "Se alle", Mine/Teamets tal og Excel bruger samme periode.
# Standard = i dag til samme dato seks kalendermåneder frem (MONTHS). Begge grænser er inklusive. Perioden huskes ikke (kun på siden),
# og en fra-dato før i dag tager udløbne, åbne fornyelser med efter de gældende regler. Reglen står kun her (period).
DA_MONTHS = ('januar', 'februar', 'marts', 'april', 'maj', 'juni', 'juli', 'august', 'september', 'oktober', 'november', 'december')
_DATE_RE = re.compile(r'(\d{1,2})[-./](\d{1,2})[-./](\d{4})')
_FORM_TEXT = 'Skriv datoen som dd-mm-åååå, fx 01-03-2027.'


class PeriodError(ValueError):
    """Ugyldig periode – `field` er 'from' eller 'to' (det felt, beskeden står under)."""
    def __init__(self, field, msg):
        super().__init__(msg)
        self.field = field


def _period_date(v, field):
    s = str(v or '').strip()
    if not s:
        raise PeriodError(field, 'Skriv en fra-dato.' if field == 'from' else 'Skriv en til-dato.')
    m = _DATE_RE.fullmatch(s)
    if m:
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
    else:
        m = re.fullmatch(r'(\d{4})-(\d{2})-(\d{2})', s)
        if not m:
            raise PeriodError(field, _FORM_TEXT)
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
    if not 1 <= mo <= 12 or not 1900 <= y <= 9998 or d < 1:
        raise PeriodError(field, _FORM_TEXT)
    try:
        return datetime.date(y, mo, d)
    except ValueError:
        last = (datetime.date(y + (mo == 12), mo % 12 + 1, 1) - datetime.timedelta(days=1)).day
        raise PeriodError(field, f'{d:02d}-{mo:02d}-{y} findes ikke. {DA_MONTHS[mo - 1].capitalize()} {y} har {last} dage.')


def default_period(today):
    return today, recon.add_months(today, MONTHS)


def period(frm, to, today):
    """(fra, til, valgt). Begge None = standardperioden. Ellers skal begge være gyldige kalenderdatoer og fra ≤ til
    (PeriodError med feltet). `valgt` = perioden er en anden end standarden."""
    dlo, dhi = default_period(today)
    if frm is None and to is None:
        return dlo, dhi, False
    lo = _period_date(frm, 'from')
    hi = _period_date(to, 'to')
    if lo > hi:
        raise PeriodError('to', 'Til-datoen skal være samme dag som fra-datoen eller senere.')
    return lo, hi, (lo, hi) != (dlo, dhi)


_NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
_RNS = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
MAX_PART = 200 * 1024 * 1024   # udpakket størrelse pr. del (værn mod zip-bombe)


def _services_rows(blob):
    """Review AFL-330-2 fund 5: kun fanen Services læses. Returnerer [(Excel-rækkenummer, {kolonne: tekst})] for udfyldte rækker. Fanen findes i projektmappens faneregister (workbook.xml + relationer),
    FØR rækkedata læses; andre faner (fx Products) pakkes aldrig ud. Rækkerne læses strømmende. [{kolonne: tekst}] pr. række."""
    import io
    import posixpath
    import zipfile
    import xml.etree.ElementTree as ET
    try:
        z = zipfile.ZipFile(io.BytesIO(blob))
    except zipfile.BadZipFile:
        raise ValueError('Filen kan ikke læses som en Excel-fil (.xlsx).')
    with z:
        names = set(z.namelist())
        if 'xl/workbook.xml' not in names or len(names) > 500:
            raise ValueError('Filen kan ikke læses som en Excel-fil (.xlsx).')

        def part(path):
            info = z.getinfo(path)
            if info.file_size > MAX_PART:
                raise ValueError('Filen er for stor udpakket.')
            return z.open(info)
        try:
            wb = ET.parse(part('xl/workbook.xml')).getroot()
            rels = ET.parse(part('xl/_rels/workbook.xml.rels')).getroot() if 'xl/_rels/workbook.xml.rels' in names else []
        except ET.ParseError:
            raise ValueError('Filen kan ikke læses som en Excel-fil (.xlsx).')
        targets = {x.get('Id'): x.get('Target') for x in rels}
        path = None
        for sh in wb.iter(_NS + 'sheet'):
            if _norm_head(sh.get('name')) == SHEET:
                t = targets.get(sh.get(_RNS + 'id')) or ''
                path = t.lstrip('/') if t.startswith('/') else posixpath.normpath('xl/' + t)
                break
        if path is None:
            raise ValueError('Filen har ingen fane, der hedder Services.')
        if path not in names:
            raise ValueError('Fanen Services kan ikke læses.')
        ss = []
        try:
            if 'xl/sharedStrings.xml' in names:
                for _ev, el in ET.iterparse(part('xl/sharedStrings.xml')):
                    if el.tag == _NS + 'si':
                        ss.append(''.join(el.itertext()))
                        el.clear()
            rows, rn = [], 0
            for _ev, row in ET.iterparse(part(path)):
                if row.tag != _NS + 'row':
                    continue
                # Review AFL-330-4 fund 3: Excels eget rækkenummer (attributten r) bevares – tomme rækker tæller med i "række 1–5"
                r_attr = row.get('r', '')
                rn = int(r_attr) if r_attr.isdigit() else rn + 1
                vals = {}
                for cell in row.findall(_NS + 'c'):
                    m = re.match(r'[A-Z]+', cell.get('r', ''))
                    if not m:
                        continue
                    v, inline = cell.find(_NS + 'v'), cell.find(_NS + 'is')
                    val = v.text if v is not None and v.text else ''.join(inline.itertext()) if inline is not None else ''
                    if cell.get('t') == 's' and val:
                        val = ss[int(val)]
                    vals[m.group()] = str(val).strip()
                row.clear()
                if any(vals.values()):
                    rows.append((rn, vals))
        except (ET.ParseError, ValueError, IndexError):
            raise ValueError('Fanen Services kan ikke læses.')
        return rows


def parse(blob):
    """Læs prisfilen i hukommelsen. {'items': {sku: (nuværende, ny)}, 'conflicts': set, 'invalid': {årsag: antal}, 'rows': n}.
    ValueError med dansk besked, når filen ikke kan bruges."""
    if not blob:
        raise ValueError('Filen er tom.')
    if len(blob) > MAX_FILE:
        raise ValueError('Filen er for stor (højst 30 MB).')
    rows = _services_rows(blob)
    head_i, cols = None, {}
    for i, (rn, row) in enumerate(rows):
        if rn > HEAD_ROWS:
            break
        found = {_norm_head(v): k for k, v in row.items()}
        if COL_SKU in found:
            head_i, cols = i, found
            break
    if head_i is None:
        raise ValueError('Fanen Services mangler kolonnen Service SKU i de første 5 rækker.')
    missing = [label for key, label in REQUIRED if key not in cols]
    if missing:
        raise ValueError('Fanen Services mangler ' + (' og '.join(missing) if len(missing) < 3 else ', '.join(missing)) + '.')
    ks, kc, kf = cols[COL_SKU], cols[COL_CUR], cols[COL_FUT]
    items, conflicts, invalid, n = {}, set(), {k: 0 for k in INVALID_LABELS}, 0
    for _rn, row in rows[head_i + 1:]:
        sku, cur_raw, fut_raw = row.get(ks, ''), row.get(kc, ''), row.get(kf, '')
        if not str(sku).strip() and not str(cur_raw).strip() and not str(fut_raw).strip():
            continue   # tom række
        n += 1
        sku = norm_sku(sku)
        cur, fut = _price(cur_raw), _price(fut_raw)
        if not sku:
            invalid['sku'] += 1
        elif cur is None or fut is None:
            invalid['price'] += 1
        elif cur == 0:
            invalid['zero'] += 1
        else:
            pair = (cur, fut)   # review AFL-330-2 fund 6: prisen gemmes med fuld præcision (ingen afrunding til 0)
            if sku in conflicts:
                continue
            old = items.get(sku)
            if old is None:
                items[sku] = pair
            elif old != pair:   # samme SKU med forskellige priser: ikke vurderet
                del items[sku]
                conflicts.add(sku)
    if not items:
        raise ValueError('Fanen Services har ingen gyldige rækker.')
    return {'items': items, 'conflicts': conflicts, 'invalid': invalid, 'rows': n}


def _counts(p):
    up = sum(f > c for c, f in p['items'].values())
    down = sum(f < c for c, f in p['items'].values())
    return {'rows': p['rows'], 'skus': len(p['items']), 'up': up, 'down': down, 'same': len(p['items']) - up - down,
            'invalid': sum(p['invalid'].values()), 'invalid_by': dict(p['invalid']), 'conflicts': len(p['conflicts'])}


def active(c):
    try:
        r = c.execute('SELECT id,imported,filename,effective,counts FROM price_lists ORDER BY id DESC LIMIT 1').fetchone()
    except sqlite3.OperationalError:
        return None
    if not r:
        return None
    return {'id': r[0], 'imported': r[1], 'filename': r[2] or '', 'effective': r[3], 'counts': json.loads(r[4] or '{}')}


def _token(blob, effective, act):
    return hashlib.sha256(blob).hexdigest() + ':' + effective + ':' + str(act['id'] if act else 0)


def preview(c, blob, effective_raw=''):
    """Forhåndsvisning – gemmer intet. Datoen er valgfri her (Gem kræver den); kontrolnøglen følger datoen."""
    p = parse(blob)
    eff = parse_date(effective_raw) if str(effective_raw or '').strip() else ''
    act = active(c)
    return {'counts': _counts(p), 'invalid_labels': INVALID_LABELS, 'effective': eff,
            'token': _token(blob, eff, act) if eff else '', 'active': _public(act)}


def save(c, activity, blob, effective_raw, token, filename='', who=''):
    """Gem prislisten som den aktive (i den igangværende transaktion). Kræver dato og en frisk kontrolnøgle."""
    if not str(effective_raw or '').strip():
        raise ValueError('Skriv ikrafttrædelsesdatoen (dd-mm-åååå), før prislisten gemmes.')
    eff = parse_date(effective_raw)
    p = parse(blob)
    act = active(c)
    if token != _token(blob, eff, act):
        raise Conflict('Forhåndsvisningen er forældet – prislisten eller datoen er ændret siden. Se den nye forhåndsvisning, og gem igen.')
    counts = _counts(p)
    now = datetime.datetime.now().isoformat(timespec='seconds')
    cur = c.execute('INSERT INTO price_lists(imported,imported_by,filename,effective,sha,counts) VALUES(?,?,?,?,?,?)',
                    (now, str(who or '')[:120], str(filename or '')[:200], eff, hashlib.sha256(blob).hexdigest(), json.dumps(counts)))
    lid = cur.lastrowid
    c.executemany('INSERT INTO price_items(list_id,sku,current,future,conflict) VALUES(?,?,?,?,0)',
                  ((lid, s, cu, fu) for s, (cu, fu) in p['items'].items()))
    c.executemany('INSERT INTO price_items(list_id,sku,current,future,conflict) VALUES(?,?,NULL,NULL,1)', ((lid, s) for s in sorted(p['conflicts'])))
    activity.log(c, 'price_list_imported', 'import', 'prisliste-%d' % lid, ref=str(filename or '')[:200], source='import',
                 details={'ikrafttraedelse': eff, 'skus': counts['skus'], 'stiger': counts['up'], 'falder': counts['down'],
                          'uaendret': counts['same'], 'ugyldige': counts['invalid'], 'modstridende': counts['conflicts']})
    return {'ok': True, 'id': lid, 'counts': counts, 'active': _public(active(c))}


def _public(act):
    return None if not act else {'id': act['id'], 'imported': act['imported'], 'filename': act['filename'], 'effective': act['effective'],
                                 'counts': act['counts']}


def status(db):
    """GET /api/prisliste – den aktive prislistes oplysninger (ingen priser)."""
    with sqlite3.connect(db) as c:
        setup(c)
        lo, hi = default_period(datetime.date.today())
        return {'active': _public(active(c)), 'default_from': lo.isoformat(), 'default_to': hi.isoformat()}   # #336: eksportens standardforslag


# ------------------------------------------------------------------------------------------------ beregningen bag kortet
def _qty(v):
    try:
        x = float(str(v or '').strip().replace(',', '.'))
    except ValueError:
        return None
    return x if x > 0 and x == x and x != float('inf') else None


def _services_imported(c):
    """Datoen for den ældste af de Services-filer, de nuværende linjer kommer fra (#260: alderen følger den ældste fil)."""
    try:
        r = c.execute("SELECT MIN(imported) FROM ccwr_imports WHERE id IN (SELECT DISTINCT last_import_id FROM ccwr_lines "
                      "WHERE category='service' AND in_latest=1)").fetchone()
    except sqlite3.OperationalError:
        return ''
    return (r[0] or '')[:10] if r else ''


def _attach_minors(c, kept):
    """B3: minor-linjer med egen Service SKU hører til hovedlinjen i grundlaget – også når minorens egen slutdato ligger uden for
    vinduet (review AFL-330-2 fund 2). Kun sikker kobling: blandt ALLE Ciscos hovedlinjer (alle perioder) med minorens Parent
    Instance vælges den med samme slutdato; findes ingen med samme slutdato, kun når enheden har netop én hovedlinje og minoren
    netop én række. Ellers kobles minoren ikke (intet gæt). Samme minor og periode én gang."""
    by_inst = {}
    for r in kept:
        if history._norm(r['instance']):
            by_inst.setdefault(history._norm(r['instance']), []).append(r)
    if not by_inst:
        return
    ends = {}   # instans -> de forskellige perioder (slutdatoer) blandt alle hovedlinjer – en dublet er samme periode (review AFL-330-4 fund 1)
    for inst, end in c.execute("SELECT instance,end_iso FROM renewal_rows WHERE src='cisco' AND minor=0 AND category='service'"):
        n = history._norm(inst)
        if n in by_inst:
            ends.setdefault(n, set()).add(end or '')
    minors = [dict(m) for m in c.execute("SELECT rid,ident,end_iso,instance,serial,product,line_key,quantity,parent_instance FROM renewal_rows "
                                         "WHERE src='cisco' AND minor=1 AND category='service' ORDER BY rid")
              if history._norm(m['parent_instance']) in by_inst]
    per_ident = {}
    for m in minors:
        per_ident.setdefault(m['ident'] or ('rid', m['rid']), set()).add(m['end_iso'])
    seen = set()
    for m in minors:
        n = history._norm(m['parent_instance'])
        k = (m['ident'] or ('rid', m['rid']), m['end_iso'])
        if k in seen:
            continue
        all_ends = ends.get(n, set())
        if m['end_iso'] in all_ends:
            host = [r for r in by_inst[n] if r['end_iso'] == m['end_iso']]
        elif m['end_iso'] not in all_ends and len(all_ends) == 1 and len(per_ident[k[0]]) == 1:
            host = by_inst[n]
        else:
            host = []
        if len(host) != 1:
            continue
        seen.add(k)
        host[0]['minors'].append(m)


def _lines(db, today, me='', lo=None, hi=None):
    """(aktiv prisliste, vurderede/ikke vurderede hovedlinjer med minor-linjer, grouped, meta). Kun aflæsning.
    #336: udløb fra og med `lo` til og med `hi` (standard: i dag til i dag + MONTHS)."""
    import home
    import renewal
    renewal.rebuild(db)
    dlo, dhi = default_period(today)
    lo, hi = lo or dlo, hi or dhi
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        setup(c)
        act = active(c)
        if not act:
            return None, [], False, {}
        mapping, _ = home._employees(c)
        canon = lambda v: mapping.get(str(v or '').strip().casefold(), str(v or '').strip())
        rules = ','.join(repr(x) for x in period_status.LINE_RULES)
        sel = ('rid,ident,customer,customer_id,owner,end_iso,rule,customer_status,category,instance,serial,product,nav,pmc_id,cisco_next,'
               "line_key,quantity,parent_instance,COALESCE(card_key,'') AS card_key,COALESCE(kon_label,'') AS kon_label,"
               "COALESCE(deb_no,'') AS deb_no,COALESCE(deb_label,'') AS deb_label,COALESCE(acc_id,'') AS acc_id")
        mains = [dict(r) for r in c.execute(f"SELECT {sel} FROM renewal_rows WHERE src='cisco' AND minor=0 AND category='service' "
                                            f"AND rule IN ({rules}) AND end_iso BETWEEN ? AND ? ORDER BY rid",
                                            (lo.isoformat(), hi.isoformat()))]
        offers = renewal._offers(c, [r['pmc_id'] for r in mains])
        links = pmc.quote_links(db)
        kept, seen = [], set()
        for r in mains:
            # Review AFL-330-2 fund 4: først grundlaget (B3), så én gang pr. enhed og periode (#286) – en Booket/Fravalgt dublet
            # skjuler aldrig en åben række for samme enhed. Dubletten fjernes før Mine tal, så teamets tal = summen af alles.
            cat = renewal.classify_row(r, offers, links)[0]
            if cat in ('booked', 'declined'):
                continue
            k = (r['ident'] or ('rid', r['rid']), r['end_iso'])
            if k in seen:
                continue
            seen.add(k)
            r['cat'] = cat
            r['owner_c'] = canon(r['owner'])
            r['minors'] = []
            kept.append(r)
        if me:
            kept = [r for r in kept if r['owner_c'] == me]
        _attach_minors(c, kept)
        keys = [r['line_key'] for r in kept if r['line_key']] + [m['line_key'] for r in kept for m in r['minors'] if m['line_key']]
        skus = {}
        for i in range(0, len(keys), 900):
            part = keys[i:i + 900]
            try:
                skus.update({k: s for k, s in c.execute(f'SELECT line_key,service_sku FROM ccwr_lines WHERE line_key IN ({",".join("?" * len(part))})', part)})
            except sqlite3.OperationalError:
                break
        wanted = {norm_sku(s) for s in skus.values() if norm_sku(s)}
        prices = {}
        wl = sorted(wanted)
        for i in range(0, len(wl), 900):
            part = wl[i:i + 900]
            for s, cu, fu, cf in c.execute(f'SELECT sku,current,future,conflict FROM price_items WHERE list_id=? AND sku IN ({",".join("?" * len(part))})',
                                           [act['id']] + part):
                prices[s] = None if cf else (cu, fu)
        meta = {'services_imported': _services_imported(c)}
    grouped = home._overview_has_koncern(db)

    def rate(x):
        sku = norm_sku(skus.get(x['line_key'], '') if x['line_key'] else '')
        x['sku'] = sku
        x['qty'] = _qty(x['quantity'])
        if not sku or sku in ('-', '--'):
            x['reason'] = 'nosku'
        elif sku not in prices:
            x['reason'] = 'unknown'
        elif prices[sku] is None:
            x['reason'] = 'conflict'
        elif x['qty'] is None:
            x['reason'] = 'qty'
        elif not prices[sku][0] or prices[sku][0] <= 0:
            x['reason'] = 'conflict'   # kan ikke ske efter importens kontrol – men aldrig division med 0
        else:
            cu, fu = _dec(prices[sku][0]), _dec(prices[sku][1])
            q = _dec(x['qty'])
            x['reason'] = ''
            # Review AFL-330-4 fund 2: eksakte decimaltal – et fald, der modsvarer en stigning, giver præcis 0, og en lille reel
            # stigning forsvinder aldrig i en stor basis (ingen tolerance)
            x['inc'], x['base'] = (fu - cu) * q, cu * q
            x['pct'] = float((fu - cu) / cu * 100)
            return
        x['inc'] = x['base'] = decimal.Decimal(0)
        x['pct'] = None
    for r in kept:
        rate(r)
        for m in r['minors']:
            rate(m)
        r['changed'] = any(x['reason'] == '' and x['inc'] != 0 for x in [r] + r['minors'])
        # Review AFL-330-2 fund 3: berørt ENHED kun når hovedlinjens egen pris ændres; en minor bidrager kun til stigningen
        r['unit_changed'] = r['reason'] == '' and r['inc'] != 0
        r['rated'] = any(x['reason'] == '' for x in [r] + r['minors'])
    return act, kept, grouped, meta


def _dec(v):
    """Eksakt decimaltal af en gemt pris/et antal (repr giver Pythons korteste eksakte tekst for kommatallet)."""
    return v if isinstance(v, decimal.Decimal) else decimal.Decimal(repr(float(v)))


def _cust_key(r, grouped):
    if grouped:
        return (r['card_key'], r['kon_label'] or r['card_key'], 'koncern') if r['card_key'] else (None, None, None)
    name = r['customer'] or '(ukendt kunde)'
    return name, name, 'kunde'


def _customers(kept, grouped, effective):
    """Review AFL-330-2 fund 1: vægtet % = samlet stigning ÷ samlet basis over ALLE kundens vurderede linjer i grundlaget (også
    linjer med uændret pris) – uafhængigt af, om en pris står på hoved- eller minor-linjen. Berørte linjer, næste udløb og
    serviceansvarlig følger linjerne med prisændring; berørte enheder kun hovedlinjer, hvis egen pris ændres (fund 3)."""
    groups, uden = {}, 0
    for r in kept:
        if not r['rated']:
            continue
        key, label, kind = _cust_key(r, grouped)
        if key is None:
            uden += r['changed']
            continue
        g = groups.setdefault(key, {'key': key, 'customer': label, 'kind': kind, 'inc': decimal.Decimal(0), 'base': decimal.Decimal(0), 'units': 0.0, 'lines': 0,
                                    'next': '', 'owners': {}})
        for x in [r] + r['minors']:
            if x['reason'] == '':
                g['inc'] += _dec(x['inc'])
                g['base'] += _dec(x['base'])
        if not r['changed']:
            continue
        if r['unit_changed']:
            g['units'] += r['qty']
        g['lines'] += 1
        g['next'] = min(g['next'] or r['end_iso'], r['end_iso'])
        if r['owner_c']:
            g['owners'][r['owner_c']] = g['owners'].get(r['owner_c'], 0) + 1
    out = []
    for g in groups.values():
        if not g['lines'] or g['inc'] <= 0:
            continue   # kun kunder med positiv samlet stigning (eksakt – ingen tolerance)
        g['pct_raw'] = float(g['inc'] / g['base'] * 100) if g['base'] else 0.0
        own = sorted(g.pop('owners').items(), key=lambda kv: (-kv[1], kv[0].casefold()))
        g['owner'] = own[0][0] if own else ''
        g['owner_more'] = max(0, len(own) - 1)
        g['before'] = bool(effective and g['next'] < effective)
        out.append(g)
    return out, uden


def _order(sort):
    tie = lambda g: (-round(g['pct_raw'], 9), g['customer'].casefold(), g['key'])
    if sort == 'units':
        return lambda g: (-g['units'],) + tie(g)
    if sort == 'pct':
        return tie
    if sort == 'first':
        return lambda g: (g['next'],) + tie(g)
    return lambda g: (-g['inc'],) + tie(g)


def _units(v):
    return int(v) if float(v).is_integer() else round(v, 2)


def _pub(g):
    """Kortets felter for én kunde – aldrig beløb eller priser."""
    return {'key': g['key'], 'customer': g['customer'], 'kind': g['kind'], 'next': g['next'], 'before': g['before'],
            'units': _units(g['units']), 'lines': g['lines'], 'pct': round(g['pct_raw'], 1), 'owner': g['owner'], 'owner_more': g['owner_more']}


def card(db, me='', today=None, frm=None, to=None):
    """Kortet på Min uge (i /api/home og – med en valgt periode, #336 – /api/home/prisstigning-kort). Kun aflæsning."""
    with decimal.localcontext() as ctx:
        ctx.prec = DEC_PREC
        return _card(db, me, today, frm, to)


def _card(db, me='', today=None, frm=None, to=None):
    today = today or datetime.date.today()
    lo, hi, chosen = period(frm, to, today)
    act, kept, grouped, meta = _lines(db, today, me, lo, hi)
    dlo, dhi = default_period(today)
    base = {'from': lo.isoformat(), 'to': hi.isoformat(), 'chosen': chosen, 'default_from': dlo.isoformat(), 'default_to': dhi.isoformat(),
            'sorts': [{'key': k, 'label': SORT_LABELS[k]} for k in SORTS], 'top_n': TOP_N}
    if not act:
        return dict(base, state='nolist')
    custs, uden = _customers(kept, grouped, act['effective'])
    # #331 krav 10 ("Se alle"): hele listen i hver sortering sendes med, når der er flere end de viste – kun kortets felter (_pub),
    # aldrig beløb eller priser (#329). Tallene er de samme; kun rækkefølgen og antallet, der vises, skifter.
    tops, pub, order = {}, {}, {}
    for s in SORTS:
        ranked = sorted(custs, key=_order(s))
        tops[s] = [g['key'] for g in ranked[:TOP_N]]
        if len(ranked) > TOP_N:
            order[s] = [g['key'] for g in ranked]
        for g in (ranked if len(ranked) > TOP_N else ranked[:TOP_N]):
            pub[g['key']] = _pub(g)
    not_rated = sum((r['reason'] != '') + sum(m['reason'] != '' for m in r['minors']) for r in kept)
    return dict(base, state='ok' if custs else 'none', effective=act['effective'], list_imported=act['imported'][:10],
                services_imported=meta.get('services_imported', ''), grouped=grouped, customers=pub, tops=tops, order=order, total=len(custs),
                lines=sum(r['changed'] for r in kept), uden=uden, not_rated=not_rated)


def _pp_map(db, kept):
    """Kendte quoteudløb: Price Protection på den nyeste version af gemte Renewal-tilbud, der sikkert peger på linjen (samme
    tilbudskobling som tilbudsbehandlingen – pmc.matches_for_row). Kun aflæsning."""
    links = pmc.quote_links(db)
    want = {}
    for r in kept:
        for m in pmc.matches_for_row(r, links):
            if (m.get('kind') or 'renewal') != 'renewal' or not m.get('latest') or pmc.link_is_old(m, r['end_iso']):
                continue
            want.setdefault(r['rid'], set()).add(m['id'])
    ids = sorted({i for s in want.values() for i in s})
    info = {}
    with sqlite3.connect(db) as c:
        for i in range(0, len(ids), 900):
            part = ids[i:i + 900]
            try:
                for qid, pp, draft, ver in c.execute(f"SELECT id,COALESCE(price_protection,''),draft,version FROM quotes WHERE id IN ({','.join('?' * len(part))})", part):
                    info[qid] = (str(pp or '').strip()[:10], draft or '', ver)
            except sqlite3.OperationalError:
                break
    out = {}
    for rid, qs in want.items():
        out[rid] = sorted(({'pp': info[q][0], 'quote': f'{info[q][1]} v{info[q][2]}'.strip()} for q in qs if q in info and info[q][0]),
                          key=lambda x: x['pp'])
    return out


def basis(db, key, me='', today=None, frm=None, to=None):
    with decimal.localcontext() as ctx:
        ctx.prec = DEC_PREC
        return _basis(db, key, me, today, frm, to)


def _basis(db, key, me='', today=None, frm=None, to=None):
    """GET /api/home/prisstigning?key=… – "Grundlaget for <kunde>": linjerne bag kundens tal (eller de ikke vurderede linjer).
    Ingen priser eller beløb – kun antal, Service SKU, slutdato, stigning i % og før/efter prisændringen. Kun aflæsning."""
    today = today or datetime.date.today()
    key = str(key or '')[:300]
    if not key:
        raise ValueError('Vælg en kunde')
    lo, hi, chosen = period(frm, to, today)
    act, kept, grouped, meta = _lines(db, today, me, lo, hi)
    if not act:
        return {'state': 'nolist'}
    eff = act['effective']
    if key == NOT_RATED_KEY:
        rows = [r for r in kept if r['reason'] or any(m['reason'] for m in r['minors'])]
        label = 'Linjer, der ikke kunne vurderes'
        cust = None
    else:
        rows = [r for r in kept if r['rated'] and _cust_key(r, grouped)[0] == key]   # alle vurderede linjer = procentens grundlag
        if not any(r['changed'] for r in rows):
            raise LookupError('Kunden har ingen linjer med prisstigning i perioden.')
        custs, _u = _customers(rows, grouped, eff)
        cust = _pub(custs[0]) if custs else None
        label = _cust_key(rows[0], grouped)[1]
    pp = _pp_map(db, rows)
    out = []

    def item(x, r, minor):
        return {'minor': minor, 'instance': x['instance'] or '', 'serial': x['serial'] or '', 'product': x['product'] or '',
                'sku': x['sku'], 'qty': _units(x['qty']) if x['qty'] is not None else None, 'end': x['end_iso'] or '',
                'pct': round(x['pct'], 1) if x['pct'] is not None else None, 'before': bool(eff and (x['end_iso'] or '') < eff),
                'reason': REASON_LABELS.get(x['reason'], '') if x['reason'] else '', 'customer': r['customer'] or '',
                'changed': x['reason'] == '' and x['inc'] != 0, 'unit': (not minor) and x['reason'] == '' and x['inc'] != 0,
                'pp': [] if minor else pp.get(r['rid'], []), 'owner': r['owner_c']}
    for r in sorted(rows, key=lambda r: (r['end_iso'], (r['customer'] or '').casefold(), r['rid'])):
        if key == NOT_RATED_KEY:
            if r['reason']:
                out.append(item(r, r, False))
            out.extend(item(m, r, True) for m in r['minors'] if m['reason'])
        else:
            out.append(item(r, r, False))
            out.extend(item(m, r, True) for m in r['minors'] if m['reason'] == '')
    names = sorted({r['customer'] for r in rows if r['customer']}, key=str.casefold)
    return {'state': 'ok', 'key': key, 'label': label, 'kind': cust['kind'] if cust else '', 'customer': cust, 'items': out,
            'effective': eff, 'from': lo.isoformat(), 'to': hi.isoformat(), 'chosen': chosen, 'grouped': grouped,
            'accounts': names, 'reasons': REASON_LABELS}


# ------------------------------------------------------------------------------------------------ #331: internt Excel-udtræk
# Ejerbeslutning 1–3 af 24-11-2026 (AFL-I331-4) og krav 1–9 på #331: kun administratoren (ADMIN_POST), kun den aktive prisliste, samme
# grundlag, periode og beregning som kortet for samme valg (Teamets tal / Kun mine kunder). UNDTAGELSE fra #329 kun for denne interne fil:
# GPL før/efter og stigning i beløb vises. Intet skrives i databasen (kun hændelsen `export` i app.py, uden kundedata).
SCOPES = {'team': 'Teamets tal', 'mine': 'Kun mine kunder'}
UNKNOWN = 'ukendt'
MARK_BEFORE, MARK_UDEN = 'Udløber før ikrafttræden', 'Berørt – uden debitor'
STATUS_LABELS = {'none': 'Ikke behandlet', 'in_progress': 'I gang'}
KUNDE_COLS = ('Koncern', 'Debitor / debitornr.', 'Kundenavn', 'Serviceansvarlig', 'Berørte linjer', 'Sum nuværende GPL',
              'Sum fremtidig GPL', 'Stigning (beløb)', 'Stigning (%)')
ENHED_COLS = ('Koncern', 'Debitor / debitornr.', 'Kundenavn', 'Serviceansvarlig', 'Instansnummer', 'Produkt-ID', 'Serienr.',
              'Service SKU', 'Slutdato', 'Antal', 'Nuværende GPL (pr. stk.)', 'Fremtidig GPL (pr. stk.)', 'Stigning (beløb)',
              'Stigning (%)', 'Status', 'Markering', 'Price Protection', 'Cisco-kontonavn', 'Cisco-konto-ID')


def filename(effective, scope, lo, hi):
    """Filnavnet uden kundenavne (fortolkning f) – #336: med periodens fra- og til-dato (Project Managers afgørelse 25-11-2026)."""
    return f'Cisco-prisstigning_{effective}_{scope}_{lo.isoformat()}_{hi.isoformat()}.xlsx'


def export_data(db, scope, me='', today=None, frm=None, to=None):
    """Udtrækkets rækker (uden Excel). scope 'team' eller 'mine' (mine = linjer, hvor profilen er ansvarlig – som kortets Mine tal).
    #336: frm/to = eksportens egen periode (begge None = standardperioden); den gemmes ikke og ændrer ikke kortet."""
    with decimal.localcontext() as ctx:
        ctx.prec = DEC_PREC
        return _export_data(db, scope, me, today, frm, to)


def _export_data(db, scope, me, today, frm=None, to=None):
    if scope not in SCOPES:
        raise ValueError('Vælg Teamets tal eller Kun mine kunder.')
    if scope == 'mine' and not me:
        raise ValueError('Kun mine kunder kræver en profil.')
    today = today or datetime.date.today()
    lo, hi, chosen = period(frm, to, today)
    act, kept, grouped, meta = _lines(db, today, me if scope == 'mine' else '', lo, hi)
    if not act:
        raise LookupError('Indlæs Ciscos prisliste først.')
    eff = act['effective']
    custs, _uden = _customers(kept, grouped, eff)
    keep = {g['key'] for g in custs}
    by_key = {}
    for r in kept:
        by_key.setdefault(_cust_key(r, grouped)[0], []).append(r)
    kunder = []
    for g in sorted(custs, key=_order('total')):
        rows = [r for r in by_key.get(g['key'], []) if r['changed']]
        debs = sorted({r['deb_no'] for r in rows if r['deb_no']}, key=lambda d: (len(d), d))
        names = sorted({r['customer'] for r in rows if r['customer']}, key=str.casefold)
        owner = g['owner'] + (f' +{g["owner_more"]}' if g['owner_more'] else '')
        kunder.append({'koncern': g['customer'] if g['kind'] == 'koncern' else '', 'debitor': ', '.join(debs),
                       'kunde': ', '.join(names) or g['customer'], 'owner': owner, 'lines': g['lines'],
                       'cur': g['base'], 'fut': g['base'] + g['inc'], 'inc': g['inc'],
                       'pct': g['inc'] / g['base'] if g['base'] else None})
    units = []
    pp = _pp_map(db, [r for r in kept if r['unit_changed']])
    for r in sorted(kept, key=lambda r: (r['end_iso'], (r['customer'] or '').casefold(), r['rid'])):
        if not r['unit_changed']:
            continue   # krav 3 / fortolkning b: kun hovedlinjer, hvis egen pris ændres
        key = _cust_key(r, grouped)[0]
        # Review AFL-332-2: "uden debitor" afgøres af LINJENS egen debitortilknytning (deb_no) – ikke af kortets kundegruppering.
        # Uden placerede konti (ingen koncerner) grupperer kortet pr. kundenavn, men linjerne har stadig ingen debitor (krav 5).
        uden = not str(r.get('deb_no') or '').strip()
        if not uden and key not in keep:
            continue   # fortolkning c: kunder med samlet stigning ≤ 0 er udeladt i begge faner
        marks = ([MARK_BEFORE] if eff and r['end_iso'] < eff else []) + ([MARK_UDEN] if uden else [])
        cu = r['base'] / _dec(r['qty']) if r['qty'] else None
        fu = (r['base'] + r['inc']) / _dec(r['qty']) if r['qty'] else None
        units.append({'koncern': r['kon_label'] if grouped and not uden else '', 'debitor': r['deb_label'] or r['deb_no'],
                      'kunde': r['customer'] or '', 'owner': r['owner_c'], 'instance': r['instance'] or '', 'product': r['product'] or '',
                      'serial': r['serial'] or '', 'sku': r['sku'], 'end': r['end_iso'] or '', 'qty': r['qty'], 'cur': cu, 'fut': fu,
                      'inc': r['inc'], 'pct': (r['inc'] / r['base']) if r['base'] else None,
                      'status': STATUS_LABELS.get(r['cat'], r['cat']), 'mark': ' · '.join(marks),
                      'pp': min((x['pp'] for x in pp.get(r['rid'], [])), default=''),
                      'acc_name': r['customer'] or '', 'acc_id': r['acc_id'] or ''})
    reasons = {k: 0 for k in REASON_LABELS}
    for r in kept:
        for x in [r] + r['minors']:
            if x['reason']:
                reasons[x['reason']] += 1
    about = {'filename': act['filename'], 'imported': act['imported'][:10], 'effective': eff, 'services': meta.get('services_imported', ''),
             'from': lo.isoformat(), 'to': hi.isoformat(), 'chosen': chosen, 'scope': SCOPES[scope],
             'customers': len(kunder), 'lines': len(units), 'uden': sum(MARK_UDEN in u['mark'] for u in units),
             'reasons': reasons, 'not_rated': sum(reasons.values())}
    return {'kunder': kunder, 'enheder': units, 'about': about, 'filename': filename(eff, scope, lo, hi)}


def _num(v):
    """Beløb/pris som tal – eller "ukendt" (aldrig 0) når værdien ikke kendes (krav 3)."""
    return UNKNOWN if v is None else float(v)


def export_xlsx(db, scope, me='', today=None, frm=None, to=None):
    """(xlsx-bytes, filnavn, optælling til loggen). Kun aflæsning – intet gemmes."""
    import io
    import atea_style as A
    today = today or datetime.date.today()
    d = export_data(db, scope, me, today, frm, to)
    out = io.BytesIO()
    wb = A.workbook(out)
    F = A.excel_formats(wb)
    money = wb.add_format({'font_name': A.EXCEL_FONT, 'num_format': '#,##0.00'})
    pct = wb.add_format({'font_name': A.EXCEL_FONT, 'num_format': '0.0%'})
    date = wb.add_format({'font_name': A.EXCEL_FONT, 'num_format': 'dd-mm-yyyy'})
    stamp = wb.add_format({'font_name': A.EXCEL_FONT, 'num_format': 'dd-mm-yyyy hh:mm'})

    def dt(v):
        try:
            return datetime.datetime.strptime(str(v)[:10], '%Y-%m-%d')
        except ValueError:
            return None

    def put(ws, r, c, v, fmt=None):
        if v is None or v == '':
            ws.write_blank(r, c, None)
        elif isinstance(v, str):
            ws.write_string(r, c, v)
        elif fmt is date:
            ws.write_datetime(r, c, v, date)
        else:
            ws.write_number(r, c, v, fmt) if fmt else ws.write_number(r, c, v)

    def sheet(name, cols, widths):
        ws = wb.add_worksheet(name)
        for i, h in enumerate(cols):
            ws.write(0, i, h, F['head'])
            ws.set_column(i, i, widths[i])
        ws.freeze_panes(1, 0)
        return ws

    ws = sheet('Kunder', KUNDE_COLS, (30, 22, 36, 22, 12, 16, 16, 16, 12))
    for i, k in enumerate(d['kunder'], 1):
        for c, (v, f) in enumerate(((k['koncern'], None), (k['debitor'], None), (k['kunde'], None), (k['owner'], None), (k['lines'], None),
                                    (_num(k['cur']), money), (_num(k['fut']), money), (_num(k['inc']), money),
                                    (_num(k['pct']), pct))):
            put(ws, i, c, v, f)
    if d['kunder']:
        ws.autofilter(0, 0, len(d['kunder']), len(KUNDE_COLS) - 1)
    ws = sheet('Enheder', ENHED_COLS, (26, 26, 30, 20, 14, 18, 16, 22, 12, 8, 14, 14, 14, 12, 14, 30, 14, 30, 14))
    for i, u in enumerate(d['enheder'], 1):
        vals = ((u['koncern'], None), (u['debitor'], None), (u['kunde'], None), (u['owner'], None), (u['instance'], None),
                (u['product'], None), (u['serial'], None), (u['sku'], None), (dt(u['end']) or u['end'], date),
                (_num(u['qty']), None), (_num(u['cur']), money), (_num(u['fut']), money), (_num(u['inc']), money),
                (_num(u['pct']), pct), (u['status'], None), (u['mark'], None), (dt(u['pp']) or u['pp'], date),
                (u['acc_name'], None), (u['acc_id'], None))
        for c, (v, f) in enumerate(vals):
            put(ws, i, c, v, f)
    if d['enheder']:
        ws.autofilter(0, 0, len(d['enheder']), len(ENHED_COLS) - 1)
    a = d['about']
    ws = wb.add_worksheet('Om udtrækket')
    ws.set_column(0, 0, 44)
    ws.set_column(1, 1, 48)
    ws.write(0, 0, 'Cisco-prisstigning – internt udtræk', F['title'])
    ws.write(1, 0, 'INTERNT – viser listepriser (GPL) og beløb. Må ikke sendes til kunder.', F['internal_text'])
    rows = [('Prisfil', a['filename'] or '(uden filnavn)'), ('Prisfil indlæst', dt(a['imported'])), ('Ikrafttrædelse', dt(a['effective'])),
            ('Services-fil fra Cisco', dt(a['services']) or 'ukendt'), ('Periode fra', dt(a['from'])), ('Periode til (inklusive)', dt(a['to'])),
            ('Periode valgt', 'Valgt ved eksporten' if a['chosen'] else 'Standard (i dag + 6 måneder)'),
            ('Grundlag', a['scope']), ('Udtrukket', datetime.datetime.now().replace(microsecond=0)),
            ('Kunder med prisstigning', a['customers']), ('Berørte linjer (fanen Enheder)', a['lines']),
            ('  heraf uden debitor', a['uden']), ('Linjer, der ikke kunne vurderes', a['not_rated'])]
    rows += [('  ' + REASON_LABELS[k], n) for k, n in a['reasons'].items()]
    r = 3
    for label, v in rows:
        ws.write(r, 0, label, F['label'])
        if isinstance(v, datetime.datetime):
            ws.write_datetime(r, 1, v, stamp if label == 'Udtrukket' else date)
        elif isinstance(v, (int, float)):
            ws.write_number(r, 1, v)
        else:
            ws.write_string(r, 1, str(v if v is not None else ''))
        r += 1
    notes = ['Samme grundlag og beregning som kortet "Cisco-prisstigning" på Min uge, når kortet viser samme periode og samme valg '
             '(Teamets tal / Kun mine kunder).',
             'Kunder: én række pr. kunde på kortets niveau (koncern ved kundekort). Summerne og procenten er over ALLE kundens vurderede '
             'linjer (også linjer med uændret pris og minor-linjer) – derfor kan de være større end summen af kundens rækker i Enheder.',
             'Enheder: én række pr. hovedlinje, hvis egen pris ændres. Minor-linjer har ingen egen række, men indgår i kundens sum.',
             'Kunder med samlet stigning på 0 eller derunder er udeladt i begge faner. Berørte linjer uden debitor står altid i Enheder.',
             'Ukendte værdier står som "ukendt" – aldrig 0. Linjer, der ikke kunne vurderes, er kun talt op pr. årsag.']
    r += 1
    for n in notes:
        ws.merge_range(r, 0, r, 1, n, F['wrap'])
        ws.set_row(r, 42)
        r += 1
    wb.close()
    return out.getvalue(), d['filename'], {'valg': scope, 'fra': a['from'], 'til': a['to'], 'kunder': a['customers'], 'linjer': a['lines'], 'uden_debitor': a['uden'],
                                           'ikke_vurderet': a['not_rated']}
