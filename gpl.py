"""#347 (v1.65.0) del 1: Ciscos listepriser (GPL) – import af Products & Services, lager, listepris på servicelinjer, dækning og
administratorens interne Excel-udtræk.

Ejerens beslutninger 26-11-2026 (#347, AFL-I347-8) og designspec issuecomment-7202354322:
- K2: filen er Ciscos "Products & Services" (hel liste, Global Price List EMEA Availability) som .xlsx, højst MAX_MB MB. Titlen
  "Global Price List …" (række 1) giver Ciscos dato; overskrifterne (række 2) skal have Product, Product Description, Price in USD,
  Service Program, Orderability og End Of Sale Date (mellemrum og store/små bogstaver ignoreres). ALLE faner læses – strømmende,
  aldrig hele XML'en i hukommelsen. Grupperingsrækker (ingen SKU i Product) springes over. Prisen læses uden dollartegn og uden
  afrunding (decimaltal som tekst). Samme SKU med samme pris = én SKU; med forskellige priser = konflikt (ingen pris).
- Forhåndsvisningen (preview) gemmer intet i programmets database: resultatet ligger i en midlertidig fil (mellemlager), som
  "Gem prisliste" (save) bruger – filen sendes kun én gang (designspec afsnit 10, punkt 3). Kun én forhåndsvisning eller gemning ad
  gangen (slot); opgiver browseren læsningen, stopper den (#292-mønstret).
- Lageret (gpl_lists, gpl_items) er kun tilføjelse: triggere forhindrer sletning og ændring af en gemt liste. Den aktive liste =
  højeste id i gpl_lists. gpl_items gemmer kun det, der er ændret i forhold til den forrige liste (ny, ændret eller fjernet SKU), så
  tidligere lister bevares uden at fylde 1,7 mio. rækker pr. liste. En SKU's værdi i liste L = dens nyeste række med list_id <= L.
  Gemningen sker i korte transaktioner; listens række skrives til sidst, så en halvt gemt liste aldrig bliver aktiv.
- K4: listepris (GPL, 12 mdr.) på Ciscos servicelinjer = prisen for linjens Service SKU × antal. Kun præcis SKU (store bogstaver,
  uden mellemrum) – intet gæt. Licenslinjer får ingen listepris (valg A). Årsagerne er de samme som prisstigningens (#329).
  Ændrer ingen optælling, value/value_est_amt eller regel – kun visning (annotate).
- K7: listeprisen sendes kun til profiler med Se på Fornyelsesoverblik (beslutning 3). Import og udtræk kun administrator.
  Aldrig i kundeportal, kundetilbud, KAM-pakke, Navision eller de almindelige Excel-eksporter.
"""
import contextlib
import datetime
import decimal
import hashlib
import json
import logging
import os
import posixpath
import re
import sqlite3
import tempfile
import threading
import time
import uuid
import zipfile
import xml.etree.ElementTree as ET

import blanks
import ccwr_lines
import prisstigning

MAX_MB = 200
MAX_BYTES = MAX_MB * 1_000_000
MAX_ROWS = 3_000_000          # rækker i alt (Ciscos hele liste har ca. 2 mio.)
MAX_SHEET = 4_000_000_000     # udpakket størrelse pr. fane (Ciscos fane 1 er ca. 840 MB)
MAX_STRINGS = 400_000_000     # udpakket størrelse af delte tekster (Ciscos fil har ingen)
MAX_PARTS = 500
AGE_DAYS = 30
HEAD_ROWS = 5                 # titel og overskrifter står øverst i hver fane
DETECT_ROWS = 25              # så mange rækker kigges der på for at genkende en forkert fil
BATCH = 5000
SAVE_BATCH = 5000
ALIVE_EVERY = 2000
SHOW = 20                     # eksempler på konflikter og ugyldige rækker i forhåndsvisningen
MISSING_SHOW = 200            # rækker i vinduet "SKU'er uden listepris"
PREVIEW_WAIT = 20
TITLE = 'global price list'
COLS = (('sku', 'product', 'Product'), ('descr', 'product description', 'Product Description'),
        ('price', 'price in usd', 'Price in USD'), ('program', 'service program', 'Service Program'),
        ('orderability', 'orderability', 'Orderability'), ('eos', 'end of sale date', 'End Of Sale Date'))
INVALID_LABELS = {'empty': 'Tom pris', 'bad': 'Ulæselig pris', 'form': 'Prisen har en anden form end på første fane'}
REASON_LABELS = dict(prisstigning.REASON_LABELS)   # samme ord som Cisco-prisstigning (designspec 5.2) + 'later' (nedenfor)
NOLIST_TEXT = 'Ingen prisliste'
NOT_IN_TEXT = 'Ikke i prislisten'
NOSKU_ROW = '(ingen Service SKU)'
# Ejerens valg 26-11-2026 (#347): kun de SKU'er, programmet bruger, gemmes (servicelinjer og udækkede enheder fra CCW-R).
# gpl_items.removed: 0 = SKU'en med Ciscos værdier · 1 = SKU'en stod ikke i Ciscos fil · 2 = SKU'en var ikke i brug ved gemningen.
REMOVED_MISSING, REMOVED_UNCHECKED = 1, 2
LATER = 'later'
REASON_LABELS['later'] = 'Service SKU er kommet til, efter prislisten blev indlæst – indlæs prislisten igen'

TEXT_XLSX = 'Vælg Ciscos prisliste som .xlsx-fil.'
TEXT_EMPTY = 'Filen er tom.'
TEXT_BIG = 'Filen fylder {mb} MB – maks. ' + str(MAX_MB) + ' MB. Hent listen pr. produktfamilie i List Price Catalog, eller kontakt administratoren af programmet.'
TEXT_STP = 'Det ligner filen Service til produkt. Træk den i kassen Service til produkt herunder.'   # #348 (designtillæg 3.3)
TEXT_PRICECHANGE = 'Det ligner Ciscos fil med varslede prisændringer. Træk den i kassen Cisco-prisstigning herunder.'
TEXT_OTHER = ('Filen ligner ikke Ciscos prisliste (Products & Services). Række 1 skal have titlen "Global Price List …" og række 2 '
              'overskrifterne Product, Product Description og Price in USD.')
TEXT_MISSING = 'Disse kolonner mangler i række 2: {cols}. Hent listen med standardkolonnerne i List Price Catalog.'
TEXT_MISSING_SHEET = 'Fanen {sheet} har overskrifter i række {row}, men disse kolonner mangler: {cols}. Hent listen med standardkolonnerne i List Price Catalog.'
TEXT_FORM = ('Kolonnerne på fanen {sheet} ser ud til at stå i en anden rækkefølge end på første fane: {n} varer har en pris i en anden form '
             'end på første fane (fx række {row}). Hent listen igen med standardkolonnerne i List Price Catalog.')
TEXT_NOITEMS = 'Filen har ingen varer med SKU. Kontrollér, at du har hentet hele listen.'
TEXT_UNREADABLE = 'Filen kunne ikke læses: {why}. Prøv at hente den igen hos Cisco.'
TEXT_ROWS = 'Filen har flere end {n} rækker. Hent listen pr. produktfamilie i List Price Catalog.'
BUSY_TEXT = 'Der er allerede en forhåndsvisning af en prisliste i gang. Prøv igen, når den er færdig. Intet er gemt.'
SAVING_TEXT = 'Prislisten gemmes lige nu. Prøv igen, når den er gemt. Intet er gemt.'
STOPPING_TEXT = 'Den forrige forhåndsvisning af en prisliste er ved at stoppe. Vent et øjeblik, og prøv igen. Intet er gemt.'
STALE_TEXT = 'Prislisten er ændret, siden forhåndsvisningen blev lavet. Træk filen ind igen.'
SAVING_CANCEL_TEXT = 'Prislisten gemmes lige nu og kan ikke annulleres. Vent, til den er gemt.'
GONE_TEXT = 'Forhåndsvisningen findes ikke længere – den er annulleret, gemt eller erstattet af en ny. Træk filen ind igen. Intet er gemt.'
NOLIST_EXPORT = 'Indlæs Ciscos prisliste først.'
# #348: GPL og Service til produkt deler pladsen (én tung import ad gangen). Teksten følger den import, der optager pladsen.
SLOT_TEXTS = {'gpl': (BUSY_TEXT, SAVING_TEXT, STOPPING_TEXT),
              'stp': ('Der er allerede en forhåndsvisning af en fil i gang i fanen Prisliste. Prøv igen, når den er færdig. Intet er gemt.',
                      'En fil gemmes lige nu i fanen Prisliste. Prøv igen, når den er gemt. Intet er gemt.',
                      'Den forrige forhåndsvisning i fanen Prisliste er ved at stoppe. Vent et øjeblik, og prøv igen. Intet er gemt.')}

Stopped = ccwr_lines.Stopped


class Busy(ValueError):
    """En anden forhåndsvisning eller gemning er i gang. Beskeden er til brugeren."""


class Conflict(Exception):
    """Forhåndsvisningen er forældet (en anden liste er gemt siden)."""


class Gone(ValueError):
    """Forhåndsvisningen findes ikke (mere)."""


# ------------------------------------------------------------------------------------------------ lager (kun tilføjelse)
def setup(c):
    c.execute('CREATE TABLE IF NOT EXISTS gpl_lists (id INTEGER PRIMARY KEY, imported TEXT NOT NULL, imported_by TEXT, filename TEXT, '
              'cisco_date TEXT, sha TEXT NOT NULL, counts TEXT NOT NULL, base_id INTEGER NOT NULL DEFAULT 0)')
    # Kun ændringer i forhold til den forrige liste (se modulets beskrivelse). removed=1: SKU'en findes ikke i listen.
    c.execute('CREATE TABLE IF NOT EXISTS gpl_items (sku TEXT NOT NULL, list_id INTEGER NOT NULL, descr TEXT, price TEXT, program TEXT, '
              'orderability TEXT, eos TEXT, conflict INTEGER NOT NULL DEFAULT 0, removed INTEGER NOT NULL DEFAULT 0, '
              'PRIMARY KEY(sku, list_id)) WITHOUT ROWID')
    c.execute("CREATE TRIGGER IF NOT EXISTS gpl_lists_no_delete BEFORE DELETE ON gpl_lists BEGIN SELECT RAISE(ABORT, 'Prislister slettes aldrig'); END")
    c.execute("CREATE TRIGGER IF NOT EXISTS gpl_lists_no_update BEFORE UPDATE ON gpl_lists BEGIN SELECT RAISE(ABORT, 'Prislister ændres aldrig'); END")
    # En gemt liste er låst. Rækker fra en gemning, der aldrig blev færdig (ingen listerække), må ryddes (_cleanup).
    c.execute("CREATE TRIGGER IF NOT EXISTS gpl_items_no_delete BEFORE DELETE ON gpl_items WHEN EXISTS (SELECT 1 FROM gpl_lists WHERE id=OLD.list_id) "
              "BEGIN SELECT RAISE(ABORT, 'Prislister slettes aldrig'); END")
    c.execute("CREATE TRIGGER IF NOT EXISTS gpl_items_no_update BEFORE UPDATE ON gpl_items BEGIN SELECT RAISE(ABORT, 'Prislister ændres aldrig'); END")
    c.execute("CREATE TRIGGER IF NOT EXISTS gpl_items_no_insert BEFORE INSERT ON gpl_items WHEN EXISTS (SELECT 1 FROM gpl_lists WHERE id=NEW.list_id) "
              "BEGIN SELECT RAISE(ABORT, 'En gemt prisliste kan ikke ændres'); END")


def active(c):
    """Den aktive liste (højeste id) eller None."""
    try:
        r = c.execute('SELECT id,imported,filename,cisco_date,counts FROM gpl_lists ORDER BY id DESC LIMIT 1').fetchone()
    except sqlite3.OperationalError:
        return None
    if not r:
        return None
    return {'id': r[0], 'imported': r[1], 'filename': r[2] or '', 'cisco_date': r[3] or '', 'counts': json.loads(r[4] or '{}')}


def active_id(c):
    try:
        r = c.execute('SELECT MAX(id) FROM gpl_lists').fetchone()
    except sqlite3.OperationalError:
        return 0
    return r[0] or 0


def item(c, sku, list_id):
    """SKU'ens værdi i listen list_id: {'price': Decimal|None, 'conflict', 'descr', 'program', 'orderability', 'eos'} · None (SKU'en
    stod ikke i Ciscos fil) · LATER (SKU'en var ikke i brug, da listen blev gemt, så den blev ikke gemt – ejerens valg 26-11-2026)."""
    r = c.execute('SELECT descr,price,program,orderability,eos,conflict,removed FROM gpl_items WHERE sku=? AND list_id<=? '
                  'ORDER BY list_id DESC LIMIT 1', (sku, list_id)).fetchone()
    if not r or r[6] == REMOVED_UNCHECKED:
        return LATER
    if r[6]:
        return None
    return _entry(r)


def _entry(r):
    return {'descr': r[0] or '', 'price': None if r[5] or r[1] is None else decimal.Decimal(r[1]), 'conflict': bool(r[5]),
            'program': r[2] or '', 'orderability': r[3] or '', 'eos': r[4] or ''}


def items(c, skus, list_id):
    out = {}
    for s in set(skus):
        if s:
            out[s] = item(c, s, list_id)
    return out


# ------------------------------------------------------------------------------------------------ læsning af felter
def norm_sku(v):
    return prisstigning.norm_sku(v)


def line_sku(v):
    """Review AFL-350-2 fund 5: ÉN normalisering af en SKU fra CCW-R eller prisfilen – tommarkører (#252, fx "N/A", "-") = ingen SKU.
    Bruges af opslag, optælling, dækning og begge visninger."""
    k = norm_sku(blanks.clean(v if v is not None else ''))
    return '' if not k or blanks.is_marker(k) else k


def _norm_head(v):
    return ' '.join(str(v or '').split()).casefold()


_PRICE_RE = re.compile(r'\d+(\.\d*)?|\.\d+')


def parse_price(v):
    """('ok', kanonisk decimaltekst) · ('empty', None) · ('bad', None). "$15376.8" -> '15376.8', "$.95" -> '0.95'. Ingen afrunding."""
    s = str(blanks.clean(str(v if v is not None else '').strip()) or '')
    s = s.replace('\xa0', '').replace(' ', '')
    if s[:1] == '$':
        s = s[1:]
    elif s[:3].upper() == 'USD':
        s = s[3:]
    if not s or blanks.is_marker(s):
        return 'empty', None
    if re.fullmatch(r'\d{1,3}(,\d{3})+(\.\d*)?', s):
        s = s.replace(',', '')
    if not _PRICE_RE.fullmatch(s):
        return 'bad', None
    try:
        d = decimal.Decimal(s)
    except decimal.InvalidOperation:
        return 'bad', None
    if not d.is_finite() or d < 0:
        return 'bad', None
    return 'ok', fmt_dec(d)


def fmt_dec(d):
    """Decimaltal som tekst uden eksponent og uden overflødige nuller ('0.95', '15376.8', '100')."""
    t = format(d.normalize(), 'f')
    if '.' in t:
        t = t.rstrip('0').rstrip('.')
    return t or '0'


_MONTHS = {m: i + 1 for i, m in enumerate(('jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'))}
_MONTHS.update({'maj': 5, 'okt': 10, 'mai': 5, 'dez': 12})


def parse_date(v):
    """Ciscos datoer: 20-NOV-2026, 20-11-2026, 2026-11-20, November 20, 2026, 20 Nov 2026, 11/20/2026 (entydig) eller et Excel-
    serietal. ISO-dato eller ''."""
    s = str(v or '').strip()
    if not s:
        return ''
    try:
        if re.fullmatch(r'\d{5}(\.\d+)?', s):
            n = float(s)
            if 20000 <= n <= 80000:
                return (datetime.date(1899, 12, 30) + datetime.timedelta(days=int(n))).isoformat()
            return ''
        m = re.fullmatch(r'(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T].*)?', s)
        if m:
            return datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3))).isoformat()
        m = re.fullmatch(r'(\d{1,2})[-. ]([A-Za-zæøå]{3,9})\.?[-. ,]+(\d{4})', s)
        if m and m.group(2)[:3].casefold() in _MONTHS:
            return datetime.date(int(m.group(3)), _MONTHS[m.group(2)[:3].casefold()], int(m.group(1))).isoformat()
        m = re.fullmatch(r'([A-Za-z]{3,9})\.? (\d{1,2}),? (\d{4})', s)
        if m and m.group(1)[:3].casefold() in _MONTHS:
            return datetime.date(int(m.group(3)), _MONTHS[m.group(1)[:3].casefold()], int(m.group(2))).isoformat()
        m = re.fullmatch(r'(\d{1,2})-(\d{1,2})-(\d{4})', s)
        if m:
            return datetime.date(int(m.group(3)), int(m.group(2)), int(m.group(1))).isoformat()
        m = re.fullmatch(r'(\d{1,2})[/.](\d{1,2})[/.](\d{4})', s)
        if m:
            a, b, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
            if a > 12:
                return datetime.date(y, b, a).isoformat()
            if b > 12:
                return datetime.date(y, a, b).isoformat()
            if a == b:
                return datetime.date(y, a, b).isoformat()
    except ValueError:
        return ''
    return ''


def title_date(title):
    """Ciscos dato fra titlen "Global Price List - EMEA - Effective : 20-NOV-2026" (ellers '')."""
    t = str(title or '')
    m = re.search(r'effective\s*:?\s*(.+)$', t, re.I)
    return parse_date(m.group(1).strip()) if m else ''


def _eos(v):
    s = str(blanks.clean(str(v or '').strip()) or '')
    if not s:
        return ''
    return parse_date(s) or s[:40]


def _text(v, n=300):
    return str(blanks.clean(str(v or '').strip()) or '')[:n]


# ------------------------------------------------------------------------------------------------ Excel-filen (strømmende)
_NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
_RNS = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'


class _Meter:
    """Tæller, hvor mange udpakkede bytes der er læst af en fane (til fremdriften)."""
    def __init__(self, fh, cb):
        self.fh, self.cb = fh, cb

    def read(self, n=-1):
        b = self.fh.read(n)
        self.cb(len(b))
        return b


def _open(path):
    try:
        z = zipfile.ZipFile(path)
    except (zipfile.BadZipFile, OSError):
        raise ValueError(TEXT_UNREADABLE.format(why='den er ikke en gyldig Excel-fil (.xlsx)'))
    names = set(z.namelist())
    if len(names) > MAX_PARTS or 'xl/workbook.xml' not in names:
        z.close()
        raise ValueError(TEXT_UNREADABLE.format(why='den er ikke en gyldig Excel-fil (.xlsx)'))
    return z, names


def _sheets(z, names):
    """[(fanenavn, sti i pakken)] i projektmappens rækkefølge."""
    try:
        with z.open('xl/workbook.xml') as fh:
            wb = ET.parse(fh).getroot()
        rels = []
        if 'xl/_rels/workbook.xml.rels' in names:
            with z.open('xl/_rels/workbook.xml.rels') as fh:
                rels = ET.parse(fh).getroot()
    except (ET.ParseError, KeyError):
        raise ValueError(TEXT_UNREADABLE.format(why='projektmappen kan ikke læses'))
    targets = {x.get('Id'): x.get('Target') for x in rels}
    out = []
    for sh in wb.iter(_NS + 'sheet'):
        t = targets.get(sh.get(_RNS + 'id')) or ''
        p = t.lstrip('/') if t.startswith('/') else posixpath.normpath('xl/' + t)
        if p in names:
            out.append((sh.get('name') or '', p))
    if not out:
        raise ValueError(TEXT_UNREADABLE.format(why='den har ingen faner'))
    return out


def _strings(z, names):
    if 'xl/sharedStrings.xml' not in names:
        return []
    if z.getinfo('xl/sharedStrings.xml').file_size > MAX_STRINGS:
        raise ValueError(TEXT_UNREADABLE.format(why='de delte tekster er for store'))
    out = []
    with z.open('xl/sharedStrings.xml') as fh:
        for _ev, el in ET.iterparse(fh):
            if el.tag == _NS + 'si':
                out.append(''.join(el.itertext()))
                el.clear()
    return out


def _rows(z, path, strings, meter=None, limit=None):
    """(Excel-rækkenummer, {kolonnebogstaver: tekst}) for hver række med indhold – strømmende."""
    info = z.getinfo(path)
    if info.file_size > MAX_SHEET:
        raise ValueError(TEXT_UNREADABLE.format(why='en fane er for stor'))
    rn = 0
    with z.open(info) as raw:
        fh = _Meter(raw, meter) if meter else raw
        it = ET.iterparse(fh, events=('end',))
        for _ev, el in it:
            if el.tag != _NS + 'row':
                if el.tag == _NS + 'sheetData':
                    el.clear()
                continue
            r_attr = el.get('r', '')
            rn = int(r_attr) if r_attr.isdigit() else rn + 1
            vals = {}
            for cell in el.iter(_NS + 'c'):
                m = re.match(r'[A-Z]+', cell.get('r', ''))
                if not m:
                    continue
                t = cell.get('t')
                if t == 'inlineStr':
                    isx = cell.find(_NS + 'is')
                    val = ''.join(isx.itertext()) if isx is not None else ''
                else:
                    v = cell.find(_NS + 'v')
                    val = v.text if v is not None and v.text else ''
                    if t == 's' and val:
                        try:
                            val = strings[int(val)]
                        except (ValueError, IndexError):
                            raise ValueError(TEXT_UNREADABLE.format(why='en celle henviser til en tekst, der ikke findes'))
                val = str(val).strip()
                if val:
                    vals[m.group()] = val
            el.clear()
            if vals:
                yield rn, vals
                if limit is not None:
                    limit -= 1
                    if limit <= 0:
                        return


def _header_map(vals):
    """{feltnøgle: kolonnebogstav} for en overskriftsrække, ellers None (kræver Product og Price in USD)."""
    found = {_norm_head(v): k for k, v in vals.items()}
    if COLS[0][1] in found and COLS[2][1] in found:
        return {key: found[head] for key, head, _l in COLS if head in found}
    return None


# Ciscos standardoverskrifter i Products & Services (issuet, "De rigtige filer") – bruges kun til at genkende en overskriftsrække.
# Også de valgfrie kolonner, der kan vælges i List Price Catalog (issuet, "Hvad Cisco giver os").
STD_HEADS = {h for _k, h, _l in COLS} | {
    'service category', 'quantity min', 'quantity max', 'duration', 'item identifier', 'category base discount name', 'category',
    'base discount name', 'net price only', 'erp family', 'internal business entity', 'quotable non orderable product',
    'mandatory service attach category and offer', 'offset period', 'product strategy class', 'product strategy value',
    'solution group name', 'solution group description', 'go to market portfolio', 'cloud managed'}
FORM_SHARE = 100   # ejerens valg A: højst 1 % (og mindst 1 række) af en fanes varer må have en pris i en anden form end første fane


def _is_header_row(vals):
    """Ejerens valg A 27-11-2026 (review AFL-350-14): en overskriftsrække genkendes KUN på indholdet – aldrig på kolonnernes plads, som
    en ny fane kan ændre. Mindst to af Ciscos seks faste overskrifter, og over halvdelen af rækkens udfyldte celler er Ciscos
    overskrifter (STD_HEADS). En vare har sin SKU, pris og øvrige værdier i flertal – også når beskrivelse eller program fx er
    "Product", "Price in USD" eller "Service Program". Kan rækken ikke skelnes sikkert, er den en vare; prisformen (_price_form) sikrer,
    at den aldrig får en pris fra en forkert kolonne."""
    if _known_heads(vals) < 2:
        return False
    cells = [_norm_head(v) for v in vals.values() if str(v).strip()]
    return 2 * sum(c in STD_HEADS for c in cells) > len(cells)


def _price_form(raw):
    """Prisens form: '$' (tekst med dollartegn/USD, som i Ciscos fil) eller 'plain' (et rent tal)."""
    s = str(raw or '').strip().replace('\xa0', '').replace(' ', '')
    return '$' if s[:1] == '$' or s[:3].upper() == 'USD' else 'plain'


def _known_heads(vals):
    found = {_norm_head(v) for v in vals.values()}
    return sum(head in found for _k, head, _l in COLS)


def _is_title(vals):
    return any(_norm_head(v).startswith(TITLE) for v in vals.values())


def _title_text(vals):
    return next((v for v in vals.values() if _norm_head(v).startswith(TITLE)), '')


def _detect(z, names, sheets, strings):
    """(kolonnekort, titeltekst, overskriftens rækkenummer) for første fane – eller ValueError med den rigtige besked."""
    first = list(_rows(z, sheets[0][1], strings, limit=DETECT_ROWS))
    title = ''
    for rn, vals in first:
        if rn > HEAD_ROWS:
            break
        if not title and _is_title(vals):
            title = _title_text(vals)
            continue
        hm = _header_map(vals)
        if hm is not None:
            missing = [label for key, _h, label in COLS if key not in hm]
            if missing:
                raise ValueError(TEXT_MISSING.format(cols=', '.join(missing)))
            if not title:   # review AFL-350-2 fund 2: Ciscos titel kræves altid (en titel uden læsbar dato er nok)
                raise ValueError(TEXT_OTHER)
            return hm, title, rn
        found = {_norm_head(v) for v in vals.values()}
        known = sum(head in found for _k, head, _l in COLS)
        if known >= 2:   # en overskriftsrække uden Product eller Price in USD
            missing = [label for key, head, label in COLS if head not in found]
            raise ValueError(TEXT_MISSING.format(cols=', '.join(missing)))
    for _rn, vals in first:   # Ciscos Service to Product-fil: overskrifterne står efter forklaringsrækkerne
        found = {_norm_head(v) for v in vals.values()}
        if 'product sku' in found and 'service sku' in found:
            raise ValueError(TEXT_STP)
    for name, path in sheets:   # Ciscos fil med varslede prisændringer (#329): fanen Services
        if _norm_head(name) == prisstigning.SHEET:
            for _rn, vals in _rows(z, path, strings, limit=prisstigning.HEAD_ROWS):
                found = {_norm_head(v) for v in vals.values()}
                if prisstigning.COL_SKU in found and prisstigning.COL_CUR in found:
                    raise ValueError(TEXT_PRICECHANGE)
    raise ValueError(TEXT_OTHER)


# ------------------------------------------------------------------------------------------------ plads, fremdrift, mellemlager
_slot_lock = threading.Lock()
_slot = None
_prog_lock = threading.Lock()
_prog = {}
_stage_lock = threading.Lock()
_stages = {}   # token -> {'path', 'base', 'filename', 'sha', 'preview'}


def _set_prog(**kw):
    with _prog_lock:
        _prog.update(kw)


def progress():
    """Hvor langt den igangværende forhåndsvisning eller gemning er (til fremdriftsbjælken). Ingen priser."""
    with _prog_lock:
        return dict(_prog)


@contextlib.contextmanager
def slot(kind, filename='', alive=None, wait=None, box='gpl'):
    """Pladsen til én forhåndsvisning ELLER én gemning (#292-mønstret). En forhåndsvisning, hvis browser ikke længere venter, giver
    plads (højst wait sekunder). En gemning gennemføres altid. #348: box ('gpl' eller 'stp') siger, hvilken kasse der optager pladsen –
    beskeden til den, der venter, følger den igangværende import, og fremdriften har box med."""
    global _slot
    wait = PREVIEW_WAIT if wait is None else wait
    deadline = time.monotonic() + wait
    me = {'kind': kind, 'started': datetime.datetime.now(), 'filename': str(filename or '')[:160], 'alive': alive,
          'stop': threading.Event(), 'done': threading.Event(), 'asked': 0, 'box': box}
    while True:
        with _slot_lock:
            cur = _slot
            if cur is None:
                _slot = me
                break
        busy, saving, stopping = SLOT_TEXTS[cur.get('box', 'gpl')]
        if cur['kind'] == 'save':
            raise Busy(saving)
        cur['asked'] = 0
        if not ccwr_lines._gone(cur):
            raise Busy(busy)
        if time.monotonic() >= deadline:
            raise Busy(stopping)
        cur['done'].wait(0.1)
    with _prog_lock:
        _prog.clear()
        _prog.update({'phase': 'read' if kind == 'preview' else 'save', 'filename': me['filename'], 'rows': 0, 'pct': 0, 'box': box})
    try:
        yield me
    finally:
        with _slot_lock:
            if _slot is me:
                _slot = None
        with _prog_lock:
            _prog.clear()
        me['done'].set()


def _stage_dir():
    return tempfile.gettempdir()


def _stage_prefix(db):
    return 'crm_gpl_' + hashlib.sha256(os.path.abspath(db).encode('utf-8', 'replace')).hexdigest()[:12] + '_'


def _remove(path):
    for p in (path, path + '-journal'):
        try:
            os.remove(p)
        except OSError:
            pass


def clear_stages(db):
    """Fjern efterladte mellemlagre fra en tidligere opstart (kaldes ved opstart)."""
    pre = _stage_prefix(db)
    try:
        for f in os.listdir(_stage_dir()):
            if f.startswith(pre):
                _remove(os.path.join(_stage_dir(), f))
    except OSError:
        pass


def _drop_stage(token):
    with _stage_lock:
        st = _stages.pop(str(token or ''), None)
    if st:
        _remove(st['path'])
    return st


def cancel(token):
    """Annullér en forhåndsvisning: mellemlageret fjernes. Intet er gemt. Afvises, mens listen gemmes."""
    # Review AFL-350-2 fund 1: kontrol og fjernelse sker under SAMME lås, som Gem bruger til at overtage forhåndsvisningen
    # (save sætter 'saving' under _stage_lock). Enten har Gem overtaget (Annullér afvises), eller Annullér fjerner den først
    # (Gem svarer "findes ikke længere") – aldrig begge.
    with _stage_lock:
        st = _stages.get(str(token or ''))
        if st and st.get('saving'):
            raise ValueError(SAVING_CANCEL_TEXT)
        if st:
            del _stages[str(token)]
    if st:
        _remove(st['path'])
    return {'ok': True, 'cancelled': bool(st)}


def _stage_connect(path):
    s = sqlite3.connect(path, isolation_level=None)
    s.execute('PRAGMA journal_mode=OFF')
    s.execute('PRAGMA synchronous=OFF')
    s.execute('PRAGMA temp_store=MEMORY')
    return s


_UPSERT = ('INSERT INTO items(sku,descr,price,program,orderability,eos,prices,loc) VALUES(?,?,?,?,?,?,?,?) '
           'ON CONFLICT(sku) DO UPDATE SET dup=dup+(excluded.price=items.price), conflict=conflict OR (excluded.price<>items.price), '
           "prices=CASE WHEN excluded.price<>items.price AND instr(','||prices||',', ','||excluded.price||',')=0 AND length(prices)<200 "
           "THEN prices||','||excluded.price ELSE prices END")


# ------------------------------------------------------------------------------------------------ forhåndsvisning (K2)
def preview(db, path, filename, slot_=None, today=None):
    """Læs filen (sti til en midlertidig fil) ind i et mellemlager. Programmets database ændres ikke. Resultat med kontrolnøgle."""
    if slot_ is None:
        with slot('preview', filename) as own:
            return preview(db, path, filename, own, today)
    token = uuid.uuid4().hex
    spath = os.path.join(_stage_dir(), _stage_prefix(db) + token + '.sqlite')
    try:
        res = _preview(db, path, filename, slot_, spath, today or datetime.date.today())
    except BaseException:
        _remove(spath)
        raise
    with _stage_lock:   # kun den nyeste forhåndsvisning gemmes (designspec 2.3: én ad gangen)
        old = [t for t, st in _stages.items() if not st.get('saving')]
        for t in old:
            _remove(_stages.pop(t)['path'])
        _stages[token] = {'path': spath, 'base': res['base_id'], 'filename': str(filename or '')[:200], 'sha': res.pop('_sha'),
                          'preview': res, 'cisco_date': res['cisco_date']}
    res['token'] = token
    return res


def _sha(path):
    h = hashlib.sha256()
    with open(path, 'rb') as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b''):
            h.update(chunk)
    return h.hexdigest()


def _preview(db, path, filename, slot_, spath, today):
    z, names = _open(path)
    with z:
        sheets = _sheets(z, names)
        strings = _strings(z, names)
        hmap, title, head_rn = _detect(z, names, sheets, strings)
        total_bytes = sum(z.getinfo(p).file_size for _n, p in sheets) or 1
        done = [0]

        def meter(n):
            done[0] += n

        s = _stage_connect(spath)
        try:
            s.execute('CREATE TABLE items (sku TEXT PRIMARY KEY, descr TEXT, price TEXT, program TEXT, orderability TEXT, eos TEXT, '
                      'conflict INTEGER NOT NULL DEFAULT 0, dup INTEGER NOT NULL DEFAULT 0, prices TEXT, loc TEXT)')
            invalid = {k: 0 for k in INVALID_LABELS}
            invalid_rows, groups, nrows, nsheets = [], 0, 0, 0
            forms, profile = {}, None
            batch = []

            def flush():
                if batch:
                    s.execute('BEGIN')
                    s.executemany(_UPSERT, batch)
                    s.execute('COMMIT')
                    batch.clear()

            for si, (sname, spth) in enumerate(sheets, 1):
                nsheets += 1
                _set_prog(sheet=si, sheets=len(sheets))
                cmap = hmap
                if si == 2:   # første fanes prisform (flertallet af dens læsbare priser)
                    profile = max(forms, key=forms.get) if forms else None
                sheet_form, sheet_items = [], 0
                for rn, vals in _rows(z, spth, strings, meter):
                    if si == 1 and rn <= head_rn:
                        continue
                    if rn <= HEAD_ROWS and _is_title(vals):
                        continue   # en senere fane med egen titel
                    # Review AFL-350-4/-6/-8: overskrift eller vare afgøres af _is_header_row (se den).
                    hm = None
                    if _is_header_row(vals):
                        hm = _header_map(vals) or {key: '' for key, head, _l in COLS if head in {_norm_head(v) for v in vals.values()}}
                    if hm is not None:
                        # Review AFL-350-2 fund 3: en fane (eller et sted midt i en fane) med egne overskrifter skal have alle
                        # kolonnerne – ellers afvises filen. Er de der, læses rækkerne derefter efter DE overskrifter.
                        missing = [label for key, _h, label in COLS if key not in hm]
                        if missing:
                            raise ValueError(TEXT_MISSING_SHEET.format(sheet=sname, row=rn, cols=', '.join(missing)))
                        cmap = hm
                        continue
                    sku = line_sku(vals.get(cmap['sku'], ''))
                    if not sku:
                        groups += 1   # grupperingsrække (produktfamilie) uden SKU
                        continue
                    nrows += 1
                    if nrows > MAX_ROWS:
                        raise ValueError(TEXT_ROWS.format(n=f'{MAX_ROWS:,}'.replace(',', '.')))
                    raw_price = vals.get(cmap['price'], '')
                    kind, price = parse_price(raw_price)
                    if kind == 'ok':
                        f_ = _price_form(raw_price)
                        if si == 1:
                            forms[f_] = forms.get(f_, 0) + 1
                        elif profile and f_ != profile:   # ejerens valg A: aldrig en pris i en anden form end første fanes
                            kind, price = 'form', None
                            sheet_form.append(rn)
                    if si > 1:
                        sheet_items += 1
                    if kind != 'ok':
                        invalid[kind] += 1
                        if len(invalid_rows) < SHOW:
                            invalid_rows.append({'sku': sku, 'sheet': sname, 'row': rn, 'reason': kind, 'text': INVALID_LABELS[kind]})
                    else:
                        batch.append((sku, _text(vals.get(cmap['descr'], '')), price, _text(vals.get(cmap['program'], ''), 120),
                                      _text(vals.get(cmap['orderability'], ''), 40), _eos(vals.get(cmap['eos'], '')),
                                      price, f'{sname} · række {rn}'))
                        if len(batch) >= BATCH:
                            flush()
                    if nrows % ALIVE_EVERY == 0:
                        ccwr_lines.check(slot_)
                        _set_prog(rows=nrows, pct=min(99, int(done[0] * 100 / total_bytes)))
                if sheet_form and len(sheet_form) > max(1, sheet_items // FORM_SHARE):
                    raise ValueError(TEXT_FORM.format(sheet=sname, n=len(sheet_form), row=sheet_form[0]))
            flush()
            ccwr_lines.check(slot_)
            _set_prog(rows=nrows, pct=100)
            skus, service, conflicts, dups = s.execute("SELECT COUNT(*),SUM(sku LIKE 'CON-%'),SUM(conflict),SUM(dup) FROM items").fetchone()
            if not skus:
                raise ValueError(TEXT_NOITEMS)
            conf_rows = [{'sku': r[0], 'prices': r[1].split(','), 'loc': r[2]} for r in
                         s.execute('SELECT sku,prices,loc FROM items WHERE conflict=1 ORDER BY sku LIMIT ?', (SHOW,))]
        finally:
            s.close()
    sha = _sha(path)
    cdate = title_date(title)
    with sqlite3.connect(db) as c:
        setup(c)
        act = active(c)
        base = act['id'] if act else 0
        cov = coverage(c, _StageLookup(spath))
    counts = {'sheets': nsheets, 'rows': nrows, 'groups': groups, 'skus': skus, 'service_skus': service or 0, 'conflicts': conflicts or 0,
              'priced': skus - (conflicts or 0), 'dups': dups or 0, 'invalid': sum(invalid.values()), 'invalid_by': invalid}
    age = age_days(cdate, today.isoformat(), today)
    return {'counts': counts, 'invalid_labels': INVALID_LABELS, 'invalid_rows': invalid_rows, 'conflict_rows': conf_rows,
            'conflicts_more': max(0, (conflicts or 0) - len(conf_rows)), 'filename': str(filename or '')[:200],
            'cisco_date': cdate, 'title': title[:200], 'age': age, 'old': age > AGE_DAYS, 'age_limit': AGE_DAYS,
            'coverage': cov, 'active': public(act, today), 'base_id': base, '_sha': sha}


class _StageLookup:
    """Opslag i en forhåndsvisnings mellemlager (dækning "som om listen var gemt")."""
    def __init__(self, path):
        self.path = path

    def __call__(self, skus):
        s = sqlite3.connect(self.path)
        try:
            out = {}
            for k in set(skus):
                r = s.execute('SELECT descr,price,program,orderability,eos,conflict FROM items WHERE sku=?', (k,)).fetchone()
                out[k] = None if not r else _entry(r)
            return out
        finally:
            s.close()


class _ListLookup:
    def __init__(self, c, list_id):
        self.c, self.list_id = c, list_id

    def __call__(self, skus):
        return items(self.c, skus, self.list_id)


# ------------------------------------------------------------------------------------------------ gem (K2)
def _cleanup(c):
    """Fjern rækker fra en gemning, der aldrig blev færdig (list_id højere end den aktive liste) – i korte bidder."""
    top = active_id(c)
    while True:
        c.execute('BEGIN IMMEDIATE')
        try:
            n = c.execute('DELETE FROM gpl_items WHERE (sku,list_id) IN (SELECT sku,list_id FROM gpl_items WHERE list_id>? LIMIT ?)',
                          (top, SAVE_BATCH)).rowcount
            c.execute('COMMIT')
        except BaseException:
            c.execute('ROLLBACK')
            raise
        if n < SAVE_BATCH:
            return


def used_skus(c):
    """Ejerens valg 26-11-2026: de SKU'er, der gemmes – Service SKU på Ciscos servicelinjer og produkt-SKU på udækkede enheder (alle
    perioder i CCW-R-data). Licenser er ikke med (valg A). #348 (punkt 1): + de service-SKU'er, som de aktive filer fra Service til
    produkt foreslår til produkterne på udækkede enheder."""
    out = set()
    try:
        import stp   # #348 (ejerens punkt 1, 03-12-2026): også de service-SKU'er, Service til produkt foreslår til udækkede enheder
        out |= stp.suggested_services(c)
    except sqlite3.OperationalError:
        pass
    try:
        for v, in c.execute("SELECT DISTINCT service_sku FROM ccwr_lines WHERE category='service'"):
            k = line_sku(v)
            if k:
                out.add(k)
        for v, in c.execute("SELECT DISTINCT product FROM ccwr_lines WHERE category='uncovered'"):
            k = line_sku(v)
            if k:
                out.add(k)
    except sqlite3.OperationalError:
        pass
    return out


def _state(c, list_id):
    """{sku: (removed, descr, price, program, orderability, eos, conflict)} – hver SKU's nyeste række med list_id <= list_id."""
    out = {}
    if not list_id:
        return out
    for row in c.execute('SELECT i.sku,i.removed,i.descr,i.price,i.program,i.orderability,i.eos,i.conflict FROM gpl_items i '
                         'WHERE i.list_id=(SELECT MAX(j.list_id) FROM gpl_items j WHERE j.sku=i.sku AND j.list_id<=?)', (list_id,)):
        out[row[0]] = tuple(row[1:])
    return out


def save(db, token, who='', activity=None):
    """Gem forhåndsvisningen som den aktive liste. Korte transaktioner; listens række (og hændelsen) skrives til sidst i én
    transaktion. 409 (Conflict), hvis en anden liste er gemt siden forhåndsvisningen."""
    token = str(token or '')
    with slot('save'):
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
        _drop_stage(token)
        return res


def _save(db, st, who, activity):
    """Kun ændringer i forhold til den forrige liste skrives: for hver SKU i brug Ciscos værdier (eller "stod ikke i filen"), og for
    SKU'er fra den forrige liste, der ikke længere er i brug, "ikke kontrolleret" – så en gammel pris aldrig gælder i en ny liste."""
    c = sqlite3.connect(db, timeout=30, isolation_level=None)
    s = sqlite3.connect(st['path'])
    try:
        setup(c)
        base = st['base']
        if active_id(c) != base:
            raise Conflict(STALE_TEXT)
        _cleanup(c)
        n = base + 1
        used = sorted(used_skus(c))
        prev = _state(c, base)
        rows = []
        found = 0
        for i in range(0, len(used), 900):
            part = used[i:i + 900]
            got = {r[0]: r[1:] for r in s.execute(f'SELECT sku,descr,price,program,orderability,eos,conflict FROM items WHERE sku IN ({",".join("?" * len(part))})', part)}
            for k in part:
                g = got.get(k)
                if g is None:
                    new = (REMOVED_MISSING, None, None, None, None, None, 0)
                else:
                    found += 1
                    new = (0, g[0], None if g[5] else g[1], g[2], g[3], g[4], int(bool(g[5])))
                if prev.get(k) != new:
                    rows.append((k, n) + new)
        used_set = set(used)   # review AFL-350-2 fund 4: dannes én gang
        for k, old in prev.items():
            if old[0] != REMOVED_UNCHECKED and k not in used_set:
                rows.append((k, n, REMOVED_UNCHECKED, None, None, None, None, None, 0))
        _set_prog(phase='save', done=0, total=len(rows))
        for i in range(0, len(rows), SAVE_BATCH):
            c.execute('BEGIN IMMEDIATE')
            try:
                c.executemany('INSERT INTO gpl_items(sku,list_id,removed,descr,price,program,orderability,eos,conflict) VALUES(?,?,?,?,?,?,?,?,?)',
                              rows[i:i + SAVE_BATCH])
                c.execute('COMMIT')
            except BaseException:
                c.execute('ROLLBACK')
                raise
            _set_prog(done=min(len(rows), i + SAVE_BATCH), pct=min(99, int((i + SAVE_BATCH) * 100 / max(1, len(rows)))))
        counts = dict(st['preview']['counts'], used=len(used), used_found=found, stored=len(rows))
        now = datetime.datetime.now().isoformat(timespec='seconds')
        c.execute('BEGIN IMMEDIATE')
        try:
            if active_id(c) != base:
                raise Conflict(STALE_TEXT)
            c.execute('INSERT INTO gpl_lists(id,imported,imported_by,filename,cisco_date,sha,counts,base_id) VALUES(?,?,?,?,?,?,?,?)',
                      (n, now, str(who or '')[:120], st['filename'], st['cisco_date'], st['sha'], json.dumps(counts), base))
            if activity is not None:   # K2: hændelse uden priser – kun antal og datoer
                activity.log(c, 'gpl_list_imported', 'import', 'gpl-%d' % n, ref=st['filename'], source='import',
                             details={'cisco_dato': st['cisco_date'], 'skus_i_filen': counts['skus'], 'skus_i_brug': len(used),
                                      'fundet': found, 'modstridende': counts['conflicts'], 'ugyldige': counts['invalid'], 'aendringer': len(rows)})
            c.execute('COMMIT')
        except BaseException:
            c.execute('ROLLBACK')
            raise
        return {'ok': True, 'id': n, 'counts': counts, 'active': public(active(c))}
    except Conflict:
        try:
            _cleanup(c)
        except sqlite3.Error:
            pass
        raise
    finally:
        s.close()
        c.close()


# ------------------------------------------------------------------------------------------------ alder og status
def _today(today=None):
    if today:
        return today
    t = os.environ.get('CRM_TEST_TODAY', '').strip()   # kun til test (som deadlines.today)
    if t:
        try:
            return datetime.date.fromisoformat(t)
        except ValueError:
            pass
    return datetime.date.today()


def age_days(cisco_date, imported, today=None):
    """K2: alder fra Ciscos dato – mangler den, fra indlæst dato – til i dag (dage)."""
    d = cisco_date or str(imported or '')[:10]
    try:
        return max(0, (_today(today) - datetime.date.fromisoformat(d)).days)
    except ValueError:
        return 0


def public(act, today=None):
    if not act:
        return None
    age = age_days(act['cisco_date'], act['imported'], today)
    return {'id': act['id'], 'imported': act['imported'], 'filename': act['filename'], 'cisco_date': act['cisco_date'],
            'counts': act['counts'], 'age': age, 'old': age > AGE_DAYS, 'age_limit': AGE_DAYS,
            'age_from': 'cisco' if act['cisco_date'] else 'imported'}


def info(db, today=None):
    """GET /api/gpl/info – for alle med Se på Fornyelsesoverblik ("Sådan regnes tallene"): dato og alder, ingen priser."""
    with sqlite3.connect(db) as c:
        setup(c)
        a = public(active(c), today)
    if not a:
        return {'has': False}
    return {'has': True, 'cisco_date': a['cisco_date'], 'imported': a['imported'], 'age': a['age'], 'old': a['old'], 'age_limit': AGE_DAYS}


def status(db, today=None):
    """GET /api/gpl – kun administrator: aktiv liste, alder, historik og dækning (ingen priser)."""
    with sqlite3.connect(db) as c:
        setup(c)
        act = active(c)
        hist = [{'id': r[0], 'cisco_date': r[1] or '', 'filename': r[2] or '', 'imported': r[3], 'skus': json.loads(r[4] or '{}').get('skus', 0),
                 'active': bool(act) and r[0] == act['id']}
                for r in c.execute('SELECT id,cisco_date,filename,imported,counts FROM gpl_lists ORDER BY id DESC')]
        cov = coverage(c, _ListLookup(c, act['id'])) if act else None
    return {'active': public(act, today), 'history': hist, 'coverage': cov, 'max_mb': MAX_MB, 'age_limit': AGE_DAYS}


# ------------------------------------------------------------------------------------------------ listepris pr. linje (K4)
def qty(v):
    """Antal som Decimal (> 0) eller None."""
    s = str(v if v is not None else '').strip().replace(',', '.')
    try:
        d = decimal.Decimal(s)
    except decimal.InvalidOperation:
        return None
    return d if d.is_finite() and d > 0 else None


def sku_reason(sku, entry):
    """Årsagen til, at SKU'en ikke har en pris ('nosku', 'unknown', 'conflict', 'later'), eller None. Ét sted for K4, dækning og udtræk."""
    if not sku or sku in ('-', '--') or blanks.is_marker(sku):
        return 'nosku'
    if entry is LATER:
        return 'later'
    if entry is None:
        return 'unknown'
    if entry['conflict'] or entry['price'] is None:
        return 'conflict'
    return None


def rate(entry, sku, quantity, has_list=True):
    """Listeprisen for én servicelinje: {'total', 'unit', 'qty'} (decimaltekst) eller {'reason', 'text'}."""
    if not has_list:
        return {'reason': 'nolist', 'text': NOLIST_TEXT}
    why = sku_reason(sku, entry)
    if not why:
        q = qty(quantity)
        if q is None:
            why = 'qty'
        else:
            return {'total': fmt_dec(entry['price'] * q), 'unit': fmt_dec(entry['price']), 'qty': fmt_dec(q)}
    return {'reason': why, 'text': NOT_IN_TEXT, 'why': REASON_LABELS[why]}


def _is_minor(v):
    return str(v or '').strip().casefold().startswith('minor')


def annotate_ccwr(c, rows, category):
    """Cisco Service (ccwr_lines.search): r['gpl'] på servicelinjerne. Minor-linjer uden egen Service SKU får ingen celle."""
    if category != 'service' or not rows:
        return rows
    setup(c)
    lid = active_id(c)
    skus = {i: line_sku(r.get('service_sku')) for i, r in enumerate(rows)}
    found = items(c, skus.values(), lid) if lid else {}
    for i, r in enumerate(rows):
        sku = skus[i]
        if _is_minor(r.get('major_minor')) and not sku:
            continue
        r['gpl'] = rate(found.get(sku), sku, r.get('quantity'), bool(lid))
    return rows


def annotate_renewal(c, rows):
    """Fornyelsesoverblikket (renewal.search): r['gpl'] på Ciscos servicelinjer (også minor med egen SKU). Licenser, Kun i PMC og
    minor-linjer uden egen SKU får ingen celle (valg A). Kun visning."""
    want = [r for r in rows if r.get('src') == 'cisco' and r.get('category') == 'service']
    if not want:
        return rows
    setup(c)
    lid = active_id(c)
    keys = [r['line_key'] for r in want if r.get('line_key')]
    skus = {}
    try:
        for i in range(0, len(keys), 500):
            part = keys[i:i + 500]
            skus.update(c.execute(f"SELECT line_key,COALESCE(service_sku,'') FROM ccwr_lines WHERE line_key IN ({','.join('?' * len(part))})", part).fetchall())
    except sqlite3.OperationalError:
        pass
    norm = {k: line_sku(v) for k, v in skus.items()}
    found = items(c, norm.values(), lid) if lid else {}
    for r in want:
        sku = norm.get(r.get('line_key') or '', '')
        if r.get('minor') and not sku:
            continue
        r['gpl'] = rate(found.get(sku), sku, r.get('quantity'), bool(lid))
    return rows


# ------------------------------------------------------------------------------------------------ dækning (K2) og udtræk (K6)
def _service_skus(c):
    """[(sku, linjer, ugyldigt antal, eksempel på produkt)] for Ciscos nuværende servicelinjer (seneste eksport). Minor-linjer uden egen
    Service SKU tælles ikke (ingen celle). Licenser tælles ikke (valg A)."""
    out = {}
    try:
        rows = c.execute("SELECT COALESCE(service_sku,''),COALESCE(major_minor,''),COALESCE(quantity,''),COALESCE(product,'') "
                         "FROM ccwr_lines WHERE category='service' AND in_latest=1")
        for sku_raw, mm, q, prod in rows:
            sku = line_sku(sku_raw)
            if not sku and _is_minor(mm):
                continue
            g = out.setdefault(sku, [0, 0, ''])
            g[0] += 1
            g[1] += qty(q) is None
            if not g[2] and prod:
                g[2] = str(prod)[:80]
    except sqlite3.OperationalError:
        return []
    return [(k, v[0], v[1], v[2]) for k, v in out.items()]


def _product_skus(c):
    try:
        out = {}
        for p, in c.execute("SELECT COALESCE(product,'') FROM ccwr_lines WHERE category='uncovered' AND in_latest=1"):
            k = line_sku(p)
            if k:
                out[k] = out.get(k, 0) + 1
        return out
    except sqlite3.OperationalError:
        return {}


def _classify(c, lookup):
    """Pr. Service SKU i programmet: (sku, linjer, linjer med pris, årsag for SKU'en | None, eksempel, opslag)."""
    groups = _service_skus(c)
    found = lookup([g[0] for g in groups if g[0]])
    out = []
    for sku, lines, badq, prod in groups:
        e = found.get(sku) if sku else None
        why = sku_reason(sku, e)
        out.append((sku, lines, 0 if why else lines - badq, why, prod, e, badq))
    return out


def coverage(c, lookup):
    """K2: hvor mange af programmets Service SKU'er og linjer (og udækkede enheders produkt-SKU'er) der får en pris."""
    rows = _classify(c, lookup)
    skus = [r for r in rows if r[0]]
    lines = sum(r[1] for r in rows)
    priced = sum(r[2] for r in rows)
    prods = _product_skus(c)
    pf = lookup(list(prods))
    pfound = [k for k in prods if not sku_reason(k, pf.get(k))]
    by = {k: 0 for k in REASON_LABELS}
    for r in rows:
        if r[3]:
            by[r[3]] += r[1]
        elif r[6]:
            by['qty'] += r[6]
    return {'lines': lines, 'lines_priced': priced, 'lines_missing': lines - priced,
            'pct': round(priced * 100 / lines, 1) if lines else None,
            'skus': len(skus), 'skus_priced': sum(1 for r in skus if not r[3]), 'skus_missing': sum(1 for r in skus if r[3]),
            'missing_by': by, 'reason_labels': REASON_LABELS,
            'products': {'skus': len(prods), 'skus_priced': len(pfound), 'units': sum(prods.values()),
                         'units_priced': sum(prods[k] for k in pfound)}}


def missing(db, limit=MISSING_SHOW):
    """GET /api/gpl/mangler – vinduet "SKU'er uden listepris": SKU · Linjer · Eksempel på produkt · Årsag. Ingen kundenavne."""
    with sqlite3.connect(db) as c:
        setup(c)
        lid = active_id(c)
        if not lid:
            return {'rows': [], 'more': 0, 'has': False}
        rows = []
        for sku, lines, _p, why, prod, _e, badq in _classify(c, _ListLookup(c, lid)):
            if why:
                rows.append({'sku': sku or NOSKU_ROW, 'lines': lines, 'product': prod, 'reason': why, 'text': REASON_LABELS[why]})
            elif badq:
                rows.append({'sku': sku, 'lines': badq, 'product': prod, 'reason': 'qty', 'text': REASON_LABELS['qty']})
    rows.sort(key=lambda r: (-r['lines'], r['sku']))
    return {'rows': rows[:limit], 'more': max(0, len(rows) - limit), 'total': len(rows), 'has': True}


def export_data(db, today=None):
    """K6: SKU'er med pris og uden pris for programmets servicelinjer – kun administrator, kun den aktive liste."""
    with sqlite3.connect(db) as c:
        setup(c)
        act = active(c)
        if not act:
            raise LookupError(NOLIST_EXPORT)
        priced, unpriced = [], []
        for sku, lines, _p, why, _prod, e, _bq in _classify(c, _ListLookup(c, act['id'])):
            if why:
                unpriced.append({'sku': sku or NOSKU_ROW, 'lines': lines, 'reason': REASON_LABELS[why]})
            else:
                priced.append({'sku': sku, 'descr': e['descr'], 'price': e['price'], 'program': e['program'], 'orderability': e['orderability'],
                               'eos': e['eos'], 'lines': lines})
    priced.sort(key=lambda r: r['sku'])
    unpriced.sort(key=lambda r: (-r['lines'], r['sku']))
    today = _today(today)
    stamp = act['cisco_date'] or act['imported'][:10]
    return {'priced': priced, 'unpriced': unpriced, 'active': public(act, today), 'today': today.isoformat(),
            'filename': f'Cisco-listepriser_{stamp}_udtraek_{today.isoformat()}.xlsx'}


PRICED_COLS = ('SKU', 'Beskrivelse', 'Listepris USD', 'Service Program', 'Orderability', 'End Of Sale Date', 'Linjer i programmet')
UNPRICED_COLS = ('SKU', 'Linjer', 'Årsag')


def export_xlsx(db, today=None):
    """(xlsx-bytes, filnavn, optælling til loggen uden priser). Intet gemmes."""
    import io
    import atea_style as A
    d = export_data(db, today)
    out = io.BytesIO()
    wb = A.workbook(out)
    F = A.excel_formats(wb)
    money = wb.add_format({'font_name': A.EXCEL_FONT, 'num_format': '#,##0.00##'})
    date = wb.add_format({'font_name': A.EXCEL_FONT, 'num_format': 'dd-mm-yyyy'})
    stamp = wb.add_format({'font_name': A.EXCEL_FONT, 'num_format': 'dd-mm-yyyy hh:mm'})

    def dt(v):
        try:
            return datetime.datetime.strptime(str(v)[:10], '%Y-%m-%d')
        except ValueError:
            return None

    def sheet(name, cols, widths):
        ws = wb.add_worksheet(name)
        for i, h in enumerate(cols):
            ws.write(0, i, h, F['head'])
            ws.set_column(i, i, widths[i])
        ws.freeze_panes(1, 0)
        return ws

    ws = sheet("SKU'er med pris", PRICED_COLS, (24, 50, 16, 28, 14, 16, 18))
    for i, r in enumerate(d['priced'], 1):
        ws.write_string(i, 0, r['sku'])
        ws.write_string(i, 1, r['descr'] or '')
        ws.write_number(i, 2, float(r['price']), money)
        ws.write_string(i, 3, r['program'] or '')
        ws.write_string(i, 4, r['orderability'] or '')
        e = dt(r['eos'])
        ws.write_datetime(i, 5, e, date) if e else ws.write_string(i, 5, r['eos'] or '')
        ws.write_number(i, 6, r['lines'])
    if d['priced']:
        ws.autofilter(0, 0, len(d['priced']), len(PRICED_COLS) - 1)
    ws = sheet('Uden pris', UNPRICED_COLS, (24, 10, 60))
    for i, r in enumerate(d['unpriced'], 1):
        ws.write_string(i, 0, r['sku'])
        ws.write_number(i, 1, r['lines'])
        ws.write_string(i, 2, r['reason'])
    if d['unpriced']:
        ws.autofilter(0, 0, len(d['unpriced']), len(UNPRICED_COLS) - 1)
    a = d['active']
    ws = wb.add_worksheet('Om udtrækket')
    ws.set_column(0, 0, 36)
    ws.set_column(1, 1, 50)
    ws.write(0, 0, 'Ciscos listepriser (GPL) – internt udtræk', F['title'])
    ws.write(1, 0, 'Fortroligt – kun til internt brug. Må ikke sendes til kunder.', F['internal_text'])
    rows = [('Ciscos dato', dt(a['cisco_date']) or 'står ikke i filen'), ('Kildefil', a['filename'] or '(uden filnavn)'),
            ('Indlæst', dt(a['imported'])), ('Udtrukket', datetime.datetime.now().replace(microsecond=0)),
            ("SKU'er med pris", len(d['priced'])), ("SKU'er uden pris", len(d['unpriced']))]
    r = 3
    for label, v in rows:
        ws.write(r, 0, label, F['label'])
        if isinstance(v, datetime.datetime):
            ws.write_datetime(r, 1, v, stamp if label == 'Udtrukket' else date)
        elif isinstance(v, (int, float)):
            ws.write_number(r, 1, v)
        else:
            ws.write_string(r, 1, str(v))
        r += 1
    notes = ['Grundlaget er Ciscos nuværende servicelinjer i programmet (seneste CCW-R-eksport). Licenslinjer er ikke med.',
             'Listepris USD er Ciscos pris for SKU\'en (12 måneder) uden omregning. "Linjer i programmet" er antal servicelinjer med SKU\'en.',
             'Uden pris: SKU\'er, der ikke findes i prislisten, står flere gange med forskellige priser, eller linjer uden Service SKU.']
    r += 1
    for n in notes:
        ws.merge_range(r, 0, r, 1, n, F['wrap'])
        ws.set_row(r, 32)
        r += 1
    wb.close()
    return out.getvalue(), d['filename'], {'skus_med_pris': len(d['priced']), 'skus_uden_pris': len(d['unpriced']),
                                           'cisco_dato': a['cisco_date']}
