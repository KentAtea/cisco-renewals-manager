"""Cisco CCW-R LineDetails import (Services, Term Software, Subscriptions).

Local only. The export from CCW-R -> Subscriptions & Services -> Assets -> Export
(Custom Report, all columns) is read in two steps:

1. preview(): the file is streamed into a staging table and categorised per line.
   Nothing in the existing data is changed.
2. confirm(): the staged lines are merged into ccwr_lines. Lines are never deleted;
   lines missing from a new export of the same category are only marked
   "ikke i seneste eksport" (in_latest=0).
   Eneste undtagelse (#200, ejerens beslutning 31-10-2026): i Services (kategorien 'service') indlæses minor-linjer
   uden Service SKU ikke, og allerede gemte sådanne nul-linjer slettes ved en Services-upload – undtagen linjer med
   brugerdata (se minor_plan/_protected). Licenser, Subscriptions og Udækkede enheder er ikke omfattet.

Category rules (confirmed against the three real exports, 17.10.2026):
- Service SKU starting with CON-                      -> service
- Item Type CABLE/CARD/CHASSIS/... (hardware)         -> service
- Item Type 'SOFTWARE' (upper case, Services export)  -> service
- Item Type 'Software' (mixed case, Term Software)    -> license
- Empty Item Type and Subscription ID 'Sub...'/'SR...'-> subscription
- Anything else                                       -> unknown (shown, never guessed)
- v1.16.0: no contract and status NEVER/NOT COVERED     -> uncovered (installed device without service,
  from the CCW-R Assets tab). Checked first, so it never lands in Service.
  v1.20.1: not for Item Type SOFTWARE minor lines – they are licence parts, not devices.

Partial exports (v1.16.0): an Assets export is made per search (e.g. one customer). For 'uncovered', and for
any category where the file holds less than half of the customers already known, only the lines of the
customers in the file are marked "ikke i seneste eksport" for 'uncovered'; covered lines in a partial file are
only added/updated, never flagged – other customers and lines are left untouched.
"""
import activity
import colfilter
import history
import sqlite3, zipfile, io, re, json, datetime, posixpath, uuid, os, threading, time, contextlib, logging
import xml.etree.ElementTree as ET

NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
      'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
# v1.20.1: Service-eksporten med "Minor Lines" kan fylde over 200 MB. Filen gemmes midlertidigt på disken under
# indlæsning (ikke i hukommelsen), så grænsen kan være høj.
MAX_BYTES = 600_000_000
MAX_MB = MAX_BYTES // 1_000_000
MAX_ROWS = 2_500_000
BATCH = 5000
SLIM_REBUILD = 20000   # #175: fra så mange linjer i en import bygges det smalle indeks forfra (se confirm)  # v1.20.1: rows are moved from staging to ccwr_lines in batches, so a big import does not fill the memory
CATEGORIES = ('service', 'license', 'subscription', 'uncovered', 'unknown')
LABELS = {'service': 'Service', 'license': 'Licenser', 'subscription': 'Subscriptions', 'uncovered': 'Udækkede enheder', 'unknown': 'Ukendt kategori'}

# Database column -> CCW-R column heading (row 6 of the export).
FIELDS = {
    'product': 'Product /Offer Name',
    'description': 'Description',
    'contract_id': 'Subscription ID/Contract Number',
    'termination_date': 'Termination Date',
    'auto_renewal_term': 'Auto Renewal Term',
    'billing_frequency': 'Billing Frequency',
    'covered_line': 'Covered Line Number',
    'currency': 'Currency',
    'eligible_quoting': 'Eligible for quoting',
    'end_customer_country': 'End Customer Country/Region',
    'end_customer_gu': 'End Customer GU',
    'end_customer_gu_name': 'End Customer GU Name',
    'end_customer_id': 'End Customer ID',
    'end_customer_name': 'End Customer Name',
    'end_customer_party_id': 'End Customer Party ID',
    'end_customer_party_name': 'End Customer Party Name',
    'end_date': 'End Date',
    'contract_bill_to_id': 'Contract Bill to ID',
    'contract_bill_to_name': 'Contract Bill to Name',
    'installed_base_status': 'Installed Base Status',
    'instance': 'Instance Number',
    'item_type': 'Item Type',
    'last_date_of_sale': 'Last Date of Sale',
    'last_date_of_support': 'Last Date of Support',
    'maintenance_po': 'Maintenance PO Number',
    'maintenance_so': 'Maintenance SO Number',
    'major_minor': 'Major/Minor',
    'monthly_cost': 'Monthly Cost',
    'serial': 'PAK/Serial Number',
    'parent_instance': 'Parent Instance Number',
    'parent_serial': 'Parent PAK/Serial Number',
    'po_number': 'PO Number',
    'product_family': 'Product Family',
    'product_group': 'Product Group',
    'product_sub_type': 'Product Sub Type',
    'quantity': 'Quantity',
    'related_sub_id': 'Related Subscription ID',
    'renewal_date': 'Renewal Date',
    'reseller_gu_name': 'Reseller GU Name',
    'service_level': 'Service Level/Offer Type',
    'service_sku': 'Service SKU',
    'service_description': 'Service/Offer Description',
    'ship_date': 'Ship Date',
    'smart_account': 'Smart Account / Virtual Account',
    'so_number': 'SO Number',
    'start_date': 'Start Date',
    'status': 'Status',
    'warranty_end': 'Warranty End Date',
    'warranty_status': 'Warranty Status',
    'web_order_id': 'WebOrderID',
}
DATE_FIELDS = ('termination_date', 'end_date', 'last_date_of_sale', 'last_date_of_support',
               'renewal_date', 'ship_date', 'start_date', 'warranty_end')
REQUIRED = ('Product /Offer Name', 'Subscription ID/Contract Number')
COLS = list(FIELDS)
# #165/#174: kolonnevalget på Cisco Service, Cisco Licenser og Cisco Subscriptions (nøglerne i index.html = kolonnefiltrenes
# navne). Først visningens danske kolonner, derefter hver øvrig CCW-R-kolonne i FIELDS (nøgle = FIELD_KEY eller databasefeltet).
# #174 (ejerens beslutning 29-10-2026): ingen PMC-/Navision-kolonner – visningerne viser Ciscos data. Overskrifter, der kun findes
# i den gemte originalrække (raw), har nøglen 'raw:<overskrift>' (raw_headings) og kan kun vises (ikke filtreres/sorteres, #175).
FIELD_KEY = {'end_customer_name': 'customer', 'contract_id': 'contract', 'start_date': 'start', 'end_date': 'end',
             'last_date_of_support': 'ldos', 'product_sub_type': 'subtype', 'po_number': 'po', 'related_sub_id': 'related_sub'}
VIEW_BASE = {'subscription': ('customer', 'product', 'contract', 'licence_type', 'start', 'end', 'status', 'quantity', 'smart_account',
                              'po', 'related_sub'),
             'license': ('customer', 'product', 'licence_type', 'contract', 'instance', 'start', 'end', 'status', 'quantity',
                         'smart_account', 'po', 'related_sub'),
             'service': ('customer', 'product', 'serial', 'instance', 'service_level', 'contract', 'start', 'end', 'ldos', 'status',
                         'subtype', 'po', 'gpl')}   # #347 (K4): gpl = Listepris (GPL, 12 mdr.) – kun visning (VIEW_ONLY)
VIEW_COLS = {cat: base + tuple(k for k in (FIELD_KEY.get(f, f) for f in FIELDS) if k not in base) for cat, base in VIEW_BASE.items()}
RAW_PREFIX = 'raw:'
VIEW_ONLY = {'gpl'}   # #347: kolonner, der kun kan vises – regnes efter søgningen (i gpl-modulet), kan ikke filtreres eller sorteres


SLIM_LEAD = ['category', 'in_latest', 'end_date_iso', 'end_customer_name', 'product']


def _slim_index(c):
    """#175: det smalle indeks (se setup). Oprettes ved opstart og efter en stor import."""
    slim = SLIM_LEAD + [k for k in COLS + [f + '_iso' for f in DATE_FIELDS] if k not in SLIM_LEAD]
    c.execute(f'CREATE INDEX IF NOT EXISTS ccwr_slim_idx ON ccwr_lines({",".join(slim)}) WHERE category IS NOT NULL')


def setup(db):
    cols = ','.join(f'{k} TEXT' for k in COLS) + ',' + ','.join(f'{k}_iso TEXT' for k in DATE_FIELDS)
    with sqlite3.connect(db) as c:
        c.execute(f'CREATE TABLE IF NOT EXISTS ccwr_lines (line_key TEXT PRIMARY KEY, category TEXT NOT NULL, {cols}, raw TEXT, first_seen TEXT, last_seen TEXT, last_import_id INTEGER, in_latest INTEGER DEFAULT 1)')
        c.execute(f'CREATE TABLE IF NOT EXISTS ccwr_stage (token TEXT, line_key TEXT, category TEXT, {cols}, raw TEXT)')
        # #292 (review AFL-306-2): en forhåndsvisning, der er ved at blive ryddet (Annullér/stop), markeres her i én kort skrivning, FØR
        # rækkerne fjernes i bidder. confirm() afviser en markeret forhåndsvisning – også efter et nedbrud midt i rydningen.
        c.execute('CREATE TABLE IF NOT EXISTS ccwr_stage_void (token TEXT PRIMARY KEY, at TEXT)')
        c.execute('CREATE TABLE IF NOT EXISTS ccwr_imports (id INTEGER PRIMARY KEY, filename TEXT, imported TEXT, report_date TEXT, row_count INTEGER, counts TEXT)')
        # #260: filens statusser pr. kategori (se protected_imports) – kun tilføjelse
        if 'scope' not in {x[1] for x in c.execute('PRAGMA table_info(ccwr_imports)')}:
            c.execute('ALTER TABLE ccwr_imports ADD COLUMN scope TEXT')
        for idx, col in [('cat', 'category'), ('inst', 'instance'), ('serial', 'serial'), ('contract', 'contract_id'),
                         ('cust', 'end_customer_id'), ('gu', 'end_customer_gu'), ('end', 'end_date_iso'),
                         ('parent', 'parent_instance')]:  # v1.20.2: minor lines of one main line (＋ in Fornyelsesoverblik)
            c.execute(f'CREATE INDEX IF NOT EXISTS ccwr_{idx}_idx ON ccwr_lines({col})')
        c.execute('CREATE INDEX IF NOT EXISTS ccwr_stage_token_idx ON ccwr_stage(token)')
        # v1.21.3: normaliserede serie-/instansnumre (samme regel som renewal.num_key) – massesøgning i Ciscos rå data
        for idx, col in (('sern', 'serial'), ('instn', 'instance')):
            c.execute(f"CREATE INDEX IF NOT EXISTS ccwr_{idx}_idx ON ccwr_lines(replace(replace(replace(upper(trim({col})),'-',''),' ',''),char(160),''))")
        # v1.20.2: one "covering" index with the columns the Cisco views filter and count on. The lists can then be
        # answered from the (small) index instead of reading every wide row (all Cisco columns) of the table.
        c.execute('CREATE INDEX IF NOT EXISTS ccwr_view_idx ON ccwr_lines(category,in_latest,end_date_iso,status,service_level,'
                  'product_sub_type,last_date_of_support_iso,end_customer_id,instance,serial)')
        # #175: et smalt, "dækkende" indeks med alle Cisco-felter (ikke den brede originalrække raw). Kolonnefiltre, deres
        # værdier, søgning, sortering og sideskift læser så kun indekset – en fjerdedel af tabellens størrelse og i
        # rækkefølge – i stedet for at hoppe rundt i hele tabellen (over et minut ved kold start med 800.000 linjer).
        # Standardrækkefølgen (slutdato, kunde, produkt) ligger forrest, så første side kan læses direkte. Kun tilføjelse.
        # "WHERE category IS NOT NULL" (gælder alle linjer) gør, at kun forespørgsler med en betingelse på kategorien – Cisco-
        # visningerne – kan bruge indekset. Andre moduler (fx koncern, ea_engine), der læser linjerne uden ORDER BY, læser dem
        # derfor i samme rækkefølge som før, så deres resultater ikke kan ændre sig.
        _slim_index(c)
        # v1.10.3: line_key no longer contains the category ('K|service|...' -> 'K|...').
        for cat in CATEGORIES:
            prefix = f'K|{cat}|'
            # v1.20.2: range on the key (uses the primary-key index) instead of LIKE (read the whole table at every start)
            c.execute("UPDATE OR IGNORE ccwr_lines SET line_key='K|'||substr(line_key,?) WHERE line_key>=? AND line_key<?",
                      (len(prefix) + 1, prefix, prefix[:-1] + '}'))
        # v1.10.4: each category is its own snapshot of Cisco's list. The same CCW-R line may appear in
        # both the Services and the Subscriptions export (subscriptions with built-in support), so the
        # category is part of the key: 'service|I|...', 'subscription|I|...'.
        c.execute("UPDATE OR IGNORE ccwr_lines SET line_key=category||'|'||line_key WHERE (line_key>='I|' AND line_key<'I}') "
                  "OR (line_key>='K|' AND line_key<'K}')")


def iso_date(value):
    """Excel serial numbers and Cisco text dates (31-Dec-2026, 2026-12-31, 31-12-2026)."""
    raw = str(value or '').strip()
    if not raw or raw in ('--', '-'):
        return ''
    try:
        number = float(raw)
        if 20000 <= number <= 80000:
            return (datetime.date(1899, 12, 30) + datetime.timedelta(days=int(number))).isoformat()
    except ValueError:
        pass
    for fmt in ('%d-%b-%Y', '%Y-%m-%d', '%d-%m-%Y', '%m/%d/%Y', '%d %b %Y', '%Y-%m-%dT%H:%M:%S'):
        try:
            return datetime.datetime.strptime(raw[:19] if 'T' in raw else raw, fmt).date().isoformat()
        except ValueError:
            pass
    return ''


def is_uncovered(row):
    contract = (row.get('contract_id') or '').strip()
    status = (row.get('status') or '').strip().upper()
    # v1.20.1: software minor lines under a licence or device (seen in the Term Software export with "Minor Lines")
    # are not installed devices without service – they follow the normal rules (SOFTWARE -> licence).
    if (row.get('item_type') or '').strip().upper() == 'SOFTWARE' and (row.get('major_minor') or '').strip().casefold().startswith('minor'):
        return False
    return not contract and 'COVERED' in status  # NEVER COVERED / NOT COVERED


def classify(row):
    sku = (row.get('service_sku') or '').strip().upper()
    item_type = (row.get('item_type') or '').strip()
    contract = (row.get('contract_id') or '').strip().upper()
    if is_uncovered(row):
        return 'uncovered'
    if sku.startswith('CON-'):
        return 'service'
    if item_type:
        # v1.10.5: Excel shows one spelling in its filter list, so case cannot be trusted.
        # Software without a CON- service SKU is a licence; hardware types (CABLE, CARD, CHASSIS ...) are service.
        if item_type.upper() == 'SOFTWARE':
            return 'license'
        return 'service'
    # v1.10.4: software support attached to a licence/device (numeric contract + service level or parent),
    # e.g. SSB, SSTCB, SWC, L1SWP, SW, ISV1 – seen in the real Services export.
    has_parent = bool((row.get('parent_instance') or '').strip() or (row.get('parent_serial') or '').strip())
    if contract.isdigit() and ((row.get('service_level') or '').strip() or has_parent):
        return 'service'
    if contract.startswith('SUB') or contract.startswith('SR'):
        return 'subscription'
    return 'unknown'


# #200 (ejerens beslutning 31-10-2026): en minor-linje uden Service SKU i Services er en nul-linje. Den indlæses ikke, og
# allerede gemte slettes ved en Services-upload. Gælder også med kontraktnummer eller serviceniveau. Kun kategorien 'service'.
EMPTY_SKU = ('', '-', '--')
NULL_MINOR_SQL = ("lower(trim(COALESCE(major_minor,''))) LIKE 'minor%' "
                  "AND trim(COALESCE(service_sku,'')) IN ('','-','--')")
PROTECT_SHOW = 200   # så mange beskyttede linjer vises; antallet er altid det fulde
MINOR_PURGE_KEY = 'ccwr_services'   # entity_key for hændelsen ccwr_minor_purged (#200) – ingen kundedata


def is_null_minor(row):
    """Minor-linje (kolonnen Major/Minor) uden Service SKU."""
    return (str(row.get('major_minor') or '').strip().casefold().startswith('minor')
            and str(row.get('service_sku') or '').strip() in EMPTY_SKU)


def _protected(c, rows):
    """{line_key: [årsager]} for gemte nul-linjer, som en bruger har lavet noget på – de slettes aldrig (#200).
    Kun aflæsning. Kobles som resten af programmet på instans-/serienummer (aldrig kundenavn). Mangler en tabel
    (ny database), er der intet at beskytte fra den."""
    def keys(sql, args=()):
        try:
            return {str(r[0]) for r in c.execute(sql, args) if r[0]}
        except sqlite3.OperationalError:
            return set()
    edits = keys("SELECT ident FROM renewal_edits WHERE trim(COALESCE(customer_status,''))<>'' OR trim(COALESCE(comment,''))<>''")
    hist = keys("SELECT key FROM period_history WHERE kind='line'")
    basket = keys('SELECT ident FROM basket_lines') | keys('SELECT ident FROM basket_compare_lines')
    booking = keys('SELECT ident FROM quote_line_sync')
    # PMC-arket: status/kommentar i ALLE indlæste ark (ikke kun det seneste) og programmets gemte rettelser og forrang
    # (pmc_edits, field_overrides), som bevares, selv om linjen ikke står i det seneste ark. Nøglen er kunde|produkt|serie|instans.
    pmc_i, pmc_s = set(), set()
    def add_pmc(inst, ser):
        if history._norm(inst):
            pmc_i.add(history._norm(inst))
        if history._norm(ser):
            pmc_s.add(history._norm(ser))
    try:
        for inst, ser in c.execute("SELECT DISTINCT instance,serial FROM pmc_rows WHERE trim(COALESCE(customer_status,''))<>'' "
                                   "OR trim(COALESCE(comment,''))<>''"):
            add_pmc(inst, ser)
    except sqlite3.OperationalError:
        pass
    for key in (keys("SELECT line_key FROM pmc_edits WHERE trim(COALESCE(customer_status,''))<>'' OR trim(COALESCE(comment,''))<>''")
                | keys('SELECT line_key FROM field_overrides')):
        parts = key.rsplit('|', 3)
        if len(parts) == 4:
            add_pmc(parts[3], parts[2])
    quote = set()
    try:
        for (lines,) in c.execute('SELECT lines FROM quotes'):
            try:
                items = json.loads(lines or '[]')
            except (ValueError, TypeError):
                continue
            for ln in items if isinstance(items, list) else ():
                if isinstance(ln, dict):
                    if history._norm(ln.get('instance')):
                        quote.add('I:' + history._norm(ln.get('instance')))
                    elif history._norm(ln.get('serial')):
                        quote.add('S:' + history._norm(ln.get('serial')))
    except sqlite3.OperationalError:
        pass
    out = {}
    for line_key, inst, ser, prod in rows:
        ident = history.ident(inst, ser, prod)
        i, s = history._norm(inst), history._norm(ser)
        why = []
        if ident in edits or (i and i in pmc_i) or (s and s in pmc_s):
            why.append('Status/kommentar')
        if ident in hist:
            why.append('Tidligere periode')
        if ident in basket:
            why.append('Gentegningskladde')
        if (i and 'I:' + i in quote) or (s and 'S:' + s in quote):
            why.append('Tilbud')
        if ident in booking:
            why.append('Booking')
        if why:
            out[line_key] = why
    return out


def minor_plan(c):
    """Gemte nul-linjer i Services: (line_keys der må slettes, beskyttede linjer [{...}]). Kun aflæsning (#200)."""
    rows = c.execute(f"SELECT line_key,instance,serial,product,end_customer_name FROM ccwr_lines WHERE category='service' AND {NULL_MINOR_SQL}").fetchall()
    prot = _protected(c, [r[:4] for r in rows]) if rows else {}
    delete = [r[0] for r in rows if r[0] not in prot]
    protected = [{'customer': r[4] or '', 'product': r[3] or '', 'serial': r[2] or '', 'instance': r[1] or '', 'reasons': prot[r[0]]}
                 for r in rows if r[0] in prot]
    protected.sort(key=lambda x: (x['customer'].casefold(), x['product'], x['serial'], x['instance']))
    return delete, protected


def purge_pending(db, token, force_category=''):
    """Sletter en bekræftelse af denne forhåndsvisning gemte nul-linjer? Bruges til sikkerhedskopien før (#200)."""
    with sqlite3.connect(db) as c:
        if not _services_upload(c, str(token or ''), force_category):
            return False
        return bool(minor_plan(c)[0])


def _services_upload(c, token, force_category):
    """Indeholder importen Services-linjer (efter brugerens valg af Line Category)?"""
    if force_category in ('license', 'subscription'):
        return False
    cond = "category<>'uncovered'" if force_category == 'service' else "category='service'"
    return c.execute(f'SELECT 1 FROM ccwr_stage WHERE token=? AND {cond} LIMIT 1', (token,)).fetchone() is not None


def _col_index(ref):
    letters = re.match(r'[A-Z]+', ref or '')
    if not letters:
        return None
    n = 0
    for ch in letters.group():
        n = n * 26 + ord(ch) - 64
    return n


def _rows(blob):
    """Yield (row_number, {column_index: value}) from the LineDetails sheet, streamed.
    blob: the file as bytes, or the path of a temporary file on disk (large exports, v1.20.1)."""
    if isinstance(blob, (bytes, bytearray)) and len(blob) > MAX_BYTES:
        raise ValueError(f'Filen er for stor (maks. {MAX_MB} MB)')
    try:
        z = zipfile.ZipFile(io.BytesIO(blob) if isinstance(blob, (bytes, bytearray)) else blob)
    except zipfile.BadZipFile:
        raise ValueError('Filen er ikke en gyldig Excel-fil (.xlsx)')
    with z:
        names = set(z.namelist())
        if len(names) > 500:
            raise ValueError('Ugyldig Excel-fil')
        strings = []
        if 'xl/sharedStrings.xml' in names:
            with z.open('xl/sharedStrings.xml') as fh:
                for _, el in ET.iterparse(fh, events=('end',)):
                    if el.tag.endswith('}si'):
                        strings.append(''.join(el.itertext()))
                        el.clear()
        wb = ET.fromstring(z.read('xl/workbook.xml'))
        rels = {r.get('Id'): r.get('Target') for r in ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
        sheets = wb.findall('m:sheets/m:sheet', NS)
        sheet = next((s for s in sheets if (s.get('name') or '').strip().casefold() == 'linedetails'), None) or (sheets[0] if sheets else None)
        if sheet is None:
            raise ValueError('Excel-filen har ingen faner')
        target = rels.get(sheet.get('{%s}id' % NS['r']))
        path = target.lstrip('/') if target and target.startswith('/') else posixpath.normpath('xl/' + (target or ''))
        if path not in names:
            raise ValueError('Fanen LineDetails mangler i filen')
        with z.open(path) as fh:
            for _, el in ET.iterparse(fh, events=('end',)):
                if not el.tag.endswith('}row'):
                    continue
                values = {}
                pos = 0
                for cell in el.findall('m:c', NS):
                    pos += 1
                    idx = _col_index(cell.get('r')) or pos
                    pos = idx
                    v = cell.find('m:v', NS)
                    inline = cell.find('m:is', NS)
                    val = v.text if v is not None and v.text else (''.join(inline.itertext()) if inline is not None else '')
                    if cell.get('t') == 's' and val:
                        val = strings[int(val)]
                    val = str(val).strip()
                    if val:
                        values[idx] = val
                yield int(el.get('r') or 0), values
                el.clear()


def _line_key(row, category, seen):
    contract = (row.get('contract_id') or '').strip().upper()
    instance = (row.get('instance') or '').strip().upper()
    if instance:
        base = f'I|{contract}|{instance}'
    else:
        base = '|'.join(['K', contract, (row.get('product') or '').strip().upper(),
                         (row.get('serial') or '').strip().upper(), (row.get('covered_line') or '').strip(),
                         (row.get('start_date') or '').strip()])
    seen[base] = seen.get(base, 0) + 1
    return base if seen[base] == 1 else f'{base}#{seen[base]}'


# #292: forhåndsvisningen af en stor fil må ikke låse databasen. Tre regler (ejerens krav 11-11-2026):
# 1) Rækkerne skrives i mellemlageret i små, korte skrivninger (STAGE_BATCH rækker pr. transaktion) – andre, der gemmer imens
#    (status, kolonnevalg, login-hændelser …), venter højst på én skrivning. Mellemlageret ryddes i små bidder (_drop_stage).
# 2) Kun én forhåndsvisning ad gangen (preview_slot). En ny afvises med en dansk besked (Busy), mens browseren bag den
#    igangværende stadig venter. Er den browser væk (annulleret, ny fil i samme fane, fanen lukket), stopper den gamle, og den
#    nye venter højst PREVIEW_WAIT sekunder på det.
# 3) En opgivet forhåndsvisning stopper på serveren (Stopped): den, der kalder, giver en funktion, der svarer, om browseren
#    stadig venter (alive). Den kontrolleres for hver ALIVE_EVERY rækker og under de lange aflæsninger (watch). Det, den
#    nåede at skrive, fjernes igen. Data ændres aldrig af en forhåndsvisning.
STAGE_BATCH = 2000
DROP_BATCH = 5000
ALIVE_EVERY = 500
ALIVE_SECONDS = 0.5
PREVIEW_WAIT = 20
BUSY_TEXT = ('En anden forhåndsvisning af en CCW-R-fil er i gang (startet kl. {kl}). Vent, til den er færdig, og prøv igen – eller '
             'annullér den ved at lukke den fane eller det vindue, hvor den kører. Intet er ændret.')
STOPPING_TEXT = 'Den forrige forhåndsvisning af en CCW-R-fil er ved at stoppe. Vent et øjeblik, og prøv igen. Intet er ændret.'
# Review AFL-306-2: Annullér og Importér må aldrig overlappe for samme forhåndsvisning (ellers kan en halv fil blive importeret)
CANCELLED_TEXT = 'Forhåndsvisningen er annulleret og kan ikke importeres. Intet er ændret. Træk filen ind igen.'
CONFIRMING_TEXT = 'Importen af denne fil er allerede i gang og kan ikke annulleres. Vent, til den er færdig.'
IMPORTING_TEXT = 'Importen af denne fil er allerede i gang. Vent, til den er færdig.'
GONE_TEXT = 'Forhåndsvisningen findes ikke længere – den er allerede importeret eller udløbet. Intet er annulleret.'
# Review AFL-306-5: én handling ad gangen pr. forhåndsvisning – kontrol og registrering sker under samme lås (atomisk). Databasen
# afgør desuden rækkefølgen (_drop_stage og _confirm tager begge skrivelåsen med BEGIN IMMEDIATE), også mellem flere programmer.
_ops_lock = threading.Lock()
_ops = {}


def operation(token):
    """Den handling, der kører på forhåndsvisningen lige nu ('confirm' / 'cancel'), eller None. Kun til visning og test."""
    with _ops_lock:
        return _ops.get(str(token or ''))


def _claim(token, op):
    """Registrér handlingen atomisk (review AFL-306-5). Importér mod Annullér (og omvendt) afvises; en anden Importér afvises;
    en anden Annullér giver False (den første gør arbejdet)."""
    with _ops_lock:
        cur = _ops.get(token)
        if cur is None:
            _ops[token] = op
            return True
    if op == 'confirm':
        raise ValueError(CANCELLED_TEXT if cur == 'cancel' else IMPORTING_TEXT)
    if cur == 'confirm':
        raise ValueError(CONFIRMING_TEXT)
    return False


def _release(token, op):
    with _ops_lock:
        if _ops.get(token) == op:
            del _ops[token]


class Busy(ValueError):
    """En anden forhåndsvisning er i gang (#292). Beskeden er til brugeren."""


class Stopped(Exception):
    """Forhåndsvisningen er opgivet af browseren og stoppet på serveren (#292)."""


_slot_lock = threading.Lock()
_slot = None


def _gone(slot):
    """Er forhåndsvisningen opgivet? (stop er sat, eller browseren venter ikke længere). Browseren spørges højst hvert
    ALIVE_SECONDS sekund. En fejl i spørgsmålet tælles som "væk"."""
    if slot is None:
        return False
    if slot['stop'].is_set():
        return True
    alive = slot.get('alive')
    if alive is None:
        return False
    now = time.monotonic()
    if now - slot.get('asked', 0) < ALIVE_SECONDS:
        return False
    slot['asked'] = now
    try:
        ok = bool(alive())
    except Exception:
        ok = False
    if not ok:
        slot['stop'].set()
    return not ok


def check(slot):
    """Stop forhåndsvisningen, hvis den er opgivet (#292)."""
    if _gone(slot):
        raise Stopped()


def abandoned(slot):
    """Er forhåndsvisningen opgivet? Spørger browseren nu (#292)."""
    if slot is None:
        return False
    slot['asked'] = 0
    return _gone(slot)


def watch(c, slot):
    """Afbryd en lang aflæsning på forbindelsen, når forhåndsvisningen er opgivet (#292). sqlite giver så 'interrupted'."""
    if slot is not None:
        c.set_progress_handler(lambda: 1 if _gone(slot) else 0, 20000)


def running():
    """Den igangværende forhåndsvisning (startet, filnavn) eller None. Kun til visning og test."""
    with _slot_lock:
        cur = _slot
    return None if cur is None else {'started': cur['started'].isoformat(timespec='seconds'), 'filename': cur['filename']}


@contextlib.contextmanager
def preview_slot(filename='', alive=None, wait=None):
    """Pladsen til den ene forhåndsvisning (#292). alive() svarer, om browseren stadig venter (None = ukendt, regnes som ja).
    Optaget: venter, hvis den igangværende er opgivet (højst wait sekunder), ellers Busy med det samme."""
    global _slot
    wait = PREVIEW_WAIT if wait is None else wait
    deadline = time.monotonic() + wait
    me = {'started': datetime.datetime.now(), 'filename': str(filename or '')[:160], 'alive': alive,
          'stop': threading.Event(), 'done': threading.Event(), 'asked': 0}
    while True:
        with _slot_lock:
            cur = _slot
            if cur is None:
                _slot = me
                break
        cur['asked'] = 0   # spørg browseren nu – ikke kun hvert halve sekund
        if not _gone(cur):
            raise Busy(BUSY_TEXT.format(kl=cur['started'].strftime('%H:%M')))
        if time.monotonic() >= deadline:
            raise Busy(STOPPING_TEXT)
        cur['done'].wait(0.1)
    try:
        yield me
    finally:
        with _slot_lock:
            if _slot is me:
                _slot = None
        me['done'].set()


def _drop_stage(db, token, slot=None, must_exist=False):
    """Fjern én forhåndsvisnings rækker fra mellemlageret i små bidder (#292) – låsen holdes kun kort ad gangen.
    Først markeres forhåndsvisningen som annulleret i én skrivning (review AFL-306-2), så confirm() aldrig kan importere en
    delvist ryddet forhåndsvisning – heller ikke, hvis den kører samtidig eller programmet stopper midt i rydningen.
    must_exist (Annullér, review AFL-306-5): markeringen tages under skrivelåsen og kun, hvis forhåndsvisningen stadig har rækker
    (eller allerede er markeret). Er den importeret (eller udløbet) først, afvises annulleringen med GONE_TEXT – aldrig "annulleret"."""
    c = sqlite3.connect(db, isolation_level=None)
    try:
        c.execute('BEGIN IMMEDIATE')
        try:
            if must_exist and not c.execute('SELECT 1 FROM ccwr_stage_void WHERE token=?', (str(token),)).fetchone() \
                    and not c.execute('SELECT 1 FROM ccwr_stage WHERE token=? LIMIT 1', (str(token),)).fetchone():
                raise ValueError(GONE_TEXT)
            c.execute('INSERT OR REPLACE INTO ccwr_stage_void(token,at) VALUES(?,?)',
                      (str(token), datetime.datetime.now().isoformat(timespec='seconds')))
            c.execute('COMMIT')
        except BaseException:
            c.execute('ROLLBACK')
            raise
        c.isolation_level = ''   # bidderne nedenfor: én kort transaktion pr. bid (with c)
        while True:
            with c:
                n = c.execute('DELETE FROM ccwr_stage WHERE rowid IN (SELECT rowid FROM ccwr_stage WHERE token=? LIMIT ?)',
                              (str(token), DROP_BATCH)).rowcount
            if n < DROP_BATCH:
                break
    finally:
        c.close()


def preview(db, blob, filename, slot=None):
    """Parse into staging. Existing data is untouched until confirm().
    #292: kun én ad gangen (preview_slot) – uden slot tages pladsen her (uden kontrol af en browser)."""
    if slot is None:
        with preview_slot(filename) as own:
            return preview(db, blob, filename, own)
    token = uuid.uuid4().hex
    try:
        return _preview(db, blob, filename, slot, token)
    except BaseException as exc:
        stopped = isinstance(exc, Stopped) or (isinstance(exc, sqlite3.OperationalError) and slot['stop'].is_set())
        try:
            _drop_stage(db, token)
        except sqlite3.Error as e2:   # ryddes ved næste forhåndsvisning (den tømmer mellemlageret)
            logging.warning('Mellemlageret for en stoppet CCW-R-forhåndsvisning kunne ikke ryddes nu: %s', e2)
        if stopped and not isinstance(exc, Stopped):
            raise Stopped() from exc
        raise


def _preview(db, blob, filename, slot, token):
    header = None
    meta = {}
    counts = {k: 0 for k in CATEGORIES}
    statuses = {}
    diag = {}
    null_auto = null_service = 0   # #200: nul-linjer, hvis Line Category er automatisk / Services
    batch = []
    seen = {}
    total = 0
    stage_cols = ['token', 'line_key', 'category'] + COLS + ['raw']
    sql = f'INSERT INTO ccwr_stage({",".join(stage_cols)}) VALUES({",".join("?" for _ in stage_cols)})'
    c = sqlite3.connect(db)
    try:
        watch(c, slot)
        # #292: kun én forhåndsvisning ad gangen – en tidligere, der aldrig blev bekræftet eller annulleret, fjernes i ÉN skrivning
        # (som før): så kan en samtidig Bekræft af den ældre aldrig se et halvt mellemlager. At gøre det i bidder kræver importlåsen (#29).
        with c:
            c.execute('DELETE FROM ccwr_stage')
            c.execute('DELETE FROM ccwr_stage_void')   # markeringerne hører kun til rækker, der nu er væk
        for n_read, (rowno, values) in enumerate(_rows(blob), 1):
            if n_read % ALIVE_EVERY == 0:
                check(slot)
            if header is None:
                labels = {v.strip(): k for k, v in values.items()}
                if all(r in labels for r in REQUIRED):
                    header = {k: v.strip() for k, v in values.items()}
                    continue
                if len(values) <= 3 and values:
                    first = list(values.values())
                    if len(first) >= 2:
                        meta[first[0].strip().casefold()] = first[1]
                if rowno > 40:
                    break
                continue
            if not values:
                continue
            raw = {header[k]: v for k, v in values.items() if k in header}
            row = {f: raw.get(label, '') for f, label in FIELDS.items()}
            if not row['product'] and not row['contract_id']:
                continue
            total += 1
            if total > MAX_ROWS:
                raise ValueError(f'Filen har for mange rækker (maks. {MAX_ROWS:,}'.replace(',', '.') + '). Del eksporten i to i CCW-R, fx efter slutdato.')
            cat = classify(row)
            counts[cat] += 1
            if cat != 'uncovered' and is_null_minor(row):
                null_service += 1
                null_auto += cat == 'service'
            st = row['status'] or '(tom)'
            statuses[st] = statuses.get(st, 0) + 1
            if True:
                sku = (row['service_sku'] or '').strip().upper()
                cid = (row['contract_id'] or '').strip()
                d = (LABELS[cat], row['item_type'] or '(tom)', st, row['service_level'] or '(tom)',
                     (sku.split('-')[0] + '-…') if '-' in sku else (sku[:4] + '…' if sku else '(tom)'),
                     row['major_minor'] or '(tom)', re.match(r'[A-Za-z]*', cid).group() or ('tal' if cid else '(tom)'),
                     'ja' if (row['parent_instance'] or row['parent_serial']) else 'nej')
                diag[d] = diag.get(d, 0) + 1
            key = _line_key(row, cat, seen)
            batch.append((token, key, cat, *[row[k] for k in COLS], json.dumps(raw, ensure_ascii=False)))
            if len(batch) >= STAGE_BATCH:
                check(slot)
                with c:   # #292: én kort skrivning pr. bid – andre, der gemmer imens, venter højst på den
                    c.executemany(sql, batch)
                batch = []
        if header is None:
            raise ValueError('Ukendt CCW-R-format: kolonnerne "Product /Offer Name" og "Subscription ID/Contract Number" blev ikke fundet. Brug CCW-R → Assets → Export → Custom Report.')
        if batch:
            check(slot)
            with c:
                c.executemany(sql, batch)
        if not total:   # mellemlageret ryddes af preview()
            raise ValueError('Ingen linjer fundet i filen')
        check(slot)
        # Kun aflæsning herfra – ingen skrivelås. watch() afbryder de lange forespørgsler, hvis browseren opgiver.
        partial = _partial(c, token)
        delete, protected = minor_plan(c)
        cover = coverage(c, token)   # #260
        check(slot)
    finally:
        c.close()
    # #200: hvad en bekræftelse gør med minor-linjer uden Service SKU – pr. valg af Line Category. Intet er ændret endnu.
    minor = {'skip': {'auto': null_auto, 'service': null_service, 'license': 0, 'subscription': 0},
             'applies': {'auto': counts['service'] > 0, 'service': total > counts['uncovered'], 'license': False, 'subscription': False},
             'delete': len(delete), 'protected_count': len(protected), 'protected': protected[:PROTECT_SHOW]}
    missing = [label for label in FIELDS.values() if label not in header.values()]
    top = max(('service', 'license', 'subscription'), key=lambda k: counts[k])
    suggested = top if counts[top] >= 0.8 * total and counts['uncovered'] == 0 else 'auto'
    diag = {k: v for k, v in diag.items() if k[0] != LABELS[top]}
    diag_rows = [dict(zip(('kategori', 'item_type', 'status', 'service_level', 'sku', 'major_minor', 'kontrakt', 'parent', 'antal'), k + (v,)))
                 for k, v in sorted(diag.items(), key=lambda kv: -kv[1])[:25]]
    return {'suggested': suggested, 'diagnostics': diag_rows, 'token': token, 'filename': filename, 'rows': total, 'counts': counts,
            'labels': LABELS, 'statuses': statuses, 'report_date': meta.get('date', ''),
            'columns': len(header), 'missing_columns': missing,
            'standard_report': len(header) < 20, 'partial': partial, 'minor_no_sku': minor, 'coverage': cover}


# #260 (første skridt): Ciscos Service-data kan komme som flere filer, fx én med status ACTIVE og én med SIGNED/OVERDUE
# ("Active" og "Signed_Overdue"). Hver import husker filens statusser pr. kategori (ccwr_imports.scope). En gemt linje, der
# sidst kom fra en fil med helt andre statusser end den nye fil (ingen fælles statusgruppe, STATUS_GROUPS), hører til en anden fil ("beskyttet"):
# * komplet/delvis afgøres af de kendte kunder blandt de øvrige gemte linjer (_partial),
# * en komplet fil markerer kun de øvrige gemte linjer "ikke i seneste eksport" (confirm),
# * en række i filen overskriver aldrig en beskyttet linje, selv om nøglen er den samme (samme kontrakt + instans) – den får
#   sin egen nøgle (rekey_plan). Har Cisco skiftet linjens status (fx SIGNED -> ACTIVE), genkendes den på startdatoen.
# Med én samlet fil (eller to filer med fælles statusser) er resultatet som før.
STATUS_SQL = "upper(trim(COALESCE(status,'')))"


def norm_status(value):
    return str(value or '').strip().upper()


def scope(c, token, where='1', params=()):
    """{kategori: [statusser i filen]} for forhåndsvisningens rækker (ccwr_stage). Kun aflæsning."""
    out = {}
    for cat, st in c.execute(f'SELECT DISTINCT category,{STATUS_SQL} FROM ccwr_stage WHERE token=? AND ({where})', (token, *params)):
        out.setdefault(cat, set()).add(st)
    return {k: sorted(v) for k, v in out.items()}


def _import_scopes(c, cat, ids):
    """{import_id: {statusser}} for kategorien. Importer fra før #260 har ingen gemte statusser – så bruges statusserne på de
    gemte linjer, der sidst kom fra importen."""
    out = {}
    for iid, raw in c.execute('SELECT id,scope FROM ccwr_imports WHERE id IN (SELECT value FROM json_each(?))', (json.dumps(list(ids)),)):
        try:
            sc = json.loads(raw or 'null')
        except ValueError:
            sc = None
        if isinstance(sc, dict) and isinstance(sc.get(cat), list):
            out[iid] = {norm_status(x) for x in sc[cat]}
    for iid in [i for i in ids if i not in out]:
        out[iid] = {r[0] for r in c.execute(f'SELECT DISTINCT {STATUS_SQL} FROM ccwr_lines WHERE category=? AND in_latest=1 '
                                            'AND last_import_id=?', (cat, iid))}
    return out


# Review AFL-299-2 fund 2: statusser, der hører til samme eksport, sammenlignes som én gruppe. En Signed_Overdue-eksport kan i
# én udgave kun have SIGNED og i den næste kun OVERDUE – det er stadig samme eksport, og dens gamle rækker må gerne markeres.
# Active (ACTIVE) og Signed_Overdue (SIGNED/OVERDUE) har ingen fælles gruppe og beskytter hinanden. Øvrige statusser er hver sin gruppe.
STATUS_GROUPS = {'SIGNED': 'SIGNED/OVERDUE', 'OVERDUE': 'SIGNED/OVERDUE'}
SPLIT_GROUP = 'SIGNED/OVERDUE'
# Review AFL-299-7: beskyttelsen gælder KUN den kendte opdeling – Signed_Overdue-eksporten (kun SIGNED/OVERDUE) over for en anden
# fil uden SIGNED/OVERDUE (fx Active). To filer, hvor ingen af dem er en ren Signed_Overdue-fil, behandles som før #260 (den nye
# fil er seneste eksport for alle gemte linjer), også når deres statusser er helt forskellige.


def status_groups(statuses):
    return {STATUS_GROUPS.get(norm_status(x), norm_status(x)) for x in statuses}


def protected_imports(c, cat, file_scope):
    """Importer, hvis gemte linjer (kategorien, seneste eksport) en fil med disse statusser ikke rører: filens og importens
    statusgrupper (STATUS_GROUPS) har intet til fælles, og den ene er en ren Signed_Overdue-fil (SPLIT_GROUP, review AFL-299-7).
    Kun aflæsning."""
    mine = status_groups(file_scope)
    ids = [r[0] for r in c.execute('SELECT DISTINCT last_import_id FROM ccwr_lines WHERE category=? AND in_latest=1 '
                                   'AND last_import_id IS NOT NULL', (cat,))]
    out = []
    for i, sc in _import_scopes(c, cat, ids).items():
        theirs = status_groups(sc)
        if theirs and not (theirs & mine) and (theirs == {SPLIT_GROUP} or mine == {SPLIT_GROUP}):
            out.append(i)
    return sorted(out)


PROT_SQL = 'last_import_id IN (SELECT value FROM json_each(?))'


def base_key(key):
    """Nøglen uden filens løbenummer ('…#2' -> '…')."""
    key = str(key or '')
    b, sep, n = key.rpartition('#')
    return b if sep and b and n.isdigit() else key


def _suffix(key):
    b, sep, n = str(key or '').rpartition('#')
    return int(n) if sep and b and n.isdigit() else 1


def register(c):
    c.create_function('CCWR_BASE', 1, base_key, deterministic=True)


def rekey_plan(c, token, prot, where, params=(), prefix=''):
    """{stage-rowid: ny nøgle} for filens rækker, hvis nøgle ellers ville overskrive en gemt linje fra en anden fil (#260).
    Gælder kun nøgler, hvor en gemt linje i seneste eksport kom fra en beskyttet import (prot, protected_imports). For dem:
    1) en række får den gemte linje med samme startdato (samme linje – Cisco har skiftet status),
    2) ellers en gemt linje, der ikke er beskyttet (den opdateres som før),
    3) ellers sin egen nøgle, hvis ingen gemt linje bruger den, eller et nyt løbenummer.
    En reserveret linje, der ikke vælges, bliver stående urørt. Kun aflæsning. prefix = kategorien, når forhåndsvisningens
    nøgler endnu ikke har den (datakontrol.preview)."""
    if not prot:
        return {}
    register(c)
    pj = json.dumps(list(prot))
    cand = c.execute(
        f"SELECT DISTINCT CCWR_BASE(?||s.line_key) FROM ccwr_stage s WHERE s.token=? AND ({where}) AND EXISTS ("
        f"SELECT 1 FROM ccwr_lines l WHERE l.in_latest=1 AND l.last_import_id IN (SELECT value FROM json_each(?)) AND "
        f"(l.line_key=CCWR_BASE(?||s.line_key) OR (l.line_key>CCWR_BASE(?||s.line_key)||'#' AND l.line_key<CCWR_BASE(?||s.line_key)||'$')))",
        (prefix, token, *params, pj, prefix, prefix, prefix)).fetchall()
    bases = [r[0] for r in cand]
    if not bases:
        return {}
    blist = json.dumps(bases)
    staged = {}
    for rid, key, start in c.execute(f"SELECT rowid,?||line_key,start_date FROM ccwr_stage WHERE token=? AND ({where}) "
                                     "AND CCWR_BASE(?||line_key) IN (SELECT value FROM json_each(?)) ORDER BY rowid",
                                     (prefix, token, *params, prefix, blist)):
        staged.setdefault(base_key(key), []).append((rid, key, iso_date(start)))
    stored = {}
    for key, st, start, latest in c.execute(
            "WITH b(v) AS (SELECT value FROM json_each(?)) "
            "SELECT l.line_key,l.last_import_id,COALESCE(l.start_date_iso,''),l.in_latest FROM b JOIN ccwr_lines l ON l.line_key=b.v "
            "UNION ALL SELECT l.line_key,l.last_import_id,COALESCE(l.start_date_iso,''),l.in_latest FROM b JOIN ccwr_lines l "
            "ON l.line_key>b.v||'#' AND l.line_key<b.v||'$'", (blist,)):
        if base_key(key) in staged:
            stored.setdefault(base_key(key), []).append((key, st not in set(prot), start, latest))
    out = {}
    for b, rows in staged.items():
        have = sorted(stored.get(b, []), key=lambda x: _suffix(x[0]))
        live = [x for x in have if x[3]]
        used_keys = {x[0] for x in have}
        top = max([_suffix(x[0]) for x in have] + [_suffix(r[1]) for r in rows])
        taken, final = set(), {}
        for rid, key, start in rows:   # 1) samme startdato = samme linje
            hit = next((x for x in live if start and x[2] == start and x[0] not in taken), None)
            if hit:
                taken.add(hit[0])
                final[rid] = hit[0]
        for rid, key, start in rows:   # 2) en gemt linje med en status i filen
            if rid in final:
                continue
            hit = next((x for x in live if x[1] and x[0] not in taken), None)
            if hit:
                taken.add(hit[0])
                final[rid] = hit[0]
        for rid, key, start in rows:   # 3) egen nøgle eller nyt løbenummer
            if rid in final:
                continue
            if key not in used_keys and key not in taken:
                new = key
            else:
                top += 1
                new = f'{b}#{top}'
            taken.add(new)
            final[rid] = new
        for rid, key, start in rows:
            if final[rid] != key:
                out[rid] = final[rid][len(prefix):] if prefix and final[rid].startswith(prefix) else final[rid]
    return out


def _partial(c, token, prots=None):
    """{category: number of customers in the file} for categories that only get a per-customer update.
    #260: de kendte kunder tælles uden de gemte linjer fra en anden fil (protected_imports) – en Signed_Overdue-fil
    sammenlignes ikke med kunderne i Active-filen."""
    if prots is None:
        sc = scope(c, token)
        prots = {cat: protected_imports(c, cat, v) for cat, v in sc.items()}
    out = {}
    for cat, n in c.execute("SELECT category,COUNT(DISTINCT end_customer_id) FROM ccwr_stage WHERE token=? GROUP BY category", (token,)).fetchall():
        known = c.execute(f'SELECT COUNT(DISTINCT end_customer_id) FROM ccwr_lines WHERE category=? AND in_latest=1 '
                          f'AND NOT {PROT_SQL}', (cat, json.dumps(prots.get(cat) or []))).fetchone()[0]
        if cat == 'uncovered' or (known and n < 0.5 * known):
            out[cat] = n
    return out


# #260 (krav 4, designspec afsnit 3, ejerens svar 10-11-2026): forhåndsvisningen viser filens slutdatoer pr. kategori og advarer, når
# Service/Licenser ikke går 12 måneder tilbage (PYRR) – med 31 dages tolerance. Importen standses aldrig.
COVER_MONTHS = 12
COVER_TOLERANCE = 31
COVER_CATS = ('service', 'license')


def cover_need(today=None):
    """Datoen, en fil skal gå tilbage til (12 måneder – samme grænse som PYRR og forsvundne linjer)."""
    import recon
    return recon.add_months(today or datetime.date.today(), -COVER_MONTHS).isoformat()


def cover_ok(earliest, today=None):
    """Dækker en tidligste slutdato de seneste 12 måneder (med tolerancen)?"""
    if not earliest:
        return True
    need = datetime.date.fromisoformat(cover_need(today))
    return earliest <= (need + datetime.timedelta(days=COVER_TOLERANCE)).isoformat()


def _cover_choices(stage_cats):
    """{valg: {kategori: filens kategorier, der lander dér}} – som confirm() med brugerens Line Category (datakontrol._choices)."""
    out = {'auto': {cat: (cat,) for cat in ('service', 'license', 'subscription') if cat in stage_cats}}
    real = tuple(sorted(k for k in stage_cats if k != 'uncovered'))
    for forced in ('service', 'license', 'subscription'):
        out[forced] = {forced: real} if real else {}
    return out


def coverage(c, token):
    """{valg: [{cat, label, min, max, need, short, missing}]} for forhåndsvisningen. missing = gemte hovedlinjer i kategorien med
    slutdato fra grænsen til før filens første, hvis enhed ikke er i filen (de bliver "Forsvundet hos Cisco") – None ved en delvis
    fil (der markeres intet). Kun aflæsning."""
    import history as _h
    c.create_function('CCWR_ISO', 1, iso_date, deterministic=True)
    c.create_function('CCWR_IDENT', 3, _h.ident, deterministic=True)
    need = cover_need()
    stage_cats = {r[0] for r in c.execute('SELECT DISTINCT category FROM ccwr_stage WHERE token=?', (token,))}
    memo, out = {}, {}
    for choice, targets in _cover_choices(stage_cats).items():
        res = []
        for cat, incl in targets.items():
            key = (cat, incl)
            if key not in memo:
                marks = ','.join('?' * len(incl))
                keep = f"token=? AND category IN ({marks})" + (f" AND NOT ({NULL_MINOR_SQL})" if cat == 'service' else '')
                kp = [token, *incl]
                lo, hi, n_cust = c.execute(f"SELECT MIN(NULLIF(CCWR_ISO(end_date),'')),MAX(NULLIF(CCWR_ISO(end_date),'')),"
                                           f"COUNT(DISTINCT end_customer_id) FROM ccwr_stage WHERE {keep}", kp).fetchone()
                short = cat in COVER_CATS and bool(lo) and not cover_ok(lo)
                missing = None
                if short:
                    sc = sorted({st for v in scope(c, token, keep[len('token=? AND '):], incl).values() for st in v})
                    pj = json.dumps(protected_imports(c, cat, sc))
                    known = c.execute(f'SELECT COUNT(DISTINCT end_customer_id) FROM ccwr_lines WHERE category=? AND in_latest=1 AND NOT {PROT_SQL}',
                                      (cat, pj)).fetchone()[0]
                    if not (known and n_cust < 0.5 * known):
                        missing = c.execute(
                            f"SELECT COUNT(*) FROM ccwr_lines WHERE category IS NOT NULL AND category=? AND in_latest=1 AND NOT {PROT_SQL} "
                            "AND lower(trim(COALESCE(major_minor,''))) NOT LIKE 'minor%' AND end_date_iso>=? AND end_date_iso<? "
                            f"AND CCWR_IDENT(instance,serial,product) NOT IN (SELECT CCWR_IDENT(instance,serial,product) FROM ccwr_stage WHERE {keep})",
                            (cat, pj, need, lo, *kp)).fetchone()[0]
                memo[key] = {'cat': cat, 'label': LABELS[cat], 'min': lo or '', 'max': hi or '', 'need': need, 'short': short, 'missing': missing}
            res.append(memo[key])
        out[choice] = res
    return out


def cancel(db, token):
    token = str(token or '')
    # Review AFL-306-2/-5: en import i gang kan ikke annulleres – kontrol og registrering er atomisk (_claim)
    if not _claim(token, 'cancel'):
        return {'ok': True}   # en anden Annullér af samme forhåndsvisning kører allerede
    try:
        _drop_stage(db, token, must_exist=True)   # #292: i små bidder – låsen holdes kun kort ad gangen
    finally:
        _release(token, 'cancel')
    return {'ok': True}


def confirm(db, token, filename='', report_date='', force_category=''):
    token = str(token or '')
    _claim(token, 'confirm')   # review AFL-306-2/-5: Annullér (og en anden Importér) afvises, mens importen kører
    try:
        return _confirm(db, token, filename, report_date, force_category)
    finally:
        _release(token, 'confirm')


def _confirm(db, token, filename, report_date, force_category):
    stamp = datetime.datetime.now().isoformat(timespec='seconds')
    with sqlite3.connect(db) as c:
        # Review AFL-306-2: skrivelåsen tages FØR mellemlageret tælles, så optællingen og resten af importen ser det samme
        # mellemlager. En forhåndsvisning, der er markeret som annulleret (rydning i gang eller afbrudt), importeres aldrig.
        c.execute('BEGIN IMMEDIATE')
        if c.execute('SELECT 1 FROM ccwr_stage_void WHERE token=?', (token,)).fetchone():
            raise ValueError(CANCELLED_TEXT)
        n = c.execute('SELECT COUNT(*) FROM ccwr_stage WHERE token=?', (token,)).fetchone()[0]
        if not n:
            raise ValueError('Forhåndsvisningen er udløbet. Træk filen ind igen.')
        if force_category:
            if force_category not in ('service', 'license', 'subscription'):
                raise ValueError('Ukendt kategori')
            # The user states which Line Category filter was used in CCW-R; that is Cisco's own category.
            c.execute("UPDATE ccwr_stage SET category=? WHERE token=? AND category<>'uncovered'", (force_category, token))
        # #200: en Services-upload. Nul-linjerne (minor uden Service SKU) indlæses ikke …
        services = _services_upload(c, token, force_category)
        skipped = c.execute(f"DELETE FROM ccwr_stage WHERE token=? AND category='service' AND {NULL_MINOR_SQL}", (token,)).rowcount
        n -= skipped
        c.execute("UPDATE ccwr_stage SET line_key=category||'|'||line_key WHERE token=?", (token,))
        # … og allerede gemte slettes – i denne transaktion, før historikken og indlæsningen, og aldrig linjer med brugerdata.
        # En gemt linje med samme nøgle som en linje i filen (som nu har Service SKU) bliver opdateret i stedet.
        deleted, protected = 0, []
        if services:
            delete, protected = minor_plan(c)
            staged_keys = {r[0] for r in c.execute("SELECT line_key FROM ccwr_stage WHERE token=? AND category='service'", (token,))}
            delete = [k for k in delete if k not in staged_keys]
            for i in range(0, len(delete), 500):
                part = delete[i:i + 500]
                deleted += c.execute(f'DELETE FROM ccwr_lines WHERE line_key IN ({",".join("?" for _ in part)})', part).rowcount
            if skipped or deleted or protected:
                activity.setup(c)
                # Fast, neutral nøgle – aldrig filnavnet, som ved en eksport for én kunde kan indeholde kundens navn (review AFL-202-3).
                activity.log(c, 'ccwr_minor_purged', 'import', MINOR_PURGE_KEY, source='import',
                             details={'frasorteret': skipped, 'slettet': deleted, 'beskyttet': len(protected)})
        minor = {'skipped': skipped, 'deleted': deleted, 'protected_count': len(protected), 'protected': protected[:PROTECT_SHOW]}
        if not n:   # filen havde kun nul-linjer: intet at indlæse, men oprydningen er gemt
            c.execute('DELETE FROM ccwr_stage WHERE token=?', (token,))
            # Importen registreres alligevel (0 linjer), så overblikkene opdager ændringen (seneste import-id, se _stamp og
            # renewal._fingerprint) og ikke viser slettede linjer eller gamle antal.
            iid = c.execute('INSERT INTO ccwr_imports(filename,imported,report_date,row_count,counts) VALUES(?,?,?,?,?)',
                            (str(filename)[:160], stamp, str(report_date or '')[:40], 0, '{}')).lastrowid
            return {'ok': True, 'import_id': iid, 'rows': 0, 'counts': {}, 'not_in_latest': {}, 'subscriptions_synced': None,
                    'partial': {}, 'history': {}, 'minor_no_sku': minor}
        scopes = scope(c, token)
        prots = {cat: ([] if cat == 'uncovered' else protected_imports(c, cat, v)) for cat, v in scopes.items()}
        partial = _partial(c, token, prots)
        counts = {cat: cnt for cat, cnt in c.execute('SELECT category,COUNT(*) FROM ccwr_stage WHERE token=? GROUP BY category', (token,))}
        # #260: en række overskriver aldrig en gemt linje fra en anden fil – se rekey_plan
        for cat in [k for k in counts if k != 'uncovered']:
            moves = rekey_plan(c, token, prots.get(cat), 'category=?', (cat,))
            c.executemany('UPDATE ccwr_stage SET line_key=? WHERE rowid=?', [(k, rid) for rid, k in moves.items()])
        meta_date = str(report_date or '')[:40]
        cur = c.execute('INSERT INTO ccwr_imports(filename,imported,report_date,row_count,counts,scope) VALUES(?,?,?,?,?,?)',
                        (str(filename)[:160], stamp, meta_date, n, json.dumps(counts), json.dumps(scopes)))
        iid = cur.lastrowid
        cats = [k for k in counts if k not in partial]
        # v1.18.0: remember what changed since the previous export (end date, status, contract, renewed to).
        history.setup(c)
        # #260: tilstanden efter importen = filens rækker + gemte linjer fra en anden fil (status uden for filen), som bliver stående.
        # Så registreres en enhed kun som forsvundet ('gone'), når den heller ikke findes i den anden fil.
        hist = history.record(c, iid, stamp, history.before(c, list(counts)), history.after(c, token, iso_date, prots), cats)
        # Lines of the imported categories that are not in this file stay, but are flagged.
        # #260: ikke gemte linjer fra en anden fil (fx Signed_Overdue) – de røres ikke.
        for cat in cats:
            c.execute(f'UPDATE ccwr_lines SET in_latest=0 WHERE category=? AND NOT {PROT_SQL}', (cat, json.dumps(prots.get(cat) or [])))
        # Per-customer export: covered lines are only added/updated (an Assets export may not hold every
        # service line of a customer). Uncovered devices are refreshed for the customers in the file.
        for cat in [k for k in partial if k == 'uncovered']:
            c.execute('UPDATE ccwr_lines SET in_latest=0 WHERE category=? AND end_customer_id IN '
                      '(SELECT DISTINCT end_customer_id FROM ccwr_stage WHERE token=? AND category=?)', (cat, token, cat))
        iso_cols = ','.join(f'{k}_iso' for k in DATE_FIELDS)
        all_cols = ['line_key', 'category'] + COLS + ['raw']
        insert_cols = all_cols + [f'{k}_iso' for k in DATE_FIELDS] + ['first_seen', 'last_seen', 'last_import_id']
        update = ','.join(f'{k}=excluded.{k}' for k in insert_cols if k not in ('line_key', 'first_seen')) + ',in_latest=1'
        upsert = (f'INSERT INTO ccwr_lines({",".join(insert_cols)}) VALUES({",".join("?" for _ in insert_cols)}) '
                  f'ON CONFLICT(line_key) DO UPDATE SET {update}')
        # #175: ved en stor fil er det hurtigere at bygge det smalle indeks forfra end at rette det linje for linje. Det sker i
        # samme transaktion: fejler importen, er indekset der stadig. Importens data og regler er uændrede.
        rebuild = n > SLIM_REBUILD
        if rebuild:
            c.execute('DROP INDEX IF EXISTS ccwr_slim_idx')
        # v1.20.1: read and write BATCH rows at a time. Everything stays in ONE transaction (this with-block): if anything
        # fails, sqlite rolls the whole import back, and the existing data and the preview are left as they were.
        reader = c.cursor()
        reader.execute(f'SELECT {",".join(all_cols)} FROM ccwr_stage WHERE token=? ORDER BY rowid', (token,))
        while True:
            chunk = reader.fetchmany(BATCH)
            if not chunk:
                break
            payload = []
            for r in chunk:
                rec = dict(zip(all_cols, r))
                isos = [iso_date(rec[k]) for k in DATE_FIELDS]
                payload.append((*[rec[k] for k in all_cols], *isos, stamp, stamp, iid))
            c.executemany(upsert, payload)
        c.execute('UPDATE ccwr_lines SET in_latest=1 WHERE last_import_id=?', (iid,))
        if rebuild:
            _slim_index(c)
        c.execute('DELETE FROM ccwr_stage WHERE token=?', (token,))
        imported = list(counts)
        stale = {cat: cnt for cat, cnt in c.execute(f'SELECT category,COUNT(*) FROM ccwr_lines WHERE in_latest=0 AND category IN ({",".join("?" for _ in imported)}) GROUP BY category', imported)}
    synced = sync_subscriptions(db, filename) if 'subscription' in counts else None
    return {'ok': True, 'import_id': iid, 'rows': n, 'counts': counts, 'not_in_latest': stale, 'subscriptions_synced': synced, 'partial': partial, 'history': hist,
            'minor_no_sku': minor}


STATUS_RANK = ['ACTIVE', 'OVERDUE', 'SIGNED', 'RENEWED', 'EXPIRED', 'CANCELLED', 'CANCELED']


def _amount(value):
    m = re.match(r'\s*(-?[\d.,]+)', str(value or ''))
    if not m:
        return None
    try:
        return float(m.group(1).replace(',', ''))
    except ValueError:
        return None


def sync_subscriptions(db, filename='CCW-R Subscriptions'):
    """v1.10.5: CCW-R Subscriptions become the base list in the Subscriptions view.

    One row per Subscription ID is written through subscriptions.save() with source 'Cisco CCW-R'.
    That function never changes Atea agents, internal status or notes; Cisco EXPIRED/CANCELLED
    still sets the lifecycle status as for the Workbench file. Line details are only added for
    subscriptions that have no line details yet (Workbench lines are richer and are kept).
    """
    import subscriptions
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        rows = [dict(r) for r in c.execute("SELECT * FROM ccwr_lines WHERE category='subscription' AND in_latest=1 AND contract_id<>'' ORDER BY contract_id, major_minor, product")]
    groups = {}
    for r in rows:
        groups.setdefault(r['contract_id'].strip(), []).append(r)
    items, lines = [], []
    for sid, rs in groups.items():
        first = lambda f: next((x[f] for x in rs if (x.get(f) or '').strip()), '')
        names = {}
        for x in rs:
            if x['end_customer_name']:
                names[x['end_customer_name']] = names.get(x['end_customer_name'], 0) + 1
        major = next((x for x in rs if (x.get('major_minor') or '').lower() == 'major'), rs[0])
        statuses = [(x['status'] or '').strip().upper() for x in rs if x['status']]
        status = min(statuses, key=lambda st: STATUS_RANK.index(st) if st in STATUS_RANK else 99) if statuses else ''
        starts = sorted(x['start_date_iso'] for x in rs if x['start_date_iso'])
        ends = sorted(x['end_date_iso'] for x in rs if x['end_date_iso'])
        renewals = sorted(x['renewal_date_iso'] for x in rs if x['renewal_date_iso'])
        amounts = [a for a in (_amount(x['monthly_cost']) for x in rs) if a is not None]
        # v1.22.0: sidste frist for ændring/opsigelse (kolonnen findes kun i rådata – ingen ny kolonne i ccwr_lines)
        deadlines = []
        for x in rs:
            try:
                v = json.loads(x.get('raw') or '{}').get('Subscription End of Change/Renew Date')
            except ValueError:
                v = None
            if iso_date(v):
                deadlines.append(iso_date(v))
        items.append({'sub_id': sid, 'customer': max(names, key=names.get) if names else '',
                      'offer': major['product'] or first('product'), 'agent': '', 'status': '', 'notice': '',
                      'renewal': renewals[-1] if renewals else '', 'end': ends[-1] if ends else '',
                      'start': starts[0] if starts else '', 'currency': first('currency'),
                      'monthly': (f'{sum(amounts):.2f}' if amounts else ''), 'po': first('po_number'),
                      'cisco_status': status, 'auto_renew_term': first('auto_renewal_term'),
                      'change_deadline': min(deadlines) if deadlines else ''})
        for x in rs:
            lines.append((sid, x))
    if not items:
        return 0
    subscriptions.setup(db)
    subscriptions.save(db, str(filename or 'CCW-R Subscriptions')[:160], {'source': 'Cisco CCW-R', 'items': items, 'lines': None})
    with sqlite3.connect(db) as c:
        have = {r[0] for r in c.execute('SELECT DISTINCT sub_id FROM sub_lines')}
        seen, payload = {}, []
        for sid, x in lines:
            if sid in have:
                continue
            base = (sid, x['product'] or '', x['major_minor'] or '')
            seen[base] = seen.get(base, 0) + 1
            payload.append((sid, f"{base[1]}|{base[2]}|{seen[base]}|ccwr", x['product'] or '', x['major_minor'] or '', x['quantity'] or '',
                            x['description'] or '', x['renewal_date_iso'] or '', x['end_date_iso'] or '', '', '', x['monthly_cost'] or '', x['currency'] or ''))
        c.executemany('INSERT OR IGNORE INTO sub_lines(sub_id,line_key,item,major_minor,quantity,description,renewal,end,unit_net_price,unit_list_price,line_monthly,line_currency) VALUES(?,?,?,?,?,?,?,?,?,?,?,?)', payload)
    return len(items)


def sync_subscriptions_once(db):
    """Run the sync after an update if CCW-R subscriptions were imported before v1.10.5."""
    try:
        with sqlite3.connect(db) as c:
            has_lines = c.execute("SELECT 1 FROM ccwr_lines WHERE category='subscription' AND in_latest=1 LIMIT 1").fetchone()
            done = c.execute("SELECT 1 FROM sub_imports WHERE source='Cisco CCW-R' LIMIT 1").fetchone()
        if has_lines and not done:
            return sync_subscriptions(db, 'CCW-R Subscriptions (fra tidligere import)')
    except sqlite3.OperationalError:
        pass
    return None


CF_EXPR = {'customer': 'end_customer_name', 'product': 'product', 'serial': 'serial', 'instance': 'instance',
           'service_level': 'service_level', 'licence_type': "COALESCE(NULLIF(product_sub_type,''),service_level)",
           'contract': 'contract_id', 'start': 'start_date_iso', 'end': 'end_date_iso', 'ldos': 'last_date_of_support_iso',
           'status': 'status', 'subtype': 'product_sub_type', 'quantity': 'quantity',
           'smart_account': 'smart_account', 'po': 'po_number', 'related_sub': 'related_sub_id'}
# #174: alle øvrige CCW-R-kolonner kan også filtreres og sorteres (datoer på den læsbare ISO-dato)
CF_EXPR.update({FIELD_KEY.get(f, f): (f + '_iso' if f in DATE_FIELDS else f) for f in FIELDS if FIELD_KEY.get(f, f) not in CF_EXPR})
CF_NUMERIC = {'quantity'}


def _register(c):
    colfilter.register(c)
    import customers as _cust
    c.create_function('CUSTNORM', 1, lambda v: _cust.normalize(v or ''), deterministic=True)
    c.create_function('CCWR_IDENT', 3, history.ident, deterministic=True)   # #208: linjens identitet som i ccwr_history (Datakontrol, kontrol 6)


def _scope_sql(args):
    """v1.15.0: limit to one koncern / selskab (set by the server from koncern.scope – never from the URL)."""
    sc = args.get('_scope')
    if not isinstance(sc, dict):
        return '', []
    parts, params = [], []
    if 'debitors' in sc:   # #295 (A2): kundekortet på Navision-debitorer – Cisco-linjerne med debitor i koncernen (eller den valgte række)
        return ("line_key IN (SELECT line_key FROM renewal_rows WHERE src='cisco' AND deb_no IN (SELECT value FROM json_each(?)))",
                [json.dumps(sorted(sc['debitors']))])
    if sc.get('ids'):
        parts.append('TRIM(COALESCE(end_customer_id,\'\')) IN (%s)' % ','.join('?' * len(sc['ids'])))
        params += list(sc['ids'])
    if sc.get('names'):
        parts.append("(TRIM(COALESCE(end_customer_id,''))='' AND CUSTNORM(end_customer_name) IN (%s))" % ','.join('?' * len(sc['names'])))
        params += list(sc['names'])
    return ('(' + ' OR '.join(parts) + ')' if parts else '0'), params


def _where(args, category, skip=None):
    # #175: "category IS NOT NULL" er altid sand, men gør det smalle indeks ccwr_slim_idx (delvist indeks) brugbart her
    where = ['category IS NOT NULL', 'category=?']
    params = [category]
    sc, sp = _scope_sql(args)
    if sc:
        where.append(sc)
        params.extend(sp)
    # #208: afgrænsning fra Datakontrol (datakontrol.restriction) – sættes kun af serveren, aldrig fra URL'en
    dk = args.get('_dk')
    if isinstance(dk, tuple) and len(dk) == 2:
        where.append('(' + dk[0] + ')')
        params.extend(dk[1])
    q = str(args.get('q', '')).strip()[:120]
    if q:
        cols = ['end_customer_name', 'end_customer_gu_name', 'product', 'description', 'serial', 'instance',
                'contract_id', 'po_number', 'smart_account', 'service_level', 'product_sub_type']
        # v1.15.1: serial/instance match ignores dashes and spaces (Meraki Q2MW-GJUN-RXLB = Q2MWGJUNRXLB).
        qn = ''.join(ch for ch in q.lower() if ch not in '- ')
        norm = [f"instr(replace(replace(lower({k}),'-',''),' ',''),?)>0" for k in ('serial', 'instance', 'parent_serial', 'parent_instance')] if len(qn) >= 4 else []
        where.append('(' + ' OR '.join([f'instr(lower({k}),?)>0' for k in cols] + norm) + ')')
        params.extend([q.lower()] * len(cols) + [qn] * len(norm))
    status = str(args.get('status', '')).strip()
    if status:
        where.append('status=?')
        params.append(status)
    level = str(args.get('level', '')).strip()
    if level:
        where.append('(service_level=? OR product_sub_type=?)')
        params.extend([level, level])
    subtype = str(args.get('subtype', '')).strip()
    if subtype:
        where.append('product_sub_type=?')
        params.append(subtype)
    today = datetime.date.today()
    expiry = str(args.get('expiry', ''))
    if expiry == 'expired':
        where.append("end_date_iso<>'' AND end_date_iso<?")
        params.append(today.isoformat())
    elif expiry in ('30', '90', '180', '365'):
        where.append('end_date_iso BETWEEN ? AND ?')
        params.extend([today.isoformat(), (today + datetime.timedelta(days=int(expiry))).isoformat()])
    ldos = str(args.get('ldos', ''))
    if ldos == 'passed':
        where.append("last_date_of_support_iso<>'' AND last_date_of_support_iso<?")
        params.append(today.isoformat())
    elif ldos in ('180', '365', '730'):
        where.append('last_date_of_support_iso BETWEEN ? AND ?')
        params.extend([today.isoformat(), (today + datetime.timedelta(days=int(ldos))).isoformat()])
    if args.get('stale') == '1':
        where.append('in_latest=0')
    elif args.get('stale') != 'all':
        where.append('in_latest=1')
    cl, pa = colfilter.sql(colfilter.parse(args.get('cf', ''), CF_EXPR), CF_EXPR, skip)
    where.extend(cl)
    params.extend(pa)
    return ' AND '.join(where), params


def column_values(db, args):
    category = args.get('category', 'service')
    if category not in CATEGORIES:
        raise ValueError('Ukendt kategori')
    col = str(args.get('col', ''))
    if col not in CF_EXPR:
        raise ValueError('Ukendt kolonne')
    clause, params = _where(args, category, skip=col)
    with sqlite3.connect(db) as c:
        _register(c)
        return colfilter.sql_values(c, 'FROM ccwr_lines WHERE ' + clause, params, CF_EXPR[col], str(args.get('search', '')).strip()[:200])


# v1.20.2: the numbers next to the list (statuses, service levels, totals ...) only change with a new Cisco or PMC import
# (or a new day), so they are computed once and remembered until then.
_STATS = {}
_STATS_LOCK = threading.Lock()


def _stamp(c):
    out = [datetime.date.today().isoformat()]
    for sql in ('SELECT MAX(id) FROM ccwr_imports', 'SELECT MAX(id) FROM pmc_imports'):
        try:
            out.append(str(c.execute(sql).fetchone()[0]))
        except sqlite3.OperationalError:
            out.append('-')
    return '|'.join(out)


def _cached(key, compute):
    with _STATS_LOCK:
        if key in _STATS:
            return _STATS[key]
    value = compute()
    with _STATS_LOCK:
        if len(_STATS) > 300:
            _STATS.clear()
        _STATS[key] = value
    return value


def search(db, args):
    category = args.get('category', 'service')
    if category not in CATEGORIES:
        raise ValueError('Ukendt kategori')
    clause, params = _where(args, category)
    today = datetime.date.today()
    try:
        offset = max(0, int(args.get('offset', '0') or 0))
    except ValueError:
        offset = 0
    cols = DISPLAY_COLS
    sort = str(args.get('sort', ''))
    order_by = 'end_date_iso, end_customer_name, product'
    if args.get('_dk_order') and isinstance(args.get('_dk'), tuple):   # #208: linjer, der hører sammen, står efter hinanden
        order_by = str(args['_dk_order'])
    if sort in CF_EXPR:
        order_by = colfilter.order(CF_EXPR[sort], str(args.get('dir', '')), sort in CF_NUMERIC) + ', end_customer_name, product'
    # #175: linjer med ens sorteringsværdier står i fast rækkefølge (før afhang den af, hvordan databasen læste dem), så en
    # linje aldrig kan stå på to sider eller mangle ved sideskift
    order_by += ', rowid'
    with sqlite3.connect(db) as c:
        c.row_factory = sqlite3.Row
        _register(c)
        stamp = f'{os.path.abspath(db)}|{_stamp(c)}'
        total, customers = _cached(('filter', stamp, clause, json.dumps(params, default=str)), lambda: tuple(c.execute(
            f'SELECT COUNT(*),COUNT(DISTINCT end_customer_id) FROM ccwr_lines WHERE {clause}', params).fetchone()))
        # #175: først de 50 linjers rowid fra det smalle indeks (filtre og sortering kræver ikke originalrækken), derefter kun
        # de 50 linjer fra tabellen – samme filter, sortering og side som før
        ids = [r[0] for r in c.execute(f'SELECT rowid FROM ccwr_lines WHERE {clause} ORDER BY {order_by} LIMIT ? OFFSET ?', params + [colfilter.page_limit(args, 50), offset])]   # #222 del 2
        got = {r['rowid']: dict(r) for r in c.execute(f'SELECT rowid,{",".join(cols)} FROM ccwr_lines WHERE rowid IN ({",".join("?" * len(ids))})', ids)} if ids else {}
        rows = [got[i] for i in ids if i in got]
        for r in rows:
            r.pop('rowid', None)
        sc, sp = _scope_sql(args)
        scw = (' AND ' + sc) if sc else ''
        cp = [category] + sp

        def side():
            level_col = 'product_sub_type' if category == 'license' else 'service_level'
            return {
                'cat_total': c.execute('SELECT COUNT(*) FROM ccwr_lines WHERE category=? AND in_latest=1' + scw, cp).fetchone()[0],
                'stale_total': c.execute('SELECT COUNT(*) FROM ccwr_lines WHERE category=? AND in_latest=0' + scw, cp).fetchone()[0],
                'statuses': [r[0] for r in c.execute("SELECT status FROM ccwr_lines WHERE category=? AND status<>''" + scw + " GROUP BY status ORDER BY COUNT(*) DESC", cp)],
                'levels': [{'value': r[0], 'count': r[1]} for r in c.execute(f"SELECT {level_col},COUNT(*) FROM ccwr_lines WHERE category=? AND in_latest=1 AND {level_col}<>''" + scw + f" GROUP BY {level_col} ORDER BY COUNT(*) DESC LIMIT 60", cp)],
                'subtypes': [{'value': r[0], 'count': r[1]} for r in c.execute("SELECT product_sub_type,COUNT(*) FROM ccwr_lines WHERE category=? AND in_latest=1 AND product_sub_type<>''" + scw + " GROUP BY product_sub_type ORDER BY product_sub_type LIMIT 400", cp)] if category == 'service' else [],
                'soon': c.execute('SELECT COUNT(*) FROM ccwr_lines WHERE category=? AND in_latest=1 AND end_date_iso BETWEEN ? AND ?' + scw,
                                  [category, today.isoformat(), (today + datetime.timedelta(days=90)).isoformat()] + sp).fetchone()[0],
                'ldos_passed': c.execute("SELECT COUNT(*) FROM ccwr_lines WHERE category=? AND in_latest=1 AND last_date_of_support_iso<>'' AND last_date_of_support_iso<?" + scw,
                                         [category, today.isoformat()] + sp).fetchone()[0],
            }
        st = _cached(('side', stamp, category, scw, json.dumps(sp, default=str)), side)
        cat_total, stale_total, statuses, levels, subtypes = st['cat_total'], st['stale_total'], st['statuses'], st['levels'], st['subtypes']
        soon, ldos_passed = st['soon'], st['ldos_passed']
    if args.get('_gpl') is True and category == 'service' and rows:   # #347 (K4, K7): listepris kun med Se på Fornyelsesoverblik
        import gpl
        with sqlite3.connect(db) as cg:
            gpl.annotate_ccwr(cg, rows, category)
    raw_cols, raw_done = raw_state(db, category)   # samme opslag: listen og "færdig" passer altid sammen
    for r in rows:
        display(r)
    return {'rows': rows, 'total': total, 'offset': offset, 'category': category,
            'stats': {'lines': cat_total, 'not_in_latest': stale_total, 'expiring_90': soon, 'ldos_passed': ldos_passed,
                      'customers': customers, 'scoped': bool(sc)},
            'statuses': statuses, 'levels': levels, 'subtypes': subtypes, 'raw_cols': raw_cols,
            'raw_pending': not raw_done}   # #175 (review AFL-179-5): listen er ikke færdig – siden henter igen


_KNOWN = set(FIELDS.values())
DISPLAY_COLS = ['line_key', 'category', *COLS, 'in_latest', 'last_seen', 'end_date_iso', 'last_date_of_support_iso', 'raw']


def display(r):
    """En linje, som Cisco-visningen viser den (r = felterne i DISPLAY_COLS): Excel-tal i datofelter som læsbar dato og x = de
    Cisco-kolonner, der ikke har eget felt (#174). Ændrer og returnerer r. Samme regel bruges af tests/ccwr_speed_test.py."""
    for f in DATE_FIELDS:
        v = str(r.get(f) or '').strip()
        if re.fullmatch(r'\d+(\.\d+)?', v):  # Excel serial date -> readable date
            iso = iso_date(v)
            if iso:
                r[f] = iso[8:10] + '-' + iso[5:7] + '-' + iso[:4]
    r['x'] = _extra(r.pop('raw', None))   # #174: kun de Cisco-kolonner, der ikke har eget felt
    return r


def _extra(raw):
    """#174: {Cisco-overskrift: værdi} for de kolonner i originalrækken, der ikke har eget databasefelt."""
    try:
        d = json.loads(raw or '{}')
    except ValueError:
        return {}
    return {h: v for h, v in d.items() if isinstance(h, str) and h.strip() and h not in _KNOWN} if isinstance(d, dict) else {}


def _raw_headings(c, category):
    """#174: overskrifterne i originalrækkerne (raw), som ikke har eget felt, sorteret A–Å. raw gemmer kun udfyldte celler, så
    alle linjer i kategorien gennemgås (en kolonne, der er tom i hele filen, kendes ikke)."""
    try:
        keys = {r[0] for r in c.execute('SELECT DISTINCT j.key FROM ccwr_lines, json_each(ccwr_lines.raw) j '
                                         "WHERE ccwr_lines.category=? AND json_valid(ccwr_lines.raw)", (category,))}
    except sqlite3.OperationalError:
        return []
    return sorted((h for h in keys if isinstance(h, str) and h.strip() and h not in _KNOWN), key=str.casefold)


_RAW = {}
_RAW_LOCK = threading.Lock()   # beskytter _RAW og _RAW_BUSY (holdes kun kort)
_RAW_CALC = threading.Lock()   # én gennemgang ad gangen
_RAW_BUSY = set()


def _raw_key(db, category):
    with sqlite3.connect(db) as c:
        try:
            last = c.execute('SELECT MAX(id) FROM ccwr_imports').fetchone()[0]
        except sqlite3.OperationalError:
            last = None
    return (os.path.abspath(db), last, category)


def _raw_calc(db, category, key):
    with _RAW_CALC:
        with _RAW_LOCK:
            if key in _RAW:
                _RAW_BUSY.discard(key)
                return
        with sqlite3.connect(db) as c:
            heads = _raw_headings(c, category)
        with _RAW_LOCK:
            if len(_RAW) > 30:
                _RAW.clear()
            _RAW[key] = heads
            _RAW_BUSY.discard(key)


def raw_state(db, category):
    """#175 (review AFL-179-7): listen over ekstra kolonner og om den er færdig – taget i samme opslag under samme lås, så de altid
    passer sammen. Er den ikke færdig, startes beregningen i baggrunden, og listen er den hidtidige for databasen (ellers ingen)."""
    if category not in CATEGORIES:
        raise ValueError('Ukendt kategori')
    key = _raw_key(db, category)
    with _RAW_LOCK:
        if key in _RAW:
            return list(_RAW[key]), True
        if key not in _RAW_BUSY:
            _RAW_BUSY.add(key)
            threading.Thread(target=_raw_calc, args=(db, category, key), daemon=True).start()
        prev = [v for k, v in _RAW.items() if k[0] == key[0] and k[2] == category]
        return (list(prev[-1]) if prev else []), False


def raw_headings(db, category, wait=True):
    """Huskes pr. database og seneste CCW-R-import (ændres kun ved import). Varmes op ved programstart og efter hver CCW-R-import
    (app.py). #175: med wait=False (Cisco-visningerne) venter visningen aldrig på gennemgangen (ca. 12 sek. ved 800.000 linjer):
    findes listen ikke endnu, startes den i baggrunden, og visningen får den hidtidige liste for databasen (ellers ingen). Når
    listen er klar, bygger visningen tabellen igen med søgning, filtre og sortering bevaret (#176)."""
    if not wait:
        return raw_state(db, category)[0]
    if category not in CATEGORIES:
        raise ValueError('Ukendt kategori')
    key = _raw_key(db, category)
    with _RAW_LOCK:
        if key in _RAW:
            return list(_RAW[key])
    _raw_calc(db, category, key)
    with _RAW_LOCK:
        return list(_RAW.get(key, []))


def raw_ready(db, category):
    """#175: er listen over ekstra kolonner beregnet for databasens seneste CCW-R-import?"""
    key = _raw_key(db, category)
    with _RAW_LOCK:
        return key in _RAW


def view_cols(db, category):
    """#174: alle kolonnenøgler, der kan gemmes for visningen: de faste (VIEW_COLS) + 'raw:<overskrift>'."""
    return VIEW_COLS[category] + tuple(RAW_PREFIX + h for h in raw_headings(db, category))


def sources(db):
    """Last import per data source for 'Sidst opdateret'."""
    out = []
    today = datetime.date.today()

    def add(name, stamp, detail):
        age = None
        if stamp:
            try:
                age = (today - datetime.date.fromisoformat(stamp[:10])).days
            except ValueError:
                pass
        out.append({'source': name, 'imported': stamp or '', 'age_days': age, 'detail': detail,
                    'stale': age is None or age > 8})

    with sqlite3.connect(db) as c:
        for cat in ('service', 'license', 'subscription'):
            # #260 (krav 5, designspec afsnit 4): alle filer, de nuværende linjer kommer fra (fx Active + Signed_Overdue) – antal og
            # slutdatoer pr. fil. "Sidst opdateret" = den nyeste fil; alderen følger den ældste (8-dagesreglen gælder pr. fil).
            files = [{'import_id': iid, 'filename': fn or '', 'imported': imp or '', 'lines': n, 'min': lo or '', 'max': hi or ''}
                     for iid, fn, imp, n, lo, hi in c.execute(
                         "SELECT l.last_import_id,i.filename,i.imported,COUNT(*),MIN(NULLIF(l.end_date_iso,'')),MAX(NULLIF(l.end_date_iso,'')) "
                         'FROM ccwr_lines l LEFT JOIN ccwr_imports i ON i.id=l.last_import_id WHERE l.category=? AND l.in_latest=1 '
                         'GROUP BY l.last_import_id ORDER BY l.last_import_id DESC', (cat,))]
            n = sum(f['lines'] for f in files)
            if files:
                newest = max(f['imported'] for f in files)
                oldest = min(f['imported'] for f in files)
                add('CCW-R · ' + LABELS[cat], newest, f'{n} linjer fra {len(files)} fil{"er" if len(files) != 1 else ""}')
                if oldest and oldest != newest:
                    try:
                        age = (today - datetime.date.fromisoformat(oldest[:10])).days
                        out[-1].update(age_days=age, stale=age > 8)
                    except ValueError:
                        pass
            else:
                row = c.execute("SELECT imported,filename FROM ccwr_imports WHERE counts LIKE ? ORDER BY id DESC LIMIT 1", (f'%"{cat}"%',)).fetchone()
                add('CCW-R · ' + LABELS[cat], row[0] if row else '', f'{n} linjer' + (f' · {row[1]}' if row else ''))
            out[-1].update(files=files, lines=n, category=cat)
            if cat in COVER_CATS and files:
                earliest = min((f['min'] for f in files if f['min']), default='')
                out[-1]['coverage'] = {'ok': cover_ok(earliest), 'earliest': earliest}
        try:
            for label, sources in (('Workbench (Cisco subscriptions)', ('Cisco Line Level', 'Cisco Line Level CSV', 'Cisco Header CSV')),
                                   ('Internt Subscriptions-ark', ('Atea Header',))):
                row = c.execute(f'SELECT imported,filename FROM sub_imports WHERE source IN ({",".join("?" for _ in sources)}) ORDER BY id DESC LIMIT 1', sources).fetchone()
                add(label, row[0] if row else '', row[1] if row else 'Ikke importeret (eller importeret før v1.10.0)')
        except sqlite3.OperationalError:
            pass
        try:
            row = c.execute('SELECT imported,filename,row_count FROM pmc_imports ORDER BY id DESC LIMIT 1').fetchone()
            add('PMC / Renewal-ark', row[0] if row else '', f'{row[2]} linjer · {row[1]}' if row else 'Ikke importeret')
        except sqlite3.OperationalError:
            pass
        try:   # #66: QS-filen vises for sig – den erstatter ikke PMC-arket
            row = c.execute('SELECT imported,filename,row_count FROM qs_imports ORDER BY id DESC LIMIT 1').fetchone()
            add('QS-fil (Cisco + Navision)', row[0] if row else '', f'{row[2]} linjer · {row[1]}' if row else 'Ikke importeret')
        except sqlite3.OperationalError:
            pass
    return {'sources': out, 'warning_days': 8}
