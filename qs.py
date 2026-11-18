"""QS-import (#66) – den QS-berigede Excel-fil (Cisco/FYRR-data suppleret med Navision-data).

Kilde og afgrænsning (ejerens beslutninger 22-10-2026):
* Filen lægges i det eksisterende PMC-felt og genkendes på indholdet (faner og overskrifter) – ikke på filnavnet.
* QS har sit EGET lager (qs_imports, qs_lines, qs_field_log). En QS-import rører aldrig PMC-snapshottet (pmc_rows),
  status, kommentarer, tilbud, kurve, bookinglåse, fravalg eller historik.
* Forhåndsvisning før skrivning. Bekræftelsen kontrolleres med en kontrolnøgle inde i skrivelåsen, så en forældet
  forhåndsvisning aldrig skriver. Alt skrives i én transaktion sammen med hændelsen i aktivitetsloggen.
* En tom QS-celle sletter aldrig en gemt værdi. QS-linjer slettes aldrig (heller ikke, når de mangler i en ny fil).
* Kildeprioritet: QS må opdatere en sikkert matchet linjes serviceansvarlige og KAM. Tilbudsnr. gemmes kun som
  QS-reference (med historik) og giver aldrig status, I gang, booking eller bookinglås. Servicetilstand: PMC-arket
  vinder i testfasen; uenighed vises som konflikt med begge værdier og importdatoer.
* Match aldrig på kundenavn. Instansnummer (ellers serienummer + produkt) skal være entydigt, og QS-slutdatoen skal
  høre til Ciscos nuværende fornyelse (højst NEW_PERIOD_DAYS fra hinanden). Alt andet vises som "Kun i QS – ikke
  afstemt" eller "Kræver afklaring" og tæller ikke med i mål, prognoser eller bookingomsætning.
"""
import collections
import datetime
import decimal
import hashlib
import io
import json
import pathlib
import posixpath
import re
import sqlite3
import threading
import uuid
import xml.etree.ElementTree as ET
import zipfile

import activity
import colfilter
import kundekort   # #295: debitorerne registreres ved import (ingen beslutninger)
import history
import level_link   # #257: kobling på instans + serviceniveau (+ slutdato)
import navstate
import blanks   # #252: tommarkører ("-", "--", "–", "N/A") = tomt felt
import periods
import pmc

# Overskrifterne er verificeret 22-10-2026 mod overskriftsrækken (række 1) i en QS-fil fra ejeren. Filen indeholdt
# kun overskrifter – ingen datarækker. Rækkefølgen er filens (A..AC). Navnene er de samme som i PMC-arkets fane Data;
# PMC-arket har desuden teamets egne kolonner "Kommentar" og "Status på kunden", som QS-filen IKKE har.
HEADERS = collections.OrderedDict([
    ('source_table', 'TableName'),
    ('site_global', '[D Install-Site Global Name]'),
    ('site', 'D Install-Site Name'),
    ('architecture', 'Architecture'),
    ('selection', 'Servicetilstand'),
    ('product', '[D Item Name]'),
    ('serial', 'SerieNummer'),
    ('instance', 'InstansId'),
    ('service', 'D Service Level'),
    ('eos_date', '[D End of Support Date]'),
    ('begin_date', '[D Item Begin Date]'),
    ('d_item_end', '[D Item End Date]'),
    ('n_item_end', '[N Item End Date]'),
    ('exp_month', 'Expiration Month'),
    ('quantity', 'Quantity'),
    ('adj_opportunity', '[Adjusted Opportunity]'),
    ('include_calcs', '[Adjusted Include in Calcs]'),
    ('renewal_status', '[Adjusted Renewal Status]'),
    ('otrr_status', 'OTRR Renewed Status'),
    ('otrr_adjusted', 'OTRR Adjusted Renewed'),
    ('lookup_customer', 'Look-Up Customer Name'),
    ('debitor_name', 'Debitor Navn'),
    # #185 (v1.44.0): nyere QS-filer har også debitornummeret. Gemmes kun som særskilt QS-kildefelt pr. linje – bruges
    # aldrig til match eller kundekobling, og det er ikke et krævet felt (gamle filer uden kolonnen læses som før).
    ('debitor_no', 'Debitor Nummer'),
    # #295 (krav 2–4, 11, 24): Navisions koncernrelation og Spærret på QS-linjen. Ikke krævet – uden kolonnerne virker
    # kundekortet blot uden Navision-forslag. Registreres pr. debitor i kundekort.kk_debitors (kun oplysning og forslag).
    ('koncern_rel', 'KoncernRelation'),
    ('blocked', 'Spærret'),
    ('owner', 'Service Ansvarlig'),
    ('kam', 'KAM'),
    ('offer', 'Tilbuds nr.'),
    ('qs_status', 'Status'),
    ('description', 'Beskrivelse'),
    ('contract_expiry', 'ContractExpirationDate'),
    ('cancelled', 'Line Cancelled'),
    # #295 afsnit B (B1, krav 13 og 15, reserveløsningen i issuet): Navisions hovedkontrakt for linjen. Ikke krævet – uden
    # kolonnerne virker alt som før (krav 24). Datoerne er IKKE i DATE_FIELDS: en ulæselig hovedkontraktdato gør aldrig
    # QS-linjen ugyldig; den bruges blot ikke (hovedkontrakt.py). Kontraktnr. og Faktureres til gemmes som tekst.
    ('main_no', 'SP_MainContractNo'),
    ('main_billto', 'SP_MainContractBilltoCustomerNo'),
    ('main_start', 'SP_MainContractStartingDate'),
    ('main_expiry', 'SP_MainContractExpirationDate'),
    ('main_status', 'SP_MainContractChangeStatus'),
])
FIELDS = list(HEADERS)
# #295 (v1.59.3): Navision-holdets QS-fil kalder de to kolonner SP_KoncernRelation og SP_Spærret (ejerens fil 12-11-2026).
# Begge navne genkendes; står begge i filen, bruges navnet i HEADERS. Kun disse to felter har et andet navn.
ALT_HEADERS = {'koncern_rel': ('SP_KoncernRelation',), 'blocked': ('SP_Spærret',)}


def header_names(k):
    """Feltets navne i filen: navnet i HEADERS først, derefter et andet navn (ALT_HEADERS)."""
    return (HEADERS[k],) + ALT_HEADERS.get(k, ())
# Kendetegn for en QS-fane: disse overskrifter skal alle findes i række 1 …
REQUIRED = ('selection', 'product', 'serial', 'instance', 'd_item_end', 'owner', 'kam', 'offer')
# … og ingen af PMC-arkets egne kolonner må findes (så er det et PMC-ark, som læses som i dag).
PMC_ONLY = ('Kommentar', 'Status på kunden')
DATE_FIELDS = ('eos_date', 'begin_date', 'd_item_end', 'n_item_end', 'contract_expiry')
# #295 B1: hovedkontraktens felter. De afgør aldrig, om rækker i filen er en gentagelse, en opdeling eller en konflikt (`_judge`);
# er de forskellige inden for en gruppe, får den gemte linje en tom værdi (overskriver intet). Første gang en gemt linje får
# feltet (linjens seneste import havde ikke kolonnen), tæller det ikke som "ændret" i forhåndsvisningen (`_plan`).
MAIN_FIELDS = ('main_no', 'main_billto', 'main_start', 'main_expiry', 'main_status')
MAIN_DATES = ('main_start', 'main_expiry')
# Felter, hvor en ændring vises som en virkning i forhåndsvisningen
EFFECT_FIELDS = ('owner', 'kam', 'offer', 'selection')
LABELS = {'owner': 'Serviceansvarlig', 'kam': 'KAM', 'offer': 'QS-tilbudsnr.', 'selection': 'Servicetilstand',
          'adj_opportunity': 'Adjusted Opportunity (USD)'}
STATE_LABELS = {
    'matched': 'Sikkert matchet',
    'unmatched': 'Kun i QS – ikke afstemt',
    'ambiguous': 'Kræver afklaring: flere mulige Cisco-linjer',
    'ids_conflict': 'Kræver afklaring: modstridende instans-/serienummer',
    'period_other': 'Kræver afklaring: anden fornyelsesperiode end Ciscos',
    'period_unknown': 'Kræver afklaring: slutdato mangler',
    'invalid': 'Fejl i linjen',
}
REVIEW_STATES = ('ambiguous', 'ids_conflict', 'period_other', 'period_unknown', 'invalid')
MAX_BYTES = 35_000_000
MAX_ROWS = 300_000
STAGE_HOURS = 2
EXAMPLES = 25
COUNT_KEYS = ('rows', 'new', 'changed', 'unchanged', 'matched', 'unmatched', 'ambiguous', 'ids_conflict', 'period_other', 'period_unknown',
              'invalid', 'duplicate_rows', 'duplicate_same', 'owner_changes', 'kam_changes', 'offer_changes', 'selection_conflicts',
              'selection_qs_optout', 'not_in_file',
              # #253/#254: rækker og grupper for de tre slags grupper (R2). duplicate_rows (= rækker i konflikt) og
              # duplicate_same (= de ekstra rækker i ens gentagelser) beregnes som før, men vises ikke længere.
              'single_rows', 'same_rows', 'same_groups', 'split_rows', 'split_groups', 'conflict_rows', 'conflict_groups',
              # #253 tilbudsalternativer (v1.63.0, T1): rækker og grupper af den fjerde slags
              'offers_rows', 'offers_groups')
# #253 (R2.2, designspec 6.4): de ENESTE felter, der må være forskellige i en Architecture-opdeling. Listen står kun her.
# Besvarer ejeren senere spørgsmålet om flere felter (fx Look-Up Customer Name), tilføjes de her – så flytter grupper
# mellem "Architecture-opdeling" og "Konflikt", og intet andet ændres.
# v1.55.2 (ejerens beslutning 08-11-2026, #253 issuecomment-6726429722): samme Architecture må stå flere gange, og
# OTRR Adjusted Renewed må være forskellig. OTRR lægges IKKE sammen – den står kun på delrækkerne (SPLIT_KEEP).
SPLIT_VARY = ('architecture', 'quantity', 'adj_opportunity', 'otrr_adjusted')
# … og de felter, der lægges sammen på den samlede linje (R2.2/R3). Andre beløbsfelter summeres ikke.
SPLIT_SUM = ('quantity', 'adj_opportunity')
# … og de felter, der kun står på delrækkerne: den samlede linje får en tom værdi (en tom værdi overskriver intet gemt).
SPLIT_KEEP = ('architecture', 'otrr_adjusted')
# Felterne pr. delrække (gemmes i qs_line_parts og vises i QS-listen).
PART_FIELDS = ('row_number', 'architecture', 'quantity', 'adj_opportunity', 'otrr_adjusted', 'source_table')
# #253 tilbudsalternativer (v1.63.0, ejerens beslutning B1 og B3 17-11-2026, T1–T8): de ENESTE felter, der må være forskellige
# mellem tilbudsalternativer på samme enhed + [D Item End Date]. Listen står kun her. Felterne lægges IKKE i SPLIT_VARY:
# alternativer lægges aldrig sammen, og intet alternativ vælges – linjen får tomme tilbudsfelter (T5).
OFFER_VARY = ('offer', 'description', 'qs_status')
# … og de ekstra felter pr. delrække i en gruppe med tilbudsalternativer (T6). alt_no = alternativets nummer (1, 2, … i filens
# rækkefølge efter første række – ikke en prioritet). En delrække i en Architecture-opdeling uden alternativer har alt_no tom.
OFFER_PART_FIELDS = ('alt_no',) + OFFER_VARY
GROUP_KINDS = ('same', 'split', 'offers', 'conflict')
GROUP_ROWS = 20   # rækker pr. gruppekort i svaret, før "Vis alle N rækker" (designspec 5.9) – svaret har altid alle rækker

NS = pmc.NS


class Stale(ValueError):
    """Data er ændret siden forhåndsvisningen – bekræftelsen afvises (intet skrives)."""


STALE_MSG = ('Data er ændret, siden forhåndsvisningen blev lavet (fx en ny CCW-R-, PMC- eller QS-import). Intet er gemt. '
             'Indlæs QS-filen igen for at få en ny forhåndsvisning.')
# Review AFL-268-5 (P2): beregningsmarkør i den gemte forhåndsvisning. Bekræftelse og "Vis 25 grupper mere" bruger kun en
# forhåndsvisning, der er regnet med PRÆCIS de samme regler (grupper, sum, Excel-rest kun for talceller via `_xnum`).
# En forhåndsvisning uden markøren eller med en anden markør (lavet af en ældre udgave af programmet) afvises – intet gemmes.
# Tæl CALC op, hver gang en regel ændres, der kan give andre tal i forhåndsvisningen end ved Gem.
CALC = 'qs-groups-10'   # #253 v1.63.0: tilbudsalternativer (fjerde slags gruppe, T8); #295 B1: hovedkontraktens felter (ny linjegruppering ved forskellig hovedkontrakt, første udfyldning tæller ikke som ændret); v1.59.3: SP_KoncernRelation/SP_Spærret genkendes og "Nej" = ikke spærret (andre kundetal); #295: forhåndsvisningens kundetal (debitorer, nye, forslag, linjer der skifter debitor) og de nye kolonner; #257: QS-match på instans + serviceniveau (+ slutdato) kan give andre tal; v1.55.2: samme Architecture flere gange og forskellig OTRR = opdeling; #259: forhåndsvisningen tæller nye visningsnavne (Look-Up Customer Name); -4: alle filens rækker (AFL-277-6)
OLD_CALC_MSG = ('Forhåndsvisningen er lavet med en ældre udgave af programmet og kan derfor give andre tal end dem, der blev vist. '
                'Intet er gemt. Indlæs QS-filen igen for at få en ny forhåndsvisning.')


def _norm(v):
    return history._norm(v)


def _hn(h):
    return pmc.normalized(h)


def setup(c_or_db):
    if isinstance(c_or_db, sqlite3.Connection):
        _setup(c_or_db)
        return
    with sqlite3.connect(c_or_db) as c:
        _setup(c)


def _setup(c):
    activity.setup(c)
    cols = ', '.join(f'{f} TEXT' for f in FIELDS)
    c.execute('CREATE TABLE IF NOT EXISTS qs_imports (id INTEGER PRIMARY KEY, filename TEXT, sha256 TEXT, imported TEXT, actor TEXT, '
              'sheet TEXT, row_count INTEGER, counts TEXT, columns TEXT)')
    # Én række pr. QS-linje (instans/serie+produkt og fornyelse). Felterne er de seneste IKKE-tomme værdier fra QS.
    c.execute(f'CREATE TABLE IF NOT EXISTS qs_lines (id INTEGER PRIMARY KEY, uid TEXT UNIQUE, ident TEXT, end_iso TEXT, {cols}, '
              'row_number INTEGER, first_import INTEGER, last_import INTEGER, match_state TEXT, match_ident TEXT, match_note TEXT)')
    # #185: en database fra før et nyt QS-felt får kolonnen tilføjet (kun tilføjelse – intet slettes eller omskrives;
    # eksisterende linjer får en tom værdi, indtil en QS-fil med feltet importeres).
    have = {r[1] for r in c.execute('PRAGMA table_info(qs_lines)')}
    for f in FIELDS:
        if f not in have:
            c.execute(f'ALTER TABLE qs_lines ADD COLUMN {f} TEXT')
    c.execute('CREATE INDEX IF NOT EXISTS qs_lines_ident ON qs_lines(ident)')
    # Feltændringer mellem importer – kan kun tilføjes til (fx tidligere QS-tilbudsnumre kan spores)
    c.execute('CREATE TABLE IF NOT EXISTS qs_field_log (id INTEGER PRIMARY KEY, line_id INTEGER, import_id INTEGER, field TEXT, '
              'old TEXT, new TEXT, changed TEXT)')
    c.execute('CREATE INDEX IF NOT EXISTS qs_field_log_line ON qs_field_log(line_id)')
    c.execute('CREATE TABLE IF NOT EXISTS qs_stage (token TEXT PRIMARY KEY, created TEXT, actor TEXT, filename TEXT, sha256 TEXT, '
              'sheet TEXT, fp TEXT, payload TEXT)')
    # #253 (R4): delrækkerne i en Architecture-opdeling gemmes uændret pr. import, koblet til den samlede QS-linje.
    # Kun tilføjelse – summen på linjen regnes altid af delrækkerne i den NYESTE fil (R5), aldrig oven i en tidligere import.
    c.execute('CREATE TABLE IF NOT EXISTS qs_line_parts (id INTEGER PRIMARY KEY, line_id INTEGER, import_id INTEGER, row_number INTEGER, '
              'architecture TEXT, quantity TEXT, adj_opportunity TEXT, source_table TEXT)')
    # v1.55.2: delrækkens OTRR Adjusted Renewed (lægges ikke sammen). Kun tilføjelse – ældre delrækker får en tom værdi.
    have = {r[1] for r in c.execute('PRAGMA table_info(qs_line_parts)')}
    if 'otrr_adjusted' not in have:
        c.execute('ALTER TABLE qs_line_parts ADD COLUMN otrr_adjusted TEXT')
    # #253 v1.63.0 (T6): alternativnummer og tilbudsfelterne pr. delrække. Kun tilføjelse – ældre delrækker får tomme værdier.
    for f in OFFER_PART_FIELDS:
        if f not in have:
            c.execute(f'ALTER TABLE qs_line_parts ADD COLUMN {f} TEXT')
    c.execute('CREATE INDEX IF NOT EXISTS qs_line_parts_line ON qs_line_parts(line_id, import_id)')
    c.execute("CREATE TRIGGER IF NOT EXISTS qs_line_parts_no_delete BEFORE DELETE ON qs_line_parts BEGIN SELECT RAISE(ABORT,'QS-delrækker kan ikke slettes'); END")
    c.execute("CREATE TRIGGER IF NOT EXISTS qs_line_parts_no_update BEFORE UPDATE ON qs_line_parts BEGIN SELECT RAISE(ABORT,'QS-delrækker kan ikke ændres'); END")
    c.execute("CREATE TRIGGER IF NOT EXISTS qs_lines_no_delete BEFORE DELETE ON qs_lines BEGIN SELECT RAISE(ABORT,'QS-linjer kan ikke slettes'); END")
    c.execute("CREATE TRIGGER IF NOT EXISTS qs_imports_no_delete BEFORE DELETE ON qs_imports BEGIN SELECT RAISE(ABORT,'QS-importer kan ikke slettes'); END")
    c.execute("CREATE TRIGGER IF NOT EXISTS qs_field_log_no_delete BEFORE DELETE ON qs_field_log BEGIN SELECT RAISE(ABORT,'QS-historik kan ikke slettes'); END")
    c.execute("CREATE TRIGGER IF NOT EXISTS qs_field_log_no_update BEFORE UPDATE ON qs_field_log BEGIN SELECT RAISE(ABORT,'QS-historik kan ikke ændres'); END")


# ---------------------------------------------------------------- læsning af Excel-filen

def _workbook(z):
    names = z.namelist()
    if len(names) > 500:
        raise ValueError('For mange filer i Excel-arkivet')
    ss = []
    if 'xl/sharedStrings.xml' in names:
        ss = [''.join(x.itertext()) for x in ET.fromstring(z.read('xl/sharedStrings.xml'))]
    wb = ET.fromstring(z.read('xl/workbook.xml'))
    rels = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
    targets = {r.get('Id'): r.get('Target') for r in rels}
    sheets = []
    for s in wb.findall('.//m:sheet', NS):
        t = targets.get(s.get('{%s}id' % NS['r'])) or ''
        path = t.lstrip('/') if t.startswith('/') else posixpath.normpath('xl/' + t)
        sheets.append({'name': s.get('name') or '', 'state': s.get('state') or 'visible', 'path': path if path in names else ''})
    return ss, sheets


class _XNum(str):
    """Tekst fra en numerisk Excel-celle (ingen t-attribut eller t="n"). Kun en markør i `_rows`/`parse`:
    `str()` giver almindelig tekst, så værdien gemmes uændret."""


def _rows(z, path, ss):
    """(rækkenummer, {kolonne: tekst}) for hver række i fanen – læses løbende (store filer).
    En værdi fra en numerisk celle er `_XNum` (så Excel-rest-afrundingen kun rammer rigtige tal, P2-1 AFL-268-4)."""
    with z.open(path) as fh:
        for _, el in ET.iterparse(fh, events=('end',)):
            if not el.tag.endswith('}row'):
                continue
            cells = {}
            for cell in el.findall('m:c', NS):
                m = re.match(r'[A-Z]+', cell.get('r', ''))
                if m:
                    v = pmc.cell_value(cell, ss)
                    cells[m.group()] = _XNum(v) if cell.get('t', 'n') == 'n' and v else v
            yield int(el.get('r', '0')), cells
            el.clear()


def _header(z, path, ss):
    for rowno, cells in _rows(z, path, ss):
        return cells if rowno == 1 else {}
    return {}


def _kind_of(headers):
    hs = {_hn(v) for v in headers.values() if str(v or '').strip()}
    if any(_hn(x) in hs for x in PMC_ONLY):
        return 'pmc'
    if all(_hn(HEADERS[k]) in hs for k in REQUIRED):
        return 'qs'
    return ''


def detect(blob):
    """Hvilken slags fil er det? {'kind': 'qs', 'sheet': navn} eller {'kind': 'pmc'}.
    PMC = fanen Data med PMC-arkets egne kolonner (Kommentar / Status på kunden) – læses som i dag (pmc.import_pmc).
    QS  = præcis én fane (også skjult) med QS-overskrifterne i række 1 og UDEN PMC-arkets egne kolonner.
    Alt andet sendes uændret videre til PMC-importen, som giver sine egne fejlbeskeder."""
    if len(blob) > MAX_BYTES:
        raise ValueError('Filen er for stor (maks. 35 MB)')
    try:
        z = zipfile.ZipFile(io.BytesIO(blob))
    except zipfile.BadZipFile:
        raise ValueError('Filen kan ikke læses som en Excel-fil (.xlsx)')
    with z:
        ss, sheets = _workbook(z)
        kinds = []
        for s in sheets:
            if s['path']:
                kinds.append((s, _kind_of(_header(z, s['path'], ss))))
    if any(k == 'pmc' and _hn(s['name']) == 'data' for s, k in kinds):
        return {'kind': 'pmc'}
    qs = [s for s, k in kinds if k == 'qs']
    if len(qs) > 1:
        raise ValueError('Filen har flere faner med QS-overskrifter (' + ', '.join(s['name'] for s in qs) +
                         '). Gem en fil med kun én QS-fane. Intet er gemt.')
    if qs:
        return {'kind': 'qs', 'sheet': qs[0]['name']}
    return {'kind': 'pmc'}


def iso(value):
    """Excel-dato (tal) eller tekst -> 'YYYY-MM-DD'; tom -> ''; ugyldig -> None."""
    v = str(blanks.clean(str(value or '').strip()) or '')   # #252: en tommarkør er en manglende dato (ikke en ugyldig)
    if not v:
        return ''
    x = pmc.iso_date(v)[:10]
    return x if periods._d(x) else None


def _check(x):
    """Datokontrol, slutdato og fejl for én QS-linje (bruges af parse og ved bekræftelse af en gemt forhåndsvisning)."""
    errs = []
    for f in DATE_FIELDS:
        if iso(x[f]) is None:
            errs.append(f'Ugyldig dato i {HEADERS[f]}')
    x['end_iso'] = iso(x['d_item_end']) or ''
    if not (x['instance'] or x['serial']):
        errs.append('Hverken InstansId eller SerieNummer')
    x['errors'] = errs
    return x


def _clean(d):
    """#252: en gemt QS-linje fra før reglen kan have "-"/"N/A" – de læses som tomme felter (intet omskrives)."""
    return blanks.clean_dict(d, skip=('id', 'uid', 'ident', 'end_iso', 'last_import', 'first_import', 'row_number', 'match_note'))


def parse(blob, sheet=None):
    """Læs QS-fanen. Returnerer (records, meta). Hver record har alle FIELDS (tekst som i filen), row_number,
    end_iso og errors (liste med fejl i linjen, fx ugyldig dato)."""
    if len(blob) > MAX_BYTES:
        raise ValueError('QS-filen er for stor (maks. 35 MB)')
    with zipfile.ZipFile(io.BytesIO(blob)) as z:
        ss, sheets = _workbook(z)
        cand = [s for s in sheets if s['path'] and (sheet is None or s['name'] == sheet)]
        if not cand:
            raise ValueError('QS-fanen blev ikke fundet i filen')
        s = cand[0]
        records, mapping, headers = [], {}, {}
        for rowno, cells in _rows(z, s['path'], ss):
            if rowno == 1:
                headers = cells
                by_h = {_hn(h): col for col, h in cells.items() if str(h or '').strip()}
                for k in FIELDS:
                    h = next((h for h in header_names(k) if _hn(h) in by_h), None)
                    if h is not None:
                        mapping[k] = by_h[_hn(h)]
                missing = [HEADERS[k] for k in REQUIRED if k not in mapping]
                if missing:
                    raise ValueError('QS-fanen mangler forventede kolonner: ' + ', '.join(missing))
                continue
            if rowno < 1 or not cells:
                continue
            # #252: en tommarkør er en tom celle – i alle felter (så sletter den heller aldrig en gemt værdi)
            x = {k: blanks.clean(str(cells.get(col, '') or '').strip()) for k, col in mapping.items()}
            for k in FIELDS:
                x.setdefault(k, '')
            if not any(x[k] for k in ('product', 'serial', 'instance')):
                continue
            # Felter, der lægges sammen, og som kom fra en numerisk celle: kun dér afrundes en Excel-rest (`_rec_num`).
            # Tal gemt som tekst beholder alle cifre. Listen følger med i den gemte forhåndsvisning (JSON).
            x['_xnum'] = [k for k in SPLIT_SUM if k in mapping and isinstance(cells.get(mapping[k]), _XNum) and x[k]]
            x['row_number'] = rowno
            records.append(_check(x))
            if len(records) > MAX_ROWS:
                raise ValueError(f'QS-filen har flere end {MAX_ROWS:,} linjer'.replace(',', '.'))
    if not records:
        raise ValueError('QS-filen indeholder ingen datalinjer (kun overskrifter). Intet er gemt.')
    known = {_hn(h) for k in FIELDS for h in header_names(k)}
    extra = [h for h in headers.values() if str(h or '').strip() and _hn(h) not in known]
    absent = [HEADERS[k] for k in FIELDS if k not in mapping]
    return records, {'sheet': s['name'], 'sheet_state': s['state'], 'rows': len(records), 'columns': list(headers.values()),
                     'extra_columns': extra, 'missing_columns': absent}


# ---------------------------------------------------------------- match mod Ciscos data i Fornyelsesoverblikket

def ident_of(rec):
    return history.ident(rec.get('instance'), rec.get('serial'), rec.get('product'))


class Index:
    """Opslag over Ciscos linjer i Fornyelsesoverblikket (src='cisco'). rows: dicts med ident, instance, serial,
    product, end_iso."""

    def __init__(self, rows):
        self.inst, self.sp, self.ser = collections.defaultdict(list), collections.defaultdict(list), collections.defaultdict(list)
        for r in rows:
            x = {'ident': r['ident'], 'i': _norm(r.get('instance')), 's': _norm(r.get('serial')),
                 'p': _norm(r.get('product')), 'end': str(r.get('end_iso') or '')[:10],
                 'lvl': r.get('service_level') or '',   # #257: serviceniveau til koblingen på instans + serviceniveau
                 # #257: matchets nøgle er den konkrete Cisco-linje (line_key) – flere linjer kan have samme ident (instans)
                 'key': r.get('line_key') or r['ident']}
            if x['i']:
                self.inst[x['i']].append(x)
            if x['s']:
                self.sp[(x['s'], x['p'])].append(x)
                self.ser[x['s']].append(x)


def classify(rec, idx):
    """(tilstand, Cisco-linjens nøgle, forklaring) for én QS-linje. Gætter aldrig: alt usikkert er 'Kræver afklaring'.
    Nøglen er Cisco-linjens line_key (#257 – flere linjer kan have samme ident), ellers dens ident."""
    if rec.get('errors'):
        return 'invalid', '', '; '.join(rec['errors'])
    i, s, p = _norm(rec.get('instance')), _norm(rec.get('serial')), _norm(rec.get('product'))
    if i:
        cand = idx.inst.get(i, [])
        if not cand:
            other = [x for x in idx.ser.get(s, []) if x['i'] and x['i'] != i] if s else []
            if other:
                return 'ids_conflict', '', ('Serienummeret findes i Ciscos data med et andet instansnummer. '
                                            'Forbindelsen er ikke dokumenteret – ingen automatisk kobling.')
            return 'unmatched', '', 'Instansnummeret findes ikke i Ciscos seneste data'
        # #257 del 1 (ejerens beslutning 08-11-2026): har QS-linjen et serviceniveau, er Cisco-linjen den ene med samme
        # instans + serviceniveau (ellers slutdato). Giver det ingen eller flere, gælder den hidtidige regel (level_link).
        if len(cand) > 1:
            one = level_link.pick(cand, rec.get('service'), rec.get('end_iso'), lambda x: x['lvl'], lambda x: x['end'])
            if one:
                cand = [one]
            elif level_link.norm(rec.get('service')):
                n = sum(1 for x in cand if level_link.norm(x['lvl']) == level_link.norm(rec.get('service')))
                return 'ambiguous', '', (f'{len(cand)} Cisco-linjer har samme nummer · {n} med samme serviceniveau' if n else
                                         f'{len(cand)} Cisco-linjer har samme nummer · ingen med QS-linjens serviceniveau')
            else:
                return 'ambiguous', '', f'{len(cand)} Cisco-linjer har samme nummer · QS-linjen har intet serviceniveau'
    elif s:
        cand = idx.sp.get((s, p), [])
        if not cand:
            return 'unmatched', '', 'Serienummer + produkt findes ikke i Ciscos seneste data'
    else:
        return 'invalid', '', 'Hverken InstansId eller SerieNummer'
    if len({x['ident'] for x in cand}) > 1 or len(cand) > 1:
        return 'ambiguous', '', f'{len(cand)} Cisco-linjer har samme nummer'
    x = cand[0]
    if i and s:
        # Gennemgang af PR #69: instans og serie (+ produkt) skal pege på den SAMME Cisco-linje. Begge signaler
        # kontrolleres mod hinanden – også når Cisco-linjen med instansnummeret ikke selv har et serienummer.
        if x['s'] and x['s'] != s:
            return 'ids_conflict', '', 'Instansnummeret passer, men serienummeret er et andet end hos Cisco'
        other = [y for y in idx.sp.get((s, p), []) if y['ident'] != x['ident']]
        if not x['s'] and other:
            return 'ids_conflict', '', ('Instansnummeret peger på én Cisco-linje, men serienummer + produkt på en anden. '
                                        'Ingen automatisk kobling.')
    qe, ce = rec.get('end_iso') or '', x['end']
    if not qe or not ce:
        return 'period_unknown', x['key'], ('QS-filen har ingen slutdato' if not qe else 'Cisco har ingen slutdato') + \
            ' – fornyelsesperioden kan ikke kontrolleres'
    if abs((periods._d(qe) - periods._d(ce)).days) > periods.NEW_PERIOD_DAYS:
        return 'period_other', x['key'], f'QS-slutdato {qe} hører ikke til Ciscos nuværende fornyelse ({ce})'
    return 'matched', x['key'], ''


def _settle(items):
    """items: [(rec, state, ident, note)]. To QS-linjer, der peger på samme Cisco-linje, gøres begge usikre."""
    per = collections.Counter(ident for _, st, ident, _ in items if st == 'matched')
    out = []
    for rec, st, ident, note in items:
        if st == 'matched' and per[ident] > 1:
            st, note = 'ambiguous', f'{per[ident]} QS-linjer peger på den samme Cisco-linje'
        out.append((rec, st, ident, note))
    return out


def _cisco_rows(c):
    try:
        return [dict(zip(('ident', 'instance', 'serial', 'product', 'end_iso', 'owner', 'owner_src', 'qs_id', 'service_level', 'line_key'), r)) for r in c.execute(
            "SELECT ident,instance,serial,product,end_iso,owner,owner_src,qs_id,service_level,line_key FROM renewal_rows WHERE src='cisco'")]
    except sqlite3.OperationalError:
        try:
            return [dict(zip(('ident', 'instance', 'serial', 'product', 'end_iso', 'owner', 'owner_src'), r), qs_id=None) for r in
                    c.execute("SELECT ident,instance,serial,product,end_iso,owner,owner_src FROM renewal_rows WHERE src='cisco'")]
        except sqlite3.OperationalError:
            return []


def overlay(c, rows, canon):
    """Kaldes fra renewal.build, efter at PMC-arkets ansvarlige er sat og FØR ansvarlige udledes fra konto/koncern/
    kundekartotek og tilbud. Sætter r['qs_id'] på sikkert matchede Cisco-linjer og – når QS har en ansvarlig –
    r['owner'] = QS' serviceansvarlig (owner_src 'QS'). En tom QS-celle ændrer intet.
    Matchningen regnes ud på ny mod de aktuelle Cisco-linjer (samme regler som forhåndsvisningen)."""
    try:
        lines = [dict(zip(('id', 'instance', 'serial', 'product', 'end_iso', 'owner', 'last_import', 'd_item_end', 'n_item_end',
                           'eos_date', 'begin_date', 'contract_expiry', 'service'), r)) for r in c.execute(
            'SELECT id,instance,serial,product,end_iso,owner,last_import,d_item_end,n_item_end,eos_date,begin_date,contract_expiry,service FROM qs_lines')]
    except sqlite3.OperationalError:
        return 0
    if not lines:
        return 0
    lines = [_clean(q) for q in lines]   # #252
    cisco = [r for r in rows if r.get('src') == 'cisco']
    idx = Index(cisco)
    best = {}
    for q in lines:
        q['errors'] = [f'Ugyldig dato i {HEADERS[f]}' for f in DATE_FIELDS if iso(q.get(f)) is None]
        st, ident, _ = classify(q, idx)
        if st != 'matched':
            continue
        best.setdefault(ident, []).append(q)
    pick = {}
    for ident, qs in best.items():
        top = max(q['last_import'] or 0 for q in qs)
        newest = [q for q in qs if (q['last_import'] or 0) == top]
        if len(newest) == 1:   # to linjer fra samme (nyeste) import på samme Cisco-linje -> ingen af dem
            pick[ident] = newest[0]
    n = 0
    for r in cisco:
        q = pick.get(r.get('line_key') or r['ident'])   # #257: den konkrete linje, ikke alle linjer med samme instans
        if not q:
            continue
        r['qs_id'] = q['id']
        n += 1
        if str(q['owner'] or '').strip():
            r['owner'], r['owner_src'] = canon(q['owner']), 'QS'
    return n


# ---------------------------------------------------------------- forhåndsvisning og bekræftelse

def _fp(c):
    """Kontrolnøgle: ændres, når noget, forhåndsvisningen bygger på, ændres (QS, PMC, CCW-R, overblikket)."""
    parts = []
    for sql in ('SELECT MAX(id) FROM qs_imports', 'SELECT MAX(id) FROM qs_field_log', 'SELECT COUNT(*) FROM qs_lines',
                'SELECT MAX(id) FROM pmc_imports', 'SELECT MAX(id) FROM ccwr_imports', "SELECT v FROM renewal_meta WHERE k='build'",
                "SELECT v FROM kundematch_meta WHERE k='rev'"):   # #230: debitornumre, aliaser og afgørelser i Kundematch
        try:
            r = c.execute(sql).fetchone()
            parts.append(str(r[0] if r else ''))
        except sqlite3.OperationalError:
            parts.append('-')
    return '|'.join(parts)


def _existing(c):
    cols = ['id', 'uid', 'ident', 'end_iso', 'last_import'] + FIELDS
    by_uid, by_ident = {}, collections.defaultdict(list)
    legacy = collections.defaultdict(list)
    for r in c.execute(f'SELECT {",".join(cols)} FROM qs_lines'):
        d = _clean(dict(zip(cols, r)))   # #252: et gemt "-" er tomt (en ny værdi i filen er så en ændring, en tom celle ikke)
        by_uid[d['uid']] = d
        # #252 (review AFL-263-2 / Codex): en linje gemt før reglen med fx InstansId "-" har nøglen "I:-#…". Opslagsnøglen
        # regnes af de rensede felter (kun i hukommelsen – den gemte nøgle omskrives ikke her), så genimporten finder linjen.
        ident = ident_of(d)
        if ident:
            by_ident[ident].append(d)
        if ident != (d['ident'] or '') and ident:
            legacy[ident + '#' + (d['end_iso'] or '')].append(d)
    for u, ds in legacy.items():
        if u not in by_uid and len(ds) == 1:   # kun entydigt – ellers ingen præcis nøgle (som i _find: intet gættes)
            by_uid[u] = ds[0]
    return by_uid, by_ident


def uid_of(rec):
    ident = ident_of(rec)
    return (ident + '#' + (rec.get('end_iso') or '')) if ident else ''


def _find(rec, by_uid, by_ident):
    """Gemt QS-linje for samme enhed og fornyelse: præcis nøgle, ellers samme enhed med en slutdato i samme periode
    (Cisco retter datoen et par dage). Flere muligheder -> ingen (linjen gemmes som ny – intet overskrives)."""
    u = uid_of(rec)
    if u in by_uid:
        return by_uid[u]
    e = rec.get('end_iso') or ''
    if not e:
        return None
    near = [d for d in by_ident.get(ident_of(rec), []) if d['end_iso'] and
            abs((periods._d(d['end_iso']) - periods._d(e)).days) <= periods.NEW_PERIOD_DAYS]
    return near[0] if len(near) == 1 else None


def _pmc_info(c):
    """Seneste PMC-ark: servicetilstand og KAM pr. instans/serie samt importdato (til konflikter og virkninger)."""
    nav = navstate.load(c)
    kam_i, kam_s, when = {}, {}, ''
    try:
        imp = c.execute('SELECT id,imported FROM pmc_imports ORDER BY id DESC LIMIT 1').fetchone()
        if imp:
            when = imp[1] or ''
            for inst, ser, kam in c.execute('SELECT instance,serial,kam FROM pmc_rows WHERE import_id=?', (imp[0],)):
                inst, ser, kam = blanks.clean(inst), blanks.clean(ser), blanks.clean(kam)   # #252: gemt "-" = tomt felt
                if str(kam or '').strip():
                    if _norm(inst):
                        kam_i.setdefault(_norm(inst), kam.strip())
                    if _norm(ser):
                        kam_s.setdefault(_norm(ser), kam.strip())
    except sqlite3.OperationalError:
        pass
    return nav, kam_i, kam_s, when


# ---------------------------------------------------------------- grupper i filen (#253 + #254, regler R1–R3)
#
# En gruppe = rækker med samme enhed (instansnummer, ellers serienummer + produkt) og samme [D Item End Date] – samme
# nøgle som uid_of (R1, uændret). Grupper med flere rækker er én af tre slags (R2):
#   same     – ens gentagelse: alle felter ens (datoer sammenlignet som datoer) -> én QS-linje (som før),
#   split    – Architecture-opdeling: kun felterne i SPLIT_VARY er forskellige (samme Architecture må stå flere gange, v1.55.2),
#              ingen Architecture er tom, og Quantity/[Adjusted Opportunity] kan læses som tal -> én samlet QS-linje med
#              summen (delrækkerne gemmes; OTRR Adjusted Renewed lægges ikke sammen og står kun på delrækkerne),
#   conflict – alt andet -> gemmes ikke (som før) og vises med de felter, der er forskellige (#254).
# Grupperingen afhænger kun af filen – ikke af databasen – så forhåndsvisning, "Vis 25 grupper mere" og Gem giver det samme.

def _cmp_val(f, v):
    """Værdien, felterne sammenlignes på: datoer som datoer (2027-01-31 = 31-01-2027), ellers teksten som i filen."""
    v = str(v or '')
    if f in DATE_FIELDS or f in MAIN_DATES:
        x = iso(v)
        return v if x is None else x   # en ugyldig dato sammenlignes som teksten
    return v


NUM_DIGITS = 30   # teknisk grænse (P2-1, AFL-268-2): højst 30 cifre før og 30 efter kommaet i et antal/beløb, der lægges sammen


def _num(v, excel=False):
    """Decimaltal (eksakt) for et antal/beløb fra filen; None, hvis det ikke kan læses som tal (også en tom celle).
    Tekst bevarer alle cifre (fx 1234567890123456 forbliver 1234567890123456, review AFL-268-4).
    Kun en numerisk Excel-celle (`excel=True`) afrundes til 15 betydende cifre, fordi Excel ikke gemmer flere – en rest
    som 0.55000000000000004 bliver derfor 0.55.
    Et tal uden for NUM_DIGITS (fx 1e400) returneres uændret; `_num_ok` afgør, om det kan lægges sammen."""
    s = str(v or '').strip().replace('\u00a0', '').replace(' ', '')
    if not s:
        return None
    if ',' in s:
        if '.' in s:
            return None   # fx 1.234,50 eller 1,234.50 – tvetydigt, gættes ikke
        s = s.replace(',', '.')
    if not re.fullmatch(r'[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?', s):
        return None
    try:
        d = decimal.Decimal(s)
    except (decimal.DecimalException, ValueError):
        return None
    if excel and len(d.as_tuple().digits) > 15 and _num_ok(d):
        # Lokal præcision: beregningen afhænger aldrig af Decimals standard (28 cifre) og kan ikke afbryde importen.
        with decimal.localcontext(decimal.Context(prec=2 * NUM_DIGITS + 2)):
            d = decimal.Context(prec=15).create_decimal(d)
            d = d.quantize(decimal.Decimal(1)) if d == d.to_integral_value() else d.normalize()
    return d


def _rec_num(r, f):
    """`_num` for feltet f i rækken r – Excel-rest-afrundingen kun, hvis cellen var numerisk (se `parse`)."""
    return _num(r[f], f in (r.get('_xnum') or ()))


def _num_ok(d):
    """Kan tallet lægges sammen eksakt? Højst NUM_DIGITS cifre før og efter kommaet (0 tæller altid med)."""
    if d is None or not d.is_finite():
        return False
    # Review AFL-326-2 (P2): også et nul med mange decimaler (fx 0E-1000000) er uden for grænsen – ellers bliver det til en
    # tekst med en million nuller, når det vises eller lægges sammen.
    return _places(d) <= NUM_DIGITS and (d.is_zero() or d.adjusted() < NUM_DIGITS)


def _places(d):
    e = d.as_tuple().exponent
    return -e if isinstance(e, int) and e < 0 else 0


def _sum(values, excel=None):
    """Eksakt sum af tekstværdier ('' når alle er tomme); excel = en markering pr. værdi for en numerisk Excel-celle (`_num`). Antal decimaler = den værdi, der har flest (designspec 7).
    Regnes med en lokal præcision, der rækker til alle tal inden for NUM_DIGITS og alle delrækker – intet afrundes.
    Et tal, der ikke kan læses eller er uden for grænsen, giver ValueError (gruppen bliver en konflikt, se `groups`)."""
    nums = [_num(v, bool(x)) for v, x in zip(values, excel or [False] * len(values))]
    if not all(_num_ok(d) for d in nums):
        raise ValueError('tal uden for grænsen')
    places = max(_places(d) for d in nums)
    with decimal.localcontext(decimal.Context(prec=2 * NUM_DIGITS + len(str(len(nums))) + 2, traps=[
            decimal.InvalidOperation, decimal.Inexact, decimal.Overflow, decimal.DivisionByZero])):
        total = sum(nums, decimal.Decimal(0))
        return format(total.quantize(decimal.Decimal(1).scaleb(-places)), 'f')


def _and(names):
    return names[0] if len(names) == 1 else ', '.join(names[:-1]) + ' og ' + names[-1]


def _rows_txt(rows):
    return 'række ' + _and([str(r) for r in rows])


def _split_why(recs):
    """Årsager til, at rækkerne IKKE kan være en Architecture-opdeling (tom liste = de kan). Bruges for hele gruppen og –
    ved tilbudsalternativer – for hvert alternativ for sig (T2/T7)."""
    why = []
    # En opdeling kræver, at hver række har en Architecture (samme Architecture må stå flere gange – v1.55.2) …
    empty = [r['row_number'] for r in recs if not str(r['architecture']).strip()]
    if empty:
        why.append((f'Architecture er tom i {_rows_txt(empty)}.', ['architecture']))
    # … og at antal og beløb kan lægges sammen (R3). Er feltet tomt i alle rækker, er der intet at lægge sammen.
    for f in SPLIT_SUM:
        vals = [r[f] for r in recs]
        if not any(str(v).strip() for v in vals):
            continue
        bad = [r['row_number'] for r in recs if _rec_num(r, f) is None]
        if bad:
            why.append((f'{HEADERS[f]} kan ikke læses som tal i {_rows_txt(bad)}. Rækkerne kan derfor ikke lægges sammen.', [f]))
            continue
        big = [r['row_number'] for r in recs if not _num_ok(_rec_num(r, f))]
        if big:
            why.append((f'{HEADERS[f]} er for stort eller har for mange decimaler i {_rows_txt(big)} (højst {NUM_DIGITS} cifre før '
                        f'og {NUM_DIGITS} efter kommaet). Rækkerne kan derfor ikke lægges sammen.', [f]))
    return why


def _alternatives(recs):
    """#253 (T2): rækkerne fordelt på tilbudsalternativer – samme værdier i OFFER_VARY (tommarkører er allerede tomme, #252)
    er samme alternativ. Rækkefølgen er filens (første række i hvert alternativ)."""
    alts = collections.OrderedDict()
    for r in recs:
        alts.setdefault(tuple(_cmp_val(f, r[f]) for f in OFFER_VARY), []).append(r)
    return list(alts.values())


def _is_split(recs):
    """Er rækkerne (samme alternativ) forskellige i et af SPLIT_VARY-felterne? Så er de en Architecture-opdeling."""
    return len(recs) > 1 and any(len({_cmp_val(f, r[f]) for r in recs}) > 1 for f in SPLIT_VARY)


def _judge(recs):
    """(slags, forskellige felter, årsager [(tekst, felter)], felter med årsag) for en gruppe med flere rækker."""
    diff = [f for f in FIELDS if f not in MAIN_FIELDS and len({_cmp_val(f, r[f]) for r in recs}) > 1]   # #295 B1
    if not diff:
        return 'same', diff, [], set()
    why, marked = [], set()
    # #253 v1.63.0 (designspec 6): tilbudsfelterne giver aldrig selv en konflikt og får aldrig "Årsag".
    other = [f for f in diff if f not in SPLIT_VARY and f not in OFFER_VARY]
    if other:
        names = [HEADERS[f] for f in other]
        why.append((names[0] + ' er forskellig.' if len(names) == 1 else _and(names) + ' er forskellige.', other))
        marked.update(other)
        if 'source_table' in other and {str(r['source_table']).strip().upper() for r in recs} == {'PYRR', 'FYRR'}:
            why.append(('PYRR og FYRR har samme slutdato.', ['source_table']))
        return 'conflict', diff, why, marked
    if any(f in OFFER_VARY for f in diff):
        # T1/T2/T7: tilbudsalternativer. Hvert alternativ følger de uændrede regler (ens gentagelse eller Architecture-
        # opdeling); fejler ét alternativ opdelingsreglen, er hele gruppen en konflikt.
        for alt in _alternatives(recs):
            if _is_split(alt):
                why += _split_why(alt)
        kind = 'offers'
    else:
        # Kun SPLIT_VARY er forskellige: Architecture-opdeling (R2.2/R3, v1.55.2)
        why = _split_why(recs)
        kind = 'split'
    for _, fs in why:
        marked.update(fs)
    return ('conflict' if why else kind), diff, why, marked


def _alt_value(alt, f):
    """(tekst, tal eller None) for feltet f i ét tilbudsalternativ: summen ved en Architecture-opdeling (SPLIT_SUM), tom for
    SPLIT_KEEP i en opdeling, ellers alternativets (første) række. Kan summen ikke regnes, giver det ValueError."""
    if _is_split(alt):
        if f in SPLIT_KEEP:
            return '', None
        if not any(str(r[f]).strip() for r in alt):
            return '', None
        t = _sum([r[f] for r in alt], [f in (r.get('_xnum') or ()) for r in alt])
        return t, _num(t)
    r = alt[0]
    return str(r[f] or ''), (_rec_num(r, f) if f in SPLIT_SUM else None)


def _alt_common(vals, f):
    """(ens, værdi): er værdien den samme i alle alternativer, og hvilken tekst får QS-linjen så? Antal/beløb sammenlignes som
    tal (1 = 1,0; en Excel-rest som 0.55000000000000004 = 0,55). Review AFL-326-2 (P1): værdien afhænger aldrig af alternativernes
    rækkefølge – den er tallet med flest decimaler blandt de ens værdier (1 og 1,0 -> 1.0), ellers den fælles tekst."""
    if f in SPLIT_SUM and vals and all(d is not None and d.is_finite() for _, d in vals):
        if len({d for _, d in vals}) != 1:
            return False, ''
        if all(_num_ok(d) for _, d in vals):
            return True, max((format(d, 'f') for _, d in vals), key=lambda t: (len(t.partition('.')[2]), t))
        # Review AFL-326-4 (P2): et tal uden for grænsen (fx 1e30 = 10e29) sammenlignes stadig som tal, men udvides aldrig til
        # decimaltekst – linjen får den korte, ens skrivemåde (1E+30), uanset rækkefølgen.
        # Review AFL-326-6 (P1): skrivemåden regnes EKSAKT af tallets cifre (`_exact_short`) – aldrig med normalize(), som
        # afrunder efter den aktive præcision og kan give et andet tal.
        return True, _exact_short(vals[0][1])
    texts = {t.strip() for t, _ in vals}
    return (True, next(iter(texts))) if len(texts) == 1 else (False, '')


def _exact_short(d):
    """Den korteste eksakte skrivemåde for et endeligt decimaltal: nuller sidst i cifrene flyttes til eksponenten. Bygges af
    tallets egne cifre (Decimal-tuplen) og str() – ingen decimalkontekst, så intet afrundes (1234567890123456789012345678901.0
    -> 1234567890123456789012345678901, 10e-1000031 -> 1E-1000030, 0E-1000000 -> 0)."""
    sign, digits, exp = d.as_tuple()
    if not any(digits):
        return '0'
    digits = list(digits)
    while digits[-1] == 0:
        digits.pop()
        exp += 1
    return str(decimal.Decimal((sign, tuple(digits), exp)))


def _alt_same(vals, f):
    return _alt_common(vals, f)[0]


def groups(records):
    """Alle rækker i filen fordelt på grupper (i filens rækkefølge). Hver gruppe: kind ('single', 'same', 'split',
    'offers', 'conflict'), recs (rækkerne), rec (den QS-linje, gruppen bliver til – None ved konflikt), parts (delrækker ved
    opdeling og tilbudsalternativer), alts (alternativerne ved 'offers'), diff (forskellige felter), why (årsager) og
    marked (felter med årsag)."""
    order = collections.OrderedDict()
    for rec in records:
        order.setdefault(uid_of(rec) or f"#row{rec['row_number']}", []).append(rec)
    out = []
    for recs in order.values():
        if len(recs) == 1:
            out.append({'kind': 'single', 'recs': recs, 'rec': recs[0], 'parts': None, 'diff': [], 'why': [], 'marked': set()})
            continue
        kind, diff, why, marked = _judge(recs)
        g = {'kind': kind, 'recs': recs, 'rec': None, 'parts': None, 'diff': diff, 'why': why, 'marked': marked}
        if kind == 'same':
            g['rec'] = recs[0]
        elif kind == 'split':
            rec = dict(recs[0])
            rec.pop('_xnum', None)   # markøren hører til delrækkerne, ikke den samlede linje
            for f in SPLIT_KEEP:   # ingen række vælges: Architecture og OTRR står på delrækkerne (en tom værdi overskriver intet)
                rec[f] = ''
            try:
                for f in SPLIT_SUM:
                    rec[f] = _sum([r[f] for r in recs], [f in (r.get('_xnum') or ()) for r in recs]) if any(str(r[f]).strip() for r in recs) else ''
            except (ValueError, ArithmeticError):
                # Sikkerhedsnet: en sum, der ikke kan regnes eksakt, gør kun denne gruppe til en konflikt – resten af filen behandles.
                g.update(kind='conflict', why=[('Quantity og [Adjusted Opportunity] kan ikke lægges sammen eksakt.', list(SPLIT_SUM))],
                         marked=set(SPLIT_SUM))
                out.append(g)
                continue
            g['rec'] = rec
            g['parts'] = [{f: r.get(f, '') for f in PART_FIELDS} for r in recs]
        elif kind == 'offers':
            # #253 v1.63.0 (T3–T6): én QS-linje med den hidtidige nøgle. Intet alternativ vælges (tomme tilbudsfelter), og antal/
            # beløb lægges aldrig sammen på tværs: ens i alle alternativer -> værdien én gang, ellers tom (står på alternativerne).
            alts = _alternatives(recs)
            rec = dict(recs[0])
            rec.pop('_xnum', None)
            for f in OFFER_VARY:
                rec[f] = ''
            try:
                vals = {f: [_alt_value(a, f) for a in alts] for f in SPLIT_VARY}
            except (ValueError, ArithmeticError):
                g.update(kind='conflict', why=[('Quantity og [Adjusted Opportunity] kan ikke lægges sammen eksakt.', list(SPLIT_SUM))],
                         marked=set(SPLIT_SUM))
                out.append(g)
                continue
            for f in SPLIT_VARY:
                rec[f] = _alt_common(vals[f], f)[1]
            g['rec'] = rec
            g['alts'] = alts
            g['alt_vals'] = vals
            g['parts'] = [dict({f: r.get(f, '') for f in PART_FIELDS}, alt_no=str(no), **{f: r.get(f, '') for f in OFFER_VARY})
                          for no, a in enumerate(alts, 1) for r in a]
        if g['rec'] is not None:
            # #295 B1: forskellig hovedkontrakt i gruppens rækker -> intet gættes (tom værdi på linjen, overskriver intet gemt)
            mdiff = [f for f in MAIN_FIELDS if len({_cmp_val(f, r.get(f, '')) for r in recs}) > 1]
            if mdiff:
                g['rec'] = dict(g['rec'], **{f: '' for f in mdiff})
        out.append(g)
    return out


def group_counts(gs):
    k = collections.Counter()
    for g in gs:
        n = len(g['recs'])
        if g['kind'] == 'single':
            k['single_rows'] += 1
        else:
            k[g['kind'] + '_rows'] += n
            k[g['kind'] + '_groups'] += 1
            if g['kind'] == 'same':
                k['duplicate_same'] += n - 1
            elif g['kind'] == 'conflict':
                k['duplicate_rows'] += n
    return {x: k.get(x, 0) for x in ('single_rows', 'same_rows', 'same_groups', 'split_rows', 'split_groups', 'offers_rows',
                                     'offers_groups', 'conflict_rows', 'conflict_groups', 'duplicate_rows', 'duplicate_same')}


def _colpos(columns):
    """Feltets plads i filens kolonnerækkefølge (kolonner kan være flyttet); ukendt -> efter de kendte, i HEADERS' orden."""
    pos = {_hn(h): i for i, h in enumerate(columns or [])}
    return {f: next((pos[_hn(h)] for h in header_names(f) if _hn(h) in pos), 1000 + j) for j, f in enumerate(FIELDS)}


def _card(g, colpos):
    """Gruppekortet (designspec afsnit 5) som data. Værdierne er rå tekst fra filen – brugerfladen sikrer dem mod HTML."""
    recs, r0 = g['recs'], g['recs'][0]
    key = {'instance': r0['instance'], 'serial': r0['serial'], 'product': r0['product'], 'end': r0['end_iso']}
    if len({str(r['source_table']) for r in recs}) == 1 and str(r0['source_table']).strip():
        key['table'] = r0['source_table']
    out = {'kind': g['kind'], 'rows': [r['row_number'] for r in recs], 'key': key,
           'customer': r0['debitor_name'] or r0['lookup_customer'] or ''}
    if g['kind'] == 'same':
        return out
    if g['kind'] == 'offers':
        return _offers_card(g, colpos, out)
    # #253 v1.63.0 (designspec 6): årsagsfelterne først, derefter tilbudsfelterne uden "Årsag"
    other = (sorted([f for f in g['diff'] if f not in SPLIT_VARY and f not in OFFER_VARY], key=lambda f: colpos.get(f, 9999)) +
             sorted([f for f in g['diff'] if f in OFFER_VARY], key=lambda f: colpos.get(f, 9999)))
    # v1.55.2: OTRR Adjusted Renewed vises i en opdeling kun, når den er udfyldt i en af rækkerne (den lægges ikke sammen)
    split_shown = [f for f in SPLIT_VARY if f not in SPLIT_KEEP or f == 'architecture' or any(str(r[f] or '').strip() for r in recs)]
    shown = split_shown if g['kind'] == 'split' else other + [f for f in SPLIT_VARY if f in g['diff'] or f in g['marked']]
    if g['kind'] == 'conflict' and any(f in OFFER_VARY for f in g['diff']):
        # Review AFL-326-2 (P2, designspec 6): felterne med "Årsag" først (også Architecture/Quantity ved T7), så tilbudsfelterne
        shown = ([f for f in shown if f in g['marked']] + [f for f in shown if f in OFFER_VARY and f not in g['marked']] +
                 [f for f in shown if f not in g['marked'] and f not in OFFER_VARY])
    twice = collections.Counter(str(r['architecture']).strip() for r in recs)
    out['fields'] = [{'key': f, 'label': HEADERS[f], 'reason': f in g['marked'], 'num': f in SPLIT_SUM} for f in shown]
    out['cells'] = []
    for r in recs:
        cell = {'row': r['row_number'], 'v': {f: str(r[f] or '') for f in shown}, 'n': {}}
        for f in shown:
            if f in SPLIT_SUM and str(r[f]).strip():
                d = _rec_num(r, f)
                cell['n'][f] = format(d, 'f') if _num_ok(d) else None   # uden for grænsen: vises som i filen (aldrig 400 nuller)
                if d is not None and not _num_ok(d):
                    cell.setdefault('big', []).append(f)
        a = str(r['architecture']).strip()
        if g['kind'] == 'conflict' and 'architecture' in shown and a and twice[a] > 1:
            cell['twice'] = twice[a]
        out['cells'].append(cell)
    if g['kind'] == 'conflict':
        out['why'] = [t for t, _ in g['why']]
        out['offer_note'] = any(f in OFFER_VARY for f in g['diff'])   # designspec 6: tilbudsfelterne må gerne være forskellige
    else:
        out['sum'] = {f: g['rec'][f] for f in SPLIT_SUM}
    return out


def _numtxt(d):
    """Et tal til visning ('f'-format) – None, hvis det ikke kan læses eller er uden for grænsen (vises som i filen)."""
    return format(d, 'f') if d is not None and _num_ok(d) else None


def _offers_card(g, colpos, out):
    """#253 v1.63.0 (designspec 5): gruppekortet for tilbudsalternativer – én række pr. alternativ (ikke pr. række i filen),
    delrækkerne under et alternativ med Architecture-opdeling og fodrækken "QS-linjen". Kun data: værdierne er rå tekst fra
    filen, tal også som 'f'-tekst (brugerfladen formaterer og sikrer mod HTML)."""
    recs, alts, vals = g['recs'], g['alts'], g['alt_vals']
    offer = sorted(OFFER_VARY, key=lambda f: colpos.get(f, 9999))
    split_any = any(_is_split(a) for a in alts)
    otrr = any(str(r['otrr_adjusted'] or '').strip() for r in recs)
    nums = list(SPLIT_SUM) + (['otrr_adjusted'] if otrr else [])
    same = {f: _alt_same(vals[f], f) for f in SPLIT_VARY}
    out['fields'] = ([{'key': f, 'label': HEADERS[f], 'diff': f in g['diff'], 'offer': True} for f in offer] +
                     ([{'key': 'architecture', 'label': HEADERS['architecture'], 'diff': not same['architecture']}] if split_any else []) +
                     [{'key': f, 'label': HEADERS[f], 'diff': not same[f], 'num': f in SPLIT_SUM} for f in nums])
    out['alts'] = []
    for no, a in enumerate(alts, 1):
        sp = _is_split(a)
        x = {'no': no, 'rows': [r['row_number'] for r in a], 'same': len(a) > 1 and not sp, 'split': sp,
             'v': {f: str(a[0][f] or '') for f in offer}, 'n': {}, 'parts': []}
        for f in ['architecture'] + nums:
            t, d = vals[f][no - 1]
            x['v'][f] = t
            if f in SPLIT_SUM and str(t).strip():
                x['n'][f] = _numtxt(d)
        if sp:
            for r in a:
                p = {'row': r['row_number'], 'v': {f: str(r[f] or '') for f in ['architecture'] + nums}, 'n': {}}
                for f in SPLIT_SUM:
                    if str(r[f]).strip():
                        p['n'][f] = _numtxt(_rec_num(r, f))
                x['parts'].append(p)
        out['alts'].append(x)
    out['split'] = sum(1 for a in alts if _is_split(a))
    out['line'] = {f: {'same': same[f], 'v': g['rec'][f] if same[f] else '',
                       'n': _numtxt(_num(g['rec'][f])) if same[f] and f in SPLIT_SUM and str(g['rec'][f]).strip() else None}
                   for f in nums}
    # designspec 5.6: hvad summen på tværs af alternativerne ville give (det, der IKKE sker) – kun når den kan regnes
    cross = {}
    for f in SPLIT_SUM:
        try:
            ds = [d for t, d in vals[f] if str(t).strip()]
            # Review AFL-326-2 (P2): kun tal inden for grænsen formateres – ellers vises summen ikke (aldrig 400 nuller)
            cross[f] = (_sum([format(d, 'f') for d in ds]) if all(d is not None and _num_ok(d) for d in ds) else None) if ds else ''
        except (ValueError, ArithmeticError):
            cross[f] = None
    out['cross'] = cross
    out['diff'] = [HEADERS[f] for f in sorted(g['diff'], key=lambda f: colpos.get(f, 9999))]
    return out


def group_page(gs, kind, offset=0, limit=EXAMPLES, columns=None):
    """Én side gruppekort af én slags (i filens rækkefølge) + det samlede antal grupper af den slags."""
    sel = [g for g in gs if g['kind'] == kind]
    offset = max(0, int(offset or 0))
    colpos = _colpos(columns)
    return {'kind': kind, 'total': len(sel), 'offset': offset, 'items': [_card(g, colpos) for g in sel[offset:offset + limit]]}


class Gone(ValueError):
    """Forhåndsvisningen findes ikke længere eller er over STAGE_HOURS gammel."""


GONE_MSG = 'Forhåndsvisningen er for gammel (over 2 timer). Indlæs filen igen for at se flere grupper. Intet er gemt.'


def stage_groups(db, token, kind, offset=0):
    """"Vis 25 grupper mere" (designspec 6.2): næste side fra den gemte forhåndsvisning. Kun læsning – filen læses ikke
    igen, og intet skrives (skrivebeskyttet forbindelse)."""
    if kind not in GROUP_KINDS:
        raise ValueError('Ukendt gruppetype')
    try:
        with _ro(db) as c:
            st = c.execute('SELECT created,payload FROM qs_stage WHERE token=?', (str(token or ''),)).fetchone()
    except sqlite3.OperationalError:
        st = None
    if not st:
        raise Gone(GONE_MSG)
    lim = (datetime.datetime.now() - datetime.timedelta(hours=STAGE_HOURS)).isoformat(timespec='seconds')
    if (st[0] or '') < lim:
        raise Gone(GONE_MSG)
    data = json.loads(st[1])
    if data.get('calc') != CALC:   # review AFL-268-5: ældre forhåndsvisning – vis ikke grupper regnet med andre regler
        raise Gone(OLD_CALC_MSG)
    records = data['records']
    for rec in records:   # som ved bekræftelsen: en forhåndsvisning fra før et nyt felt/reglen
        for f in FIELDS:
            rec[f] = blanks.clean(rec.get(f, '') or '')
        _check(rec)
    return group_page(groups(records), kind, offset, columns=(data.get('meta') or {}).get('columns'))


def period_text(rec, cisco_end):
    """Designspec afsnit 9 (ejerens ja 06-11-2026 – kun tekst): forklaringen for "anden fornyelsesperiode". Tidligere/
    Senere følger kun datoerne (QS-slut før Ciscos = tidligere). TableName i parentes, når feltet er udfyldt."""
    qe, ce = rec.get('end_iso') or '', str(cisco_end or '')[:10]
    if not qe or not ce:
        return ''
    dmy = lambda x: f'{x[8:10]}-{x[5:7]}-{x[0:4]}'
    t = str(rec.get('source_table') or '').strip()
    return (f"{'Tidligere' if qe < ce else 'Senere'} fornyelse{f' ({t})' if t else ''}: QS {dmy(qe)} · Cisco {dmy(ce)}.")


def _imports_with(c, fields):
    """{felt: {import-id, hvis fil havde kolonnen}} ud fra de gemte overskrifter (qs_imports.columns)."""
    out = {f: set() for f in fields}
    try:
        for iid, cols in c.execute('SELECT id,columns FROM qs_imports'):
            try:
                hs = {_hn(h) for h in json.loads(cols or '[]') if str(h or '').strip()}
            except (ValueError, TypeError):
                continue
            for f in fields:
                if any(_hn(h) in hs for h in header_names(f)):
                    out[f].add(iid)
    except sqlite3.OperationalError:
        pass
    return out


def _plan(c, records, canon):
    """Beregn hele importen uden at skrive. Bruges både af forhåndsvisningen og (igen) ved bekræftelsen."""
    by_uid, by_ident = _existing(c)
    cisco = _cisco_rows(c)
    idx = Index(cisco)
    by_cid = {r.get('line_key') or r['ident']: r for r in cisco}   # #257: nøglen fra classify
    nav, kam_i, kam_s, pmc_when = _pmc_info(c)
    had = _imports_with(c, MAIN_FIELDS)
    # #253/#254 (R1–R3): grupper i filen. Ens gentagelser bliver én linje, Architecture-opdelinger én samlet linje med
    # summen (delrækkerne gemmes), konflikter gemmes ikke. Samme funktion i forhåndsvisning, "Vis flere" og Gem.
    gs = groups(records)
    keep = [g['rec'] for g in gs if g['rec'] is not None]
    parts = {id(g['rec']): g['parts'] for g in gs if g['parts']}
    offers = {id(g['rec']) for g in gs if g['kind'] == 'offers'}   # #253 v1.63.0: linjer med tilbudsalternativer (ingen sum)
    items = _settle([(rec,) + classify(rec, idx) for rec in keep])
    plan, ex = [], collections.defaultdict(list)
    counts = collections.Counter({k: 0 for k in COUNT_KEYS})
    seen = set()
    for rec, st, cid, note in items:
        old = _find(rec, by_uid, by_ident)
        if old is not None and old['id'] in seen:   # to filrækker rammer samme gemte linje -> gem som ny, overskriv intet
            old = None
        if old is not None:
            seen.add(old['id'])
        changes, fills = [], []
        if old is not None:
            for f in FIELDS:
                nv = rec[f]
                if nv and nv != (old[f] or ''):
                    # Review AFL-326-2 (P1): et tal, der er det samme som det gemte (1 = 1.0), er ingen ændring på en linje med
                    # tilbudsalternativer – rækkefølgen eller skrivemåden i filen ændrer aldrig linjen
                    if id(rec) in offers and f in SPLIT_SUM and _num(nv) is not None and _num(nv) == _num(old[f] or ''):
                        continue
                    # #295 B1: første gang linjen får et hovedkontraktfelt (dens seneste import havde ikke kolonnen) er ingen ændring
                    if f in MAIN_FIELDS and not (old[f] or '') and old.get('last_import') not in had.get(f, ()):
                        fills.append((f, '', nv))
                    else:
                        changes.append((f, old[f] or '', nv))
        kind = 'new' if old is None else ('changed' if changes else 'unchanged')
        counts[kind] += 1
        counts[st] += 1
        # match_ident gemmes som før med Cisco-linjens ident (#257: classify giver linjens nøgle)
        p = {'rec': rec, 'state': st, 'cid': (by_cid.get(cid) or {}).get('ident', cid) if st == 'matched' else '', 'note': note, 'old_id': old['id'] if old else None,
             'changes': changes, 'fills': fills, 'kind': kind, 'parts': parts.get(id(rec))}
        plan.append(p)
        base = {'row': rec['row_number'], 'instance': rec['instance'], 'serial': rec['serial'], 'product': rec['product'],
                'end': rec['end_iso'], 'customer': rec['debitor_name'] or rec['lookup_customer'] or rec['site']}
        if len(ex[kind]) < EXAMPLES:
            ex[kind].append(dict(base, changes=[dict({'field': HEADERS[f], 'old': o, 'new': n},
                                                     **({'sum_of': len(p['parts'])} if p['parts'] and f in SPLIT_SUM and id(rec) not in offers else {}))
                                                for f, o, n in changes[:6]]))
        if st != 'matched' and len(ex[st]) < EXAMPLES:
            # designspec afsnit 9: forklaringen for anden fornyelsesperiode (kun tekst – tilstand og tal er uændrede)
            txt = period_text(rec, (by_cid.get(cid) or {}).get('end_iso')) if st == 'period_other' else ''
            ex[st].append(dict(base, note=txt or note))
        # Virkninger på sikkert matchede linjer
        if st == 'matched':
            cur = by_cid.get(cid) or {}
            q_owner = canon(rec['owner']) if rec['owner'] else ''
            if q_owner and q_owner != (cur.get('owner') or ''):
                counts['owner_changes'] += 1
                if len(ex['owner_changes']) < EXAMPLES:
                    ex['owner_changes'].append(dict(base, old=cur.get('owner') or '', old_src=cur.get('owner_src') or '', new=q_owner))
            i, s = _norm(rec['instance']), _norm(rec['serial'])
            cur_kam = (old or {}).get('kam') or kam_i.get(i) or (kam_s.get(s) if s else '') or ''
            if rec['kam'] and rec['kam'] != cur_kam:
                counts['kam_changes'] += 1
                if len(ex['kam_changes']) < EXAMPLES:
                    ex['kam_changes'].append(dict(base, old=cur_kam, new=rec['kam']))
            if rec['offer'] and rec['offer'] != ((old or {}).get('offer') or ''):
                counts['offer_changes'] += 1
                if len(ex['offer_changes']) < EXAMPLES:
                    ex['offer_changes'].append(dict(base, old=(old or {}).get('offer') or '', new=rec['offer']))
            pmc_sel = navstate.lookup(nav[0], nav[1], rec['instance'], rec['serial'])
            kind_sel = selection_conflict(pmc_sel, rec['selection'])
            if kind_sel:
                k = 'selection_conflicts' if kind_sel == 'conflict' else 'selection_qs_optout'
                counts[k] += 1
                if len(ex[k]) < EXAMPLES:
                    ex[k].append(dict(base, pmc=pmc_sel or '(ingen værdi i PMC-arket)', pmc_date=pmc_when, qs=navstate.label(rec['selection'])))
    counts['rows'] = len(records)
    counts.update(group_counts(gs))
    plan_uids = {p['old_id'] for p in plan if p['old_id']}
    counts['not_in_file'] = len({d['id'] for d in by_uid.values() if d['id'] not in plan_uids})   # #252: en linje kan stå under to nøgler
    return plan, dict(counts), dict(ex), gs


def selection_conflict(pmc_sel, qs_raw):
    """Servicetilstand i testfasen (ejerens beslutning): PMC-arket gælder altid. Returnerer
    'conflict'   – begge har en værdi, og de er forskellige (vises med begge værdier og importdatoer),
    'qs_optout'  – QS siger Fravalgt, men PMC-arket har ingen værdi (bruges IKKE – kræver aktiv afklaring),
    ''           – ellers (tom QS-celle ophæver aldrig Fravalgt og er aldrig en konflikt)."""
    q = navstate.label(qs_raw)
    if not q:
        return ''
    if pmc_sel:
        return 'conflict' if q != pmc_sel and pmc_sel != navstate.MIXED else ''
    return 'qs_optout' if q == navstate.FRAVALGT else ''


def _drop_old_stage(c):
    lim = (datetime.datetime.now() - datetime.timedelta(hours=STAGE_HOURS)).isoformat(timespec='seconds')
    c.execute('DELETE FROM qs_stage WHERE created<?', (lim,))


def preview(db, blob, filename, actor='', sheet=None, canon=None):
    """Læs filen og vis, hvad en import vil gøre. Skriver kun i qs_stage (midlertidigt, slettes efter 2 timer)."""
    import renewal
    records, meta = parse(blob, sheet)
    renewal.rebuild(db)   # sammenlign med Ciscos aktuelle data
    sha = hashlib.sha256(blob).hexdigest()
    with sqlite3.connect(db, timeout=30) as c:
        setup(c)
        canon = canon or renewal._employees(c)
        plan, counts, ex, gs = _plan(c, records, canon)
        # #295 (krav 6): importen træffer ingen beslutninger – tallene for kundekortene regnes som ved gemning
        deb = {k: v for k, v in kundekort.import_plan(c, records, kundekort.present_fields(meta['missing_columns']), plan).items()
               if not k.startswith('_')}
        token = uuid.uuid4().hex
        _drop_old_stage(c)
        c.execute('INSERT INTO qs_stage(token,created,actor,filename,sha256,sheet,fp,payload) VALUES(?,?,?,?,?,?,?,?)',
                  (token, datetime.datetime.now().isoformat(timespec='seconds'), str(actor or '')[:120], str(filename or '')[:160], sha,
                   meta['sheet'], _fp(c), json.dumps({'records': records, 'meta': meta, 'counts': counts, 'calc': CALC}, ensure_ascii=False)))
        last = c.execute('SELECT imported,filename FROM qs_imports ORDER BY id DESC LIMIT 1').fetchone()
        same = c.execute('SELECT imported FROM qs_imports WHERE sha256=? ORDER BY id DESC LIMIT 1', (sha,)).fetchone()
    return {'kind': 'qs', 'token': token, 'filename': filename, 'sheet': meta['sheet'], 'sheet_state': meta['sheet_state'],
            'counts': counts, 'debitors': deb, 'examples': ex, 'extra_columns': meta['extra_columns'],
            # #253/#254: første side gruppekort af hver slags; flere hentes med stage_groups (/api/qs/groups)
            'groups': {k: group_page(gs, k, 0, columns=meta['columns']) for k in GROUP_KINDS},
            'missing_columns': meta['missing_columns'], 'state_labels': STATE_LABELS,
            'last_import': {'imported': last[0], 'filename': last[1]} if last else None,
            'same_file_imported': same[0] if same else ''}


def cancel(db, token):
    with sqlite3.connect(db) as c:
        setup(c)
        c.execute('DELETE FROM qs_stage WHERE token=?', (str(token or ''),))
    return {'ok': True}


def confirm(db, token, actor='', canon=None, _fail_after=None):
    """Gem importen fra en forhåndsvisning. Én transaktion: QS-linjer, feltændringer, importen og hændelsen i
    aktivitetsloggen. Er noget ændret siden forhåndsvisningen, afvises bekræftelsen (Stale) – intet skrives.
    _fail_after: kun til test (fejl midt i skrivningen -> alt rulles tilbage)."""
    import renewal
    token = str(token or '')
    renewal.rebuild(db)   # en kilde, der er ændret siden forhåndsvisningen, slår igennem i kontrolnøglen
    c = sqlite3.connect(db, timeout=30)
    c.isolation_level = None
    try:
        setup(c)
        c.execute('BEGIN IMMEDIATE')
        st = c.execute('SELECT filename,sha256,sheet,fp,payload FROM qs_stage WHERE token=?', (token,)).fetchone()
        if not st:
            raise ValueError('Forhåndsvisningen findes ikke længere (den gemmes i 2 timer). Indlæs QS-filen igen. Intet er gemt.')
        filename, sha, sheet, fp, payload = st
        if fp != _fp(c):
            raise Stale(STALE_MSG)
        data = json.loads(payload)
        if data.get('calc') != CALC:   # review AFL-268-5: regnet med andre regler end Gem – intet gemmes
            raise Stale(OLD_CALC_MSG)
        records = data['records']
        for rec in records:   # #185: en forhåndsvisning fra før et nyt felt – det manglende felt er tomt (overskriver intet)
            for f in FIELDS:
                rec[f] = blanks.clean(rec.get(f, '') or '')   # #252: også en forhåndsvisning fra før reglen
            _check(rec)
        canon = canon or renewal._employees(c)
        plan, counts, _, _ = _plan(c, records, canon)
        now = datetime.datetime.now().isoformat(timespec='seconds')
        iid = c.execute('INSERT INTO qs_imports(filename,sha256,imported,actor,sheet,row_count,counts,columns) VALUES(?,?,?,?,?,?,?,?)',
                        (filename, sha, now, str(actor or '')[:120], sheet, len(records), json.dumps(counts, ensure_ascii=False),
                         json.dumps(data['meta'].get('columns', []), ensure_ascii=False))).lastrowid
        cols = FIELDS
        n = 0
        for p in plan:
            rec = p['rec']
            if p['old_id'] is None:
                lid = c.execute(f'INSERT INTO qs_lines(uid,ident,end_iso,{",".join(cols)},row_number,first_import,last_import,match_state,match_ident,match_note) '
                          f'VALUES(?,?,?,{",".join("?" for _ in cols)},?,?,?,?,?,?)',
                          [_unique_uid(c, uid_of(rec) or f'#{iid}:{rec["row_number"]}'), ident_of(rec), rec['end_iso']] +
                          [rec[f] for f in cols] + [rec['row_number'], iid, iid, p['state'], p['cid'], p['note']]).lastrowid
            else:
                lid = p['old_id']
                writes = p['changes'] + p.get('fills', [])   # #295 B1: et nyt hovedkontraktfelt gemmes og logges, men tælles ikke som ændring
                sets = [f'{f}=?' for f, _, _ in writes]
                vals = [nv for _, _, nv in writes]
                if rec['end_iso']:
                    sets.append('end_iso=?')
                    vals.append(rec['end_iso'])
                    nu = uid_of(rec)
                    if nu and not c.execute('SELECT 1 FROM qs_lines WHERE uid=? AND id<>?', (nu, p['old_id'])).fetchone():
                        sets.append('uid=?')
                        vals.append(nu)
                sets += ['row_number=?', 'last_import=?', 'match_state=?', 'match_ident=?', 'match_note=?']
                vals += [rec['row_number'], iid, p['state'], p['cid'], p['note']]
                c.execute(f'UPDATE qs_lines SET {",".join(sets)} WHERE id=?', vals + [p['old_id']])
                c.executemany('INSERT INTO qs_field_log(line_id,import_id,field,old,new,changed) VALUES(?,?,?,?,?,?)',
                              [(p['old_id'], iid, f, o, nv, now) for f, o, nv in writes])
            if p['parts']:   # #253 (R4): delrækkerne fra denne fil, uændret, koblet til den samlede linje
                # v1.63.0 (T6): ved tilbudsalternativer også alternativnummer og tilbudsfelter (ellers tomme)
                pf = PART_FIELDS + OFFER_PART_FIELDS
                c.executemany(f'INSERT INTO qs_line_parts(line_id,import_id,{",".join(pf)}) VALUES(?,?,{",".join("?" * len(pf))})',
                              [(lid, iid) + tuple(x.get(f, '') for f in pf) for x in p['parts']])
            n += 1
            if _fail_after is not None and n >= _fail_after:
                raise RuntimeError('Testfejl midt i QS-importen')
        summary = {k: counts.get(k, 0) for k in COUNT_KEYS}
        # #295 (krav 6, afløser #230's automatiske handlinger): debitorerne registreres – hvert nyt debitornummer er sit eget
        # kundekort; intet lægges sammen, flyttes eller kobles. Samme transaktion som QS-linjerne (fejler noget, gemmes intet).
        deb = kundekort.register_import(c, records, iid, kundekort.present_fields(data['meta'].get('missing_columns')), plan)
        counts['debitors'] = deb
        c.execute('UPDATE qs_imports SET counts=? WHERE id=?', (json.dumps(counts, ensure_ascii=False), iid))
        activity.log(c, 'import_qs', 'import', filename, source='import', ref=filename,
                     details=dict(summary, sha256=sha, import_id=iid, debitorer=deb))
        c.execute('DELETE FROM qs_stage WHERE token=?', (token,))
        c.execute('COMMIT')
    except BaseException:
        try:
            c.execute('ROLLBACK')
        except sqlite3.OperationalError:
            pass
        raise
    finally:
        c.close()
    # #228 (review AFL-240-3): overblikket bygges igen EFTER gemningen, så de nye QS-linjers kobling (qs_id) – og dermed
    # Kundematchs Cisco-konti med flere debitornumre og ansvarlig på tværs af konti – passer straks. Importen er gemt;
    # fejler ombygningen, viser Kundematch og QS-listen, at overblikket ikke er opdateret, og det bygges ved næste åbning.
    try:
        renewal.rebuild(db)
    except Exception:
        pass
    return {'ok': True, 'import_id': iid, 'counts': summary, 'debitors': deb, 'filename': filename}


def _unique_uid(c, u):
    if not c.execute('SELECT 1 FROM qs_lines WHERE uid=?', (u,)).fetchone():
        return u
    k = 2
    while c.execute('SELECT 1 FROM qs_lines WHERE uid=?', (f'{u}~{k}',)).fetchone():
        k += 1
    return f'{u}~{k}'


# ---------------------------------------------------------------- visning

def overview(db, state='', q='', offset=0, limit=100):
    """QS-data under Indstillinger → Dataimport. Tilstand regnes ud på ny mod de aktuelle Cisco-linjer."""
    import renewal
    renewal.rebuild(db)
    with sqlite3.connect(db) as c:
        setup(c)
        imp = c.execute('SELECT id,filename,imported,actor,row_count FROM qs_imports ORDER BY id DESC LIMIT 1').fetchone()
        if not imp:
            return {'import': None, 'counts': {}, 'rows': [], 'total': 0, 'state_labels': STATE_LABELS}
        cisco = _cisco_rows(c)
        idx = Index(cisco)
        cols = ['id', 'end_iso', 'last_import', 'match_note'] + FIELDS
        lines = [_clean(dict(zip(cols, r))) for r in c.execute(f'SELECT {",".join(cols)} FROM qs_lines ORDER BY id')]   # #252
        items = []
        for d in lines:
            d['errors'] = [f'Ugyldig dato i {HEADERS[f]}' for f in DATE_FIELDS if iso(d.get(f)) is None]
            items.append((d,) + classify(d, idx))
        items = _settle(items)
        nav, _, _, pmc_when = _pmc_info(c)
        counts = collections.Counter()
        out = []
        qn = str(q or '').strip().casefold()
        for d, st, cid, note in items:
            counts[st] += 1
            sel_conf = ''
            if st == 'matched':
                sel_conf = selection_conflict(navstate.lookup(nav[0], nav[1], d['instance'], d['serial']), d['selection'])
                if sel_conf:
                    counts['selection_conflicts' if sel_conf == 'conflict' else 'selection_qs_optout'] += 1
            want = (state == 'review' and st in REVIEW_STATES) or (state == 'selection' and sel_conf) or state in ('', st)
            if not want:
                continue
            if qn and qn not in ' '.join(str(d[k] or '') for k in ('instance', 'serial', 'product', 'debitor_name', 'owner', 'kam', 'offer')).casefold():
                continue
            imp_when = c.execute('SELECT imported FROM qs_imports WHERE id=?', (d['last_import'],)).fetchone() if len(out) < offset + limit else None
            out.append({'id': d['id'], 'state': st, 'state_label': STATE_LABELS.get(st, st), 'note': note, 'instance': d['instance'],
                        'serial': d['serial'], 'product': d['product'], 'end': d['end_iso'], 'customer': d['debitor_name'] or d['lookup_customer'],
                        'owner': d['owner'], 'kam': d['kam'], 'offer': d['offer'], 'selection': navstate.label(d['selection']),
                        'pmc_selection': navstate.lookup(nav[0], nav[1], d['instance'], d['serial']) if st == 'matched' else '',
                        'pmc_date': pmc_when, 'qs_date': imp_when[0] if imp_when else '', 'adj_opportunity': d['adj_opportunity'],
                        'selection_conflict': sel_conf})   # '', 'conflict' eller 'qs_optout'
        counts['review'] = sum(counts[s] for s in REVIEW_STATES)
        counts['lines'] = len(lines)
    return {'import': {'id': imp[0], 'filename': imp[1], 'imported': imp[2], 'actor': imp[3], 'rows': imp[4]},
            'counts': dict(counts), 'rows': out[offset:offset + limit], 'total': len(out), 'state_labels': STATE_LABELS}


# ---------------------------------------------------------------- #214: QS-listen under Fornyelsesoverblik

# Ejerens beslutninger 01-11-2026 (valg A og designspec'en på #214): en selvstændig kildeliste over QS-linjerne med de fælles
# listefunktioner. KUN aflæsning: intet skrives (heller ikke i en hjælpetabel), og matchreglerne er de samme som ovenfor
# (classify + _settle + selection_conflict) – ingen ny regel, aldrig match på kundenavn, debitornummer eller produkt alene.
# Matchtilstanden i listen (fire værdier):
#   conflict  "Uenig med PMC"     – sikkert matchet, men Servicetilstand er uenig med PMC-arket (conflict / qs_optout)
#   review    "Kræver afklaring"  – REVIEW_STATES (også to QS-linjer på samme Cisco-linje)
#   unmatched "Kun i QS"          – findes ikke i Ciscos seneste data (tæller ikke med – valg A)
#   matched   "Sikkert matchet"   – koblet til Ciscos linje
MATCH_ORDER = ('conflict', 'review', 'unmatched', 'matched')
MATCH_LABELS = {'conflict': 'Uenig med PMC', 'review': 'Kræver afklaring', 'unmatched': 'Kun i QS', 'matched': 'Sikkert matchet'}
# Kolonnenøglerne (= QS_COLS i index.html). Standard og rækkefølge står i brugerfladen; serveren kender kun de gyldige nøgler.
# Et nyt felt i HEADERS tilføjes her og i QS_COLS (slået fra som standard).
VIEW_COLS = ('customer', 'match', 'debitor_no', 'product', 'serial', 'instance', 'd_item_end', 'selection', 'owner', 'kam', 'offer',
             'lookup_customer', 'koncern_rel', 'blocked', 'site', 'site_global', 'service', 'description', 'quantity', 'architecture', 'begin_date',
             'n_item_end', 'eos_date', 'contract_expiry', 'exp_month', 'adj_opportunity', 'include_calcs', 'renewal_status',
             'otrr_status', 'otrr_adjusted', 'cancelled', 'qs_status', 'source_table', 'last_import', 'first_import', 'parts',
             'main_no', 'main_billto', 'main_start', 'main_expiry', 'main_status')   # #295 B1: hovedkontrakten (ikke standard)
SPLIT_LABEL = 'Opdelt på flere'   # #253 (designspec 8): Architecture-værdien for en samlet linje i QS-listen og dens kolonnefilter
LIST_DATES = DATE_FIELDS + MAIN_DATES + ('last_import', 'first_import')
LIST_NUMERIC = ('quantity', 'adj_opportunity', 'parts')
LIST_SEARCH = ('debitor_name', 'lookup_customer', 'debitor_no', 'product', 'serial', 'instance', 'owner', 'kam', 'offer',
               'main_no')   # #295 B1: søgning på hovedkontraktens nummer
PAGE = 50
_LIST = {'stamp': None, 'mem': None, 'info': None}
_LIST_LOCK = threading.Lock()


def _dk(v):
    """'ÅÅÅÅ-MM-DD…' -> 'DD-MM-ÅÅÅÅ' (som datoerne i listen); andet uændret."""
    v = str(v or '')[:10]
    return f'{v[8:10]}-{v[5:7]}-{v[:4]}' if periods._d(v) else v


def _plain(state, note, sel_conf, d, pmc_sel, pmc_when, qs_when):
    """Kort forklaring på enkelt dansk (designspec'en afsnit 5) ud fra programmets egne noter."""
    if sel_conf == 'conflict':
        return (f'Servicetilstand: QS {navstate.label(d.get("selection"))} ({_dk(qs_when)}) · PMC {pmc_sel} '
                f'({_dk(pmc_when)}). PMC-arket gælder.')
    if sel_conf == 'qs_optout':
        return 'QS siger Fravalgt, PMC-arket er tomt. QS-værdien bruges ikke.'
    if state == 'matched':
        return 'Koblet til Ciscos linje. Tæller i Fornyelsesoverblikket.'
    note = str(note or '')
    if state == 'unmatched':
        txt = ('Instansnummeret findes ikke i Ciscos seneste data.' if 'Instansnummeret' in note
               else 'Serienummer + produkt findes ikke i Ciscos seneste data.')
    elif state == 'ambiguous':
        # #257 designspec afsnit 5: notens tekst efter, om QS-linjen har et serviceniveau (kun instans-sporet)
        txt = ('To QS-linjer peger på samme Cisco-linje.' if 'QS-linjer' in note
               else 'Flere mulige Cisco-linjer. QS-linjen har intet serviceniveau.' if 'intet serviceniveau' in note
               else 'Flere mulige Cisco-linjer med samme instansnummer og serviceniveau.' if 'serviceniveau' in note
               else 'Flere mulige Cisco-linjer.')
    elif state == 'ids_conflict':
        txt = 'Instans- og serienummer passer ikke sammen.'
    elif state == 'period_other':
        # #253 designspec afsnit 9 (ejerens ja 06-11-2026 – kun tekst): "Tidligere/Senere fornyelse (PYRR/FYRR): QS … · Cisco …."
        ds = re.findall(r'\d{4}-\d{2}-\d{2}', note)
        txt = (period_text({'end_iso': ds[0], 'source_table': d.get('source_table')}, ds[1]) if len(ds) >= 2
               else 'Anden fornyelsesperiode end Ciscos.')
    elif state == 'period_unknown':
        txt = 'Slutdato mangler.'
    elif state == 'invalid':
        txt = 'Fejl i linjen: ' + (note[:1].lower() + note[1:] if note else 'ukendt fejl') + '.'
    else:
        txt = note
    return txt + ' Tæller ikke med.'


def _list_build(c, db):
    """Regn matchtilstanden ud for alle QS-linjer (samme regler som overview) og læg dem i en tabel i hukommelsen.
    Intet skrives i programmets database: QS-lageret læses skrivebeskyttet (ATTACH … mode=ro) i én læsning, og kun
    matchtilstand, forklaring og datoer regnes ud i Python – de øvrige felter kopieres af SQLite."""
    cisco = _cisco_rows(c)
    idx = Index(cisco)
    nav, _, _, pmc_when = _pmc_info(c)
    try:
        has_cisco = bool(c.execute('SELECT 1 FROM ccwr_imports LIMIT 1').fetchone())
    except sqlite3.OperationalError:
        has_cisco = False
    mem = sqlite3.connect('file::memory:', uri=True, check_same_thread=False)
    mem.isolation_level = None
    colfilter.register(mem)
    mem.create_function('BLANK', 1, blanks.clean, deterministic=True)   # #252
    mem.execute('ATTACH DATABASE ? AS src', (pathlib.Path(db).resolve().as_uri() + '?mode=ro',))
    mem.execute('BEGIN')   # ét sammenhængende øjebliksbillede af QS-lageret
    imp = mem.execute('SELECT id,filename,imported,row_count FROM src.qs_imports ORDER BY id DESC LIMIT 1').fetchone()
    when = {i: w for i, w in mem.execute('SELECT id,imported FROM src.qs_imports')}
    cols = ['id', 'end_iso', 'last_import', 'first_import', 'instance', 'serial', 'product', 'selection', 'source_table',
            'service'] + list(DATE_FIELDS) + list(MAIN_DATES)   # #257: serviceniveauet indgår i matchet; #295 B1: datoer til visning
    # #253 (R4/R5): antal delrækker fra linjens SENESTE import (den, summen kommer fra). Ingen delrækker = 1 (almindelig linje).
    # v1.63.0: delrækker med alternativnummer (tilbudsalternativer) er ikke en samlet opdeling og tæller ikke her.
    nparts = {}
    for alt in ("AND COALESCE(p.alt_no,'')=''", ''):   # database fra før kolonnen alt_no (skrivebeskyttet – `_setup` har ikke kørt)
        try:
            nparts = dict(mem.execute('SELECT p.line_id, COUNT(*) FROM src.qs_line_parts p JOIN src.qs_lines q ON q.id=p.line_id '
                                      f'AND p.import_id=q.last_import WHERE 1=1 {alt} GROUP BY p.line_id'))
            break
        except sqlite3.OperationalError:   # database fra før #253 (tabellen oprettes ved næste opstart)
            nparts = {}
    items = []
    for r in mem.execute(f'SELECT {",".join(cols)} FROM src.qs_lines ORDER BY id'):
        d = _clean(dict(zip(cols, r)))   # #252
        isos = {f: iso(d[f]) for f in DATE_FIELDS + MAIN_DATES}   # én gang pr. felt (bruges både til fejl og visning)
        d['_iso'] = isos
        d['errors'] = [f'Ugyldig dato i {HEADERS[f]}' for f in DATE_FIELDS if isos[f] is None]
        items.append((d,) + classify(d, idx))
    items = _settle(items)
    mem.execute('CREATE TEMP TABLE k (qs_id INTEGER PRIMARY KEY, rank INTEGER, match TEXT, state TEXT, note TEXT, end_sort TEXT, '
                'sel TEXT, li TEXT, fi TEXT, parts INTEGER, ' + ', '.join(f'i_{f} TEXT' for f in DATE_FIELDS + MAIN_DATES) + ')')
    stats = collections.Counter({k: 0 for k in MATCH_ORDER})
    rank = {k: i for i, k in enumerate(MATCH_ORDER)}
    rows = []
    for d, st, cid, note in items:
        sel_conf, pmc_sel = '', ''
        if st == 'matched':
            pmc_sel = navstate.lookup(nav[0], nav[1], d['instance'], d['serial'])
            sel_conf = selection_conflict(pmc_sel, d['selection'])
        m = 'conflict' if sel_conf else ('matched' if st == 'matched' else 'unmatched' if st == 'unmatched' else 'review')
        stats[m] += 1
        qs_when = when.get(d['last_import'], '')
        isos = d['_iso']
        rows.append([d['id'], rank[m], m, st, _plain(st, note, sel_conf, d, pmc_sel, pmc_when, qs_when), isos['d_item_end'] or '9999',
                     navstate.label(d['selection']) or '', str(qs_when or '')[:10], str(when.get(d['first_import'], '') or '')[:10],
                     max(1, nparts.get(d['id'], 0))] + [isos[f] or '' for f in DATE_FIELDS + MAIN_DATES])
    mem.executemany(f'INSERT INTO k VALUES ({",".join("?" for _ in range(10 + len(DATE_FIELDS + MAIN_DATES)))})', rows)
    vcols = [x for x in VIEW_COLS if x != 'match']
    T_ = lambda e: f"TRIM(COALESCE(BLANK({e}),''))"   # #252: gemte tommarkører vises som tomme felter
    expr = {x: T_('q.' + x) for x in vcols if x in FIELDS}
    expr['customer'] = T_("COALESCE(NULLIF(TRIM(COALESCE(BLANK(q.debitor_name),'')),''),q.lookup_customer)")
    for f in DATE_FIELDS + MAIN_DATES:
        expr[f] = f"COALESCE(NULLIF(k.i_{f},''),{T_('q.' + f)})"
    expr['selection'] = f"COALESCE(NULLIF(k.sel,''),{T_('q.selection')})"
    expr['last_import'], expr['first_import'] = 'k.li', 'k.fi'
    expr['parts'] = 'k.parts'
    expr['architecture'] = f"CASE WHEN k.parts>1 THEN '{SPLIT_LABEL}' ELSE {T_('q.architecture')} END"   # #253: samlet linje
    search = 'UNICODE_CASEFOLD(' + "||' '||".join(f"COALESCE(BLANK(q.{x}),'')" for x in LIST_SEARCH) + ')'
    mem.execute('CREATE TABLE main.v AS SELECT k.qs_id AS rid, k.qs_id AS qs_id, k.rank AS rank, k.match AS match, k.state AS state, '
                'k.note AS note, k.end_sort AS end_sort, ' + search + ' AS search, ' +
                ', '.join(f'{expr[x]} AS {x}' for x in vcols) + ' FROM src.qs_lines q JOIN k ON k.qs_id=q.id')
    mem.execute('COMMIT')
    mem.execute('DETACH DATABASE src')
    mem.execute('DROP TABLE k')
    mem.execute('CREATE INDEX v_default ON v(rank, end_sort, rid)')   # standardrækkefølgen (også sidste side)
    mem.execute('CREATE UNIQUE INDEX v_rid ON v(rid)')
    stats['lines'] = len(items)
    # #253 (designspec 8): importlinjen – QS-linjer i den seneste import og heraf samlede (nøgletallene er uændrede)
    latest = [d for d, *_ in items if imp and d['last_import'] == imp[0]]
    info = {'import': {'id': imp[0], 'filename': imp[1], 'imported': imp[2], 'rows': imp[3], 'lines': len(latest),
                       'split': sum(1 for d in latest if nparts.get(d['id'], 0) > 1)} if imp else None,
            'stats': dict(stats), 'cisco': has_cisco or bool(cisco)}
    return mem, info


def _ro(db):
    """Skrivebeskyttet forbindelse til programmets database (QS-listen må aldrig skrive – review af PR #216, AFL-216-5)."""
    return sqlite3.connect(pathlib.Path(db).resolve().as_uri() + '?mode=ro', uri=True, timeout=30)


def _cisco_stale(c):
    """True, når Fornyelsesoverblikkets Cisco-linjer (renewal_rows) ikke er bygget på den seneste CCW-R-import. Kun læsning.
    Matchningen bruger de linjer, overblikket senest har bygget; de bygges igen, når Fornyelsesoverblikket åbnes."""
    import renewal
    try:
        have = (c.execute("SELECT v FROM renewal_meta WHERE k='fp'").fetchone() or [''])[0] or ''
        now = renewal._fingerprint(c)
    except sqlite3.OperationalError:
        return True
    a, b = have.split('|'), now.split('|')
    return len(a) < 2 or a[:2] != b[:2]   # version og seneste CCW-R-import


def _list_view(db):
    """(tabel i hukommelsen, oplysninger). Bygges kun igen, når QS-, PMC- eller CCW-R-data eller overblikket er ændret.
    Kun aflæsning: ingen renewal.rebuild (den kan skrive) og ingen setup – forbindelsen er skrivebeskyttet."""
    c = _ro(db)
    try:
        try:
            rfp = (c.execute("SELECT v FROM renewal_meta WHERE k='fp'").fetchone() or [''])[0]
        except sqlite3.OperationalError:
            rfp = ''
        stamp = str(db) + '|' + _fp(c) + '|' + str(rfp)
        stale = _cisco_stale(c)
        if _LIST['stamp'] == stamp:
            _LIST['info']['stale'] = stale
            return _LIST['mem'], _LIST['info']
        try:
            mem, info = _list_build(c, db)
        except sqlite3.OperationalError:   # QS-lageret findes ikke endnu (ingen tabeller) – intet at vise
            mem = sqlite3.connect(':memory:', check_same_thread=False)
            colfilter.register(mem)
            mem.execute('CREATE TABLE v (rid INTEGER PRIMARY KEY, qs_id INTEGER, rank INTEGER, match TEXT, state TEXT, note TEXT, '
                        'end_sort TEXT, search TEXT, ' + ', '.join(f'{k} TEXT' for k in VIEW_COLS if k != 'match') + ')')
            info = {'import': None, 'stats': {**{k: 0 for k in MATCH_ORDER}, 'lines': 0}, 'cisco': False}
        info['stale'] = stale
    finally:
        c.close()
    old = _LIST['mem']
    _LIST.update(stamp=stamp, mem=mem, info=info)
    if old is not None:
        old.close()
    return mem, info


LIST_EXPR = {k: k for k in VIEW_COLS}
# Kolonnefilteret på Matchtilstand arbejder på de danske navne (dem, brugeren ser og vælger)
LIST_EXPR['match'] = 'CASE match ' + ' '.join(f"WHEN '{k}' THEN '{v}'" for k, v in MATCH_LABELS.items()) + ' END'


def _list_where(args, skip=None):
    clauses, params = [], []
    q = str(args.get('q') or '').strip().casefold()
    if q:
        clauses.append('instr(search, ?) > 0')
        params.append(q[:200])
    m = str(args.get('match') or '')
    if m in MATCH_ORDER:
        clauses.append('match=?')
        params.append(m)
    exp = str(args.get('expiry') or '')
    if exp:
        today = datetime.date.today()
        if exp == 'expired':
            clauses.append("end_sort<>'9999' AND end_sort<?")
            params.append(today.isoformat())
        elif exp.isdigit():
            clauses.append("end_sort<>'9999' AND end_sort>=? AND end_sort<=?")
            params += [today.isoformat(), (today + datetime.timedelta(days=int(exp))).isoformat()]
    cf = colfilter.parse(args.get('cf', ''), VIEW_COLS)
    cl, pa = colfilter.sql(cf, LIST_EXPR, skip=skip)
    clauses += cl
    params += pa
    return (' WHERE ' + ' AND '.join(clauses)) if clauses else '', params


def list_lines(db, args):
    """Én side (50 linjer) af QS-listen med søgning, Matchtilstand, Slutdato, kolonnefiltre og sortering – alt på serveren.
    Nøgletallene gælder hele QS-lageret og følger ikke filtrene."""
    with _LIST_LOCK:
        mem, info = _list_view(db)
        if not info['import']:
            return {'import': None, 'stats': info['stats'], 'cisco': info['cisco'], 'stale': info.get('stale', False), 'rows': [],
                    'total': 0, 'offset': 0, 'match_labels': MATCH_LABELS}
        where, params = _list_where(args)
        sort, direction = str(args.get('sort') or ''), 'desc' if args.get('dir') == 'desc' else 'asc'
        if sort == 'match':
            order = f'rank {"DESC" if direction == "desc" else "ASC"}, end_sort, rid'
        elif sort in VIEW_COLS:
            order = colfilter.order(sort, direction, numeric=sort in LIST_NUMERIC) + ', rid'
        else:
            order = 'rank, end_sort, rid'   # designspec: vigtigste matchtilstand først, derefter ældste slutdato
        total = mem.execute('SELECT COUNT(*) FROM v' + where, params).fetchone()[0]
        try:
            offset = max(0, int(args.get('offset') or 0))
        except ValueError:
            offset = 0
        page = colfilter.page_limit(args, PAGE)   # #222 del 2: Linjer pr. side
        if offset >= total:
            offset = max(0, (total - 1) // page * page)
        cur = mem.execute(f'SELECT * FROM v{where} ORDER BY {order} LIMIT {page} OFFSET ?', params + [offset])
        names = [x[0] for x in cur.description]
        rows = []
        for r in cur.fetchall():
            x = dict(zip(names, r))
            x.pop('search', None)
            x.pop('end_sort', None)
            x['match_label'] = MATCH_LABELS[x['match']]
            rows.append(x)
    return {'import': info['import'], 'stats': info['stats'], 'cisco': info['cisco'], 'stale': info.get('stale', False),
            'rows': rows, 'total': total, 'offset': offset, 'match_labels': MATCH_LABELS}


def list_values(db, args):
    """Værdier til en kolonnes filter (samme afgrænsning som listen, uden kolonnens eget filter)."""
    col = str(args.get('col') or '')
    if col not in VIEW_COLS:
        raise ValueError('Ukendt kolonne')
    with _LIST_LOCK:
        mem, _ = _list_view(db)
        where, params = _list_where(args, skip=col)
        if col == 'match':
            # Vises med de danske navne i vigtighedsorden
            n = collections.Counter(dict(mem.execute('SELECT match,COUNT(*) FROM v' + where + ' GROUP BY match', params).fetchall()))
            vals = [{'v': MATCH_LABELS[k], 'n': n[k]} for k in MATCH_ORDER if n.get(k)]
            return {'values': vals, 'more': False, 'distinct': len(vals)}
        return colfilter.sql_values(mem, 'FROM v' + where, params, LIST_EXPR[col], str(args.get('search') or '').strip()[:200])


def line_parts(db, qs_id):
    """#253 (designspec 8): delrækkerne bag én samlet QS-linje – fra linjens seneste import (summen) og fra tidligere importer
    (kun sporbarhed, tæller ikke med i summen). Kun læsning på en skrivebeskyttet forbindelse."""
    try:
        qs_id = int(qs_id)
    except (TypeError, ValueError):
        raise ValueError('Ukendt QS-linje')
    c = _ro(db)
    try:
        line = c.execute('SELECT id,last_import,quantity,adj_opportunity FROM qs_lines WHERE id=?', (qs_id,)).fetchone()
        if not line:
            raise ValueError('Ukendt QS-linje')
        parts = []
        # v1.55.2: en database fra før kolonnen otrr_adjusted (skrivebeskyttet – `_setup` har ikke kørt) læses uden den
        for otrr in ('p.otrr_adjusted', "''"):
            try:
                parts = c.execute('SELECT p.import_id,i.filename,i.imported,p.row_number,p.architecture,p.quantity,p.adj_opportunity,'
                                  f'p.source_table,{otrr} FROM qs_line_parts p LEFT JOIN qs_imports i ON i.id=p.import_id WHERE p.line_id=? '
                                  'ORDER BY p.import_id DESC, p.row_number', (qs_id,)).fetchall()
                break
            except sqlite3.OperationalError:
                continue
    finally:
        c.close()
    by = collections.OrderedDict()
    for iid, fn, when, rn, arch, qty, adj, tbl, otrr in parts:
        g = by.setdefault(iid, {'import': {'id': iid, 'filename': fn or '', 'imported': when or ''}, 'parts': []})
        g['parts'].append({'row': rn, 'architecture': arch or '', 'quantity': qty or '', 'adj_opportunity': adj or '',
                           'otrr_adjusted': otrr or '', 'source_table': tbl or ''})
    cur = by.pop(line[1], None)
    return {'id': line[0], 'current': cur, 'sum': {'quantity': blanks.clean(line[2] or ''), 'adj_opportunity': blanks.clean(line[3] or '')},
            'earlier': list(by.values())}


def line_info(db, ident):
    """QS-oplysninger for én linje i Fornyelsesoverblikket (kun når den er sikkert matchet), med tilbudsnr.-historik."""
    with sqlite3.connect(db) as c:
        setup(c)
        r = c.execute('SELECT qs_id FROM renewal_rows WHERE ident=? AND qs_id IS NOT NULL LIMIT 1', (str(ident or ''),)).fetchone()
        if not r:
            return {'qs': None}
        cols = ['id', 'end_iso', 'last_import', 'first_import'] + FIELDS
        d = _clean(dict(zip(cols, c.execute(f'SELECT {",".join(cols)} FROM qs_lines WHERE id=?', (r[0],)).fetchone())))   # #252
        when = {i: w for i, w in c.execute('SELECT id,imported FROM qs_imports WHERE id IN (?,?)', (d['first_import'], d['last_import']))}
        hist = [{'field': LABELS.get(f, HEADERS.get(f, f)), 'old': o, 'new': n, 'changed': ch} for f, o, n, ch in c.execute(
            "SELECT field,old,new,changed FROM qs_field_log WHERE line_id=? AND field IN ('offer','owner','kam','selection') ORDER BY id", (d['id'],))]
    return {'qs': {'owner': d['owner'], 'kam': d['kam'], 'offer': d['offer'], 'selection': navstate.label(d['selection']),
                   'adj_opportunity': d['adj_opportunity'], 'debitor_name': d['debitor_name'], 'end': d['end_iso'],
                   'imported': when.get(d['last_import'], ''), 'first_imported': when.get(d['first_import'], ''), 'history': hist}}


def kam_map(c):
    """#66: KAM fra QS for sikkert matchede Cisco-linjer: {Cisco-linjens ident: KAM}. Bundet til den matchede linje
    (renewal_rows.qs_id) – et delt serienummer kan ikke føre KAM videre til en anden linje (gennemgang af PR #69).
    Tom QS-celle -> ingen nøgle (PMC-arkets KAM bruges som hidtil). Bruges af KAM-pakken og EA Finder."""
    out = {}
    try:
        for ident, kam in c.execute("SELECT r.ident,q.kam FROM renewal_rows r JOIN qs_lines q ON q.id=r.qs_id "
                                    "WHERE r.src='cisco' AND TRIM(COALESCE(q.kam,''))<>'' AND COALESCE(r.ident,'')<>''"):
            if blanks.clean(kam.strip()):   # #252: gemt "-" = ingen KAM (PMC-arkets KAM bruges som hidtil)
                out.setdefault(ident, kam.strip())
    except sqlite3.OperationalError:
        pass
    return out


def kam_lookup(kmap, instance, serial, product):
    """KAM fra QS for netop denne Cisco-linje (samme ident som i Fornyelsesoverblikket) – ingen fallback på serienummer."""
    ident = history.ident(instance, serial, product)
    return kmap.get(ident, '') if ident else ''
