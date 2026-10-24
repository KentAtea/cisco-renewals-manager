"""v1.26.0 (issue #32): lokal Excel-import af EA-data – forhåndsvisning før noget gemmes.

Understøtter de to formater fra EA-teamet (EA Account Mapping og Kunde attackliste FY27) uden faste kolonnebogstaver:
* Alle faner læses – også skjulte – og alle rækker, også skjulte/filtrerede (filtre er kun visning i Excel).
* Tabeller findes ud fra overskrifter (mindst to kendte overskrifter i en række). Flere tabeller/sektioner pr. fane.
* Generiske tomme "Kolonne1"/"Column1"-overskrifter ignoreres; arkets dimension (fx en referencetabel til XFD) bruges ikke.
* Kun gemte celleværdier læses – formler, makroer og eksterne links afvikles aldrig.

Regler (issue #32):
* Én aftale pr. Subscription ID på tværs af faner – med kilde (fil/fane/række) og konflikter, der kræver et valg.
* Genimport er idempotent: aftaler på Subscription ID, kunder på kundenavn fra tidligere importer, muligheder på et
  fingeraftryk af kildeværdierne. Ved tvivl (fx en manuel kunde med samme navn) skal brugeren vælge.
* Manuelle kunder, noter, opgaver og manuelt ændrede felter bevares. Poster, der mangler i en ny fil, slettes ikke.
* Fælles Cisco-/Renewal-data (sub_rows m.fl.) ændres aldrig; modstrid vises kun.
* Next TF som månedsnavn (TEXT(slutdato,"MMMM")) er ikke en dato. Days Until Renewal genberegnes ved visning.
  "Udløb minus 18 måneder" kontrolleres mod slutdatoen.
* Skjult Salg-fane gemmes som separat kilde til kontrol – ingen omsætning beregnes ud fra den.
* Umbrella: mulige totalrækker foreslås til kontrol og tælles ikke med. FY/FQ er ikke en præcis udløbsdato.
"""
import datetime
import io
import json
import re
import sqlite3
import threading
import time
import uuid
import zipfile
import posixpath
import xml.etree.ElementTree as ET

import dktime
import ea_accounts as eaa

MAX_BYTES = 40_000_000
MAX_SHEETS = 120
MAX_ROWS = 300_000
NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
      'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
PREVIEW_TTL = 3600
_previews = {}
_lock = threading.Lock()


def _h(s):
    s = str(s or '').strip().casefold().replace('\n', ' ')
    s = re.sub(r'[^0-9a-zæøå/+ -]', ' ', s)
    s = re.sub(r'\s*/\s*', '/', s)        # "Note / lead type" = "note/lead type"
    return ' '.join(s.replace('-', ' ').split())


# kanonisk felt -> overskrifter (normaliseret med _h)
ALIASES = {
    'customer': ['end customer', 'kundenavn', 'kunde', 'customer', 'customer name', 'end customer name', 'sav name', 'sav navn', 'slutkunde'],
    'owner': ['account owner', 'ansvarlig', 'owner', 'ea ansvarlig', 'account owner/ansvarlig', 'ansvarlig sælger'],
    'sub_id': ['subscription id', 'subscription', 'subscription id/contract number', 'sub id', 'subscription nr'],
    'end': ['end date', 'slutdato', 'udløbsdato', 'contract end date'],
    'start': ['start date', 'startdato'],
    'renewal': ['renewal date', 'fornyelsesdato'],
    'next_tf': ['next tf', 'next true forward', 'næste tf', 'next true forward date', 'next tf date', 'nex tf date', 'nex tf'],
    'contract_status': ['contract status', 'kontraktstatus'],
    'status': ['status'],
    'activity_status': ['activity status', 'aktivitetsstatus'],
    'upsell': ['upsell opportunities', 'upsell', 'upsell oppotunities', 'upsell opportunity', 'upsell oppotunity'],
    'attack_prio': ['attack prio', 'attack priority', 'attack prioritet', 'prio'],
    'next_meeting': ['next qbr/meeting', 'next qbr', 'next meeting', 'næste møde', 'next qbr meeting'],
    'next_step': ['next step', 'næste skridt', 'næste step'],
    'notes': ['info', 'noter', 'info/noter', 'notes', 'kommentar', 'bemærkninger', 'note'],
    'adoption': ['adoption stage', 'adoption'],
    'license_manager': ['license manager', 'licensmanager', 'licens manager', 'licensemanager'],
    'service_contact': ['servicekontakt', 'service kontakt', 'service contact', 'service contactp', 'service contact person', 'servicekontaktperson'],
    'atea_kam': ['atea kam'],
    'network_specialist': ['netværksspecialist', 'network specialist'],
    'cisco_kam': ['cisco kam'],
    'renewal_teaming': ['renewal teaming'],
    'digital_consent': ['digital consent'],
    'segment': ['segment', 'cisco segment'],
    'focus': ['type', 'fokus', 'type/fokus', 'focus', 'opportunity type'],
    'title': ['mulighed', 'opportunity', 'opportunity name', 'titel'],
    'portfolio': ['portfolio', 'portefølje', 'opportunity portfolio'],
    'lead_type': ['lead type', 'leadtype', 'note/lead type', 'note/leadtype'],
    'sales_price': ['salgspris', 'sales price'],
    'booked_value': ['booket værdi', 'booked value'],
    'db': ['db'],
    'dg': ['dg'],
    'kickback': ['kickback usd', 'kickback'],
    'offer': ['offer name', 'offer'],
    'initial_term': ['initial term'],
    'currency': ['currency', 'valuta'],
    'monthly': ['monthly charge'],
    'tf_overage': ['tf overage'],
    'buying_program': ['buying program id'],
    'days_until_renewal': ['days until renewal'],
    'contacts': ['kontakter', 'contacts', 'kontaktpersoner'],
    'smart_account': ['smart account', 'smart account name'],
    'renewal_manager': ['renewal manager'],
    'renewal_manager_email': ['renewal manager email', 'renewal manager e mail'],
    'proposal_id': ['proposal id'],
    'eg_anniversary': ['exceptional growth anniversary', 'tf eligible', 'exceptional growth anniversary/tf eligible', 'exceptional growth tf eligible'],
    'renewal_teaming_deal': ['renewal teaming deal', 'nyt deal id fra renewal teaming godkendt', 'renewal teaming deal id'],
    'end_minus_18': ['udløb minus 18 måneder', 'end date 18 months', 'udløb 18 mdr', 'udløb minus 18 mdr', 'end date minus 18 måneder',
                     'end date minus 18 months'],
    # v1.26.3: overskrifter fra den rigtige "EA team - Account Mapping FY27"-fil (ejerens import 22-10-2026)
    'customer_focus': ['kunde fokus', 'kundefokus', 'customer focus'],
    'status_info': ['status info'],            # "Status :: info"
    'status_info2': ['status info2'],          # "Status :: info2"
    'atea_network_sa': ['atea netværk sa', 'atea netværks sa', 'atea network sa'],
    'ea_status': ['ea status'],
    'agreement_today': ['agreement today'],
    'order_submitted': ['order submitted date'],
    'service_contact_name': ['service to contact name'],
    'service_contact_email': ['service to contact email'],
    'service_contact_phone': ['service to contact phone'],
    'contact_name': ['end customer contact name'],
    'contact_email': ['end customer contact email'],
    'contact_phone': ['end customer contact phone'],
    'product': ['produktbeskrivelse', 'product description', 'produkt beskrivelse', 'product'],
    'fy': ['fy/fq', 'fy', 'fq', 'udløb fy/fq', 'expiry fy/fq', 'fiscal quarter', 'covered line end date fy fq', 'covered line end date fy/fq',
           'covered line end date fyfq'],
    'partner': ['partner', 'service bill to partner name', 'bill to partner name', 'bill to partner'],
    'qty': ['antal', 'quantity', 'qty', 'sum af item quantity', 'sum of item quantity', 'item quantity'],
}
_LOOKUP = {_h(a): f for f, al in ALIASES.items() for a in al}
_GENERIC = re.compile(r'^(kolonne|column|felt|field)\s*\d*$')
LABELS = {'customer': 'Kunde', 'owner': 'Ansvarlig', 'sub_id': 'Subscription ID', 'end': 'Slutdato', 'start': 'Startdato', 'renewal': 'Renewal Date',
          'focus': 'Type/fokus', 'title': 'Mulighed', 'portfolio': 'Portfolio', 'product': 'Produktbeskrivelse', 'fy': 'FY/FQ', 'qty': 'Antal',
          'next_tf': 'Next True Forward', 'offer': 'Offer Name', 'status': 'Status', 'currency': 'Valuta', 'monthly': 'Monthly Charge',
          'initial_term': 'Initial Term', 'attack_prio': 'Attack Prio', 'contract_status': 'Contract Status', 'activity_status': 'Activity Status',
          'upsell': 'Upsell Opportunities', 'next_meeting': 'Næste QBR/møde', 'next_step': 'Næste skridt', 'notes': 'Info/noter', 'adoption': 'Adoption stage',
          'license_manager': 'License Manager', 'service_contact': 'Servicekontakt', 'atea_kam': 'Atea KAM', 'network_specialist': 'Netværksspecialist',
          'cisco_kam': 'Cisco KAM', 'renewal_teaming': 'Renewal Teaming', 'digital_consent': 'Digital Consent', 'contacts': 'Kontakter',
          'customer_focus': 'Kunde fokus', 'status_info': 'Status :: info', 'status_info2': 'Status :: info2', 'atea_network_sa': 'Atea Netværk SA',
          'ea_status': 'EA Status', 'agreement_today': 'Agreement today', 'smart_account': 'Smart Account Name',
          'renewal_teaming_deal': 'Nyt deal ID fra Renewal Teaming', 'end_minus_18': 'Udløb minus 18 måneder', 'order_submitted': 'Order Submitted Date',
          'service_contact_name': 'Service To Contact Name', 'service_contact_email': 'Service To Contact Email', 'service_contact_phone': 'Service To Contact Phone',
          'contact_name': 'End Customer Contact Name', 'contact_email': 'End Customer Contact Email', 'contact_phone': 'End Customer Contact Phone',
          'renewal_manager_email': 'Renewal Manager Email', 'eg_anniversary': 'Exceptional Growth TF Eligible', 'segment': 'Segment',
          'lead_type': 'Lead type', 'sales_price': 'Salgspris', 'booked_value': 'Booket værdi'}
AGREEMENT_FIELDS = ('customer', 'owner', 'offer', 'status', 'start', 'end', 'renewal', 'next_tf', 'initial_term', 'currency', 'monthly')
# Oplysninger om kunden (én værdi pr. kunde – forskellige værdier for samme kunde giver en konflikt, der skal vælges).
MAPPING_FIELDS = ('attack_prio', 'activity_status', 'upsell', 'next_meeting', 'next_step', 'notes', 'adoption', 'license_manager',
                  'service_contact', 'atea_kam', 'network_specialist', 'cisco_kam', 'renewal_teaming', 'digital_consent', 'contacts',
                  'customer_focus', 'status_info', 'status_info2', 'atea_network_sa')
# v1.26.3: oplysninger, der hører til én aftale – ikke til kunden. En kunde kan have flere aftaler med hver sin udløbsdato, så hver
# række i Account Mapping gemmes som sin egen registrering med kilde (eaa_mapregs) i stedet for at tvinge et valg mellem datoerne.
REG_FIELDS = ('end', 'next_tf', 'contract_status', 'smart_account', 'renewal_teaming_deal')
# Felter, en tabel af typen skal have for at være brugbar. Mangler et af dem, eller findes ukendte kolonner med indhold, skal brugeren
# udtrykkeligt bekræfte importen (review af PR #43: en delvist genkendt fil må ikke ligne en fuldt korrekt import).
# v1.26.3: i pipelineområderne bruger EA-teamet "Attack Prio" som type/fokus.
ESSENTIAL = {'agreement': (('sub_id',), ('customer',), ('end', 'renewal')), 'opp': (('customer',), ('focus', 'title', 'portfolio', 'attack_prio')),
             'mapping': (('customer',),), 'umbrella': (('customer',), ('product',), ('fy',), ('qty',))}
_SECTION = re.compile(r'^(pipeline|active target accounts?|target accounts?|opportunit(y|ies)|muligheder)\b')
MONTHS = {m: i for i, m in enumerate(['januar', 'februar', 'marts', 'april', 'maj', 'juni', 'juli', 'august', 'september', 'oktober', 'november', 'december'], 1)}
MONTHS.update({m: i for i, m in enumerate(['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'], 1)})
MON3 = {m[:3]: i for m, i in MONTHS.items()}


# ---------------------------------------------------------------- Excel-læser
def _col(ref):
    n = 0
    for ch in ref or '':
        if 'A' <= ch <= 'Z':
            n = n * 26 + ord(ch) - 64
        else:
            break
    return n


def read_workbook(blob):
    """[{name, hidden, rows: [(rownr, {kolonne: værdi})]}] for alle faner. Værdier: str, float eller bool."""
    if not isinstance(blob, (bytes, bytearray)) or not blob:
        raise ValueError('Filen er tom')
    if len(blob) > MAX_BYTES:
        raise ValueError(f'Filen er for stor (højst {MAX_BYTES // 1_000_000} MB)')
    try:
        z = zipfile.ZipFile(io.BytesIO(blob))
    except zipfile.BadZipFile:
        raise ValueError('Filen er ikke en gyldig Excel-fil (.xlsx)')
    with z:
        names = set(z.namelist())
        if 'xl/workbook.xml' not in names or len(names) > 2000:
            raise ValueError('Filen er ikke en gyldig Excel-fil (.xlsx)')
        if sum(i.file_size for i in z.infolist()) > 400_000_000:
            raise ValueError('Excel-filen er for stor, når den pakkes ud')
        strings = []
        if 'xl/sharedStrings.xml' in names:
            with z.open('xl/sharedStrings.xml') as fh:
                for _, el in ET.iterparse(fh):
                    if el.tag.endswith('}si'):
                        strings.append(''.join(t.text or '' for t in el.iter() if t.tag.endswith('}t')))
                        el.clear()
        wb = ET.fromstring(z.read('xl/workbook.xml'))
        rels = {}
        if 'xl/_rels/workbook.xml.rels' in names:
            rels = {r.get('Id'): r.get('Target') for r in ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
        sheets = wb.findall('m:sheets/m:sheet', NS)
        if not sheets:
            raise ValueError('Excel-filen har ingen faner')
        if len(sheets) > MAX_SHEETS:
            raise ValueError('Excel-filen har for mange faner')
        out, total = [], 0
        for sh in sheets:
            target = rels.get(sh.get('{%s}id' % NS['r'])) or ''
            path = target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/' + target)
            rows = []
            if path in names and path.startswith('xl/worksheets/'):
                with z.open(path) as fh:
                    for _, el in ET.iterparse(fh):
                        if not el.tag.endswith('}row'):
                            continue
                        vals, pos = {}, 0
                        for cell in el.findall('m:c', NS):
                            pos += 1
                            idx = _col(cell.get('r')) or pos
                            pos = idx
                            t = cell.get('t')
                            v = cell.find('m:v', NS)
                            if t == 'inlineStr':
                                val = ''.join(x.text or '' for x in cell.iter() if x.tag.endswith('}t'))
                            elif v is None or v.text is None:
                                continue
                            elif t == 's':
                                val = strings[int(v.text)] if v.text.isdigit() and int(v.text) < len(strings) else ''
                            elif t == 'b':
                                val = v.text == '1'
                            elif t in ('str', 'e', 'd'):
                                val = v.text
                            else:
                                try:
                                    val = float(v.text)
                                except ValueError:
                                    val = v.text
                            if isinstance(val, str):
                                val = val.strip()
                                if not val:
                                    continue
                            vals[idx] = val
                        if vals:
                            rows.append((int(el.get('r') or 0), vals))
                            total += 1
                            if total > MAX_ROWS:
                                raise ValueError('Excel-filen har for mange rækker')
                        el.clear()
            out.append({'name': sh.get('name') or '', 'hidden': (sh.get('state') or 'visible') != 'visible', 'rows': rows})
        return out


# ---------------------------------------------------------------- værdier
def text(v):
    if v is None:
        return ''
    if isinstance(v, bool):
        return 'Ja' if v else 'Nej'
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else repr(v)
    return str(v).strip()


def parse_date(v):
    """(iso, status): status 'ok', 'empty', 'month' (kun månedsnavn), 'text' (ikke en dato) eller 'invalid' (ligner en dato,
    men findes ikke)."""
    if v is None or v == '':
        return '', 'empty'
    if isinstance(v, bool):
        return '', 'text'
    if isinstance(v, float):
        if 20000 <= v <= 80000:   # Excel-dato (dage siden 1899-12-30)
            return (datetime.date(1899, 12, 30) + datetime.timedelta(days=int(v))).isoformat(), 'ok'
        return '', 'text'
    s = str(v).strip()
    low = s.casefold().rstrip('.')
    if low in MONTHS:
        return '', 'month'
    m = re.fullmatch(r'(\d{4})-(\d{1,2})-(\d{1,2})(?:[ t].*)?', s)
    d = None
    if m:
        y, mo, da = int(m[1]), int(m[2]), int(m[3])
    else:
        m = re.fullmatch(r'(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})', s)
        if m:
            da, mo, y = int(m[1]), int(m[2]), int(m[3])
            y = y + 2000 if y < 100 else y
        else:
            m = re.fullmatch(r'(\d{1,2})[ .-]([a-zæøå]{3,})[ .-](\d{2,4})', low)
            if m and m[2][:3] in MON3:
                da, mo, y = int(m[1]), MON3[m[2][:3]], int(m[3])
                y = y + 2000 if y < 100 else y
            else:
                return '', 'text'
    try:
        d = datetime.date(y, mo, da)
    except ValueError:
        return '', 'invalid'
    if not 1990 <= d.year <= 2100:
        return '', 'invalid'
    return d.isoformat(), 'ok'


# ---------------------------------------------------------------- tabeller
def _header_map(vals):
    """(felter, ukendte, dubletter). En kendt overskrift, hvis felt allerede er brugt i rækken (fx både "Info" og "Kommentar"),
    er ikke ukendt: værdien gemmes som original under overskriften (v1.26.3)."""
    m, unknown, dups = {}, [], []
    for col, v in vals.items():
        if not isinstance(v, str):
            continue
        h = _h(v)
        if not h or _GENERIC.match(h):
            continue
        f = _LOOKUP.get(h)
        if f and f not in m.values():
            m[col] = f
        elif f:
            dups.append((col, v))
        else:
            unknown.append((col, v))
    return m, unknown, dups


_PLACEHOLDER = {'-', '–', '—', '0', 'false', 'true', 'falsk', 'sand', 'nej', 'ja', 'n/a', 'na', '#n/a', '#i/t', 'tbd', '?'}


def _blankish(v):
    """Værdi uden selvstændigt indhold: afkrydsningsfelt (sand/falsk) eller pladsholder fra en skabelonrække."""
    if v is None or isinstance(v, bool):
        return True
    if isinstance(v, float):
        return v == 0
    return str(v).strip().casefold() in _PLACEHOLDER or not str(v).strip()


def _blank_row(vals):
    return all(_blankish(v) for v in vals.values())


def _classify(fields, sheet, section):
    f = set(fields)
    sl, sec = _h(sheet), _h(section)
    if 'sub_id' in f:
        return 'agreement'
    if 'umbrella' in sl or ('product' in f and ('fy' in f or 'qty' in f or 'partner' in f)):
        return 'umbrella'
    if 'customer' in f and ('pipeline' in sec or f & {'focus', 'sales_price', 'portfolio', 'lead_type', 'booked_value', 'kickback', 'title'}):
        return 'opp'
    if 'customer' in f and f & {'attack_prio', 'activity_status', 'next_step', 'next_meeting', 'adoption', 'contract_status', 'license_manager', 'atea_kam',
                                'cisco_kam', 'digital_consent', 'upsell', 'renewal_teaming', 'next_tf', 'end'}:
        return 'mapping'
    return ''


def tables(sheets):
    """Find tabeller i alle faner. Returnerer (tabeller, fane-oplysninger)."""
    found, info = [], []
    for sh in sheets:
        name, rows = sh['name'], sh['rows']
        sinfo = {'name': name, 'hidden': sh['hidden'], 'rows': len(rows), 'tables': [], 'note': ''}
        if _h(name) == 'salg':
            hdr = next(((i, r) for i, r in enumerate(rows) if sum(isinstance(v, str) for v in r[1].values()) >= 2), None)
            cols = {c: text(v) for c, v in hdr[1][1].items()} if hdr else {}
            data = [{'rownum': rn, 'values': {cols.get(c, f'kolonne {c}'): text(v) for c, v in vals.items()}} for rn, vals in (rows[hdr[0] + 1:] if hdr else rows)]
            found.append({'type': 'salg', 'sheet': name, 'hidden': sh['hidden'], 'section': '', 'rows': data, 'unknown': []})
            sinfo['tables'].append({'type': 'salg', 'rows': len(data), 'section': ''})
            sinfo['note'] = 'Skjult salgsfane: gemmes som separat kilde til kontrol. Aktualitet er uafklaret – der beregnes ingen omsætning.' if sh['hidden'] else \
                'Salgsfane: gemmes som separat kilde til kontrol – der beregnes ingen omsætning.'
            info.append(sinfo)
            continue
        cur, section, last = None, '', 0
        maps = [_header_map(vals) for _, vals in rows]
        loose = []        # rækker med data, der ikke hører til en genkendt tabel – må aldrig forsvinde i stilhed
        blank = 0         # v1.26.3: tomme skabelonrækker/afkrydsningsfelter uden indhold – ufarlige, tælles kun
        for i, (rn, vals) in enumerate(rows):
            gap, last = rn - last > 1, rn
            hm, unknown, dups = maps[i]
            if len(hm) >= 2:
                typ = _classify(hm.values(), name, section)
                have = set(hm.values())
                missing = [' eller '.join(LABELS.get(x, x) for x in grp) for grp in ESSENTIAL.get(typ, ()) if not have & set(grp)]
                names = {c: text(v) for c, v in vals.items() if isinstance(v, str)}
                cur = {'type': typ, 'sheet': name, 'hidden': sh['hidden'], 'section': section, 'header_row': rn, 'map': hm, 'names': names,
                       'unknown': [u[1] for u in unknown], 'unknown_cols': {u[0]: u[1] for u in unknown}, 'dups': [d[1] for d in dups],
                       'missing': missing, 'rows': [], 'filled': {}, 'blank': 0}
                found.append(cur)
                continue
            if _blank_row(vals):
                # Afkrydsningsfelter eller pladsholdere uden kunde eller anden tekst (fx skabelonens tomme rækker)
                blank += 1
                if cur is not None:
                    cur['blank'] += 1
                continue
            strs = [v for v in vals.values() if isinstance(v, str)]
            # Sektionstitel, fx "Active Target Accounts" eller "Pipeline" – også fordelt over flere celler ("Pipeline" + "FY27").
            # Inde i en allerede genkendt tabel er en række kun en titel, hvis næste række er en ny overskriftsrække; ellers er
            # den en almindelig datarække (fx portfolio "Pipeline Security"). Review af PR #43.
            keyword = any(_SECTION.match(_h(x)) for x in strs)
            short = strs and len(strs) == len(vals) and all(len(x) < 80 for x in strs) and ((keyword and len(vals) <= 3) or len(vals) == 1)
            next_is_header = i + 1 < len(rows) and len(maps[i + 1][0]) >= 2
            if short and (cur is None or next_is_header):
                section = ' · '.join(strs)
                cur = None
                continue
            if short and gap:
                # Ligner en titel efter en tom række, men der følger ingen ny tabel: hverken titel eller sikker datarække.
                # Vises som en løs række, der skal bekræftes (bliver ikke til en kunde med navnet "Pipeline").
                loose.append({'rownum': rn, 'values': {f'kolonne {c}': text(v) for c, v in vals.items()}})
                continue
            if cur is None:
                loose.append({'rownum': rn, 'values': {f'kolonne {c}': text(v) for c, v in vals.items()}})
                continue
            rec = {cur['map'][c]: v for c, v in vals.items() if c in cur['map']}
            extra = {}
            for c, v in vals.items():
                if c not in cur['map']:
                    extra[cur['names'].get(c) or f'kolonne {c}'] = text(v)     # under overskriften, så den kan genkendes
            if not any(text(v) for v in rec.values()):
                if any(extra.values()):
                    loose.append({'rownum': rn, 'values': extra})
                continue
            for c, v in vals.items():
                if not _blankish(v):
                    cur['filled'].setdefault(c, []).append(rn)
            cur['rows'].append({'rownum': rn, 'values': rec, 'extra': extra})
        if loose:
            found.append({'type': 'loose', 'sheet': name, 'hidden': sh['hidden'], 'section': '', 'rows': loose, 'unknown': [], 'missing': []})
        for t in found:
            if t['sheet'] == name and t['type'] != 'salg':
                sinfo['tables'].append({'type': t['type'] or 'ukendt', 'section': t['section'], 'rows': len(t['rows']), 'header_row': t.get('header_row'),
                                        'unknown_columns': t['unknown'][:30], 'missing_fields': t.get('missing', []) if t['rows'] else []})
        sinfo['blank_rows'] = blank
        if not rows:
            sinfo['note'] = 'Tom fane (fx skabelon) – intet at importere.'
        elif not sinfo['tables']:
            sinfo['note'] = 'Ingen genkendte tabeller (mindst to kendte overskrifter i en række).' if not blank else \
                f'Kun {blank} tomme skabelonrækker/afkrydsningsfelter uden kunde – intet at importere.'
        elif blank:
            sinfo['note'] = f'{blank} tomme skabelonrækker/afkrydsningsfelter uden kunde er sprunget over (ufarligt).'
        info.append(sinfo)
    return found, info


def detect_format(sheets):
    names = {_h(s['name']) for s in sheets}
    if any(n.startswith('samlet overblik') or n.startswith('farming') or n == 'renewal prio' for n in names):
        return 'B', 'Kunde attackliste FY27'
    if any(n in ('umbrella attack', 'attackliste data', 'template overview') for n in names):
        return 'A', 'EA Account Mapping'
    return '', 'Ukendt format – tabeller findes ud fra overskrifterne'


# ---------------------------------------------------------------- plan (forhåndsvisning)
def ckey(name):
    """Kundens nøgle i én fil: præcis samme navn (uden forskel på store/små bogstaver og mellemrum). Virksomhedsform og
    tegn fjernes IKKE – "A/S" og "ApS" er forskellige navne. eaa.norm() bruges kun til at foreslå mulige dubletter."""
    return ' '.join(text(name).casefold().split())


def _src(filename, t, row, imported):
    return {'file': filename, 'sheet': t['sheet'], 'row': row['rownum'], 'section': t['section'], 'imported': imported, 'table': t.get('header_row')}


def _src_text(src):
    try:
        x = json.loads(src) if isinstance(src, str) else (src or {})
    except ValueError:
        x = {}
    return f"{x.get('file', '')} · {x.get('sheet', '')} række {x.get('row', '')}".strip(' ·') or 'importeret'


def _total_row(rec):
    cust = text(rec.get('customer')).casefold()
    prod = text(rec.get('product'))
    return ('total' in cust or 'i alt' in cust or 'total' in prod.casefold()) or (not prod and not text(rec.get('fy')) and text(rec.get('qty')) != '')


def build_plan(db, blob, filename, scope='real'):
    scope = eaa._scope(scope)
    filename = str(filename or 'fil.xlsx')[:200]
    if not filename.lower().endswith('.xlsx'):
        raise ValueError('Vælg en Excel-fil (.xlsx)')
    sheets = read_workbook(blob)
    found, info = tables(sheets)
    fmt, fmt_label = detect_format(sheets)
    imported = dktime.now().isoformat(timespec='seconds')
    errors, warnings, totals = [], [], []
    today = dktime.today()

    # ---- indsamling pr. post
    custs = {}       # ckey -> {name, norm, owners:{owner:[src]}, mapping:{field:{value:[src]}}, sources}
    agrs = {}        # SUB -> {fields:{field:{value:[src]}}, raw:{}, prov:[...]}
    opps, umb, salg, unsupported, regs = [], [], [], [], []
    agr_custs = {}   # SUB -> {kunde-nøgle} i denne fil (sikker reference ved genimport)

    def cust(name, owner, src):
        n = ckey(name)
        x = custs.setdefault(n, {'name': text(name), 'norm': eaa.norm(name), 'owners': {}, 'mapping': {}, 'sources': []})
        if owner:
            x['owners'].setdefault(text(owner), []).append(src)
        x['sources'].append(src)
        return n

    for t in found:
        if t['type'] == 'salg':
            salg.extend({'sheet': t['sheet'], 'rownum': r['rownum'], 'data': r['values']} for r in t['rows'])
            continue
        if t['type'] in ('', 'loose'):
            # Ikke-understøttet tabel eller rækker uden for en genkendt tabel: gemmes kun som original og skal bekræftes
            for r in t['rows']:
                unsupported.append({'sheet': t['sheet'], 'rownum': r['rownum'], 'data': {**{k: text(x) for k, x in r['values'].items()}, **r.get('extra', {})}})
            if t['rows']:
                what = 'en tabel af en type, programmet ikke kan importere' if t['type'] == '' else 'rækker uden for en genkendt tabel'
                warnings.append(f'{t["sheet"]}: {len(t["rows"])} række(r) i {what} (fra række {t["rows"][0]["rownum"]}). '
                                'De bliver ikke til kunder, aftaler eller muligheder – gemmes kun som original til kontrol.')
            continue
        for r in t['rows']:
            v, src = r['values'], _src(filename, t, r, imported)
            where = f"{t['sheet']} række {r['rownum']}"
            if t['type'] == 'agreement':
                sid = text(v.get('sub_id')).upper()
                if not sid:
                    continue
                a = agrs.setdefault(sid, {'fields': {}, 'raw': {}, 'prov': [], 'orig': text(v.get('sub_id'))})   # nøgle uden forskel på store/små bogstaver
                a['prov'].append({**src, 'values': {k: text(x) for k, x in v.items()}})
                for k, x in v.items():
                    if k in ('end', 'start', 'renewal', 'next_tf'):
                        iso, st = parse_date(x)
                        if st == 'invalid':
                            errors.append(f'{where}: ugyldig dato i {LABELS.get(k, k)} ({text(x)})')
                            continue
                        if st == 'month':
                            warnings.append(f'{where}: {LABELS.get(k, k)} er et månedsnavn ({text(x)}) – ikke en dato. Gemmes som original, ikke som dato.')
                            a['raw'][k + '_raw'] = text(x)
                            continue
                        if st == 'text':
                            warnings.append(f'{where}: {LABELS.get(k, k)} er ikke en dato ({text(x)}) – gemmes som original.')
                            a['raw'][k + '_raw'] = text(x)
                            continue
                        x = iso
                    if k in AGREEMENT_FIELDS:
                        if text(x):
                            a['fields'].setdefault(k, {}).setdefault(text(x), []).append(src)
                    elif k in ('end_minus_18', 'order_submitted'):
                        iso, st = parse_date(x)
                        a['raw'].setdefault(k, iso or text(x))
                    elif k != 'sub_id':
                        a['raw'].setdefault(k, text(x))
                a['raw'].update({kk: vv for kk, vv in r['extra'].items() if vv})
                if v.get('customer'):
                    agr_custs.setdefault(sid, set()).add(cust(v['customer'], v.get('owner'), src))
            elif t['type'] == 'opp':
                if not text(v.get('customer')):
                    if not all(_blankish(x) for x in v.values()):
                        warnings.append(f'{where}: mulighed uden kunde – springes over.')
                    continue
                n = cust(v['customer'], None, src)
                opps.append({'cust': n, 'values': {k: text(x) for k, x in v.items()}, 'extra': r['extra'], 'src': src, 'where': where})
            elif t['type'] == 'mapping':
                if not text(v.get('customer')):
                    if not all(_blankish(x) for x in v.values()):
                        warnings.append(f'{where}: række med oplysninger, men uden kunde – springes over.')
                    continue
                n = cust(v['customer'], v.get('owner'), src)
                for k in MAPPING_FIELDS:
                    if k in v and text(v[k]):
                        custs[n]['mapping'].setdefault(k, {}).setdefault(text(v[k]), []).append(src)
                for kk, vv in r['extra'].items():
                    if vv:
                        custs[n]['mapping'].setdefault('_ekstra ' + kk, {}).setdefault(vv, []).append(src)
                # v1.26.3: udløb, Next TF og Contract Status hører til én aftale – hver række er sin egen registrering
                if True:   # hver række gemmes (også uden datoer), så værdier, der varierer pr. række, aldrig går tabt
                    reg = {'cust': n, 'src': src, 'where': where, 'owner': text(v.get('owner')), 'sub_id': text(v.get('sub_id')).upper(),
                           'end': '', 'next_tf': '', 'next_tf_raw': '', 'contract_status': text(v.get('contract_status')),
                           'data': {**{k: text(x) for k, x in v.items() if k not in ('customer', 'owner') and text(x)},
                                    **{kk: vv for kk, vv in r['extra'].items() if vv}}}   # også ekstra kolonner, fx "Kommentar" (review af PR #51)
                    bad = False
                    for k in ('end', 'next_tf'):
                        if not text(v.get(k)):
                            continue
                        iso, st = parse_date(v[k])
                        if st == 'invalid':
                            errors.append(f'{where}: ugyldig dato i {LABELS.get(k, k)} ({text(v[k])})')
                            bad = True
                        elif st == 'ok':
                            reg[k] = reg['data'][k] = iso
                        elif k == 'next_tf':
                            reg['next_tf_raw'] = text(v[k])
                            if st == 'month':
                                warnings.append(f'{where}: Next TF er et månedsnavn ({text(v[k])}) – ikke en dato. Gemmes som original.')
                        else:
                            reg['data']['end_raw'] = text(v[k])
                            warnings.append(f'{where}: {LABELS.get(k, k)} er ikke en dato ({text(v[k])}) – gemmes som original.')
                    if not bad:
                        reg['fp'] = reg_fp(reg)
                        regs.append(reg)
            elif t['type'] == 'umbrella':
                rec = {k: text(x) for k, x in v.items()}
                if _total_row(rec):
                    totals.append({'where': where, 'values': rec})
                    continue
                name = rec.get('customer', '')
                # Hver produktlinje bevares (review af PR #43): ens linjer tælles med et løbenummer i filen, så genimport af samme
                # fil stadig opdaterer de samme poster i stedet for at slå forskellige linjer sammen.
                # Nøglen dannes først ved bekræftelse ud fra den kunde, linjen faktisk kobles til (review af PR #43): så kan
                # "ny kunde" aldrig flytte en eksisterende kundes Umbrella-linje.
                base = '|'.join([rec.get('product', ''), rec.get('fy', ''), rec.get('partner', '')])
                umb.append({'base': base, 'customer_raw': name, 'cust': cust(name, None, src) if name else '', 'product': rec.get('product', ''), 'fy_raw': rec.get('fy', ''),
                            'partner': rec.get('partner', ''), 'qty_raw': rec.get('qty', ''), 'src': src,
                            'raw': {**{k: x for k, x in rec.items() if k not in ('customer', 'product', 'fy', 'partner', 'qty') and x}, **{k: x for k, x in r['extra'].items() if x}}})

    # ---- v1.26.3 (review af PR #51): en række uden aftaleoplysninger (udløb, Next TF, Contract Status …) gemmes kun som egen
    # registrering, når kunden har flere rækker i samme tabel – ellers står alle dens oplysninger allerede på kunden, og en ekstra
    # registrering ville kun give dobbelte poster og unødvendige spørgsmål ved genimport.
    per_table = {}
    for g in regs:
        per_table[(g['cust'], g['src']['sheet'], g['src'].get('table'))] = per_table.get((g['cust'], g['src']['sheet'], g['src'].get('table')), 0) + 1
    regs[:] = [g for g in regs if any(g['data'].get(k) for k in REG_FIELDS) or g['sub_id']
               or per_table[(g['cust'], g['src']['sheet'], g['src'].get('table'))] > 1]

    # ---- v1.26.3: flere rækker for samme kunde i SAMME tabel er flere aftaler (fx to udløbsdatoer). Felter, der varierer mellem
    # disse rækker, hører til den enkelte række: de gemmes på rækkens registrering og giver ingen konflikt på kunden.
    # Forskellige værdier fra forskellige faner/tabeller er stadig en konflikt, der skal vælges.
    good_to_know = []
    for n, x in custs.items():
        per_row = []
        for k in list(x['mapping']):
            vals = x['mapping'][k]
            tables_ = {(s_['sheet'], s_.get('table')) for srcs in vals.values() for s_ in srcs}
            if len(vals) > 1 and len(tables_) == 1:
                per_row.append(k[len('_ekstra '):] if k.startswith('_ekstra ') else k)   # også ekstra kolonner (review af PR #51)
                del x['mapping'][k]
        if per_row:
            x['per_row'] = per_row
            good_to_know.append(f'Kunde {x["name"]}: {", ".join(LABELS.get(k, k) for k in per_row)} er forskellig fra række til række i samme tabel '
                                '– gemmes på hver række (aftale) for sig, ikke som én værdi på kunden.')

    # ---- kontrol af aftaler
    conflicts, doubts, changes = [], [], []
    for sid, a in agrs.items():
        for k, vals in a['fields'].items():
            if len(vals) > 1:
                conflicts.append({'id': f'agr:{sid}:{k}', 'entity': 'aftale', 'key': a['orig'], 'field': k, 'label': f'Aftale {a["orig"]} – {LABELS.get(k, k)}',
                                  'options': [{'value': val, 'sources': [f"{s['sheet']} række {s['row']}" for s in srcs]} for val, srcs in vals.items()]})
        end = next(iter(a['fields'].get('end', {})), '')
        e18 = a['raw'].get('end_minus_18', '')
        if end and e18:
            iso, st = parse_date(e18)
            want = eaa.add_months(datetime.date.fromisoformat(end), -18).isoformat()
            if st == 'ok' and iso != want:
                warnings.append(f'Aftale {a["orig"]}: "Udløb minus 18 måneder" i filen ({iso}) passer ikke med slutdatoen ({want}). Programmet bruger den beregnede dato.')
        if 'days_until_renewal' in a['raw']:
            a['raw']['days_until_renewal_note'] = 'Genberegnes fra valideret dato og dansk dagsdato'
    for n, x in custs.items():
        if len(x['owners']) > 1:
            conflicts.append({'id': f'cust:{n}:owner', 'entity': 'kunde', 'key': x['name'], 'field': 'owner', 'label': f'Kunde {x["name"]} – Ansvarlig',
                              'options': [{'value': o, 'sources': [f"{s['sheet']} række {s['row']}" for s in srcs]} for o, srcs in x['owners'].items()]})
        for k, vals in x['mapping'].items():
            if len(vals) > 1 and not k.startswith('_'):
                conflicts.append({'id': f'map:{n}:{k}', 'entity': 'kunde', 'key': x['name'], 'field': k, 'label': f'Kunde {x["name"]} – {LABELS.get(k, k)}',
                                  'options': [{'value': val, 'sources': [f"{s['sheet']} række {s['row']}" for s in srcs]} for val, srcs in vals.items()]})

    # ---- sammenhold med eksisterende data
    with sqlite3.connect(db) as c:
        eaa.setup(c)
        basis = removal_gen(c, scope)       # #54: læses FØR de eksisterende data – en fjernelse herefter gør planen forældet
        c.row_factory = sqlite3.Row
        ex_c = [dict(r) for r in c.execute('SELECT id,name,norm,source,owner,mapping,manual FROM eaa_customers WHERE scope=?', (scope,))]
        ex_a = {str(r['sub_id']).upper(): dict(r) for r in c.execute('SELECT * FROM eaa_agreements WHERE scope=?', (scope,))}
        ex_o = [dict(r) for r in c.execute('SELECT id,customer_id,title,focus_raw,fingerprint,source,status,manual,portfolio,owner,notes,src FROM eaa_opps WHERE scope=?', (scope,))]
        ex_u = {r['ukey'] for r in c.execute('SELECT ukey FROM eaa_umbrella WHERE scope=?', (scope,))}
        ex_regs = [dict(r) for r in c.execute('SELECT id,customer_id,end,next_tf,next_tf_raw,contract_status,fp,data,src FROM eaa_mapregs WHERE scope=? ORDER BY id', (scope,))]
        cisco = {}
        try:
            for r in c.execute('SELECT sub_id,status,renewal,end,cisco_status FROM sub_rows'):
                cisco[str(r['sub_id']).upper()] = dict(r)
        except sqlite3.OperationalError:
            pass
    # ---- kunder (review af PR #43 / #32): navnet er ikke en sikker kundeidentitet.
    # * Automatisk kobling til en eksisterende kunde kun via en sikker reference: et Subscription ID i filen, som allerede
    #   hører til én kunde.
    # * Ellers giver en eksisterende kunde med samme eller lignende navn (eaa.norm, fx "A/S" og "ApS") et tvivlstilfælde.
    # * Inden for én fil er præcis samme navn samme kunde (antagelse – afventer EA-teamets praksis). Lignende, men ikke ens
    #   navne i samme fil (fx "TESTKUNDE ENS A/S" og "TESTKUNDE ENS ApS") kræver et valg. Subscription ID'er afgør ikke det.
    by_id = {e['id']: e for e in ex_c}
    cust_plan, first_in_file = {}, {}
    for n, x in custs.items():
        refs = sorted({ex_a[sid]['customer_id'] for sid, ns in agr_custs.items() if n in ns and sid in ex_a
                       and ex_a[sid]['customer_id'] in by_id})
        if len(refs) == 1:
            e = by_id[refs[0]]
            subs = sorted(ex_a[sid]['sub_id'] for sid, ns in agr_custs.items() if n in ns and sid in ex_a and ex_a[sid]['customer_id'] == e['id'])
            cust_plan[n] = {'action': 'update', 'id': e['id'], 'via': ', '.join(subs)}
            if ckey(e['name']) != n:
                changes.append(f'Kunde "{x["name"]}" i filen kobles til "{e["name"]}" via Subscription ID {", ".join(subs)} (navnene er forskellige).')
            first_in_file.setdefault(x['norm'], n)
            continue
        cands = [by_id[i] for i in refs] or [e for e in ex_c if x['norm'] and e['norm'] == x['norm']]
        sibling = first_in_file.get(x['norm']) if x['norm'] else None     # lignende navn tidligere i samme fil
        first_in_file.setdefault(x['norm'], n)
        if not cands and not sibling:
            cust_plan[n] = {'action': 'new'}
            continue
        opts = []
        if sibling:
            opts.append({'id': f'file:{sibling}', 'label': f'"{custs[sibling]["name"]}" fra samme fil ({custs[sibling]["sources"][0]["sheet"]})', 'same_name': False})
        opts += [{'id': e['id'], 'label': f'{e["name"]} (#{e["id"]}, {"manuelt oprettet" if e["source"] == "manual" else "fra en tidligere import"})',
                  'same_name': ckey(e['name']) == n} for e in cands]
        cust_plan[n] = {'action': 'doubt', 'candidates': [e['id'] for e in cands], 'sibling': sibling}
        if len(refs) > 1:
            why = 'har Subscription ID\'er, der hører til flere kunder'
        elif sibling and not cands:
            why = 'ligner en anden kunde i samme fil'
        elif any(o['same_name'] for o in opts):
            why = 'har samme navn som en eksisterende kunde'
        else:
            why = 'ligner en eksisterende kunde'
        doubts.append({'id': f'cust:{n}', 'kind': 'kunde', 'label': f'Kunde "{x["name"]}" fra filen {why}', 'candidates': opts,
                       'new_label': 'Opret som ny kunde (et ens eller lignende navn er ikke bevis for, at det er samme kunde)'})

    # ---- kobling er ikke et valg af ansvarlig (3. gennemgang af PR #43): vælger brugeren "samme kunde", skal modstridende
    # ansvarlig og kundeoplysninger vælges. Konflikterne gælder kun, hvis netop det koblingsvalg træffes ("when").
    # Manuelt rettede felter på en eksisterende kunde bevares og giver ingen konflikt.
    for d in [d for d in doubts if d['kind'] == 'kunde']:
        n = d['id'][5:]
        x = custs[n]
        for opt in d['candidates']:
            oid = str(opt['id'])
            when = {'doubt': d['id'], 'choice': oid}
            if oid.startswith('file:'):
                o = custs[oid[5:]]
                other_owner = {k: [f"{s['sheet']} række {s['row']}" for s in v] for k, v in o['owners'].items()}
                other_map = {k: {val: [f"{s['sheet']} række {s['row']}" for s in srcs] for val, srcs in vals.items()} for k, vals in o['mapping'].items()}
                where = f'"{o["name"]}" i filen'
            else:
                e = by_id[int(oid)]
                manual = set(json.loads(e['manual'] or '[]'))
                other_owner = {e['owner']: ['i programmet']} if e['owner'] and 'owner' not in manual else {}
                other_map = {k: {v['value']: ['i programmet']} for k, v in json.loads(e['mapping'] or '{}').items()
                             if isinstance(v, dict) and v.get('value') and k not in manual}
                where = f'{e["name"]} (#{e["id"]}) i programmet'
            mine_owner = {k: [f"{s['sheet']} række {s['row']}" for s in v] for k, v in x['owners'].items()}
            if 'owner' in (set() if oid.startswith('file:') else set(json.loads(by_id[int(oid)]['manual'] or '[]'))):
                if mine_owner and by_id[int(oid)]['owner'] not in mine_owner:
                    changes.append(f'Kunde {x["name"]}: vælges "samme kunde" som #{oid}, bevares den manuelt rettede ansvarlige '
                                   f'"{by_id[int(oid)]["owner"]}" (filen siger {", ".join(mine_owner)}).')
                mine_owner = {}
            groups = [('owner', 'Ansvarlig', mine_owner, other_owner)]
            for k, vals in x['mapping'].items():
                if not k.startswith('_'):
                    groups.append((k, LABELS.get(k, k), {val: [f"{s['sheet']} række {s['row']}" for s in srcs] for val, srcs in vals.items()}, other_map.get(k, {})))
            for field, label, mine, other in groups:
                if not mine or not other:
                    continue
                merged = {}
                for src_map in (mine, other):
                    for val, srcs in src_map.items():
                        merged.setdefault(val, []).extend(srcs)
                if len(merged) > 1:
                    conflicts.append({'id': f'link:{n}:{oid}:{field}', 'entity': 'kunde', 'key': x['name'], 'field': field, 'when': when,
                                      'label': f'Kunde {x["name"]} – {label} (kun hvis du vælger "samme kunde" som {where})',
                                      'options': [{'value': val, 'sources': srcs} for val, srcs in merged.items()]})

    # ---- muligheder (review af PR #43): hver række er sin egen mulighed. Fingeraftrykket dækker ALLE værdier i rækken
    # (også status, ansvarlig og ukendte kolonner), så kun helt ens rækker matches automatisk. Ved tvivl vælger brugeren.
    def fingerprint(o):
        vals = sorted((k, x) for k, x in o['values'].items() if x and k != 'customer')
        extra = sorted((k, x) for k, x in o['extra'].items() if x)
        return o['cust'] + '|' + json.dumps([vals, extra], ensure_ascii=False, sort_keys=True)
    opp_plan = []
    first_fp = {}

    def opp_focus(v):
        # v1.26.3: pipelineområderne har "Attack Prio" i stedet for Type/fokus
        return v.get('focus') or v.get('attack_prio') or ''

    def opp_card(v, where, cust_name):
        """Det brugeren skal se for at vurdere, om to muligheder er ens (v1.26.3)."""
        return [['Kunde', cust_name], ['Fokus', opp_focus(v) or v.get('customer_focus', '') or '–'],
                ['Produktområde', v.get('portfolio') or v.get('product') or '–'], ['Ansvarlig', v.get('owner') or '–'],
                ['Status', v.get('status') or v.get('ea_status') or '–'], ['Note', (v.get('notes') or v.get('status_info') or v.get('next_step') or '–')[:120]],
                ['Kilde', where]]
    ex_names = {e['id']: e['name'] for e in ex_c}
    for o in opps:
        v = o['values']
        title = v.get('title') or ' · '.join(x for x in (opp_focus(v), v.get('portfolio'), v.get('lead_type')) if x) or \
            (v.get('notes') or v.get('status_info') or v.get('next_step') or '')[:60] or 'Mulighed uden titel'
        fp = fingerprint(o)
        entry = {**o, 'title': title, 'fingerprint': fp}
        i = len(opp_plan)
        cp = cust_plan[o['cust']]
        cids = [cp['id']] if cp.get('id') else cp.get('candidates', [])
        mine = {'label': f'Rækken i filen ({o["where"]})', 'fields': opp_card(v, o['where'], custs[o['cust']]['name'])}
        if fp in first_fp:
            # helt ens række i samme fil: kan være en dublet eller to registreringer – brugeren vælger
            j = first_fp[fp]
            entry.update(action='doubt', dup_of=j)
            other = opp_plan[j]
            doubts.append({'id': f'opp:{i}', 'kind': 'mulighed',
                           'label': f'Mulighed "{title}" for {custs[o["cust"]]["name"]} ({o["where"]}) har præcis de samme værdier som {other["where"]}',
                           'compare': [mine, {'label': f'Rækken i filen ({other["where"]})', 'fields': opp_card(other['values'], other['where'], custs[other['cust']]['name'])}],
                           'candidates': [{'id': 'same', 'label': f'{other["where"]} – det er en dublet, gem kun én gang'}],
                           'new_label': 'Det er to forskellige muligheder – gem begge'})
            opp_plan.append(entry)
            continue
        first_fp[fp] = i
        exact = [e for e in ex_o if e['fingerprint'] == fp and e['customer_id'] in cids]
        cands = [e for e in ex_o if e['customer_id'] in cids]
        if len(exact) == 1:
            entry.update(action='update', id=exact[0]['id'])
        elif cands:
            entry.update(action='doubt', candidates=[e['id'] for e in cands])
            shown = exact or cands
            doubts.append({'id': f'opp:{i}', 'kind': 'mulighed', 'label': f'Mulighed "{title}" for {custs[o["cust"]]["name"]} ({o["where"]}) – kunden har allerede muligheder. Er det en af dem?',
                           'compare': [mine] + [{'label': f'#{e["id"]} i programmet ({"manuel" if e["source"] == "manual" else "importeret"})',
                                                 'fields': [['Kunde', ex_names.get(e['customer_id'], '')], ['Fokus', e['focus_raw'] or '–'],
                                                            ['Produktområde', e.get('portfolio') or '–'], ['Ansvarlig', e.get('owner') or '–'],
                                                            ['Status', e['status']], ['Note', (e.get('notes') or '–')[:120]],
                                                            ['Kilde', _src_text(e['src']) if e['source'] != 'manual' else 'oprettet manuelt']]}
                                                for e in shown[:5]],
                           'candidates': [{'id': e['id'], 'label': f'{e["title"]} (#{e["id"]}, {e["status"]}, fokus {e["focus_raw"] or "–"}, '
                                           f'{"manuel" if e["source"] == "manual" else "importeret"})'} for e in shown],
                           'new_label': 'Opret som ny mulighed'})
        else:
            entry.update(action='new')
        opp_plan.append(entry)
    agr_plan = {sid: ('update' if sid in ex_a else 'new') for sid in agrs}
    col = {'owner': 'owner', 'offer': 'offer', 'status': 'status_raw', 'start': 'start', 'end': 'end', 'renewal': 'renewal', 'next_tf': 'next_tf'}
    for sid, a in agrs.items():
        ex = ex_a.get(sid)
        if not ex:
            continue
        for k, vals in a['fields'].items():
            if k in col and len(vals) == 1:
                new = next(iter(vals))
                if str(ex.get(col[k]) or '') != new:
                    changes.append(f'Aftale {a["orig"]}: {LABELS.get(k, k)} ændres fra "{ex.get(col[k]) or "tom"}" til "{new}"')
    for n, x in custs.items():
        cp = cust_plan[n]
        if cp['action'] != 'update':
            continue
        e = next(e for e in ex_c if e['id'] == cp['id'])
        old_map = json.loads(e['mapping'] or '{}')
        for k, vals in x['mapping'].items():
            if len(vals) == 1 and not k.startswith('_'):
                new = next(iter(vals))
                old = (old_map.get(k) or {}).get('value', '')
                if old != new:
                    changes.append(f'Kunde {x["name"]}: {k} ændres fra "{old or "tom"}" til "{new}"')
        if len(x['owners']) == 1:
            new = next(iter(x['owners']))
            if e['owner'] and e['owner'] != new:
                changes.append(f'Kunde {x["name"]}: ansvarlig "{e["owner"]}" i programmet, "{new}" i filen' +
                               (' – beholdes, fordi den er ændret manuelt' if 'owner' in json.loads(e['manual'] or '[]') else ' – opdateres'))
    source_conflicts = []
    for sid, a in agrs.items():
        cs = cisco.get(sid)
        if not cs:
            continue
        for k, ck in (('renewal', 'renewal'), ('end', 'end'), ('status', 'cisco_status')):
            vals = list(a['fields'].get(k, {}))
            cv = str(cs.get(ck) or '')
            if vals and cv and vals[0] != cv and not (k in ('renewal', 'end') and cv[:10] == vals[0]):
                source_conflicts.append(f'Aftale {a["orig"]}: {LABELS.get(k, k)} i EA-filen er "{vals[0]}", men Cisco/Renewal-data siger "{cv}". Fælles data ændres ikke.')

    def cnt(actions):
        return {'new': sum(a == 'new' for a in actions), 'update': sum(a == 'update' for a in actions), 'doubt': sum(a == 'doubt' for a in actions)}
    umb_counts = {'new': 0, 'update': 0, 'doubt': 0}
    seen = {}
    for u in umb:
        cp = cust_plan.get(u['cust'], {'action': 'new'}) if u['cust'] else {'action': 'none'}
        if cp['action'] == 'doubt':
            umb_counts['doubt'] += 1
            continue
        k = umbrella_key(cp.get('id') if cp['action'] == 'update' else None, u, seen)
        umb_counts['update' if k in ex_u else 'new'] += 1
    # ---- v1.26.3: registreringer fra Account Mapping (én pr. række).
    # Identitet (review af PR #51): en række genkendes kun på sit indhold (fingeraftryk af alle rækkens værdier) – aldrig alene på
    # placering eller løbenummer. Helt ens indhold = samme registrering. Findes kunden allerede med en registrering med samme
    # udløb/Next TF/Contract Status, men andet indhold, vælger brugeren (samme registrering eller ny). Ellers oprettes en ny.
    # Koblingen til en aftale beregnes først ved importen – efter kunde- og konfliktvalgene. Her vises kun et foreløbigt bud.
    reg_counts = {'new': 0, 'update': 0, 'doubt': 0, 'linked': 0, 'unlinked': 0}
    used_r = set()
    for i, g in enumerate(regs):
        cp = cust_plan[g['cust']]
        if g['sub_id']:
            g['prelim'] = 'subscription'
        elif g['end']:
            subs = {a['orig'] for sid, a in agrs.items() if g['cust'] in agr_custs.get(sid, ()) and g['end'] in a['fields'].get('end', {})}
            if cp.get('id'):
                subs |= {e['sub_id'] for e in ex_a.values() if e['customer_id'] == cp['id'] and e['end'] == g['end'] and e['sub_id'].upper() not in agrs}
            g['prelim'] = 'slutdato' if len(subs) == 1 else 'uafklaret'
        else:
            g['prelim'] = 'uafklaret' if any(g['data'].get(k) for k in REG_FIELDS) else 'ingen'
        if g['prelim'] != 'ingen':
            reg_counts['linked' if g['prelim'] != 'uafklaret' else 'unlinked'] += 1
        card = lambda d, src: [[LABELS.get(k, MAPL_DA.get(k, k)), v] for k, v in sorted(d.items()) if v and not k.startswith('_')] + [['Kilde', src]]

        def reg_doubt(did, base, when=None):
            x = {'id': did, 'kind': 'registrering',
                 'label': f'Række fra kundeoversigten for {custs[g["cust"]]["name"]} ({g["where"]}) har samme udløb som en registrering i programmet, '
                          'men andet indhold. Er det den samme?' + (' (gælder kun, hvis du vælger "samme kunde")' if when else ''),
                 'compare': [{'label': f'Rækken i filen ({g["where"]})', 'fields': card({**g['data'], 'ansvarlig_i_filen': g['owner']}, f"{filename} · {g['where']}")}] +
                            [{'label': f'#{r["id"]} i programmet', 'fields': card(json.loads(r['data'] or '{}'), _src_text(r['src']))} for r in base[:5]],
                 'candidates': [{'id': r['id'], 'label': f'#{r["id"]} ({_src_text(r["src"])}) – opdatér den med rækkens oplysninger (de gamle gemmes som tidligere værdier)'}
                                for r in base],
                 'new_label': 'Det er en anden aftale/række – gem som ny registrering (intet overskrives)'}
            if when:
                x['when'] = when
            doubts.append(x)

        def matches(cid):
            mine = [r for r in ex_regs if r['customer_id'] == cid and r['id'] not in used_r]
            exact = [r for r in mine if r['fp'] == g['fp']]
            base = [r for r in mine if (r['end'], r['next_tf'] or r['next_tf_raw'], r['contract_status']) ==
                    (g['end'], g['next_tf'] or g['next_tf_raw'], g['contract_status'])]
            return exact, base
        if cp['action'] != 'update':
            g['action'] = 'new' if cp['action'] == 'new' else 'after_customer'   # ved tvivl om kunden: afgøres efter kundevalget
            reg_counts['doubt' if cp['action'] == 'doubt' else 'new'] += 1
            for cand in cp.get('candidates', []):
                # Vælger brugeren "samme kunde", og har den kunde en registrering med samme udløb, men andet indhold, skal der også
                # vælges for rækken (review af PR #51). Spørgsmålet vises kun under det kundevalg, det hører til.
                exact, base = matches(cand)
                if not exact and base:
                    reg_doubt(f'reg:{i}:{cand}', base, {'doubt': f'cust:{g["cust"]}', 'choice': str(cand)})
            continue
        mine = [r for r in ex_regs if r['customer_id'] == cp['id'] and r['id'] not in used_r]
        exact = [r for r in mine if r['fp'] == g['fp']]
        if exact:
            g['action'], g['id'] = 'update', exact[0]['id']
            used_r.add(exact[0]['id'])
            reg_counts['update'] += 1
            continue
        base = [r for r in mine if (r['end'], r['next_tf'] or r['next_tf_raw'], r['contract_status']) == (g['end'], g['next_tf'] or g['next_tf_raw'], g['contract_status'])]
        if base:
            g['action'], g['candidates'] = 'doubt', [r['id'] for r in base]
            reg_counts['doubt'] += 1
            reg_doubt(f'reg:{i}', base)
            continue
        g['action'] = 'new'
        reg_counts['new'] += 1
    multi = {}
    for g in regs:
        if g['prelim'] == 'ingen':
            continue
        multi.setdefault(g['cust'], set()).add(g['end'] or g['next_tf_raw'] or g['contract_status'])
    for n, ends in multi.items():
        if len(ends) > 1:
            good_to_know.append(f'Kunde {custs[n]["name"]}: {len(ends)} forskellige udløb/aftaler i kundeoversigten – gemmes hver for sig med kilde '
                           '(intet valg mellem datoerne). Koblingen til Subscription ID vises på hver registrering.')
    # Ukendte kolonner og manglende nøglefelter. v1.26.3: kun det, der påvirker importen, skal bekræftes ('vigtig'):
    # * en ukendt kolonne med indhold i mindst én række (værdien gemmes kun som original tekst),
    # * et manglende nøglefelt i en tabel med rækker,
    # * rækker uden for en genkendt tabel med rigtig tekst.
    # Ukendte/manglende kolonner i tomme tabeller (fx "Template overview") er ufarlige bemærkninger ('info').
    TYPE_DA = {'agreement': 'aftaler', 'opp': 'muligheder', 'mapping': 'kundeoplysninger', 'umbrella': 'Umbrella'}
    columns = []
    for t in found:
        if t['type'] in ('', 'loose') and t['rows']:
            n = len(t['rows'])
            columns.append({'sheet': t['sheet'], 'section': t['section'], 'type': 'ukendt' if t['type'] == '' else 'løse rækker',
                            'header': ((', '.join([LABELS.get(v, v) for v in t['map'].values()] + t['unknown']))[:200] if t['type'] == ''
                                       else f'{n} række(r) fra række {t["rows"][0]["rownum"]}'),
                            'issue': 'table', 'level': 'vigtig',
                            'explain': f'{n} række(r) med tekst står uden for en tabel, programmet kan læse (række '
                                       f'{", ".join(str(r["rownum"]) for r in t["rows"][:5])}{" …" if n > 5 else ""}). De bliver ikke til kunder, aftaler '
                                       'eller muligheder – de gemmes kun som original til kontrol.'})
    for t in found:
        if t['type'] in ('', 'salg', 'loose'):
            continue
        where = TYPE_DA.get(t['type'], t['type'])
        for col, u in t.get('unknown_cols', {}).items():
            rows_with = t.get('filled', {}).get(col, [])
            if rows_with:
                columns.append({'sheet': t['sheet'], 'section': t['section'], 'type': t['type'], 'header': u, 'issue': 'unknown', 'level': 'vigtig',
                                'explain': f'Kolonnen har indhold i {len(rows_with)} række(r) (fx række {rows_with[0]}). Programmet kender den ikke: '
                                           f'værdien gemmes kun som original tekst på {where} og bruges ikke i overblik, filtre eller beregninger.'})
            else:
                columns.append({'sheet': t['sheet'], 'section': t['section'], 'type': t['type'], 'header': u, 'issue': 'unknown', 'level': 'info',
                                'explain': 'Kolonnen er tom i filen – der går intet tabt.'})
        for m in t.get('missing', []):
            columns.append({'sheet': t['sheet'], 'section': t['section'], 'type': t['type'], 'header': m, 'issue': 'missing',
                            'level': 'vigtig' if t['rows'] else 'info',
                            'explain': (f'Tabellen har {len(t["rows"])} række(r), men ingen kolonne med {m}. Rækkerne importeres uden det felt.'
                                        if t['rows'] else 'Tabellen har ingen rækker (fx en skabelon) – der går intet tabt.')})
    columns.sort(key=lambda x: x['level'] != 'vigtig')
    for d in doubts:     # sammenligningen stilles op efter feltnavn – ikke efter placering (review af PR #51)
        if d.get('compare'):
            d['compare'] = align_compare(d['compare'])
    blank_rows = sum(s.get('blank_rows', 0) for s in info)
    plan = {
        'scope': scope, 'basis': basis, 'filename': filename, 'imported': imported, 'format': fmt, 'format_label': fmt_label, 'sheets': info,
        'counts': {'customers': cnt([p['action'] for p in cust_plan.values()]), 'agreements': cnt(list(agr_plan.values())),
                   'opps': cnt([e['action'] for e in opp_plan if e['action'] != 'skip']),
                   'umbrella': umb_counts, 'mapregs': reg_counts,
                   'salg_rows': len(salg)},
        'conflicts': conflicts, 'doubts': doubts, 'errors': errors[:200], 'warnings': warnings[:300], 'totals': totals[:50],
        'source_conflicts': source_conflicts[:200], 'changes': changes[:300], 'ready': not errors,
        'columns': columns[:300], 'needs_ack': any(x['level'] == 'vigtig' for x in columns),
        'good_to_know': good_to_know[:200], 'blank_rows': blank_rows,
        '_data': {'custs': custs, 'cust_plan': cust_plan, 'agrs': agrs, 'agr_plan': agr_plan, 'opps': opp_plan, 'umb': umb, 'salg': salg,
                  'unsupported': unsupported, 'regs': regs},
    }
    return plan


def align_compare(cards):
    """Stil kortene op med de samme overskrifter i samme rækkefølge: foreningen af alle felter (i den rækkefølge, de først
    optræder), "Kilde" til sidst og tomt, hvor et kort ikke har feltet. Så står hver værdi altid under sin egen overskrift."""
    order = []
    for cd in cards:
        for lbl, _ in cd['fields']:
            if lbl not in order and lbl != 'Kilde':
                order.append(lbl)
    order.append('Kilde')
    out = []
    for cd in cards:
        m = {lbl: v for lbl, v in cd['fields']}
        out.append({**cd, 'fields': [[lbl, m.get(lbl, '')] for lbl in order]})
    return out


def reg_fp(g):
    """Fingeraftryk af en række fra Account Mapping: alle rækkens værdier (også ekstra kolonner og ansvarlig) – ikke placeringen."""
    return json.dumps([g['owner'], g['sub_id'], sorted((k, v) for k, v in g['data'].items() if v and not k.startswith('_') and k != 'mulige_aftaler')],
                      ensure_ascii=False)


MAPL_DA = {'ansvarlig_i_filen': 'Ansvarlig i filen', 'end_raw': 'Slutdato (original)'}


def umbrella_key(cid, u, seen):
    """Nøgle for en Umbrella-linje: den kunde, linjen kobles til (id – aldrig navnet), produkt, kvartal, partner og løbenummer."""
    base = f'{cid if cid else "ny:" + u["cust"]}|{u["base"]}'
    seen[base] = seen.get(base, 0) + 1
    return f'{base}|#{seen[base]}'


def public(plan, token):
    p = {k: v for k, v in plan.items() if not k.startswith('_')}
    p['token'] = token
    p['examples'] = {
        'customers': [{'name': x['name'], 'action': plan['_data']['cust_plan'][n]['action']} for n, x in list(plan['_data']['custs'].items())[:25]],
        'agreements': [{'sub_id': a['orig'], 'action': plan['_data']['agr_plan'][s], 'sources': len(a['prov'])} for s, a in list(plan['_data']['agrs'].items())[:25]],
        'opps': [{'title': e['title'], 'customer': plan['_data']['custs'][e['cust']]['name'], 'action': e['action'], 'where': e['where']} for e in plan['_data']['opps'][:25]],
    }
    return p


def preview(db, blob, filename, scope='real'):
    plan = build_plan(db, blob, filename, scope)
    token = uuid.uuid4().hex
    with _lock:
        for k in [k for k, v in _previews.items() if v['t'] < time.time() - PREVIEW_TTL]:
            _previews.pop(k, None)
        _previews[token] = {'t': time.time(), 'plan': plan}
    return public(plan, token)


def cancel(token):
    with _lock:
        _previews.pop(str(token), None)
    return {'ok': True}


def drop_previews(scope):
    """#54: efter en fjernelse kan en ventende forhåndsvisning pege på kunder og muligheder, der ikke længere findes.
    Alle ventende forhåndsvisninger i datasættet gøres ugyldige – filen skal vælges igen."""
    with _lock:
        for k in [k for k, v in _previews.items() if v['plan'].get('scope') == scope]:
            _previews.pop(k, None)


def removal_gen(c, scope):
    """#54: ændringsversion for fjernelser i datasættet = antal importer markeret som fjernet. Fjernelsen markerer
    mindst én import i samme transaktion, som sletter posterne, så tallet ændres præcis samtidig med sletningen."""
    return c.execute("SELECT COUNT(*) FROM eaa_imports WHERE scope=? AND COALESCE(removed,'')!=''", (scope,)).fetchone()[0]


def _stamp_import(obj, imp_id, depth=0):
    """#54: importens id skrives på hver kilde (src/prov), så en senere fjernelse kan finde præcis denne import."""
    if depth > 8:
        return
    if isinstance(obj, dict):
        if {'file', 'sheet', 'imported'} <= set(obj):
            obj['import_id'] = imp_id
        for v in obj.values():
            if isinstance(v, (dict, list)):
                _stamp_import(v, imp_id, depth + 1)
    elif isinstance(obj, list):
        for v in obj:
            if isinstance(v, (dict, list)):
                _stamp_import(v, imp_id, depth + 1)


# ---------------------------------------------------------------- bekræft (én transaktion)
def _pick(vals, choice):
    keys = list(vals)
    return keys[choice] if choice is not None else keys[0]


def confirm(db, token, choices=None, actor='', fail_after=None):
    """Skriver hele importen i én transaktion. choices: {konflikt-id: valgt indeks, tvivl-id: 'new' eller eksisterende id}.
    fail_after (kun tests): fremprovoker en fejl midt i skrivningen for at bevise, at intet halvt gemmes."""
    with _lock:
        entry = _previews.get(str(token))
    if not entry:
        raise ValueError('Forhåndsvisningen er udløbet. Vælg filen igen.')
    plan, choices = entry['plan'], dict(choices or {})
    if not plan['ready']:
        raise ValueError('Filen har fejl, der skal rettes før import. Intet er gemt.')
    active = lambda x: not x.get('when') or str(choices.get(x['when']['doubt'])) == x['when']['choice']
    missing = [x['label'] for x in plan['conflicts'] if active(x) and x['id'] not in choices] + \
              [x['label'] for x in plan['doubts'] if active(x) and x['id'] not in choices]
    if missing:
        raise ValueError(f'Vælg en værdi for alle konflikter og tvivlstilfælde ({len(missing)} mangler). Intet er gemt.')
    if plan.get('needs_ack') and choices.get('ack:columns') is not True:
        raise ValueError('Bekræft, at du har set kolonnerne, der ikke genkendes eller mangler. Intet er gemt.')
    for x in plan['doubts']:   # kun de tilbudte valg er gyldige
        if not active(x):
            continue
        ok = {str(cnd['id']) for cnd in x['candidates']} | {'new'}
        if str(choices[x['id']]) not in ok:
            raise ValueError(f'Ugyldigt valg for {x["label"]}. Intet er gemt.')
    cc, link = {}, {}
    for x in plan['conflicts']:
        if not active(x):
            continue
        try:
            i = int(choices[x['id']])
            assert 0 <= i < len(x['options'])
        except (ValueError, TypeError, AssertionError):
            raise ValueError(f'Ugyldigt valg for {x["label"]}')
        cc[x['id']] = i
        if x.get('when'):
            link[x['id']] = x['options'][i]['value']
    D, scope, t = plan['_data'], plan['scope'], plan['imported']
    steps = [0]

    def step():
        steps[0] += 1
        if fail_after is not None and steps[0] > fail_after:
            raise RuntimeError('Testfejl midt i importen')

    c = sqlite3.connect(db, timeout=30, isolation_level=None)
    try:
        eaa.setup(c)
        c.execute('BEGIN IMMEDIATE')
        # #54: kontrolleres under skrivelåsen – også en bekræftelse, der hentede planen før fjernelsen, eller som venter
        # mellem fjernelsens commit og drop_previews, afvises her, før noget skrives.
        if plan.get('basis') is None or removal_gen(c, scope) != plan['basis']:
            raise ValueError('EA-importer er fjernet, siden filen blev forhåndsvist. Vælg filen igen. Intet er gemt.')
        imp_id = c.execute('INSERT INTO eaa_imports(scope,filename,imported,by_profile,format) VALUES(?,?,?,?,?)',
                           (scope, plan['filename'], t, actor, plan.get('format') or '')).lastrowid
        _stamp_import(D, imp_id)   # #54: kilderne kender deres import
        res = {'customers_new': 0, 'customers_updated': 0, 'agreements_new': 0, 'agreements_updated': 0, 'opps_new': 0, 'opps_updated': 0,
               'umbrella': 0, 'salg_rows': 0, 'kept_manual': 0}
        ids = {}
        for n, x in D['custs'].items():
            step()
            cp = D['cust_plan'][n]
            action, cid = cp['action'], cp.get('id')
            if action == 'doubt':
                ch = choices[f'cust:{n}']
                if str(ch) == 'new':
                    action = 'new'
                elif str(ch).startswith('file:'):
                    if str(ch)[5:] != cp.get('sibling') or str(ch)[5:] not in ids:
                        raise ValueError(f'Ugyldigt valg for kunde {x["name"]}')
                    cid, action = ids[str(ch)[5:]], 'update'      # samme kunde som det lignende navn tidligere i filen
                else:
                    cid = int(ch)
                    if cid not in cp.get('candidates', []) or not c.execute('SELECT 1 FROM eaa_customers WHERE id=? AND scope=?', (cid, scope)).fetchone():
                        raise ValueError(f'Ugyldigt valg for kunde {x["name"]}')
                    action = 'update'
            ch = str(choices.get(f'cust:{n}', ''))
            lk = lambda field: link.get(f'link:{n}:{ch}:{field}')     # valgt værdi ved kobling (None = ingen konflikt)
            owner = ''
            if x['owners']:
                owner = _pick(x['owners'], cc.get(f'cust:{n}:owner'))
            if lk('owner') is not None:
                owner = lk('owner')                             # brugerens valg ved koblingen vinder (manuel rettelse bevares dog)
            mapping_new, chosen_elsewhere = {}, {}
            for k, vals in x['mapping'].items():
                if k.startswith('_') and len(vals) > 1:
                    # ekstra kolonne med forskellige værdier på forskellige faner: ingen vælges i stilhed – alle bevares med kilde
                    mapping_new[k] = {'value': ' | '.join(vals), 'imported': t,
                                      'src': ' | '.join(f"{vals[v][0]['sheet']} række {vals[v][0]['row']}" for v in vals)}
                    continue
                val = _pick(vals, cc.get(f'map:{n}:{k}'))
                if lk(k) is not None and lk(k) not in vals:
                    chosen_elsewhere[k] = lk(k)                 # brugeren valgte den anden posts værdi
                    continue
                if lk(k) is not None:
                    val = lk(k)
                s0 = vals[val][0]
                mapping_new[k] = {'value': val, 'src': f"{s0['file']} · {s0['sheet']} række {s0['row']}", 'imported': t}
            src = x['sources'][0]
            if action == 'new':
                cid = c.execute("INSERT INTO eaa_customers(scope,name,norm,potential,owner,mapping,source,src,created,updated,created_by) "
                                "VALUES(?,?,?,0,?,?,'import',?,?,?,?)",
                                (scope, x['name'], x['norm'], owner, json.dumps(mapping_new), json.dumps(src), t, t, actor)).lastrowid
                res['customers_new'] += 1
            else:
                row = c.execute('SELECT owner,mapping,manual FROM eaa_customers WHERE id=?', (cid,)).fetchone()
                manual = set(json.loads(row[2] or '[]'))
                mp = json.loads(row[1] or '{}')
                for k, v in mapping_new.items():
                    if k.startswith('_') and k in mp and ch:
                        continue                        # ekstra kolonner fra en koblet række overskriver ikke den andens
                    mp[k] = v                           # importerede oplysninger opdateres; manuelle felter (ansvarlig, status, fokus …) røres ikke
                for k, v in chosen_elsewhere.items():
                    if (mp.get(k) or {}).get('value') != v:      # fx søskendeposten fik en anden værdi ved sit eget valg
                        mp[k] = {'value': v, 'src': 'valgt ved kobling af kunder', 'imported': t}
                new_owner = row[0] if ('owner' in manual or not owner) else owner
                if 'owner' in manual and owner and owner != row[0]:
                    res['kept_manual'] += 1
                c.execute('UPDATE eaa_customers SET owner=?,mapping=?,updated=? WHERE id=?', (new_owner, json.dumps(mp), t, cid))
                res['customers_updated'] += 1
            ids[n] = cid
        for sid, a in D['agrs'].items():
            step()
            f = {k: _pick(vals, cc.get(f'agr:{sid}:{k}')) for k, vals in a['fields'].items()}
            cid = ids.get(ckey(f.get('customer', ''))) if f.get('customer') else None
            raw = {**a['raw'], **{k: v for k, v in f.items() if k not in ('customer', 'owner', 'offer', 'status', 'start', 'end', 'renewal', 'next_tf')}}
            conf = [{'field': k, 'values': list(vals), 'chosen': _pick(vals, cc.get(f'agr:{sid}:{k}'))} for k, vals in a['fields'].items() if len(vals) > 1]
            ex = c.execute('SELECT id,prov FROM eaa_agreements WHERE scope=? AND UPPER(sub_id)=?', (scope, sid)).fetchone()
            prov = (json.loads(ex[1]) if ex else []) + a['prov']
            vals = (cid, f.get('owner', ''), f.get('offer', ''), f.get('status', ''), f.get('start', ''), f.get('end', ''), f.get('renewal', ''),
                    f.get('next_tf', ''), a['raw'].get('next_tf_raw', ''), json.dumps(raw), json.dumps(prov[-50:]), json.dumps(conf), t)
            if ex:
                # kun de felter, som denne fil indeholder – andre felter (fra en anden fil) bevares
                cols = {'owner': 'owner', 'offer': 'offer', 'status': 'status_raw', 'start': 'start', 'end': 'end', 'renewal': 'renewal', 'next_tf': 'next_tf'}
                upd = {cols[k]: f[k] for k in f if k in cols}
                if 'next_tf_raw' in a['raw']:
                    upd['next_tf_raw'] = a['raw']['next_tf_raw']
                    upd.setdefault('next_tf', '')
                old_raw, old_conf = c.execute('SELECT raw,conflicts FROM eaa_agreements WHERE id=?', (ex[0],)).fetchone()
                raw = {**json.loads(old_raw or '{}'), **raw}
                conf = json.loads(old_conf or '[]')[-20:] + conf
                sets = ''.join(k + '=?,' for k in upd)
                c.execute(f'UPDATE eaa_agreements SET customer_id=COALESCE(?,customer_id),{sets}raw=?,prov=?,conflicts=?,updated=? WHERE id=?',
                          (cid, *upd.values(), json.dumps(raw), json.dumps(prov[-50:]), json.dumps(conf), t, ex[0]))
                res['agreements_updated'] += 1
            else:
                c.execute('INSERT INTO eaa_agreements(customer_id,owner,offer,status_raw,start,end,renewal,next_tf,next_tf_raw,raw,prov,conflicts,updated,scope,sub_id) '
                          'VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)', (*vals, scope, a.get('orig') or sid))
                res['agreements_new'] += 1
        used = {}
        for i, e in enumerate(D['opps']):
            step()
            v = e['values']
            action, oid = e['action'], e.get('id')
            if action == 'doubt':
                ch = str(choices[f'opp:{i}'])
                if ch == 'same':
                    continue                     # brugeren har bekræftet, at rækken er en dublet af en anden række i filen
                if ch == 'new':
                    action = 'new'
                else:
                    oid, action = int(ch), 'update'
            if action == 'update':
                row = c.execute('SELECT customer_id FROM eaa_opps WHERE id=? AND scope=?', (oid, scope)).fetchone()
                if not row:
                    raise ValueError('Ugyldigt valg for en mulighed')
                if row[0] != ids[e['cust']]:
                    if e['action'] == 'doubt':
                        raise ValueError(f'Mulighed "{e["title"]}" ({e["where"]}): den valgte mulighed hører til en anden kunde end den, kunden er koblet til. Intet er gemt.')
                    action = 'new'               # automatisk match gælder kun den kunde, rækken faktisk er koblet til
                elif oid in used:
                    raise ValueError(f'{e["where"]} og {used[oid]} er koblet til samme eksisterende mulighed. Vælg "Opret som ny" for en af dem. Intet er gemt.')
                else:
                    used[oid] = e['where']
            core = ('customer', 'title', 'focus', 'status', 'owner', 'notes', 'portfolio', 'lead_type')
            raw = {k: x for k, x in v.items() if k not in core and x}     # alle øvrige genkendte felter (segment, salgspris, KAM …)
            raw.update({kk: vv for kk, vv in e['extra'].items() if vv})
            raw['_note'] = 'Økonomifelter er gemt som i filen. Betydning og beregning afventer afklaring med EA-teamet.'
            focus_raw, status_raw = v.get('focus') or v.get('attack_prio') or '', v.get('status', '')   # v1.26.3: Attack Prio = fokus i pipeline
            focus = next((f for f in eaa.FOCUS if _h(f) == _h(focus_raw)), '')
            status = next((s for s in eaa.OPP_STATUSES if _h(s) == _h(status_raw)), eaa.STATUS_UNKNOWN)   # tom/ukendt status = Ikke afklaret
            fields = {'title': e['title'], 'focus': focus, 'focus_raw': focus_raw, 'status': status, 'status_raw': status_raw, 'owner': v.get('owner', ''),
                      'notes': v.get('notes', ''), 'portfolio': v.get('portfolio', ''), 'lead_type': v.get('lead_type', '')}
            if action == 'new':
                cid = ids[e['cust']]
                c.execute('INSERT INTO eaa_opps(scope,customer_id,title,focus,focus_raw,status,status_raw,owner,notes,portfolio,lead_type,raw,fingerprint,source,src,created,updated) '
                          "VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,'import',?,?,?)",
                          (scope, cid, *fields.values(), json.dumps(raw), e['fingerprint'], json.dumps(e['src']), t, t))
                res['opps_new'] += 1
            else:
                manual = set(json.loads(c.execute('SELECT manual FROM eaa_opps WHERE id=?', (oid,)).fetchone()[0] or '[]'))
                keep = {k: val for k, val in fields.items() if k not in manual}   # manuelt ændrede felter bevares
                res['kept_manual'] += len(set(fields) & manual)
                sets = ','.join(k + '=?' for k in keep)
                c.execute(f'UPDATE eaa_opps SET {sets + "," if sets else ""}raw=?,fingerprint=?,src=?,updated=? WHERE id=?',
                          (*keep.values(), json.dumps(raw), e['fingerprint'], json.dumps(e['src']), t, oid))
                res['opps_updated'] += 1
        used_r = set()
        for i, g in enumerate(D.get('regs', [])):   # v1.26.3: én registrering pr. række i Account Mapping – intet overskrives i stilhed
            step()
            cid = ids[g['cust']]
            data = {**g['data'], 'ansvarlig_i_filen': g['owner']} if g['owner'] else dict(g['data'])
            data.pop('mulige_aftaler', None)
            # Koblingen beregnes her – efter kunde- og konfliktvalgene og med aftalerne, som de netop er gemt (review af PR #51)
            if g['sub_id']:
                link, sub = 'subscription', g['sub_id']
                ex_sub = c.execute('SELECT sub_id FROM eaa_agreements WHERE scope=? AND UPPER(sub_id)=?', (scope, g['sub_id'])).fetchone()
                sub = ex_sub[0] if ex_sub else sub
            elif g['end']:
                subs = [r[0] for r in c.execute('SELECT sub_id FROM eaa_agreements WHERE scope=? AND customer_id=? AND end=? ORDER BY sub_id', (scope, cid, g['end']))]
                link, sub = ('slutdato', subs[0]) if len(subs) == 1 else ('uafklaret', '')
                if len(subs) > 1:
                    data['mulige_aftaler'] = ', '.join(subs)
            else:
                link, sub = ('uafklaret' if any(g['data'].get(k) for k in REG_FIELDS) else 'ingen'), ''
            if link != 'ingen':
                res['mapregs_linked' if link != 'uafklaret' else 'mapregs_unlinked'] = res.get('mapregs_linked' if link != 'uafklaret' else 'mapregs_unlinked', 0) + 1
            rid, prev = None, None
            action = g.get('action', 'new')
            if action == 'update':
                rid = g['id']
            elif action == 'doubt':
                ch = str(choices[f'reg:{i}'])
                if ch != 'new':
                    rid = int(ch)
                    if rid not in g['candidates']:
                        raise ValueError(f'Ugyldigt valg for rækken {g["where"]}. Intet er gemt.')
                    prev = c.execute('SELECT data,src FROM eaa_mapregs WHERE id=?', (rid,)).fetchone()
            elif action == 'after_customer':
                # kunden var i tvivl: helt ens indhold genbruges; ellers brugerens valg for rækken under det valgte kundevalg;
                # ellers ny registrering – intet overskrives i stilhed
                hit = c.execute('SELECT id FROM eaa_mapregs WHERE scope=? AND customer_id=? AND fp=? ORDER BY id', (scope, cid, g['fp'])).fetchall()
                rid = next((h[0] for h in hit if h[0] not in used_r), None)
                ch = choices.get(f'reg:{i}:{cid}')
                if rid is None and ch is not None and str(ch) != 'new':
                    cand = next((x for x in plan['doubts'] if x['id'] == f'reg:{i}:{cid}'), None)
                    if not cand or str(ch) not in {str(y['id']) for y in cand['candidates']}:
                        raise ValueError(f'Ugyldigt valg for rækken {g["where"]}. Intet er gemt.')
                    rid = int(ch)
                    prev = c.execute('SELECT data,src FROM eaa_mapregs WHERE id=?', (rid,)).fetchone()
            if rid is not None:
                if rid in used_r:
                    raise ValueError(f'To rækker i filen er koblet til samme registrering (#{rid}). Vælg "gem som ny" for en af dem. Intet er gemt.')
                row = c.execute('SELECT customer_id FROM eaa_mapregs WHERE id=? AND scope=?', (rid, scope)).fetchone()
                if not row or row[0] != cid:
                    raise ValueError(f'Rækken {g["where"]}: den valgte registrering hører til en anden kunde. Intet er gemt.')
                used_r.add(rid)
                # Historikken følger med ved hver opdatering – også ved uændret genimport (review af PR #51). Vælges "samme
                # registrering" med nyt indhold, lægges de hidtidige oplysninger forrest i historikken. Intet fjernes.
                cur = c.execute('SELECT data,src FROM eaa_mapregs WHERE id=?', (rid,)).fetchone()
                old = json.loads(cur[0] or '{}')
                hist = old.get('_tidligere') or []
                if isinstance(hist, dict):
                    hist = [hist]
                if prev:
                    hist = [{'data': {k: v for k, v in old.items() if k != '_tidligere'}, 'src': json.loads(cur[1] or '{}'), 'erstattet': t}] + hist
                if hist:
                    data['_tidligere'] = hist
                c.execute('UPDATE eaa_mapregs SET end=?,next_tf=?,next_tf_raw=?,contract_status=?,sub_id=?,link=?,data=?,src=?,fp=?,updated=? WHERE id=?',
                          (g['end'], g['next_tf'], g['next_tf_raw'], g['contract_status'], sub, link, json.dumps(data, ensure_ascii=False),
                           json.dumps(g['src'], ensure_ascii=False), g['fp'], t, rid))
                res['mapregs_updated'] = res.get('mapregs_updated', 0) + 1
            else:
                c.execute('INSERT INTO eaa_mapregs(scope,rkey,customer_id,end,next_tf,next_tf_raw,contract_status,sub_id,link,data,src,updated,fp) '
                          'VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)',
                          (scope, uuid.uuid4().hex, cid, g['end'], g['next_tf'], g['next_tf_raw'], g['contract_status'], sub, link,
                           json.dumps(data, ensure_ascii=False), json.dumps(g['src'], ensure_ascii=False), t, g['fp']))
                res['mapregs_new'] = res.get('mapregs_new', 0) + 1
            res['mapregs'] = res.get('mapregs', 0) + 1
        seen = {}
        for u in D['umb']:
            step()
            cid = ids.get(u['cust']) if u['cust'] else None
            key = umbrella_key(cid, u, seen)       # kundens id indgår i nøglen: en linje skifter aldrig kunde ved upsert
            c.execute('INSERT INTO eaa_umbrella(scope,ukey,customer_id,customer_raw,product,fy_raw,partner,qty_raw,raw,src,updated) VALUES(?,?,?,?,?,?,?,?,?,?,?) '
                      'ON CONFLICT(scope,ukey) DO UPDATE SET qty_raw=excluded.qty_raw,raw=excluded.raw,src=excluded.src,updated=excluded.updated',
                      (scope, key, cid, u['customer_raw'], u['product'], u['fy_raw'], u['partner'], u['qty_raw'], json.dumps(u.get('raw', {}), ensure_ascii=False),
                       json.dumps(u['src']), t))
            res['umbrella'] += 1
        for r in D.get('unsupported', []):
            c.execute('INSERT INTO eaa_raw(scope,kind,import_id,sheet,rownum,data) VALUES(?,?,?,?,?,?)',
                      (scope, 'ikke_importeret', imp_id, r['sheet'], r['rownum'], json.dumps(r['data'], ensure_ascii=False)))
            res['unsupported_rows'] = res.get('unsupported_rows', 0) + 1
        for r in D['salg']:
            c.execute('INSERT INTO eaa_raw(scope,kind,import_id,sheet,rownum,data) VALUES(?,?,?,?,?,?)',
                      (scope, 'salg', imp_id, r['sheet'], r['rownum'], json.dumps(r['data'], ensure_ascii=False)))
            res['salg_rows'] += 1
        step()
        c.execute('UPDATE eaa_imports SET summary=? WHERE id=?', (json.dumps(res), imp_id))
        c.execute('COMMIT')
    except BaseException:
        if c.in_transaction:
            c.execute('ROLLBACK')
        raise
    finally:
        c.close()
    cancel(token)
    return {'ok': True, 'import_id': imp_id, 'scope': scope, **res}
