"""#291 (v1.57.0) Beregning HW Support – Step 1.

EA-teamet trækker Ciscos rå IB Assessment-eksport (xlsx, én fane) ind og får straks teamets beregningsark tilbage som Excel.
Intet gemmes i databasen, og Ciscos fil ændres ikke. Krav og beregningsregler: issue #291 (ejerens beslutninger 09-11-2026),
designspec issuecomment-6740950122.

Den nye fil bygges OVEN PÅ Ciscos egen fil (review AFL-296-2, P1): alle Ciscos dele kopieres byte for byte – fanen, delte tekster,
billeder, udskriftsopsætning og projektmappens datosystem (fx 1904) – og der lægges to nye faner til:
  Beregning      – Ciscos overskrifter i række 1 (fed, filter) og alle linjer med uændrede værdier, typer og celleformater; lige
                   efter Extended Net Price tre gule kolonner med teamets navne og rigtige Excel-formler. En formelcelle i Ciscos
                   fane står her som en henvisning til netop den celle (fx ='123456789'!K31), så den aldrig bliver et fast tal.
  <Ciscos fane>  – uændret. Kun visningsmarkeringen "valgt fane" fjernes, så Excel ikke åbner med to grupperede faner.
  Parameter      – den navngivne celle Uplift (dækningsgrad), startværdi 10 %, kun 0–99 % (Excels egen kontrol).
I projektmappen ændres kun det, der skal til for at tilføje fanerne: fanelisten, navne (Uplift og filteret), Excels besked om at
regne alt igen ved åbning, de nye celleformater (tilføjes sidst i styles.xml), relationer og indholdstyper. Excels beregningskæde
(calcChain.xml) udelades – Excel laver den selv igen.

Formlerne (pr. linje, issuets regler):
  Kost pris pr måned      = Unit List Price × (1 − Total Discounts/100) ÷ 12   (Price UOM = Annual)
  Salgspris pr. måned     = Kost pris pr måned ÷ (1 − Uplift)                  (dækningsgrad)
  Salgspris for perioden  = Salgspris pr. måned × måneder × Quantity, måneder = Prorated List Price ÷ (Unit List Price × Quantity) × 12
  Unit List Price = 0 giver 0. Anden Price UOM end Annual, eller pris uden UOM: "kan ikke beregnes".
Filen læses og skrives kun med standardbiblioteket (zipfile + ElementTree/tekst).
"""
import io
import re
import zipfile
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape, quoteattr

import atea_style as A

M = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
R_ID = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
PKG = '{http://schemas.openxmlformats.org/package/2006/relationships}'
NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
NS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
CT_SHEET = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'
REL_SHEET = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet'

SHEET_CALC = 'Beregning'
SHEET_PARAM = 'Parameter'
PART_CALC = 'xl/worksheets/hwcalc_beregning.xml'
PART_PARAM = 'xl/worksheets/hwcalc_parameter.xml'
NEW_COLS = ('Kost pris pr måned', 'Salgspris pr. måned', 'Salgspris for perioden')   # teamets navne – stavet som i teamets ark
CANNOT = 'kan ikke beregnes'
UPLIFT_NAME = 'Uplift'
UPLIFT_START = 0.10           # ejerens beslutning 09-11-2026: uplift-cellen starter på 10 %
UPLIFT_MAX = 0.99             # beslutning 09-11-2026: kun 0–99 %
MAX_BYTES = 15_000_000
# Overskrifter, beregningen bruger (findes på navn, ikke placering). Extended Net Price er også pladsen for de nye kolonner.
REQUIRED = ('Unit List Price', 'Total Discounts', 'Price UOM', 'Prorated List Price', 'Quantity', 'Extended Net Price')
KNOWN = ('Product Number',) + REQUIRED   # overskriftsrækken genkendes på mindst HEADER_MIN af disse (review AFL-296-2, P2)
HEADER_MIN = 3
HEADER_SCAN = 200             # overskriftsrækken ligger i Ciscos fil i række 30 – den søges i de første rækker


class HwError(ValueError):
    """Filen kan ikke bruges. title = første linje (hvad er galt), hint = anden linje (hvad man gør)."""
    def __init__(self, title, hint=''):
        super().__init__(title + (' ' + hint if hint else ''))
        self.title, self.hint = title, hint


def _err_type():
    return HwError('Filen kan ikke bruges.', "Vælg Ciscos IB Assessment-fil i Excel-format (.xlsx).")


def _norm(t):
    """Overskrift/etiket sammenlignet uden forskel på store/små bogstaver, mellemrum, linjeskift og usynlige tegn."""
    return re.sub(r'[\s​‌‍﻿]+', ' ', str(t or '')).strip().casefold()


def _head_key(t):
    """Overskriftens navn uden en valutaangivelse bagefter, fx "Prorated List Price (USD)" = "prorated list price"."""
    return re.sub(r'\s*[\(\[]\s*usd\s*[\)\]]$', '', _norm(t))


def col_letter(i):
    """0 → A, 25 → Z, 26 → AA."""
    s = ''
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def col_index(ref):
    """'B12' → 1."""
    n = 0
    for ch in ref:
        if not ch.isalpha():
            break
        n = n * 26 + ord(ch.upper()) - 64
    return n - 1


def _sheet_ref(name):
    """Fanenavn til en formel: 'navn' med fordoblede apostroffer."""
    return "'" + name.replace("'", "''") + "'"


# ------------------------------------------------------------------------------------------------ læsning
def _text(el):
    """Tekst i <si>/<is>: <t> direkte eller i <r>-afsnit (fonetisk tekst <rPh> tages ikke med)."""
    if el is None:
        return ''
    parts = []
    for ch in el:
        if ch.tag == M + 't':
            parts.append(ch.text or '')
        elif ch.tag == M + 'r':
            t = ch.find(M + 't')
            parts.append(t.text or '' if t is not None else '')
    return ''.join(parts)


def _target(base, target):
    if target.startswith('/'):
        return target.lstrip('/')
    parts = (base.rsplit('/', 1)[0] + '/' + target).split('/') if '/' in base else target.split('/')
    out = []
    for p in parts:
        if p == '..':
            out and out.pop()
        elif p and p != '.':
            out.append(p)
    return '/'.join(out)


def read_book(data):
    """Læs Ciscos fil. Returnerer bl.a. {'name', 'cells': {(række, kolonne): celle}, 'widths', 'zip', 'sheet_path', 'rel_id'}.
    Rækker og kolonner tælles fra 0. En celle er (type, værdi, stil, rå) med typen 'n' tal, 's' tekst, 'b' sand/falsk,
    'e' fejlværdi, 'nocache' (formel uden beregnet værdi) eller 'blank'; rå = {'t', 'v', 'f', 'is'} som i filen."""
    if not data:
        raise _err_type()
    try:
        z = zipfile.ZipFile(io.BytesIO(data))
        names = set(z.namelist())
    except (zipfile.BadZipFile, ValueError, OSError):
        raise _err_type()
    if 'xl/workbook.xml' not in names:
        raise _err_type()
    try:
        wb = ET.fromstring(z.read('xl/workbook.xml'))
        sheets = [s for s in wb.iter(M + 'sheet')]
        if len(sheets) > 1:   # ejerens beslutning 09-11-2026
            raise HwError('Filen har flere faner.', 'Læg Ciscos rå IB Assessment-fil ind – ikke et ark, der allerede er regnet på.')
        if not sheets:
            raise _err_type()
        sheet = sheets[0]
        rels = {}
        if 'xl/_rels/workbook.xml.rels' in names:
            for r in ET.fromstring(z.read('xl/_rels/workbook.xml.rels')).iter(PKG + 'Relationship'):
                rels[r.get('Id')] = r.get('Target', '')
        path = _target('xl/workbook.xml', rels.get(sheet.get(R_ID), 'worksheets/sheet1.xml'))
        if path not in names:
            raise _err_type()
        strings = []
        if 'xl/sharedStrings.xml' in names:
            strings = [_text(si) for si in ET.fromstring(z.read('xl/sharedStrings.xml')).iter(M + 'si')]
        root = ET.fromstring(z.read(path))
    except HwError:
        raise
    except (KeyError, ET.ParseError, zipfile.BadZipFile, ValueError):
        raise _err_type()
    cells, widths = {}, {}
    sd = root.find(M + 'sheetData')
    for ri, row in enumerate(sd if sd is not None else []):
        r = int(row.get('r') or ri + 1) - 1
        ci_auto = 0
        for c in row.findall(M + 'c'):
            ref = c.get('r')
            ci = col_index(ref) if ref else ci_auto
            ci_auto = ci + 1
            t = c.get('t', 'n')
            xf = int(c.get('s', '0') or 0)
            v = c.find(M + 'v')
            raw = v.text if v is not None and v.text is not None else None
            f = c.find(M + 'f') is not None
            isel = c.find(M + 'is')
            rawd = {'t': t, 'v': raw, 'f': f, 'is': _text(isel) if isel is not None else None}
            if f and raw is None:
                val = ('nocache', None)   # review AFL-296-2: en formel uden resultat er ukendt – aldrig et tavst 0
            elif t == 's':
                val = ('s', strings[int(raw)] if raw is not None and raw.isdigit() and int(raw) < len(strings) else '')
            elif t == 'inlineStr':
                val = ('s', rawd['is'] or '')
            elif t == 'str':
                val = ('s', raw or '')
            elif t == 'b':
                val = ('b', raw in ('1', 'true')) if raw is not None else None
            elif t == 'e':
                val = ('e', raw or '#N/A')
            else:   # tal (også datoer, der er tal med datoformat)
                if raw is None or raw == '':
                    val = None
                else:
                    try:
                        num = float(raw)
                        val = ('n', int(num) if re.fullmatch(r'-?\d{1,15}', raw) else num)
                    except ValueError:
                        val = ('s', raw)
            if val is None:
                if xf:
                    cells[(r, ci)] = ('blank', None, xf, rawd)
                continue
            cells[(r, ci)] = (val[0], val[1], xf, rawd)
    cols = root.find(M + 'cols')
    for col in (cols if cols is not None else []):
        try:
            lo, hi, w = int(col.get('min')), int(col.get('max')), col.get('width')
        except (TypeError, ValueError):
            continue
        if w and col.get('hidden') not in ('1', 'true'):
            for k in range(lo - 1, min(hi, lo + 1000, 16384)):
                widths[k] = w
    return {'name': sheet.get('name') or 'Sheet1', 'cells': cells, 'widths': widths, 'zip': z, 'names': names,
            'sheet_path': path}


def _cell_text(cell):
    if not cell or cell[0] in ('blank', 'e', 'nocache'):
        return ''
    if cell[0] == 'n':
        v = cell[1]
        return str(int(v)) if isinstance(v, float) and v.is_integer() else str(v)
    return str(cell[1])


def _missing(names):
    q = ['"' + n + '"' for n in names]
    if len(q) == 1:
        return HwError(f'Filen mangler kolonnen {q[0]}.',
                       'Den skal bruges til beregningen. Hent filen fra Cisco igen, og læg den ind uden at ændre den.')
    return HwError(f'Filen mangler kolonnerne {", ".join(q[:-1])} og {q[-1]}.',
                   'De skal bruges til beregningen. Hent filen fra Cisco igen, og læg den ind uden at ændre den.')


def analyze(data):
    """Læs og kontrollér filen. Returnerer bogen plus overskriftsrække, kolonner, IB Assessment Number og linjernes rækker.
    Giver HwError (uden fil) ved forkert filtype, flere faner, manglende overskrifter/kolonner, manglende IB Assessment Number
    eller ingen linjer."""
    if len(data or b'') > MAX_BYTES:
        raise HwError('Filen er for stor.', 'Filen må højst fylde 15 MB.')
    book = read_book(data)
    cells = book['cells']
    rows = {}
    for (r, c) in cells:
        rows.setdefault(r, []).append(c)
    known = {_norm(n) for n in KNOWN}
    hr, heads = None, {}
    for r in sorted(rows):
        if r >= HEADER_SCAN:
            break
        h = {_head_key(_cell_text(cells[(r, c)])): c for c in sorted(rows[r], reverse=True) if _cell_text(cells[(r, c)]).strip()}
        if len(known & set(h)) >= HEADER_MIN:   # P2: rækken findes, selv om en påkrævet kolonne mangler
            hr, heads = r, h
            break
    if hr is None:
        raise HwError('Det ligner ikke en IB Assessment-fil fra Cisco.',
                      'Vi kan ikke finde rækken med kolonneoverskrifterne. Hent filen fra Cisco igen, og læg den ind uden at ændre den.')
    missing = [n for n in REQUIRED if _norm(n) not in heads]
    if missing:
        raise _missing(missing)
    ib = ''
    for r in sorted(x for x in rows if x < hr):
        cs = sorted(rows[r])
        for i, c in enumerate(cs):
            if _norm(_cell_text(cells[(r, c)])) == 'ib assessment number':
                for c2 in cs[i + 1:]:
                    t = _cell_text(cells[(r, c2)]).strip()
                    if t:
                        ib = t
                        break
            if ib:
                break
        if ib:
            break
    ib = re.sub(r'[^0-9A-Za-z_-]+', '', ib)[:40]
    if not ib:   # ejerens beslutning 09-11-2026
        raise HwError('Filen mangler IB Assessment Number øverst.', 'Det skal bruges i filnavnet. Hent filen fra Cisco igen.')
    lines = sorted(r for r in rows if r > hr and any(cells[(r, c)][0] == 'nocache' or (cells[(r, c)][0] != 'blank'
                                                     and _cell_text(cells[(r, c)]).strip()) for c in rows[r]))
    if not lines:
        raise HwError('Filen har ingen linjer.', 'Der står intet under kolonneoverskrifterne. Kontrollér, at det er den rigtige fil fra Cisco.')
    keep = set(lines) | {hr}
    width = max(c for (r, c) in cells if r in keep) + 1
    col = {n: heads[_norm(n)] for n in REQUIRED}
    return dict(book, header_row=hr, cols=col, width=width, ib=ib, lines=lines)


# ------------------------------------------------------------------------------------------------ beregning (mellemlagrede værdier)
class _Unknown(Exception):
    """En indgangscelle er en formel uden beregnet værdi – resultatet kendes først, når Excel regner."""


def _num(cell):
    """Tal som Excel ville regne med det (tom = 0; tekst med et tal = tallet; anden tekst = None)."""
    if not cell or cell[0] == 'blank':
        return 0.0
    if cell[0] == 'nocache':
        raise _Unknown()
    if cell[0] == 'n':
        return float(cell[1])
    if cell[0] == 'b':
        return 1.0 if cell[1] else 0.0
    if cell[0] == 'e':
        return None
    t = str(cell[1]).strip()
    if not t:
        return 0.0
    try:
        return float(t)
    except ValueError:
        return None


def line_values(a, r, uplift=UPLIFT_START):
    """Formlernes resultat for linjen (mellemlagret værdi i formelcellerne, så tallene også vises i programmer, der ikke regner
    selv). Samme regel som formlerne i build(); Excel regner alle formler igen ved åbning. None = ukendt (en indgangscelle er en
    formel uden beregnet værdi) – så gemmes intet tal, og Excel regner det ud."""
    g = lambda n: a['cells'].get((r, a['cols'][n]))
    try:
        ulp = _num(g('Unit List Price'))
        if not ulp:   # Unit List Price = 0 (eller tom/ulæselig) giver 0 – ingen fejlværdi
            return 0.0, 0.0, 0.0
        uom = g('Price UOM')
        if uom and uom[0] == 'nocache':
            raise _Unknown()
        if _norm(_cell_text(uom)) != 'annual':
            return CANNOT, CANNOT, CANNOT
        disc, qty, plp = _num(g('Total Discounts')) or 0.0, _num(g('Quantity')) or 0.0, _num(g('Prorated List Price')) or 0.0
    except _Unknown:
        return None, None, None
    cost = ulp * (1 - disc / 100) / 12
    sale = cost / (1 - uplift)
    period = 0.0 if not qty else sale * plp / (ulp * qty) * 12 * qty
    return cost, sale, period


def cannot_count(a):
    """Antal linjer, der får "kan ikke beregnes" (samme regel som formlerne – kun en optælling af filens indhold)."""
    return sum(1 for r in a['lines'] if line_values(a, r)[0] == CANNOT)


# ------------------------------------------------------------------------------------------------ Excel (oven på Ciscos fil)
def filename(ib, today):
    """"Beregning HW Support <dd.mm.åååå>_<IB Assessment Number>.xlsx" (dagens dato, ejerens beslutning 09-11-2026)."""
    return f'Beregning HW Support {today.strftime("%d.%m.%Y")}_{ib}.xlsx'


def _rgb(hex_color):
    return 'FF' + hex_color.lstrip('#').upper()


def _prefix(xml, tag):
    """Navnerumspræfikset på rodelementet (fx '' eller 'x:'), så tilføjelser følger filens egen skrivemåde."""
    m = re.search(r'<([\w.-]+:)?' + tag + r'[\s/>]', xml)
    return (m.group(1) or '') if m else ''


def _open(xml, p, tag):
    """Find åbningstagget <p:tag …>. Et selvlukkende element (fx <numFmts count="0"/>) udvides først til et tomt par, så der kan
    tilføjes elementer. Returnerer (xml, match eller None) – match.end() er lige efter åbningstagget (review AFL-296-4)."""
    pat = r'<' + re.escape(p + tag) + r'((?:\s[^>]*?)?)\s*(/?)>'
    m = re.search(pat, xml)
    if m and m.group(2):
        xml = xml[:m.start()] + f'<{p}{tag}{m.group(1)}></{p}{tag}>' + xml[m.end():]
        m = re.search(pat, xml)
    return xml, m


def _add_last(xml, tag, items):
    """Tilføj elementer sidst i rodelementet <tag> (Relationships/Types) med filens eget præfiks. items(p) giver teksten."""
    p = _prefix(xml, tag)
    xml, m = _open(xml, p, tag)
    if not m:
        raise _err_type()
    end = xml.rindex('</' + p + tag + '>')
    return xml[:end] + items(p) + xml[end:]


def _drop(xml, tag, needle):
    """Fjern elementer <tag …needle…/> (også med præfiks og som tomt par) – bruges til Excels beregningskæde."""
    # præfiksgruppen matcher altid (evt. tom), så sluttagget også passer uden præfiks (review AFL-296-6)
    return re.sub(r'<((?:[\w.-]+:)?)' + tag + r'\b[^>]*' + needle + r'[^>]*?(?:/>|>\s*</\1' + tag + r'\s*>)', '', xml)


def _append(xml, p, tag, items, before=()):
    """Tilføj elementer sidst i <p:tag> og ret count. Findes elementet ikke, oprettes det før det første af `before`.
    Returnerer (ny xml, indeks for første tilføjede element)."""
    xml, m = _open(xml, p, tag)   # også et tomt, selvlukkende element som <numFmts count="0"/>
    if not m:
        pos = None
        for b in before:
            mb = re.search(r'<' + re.escape(p + b) + r'[\s/>]', xml)
            if mb:
                pos = mb.start()
                break
        if pos is None:
            pos = xml.rindex('</' + p + 'styleSheet>')
        xml = xml[:pos] + f'<{p}{tag} count="0"></{p}{tag}>' + xml[pos:]
        xml, m = _open(xml, p, tag)
    end = xml.index('</' + p + tag + '>', m.end())
    inner = xml[m.end():end]
    child = {'numFmts': 'numFmt', 'fonts': 'font', 'fills': 'fill', 'borders': 'border', 'cellXfs': 'xf'}[tag]
    n = len(re.findall(r'<' + re.escape(p + child) + r'[\s/>]', inner))   # det faktiske antal (count kan være forkert)
    open_tag = re.sub(r'\scount="\d*"', '', xml[m.start():m.end()]).rstrip('>').rstrip()
    new = f'{open_tag} count="{n + len(items)}">' + inner + ''.join(items)
    return xml[:m.start()] + new + xml[end:], n


def _styles(xml):
    """Tilføj de nye celleformater sidst i Ciscos styles.xml (eksisterende formater og deres numre er uændrede).
    Returnerer (ny xml, {navn: xf-nummer})."""
    p = _prefix(xml, 'styleSheet')
    ids = [int(x) for x in re.findall(r'<' + re.escape(p) + r'numFmt\s[^>]*numFmtId="(\d+)"', xml)]
    pct = max([163] + ids) + 1
    xml, _ = _append(xml, p, 'numFmts', [f'<{p}numFmt numFmtId="{pct}" formatCode="0 %"/>'], before=('fonts',))
    font = lambda bold, color, size=10: (f'<{p}font>' + (f'<{p}b/>' if bold else '') + f'<{p}sz val="{size}"/>'
                                         f'<{p}color rgb="{_rgb(color)}"/><{p}name val="Arial"/><{p}family val="2"/></{p}font>')
    xml, f0 = _append(xml, p, 'fonts', [font(True, A.GREY_800), font(False, A.GREY_800), font(True, A.WHITE, 11), font(True, A.GREY_600)],
                      before=('fills',))
    fill = lambda c: f'<{p}fill><{p}patternFill patternType="solid"><{p}fgColor rgb="{_rgb(c)}"/><{p}bgColor indexed="64"/></{p}patternFill></{p}fill>'
    xml, l0 = _append(xml, p, 'fills', [fill(A.YELLOW), fill(A.STATUS['pending'][0]), fill(A.RED_600)], before=('borders',))
    side = lambda s, c: f'<{p}{s} style="thin"><{p}color rgb="{_rgb(c)}"/></{p}{s}>'
    xml, b0 = _append(xml, p, 'borders', [
        f'<{p}border><{p}left/><{p}right/><{p}top/>{side("bottom", A.GREY_200)}<{p}diagonal/></{p}border>',
        f'<{p}border>{side("left", A.GREY_300)}{side("right", A.GREY_300)}{side("top", A.GREY_300)}{side("bottom", A.GREY_300)}<{p}diagonal/></{p}border>'],
        before=('cellStyleXfs', 'cellXfs'))
    xf = lambda num, font_, fill_, border, align='': (f'<{p}xf numFmtId="{num}" fontId="{font_}" fillId="{fill_}" borderId="{border}" xfId="0"'
                                                      ' applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"'
                                                      + (f' applyAlignment="1"><{p}alignment {align}/></{p}xf>' if align else '/>'))
    names = ('head', 'yhead', 'ycell', 'internal', 'label', 'wrap', 'pct')
    xml, x0 = _append(xml, p, 'cellXfs', [
        xf(0, f0, 0, b0),                                            # head: fed, grå bundlinje
        xf(0, f0, l0, b0, 'vertical="top" wrapText="1"'),            # yhead: fed på Ateas gul
        xf(4, f0 + 1, l0 + 1, 0),                                    # ycell: lys gul, #,##0.00
        xf(0, f0 + 2, l0 + 2, 0),                                    # internal: hvid på rød
        xf(0, f0 + 3, 0, 0, 'vertical="top"'),                       # label
        xf(0, f0 + 1, 0, 0, 'vertical="top" wrapText="1"'),          # wrap
        xf(pct, f0 + 1, l0 + 1, b0 + 1)], before=('cellStyles',))    # pct: 0 %, lys gul, tynd kant
    return xml, {n: x0 + i for i, n in enumerate(names)}


def _c(ref, s=None, t=None, v=None, f=None, inline=None):
    sa = f' r="{ref}"' + (f' s="{s}"' if s is not None else '')
    if inline is not None:
        return f'<c{sa} t="inlineStr"><is><t xml:space="preserve">{escape(inline)}</t></is></c>'
    a = sa + (f' t="{t}"' if t else '')
    body = ''
    if f is not None:
        body += f'<f>{escape(f)}</f>'
    if v is not None:
        body += f'<v>{escape(str(v))}</v>'
    return f'<c{a}>{body}</c>' if body else f'<c{a}/>'


def _copy_cell(ref, cell, s, src_ref):
    """En af Ciscos celler i fanen Beregning: samme værdi, type og (medmindre s er givet) celleformat. En formelcelle bliver en
    henvisning til cellen i Ciscos fane (beholder dens beregnede værdi, hvis der er en)."""
    kind, _, xf, raw = cell
    s = xf if s is None else s
    t, v = raw['t'], raw['v']
    if raw['f']:
        tt = t if t in ('str', 'b', 'e') else None
        return _c(ref, s, tt, v, f=src_ref)
    if kind == 'blank':
        return _c(ref, s)
    if t in ('inlineStr', 's'):   # tekst skrives i cellen, så Ciscos fælles tekstliste (sharedStrings.xml) står uændret
        return _c(ref, s, inline=cell[1] or '')
    return _c(ref, s, t if t != 'n' else None, v)


def _calc_sheet(a, sty):
    cells, hr, width = a['cells'], a['header_row'], a['width']
    after = a['cols']['Extended Net Price']
    newc = lambda c: c if c <= after else c + len(NEW_COLS)
    L = {n: col_letter(newc(c)) for n, c in a['cols'].items()}
    kc, sc, pc = after + 1, after + 2, after + 3
    K, S, P = col_letter(kc), col_letter(sc), col_letter(pc)
    last = max(newc(width - 1), pc)
    src = _sheet_ref(a['out_name'])
    rows = []
    hcells = []
    for c in range(width):
        ref = col_letter(newc(c)) + '1'
        cell = cells.get((hr, c))
        hcells.append(_copy_cell(ref, cell, sty['head'], f'{src}!{col_letter(c)}{hr + 1}') if cell else _c(ref, sty['head']))
    for i, name in enumerate(NEW_COLS):
        hcells.append(_c(col_letter(after + 1 + i) + '1', sty['yhead'], inline=name))
    hcells.sort(key=lambda x: col_index(re.search(r'r="([A-Z]+)', x).group(1)))
    rows.append('<row r="1">' + ''.join(hcells) + '</row>')
    for out_r, r in enumerate(a['lines'], start=1):
        n = out_r + 1
        cs = []
        for c in range(width):
            cell = cells.get((r, c))
            if cell:
                cs.append((newc(c), _copy_cell(f'{col_letter(newc(c))}{n}', cell, None, f'{src}!{col_letter(c)}{r + 1}')))
        ulp, uom, disc, qty, plp = (L[x] + str(n) for x in ('Unit List Price', 'Price UOM', 'Total Discounts', 'Quantity', 'Prorated List Price'))
        vals = line_values(a, r)
        forms = (f'IF(IFERROR({ulp}*1,0)=0,0,IF(TRIM({uom})="Annual",{ulp}*(1-{disc}/100)/12,"{CANNOT}"))',
                 f'IF(ISNUMBER({K}{n}),{K}{n}/(1-{UPLIFT_NAME}),"{CANNOT}")',
                 f'IF(ISNUMBER({S}{n}),IF(IFERROR({ulp}*{qty},0)=0,0,{S}{n}*{plp}/({ulp}*{qty})*12*{qty}),"{CANNOT}")')
        for k, (fm, v) in enumerate(zip(forms, vals)):
            if v is None:
                x = _c(f'{col_letter(kc + k)}{n}', sty['ycell'], f=fm)
            elif v == CANNOT:
                x = _c(f'{col_letter(kc + k)}{n}', sty['ycell'], 'str', CANNOT, f=fm)
            else:
                x = _c(f'{col_letter(kc + k)}{n}', sty['ycell'], None, repr(float(v)), f=fm)
            cs.append((kc + k, x))
        cs.sort(key=lambda x: x[0])
        rows.append(f'<row r="{n}">' + ''.join(x for _, x in cs) + '</row>')
    nrow = len(a['lines']) + 1
    widths = {newc(c): w for c, w in a['widths'].items() if c < width}
    for k in range(3):
        widths[kc + k] = '18'
    cols = ''.join(f'<col min="{c + 1}" max="{c + 1}" width="{w}" customWidth="1"/>' for c, w in sorted(widths.items()))
    ref = f'A1:{col_letter(last)}{nrow}'
    xml = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="{NS_MAIN}" xmlns:r="{NS_REL}">'
           f'<sheetPr filterMode="0"/><dimension ref="{ref}"/>'
           '<sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
           '<selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>'
           '<sheetFormatPr defaultRowHeight="15"/>' + (f'<cols>{cols}</cols>' if cols else '') +
           '<sheetData>' + ''.join(rows) + f'</sheetData><autoFilter ref="{ref}"/>'
           '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>')
    return xml, f"{_sheet_ref(SHEET_CALC)}!$A$1:${col_letter(last)}${nrow}"


def _param_sheet(sty):
    return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="{NS_MAIN}" xmlns:r="{NS_REL}">'
            '<dimension ref="A1:B5"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>'
            '<cols><col min="1" max="1" width="60" customWidth="1"/><col min="2" max="2" width="12" customWidth="1"/></cols><sheetData>'
            '<row r="1">' + _c('A1', sty['internal'], inline='Intern – indeholder kostpriser') + '</row>'
            '<row r="3">' + _c('A3', sty['label'], inline='Uplift (dækningsgrad) %') + _c('B3', sty['pct'], None, repr(UPLIFT_START)) + '</row>'
            '<row r="4">' + _c('A4', sty['wrap'], inline='Skriv dækningsgraden i procent. Salgspris = kostpris ÷ (1 − dækningsgrad).') + '</row>'
            '<row r="5">' + _c('A5', sty['wrap'], inline='Når du ændrer tallet, regnes alle linjer i fanen Beregning om.') + '</row>'
            '</sheetData><dataValidations count="1"><dataValidation type="decimal" allowBlank="1" showErrorMessage="1" '
            'errorTitle="Dækningsgrad" error="Skriv en dækningsgrad mellem 0 og 99 %." sqref="B3">'
            f'<formula1>0</formula1><formula2>{UPLIFT_MAX}</formula2></dataValidation></dataValidations>'
            '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>')


def _workbook(xml, cisco_rid, rid_calc, rid_param, filter_ref, rename=None):
    """Fanelisten Beregning · Ciscos fane · Parameter, navnene Uplift og filteret, regn alt ved åbning, Beregning åbnes først.
    Alt andet i Ciscos workbook.xml (fx datosystemet date1904) står uændret."""
    p = _prefix(xml, 'workbook')
    ms = re.search(r'<' + re.escape(p) + r'sheets\b[^>]*>(.*?)</' + re.escape(p) + r'sheets>', xml, re.S)
    if not ms:
        raise _err_type()
    inner = ms.group(1)
    ids = [int(x) for x in re.findall(r'sheetId="(\d+)"', inner)] or [1]
    rattr = re.search(r'(\w+):id="' + re.escape(cisco_rid) + '"', inner)
    rp = rattr.group(1) if rattr else 'r'
    if rename:
        inner = re.sub(r'(<' + re.escape(p) + r'sheet\b[^>]*\bname=)("[^"]*"|\'[^\']*\')', lambda m: m.group(1) + quoteattr(rename), inner, count=1)
    root = re.search(r'<' + re.escape(p) + r'workbook\b[^>]*>', xml).group(0)
    decl = '' if re.search(r'xmlns:' + rp + '=', root) else f' xmlns:{rp}="{NS_REL}"'   # fx openpyxl skriver det på selve fanen
    new = (f'<{p}sheet name="{SHEET_CALC}" sheetId="{max(ids) + 1}" {rp}:id="{rid_calc}"{decl}/>' + inner +
           f'<{p}sheet name="{SHEET_PARAM}" sheetId="{max(ids) + 2}" {rp}:id="{rid_param}"{decl}/>')
    xml = xml[:ms.start(1)] + new + xml[ms.end(1):]
    # eksisterende navne med localSheetId henviste til fane 0 (Ciscos) – den er nu fane 1
    xml = re.sub(r'(<' + re.escape(p) + r'definedName\b[^>]*\blocalSheetId=")(\d+)"', lambda m: f'{m.group(1)}{int(m.group(2)) + 1}"', xml)
    xml, _ = _open(xml, p, 'definedNames')   # et tomt <definedNames/> udvides
    names = (f'<{p}definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">{escape(filter_ref)}</{p}definedName>'
             f'<{p}definedName name="{UPLIFT_NAME}">{SHEET_PARAM}!$B$3</{p}definedName>')
    if re.search(r'<' + re.escape(p) + r'definedNames\b[^>]*>', xml):
        xml = xml.replace(f'</{p}definedNames>', names + f'</{p}definedNames>', 1)
    else:
        pos = max(m.end() for m in re.finditer(r'</' + re.escape(p) + r'(sheets|functionGroups|externalReferences)>', xml))
        xml = xml[:pos] + f'<{p}definedNames>{names}</{p}definedNames>' + xml[pos:]
    mc = re.search(r'<' + re.escape(p) + r'calcPr\b([^>]*?)(/?)>', xml)
    if mc:
        attrs = re.sub(r'\sfullCalcOnLoad="[^"]*"', '', mc.group(1))
        xml = xml[:mc.start()] + f'<{p}calcPr{attrs} fullCalcOnLoad="1"{mc.group(2)}>' + xml[mc.end():]
    else:
        pos = xml.index(f'</{p}definedNames>') + len(f'</{p}definedNames>')
        xml = xml[:pos] + f'<{p}calcPr calcId="191029" fullCalcOnLoad="1"/>' + xml[pos:]
    # Beregning åbnes først (fane 0)
    for _ in range(2):   # activeTab og firstSheet (standard = 0)
        xml = re.sub(r'(<' + re.escape(p) + r'workbookView\b[^>]*?)\s(activeTab|firstSheet)="\d+"', r'\1', xml)
    return xml


def build(data, today):
    """Lav beregningsarket. Returnerer (filnavn, xlsx-bytes, {'lines': antal linjer, 'cannot': antal "kan ikke beregnes"})."""
    a = analyze(data)
    z, names = a['zip'], a['names']
    out_name = a['name']
    rename = None
    if out_name.casefold() in (SHEET_CALC.casefold(), SHEET_PARAM.casefold()):
        out_name = rename = (out_name + ' (Cisco)')[:31]
    a['out_name'] = out_name
    try:
        styles = z.read('xl/styles.xml').decode('utf-8') if 'xl/styles.xml' in names else None
        wbxml = z.read('xl/workbook.xml').decode('utf-8')
        rels = z.read('xl/_rels/workbook.xml.rels').decode('utf-8')
        ctypes = z.read('[Content_Types].xml').decode('utf-8')
        sheet_xml = z.read(a['sheet_path']).decode('utf-8')
    except (KeyError, UnicodeDecodeError):
        raise _err_type()
    if styles is None:
        styles = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="{NS_MAIN}"><fonts count="1"><font>'
                  '<sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill>'
                  '<fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/>'
                  '<diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>'
                  '</cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
                  '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')
        rels = _add_last(rels, 'Relationships', lambda q: f'<{q}Relationship Id="rIdHwStyles" Type="http://schemas.openxmlformats.org/'
                         'officeDocument/2006/relationships/styles" Target="styles.xml"/>')
        ctypes = _add_last(ctypes, 'Types', lambda q: f'<{q}Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-'
                           'officedocument.spreadsheetml.styles+xml"/>')
    styles, sty = _styles(styles)
    calc_xml, filter_ref = _calc_sheet(a, sty)
    # relationer: to nye faner; Excels beregningskæde udelades (fanernes rækkefølge ændres – Excel laver den selv igen)
    rel_ids = set(re.findall(r'Id="([^"]+)"', rels))
    rid_calc, rid_param = 'rIdHwCalc', 'rIdHwParam'
    while rid_calc in rel_ids or rid_param in rel_ids:
        rid_calc, rid_param = rid_calc + 'X', rid_param + 'X'
    # review AFL-296-4: relationer og indholdstyper tilføjes og fjernes med filens eget præfiks (fx ns0:Relationships)
    rels = _drop(rels, 'Relationship', 'calcChain')
    rels = _add_last(rels, 'Relationships', lambda q: f'<{q}Relationship Id="{rid_calc}" Type="{REL_SHEET}" Target="worksheets/hwcalc_beregning.xml"/>'
                     f'<{q}Relationship Id="{rid_param}" Type="{REL_SHEET}" Target="worksheets/hwcalc_parameter.xml"/>')
    ctypes = _drop(ctypes, 'Override', 'calcChain')
    ctypes = _add_last(ctypes, 'Types', lambda q: f'<{q}Override PartName="/{PART_CALC}" ContentType="{CT_SHEET}"/>'
                       f'<{q}Override PartName="/{PART_PARAM}" ContentType="{CT_SHEET}"/>')
    cisco_rid = None
    for r in ET.fromstring(z.read('xl/workbook.xml')).iter(M + 'sheet'):
        cisco_rid = r.get(R_ID)
    wbxml = _workbook(wbxml, cisco_rid or 'rId1', rid_calc, rid_param, filter_ref, rename)
    # Ciscos fane: kun markeringen "valgt fane" fjernes (ellers åbner Excel med to grupperede faner)
    sheet_xml = re.sub(r'(<(?:\w+:)?sheetView\b[^>]*?)\s+tabSelected="(?:1|true)"', r'\1', sheet_xml)
    out = io.BytesIO()
    changed = {'xl/styles.xml': styles, 'xl/workbook.xml': wbxml, 'xl/_rels/workbook.xml.rels': rels, '[Content_Types].xml': ctypes,
               a['sheet_path']: sheet_xml}
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zo:
        zo.writestr('[Content_Types].xml', changed['[Content_Types].xml'])
        for info in z.infolist():
            n = info.filename
            if n == '[Content_Types].xml' or n.endswith('calcChain.xml') or n in (PART_CALC, PART_PARAM):
                continue
            zo.writestr(n, changed[n].encode('utf-8') if n in changed else z.read(n))
        if 'xl/styles.xml' not in names:
            zo.writestr('xl/styles.xml', styles.encode('utf-8'))
        zo.writestr(PART_CALC, calc_xml.encode('utf-8'))
        zo.writestr(PART_PARAM, _param_sheet(sty).encode('utf-8'))
    return filename(a['ib'], today), out.getvalue(), {'lines': len(a['lines']), 'cannot': cannot_count(a)}
