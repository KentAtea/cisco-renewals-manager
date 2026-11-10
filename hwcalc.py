"""#291 (v1.57.0) Beregning HW Support – Step 1.

EA-teamet trækker Ciscos rå IB Assessment-eksport (xlsx, én fane) ind og får straks teamets beregningsark tilbage som Excel.
Intet gemmes i databasen, og Ciscos fil ændres ikke. Krav og beregningsregler: issue #291 (ejerens beslutninger 09-11-2026),
designspec issuecomment-6740950122.

Den nye fil har fanerne (i denne rækkefølge):
  Beregning      – Ciscos overskrifter i række 1 (fed, filter) og alle linjer med uændrede værdier og typer; lige efter
                   Extended Net Price tre gule kolonner med teamets navne og rigtige Excel-formler.
  <Ciscos fane>  – Ciscos fane med samme navn, værdier, typer, talformater, skrift, fyldfarver, flettede celler og bredder.
  Parameter      – den navngivne celle Uplift (dækningsgrad), startværdi 10 %, kun 0–99 % (Excels egen kontrol).

Formlerne (pr. linje, issuets regler):
  Kost pris pr måned      = Unit List Price × (1 − Total Discounts/100) ÷ 12   (Price UOM = Annual)
  Salgspris pr. måned     = Kost pris pr måned ÷ (1 − Uplift)                  (dækningsgrad)
  Salgspris for perioden  = Salgspris pr. måned × måneder × Quantity, måneder = Prorated List Price ÷ (Unit List Price × Quantity) × 12
  Unit List Price = 0 giver 0. Anden Price UOM end Annual, eller pris uden UOM: "kan ikke beregnes".

Filen læses kun med standardbiblioteket (zipfile + ElementTree); Excel skrives med det medfølgende xlsxwriter.
"""
import io
import re
import zipfile
import xml.etree.ElementTree as ET

import atea_style as A

M = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
R_ID = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
PKG = '{http://schemas.openxmlformats.org/package/2006/relationships}'

SHEET_CALC = 'Beregning'
SHEET_PARAM = 'Parameter'
NEW_COLS = ('Kost pris pr måned', 'Salgspris pr. måned', 'Salgspris for perioden')   # teamets navne – stavet som i teamets ark
CANNOT = 'kan ikke beregnes'
UPLIFT_NAME = 'Uplift'
UPLIFT_START = 0.10           # ejerens beslutning 09-11-2026: uplift-cellen starter på 10 %
UPLIFT_MAX = 0.99             # beslutning 09-11-2026: kun 0–99 %
MAX_BYTES = 15_000_000
# Overskrifter, beregningen bruger (findes på navn, ikke placering). Extended Net Price er også pladsen for de nye kolonner.
REQUIRED = ('Unit List Price', 'Total Discounts', 'Price UOM', 'Prorated List Price', 'Quantity', 'Extended Net Price')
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


def _styles(z):
    """Celleformater fra styles.xml: liste pr. xf-indeks med talformat, skrift, fyld og justering."""
    try:
        root = ET.fromstring(z.read('xl/styles.xml'))
    except KeyError:
        return []
    fmts = {int(n.get('numFmtId')): n.get('formatCode', '') for n in root.iter(M + 'numFmt') if n.get('numFmtId', '').isdigit()}
    fonts = []
    fs = root.find(M + 'fonts')
    for f in (fs if fs is not None else []):
        d = {}
        if f.find(M + 'b') is not None and f.find(M + 'b').get('val', '1') not in ('0', 'false'):
            d['bold'] = True
        if f.find(M + 'i') is not None and f.find(M + 'i').get('val', '1') not in ('0', 'false'):
            d['italic'] = True
        sz = f.find(M + 'sz')
        if sz is not None and sz.get('val'):
            try:
                d['font_size'] = float(sz.get('val'))
            except ValueError:
                pass
        nm = f.find(M + 'name')
        if nm is not None and nm.get('val'):
            d['font_name'] = nm.get('val')
        co = f.find(M + 'color')
        if co is not None and len(co.get('rgb', '')) == 8:
            d['font_color'] = '#' + co.get('rgb')[2:]
        fonts.append(d)
    fills = []
    fl = root.find(M + 'fills')
    for f in (fl if fl is not None else []):
        p = f.find(M + 'patternFill')
        d = {}
        if p is not None and p.get('patternType') == 'solid':
            fg = p.find(M + 'fgColor')
            if fg is not None and len(fg.get('rgb', '')) == 8:
                d['bg_color'] = '#' + fg.get('rgb')[2:]
        fills.append(d)
    xfs = []
    cx = root.find(M + 'cellXfs')
    for x in (cx if cx is not None else []):
        nid = int(x.get('numFmtId', '0') or 0)
        d = {'num': nid if nid < 164 else fmts.get(nid, 0)}
        if nid in fmts and nid >= 164:
            d['num'] = fmts[nid]
        st = {}
        fid = int(x.get('fontId', '0') or 0)
        if 0 <= fid < len(fonts):
            st.update(fonts[fid])
        lid = int(x.get('fillId', '0') or 0)
        if 0 <= lid < len(fills):
            st.update(fills[lid])
        al = x.find(M + 'alignment')
        if al is not None:
            if al.get('wrapText') in ('1', 'true'):
                st['text_wrap'] = True
            if al.get('horizontal') in ('left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed'):
                st['align'] = {'centerContinuous': 'center_across'}.get(al.get('horizontal'), al.get('horizontal'))
            if al.get('vertical') in ('top', 'center', 'bottom', 'justify', 'distributed'):
                st['valign'] = {'center': 'vcenter'}.get(al.get('vertical'), al.get('vertical'))
        d['style'] = st
        xfs.append(d)
    return xfs


def read_book(data):
    """Læs Ciscos fil. Returnerer {'name', 'cells': {(række, kolonne): (type, værdi, xf)}, 'merges', 'widths', 'heights', 'xfs'}.
    Rækker og kolonner tælles fra 0. Typer: 'n' tal, 's' tekst, 'b' sand/falsk, 'e' fejlværdi."""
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
            path = 'xl/worksheets/sheet1.xml'
        strings = []
        if 'xl/sharedStrings.xml' in names:
            strings = [_text(si) for si in ET.fromstring(z.read('xl/sharedStrings.xml')).iter(M + 'si')]
        xfs = _styles(z)
        root = ET.fromstring(z.read(path))
    except HwError:
        raise
    except (KeyError, ET.ParseError, zipfile.BadZipFile, ValueError):
        raise _err_type()
    cells, heights, widths, merges = {}, {}, {}, []
    sd = root.find(M + 'sheetData')
    for ri, row in enumerate(sd if sd is not None else []):
        r = int(row.get('r') or ri + 1) - 1
        if row.get('customHeight') in ('1', 'true') and row.get('ht'):
            try:
                heights[r] = float(row.get('ht'))
            except ValueError:
                pass
        ci_auto = 0
        for c in row.findall(M + 'c'):
            ref = c.get('r')
            ci = col_index(ref) if ref else ci_auto
            ci_auto = ci + 1
            t = c.get('t', 'n')
            xf = int(c.get('s', '0') or 0)
            v = c.find(M + 'v')
            raw = v.text if v is not None and v.text is not None else None
            if t == 's':
                val = ('s', strings[int(raw)] if raw is not None and raw.isdigit() and int(raw) < len(strings) else '')
            elif t == 'inlineStr':
                val = ('s', _text(c.find(M + 'is')))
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
                    cells[(r, ci)] = ('blank', None, xf)
                continue
            cells[(r, ci)] = (val[0], val[1], xf)
    cols = root.find(M + 'cols')
    for col in (cols if cols is not None else []):
        try:
            lo, hi, w = int(col.get('min')), int(col.get('max')), float(col.get('width', '0'))
        except (TypeError, ValueError):
            continue
        if col.get('customWidth') in ('1', 'true') or col.get('width'):
            for k in range(lo - 1, min(hi, 16384)):
                widths[k] = w
    mc = root.find(M + 'mergeCells')
    for m in (mc if mc is not None else []):
        ref = m.get('ref', '')
        if ':' in ref:
            a, b = ref.split(':', 1)
            merges.append((int(re.sub(r'\D', '', a)) - 1, col_index(a), int(re.sub(r'\D', '', b)) - 1, col_index(b)))
    return {'name': sheet.get('name') or 'Sheet1', 'cells': cells, 'merges': merges, 'widths': widths, 'heights': heights, 'xfs': xfs}


def _cell_text(cell):
    if not cell or cell[0] in ('blank', 'e'):
        return ''
    if cell[0] == 'n':
        v = cell[1]
        return str(int(v)) if isinstance(v, float) and v.is_integer() else str(v)
    return str(cell[1])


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
    hr, heads = None, {}
    for r in sorted(rows):
        if r >= HEADER_SCAN:
            break
        h = {_head_key(_cell_text(cells[(r, c)])): c for c in rows[r] if _cell_text(cells[(r, c)]).strip()}
        if 'product number' in h and 'extended net price' in h:
            hr, heads = r, h
            break
    if hr is None:
        raise HwError('Det ligner ikke en IB Assessment-fil fra Cisco.',
                      'Vi kan ikke finde rækken med kolonneoverskrifterne. Hent filen fra Cisco igen, og læg den ind uden at ændre den.')
    missing = [n for n in REQUIRED if _norm(n) not in heads]
    if missing:
        q = ['"' + n + '"' for n in missing]
        if len(q) == 1:
            raise HwError(f'Filen mangler kolonnen {q[0]}.',
                          'Den skal bruges til beregningen. Hent filen fra Cisco igen, og læg den ind uden at ændre den.')
        raise HwError(f'Filen mangler kolonnerne {", ".join(q[:-1])} og {q[-1]}.',
                      'De skal bruges til beregningen. Hent filen fra Cisco igen, og læg den ind uden at ændre den.')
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
    lines = sorted(r for r in rows if r > hr and any(cells[(r, c)][0] != 'blank' and _cell_text(cells[(r, c)]).strip()
                                                     for c in rows[r]))
    if not lines:
        raise HwError('Filen har ingen linjer.', 'Der står intet under kolonneoverskrifterne. Kontrollér, at det er den rigtige fil fra Cisco.')
    keep = set(lines) | {hr}
    width = max(c for (r, c) in cells if r in keep) + 1
    col = {n: heads[_norm(n)] for n in REQUIRED}
    return dict(book, header_row=hr, cols=col, width=width, ib=ib, lines=lines)


# ------------------------------------------------------------------------------------------------ beregning (mellemlagrede værdier)
def _num(cell):
    """Tal som Excel ville regne med det (tom = 0; tekst med et tal = tallet; anden tekst = None)."""
    if not cell or cell[0] == 'blank':
        return 0.0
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
    """Formlernes resultat for linjen (bruges som mellemlagret værdi i formelcellerne, så tallene også vises i programmer,
    der ikke regner selv). Samme regel som formlerne i build(); Excel regner alligevel formlerne igen ved åbning."""
    g = lambda n: a['cells'].get((r, a['cols'][n]))
    ulp = _num(g('Unit List Price'))
    if not ulp:   # Unit List Price = 0 (eller tom/ulæselig) giver 0 – ingen fejlværdi
        return 0.0, 0.0, 0.0
    if _norm(_cell_text(g('Price UOM'))) != 'annual':
        return CANNOT, CANNOT, CANNOT
    disc, qty, plp = _num(g('Total Discounts')) or 0.0, _num(g('Quantity')) or 0.0, _num(g('Prorated List Price')) or 0.0
    cost = ulp * (1 - disc / 100) / 12
    sale = cost / (1 - uplift)
    period = 0.0 if not qty else sale * plp / (ulp * qty) * 12 * qty
    return cost, sale, period


def cannot_count(a):
    """Antal linjer, der får "kan ikke beregnes" (samme regel som formlerne – kun en optælling af filens indhold)."""
    return sum(1 for r in a['lines'] if line_values(a, r)[0] == CANNOT)


# ------------------------------------------------------------------------------------------------ Excel
def filename(ib, today):
    """"Beregning HW Support <dd.mm.åååå>_<IB Assessment Number>.xlsx" (dagens dato, ejerens beslutning 09-11-2026)."""
    return f'Beregning HW Support {today.strftime("%d.%m.%Y")}_{ib}.xlsx'


def _write(ws, r, c, cell, fmt):
    kind, val = cell[0], cell[1]
    if kind == 'n':
        ws.write_number(r, c, val, fmt)
    elif kind == 's':
        if val == '':
            ws.write_blank(r, c, None, fmt)
        else:
            ws.write_string(r, c, val, fmt)
    elif kind == 'b':
        ws.write_boolean(r, c, val, fmt)
    elif kind == 'e':
        ws.write_formula(r, c, '=' + ('NA()' if val == '#N/A' else val), fmt, val)
    elif fmt is not None:
        ws.write_blank(r, c, None, fmt)


def build(data, today):
    """Lav beregningsarket. Returnerer (filnavn, xlsx-bytes, {'lines': antal linjer, 'cannot': antal "kan ikke beregnes"})."""
    a = analyze(data)
    out = io.BytesIO()
    wb = A.workbook(out)
    cells, xfs, hr, width = a['cells'], a['xfs'], a['header_row'], a['width']

    cisco_name = a['name']
    if cisco_name.casefold() in (SHEET_CALC.casefold(), SHEET_PARAM.casefold()):
        cisco_name = (cisco_name + ' (Cisco)')[:31]
    wc = wb.add_worksheet(SHEET_CALC)
    wo = wb.add_worksheet(cisco_name)
    wp = wb.add_worksheet(SHEET_PARAM)
    wb.define_name(UPLIFT_NAME, f"='{SHEET_PARAM}'!$B$3")

    # Formater
    cache = {}

    def num_fmt(xf):
        """Kun talformatet (fanen Beregning: teamets ark – værdier og typer som hos Cisco, fx datoer som datoer)."""
        n = xfs[xf]['num'] if 0 <= xf < len(xfs) else 0
        if not n:
            return None
        k = ('n', n)
        if k not in cache:
            cache[k] = wb.add_format({'num_format': n})
        return cache[k]

    def full_fmt(xf):
        """Ciscos celleformat (fanen med Ciscos originale indhold)."""
        if not (0 <= xf < len(xfs)):
            return None
        k = ('f', xf)
        if k not in cache:
            d = dict(xfs[xf]['style'])
            if xfs[xf]['num']:
                d['num_format'] = xfs[xf]['num']
            cache[k] = wb.add_format(d) if d else None
        return cache[k]

    head = wb.add_format({'bold': True, 'bottom': 1, 'bottom_color': A.GREY_200})
    yhead = wb.add_format({'bold': True, 'bg_color': A.YELLOW, 'font_color': A.GREY_800, 'text_wrap': True, 'valign': 'top',
                           'bottom': 1, 'bottom_color': A.GREY_200})
    ycell = wb.add_format({'bg_color': A.STATUS['pending'][0], 'font_color': A.GREY_800, 'num_format': '#,##0.00'})

    # ---- Ciscos originale fane (uændret indhold) ----
    for (r, c), cell in cells.items():
        _write(wo, r, c, cell, full_fmt(cell[2]))
    for k, w in a['widths'].items():   # bredden i pixel (standardskrift), så Excel viser samme bredde som i Ciscos fil
        wo.set_column_pixels(k, k, int(w * 7 + 0.5))
    for r, h in a['heights'].items():
        wo.set_row(r, h)
    for (r1, c1, r2, c2) in a['merges']:
        first = cells.get((r1, c1))
        try:
            wo.merge_range(r1, c1, r2, c2, '', full_fmt(first[2]) if first else None)
            if first and first[0] != 'blank':
                _write(wo, r1, c1, first, full_fmt(first[2]))
        except Exception:   # en overlappende fletning i kildefilen springes over – værdierne står stadig i cellerne
            pass

    # ---- Beregning: teamets ark ----
    after = a['cols']['Extended Net Price']
    newc = lambda c: c if c <= after else c + len(NEW_COLS)
    L = {n: col_letter(newc(c)) for n, c in a['cols'].items()}
    kc, sc, pc = after + 1, after + 2, after + 3
    K, S = col_letter(kc), col_letter(sc)
    for c in range(width):
        cell = cells.get((hr, c))
        if cell and cell[0] != 'blank':
            _write(wc, 0, newc(c), cell, head)
        else:
            wc.write_blank(0, newc(c), None, head)
        if c in a['widths']:
            wc.set_column_pixels(newc(c), newc(c), int(a['widths'][c] * 7 + 0.5))
    for i, name in enumerate(NEW_COLS):
        wc.write_string(0, after + 1 + i, name, yhead)
        wc.set_column(after + 1 + i, after + 1 + i, 18)
    for out_r, r in enumerate(a['lines'], start=1):
        for c in range(width):
            cell = cells.get((r, c))
            if cell and cell[0] != 'blank':
                _write(wc, out_r, newc(c), cell, num_fmt(cell[2]))
        n = out_r + 1   # Excel-rækkenummer
        ulp, uom, disc, qty, plp = (L[x] + str(n) for x in ('Unit List Price', 'Price UOM', 'Total Discounts', 'Quantity', 'Prorated List Price'))
        cost, sale, period = line_values(a, r)
        wc.write_formula(out_r, kc, f'=IF(IFERROR({ulp}*1,0)=0,0,IF(TRIM({uom})="Annual",{ulp}*(1-{disc}/100)/12,"{CANNOT}"))', ycell, cost)
        wc.write_formula(out_r, sc, f'=IF(ISNUMBER({K}{n}),{K}{n}/(1-{UPLIFT_NAME}),"{CANNOT}")', ycell, sale)
        wc.write_formula(out_r, pc, f'=IF(ISNUMBER({S}{n}),IF(IFERROR({ulp}*{qty},0)=0,0,{S}{n}*{plp}/({ulp}*{qty})*12*{qty}),"{CANNOT}")',
                         ycell, period)
    wc.autofilter(0, 0, len(a['lines']), max(newc(width - 1), pc))
    wc.freeze_panes(1, 0)
    wc.set_selection('A2')
    wc.activate()

    # ---- Parameter ----
    F = A.excel_formats(wb)
    wp.set_column(0, 0, 60)
    wp.set_column(1, 1, 12)
    wp.write_string(0, 0, 'Intern – indeholder kostpriser', F['internal'])
    wp.write_string(2, 0, 'Uplift (dækningsgrad) %', F['label'])
    wp.write_number(2, 1, UPLIFT_START, wb.add_format({'num_format': '0 %', 'bg_color': A.STATUS['pending'][0], 'font_color': A.GREY_800,
                                                       'border': 1, 'border_color': A.GREY_300}))
    wp.data_validation(2, 1, 2, 1, {'validate': 'decimal', 'criteria': 'between', 'minimum': 0, 'maximum': UPLIFT_MAX,
                                    'error_title': 'Dækningsgrad', 'error_message': 'Skriv en dækningsgrad mellem 0 og 99 %.'})
    wp.write_string(3, 0, 'Skriv dækningsgraden i procent. Salgspris = kostpris ÷ (1 − dækningsgrad).', F['wrap'])
    wp.write_string(4, 0, 'Når du ændrer tallet, regnes alle linjer i fanen Beregning om.', F['wrap'])

    wb.close()
    return filename(a['ib'], today), out.getvalue(), {'lines': len(a['lines']), 'cannot': cannot_count(a)}
