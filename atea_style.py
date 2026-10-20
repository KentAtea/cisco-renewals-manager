"""Atea-design til Excel og PDF (v1.14.1).
Samme farver som assets/atea-tokens.css (kilde: design.atea.com).
Excel bruger Arial (Ateas regel for intern produktion og Office-filer – findes på alle pc'er).
PDF bruger Inter (Ateas skrift til eksterne PDF'er), indlejret fra assets/fonts; ellers Helvetica.
"""
from pathlib import Path

ROOT = Path(__file__).parent

# ---------- Farver (Atea Foundations) ----------
GREEN_700 = '#005300'; GREEN_600 = '#006E00'; GREEN = '#008A00'; GREEN_200 = '#99D099'
GREY_800 = '#1F2325'; GREY_700 = '#2E3438'; GREY_600 = '#3E464A'; GREY_500 = '#4D575D'; GREY_400 = '#71797D'
GREY_300 = '#949A9E'; GREY_200 = '#B8BCBE'; GREY_100 = '#DBDDDF'; GREY_50 = '#EDEEEE'; GREY_25 = '#F7F7F7'
TEAL_700 = '#054452'; TEAL = '#097288'
RED_700 = '#801619'; RED_600 = '#AB1D21'; RED = '#D62429'
YELLOW = '#F6BD18'; BLUE = '#0965B1'; ORANGE = '#EC7A2E'
WHITE = '#FFFFFF'

# Statusmærker (baggrund, tekst) – identiske med skærmen. Alle ≥ 4,5:1.
STATUS = {
    'booked': ('#D9EDD9', GREEN_700),
    'lost': ('#F9DEDF', RED_700),
    'pending': ('#FEF5DC', '#5C4609'),
    'ea': ('#DAE8F3', '#053D6A'),
    'info': ('#DAEAED', TEAL_700),
    'neutral': ('#E4E6E7', GREY_700),
    'risk': ('#FCEBE0', '#8E491C'),
}
# Grafer med mange serier: Ateas sekundærfarver (grøn er accent og bruges ikke her)
CHART_SERIES = [TEAL, BLUE, ORANGE, YELLOW, GREY_300]

EXCEL_FONT = 'Arial'
EXCEL_DEFAULTS = {'default_format_properties': {'font_name': EXCEL_FONT, 'font_size': 10, 'font_color': GREY_800}}


def workbook(out):
    """xlsxwriter-projektmappe med Arial 10 og Atea-tekstfarve som standard."""
    import xlsxwriter
    opts = {'in_memory': True}
    opts.update(EXCEL_DEFAULTS)
    return xlsxwriter.Workbook(out, opts)


def excel_formats(wb):
    """Fælles formater til interne Excel-ark."""
    F = lambda **k: wb.add_format(dict({'font_name': EXCEL_FONT, 'font_color': GREY_800}, **k))
    return {
        'title': F(bold=True, font_size=16),
        'h2': F(bold=True, font_size=12, bottom=1, bottom_color=GREY_200),
        'head': F(bold=True, bg_color=GREY_50, text_wrap=True, valign='top', bottom=1, bottom_color=GREY_200),
        'label': F(bold=True, font_color=GREY_600, valign='top'),
        'wrap': F(text_wrap=True, valign='top'),
        'internal': F(bold=True, font_color=WHITE, bg_color=RED_600, font_size=11),
        'internal_text': F(bold=True, font_color=RED_600),
        'good': F(bold=True, bg_color=STATUS['booked'][0], font_color=STATUS['booked'][1], valign='top'),
        'bad': F(bg_color=STATUS['lost'][0], font_color=STATUS['lost'][1], valign='top'),
    }


# ---------- Minimal styles.xml til de Excel-filer, der skrives som rå XML ----------
# Stil 0 = almindelig celle (Arial 10, Atea grey-800). Stil 1 = kolonneoverskrift (fed, grey-50 baggrund, grå bundlinje).
STYLES_XML = (
    '<?xml version="1.0" encoding="UTF-8"?>'
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
    '<fonts count="2">'
    '<font><sz val="10"/><color rgb="FF1F2325"/><name val="Arial"/><family val="2"/></font>'
    '<font><b/><sz val="10"/><color rgb="FF1F2325"/><name val="Arial"/><family val="2"/></font>'
    '</fonts>'
    '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
    '<fill><patternFill patternType="solid"><fgColor rgb="FFEDEEEE"/><bgColor indexed="64"/></patternFill></fill></fills>'
    '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border>'
    '<border><left/><right/><top/><bottom style="thin"><color rgb="FFB8BCBE"/></bottom><diagonal/></border></borders>'
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    '<cellXfs count="2">'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
    '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>'
    '</cellXfs>'
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
    '</styleSheet>'
)
STYLES_CONTENT_TYPE = ('<Override PartName="/xl/styles.xml" '
                       'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>')
STYLES_RELATIONSHIP = ('<Relationship Id="rIdStyles" '
                       'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>')


def sheet_view_frozen_header():
    """<sheetViews> der låser første række (overskrifterne)."""
    return ('<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
            '</sheetView></sheetViews>')


def cols_xml(widths):
    return '<cols>' + ''.join(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>' for i, w in enumerate(widths, 1)) + '</cols>'


# ---------- PDF ----------
_pdf_fonts = None


def pdf_fonts():
    """Returnerer (normal, halvfed, fed) skriftnavne til reportlab. Inter indlejres, hvis filerne findes."""
    global _pdf_fonts
    if _pdf_fonts:
        return _pdf_fonts
    names = ('Helvetica', 'Helvetica-Bold', 'Helvetica-Bold')
    try:
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont
        folder = ROOT / 'assets' / 'fonts'
        files = {'AteaInter': 'Inter-Regular.ttf', 'AteaInterSemiBold': 'Inter-SemiBold.ttf', 'AteaInterBold': 'Inter-Bold.ttf'}
        if all((folder / f).is_file() for f in files.values()):
            for name, f in files.items():
                pdfmetrics.registerFont(TTFont(name, str(folder / f)))
            from reportlab.lib.fonts import addMapping
            # <b> i tekst skal kunne finde den fede udgave (ingen kursiv i Inter-pakken: bruger normal/fed).
            for fam in ('AteaInter', 'AteaInterSemiBold'):
                addMapping(fam, 0, 0, fam); addMapping(fam, 1, 0, 'AteaInterBold')
                addMapping(fam, 0, 1, fam); addMapping(fam, 1, 1, 'AteaInterBold')
            addMapping('AteaInterBold', 0, 0, 'AteaInterBold'); addMapping('AteaInterBold', 1, 0, 'AteaInterBold')
            addMapping('AteaInterBold', 0, 1, 'AteaInterBold'); addMapping('AteaInterBold', 1, 1, 'AteaInterBold')
            names = ('AteaInter', 'AteaInterSemiBold', 'AteaInterBold')
    except Exception:
        pass
    _pdf_fonts = names
    return names
