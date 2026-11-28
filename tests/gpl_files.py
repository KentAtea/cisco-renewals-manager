"""#347: opdigtede filer i formatet for Ciscos prisliste (Products & Services) – kun til test. Ciscos rigtige filer må aldrig i repoet.

Formatet (issuet, "De rigtige filer"): titel i række 1, overskrifter i række 2 i kolonne C–N, grupperingsrækker uden SKU, tekst
direkte i cellerne (ingen delte tekster), priser som tekst med dollartegn, og flere faner. Filen skrives strømmende, så også en
stor fil (over 150 MB) kan laves uden at fylde hukommelsen.
"""
import hashlib
import zipfile
from xml.sax.saxutils import escape

HEAD = ('Product', 'Product Description', 'Service Category', 'Price in USD', 'Quantity Min', 'Quantity Max', 'Duration',
        'Orderability', 'Item Identifier', 'Service Program', 'Category Base Discount Name', 'End Of Sale Date')
TITLE = 'Global Price List - EMEA - Effective : 20-NOV-2026'


def _col(i):
    s = ''
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def _row(rn, vals, start=2):
    cells = ''.join(f'<c r="{_col(start + i)}{rn}" t="inlineStr"><is><t>{escape(str(v))}</t></is></c>'
                    for i, v in enumerate(vals) if v is not None and v != '')
    return f'<row r="{rn}">{cells}</row>'


def item(sku, price, descr='Testvare', program='TEST-PROG', orderability='BOTH', eos=''):
    """En varerække (kolonne C–N)."""
    return (sku, descr, 'SVC', price, '1', '9999', 'N/A', orderability, 'ID', program, 'TEST DISCOUNT', eos)


def group(name):
    """En grupperingsrække (produktfamilie) uden SKU i kolonne C."""
    return ('', name)


_CT = ('<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
       '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
       '<Default Extension="xml" ContentType="application/xml"/>'
       '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>{s}</Types>')
_SHEET_CT = '<Override PartName="/xl/worksheets/sheet{n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
_ROOT = ('<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
         '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')


def write(path, sheets, title=TITLE, head=HEAD, names=None, heads=None, titles=None):
    """sheets = [rækker] pr. fane; hver række er en tuple (kolonne C …) – eller en generator. Første fane får titel og overskrifter;
    de øvrige får dem også (som hos Cisco, hvor fane 2 fortsætter listen). title=None udelader titlen. heads/titles: én pr. fane
    (til test af en fane med egne overskrifter); en række i heads skrives i samme kolonnerækkefølge som overskrifterne."""
    names = names or [f'Price List {i + 1}' for i in range(len(sheets))]
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED, compresslevel=1) as z:
        z.writestr('[Content_Types].xml', _CT.format(s=''.join(_SHEET_CT.format(n=i + 1) for i in range(len(sheets)))))
        z.writestr('_rels/.rels', _ROOT)
        z.writestr('xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                   'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
                   + ''.join(f'<sheet name="{escape(n)}" sheetId="{i + 1}" r:id="rId{i + 1}"/>' for i, n in enumerate(names)) + '</sheets></workbook>')
        z.writestr('xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   + ''.join(f'<Relationship Id="rId{i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
                             f'Target="worksheets/sheet{i + 1}.xml"/>' for i in range(len(sheets))) + '</Relationships>')
        for i, rows in enumerate(sheets):
            with z.open(f'xl/worksheets/sheet{i + 1}.xml', 'w', force_zip64=True) as fh:
                fh.write(b'<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>')
                rn = 0
                t = titles[i] if titles else title
                h = heads[i] if heads else head
                if t is not None:
                    rn += 1
                    fh.write(_row(rn, (t,), start=0).encode())
                if h is not None:
                    rn += 1
                    fh.write(_row(rn, h).encode())
                buf = []
                for r in rows:
                    rn += 1
                    buf.append(_row(rn, r))
                    if len(buf) >= 2000:
                        fh.write(''.join(buf).encode())
                        buf = []
                fh.write(''.join(buf).encode())
                fh.write(b'</sheetData></worksheet>')
    return path


def big(path, n_skus=1_000_000, dup_every=10, group_every=40, sheets=2):
    """En stor opdigtet fil: n_skus SKU'er fordelt på faner, med grupperingsrækker og dubletter (samme pris)."""
    per = n_skus // sheets

    def gen(part):
        for k in range(part * per, (part + 1) * per):
            if k % group_every == 0:
                yield group(f'TESTFAMILIE {k // group_every}')
            sku = (f'CON-TST-{k:08d}' if k % 10 else f'TST-PRD-{k:08d}')
            yield item(sku, f'${(k % 9973) * 1.25 + 0.95:.2f}', descr=f'Opdigtet testvare {k} {hashlib.md5(str(k).encode()).hexdigest()} lang beskrivelse som hos Cisco',
                       program='TEST SERVICES & SUPPORT', eos='' if k % 7 else '30-JUN-2030')
            if dup_every and k % dup_every == 3:
                yield item(sku, f'${(k % 9973) * 1.25 + 0.95:.2f}', descr='Samme SKU under en anden familie', program='TEST SERVICES & SUPPORT')
    return write(path, [gen(i) for i in range(sheets)])
