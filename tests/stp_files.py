"""#348: opdigtede filer i formatet for Ciscos Service to Product (Service til produkt) – kun til test. Ciscos rigtige filer må aldrig i
repoet.

Formatet (#347, "De rigtige filer"): én fil pr. serviceprogram, række 1–13 med programnavn, prisliste, dato og Ciscos forklaringer af
markørerne, derefter overskrifterne i kolonne A–M. De to priskolonner har SAMME overskrift ("Global Price List - EMEA"): første =
produktets pris, anden = servicens. Gruppefelterne (produkt, serie, beskrivelse …) er tomme på gentagne rækker. Flere faner. Tekst
direkte i cellerne. Filen skrives strømmende, så også en stor fil kan laves uden at fylde hukommelsen.
"""
import zipfile
from xml.sax.saxutils import escape

from gpl_files import _CT, _SHEET_CT, _ROOT, _col

PRICE = 'Global Price List - EMEA'
HEAD = ('Product Major Heading', 'Product Minor Heading', 'Product Series', 'Product SKU', 'Product Description', 'Last Date Of Support',
        'End Of Product Sales Date', 'Service Major Heading', 'Service Minor Heading', 'Service Level', 'Service SKU', PRICE, PRICE)
MARKER_TEXTS = (('Not Mapped', 'The product is not mapped to a service in this program.'),
                ('NONORD', 'The service is not orderable.'),
                ('N/A', 'Not applicable.'),
                ('Not Present', 'The item is not present in the price list.'),
                ('Not Available', 'The price is not available.'))


def preamble(program='CISCO SERVICES & SUPPORT', date='26-NOV-2026', plist='Global Price List - EMEA'):
    """Ciscos 13 forklaringsrækker før overskriften (kolonne A–B). program=None udelader navnet."""
    rows = [('Service to Product',)]
    rows.append(('Service Program', program) if program is not None else ('Service Program',))
    rows.append(('Price List', plist))
    rows.append(('Date', date) if date else ('Date',))
    rows.append(('',))
    rows.append(('Legend',))
    for m, t in MARKER_TEXTS:
        rows.append((m, t))
    rows.append(('',))
    rows.append(('All prices in USD.',))
    while len(rows) < 13:
        rows.append(('',))
    return rows[:13]


def m(product, service, level, svc_price, prod_price='$800', descr='Testprodukt'):
    """En kobling (kolonne A–M). product='' = gentaget række (gruppefelterne er tomme)."""
    g = ('TEST HW', 'TEST SWITCHES', 'TEST SERIES', product, descr, '', '') if product else ('', '', '', '', '', '', '')
    return g + ('TEST SVC', 'TEST SUPPORT', level, service, prod_price if product else '', svc_price)


def _row(rn, vals):
    cells = ''.join(f'<c r="{_col(i)}{rn}" t="inlineStr"><is><t>{escape(str(v))}</t></is></c>'
                    for i, v in enumerate(vals) if v is not None and v != '')
    return f'<row r="{rn}">{cells}</row>'


def write(path, sheets, program='CISCO SERVICES & SUPPORT', date='26-NOV-2026', head=HEAD, pre=None, sheet_pre=None, sheet_head=None, names=None):
    """sheets = [rækker] pr. fane (tuple fra kolonne A, eller en generator). Første fane får forklaringsrækkerne (pre eller preamble())
    og overskrifterne. sheet_pre/sheet_head: rækker/overskrift øverst i de senere faner (standard: ingen – listen fortsætter)."""
    names = names or [f'Service to Product {i + 1}' for i in range(len(sheets))]
    pre = preamble(program, date) if pre is None else pre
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
                top = (list(pre) + ([head] if head is not None else [])) if i == 0 else (list(sheet_pre or []) + ([sheet_head] if sheet_head else []))
                buf = []
                for r in list(top) + [None]:
                    if r is None:
                        break
                    rn += 1
                    buf.append(_row(rn, r))
                for r in rows:
                    rn += 1
                    buf.append(_row(rn, r))
                    if len(buf) >= 2000:
                        fh.write(''.join(buf).encode())
                        buf = []
                fh.write(''.join(buf).encode())
                fh.write(b'</sheetData></worksheet>')
    return path


def big(path, products=26_000, per=62, sheets=2, program='TEST SERVICES & SUPPORT'):
    """En stor opdigtet fil som Ciscos (ca. 1,6 mio. koblinger, 2 faner): `products` produkter med hver `per` service-SKU'er i 300
    serviceniveauer. Gruppefelterne står kun på produktets første række."""
    total = products * per
    cut = total // sheets

    def gen(part):
        k = 0
        for p in range(products):
            for j in range(per):
                if part * cut <= k < (part + 1) * cut or (part == sheets - 1 and k >= sheets * cut):
                    prod = f'TST-PRD-{p:06d}'
                    first = j == 0 or k == part * cut
                    lvl = f'TEST LEVEL {(p * 7 + j) % 300:03d}'
                    price = 'Not Available' if (p + j) % 41 == 0 else f'${(p % 997) * 1.5 + j + 0.95:.2f}'
                    yield m(prod if first else '', f'CON-TST-{p:06d}-{j:02d}', lvl, price, prod_price=f'${p % 5000 + 100}',
                            descr=f'Opdigtet testprodukt {p} med en lang beskrivelse som hos Cisco')
                k += 1
    return write(path, [gen(i) for i in range(sheets)], program=program)
