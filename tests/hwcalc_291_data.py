"""#291: opdigtede IB Assessment-filer til testene af Beregning HW Support. Kun syntetiske data (TEST-SW-…, TESTKUNDE ALFA A/S,
IB Assessment Number 123456789). Opbygning som Ciscos rå eksport: én fane opkaldt efter nummeret, infoblok øverst (etiket i B,
værdi i C) og overskrifter i række 30. Filen testdata/ib_assessment_291.xlsx laves med:  python tests/hwcalc_291_data.py"""
import datetime
import io
import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'xlsxwriter_vendor.zip'))
import xlsxwriter   # noqa: E402

HEAD = ['Product Number', 'Product Description', 'PAK/Serial Number', 'Instance Number', 'Major/Minor', 'Service Level',
        'Start Date', 'End Date', 'Quantity', 'Price UOM', 'Unit List Price', 'Total Discounts', 'Prorated List Price',
        'Program Migration Discount', 'Uncovered Asset Credit', 'Discretionary Discount Credit', 'Extended Net Price',
        'End Customer GU Name', 'End Customer Name', 'Service Suite']
CREDITS = ('Program Migration Discount', 'Uncovered Asset Credit', 'Discretionary Discount Credit')
D0 = datetime.date(2027, 1, 1)
# Issuets opdigtede eksempel (uplift 10 %, dækningsgrad). Antal = 1 på alle linjer.
# (produkt, minor, UOM, Unit List Price, rabat %, Prorated List Price, (kreditter), Extended Net Price, slutdato)
EXAMPLE = [
    ('TEST-SW-24', 'Major', 'Annual', 1200.0, 70, 6000.0, (0, 0, 0), 1800.0, datetime.date(2031, 12, 31)),
    ('TEST-SW-8', 'Major', 'Annual', 120.0, 70, 400.0, (0, 0, 0), 120.0, datetime.date(2030, 4, 30)),
    ('TEST-SW-48', 'Major', 'Annual', 1200.0, 70, 6000.0, (0, 500.0, 0), 1300.0, datetime.date(2031, 12, 31)),
    ('TEST-SW-0', 'Minor', 'Annual', 0.0, 0, 0.0, (0, 0, 0), 0.0, datetime.date(2031, 12, 31)),
]
NET_AMOUNT = 3220.0


def ib_file(lines=EXAMPLE, *, head=HEAD, ib='123456789', sheet='123456789', extra_sheet=False, header_row=29, qty=1,
            discount_text=False):
    """xlsx-bytes. lines som EXAMPLE. head kan udelade kolonner (test af manglende kolonne). ib='' = intet nummer."""
    b = io.BytesIO()
    wb = xlsxwriter.Workbook(b, {'in_memory': True})
    wb.set_properties({'created': datetime.datetime(2026, 11, 10, 8, 0, 0)})   # fast dato: filen i testdata/ kan genskabes byte for byte
    ws = wb.add_worksheet(sheet)
    bold = wb.add_format({'bold': True, 'bg_color': '#DDEBF7'})
    datef = wb.add_format({'num_format': 'dd-mmm-yyyy'})
    money = wb.add_format({'num_format': '#,##0.00'})
    ws.merge_range('B1:F1', 'Cisco IB Assessment', wb.add_format({'bold': True, 'font_size': 14}))
    info = [('IB Assessment Name', 'TESTKUNDE ALFA A/S CX EA'), ('IB Assessment Created By', 'Anna Testesen (anda@example.com)'),
            ('IB Assessment Currency', 'USD'), ('IB Assessment Net Amount', NET_AMOUNT)]
    if ib:
        info.insert(0, ('IB Assessment Number', int(ib) if ib.isdigit() else ib))
    for i, (k, v) in enumerate(info):
        ws.write_string(3 + i, 1, k, bold)
        (ws.write_number if isinstance(v, (int, float)) else ws.write_string)(3 + i, 2, v)
    ws.set_column(0, 0, 18)
    ws.set_column(1, 1, 34)
    for c, h in enumerate(head):
        ws.write_string(header_row, c, h, bold)
    for i, (prod, mm, uom, ulp, disc, plp, cred, net, end) in enumerate(lines):
        r = header_row + 1 + i
        vals = {'Product Number': prod, 'Product Description': 'Opdigtet switch ' + prod, 'PAK/Serial Number': f'TSN{9000 + i}',
                'Instance Number': 880000 + i, 'Major/Minor': mm, 'Service Level': 'SNTC-8X5XNBD', 'Start Date': D0, 'End Date': end,
                'Quantity': qty, 'Price UOM': uom, 'Unit List Price': ulp, 'Total Discounts': (str(disc) if discount_text else disc),
                'Prorated List Price': plp, 'Extended Net Price': net, 'End Customer GU Name': 'TESTKUNDE ALFA A/S',
                'End Customer Name': 'TESTKUNDE ALFA A/S', 'Service Suite': 'Success Tracker L2'}
        vals.update(dict(zip(CREDITS, cred)))
        for c, h in enumerate(head):
            v = vals.get(h, '')
            if isinstance(v, datetime.date):
                ws.write_datetime(r, c, datetime.datetime.combine(v, datetime.time()), datef)
            elif isinstance(v, (int, float)) and not isinstance(v, bool):
                ws.write_number(r, c, v, money if isinstance(v, float) else None)
            elif v == '':
                continue
            else:
                ws.write_string(r, c, v)
    if extra_sheet:
        wb.add_worksheet('Beregning').write_string(0, 0, 'Allerede regnet på')
    wb.close()
    return b.getvalue()


if __name__ == '__main__':
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'testdata', 'ib_assessment_291.xlsx')
    open(path, 'wb').write(ib_file())
    print('Skrevet:', os.path.normpath(path))
