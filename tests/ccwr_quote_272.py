"""#272: opdigtede CCW-R-tilbudsfiler til slutkunder_272_test.py og slutkunder_272_ui_test.py (ingen test i sig selv).
Kun opdigtede data (TESTKUNDE …, TESTKONCERN …)."""
import io, os, sys
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'xlsxwriter_vendor.zip'))   # som app.py
import xlsxwriter

STD = {0: 'Product Number', 1: 'Product Description', 3: 'PAK/Serial Number', 4: 'Instance Number', 5: 'Major/Minor',
       9: 'Service Level', 16: 'Start Date', 17: 'End Date', 18: 'Quantity', 25: 'Extended Net Price', 29: 'End Customer ID',
       30: 'End Customer Name', 35: 'Line Type', 68: 'Price Protection Expiry Date'}

def ccwr(rows, gid_col=27, gname_col=28, gid_head='End Customer GU ID', gname_head='End Customer GU Name', pp_top=''):
    """Opdigtet CCW-R-tilbudsfil. rows: (slutkunde, gu_id, gu_navn, antal, price protection).
    pp_top: Price Protection i filens topfelt (række 3, B/C) – tom = intet topfelt (AFL-273-2)."""
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet()
    ws.write(1, 0, 'Quote Info'); ws.write(1, 1, 'Quote Number'); ws.write(1, 2, 'Q-SYN-272')
    if pp_top: ws.write_string(2, 1, 'Price Protection Expiry Date'); ws.write_string(2, 2, pp_top)
    head = dict(STD)
    if gid_col is not None: head[gid_col] = gid_head
    if gname_col is not None: head[gname_col] = gname_head
    for c, t in head.items(): ws.write_string(26, c, t)
    for i, (name, gid, gname, qty, pp) in enumerate(rows):
        r = 27 + i
        ws.write_string(r, 0, 'C9300-48P'); ws.write_string(r, 1, 'Switch (opdigtet)'); ws.write_string(r, 3, f'FOC272{i:04d}')
        ws.write_string(r, 4, str(272000 + i)); ws.write_string(r, 5, 'Major'); ws.write_string(r, 9, 'PSUP')
        ws.write_string(r, 16, '02-May-2027'); ws.write_string(r, 17, '13-Aug-2028'); ws.write_number(r, 18, qty)
        ws.write_number(r, 25, 100 + i); ws.write_string(r, 29, str(900 + i)); ws.write_string(r, 35, 'RENEW')
        if name: ws.write_string(r, 30, name)
        if pp: ws.write_string(r, 68, pp)
        if gid_col is not None and gid: ws.write_string(r, gid_col, gid)
        if gname_col is not None and gname: ws.write_string(r, gname_col, gname)
    wb.close(); return b.getvalue()

A, B_, C = 'TESTKUNDE ALFA A/S', 'TESTKUNDE BETA A/S', 'TESTKUNDE GAMMA'
G = 'TESTKONCERN A/S'
SAME = [(A, '700001', G, 1, '05-Mar-2030'), (A, '700001', G, 1, '05-Mar-2030'), (B_, '700001', G, 1, '20-Jan-2030'),
        (C, '700001', G.lower(), 1, '05-Mar-2030'), (B_, '700001', G, 1, '05-Mar-2030'),
        (C, '700001', G, 0, '01-Jan-2030')]   # sidste linje: antal 0 – kommer ikke med og tæller ikke
