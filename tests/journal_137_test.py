"""#137: Navision-journalen – Fra-/Tildato som rigtige Excel-datoer og salgsbeløb = tilbudslinjens total ved antal > 1.
Kun opdigtede data (anonymiserede tal fra #137). Kør fra repo-roden: python tests/journal_137_test.py"""
import os, sys, io, json, sqlite3, zipfile, re, datetime
sys.path.insert(0, os.path.abspath('.'))
import warnings, openpyxl
warnings.filterwarnings('ignore', category=UserWarning)
from decimal import Decimal as D
import app

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

def line(n, qty='1', start='23-Nov-2026', end='23-Nov-2027', net='100.00', sales='850.00', **kw):
    x = {'product': 'C9300-48P', 'serial': 'FOCT%04d' % n, 'instance': str(770000 + n), 'qty': qty, 'service': 'C4P',
         'major_minor': 'Major', 'start': start, 'end': end, 'net_usd': net, 'sales_dkk': sales, 'sales_currency': sales,
         'description': 'Testlinje %d' % n}
    x.update(kw)
    return x

c = sqlite3.connect(':memory:'); c.row_factory = sqlite3.Row
c.execute('CREATE TABLE q (id INTEGER, name TEXT, draft TEXT, version INTEGER, fx TEXT, fx_date TEXT, created TEXT, lines TEXT, currency TEXT, language TEXT, kind TEXT)')
def quote(lines):
    c.execute('DELETE FROM q')
    c.execute('INSERT INTO q VALUES (1, ?, ?, 1, ?, ?, ?, ?, ?, ?, ?)', ('TESTKUNDE ALFA A/S', 'KL-1001', '6.90', '2026-10-26',
              '2026-10-26T10:00:00', json.dumps(lines), 'DKK', 'da', 'renewal'))
    return c.execute('SELECT * FROM q').fetchone()

def read(blob):
    ws = openpyxl.load_workbook(io.BytesIO(blob)).active
    rows = [list(r) for r in ws.iter_rows()]
    return rows

def serial(d): return (d - datetime.date(1899, 12, 30)).days
NOV23_26, NOV23_27 = serial(datetime.date(2026, 11, 23)), serial(datetime.date(2027, 11, 23))

print('1) Eksemplet fra #137: antal 2, tekstdatoer fra CCW-R, 23.978,42 DKK pr. enhed:')
L = [line(1, qty='2', net='6950.27', sales='47956.84'),          # linjetotal = 2 × 23.978,42
     line(2, qty='1', net='3475.14', sales='23978.42')]          # samme vare, antal 1
q = quote(L)
blob = app.make_xlsx(q, 'journal')
rows = read(blob)
hdr = [cl.value for cl in rows[0]]
check(hdr[7].strip() == 'Fradato' and hdr[8].strip() == 'Tildato', f'Kolonne H/I er Fradato/Tildato ({hdr[7]!r}, {hdr[8]!r})')
check(hdr[9].startswith('Kostpris') and hdr[11].startswith('Salgspris i kundens valuta'), 'Kolonne J = kostpris, L = salgspris i kundens valuta')
r1, r2 = rows[1], rows[2]
check(r1[4].value == 2 and r2[4].value == 1, f'Antal eksporteres uændret (2 og 1: {r1[4].value}, {r2[4].value})')
check(isinstance(r1[7].value, datetime.datetime) and r1[7].value.date() == datetime.date(2026, 11, 23),
      f'Fradato er en rigtig Excel-dato 23-11-2026 ({r1[7].value!r})')
check(isinstance(r1[8].value, datetime.datetime) and r1[8].value.date() == datetime.date(2027, 11, 23),
      f'Tildato er en rigtig Excel-dato 23-11-2027 ({r1[8].value!r})')
check(r1[7].number_format == 'mm-dd-yy' or 'd' in r1[7].number_format.lower(), f'Datocellen har datoformat ({r1[7].number_format!r})')
check(D(str(r1[11].value)) == D('47956.84'), f'Antal 2: salgsbeløb = linjetotal 47.956,84 ({r1[11].value})')
check(D(str(r2[11].value)) == D('23978.42'), f'Antal 1: salgsbeløb uændret 23.978,42 ({r2[11].value})')
check(D(str(r1[11].value)) == app.money(L[0]['sales_dkk']), 'Salgsbeløbet er præcis kundetilbuddets linjetotal (sales_dkk)')
total = sum(D(str(r[11].value)) for r in rows[1:])
check(total == app.line_total(L, 'sales_dkk'), f'Journalens sum = tilbuddets total ({total})')
# Kostpris: bevidst uændret (pris pr. enhed) – Navisions betydning er ikke bekræftet (#137).
check(D(str(r1[9].value)) == D('3475.14') and D(str(r2[9].value)) == D('3475.14'),
      f'Kostpris er uændret pr. enhed: 6.950,27 / 2 = 3.475,14 (afrundet ROUND_HALF_EVEN) ({r1[9].value}, {r2[9].value})')
sheet = zipfile.ZipFile(io.BytesIO(blob)).read('xl/worksheets/sheet1.xml').decode()
check(f'<c r="H2" s="2"><v>{NOV23_26}</v></c>' in sheet and f'<c r="I2" s="2"><v>{NOV23_27}</v></c>' in sheet,
      'Datoerne står som heltal med datoformat (stil 2) – ikke som tekst')
check('<c r="L2" s="3"><v>47956.84</v></c>' in sheet, 'Salgsbeløbet står som tal med to decimaler i filen (ingen tab af præcision)')
check('t="inlineStr"' not in re.search(r'<row r="2">.*?</row>', sheet).group(0).split('<c r="H2"')[1].split('<c r="J2"')[0],
      'Ingen tekstceller i Fra-/Tildato')

print('2) Datoformater fra CCW-R – alle entydige formater bliver samme Excel-dato:')
for raw in (str(NOV23_26), f'{NOV23_26}.0', '2026-11-23', '2026-11-23 00:00:00', '23-Nov-2026', '23-NOV-2026', '23 Nov 2026', 'Nov 23, 2026'):
    check(app.journal_date(raw) == NOV23_26, f'{raw!r} → {NOV23_26} ({app.journal_date(raw)})')
for raw in ('', None, '03/04/2027', 'ukendt', '31-Feb-2027'):
    check(app.journal_date(raw) is None, f'{raw!r} gættes ikke ({app.journal_date(raw)})')
q = quote([line(3, start=str(NOV23_26), end=str(NOV23_27)), line(4, start='2026-11-23', end='2027-11-23')])
rows = read(app.make_xlsx(q, 'journal'))
check(all(r[7].value.date() == datetime.date(2026, 11, 23) and r[8].value.date() == datetime.date(2027, 11, 23) for r in rows[1:]),
      'Excel-seriedato og ISO-dato giver samme datoer i journalen som tekstdatoen')

print('3) Afrunding – ingen øreforskel ved ulige beløb og antal:')
odd = [line(5, qty='3', sales='100.01'), line(6, qty='7', sales='1000.00'), line(7, qty='2', sales='0.01')]
rows = read(app.make_xlsx(quote(odd), 'journal'))
check([D(str(r[11].value)) for r in rows[1:]] == [D('100.01'), D('1000.00'), D('0.01')],
      f'Salgsbeløbet er altid linjetotalen, også når den ikke kan deles med antal ({[r[11].value for r in rows[1:]]})')
check(sum(D(str(r[11].value)) for r in rows[1:]) == app.line_total(odd, 'sales_dkk'), 'Summen afstemmer med tilbuddet til øre')

print('4) Tom eller tvetydig dato – eksporten stoppes med tydelig besked (datoen gættes ikke):')
bad = [line(8), line(9, start='03/04/2027'), line(10, end='', excluded=True)]
try:
    app.make_xlsx(quote(bad), 'journal'); err = ''
except ValueError as e:
    err = str(e)
check(err.startswith('Fra-/Tildato kan ikke læses entydigt for 2 linjer'), f'Eksporten stoppes ({err.splitlines()[0] if err else "ingen fejl"!r})')
check("Linje 2: C9300-48P, serienr. FOCT0009, instans 770009 – Fradato '03/04/2027'" in err, 'Tvetydig dato nævnes med linje og værdi')
check('Linje 3:' in err and '(fravalgt)' in err and 'Tildato tom' in err, 'Fravalgt linje uden Tildato nævnes også ("Tildato tom")')
check('Linje 1:' not in err, 'Linjer med gyldige datoer nævnes ikke')

print('5) Kundetilbuddet er uændret:')
cust = openpyxl.load_workbook(io.BytesIO(app.make_customer_xlsx(quote(L))), read_only=True).active
txt = ' '.join(str(v) for r in cust.iter_rows(values_only=True) for v in r if v is not None)
check('47956.84' in txt and '23978.42' in txt, 'Kundens Excel viser stadig linjetotalerne')

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
