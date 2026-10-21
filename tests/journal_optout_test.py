"""v1.24.1 (issue #20): fravalgte linjer fra Renewal-tilbuddet kommer med i Navision-udtrækket med "Fravalgt" i kolonne Q.
Kun opdigtede data. Kør fra repo-roden: python tests/journal_optout_test.py"""
import os, sys, io, json, sqlite3
sys.path.insert(0, os.path.abspath('.'))
import warnings, openpyxl
warnings.filterwarnings('ignore', category=UserWarning)
import app

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

def line(n, mm='Major', excluded=None, **kw):
    x = {'product': 'C9300-48P', 'serial': 'FOCJ%04d' % n, 'instance': str(660000 + n), 'qty': '1', 'service': 'C4P', 'major_minor': mm,
         'start': '46000', 'end': '46365', 'net_usd': '100.00', 'sales_dkk': '850.00', 'sales_currency': '850.00', 'description': 'Testlinje %d' % n}
    if excluded is not None:
        x['excluded'] = excluded
    x.update(kw)
    return x
LINES = [line(1),                                   # tilvalgt hovedlinje
         line(2, 'Minor'),                          # tilvalgt minor under 1
         line(3, 'Minor', excluded=True),           # fravalgt minor under 1
         line(4, excluded=True),                    # fravalgt hovedlinje
         line(5, 'Minor', excluded=True),           # fravalgt minor under 4
         line(6, excluded=False)]                   # valgt til igen (var fravalgt)
c = sqlite3.connect(':memory:'); c.row_factory = sqlite3.Row
c.execute('CREATE TABLE q (id INTEGER, name TEXT, draft TEXT, version INTEGER, fx TEXT, fx_date TEXT, created TEXT, lines TEXT, currency TEXT, language TEXT, kind TEXT)')
c.execute('INSERT INTO q VALUES (1, ?, ?, 1, ?, ?, ?, ?, ?, ?, ?)', ('TESTKUNDE ALFA A/S', 'KL-1001', '6.90', '2026-10-21', '2026-10-21T10:00:00', json.dumps(LINES), 'DKK', 'da', 'renewal'))
quote = c.execute('SELECT * FROM q').fetchone()

def read(blob):
    ws = openpyxl.load_workbook(io.BytesIO(blob), read_only=True).active
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    w = max(len(r) for r in rows)
    return [r + [None] * (w - len(r)) for r in rows]   # tomme celler sidst i en række udelades i filen

print('1) Navision-udtrækket:')
rows = read(app.make_xlsx(quote, 'journal'))
hdr, body = rows[0], rows[1:]
check(hdr[16] == 'Service Tilstand', f'Kolonne Q er "Service Tilstand" ({hdr[16]!r})')
by = {str(r[3]): r for r in body}
check(len(body) == 6 and set(by) == {str(660000 + n) for n in range(1, 7)}, f'Alle 6 linjer er med – også de 3 fravalgte ({len(body)})')
check([str(r[3]) for r in body] == [str(660000 + n) for n in range(1, 7)], 'Tilbuddets rækkefølge bevares')
q = {n: by[str(660000 + n)][16] for n in range(1, 7)}
check(q[3] == 'Fravalgt' and q[4] == 'Fravalgt' and q[5] == 'Fravalgt', f'Fravalgte linjer har præcis "Fravalgt" i kolonne Q ({q})')
check(not q[1] and not q[2] and not q[6], 'Tilvalgte linjer og linjen, der er valgt til igen, har tom kolonne Q som hidtil')
same = all(by[str(660003)][i] == by[str(660002)][i] for i in (1, 4, 5, 9, 11)) and by[str(660003)][15] == '660001' and by[str(660005)][15] == '660004'
check(same, 'Fravalgte linjers øvrige oplysninger eksporteres som normalt (vare, antal, servicetype, kostpris, salgspris, chassis)')
check(by[str(660002)][15] == '660001', 'Tilvalgt minor står stadig under sin hovedlinje')

print('2) Uændret for kunden:')
cust = read(app.make_customer_xlsx(quote))
txt = ' '.join(str(v) for r in cust for v in r if v is not None)
check('660003' not in txt and '660004' not in txt and '660005' not in txt and '660001' in txt and '660006' in txt,
      'Kundens Excel-tilbud viser stadig kun tilvalgte linjer (inkl. den, der er valgt til igen)')

print('3) Ukendt servicekode (også på fravalgte linjer) – eksporten stoppes med en tydelig besked (v1.24.2):')
c.execute('UPDATE q SET lines=?', (json.dumps(LINES + [line(7, excluded=True, service='XYZ'), line(8, service=''), line(9, 'Minor', excluded=True, service='ABC')]),))
try:
    app.make_xlsx(c.execute('SELECT * FROM q').fetchone(), 'journal'); err = ''
except ValueError as e:
    err = str(e)
check(err.startswith('Navision-varenummer mangler for 3 linjer'), f'Eksporten stoppes og tæller de berørte linjer ({err.splitlines()[0] if err else "ingen fejl"!r})')
check("Linje 7: C9300-48P, serienr. FOCJ0007, instans 660007 (fravalgt) – Cisco-servicekode 'XYZ'" in err, 'Fravalgt linje nævnes med linjenummer, vare, serie, instans, "(fravalgt)" og servicekode')
check("Linje 8: C9300-48P, serienr. FOCJ0008, instans 660008 – Cisco-servicekode 'tom kode'" in err, 'Tilvalgt linje uden servicekode nævnes som "tom kode"')
check("Linje 9:" in err and "'ABC'" in err, 'Alle berørte linjer nævnes – ikke kun den første')
check('Linje 1:' not in err, 'Linjer med verificeret servicekode nævnes ikke')

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
