"""v1.36.1 (#89): "Medtag kostpriser" på Renewal-tilbud – ejerens afgrænsning 24-10-2026 (#89):
* standard fra; uden valget findes ingen kostpris i kundetilbuddet (Excel: ingen kolonne, celle, skjult kolonne eller fane;
  PDF: ingen kostprisoverskrift);
* med valget: "Kostpris pr. stk. (USD)" = net_usd/antal og "Kostpris i alt (USD)" = net_usd efter salgspriserne – ingen
  omregning, ingen DG-kolonne; salgspriser og total er de samme før/efter;
* valget gemmes på tilbuddet (genindlæsning), ny version arver, en kopi til et andet kladdenummer starter fra (medmindre
  valget er bekræftet for kopien); slået fra igen = ingen kostpriser;
* kun Renewal: EA afvises på serveren; Navision-journalen er uændret;
* log: tilbudsfeltet "medtag kostpriser" i aktivitetsloggen og "med kostpriser: ja/nej" på eksporten – uden tilbudsindhold;
* brugerfladen: bekræftelse (Annullér = fra), markeringen "⚠ Kostpriser kommer med i Excel og PDF".
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data.
PDF-indholdet kontrolleres med pypdf, hvis den findes (ellers kun, at PDF'en dannes). Kør: python tests/cost_price_test.py"""
import io, json, re, sys, os, zipfile, urllib.request, urllib.error
sys.path.insert(0, os.path.abspath('.'))
import openpyxl

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
B = 'http://127.0.0.1:8765'
op = urllib.request.build_opener(urllib.request.ProxyHandler({}))
tok = re.search(r"const T='([^']+)'", op.open(B + '/').read().decode()).group(1)
H = {'X-CRM-Token': tok, 'Origin': B, 'Content-Type': 'application/json'}
def req(path, body=None):
    r = urllib.request.Request(B + path, data=None if body is None else json.dumps(body).encode(), headers=H, method='GET' if body is None else 'POST')
    try:
        x = op.open(r); return x.status, x.headers, x.read()
    except urllib.error.HTTPError as e:
        return e.code, e.headers, e.read()
def J(b):
    try: return json.loads(b)
    except ValueError: return {}

L = [{'product': 'C9300-48P', 'serial': 'FOCK0001', 'instance': '667001', 'qty': '2', 'service': 'C4P', 'major_minor': 'Major', 'start': '46000', 'end': '46365',
      'net_usd': '100.00', 'description': 'Opdigtet linje 1'},
     {'product': 'C9200-24T', 'serial': 'FOCK0002', 'instance': '667002', 'qty': '1', 'service': 'C4P', 'major_minor': 'Major', 'start': '46000', 'end': '46365',
      'net_usd': '33.33', 'description': 'Opdigtet linje 2'}]
def quote(**kw):
    q = {'kind': 'renewal', 'lines': L, 'name': 'TESTKUNDE KOST A/S', 'draft': 'KL-8901', 'owner': 'Anna', 'dg': '20', 'fx': '6.7', 'fx_date': '2026-10-20',
         'currency': 'DKK', 'language': 'da', 'save_mode': 'new_version', 'fx_meta': {'mode': 'manual', 'reason': 'Test'}}
    q.update(kw); return q
def xlsx(qid):
    st, hd, b = req(f'/api/export/customer/{qid}')
    assert st == 200, (st, b[:200])
    z = zipfile.ZipFile(io.BytesIO(b)); raw = b''.join(z.read(n) for n in z.namelist())
    ws = openpyxl.load_workbook(io.BytesIO(b)).worksheets
    return raw, ws
def table(ws):
    sh = ws[0]; head = [c.value for c in sh[11]]; rows = [[c.value for c in r] for r in sh.iter_rows(min_row=12, max_row=13)]
    return head, rows, sh
PDF_OK = None   # None = ukendt; False = serveren har ikke reportlab (som i GitHub) – så kontrolleres PDF-indholdet i koden
def pdf_text(qid):
    global PDF_OK
    st, hd, b = req(f'/api/export/pdf/{qid}')
    if st != 200:
        err = J(b).get('error', '') + ' ' + J(b).get('hint', '')
        if st == 400 and 'reportlab' in err:   # samme regel som export_test: uden reportlab dannes ingen PDF (heller ingen delvis fil)
            PDF_OK = False
            return ''
        return None
    PDF_OK = True
    try:
        import pypdf
    except ImportError:
        return ''
    return '\n'.join(p.extract_text() or '' for p in pypdf.PdfReader(io.BytesIO(b)).pages)
def log(action=None, key=None):
    st, _, b = req('/api/activity/log?' + '&'.join(f'{k}={v}' for k, v in (('entity_type', 'quote'), ('entity_key', key)) if v) + '&limit=50')
    return [r for r in J(b).get('rows', []) if action is None or r.get('action') == action]

print('1) Standard fra – ingen kostpriser nogen steder i kundetilbuddet:')
st, _, b = req('/api/save', quote())
qa = J(b).get('id'); check(st == 200 and qa and J(b).get('include_cost') is False, f'Tilbud gemt uden valget ({st})')
raw, ws = xlsx(qa); head, rows, sh = table(ws)
check(b'Kostpris' not in raw and b'Cost price' not in raw and len(ws) == 1 and sh.max_column == 11, f'Excel: ingen kostpriskolonne, -celle eller ekstra fane ({sh.max_column} kolonner, {len(ws)} fane)')
check(not any(sh.column_dimensions[k].hidden for k in sh.column_dimensions), 'Excel: ingen skjulte kolonner')
base_sales = [r[9:11] for r in rows]; base_total = [c.value for c in sh[15]]
import app, sqlite3 as _sq
def pdf_cols(qid):
    """PDF'ens kostpriskolonner beregnet af SAMME funktion som make_pdf bruger (app.pdf_cost_columns) – virker uden reportlab."""
    with _sq.connect('renewals.db') as cc:
        cc.row_factory = _sq.Row; row = cc.execute('SELECT * FROM quotes WHERE id=?', (qid,)).fetchone()
    return app.pdf_cost_columns(row, app.customer_visible_lines(row))
t = pdf_text(qa)
if t is None: check(False, 'PDF kunne ikke dannes')
elif PDF_OK is False: print('  (serveren har ikke reportlab – PDF-filen dannes ikke; kolonnerne kontrolleres i koden nedenfor)')
elif t == '': print('  (pypdf mangler – PDF-teksten kontrolleres i koden nedenfor)')
else: check('Kostpris' not in t and 'TESTKUNDE KOST' in t, 'PDF: ingen kostpriser')
h, v = pdf_cols(qa)
check(h == [] and all(x == [] for x in v), "PDF-kolonner (samme funktion som make_pdf): ingen kostpriser uden valget")

print('2) Slå valget til – to kolonner fra net_usd, ingen omregning, salgspriser uændrede:')
st, _, b = req('/api/save', quote(save_mode='update', quote_id=qa, include_cost=True, include_cost_ack=True))
check(st == 200 and J(b).get('include_cost') is True, 'Valget er gemt på tilbuddet')
raw, ws = xlsx(qa); head, rows, sh = table(ws)
check(head[11:13] == ['Kostpris pr. stk. (USD)', 'Kostpris i alt (USD)'] and len(head) == 13, f'Excel: kolonnerne efter salgspriserne ({head[9:]})')
check([r[11:13] for r in rows] == [[50.0, 100.0], [33.33, 33.33]], f'Kostpris = net_usd/antal og net_usd i USD ({[r[11:13] for r in rows]})')
check([r[9:11] for r in rows] == base_sales and [c.value for c in sh[15]][:11] == base_total[:11], 'Salgspriser og total er uændrede')
check(not any('DG' in str(h) for h in head), 'Ingen DG-kolonne')
h, v = pdf_cols(qa)
check(h == ['Kostpris pr. stk. (USD)', 'Kostpris i alt (USD)'] and [[float(a), float(b)] for a, b in v] == [[50.0, 100.0], [33.33, 33.33]], f'PDF-kolonner (samme funktion som make_pdf): korrekte kostpriser ({h}, {v})')
t = pdf_text(qa)
if t:
    tt = re.sub(r'\s+', ' ', t)
    check('Kostpris pr. stk.' in tt and 'Kostpris i alt' in tt and '33,33' in tt and '50,00' in tt, f'PDF: kostpriskolonnerne er med ({tt[:0]})')
st, _, b = req(f'/api/export/journal/{qa}')
z = zipfile.ZipFile(io.BytesIO(b)); sheet = z.read('xl/worksheets/sheet1.xml')
check(st == 200 and b'Kostpris i Leverand' in sheet and b'Kostpris pr. stk.' not in sheet, 'Navision-journalen er uændret (har sin egen kostpriskolonne)')

print('3) Genindlæsning, ny version (arver), kopi (fra), slå fra:')
st, _, b = req(f'/api/quotes/{qa}'); check(J(b).get('include_cost') == 1, 'Genindlæst tilbud har valget slået til')
st, _, b = req('/api/save', quote(quote_id=qa, include_cost=True)); qv2 = J(b).get('id')
check(st == 200 and J(b).get('include_cost') is True and J(b).get('version') == 2, 'Ny version af samme tilbud arver valget')
st, _, b = req('/api/save', quote(quote_id=qa, draft='KL-8902', include_cost=True)); qc = J(b).get('id')
check(st == 200 and J(b).get('include_cost') is False and b'Kostpris' not in xlsx(qc)[0], 'Kopi til et andet kladdenummer starter fra (uden bekræftelse for kopien)')
st, _, b = req('/api/save', quote(quote_id=qa, draft='KL-8903', include_cost=True, include_cost_ack=True))
check(st == 200 and J(b).get('include_cost') is True, 'Kopi med aktiv bekræftelse: valget gælder')
st, _, b = req('/api/save', quote(save_mode='update', quote_id=qv2, include_cost=False))
check(st == 200 and b'Kostpris' not in xlsx(qv2)[0] and (pdf_text(qv2) or '').find('Kostpris') < 0 and pdf_cols(qv2)[0] == [], 'Slået fra igen: ingen kostpriser i næste eksport')

print('4) Kun Renewal – EA afvises på serveren:')
st, _, b = req('/api/save', quote(kind='ea', draft='EA-8901', include_cost=True))
check(st == 400 and 'Renewal' in J(b).get('error', ''), f'EA-tilbud med kostpriser afvises (400) – intet gemt ({st})')
st, _, b = req('/api/save', quote(kind='ea', draft='EA-8901'))
qe = J(b).get('id')
with __import__('sqlite3').connect('renewals.db') as c:
    c.execute('UPDATE quotes SET include_cost=1 WHERE id=?', (qe,))   # selv hvis feltet stod forkert i data: EA viser aldrig kostpriser
check(b'Kostpris' not in xlsx(qe)[0] and pdf_cols(qe)[0] == [], 'Et EA-tilbud viser aldrig kostpriser i Excel eller PDF (heller ikke med feltet sat i databasen)')

print('5) Log uden tilbudsindhold:')
ev = [r for r in log(None, 'renewal:KL-8901') if r.get('action') in ('quote_updated', 'quote_new_version')]
upd = next((r for r in ev if r.get('action') == 'quote_updated' and '"medtag kostpriser": "nej"' in (r.get('old_value') or '')), None)
check(upd is not None and '"medtag kostpriser": "ja"' in upd['new_value'] and '"medtag kostpriser": "nej"' in (upd.get('old_value') or ''), 'Tilbudsfeltet "medtag kostpriser" nej → ja står i aktivitetsloggen')
ex = log('export', 'renewal:KL-8901')
dets = [json.dumps(r.get('details'), ensure_ascii=False) for r in ex]
check(any('"med kostpriser": "ja"' in d for d in dets) and any('"med kostpriser": "nej"' in d for d in dets), 'Eksporthændelsen siger "med kostpriser: ja/nej"')
check(not any('FOCK0001' in d or 'net_usd' in d for d in dets), 'Eksportloggen indeholder ikke tilbudslinjerne')

print('6) Fejlet eksport giver ingen fil:')
st, hd, b = req('/api/export/customer/999999')
check(st == 404 and b[:2] != b'PK', 'Ukendt tilbud: ingen fil')

print('7) Brugerfladen: bekræftelse og markering:')
try:
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        br = p.chromium.launch(); pg = br.new_page(viewport={'width': 1400, 'height': 1000}); errs, dl = [], []
        pg.on('pageerror', lambda e: errs.append(str(e)))
        ans = {'v': False}
        pg.on('dialog', lambda d: (dl.append(d.message), d.accept() if ans['v'] else d.dismiss()))
        pg.goto(B + '/'); pg.wait_for_timeout(1200)
        pg.evaluate(f'openQuote({qa})'); pg.wait_for_timeout(1500)
        check(pg.is_checked('#includeCost') and pg.is_visible('#costWarn') and 'Kostpriser kommer med i Excel og PDF' in pg.inner_text('#costWarn'), 'Åbnet tilbud med valget: fluebenet er sat, og markeringen vises')
        pg.uncheck('#includeCost'); pg.wait_for_timeout(200)
        check(not pg.is_visible('#costWarn') and pg.is_disabled('#downloadCustomer'), 'Slået fra: markeringen forsvinder; eksport kræver Gem')
        ans['v'] = False; pg.click('#includeCost'); pg.wait_for_timeout(300)
        check(any('Kostpriser bliver synlige i tilbuddet' in m for m in dl) and not pg.is_checked('#includeCost') and not pg.is_visible('#costWarn'), 'Annullér i bekræftelsen: valget forbliver fra')
        ans['v'] = True; pg.click('#includeCost'); pg.wait_for_timeout(300)
        check(pg.is_checked('#includeCost') and pg.is_visible('#costWarn'), 'OK i bekræftelsen: valget er til, og markeringen vises')
        pg.evaluate(f'openQuote({qe})'); pg.wait_for_timeout(1500)
        check(not pg.is_visible('#includeCost'), 'EA-tilbud: fluebenet findes ikke')
        check(not errs, f'Ingen JS-fejl ({errs[:2]})')
        br.close()
except ImportError:
    print('  (playwright mangler – brugerfladen kontrolleres ikke)')

print('RESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
