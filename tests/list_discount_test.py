"""#89 (ejerens korrektion 26-10-2026): "Vis listepris og rabat" på Renewal-tilbud – erstatter "Medtag kostpriser" (v1.36.1).
* standard fra; uden valget hverken listepris eller rabat i kundetilbuddet – og ALDRIG kostpris, Ciscos rabat, DB, DG eller
  rabatbeløb (Excel og PDF, også skjulte kolonner/faner);
* med valget: Prorated List Price og Rabat % pr. linje før salgspriserne; rabat pr. linje giver salgspris = listepris × (1 − rabat);
* sikker overgang: et tilbud med det gamle include_cost=1 viser intet ekstra, og include_cost fra browseren ignoreres;
* valget gemmes på tilbuddet, ny version arver, en kopi til et andet kladdenummer starter fra (medmindre valget er bekræftet
  for kopien); slået fra igen = intet ekstra; EA afvises på serveren; Navision-journalen er uændret (intern kostpris);
* log: tilbudsfeltet "vis listepris og rabat" og "med listepris og rabat: ja/nej" på eksporten – uden tilbudsindhold;
* brugerfladen: bekræftelse (Annullér = fra), markering, rabatfelt pr. linje, "Anvend rabat" og forhåndsvisning.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data.
Kør: python tests/list_discount_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import io, json, re, sys, os, zipfile, sqlite3, urllib.request, urllib.error
sys.path.insert(0, os.path.abspath('.'))
import openpyxl

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
B = 'http://127.0.0.1:8765'
op = crm_login.opener()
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

# Opdigtede linjer. Linje 1 = ejerens eksempel (listepris 498,31, Ciscos rabat 71 % → kostpris 144,51, kunderabat 60 % → 199,32).
L = [{'product': 'C9300-48P', 'serial': 'FOCL0001', 'instance': '889101', 'qty': '1', 'service': 'C4P', 'major_minor': 'Major', 'start': '46000', 'end': '46365',
      'net_usd': '144.51', 'list_usd': '498.31', 'discount': '60', 'description': 'Opdigtet linje 1'},
     {'product': 'C9200-24T', 'serial': 'FOCL0002', 'instance': '889102', 'qty': '2', 'service': 'C4P', 'major_minor': 'Major', 'start': '46000', 'end': '46365',
      'net_usd': '100.00', 'list_usd': '', 'description': 'Opdigtet linje 2'}]
def quote(**kw):
    q = {'kind': 'renewal', 'lines': L, 'name': 'TESTKUNDE LISTE A/S', 'draft': 'KL-8911', 'owner': 'Anna', 'dg': '20', 'fx': '1', 'fx_date': '2026-10-26',
         'currency': 'USD', 'language': 'da', 'save_mode': 'new_version', 'fx_meta': {'mode': 'manual', 'reason': 'Test'}}
    q.update(kw); return q
FORBIDDEN = ['Kostpris', 'Cost price', 'Cost/unit', '144.51', '144,51', 'DG', '27.5', '27,5', '298.99', '298,99', 'Rabatbeløb']
def xlsx(qid):
    st, hd, b = req(f'/api/export/customer/{qid}')
    assert st == 200, (st, b[:200])
    z = zipfile.ZipFile(io.BytesIO(b)); raw = b''.join(z.read(n) for n in z.namelist()).decode('utf-8', 'replace')
    wb = openpyxl.load_workbook(io.BytesIO(b)); sh = wb.worksheets[0]
    text = ' '.join(str(c.value) for row in sh.iter_rows() for c in row if c.value is not None)
    return raw, text, wb, sh
def no_cost(qid, label):
    raw, text, wb, sh = xlsx(qid)
    leaks = [w for w in FORBIDDEN if w in text or (len(w) > 3 and w in raw)]
    check(not leaks and len(wb.worksheets) == 1 and not any(sh.column_dimensions[k].hidden for k in sh.column_dimensions),
          f'{label}: ingen kostpris, DG eller rabatbeløb – én fane, ingen skjulte kolonner ({leaks})')
    return raw, text, wb, sh
PDF_OK = None
def pdf_text(qid):
    global PDF_OK
    st, hd, b = req(f'/api/export/pdf/{qid}')
    if st != 200:
        err = J(b).get('error', '') + ' ' + J(b).get('hint', '')
        if st == 400 and 'reportlab' in err:   # uden reportlab dannes ingen PDF (heller ingen delvis fil)
            PDF_OK = False
            return ''
        return None
    PDF_OK = True
    try:
        import pypdf
    except ImportError:
        return ''
    return re.sub(r'\s+', ' ', '\n'.join(p.extract_text() or '' for p in pypdf.PdfReader(io.BytesIO(b)).pages))
import app
def pdf_cols(qid):
    """PDF'ens ekstra kolonner beregnet af SAMME funktion som make_pdf bruger (app.list_columns) – virker uden reportlab."""
    with sqlite3.connect('renewals.db') as cc:
        cc.row_factory = sqlite3.Row; row = cc.execute('SELECT * FROM quotes WHERE id=?', (qid,)).fetchone()
    return app.list_columns(row, app.customer_visible_lines(row))
def log(action=None, key=None):
    st, _, b = req('/api/activity/log?' + '&'.join(f'{k}={v}' for k, v in (('entity_type', 'quote'), ('entity_key', key)) if v) + '&limit=50')
    return [r for r in J(b).get('rows', []) if action is None or r.get('action') == action]

print('1) Standard fra – hverken listepris, rabat eller kostpris i kundetilbuddet:')
st, _, b = req('/api/save', quote())
qa = J(b).get('id'); check(st == 200 and qa and J(b).get('show_list') is False, f'Tilbud gemt uden valget ({st} {J(b).get("error", "")})')
raw, text, wb, sh = no_cost(qa, 'Excel standard')
check('Prorated List Price' not in raw and 'Rabat %' not in raw and sh.max_column == 11, f'Excel: ingen listepris/rabat ({sh.max_column} kolonner)')
row = [c.value for c in sh[12]]
check(row[9:11] == [199.32, 199.32], f'Salgspris fra rabatten: 498,31 × (1 − 60 %) = 199,32 ({row[9:11]})')
t = pdf_text(qa)
if t is None: check(False, 'PDF kunne ikke dannes')
elif t: check(not any(w in t for w in FORBIDDEN) and 'Prorated' not in t, 'PDF: ingen listepris, rabat eller kostpris')
check(pdf_cols(qa)[0] == [], 'PDF-kolonner (samme funktion som make_pdf): intet ekstra uden valget')

print('2) Sikker overgang fra "Medtag kostpriser" (include_cost):')
st, _, b = req('/api/save', quote(save_mode='update', quote_id=qa, include_cost=True, include_cost_ack=True))
check(st == 200 and 'include_cost' not in J(b) and J(b).get('show_list') is False, 'include_cost fra browseren ignoreres')
with sqlite3.connect('renewals.db') as c:
    c.execute('UPDATE quotes SET include_cost=1 WHERE id=?', (qa,))   # som et tilbud gemt med v1.36.1–v1.39.0
raw, text, wb, sh = no_cost(qa, 'Tilbud med det gamle include_cost=1')
check(sh.max_column == 11 and pdf_cols(qa)[0] == [], 'include_cost=1 giver ingen ekstra kolonner i Excel eller PDF')
t = pdf_text(qa)
if t: check(not any(w in t for w in FORBIDDEN), 'PDF med include_cost=1: ingen kostpris')
st, _, b = req(f'/api/quotes/{qa}'); check(J(b).get('include_cost') == 1 and J(b).get('show_list') == 0, 'Den gamle værdi er bevaret som historik; det nye valg er fra')
st, _, b = req('/api/save', quote(save_mode='update', quote_id=qa))
with sqlite3.connect('renewals.db') as c: ic = c.execute('SELECT include_cost FROM quotes WHERE id=?', (qa,)).fetchone()[0]
check(st == 200 and ic == 1, 'Gem rører ikke det gamle felt (ingen sletning)')

print('3) Slå valget til – listepris og rabat pr. linje, salgspriser uændrede:')
st, _, b = req('/api/save', quote(save_mode='update', quote_id=qa, show_list=True, show_list_ack=True))
check(st == 200 and J(b).get('show_list') is True, 'Valget er gemt på tilbuddet')
raw, text, wb, sh = no_cost(qa, 'Excel med valget')
head = [c.value for c in sh[11]]; rows = [[c.value for c in r] for r in sh.iter_rows(min_row=12, max_row=13)]
check(head[8:] == ['Antal', 'Prorated List Price (USD)', 'Rabat %', 'Enhedspris (USD)', 'Linjetotal (USD)'], f'Kolonner ({head[8:]})')
check(rows[0][9:13] == [498.31, 60, 199.32, 199.32] and rows[1][9:11] == [None, None] and rows[1][12] == 125.0,
      f'Linje 1: 498,31 / 60 % / 199,32 – aldrig 144,51; linje 2 uden listepris: tomme felter ({rows[0][9:13]}, {rows[1][9:13]})')
check([c.value for c in sh[15]][12] == 324.32, 'Total (199,32 + 125,00 = 324,32)')
h, v = pdf_cols(qa)
check(h == ['Prorated List Price (USD)', 'Rabat %'] and [[float(a), float(b)] if a is not None else None for a, b in v] == [[498.31, 60.0], None], f'PDF-kolonner ({h}, {v})')
t = pdf_text(qa)
if t: check('Prorated List Price' in t and '498,31' in t and '60,00 %' in t and '199,32' in t and not any(w in t for w in FORBIDDEN), 'PDF: listepris og rabat med – ingen kostpris')
st, _, b = req(f'/api/export/journal/{qa}')
sheet = zipfile.ZipFile(io.BytesIO(b)).read('xl/worksheets/sheet1.xml')
check(st == 200 and b'Kostpris i Leverand' in sheet and b'144.51' in sheet, 'Navision-journalen (intern) er uændret og har fortsat kostprisen')

print('4) Genindlæsning, ny version (arver), kopi (fra), slå fra:')
st, _, b = req(f'/api/quotes/{qa}'); q = J(b)
check(q.get('show_list') == 1 and q['lines'][0].get('discount') == '60.00' and q['lines'][0].get('dg_calc') == '27.50', 'Genindlæst: valget og rabatten er gemt; intern DG kan ses i programmet')
st, _, b = req('/api/save', quote(quote_id=qa, show_list=True)); qv2 = J(b).get('id')
check(st == 200 and J(b).get('show_list') is True and J(b).get('version') == 2, 'Ny version af samme tilbud arver valget')
st, _, b = req('/api/save', quote(quote_id=qa, draft='KL-8912', show_list=True)); qc = J(b).get('id')
check(st == 200 and J(b).get('show_list') is False and 'Prorated' not in xlsx(qc)[0], 'Kopi til et andet kladdenummer starter fra')
st, _, b = req('/api/save', quote(quote_id=qa, draft='KL-8913', show_list=True, show_list_ack=True))
check(st == 200 and J(b).get('show_list') is True, 'Kopi med aktiv bekræftelse: valget gælder')
st, _, b = req('/api/save', quote(save_mode='update', quote_id=qv2, show_list=False))
check(st == 200 and 'Prorated' not in xlsx(qv2)[0] and pdf_cols(qv2)[0] == [], 'Slået fra igen: intet ekstra i næste eksport')

print('5) Kun Renewal – EA afvises; rabat uden listepris afvises:')
st, _, b = req('/api/save', quote(kind='ea', draft='EA-8911', show_list=True))
check(st == 400 and 'Renewal' in J(b).get('error', ''), f'EA-tilbud med valget afvises (400) – intet gemt ({st})')
st, _, b = req('/api/save', quote(kind='ea', draft='EA-8911'))
qe = J(b).get('id')
with sqlite3.connect('renewals.db') as c: c.execute('UPDATE quotes SET show_list=1, include_cost=1 WHERE id=?', (qe,))
check('Prorated' not in no_cost(qe, 'EA')[0] and pdf_cols(qe)[0] == [], 'Et EA-tilbud viser aldrig listepris/rabat eller kostpris (heller ikke med felterne sat)')
st, _, b = req('/api/save', quote(draft='KL-8914', lines=[dict(L[1], discount='10')]))
check(st == 400 and 'listepris' in J(b).get('error', ''), 'Rabat på en linje uden listepris afvises – intet gemt')
def nquotes():
    with sqlite3.connect('renewals.db') as c: return c.execute('SELECT COUNT(*) FROM quotes').fetchone()[0]
def lines_of(qid):
    with sqlite3.connect('renewals.db') as c: return c.execute('SELECT lines, show_list FROM quotes WHERE id=?', (qid,)).fetchone()
n0 = nquotes()
st, _, b = req('/api/save', quote(draft='KL-8915', lines=[dict(L[0], discount='99.995')]))
check(st == 400 and 'Rabat' in J(b).get('error', '') and nquotes() == n0, f'Nyt tilbud med rabat 99,995 afvises (400) – intet oprettet ({st})')
before = lines_of(qa)
st, _, b = req('/api/save', quote(save_mode='update', quote_id=qa, show_list=True, lines=[dict(L[0], discount='99.999'), L[1]]))
check(st == 400 and lines_of(qa) == before and nquotes() == n0, f'Opdatering med rabat 99,999 afvises – tilbuddet er uændret ({st})')
st, _, b = req('/api/save', quote(draft='KL-8916', lines=[dict(L[0], discount='99.99')]))
check(st == 200 and app.customer_visible_lines({'lines': lines_of(J(b).get('id'))[0]})[0]['sales_currency'] == '0.05', 'Rabat 99,99 virker fortsat (salgspris 0,05)')

print('6) Log uden tilbudsindhold:')
ev = log(None, 'renewal:KL-8911')
upd = next((r for r in ev if r.get('action') == 'quote_updated' and '"vis listepris og rabat": "ja"' in (r.get('new_value') or '')), None)
check(upd is not None and '"vis listepris og rabat": "nej"' in (upd.get('old_value') or ''), 'Tilbudsfeltet "vis listepris og rabat" nej → ja står i aktivitetsloggen')
check(not any('kostpris' in (r.get('new_value') or '') + (r.get('old_value') or '') for r in ev if r.get('action') in ('quote_updated', 'quote_new_version')), 'Nye loghændelser nævner ikke kostpriser')
dets = [json.dumps(r.get('details'), ensure_ascii=False) for r in log('export', 'renewal:KL-8911')]
check(any('"med listepris og rabat": "ja"' in d for d in dets) and any('"med listepris og rabat": "nej"' in d for d in dets), 'Eksporthændelsen siger "med listepris og rabat: ja/nej"')
check(not any('FOCL0001' in d or 'net_usd' in d or 'med kostpriser' in d for d in dets), 'Eksportloggen indeholder ikke tilbudslinjerne eller kostpriser')

print('7) Fejlet eksport giver ingen fil:')
st, hd, b = req('/api/export/customer/999999')
check(st == 404 and b[:2] != b'PK', 'Ukendt tilbud: ingen fil')

print('8) Brugerfladen:')
try:
    from playwright.sync_api import sync_playwright
    with sync_playwright() as p:
        br = p.chromium.launch(); pg = crm_login.browser_page(br, viewport={'width': 1600, 'height': 1000}); errs, dl = [], []
        pg.on('pageerror', lambda e: errs.append(str(e)))
        ans = {'v': False}
        pg.on('dialog', lambda d: (dl.append(d.message), d.accept() if ans['v'] else d.dismiss()))
        pg.goto(B + '/'); pg.wait_for_timeout(1200)
        pg.evaluate(f'openQuote({qa})'); pg.wait_for_timeout(1500)
        check(pg.is_checked('#showList') and pg.is_visible('#listWarn') and 'Listepris og rabat kommer med i Excel og PDF' in pg.inner_text('#listWarn'), 'Åbnet tilbud med valget: fluebenet er sat, og markeringen vises')
        check(pg.locator('#includeCost').count() == 0 and 'kostpris' not in pg.inner_text('#exportBar').lower(), 'Det gamle valg "Medtag kostpriser" findes ikke længere')
        pg.click('#showPreview'); pg.wait_for_timeout(300); pv = pg.inner_text('#preview')
        check('Prorated List Price' in pv and '60,00 %' in pv and '144,51' not in pv and 'DG' not in pv, 'Forhåndsvisning: listepris og rabat – ingen kostpris eller DG')
        pg.click('#closePreview')
        pg.uncheck('#showList'); pg.wait_for_timeout(300)
        check(not pg.is_visible('#listWarn') and pg.is_disabled('#downloadCustomer'), 'Slået fra: markeringen forsvinder; eksport kræver Gem')
        ans['v'] = False; pg.click('#showList'); pg.wait_for_timeout(300)
        check(any('Listepris og rabat bliver synlige i tilbuddet' in m for m in dl) and not pg.is_checked('#showList') and not pg.is_visible('#listWarn'), 'Annullér i bekræftelsen: valget forbliver fra')
        ans['v'] = True; pg.click('#showList'); pg.wait_for_timeout(300)
        check(pg.is_checked('#showList') and pg.is_visible('#listWarn'), 'OK i bekræftelsen: valget er til, og markeringen vises')
        # #187: Rabat % er skjult som standard i tilbudslisten – vælges til under Kolonner … (gemmes på profilen)
        pg.click('#qCols'); pg.wait_for_timeout(500); pg.check('#qColsMenu input[data-col="disc"]'); pg.wait_for_timeout(500); pg.click('#qCols')
        pg.fill('[data-disc="0"]', '50'); pg.dispatch_event('[data-disc="0"]', 'change'); pg.wait_for_timeout(800)
        cells = pg.locator('#lines tr').first.locator('td').all_inner_texts()
        check(any('249,16' in c or '249.16' in c for c in cells), f'Rabat 50 % i tabellen: salgspris 249,16 ({cells[-1]})')
        check(pg.locator('[data-disc="1"]').count() == 0, 'Linje uden listepris har intet rabatfelt')
        pg.click('#toggleRows') if pg.is_enabled('#toggleRows') else None
        pg.check('[data-pick="0"]'); pg.check('[data-pick="1"]'); pg.fill('#bulkDisc', '40'); pg.click('#applyDisc'); pg.wait_for_timeout(800)
        check('ingen listepris' in pg.inner_text('#discInfo') and pg.input_value('[data-disc="0"]') == '40.00', 'Anvend rabat: kun linjer med listepris; de øvrige nævnes')
        pg.evaluate(f'openQuote({qe})'); pg.wait_for_timeout(1500)
        check(not pg.is_visible('#showList'), 'EA-tilbud: fluebenet findes ikke')
        check(not errs, f'Ingen JS-fejl ({errs[:2]})')
        br.close()
except ImportError:
    print('  (playwright mangler – brugerfladen kontrolleres ikke)')

print('9) Direkte import af CCW-R-filen (AFL-I89-7) – samme vej som træk-og-slip på tilbudssiden:')
import base64, xlsxwriter
def ccwr(head_x='Prorated List Price', vals=(498.31, 498.31, 498.31, 744.07), text=False, cust='TESTKUNDE DIREKTE A/S', gu=True):
    """Syntetisk CCW-R-tilbudsfil som ejerens: overskrift på række 27, Prorated List Price i X, Extended Net Price i Z og –
    som i rigtige eksporter – End Customer GU Name i AC (review AFL-136-2: den kolonne fik filen læst som EA-fil)."""
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet()
    ws.write_string(1, 1, 'Quote Number'); ws.write_string(1, 2, 'Q-SYN-89D')
    head = {0: 'Product Number', 1: 'Product Description', 3: 'PAK/Serial Number', 4: 'Instance Number', 5: 'Major/Minor', 9: 'Service Level',
            16: 'Start Date', 17: 'End Date', 18: 'Quantity', 25: 'Extended Net Price', 30: 'End Customer Name'}
    if gu: head[28] = 'End Customer GU Name'   # kolonne AC
    if head_x is not None: head[23] = head_x   # kolonne X
    for c, t in head.items(): ws.write_string(26, c, t)
    for i, v in enumerate(vals):
        r = 27 + i
        ws.write_string(r, 0, 'C9300-48P'); ws.write_string(r, 1, 'Switch (opdigtet)'); ws.write_string(r, 3, 'FOCD%04d' % i); ws.write_string(r, 4, '88%04d' % i)
        ws.write_string(r, 5, 'Major'); ws.write_string(r, 9, 'C4P'); ws.write_string(r, 16, '01-Nov-2026'); ws.write_string(r, 17, '31-Oct-2027')
        ws.write_number(r, 18, 1); ws.write_number(r, 25, 215.78 if i == 3 else 144.51); ws.write_string(r, 30, cust)
        if gu: ws.write_string(r, 28, 'TESTKONCERN GU')
        if head_x is not None: (ws.write_string if text else ws.write_number)(r, 23, v)
    wb.close(); return b.getvalue()
def imp(data):
    r = urllib.request.Request(B + '/api/import', data=data, headers={'X-CRM-Token': tok, 'Origin': B, 'X-End-Customer': ''}, method='POST')
    try:
        x = op.open(r); return x.status, json.loads(x.read())
    except urllib.error.HTTPError as e:
        return e.code, J(e.read())
for label, data, want in (('tal i kolonne X, med GU-kolonne', ccwr(), ['498.31', '498.31', '498.31', '744.07']),
                          ('tal i kolonne X, uden GU-kolonne', ccwr(gu=False), ['498.31', '498.31', '498.31', '744.07']),
                          ('tekst med komma og USD', ccwr(vals=('498,31', 'USD 498.31', '$498.31', '744,07'), text=True), ['498.31', '498.31', '498.31', '744.07']),
                          ('overskrift med usynligt tegn, linjeskift og (USD)', ccwr(head_x='Prorated\u00a0List\nPrice (USD)'), ['498.31', '498.31', '498.31', '744.07'])):
    st, x = imp(data)
    got = [v.get('list_usd') for v in x.get('lines', [])]
    check(st == 200 and got == want and x.get('list_price', {}).get('column') == 'X' and x['list_price'].get('with_price') == 4
          and all(v.get('fmt') != 'ea' for v in x['lines']),
          f'/api/import ({label}): listepris på alle 4 linjer ({got}, {x.get("list_price")})')
st, x = imp(ccwr(head_x=None))
check(st == 200 and x.get('list_price', {}).get('column') == '' and x['list_price'].get('with_price') == 0 and x.get('version'),
      'Fil uden kolonnen: importsvaret siger, at kolonnen mangler (ikke stille)')
st, x = imp(ccwr())
lines = [dict(v, excluded=False, tier='Basic') for v in x['lines']]; lines[0]['discount'] = '60'
st, _, b = req('/api/save', quote(draft='KL-8920', lines=lines, show_list=True, show_list_ack=True)); qd = J(b).get('id')
st, _, b = req(f'/api/quotes/{qd}'); q = J(b)
check(st == 200 and [v.get('list_usd') for v in q['lines']] == ['498.31', '498.31', '498.31', '744.07'] and q['lines'][0]['sales_currency'] == '199.32',
      'Gem og genindlæs: listeprisen er gemt på alle linjer; rabat 60 % giver 199,32')
raw, text, wb, sh = no_cost(qd, 'Excel efter direkte import')
rows = [[c.value for c in r] for r in sh.iter_rows(min_row=12, max_row=15)]
check([r[9] for r in rows] == [498.31, 498.31, 498.31, 744.07] and rows[0][10] == 60, f'Excel: listepris på alle 4 linjer og rabat 60 % ({[r[9:11] for r in rows]})')
h, v = pdf_cols(qd)
check(h == ['Prorated List Price (USD)', 'Rabat %'] and [str(a) for a, _ in v] == ['498.31', '498.31', '498.31', '744.07'], f'PDF-kolonner (samme funktion som make_pdf) efter direkte import ({v})')
t = pdf_text(qd)
if t: check('498,31' in t and '744,07' in t and '60,00 %' in t and '144,51' not in t and '215,78' not in t, 'PDF efter direkte import: listepris og rabat – ingen kostpris')
def ea_file():
    """Syntetisk Cisco CX EA-fil (IB Assessment): EA-oplysninger øverst og EA-overskrifterne (med GU) – skal stadig læses som EA."""
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet()
    for r, (k, val) in enumerate((('CX EA Proposal Number', '7001'), ('IB Assessment Number', '9001'), ('IB Assessment Name', 'Opdigtet IB'),
                                  ('IB Assessment Currency', 'USD')), 2):
        ws.write_string(r, 1, k); ws.write_string(r, 2, val)
    head = ['Product Number', 'Product Description', 'PAK/Serial Number', 'Instance Number', 'Major/Minor', 'Service Level', 'Start Date', 'End Date',
            'Quantity', 'Extended Net Price', 'End Customer GU Name', 'End Customer Name', 'Prorated List Price']
    for c, t in enumerate(head): ws.write_string(10, c, t)
    for i in range(2):
        for c, val in enumerate(['C9300-48P', 'Switch (opdigtet)', 'FOCE%04d' % i, '66%04d' % i, 'Major', 'C4P', '01-Nov-2026', '31-Oct-2027', '1', '100', 'TESTKONCERN EA', 'TESTSELSKAB EA A/S', '400']):
            ws.write_string(11 + i, c, val)
    wb.close(); return b.getvalue()
def prev(data):
    r = urllib.request.Request(B + '/api/preview-import', data=data, headers={'X-CRM-Token': tok, 'Origin': B}, method='POST')
    try:
        x = op.open(r); return x.status, json.loads(x.read())
    except urllib.error.HTTPError as e:
        return e.code, J(e.read())
st, pv = prev(ccwr())
check(st == 200 and pv.get('format') != 'ea' and pv.get('quote_number') == 'Q-SYN-89D' and pv.get('customer_raw') == 'TESTKUNDE DIREKTE A/S',
      f"Forhåndsvisning af CCW-R-fil med GU-kolonne er CCW-R (tilbudsnr. og slutkunde fra filen) ({st}, {pv.get('format')}, {pv.get('quote_number')})")
st, x = imp(ea_file())
check(st == 200 and len(x.get('lines', [])) == 2 and all(v.get('fmt') == 'ea' for v in x['lines']) and not x.get('list_price'),
      f'En rigtig EA-fil (IB Assessment) læses stadig som EA – uændret ({st}, {[v.get("fmt") for v in x.get("lines", [])]})')
try:
    from playwright.sync_api import sync_playwright
    import tempfile
    with sync_playwright() as p:
        br = p.chromium.launch(); pg = crm_login.browser_page(br, viewport={'width': 1600, 'height': 1000}); errs = []
        pg.on('pageerror', lambda e: errs.append(str(e))); pg.on('dialog', lambda d: d.accept())
        def drop(data, name='ccwr_tilbud.xlsx'):
            """Træk-og-slip: en rigtig drop-hændelse med filen på slippefeltet (#dropzone)."""
            pg.evaluate("""([b64,name])=>{const bin=atob(b64),u=new Uint8Array(bin.length);for(let i=0;i<bin.length;i++)u[i]=bin.charCodeAt(i);
              const f=new File([u],name,{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});const dt=new DataTransfer();dt.items.add(f);
              document.getElementById('dropzone').dispatchEvent(new DragEvent('drop',{dataTransfer:dt,bubbles:true,cancelable:true}))}""", [base64.b64encode(data).decode(), name])
            pg.wait_for_timeout(1500)
        def create(draft):
            pg.fill('#draft', draft)
            owner = pg.evaluate("[...document.querySelectorAll('#owner option')].map(o=>o.value).find(v=>v)")
            if owner: pg.select_option('#owner', owner)
            # Review AFL-136-4: kursen sættes ALTID til 6,9 via den normale manuelle kursdialog (med begrundelse) – uanset om
            # dagskursen (ECB) allerede er hentet. Ellers afhænger prisen af dagens kurs (GitHub har internet, lokalt ikke).
            pg.click('#unlock'); pg.fill('#fx', '6.9'); pg.fill('#fxdate', '2026-10-26'); pg.fill('#fxReason', 'Testkurs (opdigtet)'); pg.click('#relock')
            pg.wait_for_function("document.getElementById('fx').value==='6.9' && document.getElementById('fxManualBox').hidden")
            pg.click('#createQuote')
            pg.wait_for_function("document.querySelectorAll('#lines tr').length>0 && /importeret/.test(document.getElementById('importMessage').textContent)", timeout=15000)
            pg.wait_for_timeout(500)
        pg.goto(B + '/'); pg.wait_for_load_state('networkidle'); pg.wait_for_timeout(500)   # dagskursen er hentet (eller fejlet), før kursen sættes
        pg.evaluate("setAppView('quotes','#createPanel')"); pg.wait_for_timeout(500)
        drop(ccwr()); create('KL-8921')
        pg.click('#toggleRows') if pg.is_enabled('#toggleRows') else None; pg.wait_for_timeout(500)
        tbl = pg.inner_text('#lines'); msg = pg.inner_text('#importMessage')
        check(tbl.count('498,31') >= 3 and '744,07' in tbl and pg.locator('[data-disc]').count() == 4,
              f'Træk-og-slip: Listepris USD vises og rabatfeltet findes på alle 4 linjer ({pg.locator("[data-disc]").count()} rabatfelter)')
        check('⚠' not in msg and '4 servicelinjer importeret' in msg, f'Importbeskeden har ingen advarsel ({msg[:120]})')
        fx_now = pg.input_value('#fx')
        check(fx_now == '6.9', f'Kursen er den manuelle 6,9 før prisberegningen (faktisk {fx_now!r})')
        pg.fill('[data-disc="0"]', '60'); pg.dispatch_event('[data-disc="0"]', 'change')
        # Den konkrete linjes salgspris (sidste celle i rækken med rabatfelt 0): 498,31 × (1 − 60 %) × 6,9 = 1.375,34 DKK
        want = '{:,.2f}'.format(float(app.money(app.D('498.31') * app.D('0.4') * app.D('6.9')))).replace(',', 'X').replace('.', ',').replace('X', '.')
        cell = "document.querySelector('#lines tr:has([data-disc=\"0\"]) td:last-child')"
        try:
            pg.wait_for_function(f"(()=>{{const c={cell};const d=document.querySelector('[data-disc=\"0\"]');return c&&d&&d.value==='60.00'&&c.textContent.trim()==={json.dumps(want)}}})()", timeout=10000)
        except Exception:
            pass
        got = pg.evaluate(f"(()=>{{const c={cell};return c?c.textContent.trim():null}})()")
        fx_used, disc_used = pg.input_value('#fx'), pg.input_value('[data-disc="0"]')
        check(got == want, f'Rabat 60 % efter træk-og-slip: linjens salgspris = 498,31 × 0,4 × 6,9 = {want} DKK (faktisk: {got!r}, kurs {fx_used!r}, rabat {disc_used!r})')
        drop(ccwr(head_x=None, cust='TESTKUNDE UDEN LISTE A/S'), 'uden_liste.xlsx'); create('KL-8922')
        msg = pg.inner_text('#importMessage')
        check('ingen kolonne "Prorated List Price"' in msg, f'Fil uden kolonnen: tydelig besked i stedet for stille "–" ({msg[:160]})')
        old = pg.evaluate("listImportNote({lines:[{product:'X'}],end_customer:''},false)")
        check('ældre version' in old and 'Ctrl+F5' in old, f'Ny side mod en ældre server (svar uden version): beskeden siger, at programmet skal genstartes ({old[:90]})')
        check(not errs, f'Ingen JS-fejl ({errs[:2]})')
        br.close()
except ImportError:
    print('  (playwright mangler – træk-og-slip i browseren kontrolleres ikke)')

print('RESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
