"""v1.29.0 (#52): Excel- og PDF-eksport af et tilbud – samme kontrol på Windows og Mac. Kræver kørende server (python app.py)
i en mappe uden rigtig renewals.db. Kun opdigtede data. PDF kræver reportlab (INSTALL_PDF.bat / INSTALL_PDF_MAC.command);
uden reportlab kontrolleres, at fejlbeskeden nævner den rigtige installationsfil for styresystemet.
Kør fra repo-roden: python tests/export_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import io, json, re, sys, os, zipfile, urllib.request, urllib.error
sys.path.insert(0, os.path.abspath('.'))

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
op = crm_login.opener()
tok = re.search(r"const T='([^']+)'", op.open('http://127.0.0.1:8765/').read().decode()).group(1)
H = {'X-CRM-Token': tok, 'Origin': 'http://127.0.0.1:8765', 'Content-Type': 'application/json'}
def req(path, body=None):
    r = urllib.request.Request('http://127.0.0.1:8765' + path, data=None if body is None else json.dumps(body).encode(), headers=H,
                               method='GET' if body is None else 'POST')
    try:
        x = op.open(r); return x.status, x.headers, x.read()
    except urllib.error.HTTPError as e:
        return e.code, e.headers, e.read()

# samme opbygning som i journal_optout_test (servicekode C4P har en verificeret Navision-mapping)
line = {'product': 'C9300-48P', 'serial': 'FOCJ0001', 'instance': '660001', 'qty': '1', 'service': 'C4P', 'major_minor': 'Major',
        'start': '46000', 'end': '46365', 'net_usd': '100.00', 'sales_dkk': '850.00', 'sales_currency': '850.00', 'description': 'Opdigtet testlinje'}
quote = {'kind': 'renewal', 'lines': [line], 'name': 'TESTKUNDE EKSPORT A/S', 'draft': 'KL-9528', 'owner': 'Anna', 'dg': '20',
         'fx': '6.717822', 'fx_date': '2026-10-20', 'currency': 'DKK', 'language': 'da', 'save_mode': 'update',
         'fx_meta': {'mode': 'auto', 'source_rate': '6.586100', 'markup': '2', 'source': 'ECB (testkurs)', 'history': []}}
st, _, body = req('/api/save', quote)
check(st == 200, f'Et opdigtet tilbud gemmes ({st} {body[:120]!r})')
qid = (json.loads(body).get('id') or json.loads(body).get('quote_id') or json.loads(body).get('saved_id')) if st == 200 else None
if not qid:
    st2, _, lst = req('/api/quotes')
    qs = json.loads(lst).get('quotes', json.loads(lst)) if st2 == 200 else []
    qid = next((q['id'] for q in qs if q.get('draft') == 'KL-9528'), None)
check(bool(qid), f'Tilbuddet kan findes igen (id {qid})')

print('Excel:')
for kind, what, mark in (('customer', 'Kundetilbud', b'TESTKUNDE EKSPORT'), ('journal', 'Journal', b'FOCJ0001')):
    st, hd, b = req(f'/api/export/{kind}/{qid}')
    ok = st == 200 and b[:2] == b'PK'
    if ok:
        z = zipfile.ZipFile(io.BytesIO(b)); ok = 'xl/workbook.xml' in z.namelist() and mark in b''.join(z.read(n) for n in z.namelist() if n.endswith('.xml'))
    check(ok and what in (hd.get('Content-Disposition') or ''), f'{what} som Excel-fil (.xlsx) med de opdigtede data ({st})')

print('PDF:')
try:
    import reportlab  # noqa: F401  – samme Python som serveren antages
    have_rl = True
except ImportError:
    have_rl = False
st, hd, b = req(f'/api/export/pdf/{qid}')
if st == 200:
    check(b[:5] == b'%PDF-' and b.rstrip().endswith(b'%%EOF') and len(b) > 2000 and '.pdf' in (hd.get('Content-Disposition') or ''),
          f'Kundetilbud som PDF ({len(b)} bytes)')
else:
    msg = json.loads(b or b'{}')
    want = 'INSTALL_PDF_MAC.command' if sys.platform == 'darwin' else 'INSTALL_PDF.bat'
    check(not have_rl and want in (msg.get('error', '') + msg.get('hint', '')),
          f'Uden PDF-modul: beskeden peger på {want} ({msg})')

print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
