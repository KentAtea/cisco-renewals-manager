"""#222 del 3 i brugerfladen: konkurrencen på Min side. Kontrollerer med opdigtede linjer i det nuværende Cisco-kvartal: rangering
efter Booket % med Fravalgt i grundlaget (#153), teamets tal = Status i kvartalet, lille som standard (top 3 med Booket % og
Tilbage, egen række "(dig)", teamets linje, ingen beløb), "Vis hele konkurrencen" / "Fold sammen" på siden (aria-expanded, fokus
på knappen), navneklik med tastatur og mus åbner dialogen "Grundlaget for <navn>" med samme tal, filterknapper, Escape og fokus
tilbage, "Åbn i Fornyelsesoverblikket" med deltageren, intet gemmes ved at kigge, og 375 px.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE … A/S; Anna = administrator, Bo, Carl). Kør fra repo-roden: python tests/fun_222_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import sys, os, io, json, re, datetime, urllib.request, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import qs
from playwright.sync_api import sync_playwright

B = 'http://127.0.0.1:8765'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
op = crm_login.opener()
TOKEN = re.search(r"const T='([^']+)'", op.open(B + '/').read().decode()).group(1)
def call(method, path, data=None, profile='', raw=None, headers=None):
    h = {'X-CRM-Token': TOKEN, **(headers or {})}
    if profile: h['X-CRM-Profile'] = urllib.parse.quote(profile)
    body = raw if raw is not None else (json.dumps(data).encode() if data is not None else None)
    req = urllib.request.Request(B + path, data=body, headers=h, method=method)
    try:
        with op.open(req, timeout=300) as r: return r.status, json.loads(r.read())
    except urllib.error.HTTPError as e: return e.code, json.loads(e.read() or b'{}')
ADMIN, REN = 'Anna', 'Bo'
if call('GET', '/api/subscriptions?window=all&show_inactive=1&show_declined=1')[1].get('total'):
    sys.exit('Testen kræver en tom database (start serveren i en mappe uden renewals.db).')
import home
T = datetime.date.today()
QK = home._quarter(T)
QS_, QE_ = home._quarter_bounds(QK)
span = (QE_ - QS_).days
D = lambda i: QS_ + datetime.timedelta(days=(i * 7) % (span + 1))
INST = lambda n: str(7222000 + n)
# (ansvarlig, Status på kunden): Anna 3 Booket + 1 Fravalgt + 1 tom = 60 % (før 75 %) · Bo 2 Booket + 1 I gang = 66,7 % · Carl 1 af 4 = 25 %
PLAN = ([('Anna', 'Booket')] * 3 + [('Anna', 'Kunden har fravalgt'), ('Anna', '')] + [('Bo', 'Booket')] * 2 + [('Bo', 'Afventer kunden')] +
        [('Carl', 'Booket')] + [('Carl', '')] * 3)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
xd = lambda d: (d - datetime.date(1899, 12, 30)).days
def book(sheet, rows, hdr, start):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet(sheet)
    if start: ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')])
    ws.write_row(start, 0, hdr)
    for i, r in enumerate(rows):
        for j, h in enumerate(hdr):
            v = r.get(h, ''); ws.write_number(start + 1 + i, j, v) if isinstance(v, (int, float)) else ws.write_string(start + 1 + i, j, str(v))
    wb.close(); return b.getvalue()

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
CUST = lambda n: 'TESTKUNDE %02d KONK A/S' % n
svc = book('LineDetails', [{'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '93%06d' % n, 'Status': 'ACTIVE', 'End Date': D(n).strftime('%d-%b-%Y'),
                            'PAK/Serial Number': 'FKON%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
                            'End Customer ID': '93%03d' % n, 'End Customer Name': CUST(n), 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'} for n in range(len(PLAN))], HDR, 4)
st1, pv = call('POST', '/api/ccwr/preview', raw=svc, profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
st2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'}, ADMIN)
PH = list(qs.HEADERS.values()) + ['Kommentar', 'Status på kunden', 'Tilbuds nr.']
pmcx = book('Data', [{'TableName': 'Service', '[D Item Name]': 'C9300-24P', 'SerieNummer': 'FKON%04d' % n, 'InstansId': INST(n), 'D Service Level': 'SNT',
                      '[D Item End Date]': xd(D(n)), 'Debitor Navn': CUST(n), 'Service Ansvarlig': o, 'KAM': '', 'Servicetilstand': 'Tilvalgt',
                      '[Adjusted Opportunity]': 1000 + n, 'Status på kunden': stt, 'Tilbuds nr.': ''} for n, (o, stt) in enumerate(PLAN)], PH, 0)
st3, _ = call('POST', '/api/pmc/import', raw=pmcx, profile=ADMIN, headers={'X-Filename': 'PMC%20test.xlsx'})
check({st1, st2, st3} == {200}, f'CCW-R og PMC-ark indlæst ({st1}/{st2}/{st3})')
home_api = lambda me: call('GET', '/api/home?' + urllib.parse.urlencode({'me': me, 'focus': ''}), profile=ADMIN)[1]
H = home_api(ADMIN); HT = home_api('')
lb = H['fun']['leaderboard']
got = [(r['owner'], r['pct'], r['basis']) for r in lb['top']]
check(got == [('Bo', 66.7, 3), ('Anna', 60.0, 5), ('Carl', 25.0, 4)], f'Rangering efter Booket % med Fravalgt i grundlaget ({got})')
q0 = next(q for q in HT['quarters'] if q['quarter'] == QK)
m = HT['fun']['team']['measure']
check(H['fun']['focus'] == [QK] and m['basis'] == q0['measure_lines']['basis'] + q0['measure_subs']['basis'] == 12 and m['booked'] == q0['measure_lines']['booked'] + q0['measure_subs']['booked'],
      f"Teamets tal = Status i kvartalet ({m['booked']} af {m['basis']} / {q0['measure_lines']['booked']} af {q0['measure_lines']['basis']})")
st4, B0 = call('GET', '/api/home/fun-basis?' + urllib.parse.urlencode({'owner': 'Anna', 'focus': QK}), profile=ADMIN)
check(st4 == 200 and B0['row']['basis'] == 5 and len(B0['items']) == 5 and B0['row']['pct'] == 60.0, f'/api/home/fun-basis: Annas 5 fornyelser ({st4})')

with sync_playwright() as p:
    br = p.chromium.launch()
    ctx = crm_login.browser_context(br, viewport={'width': 1400, 'height': 900})
    ctx.add_init_script("if(!sessionStorage.getItem('t')){sessionStorage.setItem('t','1');localStorage.setItem('crm_show_collection_modules','1');localStorage.setItem('crm_me',%s);localStorage.setItem('crm_home_scope','me')}" % json.dumps(ADMIN))
    pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
    posts = []; pg.on('request', lambda r: posts.append(r.url) if r.method != 'GET' and '/api/' in r.url and '/api/auth/' not in r.url else None)
    def go_home():
        pg.click('a.nav-item[href="#homePanel"]'); pg.wait_for_function("document.querySelectorAll('#homeFun .fun-name').length>=3", timeout=30000); pg.wait_for_timeout(400)
    pg.goto(B + '/#homePanel'); pg.wait_for_timeout(800); go_home()
    vis_heads = lambda: pg.eval_on_selector_all('#homeFun .fun-board th', 'x=>x.filter(e=>e.offsetParent!==null).map(e=>e.textContent)')
    MORE = '#homeFunMore'

    print('1) Lille som standard:')
    check(vis_heads() == ['Plads', 'Navn', 'Booket %', 'Tilbage'], f'Top 3 med Booket % og Tilbage ({vis_heads()})')
    rows = pg.eval_on_selector_all('#homeFun .fun-board tbody tr', 'x=>x.map(r=>[...r.cells].filter(c=>c.offsetParent!==null).map(c=>c.textContent.trim()))')
    check([r[1] for r in rows] == ['Bo', 'Anna (dig)', 'Carl'] and rows[1][2] == '60 %' and rows[1][3] == '1' and rows[0][2] == '66,7 %', f'Rækkerne ({rows})')
    check(pg.get_attribute('#homeFun .fun-board tbody tr:nth-child(2)', 'class').startswith('me'), 'Egen række er markeret')
    tl = pg.inner_text('#homeFun .fun-teamline')
    check(tl == 'Teamet: 6 af 12 booket · 5 tilbage · 50 %', f'Teamets linje ({tl!r})')
    txt = pg.inner_text('#homeFun')
    check('kr.' not in txt and 'USD' not in txt and '$' not in txt and 'listepris' not in txt.lower(), 'Ingen beløb i konkurrencen')   # #256: beløb vises nu med USD
    check(pg.get_attribute(MORE, 'aria-expanded') == 'false' and pg.inner_text(MORE).replace('\n', ' ').strip() == 'Vis hele konkurrencen ▾' and not pg.is_visible('#homeFunExtra'),
          'Knappen Vis hele konkurrencen; resten er foldet sammen')

    print('2) Vis hele konkurrencen / Fold sammen:')
    pg.click(MORE)
    check(pg.get_attribute(MORE, 'aria-expanded') == 'true' and pg.is_visible('#homeFunExtra') and pg.evaluate("document.activeElement.id") == 'homeFunMore'
          and pg.inner_text(MORE).replace('\n', ' ').strip() == 'Fold sammen ▴', 'Foldet ud på siden; fokus bliver på knappen')
    check(vis_heads() == ['Plads', 'Navn', 'Booket %', 'Booket', 'Tilbage', 'Fravalgt', 'I alt'], f'Tabellen får Booket, Fravalgt og I alt ({vis_heads()})')
    ex = pg.inner_text('#homeFunExtra')
    check('Oprydningspokalen' in ex and 'Streak' in ex and 'Ugens highlights' in ex and 'Faktiske bookinger' in ex and '6 af 12 booket' in ex and 'kr.' not in ex and 'USD' not in ex,
          'Teamet, Oprydningspokalen, Streak, highlights og Faktiske bookinger – uden beløb')
    pg.keyboard.press('Enter')
    check(pg.get_attribute(MORE, 'aria-expanded') == 'false' and not pg.is_visible('#homeFunExtra'), 'Enter folder sammen igen')

    print('3) Navneklik – "Grundlaget for <navn>":')
    pg.click('#homeFun .fun-name[data-fun-owner="Anna"]'); pg.wait_for_selector('#funBasisDlg[open] .fun-dlg-sum', timeout=20000)
    check(pg.inner_text('#funBasisTitle') == 'Grundlaget for Anna' and pg.inner_text('#funBasisDlg .fun-dlg-sum') == '3 af 5 = 60 % booket · 1 tilbage · 1 fravalgt',
          f"Dialogen: samme tal som rækken ({pg.inner_text('#funBasisDlg .fun-dlg-sum')!r})")
    chips = pg.eval_on_selector_all('#funBasisDlg [data-fb-filter]', 'x=>x.map(e=>e.textContent+"|"+e.getAttribute("aria-pressed"))')
    check(chips == ['Alle 5|true', 'Booket 3|false', 'Tilbage 1|false', 'Fravalgt 1|false'], f'Filterknapperne viser hele grundlaget ({chips})')
    h3 = pg.eval_on_selector_all('#funBasisDlg h3', 'x=>x.map(e=>e.textContent)')
    check(h3 == ['Fornyelser · 5 linjer', 'Subscriptions · 0 aftaler'] and pg.locator('#funBasisDlg .fun-dlg-table tbody tr').count() == 5, f'To kilder adskilt ({h3})')
    stt = pg.eval_on_selector_all('#funBasisDlg .fun-dlg-table .crm-status', 'x=>x.map(e=>e.textContent)')
    check(sorted(stt) == sorted(['Booket'] * 3 + ['Fravalgt', 'Ikke behandlet']), f'Status står tydeligt ({stt})')
    pg.click('#funBasisDlg [data-fb-filter="declined"]')
    check(pg.locator('#funBasisDlg .fun-dlg-table tbody tr').count() == 1 and pg.get_attribute('#funBasisDlg [data-fb-filter="declined"]', 'aria-pressed') == 'true', 'Fravalgt: kun den fravalgte linje')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(300)
    check(not pg.evaluate("document.getElementById('funBasisDlg').open") and pg.evaluate("document.activeElement.dataset.funOwner") == 'Anna', 'Escape lukker; fokus tilbage på navnet')
    pg.focus('#homeFun .fun-name[data-fun-owner="Bo"]'); pg.keyboard.press('Enter'); pg.wait_for_selector('#funBasisDlg[open] .fun-dlg-sum', timeout=20000)
    check(pg.inner_text('#funBasisTitle') == 'Grundlaget for Bo' and pg.inner_text('#funBasisDlg .fun-dlg-sum').startswith('2 af 3 = 66,7 % booket'), 'Tastatur: Enter på Bo åbner Bos grundlag')
    pg.click('#funBasisDlg [data-fb-go="renewal"]'); pg.wait_for_timeout(2500)
    check(pg.evaluate('document.body.dataset.view') == 'renewal' and pg.input_value('#rnOwner') == 'Bo', 'Åbn i Fornyelsesoverblikket: afgrænset til Bo')
    check(not [u for u in posts if '/api/me/' not in u], f'Intet er gemt ved at kigge ({posts[:3]})')
    go_home()

    print('4) 375 px:')
    pg.set_viewport_size({'width': 375, 'height': 800}); pg.wait_for_timeout(600)
    check(pg.evaluate('document.documentElement.scrollWidth<=window.innerWidth+1'), 'Ingen vandret rulning')
    hs = pg.evaluate("[...document.querySelectorAll('#homeFun .fun-name'),document.getElementById('homeFunMore')].map(e=>Math.round(e.getBoundingClientRect().height))")
    check(min(hs) >= 44, f'Navne og knap mindst 44 px ({hs})')
    pg.click('#homeFun .fun-name[data-fun-owner="Carl"]'); pg.wait_for_selector('#funBasisDlg[open] .fun-dlg-sum', timeout=20000)
    w = pg.evaluate("(()=>{const r=document.getElementById('funBasisDlg').getBoundingClientRect();return [Math.round(r.width),innerWidth]})()")
    check(w[0] >= w[1] - 2 and pg.evaluate("getComputedStyle(document.querySelector('#funBasisDlg .fun-dlg-table thead')).display") == 'none', f'Dialogen fylder skærmen; linjerne som kort ({w})')
    pg.keyboard.press('Escape')
    check(not errs, f'Ingen JavaScript-fejl ({errs[:2]})')
    br.close()

print()
print('FEJL:' if fails else 'Alle tests bestået.', *fails, sep='\n  ')
sys.exit(1 if fails else 0)
