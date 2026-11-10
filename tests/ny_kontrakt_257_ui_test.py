"""#257 del 1, PR B: Booket (Cisco) på ny kontrakt i Fornyelsesoverblikket – brugerfladen (designspec del 1 afsnit 1–3 og 6,
godkendt af ejeren 09-11-2026). Hjælpeteksten "Ny kontrakt · fornyet til …", SIGNED-rækken med kontraktnummeret og aria-label,
Fravalgt vinder med "på en ny kontrakt", samme kontrakt uden "Ny kontrakt", "↺ Tidligere" skjuler samme periode og er 12 px
grå 600, 375 px. Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE KONTRAKT UI A/S; Anna = administrator). Kør fra repo-roden: python tests/ny_kontrakt_257_ui_test.py"""
import crm_login
import sys, os, io, json, re, datetime, urllib.request, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
from playwright.sync_api import sync_playwright

B = 'http://127.0.0.1:8765'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
op = crm_login.opener()
TOKEN = re.search(r"const T='([^']+)'", op.open(B + '/').read().decode()).group(1)
def call(method, path, data=None, profile='Anna', raw=None, headers=None):
    h = {'X-CRM-Token': TOKEN, **(headers or {})}
    if profile: h['X-CRM-Profile'] = urllib.parse.quote(profile)
    body = raw if raw is not None else (json.dumps(data).encode() if data is not None else None)
    req = urllib.request.Request(B + path, data=body, headers=h, method=method)
    try:
        with op.open(req, timeout=300) as r: return r.status, json.loads(r.read())
    except urllib.error.HTTPError as e: return e.code, json.loads(e.read() or b'{}')
api = lambda **a: call('GET', '/api/renewal?' + urllib.parse.urlencode(a))[1]
if api(view='all').get('total'):
    sys.exit('Testen kræver en tom database (start serveren i en mappe uden renewals.db).')
T = datetime.date.today()
D = datetime.timedelta
DK = lambda d: d.strftime('%d-%m-%Y')
F = lambda d: d.strftime('%d-%b-%Y')
INST = lambda n: str(2579000 + n)
END = {n: T + D(40 + n) for n in range(1, 4)}
NEXT = {n: END[n] + D(365) for n in END}
NAME = 'TESTKUNDE KONTRAKT UI A/S'
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]


def row(n, **kw):
    d = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9257%04d' % n, 'Status': 'ACTIVE', 'End Date': F(END[n]),
         'Start Date': F(END[n] - D(364)), 'PAK/Serial Number': 'FOCK%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300',
         'Service Level/Offer Type': 'SNT', 'End Customer ID': '2579', 'End Customer Name': NAME, 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
    d.update(kw)
    return d


def ccwr(rows, name):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, r in enumerate(rows):
        ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
    wb.close()
    st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), headers={'X-Filename': name})
    st2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': name, 'force_category': 'service'})
    return st == st2 == 200


NEWK = lambda n: '9258%04d' % n
signed = lambda n, k: row(n, Status='SIGNED', **{'Start Date': F(END[n] + D(1)), 'End Date': F(NEXT[n]), 'Subscription ID/Contract Number': k})

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps['Anna'], 'teams': ['renewal'], 'is_admin': True})
ok = ccwr([row(1), row(2), row(3), signed(1, NEWK(1)), signed(2, NEWK(2)), signed(3, '9257%04d' % 3)], 'svc.xlsx')
rid = {r['instance']: r['rid'] for r in api(view='all', q=NAME)['rows']}
st, _ = call('POST', '/api/renewal/edit', {'rids': [rid[INST(2)]], 'field': 'customer_status', 'value': 'Kunden har fravalgt', 'build': api(view='all')['build']})
by = {r['instance']: r for r in api(view='all', q=NAME)['rows']}
check(ok and st == 200 and by[INST(1)].get('cisco_booked') and by[INST(2)].get('cisco_conflict') and len(by) == 3
      and (by[INST(1)].get('cisco_signed') or {}).get('contract') == NEWK(1) and (by[INST(3)].get('cisco_signed') or {}).get('contract') == '',
      'L1 Booket (Cisco) på ny kontrakt, L2 Fravalgt med Cisco-konflikt, L3 samme kontrakt (#204) – tre linjer')

with sync_playwright() as p:
    br = p.chromium.launch()
    def browser(width=1600):
        ctx = crm_login.browser_context(br, viewport={'width': width, 'height': 900})
        ctx.add_init_script("if(!sessionStorage.getItem('crm257')){localStorage.setItem('crm_show_collection_modules','1');localStorage.setItem('crm.renewal.tab',JSON.stringify('team'));localStorage.setItem('crm_me','Anna');sessionStorage.setItem('crm257','1')}")
        pg = ctx.new_page(); pg.errs = []; pg.on('pageerror', lambda e: pg.errs.append(str(e)))
        pg.goto(B); pg.wait_for_timeout(1200)
        crm_login.nav(pg, '#renewalPanel')
        pg.wait_for_function("document.querySelectorAll('#rnTabs [data-tab=team]').length>0", timeout=30000)
        if pg.get_attribute('#rnTabs [aria-selected=true]', 'data-tab') != 'team': pg.click('#rnTabs [data-tab=team]')
        pg.wait_for_function("document.querySelectorAll('#rnRows tr[data-rid]').length>0", timeout=30000)
        pg.fill('#rnQ', NAME); pg.wait_for_timeout(1500)
        return ctx, pg
    ctx, pg = browser()
    tr = lambda n: f'#rnRows tr[data-rid="{rid[INST(n)]}"]'
    print('1) Booket (Cisco) på ny kontrakt:')
    s1 = pg.inner_text(tr(1) + ' td:nth-child(14)')
    check('Booket (Cisco)' in s1 and f'Ny kontrakt · fornyet til {DK(NEXT[1])} – ses i Ciscos eksport' in s1, f'Samme mærke + "Ny kontrakt ·" i hjælpeteksten ({s1!r})')
    check(pg.locator(tr(1) + ' td:nth-child(14) .crm-status.status--booked').count() == 1, 'Det grønne Booket-mærke (.status--booked)')
    nxt = pg.eval_on_selector(tr(1), "e=>{const t=e.nextElementSibling;return t?{cls:t.className,text:t.innerText,aria:t.getAttribute('aria-label'),"
                              "inputs:t.querySelectorAll('input,select,button,textarea,[tabindex]').length}:null}")
    want = f'Ny periode hos Cisco {DK(END[1] + D(1))} – {DK(NEXT[1])} · ny kontrakt {NEWK(1)} · SIGNED · tæller ikke for sig selv'
    check(nxt and 'rn-signed' in nxt['cls'] and want in nxt['text'], f'SIGNED-rækken med kontraktnummeret ({nxt and nxt["text"][:180]!r})')
    check(nxt and nxt['aria'] == f'Ciscos nye periode {DK(END[1] + D(1))} til {DK(NEXT[1])}, på ny kontrakt {NEWK(1)}, SIGNED, tæller ikke for sig selv, kan ikke rettes',
          f'aria-label ({nxt and nxt["aria"]!r})')
    check(nxt and nxt['inputs'] == 0, 'Ingen nye fokuspladser på SIGNED-rækken')
    print('2) Fravalgt vinder:')
    s2 = pg.inner_text(tr(2) + ' td:nth-child(14)')
    check('Fravalgt' in s2 and f'Cisco: fornyet til {DK(NEXT[2])}' in s2
          and 'Linjen er Fravalgt, men Cisco har en ny periode på en ny kontrakt. Tjek, om fravalget eller Ciscos ordre er forkert.' in s2,
          f'Orange mærke og teksten "på en ny kontrakt" ({s2!r})')
    print('3) Samme kontrakt (#204) er uændret:')
    s3 = pg.inner_text(tr(3) + ' td:nth-child(14)')
    t3 = pg.eval_on_selector(tr(3), 'e=>e.nextElementSibling.innerText')
    check(f'Fornyet til {DK(NEXT[3])}' in s3 and 'Ny kontrakt' not in s3 and 'ny kontrakt' not in t3, f'Ingen "Ny kontrakt" ({s3!r} / {t3[:120]!r})')
    print('4) "↺ Tidligere" for samme periode vises ikke (designspec afsnit 3):')
    res = pg.evaluate("""()=>{const l=[{period:'2026-12-01',status:'Afventer kunden',comment:'',source:'program'}];
      const far=[{period:'2025-12-01',status:'Booket',comment:'',source:'program'}];
      const el=document.createElement('div');el.innerHTML=prevTag(far,'2026-12-05');document.body.appendChild(el);
      const cs0=getComputedStyle(el.querySelector('.prev-tag')),cs={fontSize:cs0.fontSize,color:cs0.color};
      const tok=getComputedStyle(document.documentElement).getPropertyValue('--color-grey-600').trim();
      const probe=document.createElement('span');probe.style.color=tok;document.body.appendChild(probe);
      const want=getComputedStyle(probe).color;el.remove();probe.remove();
      return {same:prevTag(l,'2026-12-05'),mixed:prevTag(l.concat(far),'2026-12-05'),far:prevTag(far,'2026-12-05'),fs:cs.fontSize,color:cs.color,want}}""")
    check(res['same'] == '' and '01-12-2025' in res['mixed'] and '01-12-2026' not in res['mixed'] and '01-12-2025' in res['far'],
          f'Posten for samme fornyelse springes over – også i værktøjstippet; ældre perioder vises ({res["mixed"][:120]!r})')
    check(res['fs'] == '12px' and res['color'] == res['want'], f'"↺ Tidligere" er 12 px i grå 600 ({res["fs"]}, {res["color"]} / {res["want"]})')
    check(not pg.errs, f'Ingen JavaScript-fejl ({pg.errs[:2]})')
    ctx.close()
    print('5) 375 px:')
    ctx, pg = browser(375)
    sw = pg.evaluate('document.documentElement.scrollWidth')
    check(sw <= 376, f'Siden ruller ikke vandret ({sw})')
    fs = pg.eval_on_selector_all('#rnRows tr.rn-signed td, .rn-cisco-help', 'x=>Math.min(...x.map(e=>parseFloat(getComputedStyle(e).fontSize)))')
    check(pg.locator('#rnRows tr.rn-signed').count() == 3 and fs >= 12, f'SIGNED-rækkerne vises, tekster mindst 12 px ({fs})')
    check(not pg.errs, f'Ingen JavaScript-fejl ({pg.errs[:2]})')
    ctx.close(); br.close()

print()
print('FEJL: ' + str(len(fails)) if fails else 'Alle kontroller bestået')
sys.exit(1 if fails else 0)
