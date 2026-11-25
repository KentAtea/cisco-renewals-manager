"""#333 PR C (v1.64.0): øvrige sider med de fælles byggeklodser (hovedbeskrivelsen på #333 er specifikationen; ejerens
beslutning 25-11-2026 om kasserne på Opret tilbud). Kun udseende – samme værdier, kolonner, felter og knapper.
Kontrollerer:
 1) Fornyelsesoverblik: titel, faner og Dine opgaver i den mørke top (opgavekort med 8 % hvid flade, farvet venstrestreg efter
    mærkets statusfarve og hvide tal), perioden under toppen, filtrene i en teal kasse til venstre og listen i en blå kasse til
    højre; samme linjer og kolonner som serveren; tom liste med tæller 0.
 2) Subscriptions: titel og faner i toppen, filtre i fuld bredde (teal), aftalerne i en blå kasse; en testaftale foldes ud med
    grøn venstrekant og de samme licenslinjer.
 3) Opret tilbud: TESTVERSION øverst (gul), top med trinvisning 1–2–3 (trin 1 aktivt), kasserne teal · teal · orange · grøn,
    alle felter og knapper findes præcis én gang; Valuta og kurs har kursfelterne; EA-udgaven viser EA-trinnene;
    Servicelinjer og Gemte tilbud har trin 2 og 3 aktivt.
 4) Øvrige sider: Indstillinger, Kundekartotek og Gentegningskladder har overskriften i en mørk top.
 4b) Udskrift: tekst i top, kassehoveder og overskriftsbånd er mørk (≥ 4,5:1 mod hvidt) og uden mørk baggrund.
 5) Kontrast (hvid/grå 200 på grå 800 ≥ 4,5:1), tekst ≥ 12 px, 375 px uden vandret rulning, ingen JavaScript-fejl.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE … A/S; Anna = administrator). Kør fra repo-roden: python tests/stil_333_c_ui_test.py"""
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
def call(method, path, data=None, profile='', raw=None, headers=None):
    h = {'X-CRM-Token': TOKEN, **(headers or {})}
    if profile: h['X-CRM-Profile'] = urllib.parse.quote(profile)
    body = raw if raw is not None else (json.dumps(data).encode() if data is not None else None)
    req = urllib.request.Request(B + path, data=body, headers=h, method=method)
    try:
        with op.open(req, timeout=300) as r: return r.status, json.loads(r.read())
    except urllib.error.HTTPError as e: return e.code, json.loads(e.read() or b'{}')
ADMIN = 'Anna'
T = datetime.date.today()
rgb = lambda s: [round(float(v)) for v in re.findall(r'[\d.]+', s)[:3]]

def lum(c):
    v = [x / 255 for x in c]
    v = [x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4 for x in v]
    return 0.2126 * v[0] + 0.7152 * v[1] + 0.0722 * v[2]

def ratio(a, b):
    h, l = sorted((lum(a), lum(b)), reverse=True)
    return (h + .05) / (l + .05)

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal', 'ea'], 'is_admin': True}, ADMIN)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def svc(n):
    return {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '8%07d' % n, 'Status': 'ACTIVE',
            'End Date': (T + datetime.timedelta(days=20 + n)).strftime('%d-%b-%Y'), 'PAK/Serial Number': 'FOCC%04d' % n, 'Instance Number': str(833300 + n),
            'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '3330', 'End Customer Name': 'TESTKUNDE STIL C A/S',
            'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(range(1, 4)): ws.write_row(5 + i, 0, [svc(n).get(h, '') for h in HDR])
wb.close()
st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
st2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'}, ADMIN)
SH = ['End Customer', 'Offer Name', 'Subscription ID', 'Service Agent', 'Status', 'Notice', 'Subscription ID', 'Status',
      'Start Date', 'End Date', 'Renewal Date', 'Currency', 'Monthly Charge', 'Purchase Order Number', 'Auto Renewal Term']
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Subscription Details-Header'); ws.write_row(0, 0, SH)
for n, (sid, cust) in enumerate([('SubC333001', 'TESTKUNDE STIL C A/S'), ('SubC333002', 'TESTKUNDE STIL D A/S')], 1):
    rn = (T + datetime.timedelta(days=60 + n)).strftime('%d-%m-%Y')
    ws.write_row(n, 0, [cust, 'E3-N-AIR', sid, 'Anna', '', 'Testaftale', sid, 'ACTIVE', '', rn, rn, 'USD', '250', 'PO-' + sid[-3:], '12'])
wb.close()
st3, imp = call('POST', '/api/subscriptions/import', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'ark.xlsx'})
check(st == 200 and st2 == 200 and st3 == 200, f'Tre servicelinjer og to aftaler indlæst ({st}/{st2}/{st3})')
api_rn = call('GET', '/api/renewal?' + urllib.parse.urlencode({'view': 'all', 'q': 'TESTKUNDE STIL C'}), profile=ADMIN)[1]
api_subs = call('GET', '/api/subscriptions?window=all&show_inactive=1&show_declined=1', profile=ADMIN)[1]

TOP_JS = """(sel)=>{const t=document.querySelector(sel);if(!t)return null;const s=getComputedStyle(t),h=t.querySelector('h2');
 return {bg:s.backgroundColor,h2:h?getComputedStyle(h).color:'',h2txt:h?h.textContent.trim():''}}"""
BOX_JS = """(sel)=>{const b=document.querySelector(sel);if(!b)return null;const h=b.querySelector(':scope>.crm-box-head'),r=b.getBoundingClientRect();
 return {tone:b.dataset.tone,head:!!h,hbg:h?getComputedStyle(h).backgroundColor:'',stripe:h?getComputedStyle(h).borderBottomColor:'',
  ico:!!(h&&h.querySelector('.crm-box-ico[aria-hidden=true] use')),title:h?(h.querySelector('h3')||{}).textContent:'',l:r.left,r:r.right,t:r.top,w:r.width}}"""

with sync_playwright() as p:
    br = p.chromium.launch(); errs = []
    ctx = crm_login.browser_context(br, viewport={'width': 1400, 'height': 1000})
    pg = ctx.new_page(); pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.goto(B + '/#homePanel'); pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(ADMIN)})"); pg.reload(); pg.wait_for_timeout(1500)
    tok = lambda n: pg.evaluate(f"(()=>{{const h=getComputedStyle(document.documentElement).getPropertyValue('{n}').trim().replace('#','');return [0,2,4].map(i=>parseInt(h.slice(i,i+2),16))}})()")
    G800 = tok('--color-grey-800')
    def go(href, qkind=None):
        sel = f'.sidebar a.nav-item[href="{href}"]' + (f'[data-qkind={qkind}]' if qkind else '')
        if pg.viewport_size['width'] < 768: pg.click('#crmMenuBtn'); pg.wait_for_timeout(300)
        pg.click(sel); pg.wait_for_timeout(1800)

    print('1) Fornyelsesoverblik')
    go('#renewalPanel')
    pg.click('#rnTabs [data-tab=all]'); pg.wait_for_timeout(1500)
    x = pg.evaluate(TOP_JS, '#rnTop')
    check(x and rgb(x['bg']) == G800 and x['h2txt'] == 'Fornyelsesoverblik' and rgb(x['h2']) == [255, 255, 255], f'Titlen står hvid i den mørke top ({x})')
    inside = pg.evaluate("['#rnTabs','#rnCards','#rnTaskWrap'].map(s=>!!document.querySelector('#rnTop '+s))")
    period = pg.evaluate("(()=>{const t=document.querySelector('#rnTop'),p=document.querySelector('#rnPeriodWrap');return [!t.contains(p),t.compareDocumentPosition(p)&Node.DOCUMENT_POSITION_FOLLOWING?true:false]})()")
    check(inside == [True, True, True] and period == [True, True], f'Faner og Dine opgaver i toppen, perioden under toppen ({inside}, {period})')
    cards = pg.evaluate("""[...document.querySelectorAll('#rnCards .crm-card')].map(c=>{const s=getComputedStyle(c),tg=c.querySelector('.crm-tag');
      return {bg:s.backgroundColor,bl:s.borderLeftWidth,blc:s.borderLeftColor,n:getComputedStyle(c.querySelector('.crm-card-n')).color,tag:tg?tg.className:''}})""")
    a8 = [float(re.findall(r'[\d.]+', c['bg'])[-1]) for c in cards]
    risk = [c for c in cards if 'status--risk' in c['tag']]
    check(cards and all(abs(a - .08) < .011 for a in a8) and all(c['bl'] == '4px' and rgb(c['n']) == [255, 255, 255] for c in cards),
          f'Opgavekortene: 8 % hvid flade, venstrestreg og hvide tal ({len(cards)} kort)')
    check(risk and all(rgb(c['blc']) == tok('--color-orange-500') for c in risk), 'Venstrestregen følger mærkets statusfarve (Haster = orange)')
    fb, lb = pg.evaluate(BOX_JS, '#rnFilters'), pg.evaluate(BOX_JS, '#rnMain')
    check(fb and fb['tone'] == 'teal' and fb['ico'] and rgb(fb['hbg']) == G800 and rgb(fb['stripe']) == tok('--color-teal-500'), f'Filtrene i en teal kasse med mørkt hoved og ikon ({fb})')
    check(lb and lb['tone'] == 'blue' and lb['ico'] and rgb(lb['stripe']) == tok('--color-blue-500') and lb['l'] > fb['r'] - 1, 'Listen i en blå kasse til højre for filtrene')
    rows = pg.locator('#rnTable tbody tr[data-rid]').count()
    heads = pg.eval_on_selector_all('#rnTable thead th', "x=>x.filter(e=>getComputedStyle(e).display!=='none').map(e=>e.textContent.replace('▾','').trim())")
    check(rows == api_rn.get('total') == 3 and heads[1:4] == ['Kunde', 'Koncern', 'Debitor'], f'Samme linjer og kolonner som før ({rows}/{api_rn.get("total")}, {heads[1:6]})')
    nl = pg.evaluate("(()=>{const r=document.querySelector('#rnFilters .crm-box-head #rnReset');return r?[getComputedStyle(r).color,getComputedStyle(r).boxShadow]:null})()")
    check(nl and rgb(nl[0]) == [255, 255, 255] and nl[1] == 'none', f'"Nulstil" står hvid uden knapkant i filterhovedet ({nl})')
    pg.click('#rnTabs [data-tab=me]'); pg.wait_for_timeout(1500)
    me0 = pg.evaluate("[document.querySelector('#rnTabs [data-tab=me] .crm-count')?.textContent,document.querySelectorAll('#rnTable tbody tr[data-rid]').length]")
    check(me0 == ['0', 0], f'Tom liste (Min arbejdsliste) viser stadig tælleren 0 ({me0})')
    pg.screenshot(path='shots/stil_333_c_fornyelser.png')

    print('2) Subscriptions')
    go('#subPanel')
    if pg.get_attribute('#subTabs [aria-selected=true]', 'data-tab') != 'team': pg.click('#subTabs [data-tab=team]'); pg.wait_for_timeout(1200)
    x = pg.evaluate(TOP_JS, '#subTop')
    check(x and rgb(x['bg']) == G800 and x['h2txt'] == 'Subscriptions' and pg.evaluate("!!document.querySelector('#subTop #subTabs')"), 'Titel og faner i den mørke top')
    fs, ls = pg.evaluate(BOX_JS, '#subFilters'), pg.evaluate(BOX_JS, '#subListBox')
    check(fs and fs['tone'] == 'teal' and fs['ico'] and ls and ls['tone'] == 'blue' and abs(fs['w'] - ls['w']) < 2 and ls['t'] > fs['t'],
          f"Filtrene i fuld bredde (teal) over aftalerne (blå) ({fs and round(fs['w'])}/{ls and round(ls['w'])})")
    srows = pg.locator('#subRows tr[data-sid]').count()
    check(srows == len([r for r in api_subs.get('rows', []) if r['sub_id'].startswith('SubC333')]) == 2, f'Samme aftaler som serveren ({srows})')
    pg.click('#subRows [data-open="SubC333001"]'); pg.wait_for_timeout(800)
    gx = pg.evaluate("(()=>{const d=document.querySelector('.sub-xdetail');if(!d)return null;const s=getComputedStyle(d);return [s.borderLeftWidth,s.borderLeftColor]})()")
    check(gx and gx[0] == '4px' and rgb(gx[1]) == tok('--color-green-500'), f'Udfoldet aftale har grøn venstrekant ({gx})')
    pg.click('#subLinesBtn'); pg.wait_for_timeout(800)
    check('Ingen licenslinjer' in pg.inner_text('#subLinesBox'), 'Licenslinjerne vises som før (testaftalen har ingen)')
    pg.screenshot(path='shots/stil_333_c_subs.png')

    print('3) Opret tilbud, Servicelinjer og Gemte tilbud')
    go('#createPanel', 'renewal')
    tv = pg.evaluate("(()=>{const p=document.querySelector('#createPanel'),f=p.firstElementChild;return [f.classList.contains('crm-testver'),getComputedStyle(f).backgroundColor]})()")
    check(tv[0] and rgb(tv[1]) == tok('--status-pending-bg'), f'TESTVERSION øverst i gult ({tv})')
    x = pg.evaluate(TOP_JS, '#createTop')
    steps = pg.evaluate("[...document.querySelectorAll('#createTop .crm-steps li')].map(l=>[l.innerText.replace(/\\s+/g,' ').trim(),l.getAttribute('aria-current')])")
    check(x and rgb(x['bg']) == G800 and x['h2txt'] == 'Opret tilbud' and steps == [['1 Opret tilbud', 'step'], ['2 Servicelinjer', None], ['3 Gemte tilbud', None]],
          f'Top med trinvisning 1–2–3, trin 1 aktivt ({steps})')
    tones = pg.eval_on_selector_all('#createPanel .crm-box', 'x=>x.filter(b=>b.offsetParent).map(b=>[b.dataset.tone,(b.querySelector(".crm-box-head h3:not([hidden])")||{}).innerText])')
    check([t[0] for t in tones] == ['teal', 'teal', 'orange', 'green'], f'Kasserne teal · teal · orange · grøn ({tones})')
    ids = ['name', 'debtor_number', 'draft', 'owner', 'statusSelect', 'dg', 'fx', 'language', 'currency', 'currencyRate', 'fxdate', 'price_protection',
           'retryFx', 'unlock', 'fxManualBox', 'createQuote', 'dropzone', 'file', 'selectedFile', 'newQuoteExplicit']
    cnt = pg.evaluate("ids=>ids.map(i=>[i,document.querySelectorAll('#'+i).length,!!document.getElementById(i)?.closest('#createPanel')])", ids)
    check(all(c[1] == 1 and c[2] for c in cnt), f'Alle felter og knapper findes præcis én gang på siden ({[c for c in cnt if c[1] != 1 or not c[2]]})')
    fx = pg.evaluate("['fx','currency','currencyRate','fxdate','retryFx','unlock'].every(i=>document.getElementById(i).closest('.q-fxbox'))")
    cq = pg.evaluate("!!document.getElementById('createQuote').closest('.q-createbox')")
    check(fx and cq, 'Valuta og kurs har kursfelterne; 3 · Opret tilbud har knappen')
    pg.screenshot(path='shots/stil_333_c_opret.png', full_page=True)
    go('#createPanel', 'ea')
    ea = pg.evaluate("[...document.querySelectorAll('#createTop .crm-steps li')].map(l=>l.innerText.replace(/\\s+/g,' ').trim())")
    check(ea == ['1 Opret EA-tilbud', '2 EA-linjer', '3 Gemte EA-tilbud'], f'EA-udgaven viser EA-trinnene ({ea})')
    for href, k in (('#servicePanel', 2), ('#managePanel', 3)):
        go(href, 'renewal')
        cur = pg.evaluate(f"(()=>{{const l=[...document.querySelectorAll('{href} .crm-steps li')];return l.findIndex(x=>x.getAttribute('aria-current')==='step')+1}})()")
        top = pg.evaluate(TOP_JS, f'{href} .crm-top')
        check(cur == k and top and rgb(top['bg']) == G800, f'{href}: mørk top med trin {k} aktivt')

    print('4) Øvrige sider')
    for href in ('#settingsPanel', '#customerPanel', '#basketPanel'):
        go(href)
        h = pg.evaluate(f"(()=>{{const h=document.querySelector('{href}>h2');if(!h)return null;const s=getComputedStyle(h),n=h.nextElementSibling;return [s.backgroundColor,s.color,n&&n.classList.contains('crm-navsub')?getComputedStyle(n).color:'']}})()")
        ok = h and rgb(h[0]) == G800 and ratio(rgb(h[1]), G800) >= 4.5 and (not h[2] or ratio(rgb(h[2]), G800) >= 4.5)
        check(ok, f'{href}: overskriften (og undertitlen) i en mørk top med læsbar tekst ({h})')

    print('4b) Udskrift (review AFL-338-2): tekst i top og kassehoveder er mørk på hvidt papir')
    PRINT_JS = """()=>{const out=[];const roots=[...document.querySelectorAll('.panel .crm-top, .panel .crm-box-head, .panel:not(.crm-page)>h2:first-of-type, .panel:not(.crm-page)>h2:first-of-type+.crm-navsub')].filter(r=>r.getClientRects().length);
     for(const r of roots)for(const e of [r,...r.querySelectorAll('*')]){if(!e.getClientRects().length||getComputedStyle(e).visibility==='hidden')continue;
      if(![...e.childNodes].some(n=>n.nodeType===3&&n.textContent.trim()))continue;const s=getComputedStyle(e);
      out.push([e.tagName+(e.id?'#'+e.id:'')+'.'+String(e.className).split(' ')[0],s.color,s.backgroundColor])}return out}"""
    pg.emulate_media(media='print')
    bad = {}
    for href, q in (('#createPanel', 'renewal'), ('#renewalPanel', None), ('#subPanel', None), ('#settingsPanel', None), ('#homePanel', None)):
        pg.emulate_media(media='screen'); go(href, q); pg.emulate_media(media='print'); pg.wait_for_timeout(300)
        items = pg.evaluate(PRINT_JS)
        lowc = [i for i in items if ratio(rgb(i[1]), [255, 255, 255]) < 4.5]
        hasbg = [i for i in items if re.findall(r'[\d.]+', i[2]) and float(re.findall(r'[\d.]+', i[2])[-1] if 'rgba' in i[2] else 1) > 0 and rgb(i[2]) == G800]
        if lowc or hasbg or not items: bad[href] = (len(items), lowc[:3], hasbg[:3])
    check(not bad, f'Udskrift: al tekst i top, kassehoveder og overskriftsbånd har kontrast ≥ 4,5:1 mod hvidt og ingen mørk baggrund ({bad})')
    pg.emulate_media(media='screen'); go('#createPanel', 'renewal'); pg.emulate_media(media='print'); pg.wait_for_timeout(300)
    pg.pdf(path='shots/stil_333_c_opret_print.pdf')
    pg.screenshot(path='shots/stil_333_c_opret_print.png', full_page=True)
    pg.emulate_media(media='screen')

    print('5) Kontrast og 375 px')
    go('#renewalPanel')
    fsz = pg.evaluate("Math.min(...[...document.querySelectorAll('#rnTop *, #rnFilters .crm-box-head *, #rnMain .crm-box-head *')].filter(e=>e.offsetParent&&e.childNodes.length&&[...e.childNodes].some(n=>n.nodeType===3&&n.textContent.trim())).map(e=>parseFloat(getComputedStyle(e).fontSize)))")
    check(fsz >= 12, f'Tekst i top og kassehoveder mindst 12 px ({fsz})')
    pg.set_viewport_size({'width': 375, 'height': 800}); pg.wait_for_timeout(500)
    over = []
    for href, q in (('#renewalPanel', None), ('#subPanel', None), ('#createPanel', 'renewal'), ('#settingsPanel', None)):
        go(href, q)
        if pg.evaluate('document.documentElement.scrollWidth>document.documentElement.clientWidth+1'): over.append(href)
    check(not over, f'375 px: ingen vandret rulning på Fornyelsesoverblik, Subscriptions, Opret tilbud og Indstillinger ({over})')
    pg.screenshot(path='shots/stil_333_c_375.png')
    check(not errs, f'Ingen JavaScript-fejl ({errs[:3]})')
    br.close()

print()
if fails: print(f'{len(fails)} FEJL'); sys.exit(1)
print('Alle kontroller bestået.')
