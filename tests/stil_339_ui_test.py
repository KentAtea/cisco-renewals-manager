"""#339 (v1.64.1): Min uge efter designet i #333 (krav 1–6 på #339; ejerens beslutning 25-11-2026: "Dine opgaver" står fast i den
mørke top og kan kun skjules/vises under "Tilpas siden"). Kun udseende – tallene skal være de samme som serverens.

Genstarter selv programmet med en simuleret dato (CRM_TEST_TODAY=2026-12-12, kun til test, så Jul er aktiv) og stopper det til sidst.
Kontrollerer:
 1) Krav 1: Dine opgaver, Kommende udløb og fodnoten står inde i den mørke top (blå 700 ved jul); opgavekortene har 8 % hvid flade,
    lys kant på 1 px, farvet mærke, 4 px venstrestreg i mærkets farve og hvide tal; et kort med 0 viser et hvidt 0 (Mine tal).
 2) Krav 2: grå sidebaggrund under toppen (≈ #ECEFF1); de hvide kasser kan skelnes fra den.
 3) Krav 3: alle kasser har hovedet 1+3 (grå 800, hvid titel, ikon 32×32 med 8 px hjørner i kassens farve, 4 px farvestreg), hvid
    kasse med 1 px kant, skygge og 8 px hjørner; farven pr. kasse som i issuet; valgt skifteknap i hovedet er hvid.
 4) Krav 4: vandrette søjler 28–30 px med runde hjørner, 2 px mellem farvefelterne og lyst spor i hele bredden; prognosen har total
    over søjlen og lys markering af den nuværende måned med »nu« under.
 5) Krav 5: sne kun på opgavekortene i toppen, nissen over kort 2, ingen sne i de hvide kasser; "Skjul pynt for mig" fjerner pynten.
 6) Krav 6: Status i kvartalet – tallet i kortets farve (grøn, teal, rød, gul), Mangler booking gul; farvet prik på hver chip.
 7) Tilpas siden: "Skjul Dine opgaver"/"Vis Dine opgaver" i toppen; gemmes pr. profil; kortet kan ikke flyttes mellem kasserne.
 8) EA – Min side viser ikke Dine opgaver; 375 px uden vandret rulning; uden tema er toppen grå 800 uden sne; ingen JavaScript-fejl.
 Samme tal som serveren (/api/home) i opgavekortene og chips.
Kun opdigtede data (TESTKUNDE … A/S; Anna = administrator, Bo = medarbejder, Carl = EA). Kør fra repo-roden med en tom database:
python tests/stil_339_ui_test.py"""
import datetime
import io
import os
import re
import subprocess
import sys
import time
sys.path.insert(0, os.path.abspath('tests'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import crm_login as L   # noqa: E402
import openpyxl   # noqa: E402
import xlsxwriter   # noqa: E402
from playwright.sync_api import sync_playwright   # noqa: E402

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
TODAY = '2026-12-12'
os.makedirs('shots', exist_ok=True)
HEX = {'blue-700': '053D6A', 'grey-800': '1F2325', 'grey-50': 'EDEEEE', 'green-500': '008A00', 'teal-500': '097288', 'orange-500': 'EC7A2E',
       'blue-500': '0965B1', 'yellow-500': 'F6BD18', 'red-500': 'D62429', 'green-600': '006E00', 'teal-600': '075B6D', 'red-600': 'AB1D21',
       'yellow-700': '94710E', 'teal-400': '3A8EA0', 'white': 'FFFFFF'}
C = {k: [int(v[i:i + 2], 16) for i in (0, 2, 4)] for k, v in HEX.items()}
# krav 3: farve pr. kasse
TONES = {'progress': 'green', 'noowner': 'red', 'missing': 'teal', 'topcust': 'teal', 'pricerise': 'red', 'act_r': 'orange', 'act_s': 'orange',
         'quotes': 'teal', 'forecast': 'blue', 'targets': 'blue', 'fun': 'yellow'}


def lum(c):
    v = [x / 255 for x in c]
    v = [x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4 for x in v]
    return 0.2126 * v[0] + 0.7152 * v[1] + 0.0722 * v[2]


def ratio(a, b):
    h, l = sorted((lum(a), lum(b)), reverse=True)
    return (h + .05) / (l + .05)


def rgb(s):
    v = [float(x) for x in re.findall(r'[\d.]+', s)[:3]]
    return [round(x * 255) for x in v] if s.startswith('color(srgb') else [int(x) for x in v]


def alpha(s):
    v = re.findall(r'[\d.]+', s)
    return float(v[3]) if len(v) > 3 else 1.0


print(f'0) Genstart med simuleret dato {TODAY} og opdigtede data')
subprocess.run([sys.executable, 'tests/stop_server.py'], check=False)
srv = subprocess.Popen([sys.executable, 'app.py'], env=dict(os.environ, CRM_TEST_TODAY=TODAY), stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
L.reset()
for _ in range(120):
    try:
        L.token(refresh=True); break
    except Exception:
        time.sleep(0.5)
L.admin_sid()
if L.call('GET', '/api/renewal?view=all')[1].get('total'):
    sys.exit('Testen kræver en tom database (start i en mappe uden renewals.db).')
T = datetime.date.fromisoformat(TODAY)
D = lambda n: T + datetime.timedelta(days=n)
emps = {e['display_name']: e['id'] for e in L.call('GET', '/api/employees')[1]['employees']}
s0, _ = L.call('POST', '/api/users/access', {'id': emps['Anna'], 'teams': ['renewal', 'subs'], 'is_admin': True})
s1, _ = L.call('POST', '/api/users/access', {'id': emps['Bo'], 'teams': ['renewal'], 'is_admin': False, 'perms': {'home': 'view', 'renewal': 'edit'}})
s2, _ = L.call('POST', '/api/users/access', {'id': emps['Carl'], 'teams': ['ea'], 'is_admin': False, 'reset': True})
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
CUST = ['ALFA', 'BETA', 'GAMMA', 'DELTA', 'EPSILON', 'ZETA']
DAYS = [-20, -5, 3, 12, 25, 33, 41, 55, 70, 85, 110, 140, 170, 200]
rows = [{'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '83390%02d' % i, 'Status': 'ACTIVE', 'End Date': D(d).strftime('%d-%b-%Y'),
         'Start Date': D(d - 364).strftime('%d-%b-%Y'), 'PAK/Serial Number': 'FMU%04d' % i, 'Instance Number': str(8339000 + i),
         'Service SKU': 'CON-MU-%s' % 'ABC'[i % 3], 'Service Level/Offer Type': 'SNT', 'End Customer ID': str(83390 + i % 6),
         'End Customer Name': 'TESTKUNDE %s 339 A/S' % CUST[i % 6], 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': str(1 + i % 4)}
        for i, d in enumerate(DAYS)]
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, r in enumerate(rows):
    ws.write_row(5 + i, 0, [str(r.get(h, '')) for h in HDR])
wb.close()
s3, pv, _, _ = L.raw('POST', '/api/ccwr/preview', sid=L.admin_sid(), body=b.getvalue(), headers={'X-Filename': 'svc.xlsx'})
s4, _ = L.call('POST', '/api/ccwr/confirm', {'token': (pv or {}).get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'})
SH = ['End Customer', 'Offer Name', 'Subscription ID', 'Service Agent', 'Status', 'Notice', 'Subscription ID', 'Status', 'Start Date', 'End Date',
      'Renewal Date', 'Currency', 'Monthly Charge', 'Purchase Order Number', 'Auto Renewal Term']
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Subscription Details-Header'); ws.write_row(0, 0, SH)
for n, d in enumerate([10, 45], 1):
    sid = 'SubMU33900%d' % n; rn = D(d).strftime('%d-%m-%Y')
    ws.write_row(n, 0, ['TESTKUNDE %s 339 A/S' % CUST[n], 'E3-N-AIR', sid, 'Anna', '', 'Testaftale', sid, 'ACTIVE', '', rn, rn, 'USD', '250', 'PO-%d' % n, '12'])
wb.close()
s5, _, _, _ = L.raw('POST', '/api/subscriptions/import', sid=L.admin_sid(), body=b.getvalue(), headers={'X-Filename': 'ark.xlsx'})
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True})
wb.add_worksheet('Products').write_row(0, 0, ['Product SKU'])
ws = wb.add_worksheet('Services'); ws.write_row(0, 0, ['Published']); ws.write_row(1, 0, ['Service SKU', 'EMEA Current GPL', 'EMEA Future GPL', 'Prisstigning i %'])
for i, (sku, a, c) in enumerate([('CON-MU-A', 100, 125), ('CON-MU-B', 1000, 1100), ('CON-MU-C', 10, 12)]):
    ws.write_row(2 + i, 0, [sku, a, c, ''])
wb.close(); PF = b.getvalue(); EFF = D(23).strftime('%d-%m-%Y')
s6, pr, _, _ = L.raw('POST', '/api/prisliste/kontrol', sid=L.admin_sid(), body=PF, headers={'X-Price-Effective': EFF})
s7, _, _, _ = L.raw('POST', '/api/prisliste/gem', sid=L.admin_sid(), body=PF, headers={'X-Price-Effective': EFF, 'X-Price-Check': (pr or {}).get('token', '')})
check((s0, s1, s2, s3, s4, s5, s6, s7) == (200,) * 8, f'Brugere, 14 servicelinjer, 2 aftaler og en prisliste indlæst ({s0},{s1},{s2},{s3},{s4},{s5},{s6},{s7})')
# review AFL-340-2 (P2 3): én linje i 31–90 dage får en I gang-status, så søjlen har to felter med skæve værdier (4 + 1)
st8, rn = L.call('GET', '/api/renewal?view=all&limit=100')
mid = [r for r in rn.get('rows', []) if str(r.get('customer', '')).startswith('TESTKUNDE') and D(31).isoformat() <= str(r.get('end_iso') or r.get('end') or '') <= D(90).isoformat()]
s9, _ = L.call('POST', '/api/renewal/edit', {'rids': [mid[0]['rid']] if mid else [], 'field': 'customer_status', 'value': 'Afventer kunden', 'build': rn.get('build')})
check(st8 == 200 and mid and s9 == 200, f'Én linje i 31–90 dage har fået en I gang-status ({st8}, {len(mid)}, {s9})')
st, H = L.call('GET', '/api/home')
K = H.get('kpi') or {}

TOP_JS = """()=>{const t=document.querySelector('#crmHomeTop'),k=document.querySelector('#homeTasks');
 return {bg:getComputedStyle(t).backgroundColor,inTop:['#homeTasks','#homeKpis','#homeChips','#homeKpiNote'].map(s=>!!t.querySelector(s)),
  vis:!!k&&k.offsetParent!==null,layout:!!document.querySelector('#homeLayout #homeTasks'),
  panel:getComputedStyle(document.querySelector('#homePanel')).backgroundColor,
  cards:[...document.querySelectorAll('#homeKpis .crm-card')].map(c=>{const s=getComputedStyle(c),n=c.querySelector('.crm-card-n'),g=c.querySelector('.crm-tag');
   return {bg:s.backgroundColor,bt:s.borderTopWidth,btc:s.borderTopColor,bl:s.borderLeftWidth,blc:s.borderLeftColor,n:n.textContent,nc:getComputedStyle(n).color,
    tag:g?g.className:'',tagbg:g?getComputedStyle(g).backgroundColor:''}}),
  chips:[...document.querySelectorAll('#homeChips .crm-chip')].map(c=>[c.dataset.go,c.querySelector('.crm-count').textContent,getComputedStyle(c,'::before').backgroundColor,getComputedStyle(c,'::before').width,getComputedStyle(c).color]),
  note:document.querySelector('#homeKpiNote').textContent,noteC:getComputedStyle(document.querySelector('#homeKpiNote')).color,
  scroll:document.documentElement.scrollWidth>document.documentElement.clientWidth+1}}"""

BOX_JS = """()=>[...document.querySelectorAll('#homeLayout>[data-hcard]')].filter(c=>!c.hidden&&c.offsetParent&&c.classList.contains('home-card')).map(c=>{
 const s=getComputedStyle(c),h=c.querySelector('.s339-head'),hs=h?getComputedStyle(h):null,ico=h&&h.querySelector(':scope>.crm-box-ico'),is=ico?getComputedStyle(ico):null,t=h&&h.querySelector('h3');
 const pressed=h?[...h.querySelectorAll('button[aria-pressed="true"]')].map(b=>[getComputedStyle(b).backgroundColor,getComputedStyle(b).color]):[];
 const snow=getComputedStyle(c,'::before').content;
 return {k:c.dataset.hcard,tone:c.dataset.tone||'',bg:s.backgroundColor,bw:s.borderTopWidth,rad:s.borderTopLeftRadius,shadow:s.boxShadow,snow,
  head:!!h,hbg:hs&&hs.backgroundColor,hb:hs&&hs.borderBottomWidth,hbc:hs&&hs.borderBottomColor,htop:h?Math.round(h.getBoundingClientRect().top-c.getBoundingClientRect().top):null,
  tc:t?getComputedStyle(t).color:'',title:t?t.textContent.trim():'',ico:is?[ico.getBoundingClientRect().width,ico.getBoundingClientRect().height,is.borderTopLeftRadius,is.backgroundColor,ico.getAttribute('aria-hidden')]:null,
  hint:h?[...h.querySelectorAll('.hint,p')].map(e=>getComputedStyle(e).color):[],pressed}})"""

with sync_playwright() as p:
    br = p.chromium.launch()
    errs = []

    print('1) Krav 1–6 med Jul (Anna, Teamets tal, computer)')
    ctx = L.browser_context(br, 'Anna', viewport={'width': 1400, 'height': 1000})
    pg = ctx.new_page(); pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.goto(L.B + '/#homePanel'); pg.wait_for_selector('#tmBand', state='visible', timeout=10000); pg.wait_for_timeout(800)
    pg.click('#homeTabs [data-tab=team]'); pg.wait_for_function("!document.querySelector('#homeKpis').hasAttribute('aria-busy')", timeout=20000)
    pg.mouse.move(5, 990); pg.wait_for_timeout(1500)
    x = pg.evaluate(TOP_JS)
    check(rgb(x['bg']) == C['blue-700'], f"Toppen er blå 700 ved jul ({x['bg']})")
    check(x['inTop'] == [True] * 4 and x['vis'] and not x['layout'], f"Dine opgaver, Kommende udløb og fodnoten står inde i den mørke top ({x['inTop']})")
    cs = x['cards']
    check(len(cs) == 4 and all(abs(alpha(c['bg']) - .08) < .011 and rgb(c['bg']) == C['white'] for c in cs), f"Opgavekort med hvid 8 % flade ({[c['bg'] for c in cs]})")
    check(all(c['bt'] == '1px' and rgb(c['btc']) == C['white'] and .15 < alpha(c['btc']) < .4 for c in cs), f"Lys kant på 1 px ({[(c['bt'], c['btc']) for c in cs]})")
    tone_of = {'status--lost': 'red-500', 'status--risk': 'orange-500'}
    check(all(c['bl'] == '4px' for c in cs) and all(rgb(c['blc']) == C[v] for c in cs for k, v in tone_of.items() if k in c['tag']),
          f"4 px venstrestreg i mærkets farve (Kritisk rød, Haster orange) ({[(c['tag'][-14:], c['blc']) for c in cs]})")
    check(all(rgb(c['nc']) == C['white'] for c in cs) and all(c['tagbg'] and alpha(c['tagbg']) == 1 for c in cs), 'Hvide tal og farvede mærker')
    want = [str(K.get('overdue', {}).get('count')), str(K.get('d30', {}).get('count')), str(K.get('no_status', {}).get('count')), str((H.get('subscriptions') or {}).get('total'))]
    check([c['n'] for c in cs] == want, f"Samme tal som serveren ({[c['n'] for c in cs]} = {want})")
    ch = x['chips']
    check([c[1] for c in ch] == [str(K['d60']['count']), str(K['d90']['count'])], f"Chips med serverens tal ({[c[1] for c in ch]})")
    check([rgb(c[2]) for c in ch] == [C['yellow-500'], C['teal-400']] and all(c[3] == '8px' for c in ch) and all(rgb(c[4]) == C['white'] for c in ch),
          f"Krav 6: farvet prik på hver chip under Kommende udløb ({[c[2] for c in ch]})")
    check('Værdi' in x['note'] and ratio(rgb(x['noteC']), rgb(x['bg'])) >= 4.5, f"Fodnoten i toppen kan læses ({ratio(rgb(x['noteC']), rgb(x['bg'])):.1f}:1)")
    # krav 2
    check(rgb(x['panel']) == C['grey-50'] and sum(abs(a - b) for a, b in zip(rgb(x['panel']), [0xEC, 0xEF, 0xF1])) <= 8,
          f"Krav 2: grå baggrund under toppen ≈ #ECEFF1 ({x['panel']})")
    bx = pg.evaluate(BOX_JS)
    keys = [b['k'] for b in bx]
    check(set(TONES) <= set(keys), f'Alle kasser vises ({keys})')
    tc = {'green': 'green-500', 'red': 'red-500', 'teal': 'teal-500', 'orange': 'orange-500', 'blue': 'blue-500', 'yellow': 'yellow-500'}
    bad = [b['k'] for b in bx if b['k'] in TONES and not (b['tone'] == TONES[b['k']] and b['head'] and rgb(b['hbg']) == C['grey-800'] and b['hb'] == '4px'
           and rgb(b['hbc']) == C[tc[b['tone']]] and rgb(b['tc']) == C['white'] and b['ico'] and b['ico'][:3] == [32, 32, '8px']
           and rgb(b['ico'][3]) == C[tc[b['tone']]] and b['ico'][4] == 'true' and b['htop'] <= 1)]
    check(not bad, f"Krav 3: hoved 1+3 i kassens farve – grå 800, hvid titel, ikon 32×32 med 8 px hjørner, 4 px streg ({bad or 'alle'})")
    if bad: print('     ', [b for b in bx if b['k'] == bad[0]])
    bad = [b['k'] for b in bx if b['k'] in TONES and not (rgb(b['bg']) == C['white'] and b['bw'] == '1px' and b['rad'] == '8px' and b['shadow'] != 'none')]
    check(not bad, f"Hvid kasse med 1 px kant, skygge og 8 px hjørner ({bad or 'alle'})")
    hint = [r for b in bx for r in b['hint'] if ratio(rgb(r), C['grey-800']) < 4.5]
    check(not hint, f'Tekst i kassehovederne kan læses (≥ 4,5:1) ({hint})')
    fc = next(b for b in bx if b['k'] == 'forecast')
    check(fc['pressed'] and all(rgb(a) == C['white'] and rgb(c) == C['grey-800'] for a, c in fc['pressed']), f"Valgt skifteknap i hovedet er hvid ({fc['pressed']})")
    nm = {b['k']: b['title'] for b in bx}
    check(nm.get('topcust') == 'Teamets største åbne kunder' and nm.get('pricerise', '').startswith('Cisco-prisstigning'), 'Teamets største åbne kunder og Cisco-prisstigning har hovedet')
    # krav 4
    nb = pg.evaluate("""()=>[...document.querySelectorAll('#homeMiss .home-nbar-row,#homeTop .home-nbar-row')].filter(r=>r.offsetParent).map(r=>{const b=r.querySelector('.home-nbar'),
      tr=getComputedStyle(r,'::before'),bs=getComputedStyle(b),rr=r.getBoundingClientRect(),br=b.getBoundingClientRect(),l=r.querySelector('.home-nbar-l').getBoundingClientRect(),t=r.querySelector('.home-nbar-t').getBoundingClientRect();
      return {h:br.height,rad:bs.borderTopLeftRadius,gap:bs.columnGap,track:tr.backgroundColor,th:tr.height,tw:parseFloat(tr.width),full:t.left-l.right,bw:br.width,left:br.left-l.right}})""")
    check(nb and all(28 <= r['h'] <= 30 and r['rad'] == '6px' and r['gap'] == '2px' for r in nb), f"Krav 4: søjler 28–30 px, runde hjørner, 2 px mellemrum ({[(r['h'], r['rad'], r['gap']) for r in nb][:3]})")
    check(nb and all(rgb(r['track']) == C['grey-50'] and r['th'] == '28px' and r['tw'] >= r['bw'] - 1 and r['tw'] > r['full'] - 80 for r in nb),
          f"Lyst spor i hele bredden ({[(r['track'], round(r['tw']), round(r['full'])) for r in nb][:2]})")
    fcx = pg.evaluate("""()=>{const s=document.querySelector('#homeChart svg');const tots=[...s.querySelectorAll('text.tot')].map(t=>t.textContent);
      const now=s.querySelector('rect.now');const cur=[...s.querySelectorAll('text.cur')].map(t=>t.textContent);
      return {tots,now:!!now,nowFill:now?getComputedStyle(now).fill:'',cur,paths:s.querySelectorAll('path').length}}""")
    F = H.get('forecast') or []
    want_t = [str(f['booked'] + f['open'] + f['lost']) for f in F if f['booked'] + f['open'] + f['lost'] > 0]
    check(fcx['tots'] == want_t and fcx['paths'] > 0, f"Prognosen: afrundede toppe og total over hver søjle ({fcx['tots']} = {want_t})")
    check(fcx['now'] and rgb(fcx['nowFill']) == C['grey-50'] and 'nu' in fcx['cur'], f"Nuværende måned har lys markering og »nu« under ({fcx})")
    # krav 6
    pc = pg.evaluate("""()=>[...document.querySelectorAll('#homePCards .crm-card')].map(c=>{const s=getComputedStyle(c);return [c.dataset.tone,c.querySelector('.crm-card-t,.crm-card-h')&&c.textContent.trim().slice(0,40),
      getComputedStyle(c.querySelector('.crm-card-n')).color,s.borderTopColor,c.querySelector('.crm-card-bar>i')?getComputedStyle(c.querySelector('.crm-card-bar>i')).backgroundColor:'']})""")
    want_n = {'green': 'green-600', 'teal': 'teal-600', 'red': 'red-600', 'orange': 'yellow-700'}
    check(len(pc) == 4 and all(rgb(c[2]) == C[want_n[c[0]]] for c in pc), f"Krav 6: tallet følger kortets farve (grøn, teal, rød, gul) ({[(c[0], c[2]) for c in pc]})")
    mb = next((c for c in pc if 'Mangler booking' in (c[1] or '')), None)
    check(mb and rgb(mb[3]) == C['yellow-500'] and rgb(mb[2]) == C['yellow-700'] and (not mb[4] or rgb(mb[4]) == C['yellow-500']), f'Mangler booking: gult tal og gul kortfarve ({mb})')
    check(all(ratio(rgb(c[2]), C['white']) >= 3 for c in pc), 'Tallene (store tal) kan læses på hvidt (≥ 3:1)')
    # krav 5
    sn = pg.evaluate("""()=>({tasks:[...document.querySelectorAll('#homeKpis .crm-card')].map(c=>getComputedStyle(c,'::before').content),
      fig:(document.querySelector('#tmFigure')||{dataset:{}}).dataset.card||''})""")
    check(all(v not in ('none', 'normal', '') for v in sn['tasks']) and all(b['snow'] in ('none', 'normal', '') for b in bx), f"Krav 5: sne kun på opgavekortene – ingen sne i de hvide kasser ({sn['tasks']}, {[b['snow'] for b in bx][:3]})")
    check(sn['fig'] == 'task:2', f"Nissen står over opgavekort 2 ({sn['fig']})")
    pg.screenshot(path='shots/stil_339_minuge_jul.png', full_page=True)

    print('2) Tilpas siden: Dine opgaver kan skjules/vises – ikke flyttes')
    pg.click('#homeCustomize'); pg.wait_for_timeout(500)
    t = pg.evaluate("""()=>{const b=document.querySelector('#crmHlTasks');return {b:!!b,inTop:!!b&&!!b.closest('#crmHomeTop'),txt:b&&b.textContent,bar:!!document.querySelector('#homeTasks .crm-hc-bar')}}""")
    check(t['b'] and t['inTop'] and t['txt'] == 'Skjul Dine opgaver' and not t['bar'], f'Knappen "Skjul Dine opgaver" står i toppen, og kortet har intet flyttehåndtag ({t})')
    pg.click('#crmHlTasks'); pg.wait_for_timeout(300)
    t2 = pg.evaluate("[document.querySelector('#crmHlTasks').textContent,document.querySelector('#crmHlTasks').getAttribute('aria-pressed'),document.activeElement.id,document.querySelector('#homeTasks').hasAttribute('data-uhidden')]")
    check(t2 == ['Vis Dine opgaver', 'true', 'crmHlTasks', True], f'Skjult i kladden, fokus bliver på knappen ({t2})')
    # review AFL-340-2 (P2 1): opgavekort, chips og fodnote er inaktive under tilpasning; knappen virker med mus og tastatur
    ina = pg.evaluate("[...document.querySelectorAll('#homeTasks>:not(#crmHlTasks)')].map(e=>[e.id||e.className,e.inert])")
    check(ina and all(v for _, v in ina) and pg.evaluate("!document.querySelector('#crmHlTasks').inert&&!document.querySelector('#crmHlTasks').closest('[inert]')"),
          f'Under Tilpas siden er opgavekort, chips og fodnote inaktive – knappen kan bruges ({ina})')
    pg.click('#homeKpis .crm-card', force=True); pg.wait_for_timeout(500)
    check(pg.evaluate("document.body.dataset.view") == 'home' and pg.is_visible('.crm-hl-msg'), 'Et klik på et opgavekort gør intet midt i tilpasningen')
    seq = []
    pg.focus('.crm-hl-msg [data-hl=reset]')
    for _ in range(5):
        pg.keyboard.press('Tab'); seq.append(pg.evaluate("(()=>{const a=document.activeElement,c=a.closest('[data-hcard]');return (c?c.dataset.hcard+':':'')+(a.dataset.hc||a.id||a.dataset.hl||'')})()"))
    check(seq[:4] == ['cancel', 'done', 'crmHlPm', 'tasks:crmHlTasks'] and seq[4].endswith(':drag'), f'Tab: … Færdig → Ugens postmand → Vis/Skjul Dine opgaver → første korts håndtag ({seq})')
    back = []
    for _ in range(2):
        pg.keyboard.press('Shift+Tab'); back.append(pg.evaluate("document.activeElement.id||document.activeElement.dataset.hl||''"))
    check(back == ['crmHlTasks', 'crmHlPm'], f'Skift+Tab går samme vej tilbage ({back})')
    pg.focus('#crmHlTasks'); pg.keyboard.press('Enter'); pg.wait_for_timeout(250)
    k1 = pg.evaluate("[document.querySelector('#crmHlTasks').textContent,document.activeElement.id]")
    pg.keyboard.press('Space'); pg.wait_for_timeout(250)
    k2 = pg.evaluate("document.querySelector('#crmHlTasks').textContent")
    check(k1 == ['Skjul Dine opgaver', 'crmHlTasks'] and k2 == 'Vis Dine opgaver', f'Knappen virker med Enter og mellemrum ({k1}, {k2})')
    pg.click('[data-hl="done"]'); pg.wait_for_timeout(1200)
    check(pg.evaluate("!document.querySelector('#homeTasks [inert]')"), 'Efter tilpasning er indholdet aktivt igen (intet inert)')
    st, lay = L.call('GET', '/api/me/layout?page=home')
    check('tasks' in (lay.get('hidden') or []) and not pg.is_visible('#homeTasks') and not pg.query_selector('#crmHlTasks'), 'Gemt: Dine opgaver er skjult og knappen væk')
    pg.click('#homeCustomize'); pg.wait_for_timeout(400); pg.click('#crmHlTasks'); pg.wait_for_timeout(200); pg.click('[data-hl="done"]'); pg.wait_for_timeout(1200)
    st, lay = L.call('GET', '/api/me/layout?page=home')
    check('tasks' not in (lay.get('hidden') or []) and pg.is_visible('#homeTasks') and pg.evaluate("!!document.querySelector('#crmHomeTop>#homeTasks')"), 'Vist igen – stadig i toppen')
    # review AFL-340-2 (P2 2): et gemt layout med alle flytbare kort skjult – "Alle kort er skjult" kun, når Dine opgaver også er skjult
    grid = [k for k in lay['order'] if k != 'tasks']
    for hid, want_empty in ((grid, False), (grid + ['tasks'], True)):
        L.call('POST', '/api/me/layout', {'page': 'home', 'order': lay['order'], 'hidden': hid})
        pg.reload(); pg.wait_for_timeout(2500)
        e = pg.evaluate("[!!document.querySelector('.crm-hl-empty')&&document.querySelector('.crm-hl-empty').offsetParent!==null,document.querySelector('#homeTasks').offsetParent!==null]")
        check(e == [want_empty, not want_empty], f"Gemt layout efter genindlæsning, Dine opgaver {'skjult' if want_empty else 'vist'}: tom tilstand {'vises' if want_empty else 'vises ikke'} ({e})")
        if not want_empty:
            # review AFL-340-4: tomt gitter under Tilpas siden – Tab fra de faste knapper når Vis under Skjulte kort, og et kort kan gendannes med tastaturet
            pg.click('#homeCustomize'); pg.wait_for_timeout(500)
            pg.focus('.crm-hl-msg [data-hl=done]'); kseq = []
            for _ in range(3):
                pg.keyboard.press('Tab'); kseq.append(pg.evaluate("document.activeElement.id||document.activeElement.dataset.hcShow&&('vis:'+document.activeElement.dataset.hcShow)||''"))
            pg.keyboard.press('Shift+Tab'); kback = pg.evaluate("document.activeElement.id")
            pg.keyboard.press('Tab'); first = pg.evaluate("document.activeElement.dataset.hcShow||''")
            pg.keyboard.press('Enter'); pg.wait_for_timeout(400)
            shown_now = pg.evaluate("k=>{const c=document.querySelector('#homeLayout>[data-hcard=\"'+k+'\"]');return !!c&&!c.hasAttribute('data-uhidden')&&c.offsetParent!==null}", first)
            check(kseq[:2] == ['crmHlPm', 'crmHlTasks'] and kseq[2].startswith('vis:') and kback == 'crmHlTasks' and first and shown_now,
                  f'Tomt gitter: Tab Færdig → Ugens postmand → Dine opgaver → første Vis, Skift+Tab tilbage, Enter gendanner kortet ({kseq}, {kback}, {first}, {shown_now})')
            pg.click('[data-hl="cancel"]'); pg.wait_for_timeout(400)
    L.call('POST', '/api/me/layout', {'page': 'home', 'reset': True}); pg.reload(); pg.wait_for_timeout(2000)

    print('3) Mine tal: et kort med 0 viser et hvidt 0')
    pg.click('#homeTabs [data-tab=me]'); pg.wait_for_timeout(1800)
    z = pg.evaluate(TOP_JS)
    zero = [c for c in z['cards'] if c['n'] == '0']
    check(zero and all(rgb(c['nc']) == C['white'] for c in zero), f"Hvidt 0 ({[(c['n'], c['nc']) for c in z['cards']]})")
    ctx.close()

    print('4) Skjul pynt for mig (Bo)')
    ctx = L.browser_context(br, 'Bo', viewport={'width': 1400, 'height': 1000})
    pg = ctx.new_page(); pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.goto(L.B + '/#homePanel'); pg.wait_for_selector('#tmBand', state='visible', timeout=10000); pg.wait_for_timeout(1200)
    pg.click('#tmHide'); pg.wait_for_timeout(900)
    h = pg.evaluate("""()=>({bg:getComputedStyle(document.querySelector('#crmHomeTop')).backgroundColor,snow:[...document.querySelectorAll('#homeKpis .crm-card')].map(c=>getComputedStyle(c,'::before').content),
      fig:!!document.querySelector('#tmFigure'),inTop:!!document.querySelector('#crmHomeTop>#homeTasks')})""")
    check(rgb(h['bg']) == C['grey-800'] and all(v in ('none', 'normal', '') for v in h['snow']) and not h['fig'] and h['inTop'],
          f"Skjult pynt: grå 800 top, ingen sne og ingen nisse – Dine opgaver står stadig i toppen ({h['bg']}, {h['snow']}, {h['fig']})")
    L.call('POST', '/api/me/saesonpynt', {'show': True}, profile='Bo')
    ctx.close()

    print('5) EA – Min side (Carl): ingen Dine opgaver')
    ctx = L.browser_context(br, 'Carl', viewport={'width': 1400, 'height': 1000})
    pg = ctx.new_page(); pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.goto(L.B + '/#homePanel'); pg.wait_for_selector('#tmBand', state='visible', timeout=10000); pg.wait_for_timeout(1500)
    ea = pg.evaluate("[document.querySelector('#homePanel').classList.contains('crm-ea-mode'),!!document.querySelector('#homeTasks')&&document.querySelector('#homeTasks').offsetParent!==null,document.querySelector('#crmHomeTop').offsetParent!==null]")
    check(ea == [True, False, True], f'EA – Min side: toppen vises uden Dine opgaver ({ea})')
    ctx.close()

    print('6) 375 px (Anna)')
    ctx = L.browser_context(br, 'Anna', viewport={'width': 375, 'height': 800})
    pg = ctx.new_page(); pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.goto(L.B + '/#homePanel'); pg.wait_for_selector('#tmBand', state='visible', timeout=10000); pg.wait_for_timeout(1800)
    pg.click('#homeTabs [data-tab=team]'); pg.wait_for_timeout(1800)
    x = pg.evaluate(TOP_JS)
    check(x['inTop'][0] and x['vis'] and not x['scroll'], 'Dine opgaver i toppen og ingen vandret rulning')
    # review AFL-340-2 (P2 3): begge statusfelter i søjlen har en synlig klikflade på mindst 44 × 44 px (4 + 1 i 31–90 dage)
    pg.locator('#homeMiss').scroll_into_view_if_needed(); pg.evaluate("document.querySelector('#homeMiss').scrollIntoView({block:'center',behavior:'instant'})"); pg.wait_for_timeout(800)
    seg = pg.evaluate("""()=>{const row=[...document.querySelectorAll('#homeMiss .home-nbar-row')].find(r=>r.querySelectorAll('.home-nbar .home-num').length>1);if(!row)return null;
      const bar=row.querySelector('.home-nbar').getBoundingClientRect();
      return [...row.querySelectorAll('.home-nbar .home-num')].map(b=>{const r=b.getBoundingClientRect(),w=Math.min(r.right,bar.right)-Math.max(r.left,bar.left),h=Math.min(r.bottom,bar.bottom)-Math.max(r.top,bar.top);
       const cx=(Math.max(r.left,bar.left)+Math.min(r.right,bar.right))/2,cy=(r.top+r.bottom)/2;return {txt:b.textContent,w:Math.round(w),h:Math.round(h),hit:(()=>{const e=document.elementFromPoint(cx,cy);return e===b||b.contains(e)})(),at:(()=>{const e=document.elementFromPoint(cx,cy);return e?e.tagName+'.'+e.className+'|'+Math.round(cx)+','+Math.round(cy)+'|'+innerHeight:'null'})()}})}""")
    check(seg and len(seg) == 2 and all(v['w'] >= 44 and v['h'] >= 44 and v['hit'] for v in seg), f'375 px: begge statusfelter er synlige klikflader på mindst 44 × 44 px ({seg})')
    if seg:
        btns = pg.locator('#homeMiss .home-nbar-row').filter(has=pg.locator('.home-nbar .home-num >> nth=1')).locator('.home-nbar .home-num')
        lbl = btns.nth(1).get_attribute('aria-label') or ''
        btns.nth(1).click(); pg.wait_for_timeout(1500)
        check(pg.evaluate("document.body.dataset.view") == 'renewal' and 'I gang' in lbl, f'Klik på det lille felt (I gang) åbner listen ({lbl})')
    pg.screenshot(path='shots/stil_339_375.png', full_page=True)
    ctx.close()

    print('7) Uden tema (Jul stoppet): grå top uden sne')
    st0, ov = L.call('GET', '/api/temaer')
    st, _ = L.call('POST', '/api/temaer/stop', {'key': 'jul', 'rev': ov.get('rev')})
    ctx = L.browser_context(br, 'Anna', viewport={'width': 1400, 'height': 1000})
    pg = ctx.new_page(); pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.goto(L.B + '/#homePanel'); pg.wait_for_timeout(1500); pg.click('#homeTabs [data-tab=team]'); pg.mouse.move(5, 990); pg.wait_for_timeout(1800)
    x = pg.evaluate(TOP_JS)
    bx = pg.evaluate(BOX_JS)
    check(st == 200 and rgb(x['bg']) == C['grey-800'] and x['inTop'][0] and all(b['snow'] in ('none', 'normal', '') for b in bx), f"Grå 800 top med Dine opgaver, ingen sne ({st}, {x['bg']})")
    check(all(b['head'] for b in bx if b['k'] in TONES), 'Kassehovederne er de samme uden tema')
    pg.screenshot(path='shots/stil_339_minuge.png', full_page=True)
    ctx.close()
    check(not errs, f'Ingen JavaScript-fejl ({errs[:3]})')
    br.close()

srv.terminate()
try:
    srv.wait(timeout=10)
except Exception:
    srv.kill()
print()
if fails: print(f'{len(fails)} FEJL'); sys.exit(1)
print('Alle kontroller bestået.')
