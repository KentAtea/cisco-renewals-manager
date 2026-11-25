"""#333 PR B (v1.64.0): den mørke top på Min uge og EA – Min side med sæsonbåndet fra #275 (hovedbeskrivelsen på #333 er
specifikationen; projektlederens testplan issuecomment-7146223429).

Genstarter selv programmet med en simuleret dato (CRM_TEST_TODAY=2026-12-12, kun til test) og stopper det til sidst.
Kontrollerer:
 1) Min uge med Jul: toppen er blå 700 (temaets båndfarve), båndet står øverst i toppen med hilsen, nedtælling og "Skjul pynt for
    mig" til venstre og tegningen øverst til højre; titel og dato i toppen; fanerne, knapperne (og Ugens postmand, når den vises)
    flugter på samme linje; hvid tekst på toppens farve; tæller 0 vises som 0; sne og figur er der stadig.
 2) Andre sider: kun menupynt og hue – ingen top/bånd.
 3) "Skjul pynt for mig": båndet forsvinder, og toppen er grå 800.
 4) Alle fem båndfarver (blå 700, grå 800, teal 700, grøn 700, rød 700) via administratorens forhåndsvisning af opdigtede
    temapakker: toppen får båndfarven, tekst og faner kan læses (≥ 4,5:1), ingen "Skjul pynt for mig" i forhåndsvisningen.
 5) EA – Min side: toppen og båndet vises, EA-forsiden står under toppen, ingen Ugens postmand.
 6) 375 px: én kolonne, den smalle tegning, ingen vandret rulning.
 7) Uden tema (Jul stoppet): toppen er grå 800 uden bånd.
Kun opdigtede data (Anna = administrator, Bo = medarbejder, Carl = EA). Kør fra repo-roden med en tom database:
python tests/stil_333_b_ui_test.py"""
import os
import re
import subprocess
import sys
import time
sys.path.insert(0, os.path.abspath('tests'))
import crm_login as L   # noqa: E402
import temaer_275_data as D   # noqa: E402
from playwright.sync_api import sync_playwright   # noqa: E402

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
TODAY = '2026-12-12'
os.makedirs('shots', exist_ok=True)
COLORS = {'blaa-700': [5, 61, 106], 'graa-800': [31, 35, 37], 'teal-700': [5, 68, 82], 'groen-700': [0, 83, 0], 'roed-700': [128, 22, 25]}


def lum(c):
    v = [x / 255 for x in c]
    v = [x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4 for x in v]
    return 0.2126 * v[0] + 0.7152 * v[1] + 0.0722 * v[2]


def ratio(a, b):
    h, l = sorted((lum(a), lum(b)), reverse=True)
    return (h + .05) / (l + .05)


def rgb(s):
    return [int(float(x)) for x in re.findall(r'[\d.]+', s)[:3]]


def raw_post(path, body, headers=None):
    st, js, _, _ = L.raw('POST', path, sid=L.admin_sid(), body=body, headers=dict({'Content-Type': 'application/zip'}, **(headers or {})))
    return st, js


print(f'0) Genstart med simuleret dato {TODAY}')
subprocess.run([sys.executable, 'tests/stop_server.py'], check=False)
srv = subprocess.Popen([sys.executable, 'app.py'], env=dict(os.environ, CRM_TEST_TODAY=TODAY), stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
L.reset()
for _ in range(120):
    try:
        L.token(refresh=True); break
    except Exception:
        time.sleep(0.5)
L.admin_sid()
st, emps = L.call('GET', '/api/employees')
EMP = {e['display_name']: e['id'] for e in emps['employees']}
st1, _ = L.call('POST', '/api/users/access', {'id': EMP['Bo'], 'teams': ['renewal'], 'is_admin': False, 'perms': {'home': 'view', 'renewal': 'edit'}})
st2, _ = L.call('POST', '/api/users/access', {'id': EMP['Carl'], 'teams': ['ea'], 'is_admin': False, 'reset': True})
check(st1 == 200 and st2 == 200, f'Bo (Renewal) og Carl (EA) oprettet ({st1}/{st2})')
st, av = L.call('GET', '/api/temaer/aktivt', profile='Bo')
check(av.get('active') and av['active']['key'] == 'jul', 'Jul er aktiv 12-12')
# fire opdigtede temaer med de øvrige båndfarver – perioder i marts, så de ikke er aktive 12-12 (kun til forhåndsvisning)
keys = {'blaa-700': 'jul'}
for i, col in enumerate(['graa-800', 'teal-700', 'groen-700', 'roed-700']):
    pkg = D.pack(navn=f'Stiltest {col}', baandfarve=col, periode={'fra': f'{1 + 5 * i}-3', 'til': f'{3 + 5 * i}-3'}, nedtaelling=None)
    s1, rep = raw_post('/api/temaer/kontrol', pkg)
    s2, saved = raw_post('/api/temaer/gem', pkg, headers={'X-Theme-Check': (rep or {}).get('token', '')})
    check(s1 == 200 and s2 == 200, f'Temapakke med båndfarve {col} gemt ({s1}/{s2})')
st, ov = L.call('GET', '/api/temaer')
for t in ov.get('themes', []):
    m = re.match(r'Stiltest (.+)$', t.get('name', ''))
    if m:
        keys[m.group(1)] = t['key']
check(len(keys) == 5, f'Fem temaer – én pr. båndfarve ({sorted(keys)})')

TOP_JS = """()=>{const t=document.querySelector('#crmHomeTop');if(!t||t.offsetParent===null)return null;const b=document.querySelector('#tmBand');
 const R=e=>{if(!e||e.offsetParent===null)return null;const r=e.getBoundingClientRect();return {l:r.left,t:r.top,r:r.right,b:r.bottom,w:r.width,h:r.height}};
 const cs=e=>e?getComputedStyle(e):null;const vis=e=>e&&e.offsetParent!==null;
 const tab=t.querySelector('#homeTabs [aria-selected="false"]')||t.querySelector('#homeTabs .crm-tab');
 return {bg:cs(t).backgroundColor,top:R(t),band:b?{inTop:b.parentElement===t,first:t.firstElementChild===b,r:R(b),
   text:R(b.querySelector('.tm-band-text')),art:R(b.querySelector('.tm-band-art img.tm-wide'))||R(b.querySelector('.tm-band-art img.tm-narrow')),
   narrow:vis(b.querySelector('img.tm-narrow')),wide:vis(b.querySelector('img.tm-wide')),
   title:b.querySelector('.tm-band-title').textContent,cd:(b.querySelector('[data-cd]')||{}).textContent||'',hide:!!b.querySelector('#tmHide')}:null,
  h2:{txt:t.querySelector('#homeHello').textContent,c:cs(t.querySelector('#homeHello')).color,fs:parseFloat(cs(t.querySelector('#homeHello')).fontSize)},
  sub:cs(t.querySelector('#homeDate')).color,tab:tab?cs(tab).color:'',tabs:R(t.querySelector('#homeTabs')),tools:R(t.querySelector('.home-head-tools')),
  pm:R(document.querySelector('#crmPostman')),pmInTop:!!t.querySelector('#crmPostman'),
  scroll:document.documentElement.scrollWidth>document.documentElement.clientWidth}}"""

with sync_playwright() as p:
    br = p.chromium.launch()
    errs = []

    print('1) Min uge med Jul (Bo, computer)')
    ctx = L.browser_context(br, 'Bo', viewport={'width': 1280, 'height': 900})
    pg = ctx.new_page(); pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.goto(L.B + '/#homePanel'); pg.wait_for_selector('#tmBand', state='visible', timeout=10000); pg.wait_for_timeout(1200)
    x = pg.evaluate(TOP_JS)
    check(x and rgb(x['bg']) == COLORS['blaa-700'], f'Toppen er blå 700 – temaets båndfarve ({x and x["bg"]})')
    bd = x['band']
    check(bd and bd['inTop'] and bd['first'], 'Båndet står øverst i toppen')
    check(bd['title'] == 'Glædelig jul, Bo' and bd['cd'] == '12 dage til juleaften' and bd['hide'], 'Hilsen, nedtælling og "Skjul pynt for mig"')
    check(bd['text']['l'] < bd['art']['l'] and abs(bd['art']['r'] - x['top']['r']) < 2 and abs(bd['art']['t'] - x['top']['t']) < 40,
          f"Tekst til venstre, tegning øverst til højre (tegning {bd['art']}, top {x['top']})")
    check(x['h2']['txt'] and rgb(x['h2']['c']) == [255, 255, 255] and ratio(rgb(x['h2']['c']), rgb(x['bg'])) >= 4.5, f"Titlen er hvid ({ratio(rgb(x['h2']['c']), rgb(x['bg'])):.1f}:1)")
    check(ratio(rgb(x['sub']), rgb(x['bg'])) >= 4.5 and ratio(rgb(x['tab']), rgb(x['bg'])) >= 4.5,
          f"Dato og faner kan læses ({ratio(rgb(x['sub']), rgb(x['bg'])):.1f}:1 / {ratio(rgb(x['tab']), rgb(x['bg'])):.1f}:1)")
    check(abs(x['tabs']['b'] - x['tools']['b']) <= 8 and x['tools']['l'] > x['tabs']['l'], f"Knapperne flugter med fanerne (faner {x['tabs']['b']:.0f}, knapper {x['tools']['b']:.0f})")
    if x['pm']:
        check(x['pmInTop'] and abs(x['pm']['b'] - x['tabs']['b']) <= 8, 'Ugens postmand flugter med fanerne')
    n0 = pg.eval_on_selector_all('#homeKpis .crm-card-n', 'e=>e.map(x=>x.textContent)')
    check(n0 and all(v == '0' for v in n0), f'Tæller 0 vises som 0 ({n0})')
    # krav 2: sne på opgavekortene og nissen over opgavekort 2 – tal og tekst holdes fri
    sn = pg.evaluate("""()=>{const cs=[...document.querySelectorAll('#homeKpis .crm-card')].filter(c=>c.offsetParent);
     return cs.map(c=>{const b=getComputedStyle(c,'::before'),r=c.getBoundingClientRect(),capBottom=r.top+parseFloat(b.top)+parseFloat(b.height);
      const txt=[...c.querySelectorAll('.crm-tag,.crm-card-n,.crm-card-t,.crm-card-h')].filter(e=>e.offsetParent).map(e=>{const g=document.createRange();g.selectNodeContents(e);return g.getBoundingClientRect().top});
      return {snow:b.content!=='none'&&b.content!=='normal'&&b.content!=='',free:txt.every(t=>t>=capBottom-0.5)}})}""")
    check(sn and all(c['snow'] for c in sn) and all(c['free'] for c in sn), f'Sne på alle opgavekort, og snekanten rører hverken tal eller tekst ({sn})')
    fg = pg.evaluate("""()=>{const f=document.querySelector('#tmFigure');if(!f)return null;const cs=[...document.querySelectorAll('#homeKpis .crm-card')].filter(c=>c.offsetParent);
     const fr=f.getBoundingClientRect(),c=cs[1],cr=c.getBoundingClientRect();
     const texts=[...document.querySelectorAll('#crmHomeTop h2,#homeDate,#homeTabs .crm-tab,#crmHomeTop .home-head-tools button,#homeTaskH,#homeKpis .crm-tag,#homeKpis .crm-card-n,#homeKpis .crm-card-t,#homeKpis .crm-card-h')].filter(e=>e.offsetParent);
     const hit=texts.filter(e=>{const g=document.createRange();g.selectNodeContents(e);const t=g.getBoundingClientRect();return t.width>0&&t.left<fr.right-1&&t.right>fr.left+1&&t.top<fr.bottom-1&&t.bottom>fr.top+1}).map(e=>e.id||e.className||e.tagName);
     return {card:f.dataset.card,want:'task:2',sits:Math.abs(fr.bottom-cr.top)<2,within:fr.left>=cr.left&&fr.right<=cr.right,inside:c.contains(f),hit}}""")
    check(fg and fg['card'] == fg['want'] and fg['sits'] and fg['within'] and not fg['inside'], f'Nissen står på kanten af opgavekort 2 – uden for kortets indhold ({fg})')
    check(fg and not fg['hit'], f"Nissen dækker ingen tekst eller tal ({fg and fg['hit']})")
    pg.screenshot(path='shots/stil_333_b_minuge_jul.png')
    # fokus: "Skjul pynt for mig" og fanerne har hvid fokusring
    pg.focus('#homeTabs [aria-selected="true"]'); pg.keyboard.press('Shift+Tab'); pg.keyboard.press('Tab'); pg.wait_for_timeout(100)
    fr = pg.evaluate("(()=>{const a=document.activeElement;return [a.closest('#crmHomeTop')!==null,getComputedStyle(a).outlineColor]})()")
    check(fr == [True, 'rgb(255, 255, 255)'], f'Hvid fokusring i toppen ({fr})')

    print('1b) Tastatur: Tab følger den synlige rækkefølge (faner → Tilpas siden → Opdater)')
    TAB_JS = "(()=>{const a=document.activeElement;return a.closest('#homeTabs')?'tab':a.id||a.className})()"
    def taborder(page):
        page.focus('#homeTabs [aria-selected="true"]'); seq = [page.evaluate(TAB_JS)]
        for _ in range(2):
            page.keyboard.press('Tab'); page.wait_for_timeout(80); seq.append(page.evaluate(TAB_JS))
        page.keyboard.press('Shift+Tab'); page.keyboard.press('Shift+Tab'); page.wait_for_timeout(80); seq.append(page.evaluate(TAB_JS))
        return seq
    o1 = taborder(pg)
    check(o1 == ['tab', 'homeCustomize', 'homeRefresh', 'tab'], f'Bred skærm: faner → Tilpas siden → Opdater, og Shift+Tab tilbage ({o1})')
    pg.set_viewport_size({'width': 375, 'height': 800}); pg.wait_for_timeout(500)
    o2 = taborder(pg)
    t375 = pg.evaluate("(()=>{const r=e=>document.querySelector(e).getBoundingClientRect();return [r('#homeTabs').bottom<=r('#homeCustomize').top+1]})()")
    check(o2 == ['tab', 'homeCustomize', 'homeRefresh', 'tab'] and t375 == [True], f'375 px: samme rækkefølge, og knapperne står under fanerne ({o2})')
    pg.set_viewport_size({'width': 1280, 'height': 900}); pg.wait_for_timeout(500)

    print('2) Andre sider: kun menupynt og hue')
    pg.click('.sidebar a.nav-item[href="#renewalPanel"]'); pg.wait_for_timeout(1200)
    other = pg.evaluate("[!!document.querySelector('#crmHomeTop')&&document.querySelector('#crmHomeTop').offsetParent!==null,!!document.querySelector('#tmBand')&&document.querySelector('#tmBand').offsetParent!==null,"
                        "!!document.querySelector('.sidebar .tm-menutop'),document.documentElement.classList.contains('tm-hat-on')]")
    check(other == [False, False, True, True], f'Fornyelsesoverblik: ingen top/bånd fra Min uge, menupynt og hue vises ({other})')

    print('3) "Skjul pynt for mig" = grå top')
    pg.click('.sidebar a.nav-item[href="#homePanel"]'); pg.wait_for_selector('#tmHide', timeout=8000)
    pg.click('#tmHide'); pg.wait_for_timeout(800)
    x = pg.evaluate(TOP_JS)
    check(x and x['band'] is None and rgb(x['bg']) == COLORS['graa-800'], f"Skjult pynt: intet bånd og grå 800 top ({x and x['bg']})")
    pg.screenshot(path='shots/stil_333_b_minuge_skjult.png')
    st, _ = L.call('POST', '/api/me/saesonpynt', {'show': True}, profile='Bo')
    ctx.close()

    print('4) De fem båndfarver (administratorens forhåndsvisning)')
    ctx = L.browser_context(br, 'Anna', viewport={'width': 1280, 'height': 900})
    pg = ctx.new_page(); pg.on('pageerror', lambda e: errs.append(str(e)))
    want = {'key': None}
    def route(r):
        u = r.request.url
        if want['key'] and 'preview=' not in u:
            u += ('&' if '?' in u else '?') + 'preview=' + want['key']
        r.continue_(url=u)
    pg.route('**/api/temaer/aktivt*', route)
    pg.goto(L.B + '/#homePanel'); pg.wait_for_selector('#tmBand', state='visible', timeout=10000); pg.wait_for_timeout(800)
    for col, key in keys.items():
        want['key'] = key
        pg.evaluate('window.crmTema.load()'); pg.wait_for_timeout(900)
        x = pg.evaluate(TOP_JS)
        ok = x and x['band'] and rgb(x['bg']) == COLORS[col] and not x['band']['hide']
        r_h2 = ratio(rgb(x['h2']['c']), rgb(x['bg'])) if x else 0
        r_tab = ratio(rgb(x['tab']), rgb(x['bg'])) if x else 0
        r_sub = ratio(rgb(x['sub']), rgb(x['bg'])) if x else 0
        check(ok and min(r_h2, r_tab, r_sub) >= 4.5, f'{col}: toppen i båndfarven, uden "Skjul pynt for mig", tekst {r_h2:.1f} · faner {r_tab:.1f} · dato {r_sub:.1f}:1')
    pg.screenshot(path='shots/stil_333_b_roed.png')
    want['key'] = None; pg.unroute('**/api/temaer/aktivt*')
    ctx.close()

    print('4b) Ugens postmand i toppen (opdigtet svar kun i browseren)')
    import json as _json
    for w in (1280, 375):
        ctx = L.browser_context(br, 'Anna', viewport={'width': w, 'height': 900})
        pg = ctx.new_page(); pg.on('pageerror', lambda e: errs.append(str(e)))
        pg.route('**/api/postman', lambda r: r.fulfill(status=200, content_type='application/json', body=_json.dumps(
            {'week': 50, 'configured': True, 'person': {'id': 1, 'name': 'Anna Testesen'}, 'next': {'id': 2, 'name': 'Bo Testesen'}})))
        pg.goto(L.B + '/#homePanel'); pg.wait_for_selector('#crmPostman:not([hidden])', timeout=10000); pg.wait_for_timeout(900)
        x = pg.evaluate(TOP_JS)
        txt = pg.inner_text('#crmPostman')
        if w > 400:
            check(x['pmInTop'] and abs(x['pm']['b'] - x['tabs']['b']) <= 8 and abs(x['pm']['b'] - x['tools']['b']) <= 8 and x['pm']['l'] > x['tools']['l'],
                  f"Computer: Ugens postmand flugter med fanerne og knapperne til højre (bund {x['pm']['b']:.0f}/{x['tabs']['b']:.0f}/{x['tools']['b']:.0f})")
            cut = pg.evaluate("[...document.querySelectorAll('#homeTabs .crm-tab')].some(t=>t.scrollWidth>t.clientWidth+1)")
            check(not cut and 'Næste uge: Bo Testesen' in txt, 'Fanerne og postman-teksten (også "Næste uge") vises hele')
        else:
            check(x['pmInTop'] and x['pm']['w'] > 300 and not x['scroll'], f"375 px: postman-kortet fylder toppens bredde ({x['pm']['w']:.0f} px), ingen vandret rulning")
        ctx.close()

    print('5) EA – Min side (Carl)')
    ctx = L.browser_context(br, 'Carl', viewport={'width': 1280, 'height': 900})
    pg = ctx.new_page(); pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.goto(L.B + '/#homePanel'); pg.wait_for_selector('#tmBand', state='visible', timeout=10000); pg.wait_for_timeout(1500)
    ea = pg.evaluate("""(()=>{const t=document.querySelector('#crmHomeTop'),e=document.querySelector('#crmEaHome'),p=document.querySelector('#crmPostman');
     const f=document.querySelector('#tmFigure');
     return [!!t&&t.offsetParent!==null,!!document.querySelector('#crmHomeTop>#tmBand'),!!e&&!t.contains(e)&&e.offsetParent!==null,!p||p.hidden||p.offsetParent===null,
      !!f&&getComputedStyle(f).display!=='none'&&f.getBoundingClientRect().height>0,document.querySelector('#tmBand .tm-band-title').textContent]})()""")
    check(ea[:5] == [True, True, True, True, True] and ea[5] == 'Glædelig jul, Carl', f'Toppen med båndet, EA-forsiden under toppen, nissen på kort 2, ingen Ugens postmand ({ea})')
    pg.screenshot(path='shots/stil_333_b_ea.png')
    ctx.close()

    print('6) 375 px (Bo)')
    ctx = L.browser_context(br, 'Bo', viewport={'width': 375, 'height': 800})
    pg = ctx.new_page(); pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.goto(L.B + '/#homePanel'); pg.wait_for_selector('#tmBand', state='visible', timeout=10000); pg.wait_for_timeout(1200)
    x = pg.evaluate(TOP_JS)
    check(x and x['band']['narrow'] and not x['band']['wide'] and not x['scroll'], 'Den smalle tegning og ingen vandret rulning')
    check(x['tools']['t'] >= x['tabs']['b'] - 2, 'Én kolonne: knapperne under fanerne')
    pg.screenshot(path='shots/stil_333_b_375.png')
    ctx.close()

    print('7) Uden tema: grå top')
    st0, ov2 = L.call('GET', '/api/temaer')
    st, r = L.call('POST', '/api/temaer/stop', {'key': 'jul', 'rev': ov2.get('rev')})
    ctx = L.browser_context(br, 'Bo', viewport={'width': 1280, 'height': 900})
    pg = ctx.new_page(); pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.goto(L.B + '/#homePanel'); pg.wait_for_timeout(2000)
    x = pg.evaluate(TOP_JS)
    check(st == 200 and x and x['band'] is None and rgb(x['bg']) == COLORS['graa-800'] and not pg.query_selector('.sidebar .tm-menutop'),
          f"Uden tema: grå 800 top, intet bånd, ingen menupynt ({st}, {x and x['bg']})")
    pg.screenshot(path='shots/stil_333_b_uden_tema.png')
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
