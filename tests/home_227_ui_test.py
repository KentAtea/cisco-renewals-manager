"""#227: kortet Snart fredag i brugerfladen (Min uge og EA – Min side).
Hver ugedag med fast dato (som #203): billede, overskrift, linje og billedtekst · skift ved midnat i dansk tid med åben side og
ved tilbagevenden til fanen · sommer-/vintertid · uafhængigt af pc'ens tidszone · skjult som standard hos en ny profil og en
profil med gemt layout, uden "Nyt" og uden besked · Vis/Skjul/flyt gemmes på profilen · "Se som …" låst · begge sider ·
tilgængelighed (synlig dag, billedtekst, intet klik/fokus/oplæsning, kontrast) · Caveat og Inter lokalt · 375 px · ingen JS-fejl.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(Anna = administrator, Bo = Renewal, Carl = EA). Kør fra repo-roden: python tests/home_227_ui_test.py"""
import crm_login   # #183: testene logger ind som de opdigtede brugere
import sys, os, json, re, sqlite3, datetime, urllib.request, urllib.parse
from playwright.sync_api import sync_playwright

B = 'http://127.0.0.1:8765'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
op = crm_login.opener()
TOKEN = re.search(r"const T='([^']+)'", op.open(B + '/').read().decode()).group(1)
def call(method, path, data=None, profile=''):
    h = {'X-CRM-Token': TOKEN}
    if profile: h['X-CRM-Profile'] = urllib.parse.quote(profile)
    req = urllib.request.Request(B + path, data=json.dumps(data).encode() if data is not None else None, headers=h, method=method)
    try:
        with op.open(req, timeout=120) as r: return r.status, json.loads(r.read())
    except urllib.error.HTTPError as e: return e.code, json.loads(e.read() or b'{}')
ADMIN, REN, EAU = 'Anna', 'Bo', 'Carl'
layout = lambda prof, page='home': call('GET', '/api/me/layout?page=' + page, profile=prof)[1]
UTC = datetime.timezone.utc
def z(s): return datetime.datetime.fromisoformat(s).replace(tzinfo=UTC)
os.makedirs('shots', exist_ok=True)
def rgb(c): return [int(x) for x in re.findall(r'\d+', c)[:3]]
def ratio(fg, bg):
    def lum(c):
        v = [x / 255 for x in (rgb(c) if isinstance(c, str) else c)]
        v = [x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4 for x in v]
        return 0.2126 * v[0] + 0.7152 * v[1] + 0.0722 * v[2]
    a, b = sorted((lum(fg), lum(bg)), reverse=True); return (a + 0.05) / (b + 0.05)
# Review AFL-232-2, AFL-232-6 og AFL-232-9 (P2): grafik-kontrast (krav 22) målt på det faktisk tegnede billede – ikke mod flade
# farver. Hvert omrids (data-f227="outline") måles for sig i 4 × opløsning:
#  · Synlighed afgøres UDEN kontrast: omridset tegnes i en kontrolfarve (magenta, findes ikke i billedet), uigennemsigtigt, oven på
#    resten af billedet. Kun hvor kontrolfarven kan ses, er omridset synligt; klippede og dækkede stykker (fx under skummet) tæller ikke.
#  · Farven aflæses fra det rigtige billede (omridset alene med sine egne farver og gennemsigtighed) og sammenlignes med fladen lige
#    under og lige uden for omridset i billedet uden omrids: væg, vindue, skrivebordets gradient og årer, korkbrikken og glasset.
#  · Alle synlige målepunkter skal have mindst 3:1 – et svagt, synligt stykke kan altså ikke gemme sig bag de øvrige punkter.
OUTLINE_JS = """async (sel)=>{
 const v=document.querySelector(sel+' svg'),K=4,W=200*K,H=260*K,outs=[...v.querySelectorAll('[data-f227=outline]')];
 // keep = det omrids, der tegnes (-1 = intet); probe = tegn det i kontrolfarven, uigennemsigtigt
 const draw=async (keep,probe)=>{const c=v.cloneNode(true);c.setAttribute('width',W);c.setAttribute('height',H);
  [...c.querySelectorAll('[data-f227=outline]')].forEach((e,i)=>{if(i!==keep){e.setAttribute('visibility','hidden');return}
   if(probe){e.setAttribute('stroke','#FF00FF');e.setAttribute('stroke-opacity','1');e.removeAttribute('opacity');e.style.cssText='';
    for(let x=e.parentElement;x&&x!==c;x=x.parentElement){if(x.hasAttribute('opacity'))x.setAttribute('opacity','1')}}});
  c.querySelectorAll('text').forEach(e=>e.remove());
  const img=new Image();img.src='data:image/svg+xml;charset=utf-8,'+encodeURIComponent(new XMLSerializer().serializeToString(c));await img.decode();
  const cv=document.createElement('canvas');cv.width=W;cv.height=H;const x=cv.getContext('2d');x.drawImage(img,0,0,W,H);return x.getImageData(0,0,W,H).data};
 const px=(d,x,y)=>{x=Math.max(0,Math.min(W-1,Math.floor(x*K)));y=Math.max(0,Math.min(H-1,Math.floor(y*K)));const i=(y*W+x)*4;return [d[i],d[i+1],d[i+2]]};
 const lum=c=>{const v=c.map(x=>{x/=255;return x<=0.03928?x/12.92:Math.pow((x+0.055)/1.055,2.4)});return .2126*v[0]+.7152*v[1]+.0722*v[2]};
 const ratio=(a,b)=>{const [h,l]=[lum(a),lum(b)].sort((p,q)=>q-p);return (h+.05)/(l+.05)};
 // kontrolfarven ses helt: pixlen er dækket af omridset. Kun delvist dækkede pixels ved et klip eller en ende (kantudglatning) tæller ikke.
 const shows=c=>c[0]>=235&&c[2]>=235&&c[1]<=25;
 const off=await draw(-1,false),res=[];let hidden=0;
 for(let ei=0;ei<outs.length;ei++){const e=outs[ei],on=await draw(ei,false),probe=await draw(ei,true);
  const w=parseFloat(getComputedStyle(e).strokeWidth)||1,M=v.getScreenCTM().inverse().multiply(e.getScreenCTM());
  const g=e.closest('[data-f227=glass],[data-f227=laptop]')||v,bb=g.getBBox(),cx=bb.x+bb.width/2,cy=bb.y+bb.height/2;
  const L=e.getTotalLength(),pt=s=>{const a=e.getPointAtLength(s);return new DOMPoint(a.x,a.y).matrixTransform(M)};
  for(let s=0.25;s<L;s+=0.5){const p=pt(s),q=pt(Math.min(L,s+0.25));
   if(!shows(px(probe,p.x,p.y))){hidden++;continue}   // klippet eller dækket – afgjort af kontrolfarven, ikke af kontrast
   let nx=-(q.y-p.y),ny=q.x-p.x;const n=Math.hypot(nx,ny)||1;nx/=n;ny/=n;
   if(nx*(p.x-cx)+ny*(p.y-cy)<0){nx=-nx;ny=-ny}   // udad, væk fra genstandens midte
   const d=w/2+0.75,fg=px(on,p.x,p.y),under=px(off,p.x,p.y),outer=px(off,p.x+nx*d,p.y+ny*d);
   const r1=ratio(fg,under),r2=ratio(fg,outer),r=Math.min(r1,r2);
   res.push({el:ei,x:+p.x.toFixed(1),y:+p.y.toFixed(1),r:+r.toFixed(2),fg,bg:r1<=r2?under:outer})}}
 return {res,hidden}}"""
# kontrol (AFL-232-9): et afgrænset stykke (y 60–70) af glassets venstre/højre side gøres næsten gennemsigtigt
WEAKEN_JS = """s=>{const v=document.querySelector(s+' svg'),e=v.querySelector('[data-f227=outline]'),ns='http://www.w3.org/2000/svg';
 const g=document.createElementNS(ns,'linearGradient');g.id='f227weak';g.setAttribute('gradientUnits','userSpaceOnUse');
 g.setAttribute('x1','0');g.setAttribute('y1','0');g.setAttribute('x2','0');g.setAttribute('y2','260');
 const col=e.getAttribute('stroke');
 [[0,1],[60/260,1],[60/260,.04],[70/260,.04],[70/260,1],[1,1]].forEach(([o,a])=>{const st=document.createElementNS(ns,'stop');
  st.setAttribute('offset',o);st.setAttribute('stop-color',col);st.setAttribute('stop-opacity',a);g.append(st)});
 v.querySelector('defs').append(g);e.setAttribute('stroke','url(#f227weak)');return col}"""
def graphic_contrast(pg, sel):
    """(antal målepunkter, laveste målepunkt, antal omrids) for kortets billede."""
    d = pg.evaluate(OUTLINE_JS, sel)
    res = d['res']
    n_out = pg.evaluate("s=>document.querySelectorAll(s+' svg [data-f227=outline]').length", sel)
    graphic_contrast.last = d
    return len(res), (min(res, key=lambda x: x['r']) if res else None), n_out

LINES = {'Mandag': 'Velkommen tilbage efter weekenden! Glasset er tomt, og ugen er helt ny.',
         'Tirsdag': 'Godt i gang. Der er så småt kommet noget i glasset.',
         'Onsdag': 'Halvvejs! Herfra går det kun mod weekend.',
         'Torsdag': 'Hold ud. Der er ikke længe til fredag.',
         'Så er det fredag!': 'Godt arbejde i denne uge.',
         'Out of office': 'Nyd weekenden, vi ses mandag.'}
# (UTC-tidspunkt, forventet overskrift, lille tekst, niveau i glasset) – uge 45 2026 (vintertid, UTC+1)
WEEK = [('2026-11-02T11:00:00', 'Mandag', '', '0'), ('2026-11-03T11:00:00', 'Tirsdag', '', '0.14'), ('2026-11-04T11:00:00', 'Onsdag', '', '0.45'),
        ('2026-11-05T11:00:00', 'Torsdag', '', '0.72'), ('2026-11-06T11:00:00', 'Så er det fredag!', 'Fredag', '1'),
        ('2026-11-07T11:00:00', 'Out of office', 'Lørdag', None), ('2026-11-08T11:00:00', 'Out of office', 'Søndag', None)]
# skift ved midnat i dansk tid – også på dagene med sommer-/vintertid (29-03-2026 og 25-10-2026)
EDGES = [('2026-11-06T22:59:59', 'Fredag'), ('2026-11-06T23:00:00', 'Lørdag'),        # fredag → lørdag (vintertid)
         ('2026-11-08T22:59:59', 'Søndag'), ('2026-11-08T23:00:00', 'Mandag'),        # søndag → mandag
         ('2026-03-27T22:59:59', 'Fredag'), ('2026-03-27T23:00:00', 'Lørdag'),        # før sommertid
         ('2026-03-29T00:59:59', 'Søndag'), ('2026-03-29T01:00:00', 'Søndag'),        # kl. 02 → 03 sommertid
         ('2026-03-29T21:59:59', 'Søndag'), ('2026-03-29T22:00:00', 'Mandag'),        # første midnat i sommertid (UTC+2)
         ('2026-07-03T21:59:59', 'Fredag'), ('2026-07-03T22:00:00', 'Lørdag'),        # sommer
         ('2026-10-25T00:59:59', 'Søndag'), ('2026-10-25T01:00:00', 'Søndag'),        # kl. 03 → 02 vintertid
         ('2026-10-25T22:59:59', 'Søndag'), ('2026-10-25T23:00:00', 'Mandag'),        # første midnat i vintertid (UTC+1)
         ('2028-02-28T22:59:59', 'Mandag'), ('2028-02-28T23:00:00', 'Tirsdag')]       # skudår: 29-02-2028 er en tirsdag
WD = ['Mandag', 'Tirsdag', 'Onsdag', 'Torsdag', 'Fredag', 'Lørdag', 'Søndag']

print('0) Opdigtede brugere:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal', 'ea'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[EAU], 'teams': ['ea'], 'is_admin': False, 'reset': True}, ADMIN)
for who in (ADMIN, REN, EAU):
    for pg_ in ('home', 'ea'): call('POST', '/api/me/layout', {'page': pg_, 'reset': True}, who)
L = layout(ADMIN)
check(L['hidden'] == ['friday'] and L['order'][-1] == 'friday' and L['new'] == [] and not L['saved'], f'Serveren: Snart fredag skjult som standard ({L["hidden"]})')
check(op.open(urllib.request.Request(B + '/assets/fonts/Caveat-Bold.woff2')).status == 200, 'Caveat udleveres af programmet selv')

with sync_playwright() as p:
    br = p.chromium.launch()
    external = []
    def browser(prof, width=1400, height=1000, when=None, tz='Europe/Copenhagen', url='/#homePanel'):
        ctx = crm_login.browser_context(br, viewport={'width': width, 'height': height}, timezone_id=tz)
        ctx.add_init_script("if(!sessionStorage.getItem('crm227')){localStorage.setItem('crm_me',%s);sessionStorage.setItem('crm227','1')}" % json.dumps(prof))
        pg = ctx.new_page(); pg.errs = []; pg.on('pageerror', lambda e: pg.errs.append(str(e)))
        pg.on('request', lambda r: external.append(r.url) if not r.url.startswith((B, 'data:', 'blob:', 'about:')) else None)
        if when: pg.clock.install(time=when)
        pg.goto(B + url); pg.wait_for_timeout(2000)
        return ctx, pg
    card = '#homeFridayCard'
    def txt(pg, sel=card):
        return pg.evaluate("s=>{const c=document.querySelector(s);if(!c)return null;const q=x=>{const e=c.querySelector(x);return e?e.textContent:''};"
                           "const v=c.querySelector('svg');return {h:q('h3'),day:q('.crm-friday-day'),line:q('.crm-friday-line'),foot:q('.crm-friday-foot'),"
                           "alt:v?v.getAttribute('aria-label'):'',level:v?v.dataset.level:'',glass:!!c.querySelector('[data-f227=glass]'),beer:!!c.querySelector('[data-f227=beer]'),"
                           "foam:!!c.querySelector('[data-f227=foam]'),label:!!c.querySelector('[data-f227=label]'),laptop:!!c.querySelector('[data-f227=laptop]'),"
                           "svgtext:[...c.querySelectorAll('svg text')].map(t=>t.textContent).join(' | '),key:c.dataset.day}}", sel)
    def show(pg, k='friday', done=True):
        pg.click('#homeCustomize'); pg.wait_for_timeout(300)
        pg.click(f'.crm-hl-hidden [data-hc-show="{k}"]'); pg.wait_for_timeout(150)
        if done: pg.click('.crm-hl-msg [data-hl=done]'); pg.wait_for_timeout(700)

    print('1) Dag for dag med fast dato (krav 8–13 og 19):')
    ctxA, pg = browser(ADMIN)
    for when, day, foot, level in WEEK:
        s = pg.evaluate("t=>window.crmFriday.state(new Date(t))", when + 'Z')
        ok = s['day'] == day and s['line'] == LINES[day] and (s.get('foot') or '') == foot
        check(ok, f'{when[:10]} ({WD[s["weekday"]]}): "{s["day"]}" · "{s["line"]}"' + (f' · {s["foot"]}' if foot else ''))
    print('   Skift ved midnat i dansk tid (krav 15–16):')
    for when, want in EDGES:
        s = pg.evaluate("t=>window.crmFriday.state(new Date(t))", when + 'Z')
        check(WD[s['weekday']] == want, f'{when}Z → {WD[s["weekday"]]} (forventet {want})')
    ctxA.close()

    print('2) Skjult som standard – ny profil (krav 4–6):')
    ctxA, pg = browser(ADMIN, when=z('2026-11-04T11:00:00'))
    cards = pg.eval_on_selector_all('#homeLayout>[data-hcard]', 'x=>x.filter(e=>e.offsetParent!==null).map(e=>e.dataset.hcard)')
    check('friday' not in cards and pg.locator(card).count() == 1 and not pg.is_visible(card), f'Kortet findes, men vises ikke ({cards})')
    check(pg.locator(card + ' > .crm-hc-new').count() == 0 and not pg.is_visible('.crm-hl-notes [data-role=notice]'), 'Intet "Nyt"-mærke og ingen besked øverst')
    check(cards == ['period', 'progress', 'noowner', 'missing', 'topcust',   # #244: Uden serviceansvarlig (#339: Dine opgaver står fast i toppen)
                    'pricerise',   # #329: Cisco-prisstigning
                    'act_r', 'act_s', 'quotes', 'forecast', 'targets', 'fun'], 'De øvrige kort står som før (krav 24)')
    pg.click('#homeCustomize'); pg.wait_for_timeout(300)
    hb = pg.inner_text('.crm-hl-hidden')
    check('Skjulte kort (1)' in hb and 'Snart fredag' in hb and pg.get_attribute('.crm-hl-hidden [data-hc-show="friday"]', 'aria-label') == 'Vis Snart fredag',
          'Tilpas siden → Skjulte kort: "Snart fredag" med Vis')
    pg.click('.crm-hl-hidden [data-hc-show="friday"]'); pg.wait_for_timeout(200)
    order = pg.eval_on_selector_all('#homeLayout>[data-hcard]', 'x=>x.filter(e=>e.offsetParent!==null).map(e=>e.dataset.hcard)')
    check(order[-1] == 'friday' and pg.inner_text(f'{card} .crm-hc-name') == 'Snart fredag' and pg.locator(f'{card} .crm-hc-newtag:visible').count() == 0,
          'Vis: kortet står nederst med navnet "Snart fredag" i bjælken, uden "Nyt"')
    check(pg.evaluate("s=>[...document.querySelector(s).children].filter(e=>!e.classList.contains('crm-hc-bar')).every(e=>e.inert)", card),
          'Under tilpasning er kortets indhold utilgængeligt som de andre kort')
    pg.click('.crm-hl-msg [data-hl=reset]'); pg.wait_for_timeout(200)
    check(not pg.is_visible(card) and 'Snart fredag' in pg.inner_text('.crm-hl-hidden'), 'Gendan standard skjuler kortet igen')
    pg.click('.crm-hl-hidden [data-hc-show="friday"]'); pg.click('.crm-hl-msg [data-hl=done]'); pg.wait_for_timeout(700)
    L = layout(ADMIN)
    check(L['saved'] and 'friday' not in L['hidden'] and L['order'][-1] == 'friday', 'Færdig: valget gemmes på profilen (krav 7)')
    pg.reload(); pg.wait_for_timeout(2000)
    t = txt(pg)
    check(pg.is_visible(card) and t['h'] == 'Snart fredag' and t['day'] == 'Onsdag' and t['line'] == LINES['Onsdag'] and t['level'] == '0.45'
          and t['beer'] and t['alt'] == 'Ølglas på kontorbord, halvt fyldt', f'Efter genindlæsning: onsdagens kort ({t["day"]}, {t["alt"]})')
    w = pg.eval_on_selector(card, 'e=>e.getBoundingClientRect().width'); gl = pg.eval_on_selector('#homeLayout', 'e=>e.getBoundingClientRect().width')
    sv = pg.eval_on_selector(card + ' svg', 'e=>[e.getBoundingClientRect().width,e.getBoundingClientRect().height]')
    check(sv == [132, 172], f'Billedet 132 × 172 px (tillæg 2) ({sv})')
    check(abs(w - gl) < 2, f'Alene på sin række fylder det halve kort rækken som de andre halve kort ({w:.0f} af {gl:.0f} px)')
    # flyt og skjul
    pg.click('#homeCustomize'); pg.wait_for_timeout(300)
    for _ in range(3): pg.click(f'{card} > .crm-hc-bar [data-hc=up]'); pg.wait_for_timeout(80)
    pg.click('.crm-hl-msg [data-hl=done]'); pg.wait_for_timeout(700)
    L = layout(ADMIN); vis = [k for k in L['order'] if k not in L['hidden']]
    check(vis[-4] == 'friday', f'Flyt: pladsen gemmes ({vis[-5:]})')
    pg.click('#homeCustomize'); pg.wait_for_timeout(300); pg.click(f'{card} > .crm-hc-bar [data-hc=hide]'); pg.click('.crm-hl-msg [data-hl=done]'); pg.wait_for_timeout(700)
    check('friday' in layout(ADMIN)['hidden'] and not pg.is_visible(card), 'Skjul + Færdig: kortet er væk igen og gemt som skjult')
    show(pg)
    check(pg.is_visible(card), 'Vis igen')
    pg.locator(card).screenshot(path='shots/home_227_onsdag.png')

    print('3) Tilgængelighed og skrift (krav 3 og 17–22):')
    a11y = pg.locator(card).aria_snapshot()
    check(pg.evaluate("s=>{const c=document.querySelector(s);return !c.querySelector('a,button,input,select,textarea,[tabindex]')&&!c.hasAttribute('tabindex')&&!c.closest('[aria-live]')&&!c.querySelector('[aria-live],[role=status],[role=alert]')}", card),
          'Intet klik, ingen fokusplads og ingen oplæsning i kortet')
    check(pg.evaluate("s=>{const v=document.querySelector(s+' svg');return v.getAttribute('role')==='img'&&v.getAttribute('focusable')==='false'}", card) and 'img "Ølglas på kontorbord, halvt fyldt"' in a11y,
          f'Billedet har en kort beskrivelse til skærmlæsere')
    fonts = pg.evaluate("s=>['h3','.crm-friday-day','.crm-friday-line'].map(x=>getComputedStyle(document.querySelector(s+' '+x)).fontFamily)", card)
    check(all(f.startswith('Inter') for f in fonts), f'Overskrift, dag og linje er Inter ({fonts[0]})')
    cols = pg.evaluate("s=>{const c=document.querySelector(s);return [getComputedStyle(c).backgroundColor,...['h3','.crm-friday-day','.crm-friday-line'].map(x=>getComputedStyle(c.querySelector(x)).color)]}", card)
    rs = [ratio(fg, cols[0]) for fg in cols[1:]]
    check(min(rs) >= 4.5, f'Tekstkontrast mindst 4,5:1 ({", ".join(f"{r:.1f}" for r in rs)})')
    print('   Grafikkontrast pr. dag (krav 22):')
    for when, day, foot, level in WEEK:   # samme side, uret sat til hver dag – billedet tegnes igen
        pg.clock.set_fixed_time(z(when)); pg.evaluate('window.crmFriday.fill()'); pg.wait_for_timeout(100)
        n, worst, n_out = graphic_contrast(pg, card)
        what = 'bærbarens' if level is None else 'glassets'
        check(n > 300 and worst and worst['r'] >= 3,
              f'{WD[WEEK.index((when, day, foot, level))]}: {what} omrids mindst 3:1 mod de faktiske flader ({n} målepunkter, {n_out} omrids, laveste {worst["r"]:.2f}:1 ved ({worst["x"]}, {worst["y"]}) mod rgb{tuple(worst["bg"])})' if worst else f'{day}: omridset findes')
    pg.clock.set_fixed_time(z(WEEK[2][0])); pg.evaluate('s=>{const c=document.querySelector(s);c.dataset.day="";window.crmFriday.fill()}', card)   # onsdag: glasset
    # kontrolmåling: målingen opdager et for svagt omrids (det tidligere grey-500 ved 45 %)
    pg.evaluate("s=>document.querySelectorAll(s+' svg [data-f227=outline]').forEach(e=>{e.setAttribute('stroke-opacity','.45')})", card)
    n, worst, _ = graphic_contrast(pg, card)
    check(worst and worst['r'] < 3, f'Kontrol: et omrids ved 45 % opdages som for svagt ({worst["r"]:.2f}:1)' if worst else 'Kontrol: målingen virker')
    pg.evaluate('s=>{const c=document.querySelector(s);c.dataset.day="";window.crmFriday.fill()}', card)
    # kontrol (review AFL-232-9): et afgrænset, synligt stykke (y 60–70) gøres næsten gennemsigtigt – målingen skal fange netop det
    pg.evaluate('s=>{const c=document.querySelector(s);c.dataset.day="";window.crmFriday.fill()}', card)
    pg.evaluate(WEAKEN_JS, card)
    n, worst, _ = graphic_contrast(pg, card)
    bad = [x for x in graphic_contrast.last['res'] if x['r'] < 3]
    check(n > 300 and worst and worst['r'] < 3 and bad and all(59 <= x['y'] <= 71 and x['el'] == 0 for x in bad),
          f'Kontrol: et svagt, synligt stykke af kanten (y 60–70) opdages, selv om resten er i orden ({len(bad)} af {n} målepunkter under 3:1, laveste {worst["r"]:.2f}:1)' if worst else 'Kontrol: målingen virker')
    pg.evaluate('s=>{const c=document.querySelector(s);c.dataset.day="";window.crmFriday.fill()}', card)
    ctxA.close()

    print('4) Fredag og weekend – billede, label og Caveat (krav 12–14 og 17):')
    ctxA, pg = browser(ADMIN, when=z('2026-11-06T22:58:00'))
    t = txt(pg)
    check(t['day'] == 'Så er det fredag!' and t['foot'] == 'Fredag' and t['foam'] and t['label'] and t['svgtext'] == 'Så er det fredag!' and t['alt'] == 'Fyldt ølglas med skum på kontorbord',
          f'Fredag: fuldt glas med skum og label "Så er det fredag!" ({t["svgtext"]})')
    pg.evaluate('document.fonts.ready'); pg.wait_for_timeout(300)
    check(pg.evaluate("document.fonts.check('700 16px Caveat')") and pg.evaluate("[...document.fonts].some(f=>f.family.replace(/['\"]/g,'')==='Caveat'&&f.status==='loaded')"),
          'Caveat er indlæst fra programmets egen fil')
    tf = pg.evaluate("s=>getComputedStyle(document.querySelector(s+' svg text')).fontFamily", card)
    check('Caveat' in tf, f'Labelen i billedet bruger Caveat ({tf})')
    a11y = pg.locator(card).aria_snapshot()
    check(a11y.count('Så er det fredag!') == 1 and 'img "Fyldt ølglas med skum på kontorbord"' in a11y, f'Teksten i billedet læses ikke op særskilt (kun dagens overskrift) {a11y!r}')
    pg.locator(card).screenshot(path='shots/home_227_fredag.png')
    print('   Midnat med åben side:')
    pg.clock.run_for(3 * 60 * 1000); pg.wait_for_timeout(200)
    t = txt(pg)
    check(t['day'] == 'Out of office' and t['foot'] == 'Lørdag' and t['laptop'] and not t['glass'] and t['svgtext'] == 'Out of | office'
          and t['alt'] == 'Lukket bærbar med en seddel på kontorbord' and t['line'] == LINES['Out of office'],
          f'Kl. 00.00 lørdag skifter kortet selv til "Out of office" med lukket bærbar og seddel ({t["day"]}, {t["foot"]})')
    a11y = pg.locator(card).aria_snapshot()
    check('Out of |' not in a11y and a11y.count('Out of office') == 1, f'Sedlens tekst læses ikke op særskilt {a11y!r}')
    pg.locator(card).screenshot(path='shots/home_227_weekend.png')
    n, worst, _ = graphic_contrast(pg, card)
    check(n > 300 and worst and worst['r'] >= 3, f'Grafikkontrast efter dagsskiftet: bærbarens omrids mindst 3:1 ({n} målepunkter, laveste {worst["r"]:.2f}:1)' if worst else 'Grafikkontrast: bærbarens omrids findes')
    print('   Tilbagevenden til fanen:')
    pg.clock.pause_at(z('2026-11-09T07:30:00'))   # tiden springer frem (fanen har været i baggrunden) – uden at køre ventende timere
    before = txt(pg)['day']
    pg.evaluate("document.dispatchEvent(new Event('visibilitychange'))"); pg.wait_for_timeout(200)
    t = txt(pg)
    check(t['day'] == 'Mandag' and t['level'] == '0' and t['glass'] and not t['beer'] and t['alt'] == 'Tomt ølglas på kontorbord',
          f'Tilbage på fanen mandag morgen: tomt glas ({before} → {t["day"]})')
    check(not pg.errs, f'Ingen JS-fejl ({pg.errs[:2]})')
    ctxA.close()

    print('5) Sommer- og vintertid med åben side (krav 15):')
    for start, until, want, what in (('2026-03-29T00:30:00', '2026-03-29T21:59:00', 'Mandag', 'sommertid'), ('2026-10-24T23:30:00', '2026-10-25T22:59:00', 'Mandag', 'vintertid')):
        ctxA, pg = browser(ADMIN, when=z(start))
        d0 = txt(pg)['foot']
        pg.clock.fast_forward(int((z(until) - z(start)).total_seconds() * 1000)); pg.wait_for_timeout(100)   # som en pc i dvale: ventende timere køres én gang
        mid = txt(pg)['foot']
        pg.clock.run_for(65 * 1000); pg.wait_for_timeout(200)
        t = txt(pg)
        check(d0 == 'Søndag' and mid == 'Søndag' and t['day'] == want, f'Skiftet til {what}: hele søndagen "Out of office", mandag kl. 00.00 dansk tid ({d0} → {mid} → {t["day"]})')
        ctxA.close()
    print('   PC\'ens tidszone:')
    ctxA, pg = browser(ADMIN, when=z('2026-11-06T23:30:00'), tz='America/New_York')
    t = txt(pg)
    check(t['day'] == 'Out of office' and t['foot'] == 'Lørdag', f'En pc i en anden tidszone følger stadig dansk tid (New York: fredag aften → dansk lørdag) ({t["foot"]})')
    ctxA.close()

    print('6) Profil med gemt layout fra før kortet (krav 4 og 6):')
    with sqlite3.connect('renewals.db') as c:
        c.execute("INSERT INTO user_prefs(employee_id,key,value) VALUES(?,?,?) ON CONFLICT(employee_id,key) DO UPDATE SET value=excluded.value",
                  (emps[REN], 'layout.home', json.dumps({'order': ['quotes', 'tasks', 'period', 'progress', 'noowner', 'missing', 'topcust', 'pricerise', 'act_r', 'act_s', 'forecast', 'targets', 'fun'], 'hidden': ['targets'], 'new_since': {}})))
    ctxB, pb = browser(REN, when=z('2026-11-05T11:00:00'))
    check(pb.locator(card).count() == 1 and not pb.is_visible(card) and pb.locator('.crm-hc-new').count() == 0 and not pb.is_visible('.crm-hl-notes [data-role=notice]'),
          'Kortet er skjult, uden "Nyt" og uden besked')
    vis = pb.eval_on_selector_all('#homeLayout>[data-hcard]', 'x=>x.filter(e=>e.offsetParent!==null).map(e=>e.dataset.hcard)')
    check(vis[0] == 'quotes' and 'targets' not in vis, f'Brugerens eget layout er uændret ({vis[:2]})')
    show(pb)
    t = txt(pb)
    check(pb.is_visible(card) and t['day'] == 'Torsdag' and t['level'] == '0.72' and t['alt'] == 'Ølglas på kontorbord, næsten fuldt', f'Slået til: torsdagens kort ({t["day"]})')
    check(layout(REN)['saved'] and 'friday' not in layout(REN)['hidden'] and 'targets' in layout(REN)['hidden'], 'Gemt på Bos profil; Bos andre valg er bevaret')
    ctxB.close()

    print('7) "Se som …" (krav 7):')
    ctxV, pv = browser(ADMIN, when=z('2026-11-05T11:00:00'))
    call('POST', '/api/me/layout', {'page': 'home', 'reset': True}, ADMIN)
    call('POST', '/api/auth/view-as', {'employee_id': emps[REN]}, ADMIN); pv.reload(); pv.wait_for_timeout(2000)
    check(pv.is_visible(card) and txt(pv)['day'] == 'Torsdag', 'Administratoren ser Bos side – med kortet, som Bo har slået til')
    check(pv.get_attribute('#homeCustomize', 'aria-disabled') == 'true', 'Tilpas siden er låst ("Kun visning")')
    st = call('POST', '/api/me/layout', {'page': 'home', 'order': layout(REN)['order'], 'hidden': ['friday']}, ADMIN)[0]
    check(st == 403 and 'friday' not in layout(REN)['hidden'], f'Intet kan ændres under "Se som …" ({st})')
    call('POST', '/api/auth/view-as/stop', {}, ADMIN); pv.reload(); pv.wait_for_timeout(2000)
    check(not pv.is_visible(card), 'Efter "Se som …": administratorens egen side (kortet skjult)')
    ctxV.close()

    print('8) EA – Min side (krav 2):')
    ctxE, pe = browser(EAU, when=z('2026-11-06T11:00:00'))
    ec = '#crmEaFridayCard'
    check(pe.is_visible('#crmEaHome') and pe.locator(ec).count() == 1 and not pe.is_visible(ec) and pe.locator('.crm-hc-new').count() == 0, 'Kortet findes på EA – Min side og er skjult, uden "Nyt"')
    show(pe, 'ea_friday')
    t = txt(pe, ec)
    check(pe.is_visible(ec) and t['day'] == 'Så er det fredag!' and t['foam'], f'Slået til på EA – Min side: fredagens kort ({t["day"]})')
    pe.reload(); pe.wait_for_timeout(2000)
    check(pe.is_visible(ec) and layout(EAU, 'ea')['saved'] and 'friday' in layout(EAU, 'home')['hidden'], 'Gemt for EA – Min side; Min uge er uændret (hver side for sig)')
    eo = pe.eval_on_selector_all('#crmEaLayout>[data-hcard]', 'x=>x.filter(e=>e.offsetParent!==null).map(e=>e.dataset.hcard)')
    check(eo[-1] == 'ea_friday' and 'ea_joke' in eo, f'Øvrige EA-kort uændrede ({eo})')
    check(not pe.errs, f'Ingen JS-fejl ({pe.errs[:2]})')
    ctxE.close()

    print('9) 375 px (krav 23):')
    call('POST', '/api/me/layout', {'page': 'home', 'order': layout(ADMIN)['order'], 'hidden': []}, ADMIN)
    ctxM, pm = browser(ADMIN, 375, 800, when=z('2026-11-07T11:00:00'))
    pm.locator(card).scroll_into_view_if_needed(); pm.wait_for_timeout(200)
    w = pm.eval_on_selector(card, 'e=>e.getBoundingClientRect().width'); gl = pm.eval_on_selector('#homeLayout', 'e=>e.getBoundingClientRect().width')
    sv = pm.eval_on_selector(card + ' svg', 'e=>[e.getBoundingClientRect().width,e.getBoundingClientRect().height]')
    fs = pm.eval_on_selector(card + ' .crm-friday-day', 'e=>getComputedStyle(e).fontSize')
    check(abs(w - gl) < 2 and sv == [104, 135] and fs == '18px', f'Fuld bredde, mindre billede (104 × 135) og overskrift 18 px ({w:.0f}/{gl:.0f}, {sv}, {fs})')
    check(pm.evaluate('document.documentElement.scrollWidth') <= 375, 'Ingen vandret rulning')
    check(txt(pm)['day'] == 'Out of office' and txt(pm)['foot'] == 'Lørdag', 'Lørdag: Out of office')
    pm.locator(card).screenshot(path='shots/home_227_375.png')
    check(not pm.errs, f'Ingen JS-fejl ({pm.errs[:2]})')
    ctxM.close()
    check(not external, f'Ingen hentning fra nettet ({external[:3]})')
    call('POST', '/api/me/layout', {'page': 'home', 'reset': True}, ADMIN)
    br.close()

print('\nResultat:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
