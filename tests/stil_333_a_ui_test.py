"""#333 PR A (v1.64.0): ny stil – fælles byggeklodser, menu B og baggrund (hovedbeskrivelsen på #333 er specifikationen).
Kontrollerer i brugerfladen:
 1) Menu B: hvert menupunkt har en farvet firkant 24×24 med et lokalt stregikon (aria-hidden), farve og ikon efter specifikationen,
    ingen tal 1–2–3, samme navne og rækkefølge, aktiv side (aria-current), Min menu skjuler stadig punktet, ingen afskåret tekst.
 2) Tastatur: hvid fokusring på den mørke menu og i den mørke top / kassehovedet.
 3) Kasser: hvid flade, 1 px kant, let skygge, 8 px hjørner; kassehoved i grå 800 med hvid titel, ikon 32×32 i kassens farve og
    4 px farvestreg; omvendte farver på skifteknapper.
 4) Mørk top: grå 800, opgavekort med 8 % hvid flade, farvet mærke og venstrestreg, hvide tal; tæller 0 vises som 0.
 5) De fire statuskort (periodekortene) i Fornyelsesoverblikket: hvide med farvet top og fremdriftsbjælke – samme tal som før.
 6) Søjler: 28 px, runde hjørner, lyst spor, 2 px mellemrum; prognosesøjle med total 12 over søjlen og "nu"; tom prognose uden fejl.
 7) Kontrast beregnet af sidens faktiske farver: hvid på grå 800 og blå 700, grå 200 på grå 800, mærker mindst 4,5:1, tekst ≥ 12 px.
 8) 375 px: skuffen viser ikonerne, ingen vandret rulning. Login-siden bruger ikke den nye stil.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE STIL A/S; Anna = administrator, Bo = Renewal). Kør fra repo-roden: python tests/stil_333_a_ui_test.py"""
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
ADMIN, REN = 'Anna', 'Bo'
T = datetime.date.today()

# Specifikationen (krav 6): ikon og farve pr. menupunkt. Kildevisningerne under Fornyelser/Subscriptions er ikke nævnt og får
# kildeikonet i grå (fortolkning, nævnt i PR'en).
SPEC = {'#homePanel': ('home', 'teal'), '#renewalPanel': ('list', 'blue'), '#subPanel': ('arrows', 'blue'), '#eaPanel': ('search', 'teal'),
        '#customerPanel': ('person', 'teal'), '#eaaPanel': ('person', 'teal'), '#createPanel': ('upload', 'teal'),
        '#servicePanel': ('list', 'orange'), '#managePanel': ('check', 'green'), '#basketPanel': ('doc', 'grey'),
        '#hwcalcPanel': ('calc', 'grey'), '#settingsPanel': ('gear', 'grey')}
SUBS = ['#pmcPanel', '#ciscoServicePanel', '#ciscoLicensePanel', '#qsPanel', '#subSheetPanel', '#ciscoSubPanel']
ORDER = ['#homePanel', '#renewalPanel', '#pmcPanel', '#ciscoServicePanel', '#ciscoLicensePanel', '#qsPanel', '#subPanel', '#subSheetPanel',
         '#ciscoSubPanel', '#eaPanel', '#customerPanel', '#createPanel@renewal', '#servicePanel@renewal', '#managePanel@renewal', '#basketPanel',
         '#eaaPanel', '#createPanel@ea', '#servicePanel@ea', '#managePanel@ea', '#hwcalcPanel', '#settingsPanel']
NAMES = ['Min uge', 'Fornyelsesoverblik', 'PMC-ark', 'Cisco Service', 'Cisco Licenser', 'QS-liste', 'Subscriptions-overblik', 'Subscriptions-ark',
         'Cisco Subscriptions', 'EA Opportunity Finder', 'Kundekartotek', 'Opret tilbud', 'Servicelinjer', 'Gemte tilbud', 'Gentegningskladder',
         'EA-kunder (test)', 'Opret EA-tilbud', 'EA-linjer', 'Gemte EA-tilbud', 'Beregning HW Support', 'Indstillinger']
TOK = {'teal': '--color-teal-500', 'blue': '--color-blue-500', 'orange': '--color-orange-500', 'green': '--color-green-500',
       'grey': '--color-grey-500', 'yellow': '--color-yellow-500', 'red': '--color-red-500'}

# Kontrast (WCAG) – farverne læses fra siden
JS_LUM = """window.__c=(()=>{const p=s=>{const m=s.match(/[\\d.]+/g).map(Number);if(s.startsWith('color(')){return [m[0]*255,m[1]*255,m[2]*255,m.length>3?m[3]:1]}return [m[0],m[1],m[2],m.length>3?m[3]:1]};
 const hex=h=>{h=h.trim().replace('#','');return [parseInt(h.slice(0,2),16),parseInt(h.slice(2,4),16),parseInt(h.slice(4,6),16),1]};
 const L=c=>{const f=v=>{v/=255;return v<=0.03928?v/12.92:Math.pow((v+0.055)/1.055,2.4)};return 0.2126*f(c[0])+0.7152*f(c[1])+0.0722*f(c[2])};
 const over=(fg,bg)=>[0,1,2].map(i=>fg[i]*fg[3]+bg[i]*(1-fg[3])).concat(1);
 const ratio=(a,b)=>{const x=L(a),y=L(b);return (Math.max(x,y)+0.05)/(Math.min(x,y)+0.05)};
 // baggrund: gå op gennem forældrene og læg halvgennemsigtige flader oven på hinanden
 const bgOf=el=>{const st=[];for(let n=el;n&&n.nodeType===1;n=n.parentElement){const c=p(getComputedStyle(n).backgroundColor);if(c[3]>0){st.push(c);if(c[3]>=1)break}}
  let b=[255,255,255,1];for(let i=st.length-1;i>=0;i--)b=over(st[i],b);return b};
 const tok=n=>hex(getComputedStyle(document.documentElement).getPropertyValue(n));
 return {p,hex,ratio,bgOf,tok,el:(el)=>{const c=p(getComputedStyle(el).color),b=bgOf(el);return ratio(over(c,b),b)}}})();"""

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal', 'ea'], 'is_admin': True}, ADMIN)
call('POST', '/api/users/access', {'id': emps[REN], 'teams': ['renewal'], 'is_admin': False, 'reset': True}, ADMIN)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
def svc(n):
    return {'Product /Offer Name': 'C9300-24P', 'Subscription ID/Contract Number': '7%07d' % n, 'Status': 'ACTIVE',
            'End Date': (T + datetime.timedelta(days=20 + n)).strftime('%d-%b-%Y'), 'PAK/Serial Number': 'FOCS%04d' % n, 'Instance Number': str(733300 + n),
            'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT', 'End Customer ID': '333', 'End Customer Name': 'TESTKUNDE STIL A/S',
            'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
for i, n in enumerate(range(1, 4)): ws.write_row(5 + i, 0, [svc(n).get(h, '') for h in HDR])
wb.close()
st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': 'svc.xlsx'})
st2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'}, ADMIN)
check(st == 200 and st2 == 200, f'CCW-R-eksport med 3 opdigtede linjer indlæst ({st}/{st2})')

os.makedirs('shots', exist_ok=True)
with sync_playwright() as p:
    br = p.chromium.launch(); pg = crm_login.browser_page(br, viewport={'width': 1500, 'height': 1000})
    errs = []
    pg.on('pageerror', lambda e: errs.append(str(e)))
    def use(profile, hash_=''):
        pg.goto(B + '/' + hash_); pg.evaluate(f"localStorage.setItem('crm_me',{json.dumps(profile)})"); pg.reload(); pg.wait_for_timeout(1500)
        pg.evaluate(JS_LUM)
    use(ADMIN, '#homePanel')

    print('1) Menu B:')
    items = pg.evaluate("""[...document.querySelectorAll('.sidebar a.nav-item')].filter(a=>a.offsetParent!==null).map(a=>{const i=a.querySelector(':scope>.crm-ni'),
      r=i?i.getBoundingClientRect():null,u=i&&i.querySelector('use');return {k:a.getAttribute('href')+(a.dataset.qkind?'@'+a.dataset.qkind:''),href:a.getAttribute('href'),
      name:a.querySelector('b').textContent.trim(),ico:u?u.getAttribute('href'):'',hidden:i?i.getAttribute('aria-hidden'):null,tone:i?i.dataset.tone:'',
      first:a.firstElementChild===i,w:r?r.width:0,h:r?r.height:0,bg:i?getComputedStyle(i).backgroundColor:'',step:a.querySelectorAll('.crm-step').length,
      txt:a.innerText.trim(),cut:a.scrollWidth>a.clientWidth+1}})""")
    check([i['k'] for i in items] == ORDER, f'Samme punkter i samme rækkefølge ({len(items)} synlige punkter)')
    check([i['name'] for i in items] == NAMES, 'Samme navne på alle punkter')
    check(all(i['ico'] and i['hidden'] == 'true' and i['first'] for i in items), 'Hvert punkt har et ikon forrest med aria-hidden="true"')
    check(all(abs(i['w'] - 24) < .6 and abs(i['h'] - 24) < .6 for i in items), f'Ikonfirkanten er 24×24 ({sorted({(round(i["w"]), round(i["h"])) for i in items})})')
    wrong = [i['k'] for i in items if (SPEC.get(i['href']) or (('source', 'grey') if i['href'] in SUBS else None)) != (i['ico'].replace('#crmi-', ''), i['tone'])]
    check(not wrong, f'Ikon og farve efter specifikationen (hus/teal, liste/blå, pile/blå, lup/teal, person/teal, upload/teal, liste/orange, flueben/grøn, dokument/grå, lommeregner/grå, tandhjul/grå) {wrong}')
    badbg = [i['k'] for i in items if pg.evaluate(f"(()=>{{const t=__c.tok('{TOK[i['tone']]}'),c=__c.p({json.dumps(i['bg'])});return t.slice(0,3).every((v,j)=>Math.abs(v-c[j])<2)}})()") is not True]
    check(not badbg, f'Firkantens farve er Atea-tokenet for farven {[(k, [i["bg"] for i in items if i["k"] == k]) for k in badbg]}')
    check(all(i['step'] == 0 and not re.match(r'^[123]\b', i['txt']) for i in items), 'Menutallene 1–2–3 er væk')
    check(pg.evaluate("[...document.querySelectorAll('#crmIcons symbol')].every(s=>!s.querySelector('image,script,foreignObject'))&&!document.querySelector('.sidebar .crm-ni use[href^=\"http\"]')"),
          'Ikonerne er lokale stregtegninger (ingen eksterne billeder)')
    check(not [i['k'] for i in items if i['cut']], f'Ingen menutekst er skåret af ({[i["k"] for i in items if i["cut"]]})')
    pg.screenshot(path='shots/stil_333_a_menu.png', clip={'x': 0, 'y': 0, 'width': 260, 'height': 1000})
    pg.click('.sidebar a.nav-item[href="#renewalPanel"]'); pg.wait_for_timeout(900)
    check(pg.get_attribute('.sidebar a.nav-item[href="#renewalPanel"]', 'aria-current') == 'page'
          and pg.locator('.sidebar a.nav-item.active').count() == 1, 'Aktiv side markeres som før (aria-current)')
    st, _ = call('POST', '/api/me/menu', {'hidden': ['eaPanel']}, ADMIN)
    use(ADMIN, '#homePanel')
    check(st == 200 and pg.locator('.sidebar a.nav-item[href="#eaPanel"]').evaluate('a=>a.offsetParent===null')
          and pg.locator('.sidebar a.nav-item[href="#renewalPanel"] .crm-ni').count() == 1, f'Min menu skjuler stadig et punkt med ikonet ({st})')
    call('POST', '/api/me/menu', {'reset': True}, ADMIN)
    use(ADMIN, '#homePanel')

    print('2) Tastatur og fokus på mørk bund:')
    pg.focus('.sidebar a.nav-item[href="#homePanel"]'); pg.keyboard.press('Tab'); pg.wait_for_timeout(150)
    f = pg.evaluate("(()=>{const a=document.activeElement,s=getComputedStyle(a);return {href:a.getAttribute('href'),c:s.outlineColor,w:s.outlineWidth,st:s.outlineStyle}})()")
    check(f['href'] == '#renewalPanel' and f['c'] == 'rgb(255, 255, 255)' and f['st'] == 'solid' and float(f['w'][:-2]) >= 2,
          f'Tab går til næste menupunkt med hvid fokusring ({f})')

    print('3–6) Byggeklodserne på en testflade:')
    pg.evaluate("""(()=>{const U=CRM_UI,w=document.createElement('div');w.id='t333';w.className='crm-page';w.style.cssText='padding:16px';
      const tones=['orange','blue','teal','green','yellow','red'],ic=['person','chart','filter','target','trophy','alert'];
      w.innerHTML='<div class="crm-top" id="t333top"><h2>Testside</h2><p class="crm-sub" id="t333sub">Undertitel</p><div class="crm-tabs" id="t333tabs"></div><div class="crm-cards" id="t333cards"></div></div>'+
       '<div class="crm-cards" id="t333p"></div>'+
       tones.map((t,i)=>'<section class="crm-box" data-tone="'+t+'" id="t333b'+t+'">'+U.boxHead({tone:t,icon:ic[i],title:'Kasse '+t,tools:'<button type="button" aria-pressed="true">Antal</button><button type="button" aria-pressed="false">Værdi</button>'})+'<div class="crm-box-body"><p>Indhold</p></div></section>').join('')+
       '<div id="t333bar">'+U.stackBar([{n:4,tone:'green',label:'Booket'},{n:2,tone:'orange',label:'Udestående'},{n:1,tone:'red',label:'Fravalgt'}],{max:10,label:'Kvartalet'})+'</div>'+
       '<div id="t333bar0">'+U.stackBar([],{label:'Tom'})+'</div>'+
       '<div id="t333col">'+U.colChart([{label:'nov.',now:true,parts:[{n:4,tone:'green',label:'Booket'},{n:6,tone:'orange',label:'Udestående'},{n:2,tone:'red',label:'Fravalgt'}]},{label:'dec.',parts:[{n:3,tone:'orange',label:'Udestående'}]}],{label:'Prognose'})+'</div>'+
       '<div id="t333col0">'+U.colChart([],{label:'Tom prognose'})+U.colChart([{label:'jan.',parts:[]}])+'</div>';
      document.querySelector('main').prepend(w);
      U.tabs(document.getElementById('t333tabs'),{items:[{key:'a',label:'Mine',count:0},{key:'b',label:'Teamets',count:12}],active:'a',onChange:()=>{}});
      U.cards(document.getElementById('t333cards'),{active:null,onToggle:()=>{},items:[{key:'x',n:0,title:'Tom liste',tag:'Haster',tone:'orange'},{key:'y',n:7,title:'Flere rækker',tag:'Info',tone:'teal'}]});
      U.periodCards(document.getElementById('t333p'),{m:{basis:10,booked:4,declined:1,missing:5,none:3,in_progress:2,booked_percent:40,done_percent:50},unit:'linjer',active:null,onToggle:()=>{}});
      window.scrollTo(0,0)})()""")
    pg.wait_for_timeout(300)
    bx = pg.evaluate("""['orange','blue','teal','green','yellow','red'].map(t=>{const b=document.getElementById('t333b'+t),h=b.querySelector('.crm-box-head'),i=h.querySelector('.crm-box-ico'),ti=h.querySelector('.crm-box-title'),
      sb=getComputedStyle(b),sh=getComputedStyle(h),si=getComputedStyle(i),r=i.getBoundingClientRect(),on=h.querySelector('[aria-pressed=true]'),off=h.querySelector('[aria-pressed=false]');
      return {t,bg:sb.backgroundColor,bw:sb.borderTopWidth,rad:sb.borderTopLeftRadius,shadow:sb.boxShadow,hbg:sh.backgroundColor,stripe:sh.borderBottomWidth,stripeC:sh.borderBottomColor,
       ibg:si.backgroundColor,iw:r.width,ih:r.height,ihid:i.getAttribute('aria-hidden'),tc:getComputedStyle(ti).color,tag:ti.tagName,
       on:[getComputedStyle(on).backgroundColor,getComputedStyle(on).color],off:[getComputedStyle(off).backgroundColor,getComputedStyle(off).color]}})""")
    G800 = pg.evaluate("__c.tok('--color-grey-800').slice(0,3)")
    rgb = lambda s: [round(float(v)) for v in re.findall(r'[\d.]+', s)[:3]]
    tokrgb = lambda n: pg.evaluate(f"__c.tok('{n}').slice(0,3)")
    check(all(x['bg'] == 'rgb(255, 255, 255)' and x['bw'] == '1px' and x['rad'] == '8px' and x['shadow'] != 'none' for x in bx),
          'Kasserne: hvid flade, 1 px kant, 8 px hjørner og let skygge')
    check(all(rgb(x['hbg']) == G800 and x['tc'] == 'rgb(255, 255, 255)' and x['tag'] == 'H3' for x in bx), 'Kassehovedet er grå 800 med hvid titel (h3)')
    check(all(x['stripe'] == '4px' and rgb(x['stripeC']) == tokrgb(TOK[x['t']]) and rgb(x['ibg']) == tokrgb(TOK[x['t']]) for x in bx),
          'Farvestreg 4 px og ikonfirkant i kassens farve (orange, blå, teal, grøn, gul, rød)')
    check(all(abs(x['iw'] - 32) < .6 and abs(x['ih'] - 32) < .6 and x['ihid'] == 'true' for x in bx), 'Ikonet i kassehovedet er 32×32 og aria-hidden')
    check(all(x['on'] == ['rgb(255, 255, 255)', 'rgb(31, 35, 37)'] and x['off'][1] == 'rgb(255, 255, 255)' for x in bx),
          'Skifteknapper i hovedet har omvendte farver (valgt = hvid med mørk tekst)')
    top = pg.evaluate("""(()=>{const t=document.getElementById('t333top'),cs=[...t.querySelectorAll('.crm-card')];return {bg:getComputedStyle(t).backgroundColor,
      h2:getComputedStyle(t.querySelector('h2')).color,cards:cs.map(c=>{const s=getComputedStyle(c);return {bg:s.backgroundColor,bl:s.borderLeftWidth,blc:s.borderLeftColor,
       n:c.querySelector('.crm-card-n').textContent,nc:getComputedStyle(c.querySelector('.crm-card-n')).color,tone:c.dataset.tone}}),tab0:t.querySelector('.crm-count').textContent}})()""")
    check(rgb(top['bg']) == G800 and top['h2'] == 'rgb(255, 255, 255)', 'Toppen er grå 800 med hvid titel')
    a8 = [float(re.findall(r'[\d.]+', c['bg'])[-1]) for c in top['cards']]
    check(all(abs(a - .08) < .011 for a in a8) and all(c['nc'] == 'rgb(255, 255, 255)' for c in top['cards']),
          f'Opgavekortene har 8 % hvid flade og hvide tal ({a8})')
    check([c['bl'] for c in top['cards']] == ['4px', '4px'] and rgb(top['cards'][0]['blc']) == tokrgb('--color-orange-500') and rgb(top['cards'][1]['blc']) == tokrgb('--color-teal-500'),
          'Opgavekortene har venstrestreg i kortets farve')
    check(top['cards'][0]['n'] == '0' and top['tab0'] == '0', f'Tom liste med tæller 0 viser stadig 0 (kort {top["cards"][0]["n"]!r}, fane {top["tab0"]!r})')
    pc = pg.evaluate("""[...document.querySelectorAll('#t333p .crm-card')].map(c=>{const s=getComputedStyle(c),b=c.querySelector('.crm-card-bar'),i=b&&b.querySelector('i');
      return {k:c.dataset.card,bg:s.backgroundColor,bt:s.borderTopWidth,btc:s.borderTopColor,n:c.querySelector('.crm-card-n').textContent,
       pct:b?Math.round(100*i.getBoundingClientRect().width/b.getBoundingClientRect().width):-1,hid:b?b.getAttribute('aria-hidden'):null}})""")
    check([x['n'] for x in pc] == ['40 %', '50 %', '1', '5'], f'Statuskortene viser de samme tal ({[x["n"] for x in pc]})')
    check(all(x['bg'] == 'rgb(255, 255, 255)' and x['bt'] == '4px' for x in pc)
          and [rgb(x['btc']) for x in pc] == [tokrgb('--color-green-500'), tokrgb('--color-teal-500'), tokrgb('--color-red-500'), tokrgb('--color-orange-500')],
          'Statuskortene er hvide med farvet top (grøn, teal, rød, orange)')
    check([x['pct'] for x in pc] == [40, 50, 10, 50] and all(x['hid'] == 'true' for x in pc), f'Fremdriftsbjælken følger tallet ({[x["pct"] for x in pc]}) og er pynt (aria-hidden)')
    sb = pg.evaluate("""(()=>{const b=document.querySelector('#t333bar .crm-sbar'),s=getComputedStyle(b),f=b.querySelector('.crm-sbar-fill'),is=[...f.children].map(i=>i.getBoundingClientRect());
      return {h:b.getBoundingClientRect().height,rad:s.borderTopLeftRadius,bg:s.backgroundColor,gap:getComputedStyle(f).columnGap,fill:Math.round(100*f.getBoundingClientRect().width/b.getBoundingClientRect().width),
       gaps:is.slice(1).map((r,i)=>Math.round(r.left-is[i].right)),aria:b.getAttribute('aria-label')}})()""")
    check(28 <= sb['h'] <= 30 and sb['rad'] != '0px' and sb['gap'] == '2px' and sb['gaps'] == [2, 2] and rgb(sb['bg']) == tokrgb('--color-grey-50'),
          f'Søjlen er {sb["h"]} px høj med runde hjørner, lyst spor og 2 px mellemrum ({sb["gaps"]})')
    check(sb['fill'] == 70 and sb['aria'] == 'Kvartalet: Booket 4, Udestående 2, Fravalgt 1', f'Søjlen fylder 7 af 10 og læses op med tal ({sb["fill"]} %, {sb["aria"]!r})')
    check(pg.get_attribute('#t333bar0 .crm-sbar', 'aria-label') == 'Tom: ingen', 'Tom søjle uden fejl ("ingen")')
    col = pg.evaluate("""(()=>{const c=document.querySelector('#t333col .crm-col'),bar=c.querySelector('.crm-col-bar'),tot=c.querySelector('.crm-col-total'),top=bar.lastElementChild;
      return {tot:tot.textContent,above:tot.getBoundingClientRect().bottom<=bar.getBoundingClientRect().top+0.5,w:bar.getBoundingClientRect().width,
       rad:getComputedStyle(top).borderTopLeftRadius,now:c.querySelector('.crm-col-now')?.textContent,second:document.querySelectorAll('#t333col .crm-col')[1].querySelector('.crm-col-now')}})()""")
    check(col['tot'] == '12' and col['above'], f'Prognosesøjlen viser total 12 over søjlen ({col["tot"]!r})')
    check(28 <= col['w'] <= 30 and col['rad'] != '0px' and col['now'] == 'nu' and col['second'] is None, f'Prognosesøjlen: {col["w"]} px bred, afrundet top og "nu" kun ved den aktuelle')
    c0 = pg.evaluate("[document.querySelectorAll('#t333col0 .crm-colchart')[0].getAttribute('aria-label'),document.querySelector('#t333col0 .crm-colchart:nth-child(2) .crm-col-total').textContent]")
    check(c0 == ['Tom prognose. Ingen data', '0'], f'Tom prognose og total 0 uden fejl ({c0})')
    pg.screenshot(path='shots/stil_333_a_byggeklodser.png', full_page=False)

    print('2b) Fokusring i den mørke top og i kassehovedet:')
    pg.evaluate("document.getElementById('t333tabs').querySelector('[aria-selected=true]').focus()")
    pg.keyboard.press('ArrowRight'); pg.wait_for_timeout(100)
    pg.keyboard.press('Tab'); pg.wait_for_timeout(100)
    f1 = pg.evaluate("(()=>{const a=document.activeElement;return [a.closest('#t333top')!==null,getComputedStyle(a).outlineColor,getComputedStyle(a).outlineStyle]})()")
    pg.focus('#t333bteal .crm-box-head button[aria-pressed=false]'); pg.keyboard.press('Shift+Tab'); pg.keyboard.press('Tab'); pg.wait_for_timeout(100)
    f2 = pg.evaluate("(()=>{const a=document.activeElement;return [a.closest('.crm-box-head')!==null,getComputedStyle(a).outlineColor,getComputedStyle(a).outlineStyle]})()")
    check(f1 == [True, 'rgb(255, 255, 255)', 'solid'] and f2 == [True, 'rgb(255, 255, 255)', 'solid'], f'Hvid fokusring i toppen og i kassehovedet ({f1}, {f2})')

    print('7) Kontrast og tekststørrelse:')
    cr = pg.evaluate("""(()=>{const w=[255,255,255,1],g=__c.tok('--color-grey-800'),bl=__c.tok('--color-blue-700'),g2=__c.tok('--color-grey-200');
      const els=[...document.querySelectorAll('#t333 .crm-tag, #t333 .crm-count, #t333 .crm-box-title, #t333 .crm-card-n, #t333 .crm-card-t, #t333 .crm-card-h, #t333 .crm-tab, #t333top .crm-sub, #t333 .crm-col-total, #t333 .crm-col-lbl, #t333 .crm-col-now, #t333 .crm-box-head button, .sidebar .nav-item b')].filter(e=>e.offsetParent!==null);
      const tags=[...document.querySelectorAll('#t333 .crm-tag, #t333 .crm-count, #t333 .crm-col-now')];
      return {w800:__c.ratio(w,g),wb700:__c.ratio(w,bl),g200:__c.ratio(g2,g),sub:__c.el(document.getElementById('t333sub')),
       tagmin:Math.min(...tags.map(__c.el)),allmin:Math.min(...els.map(__c.el)),fsmin:Math.min(...els.map(e=>parseFloat(getComputedStyle(e).fontSize))),
       low:els.filter(e=>__c.el(e)<4.5).map(e=>e.className+':'+e.textContent.slice(0,20))}})()""")
    check(cr['w800'] >= 4.5 and cr['wb700'] >= 4.5, f'Hvid på grå 800 ({cr["w800"]:.1f}:1) og blå 700 ({cr["wb700"]:.1f}:1)')
    check(cr['g200'] >= 4.5 and cr['sub'] >= 4.5, f'Grå 200 på grå 800 ({cr["g200"]:.1f}:1, undertitlen {cr["sub"]:.1f}:1)')
    check(cr['tagmin'] >= 4.5, f'Mærker og tællere mindst 4,5:1 (laveste {cr["tagmin"]:.1f}:1)')
    check(cr['allmin'] >= 4.5, f'Al tekst i byggeklodserne og menuen mindst 4,5:1 (laveste {cr["allmin"]:.1f}:1) {cr["low"]}')
    check(cr['fsmin'] >= 12, f'Tekst mindst 12 px ({cr["fsmin"]} px)')

    print('5) Periodekortene i Fornyelsesoverblikket:')
    pg.evaluate("document.getElementById('t333').remove()")
    pg.click('.sidebar a.nav-item[href="#renewalPanel"]'); pg.wait_for_timeout(2000)
    rp = pg.evaluate("""(()=>{const e=document.getElementById('rnPCards');if(!e||e.offsetParent===null)return null;return {cls:e.classList.contains('crm-pcards'),
      cards:[...e.querySelectorAll('.crm-card')].map(c=>[c.dataset.card,c.dataset.tone,!!c.querySelector('.crm-card-bar[aria-hidden=true]'),c.querySelector('.crm-card-n').textContent])}})()""")
    check(rp is not None and rp['cls'] and [c[1] for c in rp['cards']] == ['green', 'teal', 'red', 'orange'] and all(c[2] for c in rp['cards']),
          f'De fire periodekort har farvet top og fremdriftsbjælke ({rp})')
    body_bg = pg.evaluate("getComputedStyle(document.body).backgroundColor")
    check(rgb(body_bg) == tokrgb('--color-grey-50'), f'Siden har den mørkere grå baggrund (grå 50, {body_bg})')
    pg.screenshot(path='shots/stil_333_a_fornyelser.png', full_page=False)

    print('8) 375 px og login-siden:')
    pg.set_viewport_size({'width': 375, 'height': 800}); pg.wait_for_timeout(400)
    pg.click('#crmMenuBtn'); pg.wait_for_timeout(500)
    nar = pg.evaluate("""(()=>{const v=[...document.querySelectorAll('.sidebar a.nav-item')].filter(a=>a.offsetParent!==null);return {n:v.length,
      ico:v.every(a=>{const r=a.querySelector('.crm-ni').getBoundingClientRect();return Math.round(r.width)===24&&Math.round(r.height)===24}),
      cut:v.filter(a=>a.scrollWidth>a.clientWidth+1).map(a=>a.getAttribute('href')),scroll:document.documentElement.scrollWidth>document.documentElement.clientWidth}})()""")
    check(nar['n'] == len(ORDER) and nar['ico'] and not nar['cut'] and not nar['scroll'], f'Skuffen på 375 px: alle punkter med ikon 24×24, intet afskåret, ingen vandret rulning ({nar})')
    pg.screenshot(path='shots/stil_333_a_375.png')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(300)
    check(pg.evaluate("!document.body.classList.contains('crm-drawer-open')"), 'Escape lukker skuffen som før')
    login = open('login.html', encoding='utf-8').read()
    check('stil-333' not in login and 'crmi-' not in login, 'Login-siden bruger ikke den nye stil (uden for #333)')
    check(not errs, f'Ingen JavaScript-fejl ({errs[:3]})')
    br.close()

print()
if fails: print(f'{len(fails)} FEJL'); sys.exit(1)
print('Alle kontroller bestået.')
