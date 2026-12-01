"""#275 del 1 PR B (v1.60.0): sæsontemaer i brugerfladen – den medfølgende Jul, pynten, Min profil og Indstillinger → System.

Genstarter selv programmet med en simuleret dato (CRM_TEST_TODAY=2026-12-12, kun til test) og stopper det til sidst.
Kontrollerer: Jul er aktiv af sig selv (Automatisk fra start) · båndet på Min uge med overskrift, nedtælling, farve og
kontrast · menu øverst/nederst, sne, figur og hue · al pynt er aria-hidden uden fokus og skjules ved udskrift · "Skjul pynt
for mig" med besked og fokus · Min profil → Vis sæsonpynt · 375 px (smal tegning, ingen figur, pynten i skuffen, ingen
vandret rulning) · login-siden uden pynt · Indstillinger → System: tabellen, Lige nu, kontroldialogen (Escape/fokus, ✓/✕, Gem
tema slået fra ved fejl), Gem tema, overlap med rød kant og aria-invalid, pladser, Forhåndsvis/Afslut, Stop, Fjern ·
"Se som …" låst · ingen JS-fejl. Kun opdigtede data (Anna = administrator, Bo = medarbejder).
Kør fra repo-roden med en tom database: python tests/temaer_275_ui_test.py"""
import datetime
import os
import sqlite3
import subprocess
import sys
import tempfile
import time
sys.path.insert(0, os.path.abspath('tests'))
import crm_login as L   # noqa: E402
import temaer_275_data as D   # noqa: E402
from playwright.sync_api import sync_playwright   # noqa: E402

fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
TODAY = '2026-12-12'
DB = os.path.abspath('renewals.db')
os.makedirs('shots', exist_ok=True)
TMP = tempfile.mkdtemp(prefix='tema275ui_')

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
st, r = L.call('POST', '/api/users/access', {'id': EMP['Bo'], 'teams': ['renewal'], 'is_admin': False, 'perms': {'home': 'view', 'renewal': 'edit'}})
check(st == 200, f'Bo: almindelig medarbejder ({st})')
st, r = L.call('POST', '/api/users/access', {'id': EMP['Carl'], 'teams': ['ea'], 'is_admin': False, 'reset': True})
check(st == 200, f'Carl: EA-teamet ({st})')
st, av = L.call('GET', '/api/temaer/aktivt', profile='Bo')
check(av['today'] == TODAY and av['active'] and av['active']['key'] == 'jul', f"Jul er aktiv af sig selv 12-12 ({av.get('active') and av['active']['key']})")

DECO_JS = """()=>{const els=[...document.querySelectorAll('.tm-deco')];
 return {n:els.length,hidden:els.every(e=>e.getAttribute('aria-hidden')==='true'),
  focus:els.reduce((s,e)=>s+e.querySelectorAll('a,button,input,select,textarea,[tabindex]').length,0),
  alt:els.every(e=>[...e.querySelectorAll('img')].every(i=>i.getAttribute('alt')==='')),
  loaded:els.every(e=>[...e.querySelectorAll('img')].every(i=>i.complete&&(i.naturalWidth>0||getComputedStyle(i).display==='none'))),
  srcs:els.flatMap(e=>[...e.querySelectorAll('img')].map(i=>i.getAttribute('src')))}}"""


def lum(rgb):
    v = [x / 255 for x in rgb]
    v = [x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4 for x in v]
    return 0.2126 * v[0] + 0.7152 * v[1] + 0.0722 * v[2]


def ratio(a, b):
    h, l = sorted((lum(a), lum(b)), reverse=True)
    return (h + .05) / (l + .05)


def rgb(s):
    import re
    return [int(x) for x in re.findall(r'\d+', s)[:3]]


def wait_band(pg, present=True):
    try:
        pg.wait_for_selector('#tmBand', state='visible' if present else 'detached', timeout=8000)
    except Exception:
        pass


with sync_playwright() as p:
    br = p.chromium.launch()
    errs = []
    print('1) Min uge med Jul (computer)')
    ctx = L.browser_context(br, 'Bo', viewport={'width': 1280, 'height': 900})
    pg = ctx.new_page(); pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.goto(L.B + '/#homePanel'); wait_band(pg); pg.wait_for_timeout(800)
    check(pg.inner_text('#tmBand .tm-band-title') == 'Glædelig jul, Bo', 'Båndet: "Glædelig jul, Bo"')
    check(pg.inner_text('#tmBand [data-cd]') == '12 dage til juleaften', 'Nedtælling: "12 dage til juleaften"')
    bg = pg.eval_on_selector('#tmBand', 'e=>getComputedStyle(e).backgroundColor')
    tc = pg.eval_on_selector('#tmBand .tm-band-title', 'e=>getComputedStyle(e).color')
    sc = pg.eval_on_selector('#tmBand [data-cd]', 'e=>getComputedStyle(e).color')
    check(rgb(bg) == [5, 61, 106], f'Båndets baggrund er blå 700 ({bg})')
    check(ratio(rgb(tc), rgb(bg)) >= 7 and ratio(rgb(sc), rgb(bg)) >= 4.5, f'Kontrast: overskrift {ratio(rgb(tc), rgb(bg)):.1f}:1, undertekst {ratio(rgb(sc), rgb(bg)):.1f}:1')
    fs = pg.eval_on_selector('#tmBand .tm-band-title', 'e=>getComputedStyle(e).fontSize+"/"+getComputedStyle(e).lineHeight+"/"+getComputedStyle(e).fontWeight')
    check(fs == '24px/30px/700', f'Overskrift 24/30 fed ({fs})')
    hide_h = pg.eval_on_selector('#tmHide', 'e=>e.getBoundingClientRect().height')
    check(hide_h >= 44, f'"Skjul pynt for mig" har en klikflade på mindst 44 px ({hide_h})')
    dj = pg.evaluate(DECO_JS)
    check(dj['n'] >= 4 and dj['hidden'] and dj['focus'] == 0 and dj['alt'], f"Pynten (menu øverst/nederst, båndets tegning, figur) er aria-hidden, uden fokus og uden alt-tekst ({dj['n']})")
    check(dj['loaded'] and all(s.startswith('/api/temaer/billede/m-jul/') for s in dj['srcs']), f"Billederne er programmets egne og indlæst ({dj['srcs'][:2]})")
    check(pg.is_visible('#crmSidebar .tm-menutop img') and pg.is_visible('#crmSidebar .tm-menubot img'), 'Menu øverst og nederst')
    order = pg.evaluate("()=>{const s=document.querySelector('#crmSidebar');const k=[...s.children];return [k.indexOf(s.querySelector('.crm-sb-brand')),k.indexOf(s.querySelector('.tm-menutop')),k.indexOf(s.querySelector('.tm-menubot')),k.indexOf(s.querySelector('.crm-sb-ver'))]}")
    check(order[1] == order[0] + 1 and order[2] == order[3] - 1, f'Menu øverst lige under logoerne, nederst lige over versionsnummeret ({order})')
    hat = pg.evaluate("()=>[document.documentElement.classList.contains('tm-hat-on'),getComputedStyle(document.querySelector('#crmAvatar'),'::after').backgroundImage]")
    check(hat[0] and 'm-jul/hat' in hat[1], 'Nissehuen på profilbilledet')
    check(pg.eval_on_selector('#homePanel', "e=>e.classList.contains('tm-snow')"), 'Temaet har sne (tm-snow)')
    # #339 krav 5 (ejerens beslutning i issuet, ændrer #275/#333): sneen ligger kun på opgavekortene i toppen – de hvide kasser er fri for sne
    snow = pg.evaluate("()=>{const v=c=>c?getComputedStyle(c,'::before').content:'';const a=[...document.querySelectorAll('#homePanel .crm-hl>.crm-hcard.home-card')].filter(x=>!x.hidden&&x.offsetParent);const t=document.querySelector('#homeKpis .crm-card');return [a.map(v),v(t)]}")
    check(snow[0] and all(x in ('', 'none', 'normal') for x in snow[0]) and snow[1] not in ('', 'none', 'normal'), f'Sne kun på opgavekortene i toppen – ingen sne på de hvide kasser ({snow})')
    # #333 PR B (krav 2): på Min uge står figuren over opgavekort 2 i "Dine opgaver" (data-card "task:<nøgle>"); uden opgavekort over kasse 2 som før
    fig = pg.evaluate("""()=>{const f=document.querySelector('#tmFigure');if(!f)return null;const k=f.dataset.card||'';
     const c=k.startsWith('task:')?[...document.querySelectorAll('#homeKpis .crm-card')].filter(x=>x.offsetParent)[+k.slice(5)-1]:document.getElementById(k);
     const cards=[...c.parentElement.children].filter(x=>(x.classList.contains('home-card')||x.classList.contains('crm-card'))&&!x.hidden&&x.offsetParent);
     const row=cards.filter(x=>Math.abs(x.offsetTop-cards[0].offsetTop)<4);const fr=f.getBoundingClientRect(),cr=c.getBoundingClientRect();
     return {idx:cards.indexOf(c),row:row.length,side:f.dataset.side,vis:f.offsetParent!==null,sits:Math.abs(fr.bottom-cr.top)<2,inside:c.contains(f)}}""")
    check(fig and fig['vis'] and fig['sits'] and not fig['inside'] and (fig['idx'] == 1 if fig['row'] > 1 else fig['idx'] == 0 and fig['side'] == 'right'),
          f'Figuren står på kanten af opgavekort 2 (#333) / kasse 2 i første række (er der kun ét i rækken: i højre side) – uden for kortets indhold ({fig})')
    pg.click('#homeCustomize'); pg.wait_for_timeout(500)
    check(not pg.query_selector('#tmFigure'), 'Under "Tilpas siden" vises figuren ikke')
    pg.click('[data-hl="cancel"]'); pg.wait_for_timeout(600)
    check(pg.query_selector('#tmFigure') is not None, 'Efter "Tilpas siden" er figuren tilbage')
    pg.screenshot(path='shots/temaer_275_minuge.png')
    pg.emulate_media(media='print')
    pr = pg.evaluate("()=>[getComputedStyle(document.querySelector('#tmBand')).display,getComputedStyle(document.querySelector('.tm-figure')||document.body).display,getComputedStyle(document.querySelector('#crmAvatar'),'::after').display]")
    check(pr[0] == 'none' and pr[1] == 'none', f'Ved udskrift vises ingen pynt ({pr})')
    pg.emulate_media(media='screen')
    print('2) "Skjul pynt for mig" og Min profil')
    pg.click('#tmHide'); pg.wait_for_timeout(800)
    msg = pg.evaluate("()=>{const m=document.querySelector('#tmHiddenMsg');return m?[m.textContent,document.activeElement===m]:null}")
    check(msg and msg[0] == 'Pynten er skjult for dig. Du kan vise den igen under Min profil.' and msg[1], f'Beskeden vises og får fokus ({msg})')
    check(not pg.query_selector('#tmBand') and not pg.query_selector('.tm-deco') and not pg.evaluate("document.documentElement.classList.contains('tm-hat-on')"), 'Al pynt er væk for Bo')
    st, av = L.call('GET', '/api/temaer/aktivt', profile='Bo')
    check(av['show'] is False, 'Valget er gemt på Bos profil')
    L.nav(pg, '#settingsPanel'); pg.wait_for_timeout(600)
    pg.wait_for_selector('#tmShow', timeout=5000)
    check(not pg.is_checked('#tmShow') and 'Gælder kun dig' in pg.inner_text('#tmProfile'), 'Min profil → Sæsonpynt: Vis sæsonpynt er slået fra')
    pg.check('#tmShow'); pg.wait_for_timeout(800)
    check('vises igen' in pg.inner_text('#tmShowMsg') and pg.query_selector('#crmSidebar .tm-menutop'), 'Slået til igen: pynten kommer tilbage')
    check(L.call('GET', '/api/temaer/aktivt', profile='Bo')[1]['show'] is True, 'Valget er gemt')
    check(not pg.query_selector('#tmAdmin') or not pg.is_visible('#tmAdmin'), 'Bo ser ikke Sæsontema under System')
    ctx.close()

    print('2b) EA – Min side')
    ctx = L.browser_context(br, 'Carl', viewport={'width': 1280, 'height': 900})
    pg = ctx.new_page(); pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.goto(L.B + '/#homePanel'); wait_band(pg); pg.wait_for_timeout(1200)
    check(pg.is_visible('#crmEaLayout') and pg.is_visible('#tmBand') and pg.inner_text('#tmBand .tm-band-title') == 'Glædelig jul, Carl', 'EA – Min side: båndet "Glædelig jul, Carl"')
    check(pg.eval_on_selector('#homePanel', "e=>e.classList.contains('tm-snow')"), 'EA – Min side: sne på kasserne')
    pg.screenshot(path='shots/temaer_275_ea.png')
    ctx.close()

    print('3) 375 px')
    ctx = L.browser_context(br, 'Bo', viewport={'width': 375, 'height': 812})
    pg = ctx.new_page(); pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.goto(L.B + '/#homePanel'); wait_band(pg); pg.wait_for_timeout(800)
    fs = pg.eval_on_selector('#tmBand .tm-band-title', 'e=>getComputedStyle(e).fontSize+"/"+getComputedStyle(e).lineHeight')
    check(fs == '18px/24px', f'Overskrift 18/24 ({fs})')
    check(pg.is_visible('#tmBand img.tm-narrow') and not pg.is_visible('#tmBand img.tm-wide'), 'Den smalle tegning vises – ikke den brede')
    check(not pg.is_visible('.tm-figure'), 'Ingen figur på 375 px')
    check(not pg.is_visible('#crmSidebar .tm-menutop img'), 'Menuens pynt ses kun i skuffen')
    sw = pg.evaluate('document.documentElement.scrollWidth')
    check(sw <= 375, f'Ingen vandret rulning ({sw})')
    pg.screenshot(path='shots/temaer_275_375.png')
    pg.click('#crmMenuBtn'); pg.wait_for_timeout(500)
    check(pg.is_visible('#crmSidebar .tm-menutop img') and pg.is_visible('#crmSidebar .tm-menubot img'), 'I skuffen: pynt øverst og nederst')
    pg.screenshot(path='shots/temaer_275_375_skuffe.png')
    ctx.close()
    check('tema-275' not in open('login.html', encoding='utf-8').read() and '/api/temaer' not in open('login.html', encoding='utf-8').read(), 'Login-siden har ingen pynt')

    print('4) Indstillinger → System → Sæsontema (administrator)')
    ctx = L.browser_context(br, '', viewport={'width': 1280, 'height': 1000})
    pg = ctx.new_page(); pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.on('dialog', lambda d: d.accept())
    pg.goto(L.B + '/#homePanel'); wait_band(pg)
    L.nav(pg, '#settingsPanel'); pg.wait_for_timeout(400)
    pg.click('#settingsTabs [data-tab="system"]'); pg.wait_for_selector('#tmAdmin tr[data-key="jul"]', timeout=8000)
    row = pg.inner_text('#tmAdmin tr[data-key="jul"]')
    check('Jul' in row and 'Medfølger programmet' in row and 'Aktiv · til 26-12' in row, f'Tabellen: Jul, medfølger programmet, aktiv til 26-12 ({row!r})')
    check(pg.input_value('#tmAdmin tr[data-key="jul"] input[data-pf]') == '1-12' and pg.input_value('#tmAdmin tr[data-key="jul"] input[data-pt]') == '26-12'
          and pg.is_checked('#tmAdmin tr[data-key="jul"] input[data-auto]'), 'Periode 1-12 – 26-12 og Automatisk')
    check(pg.inner_text('#tmNow').startswith('Lige nu: Jul – automatisk til og med 26-12.'), f"Lige nu ({pg.inner_text('#tmNow')})")
    check(pg.is_visible('#tmStop') and pg.inner_text('#tmStop') == 'Stop Jul nu', 'Knappen "Stop Jul nu"')
    check(pg.get_attribute('#tmAdmin tr[data-key="jul"] [data-preview]', 'aria-label') == 'Forhåndsvis Jul', 'Forhåndsvis har en tekst til skærmlæser')
    pg.locator('#tmAdmin').screenshot(path='shots/temaer_275_system.png')
    # kontroldialogen: en pakke med fejl
    bad = os.path.join(TMP, 'farlig-1.0.zip')
    open(bad, 'wb').write(D.pack(files={'figur.svg': D.svg(70, 62, '<script/>'), 'baand-bred.svg': D.svg(670, 150)}, navn='Farlig'))
    pg.set_input_files('#tmFile', bad); pg.wait_for_selector('#tmCheck[open]', timeout=8000)
    t = pg.inner_text('#tmCheck')
    check('Kontrol af temapakke' in t and 'farlig-1.0.zip · intet er gemt endnu' in t, 'Dialogen: overskrift og filnavn')
    check(pg.is_disabled('#tmGem') and pg.query_selector('#tmCheck .tm-bad'), 'Fejl: ✕ ved kontrollen, og Gem tema er slået fra')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(300)
    check(not pg.query_selector('#tmCheck[open]') and pg.evaluate("document.activeElement&&document.activeElement.id") == 'tmDrop', 'Escape lukker, og fokus står på upload-feltet')
    # en gyldig pakke: Nytår
    good = os.path.join(TMP, 'nytaar-1.0.zip')
    open(good, 'wb').write(D.pack(navn='Nytår', periode={'fra': '27-12', 'til': '2-1'}, overskrift='Godt nytår, {fornavn}', nedtaelling={'dato': '31-12', 'tekst': '{dage} dage til nytårsaften'}))
    pg.focus('#tmDrop'); pg.set_input_files('#tmFile', good); pg.wait_for_selector('#tmCheck[open]', timeout=8000)
    t = pg.inner_text('#tmCheck')
    check('Nytår' in t and '1.0 (nyt tema)' in t and '27-12 – 02-01 (kan rettes)' in t and 'Godt nytår, Anna' in t, 'Oplysninger: navn, version, foreslået periode og tekst')
    check('Teksten i båndet kan læses (11,2:1)' in t and t.count('✓') == 11 and not pg.query_selector('#tmCheck .tm-bad'), f"Kontrol: 6 pladser og 5 kontroller med ✓, kontrasten 11,2:1 ({t.count('✓')})")
    check('Det vises første gang 27-12' in t and pg.inner_text('#tmGem') == 'Gem tema' and not pg.is_disabled('#tmGem'), 'Gem tema er klar')
    pg.locator('#tmCheck').screenshot(path='shots/temaer_275_kontrol.png')
    pg.click('#tmGem'); pg.wait_for_selector('#tmAdmin tr[data-key="nytår"]', timeout=8000); pg.wait_for_timeout(300)
    check('Nytår 1.0 er lagt i listen med flueben i „Automatisk“' in pg.inner_text('#tmMsg'), f"Besked efter Gem tema ({pg.inner_text('#tmMsg')})")
    nr = pg.inner_text('#tmAdmin tr[data-key="nytår"]')
    check('Uploadet' in nr and 'Næste 27-12' in nr and pg.is_checked('#tmAdmin tr[data-key="nytår"] input[data-auto]'), f'Nytår i listen med Automatisk og Næste 27-12 ({nr!r})')
    # overlap
    pg.fill('#tmAdmin tr[data-key="nytår"] input[data-pf]', '26-12'); pg.click('#tmSave'); pg.wait_for_timeout(800)
    m = pg.inner_text('#tmMsg')
    inv = pg.evaluate("()=>[...document.querySelectorAll('#tmAdmin input[aria-invalid=true]')].map(i=>i.closest('tr').dataset.key)")
    check('overlapper (26-12)' in m and 'Intet er gemt' in m and set(inv) == {'jul', 'nytår'}, f'Overlap: besked og rød kant på begge temaer ({inv})')
    bc = pg.eval_on_selector('#tmAdmin tr[data-key="nytår"] input[data-pf]', 'e=>getComputedStyle(e).borderTopColor')
    check(rgb(bc) == [171, 29, 33], f'Rød kant (rød 600) ({bc})')
    with sqlite3.connect(DB) as c:
        n_set = c.execute("SELECT COUNT(*) FROM theme_settings WHERE key='nytår'").fetchone()[0]
    check(n_set == 1, 'Intet er gemt ved overlap')
    pg.fill('#tmAdmin tr[data-key="nytår"] input[data-pf]', '27-12')
    # pladser: Jul uden hue
    pg.select_option('#tmPlaceSel', 'jul'); pg.uncheck('#tmAdmin input[data-place="hat"]')
    check(pg.is_disabled('#tmAdmin input[data-place="menu_top"]') is False, 'Pladserne kan vælges')
    pg.click('#tmSave'); pg.wait_for_timeout(800)
    check('Gemt.' in pg.inner_text('#tmMsg') and 'aktivitetsloggen' in pg.inner_text('#tmMsg'), f"Gemt ({pg.inner_text('#tmMsg')})")
    st, av = L.call('GET', '/api/temaer/aktivt', profile='Bo')
    check('hat' not in av['active']['places'] and 'hat' not in av['active']['images'], 'Bo får ingen hue efter ændringen')
    # forhåndsvisning
    pg.click('#tmAdmin tr[data-key="nytår"] [data-preview]'); pg.wait_for_selector('#tmPreviewBar', timeout=8000); pg.wait_for_timeout(300)
    check(pg.inner_text('#tmPreviewBar p') == 'Forhåndsvisning af Nytår. Kun du ser temaet, indtil du slår det til for alle.', 'Forhåndsvisningens gule besked')
    check('Godt nytår, Anna' in pg.inner_text('#tmBand') if pg.query_selector('#tmBand') else False, 'Forhåndsvisningen viser Nytår')
    pg.click('#tmPreviewEnd'); pg.wait_for_timeout(600)
    check(not pg.query_selector('#tmPreviewBar') and 'Glædelig jul' in pg.inner_text('#tmBand'), 'Afslut: Jul igen')
    # Stop og Fjern – Bo har siden åben i en anden fane imens (review PR #313: tilbagevenden til fanen henter altid igen)
    ctxB = L.browser_context(br, 'Bo', viewport={'width': 1280, 'height': 900})
    pb = ctxB.new_page(); pb.on('pageerror', lambda e: errs.append(str(e)))
    pb.clock.set_system_time(datetime.datetime(2026, 12, 12, 10, 0, tzinfo=datetime.timezone.utc))   # browserens dag = serverens dag
    pb.goto(L.B + '/#homePanel'); wait_band(pb); pb.wait_for_timeout(600)
    check(pb.evaluate("new Intl.DateTimeFormat('sv-SE',{timeZone:'Europe/Copenhagen'}).format(new Date())") == TODAY, 'Bos browser står på samme dag som serveren')
    pb.evaluate("document.dispatchEvent(new Event('visibilitychange'))"); pb.wait_for_timeout(800)   # en tidligere tilbagevenden samme dag
    check(pb.query_selector('#tmBand') is not None, 'Bos åbne side viser Jul før Stop')
    pg.click('#tmStop'); pg.wait_for_timeout(800)
    pb.wait_for_timeout(300)
    check(pb.query_selector('#tmBand') is not None, 'Uden faneskift beholder Bos side pynten (ingen løbende overvågning)')
    pb.evaluate("document.dispatchEvent(new Event('visibilitychange'))"); pb.wait_for_timeout(1000)
    check(not pb.query_selector('#tmBand') and not pb.query_selector('.tm-deco') and not pb.evaluate("document.documentElement.classList.contains('tm-hat-on')"),
          'Samme dag: når Bo vender tilbage til fanen, hentes temaet igen, og den stoppede pynt forsvinder')
    ctxB.close()
    check('stoppet' in pg.inner_text('#tmMsg') and 'Stoppet' in pg.inner_text('#tmAdmin tr[data-key="jul"]'), 'Stop Jul nu: stoppet for resten af perioden')
    check(L.call('GET', '/api/temaer/aktivt', profile='Bo')[1]['active'] is None, 'Efter Stop vises intet tema')
    check(not pg.query_selector('#tmAdmin tr[data-key="jul"] [data-remove]'), 'Jul (medfølger) har ingen Fjern-knap')
    pg.click('#tmAdmin tr[data-key="nytår"] [data-remove]'); pg.wait_for_timeout(800)
    check(not pg.query_selector('#tmAdmin tr[data-key="nytår"]') and 'fjernet' in pg.inner_text('#tmMsg'), 'Fjern: Nytår er væk fra listen')
    with sqlite3.connect(DB) as c:
        acts = [x[0] for x in c.execute("SELECT action FROM activity_log WHERE entity_type='theme' ORDER BY id")]
    check(acts == ['theme_uploaded', 'theme_places', 'theme_stopped', 'theme_removed'], f'Aktivitetsloggen ({acts})')
    print('5) "Se som …"')
    st, r = L.call('POST', '/api/auth/view-as', {'employee_id': EMP['Bo']})
    pg.goto(L.B + '/#settingsPanel'); pg.reload(); pg.wait_for_timeout(1500)
    pg.wait_for_selector('#tmShow', timeout=5000)
    check(pg.is_disabled('#tmShow') and '’Se som …’' in pg.inner_text('#tmProfile'), 'Vis sæsonpynt er låst under "Se som …"')
    L.call('POST', '/api/auth/view-as/stop')
    ctx.close()
    check(not errs, f'Ingen JS-fejl ({errs[:3]})')
    br.close()

st, v = L.call('GET', '/api/activity/verify')
check(st == 200 and v['ok'], 'Aktivitetsloggen er intakt')
subprocess.run([sys.executable, 'tests/stop_server.py'], check=False)
print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
