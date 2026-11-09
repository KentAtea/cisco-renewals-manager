"""#258 (v1.55.3): Do Not Renew i brugerfladen (designspec AFL-I258-2 inkl. "Vis aftalen", godkendt af ejeren 08-11-2026).
Mærkerne "Under EA" og "Fornyes via subscription Sub…" (tekst + farve, grunden synlig under mærket), "+N" med alle ID'er til
oplæsning, "Sub-ID mangler", "Tæller ikke med i tallene", beskeden ved søgning (kun ved søgning og kun med en grå linje),
Mere → Kategori "Fornyes via subscription", "Vis aftalen" (åbner Subscriptions med søgning; vises ikke uden adgang til
Subscriptions), Find enhed og 375 px.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE DNR UI A/S; Anna = administrator, Bo = kun Fornyelsesoverblik). Kør fra repo-roden: python tests/dnr_258_ui_test.py"""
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
F = lambda d: d.strftime('%d-%b-%Y')
INST = lambda n: str(2589000 + n)
NAME = 'TESTKUNDE DNR UI A/S'
LONG = 'Sub' + '9' * 40
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
RI, RS = 'Reason for ineligibility', 'Related Subscription ID'


def row(n, **kw):
    d = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9259%04d' % n, 'Status': 'ACTIVE', 'End Date': F(T + D(40 + n)),
         'Start Date': F(T + D(40 + n - 364)), 'PAK/Serial Number': 'FDUI%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300',
         'Service Level/Offer Type': 'SNT', 'End Customer ID': '2589', 'End Customer Name': NAME, 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
    d.update(kw)
    return d


def ccwr(rows, name, cat):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, r in enumerate(rows):
        ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
    wb.close()
    st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), headers={'X-Filename': name})
    st2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': name, 'force_category': cat})
    return st == st2 == 200


print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps['Anna'], 'teams': ['renewal', 'subs'], 'is_admin': True})
call('POST', '/api/users/access', {'id': emps['Bo'], 'teams': ['renewal'], 'is_admin': False, 'perms': {'home': 'view', 'renewal': 'view'}})
ok = ccwr([row(1),
           row(2, **{RI: 'Do Not Renew - Migrated to Enterprise Agreement (CXEA-TOV)'}),
           row(3, **{RI: 'Do Not Renew - SBP, Use Subscription ID Sub0012345'}),
           row(4, **{RI: 'Do Not Renew – SBP, use Subscription ID Sub0012345 / Sub0067890'}),
           row(5, **{RI: 'Do Not Renew - SBP'}),
           row(6, **{RI: 'Do Not Renew - SBP, Use Subscription ID ' + LONG}),
           row(7),
           row(7, **{'Subscription ID/Contract Number': 'Sub0099999', 'Service Level/Offer Type': 'L0SPT', 'Service SKU': 'CON-L0SPT-C9300', RS: 'Sub0099999'})],
          'svc.xlsx', 'service')
ok2 = ccwr([{'Product /Offer Name': 'Cisco Networking Subscription', 'Subscription ID/Contract Number': 'Sub0012345', 'Status': 'ACTIVE',
             'End Date': F(T + D(80)), 'Start Date': F(T - D(1000)), 'Renewal Date': F(T + D(81)), 'End Customer ID': '2589', 'End Customer Name': NAME,
             'Quantity': '1'}], 'subs.xlsx', 'subscription')
rows = api(view='all', q=NAME)['rows']
rid = {(r['instance'], r['rule']): r['rid'] for r in rows}
check(ok and ok2 and (INST(3), 'viasub') in rid and (INST(2), 'ea') in rid and (INST(7), 'active') in rid and (INST(7), 'viasub') in rid,
      'CCW-R Services og Subscriptions indlæst; regler som forventet')
# Mærkerne står i kolonnerne Statuskategori og Mærker (designspec afsnit 3–4), som ikke er standardkolonner (#158): vælg dem til
COLS = ['customer', 'product', 'serial', 'instance', 'service', 'end', 'owner', 'status', 'status_cat', 'comment', 'tags']
for who in ('Anna', 'Bo'):
    stc, _ = call('POST', '/api/me/cols', {'view': 'renewal', 'cols': COLS}, profile=who)
    check(stc == 200, f'Kolonnerne Statuskategori og Mærker valgt til for {who}')
st, me_bo = call('GET', '/api/me', profile='Bo')
check(not ((me_bo.get('profile') or {}).get('perms') or {}).get('subs'), 'Bo har ikke adgang til Subscriptions')

with sync_playwright() as p:
    br = p.chromium.launch()
    def browser(width=1600, who='Anna'):
        ctx = crm_login.browser_context(br, viewport={'width': width, 'height': 900})
        ctx.add_init_script("if(!sessionStorage.getItem('crm258')){localStorage.setItem('crm.renewal.tab',JSON.stringify('team'));localStorage.setItem('crm_me','" + who + "');sessionStorage.setItem('crm258','1')}")
        pg = ctx.new_page(); pg.errs = []; pg.on('pageerror', lambda e: pg.errs.append(str(e)))
        pg.goto(B); pg.wait_for_timeout(1200)
        crm_login.nav(pg, '#renewalPanel')
        pg.wait_for_function("document.querySelectorAll('#rnTabs [data-tab=team]').length>0", timeout=30000)
        if pg.get_attribute('#rnTabs [aria-selected=true]', 'data-tab') != 'team': pg.click('#rnTabs [data-tab=team]')
        pg.wait_for_function("document.querySelectorAll('#rnRows tr[data-rid]').length>0", timeout=30000)
        return ctx, pg
    tr = lambda inst, rule: f'#rnRows tr[data-rid="{rid[(inst, rule)]}"]'
    ctx, pg = browser()
    print('1) Uden søgning:')
    check(pg.locator('#rnDnrNote').is_hidden(), 'Ingen besked uden søgning')
    check(pg.locator(tr(INST(3), 'viasub')).count() == 0 and pg.locator(tr(INST(1), 'active')).count() == 1, 'SBP-linjen står ikke i fanens liste; L1 gør')
    print('2) Søgning på kunden:')
    pg.fill('#rnQ', NAME); pg.wait_for_timeout(1800)
    note = pg.locator('#rnDnrNote')
    check(note.is_visible() and 'også dem, der ikke tæller med i tallene' in note.inner_text(), 'Beskeden vises ved søgning med grå linjer')
    t3 = pg.locator(tr(INST(3), 'viasub'))
    check('rn-hidden' in (t3.get_attribute('class') or ''), 'SBP-linjen er grå')
    b3 = t3.locator('.crm-status.status--info.rn-dnr')
    check(b3.count() == 1 and b3.inner_text() == 'Fornyes via subscription Sub0012345', f'Mærket "Fornyes via subscription Sub0012345" ({b3.inner_text() if b3.count() else ""})')
    check('Cisco: Do Not Renew - SBP' in t3.inner_text(), 'Ciscos tekst står synligt under mærket')
    check('Tæller ikke med i tallene' in t3.inner_text(), '"Tæller ikke med i tallene" i Statuskategori')
    b4 = pg.locator(tr(INST(4), 'viasub') + ' .rn-dnr.status--info')
    check(b4.inner_text() == 'Fornyes via subscription Sub0012345 +1' and b4.get_attribute('aria-label') == 'Fornyes via subscription Sub0012345 og Sub0067890',
          'Flere Sub-ID\'er: første + "+1"; oplæsning med alle ID\'er')
    b5 = pg.locator(tr(INST(5), 'viasub') + ' .rn-dnr')
    check(b5.inner_text() == 'Fornyes via subscription · Sub-ID mangler', 'Uden Sub-ID: "Sub-ID mangler"')
    check(pg.locator(tr(INST(5), 'viasub') + ' [data-dnr-sub]').count() == 0, 'Uden Sub-ID: ingen "Vis aftalen"')
    b6 = pg.locator(tr(INST(6), 'viasub') + ' .rn-dnr')
    check(LONG in b6.inner_text() and '…' not in b6.inner_text(), 'Langt Sub-ID afkortes ikke')
    t2 = pg.locator(tr(INST(2), 'ea'))
    e2 = t2.locator('.crm-status.status--ea')
    check(e2.count() == 1 and e2.inner_text() == 'Under EA' and 'Cisco: Do Not Renew - Migrated' in t2.inner_text() and 'Tæller ikke med i tallene' in t2.inner_text(),
          f'EA-migreret: "Under EA" + Ciscos tekst + "Tæller ikke med i tallene" ({t2.inner_text()[-300:]!r})')
    check(pg.locator('#rnRows .rn-tag.ea').count() == 0, 'Det gamle lille "EA"-mærke bruges ikke længere i overblikket')
    hw = pg.locator(tr(INST(7), 'active'))
    check(hw.locator('.rn-dnr').count() == 0 and 'Tæller ikke med' not in hw.inner_text() and 'rn-hidden' not in (hw.get_attribute('class') or ''),
          'Hardwarekontrakten på samme enhed: intet mærke, tæller med')
    check(pg.locator(tr(INST(7), 'viasub') + ' .rn-dnr').inner_text() == 'Fornyes via subscription Sub0099999', 'L0SPT-rækken: "Fornyes via subscription Sub0099999"')
    check(pg.locator(tr(INST(1), 'active') + ' .rn-dnr').count() == 0, 'Almindelig linje: intet mærke')
    print('3) Søgning uden grå linjer:')
    pg.fill('#rnQ', INST(1)); pg.wait_for_timeout(1500)
    check(pg.locator('#rnDnrNote').is_hidden(), 'Ingen besked, når ingen grå linje vises')
    print('4) Mere → Kategori:')
    pg.fill('#rnQ', ''); pg.wait_for_timeout(1500)
    opt = pg.locator('#rnView option[value=viasub]')
    ot = opt.text_content() if opt.count() else ''
    check('Fornyes via subscription' in ot and '(5)' in ot, f'Kategorien med antal ({ot})')
    print('5) "Vis aftalen":')
    pg.fill('#rnQ', NAME); pg.wait_for_timeout(1800)
    link = pg.locator(tr(INST(3), 'viasub') + ' [data-dnr-sub]')
    check(link.count() == 1 and link.inner_text() == 'Vis aftalen' and link.get_attribute('aria-label') == 'Vis aftalen Sub0012345 i Subscriptions', '"Vis aftalen" med oplæsning')
    link.focus(); pg.keyboard.press('Enter')
    pg.wait_for_function("location.hash==='#subPanel'&&document.getElementById('subSearch').value==='Sub0012345'", timeout=15000)
    pg.wait_for_timeout(2500)
    check('Sub0012345' in pg.inner_text('#subPanel'), 'Tastatur: Subscriptions åbnes med søgning på Sub-ID\'et, og aftalen vises')
    # Review AFL-285-2 (P2): modstridende valg i Subscriptions må ikke skjule aftalen, når genvejen bruges
    SUBROW = "[...document.querySelectorAll('#subRows tr')].filter(t=>t.innerText.includes('Sub0012345')).length"
    def poison():
        crm_login.nav(pg, '#subPanel'); pg.wait_for_timeout(1500)
        pg.evaluate("""()=>{const a=document.getElementById('subAgent');if(![...a.options].some(o=>o.value==='Carl')){const o=document.createElement('option');o.value='Carl';o.textContent='Carl';a.append(o)}
          a.value='Carl';document.getElementById('subSource').value='sheet';subWindow='range';document.getElementById('subFrom').value='2030-01-01';document.getElementById('subTo').value='2030-12-31';
          subCard='expired';subCF.f.customer={contains:'ANDEN KUNDE'};subCF.refresh();subEl('subSearch').value='Sub0012345';subEl('subShowDeclined').checked=false;subChanged()}""")
        pg.wait_for_timeout(2500)
        return pg.evaluate(SUBROW)
    def reset_ok():
        return pg.evaluate("""()=>!document.getElementById('subAgent').value&&!document.getElementById('subSource').value&&!document.getElementById('subFrom').value
          &&!document.getElementById('subTo').value&&subWindow==='counts'&&!subCard&&!Object.keys(subCF.f).length&&subEl('subSearch').value==='Sub0012345'""")
    check(poison() == 0, 'Forudsætning: ansvarlig, kilde, periode, kort og kolonnefilter i Subscriptions skjuler aftalen')
    crm_login.nav(pg, '#renewalPanel'); pg.wait_for_timeout(800)
    pg.fill('#rnQ', NAME); pg.wait_for_timeout(1800)
    pg.locator(tr(INST(3), 'viasub') + ' [data-dnr-sub]').click()
    pg.wait_for_function("location.hash==='#subPanel'", timeout=15000); pg.wait_for_timeout(2500)
    check(pg.evaluate(SUBROW) == 1 and reset_ok(), 'Fra Fornyelsesoverblikket: de tidligere valg nulstilles, og aftalen vises')
    check(poison() == 0, 'Forudsætning igen: valgene skjuler aftalen')
    print('6) Find enhed:')
    crm_login.nav(pg, '#renewalPanel'); pg.wait_for_timeout(800)
    pg.evaluate(f"window.findDevice('{INST(7)}')"); pg.wait_for_selector('#findDialog .find-row', timeout=15000)
    fb = pg.inner_text('#findBody')
    check('Fornyes via subscription Sub0099999' in fb and 'Tæller ikke med i tallene – fornyes via subscription Sub0099999, som tælles i Subscriptions.' in fb,
          'Find enhed: mærke og forklaring på L0SPT-rækken')
    check(pg.locator('#findBody [data-dnr-sub]').count() >= 1, 'Find enhed: "Vis aftalen" for profil med adgang')
    pg.evaluate("document.getElementById('findDialog').close()")
    pg.evaluate(f"window.findDevice('{INST(3)}')"); pg.wait_for_selector('#findBody [data-dnr-sub]', timeout=15000)
    pg.locator('#findBody [data-dnr-sub]').first.click()
    pg.wait_for_function("location.hash==='#subPanel'", timeout=15000); pg.wait_for_timeout(2500)
    check(not pg.evaluate("document.getElementById('findDialog').open") and pg.evaluate(SUBROW) == 1 and reset_ok(),
          'Fra Find enhed: dialogen lukkes, de tidligere valg nulstilles, og aftalen vises')
    crm_login.nav(pg, '#renewalPanel'); pg.wait_for_timeout(800)
    pg.evaluate(f"window.findDevice('{INST(2)}')"); pg.wait_for_timeout(1500)
    fb2 = pg.inner_text('#findBody')
    check('Under EA' in fb2 and "Cisco har markeret linjen 'Do Not Renew'" in fb2, 'Find enhed: "Under EA" og Ciscos forklaring')
    pg.evaluate("document.getElementById('findDialog').close()")
    check(not pg.errs, f'Ingen JavaScript-fejl ({pg.errs[:2]})')
    ctx.close()
    print('7) Uden adgang til Subscriptions (Bo):')
    ctx, pg = browser(who='Bo')
    pg.fill('#rnQ', NAME); pg.wait_for_timeout(1800)
    check(pg.locator('#rnRows .rn-dnr.status--info').count() >= 3 and pg.locator('#rnRows [data-dnr-sub]').count() == 0, 'Mærket vises, men ikke "Vis aftalen"')
    check(not pg.errs, f'Ingen JavaScript-fejl ({pg.errs[:2]})')
    ctx.close()
    print('8) 375 px:')
    ctx, pg = browser(width=375)
    pg.fill('#rnQ', NAME); pg.wait_for_timeout(1800)
    b = pg.locator(tr(INST(6), 'viasub') + ' .rn-dnr')
    ws = b.evaluate("e=>getComputedStyle(e).whiteSpace")
    check(ws == 'normal' and LONG in b.inner_text(), f'Mærket brydes på flere linjer ({ws})')
    h = pg.locator(tr(INST(3), 'viasub') + ' [data-dnr-sub]').evaluate("e=>e.getBoundingClientRect().height")
    check(h >= 44, f'"Vis aftalen" er mindst 44 px høj ({h})')
    sw = pg.evaluate("document.documentElement.scrollWidth<=window.innerWidth+1")
    check(sw, 'Siden ruller ikke vandret ud over skærmen')
    pg.screenshot(path='shots/dnr_258_375.png')
    check(not pg.errs, f'Ingen JavaScript-fejl ({pg.errs[:2]})')
    ctx.close()
    br.close()

print()
if fails:
    print(f'{len(fails)} FEJL'); sys.exit(1)
print('ALLE OK')
