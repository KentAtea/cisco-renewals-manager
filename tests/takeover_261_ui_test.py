"""#261 PR B: takeover-muligheder i brugerfladen (designspec issuecomment-6819142913 afsnit 1–10 og Project Managers testplan,
afsnit 11 punkt 3). Kategori "Takeover-muligheder" med antal = listen og forklaringen øverst (kun ved valgt kategori), tom tilstand,
mærket "Takeover-mulighed" + "Cisco: Potential Takeover", grå række og "Tæller ikke med i tallene", søgning med en almindelig og en
takeover-linje (beskeden fra #258), Ansvarlig "Ingen ansvarlig · Ikke via Cisco-kontoen (takeover)" uden knap, #229-vinduet
("N takeover-linjer med samme Cisco-konto ændres ikke" og "Gælder ikke – kun takeover-linjer" på en gemt kontoregel), kundekortets
placering og bundlinjen i Uden debitor, kundeportalen (en gemt tildeling på det maskerede ID = "I bero – kontoen findes kun på
takeover-linjer hos Cisco", og "Vis som kunde" viser ingen takeover-linjer – review AFL-317-2), "Vis takeover-muligheder" i "Sådan regnes tallene" (tastatur og fokus), Find enhed,
Datakontrol 1's nye forklaring, tastatur/oplæsning og 375 px.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE ALFA/GAMMA/DELTA A/S, konto 2611/2612 og maskeret 900000023; Anna = administrator).
Kør fra repo-roden: python tests/takeover_261_ui_test.py"""
import crm_login
import sys, os, io, json, re, sqlite3, datetime, urllib.request, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
sys.path.insert(0, os.path.abspath('tests'))
import openpyxl, xlsxwriter
from playwright.sync_api import sync_playwright

B = 'http://127.0.0.1:8765'
DB = os.path.abspath('renewals.db')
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
if not os.path.exists(DB):
    sys.exit('Fandt ikke renewals.db i testmappen – start programmet (python app.py) fra repo-roden først.')
T = datetime.date.today()
D = datetime.timedelta
F = lambda d: d.strftime('%d-%b-%Y')
INST = lambda n: str(2611100 + n)
MASK = '900000023'
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
A = {'End Customer ID': '2611', 'End Customer Name': 'TESTKUNDE ALFA A/S'}
G = {'End Customer ID': '2612', 'End Customer Name': 'TESTKUNDE GAMMA A/S', 'End Customer GU': 'GU2612', 'End Customer GU Name': 'TESTKUNDE GAMMA'}
M = {'End Customer ID': MASK, 'End Customer Name': 'TESTKUNDE DELTA A/S', 'End Customer GU': 'GU2612', 'End Customer GU Name': 'TESTKUNDE GAMMA'}   # samme GU – takeover-rækken indgår alligevel aldrig
TK = {'Potential Takeover': 'Yes', 'Subscription ID/Contract Number': '', 'Status': ''}


def svc(n, base, **kw):
    d = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9261%04d' % n, 'Status': 'ACTIVE', 'End Date': F(T + D(40 + n)),
         'Start Date': F(T + D(40 + n - 364)), 'PAK/Serial Number': 'FTUI%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300',
         'Service Level/Offer Type': 'SNT', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
    d.update(base); d.update(kw)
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


COLS = ['customer', 'koncern', 'debitor', 'product', 'serial', 'instance', 'end', 'owner', 'status', 'status_cat', 'comment', 'tags']
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps['Anna'], 'teams': ['renewal', 'subs'], 'is_admin': True})
check(call('POST', '/api/me/cols', {'view': 'renewal', 'cols': COLS})[0] == 200, 'Kolonnerne Statuskategori og Mærker valgt til')

with sync_playwright() as p:
    br = p.chromium.launch()
    def browser(width=1600):
        ctx = crm_login.browser_context(br, viewport={'width': width, 'height': 900})
        ctx.add_init_script("if(!sessionStorage.getItem('crm261')){localStorage.setItem('crm.renewal.tab',JSON.stringify('team'));localStorage.setItem('crm_me','Anna');sessionStorage.setItem('crm261','1')}")
        pg = ctx.new_page(); pg.errs = []; pg.on('pageerror', lambda e: pg.errs.append(str(e)))
        pg.goto(B); pg.wait_for_timeout(1200)
        crm_login.nav(pg, '#renewalPanel')
        pg.wait_for_function("document.querySelectorAll('#rnTabs [data-tab=team]').length>0", timeout=30000)
        pg.wait_for_function("!document.querySelector('#rnRows[aria-busy=true]')", timeout=30000)
        return ctx, pg
    def kat(pg, v):
        pg.evaluate("v=>{const s=document.getElementById('rnView');s.value=v;s.dispatchEvent(new Event('change',{bubbles:true}))}", v)
        pg.wait_for_timeout(1500)

    print('1) Tom tilstand (ingen takeover-linjer endnu):')
    ctx, pg = browser()
    kat(pg, 'takeover')
    check('Ingen takeover-muligheder i Ciscos seneste eksport.' in pg.inner_text('#rnRows'), f'Tom tilstand: "Ingen takeover-muligheder i Ciscos seneste eksport." ({pg.inner_text("#rnRows")[:120]!r})')
    check(pg.is_visible('#rnToNote') and pg.locator('#rnToNote').get_attribute('aria-live') == 'polite', 'Forklaringen står øverst (aria-live="polite")')
    check(not pg.errs, f'Ingen JavaScript-fejl ({pg.errs[:2]})')
    ctx.close()

    print('0) Opdigtede data:')
    ok = ccwr([svc(1, A), svc(4, A, **TK), svc(3, G), svc(6, G), svc(7, G, **TK), svc(11, M, **TK)], 'svc.xlsx', 'service')
    import kk_seed
    kk_seed.place(DB, {'D100': ('TESTDEBITOR DELTA A/S', [MASK]), 'D200': ('TESTDEBITOR GAMMA A/S', ['2612'])})
    rows = api(view='all', q='TESTKUNDE')['rows']
    rid = {r['instance']: r for r in rows}
    check(ok and all(rid.get(INST(n), {}).get('rule') == 'takeover' for n in (4, 7, 11)) and rid[INST(1)]['rule'] != 'takeover',
          'CCW-R indlæst; T4, T3 og T1 er takeover, L1 er almindelig')

    ctx, pg = browser()
    print('2) Kategori "Takeover-muligheder":')
    ot = pg.locator('#rnView option[value=takeover]').text_content()
    check(ot.startswith('Takeover-muligheder') and 'Potential Takeover hos Cisco · tæller ikke' in ot and '(3)' in ot, f'Valget med undertekst og antal ({ot})')
    grp = pg.evaluate("document.querySelector('#rnView option[value=takeover]').parentElement.label")
    prev = pg.evaluate("document.querySelector('#rnView option[value=takeover]').previousElementSibling.value")
    check(grp == 'Skjult / andet' and prev == 'viasub', f'Står i "Skjult / andet" lige efter "Fornyes via subscription" ({grp}, {prev})')
    check(pg.is_hidden('#rnToNote'), 'Ingen forklaring uden valgt kategori')
    kat(pg, 'takeover')
    trs = pg.locator('#rnRows tr[data-rid]')
    check(trs.count() == 3, f'Listen viser de 3 takeover-linjer (antal = valget) ({trs.count()})')
    note = pg.inner_text('#rnToNote')
    check(pg.is_visible('#rnToNote') and note.startswith('Takeover-muligheder – linjer, som Cisco viser som mulige overtagelser (Potential Takeover).')
          and 'tæller ikke med i tallene' in note and 'aldrig til ansvarlig, kundekort eller kundeportal' in note
          and pg.get_attribute('#rnToNote', 'role') == 'note', 'Forklaringen øverst med teksten fra designspec\'en (role="note")')
    t1 = pg.locator(f'#rnRows tr[data-rid="{rid[INST(11)]["rid"]}"]')
    tag = t1.locator('.crm-status.status--info.rn-to')
    check('rn-hidden' in (t1.get_attribute('class') or '') and tag.count() == 1 and tag.inner_text() == 'Takeover-mulighed'
          and 'Cisco: Potential Takeover' in t1.inner_text(), 'Grå række, teal mærke "Takeover-mulighed" og "Cisco: Potential Takeover"')
    check('Tæller ikke med i tallene' in t1.inner_text(), '"Tæller ikke med i tallene" i Statuskategori')
    check('Ingen ansvarlig' in t1.inner_text() and 'Ikke via Cisco-kontoen (takeover)' in t1.inner_text() and t1.locator('.ow-btn').count() == 0,
          'Ansvarlig: "Ingen ansvarlig · Ikke via Cisco-kontoen (takeover)" og ingen Vælg-knap (ingen debitor)')
    check('via samme cisco-konto' not in pg.inner_text('#rnRows').lower(), '"via samme cisco-konto" står aldrig på en takeover-linje')
    kat(pg, '')
    check(pg.is_hidden('#rnToNote') and pg.inner_text('#rnToNote') == '', 'Forklaringen forsvinder igen, når kategorien fjernes')

    print('3) Søgning med en almindelig og en takeover-linje:')
    pg.fill('#rnQ', 'TESTKUNDE ALFA'); pg.wait_for_timeout(1800)
    l1 = pg.locator(f'#rnRows tr[data-rid="{rid[INST(1)]["rid"]}"]'); t4 = pg.locator(f'#rnRows tr[data-rid="{rid[INST(4)]["rid"]}"]')
    check(l1.count() == 1 and t4.count() == 1, 'Søgningen finder begge')
    check('rn-hidden' not in (l1.get_attribute('class') or '') and l1.locator('.rn-to').count() == 0 and 'Tæller ikke med' not in l1.inner_text(),
          'Den almindelige linje: sort tekst, intet mærke, tæller')
    check('rn-hidden' in (t4.get_attribute('class') or '') and t4.locator('.rn-to').count() == 1, 'Takeover-linjen: grå med mærket')
    check(pg.is_visible('#rnDnrNote') and 'også dem, der ikke tæller med i tallene' in pg.inner_text('#rnDnrNote'), 'Søgebeskeden fra #258 vises')
    check(l1.locator('.ow-btn').count() == 1, 'Den almindelige linje har Vælg-knappen')
    print('4) #229-vinduet:')
    l1.locator('.ow-btn').click()
    pg.wait_for_selector('#owDlg[open] #owSel:not([disabled])', timeout=15000)
    pg.select_option('#owSel', 'Bo'); pg.wait_for_selector('#owDlg .to-same', timeout=15000)
    check(pg.inner_text('#owDlg .to-same') == '1 takeover-linje med samme Cisco-konto ændres ikke.', f'"1 takeover-linje med samme Cisco-konto ændres ikke." ({pg.inner_text("#owDlg .to-same")})')
    check(pg.locator('#owDlg input[name=owSc]').count() == 0, '"Gælder for" tilbyder ingen Cisco-konto-valg for linjen uden debitor (kun kontoen, som i dag)')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(300)
    check(not pg.evaluate("document.getElementById('owDlg').open"), 'Escape lukker vinduet')
    ctx.close()

    print('5) Gemt kontoregel på det maskerede ID (fra før #261) – "Gælder ikke – kun takeover-linjer":')
    now = datetime.datetime.now().isoformat(timespec='seconds')
    with sqlite3.connect(DB, timeout=30) as c:
        c.execute("INSERT INTO owner_rules(scope,key,owner,name,set_at,set_by) VALUES('account',?,?,?,?,?)", (MASK, 'Carl', 'TESTKUNDE DELTA A/S', now, 'Anna'))
    api(view='all', q='TESTKUNDE')   # en evt. ombygning sker her
    with sqlite3.connect(DB, timeout=30) as c:   # takeover-linjen får en debitor (som fra QS) – så tilbydes Hele koncernen / Kun debitor
        c.execute("UPDATE renewal_rows SET deb_no='D100',card_key='D100',deb_row='D100' WHERE instance=?", (INST(11),))
    r1 = next(r for r in api(view='all', q='TESTKUNDE')['rows'] if r['instance'] == INST(11))
    check(r1.get('card_key') == 'D100' and r1['owner'] == '', 'Forudsætning: T1 har en debitor og ingen ansvarlig')
    ctx, pg = browser()
    kat(pg, 'takeover')
    t1 = pg.locator(f'#rnRows tr[data-rid="{r1["rid"]}"]')
    check(t1.locator('.ow-btn').count() == 1, 'Takeover-linje med debitor: Vælg-knappen vises')
    t1.locator('.ow-btn').click()
    pg.wait_for_selector('#owDlg[open] .to-dead', timeout=15000)
    src = pg.inner_text('#owSrc')
    check('for Cisco-konto ' + MASK + ': Carl' in src and 'Gælder ikke – kun takeover-linjer' in src
          and 'Kontoen findes kun på takeover-linjer hos Cisco. Reglen ændrer ingen linjer.' in src, 'Reglen vises med mærket og forklaringen')
    check(pg.locator('#owDlg .to-dead.status--neutral').count() == 1, 'Mærket er neutralt (grå)')
    check(pg.is_visible('#owAuto'), '"Brug automatisk ansvarlig …" kan fjerne reglen')
    check(pg.locator('#owDlg input[name=owSc][value=account]').count() == 0, '"Cisco-konto" tilbydes aldrig som "Gælder for"')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(300)

    print('6) "Vis takeover-muligheder" i "Sådan regnes tallene":')
    kat(pg, '')
    pg.click('#rnTabs [data-tab=dash]'); pg.wait_for_timeout(1500)
    pg.click('#rnHowto summary')
    check('Linjer, som Cisco markerer som mulige overtagelser (Potential Takeover), er muligheder og tæller ikke med i tallene.' in pg.inner_text('#rnHowto'),
          'Den nye sætning står i "Sådan regnes tallene"')
    pg.focus('#rnToShow'); pg.keyboard.press('Enter'); pg.wait_for_timeout(1800)
    check(pg.evaluate("document.getElementById('rnView').value") == 'takeover' and pg.get_attribute('#rnTabs [aria-selected=true]', 'data-tab') == 'all'
          and pg.locator('#rnRows tr[data-rid]').count() == 3, 'Tastatur: fanen Alle linjer + Kategori = Takeover-muligheder')
    check(pg.evaluate("document.activeElement===document.querySelector('#renewalPanel h2')"), 'Fokus flyttes til listens overskrift')

    print('7) Find enhed:')
    pg.evaluate(f"window.findDevice('{INST(11)}')"); pg.wait_for_selector('#findDialog .find-row', timeout=15000)
    fb = pg.inner_text('#findBody')
    check(pg.locator('#findBody .crm-status.status--info', has_text='Takeover-mulighed').count() == 1, 'Mærket "Takeover-mulighed"')
    check('Tæller ikke med i tallene – Cisco viser linjen som en mulig overtagelse (Potential Takeover). Kundenummeret på linjen bruges ikke til ansvarlig, kundekort eller kundeportal.' in fb,
          'Forklaringen fra designspec\'en')
    pg.evaluate("document.getElementById('findDialog').close()")
    pg.evaluate(f"window.findDevice('{INST(1)}')"); pg.wait_for_timeout(1500)
    check('Takeover-mulighed' not in pg.inner_text('#findBody'), 'Almindelig linje: intet takeover-mærke')
    pg.evaluate("document.getElementById('findDialog').close()")

    print('8) Kundekort: placering og Uden debitor:')
    pg.evaluate("window.kkOpen('D100')"); pg.wait_for_selector('[data-kk-plus="D100"]', timeout=15000)
    pg.click('[data-kk-plus="D100"]'); pg.wait_for_selector('.kk-to-dead', timeout=15000)
    kd = pg.inner_text('.kk-to-dead')
    check('Gælder ikke – kun takeover-linjer' in kd and 'Placeringen giver ingen linjer en debitor.' in kd, 'Placeringen af den maskerede konto: "Gælder ikke – kun takeover-linjer"')
    pg.evaluate("window.kkOpen('D200')"); pg.wait_for_selector('[data-kk-plus="D200"]', timeout=15000)
    pg.click('[data-kk-plus="D200"]'); pg.wait_for_timeout(1500)
    check(pg.locator('.kk-to-dead').count() == 0, 'Blandet konto (2612): intet mærke')
    pg.evaluate("window.kkOpenTab('uden')"); pg.wait_for_selector('.kk-foot', timeout=15000)
    ft = pg.inner_text('.kk-foot')
    check('Takeover-linjer er ikke med – Cisco-konti, der kun findes på takeover-linjer, kan ikke placeres.' in ft and MASK not in pg.inner_text('#kcDetail'),
          f'Uden debitor: bundlinjen og ingen maskeret konto ({ft})')

    print('8b) Kundeportalen (review AFL-317-2): gemt tildeling på det maskerede ID = "I bero", og kunden ser aldrig takeover-linjer:')
    stu, cu = call('POST', '/api/portal/user/create', {'name': 'Kunde G1', 'email': 'g1@example.com', 'gu': 'GU2612'})
    uid = cu.get('id')
    pv = call('POST', '/api/portal/grants/preview', {'user': uid, 'accounts': ['2612']})[1]
    sts = call('POST', '/api/portal/grants/save', {'user': uid, 'accounts': ['2612'], 'reason': 'Test', 'key': pv.get('key')})[0]
    pm = call('POST', '/api/portal/grants/preview', {'user': uid, 'accounts': ['2612', MASK]})[1]
    check(stu == 200 and sts == 200 and any(x.get('account') == MASK and 'takeover-linjer' in x.get('problem', '') for x in pm.get('problems', [])),
          'Forudsætning: kundebruger med konto 2612; det maskerede ID kan ikke tildeles')
    with sqlite3.connect(DB, timeout=30) as c:   # en tildeling fra før #261 på det maskerede ID (intet slettes)
        c.execute("INSERT INTO portal_grants(user_id,account,gu_at_grant,granted,granted_by,reason) VALUES(?,?,?,?,?,?)",
                  (uid, MASK, 'GU2612', datetime.datetime.now().isoformat(timespec='seconds'), 'Anna', 'Før #261'))
    pg.evaluate("window.kkOpen('D200')"); pg.wait_for_selector('#kcDetail .kc360-tabs [data-kctab="portal"]', timeout=15000)
    pg.click('#kcDetail .kc360-tabs [data-kctab="portal"]'); pg.wait_for_selector(f'tr[data-user="{uid}"]', timeout=15000)
    row = pg.inner_text(f'tr[data-user="{uid}"]')
    tag = pg.locator(f'tr[data-user="{uid}"] .pt-tag.pt-warn')
    check(MASK in row and tag.count() == 1 and tag.inner_text() == 'I bero – kontoen findes kun på takeover-linjer hos Cisco',
          f'Tildelingen vises "I bero – kontoen findes kun på takeover-linjer hos Cisco" ({tag.inner_text() if tag.count() else row[:160]!r})')
    pg.click(f'[data-pt="view"][data-user="{uid}"]'); pg.wait_for_selector('#ptDialog[open] #ptResults', timeout=15000); pg.wait_for_timeout(800)
    txt = pg.inner_text('#ptDialog')
    sers = pg.eval_on_selector_all('#ptResults td[data-label="Serienummer"]', 'b=>b.map(x=>x.innerText)')
    check('FTUI0003' in sers and 'FTUI0006' in sers, f'"Vis som kunde": kontoens almindelige enheder vises ({sers})')
    check('FTUI0007' not in txt and 'FTUI0011' not in txt and MASK not in txt and 'TESTKUNDE DELTA' not in txt,
          '"Vis som kunde": ingen takeover-linjer (heller ikke på den tildelte konto 2612) og intet fra det maskerede ID')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(300)

    print('9) Datakontrol 1:')
    crm_login.nav(pg, '#settingsPanel'); pg.evaluate("window.crmSettingsTab&&window.crmSettingsTab('data')")
    pg.wait_for_selector('#dkBody [data-dk="1"]', timeout=20000)
    k1 = pg.inner_text('#dkBody [data-dk="1"]')
    check('Typiske årsager:' in k1 and pg.locator('#dkBody [data-dk="1"] ul.dk-why li').count() == 4
          and all(x in k1 for x in ('Takeover:', 'EA-migrering:', 'Ny kontrakt:', 'Ombytning (RMA) eller dublet:')), 'Fire typiske årsager som punktliste')
    check('Vælg kolonnerne Potential Takeover, Reason for ineligibility og Kontrakt' in k1 and 'Programmet viser og tæller rækkerne hver for sig' not in k1,
          '"Hvad gør jeg?" er ny, og den gamle sætning er væk')
    html = pg.evaluate("window.crmDkPreviewHtml({k1:[{lines:2,instances:1,label:'Service',rows:[]}]})")
    check('fx en takeover-række, en EA-migrering, en ny kontrakt, en ombytning (RMA) eller en dublet. De gemmes hver for sig.' in html,
          'CCW-R-forhåndsvisningens advarsel for kontrol 1 har de samme ord')
    check(not pg.errs, f'Ingen JavaScript-fejl ({pg.errs[:2]})')
    ctx.close()

    print('10) 375 px:')
    ctx, pg = browser(width=375)
    kat(pg, 'takeover')
    t1 = pg.locator(f'#rnRows tr[data-rid="{r1["rid"]}"]')
    check(t1.locator('.rn-to').evaluate("e=>getComputedStyle(e).whiteSpace") == 'normal', 'Mærket ombrydes')
    check(pg.evaluate("document.documentElement.scrollWidth<=window.innerWidth+1"), 'Siden ruller ikke vandret')
    check(pg.evaluate("(()=>{const r=document.getElementById('rnToNote').getBoundingClientRect();return r.width>0&&r.right<=window.innerWidth+1})()"),
          'Forklaringen ligger inden for skærmen')
    os.makedirs('shots', exist_ok=True); pg.screenshot(path='shots/takeover_261_375.png')
    check(not pg.errs, f'Ingen JavaScript-fejl ({pg.errs[:2]})')
    ctx.close()
    br.close()

print()
if fails:
    print(f'{len(fails)} FEJL'); sys.exit(1)
print('ALLE OK')
