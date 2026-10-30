"""v1.39.6 (#153, PR B): periodestatus i brugerfladen – Fornyelsesoverblik, Subscriptions og Min side.
Kontrollerer designspec og ejerens tillæg på #153: Cisco-kvartal og Datointerval i "Udløb"/"Fornyelsesdato", kvartalschips
ved kortene (samme valg som panelet, mindst ét valgt), fire periodekort (Booket %, Færdigbehandlet %, Fravalgt, Mangler
booking) med samme tal som serverens periodeopslag, kortene følger ikke statusfilter/"Vis fravalgte", tidligere periode
skrivebeskyttet med ny dækningsdato under den oprindelige, "Vis fravalgte" fra som standard (kun listen), tom periode,
Min side "Status i kvartalet" = samme tal og klik åbner overblikket, tastatur/oplæsning og 375 px uden vandret rulning.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data
(TESTKUNDE PERIODE UI A/S; Anna = administrator). Kør fra repo-roden: python tests/period_status_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import sys, os, io, json, re, datetime, urllib.request, urllib.parse
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
import home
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
if call('GET', '/api/renewal?view=all', profile=ADMIN)[1].get('total'):
    sys.exit('Testen kræver en tom database (start serveren i en mappe uden renewals.db).')
T = datetime.date.today()
D = datetime.timedelta
CQ = home._quarter(T)
NQ, NNQ, EMPTYQ = home._shift(CQ, 1), home._shift(CQ, 2), home._shift(CQ, 3)
LO = home._quarter_bounds(NQ)[0]
NLO = home._quarter_bounds(NNQ)[0]
LBL = home._quarter_label(NQ)
DK = lambda x: x.strftime('%d-%m-%Y')
INST = lambda n: str(886100 + n)
# n: (udløb, status). 6 er en tidligere periode (Booket), som Cisco senere forlænger med et år. 7–8 udløber i dag (Min side).
LINES = {1: (LO + D(10), 'Booket'), 2: (LO + D(20), 'Kunden har fravalgt'), 3: (LO + D(30), ''), 4: (LO + D(40), 'Afventer kunden'),
         5: (NLO + D(10), ''), 6: (LO + D(50), 'Booket'), 7: (T, 'Booket'), 8: (T, '')}
NEW6 = LINES[6][0] + D(365)
SUBS = {'SubPU00001': (LO + D(15), 'Booket'), 'SubPU00002': (LO + D(25), 'Fravalgt'), 'SubPU00003': (LO + D(35), ''), 'SubPU00004': (LO + D(45), 'Booket')}
NEW_S4 = SUBS['SubPU00004'][0] + D(365)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]

def ccwr(rows, cat, name):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, r in enumerate(rows): ws.write_row(5 + i, 0, [r.get(h, '') for h in HDR])
    wb.close()
    st, pv = call('POST', '/api/ccwr/preview', raw=b.getvalue(), profile=ADMIN, headers={'X-Filename': name})
    st2, _ = call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': name, 'force_category': cat}, ADMIN)
    return st == st2 == 200
def svc_rows(ends):
    return [{'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '8%07d' % n, 'Status': 'ACTIVE', 'End Date': ends[n].strftime('%d-%b-%Y'),
             'PAK/Serial Number': 'FOCU%04d' % n, 'Instance Number': INST(n), 'Service SKU': 'CON-SNT-C9300', 'Service Level/Offer Type': 'SNT',
             'End Customer ID': '886', 'End Customer Name': 'TESTKUNDE PERIODE UI A/S', 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'} for n in sorted(ends)]
def sub_rows(ends):
    return [{'Product /Offer Name': 'E3-N-AIR', 'Subscription ID/Contract Number': sid, 'Status': 'ACTIVE', 'Renewal Date': e.strftime('%d-%b-%Y'),
             'End Date': e.strftime('%d-%b-%Y'), 'End Customer ID': '887', 'End Customer Name': 'TESTKUNDE PERIODE UI A/S', 'Item Type': 'Software',
             'Major/Minor': 'Major', 'Quantity': '1', 'Currency': 'USD'} for sid, e in sorted(ends.items())]
api = lambda **a: call('GET', '/api/renewal?' + urllib.parse.urlencode(a), profile=ADMIN)[1]
sapi = lambda **a: call('GET', '/api/subscriptions?' + urllib.parse.urlencode(a), profile=ADMIN)[1]

print('0) Opdigtede data:')
emps = {e['display_name']: e['id'] for e in call('GET', '/api/employees')[1]['employees']}
call('POST', '/api/users/access', {'id': emps[ADMIN], 'teams': ['renewal'], 'is_admin': True}, ADMIN)
ok1 = ccwr(svc_rows({n: v[0] for n, v in LINES.items()}), 'service', 'svc.xlsx')
ok2 = ccwr(sub_rows({k: v[0] for k, v in SUBS.items()}), 'subscription', 'subs.xlsx')
d0 = api(view='all', q='TESTKUNDE PERIODE UI')
rid = {r['instance']: r['rid'] for r in d0['rows']}
sts = []
for n, (_, st) in LINES.items():
    if st:
        sts.append(call('POST', '/api/renewal/edit', {'rids': [rid[INST(n)]], 'field': 'customer_status', 'value': st, 'reason': 'Testårsag (opdigtet)',
                                                      'build': api(view='all')['build']}, ADMIN)[0])
for sid, (_, st) in SUBS.items():
    if st:
        sts.append(call('POST', '/api/subscriptions/edit', {'sub_id': sid, 'field': 'status', 'value': st}, ADMIN)[0])
# Cisco forlænger linje 6 og aftale 4 med et år: den bookede periode bliver en tidligere periode (period_history)
ok3 = ccwr(svc_rows({**{n: v[0] for n, v in LINES.items()}, 6: NEW6}), 'service', 'svc2.xlsx')
ok4 = ccwr(sub_rows({**{k: v[0] for k, v in SUBS.items()}, 'SubPU00004': NEW_S4}), 'subscription', 'subs2.xlsx')
check(ok1 and ok2 and ok3 and ok4 and all(s == 200 for s in sts), f'CCW-R (service + subscriptions), statusser og Ciscos forlængelse indlæst ({sts})')
p_nq = api(view='period', quarters=NQ)['period']
check(p_nq and p_nq['stats']['basis'] == 5 and p_nq['stats']['booked'] == 2 and p_nq['stats']['declined'] == 1 and p_nq['stats']['missing'] == 2
      and p_nq['previous_total'] == 1 and p_nq['previous'][0]['new_end'] == NEW6.isoformat(),
      f'Serveren: {NQ} har 5 fornyelser (2 Booket, 1 Fravalgt, 2 mangler) og én tidligere periode med ny dækning ({p_nq and p_nq["stats"]})')
s_nq = sapi(window='all', quarters=NQ)['period']
check(s_nq and s_nq['stats']['basis'] == 4 and s_nq['stats']['booked'] == 2 and s_nq['stats']['declined'] == 1 and s_nq['previous_total'] == 1,
      f'Serveren: Subscriptions i {NQ}: 4 aftaler, 2 Booket, 1 Fravalgt, én tidligere periode ({s_nq and s_nq["stats"]})')
f = call('GET', '/api/renewal/facets?' + urllib.parse.urlencode({'view': 'counts'}), profile=ADMIN)[1]
fq = {x['key']: x for x in f.get('quarters', [])}
check(len(fq) == 9 and fq[CQ]['current'] and fq[NQ]['n'] == 5 and fq[NNQ]['n'] == 1 and fq[EMPTYQ]['n'] == 0,   # = periodens grundlag (også tidligere perioder)
      f'Filterpanelets kvartaler: 4 forrige, nuværende og 4 næste med antal = periodens grundlag ({[(k, v["n"]) for k, v in fq.items()]})')
h = api(view='period', quarters=NQ, declined='hide')
check(h['total'] == 3 and h['declined_hidden'] == 1 and h['period']['stats'] == p_nq['stats'], '"Vis fravalgte" fra: listen skjuler 1, tallene er uændrede')

with sync_playwright() as p:
    br = p.chromium.launch()
    ctx = crm_login.browser_context(br, viewport={'width': 1400, 'height': 900})
    ctx.add_init_script("localStorage.setItem('crm_show_collection_modules','1');localStorage.setItem('crm_home_scope','team');localStorage.setItem('crm_me',%s)" % json.dumps(ADMIN))
    pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e))); pg.on('dialog', lambda d: d.accept())
    pg.goto(B); pg.wait_for_timeout(1500)
    pg.click('a.nav-item[href="#renewalPanel"]')
    pg.wait_for_function("document.querySelectorAll('#rnTabs [data-tab=team]').length>0", timeout=30000); pg.wait_for_timeout(900)
    pg.click('#rnTabs [data-tab=team]')   # Anna er ikke ansvarlig for linjerne – teamets arbejdsliste
    pg.wait_for_function("document.querySelectorAll('#rnRows tr[data-rid]').length>0", timeout=30000); pg.wait_for_timeout(900)
    rows = lambda: pg.locator('#rnRows tr[data-rid]').count()
    prevs = lambda: pg.locator('#rnRows tr.crm-prev-row').count()
    card = lambda k: pg.inner_text(f'#rnPCards [data-card={k}] .crm-card-n')
    def settle(ms=700):
        try: pg.wait_for_function("!document.getElementById('rnRows').hasAttribute('aria-busy')", timeout=15000)
        except Exception: pass
        pg.wait_for_timeout(ms)

    print('1) Fornyelsesoverblik – kort og chips uden valgt periode:')
    check(pg.is_hidden('#rnKpis') and pg.locator('#rnPCards [data-card]').count() == 4 and 'i visningen' in pg.inner_text('#rnBasis'),
          'Toplinjens tal er erstattet af fire periodekort; grundlaget er linjerne i visningen')
    chips = pg.eval_on_selector_all('#rnQChips .crm-chip', 'x=>x.map(e=>[e.dataset.q||"",e.textContent.trim(),e.getAttribute("aria-pressed")])')
    check(len(chips) == 5 and chips[0][0] == CQ and '· nu' in chips[0][1] and chips[1][0] == NQ and chips[4][1].startswith('Flere')
          and all(c[2] == 'false' for c in chips[:4]), f'Fire kvartalschips (nuværende "· nu" + 3 næste) og "Flere …"; intet valgt ({chips})')

    print('2) Klik på en kvartalschip:')
    pg.click(f'#rnQChips [data-q="{NQ}"]'); settle()
    check(pg.is_checked('#rnFilters input[name=rnUdl][value=q]') and pg.is_visible('#rnQList') and pg.is_checked(f'#rnQList input[value="{NQ}"]')
          and pg.get_attribute(f'#rnQChips [data-q="{NQ}"]', 'aria-pressed') == 'true', 'Chippen skifter Udløb til Cisco-kvartal; panel og chip viser samme valg')
    check(card('p_booked') == '40 %' and card('p_done') == '60 %' and card('p_declined') == '1' and card('p_missing') == '2',
          f'Kortene = serverens tal: Booket 40 %, Færdigbehandlet 60 %, Fravalgt 1, Mangler booking 2 ({[card(k) for k in ("p_booked", "p_done", "p_declined", "p_missing")]})')
    check(LBL in pg.inner_text('#rnBasis') and '5' in pg.inner_text('#rnBasis'), f'Grundlaget står i klar tekst ({pg.inner_text("#rnBasis")!r})')
    check('2 af 5 linjer' in pg.inner_text('#rnPCards [data-card=p_booked]') and '1 ikke behandlet · 1 i gang' in pg.inner_text('#rnPCards [data-card=p_missing]'),
          'Underteksterne: "2 af 5 linjer" og "1 ikke behandlet · 1 i gang"')
    lab = pg.get_attribute('#rnPCards [data-card=p_booked]', 'aria-label') or ''
    check('Booket, 40 procent, 2 af 5 linjer' in lab, f'Kortet læses samlet op ({lab!r})')
    check(rows() == 3 and prevs() == 1, f'Listen: 3 åbne/bookede linjer (fravalgt skjult) + 1 række fra en afsluttet periode ({rows()}/{prevs()})')
    pr = pg.inner_text('#rnRows tr.crm-prev-row')
    check(DK(LINES[6][0]) in pr and 'Ny dækning til ' + DK(NEW6) in pr and 'Afsluttet periode' in pr and 'Booket' in pr,
          f'Tidligere periode: oprindelig dato, "Ny dækning til {DK(NEW6)}" og "Afsluttet periode" ({pr!r})')
    check(pg.locator('#rnRows tr.crm-prev-row input, #rnRows tr.crm-prev-row select').count() == 0, 'Rækken fra den afsluttede periode kan ikke markeres eller rettes')
    sr = pg.inner_text('#rnRows tr.crm-prev-row .crm-sr')
    check('Booket, afsluttet periode, ny dækning til' in sr, f'Skærmlæser: "{sr}"')
    sh = pg.inner_text('#rnShowing')
    check('1 fra en afsluttet periode kan ikke rettes her' in sh and '1 fravalgte skjult' in sh and 'udløb i ' + LBL in sh,
          f'"Viser …"-linjen siger periode, afsluttet periode og skjulte fravalgte ({sh!r})')
    pg.click('#rnAllPage'); settle(300)
    check('(3)' in pg.inner_text('#rnAllPageTxt') and pg.locator('#rnRows tr[data-rid] input[data-sel]:checked').count() == 3,
          '"Markér alle viste" springer rækken fra den afsluttede periode over')
    pg.click('#rnClearSel'); settle(300)

    print('3) "Vis fravalgte" og kortenes klik:')
    check(not pg.is_checked('#rnShowDeclined'), '"Vis fravalgte" er fra som standard')
    pg.click('#rnShowing [data-show-declined]'); settle()
    check(pg.is_checked('#rnShowDeclined') and rows() == 4 and card('p_booked') == '40 %' and card('p_declined') == '1', '"Vis dem" viser den fravalgte; kortene er uændrede')
    pg.uncheck('#rnShowDeclined'); settle()
    pg.click('#rnPCards [data-card=p_declined]'); settle()
    check(pg.get_attribute('#rnPCards [data-card=p_declined]', 'aria-pressed') == 'true' and pg.is_checked('#rnShowDeclined') and rows() == 1 and prevs() == 0
          and card('p_booked') == '40 %', 'Klik på Fravalgt: listen viser den fravalgte, "Vis fravalgte" slås til, kortene hopper ikke')
    pg.click('#rnPCards [data-card=p_missing]'); settle()
    check(pg.get_attribute('#rnPCards [data-card=p_missing]', 'aria-pressed') == 'true' and rows() == 2
          and pg.is_checked('#rnFilters input[name=rnCat][value=none]') and pg.is_checked('#rnFilters input[name=rnCat][value=in_progress]'),
          'Klik på Mangler booking: Ikke behandlet + I gang (statusfilteret følger med)')
    pg.click('#rnPCards [data-card=p_missing]'); settle()
    check(pg.get_attribute('#rnPCards [data-card=p_missing]', 'aria-pressed') == 'false' and not pg.is_checked('#rnFilters input[name=rnCat][value=none]'),
          'Klik igen fjerner filteret')
    pg.uncheck('#rnShowDeclined'); settle()

    print('4) Flere kvartaler, mindst ét og datointerval:')
    pg.check(f'#rnQList input[value="{NNQ}"]'); settle()
    check(card('p_missing') == '3' and pg.get_attribute(f'#rnQChips [data-q="{NNQ}"]', 'aria-pressed') == 'true'
          and home._quarter_label(NNQ) in pg.inner_text('#rnBasis') and ' og ' in pg.inner_text('#rnBasis'),
          'To kvartaler: tallene lægges sammen (6 fornyelser, 3 mangler); chippen følger panelet')
    pg.click(f'#rnQChips [data-q="{NQ}"]'); settle()
    check(not pg.is_checked(f'#rnQList input[value="{NQ}"]') and card('p_missing') == '1', 'Chippen vælger kvartalet fra – panelet følger med')
    pg.click(f'#rnQList input[value="{NNQ}"]'); pg.wait_for_timeout(600)
    check(pg.is_checked(f'#rnQList input[value="{NNQ}"]') and 'Mindst ét kvartal' in pg.evaluate("(document.getElementById('crmAnnounce')||{}).textContent||''"),
          'Det sidste kvartal kan ikke vælges fra ("Mindst ét kvartal skal være valgt")')
    pg.check('#rnFilters input[name=rnUdl][value=range]'); settle(300)
    check(pg.is_visible('#rnFrom') and pg.is_hidden('#rnQList'), 'Datointerval viser Fra/Til dato (flyttet fra "Mere")')
    lo, hi = home._quarter_bounds(NQ)
    pg.fill('#rnFrom', lo.isoformat()); pg.dispatch_event('#rnFrom', 'change'); settle(300)
    pg.fill('#rnTo', hi.isoformat()); pg.dispatch_event('#rnTo', 'change'); settle()
    check(card('p_booked') == '40 %' and card('p_done') == '60 %' and prevs() == 1 and LBL in pg.inner_text('#rnBasis'),   # et helt kvartal vises som kvartal
          f'Datointervallet = samme tal som kvartalet ({pg.inner_text("#rnBasis")!r})')
    check(all(pg.get_attribute(f'#rnQChips [data-q="{q}"]', 'aria-pressed') == 'false' for q in (CQ, NQ, NNQ)), 'Med Datointerval er ingen chip valgt')

    print('5) Tom periode og Nulstil:')
    pg.click(f'#rnQChips [data-q="{EMPTYQ}"]'); settle()
    check(card('p_booked') == '–' and card('p_missing') == '–' and 'Ingen linjer i perioden' in pg.inner_text('#rnPCards')
          and 'Ingen fornyelser udløber i ' + home._quarter_label(EMPTYQ) in pg.inner_text('#rnRows'), 'Tom periode: "–" (ikke "0 %") og en klar tom-tekst')
    pg.click('#rnReset'); settle()
    check(pg.is_checked('#rnFilters input[name=rnUdl][value=""]') and pg.is_hidden('#rnQList') and 'i visningen' in pg.inner_text('#rnBasis')
          and all(c == 'false' for c in pg.eval_on_selector_all('#rnQChips [data-q]', 'x=>x.map(e=>e.getAttribute("aria-pressed"))')), 'Nulstil fjerner perioden')

    print('6) Subscriptions:')
    pg.click('a.nav-item[href="#subPanel"]'); pg.wait_for_timeout(1500)
    pg.click('#subTabs [data-tab=team]'); pg.wait_for_timeout(1200)
    scard = lambda k: pg.inner_text(f'#subStats [data-card={k}] .crm-card-n')
    check(pg.locator('#subStats [data-card]').count() == 4 and pg.locator('#subQChips [data-q]').count() == 4 and 'aftaler i visningen' in pg.inner_text('#subBasis'),
          'Fire periodekort og kvartalschips over listen')
    pg.click(f'#subQChips [data-q="{NQ}"]'); pg.wait_for_timeout(1500)
    check(pg.input_value('#subWindow') == 'q' and pg.is_visible('#subQPop') and scard('p_booked') == '50 %' and scard('p_done') == '75 %'
          and scard('p_declined') == '1' and scard('p_missing') == '1', f'Subscriptions: Booket 50 %, Færdigbehandlet 75 % (aftaler) ({[scard(k) for k in ("p_booked", "p_done", "p_declined", "p_missing")]})')
    srows = lambda: pg.locator('#subRows tr[data-sid]').count()
    spr = pg.inner_text('#subRows tr.crm-prev-row') if pg.locator('#subRows tr.crm-prev-row').count() else ''
    check(srows() == 2 and 'Ny fornyelse til ' + DK(NEW_S4) in spr and 'Afsluttet periode' in spr and pg.locator('#subRows tr.crm-prev-row input').count() == 0,
          f'Listen: 2 aftaler (fravalgt skjult) + den afsluttede periode skrivebeskyttet ({srows()}, {spr!r})')
    ss = pg.inner_text('#subShowing')
    check('1 fravalgte skjult' in ss and '1 fra en afsluttet periode' in ss, f'"Viser …"-linjen ({ss!r})')
    pg.check('#subShowDeclined'); pg.wait_for_timeout(1200)
    check(srows() == 3 and scard('p_booked') == '50 %', '"Vis fravalgte" viser den fravalgte aftale; kortene er uændrede')
    pg.click('#subStats [data-card=p_booked]'); pg.wait_for_timeout(1200)
    # Review AFL-157-2: kortet tæller også den tidligere bookede periode – den skal stå i listen (skrivebeskyttet) ved klik
    check(srows() == 1 and pg.locator('#subRows tr.crm-prev-row').count() == 1 and 'SubPU00004' in pg.inner_text('#subRows tr.crm-prev-row')
          and pg.get_attribute('#subStats [data-card=p_booked]', 'aria-pressed') == 'true' and 'Viser 2 aftaler' in pg.inner_text('#subShowing'),
          'Klik på Booket viser begge bookede fornyelser i perioden: den nuværende og den afsluttede (skrivebeskyttet)')
    pg.click('#subStats [data-card=p_booked]'); pg.wait_for_timeout(900)
    pg.click('#subStats [data-card=p_missing]'); pg.wait_for_timeout(1200)
    check(srows() == 1 and pg.locator('#subRows tr.crm-prev-row').count() == 0, 'Klik på Mangler booking: ingen afsluttet periode (den var booket)')
    pg.click('#subStats [data-card=p_missing]'); pg.wait_for_timeout(900)
    pg.select_option('#subStatus', 'booked'); pg.wait_for_timeout(1200)
    check(srows() == 1 and pg.locator('#subRows tr.crm-prev-row').count() == 1, 'Statusfilteret Booket viser også den afsluttede bookede periode')
    pg.select_option('#subStatus', ''); pg.wait_for_timeout(900)
    pg.click('#subStats [data-card=p_booked]'); pg.wait_for_timeout(1200)
    pg.click('#subStats [data-card=p_booked]'); pg.wait_for_timeout(900)
    pg.click('#subReset'); pg.wait_for_timeout(1200)
    check(pg.input_value('#subWindow') == 'counts' and pg.is_hidden('#subQPop') and not pg.is_checked('#subShowDeclined'), 'Nulstil filtre fjerner perioden og "Vis fravalgte"')

    print('7) Min side – Status i kvartalet:')
    pg.click('a.nav-item[href="#homePanel"]'); pg.wait_for_timeout(2500)
    cq = api(view='period', quarters=CQ)['period']['stats']
    hc = lambda k: pg.inner_text(f'#homePCards [data-card={k}] .crm-card-n')
    pct = lambda v: (f'{v:.1f}'.rstrip('0').rstrip('.').replace('.', ',')) + ' %'
    check(pg.is_visible('#homePeriod') and home._quarter_label(CQ) in pg.inner_text('#homePeriodH') and cq['basis'] == 2
          and hc('p_booked') == pct(cq['booked_percent']) and hc('p_missing') == str(cq['missing']),
          f'Min side viser de samme tal som overblikket for {CQ} ({hc("p_booked")} / {hc("p_missing")} – {cq})')
    check('Subscriptions:' in pg.inner_text('#homePSubs'), 'Én linje for Subscriptions (aftaler lægges ikke sammen med linjer)')
    pg.click('#homePCards [data-card=p_booked]'); pg.wait_for_timeout(2500)
    check(pg.evaluate("document.body.dataset.view") == 'renewal' and pg.is_checked('#rnFilters input[name=rnUdl][value=q]')
          and pg.is_checked(f'#rnQList input[value="{CQ}"]') and pg.is_checked('#rnFilters input[name=rnCat][value=booked]') and rows() == 1,
          'Klik på et kort åbner Fornyelsesoverblikket med samme kvartal og filter')
    check(not errs, f'Ingen JavaScript-fejl ({errs})')
    ctx.close()

    print('8) Smal skærm (375 px) og tastatur:')
    ctx = crm_login.browser_context(br, viewport={'width': 375, 'height': 800})
    ctx.add_init_script("localStorage.setItem('crm_show_collection_modules','1');localStorage.setItem('crm_me',%s)" % json.dumps(ADMIN))
    mp = ctx.new_page(); merrs = []; mp.on('pageerror', lambda e: merrs.append(str(e)))
    mp.goto(B + '/#renewalPanel'); mp.wait_for_timeout(3000)
    try: mp.wait_for_function("document.querySelectorAll('#rnQChips [data-q]').length===4", timeout=20000)
    except Exception: pass
    mp.click(f'#rnQChips [data-q="{NQ}"]'); mp.wait_for_timeout(2000)
    sw = mp.evaluate('document.documentElement.scrollWidth')
    check(sw <= 375, f'Ingen vandret rulning af siden ({sw} px)')
    cols = mp.evaluate("getComputedStyle(document.getElementById('rnPCards')).gridTemplateColumns.split(' ').length")
    hmin = mp.eval_on_selector_all('#rnQChips .crm-chip', 'x=>Math.min(...x.map(e=>e.getBoundingClientRect().height))')
    check(cols == 2 and hmin >= 44, f'Periodekort 2 × 2 og chips mindst 44 px høje ({cols} kolonner, {hmin} px)')
    check(mp.evaluate("getComputedStyle(document.getElementById('rnQChips')).overflowX") in ('auto', 'scroll'), 'Chipsrækken ruller vandret i sin egen række')
    mp.focus(f'#rnQChips [data-q="{NNQ}"]'); mp.keyboard.press('Space'); mp.wait_for_timeout(2000)
    check(mp.get_attribute(f'#rnQChips [data-q="{NNQ}"]', 'aria-pressed') == 'true', 'Mellemrum på en chip vælger kvartalet til')
    mp.click('#rnQChips [data-qmore]'); mp.wait_for_timeout(1200)
    check(mp.is_visible('#rnQList') and mp.evaluate("document.activeElement&&document.activeElement.name") == 'rnQtr', '"Flere …" åbner panelets kvartalsliste med fokus')
    check(not merrs, f'Ingen JavaScript-fejl på smal skærm ({merrs})')
    br.close()

print('\nRESULTAT:', 'ALLE OK' if not fails else f'{len(fails)} FEJL')
sys.exit(1 if fails else 0)
