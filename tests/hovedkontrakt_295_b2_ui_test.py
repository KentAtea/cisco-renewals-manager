"""#295 afsnit B, PR B2 i brugerfladen (krav 16–17; designspec afsnit 14, tillæg 1 afsnit 5 og tillæg 3; ejerens beslutning AFL-I295-16).

Kontrollerer:
 1. Gentegningskladde med én debitor: fed "Opret Navision-kladden på hovedkontrakt 40012 (nyeste)", debitor og start, "Linjerne ligger
    i dag på 40012 (2 linjer) og 39877 (1 linje)", "1 linje har ingen hovedkontrakt endnu", lille forklaring, Kopiér 40012 (besked
    "Kopieret" i aria-live, udklipsholderen har nummeret), kolonnen Hovedkontrakt med "ingen (ny enhed)".
 2. Kladde med flere debitorer: ét forslag pr. debitor i E6-boksen med Kopiér; spærret debitor med mærket "Spærret i Navision" og
    advarslen i "Saml alt på én debitor" (forslaget vises – intet blokeres); debitor uden åben kontrakt = forklaring; linjer uden
    debitor = gul besked + "Åbn Uden debitor" (åbner fanen Uden debitor i Kundekartoteket).
 3. Renewal-tilbuddet: hjælpeteksten under Navision-kladdenummer (samme forslag, linjernes kontrakter, Kopiér), feltet Debitor nr.
    styrer debitoren, spærret debitor med advarsel, flere debitorer = ét forslag pr. debitor, intet udfyldes (Navision-kladdenummer
    tomt), ingen hjælpetekst på EA-tilbud.
 4. Uden Navision-data: kladden viser "Hovedkontrakt kommer, når Navision-data er indlæst." og stadig den gule besked om linjer uden
    debitor med "Åbn Uden debitor" (review AFL-320-2); tilbuddet intet (tjekket før QS-filen med kolonnerne).
 5. 375 px: ingen vandret rulning, Kopiér mindst 44 px. Ingen JavaScript-fejl.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data.
Kør fra repo-roden: python tests/hovedkontrakt_295_b2_ui_test.py"""
import crm_login as L
import sys, os, io, datetime
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
from playwright.sync_api import sync_playwright
import qs

B = L.B
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
END = T + datetime.timedelta(days=60)
F = lambda d: d.strftime('%d-%b-%Y')
X = lambda d: (d - datetime.date(1899, 12, 30)).days
os.makedirs('shots', exist_ok=True)
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
MAIN_H = ['SP_MainContractNo', 'SP_MainContractBilltoCustomerNo', 'SP_MainContractStartingDate', 'SP_MainContractExpirationDate', 'SP_MainContractChangeStatus']
H_ALL = list(qs.HEADERS.values())
H_OLD = [h for h in H_ALL if h not in MAIN_H]
D_NEW, D_OLD = datetime.date(2026, 4, 1), datetime.date(2025, 4, 1)
NAMES = {'10001': 'TESTKUNDE ALFA HOLDING A/S', '10002': 'TESTKUNDE ALFA DANMARK A/S', '10003': 'TESTKUNDE ALFA SVERIGE AB', '10004': 'TESTKUNDE ALFA NORGE AS'}
SPAERRET = {'10003': 'Alle'}
REL = {'10002': '10001', '10003': '10001', '10004': '10001'}
ACC = {'10001': '7501', '10002': '7502', '10003': '7503', '10004': '7504'}
QS = {'295701': ('10002', '40012', D_NEW, 'Åben'), '295702': ('10002', '40012', D_NEW, 'Åben'), '295703': ('10002', '39877', D_OLD, 'Åben'),
      '295704': ('10002', '', '', ''), '295711': ('10003', '40031', D_NEW, 'Åben'), '295721': ('10001', '40020', datetime.date(2026, 6, 1), 'Åben'),
      '295731': ('10004', '40040', D_NEW, 'Låst')}
CISCO = sorted(QS) + ['295741']   # 295741: uden QS-linje og uden debitor
def end_of(inst): return END + datetime.timedelta(days=int(inst[-2:]))


def ccwr_file():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', F(T)]); ws.write_row(4, 0, HDR)
    for i, inst in enumerate(CISCO):
        cid = ACC[QS[inst][0]] if inst in QS else '7599'
        row = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9297%03d' % i, 'Status': 'ACTIVE', 'End Date': F(end_of(inst)),
               'Start Date': F(end_of(inst) - datetime.timedelta(days=364)), 'PAK/Serial Number': 'HC' + inst, 'Instance Number': inst, 'Service SKU': 'CON-SNT-C9300',
               'Service Level/Offer Type': 'SNT', 'End Customer ID': cid, 'End Customer Name': 'TESTKONTO ' + cid, 'End Customer GU': '9' + cid,
               'End Customer GU Name': 'TESTKONTO ' + cid, 'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
        ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
    wb.close(); return b.getvalue()


def qs_file(headers):
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Sheet1'); ws.write_row(0, 0, headers)
    for i, (inst, (no, kno, start, status)) in enumerate(sorted(QS.items())):
        d = {'TableName': 'Service', '[D Item Name]': 'C9300-48P', 'D Service Level': 'SNT', 'Debitor Navn': NAMES[no], 'Debitor Nummer': no,
             'KoncernRelation': REL.get(no, ''), 'Spærret': SPAERRET.get(no, 'Nej'), 'Quantity': 1, 'InstansId': inst, 'SerieNummer': 'HC' + inst,
             '[D Item End Date]': X(end_of(inst)), 'Servicetilstand': 'Tilvalgt', 'SP_MainContractNo': kno, 'SP_MainContractBilltoCustomerNo': no if kno else '',
             'SP_MainContractStartingDate': X(start) if start else '', 'SP_MainContractExpirationDate': X(datetime.date(2027, 3, 31)) if kno else '',
             'SP_MainContractChangeStatus': status}
        for j, h in enumerate(headers):
            v = d.get(h, '')
            (ws.write_number if isinstance(v, (int, float)) else ws.write_string)(1 + i, j, v if isinstance(v, (int, float)) else str(v))
    wb.close(); return b.getvalue()


def imp(headers):
    st, pv = L.call('POST', '/api/pmc/import', body=qs_file(headers), headers={'X-Filename': 'QS.xlsx'})
    st2, x = L.call('POST', '/api/qs/confirm', {'token': pv.get('token')})
    L.call('GET', '/api/renewal?limit=10')
    return st == 200 and st2 == 200


def new_basket(insts, name):
    st, ov = L.call('GET', '/api/renewal?tab=team&limit=100')
    O = {r['instance']: r for r in ov['rows']}
    st, r = L.call('POST', '/api/baskets/move', {'source': 'overview', 'rids': [O[n]['rid'] for n in insts], 'build': ov['build'],
                                                'target': {'new': {'name': name}}, 'confirm': True})
    return st, r


print('0) Opdigtede data')
L.admin_sid()
st, pv = L.call('POST', '/api/ccwr/preview', body=ccwr_file(), headers={'X-Filename': 'svc.xlsx'})
st2, _ = L.call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'})
check(st == 200 and st2 == 200, 'CCW-R-filen er indlæst')
L.call('GET', '/api/renewal?limit=10')
check(imp(H_OLD), 'QS-fil UDEN hovedkontrakt-kolonnerne er indlæst')
st, b0 = new_basket(['295701', '295702', '295741'], 'Uden Navision-data')   # 295741: uden debitor (review AFL-320-2)
check(st == 200, f'Kladde før Navision-data ({st})')

errors = []
with sync_playwright() as p:
    br = p.chromium.launch()
    def page(w=1440, h=1000, profile=''):
        ctx = br.new_context(viewport={'width': w, 'height': h}, device_scale_factor=1)
        ctx.grant_permissions(['clipboard-read', 'clipboard-write'], origin=B)
        L.login_context(ctx, profile)
        pg = ctx.new_page(); pg.on('pageerror', lambda e: errors.append(str(e)))
        return pg
    def open_basket(pg, number):
        L.nav(pg, '#basketPanel'); pg.wait_for_selector('#bkList tr[data-bk]', timeout=15000); pg.wait_for_timeout(500)
        pg.click('#bkList tr[data-bk] >> text=' + number); pg.wait_for_selector('#bkDetail h3', timeout=8000); pg.wait_for_timeout(500)
    def quote_page(pg, lines, kind='renewal'):
        L.nav(pg, '#createPanel', kind); pg.wait_for_timeout(800)
        pg.evaluate("async l=>{source=l;await qDebCheck()}", lines); pg.wait_for_timeout(400)

    pg = page()
    pg.goto(B + '/'); pg.wait_for_timeout(1500)
    print('4) Uden Navision-data')
    open_basket(pg, b0['target'])
    t = pg.inner_text('#bkDetail')
    check('Hovedkontrakt kommer, når Navision-data er indlæst.' in t and pg.locator('#bkDetail .hk-box').count() == 0, 'Kladden: "Hovedkontrakt kommer, når Navision-data er indlæst."')
    # Review AFL-320-2 (P2): uden Navision-data vises beskeden om linjer uden debitor og "Åbn Uden debitor" stadig
    ud = pg.inner_text('#bkDetail .hk-uden') if pg.locator('#bkDetail .hk-uden').count() else ''
    check('1 linje har ingen debitor. Placér dem i Kundekartoteket for at få et forslag til hovedkontrakt.' in ud
          and pg.locator('#bkDetail .hk-uden [data-hk-uden]').count() == 1, f'Uden Navision-data: også den gule besked om linjer uden debitor med "Åbn Uden debitor" ({ud[:90]!r})')
    pg.click('#bkDetail [data-hk-uden]'); pg.wait_for_timeout(1200)
    check(pg.get_attribute('#customerPanel .kc-tabs button[data-tab="uden"]', 'aria-pressed') == 'true', '… og linket åbner fanen Uden debitor i Kundekartoteket')
    quote_page(pg, [{'instance': '295701', 'serial': ''}])
    check(not pg.is_visible('#hkHint'), 'Tilbuddet viser intet uden Navision-data')

    check(imp(H_ALL), 'QS-fil MED hovedkontrakt-kolonnerne er indlæst')
    for no, rel in REL.items():
        L.call('POST', '/api/kundekort/act', {'action': 'under', 'debitor': no, 'target': rel})
    L.call('GET', '/api/renewal?limit=10')
    st, b1 = new_basket(['295701', '295702', '295703', '295704'], 'Én debitor')
    st2, b2 = new_basket(['295711', '295731', '295741', '295701'], 'Flere debitorer')
    check(st == 200 and st2 == 200, 'To kladder oprettet')

    print('1) Kladde med én debitor')
    open_basket(pg, b1['target'])
    box = pg.inner_text('#bkDetail .hk-box')
    check('Opret Navision-kladden på hovedkontrakt 40012 (nyeste)' in box and pg.locator('#bkDetail .hk-box b').first.inner_text().startswith('Opret Navision-kladden'),
          f'Fed forslagstekst ({box[:80]!r})')
    check('Debitor 10002 TESTKUNDE ALFA DANMARK A/S · start 01-04-2026' in box, 'Debitor og startdato')
    check('Linjerne ligger i dag på 40012 (2 linjer) og 39877 (1 linje).' in box and '1 linje har ingen hovedkontrakt endnu.' in box, 'Flere kontrakter og linje uden kontrakt')
    check('Nyeste = seneste startdato, ved samme dato det højeste nummer.' in box, 'Den lille forklaring')
    pg.click('#bkDetail .hk-box [data-hk-copy="40012"]'); pg.wait_for_timeout(400)
    said = pg.inner_text('#bkDetail .hk-box .hk-copied')
    clip = pg.evaluate('navigator.clipboard.readText()')
    check(said == 'Kopieret' and pg.get_attribute('#bkDetail .hk-box .hk-copied', 'aria-live') == 'polite' and clip == '40012',
          f'Kopiér 40012: "Kopieret" læses op og udklipsholderen har nummeret ({said!r}, {clip!r})')
    th = pg.eval_on_selector_all('#bkDetail thead th', 'x=>x.map(e=>e.innerText.trim())')
    cells = pg.eval_on_selector_all('#bkDetail tbody tr td:nth-child(5)', 'x=>x.map(e=>e.innerText.trim())')
    check('Hovedkontrakt' in th and sorted(cells) == sorted(['40012', '40012', '39877', 'ingen (ny enhed)']), f'Kolonnen Hovedkontrakt ({cells})')
    pg.screenshot(path='shots/hk295b2_basket.png', full_page=False)

    print('2) Kladde med flere debitorer')
    open_basket(pg, b2['target'])
    deb = pg.inner_text('#bkDetail .bk-debbox')
    check('10002 TESTKUNDE ALFA DANMARK A/S · 1 linje · hovedkontrakt 40012 (nyeste)' in deb and pg.locator('#bkDetail .bk-debbox [data-hk-copy="40012"]').count() == 1,
          'Ét forslag pr. debitor med Kopiér')
    check('hovedkontrakt 40031 (nyeste) · Spærret i Navision' in deb and pg.locator('#bkDetail .bk-debbox [data-hk-copy="40031"]').count() == 1,
          'Spærret debitor: forslaget vises med mærket "Spærret i Navision"')
    check('10004 TESTKUNDE ALFA NORGE AS · 1 linje · ingen åben hovedkontrakt' in deb, 'Debitor uden åben kontrakt: ingen forslag')
    ud = pg.inner_text('#bkDetail .hk-uden')
    check('1 linje har ingen debitor. Placér dem i Kundekartoteket for at få et forslag til hovedkontrakt.' in ud, 'Gul besked om linjer uden debitor')
    pg.check('#bkDetail input[name=bkBill][value=one]'); pg.wait_for_timeout(300)
    pg.select_option('#bkBillDeb', '10003'); pg.wait_for_timeout(300)
    deb = pg.inner_text('#bkDetail .bk-debbox')
    check('Opret Navision-kladden på hovedkontrakt 40031 (nyeste) for debitor 10003.' in deb and 'Debitor 10003 er spærret i Navision (Alle).' in deb
          and 'overtager 10003 alle 4 linjer' in deb, 'Saml alt på spærret debitor: forslag + advarsel, intet blokeres')
    check(pg.locator('#bkDetail .bk-debbox .hk-blocked').get_attribute('role') == 'note', 'Advarslen har role="note"')
    pg.select_option('#bkBillDeb', '10001'); pg.wait_for_timeout(300)
    check('Opret Navision-kladden på hovedkontrakt 40020 (nyeste) for debitor 10001.' in pg.inner_text('#bkDetail .bk-debbox'), 'Saml alt på den øverste debitor: dens nyeste kontrakt')
    pg.screenshot(path='shots/hk295b2_basket_multi.png', full_page=False)
    pg.click('#bkDetail [data-hk-uden]'); pg.wait_for_timeout(1200)
    check(pg.get_attribute('#customerPanel .kc-tabs button[data-tab="uden"]', 'aria-pressed') == 'true', '"Åbn Uden debitor" åbner fanen i Kundekartoteket')

    print('3) Renewal-tilbuddet')
    quote_page(pg, [{'instance': i, 'serial': ''} for i in ('295701', '295702', '295703', '295704')])
    h = pg.inner_text('#hkHint') if pg.is_visible('#hkHint') else ''
    check('Hovedkontrakt i Navision: 40012 (nyeste) for debitor 10002' in h and 'linjerne ligger i dag på 40012 (2 linjer) og 39877 (1 linje)' in h
          and '1 linje uden hovedkontrakt' in h and pg.locator('#hkHint [data-hk-copy="40012"]').count() == 1, f'Hjælpeteksten under Navision-kladdenummer ({h[:160]!r})')
    check(pg.input_value('#draft') == '', 'Feltet Navision-kladdenummer udfyldes ikke (krav 17)')
    check(pg.get_attribute('#hkHint', 'role') == 'note', 'Hjælpeteksten har role="note"')
    pg.fill('#debtor_number', '10001'); pg.wait_for_timeout(1200)
    h = pg.inner_text('#hkHint')
    check('Hovedkontrakt i Navision: 40020 (nyeste) for debitor 10001' in h, f'Feltet Debitor nr. styrer forslaget ({h[:90]!r})')
    pg.fill('#debtor_number', ''); pg.wait_for_timeout(1000)
    quote_page(pg, [{'instance': '', 'serial': 'HC295711'}])
    h = pg.inner_text('#hkHint')
    check('40031 (nyeste) for debitor 10003' in h and 'Debitor 10003 er spærret i Navision (Alle).' in h, 'Spærret debitor i tilbuddet: forslag + advarsel')
    quote_page(pg, [{'instance': i, 'serial': ''} for i in ('295701', '295711', '295741')])
    h = pg.inner_text('#hkHint')
    check('Opret en Navision-kladde pr. debitor: 10002 → hovedkontrakt 40012 (nyeste) · 10003 → hovedkontrakt 40031 (nyeste) · spærret' in h
          and '1 linje har ingen debitor' in h, f'Flere debitorer: ét forslag pr. debitor ({h[:200]!r})')
    pg.evaluate("source=[]")   # ellers spørger programmet om at kassere de ugemte linjer, før tilbudstypen skifter
    quote_page(pg, [{'instance': '295701', 'serial': ''}], kind='ea')
    check(pg.evaluate("document.body.dataset.qkind") == 'ea' and not pg.is_visible('#hkHint'), 'Ingen hjælpetekst på EA-tilbud')
    pg.close()

    print('5) 375 px')
    pm = page(375, 800)
    pm.goto(B + '/'); pm.wait_for_timeout(1500)
    open_basket(pm, b1['target'])
    sw = pm.evaluate('document.documentElement.scrollWidth')
    hgt = pm.eval_on_selector('#bkDetail .hk-box [data-hk-copy]', 'b=>b.getBoundingClientRect().height')
    check(sw <= 375 and hgt >= 44, f'375 px: ingen vandret rulning ({sw}), Kopiér mindst 44 px ({hgt})')
    pm.screenshot(path='shots/hk295b2_375.png', full_page=True)
    pm.close()
    br.close()

check(not errors, f'Ingen JavaScript-fejl ({errors[:3]})')
print()
if fails:
    print(f'{len(fails)} FEJL'); sys.exit(1)
print('ALLE #295 B2-BRUGERFLADETESTS OK')
