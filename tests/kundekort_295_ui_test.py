"""#295 (v1.58.0, PR A2) i brugerfladen: kundekortet på Navision-debitorer.

Designspec issuecomment-6763125372 + tillæg 1 (-6765147194), tillæg 3 (-6768136848) og Cisco-konti som oplysning
(-6768228826). Kontrollerer i browseren:
 1. Listen: ét kort pr. koncern, "Debitor … · n debitorer · n linjer", mærkerne "n forslag", "Fejl i Navisions koncernrelation"
    og "n linjer uden debitor foreslået her", fanerne Kunder · Uden debitor · Ikke koblet, "Vis kun kunder med forslag".
 2. Søgning: koncernen findes på en underdebitors navn/nummer og Ciscos kontonavn ("Fundet: debitor …"); ingen resultater
    = "Ingen kunder passer til …" + Ryd søgning.
 3. Kortet: overskrift = øverste debitors navn, linjen under, Forslag med kilde, fejl-forklaringen, debitortabellen
    (alt sammenfoldet), ＋ folder ud med linjer, Cisco-konti som oplysning (blå brikker uden fokus) og placerede konti.
 4. Læg under fra et forslag: dialog med forklaring, ansvarlig-linjen ("n linjer får en anden ansvarlig"), gem, grøn besked
    med Fortryd, fokus på den nye række, aktivitetslog; Fortryd lægger tilbage.
 5. Læg alle n under (E8): kun Navision-forslag, én bekræftelse, én hændelse pr. debitor, Fortryd lægger alle tilbage.
 6. Læg sammen / Del op / Løsn / Flyt (tillæg 1 afsnit 1) og Ikke samme koncern + Fortryd afvisning.
 7. Uden debitor: Cisco-konti med forslag (Placér på …) og uden forslag; placér gælder kontoen; Fortryd; aftaler uden
    sikker kunde.
 8. Ansvarlig, note og kontakter pr. debitor (E2): øverste debitors øverst; underdebitorens inde i rækken.
 9. #229-vinduet (E3): "Gælder for" Hele koncernen / Kun debitor, Gem-knappens tekst.
10. Kundestruktur i Data og import (afløser Kundematch) med links til Kundekartoteket.
11. Rettigheder: Bo (kun Se på Kundekartotek) ser kortet uden knapper og info-beskeden; "Se som …" spærret.
12. 375 px: ingen vandret rulning, ＋ og handlinger mindst 44 px, dialogen fylder skærmen. Ingen JavaScript-fejl.
Kræver kørende server (python app.py) i en mappe UDEN rigtig renewals.db (tom database). Kun opdigtede data (TESTKUNDE
ALFA/BETA/EPSILON, debitor 100xx, Anna/Bo/Carl). Kør fra repo-roden: python tests/kundekort_295_ui_test.py"""
import crm_login as L
import sys, os, io, datetime, sqlite3
sys.path.insert(0, os.path.abspath('.'))
sys.path.insert(0, os.path.abspath('xlsxwriter_vendor.zip'))
import openpyxl, xlsxwriter
from playwright.sync_api import sync_playwright
import qs

B = L.B
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None
T = datetime.date.today()
END = T + datetime.timedelta(days=80)
F = lambda d: d.strftime('%d-%b-%Y')
os.makedirs('shots', exist_ok=True)
DB = os.path.abspath('renewals.db')
HDR = [h for h in next(list(r) for r in openpyxl.load_workbook('testdata/synth_ccwr_services.xlsx', read_only=True).active.iter_rows(values_only=True)
                       if r and 'Product /Offer Name' in r) if h]
HOLD, DK, SE, SE2, FI, NO, EPS, GAM = ('TESTKUNDE ALFA HOLDING A/S', 'TESTKUNDE ALFA DANMARK A/S', 'TESTKUNDE ALFA SVERIGE AB', 'TESTKUNDE ALFA SVERIGE AB',
                                       'TESTKUNDE ALFA FINLAND OY', 'TESTKUNDE ALFA NORGE AS', 'TESTKUNDE EPSILON A/S', 'TESTKUNDE GAMMA ApS')
# Debitorer i QS: nummer -> (navn, KoncernRelation, Spærret, Look-Up Customer Name)
DEBS = {'10001': (HOLD, '', '', ''), '10002': (DK, '10001', '', ''), '10003': (SE, '10001', '', ''), '10013': (SE2, '10001', '', ''),
        '10005': (FI, '10001', 'Ja', ''), '10006': (NO, '10007', '', ''), '10007': ('TESTKUNDE ALFA NORGE HOLDING AS', '10008', '', ''),
        '10008': ('TESTKUNDE ALFA NORDEN AS', '', '', ''), '10021': (EPS, '', '', '')}
# Cisco-linjer: (instans, serie, GU, konto-ID, kontonavn, debitornummer i QS ('' = ingen QS-linje), QS-ansvarlig)
CISCO = [('295001', 'KK01', '900100', '7001', 'TESTKUNDE ALFA DK', '10002', 'Bo'), ('295002', 'KK02', '900100', '7001', 'TESTKUNDE ALFA DK', '10002', 'Bo'),
         ('295003', 'KK03', '900100', '7001', 'TESTKUNDE ALFA DK', '10002', ''), ('295004', 'KK04', '900100', '7001', 'TESTKUNDE ALFA DK', '10003', 'Carl'),
         ('295011', 'KK11', '900100', '7002', 'TESTKUNDE ALFA NORDIC', '10003', 'Carl'), ('295012', 'KK12', '900100', '7002', 'TESTKUNDE ALFA NORDIC', '10013', ''),
         ('295021', 'KK21', '900100', '7003', 'TESTKUNDE ALFA HOLDING', '10001', 'Anna'), ('295022', 'KK22', '900100', '7003', 'TESTKUNDE ALFA HOLDING', '10001', ''),
         ('295031', 'KK31', '900100', '7004', 'TESTKUNDE ALFA FINLAND', '10005', ''), ('295041', 'KK41', '900200', '7005', 'TESTKUNDE ALFA NORGE', '10006', ''),
         ('295051', 'KK51', '900500', '7051', 'TESTKONTO EPSILON', '10021', 'Anna'), ('295052', 'KK52', '900500', '7051', 'TESTKONTO EPSILON', '', ''),
         ('295053', 'KK53', '900500', '7051', 'TESTKONTO EPSILON', '', ''), ('295061', 'KK61', '900600', '7061', GAM, '', ''),
         ('295062', 'KK62', '900600', '7061', GAM, '', '')]


def ccwr_file():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('LineDetails')
    ws.write_row(0, 0, ['Report']); ws.write_row(2, 0, ['Date', T.strftime('%d-%b-%Y')]); ws.write_row(4, 0, HDR)
    for i, (inst, ser, gu, ec, ecn, *_) in enumerate(CISCO):
        row = {'Product /Offer Name': 'C9300-48P', 'Subscription ID/Contract Number': '9295%03d' % i, 'Status': 'ACTIVE', 'End Date': F(END + datetime.timedelta(days=i)),
               'Start Date': F(END - datetime.timedelta(days=364)), 'PAK/Serial Number': ser, 'Instance Number': inst, 'Service SKU': 'CON-SNT-C9300',
               'Service Level/Offer Type': 'SNT', 'End Customer ID': ec, 'End Customer Name': ecn, 'End Customer GU': gu, 'End Customer GU Name': ecn,
               'Item Type': 'CHASSIS', 'Major/Minor': 'Major', 'Quantity': '1'}
        ws.write_row(5 + i, 0, [row.get(h, '') for h in HDR])
    wb.close(); return b.getvalue()


H = list(qs.HEADERS.values())
def qs_file():
    b = io.BytesIO(); wb = xlsxwriter.Workbook(b, {'in_memory': True}); ws = wb.add_worksheet('Sheet1'); ws.write_row(0, 0, H)
    rows = [c for c in CISCO if c[5]]
    for i, (inst, ser, gu, ec, ecn, no, owner) in enumerate(rows):
        name, rel, blocked, lookup = DEBS[no]
        d = {h: '' for h in H}
        d.update({'TableName': 'Service', '[D Item Name]': 'C9300-48P', 'D Service Level': 'SNT', 'Debitor Navn': name, 'Debitor Nummer': no,
                  'KoncernRelation': rel, 'Spærret': blocked, 'Look-Up Customer Name': lookup, 'Quantity': 1, 'InstansId': inst, 'SerieNummer': ser,
                  '[D Item End Date]': (END + datetime.timedelta(days=CISCO.index((inst, ser, gu, ec, ecn, no, owner))) - datetime.date(1899, 12, 30)).days,
                  'Service Ansvarlig': owner, 'KAM': '', 'Servicetilstand': 'Tilvalgt'})
        for j, h in enumerate(H):
            v = d.get(h, '')
            (ws.write_number if isinstance(v, (int, float)) else ws.write_string)(1 + i, j, v if isinstance(v, (int, float)) else str(v))
    # Debitorer uden egne Cisco-linjer (Norge-holding og Norden) står også i QS-filen – på en linje uden match
    for k, no in enumerate(('10007', '10008')):
        name, rel, blocked, lookup = DEBS[no]
        d = {h: '' for h in H}
        d.update({'TableName': 'Service', '[D Item Name]': 'C9300-24T', 'D Service Level': 'SNT', 'Debitor Navn': name, 'Debitor Nummer': no,
                  'KoncernRelation': rel, 'Quantity': 1, 'InstansId': '29599%d' % k, 'SerieNummer': 'KKX%d' % k,
                  '[D Item End Date]': (END - datetime.date(1899, 12, 30)).days, 'Servicetilstand': 'Tilvalgt'})
        for j, h in enumerate(H):
            v = d.get(h, '')
            (ws.write_number if isinstance(v, (int, float)) else ws.write_string)(1 + len(rows) + k, j, v if isinstance(v, (int, float)) else str(v))
    wb.close(); return b.getvalue()


def events(prefix='kk_'):
    with sqlite3.connect(DB, timeout=30) as c:
        return c.execute("SELECT action,entity_key,actor FROM activity_log WHERE action LIKE ? ORDER BY id", (prefix + '%',)).fetchall()


def links():
    with sqlite3.connect(DB, timeout=30) as c:
        return {r[0]: (r[1], r[2]) for r in c.execute('SELECT debitor_no,kind,target_no FROM kk_links WHERE removed IS NULL')}


print('0) Opdigtede data og brugere')
L.admin_sid()
st, emps = L.call('GET', '/api/employees')
EMP = {e['display_name']: e['id'] for e in emps['employees']}
st, r = L.call('POST', '/api/users/access', {'id': EMP['Bo'], 'teams': ['renewal'], 'is_admin': False,
                                            'perms': {'home': 'view', 'renewal': 'view', 'customers': 'view'}})
check(st == 200, f'Bo: kun Se på Kundekartotek og Fornyelsesoverblik ({st})')
st, r = L.call('POST', '/api/users/access', {'id': EMP['Carl'], 'teams': ['renewal'], 'is_admin': False,
                                              'perms': {'home': 'view', 'renewal': 'edit', 'customers': 'edit', 'koncern': 'edit'}})
check(st == 200, f'Carl: Koncernstruktur – se og rette ({st})')
st, pv = L.call('POST', '/api/ccwr/preview', body=ccwr_file(), headers={'X-Filename': 'svc.xlsx'})
st2, _ = L.call('POST', '/api/ccwr/confirm', {'token': pv.get('token'), 'filename': 'svc.xlsx', 'force_category': 'service'})
check(st == 200 and st2 == 200, 'CCW-R-filen er indlæst')
L.call('GET', '/api/renewal?limit=10')
st, pv = L.call('POST', '/api/pmc/import', body=qs_file(), headers={'X-Filename': 'QS.xlsx'})
st2, x = L.call('POST', '/api/qs/confirm', {'token': pv.get('token')})
check(st == 200 and st2 == 200, f'QS-filen er indlæst ({st} {st2} {x.get("error", "")})')
L.call('GET', '/api/renewal?limit=10')
st, lst = L.call('GET', '/api/kundekort/list')
cards = {c['key']: c for c in lst.get('cards', [])}
check(st == 200 and set(cards) == set(DEBS), f'Hvert debitornummer er sit eget kort efter importen (krav 6) ({sorted(cards)})')
check(cards['10001']['suggestions'] >= 3 and lst['uden_accounts'] == 2, f'Forslag fra Navision på koncernen og 2 Cisco-konti uden debitor ({cards["10001"]["suggestions"]}, {lst["uden_accounts"]})')

errors = []
with sync_playwright() as p:
    br = p.chromium.launch()
    def page(profile=None, w=1440, h=1000):
        ctx = br.new_context(viewport={'width': w, 'height': h}, device_scale_factor=1)
        L.login_context(ctx, profile or '')
        pg = ctx.new_page(); pg.on('pageerror', lambda e: errors.append(str(e)))
        return pg
    def go(pg):
        pg.goto(B + '/#customerPanel'); pg.wait_for_selector('#kcList .kk-item', timeout=15000); pg.wait_for_timeout(600)
    def open_card(pg, key):
        pg.click(f'#kcList .kk-item[data-key="{key}"]'); pg.wait_for_selector('#kkH', timeout=8000); pg.wait_for_timeout(500)

    pg = page('Carl')
    go(pg)
    print('1) Listen')
    tabs = pg.inner_text('#customerPanel .kc-tabs')
    check('Kunder' in tabs and 'Uden debitor (2)' in tabs and 'Ikke koblet' in tabs, f'Fanerne Kunder · Uden debitor (2) · Ikke koblet ({tabs!r})')
    it = pg.inner_text('#kcList .kk-item[data-key="10001"]')
    check(HOLD in it and 'Debitor 10001 · 1 debitor · 2 linjer' in it and 'forslag' in it, f'Rækken for koncernen med tal og "n forslag" ({it!r})')
    it = pg.inner_text('#kcList .kk-item[data-key="10021"]')
    check('2 linjer uden debitor foreslået her' in it, f'Mærket "2 linjer uden debitor foreslået her" ({it!r})')
    check('Fejl i Navisions koncernrelation' in pg.inner_text('#kcList .kk-item[data-key="10006"]'), 'Mærket "Fejl i Navisions koncernrelation"')
    pg.check('#kkSugOnly'); pg.wait_for_timeout(900)
    keys = pg.eval_on_selector_all('#kcList .kk-item', 'b=>b.map(x=>x.dataset.key)')
    check('10001' in keys and '10021' not in keys, f'"Vis kun kunder med forslag" ({keys})')
    pg.uncheck('#kkSugOnly'); pg.wait_for_timeout(900)

    print('3) Kortet')
    open_card(pg, '10001')
    check(pg.inner_text('#kkH') == HOLD, 'Overskriften er den øverste debitors navn')
    sub = pg.inner_text('#kcDetail .kk-head-sub')
    check('Øverste debitor 10001 · 1 debitor · 2 linjer' in sub and 'navn fra Navision' in sub, f'Linjen under overskriften ({sub!r})')
    sug = pg.inner_text('#kkSug')
    check('Forslag (' in sug and 'Kilde: Navisions koncernrelation' in sug and 'Et forslag ændrer intet' in sug, 'Sektionen Forslag med kilde')
    check(pg.is_visible('[data-kk-all]') and 'Læg alle' in pg.inner_text('[data-kk-all]'), '"Læg alle n under denne koncern…" (mindst 2 Navision-forslag)')
    check('10005' in sug, 'Den spærrede debitor (10005) har stadig et forslag (Spærret er kun en oplysning)')
    pg.screenshot(path='shots/kk295_card.png', full_page=True)

    print('4) Læg under fra et forslag')
    pg.click('[data-kk-sug^="nav|10002|"]'); pg.wait_for_selector('#kkDlg[open]'); pg.wait_for_timeout(900)
    body = pg.inner_text('#kkDlg')
    check('Læg debitor under en koncern' in body and 'beholder sit nummer og sine linjer' in body and 'Navisions koncernrelation' in body, 'Dialogen med forklaring og "Forslag fra"')
    check('får en anden ansvarlig' in body or 'Status, kommentarer og bookinger ændres ikke' in body, 'Følgen står i dialogen')
    pg.click('#kkOk'); pg.wait_for_timeout(1800)
    check(links().get('10002') == ('under', '10001'), 'Debitor 10002 ligger under 10001')
    msg = pg.inner_text('#kkMsg')
    check('er lagt under' in msg and pg.is_visible('#kkMsg [data-kk-undo]'), f'Grøn besked med Fortryd ({msg!r})')
    check(pg.evaluate("document.activeElement&&document.activeElement.id") == 'kkn-10002', 'Fokus på den nye debitorrække')
    check(events()[-1][:2] == ('kk_under', '10002') and events()[-1][2] == 'Carl', f'Én hændelse i aktivitetsloggen ({events()[-1:]})')
    pg.click('#kkMsg [data-kk-undo]'); pg.wait_for_timeout(1600)
    check('10002' not in links(), 'Fortryd lægger debitoren tilbage')

    print('5) Læg alle under (E8)')
    pg.click('[data-kk-all]'); pg.wait_for_selector('#kkDlg[open]'); pg.wait_for_timeout(900)
    body = pg.inner_text('#kkDlg')
    check('KoncernRelation → 10001' in body, 'Tabellen viser kilden')
    n0 = len(events())
    pg.click('#kkOk'); pg.wait_for_timeout(2000)
    L_ = links()
    check(all(L_.get(n, ('',))[0] == 'under' for n in ('10002', '10003', '10013', '10005')) and '10006' not in L_, f'Kun Navision-forslag er lagt under; fejl-debitoren er ikke med ({L_})')
    new = events()[n0:]
    check(len([e for e in new if e[0] == 'kk_under']) == 4, f'Én hændelse pr. debitor ({new})')
    check('debitorer er lagt under' in pg.inner_text('#kkMsg'), 'Én besked med Fortryd')
    pg.click('#kkMsg [data-kk-undo]'); pg.wait_for_timeout(1800)
    check(not any(n in links() for n in ('10002', '10003', '10013', '10005')), 'Fortryd lægger alle tilbage i ét trin')
    pg.click('[data-kk-all]'); pg.wait_for_selector('#kkDlg[open]'); pg.wait_for_timeout(800); pg.click('#kkOk'); pg.wait_for_timeout(2000)
    check(len(pg.locator('#kcDetail tr.kk-row').all()) == 5, 'Kortet har nu 5 debitorrækker')
    check(all(x == 'true' for x in pg.eval_on_selector_all('#kcDetail .kk-x', 'r=>r.map(x=>String(x.hidden))')), 'Alle debitorer er sammenfoldet (roligt kort)')
    tags = pg.inner_text('#kcDetail tr.kk-row[data-row="10003"]')
    check('Mulig dublet i Navision' in tags, 'Mærket "Mulig dublet i Navision" på rækken')
    check('Spærret i Navision' in pg.inner_text('#kcDetail tr.kk-row[data-row="10005"]'), 'Mærket "Spærret i Navision"')

    print('2) Søgning (efter Læg alle under: koncernen findes på en underdebitors Cisco-konto)')
    pg.fill('#kcSearch', 'ALFA NORDIC'); pg.wait_for_timeout(1200)
    items = pg.eval_on_selector_all('#kcList .kk-item', 'b=>b.map(x=>x.innerText)')
    check(len(items) == 1 and HOLD in items[0] and 'Fundet: debitor 10003' in items[0], f'Ciscos kontonavn finder koncernens kort med "Fundet: …" ({items})')
    pg.fill('#kcSearch', 'SVERIGE'); pg.wait_for_timeout(1200)
    check(pg.locator('#kcList .kk-item[data-key="10001"] .kk-found mark').count() == 1, 'Det fundne ord er markeret')
    pg.fill('#kcSearch', 'xyz-findes-ikke'); pg.wait_for_timeout(1200)
    check('Ingen kunder passer til' in pg.inner_text('#kcList') and pg.is_visible('[data-kk-clear]'), 'Ingen resultater + Ryd søgning')
    pg.click('[data-kk-clear]'); pg.wait_for_timeout(1200)
    open_card(pg, '10001')

    print('6) ＋ folder ud: linjer, Cisco-konti og oplysninger')
    pg.click('[data-kk-plus="10003"]'); pg.wait_for_timeout(1200)
    x = pg.inner_text('#kkx-10003')
    check('Linjer' in x and 'KK04' in x and 'KK11' in x, 'Debitorens linjer vises')
    check('Cisco-konti · kun oplysning' in x and 'Cisco-konto 7001' in x and 'Cisco-konto 7002' in x, 'Cisco-konti som oplysning (blå brikker)')
    check('har også' in x and 'Cisco-koncern (GU) 900100' in x, 'Grå linje om konti på andre debitorer og Cisco-koncernen')
    check(pg.eval_on_selector_all('#kkx-10003 .kk-chip', 'b=>b.every(x=>x.tabIndex<0&&x.tagName!=="BUTTON")'), 'Brikkerne er ikke knapper eller fokuspladser')
    check('Ansvarlig, noter og kontakter for debitor 10003' in x, 'Underdebitorens egne oplysninger står inde i rækken (E2)')
    check(pg.get_attribute('[data-kk-plus="10003"]', 'aria-expanded') == 'true', '＋ har aria-expanded')

    print('7) Læg sammen og Del op')
    pg.click('[data-kk-act="merge"][data-no="10013"]'); pg.wait_for_selector('#kkDlg[open]'); pg.wait_for_timeout(900)
    check(pg.is_checked('input[name=kkM][value="10003"]'), 'Debitoren med "Mulig dublet" er valgt')
    pg.click('#kkOk'); pg.wait_for_timeout(1800)
    l = links()
    check(l.get('10013') == ('merge', '10003') or l.get('10003') == ('merge', '10013'), f'10003 og 10013 er lagt sammen ({l.get("10003")}, {l.get("10013")})')
    head = '10003' if l.get('10013') == ('merge', '10003') else '10013'
    row = pg.inner_text(f'#kcDetail tr.kk-row[data-row="{head}"]')
    check('10003 + 10013' in row or '10013 + 10003' in row, f'Én række med begge numre ({row!r})')
    other = '10013' if head == '10003' else '10003'
    pg.click(f'[data-kk-act="split"][data-no="{other}"]'); pg.wait_for_selector('#kkDlg[open]'); pg.wait_for_timeout(800); pg.click('#kkOk'); pg.wait_for_timeout(1800)
    check(links().get(other) == ('under', '10001'), 'Del op: debitoren står på sin egen række igen i samme koncern')

    print('8) Flyt og Løsn')
    pg.click('[data-kk-act="move"][data-no="10005"]'); pg.wait_for_selector('#kkDlg[open]'); pg.fill('#kkPq', '10021'); pg.wait_for_timeout(900)
    pg.check('input[name=kkPick][value="10021"]'); pg.wait_for_timeout(1000)
    check('Flyttes fra' in pg.inner_text('#kkDlg') and pg.inner_text('#kkOk').startswith('Flyt til'), 'Flyt-dialogen med følgen og knapteksten')
    pg.click('#kkOk'); pg.wait_for_timeout(2000)
    check(links().get('10005') == ('under', '10021') and pg.inner_text('#kkH') == EPS, 'Flyttet til den anden koncern; kortet for den nye koncern vises')
    check('er flyttet fra' in pg.inner_text('#kkMsg'), 'Beskeden "… er flyttet fra … til …"')
    pg.click('#kkMsg [data-kk-undo]'); pg.wait_for_timeout(1800)
    check(links().get('10005') == ('under', '10001'), 'Fortryd flytter tilbage')
    pg.fill('#kcSearch', HOLD); pg.wait_for_timeout(1200); open_card(pg, '10001')
    pg.click('[data-kk-act="release"][data-no="10005"]'); pg.wait_for_selector('#kkDlg[open]'); pg.wait_for_timeout(800)
    check('får sit eget kundekort igen' in pg.inner_text('#kkDlg'), 'Løsn-dialogen')
    pg.click('#kkOk'); pg.wait_for_timeout(1800)
    check('10005' not in links(), 'Løsnet: debitoren har sit eget kort igen')
    pg.fill('#kcSearch', ''); pg.wait_for_timeout(1200)

    print('9) Ikke samme koncern og Fortryd afvisning')
    open_card(pg, '10001')
    pg.click('[data-kk-reject^="nav|10005|"]'); pg.wait_for_timeout(1600)
    check(pg.locator('[data-kk-sug^="nav|10005|"]').count() == 0 and 'Afviste forslag (1)' in pg.inner_text('#kkSug'), 'Forslaget er afvist og står under "Afviste forslag"')
    pg.click('[data-kk-rejlist]'); pg.click('[data-kk-unreject]'); pg.wait_for_timeout(1600)
    check(pg.locator('[data-kk-sug^="nav|10005|"]').count() == 1, 'Fortryd afvisning: forslaget vises igen')

    print('10) Ansvarlig, note og kontakter (E2)')
    pg.fill('#kcOwner', 'Anna'); pg.fill('#kcNotes', 'Note for koncernen'); pg.click('#kcSave'); pg.wait_for_timeout(900)
    check('Gemt' in pg.inner_text('#kcMsg'), 'Den øverste debitors ansvarlige og note er gemt')
    pg.fill('#kcCname', 'Opdigtet Kontakt'); pg.select_option('#kcCdeb', '10002'); pg.fill('#kcCemail', 'kontakt@example.com'); pg.click('#kcCsave'); pg.wait_for_timeout(1500)
    pg.click('[data-kk-plus="10002"]'); pg.wait_for_timeout(1000)
    check('Opdigtet Kontakt' in pg.inner_text('#kkx-10002'), 'Kontakten står inde i debitor 10002')
    check('1 kontakt' in pg.inner_text('#kcDetail tr.kk-row[data-row="10002"]'), 'Den lukkede række viser tælleren "1 kontakt"')
    with sqlite3.connect(DB, timeout=30) as c:
        cr = c.execute("SELECT debitor_no FROM customer_contacts WHERE name='Opdigtet Kontakt'").fetchone()
    check(cr == ('10002',), f'Kontakten hører til debitoren i databasen ({cr})')

    print('11) Uden debitor')
    pg.click('#customerPanel .kc-tabs [data-tab="uden"]'); pg.wait_for_timeout(1500)
    u = pg.inner_text('#kcDetail')
    check('TESTKONTO EPSILON' in u and 'Forslag' in u and '1 af 3 linjer har debitor 10021.' in u, 'Konto med forslag (grundlaget, #324)')
    check('Intet forslag – ingen af kontoens linjer har en debitor.' in u, 'Konto uden forslag')
    pg.click('[data-kk-uplace="7051"][data-kk-to="10021"]'); pg.wait_for_selector('#kkDlg[open]'); pg.wait_for_timeout(500)
    check('Placeringen gælder hele Cisco-kontoen' in pg.inner_text('#kkDlg'), 'Placér-dialogen med E7-teksten')
    pg.click('#kkOk'); pg.wait_for_timeout(2000)
    with sqlite3.connect(DB, timeout=30) as c:
        pl = c.execute("SELECT debitor_no FROM kk_acc_places WHERE customer_id='7051' AND removed IS NULL").fetchone()
        nd = c.execute("SELECT COUNT(*) FROM renewal_rows WHERE customer_id='7051' AND deb_no='10021' AND minor=0").fetchone()[0]
    check(pl == ('10021',) and nd == 3, f'Kontoen er placeret, og kontoens linjer står på debitoren ({pl}, {nd})')
    check('Uden debitor (1)' in pg.inner_text('#customerPanel .kc-tabs') and 'er placeret på debitor 10021' in pg.inner_text('#kkUMsg'), 'Tælleren og beskeden opdateres')
    pg.click('#kkUMsg [data-kk-uundo]'); pg.wait_for_timeout(1800)
    with sqlite3.connect(DB, timeout=30) as c:
        pl = c.execute("SELECT debitor_no FROM kk_acc_places WHERE customer_id='7051' AND removed IS NULL").fetchone()
    check(pl is None, 'Fortryd fjerner placeringen')
    pg.click('[data-kk-uv="subs"]'); pg.wait_for_timeout(500)
    check('Aftaler uden sikker kunde' in pg.inner_text('#kcDetail'), 'Knappen "Aftaler uden sikker kunde"')
    pg.click('#customerPanel .kc-tabs [data-tab="cards"]'); pg.wait_for_timeout(1200)

    print('12) #229-vinduet: Gælder for (E3)')
    L.nav(pg, '#renewalPanel'); pg.wait_for_timeout(2500)
    pg.fill('#rnQ', 'KK04'); pg.wait_for_timeout(1800)
    b = pg.locator('[data-owner-cid]').first
    b.click(); pg.wait_for_selector('#owDlg[open]'); pg.wait_for_timeout(1500)
    sc = pg.inner_text('#owScope')
    check('Gælder for' in sc and 'Hele koncernen' in sc and 'Kun debitor 10003' in sc, f'"Gælder for" med begge valg ({sc!r})')
    pg.select_option('#owSel', 'Bo'); pg.wait_for_timeout(1500)
    check(pg.inner_text('#owOk').startswith('Gem for hele koncernen ('), f'Gem-knappen: "Gem for hele koncernen (n linjer)" ({pg.inner_text("#owOk")!r})')
    pg.check('input[name=owSc][value="debitor"]'); pg.wait_for_timeout(1500)
    check(pg.inner_text('#owOk').startswith('Gem for debitor 10003 ('), f'Gem-knappen: "Gem for debitor 10003 (n linjer)" ({pg.inner_text("#owOk")!r})')
    pg.keyboard.press('Escape'); pg.wait_for_timeout(400)

    print('13) Kundestruktur i Data og import')
    L.nav(pg, '#settingsPanel'); pg.wait_for_timeout(1500)
    pg.click('#settingsTabs [data-tab="data"]'); pg.wait_for_timeout(1800)
    ks = pg.inner_text('#kmBlock')
    check('Kundestruktur' in ks and 'Forslag, ingen har valgt endnu' in ks and 'Linjer uden debitor' in ks and 'Kundematch' not in ks.split('·')[0], f'Kassen Kundestruktur ({ks[:200]!r})')
    pg.click('#kmBlock [data-ks-go="uden"]'); pg.wait_for_timeout(1800)
    check(pg.get_attribute('#customerPanel .kc-tabs [data-tab="uden"]', 'aria-pressed') == 'true', 'Linket åbner Kundekartoteket på fanen Uden debitor')
    pg.close()

    print('13b) Kortets faner kan ikke afgrænses fra adressen (review AFL-300-3)')
    from urllib.parse import urlencode
    def ccwr(profile, **a):
        st, d = L.call('GET', '/api/ccwr?' + urlencode(dict(category='service', limit='500', **a)), profile=profile)
        return st, {x.get('instance') for x in d.get('rows', [])} if st == 200 else d
    st, card = L.call('GET', '/api/kundekort/card?key=10001', profile='Carl')
    KEY = card.get('scope_key', '')
    NOS = {no for row in card.get('rows', []) for no in row['nos']}
    MINE = {c[0] for c in CISCO if c[5] in NOS}
    st, got = ccwr('Carl', kk=KEY)
    check(st == 200 and KEY and got == MINE, f'Med kortets nøgle: præcis koncernens Cisco-linjer ({st}, {sorted(got) if st == 200 else got})')
    st, got2 = ccwr('Carl', kk=KEY, group='DEB:10021')
    check(st == 200 and got2 == MINE, f'En koncern i adressen ignoreres, når nøglen er med ({st})')
    st, r = ccwr('Carl', group='DEB:10021')
    check(st == 400, f'Koncern i adressen uden nøgle afvises ({st})')
    st, r = ccwr('Carl', kk=KEY, entity='DEB:10021')
    check(st == 400, f'En debitor fra et andet kundekort afvises ({st})')
    st, got3 = ccwr('Carl', kk=KEY, entity='DEB:10002')
    check(st == 200 and got3 == {c[0] for c in CISCO if c[5] == '10002'}, f'En af kortets egne debitorer giver kun dens linjer ({st})')
    st, r = ccwr('Carl', kk='opdigtet-noegle')
    check(st == 400, f'En ukendt nøgle afvises ({st})')
    st, r = ccwr('Bo', kk=KEY)
    check(st == 400, f'En anden login-sessions nøgle afvises ({st})')
    st, r = L.call('GET', '/api/subscriptions?' + urlencode({'group': 'DEB:10001'}), profile='Carl')
    check(st == 400, f'Subscriptions: koncern i adressen afvises ({st})')
    st, r = L.call('GET', '/api/ccwr/values?' + urlencode({'category': 'service', 'col': 'customer', 'group': 'DEB:10001'}), profile='Carl')
    check(st == 400, f'Kolonnefiltrets værdier: koncern i adressen afvises ({st})')

    print('13c) Nøgletallene tæller pr. linje i arbejdsvinduet (review af PR #300, Codex P2)')
    with sqlite3.connect(DB, timeout=30) as c:
        cols = [r[1] for r in c.execute('PRAGMA table_info(renewal_rows)') if r[1] != 'rid']
        sel = ','.join("'later'" if k == 'rule' else k for k in cols)   # uden for f-strengen: Python 3.10 (GitHub) tillader ikke anførselstegn i udtrykket
        c.execute(f"INSERT INTO renewal_rows({','.join(cols)}) SELECT {sel} FROM renewal_rows "
                  "WHERE src='cisco' AND instance='295021' AND minor=0 LIMIT 1")   # samme ident, anden periode uden for arbejdsvinduet
    st, card = L.call('GET', '/api/kundekort/card?key=10001', profile='Carl')
    check(st == 200 and card['stats']['open'] == sum(r['open'] for r in card['rows']), f'Kortets "Åbne fornyelser" = debitortabellens Åbne ({card["stats"]["open"]} / {sum(r["open"] for r in card["rows"])})')
    with sqlite3.connect(DB, timeout=30) as c:
        c.execute("DELETE FROM renewal_rows WHERE rule='later' AND instance='295021'")

    print('13d) Del op på koncernens øverste række (review af PR #300, Codex P2)')
    st, r = L.call('POST', '/api/kundekort/act', {'action': 'merge', 'debitor': '10013', 'target': '10001'}, profile='Carl')
    check(st == 200 and links().get('10013') == ('merge', '10001'), f'10013 er lagt sammen med koncernens øverste debitor ({st} {r.get("error", "")})')
    pd = page('Carl'); go(pd); open_card(pd, '10001')
    b = pd.locator('#kcDetail tr.kk-row[data-row="10001"] [data-kk-act="split"][data-no="10013"]')
    check(b.count() == 1 and pd.locator('#kcDetail tr.kk-row[data-row="10001"] [data-kk-act="release"]').count() == 0, '"Del op 10013…" står på den øverste række (uden Løsn/Flyt)')
    b.click(); pd.wait_for_selector('#kkDlg[open]'); pd.wait_for_timeout(800); pd.click('#kkOk'); pd.wait_for_timeout(1800)
    check(links().get('10013') == ('under', '10001'), 'Del op: 10013 står på sin egen række igen i koncernen')
    pd.close()

    print('14) Rettigheder og "Se som …"')
    pb = page('Bo'); go(pb); open_card(pb, '10001')
    check('Ændringer kræver retten Koncernstruktur' in pb.inner_text('#kkNote'), 'Bo: info-beskeden om retten')
    check(pb.locator('[data-kk-sug],[data-kk-reject],[data-kk-act],[data-kk-in],[data-kk-all]').count() == 0 and pb.locator('.kk-sbox').count() > 0,
          'Bo: forslag vises uden knapper; ingen handlinger')
    st, r = L.call('POST', '/api/kundekort/act', {'action': 'release', 'debitor': '10002'}, profile='Bo')
    check(st == 403, f'Bo: serveren afviser handlingen ({st})')
    st, r = L.call('POST', '/api/kundekort/contact', {'debitor': '10002', 'name': 'X'}, profile='Bo')
    check(st == 403, f'Bo: serveren afviser en ny kontakt ({st})')
    pb.close()

    print('15) 375 px')
    pm = page('Carl', 375, 800); go(pm); open_card(pm, '10001')
    sw = pm.evaluate('document.documentElement.scrollWidth')
    check(sw <= 375, f'Ingen vandret rulning ({sw})')
    hs = pm.eval_on_selector_all('#kcDetail .kk-plus', 'b=>b.map(x=>x.getBoundingClientRect().height)')
    check(hs and min(hs) >= 44, f'＋ er mindst 44 px ({hs[:3]})')
    pm.click('[data-kk-act="release"]'); pm.wait_for_selector('#kkDlg[open]'); pm.wait_for_timeout(600)
    bw = pm.eval_on_selector('#kkDlg', 'd=>d.getBoundingClientRect().width')
    check(bw >= 370, f'Dialogen fylder skærmen ({bw})')
    pm.screenshot(path='shots/kk295_375.png', full_page=True)
    pm.keyboard.press('Escape'); pm.close()
    br.close()

check(not errors, f'Ingen JavaScript-fejl ({errors[:3]})')
print('\nALLE OK' if not fails else f'\n{len(fails)} FEJL')
sys.exit(1 if fails else 0)
