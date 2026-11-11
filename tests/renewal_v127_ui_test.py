"""v1.27.0 (issue #42): Fornyelsesoverblik i brugerfladen – dashboard, filtre, faste kolonneoverskrifter, markering,
kopiering og filtreret Excel-eksport. Kræver kørende server med testdata: kør efter tests/http_test.py (som renewal_ui).
Kør fra repo-roden: python tests/renewal_v127_ui_test.py"""
import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
import sys, io, json, urllib.request
from playwright.sync_api import sync_playwright
import openpyxl

B = 'http://127.0.0.1:8765'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

with sync_playwright() as p:
    b = p.chromium.launch(); ctx = crm_login.browser_context(b, viewport={'width': 1300, 'height': 800}, accept_downloads=True)
    pg = ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e))); pg.on('dialog', lambda d: d.accept())
    pg.goto(B); pg.evaluate("localStorage.setItem('crm_show_collection_modules','1')")
    # v1.39.3 (#146): standard er færre kolonner; denne test kontrollerer alle kolonner, så alle vælges (kolonnevalget huskes i browseren)
    pg.evaluate("localStorage.setItem('crm.cols.renewal',JSON.stringify(['sel','customer','product','serial','instance','category','end','cisco_status','in_pmc','owner','status','status_cat','comment','value','quote','nav','tags']))"); pg.reload(); pg.wait_for_timeout(1200)
    pg.click('a.nav-item[href="#renewalPanel"]')
    pg.wait_for_function("document.querySelectorAll('#rnRows tr[data-rid]').length>0", timeout=30000); pg.wait_for_timeout(500)

    print('1) Dashboard og kolonner:')
    pg.click('#rnTabs [data-tab=dash]'); pg.wait_for_timeout(1500)   # v1.39.3 (#146): dashboardet ligger i fanen Teamets dashboard
    dash = pg.inner_text('#rnDash')
    check('fornyelsesdashboard' in dash and 'Til fornyelse' in dash and 'Booket' in dash and 'Mangler håndtering' in dash and '%' in dash,
          'Teamets fornyelsesdashboard med booket %, til fornyelse, booket og mangler håndtering')
    check(all(x in dash for x in ('Ikke behandlet', 'I gang', 'Fravalgt')) and 'antal, ikke beløb' in dash, 'Fordeling på de fire kategorier og forklaring af beregningsgrundlaget')
    pg.click('#rnTabs [data-tab=team]'); pg.wait_for_timeout(1500)
    heads = pg.eval_on_selector_all('#renewalPanel .rn-table thead th', 'x=>x.map(e=>e.textContent.replace("▾","").trim())')
    check('Tilbudsnr.' in heads and 'Servicetilstand (E)' in heads and 'Statuskategori' in heads, 'Kolonnerne Tilbudsnr., Servicetilstand (E) og Statuskategori')
    ncols = pg.evaluate("document.querySelector('#rnRows tr[data-rid]').children.length")
    check(ncols == len(heads), f'Rækkerne har samme antal celler som overskriften ({ncols}/{len(heads)})')

    print('2) Faste kolonneoverskrifter:')
    geo = pg.evaluate("""()=>{const t=document.querySelector('#renewalPanel .rn-table'),w=t.closest('.tablewrap');const hb=(document.querySelector('header')||{getBoundingClientRect:()=>({bottom:0})}).getBoundingClientRect().bottom;window.scrollTo({top:scrollY+w.getBoundingClientRect().top-hb-10,behavior:'instant'});w.scrollTop=0;w.scrollLeft=0;
        const th=[...t.querySelectorAll('thead th')].find(x=>x.textContent.replace('▾','').trim()==='Serienummer');const i=[...th.parentNode.children].indexOf(th);
        w.scrollTop=600;const r1=th.getBoundingClientRect(),wr=w.getBoundingClientRect();
        w.scrollLeft=250;const r2=th.getBoundingClientRect();const td=[...t.querySelectorAll('#rnRows tr[data-rid]')].find(tr=>{const b=tr.getBoundingClientRect();return b.top>wr.top+40&&b.bottom<wr.bottom})?.children[i];
        const r3=td?td.getBoundingClientRect():null;const sb=document.querySelector('.sidebar').getBoundingClientRect();
        return {scrollTop:w.scrollTop,scrollW:w.scrollWidth>w.clientWidth,thTop:r1.top,wrapTop:wr.top,thLeft2:r2.left,tdLeft:r3&&r3.left,thW:r2.width,tdW:r3&&r3.width,
                wrapLeft:wr.left,sideRight:sb.right,visible:r1.top>=hb&&r1.bottom<=Math.min(wr.bottom,innerHeight)}}""")
    # PR #177: "synlig" gælder selve overskriften (under sidehovedet og inden for skærmen og tabellens ramme) – ikke at hele rammens
    # bund kan ses. Ved 1300 px ligger sidehovedet ved en ombrydningsgrænse (102/118/144/170 px), så rammens bund afhang af
    # versionsnummerets længde og browserens skrift
    check(geo['scrollTop'] > 0 and abs(geo['thTop'] - geo['wrapTop']) <= 2 and geo['visible'], f"Lodret scroll: overskriften bliver stående øverst ({geo['thTop']:.0f} ≈ {geo['wrapTop']:.0f})")
    check(geo['tdLeft'] is not None and abs(geo['thLeft2'] - geo['tdLeft']) <= 1 and abs(geo['thW'] - geo['tdW']) <= 1, 'Vandret scroll: overskriften følger sin kolonne (samme position og bredde)')
    check(geo['wrapLeft'] >= geo['sideRight'] - 1, 'Ingen overlap med navigationen')
    pg.evaluate("document.querySelector('#renewalPanel .tablewrap').scrollTo(0,0)")

    print('3) Markering, kopiering og eksport:')
    total = int(pg.evaluate("Number((document.getElementById('rnCount').textContent.match(/([\\d.]+) linjer/)||[])[1]?.replace(/\\./g,''))") or 0)
    page_rows = pg.locator('#rnRows tr[data-rid]').count()
    pg.check('#rnAllPage'); pg.wait_for_timeout(300)
    check(pg.locator('#rnRows input[data-sel]:checked').count() == page_rows and f'{page_rows} markeret' in pg.inner_text('#rnSelInfo'), f'Markér alle på siden ({page_rows})')
    if total > page_rows:
        pg.click('#rnNext'); pg.wait_for_timeout(1500)
        check(f'{page_rows} markeret' in pg.inner_text('#rnSelInfo') and not pg.is_checked('#rnAllPage'), 'Markeringen bevares på næste side – adskilt fra de filtrerede linjer')
        pg.click('#rnPrev'); pg.wait_for_timeout(1500)
    pg.click('#rnSelMore summary'); pg.click('#rnCopyInstance'); pg.wait_for_timeout(800)   # v1.39.3: under Mere ▾ i handlingsbjælken
    copied = (pg.evaluate('window.__rnCopied') or '').split('\n')
    page_inst = [x for x in pg.eval_on_selector_all('#rnRows tr[data-rid]', 'x=>x.map(r=>r.children[6].textContent.trim())') if x]
    check(sorted(set(copied)) == sorted(set(page_inst)), f'Kopiér instansnumre: præcis de markerede ({len(set(copied))})')
    pg.click('#rnCopySerial'); pg.wait_for_timeout(800)
    page_ser = [x for x in pg.eval_on_selector_all('#rnRows tr[data-rid]', 'x=>x.map(r=>r.children[5].textContent.trim())') if x]
    check(sorted(set((pg.evaluate('window.__rnCopied') or '').split('\n'))) == sorted(set(page_ser)), 'Kopiér serienumre: præcis de markerede')
    pg.click('#rnListMore summary'); pg.click('#rnCopyFiltered'); pg.wait_for_timeout(1200)   # v1.39.3: under Mere ▾ ved Eksportér
    allc = [x for x in (pg.evaluate('window.__rnCopied') or '').split('\n') if x]
    api = json.loads(crm_login.opener().open(B + '/api/renewal/numbers?view=counts&kind=instance').read())
    check(len(allc) == len(api['values']) and len(allc) >= len(set(page_inst)) and 'alle filtrerede' in pg.inner_text('#rnSelInfo'), f'Kopiér alle filtrerede instansnumre ({len(allc)})')
    with pg.expect_download(timeout=60000) as dl:
        pg.click('#rnExport')
    wbx = openpyxl.load_workbook(io.BytesIO(open(dl.value.path(), 'rb').read()), read_only=True)
    hdr = next(wbx.active.iter_rows(values_only=True)); n = sum(1 for _ in wbx.active.iter_rows(values_only=True)) - 1
    check(n == total and 'Tilbudsnr. (PMC)' in hdr and 'Servicetilstand (E)' in hdr and 'Statuskategori' in hdr, f'Eksportér filtrerede: alle {total} filtrerede linjer med de nye kolonner ({n})')

    print('4) Filtre og nulstil:')
    pg.check('#rnFilters input[name=rnUdl][value="90"]'); pg.wait_for_timeout(1500)   # v1.39.3: filterpanelet (Udløb, Visning, Mere)
    t90 = pg.inner_text('#rnCount')
    pg.click('#rnMore summary'); pg.check('#rnEaOnly'); pg.wait_for_timeout(1500)
    tea = pg.inner_text('#rnCount')
    pg.check('#rnFilters input[name=rnUdl][value=range]'); pg.wait_for_timeout(800)   # v1.39.6 (#153): Fra/Til dato ligger under Udløb → Datointerval
    pg.fill('#rnFrom', '2099-01-01'); pg.dispatch_event('#rnFrom', 'change'); pg.wait_for_timeout(1500)
    check(pg.inner_text('#rnCount').startswith('0 linjer') or ' 0 linjer' in pg.inner_text('#rnCount') or pg.locator('#rnRows tr[data-rid]').count() == 0, 'Fra-dato filtrerer')
    pg.click('#rnReset'); pg.wait_for_timeout(1500)
    check(pg.is_checked('#rnFilters input[name=rnUdl][value=""]') and not pg.is_checked('#rnEaOnly') and not pg.is_checked('#rnEaShow') and pg.input_value('#rnFrom') == '' and pg.locator('#rnRows tr[data-rid]').count() > 0, 'Nulstil rydder dato, udløb og EA-filter')
    pg.screenshot(path='tdb/fornyelsesoverblik_v127.png')
    check(not errs, f'Ingen JS-fejl ({errs[:2]})')
    b.close()

fails = [f for f in fails if f]
print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
