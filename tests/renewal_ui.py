import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
from playwright.sync_api import sync_playwright
import re
with sync_playwright() as p:
    b=p.chromium.launch();pg=crm_login.browser_page(b, viewport={'width':1600,'height':1000});errs=[];pg.on('pageerror',lambda e:errs.append(str(e)));pg.on('dialog',lambda d:d.accept())
    pg.goto('http://127.0.0.1:8765/');pg.evaluate("localStorage.setItem('crm_show_collection_modules','1');localStorage.setItem('crm.cols.renewal',JSON.stringify(['sel','customer','product','serial','instance','category','end','cisco_status','in_pmc','owner','status','status_cat','comment','value','quote','nav','tags']))");pg.reload();pg.wait_for_timeout(900)
    print('Menu:',[t.split('\n')[1] if '\n' in t else t for t in pg.locator('.sidebar .nav-item').all_inner_texts()][:10])
    pg.click('.sidebar a[href="#renewalPanel"]');pg.wait_for_function("document.querySelectorAll('#rnRows tr[data-rid]').length>0",timeout=20000)
    vis=lambda:pg.evaluate("[...document.querySelectorAll('main > section.panel')].filter(s=>s.offsetParent!==null).map(s=>s.id)")
    print('Synlige:',vis(),'| rækker:',pg.locator('#rnRows tr[data-rid]').count(),'|',pg.inner_text('#rnCount'))
    # v1.39.3 (#146): faner, opgavekort og Mere → Kategori i stedet for tal-kasserne
    print('Faner:',pg.inner_text('#rnTabs').replace('\n',' | '))
    cards=pg.locator('#rnCards .crm-card').all_inner_texts();print('Kort:',[c.replace('\n',' ') for c in cards])
    pg.click('#rnMore summary');pg.select_option('#rnView','missing');pg.wait_for_timeout(700);print('Mangler i PMC ->',pg.inner_text('#rnCount'),'|',pg.inner_text('#rnShowing'))
    pg.select_option('#rnView','');pg.wait_for_timeout(700);print('Fanens linjer ->',pg.inner_text('#rnShowing'))
    pg.select_option('#rnView','ea');pg.wait_for_timeout(700);print('Under EA ->',pg.inner_text('#rnCount'),'| mærke:',pg.locator('#rnRows .rn-tag.ea').count()>0)
    pg.click('#rnCards [data-card="action"]');pg.wait_for_timeout(700);print('Kræver handling ->',pg.inner_text('#rnCount'))
    n0=pg.locator('#rnRows tr[data-rid]').count()
    if n0:
        pg.check('#rnRows tr[data-rid] >> nth=0 >> input[data-sel]');pg.check('#rnRows tr[data-rid] >> nth=1 >> input[data-sel]') if n0>1 else None
        print('Knapper synlige:',pg.is_visible('#rnConfirm'));pg.click('#rnConfirm');pg.wait_for_timeout(900);print('Efter bekræft ->',pg.inner_text('#rnCount'))
    pg.click('#rnCards [data-card="action"][aria-pressed="true"]') if pg.locator('#rnCards [data-card="action"][aria-pressed="true"]').count() else None;pg.wait_for_timeout(700)
    pg.select_option('#rnRows tr[data-rid] >> nth=0 >> select.rn-status','Tilbud sendt');pg.wait_for_timeout(700)
    pg.fill('#rnRows tr[data-rid] >> nth=0 >> input.rn-comment','Ringet til kunden');pg.press('#rnRows tr[data-rid] >> nth=0 >> input.rn-comment','Tab');pg.wait_for_timeout(700)
    pg.reload();pg.wait_for_function("document.querySelectorAll('#rnRows tr[data-rid]').length>0",timeout=20000)
    print('Gemt efter genindlæs:',pg.evaluate("[document.querySelector('#rnRows select.rn-status').value,document.querySelector('#rnRows input.rn-comment').value]"))
    pg.fill('#rnQ','TESTKUNDE');pg.wait_for_timeout(900);print('Søgning ->',pg.inner_text('#rnCount'))
    pg.fill('#rnQ','');pg.wait_for_timeout(700)
    # column filter on Kategori
    pg.click('#renewalPanel .rn-table thead th:nth-child(6) .cf-btn') if pg.locator('#renewalPanel .rn-table thead th:nth-child(6) .cf-btn').count() else print('ingen filterknap')
    pg.wait_for_timeout(700);print('Filter-popup:',pg.is_visible('.cf-pop'));pg.keyboard.press('Escape')
    pg.screenshot(path='renewal.png',full_page=False)
    with pg.expect_download() as d: pg.click('#rnExport')
    print('Excel:',d.value.suggested_filename)
    # fold menu
    pg.click('.nav-fold[data-group="renewal"]');pg.wait_for_timeout(200);print('Foldet ind – PMC-ark synlig:',pg.is_visible('.sidebar a[href="#pmcPanel"]'))
    pg.reload();pg.wait_for_timeout(800);print('Husket efter genindlæs:',not pg.is_visible('.sidebar a[href="#pmcPanel"]'))
    pg.click('.nav-fold[data-group="renewal"]');pg.wait_for_timeout(200)
    for h in ['#ciscoSubPanel','#subSheetPanel','#subPanel','#pmcPanel','#ciscoServicePanel']:
        pg.click(f'.sidebar a[href="{h}"]');pg.wait_for_timeout(1000);print(h,'->',vis(),'|',(pg.inner_text(h+' h2') if pg.locator(h+' h2').count() else ''))
    print('Sub-ark:',pg.inner_text('#ssCount') if pg.is_visible('#ssCount') else '-')
    print('JS-fejl:',errs);b.close()
