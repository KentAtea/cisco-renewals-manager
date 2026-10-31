import crm_login   # #183 (v1.40.0): testene logger ind som de opdigtede brugere (fælles hjælpefunktion)
from playwright.sync_api import sync_playwright
with sync_playwright() as p:
    b=p.chromium.launch();pg=crm_login.browser_page(b, viewport={'width':1500,'height':1000});errs=[];pg.on('pageerror',lambda e:errs.append(str(e)))
    pg.goto('http://127.0.0.1:8765/');pg.evaluate("localStorage.setItem('crm_show_collection_modules','1')");pg.reload();pg.wait_for_timeout(1000)
    print('Menu:',[t.replace('\n',' · ') for t in pg.locator('.sidebar .nav-item').all_inner_texts()][:9])
    pg.click('.sidebar a[href="#renewalPanel"]');pg.wait_for_timeout(400)
    vis=pg.evaluate("[...document.querySelectorAll('main > section.panel')].filter(s=>s.offsetParent!==null).map(s=>s.id)");print('Synlige paneler:',vis)
    pg.click('.rn-recon summary');pg.click('#reconRun');pg.wait_for_function("document.getElementById('reconStatus').textContent.includes('udført')",timeout=20000)
    print('Kort:',pg.locator('#reconOut .recon-card h4').all_inner_texts())
    pg.screenshot(path='recon.png',full_page=True)
    for h in ['#pmcPanel','#ciscoServicePanel','#ciscoLicensePanel']:
        pg.click(f'.sidebar a[href="{h}"]');pg.wait_for_timeout(800)
        print(h,pg.evaluate("[...document.querySelectorAll('main > section.panel')].filter(s=>s.offsetParent!==null).map(s=>s.id+': '+(s.querySelector('h2')||{}).textContent)"))
    pg.goto('http://127.0.0.1:8765/#renewalPanel');pg.reload();pg.wait_for_timeout(800);print('Direkte link:',pg.evaluate("[...document.querySelectorAll('main > section.panel')].filter(s=>s.offsetParent!==null).map(s=>s.id)"))
    print('JS-fejl:',errs);b.close()
