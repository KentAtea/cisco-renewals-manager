import asyncio, os
from playwright.async_api import async_playwright
B='http://127.0.0.1:8765/'; S='shots/'
async def main():
    async with async_playwright() as p:
        br=await p.chromium.launch(args=['--no-proxy-server'])
        pg=await br.new_page(viewport={'width':1500,'height':950})
        errors=[]; pg.on('pageerror',lambda e:errors.append(str(e))); pg.on('console',lambda m:errors.append(m.text) if m.type=='error' else None)
        await pg.goto(B); await pg.wait_for_timeout(800)
        lic_hidden=await pg.is_hidden('a[href="#ciscoLicensePanel"]')
        print('Licenser skjult i menu som standard:',lic_hidden)
        # slå Dataindsamling til via Indstillinger
        await pg.click('a[href="#settingsPanel"]'); await pg.wait_for_timeout(500)
        await pg.check('#showCollectionModules'); await pg.wait_for_timeout(300)
        print('Licenser synlig efter tilvalg:',await pg.is_visible('a[href="#ciscoLicensePanel"]'))
        await pg.click('#settingsTabs [data-tab="data"]'); await pg.wait_for_timeout(300)   # v1.25.0: import ligger under Data og import
        await pg.locator('#ccwrDrop').scroll_into_view_if_needed()
        await pg.screenshot(path=S+'1_indstillinger.png',full_page=False)
        # upload via filvælger -> forhåndsvisning
        await pg.set_input_files('#ccwrFile','testdata/synth_ccwr_mixed.xlsx'); await pg.wait_for_selector('#ccwrConfirm',timeout=30000)
        await pg.locator('#ccwrPreview').scroll_into_view_if_needed(); await pg.screenshot(path=S+'2_forhaandsvisning.png')
        await pg.click('#ccwrCancel'); await pg.wait_for_timeout(500)
        print('Annullér-tekst:',await pg.text_content('#ccwrStatus'))
        await pg.locator('#ccwrSources').scroll_into_view_if_needed(); await pg.screenshot(path=S+'3_datakilder.png')
        for nav,panel,shot in [('#ciscoServicePanel','ciscoServicePanel','4_service.png'),('#ciscoLicensePanel','ciscoLicensePanel','5_licenser.png')]:
            await pg.click(f'a[href="{nav}"]'); await pg.wait_for_timeout(1200)
            vis=await pg.evaluate(f"[...document.querySelectorAll('main>section.panel')].filter(s=>getComputedStyle(s).display!=='none').map(s=>s.id)")
            rows=await pg.locator(f'#{panel} tbody tr').count()
            print(nav,'synlige paneler:',vis,'rækker:',rows)
            await pg.screenshot(path=S+shot)
        # filter i service
        await pg.click('a[href="#ciscoServicePanel"]'); await pg.wait_for_timeout(800)
        await pg.select_option('#ccwr_service_ldos','passed'); await pg.wait_for_timeout(800)
        print('LDoS-filter tæller:',await pg.text_content('#ccwr_service_count'))
        # eksisterende visninger virker stadig
        for nav in ['#subPanel','#pmcPanel','#createPanel','#customerPanel']:
            await pg.click(f'a[href="{nav}"]'); await pg.wait_for_timeout(700)
            vis=await pg.evaluate("[...document.querySelectorAll('main>section.panel')].filter(s=>getComputedStyle(s).display!=='none').map(s=>s.id)")
            print(nav,'->',vis)
        await pg.click('a[href="#subPanel"]'); await pg.wait_for_timeout(800); await pg.screenshot(path=S+'6_subscriptions.png')
        # mobil bredde
        await pg.set_viewport_size({'width':420,'height':900}); await pg.click('a[href="#ciscoServicePanel"]'); await pg.wait_for_timeout(800)
        sw=await pg.evaluate('document.documentElement.scrollWidth'); print('Mobil: sidebredde',sw)
        print('JS-fejl:',errors or 'ingen')
        await br.close()
asyncio.run(main())

async def reload_test():
    async with async_playwright() as p:
        br=await p.chromium.launch(args=['--no-proxy-server']); pg=await br.new_page(viewport={'width':1400,'height':900})
        errors=[]; pg.on('pageerror',lambda e:errors.append(str(e)))
        await pg.goto(B); await pg.evaluate("localStorage.setItem('crm_show_collection_modules','1')"); await pg.reload(); await pg.wait_for_timeout(600)
        await pg.click('a[href="#ciscoServicePanel"]'); await pg.wait_for_timeout(700)
        print('Adresse efter klik:',pg.url.split('/')[-1])
        await pg.reload(); await pg.wait_for_timeout(1200)
        vis=await pg.evaluate("[...document.querySelectorAll('main>section.panel')].filter(s=>getComputedStyle(s).display!=='none').map(s=>s.id)")
        print('Efter genindlæs vises:',vis)
        await pg.click('a[href="#managePanel"]'); await pg.wait_for_timeout(700)
        print('Gemte tilbud-liste:',(await pg.text_content('#history'))[:60])
        print('JS-fejl (pageerror):',errors or 'ingen')
        await br.close()
asyncio.run(reload_test())
