import asyncio
from playwright.async_api import async_playwright
B='http://127.0.0.1:8765'
async def main():
    async with async_playwright() as p:
        b=await p.chromium.launch(); pg=await b.new_page(viewport={'width':2200,'height':1300})
        errs=[];pg.on('pageerror',lambda e:errs.append(str(e)))
        await pg.goto(B); await pg.evaluate("localStorage.setItem('crm_show_collection_modules','1')"); await pg.reload(); await pg.wait_for_timeout(800)
        for nav,pre,col,count in [('#subPanel','sub','agent','#subCount'),('#ciscoLicensePanel','ccwr_license','licence_type','#ccwr_license_count'),('#ciscoServicePanel','ccwr_service','pmc','#ccwr_service_count')]:
            await pg.click(f'a[href="{nav}"]'); await pg.wait_for_timeout(1200)
            panel=nav
            heads=await pg.locator(f'{panel} th[data-col]').count()
            before=await pg.inner_text(count)
            await pg.click(f'{panel} th[data-col="{col}"]'); await pg.wait_for_timeout(700)
            labels=await pg.locator('.cf-pop:not([hidden]) .cf-list label').all_inner_texts()
            print(nav,'| filterbare kolonner:',heads,'| før:',before,'| værdier:',[l.replace('\n',' ') for l in labels[:6]])
            if len(labels)>2:
                await pg.locator('.cf-list [data-i="0"]').uncheck(); await pg.click('.cf-ok'); await pg.wait_for_timeout(900)
                print('   efter fravalg af første værdi:',await pg.inner_text(count),'| bar:',(await pg.inner_text(f'#{pre}ColFilterBar')).replace('\n',' '))
            # sort by first date col
            dc=pg.locator(f'{panel} th[data-col="end"], {panel} th[data-col="renewal"]').first
            await dc.click(); await pg.wait_for_timeout(600); await pg.click('.cf-act[data-act="desc"]'); await pg.wait_for_timeout(900)
            await pg.screenshot(path=f'shots/cf_{pre}.png')
            await pg.click(f'#{pre}ColFilterBar .cf-clear-all'); await pg.wait_for_timeout(900)
            print('   efter Fjern filtre:',await pg.inner_text(count),'| bar skjult:',await pg.is_hidden(f'#{pre}ColFilterBar'))
        # date sort check in service
        await pg.click('a[href="#ciscoServicePanel"]'); await pg.wait_for_timeout(800)
        await pg.click('#ciscoServicePanel th[data-col="end"]'); await pg.wait_for_timeout(500); await pg.click('.cf-act[data-act="desc"]'); await pg.wait_for_timeout(900)
        print('service slutdato nyeste først:',[t.split(' ')[0] for t in (await pg.locator('#ccwr_service_rows tr td:nth-child(8)').all_inner_texts())[:4]])
        await pg.click('#ciscoServicePanel th[data-col="customer"]'); await pg.wait_for_timeout(500); await pg.fill('.cf-search','beta'); await pg.wait_for_timeout(800); await pg.keyboard.press('Enter'); await pg.wait_for_timeout(900)
        print('service søg kunde "beta":',await pg.inner_text('#ccwr_service_count'),'| kunder:',set(t.split('\n')[0] for t in await pg.locator('#ccwr_service_rows tr td:nth-child(1)').all_inner_texts()))
        await pg.click('#ccwr_service_reset'); await pg.wait_for_timeout(800); print('Nulstil rydder:',await pg.is_hidden('#ccwr_serviceColFilterBar'))
        print('JS-fejl:',errs or 'ingen'); await b.close()
asyncio.run(main())
