import asyncio
from playwright.async_api import async_playwright
B='http://127.0.0.1:8765'
async def main():
    async with async_playwright() as p:
        b=await p.chromium.launch();ctx=await b.new_context(viewport={'width':1800,'height':1200},accept_downloads=True);pg=await ctx.new_page()
        errs=[];pg.on('pageerror',lambda e:errs.append(str(e)))
        await pg.goto(B);await pg.evaluate("localStorage.setItem('crm_show_collection_modules','1');localStorage.setItem('crm_me','Anna')");await pg.reload();await pg.wait_for_timeout(800)
        await pg.click('a[href="#eaPanel"]');await pg.wait_for_timeout(2500)
        card=pg.locator('.ea-card').first
        print('kort:',(await card.locator('b').first.inner_text()),'| knapper:',await card.locator('.ea2-kam-xlsx').count(),await card.locator('.ea2-kam-mail').count())
        async with pg.expect_download() as dl:
            await card.locator('.ea2-kam-xlsx').click()
        d=await dl.value;print('download:',d.suggested_filename);await d.save_as('kamtest/ui_download.xlsx')
        await card.locator('.ea2-kam-mail').click();await pg.wait_for_timeout(1200)
        print('dialog åben:',await pg.is_visible('#kamMailDialog'),'| emne:',await pg.input_value('#kamSubject'),'| status:',await pg.inner_text('#kamStatus'))
        print('tekst start:',(await pg.input_value('#kamBody'))[:80].replace('\n',' / '))
        await pg.screenshot(path='shots/kam_dialog.png')
        await pg.click('#kamMark');await pg.wait_for_timeout(900);print('markér:',await pg.inner_text('#kamStatus'),'| kortstatus:',await card.locator('.ea-status').input_value())
        await pg.click('#kamMailDialog button[value="close"]');await pg.wait_for_timeout(300);print('dialog lukket:',not await pg.is_visible('#kamMailDialog'))
        print('JS-fejl:',errs or 'ingen');await b.close()
asyncio.run(main())
