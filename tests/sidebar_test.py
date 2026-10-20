import asyncio
from playwright.async_api import async_playwright
async def main():
    async with async_playwright() as p:
        br=await p.chromium.launch(args=['--no-proxy-server'])
        for h in (650,800,1000):
            pg=await br.new_page(viewport={'width':1366,'height':h}); errs=[]; pg.on('pageerror',lambda e:errs.append(str(e)))
            await pg.goto('http://127.0.0.1:8765/'); await pg.evaluate("localStorage.setItem('crm_show_collection_modules','1')"); await pg.reload(); await pg.wait_for_timeout(600)
            sh,ch=await pg.evaluate("(()=>{const s=document.querySelector('.sidebar');return [s.scrollHeight,s.clientHeight]})()")
            await pg.hover('.sidebar'); await pg.mouse.wheel(0,2000); await pg.wait_for_timeout(300)
            top=await pg.evaluate("document.querySelector('.sidebar').scrollTop")
            vis=await pg.locator('.sidebar-footer').is_visible()
            box=await pg.locator('a[href="#settingsPanel"]').bounding_box()
            inview=box['y']+box['height']<=h
            await pg.click('a[href="#settingsPanel"]'); await pg.wait_for_timeout(400)
            ok=await pg.evaluate("getComputedStyle(document.getElementById('settingsPanel')).display!=='none'")
            print(f'Højde {h}: menu {sh}px/{ch}px synligt, scrollet {top}px, Indstillinger synlig: {inview}, kan åbnes: {ok}, JS-fejl: {errs or "ingen"}')
            if h==650: await pg.screenshot(path='shots/sidebar_650.png')
            await pg.close()
        await br.close()
asyncio.run(main())
