"""v1.25.1 (issue #7): fælles venteindikator. Kræver kørende server (python app.py) i en mappe uden rigtig renewals.db.
Langsomme og fejlende svar efterlignes i browseren (Playwright), så testen ikke afhænger af rigtige data.
Kør fra repo-roden: python tests/wait_ui_test.py"""
import sys, asyncio, json
from playwright.async_api import async_playwright

B = 'http://127.0.0.1:8765'
fails = []
def check(ok, msg): print(('  OK   ' if ok else '  FEJL ') + msg, flush=True); fails.append(msg) if not ok else None

async def main():
    async with async_playwright() as p:
        b = await p.chromium.launch(); ctx = await b.new_context(viewport={'width': 1500, 'height': 1000}, accept_downloads=True)
        pg = await ctx.new_page(); errs = []; pg.on('pageerror', lambda e: errs.append(str(e)))
        calls = {'n': 0}; mode = {'v': 'slow'}
        async def backup(route):
            calls['n'] += 1
            if mode['v'] == 'slow':
                await asyncio.sleep(1.6); await route.fulfill(status=200, content_type='application/json', body=json.dumps({'name': 'test.db', 'count': 1, 'folder': 'backups'}))
            elif mode['v'] == 'fast':
                await route.fulfill(status=200, content_type='application/json', body=json.dumps({'name': 'test.db', 'count': 1, 'folder': 'backups'}))
            elif mode['v'] == 'error':
                await asyncio.sleep(0.6); await route.fulfill(status=500, content_type='application/json', body=json.dumps({'error': 'Testfejl: disken er fuld'}))
            else:
                await route.abort()
        await pg.route('**/api/backups/now', backup)
        await pg.goto(B); await pg.evaluate("localStorage.setItem('crm_show_collection_modules','1')"); await pg.reload(); await pg.wait_for_timeout(1200)
        await pg.click('a.nav-item[href="#settingsPanel"]'); await pg.click('#settingsTabs [data-tab="system"]'); await pg.wait_for_timeout(300)
        wait = pg.locator('#crmWait'); btn = pg.locator('#backupNow')

        print('1) Langsom handling:')
        await btn.click(); await pg.wait_for_timeout(600)
        check(await wait.is_visible() and 'Laver backup' in await wait.inner_text(), f'Indikatoren viser den aktuelle handling ({await wait.inner_text()!r})')
        check(await btn.get_attribute('data-crm-busy') == '1' and await btn.get_attribute('aria-busy') == 'true', 'Knappen er markeret som i gang')
        check(await wait.get_attribute('role') == 'status' and await wait.get_attribute('aria-live') == 'polite', 'Tilgængelig statusmeddelelse (role=status, aria-live)')
        check('%' not in await wait.inner_text(), 'Ingen opdigtet procent')
        await btn.click(force=True); await btn.click(force=True); await pg.wait_for_timeout(100)
        await pg.click('a.nav-item[href="#homePanel"]'); await pg.wait_for_timeout(200)
        check(await pg.evaluate("document.body.dataset.view") != 'settings', 'Resten af brugerfladen kan bruges imens (menuen skifter side)')
        await pg.click('a.nav-item[href="#settingsPanel"]')
        await pg.wait_for_timeout(1600)
        check(calls['n'] == 1, f'Gentagne klik giver ikke dobbeltkørsel ({calls["n"]} kald)')
        check(not await wait.is_visible() and await btn.get_attribute('data-crm-busy') is None, 'Indikatoren og markeringen fjernes ved succes')
        check('Backup lavet' in await pg.inner_text('#backupInfo'), 'Handlingens eget resultat vises som før')

        print('2) Kort handling:')
        mode['v'] = 'fast'; calls['n'] = 0
        seen = await pg.evaluate("""async()=>{let seen=false;const o=new MutationObserver(()=>{if(!document.getElementById('crmWait').hidden)seen=true});
            o.observe(document.getElementById('crmWait'),{attributes:true});document.getElementById('backupNow').click();await new Promise(r=>setTimeout(r,700));o.disconnect();return seen}""")
        check(not seen and calls['n'] == 1, 'Et hurtigt svar viser ingen indikator (intet blink)')

        print('3) Fejl fra serveren og "Prøv igen":')
        mode['v'] = 'error'; calls['n'] = 0
        await btn.click(); await pg.wait_for_timeout(1000)
        t = await wait.inner_text()
        check(await wait.is_visible() and 'mislykkedes' in t and 'Testfejl: disken er fuld' in t, f'Forståelig fejl med serverens besked ({t!r})')
        check(await btn.get_attribute('data-crm-busy') is None, 'Knappen frigives ved fejl')
        mode['v'] = 'slow'
        await pg.click('#crmWait [data-crm-retry]'); await pg.wait_for_timeout(700)
        check(calls['n'] == 2 and 'Laver backup' in await wait.inner_text(), '"Prøv igen" starter handlingen igen')
        await pg.wait_for_timeout(1600)
        check(not await wait.is_visible(), 'Efter vellykket nyt forsøg forsvinder indikatoren')

        print('4) Ingen forbindelse:')
        mode['v'] = 'abort'
        await btn.click(); await pg.wait_for_timeout(800)
        check('Ingen forbindelse' in await wait.inner_text() and await btn.get_attribute('data-crm-busy') is None, 'Netværksfejl: tydelig besked, knappen frigives')
        await pg.click('#crmWait [data-crm-close]')
        check(not await wait.is_visible(), '"Luk" fjerner beskeden')

        print('5) Eksport via indikatoren (Fornyelsesoverblik → Excel):')
        async def slow_export(route):
            await asyncio.sleep(1.2); await route.continue_()
        await pg.route('**/api/renewal/export*', slow_export)
        await pg.click('a.nav-item[href="#renewalPanel"]'); await pg.wait_for_timeout(1200)
        async with pg.expect_download() as dl:
            await pg.click('#rnExport'); await pg.wait_for_timeout(600)
            check('Laver Excel-udtræk' in await wait.inner_text(), 'Eksport viser "Laver Excel-udtræk"')
        d = await dl.value
        check(d.suggested_filename.endswith('.xlsx'), f'Filen hentes stadig ({d.suggested_filename})')

        print('6) Filimport (PMC-ark via feltet under Data og import):')
        async def slow_import(route):
            await asyncio.sleep(1.5); await route.continue_()
        await pg.route('**/api/pmc/import', slow_import)
        await pg.click('a.nav-item[href="#settingsPanel"]'); await pg.click('#settingsTabs [data-tab="data"]'); await pg.wait_for_timeout(300)
        await pg.set_input_files('#pmcFile', 'testdata/synth_pmc.xlsx'); await pg.wait_for_timeout(700)
        check('Importerer PMC-arket' in await wait.inner_text() and await pg.get_attribute('#pmcDrop', 'data-crm-busy') == '1',
              'Import viser "Importerer PMC-arket", og importfeltet er markeret som i gang')
        await pg.wait_for_timeout(4000)
        check(await pg.get_attribute('#pmcDrop', 'data-crm-busy') is None and not await wait.is_visible(), 'Importfeltet frigives, når importen er færdig')

        print('7) Filoverførsel: hurtige headers, langsomt eller afbrudt filindhold (gennemgang af PR #37):')
        # Efterligner serveren i browseren: headers kommer med det samme, filindholdet i bidder (eller afbrydes)
        fake = '''(()=>{const real=window.fetch;window.__exp={mode:'slow',calls:0};
          window.fetch=function(input,init){const url=typeof input==='string'?input:input.url;
            if(!url.includes('/api/renewal/export'))return real.apply(this,arguments);window.__exp.calls++;const mode=window.__exp.mode;
            const enc=new TextEncoder();let n=0;
            const body=new ReadableStream({async pull(ctl){await new Promise(r=>setTimeout(r,700));n++;
              if(mode==='abort'&&n===2){ctl.error(new TypeError('network error'));return}
              if(n>3){ctl.close();return}ctl.enqueue(enc.encode('del'+n+' '))}});
            return Promise.resolve(new Response(body,{status:200,headers:{'Content-Type':'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
              'Content-Disposition':'attachment; filename="Fornyelsesoverblik_test.xlsx"'}}))}})()'''
        p2 = await ctx.new_page(); await p2.add_init_script(fake); errs2 = []; p2.on('pageerror', lambda e: errs2.append(str(e)))
        await p2.goto(B); await p2.evaluate("localStorage.setItem('crm_show_collection_modules','1')"); await p2.reload(); await p2.wait_for_timeout(1200)
        await p2.click('a.nav-item[href="#renewalPanel"]'); await p2.wait_for_timeout(1200)
        w2, eb = p2.locator('#crmWait'), p2.locator('#rnExport')
        async with p2.expect_download(timeout=15000) as dl2:
            await eb.click(); await p2.wait_for_timeout(1000)
            check(await w2.is_visible() and 'Laver Excel-udtræk' in await w2.inner_text() and await eb.get_attribute('data-crm-busy') == '1',
                  'Efter headers, men før filen er hentet: indikatoren vises, og knappen er stadig optaget')
            await eb.click(force=True); await eb.click(force=True); await p2.wait_for_timeout(300)
            check(await p2.evaluate('window.__exp.calls') == 1, f"Gentagne klik under overførslen starter ikke en ny eksport ({await p2.evaluate('window.__exp.calls')} kald)")
        d2 = await dl2.value
        await p2.wait_for_timeout(300)
        check(d2.suggested_filename == 'Fornyelsesoverblik_test.xlsx' and not await w2.is_visible() and await eb.get_attribute('data-crm-busy') is None,
              'Når hele filen er hentet: filen gemmes, indikatoren forsvinder, og knappen frigives')
        await p2.evaluate("window.__exp.mode='abort';window.__exp.calls=0")
        downloads = []; p2.on('download', lambda d: downloads.append(d))
        await eb.click(); await p2.wait_for_timeout(500)
        check(await eb.get_attribute('data-crm-busy') == '1', 'Afbrudt overførsel: knappen er optaget, mens der hentes')
        await p2.wait_for_timeout(1500)
        t2 = await w2.inner_text() if await w2.is_visible() else ''
        check('afbrudt' in t2 and await p2.locator('#crmWait [data-crm-retry]').count() == 1 and await eb.get_attribute('data-crm-busy') is None,
              f'Afbrudt overførsel: forståelig fejl med "Prøv igen", og knappen frigives ({t2!r})')
        check(not downloads, 'Ingen halv fil gemmes ved afbrudt overførsel')
        await p2.evaluate("window.__exp.mode='slow'")
        async with p2.expect_download(timeout=15000) as dl3:
            await p2.click('#crmWait [data-crm-retry]')
        check((await dl3.value).suggested_filename == 'Fornyelsesoverblik_test.xlsx' and await p2.evaluate('window.__exp.calls') == 2, '"Prøv igen" henter filen igen')
        check(not errs2, f'Ingen JS-fejl ved langsom og afbrudt overførsel ({errs2[:2]})')
        await p2.close()

        print('8) Reduceret bevægelse:')
        await pg.emulate_media(reduced_motion='reduce')
        anim = await pg.evaluate("""()=>{const s=document.createElement('span');s.className='crm-spin';document.body.append(s);const a=getComputedStyle(s).animationName;s.remove();return a}""")
        check(anim == 'none', f'Ingen rotation ved "reduceret bevægelse" ({anim})')
        check(not errs, f'Ingen JS-fejl ({errs[:2]})')
        await b.close()

asyncio.run(main())
print('RESULTAT:', 'ALLE OK' if not fails else fails)
sys.exit(1 if fails else 0)
