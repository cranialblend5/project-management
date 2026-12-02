"""Sign in wiring without a real directory: set up dialog, team link, library load, and the address the sign in window is sent to."""
import asyncio, json, subprocess, sys, time, urllib.parse
from playwright.async_api import async_playwright
BASE = 'http://localhost:8767'
CID, TID = '11111111-2222-3333-4444-555555555555', '99999999-8888-7777-6666-555555555555'
LINK = 'https://portal.example.com/sites/Proj/Shared Documents/Team/Control Tower'
async def main():
    srv = subprocess.Popen([sys.executable, '-m', 'http.server', '8767', '--directory', '/home/claude/pm-app'], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL); time.sleep(1)
    R = {}; errs = []
    try:
        async with async_playwright() as p:
            b = await p.chromium.launch(executable_path='/usr/bin/google-chrome', args=['--no-sandbox'])
            ctx = await b.new_context(); pg = await ctx.new_page(); pg.on('pageerror', lambda e: errs.append(str(e)))
            await pg.goto(BASE + '/index.html')
            R['welcome'] = await pg.evaluate("({state: document.querySelector('#pm-sp-state').textContent, ready: PMSP.ready(), editbtn: document.querySelector('#pm-editbtn').hidden})")
            await pg.click('#pm-sp2'); R['dialog opens'] = await pg.evaluate("!document.querySelector('#pm-spdlg').hidden")
            await pg.fill('#pm-sp-client', 'abc'); await pg.click('#pm-sp-save'); R['bad id refused'] = await pg.evaluate("document.querySelector('#pm-sp-err').textContent")
            await pg.fill('#pm-sp-client', CID); await pg.fill('#pm-sp-tenant', TID); await pg.fill('#pm-sp-link', LINK + '?csf=1&web=1')
            seen = []; ctx.on('request', lambda rq: seen.append(rq.url) if 'authorize' in rq.url else None)
            popup_task = asyncio.ensure_future(ctx.wait_for_event('page', timeout=15000))
            await pg.click('#pm-sp-save')
            try:
                pop = await popup_task; await asyncio.sleep(3); u = urllib.parse.urlsplit(seen[0] if seen else pop.url); q = urllib.parse.parse_qs(u.query)
                R['sign in window'] = dict(host=u.netloc, path=u.path, client_id=q.get('client_id'), redirect_uri=q.get('redirect_uri'), scope=q.get('scope'), response_type=q.get('response_type'), pkce=q.get('code_challenge_method'), prompt=q.get('prompt'))
                await pop.close()
            except Exception as e: R['sign in window'] = 'no popup: ' + str(e)[:200]
            await asyncio.sleep(1.5)
            R['after closing the window'] = await pg.evaluate("({msg: document.querySelector('#pm-msg').textContent.slice(0, 160), msal: typeof msal, conf: PMSP.conf(), busy: PMAPP.S.busy})")
            link = await pg.evaluate("PMSP.shareLink()"); R['team link'] = link[:70] + '…'
            # a colleague opens the team link in a clean browser
            ctx2 = await b.new_context(); p2 = await ctx2.new_page(); p2.on('pageerror', lambda e: errs.append('p2 ' + str(e)))
            await p2.goto(link); await asyncio.sleep(2.5)
            R['colleague opens team link'] = await p2.evaluate("({conf: PMSP.conf(), hashCleared: location.hash === '', msg: document.querySelector('#pm-msg').textContent.slice(0, 120), signBtn: !!document.querySelector('#pm-signin'), state: document.querySelector('#pm-sp-state').textContent})")
            # disconnect
            await p2.evaluate("PMAPP.tab('help')"); await p2.click('#pm-sp-out'); await asyncio.sleep(1.5); R['disconnect'] = await p2.evaluate("({ready: PMSP.ready(), stored: localStorage.getItem('pm-sp')})")
            # auth page exists
            r = await pg.request.get(BASE + '/auth.html'); R['auth page'] = r.status
            await b.close()
    finally: srv.terminate()
    print(json.dumps(R, indent=1)); print('errors', errs or 'none')
asyncio.run(main())
