"""SharePoint live mode, end to end against the simulator: two editors and one reader, each in an own browser profile."""
import asyncio, json, subprocess, sys, time, urllib.request
from playwright.async_api import async_playwright
PORT = 8766; BASE = 'http://127.0.0.1:%d' % PORT
def sim(path, method='GET'):
    return json.loads(urllib.request.urlopen(urllib.request.Request(BASE + path, method=method, data=b'' if method == 'POST' else None)).read() or b'{}')
HELP = r"""
window.T = {
  sleep: ms => new Promise(r => setTimeout(r, ms)),
  chips: () => document.querySelector('#pm-chips').textContent.replace(/\s+/g, ' ').trim(),
  msg: () => document.querySelector('#pm-msg').hidden ? '' : document.querySelector('#pm-msg').textContent.replace(/\s+/g, ' ').trim(),
  btn: () => { const b = document.querySelector('#pm-editbtn'); return b.hidden ? 'hidden' : b.textContent + (b.disabled ? ' (disabled)' : ''); },
  frame: () => { try { return document.querySelector('#pm-frame').contentDocument.querySelector('#out').textContent; } catch (e) { return 'no frame'; } },
  val: (sheet, ref) => PMAPP.S.wb.value(PMAPP.S.wb.sheet(sheet), ref),
  wait: async (f, ms) => { const t = Date.now(); while (Date.now() - t < (ms || 8000)) { if (await f()) return true; await T.sleep(100); } return false; },
  ready: () => T.wait(() => PMAPP.S.wb && !PMAPP.S.busy, 15000)
};
"""
async def page_for(browser, user, errs):
    ctx = await browser.new_context(viewport={'width': 1400, 'height': 850})
    await ctx.add_init_script("window.__pmNoConfirm = true; window.__pmSim = {base: '/v1.0', token: %s, user: %s, link: 'https://sim/sites/x/Shared Documents/Control Tower'};" % (json.dumps(user), json.dumps(user)))
    pg = await ctx.new_page()
    pg.on('pageerror', lambda e: errs.append(user + ': ' + str(e)))
    pg.on('console', lambda m: errs.append(user + ' console: ' + m.text) if m.type == 'error' and 'Failed to load resource' not in m.text else None)
    await pg.goto(BASE + '/index.html'); await pg.evaluate(HELP); await pg.evaluate('T.ready()')
    return pg
async def main():
    srv = subprocess.Popen([sys.executable, '/home/claude/pm-app/test/sim.py', str(PORT)]); time.sleep(1)
    R = {}; errs = []; fails = []
    def check(name, cond, detail=''):
        R[name] = ('PASS' if cond else 'FAIL') + (' · ' + str(detail) if detail != '' else '')
        if not cond: fails.append(name)
    try:
        async with async_playwright() as p:
            b = await p.chromium.launch(executable_path='/usr/bin/google-chrome', args=['--no-sandbox'])
            A = await page_for(b, 'Asha Editor', errs); B = await page_for(b, 'Ben Viewer', errs)
            ev = lambda pg, js: pg.evaluate(js)
            # 1 view only on open
            st = await ev(A, "({mode: PMAPP.S.mode, file: document.querySelector('#pm-file').textContent, chips: T.chips(), btn: T.btn(), save: document.querySelector('#pm-save').disabled, frame: T.frame(), who: document.querySelector('#pm-who').value, sheets: PMAPP.S.wb.sheets.length, check: PMAPP.S.check.total + '/' + PMAPP.S.check.skip.size})")
            check('01 opens live and view only', st['mode'] == 'sp' and 'View only' in st['chips'] and st['btn'] == 'Start editing' and st['save'] and 'live from SharePoint' in st['file'], st)
            check('02 reports drawn from the SharePoint workbook', 'no frame' not in st['frame'] and len(st['frame']) > 5, st['frame'][:80])
            check('03 name taken from the sign in', st['who'] == 'Asha Editor')
            v = await ev(A, "(async () => { PMAPP.tab('edit'); document.querySelector('[data-sheet=\"Action Log\"]').click(); document.querySelector('td[data-ref=\"D7\"]').click(); await T.sleep(100); return {editor: !document.querySelector('#pm-editor').hidden, msg: T.msg(), set: PMAPP.setCell('Action Log', 'D7', 'x'), ops: PMAPP.S.ops.length}; })()")
            check('04 view only blocks typing', not v['editor'] and 'View only' in v['msg'] and v['set'] is False and v['ops'] == 0, v)
            sim('/_sim/nourl?on=1', 'POST'); n = await ev(A, "(async () => (await PMSP.bytes(await PMSP.meta(PMAPP.SP.drive, PMAPP.SP.item))).length)()"); sim('/_sim/nourl?on=0', 'POST')
            check('04b download works when the address is not in the first answer', n > 1000, n)
            s0 = sim('/_sim/state'); check('05 original copy kept in History', any('_ORIGINAL_' in n for n in s0['history']), s0['history'])
            # 2 Asha takes the lock
            await ev(A, "PMAPP.startEditing()"); st = await ev(A, "({chips: T.chips(), btn: T.btn(), msg: T.msg(), editing: PMAPP.SP.editing})"); s1 = sim('/_sim/state')
            check('06 start editing takes the SharePoint lock', st['editing'] and 'You are editing' in st['chips'] and st['btn'] == 'Finish editing' and s1['lock'] == 'Asha Editor', [st, s1['lock']])
            await ev(B, "PMAPP.spRefresh(true)"); stB = await ev(B, "({chips: T.chips(), btn: T.btn()})")
            check('07 the other person sees who is editing', 'Being edited by Asha Editor' in stB['chips'], stB['chips'])
            await ev(B, "PMAPP.startEditing()"); stB = await ev(B, "({msg: T.msg(), editing: PMAPP.SP.editing, set: PMAPP.setCell('Action Log', 'D7', 'x')})")
            check('08 a second editor is refused', not stB['editing'] and 'Asha Editor is editing' in stB['msg'] and stB['set'] is False and sim('/_sim/state')['lock'] == 'Asha Editor', stB)
            # 3 Asha edits through the grid and saves
            before = await ev(B, "T.frame()")
            await ev(A, """(async () => { document.querySelector('td[data-ref="H8"]').click(); const sel = document.querySelector('#pm-editor select'); sel.value = 'Done'; sel.dispatchEvent(new Event('change'));
              document.querySelector('td[data-ref="D7"]').click(); const ta = document.querySelector('#pm-editor textarea'); ta.value = 'Edited live in SharePoint mode'; ta.dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter'}));
              PMAPP.addRow(); const nr = PMAPP.S.added['Action Log'][0]; const el = document.querySelector('#pm-editor textarea, #pm-editor input'); el.value = 'AC-LIVE'; el.dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter'}));
              PMAPP.setCell('Action Log', 'D' + nr, 'Row added live'); PMAPP.setCell('Action Log', 'H' + nr, 'Open'); await T.sleep(400); window.__nr = nr; })()""")
            pre = await ev(A, "({dirty: PMAPP.S.dirty.size, save: document.querySelector('#pm-save').disabled})")
            await ev(A, "PMAPP.save()"); stA = await ev(A, "({msg: T.msg(), ops: PMAPP.S.ops.length, editing: PMAPP.SP.editing, chips: T.chips(), d7: T.val('Action Log', 'D7')})"); s2 = sim('/_sim/state')
            check('09 save writes a new SharePoint version with a note', pre['dirty'] >= 4 and not pre['save'] and 'Saved to SharePoint' in stA['msg'] and stA['ops'] == 0 and len(s2['versions']) == 2 and 'Asha Editor' in s2['versions'][-1]['comment'] and 'Action Log' in s2['versions'][-1]['comment'], [stA['msg'][:90], s2['versions'][-1]])
            check('10 the editor keeps the lock after saving', stA['editing'] and s2['lock'] == 'Asha Editor' and not s2['draft'], s2['lock'])
            await ev(B, "PMAPP.spRefresh(true)"); await ev(B, "T.ready()"); await ev(B, "T.sleep(700)")
            stB = await ev(B, "({d7: T.val('Action Log', 'D7'), h8: T.val('Action Log', 'H8'), newA: T.val('Action Log', 'A' + %d), frame: T.frame(), chips: T.chips()})" % (await ev(A, "window.__nr")))
            check('11 viewers get the saved workbook on the next check', stB['d7'] == 'Edited live in SharePoint mode' and stB['h8'] == 'Done' and stB['newA'] == 'AC-LIVE', stB)
            check('12 viewer reports redraw with the new data', stB['frame'] != before, [before[:60], stB['frame'][:60]])
            check('13 change log written to the SharePoint History folder', 'PM_App_Change_Log.csv' in s2['history'] and 'PM_App_Editing.json' in s2['history'], s2['history'])
            # 4 finish editing frees the lock. Excel open refuses the lock.
            await ev(A, "PMAPP.finishEditing(false)"); stA = await ev(A, "({editing: PMAPP.SP.editing, chips: T.chips(), btn: T.btn()})"); s3 = sim('/_sim/state')
            check('14 finish editing releases the lock', not stA['editing'] and s3['lock'] is None and 'View only' in stA['chips'] and len(s3['versions']) == 2, [stA, s3['lock']])
            sim('/_sim/excel?on=1', 'POST'); await ev(B, "PMAPP.spRefresh(true)"); await ev(B, "PMAPP.startEditing()"); stB = await ev(B, "({msg: T.msg(), editing: PMAPP.SP.editing})"); sim('/_sim/excel?on=0', 'POST')
            check('15 workbook open in Excel: lock refused with a clear message', not stB['editing'] and 'open in Excel' in stB['msg'], stB['msg'])
            # 5 Ben edits, Asha is view only. Unsaved edits survive a lost lock message.
            await ev(B, "PMAPP.startEditing()"); await ev(B, "PMAPP.setCell('Action Log', 'K8', 'Note from Ben')"); await ev(A, "PMAPP.spRefresh(true)")
            stA = await ev(A, "({chips: T.chips(), set: PMAPP.setCell('Action Log', 'K8', 'clash')})")
            check('16 roles swap: Ben edits, Asha views', 'Being edited by Ben Viewer' in stA['chips'] and stA['set'] is False and sim('/_sim/state')['lock'] == 'Ben Viewer', stA)
            await ev(B, "PMAPP.save()"); await ev(A, "PMAPP.spRefresh(true)"); await ev(A, "T.ready()")
            check('17 Ben saves, Asha sees it', (await ev(A, "T.val('Action Log', 'K8')")) == 'Note from Ben' and (await ev(A, "T.val('Action Log', 'D7')")) == 'Edited live in SharePoint mode')
            # 6 closing the page gives the lock back
            await B.close(); await asyncio.sleep(1.0); s4 = sim('/_sim/state')
            check('18 closing the page releases the lock', s4['lock'] is None and len(s4['versions']) == 3, s4['lock'])
            # 7 a lock left behind by the same person is picked up again
            B = await page_for(b, 'Ben Viewer', errs)
            await ev(B, "(async () => { await PMSP.checkout(PMAPP.SP.drive, PMAPP.SP.item); await PMSP.putAt(PMAPP.SP.drive, PMAPP.SP.folder, 'History/PM_App_Editing.json', JSON.stringify({by: 'Ben Viewer', mail: 'ben.viewer@example.com', since: Date.now() - 3600000, item: PMAPP.SP.item}), 'application/json'); await PMAPP.spRefresh(true); })()")
            c1 = await ev(B, "T.chips()"); await ev(B, "PMAPP.startEditing()"); stB = await ev(B, "({msg: T.msg(), editing: PMAPP.SP.editing})")
            check('19 own lock from an earlier session is resumed', 'Being edited by Ben Viewer' in c1 and stB['editing'] and 'earlier session' in stB['msg'], [c1, stB])
            await ev(B, "PMAPP.finishEditing(false)")
            # 8 versions and restore
            await ev(A, "PMAPP.tab('versions')"); await ev(A, "T.sleep(500)"); rows = await ev(A, "Array.from(document.querySelectorAll('#pm-versions tbody tr')).map(r => r.textContent.replace(/\\s+/g, ' ').slice(0, 70))")
            check('20 versions tab lists the SharePoint history', len(rows) == 3 and 'current' in rows[0] and await ev(A, "document.querySelector('#pm-snapshot').hidden"), rows)
            await ev(A, "document.querySelector('[data-vrestore=\"1.0\"]').click()"); await ev(A, "T.wait(() => /Restored/.test(T.msg()), 8000)"); s5 = sim('/_sim/state')
            stA = await ev(A, "({d7: T.val('Action Log', 'D7'), msg: T.msg(), log: document.querySelectorAll('#pm-log tbody tr').length})")
            check('21 restore brings back the first version and keeps the history', len(s5['versions']) == 4 and s5['versions'][-1]['size'] == s5['versions'][0]['size'] and stA['d7'] != 'Edited live in SharePoint mode', [stA['msg'], len(s5['versions'])])
            await ev(B, "PMAPP.spRefresh(true)"); await ev(B, "T.ready()"); check('22 everyone follows the restore', (await ev(B, "T.val('Action Log', 'D7')")) == stA['d7'])
            # 9 a person with read access only
            C = await page_for(b, 'Rita Reader', errs); stC = await ev(C, "({mode: PMAPP.S.mode, frame: T.frame().length, chips: T.chips()})"); await ev(C, "PMAPP.startEditing()"); stC2 = await ev(C, "({msg: T.msg(), editing: PMAPP.SP.editing})")
            check('23 read access views, and is told why editing is not allowed', stC['mode'] == 'sp' and stC['frame'] > 5 and not stC2['editing'] and 'permission' in stC2['msg'], stC2['msg'])
            # 10 idle release
            await ev(A, "PMAPP.startEditing()"); await ev(A, "PMAPP.SP.touched = Date.now() - 11 * 60000"); ok = await ev(A, "T.wait(() => !PMAPP.SP.editing && !PMAPP.S.busy && /10 minutes/.test(T.msg()), 40000)"); stA = await ev(A, "T.msg()")
            check('24 lock given back after 10 idle minutes', ok and sim('/_sim/state')['lock'] is None and '10 minutes' in stA, stA)
            # 11 lock removed in SharePoint while editing with unsaved edits
            await ev(A, "PMAPP.startEditing()"); await ev(A, "PMAPP.setCell('Action Log', 'K9', 'unsaved text')")
            await ev(A, "PMSP.discard(PMAPP.SP.drive, PMAPP.SP.item)"); await ev(A, "PMAPP.spRefresh(true)"); stA = await ev(A, "({editing: PMAPP.SP.editing, ops: PMAPP.S.ops.length, msg: T.msg(), k9: T.val('Action Log', 'K9')})")
            check('25 lock removed by an owner: edits stay on the page', not stA['editing'] and stA['ops'] == 1 and stA['k9'] == 'unsaved text' and 'released' in stA['msg'], stA)
            await ev(A, "PMAPP.startEditing()"); stA = await ev(A, "({editing: PMAPP.SP.editing, ops: PMAPP.S.ops.length})")
            stA['k9'] = await ev(A, "T.val('Action Log', 'K9')")
            check('26 taking the lock again keeps the unsaved edits', stA['editing'] and stA['ops'] == 1 and stA['k9'] == 'unsaved text', stA)
            await ev(A, "PMAPP.save()"); s6 = sim('/_sim/state'); check('27 and they save as a new version', len(s6['versions']) == 5 and s6['lock'] == 'Asha Editor', s6['versions'][-1]['comment'])
            await A.screenshot(path='/home/claude/pm-app/test/out/sp_edit.png')
            await ev(A, "PMAPP.tab('reports')"); await asyncio.sleep(0.6); await A.screenshot(path='/home/claude/pm-app/test/out/sp_reports.png')
            await b.close()
    except Exception as e:
        print('EXCEPTION', str(e)[:300])
    finally:
        srv.terminate()
    for k in sorted(R): print(k, '→', R[k])
    print('console errors:', errs or 'none'); print('FAILED:', fails or 'none')
asyncio.run(main())
