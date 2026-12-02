import asyncio, base64, json, subprocess, sys, time
from playwright.async_api import async_playwright
JS = r"""
async () => {
  const R = {}; window.__pmNoConfirm = true; const A = window.PMAPP, S = A.S; const sleep = ms => new Promise(r => setTimeout(r, ms));
  const root = await navigator.storage.getDirectory(); try { await root.removeEntry('ct', {recursive: true}); } catch (e) {}
  const dir = await root.getDirectoryHandle('ct', {create: true}); const put = async (d, n, data) => { const h = await d.getFileHandle(n, {create: true}); const w = await h.createWritable(); await w.write(data); await w.close(); };
  const src = new Uint8Array(await (await fetch('/test/out/synthetic_src.xlsx')).arrayBuffer());
  await put(dir, 'Plan.xlsx', src); await put(await dir.getDirectoryHandle('Dashboard', {create: true}), 'Project_Monitor.html', await (await fetch('/test/fake_monitor.html')).text());
  document.querySelector('#pm-who').value = 'Test User';
  await A.useDir(dir);
  const fr = () => document.querySelector('#pm-frame').contentDocument;
  R.open = {file: S.fileName, sheets: S.wb.sheets.length, check: S.check.total + '/' + S.check.skip.size, frame: fr().querySelector('#out').textContent, asof: fr().querySelector('#k-asof').textContent, refreshHidden: getComputedStyle(fr().querySelector('#k-refresh')).display, chips: document.querySelector('#pm-chips').textContent.replace(/\s+/g, ' ').slice(0, 160), fileLabel: document.querySelector('#pm-file').textContent};
  const hist = await dir.getDirectoryHandle('History'); const names = async () => { const o = []; for await (const [n] of hist.entries()) o.push(n); return o.sort(); };
  R.hist0 = await names();
  // edit through the UI
  A.tab('edit'); document.querySelector('[data-sheet="Action Log"]').click();
  document.querySelector('td[data-ref="H8"]').click(); let sel = document.querySelector('#pm-editor select'); R.options = Array.from(sel.options).map(o => o.value).join('|'); sel.value = 'Done'; sel.dispatchEvent(new Event('change'));
  document.querySelector('td[data-ref="G9"]').click(); let inp = document.querySelector('#pm-editor input'); R.dateInput = inp.type + ' ' + inp.value; inp.value = '2026-11-20'; inp.dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter'}));
  document.querySelector('td[data-ref="D7"]').click(); let ta = document.querySelector('#pm-editor textarea'); ta.value = 'Edited action text, with "quotes" & more'; ta.dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter'}));
  R.formulaCellEditable = document.querySelector('td[data-ref="J8"]').className;
  await sleep(400);
  R.afterEdit = {J8: document.querySelector('td[data-ref="J8"]').textContent, J9: document.querySelector('td[data-ref="J9"]').textContent, G9: document.querySelector('td[data-ref="G9"]').textContent, dirty: S.dirty.size, saveDisabled: document.querySelector('#pm-save').disabled, tabBadge: document.querySelector('[data-sheet="Action Log"]').textContent};
  A.addRow(); const nr = S.added['Action Log'][0]; R.newRow = nr; document.querySelector('#pm-editor textarea, #pm-editor input').value = 'AC-NEW'; document.querySelector('#pm-editor textarea, #pm-editor input').dispatchEvent(new KeyboardEvent('keydown', {key: 'Enter'}));
  A.setCell('Action Log', 'B' + nr, 'E02'); A.setCell('Action Log', 'D' + nr, 'Brand new action'); A.setCell('Action Log', 'H' + nr, 'Open'); A.setCell('Action Log', 'G' + nr, 46340);
  A.statusToday(); await sleep(400);
  R.statusChip = document.querySelector('#pm-chips li').textContent;
  A.tab('reports'); await sleep(600); R.previewAsof = fr().querySelector('#k-asof').textContent;
  fr().defaultView.eval('showPage')('raid');
  await A.save(); await sleep(300);
  R.saved = {msg: document.querySelector('#pm-msg').textContent.slice(0, 140), ops: S.ops.length, hist: await names(), frame: fr().querySelector('#out').textContent, page: fr().body.dataset.page};
  const disk = new Uint8Array(await (await (await dir.getFileHandle('Plan.xlsx')).getFile()).arrayBuffer()); const wb2 = await PMX.open(disk.buffer.slice(0)); const al = wb2.sheet('Action Log');
  R.disk = {H8: wb2.value(al, 'H8'), J8: wb2.value(al, 'J8'), D7: wb2.value(al, 'D7'), newA: wb2.value(al, 'A' + nr), newJ: wb2.value(al, 'J' + nr), F4: wb2.value(wb2.sheet('Project Plan'), 'F4'), verifySkip: PMC.verify(wb2).skip.size};
  R.log = (await (await (await hist.getFileHandle('PM_App_Change_Log.csv')).getFile()).text()).split('\n').slice(0, 4);
  // someone else saves the workbook: change another cell on disk
  wb2.set(al, 'E7', 'Changed by someone else'); PMC.recalc(wb2, new Set()); await sleep(1100); await put(dir, 'Plan.xlsx', await wb2.save());
  A.setCell('Action Log', 'K8', 'My note while the other person saved'); await A.refresh(true);
  R.conflictChip = document.querySelector('#pm-chips').textContent.includes('changed in the folder');
  await A.save(); await sleep(300);
  const disk3 = new Uint8Array(await (await (await dir.getFileHandle('Plan.xlsx')).getFile()).arrayBuffer()); const wb3 = await PMX.open(disk3.buffer.slice(0));
  R.merge = {E7: wb3.value(wb3.sheet('Action Log'), 'E7'), K8: wb3.value(wb3.sheet('Action Log'), 'K8'), hist: (await names()).length};
  // auto refresh picks up an outside save when there are no edits
  wb3.set(wb3.sheet('Action Log'), 'E8', 'Outside edit two'); await sleep(1100); await put(dir, 'Plan.xlsx', await wb3.save()); await A.refresh(true); R.autoRefresh = S.wb.value(S.wb.sheet('Action Log'), 'E8');
  // versions table and restore of the ORIGINAL
  A.tab('versions'); await sleep(300); R.versionsRows = document.querySelectorAll('#pm-versions tbody tr').length; R.logRows = document.querySelectorAll('#pm-log tbody tr').length;
  const orig = (await names()).find(n => n.includes('_ORIGINAL')); document.querySelector('[data-restore="' + orig + '"]').click(); await sleep(900);
  const disk4 = new Uint8Array(await (await (await dir.getFileHandle('Plan.xlsx')).getFile()).arrayBuffer()); R.restored = disk4.length === src.length && disk4.every((b, i) => b === src[i]); R.histEnd = (await names()).length;
  let s = ''; for (let i = 0; i < disk3.length; i += 8192) s += String.fromCharCode.apply(null, disk3.subarray(i, i + 8192)); R.b64 = btoa(s);
  R.clock = document.querySelector('#pm-now').textContent + ' | ' + document.querySelector('#pm-zones').textContent;
  return R;
}
"""
async def main():
    srv = subprocess.Popen([sys.executable, '-m', 'http.server', '8765', '--directory', '/home/claude/pm-app'], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    time.sleep(1)
    try:
        async with async_playwright() as p:
            b = await p.chromium.launch(executable_path='/usr/bin/google-chrome', args=['--no-sandbox'])
            pg = await b.new_page(viewport={'width': 1400, 'height': 850}); errs = []
            pg.on('pageerror', lambda e: errs.append(str(e))); pg.on('console', lambda m: errs.append('console:' + m.text) if m.type in ('error',) else None)
            await pg.goto('http://localhost:8765/index.html')
            r = await pg.evaluate(JS)
            open('out/app_saved.xlsx', 'wb').write(base64.b64decode(r.pop('b64')))
            print(json.dumps(r, indent=1)); print('errors', errs)
            await pg.evaluate("PMAPP.tab('edit')"); await pg.screenshot(path='out/edit.png')
            await pg.evaluate("PMAPP.tab('versions')"); await pg.wait_for_timeout(300); await pg.screenshot(path='out/versions.png')
            await b.close()
    finally:
        srv.terminate()
asyncio.run(main())
