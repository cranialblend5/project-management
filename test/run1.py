import asyncio, base64, json, subprocess, sys, time
from playwright.async_api import async_playwright
JS = r"""
async () => {
  const buf = await (await fetch('/test/out/synthetic_src.xlsx')).arrayBuffer();
  const wb = await PMX.open(buf);
  const v = PMC.verify(wb);
  const res = {sheets: wb.sheets.map(s => s.name + ':' + s.maxRow + 'x' + s.maxCol), total: v.total, skip: [...v.skip], samples: v.samples, unsupported: v.unsupported, failed: v.failed};
  const al = wb.sheet('Action Log'), pp = wb.sheet('Project Plan');
  res.choices = wb.choices(al, 'H8'); res.isDate = [wb.isDate(al, 'G7'), wb.isDate(al, 'D7'), wb.value(al, 'G7')];
  wb.set(al, 'H8', 'Done'); wb.set(al, 'I8', 46358); wb.set(pp, 'K9', 46358); wb.set(al, 'K9', 'Note with <tags> & "quotes"');
  const nr = wb.appendRow(al, 6, 1); wb.set(al, 'A' + nr, 'AC-6'); wb.set(al, 'B' + nr, 'E02'); wb.set(al, 'D' + nr, 'New thing'); wb.set(al, 'F' + nr, 'Kiewit'); wb.set(al, 'G' + nr, 46350); wb.set(al, 'H' + nr, 'Open');
  res.newRow = nr; res.newF = wb.formula(al, 'J' + nr);
  const rc = PMC.recalc(wb, v.skip); res.changed = rc.changed.map(c => c.key + '=' + JSON.stringify(c.val)); res.failed2 = rc.failed;
  wb.refilter(al);
  const out = await wb.save(); let s = ''; for (let i = 0; i < out.length; i += 8192) s += String.fromCharCode.apply(null, out.subarray(i, i + 8192));
  res.b64 = btoa(s); return res;
}
"""
async def main():
    srv = subprocess.Popen([sys.executable, '-m', 'http.server', '8765', '--directory', '/home/claude/pm-app'], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    time.sleep(1)
    try:
        async with async_playwright() as p:
            b = await p.chromium.launch(executable_path='/usr/bin/google-chrome', args=['--no-sandbox'])
            pg = await b.new_page(); errs = []
            pg.on('pageerror', lambda e: errs.append(str(e)))
            await pg.goto('http://localhost:8765/test/harness.html')
            r = await pg.evaluate(JS)
            open('out/edited.xlsx', 'wb').write(base64.b64decode(r.pop('b64')))
            print(json.dumps(r, indent=1)[:3500]); print('pageerrors', errs)
            await b.close()
    finally:
        srv.terminate()
asyncio.run(main())
