/* Project Management Control Tower: reports, editing, saving and versions over the project workbook.
   The workbook stays in SharePoint or in the folder the user opens. Nothing is sent anywhere else. */
(function () {
  'use strict';
  const $ = s => document.querySelector(s);
  const esc = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const DAY0 = Date.UTC(1899, 11, 30), MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const serialToDate = n => new Date(DAY0 + Math.round(n) * 86400000);
  const fmtDate = n => { const d = serialToDate(n); return d.getUTCDate() + ' ' + MON[d.getUTCMonth()] + ' ' + d.getUTCFullYear(); };
  const isoOf = n => serialToDate(n).toISOString().slice(0, 10);
  const serialOfIso = s => Math.round((Date.UTC(+s.slice(0, 4), +s.slice(5, 7) - 1, +s.slice(8, 10)) - DAY0) / 86400000);
  const todaySerial = () => { const d = new Date(); return Math.round((Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) - DAY0) / 86400000); };
  const stamp = () => { const d = new Date(), p = n => String(n).padStart(2, '0'); return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate()) + '_' + p(d.getHours()) + p(d.getMinutes()) + p(d.getSeconds()); };
  const hhmm = t => new Date(t).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
  const CLOSED = /^(done|cancelled|closed|complete|completed|agreed|achieved|accepted|not required|issued|signed off)$/i;
  const NO_ADD = /^(Project Plan|Dashboard|Read Me|PMO Guide|Phase Summary|Module Status)$/;
  const HEADER_ROW = 6;

  const S = { mode: null, dir: null, hist: null, fh: null, fileName: '', bytes: null, mtime: 0, readAt: 0, wb: null, skip: new Set(), check: null,
    ops: [], dirty: new Map(), html: null, htmlName: '', sheet: null, added: {}, diskChanged: false, busy: false, page: '' };

  const SP = { drive: '', folder: '', folderName: '', item: '', cTag: '', editing: false, level: 'published', lockBy: '', lockSince: 0, lockMail: '', modBy: '', me: null, monitor: null, histNames: [], touched: Date.now(), offline: false, pending: false };
  const spOn = () => S.mode === 'sp';
  const canEdit = () => !spOn() || SP.editing;

  /* ---------- small storage for folder handles and fallback versions ---------- */
  const idb = (store, mode) => new Promise((ok, no) => { const r = indexedDB.open('pm-app', 1); r.onupgradeneeded = () => { r.result.createObjectStore('h'); r.result.createObjectStore('v'); }; r.onerror = () => no(r.error); r.onsuccess = () => ok(r.result.transaction(store, mode).objectStore(store)); });
  const idbGet = async (store, key) => { try { const s = await idb(store, 'readonly'); return await new Promise(ok => { const q = s.get(key); q.onsuccess = () => ok(q.result === undefined ? null : q.result); q.onerror = () => ok(null); }); } catch (e) { return null; } };
  const idbPut = async (store, key, val) => { try { const s = await idb(store, 'readwrite'); await new Promise(ok => { const q = s.put(val, key); q.onsuccess = ok; q.onerror = ok; }); } catch (e) { /* storage not available */ } };
  const idbKeys = async store => { try { const s = await idb(store, 'readonly'); return await new Promise(ok => { const q = s.getAllKeys(); q.onsuccess = () => ok(q.result || []); q.onerror = () => ok([]); }); } catch (e) { return []; } };
  const idbDel = async (store, key) => { try { (await idb(store, 'readwrite')).delete(key); } catch (e) { /* ignore */ } };

  /* ---------- messages, chips, clock ---------- */
  let msgTimer = 0;
  function msg(html, kind, keep) { const m = $('#pm-msg'); clearTimeout(msgTimer); if (!html) { m.hidden = true; return; } m.className = 'pm-msg' + (kind ? ' ' + kind : ''); m.innerHTML = html; m.hidden = false; if (!keep) msgTimer = setTimeout(() => { m.hidden = true; }, 9000); }
  function tick() {
    const d = new Date();
    $('#pm-now').textContent = d.toLocaleDateString([], { weekday: 'short', day: 'numeric', month: 'short', year: 'numeric' }) + '  ' + d.toLocaleTimeString();
    const z = (tz, label) => { try { return label + ' ' + d.toLocaleTimeString('en-GB', { timeZone: tz, hour: '2-digit', minute: '2-digit' }); } catch (e) { return ''; } };
    $('#pm-zones').textContent = z('America/Chicago', 'US Central') + '  ·  ' + z('Asia/Kolkata', 'India');
  }
  function statusDateCell() {
    const sh = S.wb && S.wb.byName['Project Plan']; if (!sh) return null;
    for (let r = 1; r < HEADER_ROW; r++) for (let c = 1; c <= 8; c++) {
      const v = S.wb.value(sh, PMX.colS(c) + r);
      if (typeof v === 'string' && /^status date/i.test(v)) for (let k = c + 1; k <= c + 4; k++) { const ref = PMX.colS(k) + r; if (typeof S.wb.value(sh, ref) === 'number') return { sh, ref, label: PMX.colS(k + 1) + r }; }
    }
    return null;
  }
  function chips() {
    const out = []; const sd = statusDateCell();
    if (sd) { const n = S.wb.value(sd.sh, sd.ref), gap = todaySerial() - n; out.push(`<li class="${gap > 1 ? 'warn' : 'ok'}" title="The reports are calculated as at this date. Change it in Edit workbook, or use Status date to today.">Status date <b>${fmtDate(n)}</b>${gap === 0 ? ' · today' : gap > 0 ? ' · ' + gap + (gap === 1 ? ' day' : ' days') + ' behind today' : ''}</li>`); }
    if (S.wb) {
      if (spOn()) out.unshift(SP.editing ? '<li class="ok" title="You hold the edit lock in SharePoint"><b>You are editing</b> · others view only</li>'
        : SP.level === 'checkout' ? `<li class="bad" title="The workbook is checked out in SharePoint">Being edited by <b>${esc(SP.lockBy)}</b>${SP.lockSince ? ' since ' + hhmm(SP.lockSince) : ''}</li>`
          : '<li title="Press Start editing to change the workbook">View only</li>');
      out.push(`<li title="When the workbook file was last saved">Workbook saved <b>${new Date(S.mtime).toLocaleDateString([], { day: 'numeric', month: 'short' })} ${hhmm(S.mtime)}</b>${spOn() && SP.modBy ? ' by ' + esc(SP.modBy) : ''}</li>`);
      out.push(`<li class="${spOn() && SP.offline ? 'bad' : ''}" title="When this page last ${spOn() ? 'checked SharePoint' : 'read the workbook'}">${spOn() ? (SP.offline ? 'SharePoint not reached since' : 'Checked') : 'Read'} <b>${hhmm(S.readAt)}</b></li>`);
      if (S.ops.length) out.push(`<li class="warn"><b>${S.dirty.size}</b> unsaved ${S.dirty.size === 1 ? 'edit' : 'edits'}</li>`);
      if (S.diskChanged) out.push('<li class="bad" title="Someone saved the workbook after you opened it. Your edits are applied on top when you save.">Workbook changed in the folder</li>');
      if (S.check && S.check.skip.size) out.push(`<li class="warn" title="These calculated cells are left for Excel to refresh">${S.check.skip.size} cells wait for Excel</li>`);
    }
    $('#pm-chips').innerHTML = out.join('');
    $('#pm-save').disabled = !S.ops.length || S.busy || !canEdit(); $('#pm-discard').disabled = !S.ops.length; $('#pm-refresh').disabled = !S.wb || S.busy;
    $('#pm-snapshot').disabled = !S.wb; $('#pm-snapshot').hidden = spOn(); $('#pm-download').disabled = !S.wb;
    const eb = $('#pm-editbtn'); eb.hidden = !spOn() || !S.wb; eb.textContent = SP.editing ? 'Finish editing' : 'Start editing'; eb.disabled = S.busy; eb.classList.toggle('pm-primary', !SP.editing);
    document.body.classList.toggle('pm-view', spOn() && !SP.editing);
    $('#pm-file').textContent = S.wb ? S.fileName + (spOn() ? '  ·  live from SharePoint, ' + SP.folderName : S.dir ? '  ·  folder ' + S.dir.name : S.mode === 'upload' ? '  ·  opened as a copy, Save downloads the file' : '') : 'No workbook open';
    document.title = (S.ops.length ? '● ' : '') + 'Project Management Control Tower';
  }

  /* ---------- versions store: the History folder, or the browser when there is no folder ---------- */
  const Hist = {
    async put(name, u8) { if (spOn()) { await PMSP.putAt(SP.drive, SP.folder, 'History/' + name, u8); SP.histNames.push(name); return; } if (S.hist) { const h = await S.hist.getFileHandle(name, { create: true }); const w = await h.createWritable(); await w.write(u8); await w.close(); } else { await idbPut('v', name, { u8, at: Date.now() }); const keys = (await idbKeys('v')).filter(k => /_backup_/.test(k)).sort(); while (keys.length > 12) await idbDel('v', keys.shift()); } },
    async list() {
      const out = [];
      if (spOn()) return SP.histNames.map(name => ({ name, at: 0, size: 0 }));
      if (S.hist) { for await (const [name, h] of S.hist.entries()) if (h.kind === 'file' && /\.xlsx$/i.test(name) && !name.startsWith('~$')) { const f = await h.getFile(); out.push({ name, at: f.lastModified, size: f.size }); } }
      else for (const k of await idbKeys('v')) { const v = await idbGet('v', k); if (v && v.u8) out.push({ name: k, at: v.at, size: v.u8.length }); }
      return out.sort((a, b) => b.at - a.at);
    },
    async get(name) { if (S.hist) return new Uint8Array(await (await (await S.hist.getFileHandle(name)).getFile()).arrayBuffer()); const v = await idbGet('v', name); return v ? v.u8 : null; },
    async text(name) { try { if (spOn()) { const m = await PMSP.metaAt(SP.drive, SP.folder, 'History/' + name); return m ? await PMSP.text(m) : ''; } if (S.hist) return await (await (await S.hist.getFileHandle(name)).getFile()).text(); const v = await idbGet('v', name); return v ? v.text || '' : ''; } catch (e) { return ''; } },
    async putText(name, text) { if (spOn()) { await PMSP.putAt(SP.drive, SP.folder, 'History/' + name, text, 'text/plain'); return; } if (S.hist) { const h = await S.hist.getFileHandle(name, { create: true }); const w = await h.createWritable(); await w.write(text); await w.close(); } else await idbPut('v', name, { text, at: Date.now() }); }
  };
  const base = () => S.fileName.replace(/\.xlsx$/i, '');
  const who = () => ($('#pm-who').value.trim() || 'someone').replace(/[^\w .-]/g, '').replace(/\s+/g, '_');
  const LOG = 'PM_App_Change_Log.csv';

  /* ---------- opening ---------- */
  async function openDir() {
    if (!window.showDirectoryPicker) return msg('This browser cannot open a folder. Use Chrome or Edge, or open a single workbook file.', 'err');
    let dir; try { dir = await showDirectoryPicker({ id: 'pm-control-tower', mode: 'readwrite' }); } catch (e) { return; }
    await idbPut('h', 'dir', dir); await useDir(dir);
  }
  async function useDir(dir, wanted) {
    const files = [], subs = {};
    for await (const [name, h] of dir.entries()) { if (h.kind === 'file' && /\.xlsx$/i.test(name) && !/^(~\$|\.)/.test(name)) files.push(h); else if (h.kind === 'directory') subs[name.toLowerCase()] = h; }
    if (!files.length) return msg('No Excel workbook was found in the folder <b>' + esc(dir.name) + '</b>. Choose the Control Tower Dash Website folder.', 'err', true);
    let pick = files.find(h => h.name === (wanted || localStorage.getItem('pm-wb:' + dir.name)));
    if (!pick && files.length === 1) pick = files[0];
    if (!pick) {
      const info = await Promise.all(files.map(async h => ({ h, f: await h.getFile() }))); info.sort((a, b) => b.f.lastModified - a.f.lastModified);
      msg('<b>Which workbook?</b> ' + info.map((x, i) => `<button class="pm-btn" data-wb="${i}">${esc(x.h.name)} · saved ${new Date(x.f.lastModified).toLocaleDateString([], { day: 'numeric', month: 'short' })} ${hhmm(x.f.lastModified)}</button>`).join(' '), '', true);
      $('#pm-msg').onclick = e => { const b = e.target.closest('[data-wb]'); if (!b) return; $('#pm-msg').onclick = null; msg(''); useDir(dir, info[+b.dataset.wb].h.name); };
      return;
    }
    localStorage.setItem('pm-wb:' + dir.name, pick.name);
    S.mode = 'dir'; S.dir = dir; S.fh = pick; S.html = null;
    try { S.hist = await dir.getDirectoryHandle('History', { create: true }); } catch (e) { S.hist = null; }
    await findMonitor(dir, subs);
    await loadFromHandle(true);
  }
  async function findMonitor(dir, subs) {
    const cand = [];
    const scan = async d => { for await (const [name, h] of d.entries()) if (h.kind === 'file' && /\.html?$/i.test(name)) cand.push(h); };
    try { if (subs.dashboard) await scan(subs.dashboard); await scan(dir); } catch (e) { /* no access */ }
    const h = cand.find(x => /monitor/i.test(x.name)) || cand[0];
    if (h) { S.htmlHandle = h; S.htmlName = h.name; S.html = await (await h.getFile()).text(); }
  }
  async function openFile() {
    if (window.showOpenFilePicker) {
      try { const [h] = await showOpenFilePicker({ id: 'pm-workbook', types: [{ description: 'Excel workbook', accept: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'] } }] }); S.mode = 'file'; S.dir = null; S.hist = null; S.fh = h; await loadFromHandle(true); return; }
      catch (e) { if (e && e.name === 'AbortError') return; }
    }
    $('#pm-file-in').value = ''; $('#pm-file-in').click();
  }
  async function loadFromHandle(first) {
    const f = await S.fh.getFile();
    if (S.htmlHandle) { try { S.html = await (await S.htmlHandle.getFile()).text(); } catch (e) { /* keep the copy already read */ } }
    await loadBytes(f.name, new Uint8Array(await f.arrayBuffer()), f.lastModified, first);
  }
  async function loadBytes(name, u8, mtime, first) {
    S.busy = true; chips();
    try {
      const wb = await PMX.open(u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength));
      S.check = PMC.verify(wb); S.skip = S.check.skip;
      S.wb = wb; S.bytes = u8; S.fileName = name; S.mtime = mtime || Date.now(); S.readAt = Date.now(); S.diskChanged = false;
      if (first) { S.ops = []; S.dirty = new Map(); S.added = {}; } else if (S.ops.length) { replay(S.wb, S.ops); PMC.recalc(S.wb, S.skip); }
      if (!S.sheet || !wb.byName[S.sheet]) S.sheet = (wb.sheets.find(s => /action log/i.test(s.name)) || wb.sheets[0]).name;
      if (first) await keepOriginal();
      $('#pm-welcome').hidden = true; diag(); sheetTabs(); grid(); chips();
      await reports(); await versions();
    } catch (e) { console.error(e); msg('<b>The workbook could not be opened.</b> ' + esc(e.message || e), 'err', true); }
    S.busy = false; chips();
  }
  async function keepOriginal() {
    try { const all = await Hist.list(); const pre = base() + '_ORIGINAL'; if (!all.some(v => v.name.startsWith(pre))) await Hist.put(pre + '_' + stamp() + '.xlsx', S.bytes); } catch (e) { console.warn('original copy not kept', e); }
  }
  function diag() {
    const c = S.check; if (!c) return;
    const ok = c.total - c.skip.size;
    $('#pm-diag').innerHTML = `<p><b>${ok}</b> of <b>${c.total}</b> formula cells are recalculated by this page and match Excel on the file as opened.` + (c.skip.size ? ` The other ${c.skip.size} keep the value Excel last calculated and refresh the next time the workbook is opened in Excel.` : '') + '</p>'
      + (c.unsupported.length ? '<p>Functions not covered: ' + esc(c.unsupported.join(', ')) + '</p>' : '')
      + (c.samples.length ? '<details><summary>Cells left for Excel</summary><ul>' + c.samples.map(s => '<li>' + esc(s.key) + '</li>').join('') + '</ul></details>' : '')
      + `<p>Monitor page: ${S.html ? '<b>' + esc(S.htmlName) + '</b>' : 'not found'}. Versions are kept in ${spOn() ? 'the <b>SharePoint version history</b> of the workbook' : S.hist ? 'the <b>History</b> folder' : 'this browser only, because no folder is open'}.</p>`;
  }

  /* ---------- edits ---------- */
  // apply the recorded edits to a workbook. Rows added here may land on another row number when the file changed.
  function replay(wb, ops) {
    const map = {};
    for (const op of ops) {
      const sh = wb.byName[op.sheet]; if (!sh) continue;
      if (op.t === 'add') { const nr = wb.appendRow(sh, HEADER_ROW, 1); (map[op.sheet] = map[op.sheet] || {})[op.row] = nr; continue; }
      let ref = op.ref; const m = /^([A-Z]+)(\d+)$/.exec(ref); const mm = map[op.sheet]; if (mm && mm[m[2]] !== undefined) ref = m[1] + mm[m[2]];
      try { wb.set(sh, ref, op.val); } catch (e) { console.warn(e.message); }
    }
    for (const name of new Set(ops.map(o => o.sheet))) if (wb.byName[name]) wb.refilter(wb.byName[name]);
  }
  let recalcTimer = 0;
  function setCell(sheetName, ref, val) {
    if (!canEdit()) { viewOnly(); return false; } SP.touched = Date.now();
    const sh = S.wb.sheet(sheetName), key = sheetName + '!' + ref, old = S.wb.value(sh, ref);
    if ((old === null ? '' : old) === (val === null ? '' : val)) return false;
    if (!S.dirty.has(key)) S.dirty.set(key, { sheet: sheetName, ref, old });
    else if ((S.dirty.get(key).old === null ? '' : S.dirty.get(key).old) === (val === null ? '' : val) && !(S.added[sheetName] || []).includes(+ref.replace(/\D/g, ''))) S.dirty.delete(key);
    S.ops.push({ t: 'set', sheet: sheetName, ref, val }); S.wb.set(sh, ref, val);
    clearTimeout(recalcTimer); recalcTimer = setTimeout(() => { PMC.recalc(S.wb, S.skip); grid(true); chips(); S.reportsStale = true; }, 200);
    sheetTabs(); chips(); return true;
  }
  function addRow() {
    if (!canEdit()) return viewOnly(); SP.touched = Date.now();
    const sh = S.wb.sheet(S.sheet); if (!hdrRow(sh) || NO_ADD.test(sh.name)) return msg('Rows cannot be added to this sheet here. Add them in Excel.', 'err');
    const nr = S.wb.appendRow(sh, HEADER_ROW, 1); S.ops.push({ t: 'add', sheet: sh.name, row: nr }); (S.added[sh.name] = S.added[sh.name] || []).push(nr);
    S.dirty.set(sh.name + '!A' + nr, { sheet: sh.name, ref: 'A' + nr, old: null });
    PMC.recalc(S.wb, S.skip); sheetTabs(); grid(); chips();
    const td = document.querySelector(`#pm-gridwrap td[data-ref="A${nr}"]`); if (td) { td.scrollIntoView({ block: 'center' }); edit(td); }
  }
  async function discard() {
    if (!S.ops.length || !confirmBox('Discard all unsaved edits?')) return;
    await loadBytes(S.fileName, S.bytes, S.mtime, true); msg('Edits discarded.', 'ok');
  }
  const confirmBox = t => window.__pmNoConfirm ? true : window.confirm(t);
  function statusToday() {
    if (!canEdit()) return viewOnly();
    const sd = statusDateCell(); if (!sd) return msg('The status date cell was not found in the Project Plan sheet.', 'err');
    const t = todaySerial(); setCell('Project Plan', sd.ref, t);
    const lab = S.wb.value(sd.sh, sd.label); if (typeof lab === 'string' && /^status as at/i.test(lab) && !S.wb.formula(sd.sh, sd.label)) setCell('Project Plan', sd.label, 'Status as at ' + fmtDate(t));
    msg('Status date set to ' + fmtDate(t) + '. Press Save to keep it.', 'ok');
  }

  /* ---------- grid ---------- */
  const hdrRow = sh => { let n = 0; for (let c = 1; c <= Math.min(sh.maxCol, 30); c++) { const v = S.wb.value(sh, PMX.colS(c) + HEADER_ROW); if (typeof v === 'string' && v.trim()) n++; } return n >= 3 ? HEADER_ROW : 0; };
  function show(sh, ref) {
    const v = S.wb.value(sh, ref); if (v === null) return ['', ''];
    if (typeof v === 'number') { if (S.wb.isDate(sh, ref)) return [fmtDate(v), '']; if (S.wb.isPct(sh, ref)) return [Math.round(v * 1000) / 10 + '%', 'num']; return [String(+v.toFixed(4)), 'num']; }
    if (typeof v === 'boolean') return [v ? 'TRUE' : 'FALSE', '']; if (typeof v === 'object') return [v.err, ''];
    return [v, ''];
  }
  function sheetTabs() {
    if (!S.wb) return; const counts = {}; for (const d of S.dirty.values()) counts[d.sheet] = (counts[d.sheet] || 0) + 1;
    $('#pm-sheets').innerHTML = S.wb.sheets.filter(s => !s.hidden).map(s => `<button data-sheet="${esc(s.name)}" class="${s.name === S.sheet ? 'on' : ''}">${esc(s.name)}${counts[s.name] ? '<span class="n">' + counts[s.name] + '</span>' : ''}</button>`).join('');
  }
  function grid(keepScroll) {
    const wrap = $('#pm-gridwrap'); if (!S.wb) return; const sh = S.wb.sheet(S.sheet); const top = wrap.scrollTop, left = wrap.scrollLeft;
    const hr = hdrRow(sh); let cols = [];
    if (hr) { for (let c = 1; c <= sh.maxCol; c++) { const v = S.wb.value(sh, PMX.colS(c) + hr); if (v !== null && String(v).trim() !== '') cols.push(c); } }
    else for (let c = 1; c <= Math.min(sh.maxCol, 40); c++) cols.push(c);
    const find = $('#pm-find').value.trim().toLowerCase(), openOnly = $('#pm-openonly').checked;
    let statusCol = 0; if (hr) for (const c of cols) if (/^status$/i.test(String(S.wb.value(sh, PMX.colS(c) + hr)).trim())) statusCol = c;
    const added = S.added[sh.name] || []; const h = [];
    h.push('<table class="pm-grid"><thead><tr><th class="rn">#</th>' + cols.map(c => `<th>${hr ? esc(S.wb.value(sh, PMX.colS(c) + hr)) : PMX.colS(c)}</th>`).join('') + '</tr></thead><tbody>');
    for (let r = 1; r <= sh.maxRow; r++) {
      if (r === hr) continue; const cells = []; let any = false, text = '';
      for (const c of cols) {
        const ref = PMX.colS(c) + r, isF = !!S.wb.formula(sh, ref), [t, cls] = show(sh, ref); if (t !== '') any = true; text += ' ' + t;
        cells.push(`<td data-ref="${ref}" class="${isF ? 'f' : 'e'}${cls ? ' ' + cls : ''}${S.dirty.has(sh.name + '!' + ref) ? ' dirty' : ''}"${isF ? ' title="Calculated by the workbook"' : ''}>${esc(t)}</td>`);
      }
      if (!any && !added.includes(r)) continue;
      if (r > hr && hr) { if (find && !text.toLowerCase().includes(find)) continue; if (openOnly && statusCol && CLOSED.test(String(S.wb.value(sh, PMX.colS(statusCol) + r) || '').trim())) continue; }
      h.push(`<tr class="${r < hr ? 'pre' : ''}${added.includes(r) ? ' new' : ''}"><td class="rn">${r}</td>${cells.join('')}</tr>`);
    }
    h.push('</tbody></table>'); wrap.innerHTML = h.join(''); if (keepScroll) { wrap.scrollTop = top; wrap.scrollLeft = left; }
    $('#pm-addrow').disabled = !hr || NO_ADD.test(sh.name);
  }
  function edit(td) {
    closeEditor(false); if (!td.classList.contains('e')) return;
    if (!canEdit()) return viewOnly();
    const sh = S.wb.sheet(S.sheet), ref = td.dataset.ref, v = S.wb.value(sh, ref), box = $('#pm-editor'), r = td.getBoundingClientRect();
    const choices = S.wb.choices(sh, ref), isDate = S.wb.isDate(sh, ref) && (v === null || typeof v === 'number'); let el;
    if (choices) { el = document.createElement('select'); el.innerHTML = ['', ...choices].concat(v !== null && !choices.includes(String(v)) ? [String(v)] : []).map(c => `<option${String(v === null ? '' : v) === c ? ' selected' : ''}>${esc(c)}</option>`).join(''); }
    else if (isDate) { el = document.createElement('input'); el.type = 'date'; el.value = v === null ? '' : isoOf(v); }
    else if (typeof v === 'number') { el = document.createElement('input'); el.type = 'text'; el.inputMode = 'decimal'; el.value = S.wb.isPct(sh, ref) ? Math.round(v * 1000) / 10 + '%' : String(v); }
    else { el = document.createElement('textarea'); el.value = v === null ? '' : String(v); }
    box.innerHTML = ''; box.appendChild(el); box.hidden = false;
    box.style.left = Math.max(4, Math.min(r.left, innerWidth - 340)) + 'px'; box.style.top = Math.max(4, Math.min(r.top, innerHeight - 140)) + 'px'; box.style.minWidth = Math.max(180, r.width) + 'px';
    box._commit = () => {
      let val = el.value;
      if (isDate) val = val ? serialOfIso(val) : null;
      else if (typeof v === 'number' && !choices) { const t = val.trim(); if (t === '') val = null; else if (/^-?[\d.]+%$/.test(t)) val = Number(t.slice(0, -1)) / 100; else if (!isNaN(Number(t))) val = Number(t); else val = t; }
      else if (val === '') val = null;
      else if (!choices && v === null && /^-?\d+(\.\d+)?$/.test(val.trim()) && !/^0\d/.test(val.trim())) val = Number(val);
      setCell(sh.name, ref, val); const [t, cls] = show(sh, ref); td.textContent = t; td.className = 'e' + (cls ? ' ' + cls : '') + (S.dirty.has(sh.name + '!' + ref) ? ' dirty' : '');
    };
    el.addEventListener('keydown', e => { if (e.key === 'Escape') { e.preventDefault(); closeEditor(false); } else if (e.key === 'Enter' && !(el.tagName === 'TEXTAREA' && (e.altKey || e.shiftKey))) { e.preventDefault(); closeEditor(true); } });
    el.addEventListener('blur', () => setTimeout(() => { if (!box.hidden && box.firstChild === el) closeEditor(true); }, 120));
    if (choices) el.addEventListener('change', () => closeEditor(true));
    el.focus(); if (el.select && el.type !== 'date') el.select();
  }
  function closeEditor(commit) { const box = $('#pm-editor'); if (box.hidden) return; const c = box._commit; box._commit = null; box.hidden = true; if (commit && c) c(); box.innerHTML = ''; }

  /* ---------- reports: the project monitor page, fed with this workbook ---------- */
  const frame = () => $('#pm-frame');
  const loadFrame = html => new Promise(ok => { const f = frame(); f.onload = () => ok(f.contentWindow); f.srcdoc = html; });
  async function reports() {
    if (!S.wb) return; S.reportsStale = false;
    if (!S.html) { frame().hidden = true; $('#pm-noreport').hidden = false; return; }
    $('#pm-noreport').hidden = true; const f = frame();
    try {
      let page = S.page; try { const on = f.contentDocument && f.contentDocument.querySelector('[data-page].on,[data-page].active,[data-page][aria-current="page"],[data-page][aria-selected="true"]'); if (on) page = on.dataset.page; } catch (e) { /* first load */ }
      const bytes = S.ops.length ? await S.wb.save() : S.bytes;
      f.style.visibility = 'hidden'; f.hidden = false;
      let w = await loadFrame(S.html), KX; try { KX = w.eval('KX'); } catch (e) { KX = null; }
      if (!KX || !KX.fromFile) throw new Error('The monitor page in the folder does not have the Excel reader this application uses. Ask for the current Kiewit_SR_Project_Monitor.html.');
      const snap = await KX.fromFile(new File([bytes], S.fileName, { lastModified: S.mtime })); KX.saveLive(snap);
      w = await loadFrame(S.html);
      const st = w.document.createElement('style'); st.textContent = '#k-refresh,#k-live,#k-refresh-file{display:none!important}'; w.document.head.appendChild(st);
      const asof = w.document.querySelector('#k-asof'); if (asof) asof.textContent += ' · workbook saved ' + hhmm(S.mtime) + (S.ops.length ? ' · includes unsaved edits' : '');
      if (page) { try { w.eval('showPage')(page); S.page = page; } catch (e) { /* page name changed */ } }
      f.style.visibility = '';
    } catch (e) { console.error(e); f.style.visibility = ''; f.hidden = true; $('#pm-noreport').hidden = false; msg('<b>The reports could not be drawn.</b> ' + esc(e.message || e) + ' The workbook can still be edited.', 'err', true); }
  }

  /* ---------- save, versions ---------- */
  async function writeHandle(h, u8) { const w = await h.createWritable(); await w.write(u8); await w.close(); }
  function download(name, u8) { const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([u8], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })); a.download = name; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000); }
  const csv = v => { const s = v === null || v === undefined ? '' : typeof v === 'object' ? v.err : String(v); return /[",\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; };
  async function save() {
    if (!S.ops.length || S.busy) return; closeEditor(true);
    for (const [name, rows] of Object.entries(S.added)) for (const r of rows) { const v = S.wb.value(S.wb.sheet(name), 'A' + r); if (v === null || v === '') return msg(`The new row ${r} in <b>${esc(name)}</b> needs a value in the first column before saving.`, 'err', true); }
    S.busy = true; spSeq++; chips(); msg('Saving…', '', true);
    try {
      let latest = S.bytes, mtime = S.mtime;
      if (spOn()) { if (!SP.editing) throw new Error('Press Start editing first.'); const m0 = await PMSP.meta(SP.drive, SP.item); if (m0.level !== 'checkout') { SP.editing = false; throw new Error('The edit lock was released in SharePoint. Press Start editing again, your edits are kept on this page.'); } latest = await PMSP.bytes(m0); mtime = m0.mod; }
      if (S.fh) { const f = await S.fh.getFile(); latest = new Uint8Array(await f.arrayBuffer()); mtime = f.lastModified; }
      const wb = await PMX.open(latest.buffer.slice(latest.byteOffset, latest.byteOffset + latest.byteLength)); const v = PMC.verify(wb);
      const conflicts = []; for (const d of S.dirty.values()) { const sh = wb.byName[d.sheet]; if (!sh) continue; const now = wb.value(sh, d.ref); if ((now === null ? '' : now) !== (d.old === null ? '' : d.old) && typeof now !== 'object') conflicts.push(d.sheet + '!' + d.ref); }
      const before = {}; for (const d of S.dirty.values()) before[d.sheet + '!' + d.ref] = d.old;
      replay(wb, S.ops); PMC.recalc(wb, v.skip);
      const out = await wb.save(); const chk = await PMX.open(out.buffer.slice(0)); if (chk.sheets.length !== wb.sheets.length) throw new Error('The file check after writing failed. Nothing was saved.');
      const st = stamp(), by = who();
      let stillEditing = true;
      if (spOn()) {
        // the previous version stays in the SharePoint version history, so no copy is written to History
        const n0 = S.dirty.size, sheets = [...new Set([...S.dirty.values()].map(d => d.sheet))];
        await PMSP.put(SP.drive, SP.item, out); SP.pending = true;
        await PMSP.checkin(SP.drive, SP.item, `Project Management app, ${$('#pm-who').value.trim() || 'someone'}: ${n0} ${n0 === 1 ? 'cell' : 'cells'} in ${sheets.slice(0, 6).join(', ')}`); SP.pending = false;
        try { await PMSP.checkout(SP.drive, SP.item); } catch (e) { stillEditing = false; }
      }
      else await Hist.put(base() + '_backup_' + st + '_before_save_by_' + by + '.xlsx', latest);
      if (spOn()) { /* written above */ }
      else if (S.fh) { let p = await S.fh.queryPermission({ mode: 'readwrite' }); if (p !== 'granted') p = await S.fh.requestPermission({ mode: 'readwrite' }); if (p !== 'granted') throw new Error('The browser was not allowed to write the file.'); await writeHandle(S.fh, out); }
      else download(S.fileName, out);
      // change log
      const lines = []; for (const d of S.dirty.values()) { const sh = S.wb.byName[d.sheet]; const m = /^([A-Z]+)(\d+)$/.exec(d.ref); const hdr = hdrRow(sh) ? S.wb.value(sh, m[1] + HEADER_ROW) : ''; const dt = x => typeof x === 'number' && S.wb.isDate(sh, d.ref) ? fmtDate(x) : x; lines.push([new Date().toISOString(), by, d.sheet, d.ref, S.wb.value(sh, 'A' + m[2]), hdr, dt(before[d.sheet + '!' + d.ref]), dt(S.wb.value(sh, d.ref))].map(csv).join(',')); }
      try { const old = await Hist.text(LOG); await Hist.putText(LOG, (old || 'Saved at,By,Sheet,Cell,Row,Column,Old value,New value\n') + lines.join('\n') + '\n'); } catch (e) { console.warn('change log not written', e); }
      const n = S.dirty.size; let newM = Date.now(); if (S.fh) newM = (await S.fh.getFile()).lastModified;
      if (spOn()) { SP.editing = stillEditing; SP.touched = Date.now(); try { const m2 = await PMSP.meta(SP.drive, SP.item); SP.cTag = m2.cTag; SP.modBy = m2.by; newM = m2.mod; await spLock(m2); } catch (e) { /* the next check picks it up */ } }
      await loadBytes(S.fileName, out, newM, true);
      if (spOn()) msg(`<b>Saved to SharePoint.</b> ${n} ${n === 1 ? 'cell' : 'cells'} written to ${esc(S.fileName)} as a new version. Everyone viewing sees it within 15 seconds.` + (stillEditing ? '' : ' The edit lock was released. Press Start editing to continue.'), 'ok');
      else msg(`<b>Saved.</b> ${n} ${n === 1 ? 'cell' : 'cells'} written to ${esc(S.fileName)}. The version before this save is in ${S.hist ? 'the History folder' : 'this browser'}.` + (conflicts.length ? ` Note: ${conflicts.length} of your cells had also been changed by someone else (${esc(conflicts.slice(0, 6).join(', '))}). Your values were kept.` : '') + (S.fh ? '' : ' The file was downloaded. Put it back in the project folder.'), 'ok', conflicts.length > 0);
      spSeq++;
    } catch (e) {
      console.error(e); S.busy = false; spSeq++; chips();
      const locked = /NoModificationAllowed|InvalidState|locked|in use|NotReadable/i.test((e.name || '') + (e.message || ''));
      msg('<b>Not saved.</b> ' + (spOn() ? spMsg(e) : locked ? 'The workbook is open in Excel or locked by OneDrive. Close it there and press Save again.' : esc(e.message || e)) + ' Your edits are still here.', 'err', true); return;
    }
    S.busy = false; chips();
  }
  async function versions() {
    const t = $('#pm-versions'); if (!S.wb) return;
    $('#pm-vernote').textContent = spOn() ? 'Every save from this application, and every save from Excel, is a version in the SharePoint version history of the workbook. Restore puts a version back as the current workbook. SharePoint keeps the newer versions too, so a restore can itself be undone.' : 'Every save first copies the workbook as it was into the History folder. The first time a workbook is opened here an ORIGINAL copy is kept. Restore puts a version back as the working workbook, after saving the current one as a version too.';
    try {
      if (spOn()) {
        const list = await PMSP.versions(SP.drive, SP.item);
        t.innerHTML = '<thead><tr><th>Version</th><th>Saved</th><th>By</th><th>Note</th><th>Size</th><th></th></tr></thead><tbody>' + (list.length ? list.slice(0, 100).map((v, i) => `<tr><td>${esc(v.id)}${i === 0 ? ' · current' : ''}</td><td>${new Date(v.at).toLocaleString()}</td><td>${esc(v.by)}</td><td>${esc(v.comment)}</td><td>${Math.round(v.size / 1024)} KB</td><td>${i === 0 ? '' : `<button class="pm-btn" data-vrestore="${esc(v.id)}">Restore</button>`}</td></tr>`).join('') : '<tr><td colspan="6" class="pm-muted">No versions yet.</td></tr>') + '</tbody>';
      } else {
      const list = await Hist.list(); t.innerHTML = '<thead><tr><th>Version</th><th>Kept</th><th>Size</th><th></th></tr></thead><tbody>' + (list.length ? list.slice(0, 60).map(v => `<tr><td>${esc(v.name)}</td><td>${new Date(v.at).toLocaleString()}</td><td>${Math.round(v.size / 1024)} KB</td><td><button class="pm-btn" data-restore="${esc(v.name)}">Restore</button> <button class="pm-btn" data-get="${esc(v.name)}">Download</button></td></tr>`).join('') : '<tr><td colspan="4" class="pm-muted">No versions yet.</td></tr>') + '</tbody>';
      }
      const log = (await Hist.text(LOG)).trim().split('\n').slice(1).reverse().slice(0, 80);
      $('#pm-log').innerHTML = log.length && log[0] ? '<thead><tr><th>Saved at</th><th>By</th><th>Sheet</th><th>Cell</th><th>Row</th><th>Column</th><th>Old</th><th>New</th></tr></thead><tbody>' + log.map(l => '<tr>' + parseCsv(l).map((c, i) => `<td>${esc(i === 0 ? new Date(c).toLocaleString() : c.length > 60 ? c.slice(0, 60) + '…' : c)}</td>`).join('') + '</tr>').join('') + '</tbody>' : '<tbody><tr><td class="pm-muted">No changes yet.</td></tr></tbody>';
    } catch (e) { console.warn(e); }
  }
  const parseCsv = l => { const out = []; let cur = '', q = false; for (let i = 0; i < l.length; i++) { const c = l[i]; if (q) { if (c === '"') { if (l[i + 1] === '"') { cur += '"'; i++; } else q = false; } else cur += c; } else if (c === '"') q = true; else if (c === ',') { out.push(cur); cur = ''; } else cur += c; } out.push(cur); return out; };
  async function restore(name) {
    if (!confirmBox('Restore ' + name + ' as the working workbook? The current workbook is kept as a version first.')) return;
    S.busy = true; chips();
    try {
      const u8 = await Hist.get(name); if (!u8) throw new Error('Version not found.'); await PMX.open(u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength));
      let cur = S.bytes; if (S.fh) cur = new Uint8Array(await (await S.fh.getFile()).arrayBuffer());
      await Hist.put(base() + '_backup_' + stamp() + '_before_restore_by_' + who() + '.xlsx', cur);
      if (S.fh) await writeHandle(S.fh, u8); else download(S.fileName, u8);
      const m = S.fh ? (await S.fh.getFile()).lastModified : Date.now(); await loadBytes(S.fileName, u8, m, true);
      msg('<b>Restored</b> ' + esc(name) + '.', 'ok');
    } catch (e) { console.error(e); msg('<b>Not restored.</b> ' + esc(e.message || e), 'err', true); }
    S.busy = false; chips();
  }
  async function refresh(auto) {
    if (!S.wb || S.busy) return;
    if (spOn()) return spRefresh(auto);
    if (!S.fh) { if (!auto) msg('This workbook was opened as a copy. Open it again to read a newer file.', ''); return; }
    try {
      const f = await S.fh.getFile();
      if (auto && f.lastModified === S.mtime) return;
      if (S.ops.length && f.lastModified !== S.mtime) { S.diskChanged = true; chips(); if (auto) return; }
      await loadFromHandle(!S.ops.length); if (!auto) msg('Workbook read again at ' + hhmm(Date.now()) + '.', 'ok');
    } catch (e) { if (!auto) msg('The workbook could not be read. ' + esc(e.message || e), 'err'); }
  }

  /* ---------- SharePoint live mode: one editor at a time, everyone else views ---------- */
  const NOTE = 'PM_App_Editing.json', IDLE_MS = 10 * 60000;
  function viewOnly() { msg(SP.level === 'checkout' && !SP.editing ? `View only. <b>${esc(SP.lockBy)}</b> is editing the workbook.` : 'View only. Press <b>Start editing</b> to change the workbook.', ''); }
  function spMsg(e) {
    const st = e && e.status, t = ((e && e.code) || '') + ' ' + ((e && e.message) || '');
    if (st === 401 || /signedOut|interaction_required|login_required/i.test(t)) return 'Sign in with Microsoft again.';
    if (st === 403) return 'Your SharePoint permission on this folder does not allow that. You can view.';
    if (st === 423 || st === 409 || /locked|checked ?out/i.test(t)) return 'SharePoint has the workbook locked. It is open in Excel for someone, or checked out. It can be changed here once it is closed there.';
    if (st === 404) return 'The workbook or folder was not found in SharePoint. It may have been moved or renamed.';
    if (/popup|user_cancelled|monitor_window/i.test(t)) return 'The Microsoft sign in window was closed or blocked. Allow pop ups for this page and try again.';
    if (/AADSTS65001|consent|AADSTS90094|admin/i.test(t)) return 'Microsoft asks for approval of this application by the directory administrator. ' + esc((e.message || '').slice(0, 160));
    return esc((e && e.message) || e);
  }
  async function readNote() { try { const m = await PMSP.metaAt(SP.drive, SP.folder, 'History/' + NOTE); if (!m) return null; const n = JSON.parse(await PMSP.text(m)); return n && n.by && n.item === SP.item ? n : null; } catch (e) { return null; } }
  async function writeNote(n) { try { await PMSP.putAt(SP.drive, SP.folder, 'History/' + NOTE, JSON.stringify(n || {}), 'application/json'); } catch (e) { /* the lock itself is held by SharePoint, the note only carries the name */ } }
  async function spLock(m) {
    const was = SP.level; SP.level = m.level; SP.modBy = m.by;
    if (m.level !== 'checkout') { SP.lockBy = ''; SP.lockSince = 0; if (SP.editing && !S.busy) { SP.editing = false; msg('The edit lock was released in SharePoint. Press <b>Start editing</b> to continue. Your unsaved edits are kept on this page.', 'err', true); } return; }
    if (SP.editing) return;
    if (m.lockBy) SP.lockBy = m.lockBy;
    if (was !== 'checkout' || !SP.lockBy) { const n = await readNote(); SP.lockBy = m.lockBy || (n && n.by) || 'someone'; SP.lockSince = n ? n.since : 0; SP.lockMail = n ? n.mail : ''; }
  }
  async function connectSP(interactive, wanted) {
    if (!PMSP.ready()) { if (interactive) showSetup(); return; }
    if (S.ops.length && !confirmBox('Discard the unsaved edits and open the workbook from SharePoint?')) return;
    S.busy = true; chips();
    try {
      if (!(await PMSP.signedIn())) {
        if (!interactive) { S.busy = false; chips(); msg('This page is set up for the live SharePoint workbook. <button class="pm-btn pm-primary" id="pm-signin">Sign in with Microsoft</button>', '', true); $('#pm-signin').onclick = () => connectSP(true); return; }
        await PMSP.signIn();
      }
      msg('Reading the folder in SharePoint…', '', true);
      SP.me = await PMSP.me(); if (SP.me.name) { $('#pm-who').value = SP.me.name; $('#pm-who').readOnly = true; }
      const conf = PMSP.conf(); let f = await PMSP.resolve(conf.link); wanted = wanted || conf.workbook;
      if (!f.isFolder) { wanted = wanted || f.name; f = await PMSP.meta(f.driveId, f.parentId); }
      const kids = await PMSP.list(f.driveId, f.id), files = kids.filter(k => !k.isFolder && /\.xlsx$/i.test(k.name) && !/^(~\$|\.)/.test(k.name));
      if (!files.length) throw new Error('No Excel workbook was found in the SharePoint folder ' + f.name + '.');
      let pick = files.find(k => k.name === (wanted || localStorage.getItem('pm-wb:sp:' + f.id)));
      if (!pick && files.length === 1) pick = files[0];
      if (!pick) {
        files.sort((a, b) => b.mod - a.mod); S.busy = false; chips();
        msg('<b>Which workbook?</b> ' + files.map((x, i) => `<button class="pm-btn" data-wb="${i}">${esc(x.name)} · saved ${new Date(x.mod).toLocaleDateString([], { day: 'numeric', month: 'short' })} ${hhmm(x.mod)}</button>`).join(' '), '', true);
        $('#pm-msg').onclick = e => { const b = e.target.closest('[data-wb]'); if (!b) return; $('#pm-msg').onclick = null; msg(''); connectSP(true, files[+b.dataset.wb].name); };
        return;
      }
      try { localStorage.setItem('pm-wb:sp:' + f.id, pick.name); } catch (e) { /* ignore */ }
      S.mode = 'sp'; S.dir = null; S.fh = null; S.hist = null; S.htmlHandle = null; S.html = null;
      Object.assign(SP, { drive: f.driveId, folder: f.id, folderName: f.name, item: pick.id, editing: false, level: 'published', lockBy: '', lockSince: 0, offline: false, pending: false });
      const hist = kids.find(k => k.isFolder && /^history$/i.test(k.name)), dash = kids.find(k => k.isFolder && /^dashboard$/i.test(k.name));
      SP.histNames = hist ? (await PMSP.list(SP.drive, hist.id)).map(x => x.name) : [];
      let cand = kids.filter(k => !k.isFolder && /\.html?$/i.test(k.name));
      if (dash) cand = (await PMSP.list(SP.drive, dash.id)).filter(k => !k.isFolder && /\.html?$/i.test(k.name)).concat(cand);
      const mon = cand.find(x => /monitor/i.test(x.name)) || cand[0]; SP.monitor = mon || null;
      if (mon) { S.html = await PMSP.text(mon); S.htmlName = mon.name; }
      msg(''); await spLoad(true);
    } catch (e) { console.error(e); S.busy = false; chips(); msg('<b>SharePoint could not be opened.</b> ' + spMsg(e), 'err', true); }
  }
  async function spLoad(first, m) {
    m = m || await PMSP.meta(SP.drive, SP.item); const u8 = await PMSP.bytes(m);
    SP.cTag = m.cTag; SP.offline = false; await spLock(m);
    await loadBytes(m.name, u8, m.mod, first);
  }
  // every action bumps the counter, so an answer that SharePoint gave before the action is not applied after it
  let spSeq = 0, spPolling = false;
  async function spRefresh(auto) {
    if (spPolling || S.busy) return; spPolling = true; const seq = spSeq;
    try {
      const m = await PMSP.meta(SP.drive, SP.item), before = SP.level + '|' + SP.lockBy + '|' + SP.editing;
      if (seq !== spSeq || S.busy) return;
      await spLock(m); if (seq !== spSeq || S.busy) return;
      SP.offline = false; S.readAt = Date.now();
      if (m.cTag !== SP.cTag) {
        if (SP.editing || S.ops.length) { S.diskChanged = true; chips(); }
        else { if (!auto && SP.monitor) { try { S.html = await PMSP.text(await PMSP.meta(SP.drive, SP.monitor.id)); } catch (e) { /* keep the page already read */ } } await spLoad(true, m); if (!auto) msg('A newer workbook was read from SharePoint at ' + hhmm(Date.now()) + '.', 'ok'); return; }
      } else if (!auto) msg('Checked SharePoint at ' + hhmm(Date.now()) + '. The workbook on this page is the latest.', 'ok');
      if (before !== SP.level + '|' + SP.lockBy + '|' + SP.editing) grid(true);
      chips();
    } catch (e) { if (seq === spSeq) { SP.offline = true; chips(); if (!auto) msg('<b>SharePoint was not reached.</b> ' + spMsg(e), 'err'); } }
    finally { spPolling = false; }
  }
  const sameMail = (a, b) => !!a && !!b && a.trim().toLowerCase() === b.trim().toLowerCase();
  async function startEditing() {
    if (!spOn() || SP.editing || S.busy) return;
    S.busy = true; spSeq++; chips(); msg('Asking SharePoint for the edit lock…', '', true);
    try {
      let resumed = false;
      try { await PMSP.checkout(SP.drive, SP.item); }
      catch (e) {
        if (e.status === 401 || e.status === 403 || !e.status) throw e;
        const m = await PMSP.meta(SP.drive, SP.item);
        if (m.level !== 'checkout') throw e;
        const n = await readNote(), who2 = m.lockBy || (n && n.by) || 'someone';
        const mine = !!SP.me && ((!!m.lockBy && m.lockBy === SP.me.name) || (!!n && sameMail(n.mail, SP.me.mail)));
        if (!mine) { SP.level = 'checkout'; SP.lockBy = who2; SP.lockSince = n ? n.since : 0; S.busy = false; chips(); msg(`<b>${esc(who2)}</b> is editing the workbook${n ? ' since ' + hhmm(n.since) : ''}. You can view it. Editing opens when they press Finish editing.`, 'err', true); return; }
        resumed = true;
      }
      SP.editing = true; SP.touched = Date.now();
      if (!resumed) writeNote({ by: SP.me ? SP.me.name : 'someone', mail: SP.me ? SP.me.mail : '', since: Date.now(), item: SP.item });
      await spLoad(!S.ops.length);   // edits typed before the lock was lost are applied again on the latest workbook
      msg(resumed ? 'You already held the edit lock from an earlier session. Editing continues here.' : '<b>You are editing.</b> Everyone else sees the workbook as view only until you press Finish editing.', 'ok');
    } catch (e) { console.error(e); SP.editing = false; msg('<b>Editing could not start.</b> ' + spMsg(e), 'err', true); }
    S.busy = false; spSeq++; chips(); grid(true);
  }
  async function finishEditing(auto) {
    if (!spOn() || !SP.editing || S.busy) return;
    if (S.ops.length && (auto || !confirmBox('You have unsaved edits. Finish editing without saving them?'))) return;
    closeEditor(false); S.busy = true; spSeq++; chips();
    try {
      if (SP.pending) { await PMSP.checkin(SP.drive, SP.item, 'Project Management app, saved on finish'); SP.pending = false; }
      else { try { await PMSP.discard(SP.drive, SP.item); } catch (e) { const m = await PMSP.meta(SP.drive, SP.item); if (m.level === 'checkout') throw e; } }
      SP.editing = false; await writeNote(null);
      await spLoad(true);
      msg(auto ? 'Editing was released after 10 minutes without changes, so that others can edit.' : 'Editing finished. The workbook is free for the next editor.', 'ok', !!auto);
    } catch (e) { console.error(e); msg('<b>The edit lock could not be released.</b> ' + spMsg(e), 'err', true); }
    S.busy = false; spSeq++; chips(); grid(true);
  }
  async function spRestore(vid) {
    if (SP.editing) return msg('Press Finish editing before restoring a version.', 'err');
    if (!confirmBox('Restore version ' + vid + ' as the current workbook? SharePoint keeps the present version in the history.')) return;
    S.busy = true; spSeq++; chips();
    try {
      await PMSP.restoreVersion(SP.drive, SP.item, vid);
      try { const old = await Hist.text(LOG); await Hist.putText(LOG, (old || 'Saved at,By,Sheet,Cell,Row,Column,Old value,New value\n') + [new Date().toISOString(), who(), '(whole workbook)', '', '', 'Restore', '', 'version ' + vid].map(csv).join(',') + '\n'); } catch (e) { /* log is best effort */ }
      await spLoad(true); msg('<b>Restored</b> version ' + esc(vid) + '.', 'ok');
    } catch (e) { console.error(e); msg('<b>Not restored.</b> ' + spMsg(e), 'err', true); }
    S.busy = false; spSeq++; chips();
  }
  function showSetup() {
    const d = $('#pm-spdlg'), c = PMSP.conf() || {};
    $('#pm-sp-client').value = c.client || ''; $('#pm-sp-tenant').value = c.tenant || ''; $('#pm-sp-link').value = c.link || ''; $('#pm-sp-err').textContent = '';
    $('#pm-sp-copy').disabled = !PMSP.ready(); d.hidden = false;
  }
  function spInit() {
    const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
    $('#pm-sp').addEventListener('click', () => PMSP.ready() ? connectSP(true) : showSetup());
    $('#pm-sp2').addEventListener('click', () => PMSP.ready() ? connectSP(true) : showSetup());
    $('#pm-sp-setup').addEventListener('click', showSetup);
    $('#pm-sp-cancel').addEventListener('click', () => { $('#pm-spdlg').hidden = true; });
    $('#pm-sp-save').addEventListener('click', () => {
      const client = $('#pm-sp-client').value.trim(), tenant = $('#pm-sp-tenant').value.trim(), link = $('#pm-sp-link').value.trim().split('?')[0];
      if (!GUID.test(client)) return void ($('#pm-sp-err').textContent = 'The application (client) ID is a code of the form 00000000-0000-0000-0000-000000000000.');
      if (!GUID.test(tenant) && !/^[\w.-]+\.[a-z]{2,}$/i.test(tenant)) return void ($('#pm-sp-err').textContent = 'Give the directory (tenant) ID, or the domain of the organisation.');
      if (!/^https:\/\//i.test(link)) return void ($('#pm-sp-err').textContent = 'Paste the address of the SharePoint folder that holds the workbook.');
      PMSP.setConf({ client, tenant, link }); $('#pm-spdlg').hidden = true; connectSP(true);
    });
    $('#pm-sp-copy').addEventListener('click', async () => { try { await navigator.clipboard.writeText(PMSP.shareLink()); $('#pm-sp-err').textContent = 'Team link copied. Anyone who opens it gets the same SharePoint connection after signing in.'; } catch (e) { $('#pm-sp-err').textContent = PMSP.shareLink(); } });
    $('#pm-sp-out').addEventListener('click', async () => { await PMSP.signOut(); PMSP.setConf(null); location.reload(); });
    $('#pm-editbtn').addEventListener('click', () => SP.editing ? finishEditing(false) : startEditing());
    ['pointerdown', 'keydown'].forEach(ev => document.addEventListener(ev, () => { SP.touched = Date.now(); }, true));
    setInterval(() => { if (spOn() && SP.editing && !S.ops.length && !S.busy && Date.now() - SP.touched > IDLE_MS) finishEditing(true); }, 15000);
    window.addEventListener('pagehide', () => { if (spOn() && SP.editing && !SP.pending) PMSP.discardOnExit(SP.drive, SP.item); });
    const welcome = () => { $('#pm-sp-state').textContent = PMSP.ready() ? 'This browser is set up for the live SharePoint workbook.' : 'Needs the one time set up described under Help.'; };
    welcome();
    if (PMSP.ready()) connectSP(false);
  }

  /* ---------- wiring ---------- */
  function tab(name) {
    document.querySelectorAll('#pm-tabs button').forEach(b => b.classList.toggle('on', b.dataset.tab === name));
    document.querySelectorAll('.pm-tab').forEach(s => s.classList.toggle('on', s.id === 'tab-' + name));
    closeEditor(true);
    if (name === 'reports' && S.wb && S.reportsStale) reports();
    if (name === 'versions') versions();
  }
  function init() {
    tick(); setInterval(tick, 1000); setInterval(chips, 60000);
    $('#pm-who').value = localStorage.getItem('pm-who') || ''; $('#pm-who').addEventListener('change', e => localStorage.setItem('pm-who', e.target.value.trim()));
    $('#pm-tabs').addEventListener('click', e => { const b = e.target.closest('[data-tab]'); if (b) tab(b.dataset.tab); });
    $('#pm-open').addEventListener('click', openDir); $('#pm-open2').addEventListener('click', openDir); $('#pm-openfile').addEventListener('click', openFile);
    $('#pm-file-in').addEventListener('change', async e => { const f = e.target.files[0]; if (!f) return; S.mode = 'upload'; S.dir = null; S.hist = null; S.fh = null; await loadBytes(f.name, new Uint8Array(await f.arrayBuffer()), f.lastModified, true); });
    $('#pm-pickhtml').addEventListener('click', () => { $('#pm-html-in').value = ''; $('#pm-html-in').click(); });
    $('#pm-html-in').addEventListener('change', async e => { const f = e.target.files[0]; if (!f) return; S.html = await f.text(); S.htmlName = f.name; S.htmlHandle = null; diag(); reports(); });
    $('#pm-refresh').addEventListener('click', () => refresh(false)); $('#pm-save').addEventListener('click', save); $('#pm-discard').addEventListener('click', discard);
    $('#pm-addrow').addEventListener('click', addRow); $('#pm-today').addEventListener('click', () => S.wb && statusToday());
    $('#pm-find').addEventListener('input', () => grid()); $('#pm-openonly').addEventListener('change', () => grid());
    $('#pm-sheets').addEventListener('click', e => { const b = e.target.closest('[data-sheet]'); if (!b) return; closeEditor(true); S.sheet = b.dataset.sheet; $('#pm-find').value = ''; sheetTabs(); grid(); $('#pm-gridwrap').scrollTop = 0; });
    $('#pm-gridwrap').addEventListener('click', e => { const td = e.target.closest('td[data-ref]'); if (td) edit(td); });
    $('#pm-gridwrap').addEventListener('scroll', () => closeEditor(true));
    $('#pm-versions').addEventListener('click', async e => { const vr = e.target.closest('[data-vrestore]'); if (vr) return spRestore(vr.dataset.vrestore); const r = e.target.closest('[data-restore]'), g = e.target.closest('[data-get]'); if (r) restore(r.dataset.restore); else if (g) { const u8 = await Hist.get(g.dataset.get); if (u8) download(g.dataset.get, u8); } });
    $('#pm-snapshot').addEventListener('click', async () => { if (!S.wb) return; const n = base() + '_backup_' + stamp() + '_kept_by_' + who() + '.xlsx'; await Hist.put(n, S.bytes); await versions(); msg('Version kept: ' + esc(n), 'ok'); });
    $('#pm-download').addEventListener('click', async () => { if (S.wb) download(S.fileName, S.ops.length ? await S.wb.save() : S.bytes); });
    setInterval(() => { if ($('#pm-auto').checked && document.visibilityState === 'visible') refresh(true); }, 15000);
    document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible' && $('#pm-auto').checked) refresh(true); });
    window.addEventListener('beforeunload', e => { if (S.ops.length) { e.preventDefault(); e.returnValue = ''; } });
    document.addEventListener('keydown', e => { if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 's') { e.preventDefault(); save(); } });
    spInit();
    $('#pm-support').textContent = window.showDirectoryPicker ? '' : 'This browser cannot open a folder. Use Chrome or Edge for folder mode. A single workbook file can still be opened, edited and downloaded.';
    // offer the folder used last time (the browser asks for permission again)
    idbGet('h', 'dir').then(dir => { if (!dir || S.wb || PMSP.ready()) return; msg(`Last time you worked in the folder <b>${esc(dir.name)}</b>. <button class="pm-btn" id="pm-again">Open it again</button>`, '', true); const b = $('#pm-again'); if (b) b.onclick = async () => { try { let p = await dir.queryPermission({ mode: 'readwrite' }); if (p !== 'granted') p = await dir.requestPermission({ mode: 'readwrite' }); if (p === 'granted') { msg(''); await useDir(dir); } } catch (e) { msg('That folder could not be opened. Use Open folder.', 'err'); } }; });
  }
  window.PMAPP = { S, SP, connectSP, startEditing, finishEditing, spRefresh, loadBytes, setCell, save, refresh, reports, addRow, statusToday, tab, grid, setMonitor: (html, name) => { S.html = html; S.htmlName = name || 'monitor.html'; }, useDir };
  init();
})();
