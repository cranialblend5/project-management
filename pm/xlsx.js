/* PMX: reads and patches an .xlsx workbook in the browser.
   Only the cells that are edited are changed. Styles, formulas, filters and every other part of the file stay as they are. */
(function (root) {
  'use strict';
  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const td = new TextDecoder(), te = new TextEncoder();
  const pipe = async (u8, S, fmt) => new Uint8Array(await new Response(new Blob([u8]).stream().pipeThrough(new S(fmt))).arrayBuffer());
  const CRC_T = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  const crc32 = u8 => { let c = 0xFFFFFFFF; for (let i = 0; i < u8.length; i++) c = CRC_T[(c ^ u8[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };

  function unzip(u8) {
    const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    let e = u8.length - 22;
    while (e >= 0 && dv.getUint32(e, true) !== 0x06054b50) e--;
    if (e < 0) throw new Error('This is not an .xlsx file.');
    const n = dv.getUint16(e + 10, true); let p = dv.getUint32(e + 16, true); const ents = [];
    for (let i = 0; i < n; i++) {
      if (dv.getUint32(p, true) !== 0x02014b50) throw new Error('The .xlsx file is damaged.');
      const method = dv.getUint16(p + 10, true), crc = dv.getUint32(p + 16, true), csize = dv.getUint32(p + 20, true), usize = dv.getUint32(p + 24, true);
      const nl = dv.getUint16(p + 28, true), el = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true), off = dv.getUint32(p + 42, true);
      const nameBytes = u8.slice(p + 46, p + 46 + nl);
      const lnl = dv.getUint16(off + 26, true), lel = dv.getUint16(off + 28, true);
      ents.push({ name: td.decode(nameBytes), nameBytes, method, crc, csize, usize, data: u8.slice(off + 30 + lnl + lel, off + 30 + lnl + lel + csize) });
      p += 46 + nl + el + cl;
    }
    return ents;
  }
  async function entryText(ents, name) {
    const e = ents.find(x => x.name === name); if (!e) return null;
    return td.decode(e.method === 0 ? e.data : await pipe(e.data, DecompressionStream, 'deflate-raw'));
  }
  async function setEntry(ents, name, text) {
    const raw = typeof text === 'string' ? te.encode(text) : text;
    const data = await pipe(raw, CompressionStream, 'deflate-raw');
    let e = ents.find(x => x.name === name);
    if (!e) { e = { name, nameBytes: te.encode(name) }; ents.push(e); }
    e.method = 8; e.crc = crc32(raw); e.csize = data.length; e.usize = raw.length; e.data = data;
  }
  function zip(ents) {
    let size = 22; for (const e of ents) size += 76 + 2 * e.nameBytes.length + e.data.length;
    const out = new Uint8Array(size), dv = new DataView(out.buffer); let p = 0; const offs = [];
    for (const e of ents) {
      offs.push(p); dv.setUint32(p, 0x04034b50, true); dv.setUint16(p + 4, 20, true); dv.setUint16(p + 8, e.method, true); dv.setUint16(p + 12, 0x5D82, true);
      dv.setUint32(p + 14, e.crc, true); dv.setUint32(p + 18, e.csize, true); dv.setUint32(p + 22, e.usize, true); dv.setUint16(p + 26, e.nameBytes.length, true);
      out.set(e.nameBytes, p + 30); out.set(e.data, p + 30 + e.nameBytes.length); p += 30 + e.nameBytes.length + e.data.length;
    }
    const cd = p;
    ents.forEach((e, i) => {
      dv.setUint32(p, 0x02014b50, true); dv.setUint16(p + 4, 20, true); dv.setUint16(p + 6, 20, true); dv.setUint16(p + 10, e.method, true); dv.setUint16(p + 14, 0x5D82, true);
      dv.setUint32(p + 16, e.crc, true); dv.setUint32(p + 20, e.csize, true); dv.setUint32(p + 24, e.usize, true); dv.setUint16(p + 28, e.nameBytes.length, true);
      dv.setUint32(p + 42, offs[i], true); out.set(e.nameBytes, p + 46); p += 46 + e.nameBytes.length;
    });
    dv.setUint32(p, 0x06054b50, true); dv.setUint16(p + 8, ents.length, true); dv.setUint16(p + 10, ents.length, true); dv.setUint32(p + 12, p - cd, true); dv.setUint32(p + 16, cd, true);
    return out;
  }

  const colN = s => { let n = 0; for (let i = 0; i < s.length; i++) n = n * 26 + s.charCodeAt(i) - 64; return n; };
  const colS = n => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - 1 - m) / 26; } return s; };
  const splitRef = ref => { const m = /^\$?([A-Z]+)\$?(\d+)$/.exec(ref); return m ? [colN(m[1]), +m[2]] : null; };
  const unesc = s => s.replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');
  const DATE_FMT_IDS = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 30, 36, 45, 46, 47, 50, 57]);
  const isDateFmt = code => { const c = String(code).replace(/\[[^\]]*\]/g, '').replace(/"[^"]*"/g, '').replace(/\\./g, ''); return /[dmyh]/i.test(c) && !/^[#0.,%\s]*$/.test(c) && !/General/i.test(c); };

  // Shift the relative parts of every cell reference in a formula by dr rows and dc columns
  const REF_TOK = /"(?:[^"]|"")*"|'(?:[^']|'')*'!|(\$?)([A-Z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_(.])/g;
  function shiftFormula(f, dr, dc) {
    if (!dr && !dc) return f;
    return f.replace(REF_TOK, (m, a, col, b, row, off, str) => {
      if (col === undefined) return m;
      const prev = off > 0 ? str[off - 1] : '';
      if (/[A-Za-z0-9_.]/.test(prev)) return m;
      const c = a ? col : colS(colN(col) + dc), r = b ? row : String(+row + dr);
      return a + c + b + r;
    });
  }

  class Workbook {
    async load(buf) {
      this.ents = unzip(new Uint8Array(buf));
      const wbXml = await entryText(this.ents, 'xl/workbook.xml'), rels = await entryText(this.ents, 'xl/_rels/workbook.xml.rels');
      if (!wbXml || !rels) throw new Error('This is not an Excel workbook.');
      const relMap = {};
      for (const m of rels.matchAll(/<Relationship\b[^>]*>/g)) { const id = /Id="([^"]+)"/.exec(m[0]), t = /Target="([^"]+)"/.exec(m[0]); if (id && t) relMap[id[1]] = t[1]; }
      this.sheets = []; this.byName = {};
      for (const m of wbXml.matchAll(/<sheet\b[^>]*>/g)) {
        const name = unesc(/name="([^"]*)"/.exec(m[0])[1]), rid = /r:id="([^"]+)"/.exec(m[0])[1];
        const target = relMap[rid]; const path = target.startsWith('/') ? target.slice(1) : 'xl/' + target;
        this.sheets.push({ name, path, hidden: /state="(hidden|veryHidden)"/.test(m[0]) });
      }
      // shared strings
      this.sst = []; this.sstMap = new Map(); this.sstNew = [];
      this.sstXml = await entryText(this.ents, 'xl/sharedStrings.xml');
      if (this.sstXml) {
        const d = new DOMParser().parseFromString(this.sstXml, 'application/xml');
        for (const si of Array.from(d.documentElement.children)) {
          let s = '';
          for (const k of Array.from(si.children)) { if (k.localName === 't') s += k.textContent; else if (k.localName === 'r') for (const t of Array.from(k.getElementsByTagNameNS(NS, 't'))) s += t.textContent; }
          if (!this.sstMap.has(s)) this.sstMap.set(s, this.sst.length);
          this.sst.push(s);
        }
      }
      // styles: which cell formats are dates
      this.dateStyle = []; this.pctStyle = [];
      const st = await entryText(this.ents, 'xl/styles.xml');
      if (st) {
        const d = new DOMParser().parseFromString(st, 'application/xml'); const custom = {};
        for (const n of Array.from(d.getElementsByTagNameNS(NS, 'numFmt'))) custom[n.getAttribute('numFmtId')] = n.getAttribute('formatCode');
        const xfs = d.getElementsByTagNameNS(NS, 'cellXfs')[0];
        if (xfs) for (const xf of Array.from(xfs.children)) { const id = +xf.getAttribute('numFmtId') || 0; this.dateStyle.push(DATE_FMT_IDS.has(id) || (custom[id] !== undefined && isDateFmt(custom[id]))); this.pctStyle.push(id === 9 || id === 10 || (custom[id] !== undefined && /%/.test(custom[id]))); }
      }
      for (const sh of this.sheets) {
        const xml = await entryText(this.ents, sh.path);
        sh.doc = new DOMParser().parseFromString(xml, 'application/xml');
        if (sh.doc.getElementsByTagName('parsererror').length) throw new Error('Sheet "' + sh.name + '" could not be read.');
        sh.data = sh.doc.getElementsByTagNameNS(NS, 'sheetData')[0];
        sh.rows = new Map(); sh.cells = new Map(); sh.shared = {}; sh.maxRow = 0; sh.maxCol = 0; sh.dirty = false;
        for (const row of Array.from(sh.data.children)) {
          const r = +row.getAttribute('r'); sh.rows.set(r, row);
          for (const c of Array.from(row.children)) {
            const ref = c.getAttribute('r'); sh.cells.set(ref, c);
            const f = c.getElementsByTagNameNS(NS, 'f')[0]; const hasV = c.getElementsByTagNameNS(NS, 'v').length || c.getElementsByTagNameNS(NS, 'is').length;
            if (f && f.getAttribute('t') === 'shared' && f.textContent) sh.shared[f.getAttribute('si')] = { f: f.textContent, at: splitRef(ref) };
            if (f || hasV) { const p = splitRef(ref); if (r > sh.maxRow) sh.maxRow = r; if (p[0] > sh.maxCol) sh.maxCol = p[0]; }
          }
        }
        this.byName[sh.name] = sh;
      }
      return this;
    }
    sheet(name) { const s = this.byName[name]; if (!s) throw new Error('Sheet "' + name + '" is not in the workbook.'); return s; }
    /* formula text of a cell (shared formulas are expanded), or null */
    formula(sh, ref) {
      const c = sh.cells.get(ref); if (!c) return null;
      const f = c.getElementsByTagNameNS(NS, 'f')[0]; if (!f) return null;
      if (f.getAttribute('t') === 'shared' && !f.textContent) {
        const m = sh.shared[f.getAttribute('si')]; if (!m) return null;
        const p = splitRef(ref); return shiftFormula(m.f, p[1] - m.at[1], p[0] - m.at[0]);
      }
      return f.textContent;
    }
    /* value of a cell: number, string, boolean, {err} or null when empty */
    value(sh, ref) {
      const c = sh.cells.get(ref); if (!c) return null;
      const t = c.getAttribute('t');
      if (t === 'inlineStr') { const is = c.getElementsByTagNameNS(NS, 'is')[0]; return is ? is.textContent : ''; }
      const v = c.getElementsByTagNameNS(NS, 'v')[0]; if (!v) return null;
      const x = v.textContent;
      if (t === 's') { const i = +x; return i < this.sst.length ? this.sst[i] : this.sstNew[i - this.sst.length]; }
      if (t === 'str') return x;
      if (t === 'b') return x === '1';
      if (t === 'e') return { err: x };
      if (x === '') return null;
      const n = Number(x); return isNaN(n) ? x : n;
    }
    isDate(sh, ref) { const c = sh.cells.get(ref); if (!c) return false; return !!this.dateStyle[+c.getAttribute('s') || 0]; }
    isPct(sh, ref) { const c = sh.cells.get(ref); if (!c) return false; return !!this.pctStyle[+c.getAttribute('s') || 0]; }
    style(sh, ref) { const c = sh.cells.get(ref); return c ? +c.getAttribute('s') || 0 : 0; }
    _si(text) {
      if (this.sstMap.has(text)) return this.sstMap.get(text);
      const i = this.sst.length + this.sstNew.length; this.sstNew.push(text); this.sstMap.set(text, i); return i;
    }
    _cell(sh, ref, create) {
      let c = sh.cells.get(ref); if (c || !create) return c;
      const [cn, rn] = splitRef(ref); let row = sh.rows.get(rn);
      if (!row) {
        row = sh.doc.createElementNS(NS, 'row'); row.setAttribute('r', rn);
        const after = Array.from(sh.data.children).find(x => +x.getAttribute('r') > rn);
        sh.data.insertBefore(row, after || null); sh.rows.set(rn, row);
      }
      c = sh.doc.createElementNS(NS, 'c'); c.setAttribute('r', ref);
      const after = Array.from(row.children).find(x => splitRef(x.getAttribute('r'))[0] > cn);
      row.insertBefore(c, after || null); sh.cells.set(ref, c);
      if (rn > sh.maxRow) sh.maxRow = rn; if (cn > sh.maxCol) sh.maxCol = cn;
      return c;
    }
    _setV(sh, c, text) {
      let v = c.getElementsByTagNameNS(NS, 'v')[0];
      if (text === null) { if (v) c.removeChild(v); return; }
      if (!v) { v = sh.doc.createElementNS(NS, 'v'); c.appendChild(v); }
      v.textContent = text;
    }
    /* write an input value. Formula cells are not touched unless force is set (the formula is then removed). */
    set(sh, ref, val, force) {
      const c = this._cell(sh, ref, true);
      const f = c.getElementsByTagNameNS(NS, 'f')[0];
      if (f) { if (!force) throw new Error(sh.name + '!' + ref + ' holds a formula and cannot be typed over.'); c.removeChild(f); }
      for (const is of Array.from(c.getElementsByTagNameNS(NS, 'is'))) c.removeChild(is);
      if (val === null || val === undefined || val === '') { c.removeAttribute('t'); this._setV(sh, c, null); }
      else if (typeof val === 'number') { c.removeAttribute('t'); this._setV(sh, c, String(val)); }
      else if (typeof val === 'boolean') { c.setAttribute('t', 'b'); this._setV(sh, c, val ? '1' : '0'); }
      else { c.setAttribute('t', 's'); this._setV(sh, c, String(this._si(String(val)))); }
      sh.dirty = true;
    }
    /* write the calculated result of a formula cell, keeping the formula */
    setCached(sh, ref, val) {
      const c = sh.cells.get(ref); if (!c) return;
      if (val === null || val === undefined) { c.setAttribute('t', 'str'); this._setV(sh, c, ''); }
      else if (typeof val === 'number') { c.removeAttribute('t'); this._setV(sh, c, String(val)); }
      else if (typeof val === 'boolean') { c.setAttribute('t', 'b'); this._setV(sh, c, val ? '1' : '0'); }
      else if (typeof val === 'object' && val.err) { c.setAttribute('t', 'e'); this._setV(sh, c, val.err); }
      else { c.setAttribute('t', 'str'); this._setV(sh, c, String(val)); }
      sh.dirty = true;
    }
    /* every formula cell of the workbook: [{sh, ref, f}] */
    formulas() {
      const out = [];
      for (const sh of this.sheets) for (const [ref, c] of sh.cells) { if (c.getElementsByTagNameNS(NS, 'f').length) { const f = this.formula(sh, ref); if (f !== null) out.push({ sh, ref, f }); } }
      return out;
    }
    /* list choices for a cell from the sheet's data validation, or null */
    choices(sh, ref) {
      if (!sh.dv) {
        sh.dv = [];
        for (const d of Array.from(sh.doc.getElementsByTagNameNS(NS, 'dataValidation'))) {
          if (d.getAttribute('type') !== 'list') continue;
          const f1 = d.getElementsByTagNameNS(NS, 'formula1')[0]; if (!f1) continue;
          const t = f1.textContent.trim(); let list = null;
          if (t.startsWith('"')) list = t.slice(1, -1).split(',').map(s => s.trim());
          else list = { range: t };
          const areas = d.getAttribute('sqref').split(/\s+/).map(a => { const [x, y] = a.split(':'); const p = splitRef(x), q = splitRef(y || x); return [p[0], p[1], q[0], q[1]]; });
          sh.dv.push({ areas, list });
        }
      }
      const [c, r] = splitRef(ref);
      for (const d of sh.dv) if (d.areas.some(a => c >= a[0] && c <= a[2] && r >= a[1] && r <= a[3])) {
        if (Array.isArray(d.list)) return d.list;
        const m = /^(?:'?([^'!]+)'?!)?\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$/.exec(d.list.range); if (!m) return null;
        const src = m[1] ? this.byName[m[1]] : sh; if (!src) return null; const out = [];
        for (let rr = +m[3]; rr <= +m[5]; rr++) for (let cc = colN(m[2]); cc <= colN(m[4]); cc++) { const v = this.value(src, colS(cc) + rr); if (v !== null && v !== '') out.push(String(v)); }
        return out;
      }
      return null;
    }
    /* last row of the table that starts under the header row: the last row whose first column is filled */
    lastDataRow(sh, headerRow, idCol) {
      let last = headerRow;
      for (let r = headerRow + 1; r <= sh.maxRow; r++) { const v = this.value(sh, colS(idCol || 1) + r); if (v !== null && v !== '') last = r; }
      return last;
    }
    /* add a row under the last data row by copying its formats and formulas. Returns the new row number. */
    appendRow(sh, headerRow, idCol) {
      const last = this.lastDataRow(sh, headerRow, idCol); if (last === headerRow) throw new Error('This sheet has no row to copy the format from.');
      const nr = last + 1; const src = sh.rows.get(last);
      const old = sh.rows.get(nr); if (old) { for (const c of Array.from(old.children)) sh.cells.delete(c.getAttribute('r')); sh.data.removeChild(old); sh.rows.delete(nr); }
      const row = src.cloneNode(true); row.setAttribute('r', nr); row.removeAttribute('hidden');
      for (const c of Array.from(row.children)) {
        const oldRef = c.getAttribute('r'), ref = oldRef.replace(/\d+$/, nr); c.setAttribute('r', ref);
        const f = c.getElementsByTagNameNS(NS, 'f')[0];
        const orig = f ? this.formula(sh, oldRef) || '' : '', text = f ? shiftFormula(orig, 1, 0) : '';
        // a formula that does not refer to its own row (a fixed link, say) belongs to the row above and is not copied
        if (f && text !== orig) { for (const a of ['t', 'si', 'ref']) f.removeAttribute(a); f.textContent = text; }
        else { c.removeAttribute('t'); for (const k of Array.from(c.children)) c.removeChild(k); }
      }
      const after = Array.from(sh.data.children).find(x => +x.getAttribute('r') > nr);
      sh.data.insertBefore(row, after || null); sh.rows.set(nr, row);
      for (const c of Array.from(row.children)) sh.cells.set(c.getAttribute('r'), c);
      if (nr > sh.maxRow) sh.maxRow = nr;
      // stretch anything that ended on the old last row: filter, formats, validations, and formulas elsewhere that count this table
      const grow = s => s.replace(new RegExp('(\\$?[A-Z]+\\$?)' + last + '\\b', 'g'), '$1' + nr);
      const dim = sh.doc.getElementsByTagNameNS(NS, 'dimension')[0]; if (dim) { const m = /^([A-Z]+\d+):([A-Z]+)(\d+)$/.exec(dim.getAttribute('ref') || ''); if (m && +m[3] < nr) dim.setAttribute('ref', m[1] + ':' + m[2] + nr); }
      const af = sh.doc.getElementsByTagNameNS(NS, 'autoFilter')[0]; if (af) af.setAttribute('ref', grow(af.getAttribute('ref')));
      for (const tag of ['conditionalFormatting', 'dataValidation']) for (const e of Array.from(sh.doc.getElementsByTagNameNS(NS, tag))) e.setAttribute('sqref', grow(e.getAttribute('sqref')));
      sh.dv = null;
      const q = sh.name.replace(/'/g, "''"); const esc = q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      const reX = new RegExp("((?:'" + esc + "'|" + esc + ")!\\$?[A-Z]+\\$?\\d+:\\$?[A-Z]+\\$?)" + last + '\\b', 'g');
      for (const o of this.sheets) for (const [, c] of o.cells) {
        const f = c.getElementsByTagNameNS(NS, 'f')[0]; if (!f || !f.textContent) continue;
        const t = f.textContent.replace(reX, '$1' + nr); if (t !== f.textContent) { f.textContent = t; o.dirty = true; }
      }
      for (const o of this.sheets) for (const k of Object.keys(o.shared)) o.shared[k].f = o.shared[k].f.replace(reX, '$1' + nr);
      sh.dirty = true; return nr;
    }
    /* re-apply simple value filters so hidden rows match the edited values */
    refilter(sh) {
      const af = sh.doc.getElementsByTagNameNS(NS, 'autoFilter')[0]; if (!af) return;
      const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(af.getAttribute('ref') || ''); if (!m) return;
      const fcs = Array.from(af.getElementsByTagNameNS(NS, 'filterColumn')); if (!fcs.length) return;
      const rules = [];
      for (const fc of fcs) { const fl = fc.getElementsByTagNameNS(NS, 'filters')[0]; if (!fl || fc.children.length !== 1) return; rules.push({ col: colN(m[1]) + (+fc.getAttribute('colId')), vals: new Set(Array.from(fl.getElementsByTagNameNS(NS, 'filter')).map(f => f.getAttribute('val'))), blank: fl.getAttribute('blank') === '1' }); }
      for (let r = +m[2] + 1; r <= Math.max(+m[4], sh.maxRow); r++) {
        const row = sh.rows.get(r); if (!row) continue;
        const show = rules.every(u => { const v = this.value(sh, colS(u.col) + r); return v === null || v === '' ? u.blank : u.vals.has(String(v)); });
        if (show) row.removeAttribute('hidden'); else row.setAttribute('hidden', '1');
      }
      sh.dirty = true;
    }
    /* the workbook as bytes */
    async save() {
      const ser = new XMLSerializer(); const ents = this.ents.map(e => Object.assign({}, e));
      const head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
      for (const sh of this.sheets) {
        if (!sh.dirty) continue;
        let s = ser.serializeToString(sh.doc); if (!s.startsWith('<?xml')) s = head + s;
        await setEntry(ents, sh.path, s);
      }
      if (this.sstNew.length) {
        const escX = s => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
        let x = this.sstXml || (head + '<sst xmlns="' + NS + '" count="0" uniqueCount="0"></sst>');
        const add = this.sstNew.map(s => '<si><t xml:space="preserve">' + escX(s) + '</t></si>').join('');
        x = /<\/sst>\s*$/.test(x) ? x.replace(/<\/sst>\s*$/, add + '</sst>') : x.replace(/<sst([^>]*)\/>\s*$/, '<sst$1>' + add + '</sst>');
        const total = this.sst.length + this.sstNew.length;
        x = x.replace(/(<sst\b[^>]*?)\suniqueCount="\d+"/, '$1 uniqueCount="' + total + '"').replace(/(<sst\b[^>]*?)\scount="(\d+)"/, (m, a, n) => a + ' count="' + (+n + this.sstNew.length) + '"');
        await setEntry(ents, 'xl/sharedStrings.xml', x);
      }
      let wb = await entryText(ents, 'xl/workbook.xml');
      if (!/fullCalcOnLoad="1"/.test(wb)) {
        wb = /<calcPr\b/.test(wb) ? wb.replace(/<calcPr\b/, '<calcPr fullCalcOnLoad="1"') : wb.replace('</workbook>', '<calcPr fullCalcOnLoad="1"/></workbook>');
        await setEntry(ents, 'xl/workbook.xml', wb);
      }
      return zip(ents);
    }
  }

  root.PMX = { open: async buf => new Workbook().load(buf), colN, colS, splitRef, shiftFormula, unzip, entryText };
})(typeof window !== 'undefined' ? window : globalThis);
