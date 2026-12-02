/* PMC: recalculates the workbook formulas in the browser after an edit, so the reports and the saved file
   carry fresh results without opening Excel. Covers the functions this workbook uses. A cell the engine cannot
   reproduce on the untouched file is left exactly as Excel calculated it (see verify). */
(function (root) {
  'use strict';
  const X = root.PMX;
  const E = c => ({ err: c });
  const isErr = v => v !== null && typeof v === 'object' && 'err' in v;
  const isArr = v => v !== null && typeof v === 'object' && 'arr' in v;
  const DAY0 = Date.UTC(1899, 11, 30);

  /* ---------- tokenizer and parser ---------- */
  const T_RE = /\s+|("(?:[^"]|"")*")|(\d+\.?\d*(?:[eE][+-]?\d+)?|\.\d+(?:[eE][+-]?\d+)?)|(#N\/A|#VALUE!|#REF!|#DIV\/0!|#NUM!|#NAME\?|#NULL!)|((?:(?:'((?:[^']|'')+)'|([A-Za-z_][A-Za-z0-9_.]*))!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?(?![A-Za-z0-9_(]))|([A-Za-z_][A-Za-z0-9_.]*)|(<>|<=|>=|[<>=+\-*\/^&%(),])/y;
  function tokenize(f) {
    const out = []; T_RE.lastIndex = 0; let i = 0;
    while (i < f.length) {
      T_RE.lastIndex = i; const m = T_RE.exec(f);
      if (!m) throw new Error('Cannot read formula near: ' + f.slice(i, i + 20));
      i = T_RE.lastIndex;
      if (m[1] !== undefined) out.push(['str', m[1].slice(1, -1).replace(/""/g, '"')]);
      else if (m[2] !== undefined) out.push(['num', Number(m[2])]);
      else if (m[3] !== undefined) out.push(['err', m[3]]);
      else if (m[4] !== undefined) { const sheet = m[5] !== undefined ? m[5].replace(/''/g, "'") : m[6]; const c1 = X.colN(m[7]), r1 = +m[8]; out.push(['ref', sheet || null, c1, r1, m[9] ? X.colN(m[9]) : c1, m[10] ? +m[10] : r1, !!m[9]]); }
      else if (m[11] !== undefined) out.push(['name', m[11]]);
      else if (m[12] !== undefined) out.push(['op', m[12]]);
    }
    return out;
  }
  const PREC = { '=': 1, '<>': 1, '<': 1, '>': 1, '<=': 1, '>=': 1, '&': 2, '+': 3, '-': 3, '*': 4, '/': 4, '^': 5 };
  function parse(f) {
    const t = tokenize(f); let p = 0;
    const peek = () => t[p], isOp = o => t[p] && t[p][0] === 'op' && t[p][1] === o;
    function primary() {
      const k = t[p++]; if (!k) throw new Error('Formula ends too early');
      if (k[0] === 'num' || k[0] === 'str' || k[0] === 'err') return k;
      if (k[0] === 'ref') return k;
      if (k[0] === 'name') {
        if (isOp('(')) {
          p++; const args = [];
          if (isOp(')')) { p++; return ['fn', k[1].toUpperCase().replace(/^_XLFN\./, ''), args]; }
          for (;;) { if (isOp(',') || isOp(')')) args.push(['empty']); else args.push(expr(0)); if (isOp(',')) { p++; if (isOp(')')) args.push(['empty']); continue; } if (isOp(')')) { p++; break; } throw new Error('Missing ) in formula'); }
          return ['fn', k[1].toUpperCase().replace(/^_XLFN\./, ''), args];
        }
        const u = k[1].toUpperCase(); if (u === 'TRUE') return ['bool', true]; if (u === 'FALSE') return ['bool', false];
        throw new Error('Name not supported: ' + k[1]);
      }
      if (k[0] === 'op') {
        if (k[1] === '(') { const e = expr(0); if (!isOp(')')) throw new Error('Missing )'); p++; return e; }
        if (k[1] === '-' || k[1] === '+') return ['un', k[1], unary()];
      }
      throw new Error('Unexpected ' + k[1]);
    }
    function unary() { let e = primary(); while (isOp('%')) { p++; e = ['pct', e]; } return e; }
    function expr(min) {
      let left = unary();
      for (;;) {
        const k = peek(); if (!k || k[0] !== 'op' || !(k[1] in PREC) || PREC[k[1]] < min) break;
        p++; const right = expr(PREC[k[1]] + 1); left = ['bin', k[1], left, right];
      }
      return left;
    }
    const e = expr(0); if (p < t.length) throw new Error('Unexpected text in formula'); return e;
  }

  /* ---------- value helpers ---------- */
  const toNum = v => {
    if (typeof v === 'number') return v; if (v === null) return 0; if (typeof v === 'boolean') return v ? 1 : 0; if (isErr(v)) return v;
    if (typeof v === 'string') { const s = v.trim(); if (s !== '' && !isNaN(Number(s))) return Number(s); return E('#VALUE!'); }
    return E('#VALUE!');
  };
  const fmtNum = n => { if (!isFinite(n)) return String(n); const s = String(+n.toPrecision(15)); return s; };
  const toText = v => v === null ? '' : typeof v === 'number' ? fmtNum(v) : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : v;
  const toBool = v => { if (typeof v === 'boolean') return v; if (v === null) return false; if (typeof v === 'number') return v !== 0; if (isErr(v)) return v; const u = String(v).toUpperCase(); if (u === 'TRUE') return true; if (u === 'FALSE') return false; return E('#VALUE!'); };
  const rank = v => typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2;
  function cmp(a, b) {
    if (a === null && b === null) return 0;
    if (a === null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
    if (b === null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
    const ra = rank(a), rb = rank(b); if (ra !== rb) return ra < rb ? -1 : 1;
    if (ra === 1) { const x = a.toLowerCase(), y = b.toLowerCase(); return x < y ? -1 : x > y ? 1 : 0; }
    return a < b ? -1 : a > b ? 1 : 0;
  }
  const flat = v => isArr(v) ? [].concat(...v.arr) : [v];
  // element by element over arrays, scalars repeat
  function lift(fn, args) {
    const arrs = args.filter(isArr); if (!arrs.length) return fn(...args);
    const h = Math.max(...arrs.map(a => a.arr.length)), w = Math.max(...arrs.map(a => a.arr[0] ? a.arr[0].length : 0));
    const out = [];
    for (let i = 0; i < h; i++) { const row = []; for (let j = 0; j < w; j++) row.push(fn(...args.map(a => { if (!isArr(a)) return a; const r = a.arr.length === 1 ? a.arr[0] : a.arr[i]; if (!r) return E('#N/A'); const x = r.length === 1 ? r[0] : r[j]; return x === undefined ? E('#N/A') : x; }))); out.push(row); }
    return { arr: out };
  }
  const arith = (op, a, b) => {
    if (isErr(a)) return a; if (isErr(b)) return b;
    const x = toNum(a), y = toNum(b); if (isErr(x)) return x; if (isErr(y)) return y;
    switch (op) { case '+': return x + y; case '-': return x - y; case '*': return x * y; case '/': return y === 0 ? E('#DIV/0!') : x / y; case '^': return Math.pow(x, y); }
  };
  const compare = (op, a, b) => {
    if (isErr(a)) return a; if (isErr(b)) return b; const c = cmp(a, b);
    switch (op) { case '=': return c === 0; case '<>': return c !== 0; case '<': return c < 0; case '>': return c > 0; case '<=': return c <= 0; case '>=': return c >= 0; }
  };
  const wild = s => new RegExp('^' + s.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/~\*/g, '\u0001').replace(/~\?/g, '\u0002').replace(/\*/g, '[\\s\\S]*').replace(/\?/g, '[\\s\\S]').replace(/\u0001/g, '\\*').replace(/\u0002/g, '\\?') + '$', 'i');
  // criterion of COUNTIF and friends, as a test function
  function criterion(c) {
    if (isErr(c)) return () => false;
    if (c === null) return v => v === 0;
    if (typeof c === 'number') return v => typeof v === 'number' ? v === c : typeof v === 'string' && v.trim() !== '' && Number(v) === c;
    if (typeof c === 'boolean') return v => v === c;
    const m = /^(<>|<=|>=|=|<|>)?([\s\S]*)$/.exec(c); const op = m[1] || '=', arg = m[2];
    if (arg === '') { if (op === '=') return v => v === null || (m[1] ? false : v === ''); if (op === '<>') return v => v !== null; return () => false; }
    const u = arg.toUpperCase(); const n = arg.trim() !== '' && !isNaN(Number(arg)) ? Number(arg) : null;
    if (n !== null) {
      if (op === '=') return v => typeof v === 'number' ? v === n : typeof v === 'string' && v.trim() !== '' && Number(v) === n;
      if (op === '<>') return v => !(typeof v === 'number' ? v === n : typeof v === 'string' && v.trim() !== '' && Number(v) === n);
      return v => typeof v === 'number' && (op === '<' ? v < n : op === '>' ? v > n : op === '<=' ? v <= n : v >= n);
    }
    if (u === 'TRUE' || u === 'FALSE') { const b = u === 'TRUE'; if (op === '=') return v => v === b; if (op === '<>') return v => v !== b; }
    if (op === '=' || op === '<>') { const re = wild(arg); const eq = v => typeof v === 'string' && re.test(v); return op === '=' ? eq : v => !eq(v); }
    const lo = arg.toLowerCase();
    return v => typeof v === 'string' && (op === '<' ? v.toLowerCase() < lo : op === '>' ? v.toLowerCase() > lo : op === '<=' ? v.toLowerCase() <= lo : v.toLowerCase() >= lo);
  }
  const firstErr = list => list.find(isErr);
  function ifs(args, from) {
    // returns the row-major indexes that pass every (range, criterion) pair
    let keep = null;
    for (let i = from; i + 1 < args.length; i += 2) {
      const vals = flat(args[i]); const c = isArr(args[i + 1]) ? flat(args[i + 1])[0] : args[i + 1]; const test = criterion(c);
      if (keep === null) keep = vals.map(() => true);
      if (vals.length !== keep.length) return E('#VALUE!');
      for (let k = 0; k < vals.length; k++) if (keep[k] && !test(vals[k])) keep[k] = false;
    }
    return keep || [];
  }
  const nums = (args, strict) => {
    const out = [];
    for (const a of args) {
      if (isArr(a)) { for (const v of flat(a)) { if (isErr(v)) return v; if (typeof v === 'number') out.push(v); } }
      else { if (isErr(a)) return a; if (a === null) continue; if (typeof a === 'number') out.push(a); else { const n = toNum(a); if (isErr(n)) { if (strict) return n; } else out.push(n); } }
    }
    return out;
  };
  const MON = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  const DOW = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
  function textFmt(v, fmt) {
    if (isErr(v)) return v; if (typeof v === 'string') { const n = toNum(v); if (isErr(n)) return v; v = n; }
    const n = toNum(v); if (isErr(n)) return n;
    if (/[dmy]/i.test(fmt.replace(/"[^"]*"/g, ''))) {
      const d = new Date(DAY0 + Math.floor(n) * 86400000);
      return fmt.replace(/"([^"]*)"|dddd|ddd|dd|d|mmmm|mmm|mm|m|yyyy|yy/gi, (m, lit) => {
        if (lit !== undefined) return lit;
        switch (m.toLowerCase()) {
          case 'dddd': return DOW[d.getUTCDay()]; case 'ddd': return DOW[d.getUTCDay()].slice(0, 3); case 'dd': return String(d.getUTCDate()).padStart(2, '0'); case 'd': return String(d.getUTCDate());
          case 'mmmm': return MON[d.getUTCMonth()]; case 'mmm': return MON[d.getUTCMonth()].slice(0, 3); case 'mm': return String(d.getUTCMonth() + 1).padStart(2, '0'); case 'm': return String(d.getUTCMonth() + 1);
          case 'yyyy': return String(d.getUTCFullYear()); case 'yy': return String(d.getUTCFullYear()).slice(2);
        }
      });
    }
    const pct = /%/.test(fmt); const dec = (/\.(0+)/.exec(fmt) || [0, ''])[1].length; let x = pct ? n * 100 : n;
    let s = Math.abs(x).toFixed(dec); if (/,/.test(fmt)) s = s.replace(/\B(?=(\d{3})+(?!\d))/g, ','); return (x < 0 ? '-' : '') + s + (pct ? '%' : '');
  }

  /* ---------- functions ---------- */
  const FN = {
    SUM: a => { const n = nums(a, true); return isErr(n) ? n : n.reduce((s, x) => s + x, 0); },
    MAX: a => { const n = nums(a, true); return isErr(n) ? n : n.length ? Math.max(...n) : 0; },
    MIN: a => { const n = nums(a, true); return isErr(n) ? n : n.length ? Math.min(...n) : 0; },
    AVERAGE: a => { const n = nums(a, true); return isErr(n) ? n : n.length ? n.reduce((s, x) => s + x, 0) / n.length : E('#DIV/0!'); },
    COUNT: a => { let k = 0; for (const x of a) { if (isArr(x)) { for (const v of flat(x)) if (typeof v === 'number') k++; } else if (typeof x === 'number' || (typeof x === 'string' && x.trim() !== '' && !isNaN(Number(x))) || typeof x === 'boolean') k++; } return k; },
    COUNTA: a => { let k = 0; for (const x of a) for (const v of flat(x)) if (v !== null) k++; return k; },
    AND: a => { let any = false; for (const x of a) for (const v of flat(x)) { if (isErr(v)) return v; if (isArr(x) && (typeof v === 'string' || v === null)) continue; const b = toBool(v); if (isErr(b)) return b; any = true; if (!b) return false; } return any ? true : E('#VALUE!'); },
    OR: a => { let any = false, res = false; for (const x of a) for (const v of flat(x)) { if (isErr(v)) return v; if (isArr(x) && (typeof v === 'string' || v === null)) continue; const b = toBool(v); if (isErr(b)) return b; any = true; if (b) res = true; } return any ? res : E('#VALUE!'); },
    ISNUMBER: a => lift(v => typeof v === 'number', [a[0]]),
    SEARCH: a => lift((find, within, start) => {
      if (isErr(find)) return find; if (isErr(within)) return within; const f = toText(find), w = toText(within); const st = start === undefined || start === null ? 1 : toNum(start); if (isErr(st) || st < 1) return E('#VALUE!');
      let i; if (/[*?]/.test(f)) { const re = new RegExp(f.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '[\\s\\S]*').replace(/\?/g, '[\\s\\S]'), 'i'); const m = re.exec(w.slice(st - 1)); i = m ? m.index + st - 1 : -1; } else i = w.toLowerCase().indexOf(f.toLowerCase(), st - 1);
      return i < 0 ? E('#VALUE!') : i + 1;
    }, a),
    ROUND: a => lift((x, d) => { const n = toNum(x), k = toNum(d === undefined ? 0 : d); if (isErr(n)) return n; if (isErr(k)) return k; const m = Math.pow(10, Math.trunc(k)); return Math.sign(n) * Math.round(Math.abs(n) * m + 1e-9) / m; }, a),
    TEXT: a => lift((v, f) => textFmt(v, toText(f)), a),
    HYPERLINK: a => a.length > 1 && a[1] !== undefined ? a[1] : a[0],
    NETWORKDAYS: a => lift((s, e) => {
      let x = toNum(s), y = toNum(e); if (isErr(x)) return x; if (isErr(y)) return y; x = Math.floor(x); y = Math.floor(y); const sign = y < x ? -1 : 1; if (sign < 0) [x, y] = [y, x];
      const days = y - x + 1, weeks = Math.floor(days / 7); let n = weeks * 5; for (let d = x + weeks * 7; d <= y; d++) { const w = ((d % 7) + 7) % 7; if (w !== 0 && w !== 1) n++; }   // serial mod 7: 0 Saturday, 1 Sunday
      return sign * n;
    }, a.slice(0, 2)),
    COUNTIF: a => { const k = ifs(a, 0); return isErr(k) ? k : k.filter(Boolean).length; },
    COUNTIFS: a => { const k = ifs(a, 0); return isErr(k) ? k : k.filter(Boolean).length; },
    MAXIFS: a => { const k = ifs(a, 1); if (isErr(k)) return k; const v = flat(a[0]).filter((x, i) => k[i] && typeof x === 'number'); return v.length ? Math.max(...v) : 0; },
    MINIFS: a => { const k = ifs(a, 1); if (isErr(k)) return k; const v = flat(a[0]).filter((x, i) => k[i] && typeof x === 'number'); return v.length ? Math.min(...v) : 0; },
    SUMIFS: a => { const k = ifs(a, 1); if (isErr(k)) return k; return flat(a[0]).reduce((s, x, i) => s + (k[i] && typeof x === 'number' ? x : 0), 0); },
    SUMPRODUCT: a => {
      const lists = a.map(flat); const n = Math.max(...lists.map(l => l.length)); let s = 0;
      for (const l of lists) if (l.length !== n && l.length !== 1) return E('#VALUE!');
      for (let i = 0; i < n; i++) { let p = 1; for (const l of lists) { const v = l.length === 1 ? l[0] : l[i]; if (isErr(v)) return v; p *= typeof v === 'number' ? v : 0; } s += p; }
      return s;
    },
    INDEX: a => {
      const src = a[0]; if (isErr(src)) return src; const g = isArr(src) ? src.arr : [[src]];
      let r = a[1] === undefined || a[1] === null ? 0 : toNum(a[1]), c = a[2] === undefined || a[2] === null ? 0 : toNum(a[2]); if (isErr(r)) return r; if (isErr(c)) return c;
      if (a.length < 3 && g.length === 1 && g[0].length > 1) { c = r; r = 1; }
      if (r === 0 && g.length === 1) r = 1; if (c === 0 && g[0].length === 1) c = 1;
      if (r < 1 || c < 1 || r > g.length || c > g[0].length) return E('#REF!');
      return g[r - 1][c - 1];
    },
    MATCH: a => {
      const v = a[0]; if (isErr(v)) return v; const list = flat(a[1]); const type = a[2] === undefined || a[2] === null ? 1 : toNum(a[2]);
      if (type === 0) {
        if (typeof v === 'string' && /[*?]/.test(v)) { const re = wild(v); const i = list.findIndex(x => typeof x === 'string' && re.test(x)); return i < 0 ? E('#N/A') : i + 1; }
        const i = list.findIndex(x => x !== null && !isErr(x) && rank(x) === rank(v === null ? 0 : v) && cmp(x, v) === 0); return i < 0 ? E('#N/A') : i + 1;
      }
      let best = -1; for (let i = 0; i < list.length; i++) { const x = list[i]; if (x === null || isErr(x) || rank(x) !== rank(v)) continue; const c = cmp(x, v); if (type > 0 ? c <= 0 : c >= 0) best = i; else if (type > 0) break; }
      return best < 0 ? E('#N/A') : best + 1;
    }
  };

  /* ---------- evaluation ---------- */
  function ev(n, ctx) {
    switch (n[0]) {
      case 'num': case 'str': return n[1];
      case 'bool': return n[1];
      case 'err': return E(n[1]);
      case 'empty': return undefined;
      case 'ref': {
        const sheet = n[1] || ctx.sheet;
        if (!n[6]) return ctx.get(sheet, n[2], n[3]);
        const out = []; for (let r = n[3]; r <= n[5]; r++) { const row = []; for (let c = n[2]; c <= n[4]; c++) row.push(ctx.get(sheet, c, r)); out.push(row); }
        return { arr: out };
      }
      case 'un': { const v = ev(n[2], ctx); return lift(x => { if (isErr(x)) return x; const k = toNum(x); return isErr(k) ? k : n[1] === '-' ? -k : k; }, [v]); }
      case 'pct': { const v = ev(n[1], ctx); return lift(x => arith('/', x, 100), [v]); }
      case 'bin': {
        const a = ev(n[2], ctx), b = ev(n[3], ctx), op = n[1];
        if (op === '&') return lift((x, y) => isErr(x) ? x : isErr(y) ? y : toText(x) + toText(y), [a, b]);
        if (op in { '+': 1, '-': 1, '*': 1, '/': 1, '^': 1 }) return lift((x, y) => arith(op, x, y), [a, b]);
        return lift((x, y) => compare(op, x, y), [a, b]);
      }
      case 'fn': {
        const name = n[1], args = n[2];
        if (name === 'IF') {
          const c = ev(args[0], ctx);
          if (isArr(c)) { const t = args[1] ? ev(args[1], ctx) : true, f = args[2] ? ev(args[2], ctx) : false; return lift((x, y, z) => { const b = toBool(x); return isErr(b) ? b : b ? (y === undefined ? 0 : y) : (z === undefined ? 0 : z); }, [c, t, f]); }
          const b = toBool(c); if (isErr(b)) return b;
          if (b) { const v = args[1] ? ev(args[1], ctx) : true; return v === undefined ? 0 : v; }
          const v = args.length > 2 ? ev(args[2], ctx) : false; return v === undefined ? 0 : v;
        }
        if (name === 'IFERROR') {
          const v = ev(args[0], ctx);
          if (isArr(v)) { const alt = ev(args[1], ctx); return lift((x, y) => isErr(x) ? y : x, [v, alt]); }
          if (!isErr(v)) return v; const alt = args[1] ? ev(args[1], ctx) : ''; return alt === undefined ? '' : alt;
        }
        const fn = FN[name]; if (!fn) { ctx.unsupported.add(name); return E('#NAME?'); }
        return fn(args.map(a => ev(a, ctx)));
      }
    }
    throw new Error('Formula element not handled: ' + n[0]);
  }

  const same = (a, b) => {
    if (a === null || a === '') return b === null || b === '';
    if (b === null || b === '') return false;
    if (isErr(a) || isErr(b)) return isErr(a) && isErr(b) && a.err === b.err;
    if (typeof a === 'number' && typeof b === 'number') return Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a), Math.abs(b));
    return a === b;
  };

  const astCache = new Map();
  /* Calculates every formula. Returns Map 'Sheet!A1' -> {sh, ref, old, val}. Nothing is written. */
  function compute(wb) {
    const fmap = new Map(); for (const x of wb.formulas()) fmap.set(x.sh.name + '!' + x.ref, x);
    const memo = new Map(), busy = new Set(), unsupported = new Set(), failed = [];
    const vcache = new Map();
    const raw = (sh, ref) => { const k = sh.name + '!' + ref; if (vcache.has(k)) return vcache.get(k); const v = wb.value(sh, ref); vcache.set(k, v); return v; };
    const get = (sheetName, c, r) => {
      const sh = wb.byName[sheetName]; if (!sh) return E('#REF!');
      const ref = X.colS(c) + r, key = sheetName + '!' + ref; const fx = fmap.get(key);
      if (!fx) { const v = raw(sh, ref); return v === '' ? null : v; }
      return calc(key, fx);
    };
    function calc(key, fx) {
      if (memo.has(key)) return memo.get(key);
      if (busy.has(key)) return raw(fx.sh, fx.ref);
      busy.add(key); let v;
      try { let ast = astCache.get(fx.f); if (!ast) { ast = parse(fx.f); astCache.set(fx.f, ast); } v = ev(ast, { sheet: fx.sh.name, get, unsupported }); if (isArr(v)) v = v.arr[0][0]; if (v === undefined) v = 0; if (typeof v === 'number' && !isFinite(v)) v = E('#NUM!'); }
      catch (e) { failed.push(key + ': ' + e.message); v = { err: '#PARSE', fail: true }; }
      busy.delete(key); memo.set(key, v); return v;
    }
    const out = new Map();
    for (const [key, fx] of fmap) { const val = calc(key, fx); out.set(key, { sh: fx.sh, ref: fx.ref, f: fx.f, old: raw(fx.sh, fx.ref), val }); }
    return { cells: out, unsupported: [...unsupported], failed };
  }
  /* On an untouched workbook: the formula cells the engine does not reproduce. These are never overwritten. */
  function verify(wb) {
    const r = compute(wb); const skip = new Set(), samples = [];
    for (const [key, c] of r.cells) if ((c.val && c.val.fail) || !same(c.old, c.val)) { skip.add(key); if (samples.length < 25) samples.push({ key, f: c.f.slice(0, 160), excel: c.old, app: c.val }); }
    return { total: r.cells.size, skip, samples, unsupported: r.unsupported, failed: r.failed };
  }
  /* After edits: writes the fresh results into the workbook. Returns the list of cells whose result changed. */
  function recalc(wb, skip) {
    const r = compute(wb); const changed = [];
    for (const [key, c] of r.cells) {
      if (skip && skip.has(key)) continue; if (c.val && c.val.fail) continue;
      if (!same(c.old, c.val)) { wb.setCached(c.sh, c.ref, c.val === null ? '' : c.val); changed.push({ key, old: c.old, val: c.val }); }
      else if (c.old === null && wb.value(c.sh, c.ref) === null) wb.setCached(c.sh, c.ref, c.val === null ? '' : c.val);
    }
    return { changed, total: r.cells.size, failed: r.failed };
  }
  root.PMC = { compute, verify, recalc, parse, same, _FN: FN };
})(typeof window !== 'undefined' ? window : globalThis);
