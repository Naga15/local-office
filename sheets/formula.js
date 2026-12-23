/* Formulas: reading them, working them out, and moving their references when cells move.
   Formulas are stored the way Excel writes them (A1 references, commas), without the leading "=". */

const MAX_ROWS = 1048576, MAX_COLS = 16384;
const colName = c => { let s = ''; c++; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; };
const colIndex = s => { let n = 0; for (const ch of s.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64); return n - 1; };
const cellKey = (r, c) => r + ',' + c;
const refName = (r, c) => colName(c) + (r + 1);
const rangeName = (r1, c1, r2, c2) => r1 === r2 && c1 === c2 ? refName(r1, c1) : refName(r1, c1) + ':' + refName(r2, c2);
function parseA1(s) {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/.exec(String(s).trim());
  if (!m) return null;
  const r = +m[2] - 1, c = colIndex(m[1]);
  return r >= 0 && r < MAX_ROWS && c >= 0 && c < MAX_COLS ? { r, c } : null;
}
function parseRange(s) {
  const [a, b] = String(s).trim().split(':');
  const p = parseA1(a), q = b ? parseA1(b) : p;
  if (!p || !q) return null;
  return { r1: Math.min(p.r, q.r), c1: Math.min(p.c, q.c), r2: Math.max(p.r, q.r), c2: Math.max(p.c, q.c) };
}
const quoteSheet = n => /^[A-Za-z_][A-Za-z0-9_.]*$/.test(n) && !parseA1(n) && !/^(TRUE|FALSE)$/i.test(n) ? n : `'${n.replace(/'/g, "''")}'`;

/* ---------- errors ---------- */
class XErr { constructor(code) { this.code = code; } toString() { return this.code; } }
const ERR = {
  div0: new XErr('#DIV/0!'), value: new XErr('#VALUE!'), ref: new XErr('#REF!'), name: new XErr('#NAME?'),
  na: new XErr('#N/A'), num: new XErr('#NUM!'), nul: new XErr('#NULL!'), circ: new XErr('#CIRCULAR!'),
};
const ERR_BY_CODE = Object.fromEntries(Object.values(ERR).map(e => [e.code, e]));
const isErr = v => v instanceof XErr;

/* ---------- tokens ---------- */
// Token types: num, str, bool, err, ref, col (A:A part), row (1:1 part), func, name, op, paren, comma, colon, ws
const REF_RE = /^(?:((?:'(?:[^']|'')+')|(?:[A-Za-z_\u00C0-\uFFFF][\w.\u00C0-\uFFFF]*))!)?(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![\w(])/;
const COLREF_RE = /^(?:((?:'(?:[^']|'')+')|(?:[A-Za-z_\u00C0-\uFFFF][\w.\u00C0-\uFFFF]*))!)?(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![\w(])/;
const ROWREF_RE = /^(?:((?:'(?:[^']|'')+')|(?:[A-Za-z_\u00C0-\uFFFF][\w.\u00C0-\uFFFF]*))!)?(\$?)(\d{1,7}):(\$?)(\d{1,7})(?![\w(.])/;
const unquote = s => s == null ? null : s.startsWith("'") ? s.slice(1, -1).replace(/''/g, "'") : s;
function tokenize(src) {
  const t = [];
  let i = 0;
  while (i < src.length) {
    const ch = src[i], rest = src.slice(i);
    let m;
    if (/\s/.test(ch)) { const j = i; while (i < src.length && /\s/.test(src[i])) i++; t.push({ type: 'ws', text: src.slice(j, i) }); continue; }
    if (ch === '"') {
      let j = i + 1, s = '';
      while (j < src.length) { if (src[j] === '"') { if (src[j + 1] === '"') { s += '"'; j += 2; continue; } break; } s += src[j++]; }
      if (j >= src.length) throw ERR.value;
      t.push({ type: 'str', value: s, text: src.slice(i, j + 1) }); i = j + 1; continue;
    }
    if ((m = /^#(DIV\/0!|VALUE!|REF!|NAME\?|N\/A|NUM!|NULL!|CIRCULAR!)/i.exec(rest))) { t.push({ type: 'err', value: ERR_BY_CODE['#' + m[1].toUpperCase()] || ERR.value, text: m[0] }); i += m[0].length; continue; }
    if ((m = COLREF_RE.exec(rest))) { t.push({ type: 'cols', sheet: unquote(m[1]), a1: m[2], c1: colIndex(m[3]), a2: m[4], c2: colIndex(m[5]), text: m[0] }); i += m[0].length; continue; }
    if ((m = ROWREF_RE.exec(rest))) { t.push({ type: 'rows', sheet: unquote(m[1]), a1: m[2], r1: +m[3] - 1, a2: m[4], r2: +m[5] - 1, text: m[0] }); i += m[0].length; continue; }
    if ((m = REF_RE.exec(rest))) {
      const c = colIndex(m[3]), r = +m[5] - 1;
      if (r >= 0 && r < MAX_ROWS && c < MAX_COLS) { t.push({ type: 'ref', sheet: unquote(m[1]), ac: !!m[2], c, ar: !!m[4], r, text: m[0] }); i += m[0].length; continue; }
    }
    if ((m = /^(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?/.exec(rest))) { t.push({ type: 'num', value: parseFloat(m[0]), text: m[0] }); i += m[0].length; continue; }
    if ((m = /^(?:_xlfn\.|_xlws\.)?([A-Za-z_][\w.]*)\s*\(/.exec(rest))) { t.push({ type: 'func', name: m[1].toUpperCase(), text: m[0].replace(/\s*\($/, '') }); i += m[0].length - 1; continue; }
    if ((m = /^(TRUE|FALSE)(?![\w.(])/i.exec(rest))) { t.push({ type: 'bool', value: m[1].toUpperCase() === 'TRUE', text: m[0] }); i += m[0].length; continue; }
    if ((m = /^('(?:[^']|'')+'|[A-Za-z_\u00C0-\uFFFF][\w.\u00C0-\uFFFF]*)!?/.exec(rest)) && m[0]) { t.push({ type: 'name', text: m[0] }); i += m[0].length; continue; }
    if ((m = /^(<>|<=|>=|[-+*/^&=<>%])/.exec(rest))) { t.push({ type: 'op', text: m[0] }); i += m[0].length; continue; }
    if (ch === '(' || ch === ')') { t.push({ type: 'paren', text: ch }); i++; continue; }
    if (ch === ',' || ch === ';') { t.push({ type: 'comma', text: ch }); i++; continue; }
    if (ch === ':') { t.push({ type: 'colon', text: ch }); i++; continue; }
    if (ch === '{' || ch === '}') throw ERR.value;   // array constants are not supported
    throw ERR.name;
  }
  return t;
}

/* ---------- parsing ---------- */
const PARSE_CACHE = new Map();
function parseFormula(src) {
  if (PARSE_CACHE.has(src)) return PARSE_CACHE.get(src);
  let ast;
  try {
    const toks = tokenize(src).filter(x => x.type !== 'ws');
    let p = 0;
    const peek = () => toks[p], next = () => toks[p++];
    const isOp = (...ops) => peek() && peek().type === 'op' && ops.includes(peek().text);
    const expr = () => comparison();
    const comparison = () => { let a = concat(); while (isOp('=', '<>', '<', '>', '<=', '>=')) { const op = next().text; a = { k: 'bin', op, a, b: concat() }; } return a; };
    const concat = () => { let a = additive(); while (isOp('&')) { next(); a = { k: 'bin', op: '&', a, b: additive() }; } return a; };
    const additive = () => { let a = term(); while (isOp('+', '-')) { const op = next().text; a = { k: 'bin', op, a, b: term() }; } return a; };
    const term = () => { let a = power(); while (isOp('*', '/')) { const op = next().text; a = { k: 'bin', op, a, b: power() }; } return a; };
    const power = () => { let a = unary(); while (isOp('^')) { next(); a = { k: 'bin', op: '^', a, b: unary() }; } return a; };
    const unary = () => { if (isOp('-', '+')) { const op = next().text; const x = unary(); return op === '-' ? { k: 'neg', x } : x; } return postfix(); };
    const postfix = () => { let a = primary(); while (isOp('%')) { next(); a = { k: 'pct', x: a }; } return a; };
    const primary = () => {
      const tk = next();
      if (!tk) throw ERR.value;
      switch (tk.type) {
        case 'num': return { k: 'num', v: tk.value };
        case 'str': return { k: 'str', v: tk.value };
        case 'bool': return { k: 'bool', v: tk.value };
        case 'err': return { k: 'err', v: tk.value };
        case 'cols': return { k: 'range', sheet: tk.sheet, r1: 0, c1: Math.min(tk.c1, tk.c2), r2: MAX_ROWS - 1, c2: Math.max(tk.c1, tk.c2), whole: 'cols' };
        case 'rows': return { k: 'range', sheet: tk.sheet, r1: Math.min(tk.r1, tk.r2), c1: 0, r2: Math.max(tk.r1, tk.r2), c2: MAX_COLS - 1, whole: 'rows' };
        case 'ref': {
          if (peek() && peek().type === 'colon' && toks[p + 1] && toks[p + 1].type === 'ref') {
            next(); const b = next();
            return { k: 'range', sheet: tk.sheet, r1: Math.min(tk.r, b.r), c1: Math.min(tk.c, b.c), r2: Math.max(tk.r, b.r), c2: Math.max(tk.c, b.c) };
          }
          return { k: 'ref', sheet: tk.sheet, r: tk.r, c: tk.c };
        }
        case 'func': {
          if (!(peek() && peek().type === 'paren' && peek().text === '(')) throw ERR.value;
          next();
          const args = [];
          if (peek() && peek().type === 'paren' && peek().text === ')') { next(); return { k: 'fn', name: tk.name, args }; }
          for (;;) {
            if (peek() && (peek().type === 'comma' || (peek().type === 'paren' && peek().text === ')'))) args.push({ k: 'blank' });
            else args.push(expr());
            const sep = next();
            if (!sep) throw ERR.value;
            if (sep.type === 'paren' && sep.text === ')') break;
            if (sep.type !== 'comma') throw ERR.value;
          }
          return { k: 'fn', name: tk.name, args };
        }
        case 'paren': if (tk.text === '(') { const e = expr(); const c = next(); if (!c || c.text !== ')') throw ERR.value; return e; } throw ERR.value;
        case 'name': return { k: 'err', v: ERR.name };
        default: throw ERR.value;
      }
    };
    ast = expr();
    if (p < toks.length) throw ERR.value;
  } catch (e) { ast = { k: 'err', v: isErr(e) ? e : ERR.value, bad: true }; }
  if (PARSE_CACHE.size > 20000) PARSE_CACHE.clear();
  PARSE_CACHE.set(src, ast);
  return ast;
}

/* ---------- values ---------- */
const isRange = v => v && v.k === 'rangeval';
function toNum(v) {
  if (isErr(v)) return v;
  if (v == null || v === '') return 0;
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (typeof v === 'string') { const n = parseInputNumber(v); return n == null ? ERR.value : n; }
  return ERR.value;
}
function toStr(v) {
  if (isErr(v)) return v;
  if (v == null) return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v === 'number') return formatGeneral(v);
  return String(v);
}
function toBool(v) {
  if (isErr(v)) return v;
  if (v == null) return false;
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  const s = String(v).toUpperCase();
  if (s === 'TRUE') return true; if (s === 'FALSE') return false;
  return ERR.value;
}
function cmpVals(a, b) {   // Excel ordering: numbers < text < booleans; text compares without case
  const rank = v => v == null ? 0 : typeof v === 'number' ? 1 : typeof v === 'string' ? 2 : 3;
  if (a == null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
  if (b == null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
  const ra = rank(a), rb = rank(b);
  if (ra !== rb) return ra - rb;
  if (typeof a === 'string') { const x = a.toLowerCase(), y = b.toLowerCase(); return x < y ? -1 : x > y ? 1 : 0; }
  return a < b ? -1 : a > b ? 1 : 0;
}

/* ---------- working out formulas ---------- */
class Calc {
  constructor(book) { this.book = book; this.cache = new Map(); this.busy = new Set(); this.now = Date.now(); }
  reset() { this.cache.clear(); this.busy.clear(); this.now = Date.now(); }
  sheetIndex(name, ctxSheet) {
    if (name == null) return ctxSheet;
    const n = name.toLowerCase();
    return this.book.sheets.findIndex(s => s.name.toLowerCase() === n);
  }
  // The value shown in a cell (formulas worked out).
  value(si, r, c) {
    const sh = this.book.sheets[si]; if (!sh) return ERR.ref;
    const cell = sh.cells.get(cellKey(r, c));
    if (!cell) return null;
    if (cell.f == null) return cell.v === undefined ? null : cell.v;
    const key = si + ':' + r + ',' + c;
    if (this.cache.has(key)) return this.cache.get(key);
    if (this.busy.has(key)) return ERR.circ;
    this.busy.add(key);
    let v;
    try { v = this.evalTop(parseFormula(cell.f), si, r, c); }
    catch (e) { v = isErr(e) ? e : (e instanceof RangeError ? ERR.circ : ERR.value); }
    if (v === ERR.name && cell.cv !== undefined) v = cell.cv;   // a function this app lacks: keep the value Excel saved
    this.busy.delete(key);
    this.cache.set(key, v);
    return v;
  }
  // Works out every formula top to bottom, so long chains of formulas never go deep.
  recalc() {
    this.reset();
    this.book.sheets.forEach((sh, si) => {
      const keys = [];
      for (const [k, cell] of sh.cells) if (cell.f != null) keys.push(k);
      keys.sort((a, b) => { const [ra, ca] = a.split(','), [rb, cb] = b.split(','); return ra - rb || ca - cb; });
      for (const k of keys) { const [r, c] = k.split(',').map(Number); this.value(si, r, c); }
    });
  }
  evalTop(ast, si, r, c) {
    const v = this.scalar(ast, { si, r, c });   // a range where one value is expected: the value in this row or column
    return v == null ? 0 : v;
  }
  ev(n, ctx) {
    switch (n.k) {
      case 'num': case 'str': case 'bool': return n.v;
      case 'err': return n.v;
      case 'blank': return null;
      case 'ref': {
        const si = this.sheetIndex(n.sheet, ctx.si);
        if (si < 0) return ERR.ref;
        return this.value(si, n.r, n.c);
      }
      case 'range': {
        const si = this.sheetIndex(n.sheet, ctx.si);
        if (si < 0) return ERR.ref;
        const sh = this.book.sheets[si], ext = sheetExtent(sh);
        return { k: 'rangeval', si, r1: n.r1, c1: n.c1, r2: n.whole === 'cols' ? Math.min(n.r2, ext.r) : n.r2, c2: n.whole === 'rows' ? Math.min(n.c2, ext.c) : n.c2 };
      }
      case 'neg': { const x = this.scalar(n.x, ctx); const v = toNum(x); return isErr(v) ? v : -v; }
      case 'pct': { const x = this.scalar(n.x, ctx); const v = toNum(x); return isErr(v) ? v : v / 100; }
      case 'bin': return this.bin(n, ctx);
      case 'fn': {
        const f = FUNCS[n.name];
        if (!f) return ERR.name;
        return f(n.args, ctx, this);
      }
    }
    return ERR.value;
  }
  scalar(n, ctx) {
    const v = this.ev(n, ctx);
    if (isRange(v)) {
      // implicit intersection: a single row or column range gives the value in the formula's own row or column
      if (v.c1 === v.c2 && ctx.r >= v.r1 && ctx.r <= v.r2 && v.r1 !== v.r2) return this.value(v.si, ctx.r, v.c1);
      if (v.r1 === v.r2 && ctx.c >= v.c1 && ctx.c <= v.c2 && v.c1 !== v.c2) return this.value(v.si, v.r1, ctx.c);
      if (v.r1 === v.r2 && v.c1 === v.c2) return this.value(v.si, v.r1, v.c1);
      return ERR.value;
    }
    return v;
  }
  bin(n, ctx) {
    const a = this.scalar(n.a, ctx); if (isErr(a)) return a;
    const b = this.scalar(n.b, ctx); if (isErr(b)) return b;
    switch (n.op) {
      case '&': return toStr(a) + toStr(b);
      case '=': return cmpVals(a, b) === 0;
      case '<>': return cmpVals(a, b) !== 0;
      case '<': return cmpVals(a, b) < 0;
      case '>': return cmpVals(a, b) > 0;
      case '<=': return cmpVals(a, b) <= 0;
      case '>=': return cmpVals(a, b) >= 0;
    }
    const x = toNum(a); if (isErr(x)) return x;
    const y = toNum(b); if (isErr(y)) return y;
    let v;
    switch (n.op) {
      case '+': v = x + y; break; case '-': v = x - y; break; case '*': v = x * y; break;
      case '/': if (y === 0) return ERR.div0; v = x / y; break;
      case '^': if (x === 0 && y < 0) return ERR.div0; v = Math.pow(x, y); break;
    }
    return Number.isFinite(v) ? fixFloat(v) : ERR.num;
  }
  // All values of a range, row by row.
  rangeValues(v) {
    const out = [];
    for (let r = v.r1; r <= v.r2; r++) { const row = []; for (let c = v.c1; c <= v.c2; c++) row.push(this.value(v.si, r, c)); out.push(row); }
    return out;
  }
  // Only the cells that hold something, for big ranges like A:A.
  rangeFilled(v) {
    const sh = this.book.sheets[v.si], out = [];
    const area = (v.r2 - v.r1 + 1) * (v.c2 - v.c1 + 1);
    if (area <= 4096) { for (const row of this.rangeValues(v)) for (const x of row) if (x != null) out.push(x); return out; }
    const keys = [];
    for (const k of sh.cells.keys()) { const i = k.indexOf(','), r = +k.slice(0, i), c = +k.slice(i + 1); if (r >= v.r1 && r <= v.r2 && c >= v.c1 && c <= v.c2) keys.push([r, c]); }
    keys.sort((a, b) => a[0] - b[0] || a[1] - b[1]);
    for (const [r, c] of keys) { const x = this.value(v.si, r, c); if (x != null) out.push(x); }
    return out;
  }
}
const fixFloat = v => Math.abs(v) < 1e15 && v !== 0 ? parseFloat(v.toPrecision(15)) : v;
function sheetExtent(sh) {
  if (sh._ext && sh._extSize === sh.cells.size) return sh._ext;
  let r = 0, c = 0;
  for (const k of sh.cells.keys()) { const i = k.indexOf(','); r = Math.max(r, +k.slice(0, i)); c = Math.max(c, +k.slice(i + 1)); }
  sh._ext = { r, c }; sh._extSize = sh.cells.size;
  return sh._ext;
}

/* ---------- functions ---------- */
// Helpers that turn arguments into lists of values.
function argVals(args, ctx, calc, { numbersOnly = true, countText = false } = {}) {
  const out = [];
  for (const a of args) {
    const v = calc.ev(a, ctx);
    if (isRange(v)) {
      for (const x of calc.rangeFilled(v)) {
        if (isErr(x)) return x;
        if (typeof x === 'number') out.push(x);
        else if (!numbersOnly && (countText || typeof x === 'boolean')) out.push(x);
      }
    } else {
      if (isErr(v)) return v;
      if (a.k === 'blank') continue;
      if (numbersOnly) { const n = toNum(v); if (isErr(n)) return n; out.push(n); }
      else out.push(v);
    }
  }
  return out;
}
const nums = (args, ctx, calc) => argVals(args, ctx, calc);
const S = (calc, a, ctx) => calc.scalar(a, ctx);
const N = (calc, a, ctx) => { const v = calc.scalar(a, ctx); return toNum(v); };
const T = (calc, a, ctx) => { const v = calc.scalar(a, ctx); return toStr(v); };
const optN = (calc, a, ctx, d) => a == null || a.k === 'blank' ? d : N(calc, a, ctx);
function grid(calc, a, ctx) {   // a range or a single value as rows of values
  const v = calc.ev(a, ctx);
  if (isRange(v)) return calc.rangeValues(clipRange(calc, v));
  return [[v]];
}
function clipRange(calc, v) {   // whole-column ranges only go as far as the data
  const ext = sheetExtent(calc.book.sheets[v.si]);
  return { ...v, r2: Math.min(v.r2, Math.max(v.r1, ext.r)), c2: Math.min(v.c2, Math.max(v.c1, ext.c)) };
}
function criteria(crit) {   // "COUNTIF" style tests: ">5", "<>x", "a*", 10
  if (typeof crit === 'number' || typeof crit === 'boolean') return v => cmpVals(v, crit) === 0 && v != null;
  let s = String(crit ?? ''), op = '=';
  const m = /^(<=|>=|<>|=|<|>)(.*)$/s.exec(s);
  if (m) { op = m[1]; s = m[2]; }
  const n = parseInputNumber(s);
  if (n != null && s.trim() !== '') {
    return v => {
      if (typeof v !== 'number') return op === '<>' ? true : false;
      return op === '=' ? v === n : op === '<>' ? v !== n : op === '<' ? v < n : op === '>' ? v > n : op === '<=' ? v <= n : v >= n;
    };
  }
  if (op === '=' || op === '<>') {
    if (s === '') return op === '=' ? v => v == null || v === '' : v => !(v == null || v === '');
    const re = new RegExp('^' + s.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/~\*/g, '\u0001').replace(/~\?/g, '\u0002').replace(/\*/g, '.*').replace(/\?/g, '.').replace(/\u0001/g, '\\*').replace(/\u0002/g, '\\?') + '$', 'is');
    return op === '=' ? v => typeof v === 'string' ? re.test(v) : (typeof v === 'boolean' ? re.test(v ? 'TRUE' : 'FALSE') : false) : v => !(typeof v === 'string' ? re.test(v) : false);
  }
  return v => { if (typeof v !== 'string') return false; const c = cmpVals(v, s); return op === '<' ? c < 0 : op === '>' ? c > 0 : op === '<=' ? c <= 0 : c >= 0; };
}
function ifsPairs(args, ctx, calc, startAt) {   // ranges + tests for SUMIFS / COUNTIFS
  const pairs = [];
  for (let i = startAt; i + 1 < args.length; i += 2) {
    const rg = calc.ev(args[i], ctx);
    if (!isRange(rg)) return ERR.value;
    const cr = S(calc, args[i + 1], ctx); if (isErr(cr)) return cr;
    pairs.push({ rg, test: criteria(cr) });
  }
  return pairs;
}
function ifsMatch(calc, pairs, dr, dc) { return pairs.every(p => p.test(calc.value(p.rg.si, p.rg.r1 + dr, p.rg.c1 + dc))); }
function rangeDims(calc, v) { const c = clipRange(calc, v); return { rows: c.r2 - c.r1 + 1, cols: c.c2 - c.c1 + 1, clip: c }; }
const roundTo = (x, d, mode) => { const f = Math.pow(10, d); const y = x * f; const r = mode === 'up' ? Math.sign(y) * Math.ceil(Math.abs(y) - 1e-9) : mode === 'down' ? Math.sign(y) * Math.floor(Math.abs(y) + 1e-9) : Math.sign(y) * Math.round(Math.abs(y) + 1e-9); return fixFloat(r / f); };
const mean = a => a.reduce((s, x) => s + x, 0) / a.length;
const variance = (a, sample) => { if (a.length < (sample ? 2 : 1)) return ERR.div0; const m = mean(a); return a.reduce((s, x) => s + (x - m) * (x - m), 0) / (a.length - (sample ? 1 : 0)); };
function lookupEq(a, b) {
  if (typeof a === 'string' && typeof b === 'string') return a.toLowerCase() === b.toLowerCase();
  return cmpVals(a, b) === 0 && (a != null) === (b != null);
}
const wild = s => new RegExp('^' + String(s).replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.') + '$', 'i');
function findIn(list, look, mode) {   // mode 0 exact, 1 largest <=, -1 smallest >=
  if (mode === 0) {
    const re = typeof look === 'string' && /[*?]/.test(look) ? wild(look) : null;
    for (let i = 0; i < list.length; i++) if (re ? typeof list[i] === 'string' && re.test(list[i]) : lookupEq(list[i], look)) return i;
    return -1;
  }
  let best = -1;
  for (let i = 0; i < list.length; i++) {
    const v = list[i]; if (v == null || (typeof v !== typeof look && !(typeof v === 'number' && typeof look === 'number'))) continue;
    const c = cmpVals(v, look);
    if (mode === 1) { if (c <= 0) best = i; else if (best >= 0) break; }
    else { if (c >= 0) best = i; else break; }
  }
  return best;
}
const serialOf = d => (Date.UTC(d.getFullYear(), d.getMonth(), d.getDate(), d.getHours(), d.getMinutes(), d.getSeconds()) / 86400000) + 25569;

const FUNCS = {
  SUM: (a, x, c) => { const v = nums(a, x, c); return isErr(v) ? v : fixFloat(v.reduce((s, n) => s + n, 0)); },
  PRODUCT: (a, x, c) => { const v = nums(a, x, c); return isErr(v) ? v : (v.length ? fixFloat(v.reduce((s, n) => s * n, 1)) : 0); },
  AVERAGE: (a, x, c) => { const v = nums(a, x, c); return isErr(v) ? v : v.length ? fixFloat(mean(v)) : ERR.div0; },
  MIN: (a, x, c) => { const v = nums(a, x, c); return isErr(v) ? v : v.length ? Math.min(...v) : 0; },
  MAX: (a, x, c) => { const v = nums(a, x, c); return isErr(v) ? v : v.length ? Math.max(...v) : 0; },
  COUNT: (a, x, c) => { let n = 0; for (const arg of a) { const v = c.ev(arg, x); if (isRange(v)) { for (const y of c.rangeFilled(v)) if (typeof y === 'number') n++; } else if (typeof v === 'number' || (typeof v === 'string' && parseInputNumber(v) != null) || typeof v === 'boolean') n++; } return n; },
  COUNTA: (a, x, c) => { let n = 0; for (const arg of a) { const v = c.ev(arg, x); if (isRange(v)) { for (const y of c.rangeFilled(v)) if (y !== '') n++; } else if (arg.k !== 'blank') n++; } return n; },
  COUNTBLANK: (a, x, c) => { const v = c.ev(a[0], x); if (!isRange(v)) return ERR.value; let n = 0; for (const row of c.rangeValues(v)) for (const y of row) if (y == null || y === '') n++; return n; },
  MEDIAN: (a, x, c) => { const v = nums(a, x, c); if (isErr(v)) return v; if (!v.length) return ERR.num; v.sort((p, q) => p - q); const m = v.length >> 1; return v.length % 2 ? v[m] : (v[m - 1] + v[m]) / 2; },
  MODE: (a, x, c) => { const v = nums(a, x, c); if (isErr(v)) return v; const cnt = new Map(); let best = null, bn = 1; for (const n of v) { const k = (cnt.get(n) || 0) + 1; cnt.set(n, k); if (k > bn) { bn = k; best = n; } } return best == null ? ERR.na : best; },
  STDEV: (a, x, c) => { const v = nums(a, x, c); if (isErr(v)) return v; const r = variance(v, true); return isErr(r) ? r : Math.sqrt(r); },
  'STDEV.P': (a, x, c) => { const v = nums(a, x, c); if (isErr(v)) return v; const r = variance(v, false); return isErr(r) ? r : Math.sqrt(r); },
  VAR: (a, x, c) => { const v = nums(a, x, c); return isErr(v) ? v : variance(v, true); },
  'VAR.P': (a, x, c) => { const v = nums(a, x, c); return isErr(v) ? v : variance(v, false); },
  LARGE: (a, x, c) => { const v = argVals([a[0]], x, c); if (isErr(v)) return v; const k = N(c, a[1], x); if (isErr(k)) return k; v.sort((p, q) => q - p); return k >= 1 && k <= v.length ? v[Math.ceil(k) - 1] : ERR.num; },
  SMALL: (a, x, c) => { const v = argVals([a[0]], x, c); if (isErr(v)) return v; const k = N(c, a[1], x); if (isErr(k)) return k; v.sort((p, q) => p - q); return k >= 1 && k <= v.length ? v[Math.ceil(k) - 1] : ERR.num; },
  RANK: (a, x, c) => { const n = N(c, a[0], x); if (isErr(n)) return n; const v = argVals([a[1]], x, c); if (isErr(v)) return v; const asc = optN(c, a[2], x, 0); if (!v.includes(n)) return ERR.na; return 1 + v.filter(y => asc ? y < n : y > n).length; },
  SUMPRODUCT: (a, x, c) => {
    const gs = a.map(arg => grid(c, arg, x)); if (!gs.length) return ERR.value;
    const R = gs[0].length, C = gs[0][0].length;
    if (gs.some(g => g.length !== R || g[0].length !== C)) return ERR.value;
    let s = 0;
    for (let i = 0; i < R; i++) for (let j = 0; j < C; j++) { let p = 1; for (const g of gs) { const v = g[i][j]; if (isErr(v)) return v; p *= typeof v === 'number' ? v : typeof v === 'boolean' ? 0 : 0; } s += p; }
    return fixFloat(s);
  },
  SUMSQ: (a, x, c) => { const v = nums(a, x, c); return isErr(v) ? v : v.reduce((s, n) => s + n * n, 0); },
  SUMIF: (a, x, c) => {
    const rg = c.ev(a[0], x); if (!isRange(rg)) return ERR.value;
    const cr = S(c, a[1], x); if (isErr(cr)) return cr;
    const sr = a[2] ? c.ev(a[2], x) : rg; if (!isRange(sr)) return ERR.value;
    const test = criteria(cr), d = rangeDims(c, rg); let s = 0;
    for (let i = 0; i < d.rows; i++) for (let j = 0; j < d.cols; j++) if (test(c.value(rg.si, rg.r1 + i, rg.c1 + j))) { const v = c.value(sr.si, sr.r1 + i, sr.c1 + j); if (isErr(v)) return v; if (typeof v === 'number') s += v; }
    return fixFloat(s);
  },
  SUMIFS: (a, x, c) => { const sr = c.ev(a[0], x); if (!isRange(sr)) return ERR.value; const ps = ifsPairs(a, x, c, 1); if (isErr(ps)) return ps; const d = rangeDims(c, sr); let s = 0; for (let i = 0; i < d.rows; i++) for (let j = 0; j < d.cols; j++) if (ifsMatch(c, ps, i, j)) { const v = c.value(sr.si, sr.r1 + i, sr.c1 + j); if (typeof v === 'number') s += v; } return fixFloat(s); },
  COUNTIF: (a, x, c) => { const rg = c.ev(a[0], x); if (!isRange(rg)) return ERR.value; const cr = S(c, a[1], x); if (isErr(cr)) return cr; const test = criteria(cr), d = rangeDims(c, rg); let n = 0; for (let i = 0; i < d.rows; i++) for (let j = 0; j < d.cols; j++) if (test(c.value(rg.si, rg.r1 + i, rg.c1 + j))) n++; return n; },
  COUNTIFS: (a, x, c) => { const ps = ifsPairs(a, x, c, 0); if (isErr(ps)) return ps; if (!ps.length) return ERR.value; const d = rangeDims(c, ps[0].rg); let n = 0; for (let i = 0; i < d.rows; i++) for (let j = 0; j < d.cols; j++) if (ifsMatch(c, ps, i, j)) n++; return n; },
  AVERAGEIF: (a, x, c) => {
    const rg = c.ev(a[0], x); if (!isRange(rg)) return ERR.value; const cr = S(c, a[1], x); if (isErr(cr)) return cr;
    const ar = a[2] ? c.ev(a[2], x) : rg; const test = criteria(cr), d = rangeDims(c, rg); let s = 0, n = 0;
    for (let i = 0; i < d.rows; i++) for (let j = 0; j < d.cols; j++) if (test(c.value(rg.si, rg.r1 + i, rg.c1 + j))) { const v = c.value(ar.si, ar.r1 + i, ar.c1 + j); if (typeof v === 'number') { s += v; n++; } }
    return n ? fixFloat(s / n) : ERR.div0;
  },
  AVERAGEIFS: (a, x, c) => { const sr = c.ev(a[0], x); if (!isRange(sr)) return ERR.value; const ps = ifsPairs(a, x, c, 1); if (isErr(ps)) return ps; const d = rangeDims(c, sr); let s = 0, n = 0; for (let i = 0; i < d.rows; i++) for (let j = 0; j < d.cols; j++) if (ifsMatch(c, ps, i, j)) { const v = c.value(sr.si, sr.r1 + i, sr.c1 + j); if (typeof v === 'number') { s += v; n++; } } return n ? fixFloat(s / n) : ERR.div0; },
  MAXIFS: (a, x, c) => { const sr = c.ev(a[0], x); if (!isRange(sr)) return ERR.value; const ps = ifsPairs(a, x, c, 1); if (isErr(ps)) return ps; const d = rangeDims(c, sr); let m = null; for (let i = 0; i < d.rows; i++) for (let j = 0; j < d.cols; j++) if (ifsMatch(c, ps, i, j)) { const v = c.value(sr.si, sr.r1 + i, sr.c1 + j); if (typeof v === 'number') m = m == null ? v : Math.max(m, v); } return m ?? 0; },
  MINIFS: (a, x, c) => { const sr = c.ev(a[0], x); if (!isRange(sr)) return ERR.value; const ps = ifsPairs(a, x, c, 1); if (isErr(ps)) return ps; const d = rangeDims(c, sr); let m = null; for (let i = 0; i < d.rows; i++) for (let j = 0; j < d.cols; j++) if (ifsMatch(c, ps, i, j)) { const v = c.value(sr.si, sr.r1 + i, sr.c1 + j); if (typeof v === 'number') m = m == null ? v : Math.min(m, v); } return m ?? 0; },

  IF: (a, x, c) => { const t = toBool(S(c, a[0], x)); if (isErr(t)) return t; const b = t ? a[1] : a[2]; if (!b) return t ? 0 : false; return b.k === 'blank' ? 0 : S(c, b, x); },
  IFS: (a, x, c) => { for (let i = 0; i + 1 < a.length; i += 2) { const t = toBool(S(c, a[i], x)); if (isErr(t)) return t; if (t) return S(c, a[i + 1], x); } return ERR.na; },
  IFERROR: (a, x, c) => { const v = S(c, a[0], x); return isErr(v) ? S(c, a[1], x) : v; },
  IFNA: (a, x, c) => { const v = S(c, a[0], x); return v === ERR.na ? S(c, a[1], x) : v; },
  SWITCH: (a, x, c) => { const v = S(c, a[0], x); if (isErr(v)) return v; let i = 1; for (; i + 1 < a.length; i += 2) if (cmpVals(v, S(c, a[i], x)) === 0) return S(c, a[i + 1], x); return i < a.length ? S(c, a[i], x) : ERR.na; },
  AND: (a, x, c) => { const v = argVals(a, x, c, { numbersOnly: false }); if (isErr(v)) return v; let any = false; for (const y of v) { const b = toBool(y); if (isErr(b)) continue; any = true; if (!b) return false; } return any ? true : ERR.value; },
  OR: (a, x, c) => { const v = argVals(a, x, c, { numbersOnly: false }); if (isErr(v)) return v; let any = false; for (const y of v) { const b = toBool(y); if (isErr(b)) continue; any = true; if (b) return true; } return any ? false : ERR.value; },
  XOR: (a, x, c) => { const v = argVals(a, x, c, { numbersOnly: false }); if (isErr(v)) return v; let n = 0; for (const y of v) { const b = toBool(y); if (!isErr(b) && b) n++; } return n % 2 === 1; },
  NOT: (a, x, c) => { const b = toBool(S(c, a[0], x)); return isErr(b) ? b : !b; },
  TRUE: () => true, FALSE: () => false,
  CHOOSE: (a, x, c) => { const i = N(c, a[0], x); if (isErr(i)) return i; const k = Math.floor(i); return k >= 1 && k < a.length ? S(c, a[k], x) : ERR.value; },

  ABS: (a, x, c) => { const n = N(c, a[0], x); return isErr(n) ? n : Math.abs(n); },
  INT: (a, x, c) => { const n = N(c, a[0], x); return isErr(n) ? n : Math.floor(n); },
  TRUNC: (a, x, c) => { const n = N(c, a[0], x); if (isErr(n)) return n; return roundTo(n, optN(c, a[1], x, 0), 'down'); },
  ROUND: (a, x, c) => { const n = N(c, a[0], x), d = optN(c, a[1], x, 0); if (isErr(n)) return n; if (isErr(d)) return d; return roundTo(n, Math.trunc(d)); },
  ROUNDUP: (a, x, c) => { const n = N(c, a[0], x), d = optN(c, a[1], x, 0); if (isErr(n)) return n; if (isErr(d)) return d; return roundTo(n, Math.trunc(d), 'up'); },
  ROUNDDOWN: (a, x, c) => { const n = N(c, a[0], x), d = optN(c, a[1], x, 0); if (isErr(n)) return n; if (isErr(d)) return d; return roundTo(n, Math.trunc(d), 'down'); },
  MOD: (a, x, c) => { const n = N(c, a[0], x), d = N(c, a[1], x); if (isErr(n)) return n; if (isErr(d)) return d; if (d === 0) return ERR.div0; return fixFloat(n - d * Math.floor(n / d)); },
  POWER: (a, x, c) => { const n = N(c, a[0], x), p = N(c, a[1], x); if (isErr(n)) return n; if (isErr(p)) return p; const v = Math.pow(n, p); return Number.isFinite(v) ? v : ERR.num; },
  SQRT: (a, x, c) => { const n = N(c, a[0], x); if (isErr(n)) return n; return n < 0 ? ERR.num : Math.sqrt(n); },
  EXP: (a, x, c) => { const n = N(c, a[0], x); return isErr(n) ? n : Math.exp(n); },
  LN: (a, x, c) => { const n = N(c, a[0], x); if (isErr(n)) return n; return n <= 0 ? ERR.num : Math.log(n); },
  LOG10: (a, x, c) => { const n = N(c, a[0], x); if (isErr(n)) return n; return n <= 0 ? ERR.num : Math.log10(n); },
  LOG: (a, x, c) => { const n = N(c, a[0], x), b = optN(c, a[1], x, 10); if (isErr(n)) return n; if (n <= 0 || b <= 0 || b === 1) return ERR.num; return fixFloat(Math.log(n) / Math.log(b)); },
  PI: () => Math.PI,
  SIGN: (a, x, c) => { const n = N(c, a[0], x); return isErr(n) ? n : Math.sign(n); },
  RAND: () => Math.random(),
  RANDBETWEEN: (a, x, c) => { const lo = N(c, a[0], x), hi = N(c, a[1], x); if (isErr(lo)) return lo; if (isErr(hi)) return hi; return Math.floor(Math.ceil(lo) + Math.random() * (Math.floor(hi) - Math.ceil(lo) + 1)); },
  CEILING: (a, x, c) => { const n = N(c, a[0], x), s = optN(c, a[1], x, 1); if (isErr(n)) return n; if (isErr(s)) return s; if (s === 0) return 0; return fixFloat(Math.ceil(n / s - 1e-12) * s); },
  'CEILING.MATH': (a, x, c) => FUNCS.CEILING(a, x, c),
  FLOOR: (a, x, c) => { const n = N(c, a[0], x), s = optN(c, a[1], x, 1); if (isErr(n)) return n; if (isErr(s)) return s; if (s === 0) return ERR.div0; return fixFloat(Math.floor(n / s + 1e-12) * s); },
  'FLOOR.MATH': (a, x, c) => FUNCS.FLOOR(a, x, c),
  EVEN: (a, x, c) => { const n = N(c, a[0], x); if (isErr(n)) return n; const v = Math.ceil(Math.abs(n) / 2) * 2; return n < 0 ? -v : v; },
  ODD: (a, x, c) => { const n = N(c, a[0], x); if (isErr(n)) return n; let v = Math.ceil(Math.abs(n)); if (v % 2 === 0) v++; return n < 0 ? -v : v; },

  LEN: (a, x, c) => { const s = T(c, a[0], x); return isErr(s) ? s : s.length; },
  LEFT: (a, x, c) => { const s = T(c, a[0], x), n = optN(c, a[1], x, 1); if (isErr(s)) return s; if (isErr(n)) return n; return n < 0 ? ERR.value : s.slice(0, n); },
  RIGHT: (a, x, c) => { const s = T(c, a[0], x), n = optN(c, a[1], x, 1); if (isErr(s)) return s; if (isErr(n)) return n; return n < 0 ? ERR.value : n === 0 ? '' : s.slice(-n); },
  MID: (a, x, c) => { const s = T(c, a[0], x), st = N(c, a[1], x), n = N(c, a[2], x); if (isErr(s)) return s; if (isErr(st)) return st; if (isErr(n)) return n; if (st < 1 || n < 0) return ERR.value; return s.substr(st - 1, n); },
  UPPER: (a, x, c) => { const s = T(c, a[0], x); return isErr(s) ? s : s.toUpperCase(); },
  LOWER: (a, x, c) => { const s = T(c, a[0], x); return isErr(s) ? s : s.toLowerCase(); },
  PROPER: (a, x, c) => { const s = T(c, a[0], x); return isErr(s) ? s : s.toLowerCase().replace(/(^|[^a-z\u00C0-\uFFFF])([a-z\u00C0-\uFFFF])/g, (m, p, ch) => p + ch.toUpperCase()); },
  TRIM: (a, x, c) => { const s = T(c, a[0], x); return isErr(s) ? s : s.replace(/ +/g, ' ').trim(); },
  CLEAN: (a, x, c) => { const s = T(c, a[0], x); return isErr(s) ? s : s.replace(/[\u0000-\u001F]/g, ''); },
  CONCATENATE: (a, x, c) => { let o = ''; for (const arg of a) { const s = T(c, arg, x); if (isErr(s)) return s; o += s; } return o; },
  CONCAT: (a, x, c) => { let o = ''; for (const arg of a) { for (const row of grid(c, arg, x)) for (const v of row) { if (isErr(v)) return v; o += toStr(v); } } return o; },
  TEXTJOIN: (a, x, c) => { const d = T(c, a[0], x); if (isErr(d)) return d; const skip = toBool(S(c, a[1], x)); const parts = []; for (const arg of a.slice(2)) for (const row of grid(c, arg, x)) for (const v of row) { if (isErr(v)) return v; const s = toStr(v); if (!(skip && s === '')) parts.push(s); } return parts.join(d); },
  REPT: (a, x, c) => { const s = T(c, a[0], x), n = N(c, a[1], x); if (isErr(s)) return s; if (isErr(n)) return n; return n < 0 || s.length * n > 32767 ? ERR.value : s.repeat(Math.floor(n)); },
  EXACT: (a, x, c) => { const p = T(c, a[0], x), q = T(c, a[1], x); if (isErr(p)) return p; if (isErr(q)) return q; return p === q; },
  SUBSTITUTE: (a, x, c) => {
    const s = T(c, a[0], x), o = T(c, a[1], x), n = T(c, a[2], x); if (isErr(s)) return s; if (isErr(o)) return o; if (isErr(n)) return n;
    if (!o) return s;
    if (a[3]) { const k = N(c, a[3], x); if (isErr(k)) return k; let i = -1; for (let j = 0; j < k; j++) { i = s.indexOf(o, i + 1); if (i < 0) return s; } return s.slice(0, i) + n + s.slice(i + o.length); }
    return s.split(o).join(n);
  },
  REPLACE: (a, x, c) => { const s = T(c, a[0], x), st = N(c, a[1], x), n = N(c, a[2], x), r = T(c, a[3], x); for (const v of [s, st, n, r]) if (isErr(v)) return v; return s.slice(0, st - 1) + r + s.slice(st - 1 + n); },
  FIND: (a, x, c) => { const f = T(c, a[0], x), s = T(c, a[1], x), st = optN(c, a[2], x, 1); if (isErr(f)) return f; if (isErr(s)) return s; const i = s.indexOf(f, st - 1); return i < 0 ? ERR.value : i + 1; },
  SEARCH: (a, x, c) => { const f = T(c, a[0], x), s = T(c, a[1], x), st = optN(c, a[2], x, 1); if (isErr(f)) return f; if (isErr(s)) return s; const re = new RegExp(String(f).replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.'), 'i'); const m = re.exec(s.slice(st - 1)); return m ? m.index + st : ERR.value; },
  VALUE: (a, x, c) => { const v = S(c, a[0], x); if (isErr(v)) return v; if (typeof v === 'number') return v; const n = parseInputNumber(String(v ?? '')); if (n != null) return n; const d = parseInputDate(String(v ?? '')); return d ? d.value : ERR.value; },
  TEXT: (a, x, c) => { const v = S(c, a[0], x), f = T(c, a[1], x); if (isErr(v)) return v; if (isErr(f)) return f; const n = typeof v === 'number' ? v : parseInputNumber(String(v ?? '')); return n == null ? toStr(v) : formatValue(n, f).text; },
  CHAR: (a, x, c) => { const n = N(c, a[0], x); return isErr(n) ? n : n < 1 || n > 65535 ? ERR.value : String.fromCharCode(n); },
  CODE: (a, x, c) => { const s = T(c, a[0], x); return isErr(s) ? s : s ? s.charCodeAt(0) : ERR.value; },
  N: (a, x, c) => { const v = S(c, a[0], x); return typeof v === 'number' ? v : typeof v === 'boolean' ? +v : isErr(v) ? v : 0; },
  T: (a, x, c) => { const v = S(c, a[0], x); return typeof v === 'string' ? v : isErr(v) ? v : ''; },

  ISBLANK: (a, x, c) => { const v = S(c, a[0], x); return v == null; },
  ISNUMBER: (a, x, c) => typeof S(c, a[0], x) === 'number',
  ISTEXT: (a, x, c) => typeof S(c, a[0], x) === 'string',
  ISLOGICAL: (a, x, c) => typeof S(c, a[0], x) === 'boolean',
  ISERROR: (a, x, c) => isErr(S(c, a[0], x)),
  ISERR: (a, x, c) => { const v = S(c, a[0], x); return isErr(v) && v !== ERR.na; },
  ISNA: (a, x, c) => S(c, a[0], x) === ERR.na,
  ISEVEN: (a, x, c) => { const n = N(c, a[0], x); return isErr(n) ? n : Math.floor(Math.abs(n)) % 2 === 0; },
  ISODD: (a, x, c) => { const n = N(c, a[0], x); return isErr(n) ? n : Math.floor(Math.abs(n)) % 2 === 1; },
  NA: () => ERR.na,
  ROW: (a, x) => { if (!a.length || a[0].k === 'blank') return x.r + 1; const n = a[0]; return n.k === 'ref' ? n.r + 1 : n.k === 'range' ? n.r1 + 1 : ERR.value; },
  COLUMN: (a, x, c) => { if (!a.length || a[0].k === 'blank') return x.c + 1; const n = a[0]; return n.k === 'ref' ? n.c + 1 : n.k === 'range' ? n.c1 + 1 : ERR.value; },
  ROWS: (a, x, c) => { const v = c.ev(a[0], x); return isRange(v) ? v.r2 - v.r1 + 1 : 1; },
  COLUMNS: (a, x, c) => { const v = c.ev(a[0], x); return isRange(v) ? v.c2 - v.c1 + 1 : 1; },

  VLOOKUP: (a, x, c) => {
    const look = S(c, a[0], x); if (isErr(look)) return look;
    const rg = c.ev(a[1], x); if (!isRange(rg)) return ERR.value;
    const col = N(c, a[2], x); if (isErr(col)) return col;
    const approx = a[3] && a[3].k !== 'blank' ? toBool(S(c, a[3], x)) : true;
    const d = rangeDims(c, rg); if (col < 1 || col > rg.c2 - rg.c1 + 1) return ERR.ref;
    const keys = []; for (let i = 0; i < d.rows; i++) keys.push(c.value(rg.si, rg.r1 + i, rg.c1));
    const i = findIn(keys, look, approx ? 1 : 0);
    return i < 0 ? ERR.na : c.value(rg.si, rg.r1 + i, rg.c1 + Math.floor(col) - 1) ?? 0;
  },
  HLOOKUP: (a, x, c) => {
    const look = S(c, a[0], x); if (isErr(look)) return look;
    const rg = c.ev(a[1], x); if (!isRange(rg)) return ERR.value;
    const row = N(c, a[2], x); if (isErr(row)) return row;
    const approx = a[3] && a[3].k !== 'blank' ? toBool(S(c, a[3], x)) : true;
    const d = rangeDims(c, rg); if (row < 1 || row > rg.r2 - rg.r1 + 1) return ERR.ref;
    const keys = []; for (let j = 0; j < d.cols; j++) keys.push(c.value(rg.si, rg.r1, rg.c1 + j));
    const i = findIn(keys, look, approx ? 1 : 0);
    return i < 0 ? ERR.na : c.value(rg.si, rg.r1 + Math.floor(row) - 1, rg.c1 + i) ?? 0;
  },
  MATCH: (a, x, c) => {
    const look = S(c, a[0], x); if (isErr(look)) return look;
    const rg = c.ev(a[1], x); if (!isRange(rg)) return ERR.na;
    const mode = optN(c, a[2], x, 1);
    const g = c.rangeValues(clipRange(c, rg)), list = g.length === 1 ? g[0] : g.map(r => r[0]);
    const i = findIn(list, look, mode === 0 ? 0 : mode > 0 ? 1 : -1);
    return i < 0 ? ERR.na : i + 1;
  },
  INDEX: (a, x, c) => {
    const rg = c.ev(a[0], x); if (!isRange(rg)) return ERR.value;
    let r = optN(c, a[1], x, 0), col = optN(c, a[2], x, 0); if (isErr(r)) return r; if (isErr(col)) return col;
    const rows = rg.r2 - rg.r1 + 1, cols = rg.c2 - rg.c1 + 1;
    if (rows === 1 && a.length === 2) { col = r; r = 1; }
    if (r === 0 && rows === 1) r = 1; if (col === 0 && cols === 1) col = 1;
    if (r < 1 || col < 1 || r > rows || col > cols) return ERR.ref;
    return c.value(rg.si, rg.r1 + r - 1, rg.c1 + col - 1) ?? 0;
  },
  XLOOKUP: (a, x, c) => {
    const look = S(c, a[0], x); if (isErr(look)) return look;
    const lr = c.ev(a[1], x), rr = c.ev(a[2], x); if (!isRange(lr) || !isRange(rr)) return ERR.value;
    const mode = optN(c, a[4], x, 0);
    const lg = c.rangeValues(clipRange(c, lr)), vertical = lg.length > 1 || lg[0].length === 1, list = vertical ? lg.map(r => r[0]) : lg[0];
    let i;
    if (mode === 0 || mode === 2) i = findIn(list, look, 0);
    else { // -1 exact or next smaller, 1 exact or next larger (any order)
      i = findIn(list, look, 0);
      if (i < 0) { let best = -1; list.forEach((v, k) => { if (v == null || typeof v !== typeof look) return; const cmp = cmpVals(v, look); if (mode < 0 ? cmp < 0 && (best < 0 || cmpVals(v, list[best]) > 0) : cmp > 0 && (best < 0 || cmpVals(v, list[best]) < 0)) best = k; }); i = best; }
    }
    if (i < 0) return a[3] && a[3].k !== 'blank' ? S(c, a[3], x) : ERR.na;
    return (vertical ? c.value(rr.si, rr.r1 + i, rr.c1) : c.value(rr.si, rr.r1, rr.c1 + i)) ?? 0;
  },

  TODAY: (a, x, c) => Math.floor(serialOf(new Date(c.now))),
  NOW: (a, x, c) => fixFloat(serialOf(new Date(c.now))),
  DATE: (a, x, c) => { const y = N(c, a[0], x), m = N(c, a[1], x), d = N(c, a[2], x); for (const v of [y, m, d]) if (isErr(v)) return v; const yy = y < 1900 ? y + 1900 : y; return Math.round(Date.UTC(yy, m - 1, d) / 86400000) + 25569; },
  TIME: (a, x, c) => { const hh = N(c, a[0], x), mm = N(c, a[1], x), ss = N(c, a[2], x); for (const v of [hh, mm, ss]) if (isErr(v)) return v; return fixFloat(((hh * 3600 + mm * 60 + ss) / 86400) % 1); },
  YEAR: (a, x, c) => { const n = N(c, a[0], x); return isErr(n) ? n : serialToDate(n).getUTCFullYear(); },
  MONTH: (a, x, c) => { const n = N(c, a[0], x); return isErr(n) ? n : serialToDate(n).getUTCMonth() + 1; },
  DAY: (a, x, c) => { const n = N(c, a[0], x); return isErr(n) ? n : serialToDate(n).getUTCDate(); },
  HOUR: (a, x, c) => { const n = N(c, a[0], x); return isErr(n) ? n : Math.floor(((n % 1) * 24) + 1e-9); },
  MINUTE: (a, x, c) => { const n = N(c, a[0], x); return isErr(n) ? n : Math.floor(((n % 1) * 1440 + 1e-7) % 60); },
  SECOND: (a, x, c) => { const n = N(c, a[0], x); return isErr(n) ? n : Math.round(((n % 1) * 86400) % 60) % 60; },
  WEEKDAY: (a, x, c) => { const n = N(c, a[0], x), t = optN(c, a[1], x, 1); if (isErr(n)) return n; const d = serialToDate(n).getUTCDay(); return t === 2 ? (d + 6) % 7 + 1 : t === 3 ? (d + 6) % 7 : d + 1; },
  EDATE: (a, x, c) => { const n = N(c, a[0], x), m = N(c, a[1], x); if (isErr(n)) return n; if (isErr(m)) return m; const d = serialToDate(n); const t = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + Math.trunc(m), 1)); const last = new Date(Date.UTC(t.getUTCFullYear(), t.getUTCMonth() + 1, 0)).getUTCDate(); t.setUTCDate(Math.min(d.getUTCDate(), last)); return dateToSerial(t); },
  EOMONTH: (a, x, c) => { const n = N(c, a[0], x), m = N(c, a[1], x); if (isErr(n)) return n; if (isErr(m)) return m; const d = serialToDate(n); return dateToSerial(new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + Math.trunc(m) + 1, 0))); },
  DAYS: (a, x, c) => { const e = N(c, a[0], x), s = N(c, a[1], x); if (isErr(e)) return e; if (isErr(s)) return s; return Math.floor(e) - Math.floor(s); },
  DATEDIF: (a, x, c) => {
    const s = N(c, a[0], x), e = N(c, a[1], x), u = T(c, a[2], x); for (const v of [s, e, u]) if (isErr(v)) return v;
    if (e < s) return ERR.num;
    const d1 = serialToDate(s), d2 = serialToDate(e);
    let months = (d2.getUTCFullYear() - d1.getUTCFullYear()) * 12 + d2.getUTCMonth() - d1.getUTCMonth();
    if (d2.getUTCDate() < d1.getUTCDate()) months--;
    switch (u.toUpperCase()) { case 'Y': return Math.floor(months / 12); case 'M': return months; case 'D': return Math.floor(e) - Math.floor(s);
      case 'YM': return months % 12; case 'MD': { let dd = d2.getUTCDate() - d1.getUTCDate(); if (dd < 0) dd += new Date(Date.UTC(d2.getUTCFullYear(), d2.getUTCMonth(), 0)).getUTCDate(); return dd; }
      case 'YD': { const t = new Date(Date.UTC(d2.getUTCFullYear(), d1.getUTCMonth(), d1.getUTCDate())); let dd = (dateToSerial(d2) - dateToSerial(t)); if (dd < 0) dd += 365; return dd; } }
    return ERR.num;
  },
  NETWORKDAYS: (a, x, c) => { let s = N(c, a[0], x), e = N(c, a[1], x); if (isErr(s)) return s; if (isErr(e)) return e; let sign = 1; if (e < s) { [s, e] = [e, s]; sign = -1; } let n = 0; for (let d = Math.floor(s); d <= Math.floor(e); d++) { const w = serialToDate(d).getUTCDay(); if (w !== 0 && w !== 6) n++; } return n * sign; },

  PMT: (a, x, c) => { const r = N(c, a[0], x), n = N(c, a[1], x), pv = N(c, a[2], x), fv = optN(c, a[3], x, 0), t = optN(c, a[4], x, 0); for (const v of [r, n, pv, fv, t]) if (isErr(v)) return v; if (n === 0) return ERR.num; if (r === 0) return -(pv + fv) / n; const f = Math.pow(1 + r, n); return fixFloat(-(r * (pv * f + fv)) / ((1 + r * t) * (f - 1))); },
  FV: (a, x, c) => { const r = N(c, a[0], x), n = N(c, a[1], x), pmt = N(c, a[2], x), pv = optN(c, a[3], x, 0), t = optN(c, a[4], x, 0); for (const v of [r, n, pmt, pv, t]) if (isErr(v)) return v; if (r === 0) return -(pv + pmt * n); const f = Math.pow(1 + r, n); return fixFloat(-(pv * f + pmt * (1 + r * t) * (f - 1) / r)); },
  PV: (a, x, c) => { const r = N(c, a[0], x), n = N(c, a[1], x), pmt = N(c, a[2], x), fv = optN(c, a[3], x, 0), t = optN(c, a[4], x, 0); for (const v of [r, n, pmt, fv, t]) if (isErr(v)) return v; if (r === 0) return -(fv + pmt * n); const f = Math.pow(1 + r, n); return fixFloat(-(fv + pmt * (1 + r * t) * (f - 1) / r) / f); },
  NPV: (a, x, c) => { const r = N(c, a[0], x); if (isErr(r)) return r; const v = nums(a.slice(1), x, c); if (isErr(v)) return v; return fixFloat(v.reduce((s, cf, i) => s + cf / Math.pow(1 + r, i + 1), 0)); },
};
FUNCS['STDEV.S'] = FUNCS.STDEV; FUNCS.STDEVP = FUNCS['STDEV.P']; FUNCS['VAR.S'] = FUNCS.VAR; FUNCS.VARP = FUNCS['VAR.P'];
FUNCS['RANK.EQ'] = FUNCS.RANK; FUNCS['MODE.SNGL'] = FUNCS.MODE; FUNCS.AVERAGEA = FUNCS.AVERAGE;
const FUNC_NAMES = Object.keys(FUNCS).sort();
// Functions newer than Excel 2007 must carry a prefix inside .xlsx files.
const XLFN = new Set(['XLOOKUP', 'IFS', 'SWITCH', 'CONCAT', 'TEXTJOIN', 'MAXIFS', 'MINIFS', 'STDEV.S', 'STDEV.P', 'VAR.S', 'VAR.P', 'CEILING.MATH', 'FLOOR.MATH', 'RANK.EQ', 'MODE.SNGL', 'DAYS', 'XOR', 'IFNA']);

/* ---------- moving references ---------- */
// Splits a formula into tokens and rewrites each reference; text, numbers and spaces are kept as typed.
function mapRefs(src, fn) {
  let toks;
  try { toks = tokenize(src); } catch { return src; }
  const out = [];
  for (let i = 0; i < toks.length; i++) {
    const t = toks[i];
    if (t.type === 'ref') {
      // a range: ref ":" ref
      const n1 = toks[i + 1], n2 = toks[i + 2];
      if (n1 && n1.type === 'colon' && n2 && n2.type === 'ref') {
        const r = fn({ kind: 'range', sheet: t.sheet, a: t, b: n2 });
        out.push(r == null ? t.text + ':' + n2.text : r);
        i += 2; continue;
      }
      const r = fn({ kind: 'ref', sheet: t.sheet, a: t });
      out.push(r == null ? t.text : r); continue;
    }
    if (t.type === 'cols' || t.type === 'rows') { const r = fn({ kind: t.type, sheet: t.sheet, t }); out.push(r == null ? t.text : r); continue; }
    out.push(t.text);
  }
  return out.join('');
}
const sheetPrefix = s => s == null ? '' : quoteSheet(s) + '!';
const fmtRef = (r, c, ar, ac) => (ac ? '$' : '') + colName(c) + (ar ? '$' : '') + (r + 1);
// Copying a formula: relative references move with it.
function shiftFormula(src, dr, dc) {
  return mapRefs(src, x => {
    const mv = t => {
      const r = t.ar ? t.r : t.r + dr, c = t.ac ? t.c : t.c + dc;
      return r < 0 || c < 0 || r >= MAX_ROWS || c >= MAX_COLS ? null : fmtRef(r, c, t.ar, t.ac);
    };
    if (x.kind === 'ref') { const s = mv(x.a); return s == null ? sheetPrefix(x.sheet) + '#REF!' : sheetPrefix(x.sheet) + s; }
    if (x.kind === 'range') { const s1 = mv(x.a), s2 = mv(x.b); return s1 == null || s2 == null ? sheetPrefix(x.sheet) + '#REF!' : sheetPrefix(x.sheet) + s1 + ':' + s2; }
    if (x.kind === 'cols') { const t = x.t; const c1 = t.a1 ? t.c1 : t.c1 + dc, c2 = t.a2 ? t.c2 : t.c2 + dc; return c1 < 0 || c2 < 0 ? '#REF!' : sheetPrefix(x.sheet) + t.a1 + colName(c1) + ':' + t.a2 + colName(c2); }
    if (x.kind === 'rows') { const t = x.t; const r1 = t.a1 ? t.r1 : t.r1 + dr, r2 = t.a2 ? t.r2 : t.r2 + dr; return r1 < 0 || r2 < 0 ? '#REF!' : sheetPrefix(x.sheet) + t.a1 + (r1 + 1) + ':' + t.a2 + (r2 + 1); }
    return null;
  });
}
// Inserting or deleting rows/columns: every reference into that sheet moves (absolute ones too).
// axis 'r' or 'c'; at = first index; n > 0 inserts n, n < 0 deletes -n.
function adjustFormula(src, ownSheet, targetSheet, axis, at, n) {
  const hits = name => (name == null ? ownSheet : name).toLowerCase() === targetSheet.toLowerCase();
  const moveIdx = i => n > 0 ? (i >= at ? i + n : i) : (i >= at - n ? i + n : i >= at ? null : i);
  return mapRefs(src, x => {
    if (!hits(x.sheet)) return null;
    const pre = sheetPrefix(x.sheet);
    if (x.kind === 'ref') {
      const t = x.a, r = axis === 'r' ? moveIdx(t.r) : t.r, c = axis === 'c' ? moveIdx(t.c) : t.c;
      return r == null || c == null ? pre + '#REF!' : pre + fmtRef(r, c, t.ar, t.ac);
    }
    if (x.kind === 'range') {
      const a = x.a, b = x.b;
      let lo = axis === 'r' ? Math.min(a.r, b.r) : Math.min(a.c, b.c), hi = axis === 'r' ? Math.max(a.r, b.r) : Math.max(a.c, b.c);
      if (n > 0) { if (lo >= at) lo += n; if (hi >= at) hi += n; }
      else {
        const d0 = at, d1 = at - n - 1;
        if (lo >= d0 && hi <= d1) return pre + '#REF!';
        const nlo = lo < d0 ? lo : lo > d1 ? lo + n : d0;
        const nhi = hi < d0 ? hi : hi > d1 ? hi + n : d0 - 1;
        lo = nlo; hi = Math.max(nlo, nhi);
      }
      const first = axis === 'r' ? { r: lo, c: Math.min(a.c, b.c) } : { r: Math.min(a.r, b.r), c: lo };
      const last = axis === 'r' ? { r: hi, c: Math.max(a.c, b.c) } : { r: Math.max(a.r, b.r), c: hi };
      return pre + fmtRef(first.r, first.c, a.ar, a.ac) + ':' + fmtRef(last.r, last.c, b.ar, b.ac);
    }
    if (x.kind === 'cols' && axis === 'c') { const t = x.t; const c1 = moveIdx(t.c1), c2 = moveIdx(t.c2); return c1 == null && c2 == null ? '#REF!' : pre + t.a1 + colName(c1 ?? at) + ':' + t.a2 + colName(c2 ?? Math.max(0, at - 1)); }
    if (x.kind === 'rows' && axis === 'r') { const t = x.t; const r1 = moveIdx(t.r1), r2 = moveIdx(t.r2); return r1 == null && r2 == null ? '#REF!' : pre + t.a1 + ((r1 ?? at) + 1) + ':' + t.a2 + ((r2 ?? Math.max(0, at - 1)) + 1); }
    return null;
  });
}
// Renaming a sheet: references by name follow it.
function renameSheetRefs(src, oldName, newName) {
  return mapRefs(src, x => {
    if (x.sheet == null || x.sheet.toLowerCase() !== oldName.toLowerCase()) return null;
    const body = x.kind === 'ref' ? fmtRef(x.a.r, x.a.c, x.a.ar, x.a.ac) : x.kind === 'range' ? fmtRef(x.a.r, x.a.c, x.a.ar, x.a.ac) + ':' + fmtRef(x.b.r, x.b.c, x.b.ar, x.b.ac) : x.t.text.replace(/^.*!/, '');
    return quoteSheet(newName) + '!' + body;
  });
}
// Formula text for a file: newer functions get Excel's "_xlfn." prefix.
function toFileFormula(src) {
  try {
    return tokenize(src).map(t => t.type === 'func' && XLFN.has(t.name) ? '_xlfn.' + t.name : t.text).join('');
  } catch { return src; }
}
