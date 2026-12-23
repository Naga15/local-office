/* Number formats (the same codes Excel uses, such as "#,##0.00" or "m/d/yyyy") and reading typed input. */

// Dates are day numbers, like Excel: 1 = 1 January 1900 (with Excel's famous non-existent 29 February 1900).
function serialToDate(n) {
  const ms = Math.round(((n < 61 ? n + 1 : n) - 25569) * 86400000);
  return new Date(ms);
}
function dateToSerial(d) {
  const s = d.getTime() / 86400000 + 25569;
  return s < 61 ? s - 1 : s;
}
const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
const DMY = (() => {   // does this computer write dates day-first?
  try { const parts = new Intl.DateTimeFormat(undefined, { year: 'numeric', month: '2-digit', day: '2-digit' }).formatToParts(new Date(2026, 10, 25)); return parts.findIndex(p => p.type === 'day') < parts.findIndex(p => p.type === 'month'); }
  catch { return false; }
})();
const DATE_FMT = DMY ? 'd/m/yyyy' : 'm/d/yyyy';

function formatGeneral(n) {
  if (!Number.isFinite(n)) return '#NUM!';
  if (n === 0) return '0';
  const a = Math.abs(n);
  if (a >= 1e11 || a < 1e-9) {
    let [m, e] = n.toExponential(5).split('e');
    m = m.replace(/\.?0+$/, '');
    const ex = parseInt(e, 10);
    return m + 'E' + (ex < 0 ? '-' : '+') + String(Math.abs(ex)).padStart(2, '0');
  }
  if (Number.isInteger(n)) return String(n);
  for (let p = 10; p > 1; p--) {
    const s = String(parseFloat(n.toPrecision(p)));
    if (s.replace('-', '').length <= 11) return s;
  }
  return String(Math.round(n));
}

/* ---------- formatting with a code ---------- */
const FMT_CACHE = new Map();
const COLORS = { black: '000000', blue: '0000FF', cyan: '00FFFF', green: '008000', magenta: 'FF00FF', red: 'FF0000', white: 'FFFFFF', yellow: 'FFFF00' };
function splitSections(code) {
  const out = []; let cur = '', q = false, br = false;
  for (let i = 0; i < code.length; i++) {
    const ch = code[i];
    if (ch === '"' && !br) q = !q;
    else if (ch === '[' && !q) br = true;
    else if (ch === ']' && !q) br = false;
    else if (ch === '\\' && !q && !br) { cur += ch + (code[++i] || ''); continue; }
    if (ch === ';' && !q && !br) { out.push(cur); cur = ''; continue; }
    cur += ch;
  }
  out.push(cur);
  return out;
}
// One section -> a list of tokens: {t:'lit', s} | {t:'num', ...} | date parts
function compileSection(sec) {
  const toks = []; let color = null, cond = null, i = 0, isDate = false, isText = false, elapsed = false;
  while (i < sec.length) {
    const ch = sec[i], rest = sec.slice(i);
    let m;
    if (ch === '"') { const j = sec.indexOf('"', i + 1); toks.push({ t: 'lit', s: sec.slice(i + 1, j < 0 ? sec.length : j) }); i = j < 0 ? sec.length : j + 1; continue; }
    if (ch === '\\') { toks.push({ t: 'lit', s: sec[i + 1] || '' }); i += 2; continue; }
    if (ch === '[') {
      const j = sec.indexOf(']', i), inner = sec.slice(i + 1, j < 0 ? sec.length : j); i = j < 0 ? sec.length : j + 1;
      if (COLORS[inner.toLowerCase()]) color = COLORS[inner.toLowerCase()];
      else if ((m = /^\$([^-\]]*)/.exec(inner))) toks.push({ t: 'lit', s: m[1] });
      else if ((m = /^(<=|>=|<>|<|>|=)(-?[\d.]+)$/.exec(inner))) cond = { op: m[1], v: parseFloat(m[2]) };
      else if (/^h+$|^m+$|^s+$/i.test(inner)) { toks.push({ t: 'el', u: inner[0].toLowerCase(), n: inner.length }); isDate = true; elapsed = true; }
      continue;
    }
    if (ch === '_') { toks.push({ t: 'lit', s: ' ' }); i += 2; continue; }
    if (ch === '*') { i += 2; continue; }
    if (ch === '@') { toks.push({ t: 'text' }); isText = true; i++; continue; }
    if ((m = /^(AM\/PM|A\/P)/i.exec(rest))) { toks.push({ t: 'ampm', s: m[0] }); isDate = true; i += m[0].length; continue; }
    if ((m = /^(y+|m+|d+|h+|s+)/i.exec(rest))) { toks.push({ t: 'd', u: m[0][0].toLowerCase(), n: m[0].length }); isDate = true; i += m[0].length; continue; }
    if ((m = /^[0#?.,%Ee+\-]/.exec(rest)) && /[0#?]/.test(sec)) {
      // the number part: a run of placeholders, separators and the exponent
      const nm = /^[0#?,.]*(?:[Ee][+-][0#]+)?[0#?,.]*/.exec(rest);
      if (nm && nm[0] && /[0#?]/.test(nm[0])) { toks.push({ t: 'num', p: nm[0] }); i += nm[0].length; continue; }
      if (ch === '%') { toks.push({ t: 'pct' }); i++; continue; }
      toks.push({ t: 'lit', s: ch }); i++; continue;
    }
    if (ch === '%') { toks.push({ t: 'pct' }); i++; continue; }
    toks.push({ t: 'lit', s: ch }); i++;
  }
  // "m" next to hours or seconds means minutes
  if (isDate) {
    const dt = toks.filter(x => x.t === 'd' || x.t === 'el');
    dt.forEach((x, k) => {
      if (x.u !== 'm') return;
      const prev = dt[k - 1], next = dt[k + 1];
      if ((prev && prev.u === 'h') || (next && next.u === 's')) x.u = 'M';
    });
  }
  const hasNum = toks.some(x => x.t === 'num');
  return { toks, color, cond, isDate: isDate && !hasNum, isText, hasNum, elapsed, ampm: toks.some(x => x.t === 'ampm') };
}
function compileFormat(code) {
  if (FMT_CACHE.has(code)) return FMT_CACHE.get(code);
  const secs = splitSections(code).map(compileSection);
  FMT_CACHE.set(code, secs);
  return secs;
}
function groupThousands(intStr) { return intStr.replace(/\B(?=(\d{3})+(?!\d))/g, ','); }
function formatNumberPart(v, p, pctCount) {
  let x = Math.abs(v) * Math.pow(100, pctCount);
  const em = /([Ee])([+-])([0#]+)/.exec(p);
  if (em) {
    const mant = p.slice(0, em.index), dec = (mant.split('.')[1] || '').length;
    let exp = x === 0 ? 0 : Math.floor(Math.log10(x)), m = x === 0 ? 0 : x / Math.pow(10, exp);
    if (+m.toFixed(dec) >= 10) { m /= 10; exp++; }
    return m.toFixed(dec) + 'E' + (exp < 0 ? '-' : em[2] === '+' ? '+' : '') + String(Math.abs(exp)).padStart(em[3].length, '0');
  }
  let body = p;
  while (body.endsWith(',')) { x /= 1000; body = body.slice(0, -1); }   // trailing commas scale by thousands
  const [ip, fp = ''] = body.split('.');
  const thousands = ip.includes(',');
  const minInt = (ip.match(/0/g) || []).length, req = (fp.match(/0/g) || []).length, opt = (fp.match(/[#?]/g) || []).length;
  const dec = req + opt;
  let s = x.toFixed(dec);
  let [i, f = ''] = s.split('.');
  if (opt) { let k = f.length; while (k > req && f[k - 1] === '0') k--; f = f.slice(0, k); }
  if (i === '0' && minInt === 0) i = '';
  i = i.padStart(minInt, '0');
  if (thousands) i = groupThousands(i);
  return i + (f.length ? '.' + f : '');
}
function formatDatePart(v, sec) {
  const d = serialToDate(v);
  const secsAll = Math.round(((v % 1) + 1) % 1 * 86400);
  let H = Math.floor(secsAll / 3600) % 24, Mi = Math.floor(secsAll / 60) % 60, Se = secsAll % 60;
  if (secsAll >= 86400) { H = 0; Mi = 0; Se = 0; }
  const day = secsAll >= 86400 ? new Date(d.getTime() + 86400000) : d;
  const Y = day.getUTCFullYear(), Mo = day.getUTCMonth(), D = day.getUTCDate(), W = day.getUTCDay();
  let out = '';
  for (const t of sec.toks) {
    if (t.t === 'lit') out += t.s;
    else if (t.t === 'ampm') out += t.s.length > 3 ? (H < 12 ? 'AM' : 'PM') : (H < 12 ? 'A' : 'P');
    else if (t.t === 'el') { const total = v * (t.u === 'h' ? 24 : t.u === 'm' ? 1440 : 86400); out += String(Math.floor(total + 1e-9)).padStart(t.n, '0'); }
    else if (t.t === 'd') {
      switch (t.u) {
        case 'y': out += t.n <= 2 ? String(Y % 100).padStart(2, '0') : String(Y); break;
        case 'm': out += t.n === 1 ? Mo + 1 : t.n === 2 ? String(Mo + 1).padStart(2, '0') : t.n === 3 ? MONTHS[Mo].slice(0, 3) : t.n === 5 ? MONTHS[Mo][0] : MONTHS[Mo]; break;
        case 'd': out += t.n === 1 ? D : t.n === 2 ? String(D).padStart(2, '0') : t.n === 3 ? DAYS[W].slice(0, 3) : DAYS[W]; break;
        case 'h': { const hh = sec.ampm ? (H % 12 || 12) : H; out += t.n >= 2 ? String(hh).padStart(2, '0') : hh; break; }
        case 'M': out += t.n >= 2 ? String(Mi).padStart(2, '0') : Mi; break;
        case 's': out += t.n >= 2 ? String(Se).padStart(2, '0') : Se; break;
      }
    }
  }
  return out;
}
// -> {text, color}
function formatValue(v, code) {
  if (v == null) return { text: '' };
  if (isErr(v)) return { text: v.code };
  if (typeof v === 'boolean') return { text: v ? 'TRUE' : 'FALSE' };
  if (!code || /^general$/i.test(code)) return { text: typeof v === 'number' ? formatGeneral(v) : String(v) };
  const secs = compileFormat(code);
  if (typeof v === 'string') {
    const ts = secs.length >= 4 ? secs[3] : secs.find(s => s.isText);
    if (!ts) return { text: v };
    return { text: ts.toks.map(t => t.t === 'text' ? v : t.t === 'lit' ? t.s : '').join(''), color: ts.color };
  }
  if (!Number.isFinite(v)) return { text: '#NUM!' };
  let sec = secs[0], val = v;
  const hasCond = secs.some(s => s.cond);
  if (hasCond) {
    const test = s => !s.cond || ({ '<': v < s.cond.v, '>': v > s.cond.v, '=': v === s.cond.v, '<=': v <= s.cond.v, '>=': v >= s.cond.v, '<>': v !== s.cond.v })[s.cond.op];
    sec = secs.find(test) || secs[secs.length - 1];
    if (sec !== secs[0] && v < 0) val = Math.abs(v);
  } else if (v < 0 && secs.length >= 2 && !secs[1].isText) { sec = secs[1]; val = -v; }
  else if (v === 0 && secs.length >= 3 && !secs[2].isText) sec = secs[2];
  if (sec.isText && !sec.hasNum) return { text: sec.toks.map(t => t.t === 'lit' ? t.s : t.t === 'text' ? formatGeneral(v) : '').join(''), color: sec.color };
  if (sec.isDate) {
    if (val < 0 && !sec.elapsed) return { text: '#'.repeat(8) };
    return { text: formatDatePart(val, sec), color: sec.color };
  }
  if (!sec.hasNum) {
    const lit = sec.toks.map(t => t.t === 'lit' ? t.s : t.t === 'pct' ? '%' : '').join('');
    return { text: (val < 0 && sec === secs[0] ? '-' : '') + lit, color: sec.color };
  }
  const pct = sec.toks.filter(t => t.t === 'pct').length;
  let out = '', numDone = false;
  const negSign = val < 0 && sec === secs[0];
  for (const t of sec.toks) {
    if (t.t === 'lit') out += t.s;
    else if (t.t === 'pct') out += '%';
    else if (t.t === 'num' && !numDone) { out += formatNumberPart(val, t.p, pct); numDone = true; }
    else if (t.t === 'text') out += String(v);
  }
  if (negSign) {
    const roundedZero = !/[1-9]/.test(out);
    if (!roundedZero) out = '-' + out;
  }
  return { text: out, color: sec.color };
}
const isDateFormat = code => !!code && !/^general$/i.test(code) && compileFormat(code)[0].isDate;

/* ---------- reading what someone types ---------- */
const CURRENCY = '$€£¥₹';
function parseInputNumber(s) {
  s = String(s).trim();
  if (!s) return null;
  let neg = false;
  if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1).trim(); }
  if (/^[-+]/.test(s)) { neg = s[0] === '-' ? !neg : neg; s = s.slice(1).trim(); }
  if (CURRENCY.includes(s[0])) s = s.slice(1).trim();
  else if (CURRENCY.includes(s[s.length - 1])) s = s.slice(0, -1).trim();
  if (/^[-+]/.test(s)) { neg = s[0] === '-' ? !neg : neg; s = s.slice(1); }
  let pct = false;
  if (s.endsWith('%')) { pct = true; s = s.slice(0, -1).trim(); }
  if (!/^(\d{1,3}(,\d{3})+|\d+)?(\.\d*)?([eE][-+]?\d+)?$/.test(s) || !/\d/.test(s)) return null;
  let n = parseFloat(s.replace(/,/g, ''));
  if (!Number.isFinite(n)) return null;
  if (pct) n /= 100;
  return fixFloatN(neg ? -n : n);
}
const fixFloatN = v => Math.abs(v) < 1e15 && v !== 0 ? parseFloat(v.toPrecision(15)) : v;
function monthIndex(s) { s = s.toLowerCase(); const i = MONTHS.findIndex(m => m.toLowerCase().startsWith(s.slice(0, 3)) && m.toLowerCase().startsWith(s)); return s.length >= 3 ? i : -1; }
function parseTimePart(s) {
  const m = /^(\d{1,2}):(\d{2})(?::(\d{2})(\.\d+)?)?\s*(am|pm|a|p)?$/i.exec(s.trim());
  if (!m) return null;
  let hh = +m[1]; const mm = +m[2], ss = m[3] ? +m[3] + (m[4] ? parseFloat(m[4]) : 0) : 0;
  if (mm > 59 || ss >= 60) return null;
  if (m[5]) { if (hh < 1 || hh > 12) return null; hh = hh % 12 + (/^p/i.test(m[5]) ? 12 : 0); }
  else if (hh > 23) return null;
  return { frac: (hh * 3600 + mm * 60 + ss) / 86400, fmt: m[5] ? (m[3] ? 'h:mm:ss AM/PM' : 'h:mm AM/PM') : (m[3] ? 'h:mm:ss' : 'h:mm') };
}
function validYMD(y, mo, d) { if (mo < 1 || mo > 12 || d < 1) return false; return d <= new Date(Date.UTC(y, mo, 0)).getUTCDate(); }
const ymdSerial = (y, mo, d) => dateToSerial(new Date(Date.UTC(y, mo - 1, d)));
// -> {value, fmt} or null
function parseInputDate(s) {
  s = String(s).trim();
  if (!s || s.length > 40) return null;
  let m, time = null;
  const tm = /^(.*?)[ T](\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?\s*(?:am|pm|a|p)?)$/i.exec(s);
  if (tm && /\d/.test(tm[1]) && /[-/.\s,a-z]/i.test(tm[1])) { time = parseTimePart(tm[2]); if (time) s = tm[1].trim().replace(/,$/, ''); }
  const year = new Date().getFullYear();
  let y, mo, d, fmt;
  if ((m = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/.exec(s))) { y = +m[1]; mo = +m[2]; d = +m[3]; fmt = 'yyyy-mm-dd'; }
  else if ((m = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2}|\d{4})$/.exec(s))) {
    y = +m[3]; if (y < 100) y += y < 30 ? 2000 : 1900;
    [mo, d] = DMY ? [+m[2], +m[1]] : [+m[1], +m[2]];
    if (!validYMD(y, mo, d) && validYMD(y, d, mo)) [mo, d] = [d, mo];
    fmt = DATE_FMT;
  }
  else if ((m = /^(\d{1,2})\/(\d{1,2})$/.exec(s))) { y = year; [mo, d] = DMY ? [+m[2], +m[1]] : [+m[1], +m[2]]; fmt = DMY ? 'd-mmm' : 'mmm d'; }
  else if ((m = /^([A-Za-z]{3,9})\.?\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(\d{4})$/.exec(s))) { mo = monthIndex(m[1]) + 1; d = +m[2]; y = +m[3]; fmt = 'mmm d, yyyy'; }
  else if ((m = /^(\d{1,2})(?:st|nd|rd|th)?\s+([A-Za-z]{3,9})\.?,?\s+(\d{4})$/.exec(s))) { mo = monthIndex(m[2]) + 1; d = +m[1]; y = +m[3]; fmt = 'd mmm yyyy'; }
  else if ((m = /^(\d{1,2})-([A-Za-z]{3,9})-(\d{2}|\d{4})$/.exec(s))) { mo = monthIndex(m[2]) + 1; d = +m[1]; y = +m[3]; if (y < 100) y += 2000; fmt = 'd-mmm-yy'; }
  else if (!time && (time = parseTimePart(s))) return { value: fixFloatN(time.frac), fmt: time.fmt };
  else return null;
  if (!y || !mo || !validYMD(y, mo, d) || y < 1900 || y > 9999) return null;
  const serial = ymdSerial(y, mo, d);
  if (time) return { value: fixFloatN(serial + time.frac), fmt: (fmt === 'yyyy-mm-dd' ? 'yyyy-mm-dd' : DATE_FMT) + ' ' + time.fmt.replace(':ss', '') };
  return { value: serial, fmt };
}
// What a typed entry becomes: {v} for a value, {f} for a formula, plus a format when the typing implies one.
function parseInput(text) {
  if (text == null) return { v: null };
  const s = String(text);
  if (s === '') return { v: null };
  if (s[0] === "'") return { v: s.slice(1), text: true };
  if (s[0] === '=' && s.length > 1) return { f: s.slice(1).trim() };
  const t = s.trim();
  if (/^(true|false)$/i.test(t)) return { v: /^true$/i.test(t) };
  const n = parseInputNumber(t);
  if (n != null) {
    let fmt = null;
    const dec = (/\.(\d+)/.exec(t.replace(/%$/, '')) || [, ''])[1].length;
    if (/%\s*\)?$/.test(t)) fmt = dec ? '0.' + '0'.repeat(Math.min(dec, 4)) + '%' : '0%';
    else if (/^[-+(]?\s*[$€£¥₹]|[$€£¥₹]\s*\)?$/.test(t)) { const sym = (/[$€£¥₹]/.exec(t) || ['$'])[0]; fmt = sym + '#,##0' + (dec ? '.00' : ''); }
    else if (/\d,\d{3}/.test(t)) fmt = '#,##0' + (dec ? '.' + '0'.repeat(Math.min(dec, 4)) : '');
    else if (/^[-+]?0\d/.test(t) && !/\./.test(t)) fmt = null;
    return fmt ? { v: n, fmt } : { v: n };
  }
  const d = parseInputDate(t);
  if (d) return { v: d.value, fmt: d.fmt };
  return { v: s };
}
// The text to show in the edit box for a stored value.
function editText(cell, fmt) {
  if (!cell) return '';
  if (cell.f != null) return '=' + cell.f;
  const v = cell.v;
  if (v == null) return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v === 'number') {
    if (fmt && isDateFormat(fmt)) {
      const hasTime = /[hs]|AM\/PM/i.test(fmt.replace(/"[^"]*"/g, '')), hasDate = /[yd]/i.test(fmt.replace(/"[^"]*"/g, '')) || /m{3,}|^m|\/m/i.test(fmt);
      if (hasDate && hasTime) return formatValue(v, (DMY ? 'd/m/yyyy' : 'm/d/yyyy') + ' h:mm:ss AM/PM').text.replace(/:00 /, ' ');
      if (hasTime && !hasDate) return formatValue(v, 'h:mm:ss AM/PM').text.replace(/:00 /, ' ');
      return formatValue(v, DMY ? 'd/m/yyyy' : 'm/d/yyyy').text;
    }
    if (fmt && /%/.test(fmt.replace(/"[^"]*"/g, ''))) return formatGeneral(fixFloatN(v * 100)) + '%';
    return formatGeneral(v);
  }
  const s = String(v);
  return cell.textForced || parseInputNumber(s) != null || /^(true|false)$/i.test(s) || /^=/.test(s) ? "'" + s : s;
}
// More or fewer decimal places for a format code.
function stepDecimals(code, value, d) {
  if (!code || /^general$/i.test(code)) {
    const cur = typeof value === 'number' ? ((formatGeneral(value).split('.')[1] || '').length) : 0;
    const n = Math.max(0, cur + d);
    return n ? '0.' + '0'.repeat(n) : '0';
  }
  if (isDateFormat(code)) return code;
  return splitSections(code).map(sec => {
    const kept = [];   // quoted text, escapes and [..] parts are left alone
    const masked = sec.replace(/"[^"]*"|\\.|\[[^\]]*\]/g, m => { kept.push(m); return '\u0000' + (kept.length - 1) + '\u0000'; });
    const out = masked.replace(/([0#?][0#?,]*)(?:\.([0#?]*))?/, (m, ip, fp = '') => { const n = Math.max(0, fp.length + d); return ip + (n ? '.' + '0'.repeat(n) : ''); });
    return out.replace(/\u0000(\d+)\u0000/g, (m, i) => kept[+i]);
  }).join(';');
}
const NUM_FORMATS = [
  ['General', 'General', 'Automatic'],
  ['#,##0.00', 'Number', '1,234.56'],
  ['$#,##0.00', 'Currency ($)', '$1,234.56'],
  ['€#,##0.00', 'Currency (€)', '€1,234.56'],
  ['£#,##0.00', 'Currency (£)', '£1,234.56'],
  ['₹#,##0.00', 'Currency (₹)', '₹1,234.56'],
  ['0.00%', 'Percent', '12.34%'],
  ['0.00E+00', 'Scientific', '1.23E+03'],
  [DATE_FMT, 'Date', DMY ? '25/12/2026' : '12/25/2026'],
  ['mmmm d, yyyy', 'Long date', 'December 25, 2026'],
  ['h:mm AM/PM', 'Time', '3:45 PM'],
  [DATE_FMT + ' h:mm', 'Date and time', DMY ? '25/12/2026 15:45' : '12/25/2026 15:45'],
  ['@', 'Plain text', 'Shown as typed'],
];
