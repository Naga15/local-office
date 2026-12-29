/* Local Sheets: a spreadsheet that opens and saves Excel (.xlsx) and CSV files, all on this computer. */
const APP = 'sheets', NAME = 'Local Sheets', VERSION = '1.2.0';
const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const XLSX_TYPES = [{ description: 'Excel workbook', accept: { [XLSX_MIME]: ['.xlsx'] } }];
const CSV_TYPES = [{ description: 'CSV file', accept: { 'text/csv': ['.csv'] } }];
const OPEN_TYPES = [{ description: 'Spreadsheets', accept: { [XLSX_MIME]: ['.xlsx'], 'application/vnd.oasis.opendocument.spreadsheet': ['.ods'], 'application/vnd.ms-excel.sheet.macroEnabled.12': ['.xlsm'], 'text/csv': ['.csv'], 'text/tab-separated-values': ['.tsv'], 'text/plain': ['.txt'] } }];
const FONTS = ['Calibri', 'Arial', 'Aptos', 'Cambria', 'Georgia', 'Times New Roman', 'Verdana', 'Tahoma', 'Trebuchet MS', 'Segoe UI', 'Courier New', 'Consolas'];
const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72];
const ZOOMS = [0.5, 0.67, 0.75, 0.9, 1, 1.1, 1.25, 1.5, 1.75, 2];
const kbd = $('#kbd'), cellEd = $('#cellEd'), fx = $('#fx'), nameBox = $('#nameBox'), chartLayer = $('#chartLayer'), chartInner = $('#chartInner');

/* ====================================================================================
   UNDO: each step remembers the cells and sheet settings it changed (or, for big changes
   like inserting rows, the whole workbook). Cell objects are never changed in place.
   ==================================================================================== */
const UNDO = [], REDO = [];
let TX = null;
const selState = () => ({ si: book.active, ar: ST.ar, ac: ST.ac, er: ST.er, ec: ST.ec, cr: ST.cr, cc: ST.cc });
function metaOf(s) {
  return { colW: new Map(s.colW), rowH: new Map(s.rowH), defW: s.defW, defH: s.defH, merges: s.merges.map(m => ({ ...m })), freeze: { ...s.freeze },
    charts: s.charts.map(ch => ({ ...ch, src: { ...ch.src } })), manualRows: new Set(s.manualRows || []) };
}
function applyMeta(s, m) {
  s.colW = new Map(m.colW); s.rowH = new Map(m.rowH); s.defW = m.defW; s.defH = m.defH; s.merges = m.merges.map(x => ({ ...x }));
  s.freeze = { ...m.freeze }; s.charts = m.charts.map(ch => ({ ...ch, src: { ...ch.src } })); s.manualRows = new Set(m.manualRows);
}
function snapBook() { return { sheets: book.sheets.map(s => ({ name: s.name, cells: new Map(s.cells), meta: metaOf(s), view: s._view })), styles: book.styles.slice(), active: book.active }; }
function restoreSnap(snap) {
  book.sheets = snap.sheets.map(x => { const s = newSheet(x.name); s.cells = new Map(x.cells); applyMeta(s, x.meta); s._view = x.view; return s; });
  if (snap.styles.length > book.styles.length) book.styles = snap.styles.slice();   // styles are only ever added, so the longer list is right
  book.active = clamp(snap.active, 0, book.sheets.length - 1);
}
// Sets a cell (null clears it). Records the old cell for undo.
function putCell(si, r, c, cell) {
  const s = book.sheets[si], k = cellKey(r, c), old = s.cells.get(k);
  if (TX && !TX.book) { const tk = si + '|' + k; if (!TX.cells.has(tk)) TX.cells.set(tk, old); }
  if (!cell || (cell.v == null && cell.f == null && !cell.s)) { s.cells.delete(k); return; }
  const x = {};
  if (cell.f != null) x.f = cell.f; else if (cell.v != null) x.v = cell.v;
  if (cell.s) x.s = cell.s;
  if (cell.f != null && cell.cv !== undefined && old && old.f === cell.f) x.cv = cell.cv;
  if (cell.textForced && typeof x.v === 'string') x.textForced = true;
  s.cells.set(k, x);
}
function recMeta(si) { if (TX && !TX.book && !TX.meta.has(si)) TX.meta.set(si, metaOf(book.sheets[si])); }
// Runs one change as one undo step. fn may return false to say nothing happened.
function act(label, fn, { full = false } = {}) {
  if (TX) return fn();
  TX = { label, cells: new Map(), meta: new Map(), book: full ? snapBook() : null, sel: selState() };
  let res, err = null;
  try { res = fn(); } catch (e) { err = e; }
  const tx = TX; TX = null;
  if (!(res === false && tx.book) && finishTx(tx)) afterChange(tx.keepClip);
  if (err) throw err;
  return res;
}
function finishTx(tx) {
  if (tx.book) tx.bookAfter = snapBook();
  else {
    for (const [k, before] of tx.cells) { const i = k.indexOf('|'), s = book.sheets[+k.slice(0, i)]; if (s && s.cells.get(k.slice(i + 1)) === before) tx.cells.delete(k); }
    if (!tx.cells.size && !tx.meta.size) return false;
    tx.cellsAfter = new Map([...tx.cells.keys()].map(k => { const i = k.indexOf('|'); return [k, book.sheets[+k.slice(0, i)].cells.get(k.slice(i + 1))]; }));
    tx.metaAfter = new Map([...tx.meta.keys()].map(si => [si, metaOf(book.sheets[si])]));
  }
  tx.selAfter = selState();
  UNDO.push(tx); if (UNDO.length > 300) UNDO.shift();
  REDO.length = 0;
  return true;
}
function applyTx(tx, after) {
  if (tx.book) restoreSnap(after ? tx.bookAfter : tx.book);
  else {
    for (const [k, before] of tx.cells) {
      const i = k.indexOf('|'), s = book.sheets[+k.slice(0, i)], key = k.slice(i + 1), v = after ? tx.cellsAfter.get(k) : before;
      if (v) s.cells.set(key, v); else s.cells.delete(key);
    }
    for (const [si, m] of tx.meta) applyMeta(book.sheets[si], after ? tx.metaAfter.get(si) : m);
  }
  const sel = after ? tx.selAfter : tx.sel;
  book.active = clamp(sel.si, 0, book.sheets.length - 1);
  Object.assign(ST, { ar: sel.ar, ac: sel.ac, er: sel.er, ec: sel.ec, cr: sel.cr, cc: sel.cc });
}
function undo() {
  if (E) cancelEdit();
  const tx = UNDO.pop(); if (!tx) return;
  applyTx(tx, false); REDO.push(tx); afterHistory();
}
function redo() {
  if (E) cancelEdit();
  const tx = REDO.pop(); if (!tx) return;
  applyTx(tx, true); UNDO.push(tx); afterHistory();
}
function afterHistory() { ST.clip = null; ST.chartSel = null; renderTabs(); afterChange(); scrollToCell(ST.cr, ST.cc); }
function afterChange(keepClip) {
  calc.recalc();
  ST.dirty = true;
  if (!keepClip) ST.clip = null;
  if (ST.findHits) ST.findHits = null;
  updateSpacer(); render(); renderCharts(true); updateUI(); updateSaveState(); scheduleDraft();
}

/* ====================================================================================
   SELECTION AND SCROLLING
   ==================================================================================== */
function updateSpacer() {
  const s = cur(), ext = sheetExtent(s);
  let needR = ext.r + 40, needC = ext.c + 8;
  for (const ch of s.charts) { needR = Math.max(needR, rowAt(ch.y + ch.h) + 5); needC = Math.max(needC, colAt(ch.x + ch.w) + 3); }
  ST.nRows = clamp(Math.max(ST.nRows, needR, ST.cr + 20), 1, MAX_ROWS);
  ST.nCols = clamp(Math.max(ST.nCols, needC, ST.cc + 5), 1, MAX_COLS);
  const Z = ST.zoom;
  spacer.style.width = Math.ceil((headW() + colX(ST.nCols)) * Z) + 'px';
  spacer.style.height = Math.ceil((HH + rowY(ST.nRows)) * Z) + 'px';
}
function growTo(r, c) {
  let grew = false;
  if (r >= ST.nRows - 10) { ST.nRows = Math.min(MAX_ROWS, r + 60); grew = true; }
  if (c >= ST.nCols - 3) { ST.nCols = Math.min(MAX_COLS, c + 10); grew = true; }
  if (grew) updateSpacer();
}
function scrollToCell(r, c) {
  const P = view(), Z = ST.zoom;
  if (c >= P.fc && c < MAX_COLS) {
    const lo = colX(c) - P.FW, hi = colX(c + 1) - (P.VW - P.HW);
    let sx = P.sx;
    if (sx > lo) sx = lo; else if (sx < hi) sx = Math.min(lo, hi);
    if (Math.abs(sx - P.sx) > 0.5) scroller.scrollLeft = Math.max(0, sx * Z);
  }
  if (r >= P.fr && r < MAX_ROWS) {
    const lo = rowY(r) - P.FH, hi = rowY(r + 1) - (P.VH - HH);
    let sy = P.sy;
    if (sy > lo) sy = lo; else if (sy < hi) sy = Math.min(lo, hi);
    if (Math.abs(sy - P.sy) > 0.5) scroller.scrollTop = Math.max(0, sy * Z);
  }
  render();
}
function setActive(r, c, noScroll) {
  r = clamp(r, 0, MAX_ROWS - 1); c = clamp(c, 0, MAX_COLS - 1);
  const m = mergeAt(r, c); if (m) { r = m.r1; c = m.c1; }
  ST.ar = ST.er = ST.cr = r; ST.ac = ST.ec = ST.cc = c;
  ST.chartSel = null;
  growTo(r, c);
  if (!noScroll) scrollToCell(r, c);
  selChanged();
}
function extendTo(r, c) {
  ST.er = clamp(r, 0, MAX_ROWS - 1); ST.ec = clamp(c, 0, MAX_COLS - 1);
  growTo(ST.er, ST.ec); scrollToCell(ST.er, ST.ec); selChanged();
}
function selectRange(rg, active) {
  ST.ar = rg.r1; ST.ac = rg.c1; ST.er = rg.r2; ST.ec = rg.c2;
  ST.cr = active ? active.r : rg.r1; ST.cc = active ? active.c : rg.c1;
  growTo(Math.min(rg.r2, ST.nRows + 100), Math.min(rg.c2, ST.nCols + 20)); selChanged();
}
function selectAll() { if (E && !commitEdit()) return; ST.ar = ST.ac = 0; ST.er = MAX_ROWS - 1; ST.ec = MAX_COLS - 1; selChanged(); }
function selChanged() { render(); updateUI(); renderCharts(false); }
function jumpEdge(r, c, dr, dc) {
  const s = cur(), filled = (r, c) => hasVal(s.cells.get(cellKey(r, c))), ext = sheetExtent(s);
  const inb = (r, c) => r >= 0 && c >= 0 && r < MAX_ROWS && c < MAX_COLS;
  let nr = r + dr, nc = c + dc;
  if (!inb(nr, nc)) return [r, c];
  if (filled(r, c) && filled(nr, nc)) {
    while (inb(nr + dr, nc + dc) && filled(nr + dr, nc + dc)) { nr += dr; nc += dc; }
    return [nr, nc];
  }
  while (inb(nr, nc) && !filled(nr, nc)) {
    if ((dr > 0 && nr > ext.r) || (dc > 0 && nc > ext.c)) return [dr > 0 ? MAX_ROWS - 1 : r, dc > 0 ? MAX_COLS - 1 : c];
    nr += dr; nc += dc;
  }
  return [clamp(nr, 0, MAX_ROWS - 1), clamp(nc, 0, MAX_COLS - 1)];
}
function moveSel(dr, dc, extend, jump) {
  let r = extend ? ST.er : ST.cr, c = extend ? ST.ec : ST.cc;
  if (jump) [r, c] = jumpEdge(r, c, dr, dc);
  else {
    if (!extend) { const m = mergeAt(r, c); if (m) { if (dr > 0) r = m.r2; if (dc > 0) c = m.c2; } }
    r += dr; c += dc;
  }
  r = clamp(r, 0, MAX_ROWS - 1); c = clamp(c, 0, MAX_COLS - 1);
  if (extend) extendTo(r, c); else setActive(r, c);
}
// Enter/Tab inside a selection of several cells moves the active cell within it.
function moveInSel(dr, dc) {
  const rg = selRange();
  if (isSingle(rg)) return moveSel(dr, dc);
  let r = ST.cr, c = ST.cc;
  const m = mergeAt(r, c);
  if (dr) {
    r = dr > 0 ? (m ? m.r2 : r) + 1 : r - 1;
    if (r > rg.r2) { r = rg.r1; c = c + 1 > rg.c2 ? rg.c1 : c + 1; } else if (r < rg.r1) { r = rg.r2; c = c - 1 < rg.c1 ? rg.c2 : c - 1; }
  } else {
    c = dc > 0 ? (m ? m.c2 : c) + 1 : c - 1;
    if (c > rg.c2) { c = rg.c1; r = r + 1 > rg.r2 ? rg.r1 : r + 1; } else if (c < rg.c1) { c = rg.c2; r = r - 1 < rg.r1 ? rg.r2 : r - 1; }
  }
  const m2 = mergeAt(r, c); if (m2) { r = m2.r1; c = m2.c1; }
  ST.cr = r; ST.cc = c; scrollToCell(r, c); selChanged();
}
// The part of a range that holds data (so a whole column does not mean a million rows).
function usedPart(rg, s = cur()) {
  const ext = sheetExtent(s);
  return { r1: rg.r1, c1: rg.c1, r2: Math.max(rg.r1, Math.min(rg.r2, ext.r)), c2: Math.max(rg.c1, Math.min(rg.c2, ext.c)) };
}
function formatRange() {
  const rg = selRange(), ext = sheetExtent(cur()), P = view();
  let { r1, c1, r2, c2 } = rg;
  if (r2 - r1 > 5000) r2 = Math.max(r1, Math.min(r2, Math.max(ext.r, P.rB)));
  if (c2 - c1 > 400) c2 = Math.max(c1, Math.min(c2, Math.max(ext.c, P.cB)));
  return { r1, c1, r2, c2 };
}
function cellsIn(s, rg) {
  const out = [], area = (rg.r2 - rg.r1 + 1) * (rg.c2 - rg.c1 + 1);
  if (area <= 20000) {
    for (let r = rg.r1; r <= rg.r2; r++) for (let c = rg.c1; c <= rg.c2; c++) { const cell = s.cells.get(cellKey(r, c)); if (cell) out.push([r, c, cell]); }
  } else {
    for (const [k, cell] of s.cells) { const i = k.indexOf(','), r = +k.slice(0, i), c = +k.slice(i + 1); if (r >= rg.r1 && r <= rg.r2 && c >= rg.c1 && c <= rg.c2) out.push([r, c, cell]); }
    out.sort((a, b) => a[0] - b[0] || a[1] - b[1]);
  }
  return out;
}
function currentRegion(r, c) {
  const s = cur(), f = (r, c) => r >= 0 && c >= 0 && hasVal(s.cells.get(cellKey(r, c)));
  const any = (ra, ca, rb, cb) => { for (let i = Math.max(0, ra); i <= rb; i++) for (let j = Math.max(0, ca); j <= cb; j++) if (f(i, j)) return true; return false; };
  let r1 = r, r2 = r, c1 = c, c2 = c;
  for (let changed = true, n = 0; changed && n < 50; n++) {
    changed = false;
    while (r1 > 0 && any(r1 - 1, c1 - 1, r1 - 1, c2 + 1)) { r1--; changed = true; }
    while (r2 < MAX_ROWS - 1 && any(r2 + 1, c1 - 1, r2 + 1, c2 + 1)) { r2++; changed = true; }
    while (c1 > 0 && any(r1 - 1, c1 - 1, r2 + 1, c1 - 1)) { c1--; changed = true; }
    while (c2 < MAX_COLS - 1 && any(r1 - 1, c2 + 1, r2 + 1, c2 + 1)) { c2++; changed = true; }
  }
  return any(r1, c1, r2, c2) ? { r1, c1, r2, c2 } : null;
}

/* ====================================================================================
   TYPING INTO CELLS
   ==================================================================================== */
// Tidies a typed formula: capital letters for functions and cell names, missing brackets closed.
function normFormula(f) {
  let toks;
  try { toks = tokenize(f); } catch { return f; }
  let depth = 0;
  const out = toks.map(t => {
    if (t.type === 'paren') depth += t.text === '(' ? 1 : -1;
    if (t.type === 'func') return t.name;
    if (t.type === 'ref' || t.type === 'cols' || t.type === 'rows') { const i = t.text.lastIndexOf('!'); return t.text.slice(0, i + 1) + t.text.slice(i + 1).toUpperCase(); }
    if (t.type === 'bool') return t.text.toUpperCase();
    return t.text;
  }).join('');
  return depth > 0 ? out + ')'.repeat(depth) : out;
}
// What someone typed, stored in a cell (keeping the cell's look).
function setEntry(si, r, c, text) {
  const s = book.sheets[si], old = s.cells.get(cellKey(r, c)), st = stOf(old);
  const p = st.fmt === '@' && text[0] !== '=' ? { v: text === '' ? null : text, text: true } : parseInput(text);
  let sIdx = old ? old.s || 0 : 0;
  if (p.fmt && (!st.fmt || /^general$/i.test(st.fmt))) sIdx = styleIndex(book, { ...st, fmt: p.fmt });
  if (typeof p.v === 'number' && !p.fmt && st.fmt && !isDateFormat(st.fmt) && /%/.test(st.fmt.replace(/"[^"]*"/g, '')) && !/%/.test(text)) p.v = fixFloat(p.v / 100);
  if (typeof p.v === 'string' && /\n/.test(p.v) && !(book.styles[sIdx] || {}).wrap) sIdx = styleIndex(book, { ...(book.styles[sIdx] || {}), wrap: true });
  const cell = { s: sIdx };
  if (p.f != null) cell.f = normFormula(p.f); else if (p.v != null) cell.v = p.v;
  if (p.text) cell.textForced = true;
  putCell(si, r, c, cell);
}
const edTa = () => (E && E.src === 'fx' ? fx : cellEd);
function styleEditor(st) {
  const Z = ST.zoom;
  cellEd.style.font = `${st.i ? 'italic ' : ''}${st.b ? 'bold ' : ''}${fontPx(st) * Z}px ${famCss(st.font)}`;
  cellEd.style.color = st.color ? '#' + st.color : '#000';
  cellEd.style.background = st.fill ? '#' + st.fill : '#fff';
  cellEd.style.textAlign = st.h === 'center' ? 'center' : st.h === 'right' ? 'right' : 'left';
}
function startEdit(text, mode = 'enter', src = 'cell') {
  if (E) return;
  if (ST.chartSel) { ST.chartSel = null; renderCharts(false); }
  const r = ST.cr, c = ST.cc, cell = cellAt(r, c), st = stOf(cell);
  const orig = editText(cell, st.fmt);
  E = { si: book.active, r, c, mode, src, orig, point: null };
  const val = text == null ? orig : text;
  if (cellEd.value !== val) cellEd.value = val;
  if (fx.value !== val) fx.value = val;
  styleEditor(st);
  cellEd.hidden = false; cellEd.style.visibility = '';
  positionEditor();
  if (src === 'cell') { cellEd.focus({ preventScroll: true }); cellEd.setSelectionRange(val.length, val.length); }
  updateAC(); render();
}
function positionEditor(P = view()) {
  if (!E || cellEd.hidden) return;
  if (E.si !== book.active) { cellEd.style.visibility = 'hidden'; return; }
  cellEd.style.visibility = '';
  const m = mergeAt(E.r, E.c), rc = m ? cellRect(m.r1, m.c1, m.r2, m.c2, P) : cellRect(E.r, E.c, E.r, E.c, P), Z = P.Z;
  MC.font = cellEd.style.font;
  const lines = cellEd.value.split('\n'), textW = Math.max(...lines.map(l => MC.measureText(l).width)) + 16;
  const maxW = Math.max(rc.w * Z, (P.VW - rc.x) * Z - 6);
  const w = Math.max(rc.w * Z + 3, Math.min(textW, maxW));
  cellEd.style.whiteSpace = textW > maxW ? 'pre-wrap' : 'pre';
  cellEd.style.left = (rc.x * Z - 1) + 'px'; cellEd.style.top = (rc.y * Z - 1) + 'px';
  cellEd.style.width = w + 'px'; cellEd.style.height = (rc.h * Z + 3) + 'px';
  if (cellEd.scrollHeight > cellEd.clientHeight + 1) cellEd.style.height = Math.min(cellEd.scrollHeight + 6, ST.chh - rc.y * Z) + 'px';
}
function cancelEdit() {
  if (!E) return;
  E = null; cellEd.hidden = true; hideAC();
  focusGrid(); render(); updateUI();
}
// Saves what was typed. dr/dc: where to go next. Returns false when the formula needs fixing first.
function commitEdit(dr = 0, dc = 0, { fillSel = false, inSel = false } = {}) {
  if (!E) return true;
  const e = E, text = edTa().value;
  if (text[0] === '=' && text.length > 1 && parseFormula(normFormula(text.slice(1))).bad) {
    if (!SELFTEST) ask({ title: 'This formula has a mistake', text: 'Check the brackets, commas and quotation marks. To keep it as plain text instead, start it with an apostrophe (\').' })
      .then(() => { if (E) edTa().focus(); });
    return false;
  }
  E = null; cellEd.hidden = true; hideAC();
  if (e.si !== book.active) { book.active = e.si; renderTabs(); }
  if (text !== e.orig || fillSel) {
    act('Typing', () => {
      if (fillSel && !isSingle(selRange())) {
        const rg = formatRange(), f = text[0] === '=' && text.length > 1 ? normFormula(text.slice(1)) : null;
        for (let r = rg.r1; r <= rg.r2; r++) for (let c = rg.c1; c <= rg.c2; c++) {
          if (mergeAt(r, c) && !(mergeAt(r, c).r1 === r && mergeAt(r, c).c1 === c)) continue;
          setEntry(e.si, r, c, f != null ? '=' + shiftFormula(f, r - e.r, c - e.c) : text);
        }
        autoFitRows(rg.r1, rg.r2);
      } else { setEntry(e.si, e.r, e.c, text); autoFitRows(e.r, e.r); }
    });
  } else render();
  focusGrid();
  if (dr || dc) { if (inSel) moveInSel(dr, dc); else moveSel(dr, dc); } else updateUI();
  return true;
}
// Pointing: while typing a formula, arrow keys or clicks put cell names into it.
function canPoint() {
  if (!E || E.si !== book.active) return false;
  const ta = edTa(), t = ta.value;
  if (t[0] !== '=') return false;
  if (E.point && ta.selectionStart === E.point.end && ta.selectionEnd === E.point.end) return true;
  if (ta.selectionStart !== ta.selectionEnd) return false;
  return /[=(,;+\-*/^&<>:]$/.test(t.slice(0, ta.selectionStart).replace(/\s+$/, ''));
}
function pointSet(ar, ac, er, ec) {
  const ta = edTa(), other = ta === fx ? cellEd : fx, t = ta.value;
  const ref = rangeName(Math.min(ar, er), Math.min(ac, ec), Math.max(ar, er), Math.max(ac, ec));
  const start = E.point ? E.point.start : ta.selectionStart, end = E.point ? E.point.end : ta.selectionEnd;
  const nt = t.slice(0, start) + ref + t.slice(end);
  E.point = { start, end: start + ref.length, ar, ac, er, ec };
  E.internal = true; ta.value = nt; other.value = nt; E.internal = false;
  ta.setSelectionRange(E.point.end, E.point.end);
  hideAC(); positionEditor(); render();
}
function pointMove(dr, dc, extend, jump) {
  let ar, ac, er, ec;
  if (!E.point) { ar = er = E.r; ac = ec = E.c; } else ({ ar, ac, er, ec } = E.point);
  let r = er, c = ec;
  if (jump) [r, c] = jumpEdge(r, c, dr, dc); else { r += dr; c += dc; }
  r = clamp(r, 0, MAX_ROWS - 1); c = clamp(c, 0, MAX_COLS - 1);
  if (extend && E.point) pointSet(ar, ac, r, c); else pointSet(r, c, r, c);
  growTo(r, c); scrollToCell(r, c);
}
// Cell names in the formula being typed, for colored boxes on the grid.
function editRefs() {
  if (!E || E.si !== book.active) return [];
  const t = (E.src === 'fx' ? fx : cellEd).value;
  if (t[0] !== '=') return [];
  let toks; try { toks = tokenize(t.slice(1)); } catch { return []; }
  const out = [], own = cur().name.toLowerCase();
  let pos = 1, n = 0;
  for (let i = 0; i < toks.length; i++) {
    const tk = toks[i];
    if (tk.type === 'ref' && (tk.sheet == null || tk.sheet.toLowerCase() === own)) {
      const n1 = toks[i + 1], n2 = toks[i + 2];
      let r1 = tk.r, c1 = tk.c, r2 = tk.r, c2 = tk.c, len = tk.text.length;
      if (n1 && n1.type === 'colon' && n2 && n2.type === 'ref') { r1 = Math.min(tk.r, n2.r); r2 = Math.max(tk.r, n2.r); c1 = Math.min(tk.c, n2.c); c2 = Math.max(tk.c, n2.c); len += 1 + n2.text.length; i += 2; }
      out.push({ r1, c1, r2, c2, color: REF_COLORS[n++ % REF_COLORS.length], point: !!E.point && pos === E.point.start });
      pos += len; continue;
    }
    pos += tk.text.length;
  }
  return out;
}
// F4: A1 -> $A$1 -> A$1 -> $A1 -> A1 for the cell name at the cursor.
function toggleAbs(ta) {
  const t = ta.value, pos = ta.selectionStart;
  const re = /(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})/g;
  let m;
  while ((m = re.exec(t))) {
    if (pos >= m.index && pos <= m.index + m[0].length) {
      const state = (m[1] ? 2 : 0) + (m[3] ? 1 : 0), next = { 0: 3, 3: 1, 1: 2, 2: 0 }[state];
      const rep = (next & 2 ? '$' : '') + m[2] + (next & 1 ? '$' : '') + m[4];
      ta.value = t.slice(0, m.index) + rep + t.slice(m.index + m[0].length);
      (ta === fx ? cellEd : fx).value = ta.value;
      ta.setSelectionRange(m.index + rep.length, m.index + rep.length);
      E.point = null; render();
      return;
    }
  }
}
function insertAtCaret(ta, s) {
  const a = ta.selectionStart, b = ta.selectionEnd;
  ta.value = ta.value.slice(0, a) + s + ta.value.slice(b);
  ta.setSelectionRange(a + s.length, a + s.length);
  ta.dispatchEvent(new Event('input'));
}
/* function-name suggestions while typing a formula */
const AC = { el: null, items: [], idx: 0, from: 0, to: 0 };
function hideAC() { if (AC.el) { AC.el.remove(); AC.el = null; } }
function updateAC() {
  hideAC();
  if (!E) return;
  const ta = edTa(), t = ta.value, pos = ta.selectionStart;
  if (t[0] !== '=' || pos !== ta.selectionEnd) return;
  const m = /(^=|[=(,;+\-*/^&<>\s])([A-Za-z][A-Za-z0-9.]*)$/.exec(t.slice(0, pos));
  if (!m) return;
  const word = m[2].toUpperCase();
  if (/\d/.test(word) && parseA1(word)) return;
  const items = FUNC_NAMES.filter(n => n.startsWith(word)).slice(0, 8);
  if (!items.length || (items.length === 1 && items[0] === word)) return;
  Object.assign(AC, { items, idx: 0, from: pos - m[2].length, to: pos });
  AC.el = h('div', { class: 'menu ac', role: 'listbox', style: 'min-width:150px' });
  items.forEach((name, i) => AC.el.append(h('button', { type: 'button', role: 'option', onmousedown: ev => { ev.preventDefault(); acceptAC(i); } }, name)));
  document.body.append(AC.el);
  const b = (ta === fx ? fx : cellEd).getBoundingClientRect();
  AC.el.style.left = Math.min(b.left, innerWidth - AC.el.offsetWidth - 6) + 'px';
  AC.el.style.top = (b.bottom + 2 + AC.el.offsetHeight > innerHeight ? b.top - AC.el.offsetHeight - 2 : b.bottom + 2) + 'px';
  paintAC();
}
function paintAC() { if (AC.el) $$('button', AC.el).forEach((b, i) => b.classList.toggle('on', i === AC.idx)); }
function acceptAC(i = AC.idx) {
  const ta = edTa(), name = AC.items[i], t = ta.value;
  if (!name) return;
  const nt = t.slice(0, AC.from) + name + '(' + t.slice(AC.to);
  ta.value = nt; (ta === fx ? cellEd : fx).value = nt;
  const p = AC.from + name.length + 1; ta.setSelectionRange(p, p);
  hideAC(); positionEditor(); render();
}
function onEditorKey(e) {
  if (!E || e.isComposing) return;
  const ta = e.target, k = e.key;
  if (AC.el) {
    if (k === 'ArrowDown' || k === 'ArrowUp') { e.preventDefault(); AC.idx = (AC.idx + (k === 'ArrowDown' ? 1 : -1) + AC.items.length) % AC.items.length; paintAC(); return; }
    if (k === 'Tab') { e.preventDefault(); acceptAC(); return; }
    if (k === 'Escape') { e.preventDefault(); hideAC(); return; }
  }
  if (k === 'Enter') {
    e.preventDefault();
    if (e.altKey) { insertAtCaret(ta, '\n'); return; }
    if (isMod(e)) commitEdit(0, 0, { fillSel: true }); else commitEdit(e.shiftKey ? -1 : 1, 0, { inSel: true });
    return;
  }
  if (k === 'Tab') { e.preventDefault(); commitEdit(0, e.shiftKey ? -1 : 1, { inSel: true }); return; }
  if (k === 'Escape') { e.preventDefault(); cancelEdit(); return; }
  if (k === 'F2') { e.preventDefault(); E.mode = E.mode === 'enter' ? 'edit' : 'enter'; E.point = null; return; }
  if (k === 'F4') { e.preventDefault(); toggleAbs(ta); return; }
  const arrows = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
  if (arrows[k] && E.mode === 'enter' && !e.altKey) {
    const [dr, dc] = arrows[k];
    if (ta.value[0] === '=' && (E.point || canPoint())) { e.preventDefault(); pointMove(dr, dc, e.shiftKey, isMod(e)); return; }
    if (ta === cellEd) { e.preventDefault(); commitEdit(dr, dc); }
  }
}

/* ====================================================================================
   CHANGING CELLS: formats, clearing, fill, sort, insert/delete, merge, freeze
   ==================================================================================== */
function styleSel(fn, label = 'Format') {
  if (E && !commitEdit()) return;
  const rg = formatRange(), si = book.active, s = cur();
  act(label, () => {
    for (let r = rg.r1; r <= rg.r2; r++) for (let c = rg.c1; c <= rg.c2; c++) {
      const old = s.cells.get(cellKey(r, c)), st = { ...stOf(old) };
      const idx = styleIndex(book, fn(st, r, c, rg) || st);
      if ((old ? old.s || 0 : 0) === idx) continue;
      putCell(si, r, c, { ...(old || {}), s: idx });
    }
    autoFitRows(rg.r1, rg.r2);
  });
  focusGrid();
}
const activeStyle = () => stOf(cellAt(ST.cr, ST.cc));
function toggleStyle(k) { const on = !activeStyle()[k]; styleSel(st => { st[k] = on; return st; }); }
function setAlign(a) { const same = activeStyle().h === a; styleSel(st => { st.h = same ? null : a; return st; }); }
function setFormat(code) { styleSel(st => { st.fmt = !code || code === 'General' ? null : code; return st; }); }
function stepDec(d) {
  styleSel((st, r, c) => {
    const v = calc.value(book.active, r, c);
    if (typeof v !== 'number' && !(r === ST.cr && c === ST.cc)) return st;
    const code = stepDecimals(st.fmt || 'General', typeof v === 'number' ? v : 0, d);
    st.fmt = code === 'General' ? null : code; return st;
  });
}
function setBorders(kind) {
  styleSel((st, r, c, rg) => {
    if (kind === 'none') { st.bl = st.br = st.bt = st.bb = st.bc = null; return st; }
    const w = kind === 'thick' ? 'thick' : 'thin';
    const top = r === rg.r1, bot = r === rg.r2, lef = c === rg.c1, rig = c === rg.c2;
    if (kind === 'all') st.bl = st.br = st.bt = st.bb = w;
    else if (kind === 'outside' || kind === 'thick') { if (top) st.bt = w; if (bot) st.bb = w; if (lef) st.bl = w; if (rig) st.br = w; }
    else if (kind === 'top' && top) st.bt = w;
    else if (kind === 'bottom' && bot) st.bb = w;
    else if (kind === 'left' && lef) st.bl = w;
    else if (kind === 'right' && rig) st.br = w;
    else if (kind === 'doubleBottom' && bot) st.bb = 'medium';
    return st;
  }, 'Borders');
}
function clearSel(what) {
  if (E && !commitEdit()) return;
  const rg = selRange(), s = cur(), si = book.active;
  act('Clear', () => {
    for (const [r, c, cell] of cellsIn(s, rg)) {
      if (what === 'contents') putCell(si, r, c, cell.s ? { s: cell.s } : null);
      else if (what === 'formats') putCell(si, r, c, { v: cell.v, f: cell.f, cv: cell.cv, textForced: cell.textForced });
      else putCell(si, r, c, null);
    }
    if (what !== 'contents') {
      const keep = s.merges.filter(m => !(m.r1 >= rg.r1 && m.r2 <= rg.r2 && m.c1 >= rg.c1 && m.c2 <= rg.c2));
      if (keep.length !== s.merges.length) { recMeta(si); s.merges = keep; }
    }
    autoFitRows(rg.r1, Math.min(rg.r2, sheetExtent(s).r));
  });
}
function autoFitRows(r1, r2, si = book.active) {
  const s = book.sheets[si], ext = sheetExtent(s);
  r2 = Math.min(r2, ext.r, r1 + 2000);
  for (let r = r1; r <= r2; r++) {
    if ((s.manualRows && s.manualRows.has(r)) || s.rowH.get(r) === 0) continue;
    let need = 0;
    for (let c = 0; c <= ext.c; c++) {
      const cell = s.cells.get(cellKey(r, c));
      if (!cell) continue;
      const st = stOf(cell), px = fontPx(st);
      if (!hasVal(cell) && !st.size) continue;
      let lines = 1;
      if (st.wrap && hasVal(cell) && !mergeAt(r, c, s)) {
        const v = cell.f == null ? cell.v : calc.value(si, r, c);
        if (typeof v === 'string') { MC.font = fontCss(st); lines = wrapText(MC, formatValue(v, st.fmt).text, Math.max(4, cw(c, s) - 6)).length; }
      }
      need = Math.max(need, lines === 1 ? px * 1.25 + 3 : lines * px * 1.2 + 5);
    }
    const target = need > s.defH + 0.5 ? Math.ceil(need) : null, now = s.rowH.has(r) ? s.rowH.get(r) : null;
    if (target !== now) { recMeta(si); if (target) s.rowH.set(r, target); else s.rowH.delete(r); }
  }
}
/* filling: Ctrl+D, Ctrl+R and dragging the corner of the selection */
const MONTH_LISTS = [MONTHS, MONTHS.map(m => m.slice(0, 3)), DAYS, DAYS.map(d => d.slice(0, 3))];
function nameSeries(v, step) {
  for (const list of MONTH_LISTS) {
    const i = list.findIndex(x => x.toLowerCase() === v.toLowerCase());
    if (i < 0) continue;
    const out = list[((i + step) % list.length + list.length) % list.length];
    return v === v.toUpperCase() ? out.toUpperCase() : v === v.toLowerCase() ? out.toLowerCase() : out;
  }
  return null;
}
// The cell at position t (0 = first source cell; may be negative or past the end) of a series.
function seriesCell(list, t, vertical, increment) {
  const n = list.length, i = ((t % n) + n) % n, cyc = Math.floor(t / n), base = list[i];
  if (!base) return null;
  if (base.f != null) { const off = t - i; return { ...base, f: shiftFormula(base.f, vertical ? off : 0, vertical ? 0 : off), cv: undefined }; }
  const allNums = list.every(x => x && x.f == null && typeof x.v === 'number');
  if (allNums && n >= 2) {
    const xs = list.map((_, k) => k), ys = list.map(x => x.v), mx = mean(xs), my = mean(ys);
    let num = 0, den = 0; xs.forEach((x, k) => { num += (x - mx) * (ys[k] - my); den += (x - mx) * (x - mx); });
    const slope = den ? num / den : 0;
    return { ...base, v: fixFloat(my + slope * (t - mx)) };
  }
  if (typeof base.v === 'number' && (increment || isDateFormat(stOf(base).fmt))) return { ...base, v: fixFloat(base.v + t - i) };
  if (typeof base.v === 'string') {
    const step = cyc * n;
    if (step) {
      const nm = nameSeries(base.v, step);
      if (nm) return { ...base, v: nm };
      const m = /^(.*?)(\d+)(\D*)$/.exec(base.v);
      if (m && n === list.filter(x => x && typeof x.v === 'string').length) {
        const num = Math.max(0, +m[2] + step), digits = m[2].length > 1 && m[2][0] === '0' ? m[2].length : 0;
        return { ...base, v: m[1] + String(num).padStart(digits, '0') + m[3] };
      }
    }
  }
  return { ...base };
}
function fillSeries(src, tgt, increment) {
  const s = cur(), si = book.active, vertical = tgt.r1 !== src.r1 || tgt.r2 !== src.r2;
  if (src.r1 === tgt.r1 && src.r2 === tgt.r2 && src.c1 === tgt.c1 && src.c2 === tgt.c2) return;
  act('Fill', () => {
    if (vertical) {
      for (let c = src.c1; c <= src.c2; c++) {
        const list = []; for (let r = src.r1; r <= src.r2; r++) list.push(s.cells.get(cellKey(r, c)) || null);
        for (let r = tgt.r1; r <= tgt.r2; r++) { if (r >= src.r1 && r <= src.r2) continue; putCell(si, r, c, seriesCell(list, r - src.r1, true, increment)); }
      }
    } else {
      for (let r = src.r1; r <= src.r2; r++) {
        const list = []; for (let c = src.c1; c <= src.c2; c++) list.push(s.cells.get(cellKey(r, c)) || null);
        for (let c = tgt.c1; c <= tgt.c2; c++) { if (c >= src.c1 && c <= src.c2) continue; putCell(si, r, c, seriesCell(list, c - src.c1, false, increment)); }
      }
    }
    autoFitRows(tgt.r1, tgt.r2);
  });
  selectRange(tgt, { r: ST.cr, c: ST.cc });
}
function fillDir(dir) {
  if (E && !commitEdit()) return;
  const rg = usedPart(selRange()), s = cur(), si = book.active;
  act('Fill', () => {
    if (dir === 'down') {
      let src = rg.r1, from = rg.r1 + 1;
      if (rg.r1 === rg.r2) { if (!rg.r1) return; src = rg.r1 - 1; from = rg.r1; }
      for (let c = rg.c1; c <= rg.c2; c++) { const cell = s.cells.get(cellKey(src, c)); for (let r = from; r <= rg.r2; r++) putCell(si, r, c, cell ? (cell.f != null ? { ...cell, f: shiftFormula(cell.f, r - src, 0) } : cell) : null); }
    } else {
      let src = rg.c1, from = rg.c1 + 1;
      if (rg.c1 === rg.c2) { if (!rg.c1) return; src = rg.c1 - 1; from = rg.c1; }
      for (let r = rg.r1; r <= rg.r2; r++) { const cell = s.cells.get(cellKey(r, src)); for (let c = from; c <= rg.c2; c++) putCell(si, r, c, cell ? (cell.f != null ? { ...cell, f: shiftFormula(cell.f, 0, c - src) } : cell) : null); }
    }
  });
}
// Double-clicking the corner: fill down as far as the data next to it goes.
function fillDownToData() {
  const rg = selRange(), s = cur();
  let last = -1;
  for (const c of [rg.c1 - 1, rg.c2 + 1]) {
    if (c < 0) continue;
    let r = rg.r2 + 1;
    while (r < MAX_ROWS && hasVal(s.cells.get(cellKey(r, c)))) r++;
    last = Math.max(last, r - 1);
  }
  if (last > rg.r2) fillSeries(rg, { ...rg, r2: last }, false);
}
/* sorting */
function looksLikeHeader(rg) {
  if (rg.r2 <= rg.r1) return false;
  let allText = true, nextOther = false, bold = true;
  for (let c = rg.c1; c <= rg.c2; c++) {
    const a = calc.value(book.active, rg.r1, c), b = calc.value(book.active, rg.r1 + 1, c);
    if (a != null && typeof a !== 'string') allText = false;
    if (b != null && typeof b !== 'string') nextOther = true;
    if (!activeStyleAt(rg.r1, c).b) bold = false;
  }
  return allText && (nextOther || bold);
}
const activeStyleAt = (r, c) => stOf(cellAt(r, c));
function sortSel(asc) {
  if (E && !commitEdit()) return;
  let rg = selRange(), header;
  if (isSingle(rg)) { rg = currentRegion(ST.cr, ST.cc); if (!rg) return toast('There is nothing to sort here.'); header = looksLikeHeader(rg); }
  else { rg = usedPart(rg); header = looksLikeHeader(rg); }
  const s = cur(), si = book.active;
  if (s.merges.some(m => m.r2 >= rg.r1 && m.r1 <= rg.r2 && m.c2 >= rg.c1 && m.c1 <= rg.c2)) return ask({ title: 'Sorting needs plain cells', text: 'Some of these cells are merged. Unmerge them first, then sort.' });
  const key = clamp(ST.cc, rg.c1, rg.c2), r0 = header ? rg.r1 + 1 : rg.r1;
  const rows = [];
  for (let r = r0; r <= rg.r2; r++) { const cells = []; for (let c = rg.c1; c <= rg.c2; c++) cells.push(s.cells.get(cellKey(r, c)) || null); rows.push({ r, k: calc.value(si, r, key), cells }); }
  rows.sort((a, b) => {
    const ea = a.k == null || a.k === '', eb = b.k == null || b.k === '';
    if (ea || eb) return ea && eb ? a.r - b.r : ea ? 1 : -1;
    const x = cmpVals(isErr(a.k) ? a.k.code : a.k, isErr(b.k) ? b.k.code : b.k);
    return (asc ? x : -x) || a.r - b.r;
  });
  act('Sort', () => rows.forEach((row, i) => {
    const nr = r0 + i;
    row.cells.forEach((cell, j) => putCell(si, nr, rg.c1 + j, cell && cell.f != null && nr !== row.r ? { ...cell, f: shiftFormula(cell.f, nr - row.r, 0) } : cell));
  }));
  selectRange(rg, { r: r0, c: key });
}
/* inserting and deleting rows and columns */
function adjSpan(lo, hi, at, n) {
  if (n > 0) return [lo >= at ? lo + n : lo, hi >= at ? hi + n : hi];
  const d0 = at, d1 = at - n - 1;
  if (lo >= d0 && hi <= d1) return null;
  const nlo = lo < d0 ? lo : lo > d1 ? lo + n : d0, nhi = hi < d0 ? hi : hi > d1 ? hi + n : d0 - 1;
  return [nlo, Math.max(nlo, nhi)];
}
function shiftAxis(si, axis, at, n) {
  const s = book.sheets[si], name = s.name, LIM = axis === 'r' ? MAX_ROWS : MAX_COLS;
  for (const s2 of book.sheets) for (const [k, cell] of s2.cells) {
    if (cell.f == null) continue;
    const nf = adjustFormula(cell.f, s2.name, name, axis, at, n);
    if (nf !== cell.f) s2.cells.set(k, { ...cell, f: nf });
  }
  const mv = i => n > 0 ? (i >= at ? i + n : i) : (i >= at - n ? i + n : i >= at ? null : i);
  const cells = new Map();
  for (const [k, cell] of s.cells) {
    const j = k.indexOf(','), r = +k.slice(0, j), c = +k.slice(j + 1), i = mv(axis === 'r' ? r : c);
    if (i == null || i >= LIM) continue;
    cells.set(axis === 'r' ? cellKey(i, c) : cellKey(r, i), cell);
  }
  s.cells = cells;
  const moveMap = m => { const out = new Map(); for (const [i, v] of m) { const j = mv(i); if (j != null && j < LIM) out.set(j, v); } return out; };
  if (axis === 'r') { s.rowH = moveMap(s.rowH); s.manualRows = new Set([...(s.manualRows || [])].map(mv).filter(x => x != null)); }
  else s.colW = moveMap(s.colW);
  s.merges = s.merges.map(m => {
    const sp = axis === 'r' ? adjSpan(m.r1, m.r2, at, n) : adjSpan(m.c1, m.c2, at, n);
    if (!sp) return null;
    const x = axis === 'r' ? { ...m, r1: sp[0], r2: sp[1] } : { ...m, c1: sp[0], c2: sp[1] };
    return x.r1 === x.r2 && x.c1 === x.c2 ? null : x;
  }).filter(Boolean);
  const fk = axis === 'r' ? 'r' : 'c', f = s.freeze[fk] || 0;
  if (f) s.freeze[fk] = n > 0 ? (at < f ? f + n : f) : f - Math.max(0, Math.min(f - 1, at - n - 1) - at + 1);
  for (const ch of s.charts) {
    const sp = axis === 'r' ? adjSpan(ch.src.r1, ch.src.r2, at, n) : adjSpan(ch.src.c1, ch.src.c2, at, n);
    if (sp) { if (axis === 'r') { ch.src.r1 = sp[0]; ch.src.r2 = sp[1]; } else { ch.src.c1 = sp[0]; ch.src.c2 = sp[1]; } }
  }
}
function insertRows(where) {
  if (E && !commitEdit()) return;
  const rg = selRange(), n = Math.min(rg.r2 - rg.r1 + 1, 10000), at = where === 'below' ? rg.r2 + 1 : rg.r1;
  act('Insert rows', () => shiftAxis(book.active, 'r', at, n), { full: true });
  selectRange({ r1: at, c1: rg.c1, r2: at + n - 1, c2: rg.c2 });
}
function insertCols(where) {
  if (E && !commitEdit()) return;
  const rg = selRange(), n = Math.min(rg.c2 - rg.c1 + 1, 1000), at = where === 'right' ? rg.c2 + 1 : rg.c1;
  act('Insert columns', () => shiftAxis(book.active, 'c', at, n), { full: true });
  selectRange({ r1: rg.r1, c1: at, r2: rg.r2, c2: at + n - 1 });
}
function deleteRows() {
  if (E && !commitEdit()) return;
  const rg = selRange(), n = rg.r2 - rg.r1 + 1;
  act('Delete rows', () => shiftAxis(book.active, 'r', rg.r1, -n), { full: true });
  setActive(rg.r1, ST.cc);
}
function deleteCols() {
  if (E && !commitEdit()) return;
  const rg = selRange(), n = rg.c2 - rg.c1 + 1;
  act('Delete columns', () => shiftAxis(book.active, 'c', rg.c1, -n), { full: true });
  setActive(ST.cr, rg.c1);
}
/* merging */
async function mergeSel(mode) {
  if (E && !commitEdit()) return;
  const rg = selRange(), s = cur(), si = book.active;
  if (mode === 'unmerge') {
    const keep = s.merges.filter(m => !(m.r2 >= rg.r1 && m.r1 <= rg.r2 && m.c2 >= rg.c1 && m.c1 <= rg.c2));
    if (keep.length === s.merges.length) return toast('There are no merged cells here.');
    act('Unmerge', () => { recMeta(si); s.merges = keep; });
    return;
  }
  if (rg.r1 === rg.r2 && rg.c1 === rg.c2) return toast('Select two or more cells to merge.');
  const groups = mode === 'across' ? Array.from({ length: rg.r2 - rg.r1 + 1 }, (_, i) => ({ r1: rg.r1 + i, r2: rg.r1 + i, c1: rg.c1, c2: rg.c2 })) : [rg];
  if (mode === 'across' && rg.c1 === rg.c2) return toast('Select two or more columns to merge across.');
  const lost = groups.some(g => cellsIn(s, g).some(([r, c, cell]) => hasVal(cell) && !(r === g.r1 && c === g.c1)));
  if (lost && !SELFTEST && !(await confirmAsk('Merge cells?', 'Merging keeps only the value in the upper-left cell. The other values will be removed.', 'Merge'))) return;
  act('Merge', () => {
    recMeta(si);
    s.merges = s.merges.filter(m => !(m.r2 >= rg.r1 && m.r1 <= rg.r2 && m.c2 >= rg.c1 && m.c1 <= rg.c2));
    for (const g of groups) {
      for (const [r, c, cell] of cellsIn(s, g)) if (!(r === g.r1 && c === g.c1) && hasVal(cell)) putCell(si, r, c, cell.s ? { s: cell.s } : null);
      s.merges.push({ ...g });
      if (mode === 'center') { const old = s.cells.get(cellKey(g.r1, g.c1)); putCell(si, g.r1, g.c1, { ...(old || {}), s: styleIndex(book, { ...stOf(old), h: 'center', v: stOf(old).v || 'middle' }) }); }
    }
  });
  setActive(rg.r1, rg.c1, true); selectRange(rg);
}
function setFreeze(r, c) {
  if (E && !commitEdit()) return;
  const si = book.active;
  act('Freeze', () => { recMeta(si); cur().freeze = { r, c }; });
  scroller.scrollLeft = 0; scroller.scrollTop = 0; render();
}
/* sizes */
function setSizes(isCol, list, size) {
  const s = cur(), si = book.active;
  act('Resize', () => {
    recMeta(si);
    for (const i of list) {
      if (isCol) { if (size === s.defW) s.colW.delete(i); else s.colW.set(i, size); }
      else { s.rowH.set(i, size); (s.manualRows || (s.manualRows = new Set())).add(i); }
    }
  });
}
function autoFitCol(c) {
  const s = cur(), si = book.active, ext = sheetExtent(s);
  let w = 0;
  for (let r = 0; r <= Math.min(ext.r, 20000); r++) {
    const cell = s.cells.get(cellKey(r, c));
    if (!hasVal(cell) || mergeAt(r, c, s)) continue;
    const d = shown(si, r, c, cell); MC.font = fontCss(d.st);
    const t = d.st.wrap ? d.text.split('\n').reduce((a, l) => Math.max(a, MC.measureText(l).width), 0) : MC.measureText(d.text.replace(/\n/g, ' ')).width;
    w = Math.max(w, t);
  }
  const list = selectedLines(true, c);
  setSizes(true, list, w ? Math.min(1000, Math.ceil(w + 10)) : s.defW);
}
function autoFitRowAt(r) {
  const s = cur(), si = book.active, list = selectedLines(false, r);
  act('Resize', () => { recMeta(si); for (const i of list) { s.manualRows && s.manualRows.delete(i); s.rowH.delete(i); } autoFitRows(Math.min(...list), Math.max(...list)); });
}
// The rows/columns a header action applies to: all selected whole rows/columns if the one clicked is among them.
function selectedLines(isCol, idx) {
  const rg = selRange();
  if (isCol && rg.r1 === 0 && rg.r2 === MAX_ROWS - 1 && idx >= rg.c1 && idx <= rg.c2) return Array.from({ length: Math.min(500, rg.c2 - rg.c1 + 1) }, (_, i) => rg.c1 + i);
  if (!isCol && rg.c1 === 0 && rg.c2 === MAX_COLS - 1 && idx >= rg.r1 && idx <= rg.r2) return Array.from({ length: Math.min(5000, rg.r2 - rg.r1 + 1) }, (_, i) => rg.r1 + i);
  return [idx];
}
async function sizeDialog(isCol) {
  const rg = selRange(), idx = isCol ? rg.c1 : rg.r1, list = isCol ? Array.from({ length: Math.min(500, rg.c2 - rg.c1 + 1) }, (_, i) => rg.c1 + i) : Array.from({ length: Math.min(5000, rg.r2 - rg.r1 + 1) }, (_, i) => rg.r1 + i);
  const inp = h('input', { type: 'number', min: '0', max: isCol ? '2000' : '800', value: String(isCol ? cw(idx) : rh(idx)), style: 'width:110px' });
  const v = await ask({ title: isCol ? 'Column width' : 'Row height', body: h('div', { class: 'grid2' }, h('label', {}, (isCol ? 'Width' : 'Height') + ' in pixels'), inp),
    buttons: [{ label: 'Cancel', value: false }, { label: 'OK', value: true, primary: true }] });
  const n = Math.round(+inp.value);
  if (v && Number.isFinite(n) && n >= 0) setSizes(isCol, list, Math.min(n, isCol ? 2000 : 800));
}

/* ====================================================================================
   COPY AND PASTE
   ==================================================================================== */
const gridHasFocus = () => document.activeElement === kbd;
const normNl = t => String(t || '').replace(/\r\n?/g, '\n').replace(/\n+$/, '');
const tsvCell = s => /[\t\n"]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
function cellCss(st) {
  let css = '';
  if (st.b) css += 'font-weight:bold;'; if (st.i) css += 'font-style:italic;';
  if (st.u || st.s) css += `text-decoration:${st.u ? 'underline ' : ''}${st.s ? 'line-through' : ''};`;
  if (st.color) css += `color:#${st.color};`; if (st.fill) css += `background:#${st.fill};`;
  if (st.font) css += `font-family:${htmlEsc(st.font)};`; if (st.size) css += `font-size:${st.size}pt;`;
  if (st.h) css += `text-align:${st.h === 'centerContinuous' ? 'center' : st.h};`;
  css += `vertical-align:${st.v === 'top' ? 'top' : st.v === 'middle' ? 'middle' : 'bottom'};`;
  for (const [k, side] of [['bt', 'top'], ['bb', 'bottom'], ['bl', 'left'], ['br', 'right']]) if (st[k]) css += `border-${side}:${BORDER_W[st[k]] || 1}px solid #${st.bc || '000000'};`;
  if (st.wrap) css += 'white-space:pre-wrap;';
  return css;
}
function copySel(dt, cut) {
  const rg = usedPart(selRange()), s = cur(), si = book.active;
  if ((rg.r2 - rg.r1 + 1) * (rg.c2 - rg.c1 + 1) > 2e6) { toast('That is too many cells to copy at once.'); return false; }
  const cells = [], vals = [], lines = [];
  let html = '<meta charset="utf-8"><table style="border-collapse:collapse">';
  for (let r = rg.r1; r <= rg.r2; r++) {
    const rc = [], rv = [], texts = [];
    html += '<tr>';
    for (let c = rg.c1; c <= rg.c2; c++) {
      const cell = s.cells.get(cellKey(r, c)) || null, d = hasVal(cell) ? shown(si, r, c, cell) : null;
      rc.push(cell); rv.push(d ? d.v : null); texts.push(d ? d.text : '');
      html += `<td style="${cellCss(stOf(cell))}">${htmlEsc(d ? d.text : '')}</td>`;
    }
    html += '</tr>';
    cells.push(rc); vals.push(rv); lines.push(texts.map(tsvCell).join('\t'));
  }
  html += '</table>';
  const text = lines.join('\r\n') + '\r\n';
  if (dt) { dt.setData('text/plain', text); dt.setData('text/html', html); }
  ST.clip = { si, ...rg, cells, vals, text, cut, merges: s.merges.filter(m => m.r1 >= rg.r1 && m.r2 <= rg.r2 && m.c1 >= rg.c1 && m.c2 <= rg.c2).map(m => ({ ...m })) };
  render();
  return true;
}
function parseTsv(text) {
  text = String(text || '').replace(/\r\n?/g, '\n');
  if (text.endsWith('\n')) text = text.slice(0, -1);
  if (!text) return [];
  const rows = []; let row = [], cell = '', i = 0, q = false;
  while (i < text.length) {
    const ch = text[i];
    if (q) { if (ch === '"') { if (text[i + 1] === '"') { cell += '"'; i += 2; continue; } q = false; i++; continue; } cell += ch; i++; continue; }
    if (ch === '"' && cell === '') { q = true; i++; continue; }
    if (ch === '\t') { row.push(cell); cell = ''; i++; continue; }
    if (ch === '\n') { row.push(cell); rows.push(row); row = []; cell = ''; i++; continue; }
    cell += ch; i++;
  }
  row.push(cell); rows.push(row);
  return rows;
}
function tableFromHtml(html) {
  const doc = new DOMParser().parseFromString(html, 'text/html'), t = doc.querySelector('table');
  if (!t) return null;
  const out = [], taken = [];
  Array.from(t.rows).forEach((tr, ri) => {
    const row = out[ri] || (out[ri] = []);
    let ci = 0;
    for (const td of tr.cells) {
      while (taken[ri] && taken[ri][ci]) ci++;
      for (const br of td.querySelectorAll('br')) br.replaceWith('\n');
      row[ci] = td.textContent.replace(/\u00a0/g, ' ').replace(/[ \t]*\n[ \t]*/g, '\n').replace(/[ \t]+/g, ' ').trim();
      const cs = Math.max(1, td.colSpan || 1), rs = Math.max(1, td.rowSpan || 1);
      for (let a = 0; a < rs; a++) for (let b = 0; b < cs; b++) { if (!a && !b) continue; (taken[ri + a] || (taken[ri + a] = []))[ci + b] = true; (out[ri + a] || (out[ri + a] = []))[ci + b] = ''; }
      ci += cs;
    }
  });
  return out.map(r => Array.from(r, x => x == null ? '' : x));
}
function pasteFrom(dt, valuesOnly) {
  if (E && !commitEdit()) return;
  const text = dt ? dt.getData('text/plain') : '', html = dt ? dt.getData('text/html') : '';
  if (ST.clip && (!dt || normNl(text) === normNl(ST.clip.text))) return pasteInternal(valuesOnly);
  let rows = null;
  if (html && /<table/i.test(html)) rows = tableFromHtml(html);
  if (!rows || !rows.length) rows = parseTsv(text);
  if (rows.length) pasteRows(rows);
}
function pasteRows(rows) {
  const si = book.active, r0 = ST.cr, c0 = ST.cc, W = Math.max(...rows.map(r => r.length));
  if (r0 + rows.length > MAX_ROWS || c0 + W > MAX_COLS) return toast('That does not fit on the sheet here.');
  act('Paste', () => { rows.forEach((row, i) => row.forEach((txt, j) => setEntry(si, r0 + i, c0 + j, txt))); autoFitRows(r0, r0 + rows.length - 1); });
  selectRange({ r1: r0, c1: c0, r2: r0 + rows.length - 1, c2: c0 + W - 1 });
}
function pasteInternal(valuesOnly) {
  const cl = ST.clip, Hh = cl.r2 - cl.r1 + 1, Ww = cl.c2 - cl.c1 + 1, rg = selRange(), si = book.active, s = cur();
  const th = rg.r2 - rg.r1 + 1, tw = rg.c2 - rg.c1 + 1;
  let tr1 = ST.cr, tc1 = ST.cc, rr = 1, rc = 1;
  if (!cl.cut && th % Hh === 0 && tw % Ww === 0 && (th > Hh || tw > Ww) && th * tw <= 1e6) { tr1 = rg.r1; tc1 = rg.c1; rr = th / Hh; rc = tw / Ww; }
  if (tr1 + Hh * rr > MAX_ROWS || tc1 + Ww * rc > MAX_COLS) return toast('That does not fit on the sheet here.');
  const run = () => {
    if (cl.cut) {
      const src = book.sheets[cl.si];
      if (!src) return;
      for (let r = cl.r1; r <= cl.r2; r++) for (let c = cl.c1; c <= cl.c2; c++) putCell(cl.si, r, c, null);
      if (cl.merges.length) { recMeta(cl.si); src.merges = src.merges.filter(m => !cl.merges.some(x => x.r1 === m.r1 && x.c1 === m.c1 && x.r2 === m.r2 && x.c2 === m.c2)); }
    }
    for (let a = 0; a < rr; a++) for (let b = 0; b < rc; b++) for (let i = 0; i < Hh; i++) for (let j = 0; j < Ww; j++) {
      const r = tr1 + a * Hh + i, c = tc1 + b * Ww + j, src = cl.cells[i][j], old = s.cells.get(cellKey(r, c));
      if (valuesOnly) { const v = cl.vals[i][j]; putCell(si, r, c, { v: isErr(v) ? v.code : v, s: old ? old.s : 0 }); }
      else if (!src) putCell(si, r, c, null);
      else putCell(si, r, c, { v: src.v, f: src.f != null && !cl.cut ? shiftFormula(src.f, r - (cl.r1 + i), c - (cl.c1 + j)) : src.f, s: src.s, textForced: src.textForced });
    }
    if (!valuesOnly && cl.merges.length) {
      recMeta(si);
      for (let a = 0; a < rr; a++) for (let b = 0; b < rc; b++) for (const m of cl.merges) {
        const dr = tr1 + a * Hh - cl.r1, dc = tc1 + b * Ww - cl.c1, nm = { r1: m.r1 + dr, r2: m.r2 + dr, c1: m.c1 + dc, c2: m.c2 + dc };
        s.merges = s.merges.filter(x => !(x.r2 >= nm.r1 && x.r1 <= nm.r2 && x.c2 >= nm.c1 && x.c1 <= nm.c2)); s.merges.push(nm);
      }
    }
    if (TX) TX.keepClip = !cl.cut;
  };
  act('Paste', run, { full: cl.cut && cl.si !== si });
  if (cl.cut) ST.clip = null;
  selectRange({ r1: tr1, c1: tc1, r2: tr1 + Hh * rr - 1, c2: tc1 + Ww * rc - 1 });
}
function clipCmd(kind) {
  focusGrid();
  if (kind === 'copy' || kind === 'cut') { let done = false; try { done = document.execCommand(kind); } catch {} if (!done) copySel(null, kind === 'cut'); return; }
  if (ST.clip) return pasteInternal(kind === 'pasteValues');
  if (navigator.clipboard && navigator.clipboard.readText) navigator.clipboard.readText().then(t => { const rows = parseTsv(t); if (rows.length) pasteRows(rows); }, () => toast(`Press ${keyLabel('Ctrl+V')} to paste from other apps.`));
  else toast(`Press ${keyLabel('Ctrl+V')} to paste from other apps.`);
}

/* ====================================================================================
   SHEETS (tabs)
   ==================================================================================== */
function saveView() { cur()._view = { ar: ST.ar, ac: ST.ac, er: ST.er, ec: ST.ec, cr: ST.cr, cc: ST.cc, sl: scroller.scrollLeft / ST.zoom, st: scroller.scrollTop / ST.zoom }; }
function restoreView() {
  const v = cur()._view || { ar: 0, ac: 0, er: 0, ec: 0, cr: 0, cc: 0, sl: 0, st: 0 };
  Object.assign(ST, { ar: v.ar, ac: v.ac, er: v.er, ec: v.ec, cr: v.cr, cc: v.cc, nRows: 200, nCols: 30, chartSel: null });
  updateSpacer();
  scroller.scrollLeft = (v.sl || 0) * ST.zoom; scroller.scrollTop = (v.st || 0) * ST.zoom;
  render(); renderCharts(true); updateUI();
}
function switchSheet(i) {
  if (i === book.active || !book.sheets[i]) return;
  if (E && !commitEdit()) return;
  saveView(); book.active = i; renderTabs(); restoreView(); focusGrid();
}
const BAD_NAME = /[\[\]:*?/\\]/;
function checkSheetName(name, except) {
  name = String(name || '').trim();
  if (!name) return 'A sheet name cannot be empty.';
  if (name.length > 31) return 'Sheet names can be at most 31 characters long.';
  if (BAD_NAME.test(name) || /^'|'$/.test(name)) return 'Sheet names cannot contain [ ] : * ? / \\ or start or end with an apostrophe.';
  if (book.sheets.some((s, i) => i !== except && s.name.toLowerCase() === name.toLowerCase())) return `There is already a sheet called "${name}".`;
  return null;
}
function uniqueName(base) { let n = 1, name; do { name = `${base}${n}`; n++; } while (book.sheets.some(s => s.name.toLowerCase() === name.toLowerCase())); return name; }
function addSheet() {
  if (E && !commitEdit()) return;
  saveView();
  act('Add sheet', () => { book.sheets.splice(book.active + 1, 0, newSheet(uniqueName('Sheet'))); book.active++; }, { full: true });
  renderTabs(); restoreView(); focusGrid();
}
function renameSheet(i, name) {
  const err = checkSheetName(name, i);
  if (err) { toast(err, 4500); renderTabs(); return false; }
  name = name.trim();
  const old = book.sheets[i].name;
  if (old === name) { renderTabs(); return true; }
  act('Rename sheet', () => {
    for (const s of book.sheets) for (const [k, cell] of s.cells) if (cell.f != null) { const nf = renameSheetRefs(cell.f, old, name); if (nf !== cell.f) s.cells.set(k, { ...cell, f: nf }); }
    book.sheets[i].name = name;
  }, { full: true });
  renderTabs();
  return true;
}
function startRename(i) {
  const tab = $$('#tabs .tab')[i]; if (!tab) return;
  const inp = h('input', { type: 'text', value: book.sheets[i].name, maxlength: '31', 'aria-label': 'Sheet name' });
  let done = false;
  const finish = ok2 => { if (done) return; done = true; if (ok2) renameSheet(i, inp.value); else renderTabs(); focusGrid(); };
  inp.addEventListener('keydown', e => { e.stopPropagation(); if (e.key === 'Enter') { e.preventDefault(); finish(true); } else if (e.key === 'Escape') { e.preventDefault(); finish(false); } });
  inp.addEventListener('blur', () => finish(true));
  tab.replaceChildren(inp); inp.focus(); inp.select();
}
async function deleteSheet(i) {
  if (book.sheets.length < 2) return toast('A workbook needs at least one sheet.');
  if (E && !commitEdit()) return;
  const s = book.sheets[i];
  if ((s.cells.size || s.charts.length) && !SELFTEST && !(await confirmAsk('Delete this sheet?', `"${s.name}" and everything on it will be removed. Formulas on other sheets that use it will show #REF!. You can undo this.`, 'Delete', true))) return;
  const name = s.name.toLowerCase();
  saveView();
  act('Delete sheet', () => {
    book.sheets.splice(i, 1);
    for (const s2 of book.sheets) for (const [k, cell] of s2.cells) {
      if (cell.f == null) continue;
      const nf = mapRefs(cell.f, x => x.sheet != null && x.sheet.toLowerCase() === name ? '#REF!' : null);
      if (nf !== cell.f) s2.cells.set(k, { ...cell, f: nf });
    }
    book.active = clamp(i >= book.active ? book.active - (i === book.active && i > 0 ? 1 : 0) : book.active - 1, 0, book.sheets.length - 1);
  }, { full: true });
  renderTabs(); restoreView();
}
function duplicateSheet(i) {
  if (E && !commitEdit()) return;
  const src = book.sheets[i];
  let name = `${src.name} (2)`.slice(0, 31), n = 2;
  while (book.sheets.some(s => s.name.toLowerCase() === name.toLowerCase())) { n++; name = `${src.name.slice(0, 26)} (${n})`; }
  saveView();
  act('Duplicate sheet', () => {
    const s = newSheet(name); s.cells = new Map(src.cells); applyMeta(s, metaOf(src));
    s.charts = s.charts.map(ch => ({ ...ch, id: 'c' + Math.random().toString(36).slice(2, 9) }));
    book.sheets.splice(i + 1, 0, s); book.active = i + 1;
  }, { full: true });
  renderTabs(); restoreView();
}
function moveSheet(i, d) {
  const j = i + d;
  if (j < 0 || j >= book.sheets.length) return;
  saveView();
  act('Move sheet', () => { const [s] = book.sheets.splice(i, 1); book.sheets.splice(j, 0, s); book.active = j; }, { full: true });
  renderTabs(); restoreView();
}
function renderTabs() {
  const t = $('#tabs');
  t.replaceChildren(...book.sheets.map((s, i) => h('button', { type: 'button', class: 'tab' + (i === book.active ? ' on' : ''), title: 'Double-click to rename. Right-click for more.',
    onclick: () => switchSheet(i), ondblclick: () => startRename(i),
    oncontextmenu: e => { e.preventDefault(); switchSheet(i); tabMenu(e, i); } }, s.name)),
  h('button', { type: 'button', class: 'add', title: 'Add a sheet', 'aria-label': 'Add a sheet', html: icon('plus'), onclick: addSheet }));
}
function tabMenu(e, i) {
  showMenu(null, [
    { label: 'Rename', run: () => startRename(i) },
    { label: 'Duplicate', icon: 'copy', run: () => duplicateSheet(i) },
    { label: 'Move left', disabled: i === 0, run: () => moveSheet(i, -1) },
    { label: 'Move right', disabled: i === book.sheets.length - 1, run: () => moveSheet(i, 1) },
    'sep',
    { label: 'Add a sheet', icon: 'plus', run: addSheet },
    { label: 'Delete', icon: 'trash', disabled: book.sheets.length < 2, run: () => deleteSheet(i) },
  ], { at: { x: e.clientX, y: e.clientY } });
}

/* ====================================================================================
   CHARTS
   ==================================================================================== */
const chartById = id => cur().charts.find(c => c.id === id);
function placeCharts(P) {
  const Z = P.Z;
  // charts live in the scrolling part, below and right of any frozen rows and columns
  const x0 = (P.HW + P.FW) * Z, y0 = (HH + P.FH) * Z;
  chartLayer.style.left = x0 + 'px'; chartLayer.style.top = y0 + 'px';
  chartLayer.style.width = Math.max(0, ST.cw - x0) + 'px'; chartLayer.style.height = Math.max(0, ST.chh - y0) + 'px';
  chartInner.style.transform = `scale(${Z}) translate(${-(P.sx + P.FW)}px, ${-(P.sy + P.FH)}px)`;
}
function renderCharts(redraw) {
  const s = cur(), have = new Map($$('.chart', chartInner).map(el => [el.dataset.id, el]));
  for (const ch of s.charts) {
    let el = have.get(ch.id);
    if (el) have.delete(ch.id); else { el = makeChartEl(ch.id); chartInner.append(el); }
    el.style.left = ch.x + 'px'; el.style.top = ch.y + 'px'; el.style.width = ch.w + 'px'; el.style.height = ch.h + 'px';
    el.classList.toggle('sel', ST.chartSel === ch.id);
    const sig = JSON.stringify([ch.type, ch.title, ch.src, ch.w, ch.h]);
    if (redraw || el._sig !== sig) { try { drawChart(el.querySelector('canvas'), ch, chartData(book, book.active, ch, calc)); } catch (e) { console.error(e); } el._sig = sig; }
  }
  for (const el of have.values()) el.remove();
  placeCharts(view());
}
function makeChartEl(id) {
  const el = h('div', { class: 'chart', 'data-id': id },
    h('canvas', { 'aria-label': 'Chart' }), h('div', { class: 'rz', title: 'Drag to resize' }),
    h('div', { class: 'cbar' },
      h('button', { type: 'button', onclick: () => chartDialog(chartById(id)) }, 'Edit'),
      h('button', { type: 'button', onclick: () => deleteChart(id) }, 'Delete')));
  el.addEventListener('pointerdown', e => {
    if (e.target.closest('.cbar') || e.button !== 0) return;
    e.preventDefault(); e.stopPropagation();
    if (E && !commitEdit()) return;
    const c = chartById(id); if (!c) return;
    ST.chartSel = id; renderCharts(false); focusGrid();
    ST.drag = { type: 'chart', id, mode: e.target.classList.contains('rz') ? 'size' : 'move', x0: e.clientX, y0: e.clientY, orig: { x: c.x, y: c.y, w: c.w, h: c.h } };
    el.setPointerCapture(e.pointerId);
  });
  el.addEventListener('pointermove', e => {
    const d = ST.drag; if (!d || d.type !== 'chart') return;
    const c = chartById(d.id); if (!c) return;
    const dx = (e.clientX - d.x0) / ST.zoom, dy = (e.clientY - d.y0) / ST.zoom;
    if (d.mode === 'move') { c.x = Math.max(0, Math.round(d.orig.x + dx)); c.y = Math.max(0, Math.round(d.orig.y + dy)); }
    else { c.w = Math.max(160, Math.round(d.orig.w + dx)); c.h = Math.max(120, Math.round(d.orig.h + dy)); }
    renderCharts(false);
  });
  const end = () => {
    const d = ST.drag; if (!d || d.type !== 'chart') return;
    ST.drag = null;
    const c = chartById(d.id); if (!c) return;
    const fin = { x: c.x, y: c.y, w: c.w, h: c.h };
    if (fin.x === d.orig.x && fin.y === d.orig.y && fin.w === d.orig.w && fin.h === d.orig.h) return;
    Object.assign(c, d.orig);
    act(d.mode === 'move' ? 'Move chart' : 'Resize chart', () => { recMeta(book.active); Object.assign(chartById(d.id), fin); });
  };
  el.addEventListener('pointerup', end); el.addEventListener('pointercancel', end);
  el.addEventListener('dblclick', () => chartDialog(chartById(id)));
  el.addEventListener('contextmenu', e => { e.preventDefault(); ST.chartSel = id; renderCharts(false);
    showMenu(null, [{ label: 'Edit chart', icon: 'chart', run: () => chartDialog(chartById(id)) }, { label: 'Delete chart', icon: 'trash', run: () => deleteChart(id) }], { at: { x: e.clientX, y: e.clientY } }); });
  return el;
}
function deleteChart(id) {
  const si = book.active;
  act('Delete chart', () => { recMeta(si); cur().charts = cur().charts.filter(c => c.id !== id); });
  ST.chartSel = null; renderCharts(false); focusGrid();
}
function chartRangeGuess() {
  let rg = selRange();
  if (isSingle(rg)) rg = currentRegion(ST.cr, ST.cc) || rg; else rg = usedPart(rg);
  return rg;
}
async function chartDialog(ch) {
  if (E && !commitEdit()) return;
  const rg = ch ? ch.src : chartRangeGuess();
  const type = h('select', {}, ...[['column', 'Columns'], ['bar', 'Bars'], ['line', 'Line'], ['pie', 'Pie']].map(([v, l]) => h('option', { value: v }, l)));
  type.value = ch ? ch.type : 'column';
  const title = h('input', { type: 'text', value: ch ? ch.title || '' : '', placeholder: 'No title', style: 'width:100%' });
  const range = h('input', { type: 'text', value: rangeName(rg.r1, rg.c1, rg.r2, rg.c2), style: 'width:100%', spellcheck: 'false' });
  const prev = h('canvas', { style: 'display:block;margin-top:12px;border-radius:6px' });
  const hint = h('p', { class: 'muted', style: 'margin:8px 0 0;font-size:12.5px' }, 'The first column gives the labels and the first row gives the series names, when they hold text.');
  const draft = () => { const src = parseRange(range.value); return src ? { id: 'preview', type: type.value, title: title.value.trim(), src, x: 0, y: 0, w: 400, h: 220 } : null; };
  const paint = () => { const d = draft(); if (d) drawChart(prev, d, chartData(book, book.active, d, calc)); };
  for (const el of [type, title, range]) el.addEventListener('input', paint);
  const body = h('div', {}, h('div', { class: 'grid2' }, h('label', {}, 'Type'), type, h('label', {}, 'Title'), title, h('label', {}, 'Cells'), range), hint, prev);
  const v = await ask({ title: ch ? 'Edit chart' : 'Insert a chart', body, onOpen: paint,
    buttons: [{ label: 'Cancel', value: false }, { label: ch ? 'Save' : 'Insert', value: true, primary: true, check: () => { if (draft()) return true; toast('Type the cells like A1:C8.'); return false; } }] });
  if (!v) return;
  const d = draft(), si = book.active;
  act(ch ? 'Edit chart' : 'Insert chart', () => {
    recMeta(si);
    if (ch) { const c = chartById(ch.id); Object.assign(c, { type: d.type, title: d.title, src: d.src }); }
    else {
      const id = 'c' + Math.random().toString(36).slice(2, 9);
      cur().charts.push({ id, type: d.type, title: d.title, src: d.src, x: Math.round(colX(d.src.c2 + 1) + 16), y: Math.round(rowY(d.src.r1)), w: 480, h: 288 });
      ST.chartSel = id;
    }
  });
  renderCharts(true);
}

/* ====================================================================================
   FIND AND REPLACE
   ==================================================================================== */
let findCur = -1, findTimer = 0;
const findOpts = () => ({ q: $('#findQ').value, matchCase: $('#findCase').checked, whole: $('#findWhole').checked, all: $('#findAllSheets').checked });
function findAll({ q, matchCase, whole, all }) {
  const out = [];
  if (!q) return out;
  const norm = x => matchCase ? x : x.toLowerCase(), nq = norm(q);
  const list = all ? book.sheets.map((_, i) => i) : [book.active];
  for (const si of list) {
    const s = book.sheets[si], keys = [];
    for (const [k, cell] of s.cells) if (hasVal(cell)) { const i = k.indexOf(','); keys.push([+k.slice(0, i), +k.slice(i + 1), cell]); }
    keys.sort((a, b) => a[0] - b[0] || a[1] - b[1]);
    for (const [r, c, cell] of keys) {
      const a = norm(shown(si, r, c, cell).text), b = norm(editText(cell, stOf(cell).fmt));
      if (whole ? a === nq || b === nq : a.includes(nq) || b.includes(nq)) out.push({ si, r, c });
    }
  }
  return out;
}
function runFind(move, dir = 1) {
  const hits = findAll(findOpts());
  ST.findHits = hits;
  if (!hits.length) { findCur = -1; $('#findCount').textContent = $('#findQ').value ? 'No matches' : ''; render(); return; }
  if (move) {
    const here = hits.findIndex(x => x.si === book.active && (x.r > ST.cr || (x.r === ST.cr && x.c > ST.cc) || (dir < 0 && x.r === ST.cr && x.c === ST.cc)));
    if (findCur < 0 || findCur >= hits.length) findCur = dir > 0 ? Math.max(0, here) : (here > 0 ? here - 1 : hits.length - 1);
    else findCur = (findCur + dir + hits.length) % hits.length;
    const hit = hits[findCur];
    if (hit.si !== book.active) switchSheet(hit.si);
    setActive(hit.r, hit.c);
  }
  $('#findCount').textContent = `${findCur >= 0 ? findCur + 1 : 0} of ${hits.length}`;
  render();
}
function openFind(replace) {
  if (E && !commitEdit()) return;
  $('#find').hidden = false; findCur = -1;
  const f = replace ? $('#findR') : $('#findQ'); f.focus(); f.select();
  if ($('#findQ').value) runFind(false);
}
function closeFind() { $('#find').hidden = true; ST.findHits = null; findCur = -1; render(); focusGrid(); }
function replaceIn(cell, q, rep, { matchCase, whole }) {
  const raw = editText(cell, stOf(cell).fmt);
  if (whole) return (matchCase ? raw === q : raw.toLowerCase() === q.toLowerCase()) ? rep : null;
  const re = new RegExp(q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), matchCase ? 'g' : 'gi');
  return re.test(raw) ? raw.replace(re, () => rep) : null;
}
function replaceOne() {
  const o = findOpts();
  if (!o.q) return;
  const cell = cellAt(ST.cr, ST.cc), hits = findAll(o);
  if (cell && hits.some(x => x.si === book.active && x.r === ST.cr && x.c === ST.cc)) {
    const nt = replaceIn(cell, o.q, $('#findR').value, o);
    if (nt != null) act('Replace', () => setEntry(book.active, ST.cr, ST.cc, nt));
  }
  findCur = -1; runFind(true);
}
function replaceAll() {
  const o = findOpts(), rep = $('#findR').value;
  if (!o.q) return;
  let n = 0;
  act('Replace all', () => {
    for (const x of findAll(o)) {
      const cell = book.sheets[x.si].cells.get(cellKey(x.r, x.c)), nt = replaceIn(cell, o.q, rep, o);
      if (nt != null) { setEntry(x.si, x.r, x.c, nt); n++; }
    }
  });
  toast(n ? `Replaced ${n} cell${n === 1 ? '' : 's'}.` : 'Nothing was replaced.');
  runFind(false);
  return n;
}

/* ====================================================================================
   TOOLBAR, STATUS BAR, NAME BOX
   ==================================================================================== */
// The hidden text box holds one selected space, so copy and cut always have something to act on.
const focusGrid = () => { if (document.activeElement !== kbd) kbd.focus({ preventScroll: true }); kbd.value = ' '; kbd.select(); };
function fmtName(code) {
  if (!code || /^general$/i.test(code)) return 'General';
  const hit = NUM_FORMATS.find(f => f[0] === code);
  if (hit) return hit[1];
  if (isDateFormat(code)) return /[hs]/i.test(code.replace(/"[^"]*"/g, '')) && !/[dy]/i.test(code) ? 'Time' : 'Date';
  if (/%/.test(code)) return 'Percent';
  if (/[$€£¥₹]/.test(code)) return 'Currency';
  if (code === '@') return 'Plain text';
  return 'Number';
}
function updateToolbar() {
  const st = activeStyle(), s = cur();
  $$('#bar [data-st]').forEach(b => b.classList.toggle('on', !!st[b.dataset.st]));
  $$('#bar [data-al]').forEach(b => b.classList.toggle('on', (st.h || '') === b.dataset.al));
  $('#bWrap').classList.toggle('on', !!st.wrap);
  $('#bMerge').classList.toggle('on', !!mergeAt(ST.cr, ST.cc));
  $('#bFreeze').classList.toggle('on', !!(s.freeze.r || s.freeze.c));
  const fs = $('#fontSel'), font = st.font || DEF_FONT;
  if (![...fs.options].some(o => o.value === font)) fs.append(h('option', { value: font }, font));
  fs.value = font;
  const zs = $('#sizeSel'), size = String(st.size || DEF_SIZE);
  if (![...zs.options].some(o => o.value === size)) zs.append(h('option', { value: size }, size));
  zs.value = size;
  $('#fmtLabel').textContent = fmtName(st.fmt);
  $('#bUndo').disabled = !UNDO.length; $('#bRedo').disabled = !REDO.length;
}
let statsTimer = 0;
function updateStats() {
  const rg = selRange(), el = $('#stats');
  if (isSingle(rg)) { el.textContent = ''; return; }
  const s = cur(), si = book.active;
  let count = 0, nums = 0, sum = 0;
  for (const [r, c, cell] of cellsIn(s, rg)) {
    if (!hasVal(cell)) continue;
    const v = calc.value(si, r, c);
    if (v == null || v === '') continue;
    count++;
    if (typeof v === 'number') { nums++; sum += v; }
  }
  const fmt = activeStyle().fmt, show = v => formatValue(fixFloat(v), fmt && !isDateFormat(fmt) ? fmt : null).text;
  el.textContent = count ? (nums ? `Average: ${show(sum / nums)}    Count: ${count}    Sum: ${show(sum)}` : `Count: ${count}`) : '';
}
function updateUI() {
  const rg = selRange(), multi = !isSingle(rg);
  if (document.activeElement !== nameBox) {
    if (ST.drag && (ST.drag.type === 'cells' || ST.drag.type === 'cols' || ST.drag.type === 'rows') && multi) {
      const rows = rg.r2 - rg.r1 + 1, cols = rg.c2 - rg.c1 + 1;
      nameBox.value = `${rows === MAX_ROWS ? 'All' : rows}R × ${cols === MAX_COLS ? 'All' : cols}C`;
    } else nameBox.value = refName(ST.cr, ST.cc);
  }
  if (!E) { const cell = cellAt(ST.cr, ST.cc), t = editText(cell, stOf(cell).fmt); if (fx.value !== t) fx.value = t; }
  updateToolbar();
  clearTimeout(statsTimer); statsTimer = setTimeout(updateStats, 60);
  const P = view(), rc = cellRect(ST.cr, ST.cc, ST.cr, ST.cc, P);
  kbd.style.left = clamp(rc.x * P.Z, 0, Math.max(0, ST.cw - 4)) + 'px'; kbd.style.top = clamp(rc.y * P.Z, 0, Math.max(0, ST.chh - 4)) + 'px';
}
function afterDraw(P) { positionEditor(P); placeCharts(P); }
function goToName() {
  const t = nameBox.value.trim();
  let m = /^(?:('(?:[^']|'')+'|[^!]+)!)?(.+)$/.exec(t);
  if (!m) return false;
  if (m[1]) { const nm = m[1].replace(/^'|'$/g, '').replace(/''/g, "'"), i = book.sheets.findIndex(s => s.name.toLowerCase() === nm.toLowerCase()); if (i < 0) return false; switchSheet(i); }
  const rg = parseRange(m[2]);
  if (!rg) return false;
  setActive(rg.r1, rg.c1);
  if (rg.r2 !== rg.r1 || rg.c2 !== rg.c1) selectRange(rg);
  return true;
}
function fmtMenu(anchor) {
  const v = calc.value(book.active, ST.cr, ST.cc), sample = typeof v === 'number' ? v : 1234.56;
  showMenu(anchor, [
    ...NUM_FORMATS.map(([code, label, ex]) => ({ label, key: code === 'General' ? '' : (typeof v === 'number' ? formatValue(sample, code).text : ex), run: () => setFormat(code) })),
    'sep',
    { label: 'Custom format…', run: customFormat },
  ]);
}
async function customFormat() {
  const st = activeStyle(), v = calc.value(book.active, ST.cr, ST.cc);
  const inp = h('input', { type: 'text', value: st.fmt || 'General', spellcheck: 'false', style: 'width:100%;font-family:Consolas,monospace' });
  const out = h('p', { class: 'muted', style: 'margin:10px 0 0' });
  const paint = () => { try { out.textContent = 'Shows as: ' + formatValue(typeof v === 'number' ? v : 1234.5678, inp.value || 'General').text; } catch { out.textContent = 'This format is not valid.'; } };
  inp.addEventListener('input', paint);
  const ok2 = await ask({ title: 'Custom number format', body: h('div', {}, h('p', { class: 'muted', style: 'margin-top:0' }, 'Use Excel format codes, like #,##0.00 or 0.0% or d mmm yyyy.'), inp, out), onOpen: paint,
    buttons: [{ label: 'Cancel', value: false }, { label: 'Apply', value: true, primary: true }] });
  if (ok2) setFormat(inp.value.trim());
}
function borderMenu(anchor) {
  showMenu(anchor, [
    { label: 'All borders', run: () => setBorders('all') }, { label: 'Outside borders', run: () => setBorders('outside') },
    { label: 'Thick outside border', run: () => setBorders('thick') }, 'sep',
    { label: 'Top border', run: () => setBorders('top') }, { label: 'Bottom border', run: () => setBorders('bottom') },
    { label: 'Left border', run: () => setBorders('left') }, { label: 'Right border', run: () => setBorders('right') },
    { label: 'Thick bottom border', run: () => setBorders('doubleBottom') }, 'sep',
    { label: 'No borders', icon: 'x', run: () => setBorders('none') },
  ]);
}
function freezeMenu(anchor) {
  const s = cur();
  showMenu(anchor, [
    { label: 'Freeze top row', run: () => setFreeze(1, 0) },
    { label: 'Freeze first column', run: () => setFreeze(0, 1) },
    { label: `Freeze above and left of ${refName(ST.cr, ST.cc)}`, disabled: !ST.cr && !ST.cc, run: () => setFreeze(ST.cr, ST.cc) },
    'sep',
    { label: 'Unfreeze', disabled: !s.freeze.r && !s.freeze.c, run: () => setFreeze(0, 0) },
  ]);
}
function mergeMenu(anchor) {
  showMenu(anchor, [
    { label: 'Merge and center', run: () => mergeSel('center') }, { label: 'Merge cells', run: () => mergeSel('merge') },
    { label: 'Merge across (each row)', run: () => mergeSel('across') }, 'sep',
    { label: 'Unmerge', disabled: !cur().merges.length, run: () => mergeSel('unmerge') },
  ]);
}
function funcMenu(anchor) {
  showMenu(anchor, [
    { label: 'Sum', key: 'Alt+=', run: () => autoSum('SUM') }, { label: 'Average', run: () => autoSum('AVERAGE') },
    { label: 'Count numbers', run: () => autoSum('COUNT') }, { label: 'Max', run: () => autoSum('MAX') }, { label: 'Min', run: () => autoSum('MIN') },
    'sep', { label: 'All functions…', icon: 'sigma', run: functionsDialog },
  ]);
}
function autoSum(fn) {
  if (E && !commitEdit()) return;
  const rg = selRange(), s = cur(), si = book.active;
  const isNum = (r, c) => typeof calc.value(si, r, c) === 'number';
  if (isSingle(rg)) {
    const r = ST.cr, c = ST.cc;
    let top = r - 1; while (top >= 0 && isNum(top, c)) top--;
    let ref = '';
    if (top < r - 1) ref = rangeName(top + 1, c, r - 1, c);
    else { let left = c - 1; while (left >= 0 && isNum(r, left)) left--; if (left < c - 1) ref = rangeName(r, left + 1, r, c - 1); }
    startEdit(`=${fn}(${ref})`, 'edit');
    if (!ref) { const p = cellEd.value.length - 1; cellEd.setSelectionRange(p, p); }
    return;
  }
  const used = usedPart(rg);
  act('AutoSum', () => {
    for (let c = used.c1; c <= used.c2; c++) {
      let any = false; for (let r = used.r1; r <= used.r2; r++) if (isNum(r, c)) { any = true; break; }
      if (!any) continue;
      let tr = used.r2 + 1; while (hasVal(s.cells.get(cellKey(tr, c)))) tr++;
      const old = s.cells.get(cellKey(tr, c));
      putCell(si, tr, c, { f: `${fn}(${rangeName(used.r1, c, used.r2, c)})`, s: old ? old.s : 0 });
    }
  });
}
async function functionsDialog() {
  const q = h('input', { type: 'search', placeholder: 'Search functions', style: 'width:100%' });
  const list = h('div', { class: 'fnlist' });
  let pick = null, dlg = null;
  const paint = () => {
    const t = q.value.trim().toUpperCase();
    list.replaceChildren(...FUNC_NAMES.filter(n => !t || n.includes(t)).map(n => h('button', { type: 'button', onclick: () => { pick = n; dlg && dlg.close(); } }, n)));
  };
  q.addEventListener('input', paint); paint();
  await ask({ title: `Functions (${FUNC_NAMES.length})`, body: h('div', {}, q, list), onOpen: d => { dlg = d; }, buttons: [{ label: 'Close', value: false }] });
  if (!pick) return;
  if (E) { insertAtCaret(edTa(), pick + '('); edTa().focus(); }
  else { startEdit(`=${pick}(`, 'enter'); }
}
function insertToday() {
  const d = new Date(), serial = dateToSerial(new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate())));
  const text = formatValue(serial, DATE_FMT).text;
  if (E) insertAtCaret(edTa(), text); else startEdit(text, 'enter');
}
function setZoom(z) {
  const P = view(), sx = P.sx, sy = P.sy;
  ST.zoom = clamp(z, 0.25, 4);
  $('#zoomVal').textContent = Math.round(ST.zoom * 100) + '%';
  updateSpacer();
  scroller.scrollLeft = sx * ST.zoom; scroller.scrollTop = sy * ST.zoom;
  if (E) styleEditor(stOf(cellAt(E.r, E.c, book.sheets[E.si])));
  render(); renderCharts(false); updateUI(); scheduleDraft();
}
const zoomStep = d => { const i = ZOOMS.findIndex(z => z >= ST.zoom - 0.001); setZoom(ZOOMS[clamp((i < 0 ? ZOOMS.length - 1 : i) + d, 0, ZOOMS.length - 1)]); };

/* ====================================================================================
   MOUSE AND KEYBOARD ON THE GRID
   ==================================================================================== */
const localPt = e => { const b = canvas.getBoundingClientRect(); return { x: (e.clientX - b.left) / ST.zoom, y: (e.clientY - b.top) / ST.zoom }; };
function headerHit(x, y, P) {
  if (y < HH && x < P.HW) return { type: 'corner' };
  if (y < HH) {
    const { c } = hitCell(x, HH + 1, P), left = colScreenX(c, P), right = left + cw(c);
    if (right - x <= 4) return { type: 'col', c, edge: c };
    if (x - left <= 4 && c > 0) { let e2 = c - 1; while (e2 > 0 && !cw(e2)) e2--; return { type: 'col', c, edge: e2 }; }
    return { type: 'col', c };
  }
  if (x < P.HW) {
    const { r } = hitCell(P.HW + 1, y, P), top = rowScreenY(r, P), bottom = top + rh(r);
    if (bottom - y <= 3) return { type: 'row', r, edge: r };
    if (y - top <= 3 && r > 0) { let e2 = r - 1; while (e2 > 0 && !rh(e2)) e2--; return { type: 'row', r, edge: e2 }; }
    return { type: 'row', r };
  }
  return null;
}
function onFillHandle(x, y, P) {
  if (E) return false;
  const rg = selRange(), rc = cellRect(rg.r2, rg.c2, rg.r2, rg.c2, P), tol = 5 / P.Z;
  return Math.abs(x - (rc.x + rc.w)) <= tol && Math.abs(y - (rc.y + rc.h)) <= tol;
}
let autoTimer = 0;
function onDown(e) {
  if (e.pointerType === 'touch') { touchStart(e); return; }
  const { x, y } = localPt(e), P = view();
  closeMenu();
  if (e.button === 2) {
    const hh = headerHit(x, y, P), rg = selRange();
    if (E && !commitEdit()) return;
    if (!hh) { const { r, c } = hitCell(x, y, P); if (!(r >= rg.r1 && r <= rg.r2 && c >= rg.c1 && c <= rg.c2)) setActive(r, c, true); }
    else if (hh.type === 'col' && !(rg.r1 === 0 && rg.r2 === MAX_ROWS - 1 && hh.c >= rg.c1 && hh.c <= rg.c2)) { ST.ar = ST.cr = 0; ST.ac = ST.cc = ST.ec = hh.c; ST.er = MAX_ROWS - 1; selChanged(); }
    else if (hh.type === 'row' && !(rg.c1 === 0 && rg.c2 === MAX_COLS - 1 && hh.r >= rg.r1 && hh.r <= rg.r2)) { ST.ac = ST.cc = 0; ST.ar = ST.cr = ST.er = hh.r; ST.ec = MAX_COLS - 1; selChanged(); }
    focusGrid();
    return;
  }
  if (e.button !== 0) return;
  const hh = headerHit(x, y, P);
  if (hh) {
    if (E && !commitEdit()) return;
    if (hh.type === 'corner') { selectAll(); focusGrid(); return; }
    if (hh.edge != null) {
      const isCol = hh.type === 'col', list = selectedLines(isCol, hh.edge), s = cur();
      ST.drag = { type: isCol ? 'colsize' : 'rowsize', list, start: isCol ? x : y, size0: isCol ? cw(hh.edge) : rh(hh.edge), before: list.map(i => [i, isCol ? s.colW.get(i) : s.rowH.get(i)]) };
    } else if (hh.type === 'col') {
      if (e.shiftKey) { ST.ec = hh.c; ST.ar = 0; ST.er = MAX_ROWS - 1; } else { ST.ar = ST.cr = 0; ST.ac = ST.cc = ST.ec = hh.c; ST.er = MAX_ROWS - 1; }
      ST.drag = { type: 'cols' }; selChanged();
    } else {
      if (e.shiftKey) { ST.er = hh.r; ST.ac = 0; ST.ec = MAX_COLS - 1; } else { ST.ac = ST.cc = 0; ST.ar = ST.cr = ST.er = hh.r; ST.ec = MAX_COLS - 1; }
      ST.drag = { type: 'rows' }; selChanged();
    }
    canvas.setPointerCapture(e.pointerId); focusGrid();
    return;
  }
  if (onFillHandle(x, y, P)) { ST.drag = { type: 'fill', src: selRange(), to: null, inc: isMod(e) }; canvas.setPointerCapture(e.pointerId); return; }
  const { r, c } = hitCell(x, y, P);
  if (E) {
    if (E.si === book.active && edTa().value[0] === '=' && (E.point || canPoint())) {
      if (E.point && e.shiftKey) pointSet(E.point.ar, E.point.ac, r, c); else pointSet(r, c, r, c);
      ST.drag = { type: 'point' }; canvas.setPointerCapture(e.pointerId);
      return;
    }
    if (!commitEdit()) return;
  }
  if (e.shiftKey) extendTo(r, c); else setActive(r, c, true);
  ST.drag = { type: 'cells' }; canvas.setPointerCapture(e.pointerId); focusGrid();
}
function dragTo(pt) {
  const d = ST.drag; if (!d) return;
  const P = view(), { r, c } = hitCell(pt.x, pt.y, P);
  switch (d.type) {
    case 'cells': if (r !== ST.er || c !== ST.ec) extendTo(r, c); break;
    case 'cols': if (c !== ST.ec) { ST.ec = c; ST.er = MAX_ROWS - 1; scrollToCell(-1, c); selChanged(); } break;
    case 'rows': if (r !== ST.er) { ST.er = r; ST.ec = MAX_COLS - 1; scrollToCell(r, -1); selChanged(); } break;
    case 'point': if (E && E.point && (r !== E.point.er || c !== E.point.ec)) { pointSet(E.point.ar, E.point.ac, r, c); scrollToCell(r, c); } break;
    case 'fill': {
      const s0 = d.src;
      const dR = r > s0.r2 ? r - s0.r2 : r < s0.r1 ? s0.r1 - r : 0, dC = c > s0.c2 ? c - s0.c2 : c < s0.c1 ? s0.c1 - c : 0;
      d.to = !dR && !dC ? null : dR >= dC ? { r1: Math.min(s0.r1, r), r2: Math.max(s0.r2, r), c1: s0.c1, c2: s0.c2 } : { r1: s0.r1, r2: s0.r2, c1: Math.min(s0.c1, c), c2: Math.max(s0.c2, c) };
      scrollToCell(r, c); render();
      break;
    }
    case 'colsize': case 'rowsize': {
      const isCol = d.type === 'colsize', size = Math.max(0, Math.round(d.size0 + ((isCol ? pt.x : pt.y) - d.start))), s = cur();
      for (const i of d.list) (isCol ? s.colW : s.rowH).set(i, size);
      d.final = size; updateSpacer(); render();
      break;
    }
  }
}
function onMove(e) {
  if (e.pointerType === 'touch') { touchMove(e); return; }
  const pt = localPt(e);
  ST.lastPt = pt;
  if (!ST.drag) {
    const P = view(), hh = headerHit(pt.x, pt.y, P);
    canvas.className = hh && hh.edge != null ? (hh.type === 'col' ? 'col-resize' : 'row-resize') : onFillHandle(pt.x, pt.y, P) ? 'fill' : '';
    return;
  }
  dragTo(pt);
  const P = view(), out = pt.x > P.VW - 4 || pt.y > P.VH - 4 || pt.x < P.HW + P.FW || pt.y < HH + P.FH;
  clearInterval(autoTimer);
  if (out && ['cells', 'cols', 'rows', 'point', 'fill'].includes(ST.drag.type)) autoTimer = setInterval(() => { if (!ST.drag) return clearInterval(autoTimer); dragTo(ST.lastPt); }, 60);
}
function onUp(e) {
  if (e.pointerType === 'touch') { touchEnd(e); return; }
  clearInterval(autoTimer);
  const d = ST.drag; ST.drag = null;
  if (!d) return;
  if (d.type === 'fill' && d.to) fillSeries(d.src, d.to, d.inc);
  if ((d.type === 'colsize' || d.type === 'rowsize') && d.final != null) {
    const s = cur(), isCol = d.type === 'colsize';
    for (const [i, v] of d.before) { const m = isCol ? s.colW : s.rowH; if (v == null) m.delete(i); else m.set(i, v); }
    setSizes(isCol, d.list, d.final);
  }
  if (d.type === 'point' && E) edTa().focus({ preventScroll: true });
  render(); updateUI();
}
let touch = null;
function touchStart(e) { touch = { x: e.clientX, y: e.clientY, sl: scroller.scrollLeft, st: scroller.scrollTop, moved: false }; canvas.setPointerCapture(e.pointerId); }
function touchMove(e) {
  if (!touch) return;
  const dx = e.clientX - touch.x, dy = e.clientY - touch.y;
  if (Math.abs(dx) + Math.abs(dy) > 8) touch.moved = true;
  if (touch.moved) { scroller.scrollLeft = touch.sl - dx; scroller.scrollTop = touch.st - dy; }
}
function touchEnd(e) {
  if (touch && !touch.moved) {
    const pt = localPt(e), P = view();
    if (!headerHit(pt.x, pt.y, P)) { const { r, c } = hitCell(pt.x, pt.y, P); if (E && !commitEdit()) return; if (ST.cr === r && ST.cc === c) startEdit(null, 'edit'); else { setActive(r, c, true); focusGrid(); } }
  }
  touch = null;
}
function onDblClick(e) {
  const pt = localPt(e), P = view(), hh = headerHit(pt.x, pt.y, P);
  if (hh && hh.edge != null) { if (hh.type === 'col') autoFitCol(hh.edge); else autoFitRowAt(hh.edge); return; }
  if (hh || E) return;
  if (onFillHandle(pt.x, pt.y, P)) { fillDownToData(); return; }
  const { r, c } = hitCell(pt.x, pt.y, P);
  setActive(r, c, true); startEdit(null, 'edit');
}
function onContext(e) {
  e.preventDefault();
  const pt = localPt(e), P = view(), hh = headerHit(pt.x, pt.y, P), at = { x: e.clientX, y: e.clientY };
  const rg = selRange(), nr = rg.r2 - rg.r1 + 1, nc = rg.c2 - rg.c1 + 1;
  const rowsLabel = n => n === 1 ? 'row' : `${n === MAX_ROWS ? 'all' : n} rows`, colsLabel = n => n === 1 ? 'column' : `${n === MAX_COLS ? 'all' : n} columns`;
  const clipItems = [
    { label: 'Cut', key: 'Ctrl+X', run: () => clipCmd('cut') }, { label: 'Copy', key: 'Ctrl+C', icon: 'copy', run: () => clipCmd('copy') },
    { label: 'Paste', key: 'Ctrl+V', run: () => clipCmd('paste') }, { label: 'Paste values only', key: 'Ctrl+Shift+V', run: () => clipCmd('pasteValues') }, 'sep'];
  if (hh && hh.type === 'col') return showMenu(null, [...clipItems,
    { label: `Insert ${colsLabel(nc)} left`, run: () => insertCols('left') }, { label: `Insert ${colsLabel(nc)} right`, run: () => insertCols('right') },
    { label: `Delete ${colsLabel(nc)}`, icon: 'trash', run: deleteCols }, 'sep',
    { label: 'Column width…', run: () => sizeDialog(true) }, { label: 'Fit width to contents', run: () => autoFitCol(hh.c) },
    { label: 'Sort A → Z', icon: 'sort', run: () => sortSel(true) }, { label: 'Sort Z → A', run: () => sortSel(false) }], { at });
  if (hh && hh.type === 'row') return showMenu(null, [...clipItems,
    { label: `Insert ${rowsLabel(nr)} above`, run: () => insertRows('above') }, { label: `Insert ${rowsLabel(nr)} below`, run: () => insertRows('below') },
    { label: `Delete ${rowsLabel(nr)}`, icon: 'trash', run: deleteRows }, 'sep',
    { label: 'Row height…', run: () => sizeDialog(false) }, { label: 'Fit height to contents', run: () => autoFitRowAt(hh.r) }], { at });
  if (hh) return;
  showMenu(null, [...clipItems,
    { label: `Insert ${rowsLabel(nr)} above`, run: () => insertRows('above') }, { label: `Insert ${colsLabel(nc)} left`, run: () => insertCols('left') },
    { label: `Delete ${rowsLabel(nr)}`, icon: 'trash', run: deleteRows }, { label: `Delete ${colsLabel(nc)}`, run: deleteCols }, 'sep',
    { label: 'Clear contents', key: 'Delete', run: () => clearSel('contents') }, { label: 'Clear formatting', icon: 'clear', run: () => clearSel('formats') }, 'sep',
    { label: 'Sort A → Z', icon: 'sort', run: () => sortSel(true) }, { label: 'Sort Z → A', run: () => sortSel(false) },
    { label: 'Insert a chart…', icon: 'chart', run: () => chartDialog(null) }], { at });
}
function onGridKey(e) {
  if (e.isComposing || E) return;
  const k = e.key, mod = isMod(e), sh = e.shiftKey;
  if (ST.chartSel) {
    if (k === 'Delete' || k === 'Backspace') { e.preventDefault(); deleteChart(ST.chartSel); return; }
    if (k === 'Escape') { e.preventDefault(); ST.chartSel = null; renderCharts(false); return; }
  }
  const arrows = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
  if (arrows[k] && !e.altKey) { e.preventDefault(); const [dr, dc] = arrows[k]; moveSel(dr, dc, sh, mod); return; }
  if (mod && !e.altKey) {
    const kk = k.toLowerCase();
    if (kk === 'z') { e.preventDefault(); sh ? redo() : undo(); return; }
    if (kk === 'y') { e.preventDefault(); redo(); return; }
    if (kk === 'b' || kk === 'i' || kk === 'u') { e.preventDefault(); toggleStyle(kk); return; }
    if (kk === '5') { e.preventDefault(); toggleStyle('s'); return; }
    if (kk === 'a') { e.preventDefault(); selectAll(); return; }
    if (kk === 'd') { e.preventDefault(); fillDir('down'); return; }
    if (kk === 'r') { e.preventDefault(); fillDir('right'); return; }
    if (k === ';') { e.preventDefault(); insertToday(); return; }
    if (k === ' ') { e.preventDefault(); ST.ar = 0; ST.er = MAX_ROWS - 1; ST.ac = ST.cc; ST.ec = ST.cc; ST.cr = 0; selChanged(); return; }
    if (kk === 'v') { ST.pasteValues = sh; return; }
    if (k === 'Home') { e.preventDefault(); sh ? extendTo(0, 0) : setActive(cur().freeze.r || 0, cur().freeze.c || 0); return; }
    if (k === 'End') { e.preventDefault(); const x = sheetExtent(cur()); sh ? extendTo(x.r, x.c) : setActive(x.r, x.c); return; }
    if (k === 'PageDown' || k === 'PageUp') { e.preventDefault(); switchSheet(clamp(book.active + (k === 'PageDown' ? 1 : -1), 0, book.sheets.length - 1)); return; }
    return;
  }
  if (e.altKey && (k === '=' || e.code === 'Equal')) { e.preventDefault(); autoSum('SUM'); return; }
  switch (k) {
    case 'Enter': e.preventDefault(); moveInSel(sh ? -1 : 1, 0); return;
    case 'Tab': e.preventDefault(); moveInSel(0, sh ? -1 : 1); return;
    case 'F2': e.preventDefault(); startEdit(null, 'edit'); return;
    case 'Delete': e.preventDefault(); clearSel('contents'); return;
    case 'Backspace': e.preventDefault(); startEdit('', 'enter'); return;
    case 'Escape': if (ST.clip) { ST.clip = null; render(); } return;
    case 'Home': e.preventDefault(); sh ? extendTo(ST.er, 0) : setActive(ST.cr, 0); return;
    case 'End': e.preventDefault(); { const [r, c] = jumpEdge(ST.cr, ST.cc, 0, 1); sh ? extendTo(ST.er, c) : setActive(r, c); } return;
    case 'PageDown': case 'PageUp': {
      e.preventDefault();
      const P = view(), n = Math.max(1, P.rB - P.rA - 1), d = k === 'PageDown' ? n : -n;
      if (e.altKey) { const m = Math.max(1, P.cB - P.cA - 1); sh ? extendTo(ST.er, ST.ec + (d > 0 ? m : -m)) : setActive(ST.cr, ST.cc + (d > 0 ? m : -m)); return; }
      scroller.scrollTop += d * cur().defH * ST.zoom;
      sh ? extendTo(ST.er + d, ST.ec) : setActive(ST.cr + d, ST.cc);
      return;
    }
    case ' ': if (sh) { e.preventDefault(); ST.ac = 0; ST.ec = MAX_COLS - 1; ST.ar = ST.cr; ST.er = ST.cr; ST.cc = 0; selChanged(); } return;
  }
}

/* ====================================================================================
   FILES
   ==================================================================================== */
function updateSaveState() {
  document.title = `${ST.name} – ${NAME}`;
  if ($('#fileName') !== document.activeElement) $('#fileName').value = ST.name;
  $('#saveState').textContent = AutoSave.label(ST) || (ST.dirty ? (ST.handle ? 'Unsaved changes' : 'Not saved to a file yet') : (ST.saved || ''));
  $('#saveState').title = AutoSave.tip(ST) || (ST.dirty ? 'Your work is kept in this browser until you save it as a file.' + (ST.handle || !AutoSave.on ? '' : ' AutoSave starts after you save it once.') : '');
}
let draftTimer = 0;
function scheduleDraft() { clearTimeout(draftTimer); draftTimer = setTimeout(saveDraft, 900); AutoSave.changed(); }
function draftBook() {
  saveView();
  return { sheets: book.sheets.map(s => ({ name: s.name, cells: s.cells, colW: s.colW, rowH: s.rowH, defW: s.defW, defH: s.defH, merges: s.merges, freeze: s.freeze, charts: s.charts, manualRows: [...(s.manualRows || [])], view: s._view })),
    styles: book.styles, active: book.active };
}
const fixErr = v => v && typeof v === 'object' && !isErr(v) && v.code ? (ERR_BY_CODE[v.code] || ERR.value) : v;
function bookFromDraft(d) {
  return { sheets: d.sheets.map(x => {
    const s = newSheet(x.name);
    s.cells = new Map(); for (const [k, cell] of x.cells) { const c2 = { ...cell }; if ('v' in c2) c2.v = fixErr(c2.v); if ('cv' in c2) c2.cv = fixErr(c2.cv); s.cells.set(k, c2); }
    s.colW = new Map(x.colW); s.rowH = new Map(x.rowH); s.defW = x.defW || DEF_W; s.defH = x.defH || DEF_H;
    s.merges = x.merges || []; s.freeze = x.freeze || { r: 0, c: 0 }; s.charts = x.charts || []; s.manualRows = new Set(x.manualRows || []); s._view = x.view;
    return s;
  }), styles: d.styles && d.styles.length ? d.styles : [{}], active: clamp(d.active || 0, 0, d.sheets.length - 1) };
}
async function saveDraft() {
  clearTimeout(draftTimer);
  const v = { v: 1, name: ST.name, book: draftBook(), dirty: ST.dirty, saved: ST.saved, time: Date.now(), zoom: ST.zoom };
  if (!(ST.handle && await putDraft(APP, { ...v, handle: ST.handle }))) await putDraft(APP, v);
}
function showBanner(text, buttons = []) {
  const b = $('#banner'); $('#bannerText').textContent = text;
  $$('button', b).forEach(x => x.remove());
  for (const bt of buttons) b.append(h('button', { type: 'button', onclick: () => { b.hidden = true; bt.run && bt.run(); } }, bt.label));
  b.append(h('button', { type: 'button', title: 'Close', onclick: () => { b.hidden = true; sizeCanvas(); render(); }, html: icon('x') }));
  b.hidden = false; sizeCanvas(); render();
}
async function confirmLeave() {
  if (E && !commitEdit()) return false;
  if (!ST.dirty) return true;
  const v = await ask({ title: 'Save changes?', text: `Save your changes to "${ST.name}" first?`, buttons: [
    { label: 'Cancel', value: 'cancel' }, { label: "Don't save", value: 'discard', danger: true }, { label: 'Save', value: 'save', primary: true }] });
  if (v === 'save') return save();
  return v === 'discard';
}
function loadBook({ book: b, name, handle = null, saved = '' }) {
  if (E) { E = null; cellEd.hidden = true; hideAC(); }
  book = b; calc = new Calc(book);
  for (const s of book.sheets) if (!s.manualRows) s.manualRows = new Set(s.rowH.keys());
  Object.assign(ST, { name: name || 'Untitled spreadsheet', handle, dirty: false, saved, clip: null, chartSel: null, findHits: null, drag: null });
  UNDO.length = 0; REDO.length = 0;
  calc.recalc();
  chartInner.replaceChildren();
  renderTabs(); restoreView(); updateSaveState(); saveDraft();
  focusGrid();
}
function bookFromRows(rows, name) {
  const b = newBook(), s = b.sheets[0];
  s.name = (safeName(name).replace(BAD_NAME, ' ').slice(0, 31).trim()) || 'Sheet1';
  const cache = new Map();
  rows.forEach((row, r) => row.forEach((txt, c) => {
    if (txt === '' || r >= MAX_ROWS || c >= MAX_COLS) return;
    const p = parseInput(txt), cell = {};
    if (p.f != null) cell.f = p.f; else if (p.v != null) cell.v = p.v; else return;
    if (p.text) cell.textForced = true;
    if (p.fmt) { if (!cache.has(p.fmt)) cache.set(p.fmt, styleIndex(b, { fmt: p.fmt })); cell.s = cache.get(p.fmt); }
    s.cells.set(cellKey(r, c), cell);
  }));
  return b;
}
async function readSheetFile(file) {
  const ext = (file.name.split('.').pop() || '').toLowerCase();
  const head = new Uint8Array(await file.slice(0, 8).arrayBuffer());
  const isZip = head[0] === 0x50 && head[1] === 0x4B;
  if (head[0] === 0xD0 && head[1] === 0xCF && head[2] === 0x11 && head[3] === 0xE0) throw new Error('This is an old Excel file (.xls). Open it in Excel or another spreadsheet app, save it as .xlsx, then open that here.');
  if (isZip) {
    if (ext === 'ods' || ext === 'ots') return { ...(await importOds(file)), kind: 'ods' };
    if (ext === 'numbers') throw new Error('Local Sheets opens Excel (.xlsx), OpenDocument (.ods) and CSV files. Save this file as .xlsx in Numbers, then open that here.');
    const r = await importXlsx(file);
    if (ext === 'xlsm') r.notes.push('macros');
    return { ...r, kind: 'xlsx' };
  }
  if (file.size > 200e6) throw new Error('This file is too big to open here.');
  const text = await file.text();
  if (/^\s*</.test(text) && /<(html|table|\?xml)/i.test(text.slice(0, 2000))) {
    const rows = tableFromHtml(text);
    if (rows) return { book: bookFromRows(rows, baseName(file.name)), notes: [], kind: 'html' };
    throw new Error('This file is not a spreadsheet that Local Sheets can read.');
  }
  return { book: bookFromRows(parseCsv(text), baseName(file.name)), notes: [], kind: 'csv' };
}
async function openFile(file, handle, confirmed) {
  if (!confirmed && !(await confirmLeave())) return;
  let r;
  try { r = await readSheetFile(file); }
  catch (e) { return ask({ title: 'This file could not be opened', text: (e && e.message) || String(e) }); }
  const keepHandle = r.kind === 'xlsx' && /\.xlsx$/i.test(file.name) && (r.ownFile || !r.notes.length) ? handle : null;
  loadBook({ book: r.book, name: baseName(file.name), handle: keepHandle, saved: keepHandle ? 'Opened from ' + file.name : '' });
  $('#banner').hidden = true;
  if (r.notes.length) showBanner(`Opened "${file.name}". Some parts can't be edited here and were left out: ${r.notes.join(', ')}. Saving makes a new file, so the original stays as it was.`);
  else if (r.kind === 'ods') showBanner(`Opened "${file.name}". Saving makes an Excel file (.xlsx), which LibreOffice opens too.`);
  else if (r.kind !== 'xlsx') showBanner(`Opened "${file.name}". Saving makes an Excel file (.xlsx); use Export to save it as CSV again.`);
  sizeCanvas(); render();
  return true;
}
async function newBookCmd() {
  if (!(await confirmLeave())) return;
  $('#banner').hidden = true;
  loadBook({ book: newBook(), name: 'Untitled spreadsheet' });
  sizeCanvas(); render();
}
async function openBookCmd() {
  if (!(await confirmLeave())) return;
  const r = await pickFile(OPEN_TYPES);
  if (r) await openFile(r.file, r.handle, true);
}
async function save(askWhere = false) {
  if (E && !commitEdit()) return false;
  try {
    const blob = await exportXlsx(book, calc);
    const res = await saveBlob(blob, safeName(ST.name) + '.xlsx', XLSX_TYPES, askWhere ? null : ST.handle, askWhere);
    if (!res) return false;
    if (!res.downloaded) { ST.handle = res.handle; ST.name = baseName(res.name); ST.saved = 'Saved to ' + res.name; }
    else { ST.saved = 'Downloaded ' + res.name; toast(`Saved "${res.name}" to your Downloads folder.`); }
    ST.dirty = false; updateSaveState(); saveDraft();
    return true;
  } catch (e) { ask({ title: 'Saving did not work', text: (e && e.message) || String(e) }); return false; }
}
async function exportCsv() {
  if (E && !commitEdit()) return;
  const blob = new Blob([csvFromSheet(book, book.active, calc)], { type: 'text/csv' });
  const nm = book.sheets.length > 1 ? `${ST.name} - ${cur().name}` : ST.name;
  const res = await saveBlob(blob, safeName(nm) + '.csv', CSV_TYPES, null, true);
  if (res && res.downloaded) toast(`Saved "${res.name}" to your Downloads folder.`);
  if (res && book.sheets.length > 1) toast(`Saved the sheet "${cur().name}". CSV files hold one sheet each.`);
}
function exportMenu(anchor) {
  showMenu(anchor, [
    { label: 'Excel workbook (.xlsx), as a new file', icon: 'save', run: () => save(true) },
    { label: 'CSV (this sheet)', icon: 'download', run: exportCsv },
    { label: 'PDF (through Print)', icon: 'print', run: () => printCmd() },
  ]);
}
/* printing: the used part of each sheet as a table, then the charts */
function usedBounds(s) {
  let r2 = -1, c2 = -1;
  for (const [k, cell] of s.cells) {
    const st = stOf(cell);
    if (!hasVal(cell) && !st.fill && !st.bb && !st.bt && !st.bl && !st.br) continue;
    const i = k.indexOf(','); r2 = Math.max(r2, +k.slice(0, i)); c2 = Math.max(c2, +k.slice(i + 1));
  }
  for (const m of s.merges) { r2 = Math.max(r2, m.r2); c2 = Math.max(c2, m.c2); }
  return { r2, c2 };
}
function sheetHtml(si) {
  const s = book.sheets[si], { r2, c2 } = usedBounds(s);
  if (r2 < 0) return '';
  const covered = new Set(), spans = new Map();
  for (const m of s.merges) { spans.set(cellKey(m.r1, m.c1), m); for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) if (r !== m.r1 || c !== m.c1) covered.add(cellKey(r, c)); }
  let out = '<table><colgroup>';
  for (let c = 0; c <= c2; c++) out += `<col style="width:${cw(c, s)}px">`;
  out += '</colgroup>';
  for (let r = 0; r <= r2; r++) {
    const hgt = rh(r, s); if (!hgt) continue;
    out += `<tr style="height:${hgt}px">`;
    for (let c = 0; c <= c2; c++) {
      const k = cellKey(r, c);
      if (covered.has(k) || !cw(c, s)) continue;
      const cell = s.cells.get(k), st = stOf(cell), m = spans.get(k);
      const d = hasVal(cell) ? shown(si, r, c, cell) : null;
      const align = d && !st.h ? `text-align:${d.align};` : '';
      const color = d && d.color ? `color:#${d.color};` : '';
      out += `<td${m ? ` colspan="${m.c2 - m.c1 + 1}" rowspan="${m.r2 - m.r1 + 1}"` : ''} style="${cellCss(st)}${align}${color}${st.size ? '' : ''}">${d ? htmlEsc(d.text) : ''}</td>`;
    }
    out += '</tr>';
  }
  return out + '</table>';
}
function buildPrint(all) {
  const area = $('#printArea');
  area.replaceChildren();
  const list = all ? book.sheets.map((_, i) => i) : [book.active];
  for (const si of list) {
    const s = book.sheets[si], sec = h('section');
    if (list.length > 1) sec.append(h('h3', {}, s.name));
    const html = sheetHtml(si);
    if (html) sec.insertAdjacentHTML('beforeend', html);
    for (const ch of s.charts) {
      const cv = document.createElement('canvas');
      drawChart(cv, ch, chartData(book, si, ch, calc));
      sec.append(h('img', { src: cv.toDataURL('image/png'), width: String(ch.w), height: String(ch.h), alt: ch.title || 'Chart' }));
    }
    if (!html && !s.charts.length) sec.append(h('p', {}, `"${s.name}" is empty.`));
    area.append(sec);
  }
}
async function printCmd() {
  if (E && !commitEdit()) return;
  let all = false;
  if (book.sheets.length > 1) {
    const v = await ask({ title: 'Print', text: 'Which sheets do you want to print? To make a PDF, choose "Save as PDF" in the print window.', buttons: [
      { label: 'Cancel', value: null }, { label: 'All sheets', value: 'all' }, { label: 'This sheet', value: 'one', primary: true }] });
    if (!v) return;
    all = v === 'all';
  }
  buildPrint(all); ST.printBuilt = true;
  window.print();
}

/* ====================================================================================
   STARTING UP
   ==================================================================================== */
function buildSelects() {
  $('#fontSel').replaceChildren(...FONTS.map(f => h('option', { value: f, style: `font-family:${famCss(f)}` }, f)));
  $('#sizeSel').replaceChildren(...SIZES.map(s => h('option', { value: String(s) }, String(s))));
}
const run = fn => () => { if (E && !commitEdit()) return; fn(); };
function wire() {
  $('#bNew').addEventListener('click', newBookCmd);
  $('#bOpen').addEventListener('click', openBookCmd);
  AutoSave.init({ app: APP, get: () => ST, blob: () => exportXlsx(book, calc), refresh: updateSaveState, draft: saveDraft, save: () => save(), banner: showBanner });
  $('#bSave').addEventListener('click', () => save());
  $('#bExport').addEventListener('click', e => exportMenu(e.currentTarget));
  $('#bPrint').addEventListener('click', () => printCmd());
  $('#bFind').addEventListener('click', () => openFind(false));
  $('#bTheme').addEventListener('click', () => { toggleTheme(); render(); });
  $('#bHelp').addEventListener('click', () => aboutDialog({ name: NAME, version: VERSION,
    what: 'A spreadsheet that opens and saves Excel (.xlsx) and CSV files. It works out over 100 Excel functions, keeps number formats, merged cells, frozen rows and charts.',
    shortcuts: [['Ctrl+S', 'Save'], ['Ctrl+O', 'Open'], ['F2', 'Edit the cell'], ['Enter / Tab', 'Save the cell and move'], ['Esc', 'Cancel typing'], ['Alt+Enter', 'New line in a cell'],
      ['Ctrl+Enter', 'Put what you typed in every selected cell'], ['F4', 'Switch between A1, $A$1, A$1 and $A1'], ['Ctrl+Arrow', 'Jump to the edge of the data'], ['Shift+Arrow', 'Select more cells'],
      ['Ctrl+D / Ctrl+R', 'Fill down / right'], ['Ctrl+;', "Today's date"], ['Alt+=', 'Sum'], ['Ctrl+Z / Ctrl+Y', 'Undo / redo'], ['Ctrl+B / I / U', 'Bold / italic / underline'],
      ['Ctrl+F / Ctrl+H', 'Find / replace'], ['Ctrl+Shift+V', 'Paste values only'], ['Ctrl+PageDown', 'Next sheet']] }));
  $('#bUndo').addEventListener('click', () => { undo(); focusGrid(); });
  $('#bRedo').addEventListener('click', () => { redo(); focusGrid(); });
  $('#fmtBtn').addEventListener('click', e => fmtMenu(e.currentTarget));
  $('#bCurrency').addEventListener('click', run(() => setFormat('$#,##0.00')));
  $('#bPercent').addEventListener('click', run(() => setFormat('0%')));
  $('#bDecLess').addEventListener('click', run(() => stepDec(-1)));
  $('#bDecMore').addEventListener('click', run(() => stepDec(1)));
  $('#fontSel').addEventListener('change', e => { const f = e.target.value; styleSel(st => { st.font = f === DEF_FONT ? null : f; return st; }); });
  $('#sizeSel').addEventListener('change', e => { const n = +e.target.value; styleSel(st => { st.size = n === DEF_SIZE ? null : n; return st; }); });
  $$('#bar [data-st]').forEach(b => b.addEventListener('click', run(() => toggleStyle(b.dataset.st))));
  $$('#bar [data-al]').forEach(b => b.addEventListener('click', run(() => setAlign(b.dataset.al))));
  $('#bColor').addEventListener('click', e => colorMenu(e.currentTarget, c => { ST.textColor = c || '000000'; $('#colorBar').style.background = '#' + ST.textColor; styleSel(st => { st.color = c && c !== '000000' ? c : null; return st; }); }, { noneLabel: 'Automatic (black)' }));
  $('#bFill').addEventListener('click', e => colorMenu(e.currentTarget, c => { if (c) { ST.fillColor = c; $('#fillBar').style.background = '#' + c; } styleSel(st => { st.fill = c || null; return st; }); }, { noneLabel: 'No fill' }));
  $('#bBorder').addEventListener('click', e => borderMenu(e.currentTarget));
  $('#bVAlign').addEventListener('click', e => showMenu(e.currentTarget, [['top', 'Top'], ['middle', 'Middle'], ['bottom', 'Bottom']].map(([v, l]) => ({ label: l, icon: (activeStyle().v || 'bottom') === v ? 'check' : null, run: () => styleSel(st => { st.v = v === 'bottom' ? null : v; return st; }) }))));
  $('#bWrap').addEventListener('click', run(() => { const on = !activeStyle().wrap; styleSel(st => { st.wrap = on; return st; }); }));
  $('#bMerge').addEventListener('click', e => mergeMenu(e.currentTarget));
  $('#bFreeze').addEventListener('click', e => freezeMenu(e.currentTarget));
  $('#bSort').addEventListener('click', e => showMenu(e.currentTarget, [{ label: 'Sort A → Z (smallest first)', icon: 'sort', run: () => sortSel(true) }, { label: 'Sort Z → A (largest first)', run: () => sortSel(false) }]));
  $('#bFunc').addEventListener('click', e => funcMenu(e.currentTarget));
  $('#bChart').addEventListener('click', () => chartDialog(null));
  $('#fileName').addEventListener('change', e => { ST.name = safeName(e.target.value) || 'Untitled spreadsheet'; ST.dirty = true; updateSaveState(); scheduleDraft(); });
  $('#fileName').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); focusGrid(); } });
  // grid
  canvas.addEventListener('pointerdown', onDown);
  canvas.addEventListener('pointermove', onMove);
  canvas.addEventListener('pointerup', onUp);
  canvas.addEventListener('pointercancel', () => { clearInterval(autoTimer); ST.drag = null; touch = null; });
  canvas.addEventListener('mousedown', e => e.preventDefault());   // keep the keyboard where it is (the cell editor while pointing)
  canvas.addEventListener('dblclick', onDblClick);
  canvas.addEventListener('contextmenu', onContext);
  gridWrap.addEventListener('wheel', e => {
    if (e.target === scroller || e.target === spacer || e.target === cellEd || e.target.closest('#find')) return;
    e.preventDefault();
    if (e.ctrlKey || e.metaKey) { zoomStep(e.deltaY < 0 ? 1 : -1); return; }
    const k = e.deltaMode === 1 ? 20 : e.deltaMode === 2 ? scroller.clientHeight : 1;
    let dx = e.deltaX * k, dy = e.deltaY * k;
    if (e.shiftKey && !dx) { dx = dy; dy = 0; }
    scroller.scrollLeft += dx; scroller.scrollTop += dy;
  }, { passive: false });
  scroller.addEventListener('scroll', () => {
    if (scroller.scrollTop + scroller.clientHeight > scroller.scrollHeight - 400 && ST.nRows < MAX_ROWS) { ST.nRows = Math.min(MAX_ROWS, ST.nRows + 300); updateSpacer(); }
    if (scroller.scrollLeft + scroller.clientWidth > scroller.scrollWidth - 300 && ST.nCols < MAX_COLS) { ST.nCols = Math.min(MAX_COLS, ST.nCols + 15); updateSpacer(); }
    render();
  });
  new ResizeObserver(() => { sizeCanvas(); render(); renderCharts(false); }).observe(gridWrap);
  addEventListener('resize', () => { sizeCanvas(); render(); });
  // keyboard on the grid: a hidden text box takes the keys, so typing starts editing (also with IME)
  kbd.addEventListener('keydown', onGridKey);
  kbd.addEventListener('input', e => { if (e.isComposing) return; const v = kbd.value; kbd.value = ''; if (v && !E && !ST.chartSel) startEdit(v, 'enter'); else focusGrid(); });
  kbd.addEventListener('compositionend', () => { const v = kbd.value; kbd.value = ''; if (v.trim() && !E) startEdit(v.replace(/^ /, ''), 'enter'); });
  // the cell editor and the formula bar
  cellEd.addEventListener('keydown', onEditorKey);
  fx.addEventListener('keydown', e => { if (!E && e.key !== 'Tab') startEdit(null, 'edit', 'fx'); onEditorKey(e); });
  cellEd.addEventListener('input', () => { if (!E) return; fx.value = cellEd.value; if (!E.internal) E.point = null; positionEditor(); updateAC(); render(); });
  fx.addEventListener('input', () => { if (!E) { startEdit(fx.value, 'edit', 'fx'); return; } cellEd.value = fx.value; if (!E.internal) E.point = null; positionEditor(); updateAC(); render(); });
  fx.addEventListener('focus', () => { if (!E) startEdit(null, 'edit', 'fx'); else if (E.src !== 'fx') { E.src = 'fx'; E.mode = 'edit'; } });
  cellEd.addEventListener('focus', () => { if (E && E.src !== 'cell') E.src = 'cell'; });
  cellEd.addEventListener('click', () => { if (E) { E.mode = 'edit'; E.point = null; updateAC(); } });
  fx.addEventListener('click', () => { if (E) { E.point = null; updateAC(); } });
  cellEd.addEventListener('blur', () => setTimeout(hideAC, 150));
  // name box
  nameBox.addEventListener('focus', () => nameBox.select());
  nameBox.addEventListener('keydown', e => {
    if (e.key === 'Enter') { e.preventDefault(); if (E && !commitEdit()) return; if (!goToName()) toast('Type a cell like B7 or a range like A1:C10.'); focusGrid(); }
    else if (e.key === 'Escape') { e.preventDefault(); updateUI(); focusGrid(); }
  });
  nameBox.addEventListener('blur', () => updateUI());
  // clipboard
  document.addEventListener('copy', e => { if (!gridHasFocus()) return; e.preventDefault(); copySel(e.clipboardData, false); });
  document.addEventListener('cut', e => { if (!gridHasFocus()) return; e.preventDefault(); copySel(e.clipboardData, true); });
  document.addEventListener('paste', e => {
    if (!gridHasFocus()) return;
    e.preventDefault();
    const files = e.clipboardData && e.clipboardData.files;
    if (files && files.length && !e.clipboardData.getData('text/plain')) return toast('Pictures cannot be pasted into Local Sheets yet.');
    pasteFrom(e.clipboardData, ST.pasteValues); ST.pasteValues = false;
  });
  // find
  $('#findQ').addEventListener('input', () => { clearTimeout(findTimer); findCur = -1; findTimer = setTimeout(() => runFind(false), 120); });
  $('#findQ').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); runFind(true, e.shiftKey ? -1 : 1); } else if (e.key === 'Escape') { e.preventDefault(); closeFind(); } });
  $('#findR').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); replaceOne(); } else if (e.key === 'Escape') { e.preventDefault(); closeFind(); } });
  for (const id of ['#findCase', '#findWhole', '#findAllSheets']) $(id).addEventListener('change', () => { findCur = -1; runFind(false); });
  $('#findNext').addEventListener('click', () => runFind(true, 1));
  $('#findPrev').addEventListener('click', () => runFind(true, -1));
  $('#findClose').addEventListener('click', closeFind);
  $('#findRep').addEventListener('click', replaceOne);
  $('#findAll').addEventListener('click', replaceAll);
  // zoom
  $('#zoomIn').addEventListener('click', () => zoomStep(1));
  $('#zoomOut').addEventListener('click', () => zoomStep(-1));
  $('#zoomVal').addEventListener('click', () => setZoom(1));
  // shortcuts that work anywhere
  document.addEventListener('keydown', e => {
    if (e.target.closest && e.target.closest('dialog')) return;
    const mod = isMod(e), k = e.key.toLowerCase();
    if (mod && !e.altKey) {
      if (k === 's') { e.preventDefault(); save(e.shiftKey); }
      else if (k === 'o') { e.preventDefault(); openBookCmd(); }
      else if (k === 'p') { e.preventDefault(); printCmd(); }
      else if (k === 'f' || k === 'h') { e.preventDefault(); openFind(k === 'h'); }
    }
  });
  addEventListener('beforeprint', () => { if (!ST.printBuilt) buildPrint(false); });
  addEventListener('afterprint', () => { ST.printBuilt = false; $('#printArea').replaceChildren(); });
  enableDrop((file, handle) => openFile(file, handle, false));
  guardUnload(() => ST.dirty);
  addEventListener('pagehide', () => { saveDraft(); });
  document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'hidden') saveDraft(); });
}
function welcomeBook() {
  const b = newBook(), s = b.sheets[0];
  const put = (ref, v, sty) => { const p = parseA1(ref), cell = typeof v === 'string' && v[0] === '=' ? { f: v.slice(1) } : { v }; if (sty) cell.s = styleIndex(b, sty); s.cells.set(cellKey(p.r, p.c), cell); };
  put('A1', 'Welcome to Local Sheets', { b: true, size: 18, color: '1E7B45' });
  put('A2', 'Everything stays on this computer: Local Sheets works without the internet and cannot send anything anywhere.', { color: '595959' });
  const head = { b: true, fill: 'D9EBE0', bb: 'thin' }, money = { fmt: '$#,##0.00' };
  put('A4', 'Item', head); put('B4', 'Amount', { ...head, h: 'right' });
  [['Rent', 1200], ['Groceries', 450], ['Transport', 120], ['Fun', 200]].forEach(([k, v], i) => { put('A' + (5 + i), k); put('B' + (5 + i), v, money); });
  put('A9', 'Total', { b: true, bt: 'thin' }); put('B9', '=SUM(B5:B8)', { ...money, b: true, bt: 'thin' });
  put('D4', 'Good to know', { b: true });
  ['Type in any cell. Start with = for a formula, like =SUM(B5:B8).',
    'Save makes an Excel file (.xlsx). Open reads Excel and CSV files; you can also drag one onto this window.',
    'Drag the small square at the corner of a selection to fill a series: 1, 2, 3… or Jan, Feb, Mar…',
    'Your work is kept in this browser as you go. Saving to a file is still the safe copy.',
    'Press New for an empty spreadsheet.'].forEach((t, i) => put('D' + (5 + i), t));
  s.colW.set(0, 150); s.colW.set(1, 110); s.colW.set(2, 30);
  s.rowH.set(0, 34);
  s.charts.push({ id: 'cwelcome', type: 'column', title: 'Monthly budget', src: { r1: 3, c1: 0, r2: 7, c2: 1 }, x: 0, y: Math.round(rowY(10, s)), w: 420, h: 250 });
  return b;
}
async function boot() {
  initTheme(); fillIcons(); buildSelects(); wire(); sizeCanvas();
  const d = await getDraft(APP);
  let restored = false;
  if (d && d.book && Array.isArray(d.book.sheets) && d.book.sheets.length) {
    try {
      loadBook({ book: bookFromDraft(d.book), name: d.name, handle: d.handle || null, saved: d.saved || '' });
      restored = true;
      if (d.zoom && d.zoom !== 1) setZoom(d.zoom);
      if (d.dirty) { ST.dirty = true; updateSaveState(); showBanner(`Your unsaved changes from ${new Date(d.time).toLocaleString()} were kept.`, [{ label: 'Save them now', run: () => save() }]); }
    } catch (e) { console.error(e); }
  }
  if (!restored) loadBook({ book: welcomeBook(), name: 'Welcome' });
  const opened = takeOpenedFile();
  if (opened && await openFile(opened.file, null, false)) noteOpenedFile(opened.path, showBanner);
}

/* ====================================================================================
   BUILT-IN SELF-TEST: open the page with ?selftest=1
   ==================================================================================== */
async function sheetsSelftest() {
  await coreSelftest();
  initTheme(); fillIcons(); buildSelects(); wire(); sizeCanvas();
  loadBook({ book: newBook(), name: 'Test' });
  const si = () => book.active, val = (ref, s = si()) => { const p = parseA1(ref); return calc.value(s, p.r, p.c); };
  const cellOf = (ref, s = cur()) => { const p = parseA1(ref); return s.cells.get(cellKey(p.r, p.c)); };
  const go = ref => { const p = parseRange(ref); setActive(p.r1, p.c1); if (p.r2 !== p.r1 || p.c2 !== p.c1) selectRange(p); };
  const type = (ref, text) => { go(ref); startEdit(text, 'enter'); commitEdit(1, 0); };
  const fakeDT = () => ({ d: {}, setData(k, v) { this.d[k] = v; }, getData(k) { return this.d[k] || ''; }, files: [] });

  // typing and formulas
  type('A1', '5'); type('A2', '7'); type('A3', '=a1+a2');
  ok('typing numbers', val('A1') === 5 && val('A2') === 7);
  ok('formula is tidied and worked out', cellOf('A3').f === 'A1+A2' && val('A3') === 12, JSON.stringify(cellOf('A3')));
  ok('Enter moves down', ST.cr === 3 && ST.cc === 0);
  type('B1', '=sum(A1:A3'); ok('missing bracket is closed', cellOf('B1').f === 'SUM(A1:A3)' && val('B1') === 24, cellOf('B1').f);
  type('B2', '$1,234.5'); ok('currency typed keeps a format', val('B2') === 1234.5 && stOf(cellOf('B2')).fmt === '$#,##0.00' && shown(si(), 1, 1, cellOf('B2')).text === '$1,234.50', stOf(cellOf('B2')).fmt);
  type('B3', '12.5%'); ok('percent typed', val('B3') === 0.125 && shown(si(), 2, 1, cellOf('B3')).text === '12.5%', shown(si(), 2, 1, cellOf('B3')).text);
  type('B4', '2026-12-25'); ok('date typed', typeof val('B4') === 'number' && isDateFormat(stOf(cellOf('B4')).fmt) && shown(si(), 3, 1, cellOf('B4')).text === '2026-12-25', shown(si(), 3, 1, cellOf('B4')).text);
  type('B5', "'00123"); ok('apostrophe keeps text', val('B5') === '00123' && editText(cellOf('B5'), null) === "'00123");
  type('C1', '=C1+1'); ok('circular reference is caught', isErr(val('C1')) && val('C1').code === '#CIRCULAR!');
  go('C2'); startEdit('=1+*2', 'enter'); ok('bad formula is not saved', !commitEdit() && E); cancelEdit();
  ok('Escape cancels typing', !E && !cellOf('C2'));

  // undo and redo
  type('D1', 'hello'); undo(); ok('undo', !cellOf('D1')); redo(); ok('redo', val('D1') === 'hello');

  // pointing with the arrow keys while typing a formula
  go('E1'); startEdit('=', 'enter'); pointMove(1, 0, false); pointMove(0, -1, false); pointMove(1, 0, true);
  ok('pointing puts cell names into a formula', cellEd.value === '=D2:D3', cellEd.value);
  commitEdit(0, 0); ok('pointed formula saved', cellOf('E1').f === 'D2:D3');
  clearSel('contents'); ok('clear contents', !cellOf('E1'));

  // insert and delete rows and columns move references
  go('A1'); insertRows('above');
  ok('insert row moves cells and formulas', val('A2') === 5 && cellOf('A4').f === 'A2+A3' && cellOf('B2').f === 'SUM(A2:A4)', cellOf('B2') && cellOf('B2').f);
  go('A1'); deleteRows(); ok('delete row moves them back', cellOf('A3').f === 'A1+A2' && cellOf('B1').f === 'SUM(A1:A3)');
  go('A1'); insertCols('left'); ok('insert column', cellOf('B3').f === 'B1+B2' && cellOf('C1').f === 'SUM(B1:B3)');
  undo(); ok('undo insert column', cellOf('A3').f === 'A1+A2' && cellOf('B1').f === 'SUM(A1:A3)');

  // sheets: formulas across sheets follow renames
  addSheet(); ok('add sheet', book.sheets.length === 2 && book.active === 1 && cur().name === 'Sheet2');
  type('A1', '=Sheet1!A1*2'); ok('formula reads another sheet', val('A1') === 10);
  renameSheet(0, 'Data X'); ok('rename sheet updates formulas', cellOf('A1').f === "'Data X'!A1*2" && val('A1') === 10, cellOf('A1').f);
  ok('sheet name check', !!checkSheetName('a/b', -1) && !!checkSheetName('data x', -1) && !checkSheetName('Fine', -1));
  duplicateSheet(1); ok('duplicate sheet', book.sheets.length === 3 && book.sheets[2].name === 'Sheet2 (2)' && val('A1', 2) === 10);
  await deleteSheet(2); await deleteSheet(0);
  ok('delete sheet: formulas that used it show #REF!', book.sheets.length === 1 && /#REF!/.test(cellOf('A1').f) && isErr(val('A1')), cellOf('A1') && cellOf('A1').f);
  undo(); undo(); ok('undo delete sheets', book.sheets.length === 3 && book.sheets[0].name === 'Data X');
  switchSheet(0); ok('switch sheet', book.active === 0 && val('A3') === 12);

  // filling
  type('G1', '1'); type('G2', '2'); go('G1:G2'); fillSeries({ r1: 0, c1: 6, r2: 1, c2: 6 }, { r1: 0, c1: 6, r2: 5, c2: 6 });
  ok('fill a number series', val('G6') === 6 && val('G4') === 4);
  type('H1', 'Item 1'); go('H1'); fillSeries({ r1: 0, c1: 7, r2: 0, c2: 7 }, { r1: 0, c1: 7, r2: 2, c2: 7 });
  ok('fill text with a number', val('H3') === 'Item 3', val('H3'));
  type('I1', 'Jan'); fillSeries({ r1: 0, c1: 8, r2: 0, c2: 8 }, { r1: 0, c1: 8, r2: 0, c2: 10 });
  ok('fill month names across', val('K1') === 'Mar' && val('J1') === 'Feb', val('K1'));
  type('J2', '=G1*10'); fillSeries({ r1: 1, c1: 9, r2: 1, c2: 9 }, { r1: 1, c1: 9, r2: 3, c2: 9 });
  ok('fill formulas move their references', cellOf('J4').f === 'G3*10' && val('J4') === 30);
  type('K2', '7'); go('K2:K4'); fillDir('down'); ok('Ctrl+D fills down', val('K4') === 7);

  // sorting (with a header row)
  type('M1', 'Name'); type('N1', 'Score'); type('M2', 'Cy'); type('N2', '30'); type('M3', 'Ann'); type('N3', '10'); type('M4', 'Bo'); type('N4', '20');
  setStyleAt(0, 12, { b: true });
  go('N2'); sortSel(true);
  ok('sort keeps the header and orders rows', val('M1') === 'Name' && val('M2') === 'Ann' && val('N2') === 10 && val('M4') === 'Cy', [val('M2'), val('M3'), val('M4')].join());
  sortSel(false); ok('sort Z to A', val('M2') === 'Cy' && val('N4') === 10);

  // copy and paste
  type('P1', '3'); type('P2', '=P1*2'); go('P1:P2');
  const dt = fakeDT(); copySel(dt, false);
  ok('copy writes text and a table', dt.getData('text/plain') === '3\r\n6\r\n' && /<table/.test(dt.getData('text/html')), JSON.stringify(dt.getData('text/plain')));
  go('Q5'); pasteFrom(dt, false); ok('paste moves relative references', cellOf('Q6').f === 'Q5*2' && val('Q6') === 6, cellOf('Q6') && cellOf('Q6').f);
  go('R5'); pasteFrom(dt, true); ok('paste values only', val('R6') === 6 && cellOf('R6').f == null);
  const ext = fakeDT(); ext.setData('text/plain', 'a\t1\r\nb\t"x\ty"\r\n'); go('S1'); pasteFrom(ext, false);
  ok('paste text from another app', val('S1') === 'a' && val('T1') === 1 && val('T2') === 'x\ty', val('T2'));
  const hx = fakeDT(); hx.setData('text/plain', 'zz'); hx.setData('text/html', '<table><tr><td colspan="2">wide</td><td>5</td></tr><tr><td>p<br>q</td><td>x</td><td>y</td></tr></table>'); go('S5'); pasteFrom(hx, false);
  ok('paste a table from a web page', val('S5') === 'wide' && val('U5') === 5 && val('S6') === 'p\nq', [val('S5'), val('U5'), val('S6')].join('|'));
  go('P1:P2'); const ct = fakeDT(); copySel(ct, true); go('W1'); pasteFrom(ct, false);
  ok('cut and paste moves cells', !cellOf('P1') && val('W1') === 3 && cellOf('W2').f === 'P1*2', cellOf('W2') && cellOf('W2').f);

  // formatting, merging, borders, freeze
  go('A1:B2'); toggleStyle('b'); ok('bold', activeStyle().b && stOf(cellOf('B2')).b);
  toggleStyle('b'); ok('bold off', !activeStyle().b);
  setFormat('0.00'); ok('number format', shown(si(), 0, 0, cellOf('A1')).text === '5.00');
  stepDec(1); ok('more decimals', stOf(cellOf('A1')).fmt === '0.000', stOf(cellOf('A1')).fmt);
  setBorders('outside'); ok('outside borders', stOf(cellOf('A1')).bt === 'thin' && stOf(cellOf('A1')).bl === 'thin' && !stOf(cellOf('A1')).br && stOf(cellOf('B2')).br === 'thin');
  go('Y1'); type('Y1', 'Title'); go('Y1:AA1'); await mergeSel('center');
  ok('merge and center', cur().merges.some(m => m.r1 === 0 && m.c1 === 24 && m.c2 === 26) && stOf(cellOf('Y1')).h === 'center');
  moveSel(0, 1); ok('moving right skips over the merged cells', ST.cc === 27, ST.cc);
  go('Y1'); await mergeSel('unmerge'); ok('unmerge', !cur().merges.length);
  setFreeze(1, 1); ok('freeze', cur().freeze.r === 1 && cur().freeze.c === 1);
  render(); draw();
  const P = view(), hit = hitCell(P.HW + 5, HH + 5, P); ok('frozen corner hit test', hit.r === 0 && hit.c === 0);
  const px = canvas.getContext('2d').getImageData(2, 2, 1, 1).data; ok('grid is drawn', px[3] === 255 && px[0] < 250, Array.from(px).join());

  // charts
  go('M1:N4'); cur().charts.push({ id: 'ct', type: 'pie', title: 'Scores', src: { r1: 0, c1: 12, r2: 3, c2: 13 }, x: 10, y: 10, w: 300, h: 200 }); renderCharts(true);
  ok('chart is drawn', !!$('.chart[data-id="ct"] canvas') && $('.chart[data-id="ct"] canvas').width > 0);
  const cd = chartData(book, 0, chartById('ct'), calc);
  ok('chart data', cd.cats.join() === 'Cy,Bo,Ann' && cd.series[0].name === 'Score' && cd.series[0].values.join() === '30,20,10', cd.cats.join() + ' ' + cd.series[0].values.join());

  // find and replace
  $('#findQ').value = 'item'; const hits = findAll(findOpts()); ok('find', hits.length === 3, hits.length);
  $('#findR').value = 'Thing'; const n = replaceAll(); ok('replace all', n === 3 && val('H2') === 'Thing 2', val('H2'));

  // Excel file round trip
  const blob = await exportXlsx(book, calc);
  const files = await unzip(blob);
  let wellFormed = true, bad = '';
  for (const [name, bytes] of files) if (/\.(xml|rels)$/.test(name)) { const x = new DOMParser().parseFromString(new TextDecoder().decode(bytes), 'application/xml'); if (x.getElementsByTagName('parsererror').length) { wellFormed = false; bad = name; } }
  ok('every part of the .xlsx is well-formed XML', wellFormed, bad);
  ok('.xlsx holds a chart', [...files.keys()].some(k => /xl\/charts\/chart\d+\.xml/.test(k)));
  const back = await importXlsx(blob), bb = back.book, c2 = new Calc(bb); c2.recalc();
  ok('OpenDocument formulas become ours', odsFormula('of:=SUM([.A1:.B2];[$Sheet2.C3])') === 'SUM(A1:B2,Sheet2!C3)' && odsFormula("of:=['My data'.$A$1:.B$4]") === "'My data'!$A$1:B$4" && odsFormula('of:=IF([.A1]>0;"a;b";"c")') === 'IF(A1>0,"a;b","c")',
    [odsFormula('of:=SUM([.A1:.B2];[$Sheet2.C3])'), odsFormula("of:=['My data'.$A$1:.B$4]")].join(' | '));
  const bv = (s, ref) => { const p = parseA1(ref); return c2.value(s, p.r, p.c); }, bc = (s, ref) => { const p = parseA1(ref); return bb.sheets[s].cells.get(cellKey(p.r, p.c)); };
  ok('round trip: sheets', bb.sheets.length === 3 && bb.sheets[0].name === 'Data X', bb.sheets.map(s => s.name).join());
  ok('round trip: values and formulas', bv(0, 'A3') === 12 && bc(0, 'A3').f === 'A1+A2' && bv(0, 'J4') === 30 && bv(1, 'A1') === 10 && bc(1, 'A1').f === "'Data X'!A1*2", [bv(0, 'A3'), bc(0, 'A3') && bc(0, 'A3').f, bv(1, 'A1')].join('|'));
  ok('round trip: text, dates, formats', bv(0, 'B5') === '00123' && bb.styles[bc(0, 'B2').s].fmt === '0.000' && bb.styles[bc(0, 'B3').s].fmt === '0.0%' && isDateFormat(bb.styles[bc(0, 'B4').s].fmt), bb.styles[bc(0, 'B2').s] && bb.styles[bc(0, 'B2').s].fmt);
  ok('round trip: borders and freeze', bb.styles[bc(0, 'A1').s].bt === 'thin' && bb.sheets[0].freeze.r === 1 && bb.sheets[0].freeze.c === 1);
  ok('round trip: chart', bb.sheets[0].charts.length === 1 && bb.sheets[0].charts[0].type === 'pie' && bb.sheets[0].charts[0].title === 'Scores', JSON.stringify(bb.sheets[0].charts[0]));
  ok('round trip: made by Local Sheets', back.ownFile && !back.notes.length, back.notes.join());

  // CSV
  const csvFile = new File(['Name,Amount,When\n"Smith, J",1200.5,2026-01-31\nLee,"3,000",\n'], 'people.csv', { type: 'text/csv' });
  const rc = await readSheetFile(csvFile), cb = rc.book, cc = new Calc(cb); cc.recalc();
  const cv = ref => { const p = parseA1(ref); return cc.value(0, p.r, p.c); };
  ok('open CSV', cv('A2') === 'Smith, J' && cv('B2') === 1200.5 && cv('B3') === 3000 && typeof cv('C2') === 'number' && cb.sheets[0].name === 'people', [cv('A2'), cv('B2'), cv('B3'), cv('C2')].join('|'));
  const out = csvFromSheet(cb, 0, cc); ok('save CSV', /^\uFEFFName,Amount,When\r\n"Smith, J",1200.5,2026-01-31\r\n/.test(out), JSON.stringify(out.slice(0, 60)));
  let refused = false; try { await readSheetFile(new File([new Uint8Array([0xD0, 0xCF, 0x11, 0xE0, 0, 0, 0, 0])], 'old.xls')); } catch (e) { refused = /old Excel file/.test(e.message); }
  ok('old .xls files get a clear message', refused);

  // drafts kept in this browser
  await saveDraft(); const d = await getDraft(APP);
  const db = d && bookFromDraft(d.book);
  ok('unsaved work is kept', !!db && db.sheets.length === 3 && db.sheets[0].cells.get(cellKey(2, 0)).f === 'A1+A2');
  await clearDraft(APP);

  // printing
  buildPrint(true); ok('print layout', $$('#printArea section').length === 3 && /Data X/.test($('#printArea').textContent) && $$('#printArea img').length === 1);
  $('#printArea').replaceChildren();

  // the welcome sheet
  const wb = welcomeBook(), wc = new Calc(wb); wc.recalc();
  ok('welcome sheet', wc.value(0, 8, 1) === 1970 && wb.sheets[0].charts.length === 1);
}
function setStyleAt(r, c, patch) {
  const old = cellAt(r, c);
  act('Format', () => putCell(book.active, r, c, { ...(old || {}), s: styleIndex(book, { ...stOf(old), ...patch }) }));
}

if (SELFTEST) runSelftest(async () => { await sheetsSelftest(); await autoSaveSelftest(ST, 'xlsx'); }); else boot().catch(e => { console.error(e); toast('Local Sheets could not start: ' + e.message, 8000); });
