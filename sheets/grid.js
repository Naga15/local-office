/* Local Sheets: the grid. Sizes and positions of rows and columns, drawing the cells on a canvas,
   and finding the cell under the pointer. Frozen rows/columns split the view into up to four panes. */
const HH = 24, DEF_FONT = 'Calibri', DEF_SIZE = 11;
const GRID_LINE = '#e1e3e6', SEL = '#1e7b45', SEL_FILL = 'rgba(30,123,69,0.11)';
const REF_COLORS = ['#2563eb', '#dc2626', '#7c3aed', '#0d9488', '#d97706', '#db2777'];
const BORDER_W = { thin: 1, medium: 2, thick: 3 };

let book = newBook(), calc = new Calc(book);
const ST = {
  name: 'Untitled spreadsheet', handle: null, dirty: false, saved: '', zoom: 1,
  ar: 0, ac: 0, er: 0, ec: 0,   // selection: anchor corner and the other corner
  cr: 0, cc: 0,                 // the active cell (inside the selection)
  nRows: 200, nCols: 30, cw: 0, chh: 0,
  clip: null, drag: null, chartSel: null, textColor: 'E11D48', fillColor: 'FDE047', findHits: null,
};
let E = null;   // the cell being edited: { si, r, c, mode: 'enter'|'edit', src: 'cell'|'fx', orig, point }
const canvas = $('#grid'), scroller = $('#scroller'), spacer = $('#spacer'), gridWrap = $('#gridWrap');
const MC = document.createElement('canvas').getContext('2d');   // for measuring text

const cur = () => book.sheets[book.active];
const cellAt = (r, c, s = cur()) => s.cells.get(cellKey(r, c));
const hasVal = x => !!x && (x.v != null || x.f != null);
const stOf = cell => (cell && book.styles[cell.s || 0]) || {};

/* ---------- sizes and positions ---------- */
const cw = (c, s = cur()) => s.colW.has(c) ? s.colW.get(c) : s.defW;
const rh = (r, s = cur()) => s.rowH.has(r) ? s.rowH.get(r) : s.defH;
const colX = (c, s = cur()) => axisPos(s.colW, s.defW, c);
const rowY = (r, s = cur()) => axisPos(s.rowH, s.defH, r);
// position (px from the sheet's top-left) -> row or column number
function locate(sizes, def, px) {
  if (px <= 0) return 0;
  const keys = [...sizes.keys()].sort((a, b) => a - b);
  let at = 0, pos = 0;
  for (const i of keys) {
    const span = (i - at) * def;
    if (px < pos + span) return at + Math.floor((px - pos) / def);
    pos += span;
    const sz = sizes.get(i);
    if (px < pos + sz) return i;
    pos += sz; at = i + 1;
  }
  return at + Math.floor((px - pos) / def);
}
const colAt = (x, s = cur()) => locate(s.colW, s.defW, x);
const rowAt = (y, s = cur()) => locate(s.rowH, s.defH, y);
const headW = () => Math.max(40, 16 + String(ST.nRows).length * 8);

function mergeAt(r, c, s = cur()) {
  for (const m of s.merges) if (r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2) return m;
  return null;
}
// The selection as a range, grown to cover any merged cells it touches.
function selRange() {
  let r1 = Math.min(ST.ar, ST.er), r2 = Math.max(ST.ar, ST.er), c1 = Math.min(ST.ac, ST.ec), c2 = Math.max(ST.ac, ST.ec);
  const ms = cur().merges;
  for (let changed = true, n = 0; changed && n < 50; n++) {
    changed = false;
    for (const m of ms) {
      if (m.r1 <= r2 && m.r2 >= r1 && m.c1 <= c2 && m.c2 >= c1 && (m.r1 < r1 || m.r2 > r2 || m.c1 < c1 || m.c2 > c2)) {
        r1 = Math.min(r1, m.r1); r2 = Math.max(r2, m.r2); c1 = Math.min(c1, m.c1); c2 = Math.max(c2, m.c2); changed = true;
      }
    }
  }
  return { r1, c1, r2, c2 };
}
const isSingle = rg => { if (rg.r1 === rg.r2 && rg.c1 === rg.c2) return true; const m = mergeAt(rg.r1, rg.c1); return !!m && m.r1 === rg.r1 && m.c1 === rg.c1 && m.r2 === rg.r2 && m.c2 === rg.c2; };

// The visible panes: frozen corner, frozen top rows, frozen left columns, and the scrolling part.
function view() {
  const s = cur(), Z = ST.zoom, HW = headW();
  const VW = ST.cw / Z, VH = ST.chh / Z;
  const fr = s.freeze.r || 0, fc = s.freeze.c || 0;
  const FW = colX(fc), FH = rowY(fr);
  const sx = scroller.scrollLeft / Z, sy = scroller.scrollTop / Z;
  const cA = colAt(FW + sx), cB = Math.min(MAX_COLS - 1, colAt(Math.max(FW + sx, sx + VW - HW)));
  const rA = rowAt(FH + sy), rB = Math.min(MAX_ROWS - 1, rowAt(Math.max(FH + sy, sy + VH - HH)));
  const dpr = window.devicePixelRatio || 1, K = Z * dpr, px1 = Math.max(1, Math.round(dpr));
  const P = { Z, HW, VW, VH, fr, fc, FW, FH, sx, sy, cA, cB, rA, rB, K, lw: px1 / K, snap: v => (Math.round(v * K) + px1 / 2) / K };
  P.list = [
    { x: HW, y: HH, w: FW, h: FH, ox: 0, oy: 0, c0: 0, c1: fc - 1, r0: 0, r1: fr - 1 },
    { x: HW + FW, y: HH, w: VW - HW - FW, h: FH, ox: sx, oy: 0, c0: cA, c1: cB, r0: 0, r1: fr - 1 },
    { x: HW, y: HH + FH, w: FW, h: VH - HH - FH, ox: 0, oy: sy, c0: 0, c1: fc - 1, r0: rA, r1: rB },
    { x: HW + FW, y: HH + FH, w: VW - HW - FW, h: VH - HH - FH, ox: sx, oy: sy, c0: cA, c1: cB, r0: rA, r1: rB },
  ].filter(p => p.w > 0 && p.h > 0 && p.c1 >= p.c0 && p.r1 >= p.r0);
  return P;
}
const rectIn = (p, P, r1, c1, r2, c2) => ({ x: P.HW + colX(c1) - p.ox, y: HH + rowY(r1) - p.oy, w: colX(c2 + 1) - colX(c1), h: rowY(r2 + 1) - rowY(r1) });
// A cell's rectangle on screen (in unzoomed px from the canvas's top-left).
function cellRect(r1, c1, r2 = r1, c2 = c1, P = view()) {
  const ox = c1 < P.fc ? 0 : P.sx, oy = r1 < P.fr ? 0 : P.sy;
  return { x: P.HW + colX(c1) - ox, y: HH + rowY(r1) - oy, w: colX(c2 + 1) - colX(c1), h: rowY(r2 + 1) - rowY(r1) };
}
function hitCell(x, y, P = view()) {
  const lx = x - P.HW, ly = y - HH;
  const c = lx < P.FW ? colAt(Math.max(0, lx)) : colAt(lx + P.sx);
  const r = ly < P.FH ? rowAt(Math.max(0, ly)) : rowAt(ly + P.sy);
  return { r: clamp(r, 0, MAX_ROWS - 1), c: clamp(c, 0, MAX_COLS - 1) };
}
const colScreenX = (c, P) => P.HW + colX(c) - (c < P.fc ? 0 : P.sx);
const rowScreenY = (r, P) => HH + rowY(r) - (r < P.fr ? 0 : P.sy);

/* ---------- what a cell shows ---------- */
const famCss = f => `"${String(f || DEF_FONT).replace(/["\\]/g, '')}", ${!f || f === 'Calibri' ? 'Carlito, ' : ''}"Segoe UI", Arial, sans-serif`;
const fontPx = st => (st.size || DEF_SIZE) * 4 / 3;
const fontCss = st => `${st.i ? 'italic ' : ''}${st.b ? 'bold ' : ''}${fontPx(st)}px ${famCss(st.font)}`;
function shown(si, r, c, cell) {
  const v = calc.value(si, r, c), st = stOf(cell);
  const f = formatValue(v, st.fmt);
  const align = st.h || (typeof v === 'number' ? 'right' : typeof v === 'boolean' || isErr(v) ? 'center' : 'left');
  return { v, st, text: f.text, color: f.color, align };
}
function wrapText(g, text, maxW) {
  const out = [];
  for (const para of String(text).split(/\r?\n/)) {
    const words = para.split(/(\s+)/);
    let line = '';
    for (const w of words) {
      if (!w) continue;
      const test = line + w;
      if (g.measureText(test).width <= maxW || !line.trim()) {
        if (g.measureText(test).width > maxW && !/\s/.test(w)) {   // one long word: break it
          let part = line;
          for (const ch of w) { if (g.measureText(part + ch).width > maxW && part) { out.push(part); part = ''; } part += ch; }
          line = part;
        } else line = test;
      } else { out.push(line.replace(/\s+$/, '')); line = /^\s+$/.test(w) ? '' : w; }
    }
    out.push(line.replace(/\s+$/, ''));
  }
  return out;
}

/* ---------- drawing ---------- */
let rafId = 0;
const render = () => { if (!rafId) rafId = requestAnimationFrame(() => { rafId = 0; draw(); }); };
function sizeCanvas() {
  const dpr = window.devicePixelRatio || 1;
  ST.cw = scroller.clientWidth; ST.chh = scroller.clientHeight;
  canvas.width = Math.max(1, Math.round(ST.cw * dpr)); canvas.height = Math.max(1, Math.round(ST.chh * dpr));
  canvas.style.width = ST.cw + 'px'; canvas.style.height = ST.chh + 'px';
}
function draw() {
  if (!ST.cw) sizeCanvas();
  const g = canvas.getContext('2d'), P = view(), dpr = window.devicePixelRatio || 1;
  g.setTransform(dpr * P.Z, 0, 0, dpr * P.Z, 0, 0);
  g.fillStyle = '#fff'; g.fillRect(0, 0, P.VW, P.VH);
  for (const p of P.list) { g.save(); g.beginPath(); g.rect(p.x, p.y, p.w, p.h); g.clip(); drawCells(g, p, P); g.restore(); }
  for (const p of P.list) { g.save(); g.beginPath(); g.rect(p.x, p.y, p.w, p.h); g.clip(); drawOverlays(g, p, P); g.restore(); }
  drawHeaders(g, P);
  g.strokeStyle = '#9aa1ab'; g.lineWidth = 1.5 / P.Z;
  if (P.fc) { const x = P.HW + P.FW; g.beginPath(); g.moveTo(x, 0); g.lineTo(x, P.VH); g.stroke(); }
  if (P.fr) { const y = HH + P.FH; g.beginPath(); g.moveTo(0, y); g.lineTo(P.VW, y); g.stroke(); }
  if (typeof afterDraw === 'function') afterDraw(P);
}
function drawCells(g, p, P) {
  const s = cur(), si = book.active, lw = P.lw;
  const lowest = p.c0 >= P.fc ? P.fc : 0, scanFrom = Math.max(lowest, p.c0 - 12);
  const xs = new Map();
  for (let c = scanFrom, x = P.HW + colX(scanFrom) - p.ox; c <= p.c1 + 1; c++) { xs.set(c, x); x += cw(c); }
  const cols = [], rows = [];
  for (let c = p.c0; c <= p.c1; c++) cols.push({ c, x: xs.get(c), w: cw(c) });
  for (let r = p.r0, y = HH + rowY(p.r0) - p.oy; r <= p.r1; r++) { const hgt = rh(r); rows.push({ r, y, h: hgt }); y += hgt; }
  const ms = s.merges.filter(m => m.r2 >= p.r0 && m.r1 <= p.r1 && m.c2 >= p.c0 - 12 && m.c1 <= p.c1);
  const mergeIn = (r, c) => { for (const m of ms) if (r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2) return m; return null; };
  // grid lines
  g.strokeStyle = GRID_LINE; g.lineWidth = lw; g.beginPath();
  for (const C of cols) { if (!C.w) continue; const x = P.snap(C.x + C.w); g.moveTo(x, p.y); g.lineTo(x, p.y + p.h); }
  for (const R of rows) { if (!R.h) continue; const y = P.snap(R.y + R.h); g.moveTo(p.x, y); g.lineTo(p.x + p.w, y); }
  g.stroke();
  // fills
  for (const R of rows) {
    if (!R.h) continue;
    for (const C of cols) {
      if (!C.w) continue;
      const cell = s.cells.get(cellKey(R.r, C.c));
      if (!cell || !cell.s) continue;
      const st = book.styles[cell.s];
      if (st && st.fill) { g.fillStyle = '#' + st.fill; g.fillRect(C.x, R.y, C.w + lw, R.h + lw); }
    }
  }
  // find results
  if (ST.findHits && ST.findHits.length) {
    g.fillStyle = 'rgba(250,204,21,0.45)';
    for (const hit of ST.findHits) if (hit.si === si && hit.r >= p.r0 && hit.r <= p.r1 && hit.c >= p.c0 && hit.c <= p.c1) { const rc = rectIn(p, P, hit.r, hit.c, hit.r, hit.c); g.fillRect(rc.x, rc.y, rc.w, rc.h); }
  }
  // merged cells cover the grid lines inside them
  for (const m of ms) {
    if (m.c2 < p.c0) continue;
    const rc = rectIn(p, P, m.r1, m.c1, m.r2, m.c2), st = stOf(s.cells.get(cellKey(m.r1, m.c1)));
    g.fillStyle = st.fill ? '#' + st.fill : '#fff';
    g.fillRect(rc.x + lw * 1.5, rc.y + lw * 1.5, rc.w - lw * 1.5, rc.h - lw * 1.5);
  }
  // text
  const isEmpty = (r, c) => !hasVal(s.cells.get(cellKey(r, c))) && !mergeAt(r, c, s);
  for (const R of rows) {
    if (!R.h) continue;
    for (let c = scanFrom; c <= p.c1; c++) {
      const cell = s.cells.get(cellKey(R.r, c));
      if (!hasVal(cell)) continue;
      if (mergeAt(R.r, c, s)) continue;
      const w = cw(c); if (!w) continue;
      const d = shown(si, R.r, c, cell);
      if (d.text === '') continue;
      drawCellText(g, P, d, xs.get(c), R.y, w, R.h, { r: R.r, c, isEmpty, xs, lowest, last: p.c1 + 1 });
    }
  }
  for (const m of ms) {
    const cell = s.cells.get(cellKey(m.r1, m.c1));
    if (!hasVal(cell)) continue;
    const rc = rectIn(p, P, m.r1, m.c1, m.r2, m.c2);
    drawCellText(g, P, shown(si, m.r1, m.c1, cell), rc.x, rc.y, rc.w, rc.h, null);
  }
  // borders
  for (const R of rows) {
    if (!R.h) continue;
    for (const C of cols) {
      const cell = s.cells.get(cellKey(R.r, C.c));
      if (!cell || !cell.s) continue;
      const st = book.styles[cell.s];
      if (!st || !(st.bl || st.br || st.bt || st.bb)) continue;
      const m = mergeIn(R.r, C.c);
      g.strokeStyle = st.bc ? '#' + st.bc : '#000';
      const edge = (kind, x1, y1, x2, y2, show) => {
        if (!st[kind] || !show) return;
        const wd = (BORDER_W[st[kind]] || 1) * Math.max(1, lw * P.Z) / P.Z;
        g.lineWidth = wd; g.beginPath();
        if (y1 === y2) { const y = P.snap(y1); g.moveTo(x1 - wd / 2, y); g.lineTo(x2 + wd / 2, y); }
        else { const x = P.snap(x1); g.moveTo(x, y1 - wd / 2); g.lineTo(x, y2 + wd / 2); }
        g.stroke();
      };
      const x1 = C.x, y1 = R.y, x2 = C.x + C.w, y2 = R.y + R.h;
      edge('bt', x1, y1, x2, y1, !m || R.r === m.r1);
      edge('bb', x1, y2, x2, y2, !m || R.r === m.r2);
      edge('bl', x1, y1, x1, y2, !m || C.c === m.c1);
      edge('br', x2, y1, x2, y2, !m || C.c === m.c2);
    }
  }
}
// spill: null for merged cells, else {r, c, isEmpty, xs, lowest, last} so long text can run into empty cells next to it
function drawCellText(g, P, d, x, y, w, hgt, spill) {
  const st = d.st, px = fontPx(st), pad = 3;
  g.font = fontCss(st);
  const wrap = !!st.wrap && typeof d.v === 'string';
  let text = wrap ? d.text : d.text.replace(/\r?\n/g, ' ');
  let tw = g.measureText(text).width;
  let x0 = x, x1 = x + w;
  if (typeof d.v === 'number' && tw > w - 2 * pad) {
    if (!st.fmt || /^general$/i.test(st.fmt)) {
      for (let p = 10; p >= 1 && tw > w - 2 * pad; p--) { text = formatGeneral(+d.v.toPrecision(p)); tw = g.measureText(text).width; }
    }
    if (tw > w - 2 * pad) { const hw = g.measureText('#').width || 6; text = '#'.repeat(Math.max(1, Math.floor((w - 2 * pad) / hw))); tw = g.measureText(text).width; }
  } else if (!wrap && spill && tw > w - 2 * pad) {
    const need = tw + 2 * pad;
    let cL = spill.c, cR = spill.c;
    const widthNow = () => spill.xs.get(cR + 1) != null ? spill.xs.get(cR + 1) - spill.xs.get(cL) : (spill.xs.get(cR) - spill.xs.get(cL)) + cw(cR);
    const canR = () => cR + 1 <= spill.last && spill.xs.has(cR + 2) && spill.isEmpty(spill.r, cR + 1);
    const canL = () => cL - 1 >= spill.lowest && spill.xs.has(cL - 1) && spill.isEmpty(spill.r, cL - 1);
    for (let n = 0; n < 60 && widthNow() < need; n++) {
      if (d.align === 'left' || d.align === 'justify' || d.align === 'fill') { if (canR()) cR++; else break; }
      else if (d.align === 'right') { if (canL()) cL--; else break; }
      else { const a = canL(), b = canR(); if (!a && !b) break; if (a) cL--; if (b) cR++; }
    }
    if (cL !== spill.c || cR !== spill.c) {
      x0 = spill.xs.get(cL); x1 = x0 + widthNow();
      // hide the grid lines the text runs across
      for (let c = cL; c < cR; c++) {
        const bx = P.snap(spill.xs.get(c + 1)), nb = stOf(cellAt(spill.r, c + 1)).fill || stOf(cellAt(spill.r, c)).fill;
        g.fillStyle = nb ? '#' + nb : '#fff';
        g.fillRect(bx - P.lw, y + P.lw, P.lw * 2, hgt - P.lw * 2);
      }
    }
  }
  g.fillStyle = d.color ? '#' + d.color : st.color ? '#' + st.color : '#000';
  g.textBaseline = 'alphabetic'; g.textAlign = 'left';
  const clipNeeded = wrap || tw > x1 - x0 - 2 * pad || px + 4 > hgt;
  if (clipNeeded) { g.save(); g.beginPath(); g.rect(x0, y, x1 - x0, hgt); g.clip(); }
  const lineH = px * 1.2;
  const lines = wrap ? wrapText(g, text, Math.max(4, w - 2 * pad)) : [text];
  const total = lines.length * lineH, va = st.v || 'bottom';
  let base = va === 'top' ? y + 2 + px * 0.92 : va === 'middle' ? y + (hgt - total) / 2 + px * 0.92 : y + hgt - 3 - total + lineH - px * 0.22;
  if (!wrap) base = va === 'top' ? y + 2 + px * 0.92 : va === 'middle' ? y + hgt / 2 + px * 0.34 : y + hgt - 3 - px * 0.2;
  for (const ln of lines) {
    const lwid = lines.length === 1 ? tw : g.measureText(ln).width;
    const tx = d.align === 'right' ? x + w - pad - lwid : d.align === 'center' || d.align === 'centerContinuous' ? x + (w - lwid) / 2 : x + pad;
    g.fillText(ln, tx, base);
    const thick = Math.max(P.lw, px / 15);
    if (st.u) g.fillRect(tx, base + px * 0.12, lwid, thick);
    if (st.s) g.fillRect(tx, base - px * 0.3, lwid, thick);
    base += lineH;
  }
  if (clipNeeded) g.restore();
}
function drawOverlays(g, p, P) {
  const Z = P.Z;
  // references in the formula being typed
  if (E) {
    for (const ref of editRefs()) {
      const rc = rectIn(p, P, ref.r1, ref.c1, ref.r2, ref.c2);
      g.fillStyle = ref.color + '14'; g.fillRect(rc.x, rc.y, rc.w, rc.h);
      g.strokeStyle = ref.color; g.lineWidth = 2 / Z; g.setLineDash(ref.point ? [5 / Z, 3 / Z] : []);
      g.strokeRect(rc.x + 1 / Z, rc.y + 1 / Z, rc.w - 1 / Z, rc.h - 1 / Z);
    }
    g.setLineDash([]);
  }
  // copied cells
  if (ST.clip && ST.clip.si === book.active) {
    const c = ST.clip, rc = rectIn(p, P, c.r1, c.c1, c.r2, c.c2);
    g.strokeStyle = SEL; g.lineWidth = 2 / Z; g.setLineDash([5 / Z, 4 / Z]);
    g.strokeRect(rc.x + 1 / Z, rc.y + 1 / Z, rc.w - 1 / Z, rc.h - 1 / Z); g.setLineDash([]);
  }
  // selection
  const rg = selRange(), rc = rectIn(p, P, rg.r1, rg.c1, rg.r2, rg.c2);
  const am = mergeAt(ST.cr, ST.cc), arc = am ? rectIn(p, P, am.r1, am.c1, am.r2, am.c2) : rectIn(p, P, ST.cr, ST.cc, ST.cr, ST.cc);
  const clampR = r => ({ x: Math.max(r.x, p.x - 10), y: Math.max(r.y, p.y - 10), x2: Math.min(r.x + r.w, p.x + p.w + 10), y2: Math.min(r.y + r.h, p.y + p.h + 10) });
  const R = clampR(rc);
  if (R.x2 > R.x && R.y2 > R.y) {
    if (!isSingle(rg)) {
      const A = clampR(arc);
      g.fillStyle = SEL_FILL; g.beginPath(); g.rect(R.x, R.y, R.x2 - R.x, R.y2 - R.y);
      if (A.x2 > A.x && A.y2 > A.y) g.rect(A.x, A.y, A.x2 - A.x, A.y2 - A.y);
      g.fill('evenodd');
    }
    g.strokeStyle = SEL; g.lineWidth = 2 / Z;
    g.strokeRect(rc.x + 0.5 / Z, rc.y + 0.5 / Z, rc.w - 0.5 / Z, rc.h - 0.5 / Z);
    if (!E || E.src === 'fx' && !E.point) {
      const hs = 7 / Z, hx = rc.x + rc.w - hs / 2, hy = rc.y + rc.h - hs / 2;
      g.fillStyle = '#fff'; g.fillRect(hx - 1 / Z, hy - 1 / Z, hs + 2 / Z, hs + 2 / Z);
      g.fillStyle = SEL; g.fillRect(hx, hy, hs, hs);
    }
  }
  // filling by dragging the corner
  if (ST.drag && ST.drag.type === 'fill' && ST.drag.to) {
    const t = ST.drag.to, tr = rectIn(p, P, t.r1, t.c1, t.r2, t.c2);
    g.strokeStyle = '#6b7280'; g.lineWidth = 1.5 / Z; g.setLineDash([4 / Z, 3 / Z]);
    g.strokeRect(tr.x + 1 / Z, tr.y + 1 / Z, tr.w - 2 / Z, tr.h - 2 / Z); g.setLineDash([]);
  }
}
function headColors() {
  return document.body.classList.contains('dark')
    ? { bg: '#252a31', line: '#3a414b', ink: '#aeb6c2', selBg: '#2b4a3b', selInk: '#bbf7d0', all: '#3f8f63' }
    : { bg: '#f5f6f7', line: '#d5d8dd', ink: '#5f6670', selBg: '#d9ebe0', selInk: '#14532d', all: '#9fcfb2' };
}
function drawHeaders(g, P) {
  const HC = headColors(), rg = selRange(), lw = P.lw;
  const allRows = rg.r1 === 0 && rg.r2 === MAX_ROWS - 1, allCols = rg.c1 === 0 && rg.c2 === MAX_COLS - 1;
  g.fillStyle = HC.bg; g.fillRect(0, 0, P.VW, HH); g.fillRect(0, 0, P.HW, P.VH);
  g.font = '12px "Segoe UI", system-ui, sans-serif'; g.textBaseline = 'middle'; g.textAlign = 'center';
  const colSegs = [{ x0: P.HW, x1: P.HW + P.FW, ox: 0, c0: 0, c1: P.fc - 1 }, { x0: P.HW + P.FW, x1: P.VW, ox: P.sx, c0: P.cA, c1: P.cB }];
  for (const sg of colSegs) {
    if (sg.x1 <= sg.x0 || sg.c1 < sg.c0) continue;
    g.save(); g.beginPath(); g.rect(sg.x0, 0, sg.x1 - sg.x0, HH); g.clip();
    for (let c = sg.c0, x = P.HW + colX(sg.c0) - sg.ox; c <= sg.c1; c++) {
      const w = cw(c);
      if (w) {
        const on = c >= rg.c1 && c <= rg.c2;
        if (on) { g.fillStyle = HC.selBg; g.fillRect(x, 0, w, HH); g.fillStyle = SEL; g.fillRect(x, HH - 2 / P.Z, w, 2 / P.Z); }
        g.fillStyle = on ? HC.selInk : HC.ink; g.font = `${on && allRows ? '600 ' : ''}12px "Segoe UI", system-ui, sans-serif`;
        g.fillText(colName(c), x + w / 2, HH / 2 + 0.5, w - 2);
        g.fillStyle = HC.line; g.fillRect(P.snap(x + w) - lw / 2, 0, lw, HH);
      }
      x += w;
    }
    g.restore();
  }
  const rowSegs = [{ y0: HH, y1: HH + P.FH, oy: 0, r0: 0, r1: P.fr - 1 }, { y0: HH + P.FH, y1: P.VH, oy: P.sy, r0: P.rA, r1: P.rB }];
  for (const sg of rowSegs) {
    if (sg.y1 <= sg.y0 || sg.r1 < sg.r0) continue;
    g.save(); g.beginPath(); g.rect(0, sg.y0, P.HW, sg.y1 - sg.y0); g.clip();
    for (let r = sg.r0, y = HH + rowY(sg.r0) - sg.oy; r <= sg.r1; r++) {
      const hgt = rh(r);
      if (hgt) {
        const on = r >= rg.r1 && r <= rg.r2;
        if (on) { g.fillStyle = HC.selBg; g.fillRect(0, y, P.HW, hgt); g.fillStyle = SEL; g.fillRect(P.HW - 2 / P.Z, y, 2 / P.Z, hgt); }
        g.fillStyle = on ? HC.selInk : HC.ink; g.font = `${on && allCols ? '600 ' : ''}12px "Segoe UI", system-ui, sans-serif`;
        if (hgt > 9) g.fillText(String(r + 1), P.HW / 2, y + hgt / 2 + 0.5, P.HW - 4);
        g.fillStyle = HC.line; g.fillRect(0, P.snap(y + hgt) - lw / 2, P.HW, lw);
      }
      y += hgt;
    }
    g.restore();
  }
  g.fillStyle = HC.bg; g.fillRect(0, 0, P.HW, HH);
  g.fillStyle = allRows && allCols ? SEL : HC.all; g.beginPath(); g.moveTo(P.HW - 4, 5); g.lineTo(P.HW - 4, HH - 4); g.lineTo(P.HW - HH + 9, HH - 4); g.closePath(); g.fill();
  g.fillStyle = HC.line; g.fillRect(0, P.snap(HH) - lw, P.VW, lw); g.fillRect(P.snap(P.HW) - lw, 0, lw, P.VH);
}
