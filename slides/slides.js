/* Local Slides: an offline presentation editor that opens and saves PowerPoint (.pptx) files. */
const APP = 'slides', NAME = 'Local Slides', VERSION = '1.1.0';
const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
const PPTX_TYPES = [{ description: 'PowerPoint presentation', accept: { [PPTX_MIME]: ['.pptx'] } }];
const OPEN_TYPES = [{ description: 'Presentations', accept: { [PPTX_MIME]: ['.pptx'], 'application/vnd.openxmlformats-officedocument.presentationml.slideshow': ['.ppsx'], 'application/vnd.openxmlformats-officedocument.presentationml.template': ['.potx'] } }];
const IMAGE_TYPES = [{ description: 'Pictures', accept: { 'image/*': ['.png', '.jpg', '.jpeg', '.gif', '.bmp', '.webp', '.svg'] } }];
const FONTS = ['Calibri', 'Calibri Light', 'Arial', 'Arial Black', 'Segoe UI', 'Segoe UI Semibold', 'Aptos', 'Georgia', 'Cambria', 'Times New Roman', 'Garamond', 'Verdana', 'Tahoma', 'Trebuchet MS', 'Century Gothic', 'Franklin Gothic Medium', 'Impact', 'Consolas', 'Courier New', 'Comic Sans MS'];
const SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 66, 72, 80, 96];
const ZOOMS = [0.25, 0.33, 0.5, 0.67, 0.75, 0.9, 1, 1.25, 1.5, 2, 3];   // 1 = actual size
const PX_PT = 4 / 3;
const SHAPE_LIST = ['rect', 'roundRect', 'ellipse', 'triangle', 'rtTriangle', 'diamond', 'parallelogram', 'trapezoid', 'pentagon', 'hexagon', 'octagon', 'star5',
  'rightArrow', 'leftArrow', 'upArrow', 'downArrow', 'chevron', 'homePlate', 'plus', 'heart', 'wedgeRectCallout', 'flowChartTerminator', 'snip1Rect', 'donut'];
const SHAPE_NAMES = { rect: 'Rectangle', roundRect: 'Rounded rectangle', ellipse: 'Oval', triangle: 'Triangle', rtTriangle: 'Right triangle', diamond: 'Diamond', parallelogram: 'Parallelogram',
  trapezoid: 'Trapezoid', pentagon: 'Pentagon', hexagon: 'Hexagon', octagon: 'Octagon', star5: 'Star', rightArrow: 'Right arrow', leftArrow: 'Left arrow', upArrow: 'Up arrow', downArrow: 'Down arrow',
  chevron: 'Chevron', homePlate: 'Pentagon arrow', plus: 'Plus', heart: 'Heart', wedgeRectCallout: 'Callout', flowChartTerminator: 'Pill', snip1Rect: 'Snipped rectangle', donut: 'Ring' };
const HINTS = { title: 'Click to add title', subtitle: 'Click to add subtitle', body: 'Click to add text' };

const S = { name: 'Untitled presentation', handle: null, dirty: false, saved: '', cur: 0, sel: [], zoom: 0, scale: 1, editing: null,
  textColor: 'E11D48', fillColor: '2563EB', lineColor: '1F2937', clip: null, clipStamp: '', editRange: null, editSize: null };
let deck = null, media = new Map();
const round2 = v => Math.round(v * 100) / 100;

/* ---------- the model ---------- */
const LAYOUTS = {
  title: { name: 'Title slide', els: [
    { role: 'title', x: 80, y: 136, w: 800, h: 136, sz: 54, anchor: 'b', al: 'ctr' },
    { role: 'subtitle', x: 140, y: 290, w: 680, h: 80, sz: 24, al: 'ctr', tone: 'muted' }] },
  content: { name: 'Title and content', els: [
    { role: 'title', x: 50, y: 26, w: 860, h: 84, sz: 38, anchor: 'ctr' },
    { role: 'body', x: 50, y: 124, w: 860, h: 380, sz: 24, bu: '•' }] },
  two: { name: 'Two columns', els: [
    { role: 'title', x: 50, y: 26, w: 860, h: 84, sz: 38, anchor: 'ctr' },
    { role: 'body', x: 50, y: 124, w: 420, h: 380, sz: 22, bu: '•' },
    { role: 'body', x: 490, y: 124, w: 420, h: 380, sz: 22, bu: '•' }] },
  section: { name: 'Section header', els: [
    { role: 'title', x: 70, y: 170, w: 820, h: 120, sz: 48, anchor: 'b' },
    { role: 'subtitle', x: 70, y: 300, w: 820, h: 64, sz: 22, tone: 'muted' }] },
  titleOnly: { name: 'Title only', els: [{ role: 'title', x: 50, y: 26, w: 860, h: 84, sz: 38, anchor: 'ctr' }] },
  blank: { name: 'Blank', els: [] },
};
function layoutEl(spec, w, h) {
  const sx = w / 960, sy = h / 540;
  const para = { runs: [] };
  if (spec.al) para.al = spec.al;
  if (spec.bu) para.bu = spec.bu;
  const text = { paras: [para], sz: round2(spec.sz * Math.min(sx, sy)), anchor: spec.anchor || 't' };
  if (spec.tone) text.tone = spec.tone;
  return { id: newId(), type: 'text', role: spec.role, x: round2(spec.x * sx), y: round2(spec.y * sy), w: round2(spec.w * sx), h: round2(spec.h * sy), rot: 0, text };
}
function makeSlide(layout = 'content', d = deck) {
  return { id: newId(), layout, els: (LAYOUTS[layout] || LAYOUTS.blank).els.map(sp => layoutEl(sp, d.w, d.h)), notes: '' };
}
function newDeck(themeKey = 'plain') {
  const d = { w: 960, h: 540, theme: { ...THEMES[themeKey], key: themeKey }, slides: [] };
  d.slides.push(makeSlide('title', d));
  return d;
}
const curSlide = () => deck.slides[S.cur];
const elById = (id, s = curSlide()) => s ? s.els.find(e => e.id === id) || null : null;
const selEls = () => S.sel.map(id => elById(id)).filter(Boolean);
const stageNode = id => $(`#stage .el[data-id="${id}"]`);
const canText = el => el && (el.type === 'text' || el.type === 'shape' || el.type === 'table');
const isEmptyText = t => !t || !t.paras || t.paras.every(p => p.runs.every(r => !r.t.trim()));
const emptyText = el => ({ paras: [{ runs: [], ...(el.type === 'shape' ? { al: 'ctr' } : {}) }], anchor: el.type === 'shape' ? 'ctr' : 't' });
function allParas(el) {
  if (el.type === 'table') return el.table.rows.flatMap(r => r.cells.flatMap(c => c.paras));
  if (!el.text) return [];
  return el.text.paras;
}
const allRuns = el => allParas(el).flatMap(p => [...p.runs.filter(r => r.t !== '\n'), ...(p.runs.length ? [] : [p.end || (p.end = {})])]);
function usedMedia(d = deck) {
  const ids = new Set();
  for (const s of d.slides) { if (s.bgImg) ids.add(s.bgImg); for (const el of s.els) if (el.img) ids.add(el.img); }
  return ids;
}
const mediaUrls = new Map();
function mediaUrl(id) {
  if (mediaUrls.has(id)) return mediaUrls.get(id);
  const m = media.get(id);
  if (!m) return null;
  const b = dataUrlToBytes(m.data);
  const url = b ? URL.createObjectURL(new Blob([b.bytes], { type: b.mime })) : m.data;
  mediaUrls.set(id, url);
  return url;
}
function addMedia(dataUrl) {
  for (const [id, m] of media) if (m.data === dataUrl) return id;
  const id = 'm' + newId(), mm = /^data:([^;,]*)/.exec(dataUrl);
  media.set(id, { data: dataUrl, mime: mm ? mm[1] : 'image/png' });
  return id;
}

/* ---------- drawing a slide ---------- */
const SERIF_RE = /georgia|cambria|times|garamond|book antiqua|palatino|serif/i, MONO_RE = /consolas|courier|mono/i;
const famCss = f => `"${String(f || 'Calibri').replace(/["\\]/g, '')}", ${MONO_RE.test(f) ? 'Consolas, "Courier New", monospace' : SERIF_RE.test(f) ? 'Georgia, "Times New Roman", serif' : '"Segoe UI", Calibri, Carlito, Arial, sans-serif'}`;
const firstFamily = s => (s || '').split(',')[0].trim().replace(/^["']|["']$/g, '');
const ALIGN_CSS = { ctr: 'center', r: 'right', just: 'justify' };
const DASHES = { dash: [4, 3], sysDash: [3, 1], dot: [1, 1], sysDot: [1, 1], lgDash: [8, 3], dashDot: [4, 3, 1, 3], lgDashDot: [8, 3, 1, 3], sysDashDot: [3, 1, 1, 1] };
const dashCss = l => l && l.dash && DASHES[l.dash] ? DASHES[l.dash].map(v => v * Math.max(1, l.w)).join(' ') : '';
const SVG_NS = 'http://www.w3.org/2000/svg';
function svgEl(tag, attrs) { const e = document.createElementNS(SVG_NS, tag); for (const [k, v] of Object.entries(attrs)) if (v != null && v !== '') e.setAttribute(k, v); return e; }

function renderSlide(s, { hints = false } = {}) {
  const d = h('div', { class: 'slide' });
  d.style.width = deck.w + 'px'; d.style.height = deck.h + 'px';
  const bg = s.bg || deck.theme.bg;
  d.style.backgroundColor = '#' + bg;
  const bu = s.bgImg && mediaUrl(s.bgImg);
  if (bu) d.style.backgroundImage = `url("${bu}")`;
  if (isDarkHex(bg)) d.classList.add('dark');
  for (const el of s.els) { try { d.append(renderEl(el, hints)); } catch (e) { console.error(e); } }
  return d;
}
function placeNode(n, el) {
  n.style.left = el.x + 'px'; n.style.top = el.y + 'px';
  n.style.width = Math.max(0, el.w) + 'px'; n.style.height = Math.max(0, el.h) + 'px';
  n.style.transform = el.rot ? `rotate(${el.rot}deg)` : '';
}
function renderEl(el, hints) {
  const n = h('div', { class: 'el ' + el.type, 'data-id': el.id });
  placeNode(n, el);
  if (el.type === 'shape') n.append(shapeSvg(el));
  else if (el.type === 'line') n.append(lineSvg(el));
  else if (el.type === 'image') imageInto(n, el);
  else if (el.type === 'table') n.append(tableNode(el));
  if (el.type === 'text' && (el.fill || el.line)) {
    if (el.fill) n.style.backgroundColor = '#' + el.fill;
    if (el.line) n.style.outline = `${el.line.w}px ${el.line.dash ? 'dashed' : 'solid'} #${el.line.c}`, n.style.outlineOffset = `-${el.line.w / 2}px`;
  }
  if ((el.type === 'text' || el.type === 'shape') && el.text) {
    n.append(textNode(el));
    if (el.type === 'text' && el.text.autoH) n.classList.add('auto');
    if (hints && el.role && isEmptyText(el.text)) addHint(n, el);
  }
  return n;
}
function addHint(n, el) {
  const t = el.text, ins = t.inset || INSET, p0 = t.paras[0] || {};
  n.classList.add('hinted');
  n.append(h('div', { class: 'hintBox' }));
  const hint = h('div', { class: 'hint' }, HINTS[el.role] || HINTS.body);
  Object.assign(hint.style, { left: ins[0] + (p0.bu ? INDENT : 0) + 'px', right: ins[2] + 'px', top: ins[1] + 'px', bottom: ins[3] + 'px', display: 'flex', flexDirection: 'column',
    justifyContent: { t: 'flex-start', ctr: 'center', b: 'flex-end' }[t.anchor || 't'], textAlign: ALIGN_CSS[p0.al] || 'left', fontSize: sizeFor(el) + 'px', fontFamily: famCss(fontFor(el, deck)), whiteSpace: 'normal', lineHeight: 1.2 });
  n.append(hint);
}
function shapeSvg(el) {
  const w = Math.max(0.01, el.w), hh = Math.max(0.01, el.h), path = (SHAPE_PATHS[el.shape] || SHAPE_PATHS.rect)(w, hh);
  const svg = svgEl('svg', { class: 'geo', width: w, height: hh, viewBox: `0 0 ${w} ${hh}` });
  const g = svgEl('g', { transform: `${el.flipH ? `translate(${w},0) scale(-1,1)` : ''} ${el.flipV ? `translate(0,${hh}) scale(1,-1)` : ''}`.trim() });
  g.append(svgEl('path', { d: path, fill: el.fill ? '#' + el.fill : 'none', 'fill-rule': 'evenodd', stroke: el.line ? '#' + el.line.c : 'none', 'stroke-width': el.line ? el.line.w : 0,
    'stroke-dasharray': dashCss(el.line), 'stroke-linejoin': 'round' }));
  svg.append(g);
  return svg;
}
function lineEnds(el) {
  let x1 = el.flipH ? el.x + el.w : el.x, y1 = el.flipV ? el.y + el.h : el.y, x2 = el.flipH ? el.x : el.x + el.w, y2 = el.flipV ? el.y : el.y + el.h;
  if (el.rot) {
    const cx = el.x + el.w / 2, cy = el.y + el.h / 2, a = el.rot * Math.PI / 180, c = Math.cos(a), s = Math.sin(a);
    const r = (x, y) => [cx + (x - cx) * c - (y - cy) * s, cy + (x - cx) * s + (y - cy) * c];
    [x1, y1] = r(x1, y1); [x2, y2] = r(x2, y2);
  }
  return { x1, y1, x2, y2 };
}
function setLineEnds(el, x1, y1, x2, y2) {
  el.x = round2(Math.min(x1, x2)); el.y = round2(Math.min(y1, y2)); el.w = round2(Math.abs(x2 - x1)); el.h = round2(Math.abs(y2 - y1));
  el.flipH = x2 < x1 || undefined; el.flipV = y2 < y1 || undefined; el.rot = 0;
}
function arrowHead(x1, y1, x2, y2, w) {   // triangle at (x2, y2) pointing away from (x1, y1)
  const a = Math.atan2(y2 - y1, x2 - x1), L = Math.max(6, w * 3.2), W = Math.max(4, w * 2.2);
  const bx = x2 - Math.cos(a) * L, by = y2 - Math.sin(a) * L, nx = -Math.sin(a) * W / 2, ny = Math.cos(a) * W / 2;
  return { pts: `${x2},${y2} ${bx + nx},${by + ny} ${bx - nx},${by - ny}`, bx, by };
}
function lineSvg(el) {
  const w = el.w, hh = el.h, ln = el.line || { c: '000000', w: 1 };
  const svg = svgEl('svg', { class: 'geo', width: Math.max(1, w), height: Math.max(1, hh) });
  let x1 = el.flipH ? w : 0, y1 = el.flipV ? hh : 0, x2 = el.flipH ? 0 : w, y2 = el.flipV ? 0 : hh;
  const col = '#' + ln.c, heads = [];
  if (el.arrow === 'end' || el.arrow === 'both') { const a = arrowHead(x1, y1, x2, y2, ln.w); heads.push(a.pts); x2 = a.bx; y2 = a.by; }
  if (el.arrow === 'start' || el.arrow === 'both') { const a = arrowHead(x2, y2, x1, y1, ln.w); heads.push(a.pts); x1 = a.bx; y1 = a.by; }
  svg.append(svgEl('line', { x1, y1, x2, y2, stroke: col, 'stroke-width': ln.w, 'stroke-dasharray': dashCss(ln), 'stroke-linecap': 'butt' }));
  for (const p of heads) svg.append(svgEl('polygon', { points: p, fill: col }));
  svg.append(svgEl('line', { class: 'hit', x1: el.flipH ? w : 0, y1: el.flipV ? hh : 0, x2: el.flipH ? 0 : w, y2: el.flipV ? 0 : hh, stroke: 'transparent', 'stroke-width': Math.max(12, ln.w + 8) }));
  return svg;
}
function imageInto(n, el) {
  const url = el.img && mediaUrl(el.img);
  if (!url) { n.style.background = '#e5e7eb'; n.append(h('div', { style: 'position:absolute;inset:0;display:grid;place-items:center;color:#6b7280;font:14px "Segoe UI",sans-serif' }, 'Picture')); return; }
  const c = el.crop || { l: 0, t: 0, r: 0, b: 0 };
  const fw = el.w / Math.max(0.01, 1 - c.l - c.r), fh = el.h / Math.max(0.01, 1 - c.t - c.b);
  const img = h('img', { src: url, alt: el.alt || '', draggable: 'false' });
  Object.assign(img.style, { width: fw + 'px', height: fh + 'px', left: -c.l * fw + 'px', top: -c.t * fh + 'px' });
  if (el.flipH || el.flipV) { img.style.transformOrigin = `${c.l * fw + el.w / 2}px ${c.t * fh + el.h / 2}px`; img.style.transform = `scale(${el.flipH ? -1 : 1},${el.flipV ? -1 : 1})`; }
  n.append(img);
  if (el.line) n.append(h('div', { style: `position:absolute;inset:0;border:${el.line.w}px ${el.line.dash ? 'dashed' : 'solid'} #${el.line.c};pointer-events:none` }));
}
function textNode(el) {
  const t = el.text, tx = h('div', { class: 'tx' }), ins = t.inset || INSET;
  tx.style.padding = `${ins[1]}px ${ins[2]}px ${ins[3]}px ${ins[0]}px`;
  tx.style.justifyContent = { t: 'flex-start', ctr: 'center', b: 'flex-end' }[t.anchor || 't'];
  tx.style.fontFamily = famCss(fontFor(el, deck)); tx.style.color = '#' + textColorFor(el, deck); tx.style.fontSize = sizeFor(el) + 'px';
  for (const p of (t.paras.length ? t.paras : [{ runs: [] }])) tx.append(paraNode(p));
  return tx;
}
function paraNode(p) {
  const d = h('div', { class: 'p' + (p.runs.some(r => r.t && r.t !== '\n') ? '' : ' e'), 'data-lvl': p.lvl || 0 });
  if (p.bu) d.dataset.bu = p.bu;
  if (p.al && p.al !== 'l') d.style.textAlign = ALIGN_CSS[p.al] || 'left';
  if (p.sb) { d.style.marginTop = p.sb + 'px'; d.dataset.sb = p.sb; }
  if (p.sa) { d.style.marginBottom = p.sa + 'px'; d.dataset.sa = p.sa; }
  d.style.lineHeight = String(round2(1.2 * (p.ls || 1)));
  if (p.ls) d.dataset.ls = p.ls;
  const first = p.runs.find(r => r.t !== '\n') || p.end || {};
  if (first.sz) d.style.fontSize = first.sz + 'px';
  if (first.c) d.style.color = '#' + first.c;
  if (first.f) d.style.fontFamily = famCss(first.f);
  if (first.b) d.style.fontWeight = 'bold';
  for (const r of p.runs) d.append(r.t === '\n' ? h('br') : runNode(r));
  if (!p.runs.length || p.runs[p.runs.length - 1].t === '\n') d.append(h('br'));
  return d;
}
function runNode(r) {
  const sp = h('span'); sp.textContent = r.t;
  const st = sp.style;
  st.fontWeight = r.b ? 'bold' : 'normal';
  if (r.i) st.fontStyle = 'italic';
  const dec = [r.u && 'underline', r.s && 'line-through'].filter(Boolean).join(' ');
  if (dec) st.textDecoration = dec;
  if (r.c) st.color = '#' + r.c;
  if (r.sz) st.fontSize = r.sz + 'px';
  if (r.f) st.fontFamily = famCss(r.f);
  return sp;
}
function tableNode(el) {
  const tb = el.table, total = tb.cols.reduce((a, b) => a + b, 0) || 1, k = el.w / total;
  const t = h('table'), cg = h('colgroup');
  for (const w of tb.cols) cg.append(h('col', { style: `width:${w * k}px` }));
  t.append(cg);
  t.style.width = el.w + 'px';
  const border = tb.border || 'BFBFBF', bcss = border === 'none' ? '1px dashed rgba(128,128,128,.35)' : `1px solid #${border}`;
  tb.rows.forEach((row, ri) => {
    const tr = h('tr', { style: `height:${row.h}px` });
    row.cells.forEach((c, ci) => {
      if (c.hm || c.vm) return;
      const td = h('td', { 'data-r': ri, 'data-c': ci });
      if (c.cs > 1) td.colSpan = c.cs;
      if (c.rs > 1) td.rowSpan = c.rs;
      td.style.border = bcss;
      if (c.fill) td.style.backgroundColor = '#' + c.fill;
      if (c.anchor) td.style.verticalAlign = c.anchor === 'ctr' ? 'middle' : 'bottom';
      const tx = h('div', { class: 'tx' });
      tx.style.fontFamily = famCss(fontFor(el, deck)); tx.style.color = '#' + textColorFor(null, deck, c.fill || null); tx.style.fontSize = sizeFor(el) + 'px';
      for (const p of (c.paras.length ? c.paras : [{ runs: [] }])) tx.append(paraNode(p));
      td.append(tx); tr.append(td);
    });
    t.append(tr);
  });
  return t;
}
// Real on-screen box of an element (text boxes that grow with their text are measured).
function elBox(el) {
  let hh = el.h;
  if ((el.type === 'text' && el.text && el.text.autoH) || el.type === 'table') { const n = stageNode(el.id); if (n) hh = el.type === 'table' ? Math.max(el.h, n.firstChild.offsetHeight) : n.offsetHeight; }
  return { x: el.x, y: el.y, w: el.w, h: hh };
}
const unionBox = bs => { const x = Math.min(...bs.map(b => b.x)), y = Math.min(...bs.map(b => b.y)); return { x, y, w: Math.max(...bs.map(b => b.x + b.w)) - x, h: Math.max(...bs.map(b => b.y + b.h)) - y }; };

/* ---------- the editor view ---------- */
function renderStage() {
  const st = $('#stage'), s = curSlide();
  st.replaceChildren(renderSlide(s, { hints: true }));
  st.style.width = deck.w + 'px'; st.style.height = deck.h + 'px';
  layoutStage();
  // Boxes that grow with their text keep their real height in the file.
  for (const el of s.els) {
    if (el.type === 'text' && el.text && el.text.autoH) { const n = stageNode(el.id); if (n && n.offsetHeight && Math.abs(n.offsetHeight - el.h) > 0.5) el.h = round2(n.offsetHeight); }
    if (el.type === 'table') { const n = stageNode(el.id); if (n && n.firstChild.offsetHeight > el.h + 0.5) el.h = round2(n.firstChild.offsetHeight); }
  }
  drawOverlay();
}
function layoutStage() {
  if (!deck) return;
  const wrap = $('#stageWrap'), pad = 28;
  const fit = Math.min((wrap.clientWidth - pad * 2) / deck.w, (wrap.clientHeight - pad * 2) / deck.h);
  S.scale = S.zoom ? S.zoom * PX_PT : Math.max(0.05, fit || 0.5);
  const W = deck.w * S.scale, H = deck.h * S.scale, sp = $('#stagePad');
  sp.style.width = W + 'px'; sp.style.height = H + 'px';
  sp.style.marginLeft = Math.max(pad, (wrap.clientWidth - W) / 2) + 'px';
  sp.style.marginTop = Math.max(pad, (wrap.clientHeight - H) / 2) + 'px';
  sp.style.marginBottom = pad + 'px';
  $('#stage').style.transform = `scale(${S.scale})`;
  const ov = $('#overlay'); ov.style.width = W + 'px'; ov.style.height = H + 'px';
  $('#zoomVal').textContent = Math.round(S.scale / PX_PT * 100) + '%';
  $('#zoomFit').classList.toggle('on', !S.zoom);
}
function cursorFor(hx, hy, rot) {
  const a = ((Math.atan2(hy, hx) * 180 / Math.PI + (rot || 0)) % 180 + 180) % 180;
  return a < 22.5 || a >= 157.5 ? 'ew-resize' : a < 67.5 ? 'nwse-resize' : a < 112.5 ? 'ns-resize' : 'nesw-resize';
}
function drawOverlay() {
  if (!deck) return;
  const ov = $('#overlay'), sc = S.scale, els = selEls();
  ov.replaceChildren();
  for (const el of els) {
    if (el.type === 'line') {
      const e = lineEnds(el);
      for (const [k, x, y] of [['p1', e.x1, e.y1], ['p2', e.x2, e.y2]]) {
        const hd = h('div', { class: 'hnd pt', 'data-h': k }); hd.style.left = x * sc + 'px'; hd.style.top = y * sc + 'px';
        if (els.length > 1) hd.style.pointerEvents = 'none';
        ov.append(hd);
      }
      continue;
    }
    const b = elBox(el), box = h('div', { class: 'selBox' + (S.editing && S.editing.id === el.id ? ' edit' : '') });
    Object.assign(box.style, { left: b.x * sc + 'px', top: b.y * sc + 'px', width: b.w * sc + 'px', height: b.h * sc + 'px', transform: el.rot ? `rotate(${el.rot}deg)` : '' });
    if (els.length === 1) {
      for (const [hx, hy] of [[-1, -1], [0, -1], [1, -1], [1, 0], [1, 1], [0, 1], [-1, 1], [-1, 0]]) {
        const hd = h('div', { class: 'hnd', 'data-h': `${hx},${hy}` });
        hd.style.left = (hx + 1) / 2 * b.w * sc + 'px'; hd.style.top = (hy + 1) / 2 * b.h * sc + 'px'; hd.style.cursor = cursorFor(hx, hy, el.rot);
        box.append(hd);
      }
      if (el.type !== 'table') { const r = h('div', { class: 'hnd rot', 'data-h': 'rot', title: 'Rotate (hold Shift for 15° steps)' }); r.style.left = b.w * sc / 2 + 'px'; r.style.top = '-22px'; box.append(r); }
    }
    ov.append(box);
  }
  if (S.guides) for (const g of S.guides) {
    const d = h('div', { class: 'guide' });
    if (g.axis === 'x') Object.assign(d.style, { left: g.v * sc - 0.5 + 'px', top: 0, width: '1px', height: deck.h * sc + 'px' });
    else Object.assign(d.style, { top: g.v * sc - 0.5 + 'px', left: 0, height: '1px', width: deck.w * sc + 'px' });
    ov.append(d);
  }
  if (S.marquee) { const m = S.marquee, d = h('div', { class: 'marquee' }); Object.assign(d.style, { left: m.x * sc + 'px', top: m.y * sc + 'px', width: m.w * sc + 'px', height: m.h * sc + 'px' }); ov.append(d); }
}

/* ---------- slide rail ---------- */
const thumbCache = new Map();
function thumbNode(s, width) {
  const sc = width / deck.w, box = h('div', { class: 'thumb' });
  box.style.width = width + 'px'; box.style.height = deck.h * sc + 'px';
  const n = renderSlide(s); n.style.transform = `scale(${sc})`; n.style.transformOrigin = '0 0';
  box.append(n);
  return box;
}
function renderRail() {
  if (!deck) return;
  const rail = $('#rail'), width = Math.max(80, rail.clientWidth - 44), th = JSON.stringify(deck.theme) + deck.w + 'x' + deck.h + ':' + width;
  const rows = [];
  deck.slides.forEach((s, i) => {
    const key = th + JSON.stringify(s);
    let c = thumbCache.get(s.id);
    if (!c || c.key !== key) { c = { key, thumb: thumbNode(s, width) }; thumbCache.set(s.id, c); }
    const row = h('div', { class: 'thumbRow' + (i === S.cur ? ' cur' : '') + (s.hidden ? ' hid' : ''), 'data-i': i },
      h('div', { class: 'num' }, String(i + 1)), c.thumb);
    row.title = s.hidden ? 'Hidden in the slide show' : '';
    rows.push(row);
  });
  const ids = new Set(deck.slides.map(s => s.id));
  for (const k of thumbCache.keys()) if (!ids.has(k)) thumbCache.delete(k);
  rows.push(h('button', { id: 'railAdd', type: 'button', title: 'New slide (Ctrl+M)', onclick: () => addSlide() }, '+ New slide'));
  rail.replaceChildren(...rows);
  const cur = rail.children[S.cur];
  if (cur) { const r = cur.getBoundingClientRect(), rr = rail.getBoundingClientRect(); if (r.top < rr.top || r.bottom > rr.bottom) cur.scrollIntoView({ block: 'nearest' }); }
}
function renderAll() {
  if (S.cur >= deck.slides.length) S.cur = deck.slides.length - 1;
  S.sel = S.sel.filter(id => elById(id));
  renderStage(); renderRail(); updateNotes(); updateUI();
}
function goTo(i, keepSel) {
  i = clamp(i, 0, deck.slides.length - 1);
  if (S.editing) commitEdit();
  if (i === S.cur && keepSel) return;
  S.cur = i; if (!keepSel) S.sel = [];
  renderStage(); renderRail(); updateNotes(); updateUI();
}

/* ---------- undo + changes ---------- */
const hist = new History(() => ({ data: JSON.stringify(deck), cur: S.cur, sel: S.sel.slice() }),
  s => { deck = JSON.parse(s.data); S.cur = clamp(s.cur, 0, deck.slides.length - 1); S.sel = s.sel || []; afterChange(); });
function change(fn, kind = '') {
  if (S.editing) commitEdit();
  hist.push(kind);
  fn();
  afterChange();
}
function markDirty() { S.dirty = true; updateSaveState(); scheduleDraft(); }
function afterChange() { markDirty(); renderAll(); }
function undo() {
  if (S.editing) {
    const tx = editTxs()[0], before = tx && tx.innerHTML;
    document.execCommand('undo');
    if (tx && tx.innerHTML !== before) return;
    commitEdit();
  }
  hist.undo();
}
function redo() { if (S.editing) { const tx = editTxs()[0], before = tx && tx.innerHTML; document.execCommand('redo'); if (tx && tx.innerHTML !== before) return; commitEdit(); } hist.redo(); }

/* ---------- editing text ---------- */
const editTxs = () => S.editing ? $$('.tx[contenteditable="true"]', $('#stage')) : [];
function activeTx() {
  const s = getSelection(), n = s.rangeCount ? s.getRangeAt(0).startContainer : null;
  const el = n && (n.nodeType === 1 ? n : n.parentElement);
  const tx = el && el.closest('.tx[contenteditable="true"]');
  return tx || editTxs()[0] || null;
}
function caretFromPoint(x, y) {
  if (document.caretPositionFromPoint) { const p = document.caretPositionFromPoint(x, y); if (p) { const r = document.createRange(); r.setStart(p.offsetNode, p.offset); return r; } }
  if (document.caretRangeFromPoint) return document.caretRangeFromPoint(x, y);
  return null;
}
function startEdit(id, { at = null, selectAll = false } = {}) {
  const el = elById(id);
  if (!canText(el)) return false;
  if (S.editing) commitEdit();
  S.sel = [id];
  const n = stageNode(id);
  if (!n) return false;
  for (const x of $$('.hint, .hintBox', n)) x.remove();
  S.editing = { id };
  let txs;
  if (el.type === 'table') txs = $$('td > .tx', n);
  else {
    let tx = n.querySelector(':scope > .tx');
    if (!tx) { tx = textNode({ ...el, text: emptyText(el) }); n.append(tx); }
    txs = [tx];
  }
  for (const tx of txs) { tx.contentEditable = 'true'; tx.spellcheck = true; }
  let target = txs[0], range = null;
  if (at) {
    const hit = document.elementFromPoint(at.x, at.y);
    if (el.type === 'table' && hit && hit.closest) { const td = hit.closest('td'); if (td && n.contains(td)) target = td.querySelector('.tx'); }
    range = caretFromPoint(at.x, at.y);
    if (range && !target.contains(range.startContainer)) range = null;
  }
  target.focus({ preventScroll: true });
  const sel = getSelection();
  if (!range) {
    range = document.createRange();
    range.selectNodeContents(target);
    const all = $$(':scope > .p', target);
    if (selectAll && all.length) { range.setStart(all[0], 0); range.setEnd(all[all.length - 1], all[all.length - 1].childNodes.length); }
    if (!selectAll) {
      const ps = $$('.p', target), last = ps[ps.length - 1];
      if (last) { range.selectNodeContents(last); const br = last.lastChild && last.lastChild.nodeName === 'BR' ? last.lastChild : null; if (br) range.setStartBefore(br); range.collapse(!!br); if (!br) range.collapse(false); }
      else range.collapse(false);
    }
  }
  sel.removeAllRanges(); sel.addRange(range);
  S.editRange = range.cloneRange();
  drawOverlay(); updateUI();
  return true;
}
// Make every child of a text area a paragraph div (browsers sometimes put text straight in it).
function normalizeTx(tx) {
  const sel = getSelection(), r = sel.rangeCount ? sel.getRangeAt(0) : null;
  const keep = r && tx.contains(r.startContainer) ? [r.startContainer, r.startOffset, r.endContainer, r.endOffset] : null;
  let changed = false, wrap = null;
  for (const c of Array.from(tx.childNodes)) {
    const block = c.nodeType === 1 && /^(DIV|P|LI|H[1-6]|BLOCKQUOTE|PRE|UL|OL)$/.test(c.tagName);
    if (block) {
      wrap = null;
      if (c.tagName !== 'DIV' || !c.classList.contains('p')) {
        if (c.tagName === 'DIV' && !c.querySelector('div,p,li')) { c.classList.add('p'); if (!c.dataset.lvl) c.dataset.lvl = '0'; }
        changed = true;
      }
      continue;
    }
    if (c.nodeType === 3 && !c.nodeValue.length) continue;
    if (!wrap) { wrap = h('div', { class: 'p', 'data-lvl': '0' }); tx.insertBefore(wrap, c); }
    wrap.append(c); changed = true;
  }
  if (changed && keep) { try { const nr = document.createRange(); nr.setStart(keep[0], keep[1]); nr.setEnd(keep[2], keep[3]); sel.removeAllRanges(); sel.addRange(nr); } catch {} }
  // Text typed right after a font-size change at a caret comes in as <font size="7">.
  for (const f of $$('font[size]', tx)) { const sp = h('span'); sp.style.fontSize = (S.editSize || sizeFor(null)) + 'px'; if (f.color) sp.style.color = f.color; if (f.face) sp.style.fontFamily = f.face; while (f.firstChild) sp.append(f.firstChild); f.replaceWith(sp); }
}
const isBlockEl = n => n.nodeType === 1 && /^(DIV|P|LI|H[1-6]|BLOCKQUOTE|PRE|UL|OL|TR|TD|TABLE)$/.test(n.tagName);
function parseTx(tx, el, cellFill) {
  const defs = { c: textColorFor(cellFill === undefined ? el : null, deck, cellFill), f: fontFor(el, deck), sz: sizeFor(el) };
  const paras = [];
  let cur = null;
  const props = node => {
    const cs = getComputedStyle(node), r = {};
    if (+cs.fontWeight >= 600 || cs.fontWeight === 'bold') r.b = true;
    if (cs.fontStyle === 'italic' || cs.fontStyle === 'oblique') r.i = true;
    for (let a = node; a && a !== tx; a = a.parentElement) { const d = getComputedStyle(a).textDecorationLine || ''; if (/underline/.test(d)) r.u = true; if (/line-through/.test(d)) r.s = true; }
    const c = toHex(cs.color); if (c && c !== defs.c) r.c = c;
    const sz = Math.round(parseFloat(cs.fontSize) * 10) / 10; if (sz && Math.abs(sz - defs.sz) > 0.05) r.sz = sz;
    const f = firstFamily(cs.fontFamily); if (f && f.toLowerCase() !== String(defs.f).toLowerCase()) r.f = f;
    return r;
  };
  const begin = blk => {
    cur = { runs: [], blk };
    if (blk) {
      if (blk.dataset.bu) cur.bu = blk.dataset.bu;
      if (+blk.dataset.lvl) cur.lvl = clamp(+blk.dataset.lvl, 0, 8);
      const ta = getComputedStyle(blk).textAlign;
      const al = { center: 'ctr', right: 'r', end: 'r', justify: 'just' }[ta]; if (al) cur.al = al;
      for (const k of ['ls', 'sb', 'sa']) if (blk.dataset[k]) cur[k] = +blk.dataset[k];
    }
    paras.push(cur);
  };
  const walk = node => {
    for (const c of node.childNodes) {
      if (c.nodeType === 3) {
        const t = c.nodeValue.replace(/\u200B/g, '').replace(/\u00A0/g, ' ');
        if (!t) continue;
        if (!cur) begin(null);
        cur.runs.push({ t, ...props(c.parentElement) });
      } else if (c.nodeType === 1) {
        if (c.classList.contains('hint') || c.classList.contains('hintBox')) continue;
        if (c.tagName === 'BR') { if (!cur) begin(null); cur.runs.push({ t: '\n', ...props(c.parentElement) }); }
        else if (isBlockEl(c)) { begin(c); cur.wrap = Array.from(c.children).some(isBlockEl); walk(c); cur = null; }
        else walk(c);
      }
    }
  };
  walk(tx);
  const out = [];
  for (const p of paras) {
    if (p.runs.length && p.runs[p.runs.length - 1].t === '\n') p.runs.pop();
    if (p.wrap && !p.runs.length) continue;
    const runs = [];
    for (const r of p.runs) {
      const last = runs[runs.length - 1];
      if (last && last.t !== '\n' && r.t !== '\n' && ['b', 'i', 'u', 's', 'c', 'sz', 'f'].every(k => last[k] === r[k])) last.t += r.t;
      else runs.push({ ...r });
    }
    const q = { runs };
    for (const k of ['al', 'lvl', 'bu', 'ls', 'sb', 'sa']) if (p[k] != null) q[k] = p[k];
    if (!runs.length && p.blk) { const e = props(p.blk); if (Object.keys(e).length) q.end = e; }
    out.push(q);
  }
  return out.length ? out : [{ runs: [] }];
}
function commitEdit() {
  const E = S.editing;
  if (!E) return;
  const el = elById(E.id), n = stageNode(E.id);
  if (!el || !n) { S.editing = null; renderStage(); return; }
  let apply = null;
  if (el.type === 'table') {
    const cells = $$('td', n).map(td => ({ r: +td.dataset.r, c: +td.dataset.c, paras: parseTx(td.querySelector('.tx'), el, el.table.rows[+td.dataset.r].cells[+td.dataset.c].fill || null) }));
    const changed = cells.some(c => JSON.stringify(c.paras) !== JSON.stringify(el.table.rows[c.r].cells[c.c].paras));
    if (changed) apply = () => { for (const c of cells) el.table.rows[c.r].cells[c.c].paras = c.paras; };
  } else {
    const tx = n.querySelector(':scope > .tx'), paras = parseTx(tx, el);
    const old = JSON.stringify(el.text ? el.text.paras : emptyText(el).paras);
    const removeIt = el.type === 'text' && !el.role && isEmptyText({ paras });
    if (removeIt) apply = () => { const s = curSlide(); s.els = s.els.filter(x => x.id !== el.id); S.sel = []; };
    else if (JSON.stringify(paras) !== old) apply = () => { if (!el.text) el.text = emptyText(el); el.text.paras = paras; };
  }
  S.editing = null;
  getSelection().removeAllRanges();
  if (apply) { hist.push(''); apply(); afterChange(); }
  else { renderStage(); updateUI(); }
  focusKbd();
}
function cancelEdit() { if (S.editing) commitEdit(); }
function restoreEditRange() {
  if (!S.editing) return null;
  const tx = activeTx();
  if (S.editRange && document.contains(S.editRange.startContainer)) {
    const host = (S.editRange.startContainer.nodeType === 1 ? S.editRange.startContainer : S.editRange.startContainer.parentElement).closest('.tx[contenteditable="true"]');
    if (host) { host.focus({ preventScroll: true }); const s = getSelection(); s.removeAllRanges(); s.addRange(S.editRange.cloneRange()); return host; }
  }
  if (tx) tx.focus({ preventScroll: true });
  return tx;
}
function editExec(cmd, val = null) {
  const tx = restoreEditRange();
  if (!tx) return;
  document.execCommand('styleWithCSS', false, true);
  document.execCommand(cmd, false, val);
  normalizeTx(tx); saveEditRange(); toolbarSoon(); drawOverlay();
}
function saveEditRange() { const s = getSelection(); if (s.rangeCount && activeTx() && activeTx().contains(s.getRangeAt(0).startContainer)) S.editRange = s.getRangeAt(0).cloneRange(); }
function editFontSize(px) {
  const tx = restoreEditRange();
  if (!tx) return;
  S.editSize = px;
  document.execCommand('styleWithCSS', false, false);
  document.execCommand('fontSize', false, '7');
  document.execCommand('styleWithCSS', false, true);
  for (const f of $$('font[size="7"]', tx)) {
    const sp = h('span'); sp.style.fontSize = px + 'px';
    while (f.firstChild) sp.append(f.firstChild);
    f.replaceWith(sp);
    for (const d of $$('[style]', sp)) d.style.fontSize = '';
  }
  // An empty paragraph keeps its size for the next line.
  for (const p of selParas(tx)) if (!p.textContent) p.style.fontSize = px + 'px';
  saveEditRange(); toolbarSoon(); drawOverlay();
}
function selParas(tx) {
  const s = getSelection();
  normalizeTx(tx);
  const ps = $$(':scope > .p', tx);
  if (!s.rangeCount) return ps.slice(0, 1);
  const r = s.getRangeAt(0);
  const hit = ps.filter(p => r.intersectsNode(p));
  return hit.length ? hit : ps.slice(0, 1);
}

/* ---------- formatting commands (text being edited, or whole selected boxes) ---------- */
function fmtTargets() { return selEls().filter(canText); }
function styleCmd(k) {
  if (S.editing) return editExec({ b: 'bold', i: 'italic', u: 'underline', s: 'strikeThrough' }[k]);
  const els = fmtTargets(); if (!els.length) return;
  const runs = els.flatMap(allRuns), on = !runs.every(r => r[k]);
  change(() => { for (const el of els) { ensureText(el); for (const r of allRuns(el)) { if (on) r[k] = true; else delete r[k]; } } });
}
function ensureText(el) { if ((el.type === 'text' || el.type === 'shape') && !el.text) el.text = emptyText(el); }
function setSize(pt) {
  pt = clamp(Math.round(pt * 10) / 10, 1, 400);
  if (S.editing) return editFontSize(pt);
  const els = fmtTargets(); if (!els.length) return;
  change(() => { for (const el of els) { ensureText(el); if (!el.text) el.text = { paras: [] }; el.text.sz = pt; for (const r of allRuns(el)) delete r.sz; } });
}
function stepSize(dir) {
  const cur = currentFmt().sz || 18;
  const next = dir > 0 ? SIZES.find(s => s > cur + 0.01) || cur + 8 : [...SIZES].reverse().find(s => s < cur - 0.01) || Math.max(1, cur - 1);
  setSize(next);
}
function setFont(f) {
  if (S.editing) return editExec('fontName', f);
  const els = fmtTargets(); if (!els.length) return;
  change(() => { for (const el of els) { ensureText(el); for (const r of allRuns(el)) r.f = f; } });
}
function setColor(hex) {
  S.textColor = hex || S.textColor; $('#colorBar').style.background = '#' + S.textColor;
  if (S.editing) return editExec('foreColor', '#' + (hex || textColorFor(selEls()[0], deck)));
  const els = fmtTargets(); if (!els.length) return;
  change(() => { for (const el of els) { ensureText(el); for (const r of allRuns(el)) { if (hex) r.c = hex; else delete r.c; } } });
}
function paraCmd(fnDom, fnModel) {
  if (S.editing) {
    const tx = restoreEditRange(); if (!tx) return;
    for (const p of selParas(tx)) fnDom(p);
    toolbarSoon(); drawOverlay();
    return;
  }
  const els = fmtTargets(); if (!els.length) return;
  change(() => { for (const el of els) { ensureText(el); for (const p of allParas(el)) fnModel(p, el); } });
}
function setAlign(al) {
  paraCmd(p => { p.style.textAlign = al === 'l' ? '' : ALIGN_CSS[al]; }, p => { if (al === 'l') delete p.al; else p.al = al; });
}
function toggleList(kind) {
  let on;
  if (S.editing) { const tx = activeTx(); const ps = tx ? selParas(tx) : []; on = !ps.every(p => p.dataset.bu === kind); }
  else { const ps = fmtTargets().flatMap(allParas); on = !ps.length || !ps.every(p => p.bu === kind); }
  paraCmd(p => { if (on) p.dataset.bu = kind; else delete p.dataset.bu; }, p => { if (on) p.bu = kind; else delete p.bu; });
}
function indent(d) {
  paraCmd(p => { p.dataset.lvl = clamp((+p.dataset.lvl || 0) + d, 0, 8); }, p => { const v = clamp((p.lvl || 0) + d, 0, 8); if (v) p.lvl = v; else delete p.lvl; });
}
function setAnchor(a) { const els = fmtTargets().filter(e => e.type !== 'table'); if (!els.length) return; change(() => { for (const el of els) { ensureText(el); el.text.anchor = a; } }); }
function toggleAutoFit() { const els = selEls().filter(e => e.type === 'text'); if (!els.length) return; const on = !els.every(e => e.text.autoH); change(() => { for (const el of els) el.text.autoH = on || undefined; }); }
function setFill(hex) {
  S.fillColor = hex || S.fillColor; $('#fillBar').style.background = '#' + S.fillColor;
  if (S.editing) {
    const el = elById(S.editing.id);
    if (el && el.type === 'table') { const tx = activeTx(), td = tx && tx.closest('td'); if (!td) return; const r = +td.dataset.r, c = +td.dataset.c; return change(() => { const cell = el.table.rows[r].cells[c]; if (hex) cell.fill = hex; else delete cell.fill; }); }
  }
  const els = selEls().filter(e => e.type !== 'line' && e.type !== 'image');
  if (!els.length) return;
  change(() => { for (const el of els) { if (el.type === 'table') { for (const row of el.table.rows) for (const c of row.cells) { if (hex) c.fill = hex; else delete c.fill; } } else if (hex) el.fill = hex; else delete el.fill; } });
}
function setLine(patch) {
  const els = selEls(); if (!els.length) return;
  change(() => {
    for (const el of els) {
      if (el.type === 'table') { if (patch.c) el.table.border = patch.c; continue; }
      if (patch === null) { if (el.type === 'line') continue; delete el.line; continue; }
      if ('arrow' in patch) { if (el.type === 'line') { if (patch.arrow) el.arrow = patch.arrow; else delete el.arrow; } continue; }
      el.line = { ...(el.line || { c: S.lineColor, w: el.type === 'line' ? 2 : 1.5 }), ...patch };
      if (!el.line.dash) delete el.line.dash;
    }
  });
}

/* ---------- inserting things ---------- */
function centerAt(w, hh) { return { x: round2((deck.w - w) / 2), y: round2((deck.h - hh) / 2) }; }
function addEl(el, edit) {
  change(() => { curSlide().els.push(el); S.sel = [el.id]; });
  if (edit) startEdit(el.id);
  return el;
}
function insertTextBox() {
  const w = Math.round(deck.w * 0.36), p = centerAt(w, 40);
  return addEl({ id: newId(), type: 'text', ...p, w, h: 40, rot: 0, text: { paras: [{ runs: [] }], autoH: true, sz: 20 } }, true);
}
function insertShape(kind) {
  const sq = /ellipse|star5|plus|heart|donut|octagon|hexagon|pentagon|diamond/.test(kind), w = sq ? 150 : 220, hh = sq ? 150 : 130, p = centerAt(w, hh);
  return addEl({ id: newId(), type: 'shape', shape: kind, ...p, w, h: hh, rot: 0, fill: deck.theme.accent, text: { paras: [{ runs: [], al: 'ctr' }], anchor: 'ctr' } });
}
function insertLine(arrow) {
  const w = Math.round(deck.w * 0.3), p = centerAt(w, 0);
  return addEl({ id: newId(), type: 'line', ...p, w, h: 0, rot: 0, line: { c: deck.theme.fg, w: 2 }, ...(arrow ? { arrow } : {}) });
}
function insertTable(rows, cols) {
  const w = Math.min(deck.w - 120, cols * 170), rh = 36, p = centerAt(w, rows * rh), acc = deck.theme.accent;
  const table = { cols: Array(cols).fill(round2(w / cols)), border: 'FFFFFF',
    rows: Array.from({ length: rows }, (_, r) => ({ h: rh, cells: Array.from({ length: cols }, () => ({ paras: [{ runs: [], ...(r === 0 ? { end: { b: true } } : {}) }], fill: r === 0 ? acc : mixHex(acc, 'FFFFFF', r % 2 ? 0.85 : 0.92) })) })) };
  return addEl({ id: newId(), type: 'table', ...p, w, h: rows * rh, rot: 0, table, text: { sz: 16, paras: [] } });
}
async function pictureEl(dataUrl) {
  const pic = await officePicture(dataUrl);
  const id = addMedia(pic.url), wpt = pic.w * 0.75, hpt = pic.h * 0.75, k = Math.min(1, deck.w * 0.6 / wpt, deck.h * 0.6 / hpt);
  const w = round2(wpt * k), hh = round2(hpt * k), p = centerAt(w, hh);
  return { id: newId(), type: 'image', ...p, w, h: hh, rot: 0, img: id };
}
async function insertPictures(files) {
  const els = [];
  for (const f of files) {
    if (!/^image\//.test(f.type)) continue;
    try { els.push(await pictureEl(await blobToDataUrl(f))); } catch (e) { toast(e.message || 'This picture could not be read.'); }
  }
  if (!els.length) return;
  els.forEach((el, i) => { el.x += i * 16; el.y += i * 16; });
  change(() => { curSlide().els.push(...els); S.sel = els.map(e => e.id); });
}
async function pickPictures() {
  const r = await pickFile(IMAGE_TYPES);
  if (r) await insertPictures([r.file]);
}
async function replacePicture(el) {
  const r = await pickFile(IMAGE_TYPES);
  if (!r) return;
  const pic = await officePicture(await blobToDataUrl(r.file)), id = addMedia(pic.url);
  change(() => { el.img = id; el.h = round2(el.w * pic.h / pic.w); delete el.crop; });
}

/* ---------- arranging ---------- */
function deleteSel() {
  const ids = new Set(S.sel); if (!ids.size) return false;
  change(() => { const s = curSlide(); s.els = s.els.filter(e => !ids.has(e.id)); S.sel = []; });
  return true;
}
function cloneEls(els, dx = 16, dy = 16) { return els.map(e => ({ ...JSON.parse(JSON.stringify(e)), id: newId(), x: round2(e.x + dx), y: round2(e.y + dy) })); }
function duplicateSel() {
  const els = selEls(); if (!els.length) return duplicateSlide();
  const copies = cloneEls(els);
  change(() => { curSlide().els.push(...copies); S.sel = copies.map(e => e.id); });
}
function order(dir) {
  const ids = new Set(S.sel); if (!ids.size) return;
  change(() => {
    const s = curSlide(), els = s.els;
    if (dir === 'front') s.els = [...els.filter(e => !ids.has(e.id)), ...els.filter(e => ids.has(e.id))];
    else if (dir === 'back') s.els = [...els.filter(e => ids.has(e.id)), ...els.filter(e => !ids.has(e.id))];
    else if (dir === 'up') { for (let i = els.length - 2; i >= 0; i--) if (ids.has(els[i].id) && !ids.has(els[i + 1].id)) [els[i], els[i + 1]] = [els[i + 1], els[i]]; }
    else for (let i = 1; i < els.length; i++) if (ids.has(els[i].id) && !ids.has(els[i - 1].id)) [els[i], els[i - 1]] = [els[i - 1], els[i]];
  });
}
function alignSel(how) {
  const els = selEls(); if (!els.length) return;
  const boxes = els.map(elBox), ref = els.length === 1 ? { x: 0, y: 0, w: deck.w, h: deck.h } : unionBox(boxes);
  change(() => els.forEach((el, i) => {
    const b = boxes[i];
    if (how === 'l') el.x = ref.x; if (how === 'c') el.x = round2(ref.x + (ref.w - b.w) / 2); if (how === 'r') el.x = round2(ref.x + ref.w - b.w);
    if (how === 't') el.y = ref.y; if (how === 'm') el.y = round2(ref.y + (ref.h - b.h) / 2); if (how === 'b') el.y = round2(ref.y + ref.h - b.h);
  }));
}
function distribute(axis) {
  const els = selEls(); if (els.length < 3) return;
  const k = axis === 'x' ? ['x', 'w'] : ['y', 'h'];
  const items = els.map(el => ({ el, b: elBox(el) })).sort((a, b) => a.b[k[0]] - b.b[k[0]]);
  const first = items[0].b, last = items[items.length - 1].b;
  const total = items.reduce((n, it) => n + it.b[k[1]], 0), gap = (last[k[0]] + last[k[1]] - first[k[0]] - total) / (items.length - 1);
  change(() => { let pos = first[k[0]]; for (const it of items) { it.el[k[0]] = round2(pos); pos += it.b[k[1]] + gap; } });
}
function rotateSel(deg) { const els = selEls(); if (!els.length) return; change(() => { for (const el of els) { if (el.type === 'table') continue; el.rot = ((el.rot || 0) + deg + 360) % 360; } }); }
function flipSel(axis) {
  const els = selEls(); if (!els.length) return;
  change(() => { for (const el of els) { if (el.type === 'table') continue; const k = axis === 'h' ? 'flipH' : 'flipV'; if (el[k]) delete el[k]; else el[k] = true; } });
}
function nudge(dx, dy) { const els = selEls(); if (!els.length) return; change(() => { for (const el of els) { el.x = round2(el.x + dx); el.y = round2(el.y + dy); } }, 'nudge'); }
// Snapping a moving box to the slide's edges and middle and to other boxes.
function snapCands(boxes) {
  const xs = [0, deck.w / 2, deck.w], ys = [0, deck.h / 2, deck.h];
  for (const b of boxes) { xs.push(b.x, b.x + b.w / 2, b.x + b.w); ys.push(b.y, b.y + b.h / 2, b.y + b.h); }
  return { xs, ys };
}
function snapMove(b, cands, tol) {
  const best = (poss, vals) => { let r = null; for (const p of poss) for (const v of vals) { const d = v - p; if (Math.abs(d) <= tol && (!r || Math.abs(d) < Math.abs(r.d))) r = { d, v }; } return r; };
  const bx = best([b.x, b.x + b.w / 2, b.x + b.w], cands.xs), by = best([b.y, b.y + b.h / 2, b.y + b.h], cands.ys);
  const guides = [];
  if (bx) guides.push({ axis: 'x', v: bx.v });
  if (by) guides.push({ axis: 'y', v: by.v });
  return { dx: bx ? bx.d : 0, dy: by ? by.d : 0, guides };
}
// Resizing from a handle (hx, hy are -1, 0 or 1) of a box turned by rot degrees; the opposite side stays put.
function resizeBox(b, rot, hx, hy, dx, dy, keep) {
  const a = (rot || 0) * Math.PI / 180, cos = Math.cos(a), sin = Math.sin(a);
  const lx = dx * cos + dy * sin, ly = -dx * sin + dy * cos;
  let w = hx ? b.w + hx * lx : b.w, hh = hy ? b.h + hy * ly : b.h;
  if (keep && hx && hy && b.w > 0 && b.h > 0) { const f = Math.max(w / b.w, hh / b.h); w = b.w * f; hh = b.h * f; }
  w = Math.max(4, w); hh = Math.max(4, hh);
  const cx0 = b.x + b.w / 2, cy0 = b.y + b.h / 2, ax = -hx * b.w / 2, ay = -hy * b.h / 2;
  const wx = cx0 + ax * cos - ay * sin, wy = cy0 + ax * sin + ay * cos, nx = -hx * w / 2, ny = -hy * hh / 2;
  const cx = wx - (nx * cos - ny * sin), cy = wy - (nx * sin + ny * cos);
  return { x: round2(cx - w / 2), y: round2(cy - hh / 2), w: round2(w), h: round2(hh) };
}

/* ---------- tables ---------- */
function tableCellAt() {
  const el = S.editing ? elById(S.editing.id) : selEls()[0];
  if (!el || el.type !== 'table') return null;
  const tx = S.editing ? activeTx() : null, td = tx && tx.closest('td');
  return { el, r: td ? +td.dataset.r : el.table.rows.length - 1, c: td ? +td.dataset.c : el.table.cols.length - 1 };
}
function tableOp(op) {
  const at = tableCellAt(); if (!at) return;
  const { el, r, c } = at, tb = el.table;
  const blank = (fill) => ({ paras: [{ runs: [] }], ...(fill ? { fill } : {}) });
  change(() => {
    if (op === 'rowAbove' || op === 'rowBelow') {
      const i = op === 'rowAbove' ? r : r + 1, src = tb.rows[r], model = r === 0 && i > 0 && tb.rows[1] ? tb.rows[1] : src;
      tb.rows.splice(i, 0, { h: src.h, cells: model.cells.map(x => blank(x.fill)) });
      el.h = round2(el.h + src.h);
    } else if (op === 'colLeft' || op === 'colRight') {
      const i = op === 'colLeft' ? c : c + 1, w = tb.cols[c];
      tb.cols.splice(i, 0, w);
      for (const row of tb.rows) row.cells.splice(i, 0, blank(row.cells[c] && row.cells[c].fill));
      const k = el.w / (el.w + w); tb.cols = tb.cols.map(x => round2(x * k));
    } else if (op === 'delRow') {
      if (tb.rows.length <= 1) { const s = curSlide(); s.els = s.els.filter(x => x !== el); S.sel = []; return; }
      el.h = round2(Math.max(10, el.h - tb.rows[r].h)); tb.rows.splice(r, 1);
    } else if (op === 'delCol') {
      if (tb.cols.length <= 1) { const s = curSlide(); s.els = s.els.filter(x => x !== el); S.sel = []; return; }
      const w = tb.cols[c]; tb.cols.splice(c, 1); for (const row of tb.rows) row.cells.splice(c, 1);
      const k = el.w / (el.w - w); tb.cols = tb.cols.map(x => round2(x * k));
    }
    // merges that no longer make sense are undone
    for (const row of tb.rows) for (const cell of row.cells) { delete cell.cs; delete cell.rs; delete cell.hm; delete cell.vm; }
  });
}
function tableMenuItems() {
  return [{ head: 'Table' }, { label: 'Insert row above', run: () => tableOp('rowAbove') }, { label: 'Insert row below', run: () => tableOp('rowBelow') },
    { label: 'Insert column left', run: () => tableOp('colLeft') }, { label: 'Insert column right', run: () => tableOp('colRight') },
    { label: 'Delete row', icon: 'minus', run: () => tableOp('delRow') }, { label: 'Delete column', icon: 'minus', run: () => tableOp('delCol') },
    { label: 'Border color…', run: () => colorMenu($('#bOutline'), c => setLine({ c: c || 'BFBFBF' }), { noneLabel: 'Gray' }) }];
}
function tableGridMenu(anchor) {
  closeMenu();
  const m = h('div', { class: 'menu', style: 'min-width:0' }), g = h('div', { class: 'tgrid' }), lab = h('div', { class: 'mh' }, 'Table');
  for (let r = 1; r <= 8; r++) for (let c = 1; c <= 8; c++) {
    const sp = h('span', { 'data-r': r, 'data-c': c });
    sp.addEventListener('mouseenter', () => { for (const x of g.children) x.classList.toggle('on', +x.dataset.r <= r && +x.dataset.c <= c); lab.textContent = `${c} × ${r} table`; });
    sp.addEventListener('click', () => { closeMenu(); insertTable(r, c); });
    g.append(sp);
  }
  m.append(lab, g); popAt(m, anchor);
}
function popAt(m, anchor) {
  document.body.append(m);
  const r = anchor.getBoundingClientRect();
  m.style.left = Math.max(6, Math.min(r.left, innerWidth - m.offsetWidth - 6)) + 'px';
  m.style.top = (r.bottom + 4 + m.offsetHeight > innerHeight ? Math.max(6, r.top - m.offsetHeight - 4) : r.bottom + 4) + 'px';
  openMenuEl = m;
}

/* ---------- slides ---------- */
function addSlide(layout) {
  const cur = curSlide();
  const lay = layout || (cur && cur.layout && cur.layout !== 'title' ? cur.layout : 'content');
  const s = makeSlide(lay);
  change(() => { deck.slides.splice(S.cur + 1, 0, s); S.cur++; S.sel = []; });
  return s;
}
function duplicateSlide(i = S.cur) {
  const src = deck.slides[i], copy = JSON.parse(JSON.stringify(src));
  copy.id = newId(); for (const el of copy.els) el.id = newId();
  change(() => { deck.slides.splice(i + 1, 0, copy); S.cur = i + 1; S.sel = []; });
}
function deleteSlide(i = S.cur) {
  change(() => {
    deck.slides.splice(i, 1);
    if (!deck.slides.length) deck.slides.push(makeSlide('title'));
    S.cur = clamp(i, 0, deck.slides.length - 1); S.sel = [];
  });
}
function moveSlide(from, to) {
  to = clamp(to, 0, deck.slides.length - 1);
  if (from === to) return;
  change(() => { const [s] = deck.slides.splice(from, 1); deck.slides.splice(to, 0, s); S.cur = to; S.sel = []; });
}
function toggleHidden(i = S.cur) { change(() => { const s = deck.slides[i]; if (s.hidden) delete s.hidden; else s.hidden = true; }); }
function setLayout(layout) {
  const s = curSlide(), slots = LAYOUTS[layout].els;
  change(() => {
    const used = new Set(), out = [];
    const titles = s.els.filter(e => e.role === 'title'), bodies = s.els.filter(e => e.role === 'body' || e.role === 'subtitle');
    for (const spec of slots) {
      const pool = spec.role === 'title' ? titles : bodies, hit = pool.find(e => !used.has(e.id));
      const fresh = layoutEl(spec, deck.w, deck.h);
      if (hit) {
        used.add(hit.id);
        Object.assign(hit, { x: fresh.x, y: fresh.y, w: fresh.w, h: fresh.h, rot: 0, role: spec.role });
        hit.text.sz = fresh.text.sz; hit.text.anchor = fresh.text.anchor;
        if (spec.tone) hit.text.tone = spec.tone; else delete hit.text.tone;
        for (const p of hit.text.paras) { if (spec.bu && !p.bu) p.bu = spec.bu; if (!spec.bu) delete p.bu; if (spec.al) p.al = spec.al; else delete p.al; }
        out.push(hit);
      } else out.push(fresh);
    }
    const rest = s.els.filter(e => !used.has(e.id) && !(e.role && isEmptyText(e.text)));
    for (const e of rest) if (e.role) delete e.role;
    s.els = [...out, ...rest]; s.layout = layout; S.sel = [];
  });
}
function applyTheme(key) {
  change(() => { deck.theme = { ...THEMES[key], key }; });
}
function setBackground(hex, all) {
  change(() => { for (const s of all ? deck.slides : [curSlide()]) { if (hex) s.bg = hex; else delete s.bg; delete s.bgImg; } });
}
async function backgroundPicture(all) {
  const r = await pickFile(IMAGE_TYPES); if (!r) return;
  const pic = await officePicture(await blobToDataUrl(r.file)), id = addMedia(pic.url);
  change(() => { for (const s of all ? deck.slides : [curSlide()]) s.bgImg = id; });
}
function setSlideSize(w, hh) {
  if (w === deck.w && hh === deck.h) return;
  const k = Math.min(w / deck.w, hh / deck.h), ox = (w - deck.w * k) / 2, oy = (hh - deck.h * k) / 2;
  change(() => {
    for (const s of deck.slides) for (const el of s.els) {
      el.x = round2(el.x * k + ox); el.y = round2(el.y * k + oy); el.w = round2(el.w * k); el.h = round2(el.h * k);
      if (el.text && el.text.sz) el.text.sz = round2(el.text.sz * k);
      for (const r of allRuns(el)) if (r.sz) r.sz = round2(r.sz * k);
      if (el.table) { el.table.cols = el.table.cols.map(c => round2(c * k)); for (const row of el.table.rows) row.h = round2(row.h * k); }
      if (el.line) el.line.w = round2(Math.max(0.25, el.line.w * k));
    }
    deck.w = w; deck.h = hh;
  });
}

/* ---------- clipboard ---------- */
function copySel(e, cut) {
  const els = selEls();
  if (!els.length) return false;
  S.clip = { els: JSON.parse(JSON.stringify(els)), media: new Map([...els].filter(x => x.img).map(x => [x.img, media.get(x.img)])), from: curSlide().id };
  S.clipStamp = newId();
  const text = els.map(el => allParas(el).map(p => p.runs.map(r => r.t).join('')).join('\n')).filter(Boolean).join('\n');
  if (e && e.clipboardData) {
    e.clipboardData.setData('text/plain', text || ' ');
    e.clipboardData.setData('text/html', `<div data-local-slides="${S.clipStamp}">${htmlEsc(text)}</div>`);
    e.preventDefault();
  }
  if (cut) deleteSel();
  return true;
}
function pasteEls() {
  if (!S.clip) return;
  for (const [id, m] of S.clip.media) if (m && !media.has(id)) media.set(id, m);
  const same = S.clip.from === curSlide().id;
  const copies = cloneEls(S.clip.els, same ? 16 : 0, same ? 16 : 0);
  if (same) S.clip.els = copies.map(c => JSON.parse(JSON.stringify(c)));
  change(() => { curSlide().els.push(...copies); S.sel = copies.map(e => e.id); });
}
async function onPaste(e) {
  const cd = e.clipboardData;
  if (!cd) return;
  const files = Array.from(cd.files || []).filter(f => /^image\//.test(f.type));
  if (S.editing) {
    e.preventDefault();
    if (files.length) { commitEdit(); return insertPictures(files); }
    const t = cd.getData('text/plain');
    if (t) editExec('insertText', t.replace(/\r\n?/g, '\n'));
    return;
  }
  if (e.target.closest && e.target.closest('input, textarea:not(#kbd), select, [contenteditable="true"]')) return;
  e.preventDefault();
  const html = cd.getData('text/html') || '';
  if (S.clip && S.clipStamp && html.includes(`data-local-slides="${S.clipStamp}"`)) return pasteEls();
  if (files.length) return insertPictures(files);
  const t = cd.getData('text/plain');
  if (t && t.trim()) {
    const lines = t.replace(/\r\n?/g, '\n').replace(/\n+$/, '').split('\n');
    const w = Math.round(deck.w * 0.5), p = centerAt(w, 40);
    addEl({ id: newId(), type: 'text', ...p, w, h: 40, rot: 0, text: { autoH: true, sz: 20, paras: lines.map(l => ({ runs: l ? [{ t: l }] : [] })) } });
  } else if (S.clip) pasteEls();
}

/* ---------- toolbar and status ---------- */
function currentFmt() {
  if (S.editing) {
    const s = getSelection(); let n = s.rangeCount ? s.getRangeAt(0).startContainer : null;
    if (n && n.nodeType === 3) n = n.parentElement;
    if (n && n.closest && n.closest('.tx[contenteditable="true"]')) {
      const cs = getComputedStyle(n), p = n.closest('.p');
      let u = false, st = false;
      for (let a = n; a && !a.classList.contains('tx'); a = a.parentElement) { const d = getComputedStyle(a).textDecorationLine || ''; if (/underline/.test(d)) u = true; if (/line-through/.test(d)) st = true; }
      return { b: +cs.fontWeight >= 600, i: cs.fontStyle === 'italic', u, s: st, sz: Math.round(parseFloat(cs.fontSize) * 10) / 10, f: firstFamily(cs.fontFamily),
        al: p ? ({ center: 'ctr', right: 'r', justify: 'just' }[getComputedStyle(p).textAlign] || 'l') : 'l', bu: p ? p.dataset.bu || null : null };
    }
  }
  const el = fmtTargets()[0];
  if (!el) return {};
  const p = allParas(el)[0] || { runs: [] }, r = p.runs.find(x => x.t !== '\n') || p.end || {};
  return { b: !!r.b, i: !!r.i, u: !!r.u, s: !!r.s, sz: r.sz || sizeFor(el), f: r.f || fontFor(el, deck), al: p.al || 'l', bu: p.bu || null };
}
let tbRaf = 0;
const toolbarSoon = () => { cancelAnimationFrame(tbRaf); tbRaf = requestAnimationFrame(updateToolbar); };
function updateToolbar() {
  const els = selEls(), txt = S.editing || els.some(canText), f = currentFmt();
  $('#bUndo').disabled = !hist.canUndo && !S.editing; $('#bRedo').disabled = !hist.canRedo && !S.editing;
  for (const b of $$('#bar [data-st]')) { b.classList.toggle('on', !!f[b.dataset.st]); b.disabled = !txt; }
  for (const b of $$('#bar [data-al]')) { b.classList.toggle('on', txt && f.al === b.dataset.al); b.disabled = !txt; }
  for (const id of ['bColor', 'bBullets', 'bNumbers', 'bIndent', 'bOutdent', 'bVAlign']) $('#' + id).disabled = !txt;
  $('#bBullets').classList.toggle('on', !!f.bu && f.bu !== 'num'); $('#bNumbers').classList.toggle('on', f.bu === 'num');
  $('#fontSel').disabled = $('#sizeSel').disabled = !txt;
  const fs = $('#fontSel');
  if (f.f && ![...fs.options].some(o => o.value === f.f)) fs.append(h('option', { value: f.f }, f.f));
  fs.value = f.f || '';
  const ss = $('#sizeSel');
  if (f.sz && ![...ss.options].some(o => +o.value === f.sz)) { const o = h('option', { value: f.sz }, String(f.sz)); ss.append(o); }
  ss.value = f.sz ? String(f.sz) : '';
  $('#bFill').disabled = !els.some(e => e.type !== 'line' && e.type !== 'image');
  $('#bOutline').disabled = !els.length; $('#bArrange').disabled = !els.length; $('#bDelete').disabled = !els.length;
}
function updateUI() {
  const s = curSlide();
  $('#slideInfo').textContent = `Slide ${S.cur + 1} of ${deck.slides.length}${s && s.hidden ? ' (hidden)' : ''}`;
  const els = selEls();
  $('#selInfo').textContent = els.length > 1 ? `${els.length} selected` : els.length === 1 ? `${({ text: 'Text box', shape: SHAPE_NAMES[els[0].shape] || 'Shape', image: 'Picture', table: 'Table', line: 'Line' })[els[0].type]} · ${(els[0].w / 72).toFixed(2)}″ × ${(els[0].h / 72).toFixed(2)}″` : '';
  updateToolbar();
}
function updateNotes() { const n = $('#notes'); if (n !== document.activeElement) n.value = curSlide().notes || ''; }
function setZoom(z) { S.zoom = z; layoutStage(); drawOverlay(); }
function zoomStep(d) {
  const cur = S.scale / PX_PT;
  const next = d > 0 ? ZOOMS.find(z => z > cur + 0.001) || ZOOMS[ZOOMS.length - 1] : [...ZOOMS].reverse().find(z => z < cur - 0.001) || ZOOMS[0];
  setZoom(next);
}

/* ---------- menus ---------- */
function shapeMenu(anchor) {
  closeMenu();
  const m = h('div', { class: 'menu', style: 'min-width:0' }), g = h('div', { class: 'shapeGrid' });
  for (const k of SHAPE_LIST) {
    const b = h('button', { type: 'button', title: SHAPE_NAMES[k], 'aria-label': SHAPE_NAMES[k], html: `<svg viewBox="-1 -1 26 20"><path d="${SHAPE_PATHS[k](24, 18)}" fill-rule="evenodd"/></svg>` });
    b.addEventListener('click', () => { closeMenu(); insertShape(k); });
    g.append(b);
  }
  m.append(h('div', { class: 'mh' }, 'Shapes'), g); popAt(m, anchor);
}
function lineMenu(anchor) {
  showMenu(anchor, [{ label: 'Line', icon: 'line', run: () => insertLine(null) }, { label: 'Arrow', icon: 'arrow', run: () => insertLine('end') }, { label: 'Double arrow', icon: 'flip', run: () => insertLine('both') }]);
}
function layoutPreview(layout) {
  const box = h('div', { class: 'lthumb' }), sc = 108 / deck.w;
  box.style.height = deck.h * sc + 'px';
  const n = renderSlide({ id: 'x', els: makeSlide(layout).els }, { hints: true }); n.style.transform = `scale(${sc})`; n.style.transformOrigin = '0 0';
  box.append(n);
  return box;
}
function layoutMenu(anchor, onPick) {
  closeMenu();
  const m = h('div', { class: 'menu', style: 'min-width:0' }), g = h('div', { class: 'layoutGrid' });
  for (const [k, L] of Object.entries(LAYOUTS)) {
    const b = h('button', { type: 'button' }, layoutPreview(k), h('span', {}, L.name));
    b.addEventListener('click', () => { closeMenu(); onPick(k); });
    g.append(b);
  }
  m.append(h('div', { class: 'mh' }, 'Layouts'), g); popAt(m, anchor);
}
function designMenu(anchor) {
  closeMenu();
  const m = h('div', { class: 'menu', style: 'min-width:0' }), g = h('div', { class: 'themeRow' });
  for (const [k, T] of Object.entries(THEMES)) {
    const sw = h('div', { class: 'sw', style: `background:#${T.bg}` },
      h('div', { style: `position:absolute;left:10px;top:12px;font:600 15px ${famCss(T.head)};color:#${T.fg}` }, 'Aa'),
      h('div', { style: `position:absolute;left:10px;right:10px;bottom:12px;height:6px;border-radius:3px;background:#${T.accent}` }),
      h('div', { style: `position:absolute;left:10px;right:40px;bottom:24px;height:4px;border-radius:2px;background:#${T.muted};opacity:.6` }));
    const b = h('button', { type: 'button', class: deck.theme.key === k ? 'on' : '' }, sw, h('span', {}, T.name));
    b.addEventListener('click', () => { closeMenu(); applyTheme(k); });
    g.append(b);
  }
  const acts = [
    ['Background color (this slide)…', () => colorMenu(anchor, c => setBackground(c, false), { noneLabel: 'Theme background' })],
    ['Background color (all slides)…', () => colorMenu(anchor, c => setBackground(c, true), { noneLabel: 'Theme background' })],
    ['Background picture (this slide)…', () => backgroundPicture(false)],
    ['Background picture (all slides)…', () => backgroundPicture(true)],
    ['Reset background', () => setBackground(null, false)],
    [`Slide size: widescreen 16:9${deck.w / deck.h > 1.5 ? ' ✓' : ''}`, () => setSlideSize(960, 540)],
    [`Slide size: standard 4:3${Math.abs(deck.w / deck.h - 4 / 3) < 0.01 ? ' ✓' : ''}`, () => setSlideSize(720, 540)],
  ];
  m.append(h('div', { class: 'mh' }, 'Theme'), g, h('hr'));
  for (const [label, run] of acts) { const b = h('button', { type: 'button' }, label); b.addEventListener('click', () => { closeMenu(); setTimeout(run, 0); }); m.append(b); }
  popAt(m, anchor);
}
function vAlignMenu(anchor) {
  const t = fmtTargets()[0], auto = t && t.type === 'text' && t.text && t.text.autoH;
  showMenu(anchor, [{ label: 'Top', run: () => setAnchor('t') }, { label: 'Middle', run: () => setAnchor('ctr') }, { label: 'Bottom', run: () => setAnchor('b') }, 'sep',
    { label: (auto ? '✓ ' : '') + 'Resize box to fit text', run: toggleAutoFit, disabled: !t || t.type !== 'text' }]);
}
function outlineMenu(anchor) {
  const els = selEls(), isLine = els.some(e => e.type === 'line'), isTable = els.some(e => e.type === 'table');
  if (isTable && els.length === 1) return colorMenu(anchor, c => setLine({ c: c || 'BFBFBF' }), { noneLabel: 'Gray borders' });
  showMenu(anchor, [
    { label: 'Color…', icon: 'pen', run: () => colorMenu(anchor, c => { if (c) { S.lineColor = c; $('#outlineBar').style.background = '#' + c; setLine({ c }); } else setLine(null); }, { noneLabel: 'No outline' }) },
    !isLine && { label: 'No outline', run: () => setLine(null) },
    { head: 'Weight' }, ...[0.75, 1.5, 2.25, 3, 4.5, 6].map(w => ({ label: w + ' pt', run: () => setLine({ w }) })),
    { head: 'Dashes' }, { label: 'Solid', run: () => setLine({ dash: null }) }, { label: 'Dashed', run: () => setLine({ dash: 'dash' }) }, { label: 'Dotted', run: () => setLine({ dash: 'sysDot' }) },
    isLine && { head: 'Arrows' }, isLine && { label: 'No arrows', run: () => setLine({ arrow: null }) }, isLine && { label: 'Arrow at end', run: () => setLine({ arrow: 'end' }) },
    isLine && { label: 'Arrow at start', run: () => setLine({ arrow: 'start' }) }, isLine && { label: 'Arrows at both ends', run: () => setLine({ arrow: 'both' }) }]);
}
function arrangeItems() {
  const els = selEls(), n = els.length;
  return [{ label: 'Bring to front', icon: 'front', key: 'Ctrl+Shift+]', run: () => order('front') }, { label: 'Bring forward', key: 'Ctrl+]', run: () => order('up') },
    { label: 'Send backward', key: 'Ctrl+[', run: () => order('down') }, { label: 'Send to back', key: 'Ctrl+Shift+[', run: () => order('back') }, 'sep',
    { head: n > 1 ? 'Align to each other' : 'Align on the slide' },
    { label: 'Align left', icon: 'alignLeft', run: () => alignSel('l') }, { label: 'Align center', icon: 'alignCenter', run: () => alignSel('c') }, { label: 'Align right', icon: 'alignRight', run: () => alignSel('r') },
    { label: 'Align top', run: () => alignSel('t') }, { label: 'Align middle', run: () => alignSel('m') }, { label: 'Align bottom', run: () => alignSel('b') },
    { label: 'Distribute horizontally', disabled: n < 3, run: () => distribute('x') }, { label: 'Distribute vertically', disabled: n < 3, run: () => distribute('y') }, 'sep',
    { label: 'Rotate right 90°', icon: 'rotate', run: () => rotateSel(90) }, { label: 'Rotate left 90°', run: () => rotateSel(-90) },
    { label: 'Flip horizontal', icon: 'flip', run: () => flipSel('h') }, { label: 'Flip vertical', run: () => flipSel('v') }, 'sep',
    { label: 'Size and position…', disabled: n !== 1, run: sizeDialog }];
}
async function sizeDialog() {
  const el = selEls()[0]; if (!el) return;
  const inch = v => (v / 72).toFixed(2);
  const f = (id, label, v, step = '0.01') => `<label for="${id}">${label}</label><input type="number" id="${id}" step="${step}" value="${v}">`;
  const body = h('div', { class: 'grid2', html: f('szX', 'Left (inches)', inch(el.x)) + f('szY', 'Top (inches)', inch(el.y)) + f('szW', 'Width (inches)', inch(el.w)) + f('szH', 'Height (inches)', inch(el.h)) +
    (el.type !== 'table' ? f('szR', 'Rotation (degrees)', round2(el.rot || 0), '1') : '') + (el.type === 'image' ? `<label for="szAlt">Alt text</label><input type="text" id="szAlt" value="${htmlEsc(el.alt || '')}">` : '') });
  const okv = await ask({ title: 'Size and position', body, buttons: [{ label: 'Cancel', value: false }, { label: 'OK', value: true, primary: true }] });
  if (!okv) return;
  const num = id => { const v = parseFloat(body.querySelector('#' + id).value); return isFinite(v) ? v : null; };
  change(() => {
    const x = num('szX'), y = num('szY'), w = num('szW'), hh = num('szH');
    if (x != null) el.x = round2(x * 72); if (y != null) el.y = round2(y * 72);
    if (w != null && w > 0) { if (el.table) { const k = w * 72 / el.w; el.table.cols = el.table.cols.map(c => round2(c * k)); } el.w = round2(w * 72); }
    if (hh != null && hh >= 0) el.h = round2(hh * 72);
    if (body.querySelector('#szR')) { const r = num('szR'); if (r != null) el.rot = ((r % 360) + 360) % 360; }
    if (body.querySelector('#szAlt')) el.alt = body.querySelector('#szAlt').value;
  });
}
function elementMenu(at) {
  const els = selEls(), one = els.length === 1 ? els[0] : null;
  const items = [{ label: 'Cut', key: 'Ctrl+X', run: () => { copySel(null, true); } }, { label: 'Copy', icon: 'copy', key: 'Ctrl+C', run: () => copySel(null) },
    { label: 'Paste', key: 'Ctrl+V', disabled: !S.clip, run: pasteEls }, { label: 'Duplicate', key: 'Ctrl+D', run: duplicateSel }, { label: 'Delete', icon: 'trash', key: 'Delete', run: deleteSel }, 'sep'];
  if (one && canText(one)) items.push({ label: 'Edit text', icon: 'text', key: 'Enter', run: () => startEdit(one.id, { selectAll: false }) });
  if (one && one.type === 'image') items.push({ label: 'Replace picture…', icon: 'image', run: () => replacePicture(one) });
  if (one && one.type === 'table') items.push(...tableMenuItems(), 'sep');
  items.push({ head: 'Arrange' }, ...arrangeItems());
  showMenu(null, items, { at });
}
function slideMenu(at, i) {
  showMenu(null, [{ label: 'New slide', icon: 'plus', key: 'Ctrl+M', run: () => addSlide() }, { label: 'Duplicate slide', icon: 'copy', run: () => duplicateSlide(i) },
    { label: 'Delete slide', icon: 'trash', run: () => deleteSlide(i) }, { label: deck.slides[i].hidden ? 'Show slide' : 'Hide slide', run: () => toggleHidden(i) }, 'sep',
    { label: 'Move up', icon: 'up', disabled: i === 0, run: () => moveSlide(i, i - 1) }, { label: 'Move down', icon: 'down', disabled: i === deck.slides.length - 1, run: () => moveSlide(i, i + 1) }, 'sep',
    { label: 'Layout…', run: () => layoutMenu($('#bLayout'), setLayout) }, { label: 'Paste', disabled: !S.clip, run: pasteEls }], { at });
}

/* ---------- pointer handling on the slide ---------- */
function slidePt(e) { const r = $('#stage').getBoundingClientRect(); return { x: (e.clientX - r.left) / S.scale, y: (e.clientY - r.top) / S.scale }; }
function hitEl(target) {
  const n = target && target.closest && target.closest('#stage .el');
  return n ? elById(n.dataset.id) : null;
}
function onStageDown(e) {
  closeMenu();
  if (e.button !== 0) return;
  const hd = e.target.closest('.hnd');
  if (hd) { e.preventDefault(); return startHandleDrag(e, hd.dataset.h); }
  if (S.editing) {
    const n = stageNode(S.editing.id);
    if (n && e.target.closest('.tx[contenteditable="true"]') && n.contains(e.target)) return;
    commitEdit();
  }
  const el = hitEl(e.target), p = slidePt(e);
  e.preventDefault();
  focusKbd();
  if (!el) {
    if (!e.shiftKey && !isMod(e)) S.sel = [];
    drawOverlay(); updateUI();
    return startMarquee(p, e.shiftKey || isMod(e));
  }
  const was = S.sel.includes(el.id);
  if (e.shiftKey || isMod(e)) { S.sel = was ? S.sel.filter(x => x !== el.id) : [...S.sel, el.id]; drawOverlay(); updateUI(); return; }
  if (!was) S.sel = [el.id];
  drawOverlay(); updateUI();
  const editOnClick = canText(el) && ((el.role && isEmptyText(el.text)) || (was && S.sel.length === 1));
  startMoveDrag(p, editOnClick ? { x: e.clientX, y: e.clientY, id: el.id } : null);
}
function startMarquee(p0, add) {
  const base = add ? S.sel.slice() : [];
  const move = ev => {
    const p = slidePt(ev), m = { x: Math.min(p.x, p0.x), y: Math.min(p.y, p0.y), w: Math.abs(p.x - p0.x), h: Math.abs(p.y - p0.y) };
    S.marquee = m;
    const inside = curSlide().els.filter(el => { const b = elBox(el); return b.x >= m.x && b.y >= m.y && b.x + b.w <= m.x + m.w && b.y + b.h <= m.y + m.h; }).map(el => el.id);
    S.sel = [...new Set([...base, ...inside])];
    drawOverlay();
  };
  const up = () => { removeEventListener('pointermove', move); removeEventListener('pointerup', up); S.marquee = null; drawOverlay(); updateUI(); };
  addEventListener('pointermove', move); addEventListener('pointerup', up);
}
function startMoveDrag(p0, editAt) {
  const els = selEls(), start = els.map(el => ({ el, x: el.x, y: el.y }));
  const cands = snapCands(curSlide().els.filter(x => !S.sel.includes(x.id)).map(elBox)), bb0 = unionBox(els.map(elBox));
  let moved = false;
  const move = ev => {
    const p = slidePt(ev); let dx = p.x - p0.x, dy = p.y - p0.y;
    if (!moved && Math.hypot(dx, dy) * S.scale < 4) return;
    if (!moved) { moved = true; hist.push(''); }
    if (ev.shiftKey) { if (Math.abs(dx) > Math.abs(dy)) dy = 0; else dx = 0; }
    S.guides = [];
    if (!ev.altKey) { const sn = snapMove({ x: bb0.x + dx, y: bb0.y + dy, w: bb0.w, h: bb0.h }, cands, 6 / S.scale); dx += sn.dx; dy += sn.dy; S.guides = sn.guides; }
    for (const s of start) { s.el.x = round2(s.x + dx); s.el.y = round2(s.y + dy); const n = stageNode(s.el.id); if (n) { n.style.left = s.el.x + 'px'; n.style.top = s.el.y + 'px'; } }
    drawOverlay();
  };
  const up = () => {
    removeEventListener('pointermove', move); removeEventListener('pointerup', up);
    S.guides = null;
    if (moved) afterChange();
    else { drawOverlay(); if (editAt) startEdit(editAt.id, { at: editAt }); }
  };
  addEventListener('pointermove', move); addEventListener('pointerup', up);
}
function startHandleDrag(e, which) {
  const el = selEls()[0]; if (!el) return;
  const p0 = slidePt(e), b0 = elBox(el), rot0 = el.rot || 0, ends0 = el.type === 'line' ? lineEnds(el) : null;
  const tb0 = el.table ? { cols: el.table.cols.slice(), rows: el.table.rows.map(r => r.h) } : null;
  let started = false;
  const move = ev => {
    const p = slidePt(ev);
    if (!started) { started = true; hist.push(''); if (S.editing) S.editing = null; }
    if (which === 'rot') {
      const cx = b0.x + b0.w / 2, cy = b0.y + b0.h / 2;
      let a = Math.atan2(p.y - cy, p.x - cx) * 180 / Math.PI + 90;
      a = ((a % 360) + 360) % 360;
      if (ev.shiftKey) a = Math.round(a / 15) * 15 % 360;
      else for (const s of [0, 90, 180, 270, 360]) if (Math.abs(a - s) < 3) a = s % 360;
      el.rot = round2(a);
    } else if (which === 'p1' || which === 'p2') {
      let x = p.x, y = p.y;
      const ox = which === 'p1' ? ends0.x2 : ends0.x1, oy = which === 'p1' ? ends0.y2 : ends0.y1;
      if (ev.shiftKey) { const a = Math.round(Math.atan2(y - oy, x - ox) / (Math.PI / 4)) * (Math.PI / 4), L = Math.hypot(x - ox, y - oy); x = ox + Math.cos(a) * L; y = oy + Math.sin(a) * L; }
      if (which === 'p1') setLineEnds(el, x, y, ox, oy); else setLineEnds(el, ox, oy, x, y);
    } else {
      const [hx, hy] = which.split(',').map(Number);
      const keep = ev.shiftKey ? true : el.type === 'image';
      const r = resizeBox(b0, rot0, hx, hy, p.x - p0.x, p.y - p0.y, keep);
      Object.assign(el, r);
      if (el.type === 'text' && el.text && el.text.autoH && hy) delete el.text.autoH;
      if (tb0) { const kx = r.w / b0.w, ky = r.h / b0.h; el.table.cols = tb0.cols.map(c => round2(c * kx)); el.table.rows.forEach((row, i) => { row.h = round2(tb0.rows[i] * ky); }); }
    }
    const n = stageNode(el.id);
    if (n) { const fresh = renderEl(el, true); n.replaceWith(fresh); }
    drawOverlay();
  };
  const up = () => { removeEventListener('pointermove', move); removeEventListener('pointerup', up); if (started) afterChange(); };
  addEventListener('pointermove', move); addEventListener('pointerup', up);
}
function onStageDbl(e) {
  const el = hitEl(e.target);
  if (el && canText(el) && !(S.editing && S.editing.id === el.id)) startEdit(el.id, { at: { x: e.clientX, y: e.clientY } });
}
function onStageContext(e) {
  if (S.editing && e.target.closest('.tx[contenteditable="true"]')) {
    const el = elById(S.editing.id);
    if (el && el.type === 'table') { e.preventDefault(); saveEditRange(); showMenu(null, tableMenuItems(), { at: { x: e.clientX, y: e.clientY } }); }
    return;
  }
  e.preventDefault();
  const el = hitEl(e.target);
  if (S.editing) commitEdit();
  if (el) { if (!S.sel.includes(el.id)) S.sel = [el.id]; drawOverlay(); updateUI(); elementMenu({ x: e.clientX, y: e.clientY }); }
  else { S.sel = []; drawOverlay(); updateUI(); slideMenu({ x: e.clientX, y: e.clientY }, S.cur); }
}

/* ---------- the hidden keyboard catcher (so copy, cut and paste reach the page) ---------- */
function focusKbd() { const k = $('#kbd'); if (!k) return; if (document.activeElement !== k) k.focus({ preventScroll: true }); k.value = ' '; k.select(); }
function onKbdInput() {
  const k = $('#kbd'), t = k.value.replace(/^ /, '');
  k.value = ' '; k.select();
  if (!t) return;
  const els = selEls();
  if (els.length === 1 && canText(els[0]) && els[0].type !== 'table') {
    if (startEdit(els[0].id, { selectAll: true })) editExec('insertText', t);
  }
}

/* ---------- keyboard ---------- */
function onKey(e) {
  if (e.defaultPrevented || $('#show')) return;
  if (document.querySelector('dialog[open]')) return;
  const mod = isMod(e), k = e.key, lk = k.length === 1 ? k.toLowerCase() : k;
  const inField = e.target.closest && e.target.closest('input, select, textarea:not(#kbd)');
  // file + app shortcuts work everywhere
  if (mod && !e.altKey) {
    if (lk === 's') { e.preventDefault(); return save(e.shiftKey); }
    if (lk === 'o') { e.preventDefault(); return openDeck(); }
    if (lk === 'p') { e.preventDefault(); return printCmd(); }
    if (lk === 'm') { e.preventDefault(); return addSlide(); }
  }
  if (k === 'F5') { e.preventDefault(); return present(e.shiftKey); }
  if (inField) return;
  if (S.editing) {
    const tx = activeTx();
    if (k === 'Escape') { e.preventDefault(); return commitEdit(); }
    if (mod && !e.altKey) {
      if (lk === 'z' && !e.shiftKey) { e.preventDefault(); return undo(); }
      if (lk === 'y' || (lk === 'z' && e.shiftKey)) { e.preventDefault(); return redo(); }
      if (lk === 'b' || lk === 'i' || lk === 'u') { e.preventDefault(); return styleCmd(lk); }
      if (lk === 'l' || lk === 'e' || lk === 'r' || lk === 'j') { e.preventDefault(); return setAlign({ l: 'l', e: 'ctr', r: 'r', j: 'just' }[lk]); }
      if (k === ']' || k === '>' || (e.shiftKey && k === '.')) { e.preventDefault(); return stepSize(1); }
      if (k === '[' || k === '<' || (e.shiftKey && k === ',')) { e.preventDefault(); return stepSize(-1); }
      if (lk === 'a') { e.preventDefault(); const r = document.createRange(); r.selectNodeContents(tx); const s = getSelection(); s.removeAllRanges(); s.addRange(r); return; }
    }
    if (k === 'Tab') {
      e.preventDefault();
      const el = elById(S.editing.id);
      if (el && el.type === 'table') {
        const all = editTxs(), i = all.indexOf(tx), next = all[i + (e.shiftKey ? -1 : 1)];
        if (next) { next.focus(); const r = document.createRange(); r.selectNodeContents(next); const s = getSelection(); s.removeAllRanges(); s.addRange(r); saveEditRange(); }
        else if (!e.shiftKey) { commitEdit(); S.sel = [el.id]; tableOp('rowBelow'); const t2 = elById(el.id); startEdit(el.id); const all2 = editTxs(); const last = all2[all2.length - t2.table.cols.length]; if (last) { last.focus(); const r = document.createRange(); r.selectNodeContents(last); r.collapse(true); getSelection().removeAllRanges(); getSelection().addRange(r); } }
        return;
      }
      const ps = selParas(tx), s = getSelection();
      if (ps.length > 1 || ps.some(p => p.dataset.bu) || (s.rangeCount && s.getRangeAt(0).collapsed && atParaStart(ps[0]))) return indent(e.shiftKey ? -1 : 1);
      if (!e.shiftKey) document.execCommand('insertText', false, '\t');
      return;
    }
    return;
  }
  // not editing text
  const els = selEls();
  if (mod && !e.altKey) {
    if (lk === 'z' && !e.shiftKey) { e.preventDefault(); return undo(); }
    if (lk === 'y' || (lk === 'z' && e.shiftKey)) { e.preventDefault(); return redo(); }
    if (lk === 'd') { e.preventDefault(); return duplicateSel(); }
    if (lk === 'a') { e.preventDefault(); S.sel = curSlide().els.map(x => x.id); drawOverlay(); return updateUI(); }
    if (lk === 'b' || lk === 'i' || lk === 'u') { e.preventDefault(); return styleCmd(lk); }
    if (lk === 'l' || lk === 'e' || lk === 'r') { e.preventDefault(); return setAlign({ l: 'l', e: 'ctr', r: 'r' }[lk]); }
    if (k === ']' || k === '}') { e.preventDefault(); return order(e.shiftKey ? 'front' : 'up'); }
    if (k === '[' || k === '{') { e.preventDefault(); return order(e.shiftKey ? 'back' : 'down'); }
    if (k === '>' || (e.shiftKey && k === '.')) { e.preventDefault(); return stepSize(1); }
    if (k === '<' || (e.shiftKey && k === ',')) { e.preventDefault(); return stepSize(-1); }
    if (k === '=' || k === '+') { e.preventDefault(); return zoomStep(1); }
    if (k === '-') { e.preventDefault(); return zoomStep(-1); }
    if (k === '0') { e.preventDefault(); return setZoom(0); }
    return;
  }
  const inRail = e.target.closest && e.target.closest('#rail');
  if (k === 'Delete' || k === 'Backspace') {
    e.preventDefault();
    if (els.length && !inRail) return deleteSel();
    if (inRail) return deleteSlide();
    return;
  }
  if (k.startsWith('Arrow')) {
    e.preventDefault();
    const d = e.shiftKey ? 10 : e.altKey ? 0.5 : 1;
    if (els.length && !inRail) return nudge(k === 'ArrowLeft' ? -d : k === 'ArrowRight' ? d : 0, k === 'ArrowUp' ? -d : k === 'ArrowDown' ? d : 0);
    return goTo(S.cur + (k === 'ArrowUp' || k === 'ArrowLeft' ? -1 : 1));
  }
  if (k === 'PageDown') { e.preventDefault(); return goTo(S.cur + 1); }
  if (k === 'PageUp') { e.preventDefault(); return goTo(S.cur - 1); }
  if (k === 'Home' && !els.length) { e.preventDefault(); return goTo(0); }
  if (k === 'End' && !els.length) { e.preventDefault(); return goTo(deck.slides.length - 1); }
  if (k === 'Escape') { if (els.length) { S.sel = []; drawOverlay(); updateUI(); } return; }
  if ((k === 'Enter' || k === 'F2') && els.length === 1 && canText(els[0])) { e.preventDefault(); return startEdit(els[0].id, { selectAll: k === 'Enter' && !isEmptyText(els[0].text) ? false : false }); }
  if (k === 'Enter' && inRail) { e.preventDefault(); return focusKbd(); }
  if (k === 'Tab' && !inRail) {
    e.preventDefault();
    const all = curSlide().els; if (!all.length) return;
    const i = all.findIndex(x => x.id === S.sel[S.sel.length - 1]);
    S.sel = [all[(i + (e.shiftKey ? -1 : 1) + all.length) % all.length].id]; drawOverlay(); updateUI();
  }
}
function atParaStart(p) {
  const s = getSelection(); if (!p || !s.rangeCount) return false;
  const r = document.createRange(); r.selectNodeContents(p); r.setEnd(s.getRangeAt(0).startContainer, s.getRangeAt(0).startOffset);
  return r.toString().length === 0;
}

/* ---------- slide rail dragging ---------- */
function onRailDown(e) {
  const row = e.target.closest('.thumbRow'); if (!row || e.button !== 0) return;
  const i = +row.dataset.i, y0 = e.clientY;
  let dragging = false, target = null;
  const rows = () => $$('#rail .thumbRow');
  const move = ev => {
    if (!dragging && Math.abs(ev.clientY - y0) < 6) return;
    dragging = true;
    for (const r of rows()) r.classList.remove('dropBefore', 'dropAfter');
    let to = rows().length - 1;
    for (const r of rows()) { const b = r.getBoundingClientRect(); if (ev.clientY < b.top + b.height / 2) { to = +r.dataset.i; r.classList.add('dropBefore'); break; } }
    if (to === rows().length - 1) { const last = rows()[rows().length - 1], b = last.getBoundingClientRect(); if (ev.clientY >= b.top + b.height / 2) { to = rows().length; last.classList.add('dropAfter'); } }
    target = to;
  };
  const up = () => {
    removeEventListener('pointermove', move); removeEventListener('pointerup', up);
    for (const r of rows()) r.classList.remove('dropBefore', 'dropAfter');
    if (dragging && target != null) moveSlide(i, target > i ? target - 1 : target);
    else goTo(i);
    $('#rail').focus({ preventScroll: true });
  };
  addEventListener('pointermove', move); addEventListener('pointerup', up);
}

/* ---------- slide show ---------- */
let SHOW = null;
function present(fromCurrent) {
  if (S.editing) commitEdit();
  closeMenu();
  const order = deck.slides.map((s, i) => i).filter(i => !deck.slides[i].hidden);
  if (!order.length) return toast('Every slide is hidden. Show a slide first (right-click it in the list).');
  let pos = 0;
  if (fromCurrent) { pos = order.findIndex(i => i >= S.cur); if (pos < 0) pos = order.length - 1; }
  const el = h('div', { id: 'show', tabindex: '0', 'aria-label': 'Slide show' });
  const bar = h('div', { id: 'showBar' });
  SHOW = { order, pos, black: false, end: false, el, bar, timer: 0, typed: '' };
  document.body.append(el);
  el.focus();
  if (el.requestFullscreen && !SELFTEST) el.requestFullscreen().catch(() => {});
  el.addEventListener('keydown', onShowKey);
  el.addEventListener('click', e => { if (e.target.closest('#showBar')) return; showStep(1); });
  el.addEventListener('contextmenu', e => { e.preventDefault(); showStep(-1); });
  el.addEventListener('wheel', e => { showStep(e.deltaY > 0 ? 1 : -1); }, { passive: true });
  el.addEventListener('mousemove', () => { el.classList.add('cursor'); clearTimeout(SHOW.timer); SHOW.timer = setTimeout(() => el.classList.remove('cursor'), 2000); });
  addEventListener('resize', drawShow);
  document.addEventListener('fullscreenchange', onFsChange);
  drawShow();
}
function onFsChange() { if (SHOW && !document.fullscreenElement) endShow(); }
function drawShow() {
  if (!SHOW) return;
  const { el } = SHOW, W = el.clientWidth || innerWidth, H = el.clientHeight || innerHeight;
  el.replaceChildren();
  if (SHOW.end) el.append(h('div', { style: 'color:#bbb;font:18px "Segoe UI",sans-serif;text-align:center' }, 'End of slide show. Click or press any key to leave.'));
  else {
    const s = deck.slides[SHOW.order[SHOW.pos]], n = renderSlide(s), sc = Math.min(W / deck.w, H / deck.h);
    n.style.transform = `scale(${sc})`; n.style.left = (W - deck.w * sc) / 2 + 'px'; n.style.top = (H - deck.h * sc) / 2 + 'px';
    el.append(n);
    if (SHOW.black) el.append(h('div', { class: 'black' }));
  }
  const bar = SHOW.bar; bar.replaceChildren(
    h('button', { type: 'button', onclick: () => showStep(-1) }, '‹'),
    h('span', {}, SHOW.end ? 'End' : `${SHOW.pos + 1} / ${SHOW.order.length}`),
    h('button', { type: 'button', onclick: () => showStep(1) }, '›'),
    h('button', { type: 'button', onclick: endShow }, 'End show'));
  el.append(bar);
}
function showStep(d) {
  if (!SHOW) return;
  SHOW.black = false;
  if (SHOW.end) { if (d > 0) return endShow(); SHOW.end = false; return drawShow(); }
  const next = SHOW.pos + d;
  if (next >= SHOW.order.length) { SHOW.end = true; return drawShow(); }
  SHOW.pos = clamp(next, 0, SHOW.order.length - 1);
  drawShow();
}
function onShowKey(e) {
  const k = e.key;
  e.preventDefault();
  if (k === 'Escape') return endShow();
  if (SHOW.end && !['ArrowLeft', 'ArrowUp', 'PageUp', 'Backspace', 'p', 'P'].includes(k)) return endShow();
  if (/^[0-9]$/.test(k)) { SHOW.typed += k; return; }
  if (k === 'Enter' && SHOW.typed) { const n = +SHOW.typed - 1; SHOW.typed = ''; const pos = SHOW.order.indexOf(n); if (pos >= 0) { SHOW.pos = pos; SHOW.end = false; drawShow(); } return; }
  SHOW.typed = '';
  if (['ArrowRight', 'ArrowDown', 'PageDown', ' ', 'Enter', 'n', 'N'].includes(k)) return showStep(1);
  if (['ArrowLeft', 'ArrowUp', 'PageUp', 'Backspace', 'p', 'P'].includes(k)) return showStep(-1);
  if (k === 'Home') { SHOW.pos = 0; SHOW.end = false; return drawShow(); }
  if (k === 'End') { SHOW.pos = SHOW.order.length - 1; SHOW.end = false; return drawShow(); }
  if (k === 'b' || k === 'B' || k === '.') { SHOW.black = !SHOW.black; return drawShow(); }
}
function endShow() {
  if (!SHOW) return;
  const { el, order, pos, end } = SHOW;
  SHOW = null;
  removeEventListener('resize', drawShow);
  document.removeEventListener('fullscreenchange', onFsChange);
  if (document.fullscreenElement) document.exitFullscreen().catch(() => {});
  el.remove();
  goTo(end ? order[order.length - 1] : order[pos]);
  focusKbd();
}

/* ---------- printing ---------- */
function buildPrint() {
  const area = $('#printArea'), k = PX_PT;
  area.replaceChildren();
  for (const s of deck.slides) {
    if (s.hidden) continue;
    const pg = h('div', { class: 'pg' }); pg.style.width = deck.w + 'pt'; pg.style.height = deck.h + 'pt';
    const n = renderSlide(s); n.style.transform = `scale(${k})`;
    pg.append(n); area.append(pg);
  }
  $('#pageRule').textContent = `@page { size: ${deck.w}pt ${deck.h}pt; margin: 0; }`;
  return area.children.length;
}
function printCmd() {
  if (S.editing) commitEdit();
  if (!buildPrint()) return toast('Every slide is hidden, so there is nothing to print.');
  const done = () => { $('#printArea').replaceChildren(); removeEventListener('afterprint', done); };
  addEventListener('afterprint', done);
  print();
}

/* ---------- files ---------- */
function updateSaveState() {
  document.title = `${S.name} – ${NAME}`;
  if ($('#fileName') !== document.activeElement) $('#fileName').value = S.name;
  $('#saveState').textContent = AutoSave.label(S) || (S.dirty ? (S.handle ? 'Unsaved changes' : 'Not saved to a file yet') : (S.saved || ''));
  $('#saveState').title = AutoSave.tip(S) || (S.dirty ? 'Your work is kept in this browser until you save it as a file.' + (S.handle || !AutoSave.on ? '' : ' AutoSave starts after you save it once.') : '');
}
let draftTimer = 0;
function scheduleDraft() { clearTimeout(draftTimer); draftTimer = setTimeout(saveDraft, 900); AutoSave.changed(); }
function draftValue() {
  const used = usedMedia();
  return { name: S.name, deck: JSON.stringify(deck), media: [...media].filter(([id]) => used.has(id)), dirty: S.dirty, saved: S.saved, time: Date.now(), cur: S.cur };
}
async function saveDraft() {
  clearTimeout(draftTimer);
  const v = draftValue();
  if (!(S.handle && await putDraft(APP, { ...v, handle: S.handle }))) await putDraft(APP, v);
}
function showBanner(text, buttons = []) {
  const b = $('#banner'); $('#bannerText').textContent = text;
  $$('button', b).forEach(x => x.remove());
  for (const bt of buttons) b.append(h('button', { type: 'button', onclick: () => { b.hidden = true; bt.run && bt.run(); } }, bt.label));
  b.append(h('button', { type: 'button', title: 'Close', onclick: () => { b.hidden = true; layoutStage(); drawOverlay(); }, html: icon('x') }));
  b.hidden = false;
}
async function confirmLeave() {
  if (S.editing) commitEdit();
  if (!S.dirty) return true;
  const v = await ask({ title: 'Save changes?', text: `Save your changes to "${S.name}" first?`, buttons: [
    { label: 'Cancel', value: 'cancel' }, { label: "Don't save", value: 'discard', danger: true }, { label: 'Save', value: 'save', primary: true }] });
  if (v === 'save') return save();
  return v === 'discard';
}
function loadDeck({ d, m, name, handle = null, saved = '', cur = 0 }) {
  for (const u of mediaUrls.values()) if (/^blob:/.test(u)) URL.revokeObjectURL(u);
  mediaUrls.clear(); thumbCache.clear();
  deck = d; media = m || new Map();
  if (!deck.theme) deck.theme = { ...THEMES.plain, key: 'plain' };
  S.name = name || 'Untitled presentation'; S.handle = handle; S.saved = saved; S.dirty = false; S.cur = clamp(cur, 0, deck.slides.length - 1); S.sel = []; S.editing = null; S.clip = S.clip || null;
  hist.reset(); updateSaveState(); renderAll(); saveDraft(); focusKbd();
}
async function newPresentation() {
  if (!(await confirmLeave())) return;
  $('#banner').hidden = true;
  loadDeck({ d: newDeck(deck ? deck.theme.key && THEMES[deck.theme.key] ? deck.theme.key : 'plain' : 'plain'), name: 'Untitled presentation' });
}
async function openDeck() {
  if (!(await confirmLeave())) return;
  const r = await pickFile(OPEN_TYPES);
  if (r) await openFile(r.file, r.handle, true);
}
async function readDeckFile(file) {
  const ext = (file.name.split('.').pop() || '').toLowerCase();
  const head = new Uint8Array(await file.slice(0, 4).arrayBuffer());
  const isZip = head[0] === 0x50 && head[1] === 0x4B, isOle = head[0] === 0xD0 && head[1] === 0xCF && head[2] === 0x11 && head[3] === 0xE0;
  if (isOle || ext === 'ppt' || ext === 'pps' || ext === 'pot') throw new Error('This is an old PowerPoint file (.ppt). Open it in PowerPoint or another program, save it as .pptx, then open that here.');
  if (ext === 'odp') throw new Error('OpenDocument presentations (.odp) are not supported yet. Save it as .pptx in LibreOffice, then open that here.');
  if (ext === 'key') throw new Error('Keynote files cannot be opened here. In Keynote, choose File > Export To > PowerPoint, then open the .pptx file.');
  if (!isZip) throw new Error('This file is not a PowerPoint presentation.');
  const files = await unzip(file);
  if (files.has('word/document.xml')) throw new Error('This is a Word document. Open it in Local Docs.');
  if (files.has('xl/workbook.xml')) throw new Error('This is an Excel workbook. Open it in Local Sheets.');
  return importPptx(file);
}
async function openFile(file, handle, confirmed) {
  if (!confirmed && !(await confirmLeave())) return;
  let r;
  try { r = await readDeckFile(file); }
  catch (e) { return ask({ title: 'This file could not be opened', text: (e && e.message) || String(e) }); }
  const ext = (file.name.split('.').pop() || '').toLowerCase();
  const keepHandle = ext === 'pptx' && (r.ownFile || !r.notes.length) ? handle : null;
  r.deck.theme.key = r.deck.theme.key || 'file';
  loadDeck({ d: r.deck, m: r.media, name: baseName(file.name), handle: keepHandle, saved: keepHandle ? 'Opened from ' + file.name : '' });
  $('#banner').hidden = true;
  if (r.notes.length) showBanner(`Opened "${file.name}". Some parts can't be edited here and were left out: ${r.notes.join(', ')}. Saving makes a new file, so the original stays as it was.`);
  else if (ext !== 'pptx') showBanner(`Opened "${file.name}". Saving makes a PowerPoint presentation (.pptx).`);
  updateSaveState();
  layoutStage(); drawOverlay();
  return true;
}
async function save(askWhere = false) {
  if (S.editing) commitEdit();
  try {
    const blob = await exportPptx(deck, media, S.name);
    const res = await saveBlob(blob, safeName(S.name) + '.pptx', PPTX_TYPES, askWhere ? null : S.handle, askWhere);
    if (!res) return false;
    if (!res.downloaded) { S.handle = res.handle; S.name = baseName(res.name); S.saved = 'Saved to ' + res.name; }
    else { S.saved = 'Downloaded ' + res.name; toast(`Saved "${res.name}" to your Downloads folder.`); }
    S.dirty = false; updateSaveState(); saveDraft();
    return true;
  } catch (e) { ask({ title: 'Saving did not work', text: (e && e.message) || String(e) }); return false; }
}
function deckText() {
  const lines = [];
  deck.slides.forEach((s, i) => {
    const title = s.els.find(e => e.role === 'title'), tText = title ? allParas(title).map(p => p.runs.map(r => r.t).join('')).join(' ').trim() : '';
    lines.push(`Slide ${i + 1}${tText ? ': ' + tText : ''}${s.hidden ? ' (hidden)' : ''}`);
    for (const el of s.els) {
      if (el === title) continue;
      if (el.type === 'table') { for (const row of el.table.rows) lines.push('  ' + row.cells.filter(c => !c.hm && !c.vm).map(c => c.paras.map(p => p.runs.map(r => r.t).join('')).join(' ')).join('\t')); continue; }
      for (const p of allParas(el)) { const t = p.runs.map(r => r.t).join(''); if (t.trim()) lines.push('  ' + '  '.repeat(p.lvl || 0) + (p.bu ? (p.bu === 'num' ? '- ' : p.bu + ' ') : '') + t); }
    }
    if (s.notes && s.notes.trim()) lines.push('  Notes: ' + s.notes.trim().replace(/\n/g, '\n         '));
    lines.push('');
  });
  return lines.join('\n');
}
function exportText() {
  const blob = new Blob([deckText()], { type: 'text/plain;charset=utf-8' });
  saveBlob(blob, safeName(S.name) + '.txt', [{ description: 'Text', accept: { 'text/plain': ['.txt'] } }], null, true);
}
function exportMenu(anchor) {
  showMenu(anchor, [{ label: 'Save a copy as PowerPoint…', icon: 'save', key: 'Ctrl+Shift+S', run: () => save(true) },
    { label: 'PDF (Print, then "Save as PDF")', icon: 'print', run: printCmd },
    { label: 'Outline as text (.txt)', icon: 'text', run: exportText }]);
}

/* ---------- wiring ---------- */
function buildSelects() {
  const fs = $('#fontSel'); fs.replaceChildren(...FONTS.map(f => h('option', { value: f, style: `font-family:${famCss(f)}` }, f)));
  const ss = $('#sizeSel'); ss.replaceChildren(...SIZES.map(s => h('option', { value: s }, String(s))));
  // list levels, numbering counters and bullet indents
  let css = '';
  for (let l = 0; l <= 8; l++) {
    const deeper = Array.from({ length: 8 - l }, (_, i) => `n${l + 1 + i}`).join(' ');
    css += `.slide .p[data-lvl="${l}"]{--lv:${l}}`;
    css += `.slide .p[data-lvl="${l}"]:not([data-bu="num"]){counter-reset:n${l} ${deeper}}`;
    css += `.slide .p[data-lvl="${l}"][data-bu="num"]{counter-increment:n${l};${deeper ? `counter-reset:${deeper}` : ''}}`;
    css += `.slide .p[data-lvl="${l}"][data-bu="num"]::before{content:counter(n${l}) "."}`;
  }
  css += '.slide .el.line{pointer-events:none}.slide .el.line .hit{pointer-events:stroke}#kbd{position:absolute;left:-9999px;top:0;width:10px;height:10px;opacity:0}';
  document.head.append(h('style', { id: 'lvlCss' }, css));
}
function wire() {
  const on = (id, fn) => $('#' + id).addEventListener('click', fn);
  $('#stageWrap').append(h('textarea', { id: 'kbd', 'aria-hidden': 'true', tabindex: '-1' }));
  AutoSave.init({ app: APP, get: () => S, blob: () => exportPptx(deck, media, S.name), refresh: updateSaveState, draft: saveDraft, save: () => save(), banner: showBanner });
  on('bNew', newPresentation); on('bOpen', openDeck); on('bSave', () => save()); on('bExport', e => exportMenu(e.currentTarget));
  on('bPrint', printCmd); on('bPresent', () => present(true)); on('bTheme', toggleTheme);
  on('bHelp', () => aboutDialog({ name: NAME, version: VERSION, what: 'Make and present slides, and open and save PowerPoint files, without the internet.', shortcuts: [
    ['Ctrl+M', 'New slide'], ['F5', 'Present from the start'], ['Shift+F5', 'Present from this slide'], ['Enter or F2', 'Edit the text of the selected box'],
    ['Esc', 'Stop editing text'], ['Ctrl+D', 'Duplicate'], ['Arrow keys', 'Move (Shift: 10 pt steps)'], ['Shift while dragging', 'Keep straight or keep proportions'],
    ['Alt while dragging', 'No snapping'], ['Ctrl+] / Ctrl+[', 'Bring forward / send backward'], ['Ctrl+Shift+> / <', 'Bigger / smaller text'], ['Tab / Shift+Tab', 'List level in text; next box otherwise'],
    ['B (in the show)', 'Black screen'], ['Number, Enter (in the show)', 'Go to that slide']] }));
  on('bUndo', undo); on('bRedo', redo);
  on('bNewSlide', () => addSlide());
  $('#bNewSlide').addEventListener('contextmenu', e => { e.preventDefault(); layoutMenu(e.currentTarget, addSlide); });
  on('bLayout', e => layoutMenu(e.currentTarget, setLayout)); on('bDesign', e => designMenu(e.currentTarget));
  on('bText', insertTextBox); on('bShape', e => shapeMenu(e.currentTarget)); on('bLine', e => lineMenu(e.currentTarget)); on('bImage', pickPictures);
  on('bTable', e => { const t = selEls()[0]; if (t && t.type === 'table' && selEls().length === 1) showMenu(e.currentTarget, tableMenuItems()); else tableGridMenu(e.currentTarget); });
  for (const b of $$('#bar [data-st]')) b.addEventListener('click', () => styleCmd(b.dataset.st));
  for (const b of $$('#bar [data-al]')) b.addEventListener('click', () => setAlign(b.dataset.al));
  on('bBullets', () => toggleList('•')); on('bNumbers', () => toggleList('num'));
  on('bIndent', () => indent(1)); on('bOutdent', () => indent(-1));
  on('bVAlign', e => vAlignMenu(e.currentTarget));
  on('bColor', e => { saveEditRange(); colorMenu(e.currentTarget, setColor, { noneLabel: 'Automatic' }); });
  on('bFill', e => { saveEditRange(); colorMenu(e.currentTarget, setFill, { noneLabel: 'No fill' }); });
  on('bOutline', e => outlineMenu(e.currentTarget));
  on('bArrange', e => showMenu(e.currentTarget, arrangeItems()));
  on('bDelete', deleteSel);
  $('#fontSel').addEventListener('change', e => { setFont(e.target.value); if (!S.editing) focusKbd(); });
  $('#sizeSel').addEventListener('change', e => { setSize(+e.target.value); if (!S.editing) focusKbd(); });
  for (const sel of [$('#fontSel'), $('#sizeSel')]) sel.addEventListener('mousedown', saveEditRange);
  // toolbar buttons must not take the text cursor away from the box being edited
  $('#bar').addEventListener('mousedown', e => { if (e.target.closest('button')) e.preventDefault(); });
  document.addEventListener('mousedown', e => { if (e.target.closest('.menu button')) e.preventDefault(); }, true);
  $('#fileName').addEventListener('change', e => { S.name = e.target.value.trim() || 'Untitled presentation'; markDirty(); });
  $('#fileName').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); focusKbd(); } });
  const wrap = $('#stageWrap');
  wrap.addEventListener('pointerdown', onStageDown);
  wrap.addEventListener('dblclick', onStageDbl);
  wrap.addEventListener('contextmenu', onStageContext);
  wrap.addEventListener('wheel', e => { if (isMod(e)) { e.preventDefault(); zoomStep(e.deltaY < 0 ? 1 : -1); } }, { passive: false });
  $('#stage').addEventListener('input', e => { const tx = e.target.closest('.tx'); if (tx) normalizeTx(tx); saveEditRange(); drawOverlay(); toolbarSoon(); });
  $('#kbd').addEventListener('input', onKbdInput);
  document.addEventListener('selectionchange', () => { if (S.editing) { saveEditRange(); toolbarSoon(); } });
  // clicking anywhere outside the slide and its tools finishes text editing
  document.addEventListener('pointerdown', e => { if (S.editing && !e.target.closest('#stageWrap, #bar, .menu, dialog, #top')) commitEdit(); }, true);
  const rail = $('#rail');
  rail.addEventListener('pointerdown', e => { if (S.editing) commitEdit(); onRailDown(e); });
  rail.addEventListener('contextmenu', e => { const row = e.target.closest('.thumbRow'); e.preventDefault(); if (row) { goTo(+row.dataset.i); slideMenu({ x: e.clientX, y: e.clientY }, +row.dataset.i); } });
  const notes = $('#notes');
  notes.addEventListener('focus', () => { if (S.editing) commitEdit(); });
  notes.addEventListener('input', () => { hist.push('notes'); curSlide().notes = notes.value; markDirty(); thumbCache.delete(curSlide().id); });
  notes.addEventListener('blur', () => renderRail());
  const grip = $('#notesGrip');
  grip.addEventListener('pointerdown', e => {
    e.preventDefault(); const y0 = e.clientY, h0 = notes.offsetHeight;
    const mv = ev => { notes.style.height = clamp(h0 - (ev.clientY - y0), 30, innerHeight * 0.5) + 'px'; layoutStage(); drawOverlay(); };
    const up = () => { removeEventListener('pointermove', mv); removeEventListener('pointerup', up); };
    addEventListener('pointermove', mv); addEventListener('pointerup', up);
  });
  on('zoomFit', () => setZoom(0)); on('zoomIn', () => zoomStep(1)); on('zoomOut', () => zoomStep(-1)); on('zoomVal', () => setZoom(1));
  document.addEventListener('keydown', onKey);
  document.addEventListener('copy', e => { if (S.editing || (e.target.closest && e.target.closest('input, textarea:not(#kbd)'))) return; if (!copySel(e) && document.activeElement === rail) copySlide(e); });
  document.addEventListener('cut', e => { if (S.editing || (e.target.closest && e.target.closest('input, textarea:not(#kbd)'))) return; copySel(e, true); });
  document.addEventListener('paste', e => { if (document.activeElement === rail && S.slideClip && !S.editing) { e.preventDefault(); return pasteSlide(); } onPaste(e); });
  new ResizeObserver(() => { layoutStage(); drawOverlay(); }).observe(wrap);
  new ResizeObserver(() => renderRail()).observe(rail);
  enableDrop((file, handle) => { if (/^image\//.test(file.type)) insertPictures([file]); else openFile(file, handle); });
  guardUnload(() => S.dirty);
}
function copySlide(e) {
  S.slideClip = JSON.parse(JSON.stringify(curSlide()));
  S.slideClipMedia = new Map([...usedMedia({ slides: [S.slideClip] })].map(id => [id, media.get(id)]));
  if (e && e.clipboardData) { e.clipboardData.setData('text/plain', deckText().split('\n\n')[S.cur] || ' '); e.preventDefault(); }
}
function pasteSlide() {
  if (!S.slideClip) return;
  for (const [id, m] of S.slideClipMedia || []) if (m && !media.has(id)) media.set(id, m);
  const s = JSON.parse(JSON.stringify(S.slideClip)); s.id = newId(); for (const el of s.els) el.id = newId();
  change(() => { deck.slides.splice(S.cur + 1, 0, s); S.cur++; S.sel = []; });
}

/* ---------- first start ---------- */
function welcomeDeck() {
  const d = newDeck('plain');
  const t = d.slides[0];
  t.els[0].text.paras[0].runs = [{ t: 'Welcome to Local Slides' }];
  t.els[1].text.paras[0].runs = [{ t: 'Presentations that stay on your computer' }];
  const s2 = makeSlide('content', d);
  s2.els[0].text.paras[0].runs = [{ t: 'How it works' }];
  s2.els[1].text.paras = [
    { bu: '•', runs: [{ t: 'Click a box to type in it. Drag to move, pull the handles to resize or turn.' }] },
    { bu: '•', runs: [{ t: 'Add slides with ' }, { t: 'Ctrl+M', b: true }, { t: ', and text, shapes, pictures and tables from the toolbar.' }] },
    { bu: '•', runs: [{ t: 'Save makes a PowerPoint file (.pptx) that PowerPoint, Keynote and Google Slides can open.' }] },
    { bu: '•', runs: [{ t: 'Press ' }, { t: 'F5', b: true }, { t: ' to present. Your work is kept in this browser until you save it.' }] },
    { bu: '•', lvl: 1, runs: [{ t: 'Nothing is uploaded: this page cannot connect to the internet.' }] }];
  s2.notes = 'Speaker notes go here. They are saved in the PowerPoint file and are not shown during the slide show.';
  const shape = { id: newId(), type: 'shape', shape: 'roundRect', x: 690, y: 404, w: 220, h: 90, rot: 0, fill: d.theme.accent, text: { anchor: 'ctr', paras: [{ al: 'ctr', runs: [{ t: 'Try me', b: true, sz: 22 }] }] } };
  s2.els.push(shape);
  d.slides.push(s2);
  return d;
}
async function boot() {
  initTheme(); fillIcons(); buildSelects(); wire();
  const d = await getDraft(APP);
  let restored = false;
  if (d && typeof d.deck === 'string') {
    try {
      loadDeck({ d: JSON.parse(d.deck), m: new Map(d.media || []), name: d.name, handle: d.handle || null, saved: d.saved || '', cur: d.cur || 0 });
      restored = true;
      if (d.dirty) {
        S.dirty = true; updateSaveState();
        showBanner(`Your unsaved changes from ${new Date(d.time).toLocaleString()} were kept.`, [{ label: 'Save them now', run: () => save() }]);
      }
    } catch (e) { console.error(e); }
  }
  if (!restored) loadDeck({ d: welcomeDeck(), name: 'Welcome' });
  const opened = takeOpenedFile();
  if (opened && await openFile(opened.file, null, false)) noteOpenedFile(opened.path, showBanner);
}

/* ---------- built-in self-test: open the page with ?selftest=1 ---------- */
async function slidesSelftest() {
  await coreSelftest();
  initTheme(); fillIcons(); buildSelects(); wire();
  const c = document.createElement('canvas'); c.width = 40; c.height = 20; const g = c.getContext('2d'); g.fillStyle = '#c00'; g.fillRect(0, 0, 40, 20);
  const png = c.toDataURL('image/png');
  // A deck with one of everything
  const d = newDeck('plain'), m = new Map();
  const imgId = 'mtest'; m.set(imgId, { data: png, mime: 'image/png' });
  d.slides[0].els[0].text.paras[0].runs = [{ t: 'Quarterly review' }];
  d.slides[0].els[1].text.paras[0].runs = [{ t: 'Plain ' }, { t: 'bold', b: true }, { t: ' italic', i: true, c: 'FF0000', sz: 30, f: 'Georgia' }, { t: ' under', u: true }, { t: ' gone', s: true }];
  const s2 = makeSlide('content', d);
  s2.els[0].text.paras[0].runs = [{ t: 'Agenda & <plans>' }];
  s2.els[1].text.paras = [{ bu: '•', runs: [{ t: 'First' }] }, { bu: '•', lvl: 1, runs: [{ t: 'Nested' }] }, { bu: 'num', runs: [{ t: 'Numbered' }] }, { al: 'r', runs: [{ t: 'Right' }, { t: '\n' }, { t: 'after break' }] }];
  s2.notes = 'Say hello\nsecond line';
  s2.els.push({ id: 'shp', type: 'shape', shape: 'ellipse', x: 600, y: 300, w: 200, h: 120, rot: 30, flipH: true, fill: '2563EB', line: { c: '000000', w: 2, dash: 'dash' }, text: { anchor: 'ctr', paras: [{ al: 'ctr', runs: [{ t: 'Inside' }] }] } });
  s2.els.push({ id: 'img', type: 'image', x: 40, y: 400, w: 80, h: 40, rot: 0, img: imgId, crop: { l: 0.1, t: 0, r: 0.1, b: 0 }, alt: 'red box' });
  s2.els.push({ id: 'ln', type: 'line', x: 100, y: 100, w: 300, h: 50, rot: 0, flipV: true, line: { c: '00AA00', w: 3 }, arrow: 'end' });
  s2.els.push({ id: 'tb', type: 'table', x: 300, y: 380, w: 400, h: 80, rot: 0, text: { sz: 14, paras: [] }, table: { cols: [100, 150, 150], border: '808080', rows: [
    { h: 40, cells: [{ paras: [{ runs: [{ t: 'H1', b: true }] }], fill: '1F2937' }, { paras: [{ runs: [{ t: 'Wide' }] }], cs: 2 }, { paras: [{ runs: [] }], hm: true }] },
    { h: 40, cells: [{ paras: [{ runs: [{ t: 'a' }] }] }, { paras: [{ runs: [{ t: 'b' }] }], fill: 'FFFF00' }, { paras: [{ runs: [{ t: 'c' }] }] }] }] } });
  d.slides.push(s2);
  const s3 = makeSlide('blank', d); s3.hidden = true; s3.bg = '112233'; d.slides.push(s3);
  const s4 = makeSlide('titleOnly', d); s4.bgImg = imgId; d.slides.push(s4);
  const blob = await exportPptx(d, m, 'Test deck');
  const files = await unzip(blob);
  let wellFormed = true, bad = '';
  for (const n of files.keys()) if (/\.(xml|rels)$/.test(n)) { try { parseXml(zipText(files, n)); } catch { wellFormed = false; bad = n; } }
  ok('pptx: every XML part is well-formed', wellFormed, bad);
  ok('pptx: has the required parts', ['[Content_Types].xml', '_rels/.rels', 'ppt/presentation.xml', 'ppt/slides/slide1.xml', 'ppt/slides/slide4.xml', 'ppt/slideMasters/slideMaster1.xml', 'ppt/slideLayouts/slideLayout1.xml', 'ppt/theme/theme1.xml', 'ppt/notesSlides/notesSlide2.xml', 'ppt/notesMasters/notesMaster1.xml', 'ppt/media/image1.png'].every(n => files.has(n)), [...files.keys()].join(' '));
  const ct = zipText(files, '[Content_Types].xml'), sl2 = zipText(files, 'ppt/slides/slide2.xml'), sl1 = zipText(files, 'ppt/slides/slide1.xml');
  ok('pptx: content types list every part', /Extension="png"/.test(ct) && ['slide1', 'slide4', 'notesSlide2', 'slideMaster1', 'theme1'].every(n => ct.includes(n + '.xml')));
  ok('pptx: one picture file for two uses', [...files.keys()].filter(n => n.startsWith('ppt/media/')).length === 1);
  ok('pptx: title placeholder and text runs', /<p:ph type="title"\/>/.test(sl1) && /<a:t>Quarterly review<\/a:t>/.test(sl1) && /b="1"/.test(sl1) && /i="1"/.test(sl1) && /u="sng"/.test(sl1) && /strike="sngStrike"/.test(sl1) && /sz="3000"/.test(sl1) && /typeface="Georgia"/.test(sl1));
  ok('pptx: text is escaped', sl2.includes('Agenda &amp; &lt;plans&gt;'));
  ok('pptx: bullets, numbering, levels, alignment, line break', /<a:buChar char="•"\/>/.test(sl2) && /<a:buAutoNum type="arabicPeriod"\/>/.test(sl2) && /lvl="1"/.test(sl2) && /algn="r"/.test(sl2) && /<a:br>/.test(sl2));
  ok('pptx: shape with rotation, flip, fill, dashed outline', /prst="ellipse"/.test(sl2) && /rot="1800000"/.test(sl2) && /flipH="1"/.test(sl2) && /<a:prstDash val="dash"\/>/.test(sl2));
  ok('pptx: picture with crop and alt text', /<p:pic>/.test(sl2) && /<a:srcRect l="10000" t="0" r="10000" b="0"\/>/.test(sl2) && /descr="red box"/.test(sl2));
  ok('pptx: line with arrow', /<p:cxnSp>/.test(sl2) && /<a:tailEnd type="triangle"\/>/.test(sl2) && /flipV="1"/.test(sl2));
  ok('pptx: table with merged cells and fills', /<a:tbl>/.test(sl2) && /gridSpan="2"/.test(sl2) && /hMerge="1"/.test(sl2) && /<a:gridCol w="1270000"\/>/.test(sl2));
  ok('pptx: hidden slide, background color and picture', /show="0"/.test(zipText(files, 'ppt/slides/slide3.xml')) && /val="112233"/.test(zipText(files, 'ppt/slides/slide3.xml')) && /<a:blipFill dpi="0"/.test(zipText(files, 'ppt/slides/slide4.xml')));
  ok('pptx: slide size 16:9', /<p:sldSz cx="12192000" cy="6858000"\/>/.test(zipText(files, 'ppt/presentation.xml')));
  ok('pptx: notes text', /Say hello/.test(zipText(files, 'ppt/notesSlides/notesSlide2.xml')) && /notesSlide/.test(zipText(files, 'ppt/slides/_rels/slide2.xml.rels')));
  ok('pptx: marks itself as made by Local Slides', /<Application>Local Slides<\/Application>/.test(zipText(files, 'docProps/app.xml')));

  const back = await importPptx(blob);
  const bd = back.deck;
  ok('read back: slide count, size, own file, nothing lost', bd.slides.length === 4 && bd.w === 960 && bd.h === 540 && back.ownFile && back.notes.length === 0, JSON.stringify(back.notes));
  const b1 = bd.slides[0], b2 = bd.slides[1];
  const runs1 = b1.els[1].text.paras[0].runs;
  ok('read back: title role and text', b1.els[0].role === 'title' && b1.els[0].text.paras[0].runs[0].t === 'Quarterly review');
  ok('read back: run styles', runs1.length === 5 && runs1[1].b && runs1[2].i && runs1[2].c === 'FF0000' && runs1[2].sz === 30 && runs1[2].f === 'Georgia' && runs1[3].u && runs1[4].s, JSON.stringify(runs1));
  ok('read back: subtitle size and centered', runs1[0].sz === 24 && b1.els[1].text.paras[0].al === 'ctr');
  const bp = b2.els[1].text.paras;
  ok('read back: bullets, levels, numbering, alignment, break', bp[0].bu === '•' && bp[1].lvl === 1 && bp[2].bu === 'num' && bp[3].al === 'r' && bp[3].runs.some(r => r.t === '\n') && !bp[3].bu, JSON.stringify(bp));
  ok('read back: escaped text', b2.els[0].text.paras[0].runs[0].t === 'Agenda & <plans>');
  const shp = b2.els.find(e => e.type === 'shape');
  ok('read back: shape', shp && shp.shape === 'ellipse' && Math.abs(shp.rot - 30) < 0.01 && shp.flipH && shp.fill === '2563EB' && shp.line.c === '000000' && shp.line.w === 2 && shp.line.dash === 'dash' && shp.text.anchor === 'ctr' && shp.x === 600 && shp.w === 200, JSON.stringify(shp));
  const im = b2.els.find(e => e.type === 'image');
  ok('read back: picture', im && back.media.get(im.img).data === png && Math.abs(im.crop.l - 0.1) < 1e-6 && im.alt === 'red box' && im.w === 80, im && JSON.stringify(im));
  const ln = b2.els.find(e => e.type === 'line');
  ok('read back: line', ln && ln.arrow === 'end' && ln.flipV && ln.line.c === '00AA00' && ln.line.w === 3 && ln.w === 300, ln && JSON.stringify(ln));
  const tb = b2.els.find(e => e.type === 'table');
  ok('read back: table', tb && tb.table.cols.length === 3 && tb.table.rows[0].cells[1].cs === 2 && tb.table.rows[0].cells[2].hm && tb.table.rows[1].cells[1].fill === 'FFFF00' && tb.table.rows[0].cells[0].fill === '1F2937' && tb.table.rows[0].cells[0].paras[0].runs[0].b && tb.table.rows[0].cells[0].paras[0].runs[0].c === 'FFFFFF', tb && JSON.stringify(tb.table.rows[0]));
  ok('read back: notes, hidden, backgrounds', b2.notes === 'Say hello\nsecond line' && bd.slides[2].hidden && bd.slides[2].bg === '112233' && back.media.get(bd.slides[3].bgImg).data === png);
  ok('read back: theme', bd.theme.bg === 'FFFFFF' && bd.theme.accent === '2563EB' && bd.theme.body === 'Calibri');

  // A file made elsewhere: theme colors, inherited placeholders, groups, a chart
  const foreign = await makeForeignPptx();
  const fr = await importPptx(foreign);
  const f1 = fr.deck.slides[0], fTitle = f1.els.find(e => e.role === 'title'), fBody = f1.els.find(e => e.role === 'body');
  ok('foreign: 4:3 size', fr.deck.w === 720 && fr.deck.h === 540);
  ok('foreign: placeholder takes its place from the layout', fTitle && fTitle.x === 36 && fTitle.y === 21.63 && fTitle.w === 648, fTitle && JSON.stringify([fTitle.x, fTitle.y, fTitle.w]));
  ok('foreign: title size and color from the master', fTitle && fTitle.text.paras[0].runs[0].sz === 44 && fTitle.text.paras[0].runs[0].c === '112233', fTitle && JSON.stringify(fTitle.text.paras[0].runs[0]));
  ok('foreign: body bullets, levels and shrink-to-fit sizes', fBody && fBody.text.paras[0].bu === '•' && fBody.text.paras[0].runs[0].sz === 16 && fBody.text.paras[1].lvl === 1 && fBody.text.paras[1].runs[0].sz === 14, fBody && JSON.stringify(fBody.text.paras));
  const deco = f1.els[0];
  ok('foreign: master decoration with a darker theme color comes first', deco && deco.type === 'shape' && deco.fill === hslToHex(...(([hh, s, l]) => [hh, s, l * 0.75])(hexToHsl('4472C4'))), deco && JSON.stringify(deco));
  const grp = f1.els.find(e => e.type === 'shape' && e.text && e.text.paras[0].runs[0] && e.text.paras[0].runs[0].t === 'In group');
  ok('foreign: shapes inside a group land in the right place', grp && grp.x === 200 && grp.y === 250 && grp.w === 100 && grp.h === 50, grp && JSON.stringify([grp.x, grp.y, grp.w, grp.h]));
  ok('foreign: charts are reported as left out', fr.notes.includes('charts') && !fr.ownFile);
  const f2 = fr.deck.slides[1];
  ok('foreign: no master shapes when hidden; background from theme color', !f2.els.some(e => e.type === 'shape' && e.fill && e.y === 0) && f2.bg === '4472C4' && f2.notes === 'Foreign notes', JSON.stringify(f2));

  // ---- the editor ----
  loadDeck({ d: newDeck('plain'), name: 'Selftest' });
  await sleep(30);
  ok('new deck: one title slide with two placeholders', deck.slides.length === 1 && curSlide().els.length === 2 && curSlide().els[0].role === 'title');
  ok('empty placeholders show a hint in the editor only', $$('#stage .hint').length === 2 && $$('#rail .hint').length === 0);
  addSlide();
  ok('new slide after the current one, title and content', deck.slides.length === 2 && S.cur === 1 && curSlide().layout === 'content' && curSlide().els[1].text.paras[0].bu === '•');
  undo();
  ok('undo removes the slide', deck.slides.length === 1 && S.cur === 0);
  redo();
  ok('redo adds it back', deck.slides.length === 2 && S.cur === 1);
  // typing into a placeholder
  const title = curSlide().els[0];
  S.sel = [title.id]; drawOverlay();
  $('#kbd').value = ' H'; $('#kbd').dispatchEvent(new Event('input'));
  ok('typing with a box selected starts editing it', S.editing && S.editing.id === title.id);
  document.execCommand('insertText', false, 'ello world');
  commitEdit();
  ok('typed text is kept', elById(title.id).text.paras[0].runs.map(r => r.t).join('') === 'Hello world', JSON.stringify(elById(title.id).text.paras));
  ok('typed text has no needless formatting', Object.keys(elById(title.id).text.paras[0].runs[0]).join() === 't', JSON.stringify(elById(title.id).text.paras[0].runs[0]));
  // formatting part of the text while editing
  startEdit(title.id);
  const tx = $(`#stage .el[data-id="${title.id}"] .tx`);
  const tn = tx.querySelector('span').firstChild, rg = document.createRange(); rg.setStart(tn, 0); rg.setEnd(tn, 5);
  getSelection().removeAllRanges(); getSelection().addRange(rg); S.editRange = rg.cloneRange();
  styleCmd('b');
  editFontSize(50);
  commitEdit();
  const tr = elById(title.id).text.paras[0].runs;
  ok('bold and size on part of the text', tr.length >= 2 && tr[0].t === 'Hello' && tr[0].b && !tr[tr.length - 1].b && tr.some(r => r.sz === 50), JSON.stringify(tr));
  // whole-box formatting
  S.sel = [title.id];
  styleCmd('i'); setColor('00FF00'); setAlign('ctr');
  const tr2 = elById(title.id).text.paras[0];
  ok('formatting a selected box changes all its text', tr2.runs.every(r => r.i && r.c === '00FF00') && tr2.al === 'ctr');
  setSize(32);
  ok('size for the whole box', elById(title.id).text.sz === 32 && elById(title.id).text.paras[0].runs.every(r => !r.sz));
  toggleList('num');
  ok('numbering on and off', elById(title.id).text.paras[0].bu === 'num');
  toggleList('num');
  ok('numbering off', !elById(title.id).text.paras[0].bu);
  // a messy text area becomes clean paragraphs
  const body = curSlide().els[1];
  startEdit(body.id);
  const btx = $(`#stage .el[data-id="${body.id}"] .tx`);
  btx.innerHTML = 'loose <b>bold</b><div class="p" data-lvl="2" data-bu="•">deep</div><div>plain div</div><p style="text-align:right">para</p>';
  normalizeTx(btx);
  commitEdit();
  const bps = elById(body.id).text.paras;
  ok('messy text is read as paragraphs', bps.length === 4 && bps[0].runs[1].t === 'bold' && bps[0].runs[1].b && bps[1].lvl === 2 && bps[1].bu === '•' && bps[2].runs[0].t === 'plain div' && bps[3].al === 'r', JSON.stringify(bps));
  // numbering counters in the view
  change(() => { elById(body.id).text.paras = [{ bu: 'num', runs: [{ t: 'a' }] }, { bu: 'num', runs: [{ t: 'b' }] }, { bu: 'num', lvl: 1, runs: [{ t: 'b1' }] }, { bu: 'num', runs: [{ t: 'c' }] }]; });
  const nums = $$(`#stage .el[data-id="${body.id}"] .p`).map(p => getComputedStyle(p).counterIncrement + '/' + getComputedStyle(p, '::before').content);
  ok('numbered lists count per level', /n0 1\/.*counter\(n0\)/.test(nums[0]) && /n1 1\/.*counter\(n1\)/.test(nums[2]) && /n0 1/.test(nums[3]), nums.join('|'));
  // inserting things
  const tbx = insertTextBox();
  ok('a new text box starts in edit mode', S.editing && S.editing.id === tbx.id);
  commitEdit();
  ok('an empty new text box goes away', !elById(tbx.id));
  const sh = insertShape('star5');
  ok('shape: theme color and its outline drawn', sh.fill === deck.theme.accent && $(`#stage .el[data-id="${sh.id}"] path`) && $(`#stage .el[data-id="${sh.id}"] path`).getAttribute('d').length > 20);
  const lnEl = insertLine('both');
  ok('line with two arrows', lnEl.arrow === 'both' && $$(`#stage .el[data-id="${lnEl.id}"] polygon`).length === 2);
  const tab = insertTable(3, 4);
  ok('table 3 × 4 with a header row', tab.table.rows.length === 3 && tab.table.cols.length === 4 && tab.table.rows[0].cells[0].fill === deck.theme.accent && $$(`#stage .el[data-id="${tab.id}"] td`).length === 12);
  S.sel = [tab.id]; tableOp('rowBelow'); tableOp('colRight');
  ok('table: add a row and a column', elById(tab.id).table.rows.length === 4 && elById(tab.id).table.cols.length === 5 && Math.abs(elById(tab.id).table.cols.reduce((a, b) => a + b) - elById(tab.id).w) < 0.1);
  tableOp('delCol');
  ok('table: delete a column', elById(tab.id).table.cols.length === 4 && elById(tab.id).table.rows.every(r => r.cells.length === 4));
  startEdit(tab.id);
  const cellTx = $$(`#stage .el[data-id="${tab.id}"] td .tx`)[5];
  cellTx.focus(); const cr = document.createRange(); cr.selectNodeContents(cellTx.querySelector('.p')); cr.collapse(true); getSelection().removeAllRanges(); getSelection().addRange(cr);
  document.execCommand('insertText', false, 'cell!');
  commitEdit();
  ok('table: typing in a cell', elById(tab.id).table.rows[1].cells[1].paras[0].runs[0].t === 'cell!', JSON.stringify(elById(tab.id).table.rows[1].cells[1]));
  // pictures
  const picEl = await pictureEl(png);
  change(() => { curSlide().els.push(picEl); S.sel = [picEl.id]; });
  ok('picture: kept once, keeps its shape', media.get(picEl.img).data === png && Math.abs(picEl.w / picEl.h - 2) < 0.01 && $(`#stage .el[data-id="${picEl.id}"] img`));
  // arranging
  const n0 = curSlide().els.length;
  S.sel = [sh.id];
  const xb = sh.x;
  nudge(10, 0);
  ok('nudge moves by points', elById(sh.id).x === round2(xb + 10));
  const x0 = elById(sh.id).x;
  document.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowRight', shiftKey: true, bubbles: true }));
  ok('Shift+arrow moves 10 points', elById(sh.id).x === round2(x0 + 10));
  duplicateSel();
  ok('duplicate', curSlide().els.length === n0 + 1 && S.sel[0] !== sh.id);
  const dup = S.sel[0];
  S.sel = [dup]; order('back');
  ok('send to back', curSlide().els[0].id === dup);
  order('front');
  ok('bring to front', curSlide().els[curSlide().els.length - 1].id === dup);
  deleteSel();
  ok('delete', !elById(dup) && curSlide().els.length === n0);
  S.sel = [sh.id]; alignSel('l');
  ok('align left on the slide', elById(sh.id).x === 0);
  rotateSel(90); flipSel('h');
  ok('rotate and flip', elById(sh.id).rot === 90 && elById(sh.id).flipH);
  // copy and paste
  S.sel = [sh.id]; copySel(null); pasteEls();
  ok('copy and paste a shape', curSlide().els.length === n0 + 1 && elById(S.sel[0]).shape === 'star5' && elById(S.sel[0]).x === round2(elById(sh.id).x + 16));
  // geometry helpers
  const sn = snapMove({ x: 103, y: 50, w: 100, h: 40 }, snapCands([{ x: 100, y: 300, w: 50, h: 50 }]), 6);
  ok('snapping to a nearby edge', sn.dx === -3 && sn.dy === 0 && sn.guides.length === 1 && sn.guides[0].v === 100);
  const rb = resizeBox({ x: 100, y: 100, w: 200, h: 100 }, 0, 1, 1, 50, 20, false);
  ok('resize from a corner', rb.x === 100 && rb.y === 100 && rb.w === 250 && rb.h === 120);
  const rr = resizeBox({ x: 100, y: 100, w: 200, h: 100 }, 90, 1, 0, 0, 40, false);
  ok('resize a turned box keeps the far side in place', rr.w === 240 && rr.h === 100 && rr.x === 80 && rr.y === 120, JSON.stringify(rr));
  const rk = resizeBox({ x: 0, y: 0, w: 200, h: 100 }, 0, 1, 1, 100, 0, true);
  ok('resize keeping proportions', rk.w === 300 && rk.h === 150);
  const le = { x: 0, y: 0, w: 0, h: 0 }; setLineEnds(le, 50, 80, 10, 20);
  ok('line ends', le.x === 10 && le.y === 20 && le.w === 40 && le.h === 60 && le.flipH && le.flipV && lineEnds(le).x1 === 50 && lineEnds(le).y2 === 20);
  // slides: layout, order, hiding, theme, notes
  goTo(1);
  setLayout('two');
  ok('changing the layout keeps the title text', curSlide().els[0].role === 'title' && curSlide().els[0].text.paras[0].runs[0].t === 'Hello' && curSlide().els.filter(e => e.role === 'body').length === 2 && curSlide().els[1].w < 500);
  const id1 = curSlide().id;
  moveSlide(1, 0);
  ok('move a slide', deck.slides[0].id === id1 && S.cur === 0);
  duplicateSlide(0);
  ok('duplicate a slide', deck.slides.length === 3 && deck.slides[1].els.length === deck.slides[0].els.length && deck.slides[1].els[0].id !== deck.slides[0].els[0].id);
  toggleHidden(1);
  ok('hide a slide', deck.slides[1].hidden && $$('#rail .thumbRow')[1].classList.contains('hid'));
  applyTheme('midnight');
  ok('theme changes the look', deck.theme.key === 'midnight' && getComputedStyle($('#stage .slide')).backgroundColor === 'rgb(15, 23, 42)');
  const nt = $('#notes'); nt.value = 'My note'; nt.dispatchEvent(new Event('input'));
  ok('speaker notes', curSlide().notes === 'My note' && S.dirty);
  // slide show skips hidden slides
  goTo(0);
  present(false);
  ok('show starts on the first slide', SHOW && SHOW.order.join() === '0,2' && $('#show .slide'));
  const key = k => $('#show').dispatchEvent(new KeyboardEvent('keydown', { key: k, bubbles: true }));
  key('ArrowRight');
  ok('show skips the hidden slide', SHOW.pos === 1 && SHOW.order[SHOW.pos] === 2);
  key('b');
  ok('black screen', SHOW.black && $('#show .black'));
  key('ArrowRight');
  ok('end of show screen', SHOW.end);
  key('Escape');
  ok('leaving the show goes to the last slide shown', !SHOW && !$('#show') && S.cur === 2);
  // printing
  const pages = buildPrint();
  ok('print: one page per shown slide, page size from the deck', pages === 2 && /size: 960pt 540pt/.test($('#pageRule').textContent));
  $('#printArea').replaceChildren();
  // outline text
  ok('outline text', /Slide 1: Hello/.test(deckText()) && /Notes: My note/.test(deckText()) && /\(hidden\)/.test(deckText()));
  // slide size
  setSlideSize(720, 540);
  ok('4:3 slide size scales the content', deck.w === 720 && deck.slides[0].els[0].w < 700);
  undo();
  ok('undo slide size', deck.w === 960);
  // drafts
  await saveDraft();
  const dr = await getDraft(APP);
  ok('drafts keep the deck and its pictures', dr && JSON.parse(dr.deck).slides.length === deck.slides.length && dr.media.some(([id, v]) => v.data === png));
  await clearDraft(APP);
  // the saved file opens again the same
  const blob2 = await exportPptx(deck, media, 'again');
  const again = await importPptx(blob2);
  ok('save and reopen keeps slides, text and pictures', again.deck.slides.length === deck.slides.length && again.deck.slides[0].els[0].text.paras[0].runs[0].t === 'Hello' && again.notes.length === 0 && [...again.media.values()].some(v => v.data === png));
  // refusing other files
  let msg = '';
  try { await readDeckFile(new File([new Uint8Array([0xD0, 0xCF, 0x11, 0xE0, 0, 0])], 'old.ppt')); } catch (e) { msg = e.message; }
  ok('old .ppt files are refused with a clear message', /\.ppt\)/.test(msg), msg);
  msg = '';
  try { await readDeckFile(new File([await makeZip([{ name: 'word/document.xml', data: '<x/>' }])], 'doc.pptx')); } catch (e) { msg = e.message; }
  ok('a Word file is pointed to Local Docs', /Local Docs/.test(msg), msg);
  S.dirty = false;
}
// A small presentation written the way PowerPoint writes one, to test reading.
async function makeForeignPptx() {
  const NS = P_NS, HEAD = XML_HEAD;
  const rels = l => relsXml(l);
  const theme = `${HEAD}<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="T"><a:themeElements><a:clrScheme name="C"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="112233"/></a:dk2><a:lt2><a:srgbClr val="EEEEEE"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme><a:fontScheme name="F"><a:majorFont><a:latin typeface="Calibri Light"/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/></a:minorFont></a:fontScheme><a:fmtScheme name="F"><a:fillStyleLst/><a:lnStyleLst/><a:effectStyleLst/><a:bgFillStyleLst/></a:fmtScheme></a:themeElements></a:theme>`;
  const ph = (type, idx, xfrm, body) => `<p:sp><p:nvSpPr><p:cNvPr id="${idx + 2}" name="${type}"/><p:cNvSpPr/><p:nvPr><p:ph type="${type}"${idx ? ` idx="${idx}"` : ''}/></p:nvPr></p:nvSpPr><p:spPr>${xfrm}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${body || '<a:p><a:endParaRPr lang="en-US"/></a:p>'}</p:txBody></p:sp>`;
  const xf = (x, y, w, hh) => `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${hh}"/></a:xfrm>`;
  const master = `${HEAD}<p:sldMaster ${NS}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>` +
    `<p:sp><p:nvSpPr><p:cNvPr id="9" name="Band"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr><p:spPr>${xf(0, 0, 9144000, 254000)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="accent1"><a:lumMod val="75000"/></a:schemeClr></a:solidFill></p:spPr></p:sp>` +
    ph('title', 0, xf(457200, 274638, 8229600, 1143000)) + ph('body', 1, xf(457200, 1600200, 8229600, 4525963)) +
    `</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>` +
    `<p:txStyles><p:titleStyle><a:lvl1pPr algn="l"><a:defRPr sz="4400"><a:solidFill><a:schemeClr val="tx2"/></a:solidFill><a:latin typeface="+mj-lt"/></a:defRPr></a:lvl1pPr></p:titleStyle>` +
    `<p:bodyStyle><a:lvl1pPr marL="228600" indent="-228600"><a:buFont typeface="Arial"/><a:buChar char="•"/><a:defRPr sz="3200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr><a:lvl2pPr marL="685800" indent="-228600"><a:buFont typeface="Arial"/><a:buChar char="–"/><a:defRPr sz="2800"/></a:lvl2pPr></p:bodyStyle><p:otherStyle/></p:txStyles></p:sldMaster>`;
  const layout = `${HEAD}<p:sldLayout ${NS} type="obj"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${ph('title', 0, xf(457200, 274701, 8229600, 1143000))}${ph('body', 1, '')}</p:spTree></p:cSld></p:sldLayout>`;
  const slide1 = `${HEAD}<p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>` +
    ph('title', 0, '', '<a:p><a:r><a:rPr lang="en-US"/><a:t>Foreign title</a:t></a:r></a:p>').replace('<p:txBody><a:bodyPr/>', '<p:txBody><a:bodyPr/>') +
    ph('body', 1, '', '<a:p><a:r><a:rPr lang="en-US"/><a:t>Point one</a:t></a:r></a:p><a:p><a:pPr lvl="1"/><a:r><a:rPr lang="en-US"/><a:t>Sub point</a:t></a:r></a:p>').replace('<a:bodyPr/>', '<a:bodyPr><a:normAutofit fontScale="50000" lnSpcReduction="10000"/></a:bodyPr>') +
    `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="20" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="1270000" y="2540000"/><a:ext cx="2540000" cy="1270000"/><a:chOff x="0" y="0"/><a:chExt cx="5080000" cy="2540000"/></a:xfrm></p:grpSpPr>` +
    `<p:sp><p:nvSpPr><p:cNvPr id="21" name="R"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xf(2540000, 1270000, 2540000, 1270000)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1200"/><a:t>In group</a:t></a:r></a:p></p:txBody></p:sp></p:grpSp>` +
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="30" name="Chart"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId9"/></a:graphicData></a:graphic></p:graphicFrame>` +
    '</p:spTree></p:cSld></p:sld>';
  const slide2 = `${HEAD}<p:sld ${NS} showMasterSp="0"><p:cSld><p:bg><p:bgPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${ph('title', 0, '', '<a:p><a:r><a:rPr lang="en-US"/><a:t>Second</a:t></a:r></a:p>')}</p:spTree></p:cSld></p:sld>`;
  const notes2 = `${HEAD}<p:notes ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${ph('body', 1, '', '<a:p><a:r><a:rPr lang="en-US"/><a:t>Foreign notes</a:t></a:r></a:p>')}</p:spTree></p:cSld></p:notes>`;
  const pres = `${HEAD}<p:presentation ${NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rId3"/><p:sldId id="257" r:id="rId2"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000" type="screen4x3"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`;
  return makeZip([
    { name: '[Content_Types].xml', data: `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>` },
    { name: '_rels/.rels', data: rels([['rId1', 'officeDocument', 'ppt/presentation.xml']]) },
    { name: 'ppt/presentation.xml', data: pres },
    { name: 'ppt/_rels/presentation.xml.rels', data: rels([['rId1', 'slideMaster', 'slideMasters/slideMaster1.xml'], ['rId2', 'slide', 'slides/slide2.xml'], ['rId3', 'slide', 'slides/slide1.xml']]) },
    { name: 'ppt/slideMasters/slideMaster1.xml', data: master },
    { name: 'ppt/slideMasters/_rels/slideMaster1.xml.rels', data: rels([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'], ['rId2', 'theme', '../theme/theme1.xml']]) },
    { name: 'ppt/slideLayouts/slideLayout1.xml', data: layout },
    { name: 'ppt/slideLayouts/_rels/slideLayout1.xml.rels', data: rels([['rId1', 'slideMaster', '../slideMasters/slideMaster1.xml']]) },
    { name: 'ppt/theme/theme1.xml', data: theme },
    { name: 'ppt/slides/slide1.xml', data: slide1 },
    { name: 'ppt/slides/_rels/slide1.xml.rels', data: rels([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'], ['rId9', 'chart', '../charts/chart1.xml']]) },
    { name: 'ppt/slides/slide2.xml', data: slide2 },
    { name: 'ppt/slides/_rels/slide2.xml.rels', data: rels([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'], ['rId2', 'notesSlide', '../notesSlides/notesSlide2.xml']]) },
    { name: 'ppt/notesSlides/notesSlide2.xml', data: notes2 },
  ]);
}

if (SELFTEST) runSelftest(async () => { await slidesSelftest(); await autoSaveSelftest(S, 'pptx'); }); else boot();
