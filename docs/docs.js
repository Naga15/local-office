/* Local Docs: a document editor that opens and saves Word (.docx) files, all on this computer. */
const APP = 'docs', NAME = 'Local Docs', VERSION = '1.2.0';
const ed = $('#doc'), mainEl = $('#main');
const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const DOCX_TYPES = [{ description: 'Word document', accept: { [DOCX_MIME]: ['.docx'] } }];
const OPEN_TYPES = [{ description: 'Documents', accept: { [DOCX_MIME]: ['.docx'], 'application/vnd.oasis.opendocument.text': ['.odt'], 'text/html': ['.html', '.htm'], 'text/plain': ['.txt', '.md'] } }];
const FONTS = ['Calibri', 'Arial', 'Cambria', 'Georgia', 'Times New Roman', 'Garamond', 'Verdana', 'Tahoma', 'Trebuchet MS', 'Segoe UI', 'Courier New', 'Consolas', 'Comic Sans MS'];
const SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 28, 32, 36, 48, 60, 72];
const ZOOMS = [0.5, 0.67, 0.75, 0.9, 1, 1.1, 1.25, 1.5, 1.75, 2];
const DEFAULT_SETUP = { size: 'letter', orient: 'portrait', margin: 'normal', pageNumbers: false };

const S = { name: 'Untitled document', handle: null, dirty: false, setup: { ...DEFAULT_SETUP }, zoom: 1, lastRange: null, saved: '', textColor: 'E11D48', hilite: 'FDE047' };

/* ---------- selection helpers ---------- */
function edRange() {
  const s = getSelection();
  if (!s.rangeCount) return null;
  const r = s.getRangeAt(0);
  return ed.contains(r.commonAncestorContainer) ? r : null;
}
function restoreRange() {
  if (edRange() && document.activeElement === ed) return;
  ed.focus({ preventScroll: true });
  if (S.lastRange && ed.contains(S.lastRange.startContainer) && ed.contains(S.lastRange.endContainer)) {
    const s = getSelection(); s.removeAllRanges(); s.addRange(S.lastRange);
  }
}
function nodePath(node) {
  const p = [];
  while (node && node !== ed) { if (!node.parentNode) return null; p.unshift(Array.prototype.indexOf.call(node.parentNode.childNodes, node)); node = node.parentNode; }
  return node === ed ? p : null;
}
function nodeAt(path) { let n = ed; for (const i of path || []) { n = n && n.childNodes[i]; } return n || null; }
const maxOff = n => n.nodeType === 3 ? n.nodeValue.length : n.childNodes.length;
function getSelPath() {
  const r = edRange(); if (!r) return null;
  return { a: nodePath(r.startContainer), ao: r.startOffset, b: nodePath(r.endContainer), bo: r.endOffset };
}
function setSelPath(x) {
  if (!x || !x.a || !x.b) return;
  const a = nodeAt(x.a), b = nodeAt(x.b);
  if (!a || !b) return;
  try { const r = document.createRange(); r.setStart(a, Math.min(x.ao, maxOff(a))); r.setEnd(b, Math.min(x.bo, maxOff(b))); const s = getSelection(); s.removeAllRanges(); s.addRange(r); } catch {}
}
// Runs fn, then puts the selection back on the same text nodes (they survive being moved).
function keepSel(fn) {
  const r = edRange(); let a, ao, b, bo;
  if (r) { a = r.startContainer; ao = r.startOffset; b = r.endContainer; bo = r.endOffset; }
  fn();
  if (a && ed.contains(a) && ed.contains(b)) {
    try { const nr = document.createRange(); nr.setStart(a, Math.min(ao, maxOff(a))); nr.setEnd(b, Math.min(bo, maxOff(b))); const s = getSelection(); s.removeAllRanges(); s.addRange(nr); } catch {}
  }
}
const LEAF = 'p,h1,h2,h3,h4,h5,h6,blockquote,pre,li';
function blockOf(node) {
  for (let n = node && (node.nodeType === 1 ? node : node.parentNode); n && n !== ed; n = n.parentNode) if (n.matches && n.matches(LEAF)) return n;
  return null;
}
function selBlocks() {
  const r = edRange(); if (!r) return [];
  if (r.collapsed) { const b = blockOf(r.startContainer); return b ? [b] : []; }
  const all = Array.from(ed.querySelectorAll(LEAF)).filter(b => r.intersectsNode(b));
  return all.filter(b => !all.some(o => o !== b && b.contains(o) && b.tagName !== 'LI'));
}

/* ---------- keeping the document tidy ---------- */
function normalize() {
  keepSel(() => {
    for (const f of ed.querySelectorAll('font')) {
      const sp = document.createElement('span');
      if (f.getAttribute('color')) sp.style.color = f.getAttribute('color');
      if (f.getAttribute('face')) sp.style.fontFamily = f.getAttribute('face');
      const sz = parseInt(f.getAttribute('size'), 10);
      if (sz >= 1 && sz <= 7) sp.style.fontSize = FONT_TAG_SIZES[sz] + 'pt';
      sp.append(...f.childNodes); f.replaceWith(sp);
    }
    let run = null;
    for (const n of Array.from(ed.childNodes)) {
      const inline = n.nodeType === 3 ? n.nodeValue.trim() !== '' || run : n.nodeType === 1 && !isBlockEl(n) && !n.classList.contains('page-break');
      if (inline) { if (!run) { run = document.createElement('p'); n.before(run); } run.append(n); continue; }
      run = null;
      if (n.nodeType === 3 && !n.nodeValue.trim()) { n.remove(); continue; }
      if (n.nodeType === 1 && n.tagName === 'DIV' && !n.classList.contains('page-break') && !Array.from(n.children).some(isBlockEl)) {
        const p = document.createElement('p'); for (const a of ['style']) if (n.getAttribute(a)) p.setAttribute(a, n.getAttribute(a));
        p.append(...n.childNodes); n.replaceWith(p);
      }
    }
    for (const pb of ed.querySelectorAll('.page-break')) pb.setAttribute('contenteditable', 'false');
    const last = ed.lastElementChild;
    if (!last || last.tagName === 'TABLE' || last.tagName === 'HR' || last.classList.contains('page-break')) ed.append(h('p', {}, h('br')));
    for (const b of ed.querySelectorAll('p,h1,h2,h3,h4,li,td,th,blockquote,pre')) if (!b.firstChild) b.append(h('br'));
  });
}

/* ---------- undo ---------- */
const hist = new History(() => ({ data: ed.innerHTML, sel: getSelPath() }), s => { ed.innerHTML = s.data; ed.focus({ preventScroll: true }); setSelPath(s.sel); afterChange(true); });
function undo() { deselectImage(); if (hist.undo()) toolbarSoon(); }
function redo() { deselectImage(); if (hist.redo()) toolbarSoon(); }

function afterChange(fromHistory) {
  normalize();
  S.dirty = true;
  updateSaveState(); countsSoon(); scheduleDraft(); toolbarSoon();
  if (findOpen()) findSoon();
  if (!fromHistory) positionHandle();
}
// Every change made by a button goes through here, so it can be undone.
let inCommand = false;
function change(fn, kind = '') {
  restoreRange();
  hist.push(kind);
  inCommand = true;   // the browser fires "input" during some commands; tidy up once, after the command
  try { fn(); } finally { inCommand = false; }
  afterChange();
}
const exec = (cmd, val = null) => change(() => document.execCommand(cmd, false, val));

/* ---------- text formatting ---------- */
function setBlockStyle(id) {
  const tag = DOC_STYLES[id] || 'P';
  change(() => keepSel(() => {
    let skipped = false;
    for (const b of selBlocks()) {
      if (b.tagName === 'LI' || b.closest('li')) { skipped = true; continue; }
      if (styleOfBlock(b) === id) continue;
      const nb = makeBlock(tag);
      if (b.getAttribute('style')) nb.setAttribute('style', b.getAttribute('style'));
      nb.append(...b.childNodes); b.replaceWith(nb);
    }
    if (skipped) toast('List items keep their list style. Turn the list off first to make a heading.');
  }));
}
function setFont(name) { change(() => document.execCommand('fontName', false, name)); }
function setSize(pt) {
  change(() => {
    const r = edRange();
    if (r && r.collapsed) {   // nothing selected: new typing uses this size
      const sp = h('span', { style: `font-size:${pt}pt` }, '\u200B');
      r.insertNode(sp);
      const nr = document.createRange(); nr.setStart(sp.firstChild, 1); nr.collapse(true);
      const s = getSelection(); s.removeAllRanges(); s.addRange(nr);
      return;
    }
    document.execCommand('styleWithCSS', false, false);
    document.execCommand('fontSize', false, '7');
    document.execCommand('styleWithCSS', false, true);
    keepSel(() => {
      for (const f of ed.querySelectorAll('font[size="7"]')) {
        const sp = h('span', { style: `font-size:${pt}pt` });
        for (const inner of f.querySelectorAll('[style]')) inner.style.fontSize = '';
        sp.append(...f.childNodes); f.replaceWith(sp);
      }
      for (const s of ed.querySelectorAll('span')) if (/xxx-large/.test(s.style.fontSize)) s.style.fontSize = pt + 'pt';
    });
  });
}
function setColor(hex) {
  if (hex) { S.textColor = hex; $('#colorBar').style.background = '#' + hex; }
  change(() => document.execCommand('foreColor', false, '#' + (hex || '000000')));
}
function setHilite(hex) {
  if (hex) { S.hilite = hex; $('#hiliteBar').style.background = '#' + hex; }
  change(() => { if (!document.execCommand('hiliteColor', false, hex ? '#' + hex : 'transparent')) document.execCommand('backColor', false, hex ? '#' + hex : 'transparent'); });
}
function clearFormatting() { change(() => document.execCommand('removeFormat')); }
function inList() { const r = edRange(); return !!(r && (r.startContainer.nodeType === 1 ? r.startContainer : r.startContainer.parentNode).closest('li')); }
function indent(dir) {
  if (inList()) return exec(dir > 0 ? 'indent' : 'outdent');
  change(() => {
    for (const b of selBlocks()) {
      const cur = cssLenToPx(b.style.marginLeft);
      const next = Math.max(0, cur + dir * 48);
      b.style.marginLeft = next ? next + 'px' : '';
      if (!b.getAttribute('style')) b.removeAttribute('style');
    }
  });
}
function inlineCode() {
  const r = edRange(); if (!r || r.collapsed) return toast('Select some text first.');
  change(() => document.execCommand('insertHTML', false, `<code>${htmlEsc(r.toString())}</code>`));
}

/* ---------- links ---------- */
function currentLink() { const r = edRange() || S.lastRange; if (!r) return null; const n = r.startContainer; return (n.nodeType === 1 ? n : n.parentNode).closest('#doc a'); }
function cleanUrl(u) {
  u = String(u || '').trim();
  if (!u) return '';
  if (/^(https?:|mailto:|tel:|#)/i.test(u)) return u;
  if (/^[^\s/@]+@[^\s/@]+\.[^\s/@]+$/.test(u)) return 'mailto:' + u;
  if (/^[a-z][\w+.-]*:/i.test(u)) return '';   // other schemes (javascript: and the like) are not allowed
  return 'https://' + u;
}
async function linkDialog() {
  restoreRange();
  const a = currentLink(), r = edRange();
  const text = a ? a.textContent : r ? r.toString() : '';
  const body = h('div', {},
    h('div', { class: 'row' }, h('label', { for: 'lnText' }, 'Text'), h('input', { type: 'text', id: 'lnText', value: text, style: 'flex:1' })),
    h('div', { class: 'row' }, h('label', { for: 'lnUrl' }, 'Link'), h('input', { type: 'url', id: 'lnUrl', value: a ? a.getAttribute('href') : '', placeholder: 'example.com or name@example.com', style: 'flex:1' })));
  const saved = S.lastRange;
  const v = await ask({ title: a ? 'Edit link' : 'Add a link', body, buttons: [
    ...(a ? [{ label: 'Remove link', value: 'remove', danger: true }] : []),
    { label: 'Cancel', value: null }, { label: 'Apply', value: 'ok', primary: true }],
    onOpen: d => { const u = $('#lnUrl', d); if (text) u.focus(); } });
  const url = cleanUrl(body.querySelector('#lnUrl').value), t = body.querySelector('#lnText').value;
  S.lastRange = saved;
  if (v === 'remove' && a) return change(() => { keepSel(() => { a.replaceWith(...a.childNodes); }); });
  if (v !== 'ok') return restoreRange();
  if (!url) return toast('That link was not added. Use a web address (https://…) or an email address.');
  change(() => {
    if (a) { a.setAttribute('href', url); if (t && t !== a.textContent) a.textContent = t; return; }
    const rr = edRange();
    if (!rr || rr.collapsed || (t && t !== rr.toString())) document.execCommand('insertHTML', false, `<a href="${htmlEsc(url)}">${htmlEsc(t || url)}</a>`);
    else document.execCommand('createLink', false, url);
  });
}

/* ---------- pictures ---------- */
const contentWidthPx = () => {
  const size = PAGE_SIZES[S.setup.size] || PAGE_SIZES.letter, land = S.setup.orient === 'landscape';
  return Math.round(((land ? size.h : size.w) - 2 * (MARGINS[S.setup.margin] ?? 1)) * 96);
};
async function pictureHtml(dataUrl) {
  const p = await officePicture(dataUrl);
  const w = Math.min(p.w, contentWidthPx());
  return `<img src="${p.url}" width="${w}" data-nw="${p.w}" data-nh="${p.h}" alt="">`;
}
async function insertPictureFiles(files) {
  const htmls = [];
  for (const f of files) {
    if (!/^image\//.test(f.type)) continue;
    try { htmls.push(await pictureHtml(await blobToDataUrl(f))); } catch { toast(`"${f.name}" could not be read as a picture.`); }
  }
  if (htmls.length) change(() => document.execCommand('insertHTML', false, htmls.join('')));
}
async function pickPicture() {
  const r = await pickFile([{ description: 'Pictures', accept: { 'image/*': ['.png', '.jpg', '.jpeg', '.gif', '.webp', '.bmp', '.svg'] } }]);
  if (r) await insertPictureFiles([r.file]);
}
let selImg = null, handleEl = null;
function selectImage(img) {
  deselectImage();
  selImg = img; img.classList.add('img-sel');
  const r = document.createRange(); r.selectNode(img); const s = getSelection(); s.removeAllRanges(); s.addRange(r);
  handleEl = h('div', { id: 'imgHandle', title: 'Drag to resize' });
  mainEl.append(handleEl); positionHandle();
  handleEl.addEventListener('pointerdown', e => {
    e.preventDefault(); handleEl.setPointerCapture(e.pointerId);
    const startX = e.clientX, startW = img.getBoundingClientRect().width / S.zoom, max = contentWidthPx();
    hist.push();
    const move = ev => { img.setAttribute('width', Math.round(clamp(startW + (ev.clientX - startX) / S.zoom, 16, max))); img.style.width = ''; positionHandle(); };
    const up = () => { handleEl.removeEventListener('pointermove', move); handleEl.removeEventListener('pointerup', up); afterChange(); };
    handleEl.addEventListener('pointermove', move); handleEl.addEventListener('pointerup', up);
  });
}
function deselectImage() {
  if (selImg) selImg.classList.remove('img-sel');
  for (const i of ed.querySelectorAll('img.img-sel')) i.classList.remove('img-sel');
  selImg = null; if (handleEl) { handleEl.remove(); handleEl = null; }
}
function positionHandle() {
  if (!selImg || !handleEl) return;
  if (!ed.contains(selImg)) return deselectImage();
  const r = selImg.getBoundingClientRect(), m = mainEl.getBoundingClientRect();
  handleEl.style.left = (r.right - m.left + mainEl.scrollLeft - 7) + 'px';
  handleEl.style.top = (r.bottom - m.top + mainEl.scrollTop - 7) + 'px';
}
function imageMenu(img, at) {
  const setW = f => change(() => { img.setAttribute('width', Math.round(f * contentWidthPx())); img.style.width = ''; });
  const align = a => change(() => { const b = blockOf(img) || img.parentElement; if (b && b !== ed) b.style.textAlign = a; });
  showMenu(null, [
    { head: 'Picture size' },
    { label: 'Small (25% of page width)', run: () => setW(0.25) }, { label: 'Half page width', run: () => setW(0.5) },
    { label: 'Three quarters', run: () => setW(0.75) }, { label: 'Full page width', run: () => setW(1) },
    { label: 'Original size', run: () => change(() => { const nw = +img.dataset.nw || img.naturalWidth; img.setAttribute('width', Math.min(nw, contentWidthPx())); }) },
    'sep',
    { label: 'Align left', icon: 'alignLeft', run: () => align('left') }, { label: 'Center', icon: 'alignCenter', run: () => align('center') }, { label: 'Align right', icon: 'alignRight', run: () => align('right') },
    'sep',
    { label: 'Description for screen readers…', run: async () => {
      const inp = h('input', { type: 'text', value: img.alt || '', style: 'width:100%' });
      if (await ask({ title: 'Picture description', text: 'Describe the picture for people who cannot see it.', body: inp, buttons: [{ label: 'Cancel', value: false }, { label: 'Save', value: true, primary: true }] }))
        change(() => { img.alt = inp.value; });
    } },
    { label: 'Delete picture', icon: 'trash', run: () => { const i = img; deselectImage(); change(() => i.remove()); } },
  ], { at });
}

/* ---------- tables ---------- */
const curCell = () => { const r = edRange() || S.lastRange; if (!r) return null; const n = r.startContainer; return (n.nodeType === 1 ? n : n.parentNode).closest('#doc td, #doc th'); };
function insertTable(rows, cols) {
  const tr = '<tr>' + '<td><p><br></p></td>'.repeat(cols) + '</tr>';
  change(() => document.execCommand('insertHTML', false, `<table><tbody>${tr.repeat(rows)}</tbody></table><p><br></p>`));
}
function tableGridMenu(anchor) {
  closeMenu();
  const m = h('div', { class: 'menu', style: 'min-width:0' }), label = h('div', { class: 'mh', style: 'text-transform:none' }, 'Insert a table');
  const grid = h('div', { class: 'tgrid' }), cells = [];
  for (let r = 0; r < 8; r++) for (let c = 0; c < 8; c++) {
    const s = h('span', { 'data-r': r + 1, 'data-c': c + 1 }); cells.push(s); grid.append(s);
  }
  grid.addEventListener('mouseover', e => {
    const t = e.target.closest('span'); if (!t) return;
    const R = +t.dataset.r, C = +t.dataset.c;
    for (const s of cells) s.classList.toggle('on', +s.dataset.r <= R && +s.dataset.c <= C);
    label.textContent = `${R} × ${C} table`;
  });
  grid.addEventListener('click', e => { const t = e.target.closest('span'); if (!t) return; closeMenu(); insertTable(+t.dataset.r, +t.dataset.c); });
  m.append(label, grid);
  if (curCell()) {
    m.append(h('hr'));
    for (const it of tableOps()) {
      if (it === 'sep') { m.append(h('hr')); continue; }
      const b = h('button', { type: 'button', html: (it.icon ? icon(it.icon) : '') + '<span></span>' }); b.querySelector('span').textContent = it.label;
      b.addEventListener('click', () => { closeMenu(); it.run(); }); m.append(b);
    }
  }
  document.body.append(m);
  const r = anchor.getBoundingClientRect();
  m.style.left = Math.min(r.left, innerWidth - m.offsetWidth - 6) + 'px'; m.style.top = Math.min(r.bottom + 4, innerHeight - m.offsetHeight - 6) + 'px';
  openMenuEl = m;
}
function colIndex(cell) { let i = 0; for (const c of cell.parentElement.cells) { if (c === cell) return i; i += c.colSpan || 1; } return i; }
function cellAtCol(row, col) { let i = 0; for (const c of row.cells) { const span = c.colSpan || 1; if (col < i + span) return { cell: c, start: i }; i += span; } return null; }
const newCell = tag => h(tag || 'td', {}, h('p', {}, h('br')));
function tableOps() {
  const cell = curCell(); if (!cell) return [];
  const row = cell.parentElement, table = cell.closest('table');
  const addRow = below => change(() => {
    const tr = h('tr'); let n = 0; for (const c of row.cells) n += c.colSpan || 1;
    for (let i = 0; i < n; i++) tr.append(newCell());
    (below ? row.after(tr) : row.before(tr));
    if (!below && row.parentElement.tagName === 'THEAD') { const tb = table.tBodies[0] || table.createTBody(); tb.prepend(tr); }
  });
  const addCol = right => change(() => {
    const col = colIndex(cell) + (right ? (cell.colSpan || 1) : 0);
    for (const tr of table.rows) {
      const hit = cellAtCol(tr, col), tag = tr.parentElement.tagName === 'THEAD' ? 'th' : 'td';
      if (!hit) tr.append(newCell(tag)); else if (hit.start === col) hit.cell.before(newCell(tag)); else hit.cell.colSpan = (hit.cell.colSpan || 1) + 1;
    }
    for (const c of table.querySelectorAll('td,th')) c.style.width = '';
  });
  const delRow = () => change(() => { if (table.rows.length <= 1) table.remove(); else row.remove(); });
  const delCol = () => change(() => {
    const col = colIndex(cell);
    for (const tr of Array.from(table.rows)) { const hit = cellAtCol(tr, col); if (!hit) continue; if ((hit.cell.colSpan || 1) > 1) hit.cell.colSpan--; else hit.cell.remove(); }
    for (const tr of Array.from(table.rows)) if (!tr.cells.length) tr.remove();
    if (!table.rows.length) table.remove();
  });
  const header = () => change(() => {
    const first = table.rows[0]; if (!first) return;
    const isHead = first.parentElement.tagName === 'THEAD';
    for (const c of Array.from(first.cells)) { const n = h(isHead ? 'td' : 'th'); for (const a of ['colspan', 'rowspan', 'style']) if (c.getAttribute(a)) n.setAttribute(a, c.getAttribute(a)); n.append(...c.childNodes); c.replaceWith(n); }
    if (isHead) { const tb = table.tBodies[0] || table.createTBody(); tb.prepend(first); if (table.tHead && !table.tHead.rows.length) table.tHead.remove(); }
    else { const th = table.tHead || table.createTHead(); th.append(first); }
  });
  return [
    { label: 'Insert row above', icon: 'up', run: () => addRow(false) }, { label: 'Insert row below', icon: 'down', run: () => addRow(true) },
    { label: 'Insert column left', run: () => addCol(false) }, { label: 'Insert column right', run: () => addCol(true) },
    'sep',
    { label: 'Delete row', run: delRow }, { label: 'Delete column', run: delCol },
    { label: 'Delete table', icon: 'trash', run: () => change(() => table.remove()) },
    'sep',
    { label: (table.tHead && table.tHead.rows.length ? 'Turn off header row' : 'Make the first row a header'), run: header },
    { label: 'Cell color…', icon: 'fill', run: () => colorMenu($('#bTable'), hex => change(() => { cell.style.backgroundColor = hex ? '#' + hex : ''; })) },
  ];
}
function moveCell(dir) {
  const cell = curCell(); if (!cell) return false;
  const all = Array.from(cell.closest('table').querySelectorAll('td,th')).filter(c => c.closest('table') === cell.closest('table'));
  let i = all.indexOf(cell) + dir;
  if (i >= all.length) { const row = cell.parentElement; change(() => { const tr = h('tr'); let n = 0; for (const c of row.cells) n += c.colSpan || 1; for (let k = 0; k < n; k++) tr.append(newCell()); row.after(tr); }); i = all.length; }
  const target = Array.from(cell.closest('table').querySelectorAll('td,th'))[Math.max(0, i)];
  if (target) { const r = document.createRange(); r.selectNodeContents(target); const s = getSelection(); s.removeAllRanges(); s.addRange(r); }
  return true;
}

/* ---------- pasting: only plain formatting comes in, never scripts or outside pictures ---------- */
const ALLOWED_CSS = ['font-weight', 'font-style', 'text-decoration', 'text-decoration-line', 'color', 'background-color', 'font-size', 'font-family', 'text-align', 'vertical-align', 'margin-left', 'width'];
const DROP_TAGS = new Set(['SCRIPT', 'STYLE', 'META', 'LINK', 'TITLE', 'IFRAME', 'OBJECT', 'EMBED', 'SVG', 'CANVAS', 'INPUT', 'BUTTON', 'SELECT', 'TEXTAREA', 'NOSCRIPT', 'TEMPLATE', 'VIDEO', 'AUDIO', 'HEAD', 'FORM', 'MATH']);
const KEEP_TAGS = new Set(['B', 'STRONG', 'I', 'EM', 'U', 'S', 'STRIKE', 'SUB', 'SUP', 'A', 'BR', 'P', 'H1', 'H2', 'H3', 'H4', 'UL', 'OL', 'LI', 'TABLE', 'THEAD', 'TBODY', 'TR', 'TD', 'TH', 'IMG', 'BLOCKQUOTE', 'PRE', 'CODE', 'SPAN', 'HR']);
const RENAME = { H5: 'H4', H6: 'H4', DEL: 'S', INS: 'U', STRIKE: 'S', TFOOT: 'TBODY', FONT: 'SPAN', FIGCAPTION: 'P', CAPTION: 'P', DT: 'P', DD: 'P', ADDRESS: 'P', CENTER: 'P', MARK: 'SPAN', KBD: 'CODE', TT: 'CODE', SAMP: 'CODE', CITE: 'I', VAR: 'I', DFN: 'I' };
function cleanHtml(srcRoot, { keepWhitespace = false } = {}) {
  const out = document.createDocumentFragment();
  const walk = (node, parent, inPre) => {
    for (const n of Array.from(node.childNodes)) {
      if (n.nodeType === 3) {
        let t = n.nodeValue;
        if (!inPre && !keepWhitespace) {
          t = t.replace(/[\t\n\r ]+/g, ' ');
          if (!t.trim() && (isBlockEl(n.previousSibling) || isBlockEl(n.nextSibling) || /^(UL|OL|TABLE|TBODY|THEAD|TR|BODY|DIV|BLOCKQUOTE)$/.test(node.tagName || ''))) continue;
        }
        parent.append(document.createTextNode(t));
        continue;
      }
      if (n.nodeType !== 1) continue;
      let tag = n.tagName.toUpperCase();
      if (DROP_TAGS.has(tag)) continue;
      if (n.getAttribute('style') && /display\s*:\s*none|mso-hide\s*:\s*all/i.test(n.getAttribute('style'))) continue;
      if (tag === 'FONT') {
        const sp = h('span');
        if (n.getAttribute('color')) sp.style.color = n.getAttribute('color');
        if (n.getAttribute('face')) sp.style.fontFamily = n.getAttribute('face');
        const sz = parseInt(n.getAttribute('size'), 10); if (sz >= 1 && sz <= 7) sp.style.fontSize = FONT_TAG_SIZES[sz] + 'pt';
        walk(n, sp, inPre); parent.append(sp); continue;
      }
      if (tag === 'MARK') { const sp = h('span', { style: 'background-color:#FFFF00' }); walk(n, sp, inPre); parent.append(sp); continue; }
      tag = RENAME[tag] || tag;
      if (tag === 'DIV' || tag === 'SECTION' || tag === 'ARTICLE' || tag === 'MAIN' || tag === 'HEADER' || tag === 'FOOTER' || tag === 'NAV' || tag === 'ASIDE' || tag === 'FIGURE' || tag === 'BODY' || tag === 'HTML' || tag === 'CENTER') {
        if (Array.from(n.children).some(c => isBlockEl(c) || /^(SECTION|ARTICLE|MAIN|HEADER|FOOTER|NAV|ASIDE|FIGURE)$/.test(c.tagName))) { walk(n, parent, inPre); continue; }
        tag = 'P';
      }
      if (!KEEP_TAGS.has(tag)) { walk(n, parent, inPre); continue; }
      if (tag === 'IMG') {
        const src = n.getAttribute('src') || '';
        if (/^data:image\//i.test(src)) { const img = h('img', { src, alt: n.getAttribute('alt') || '' }); const w = parseInt(n.getAttribute('width'), 10) || 0; if (w) img.setAttribute('width', w); parent.append(img); }
        else if (n.getAttribute('alt')) parent.append(document.createTextNode(n.getAttribute('alt')));
        continue;
      }
      const el = document.createElement(tag);
      if (tag === 'A') { const href = cleanUrl(n.getAttribute('href') || ''); if (href && !href.startsWith('#')) el.setAttribute('href', href); else { walk(n, parent, inPre); continue; } }
      if (tag === 'OL' && n.getAttribute('start')) el.setAttribute('start', parseInt(n.getAttribute('start'), 10) || 1);
      if ((tag === 'TD' || tag === 'TH')) { for (const a of ['colspan', 'rowspan']) if (n.getAttribute(a)) el.setAttribute(a, parseInt(n.getAttribute(a), 10) || 1); }
      if (n.classList && n.classList.contains('title') && tag === 'P') el.className = 'title';
      if (n.classList && n.classList.contains('page-break')) { parent.append(h('div', { class: 'page-break', contenteditable: 'false' })); continue; }
      const st = n.style;
      if (st) for (const p of ALLOWED_CSS) {
        const v = st.getPropertyValue(p);
        if (!v || /var\(|expression|url\(/i.test(v)) continue;
        if (p === 'width' && !(tag === 'TD' || tag === 'TH')) continue;
        if (p === 'margin-left' && !/^(P|H[1-4]|BLOCKQUOTE)$/.test(tag)) continue;
        if (p === 'text-align' && !/^(P|H[1-4]|LI|TD|TH|BLOCKQUOTE)$/.test(tag)) continue;
        if (p === 'background-color' && toHex(v) === 'FFFFFF') continue;
        el.style.setProperty(p, v);
      }
      if (n.getAttribute('align') && /^(P|H[1-4]|TD|TH)$/.test(tag)) el.style.textAlign = n.getAttribute('align');
      walk(n, el, inPre || tag === 'PRE');
      parent.append(el);
    }
  };
  walk(srcRoot, out, false);
  return out;
}
const fragHtml = f => { const d = h('div'); d.append(f); return d.innerHTML; };
function textToHtml(text) {
  const lines = text.replace(/\r\n?/g, '\n').split('\n');
  return lines.map(l => `<p>${l ? htmlEsc(l) : '<br>'}</p>`).join('');
}
async function onPaste(e) {
  const dt = e.clipboardData; if (!dt) return;
  const imgs = Array.from(dt.files || []).filter(f => /^image\//.test(f.type));
  const html = dt.getData('text/html'), text = dt.getData('text/plain');
  e.preventDefault();
  if (imgs.length && !html) return insertPictureFiles(imgs);
  if (html) {
    const doc = new DOMParser().parseFromString(html, 'text/html');
    const clean = fragHtml(cleanHtml(doc.body));
    if (clean.trim()) return change(() => document.execCommand('insertHTML', false, clean));
  }
  if (text) {
    if (/\n/.test(text.trim())) change(() => document.execCommand('insertHTML', false, textToHtml(text.replace(/\n+$/, ''))));
    else change(() => document.execCommand('insertText', false, text));
  }
}

/* ---------- find and replace ---------- */
const findOpen = () => !$('#find').hidden;
let findMatches = [], findCur = -1, findTimer = 0;
const findSoon = () => { clearTimeout(findTimer); findTimer = setTimeout(() => runFind(false), 120); };
function textIndex() {
  const nodes = [], walker = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT);
  let s = '', lastBlock = null;
  for (let n = walker.nextNode(); n; n = walker.nextNode()) {
    const b = blockOf(n) || n.parentNode;
    if (lastBlock && b !== lastBlock) s += '\u0001';
    lastBlock = b;
    nodes.push({ n, start: s.length }); s += n.nodeValue;
  }
  return { s, nodes };
}
function rangeFor(ix, start, end) {
  const locate = (pos, isEnd) => {
    for (let i = ix.nodes.length - 1; i >= 0; i--) {
      const x = ix.nodes[i];
      if (pos > x.start || (!isEnd && pos === x.start) || (isEnd && pos === x.start && pos === 0)) return { node: x.n, off: Math.min(pos - x.start, x.n.nodeValue.length) };
    }
    return null;
  };
  const a = locate(start, false), b = locate(end, true);
  if (!a || !b) return null;
  const r = document.createRange(); r.setStart(a.node, a.off); r.setEnd(b.node, b.off); return r;
}
function findAllIn(q, matchCase) {
  if (!q) return [];
  const ix = textIndex(), hay = matchCase ? ix.s : ix.s.toLowerCase(), needle = matchCase ? q : q.toLowerCase(), out = [];
  for (let i = hay.indexOf(needle); i >= 0; i = hay.indexOf(needle, i + Math.max(1, needle.length))) { const r = rangeFor(ix, i, i + needle.length); if (r) out.push(r); }
  return out;
}
function paintFind() {
  if (!window.CSS || !CSS.highlights || typeof Highlight !== 'function') return;
  CSS.highlights.set('find-all', new Highlight(...findMatches));
  CSS.highlights.set('find-cur', findCur >= 0 && findMatches[findCur] ? new Highlight(findMatches[findCur]) : new Highlight());
}
function runFind(move, dir = 1) {
  const q = $('#findQ').value;
  findMatches = findAllIn(q, $('#findCase').checked);
  if (!findMatches.length) findCur = -1;
  else if (move) findCur = findCur < 0 ? 0 : (findCur + dir + findMatches.length) % findMatches.length;
  else findCur = clamp(findCur, 0, findMatches.length - 1);
  $('#findCount').textContent = q ? (findMatches.length ? `${findCur + 1} of ${findMatches.length}` : 'No results') : '';
  paintFind();
  const r = findMatches[findCur];
  if (r && move) { const el = r.startContainer.parentElement; el && el.scrollIntoView({ block: 'center' }); }
}
function openFind(replace) {
  const f = $('#find'); f.hidden = false;
  const r = edRange(); if (r && !r.collapsed && r.toString().length < 120) $('#findQ').value = r.toString();
  (replace ? $('#findR') : $('#findQ')).focus(); $('#findQ').select();
  runFind(false);
}
function closeFind() { $('#find').hidden = true; findMatches = []; findCur = -1; paintFind(); restoreRange(); }
function replaceOne() {
  const r = findMatches[findCur]; if (!r) return runFind(true);
  hist.push();
  r.deleteContents(); r.insertNode(document.createTextNode($('#findR').value));
  afterChange(); runFind(false);
  if (findMatches.length) runFind(true, 0);
}
function replaceAll() {
  const q = $('#findQ').value; if (!q) return 0;
  const ms = findAllIn(q, $('#findCase').checked); if (!ms.length) { toast('Nothing to replace.'); return 0; }
  hist.push();
  const rep = $('#findR').value;
  for (let i = ms.length - 1; i >= 0; i--) { ms[i].deleteContents(); ms[i].insertNode(document.createTextNode(rep)); }
  ed.normalize(); afterChange(); runFind(false);
  toast(`Replaced ${ms.length} ${ms.length === 1 ? 'time' : 'times'}.`);
  return ms.length;
}

/* ---------- toolbar state, counts, zoom ---------- */
let tbRaf = 0;
const toolbarSoon = () => { cancelAnimationFrame(tbRaf); tbRaf = requestAnimationFrame(updateToolbar); };
function updateToolbar() {
  const r = edRange();
  if (r) S.lastRange = r.cloneRange();
  for (const b of $$('#bar [data-cmd]')) {
    const c = b.dataset.cmd;
    if (c === 'undo') b.disabled = !hist.canUndo; else if (c === 'redo') b.disabled = !hist.canRedo;
    else if (!['indent', 'outdent', 'clear'].includes(c)) { let on = false; try { on = r ? document.queryCommandState(c) : false; } catch {} b.classList.toggle('on', on); }
  }
  if (!r) return;
  const el = r.startContainer.nodeType === 1 ? r.startContainer : r.startContainer.parentElement;
  const blk = blockOf(r.startContainer);
  $('#styleSel').value = blk && blk.tagName !== 'LI' ? styleOfBlock(blk) : 'Normal';
  if (el && ed.contains(el)) {
    const cs = getComputedStyle(el), fam = firstFamily(cs.fontFamily) || 'Calibri';
    const fs = $('#fontSel');
    if (![...fs.options].some(o => o.value === fam)) { $$('option.tmp', fs).forEach(o => o.remove()); fs.append(h('option', { class: 'tmp', value: fam }, fam)); }
    fs.value = fam;
    const pt = Math.round(parseFloat(cs.fontSize) * 0.75 * 2) / 2, ss = $('#sizeSel');
    if (![...ss.options].some(o => +o.value === pt)) { $$('option.tmp', ss).forEach(o => o.remove()); ss.append(h('option', { class: 'tmp', value: pt }, pt)); }
    ss.value = String(pt);
  }
}
let countTimer = 0;
const countsSoon = () => { clearTimeout(countTimer); countTimer = setTimeout(updateCounts, 250); };
function docText() { return ed.innerText.replace(/\u200B/g, ''); }
function updateCounts() {
  const t = docText(), words = (t.match(/[^\s\u0001]+/g) || []).length, chars = t.replace(/\n/g, '').length;
  $('#counts').textContent = `${words.toLocaleString()} ${words === 1 ? 'word' : 'words'} · ${chars.toLocaleString()} characters`;
}
function setZoom(z) {
  S.zoom = clamp(z, 0.5, 2);
  document.documentElement.style.setProperty('--zoom', S.zoom);
  $('#zoomVal').textContent = Math.round(S.zoom * 100) + '%';
  positionHandle();
}
const zoomStep = d => { const i = ZOOMS.findIndex(z => z >= S.zoom - 0.001); setZoom(ZOOMS[clamp((i < 0 ? ZOOMS.length - 1 : i) + d, 0, ZOOMS.length - 1)]); };

/* ---------- page setup ---------- */
function applySetup() {
  const size = PAGE_SIZES[S.setup.size] || PAGE_SIZES.letter, land = S.setup.orient === 'landscape';
  const w = land ? size.h : size.w, hgt = land ? size.w : size.h, m = MARGINS[S.setup.margin] ?? 1;
  const root = document.documentElement.style;
  root.setProperty('--pw', w + 'in'); root.setProperty('--pm', m + 'in');
  $('.page').style.minHeight = hgt + 'in';
  $('#pageRule').textContent = `@page { size: ${w}in ${hgt}in; margin: ${m}in; }`;
  $('#pageInfo').textContent = `${size.label} · ${land ? 'Landscape' : 'Portrait'}`;
}
async function setupDialog() {
  const sel = (id, opts, v) => h('select', { id }, ...opts.map(([k, l]) => h('option', { value: k, selected: k === v ? true : null }, l)));
  const body = h('div', { class: 'grid2' },
    h('label', { for: 'psSize' }, 'Paper size'), sel('psSize', Object.entries(PAGE_SIZES).map(([k, v]) => [k, `${v.label} (${v.w} × ${v.h} in)`]), S.setup.size),
    h('label', { for: 'psOrient' }, 'Orientation'), sel('psOrient', [['portrait', 'Portrait'], ['landscape', 'Landscape']], S.setup.orient),
    h('label', { for: 'psMargin' }, 'Margins'), sel('psMargin', [['normal', 'Normal (1 in)'], ['moderate', 'Moderate (0.75 in)'], ['narrow', 'Narrow (0.5 in)'], ['wide', 'Wide (1.5 in)']], S.setup.margin),
    h('span'), h('label', {}, h('input', { type: 'checkbox', id: 'psNum', checked: S.setup.pageNumbers || null }), ' Page numbers at the bottom (in the Word file)'));
  if (await ask({ title: 'Page setup', body, buttons: [{ label: 'Cancel', value: false }, { label: 'Apply', value: true, primary: true }] })) {
    hist.push();
    S.setup = { size: $('#psSize', body).value, orient: $('#psOrient', body).value, margin: $('#psMargin', body).value, pageNumbers: $('#psNum', body).checked };
    applySetup(); afterChange();
  }
}

/* ---------- files ---------- */
function updateSaveState() {
  document.title = `${S.name} – ${NAME}`;
  if ($('#fileName') !== document.activeElement) $('#fileName').value = S.name;
  $('#saveState').textContent = AutoSave.label(S) || (S.dirty ? (S.handle ? 'Unsaved changes' : 'Not saved to a file yet') : (S.saved || ''));
  $('#saveState').title = AutoSave.tip(S) || (S.dirty ? 'Your work is kept in this browser until you save it as a file.' + (S.handle || !AutoSave.on ? '' : ' AutoSave starts after you save it once.') : '');
}
let draftTimer = 0;
function scheduleDraft() { clearTimeout(draftTimer); draftTimer = setTimeout(saveDraft, 800); AutoSave.changed(); }
async function saveDraft() {
  clearTimeout(draftTimer);
  const v = { name: S.name, html: ed.innerHTML, setup: S.setup, dirty: S.dirty, saved: S.saved, time: Date.now(), zoom: S.zoom };
  if (!(S.handle && await putDraft(APP, { ...v, handle: S.handle }))) await putDraft(APP, v);
}
function showBanner(text, buttons = []) {
  const b = $('#banner'); $('#bannerText').textContent = text;
  $$('button', b).forEach(x => x.remove());
  for (const bt of buttons) b.append(h('button', { type: 'button', onclick: () => { b.hidden = true; bt.run && bt.run(); } }, bt.label));
  b.append(h('button', { type: 'button', title: 'Close', onclick: () => { b.hidden = true; }, html: icon('x') }));
  b.hidden = false;
}
async function confirmLeave() {
  if (!S.dirty) return true;
  const v = await ask({ title: 'Save changes?', text: `Save your changes to "${S.name}" first?`, buttons: [
    { label: 'Cancel', value: 'cancel' }, { label: "Don't save", value: 'discard', danger: true }, { label: 'Save', value: 'save', primary: true }] });
  if (v === 'save') return save();
  return v === 'discard';
}
function loadDoc({ html, frag, name, handle = null, setup, saved = '' }) {
  deselectImage();
  if (frag) ed.replaceChildren(frag); else ed.innerHTML = html || '<p><br></p>';
  S.name = name || 'Untitled document'; S.handle = handle; S.setup = { ...DEFAULT_SETUP, ...(setup || {}) }; S.dirty = false; S.saved = saved;
  normalize(); applySetup(); hist.reset(); updateSaveState(); updateCounts(); saveDraft();
  ed.focus({ preventScroll: true });
  const r = document.createRange(); r.setStart(ed.firstChild || ed, 0); r.collapse(true); const s = getSelection(); s.removeAllRanges(); s.addRange(r);
  mainEl.scrollTop = 0; toolbarSoon();
}
async function newDoc() {
  if (!(await confirmLeave())) return;
  $('#banner').hidden = true;
  loadDoc({ html: '<p><br></p>', name: 'Untitled document' });
}
async function openDoc() {
  if (!(await confirmLeave())) return;
  const r = await pickFile(OPEN_TYPES);
  if (r) await openFile(r.file, r.handle, true);
}
async function readDocFile(file) {
  const ext = (file.name.split('.').pop() || '').toLowerCase();
  const head = new Uint8Array(await file.slice(0, 4).arrayBuffer());
  const isZip = head[0] === 0x50 && head[1] === 0x4B;
  if (ext === 'doc' && !isZip) throw new Error('This is an old Word file (.doc). Open it in Word or another editor, save it as .docx, then open that here.');
  if (isZip && (ext === 'odt' || ext === 'ott')) return { ...(await importOdt(file)), kind: 'odt' };
  if (isZip) {
    const r = await importDocx(file);
    return { ...r, kind: 'docx' };
  }
  const text = await file.text();
  if (ext === 'html' || ext === 'htm' || /^\s*<(!doctype|html)/i.test(text)) {
    const doc = new DOMParser().parseFromString(text, 'text/html');
    return { frag: cleanHtml(doc.body), notes: [], kind: 'html' };
  }
  const f = document.createRange().createContextualFragment(textToHtml(text));
  return { frag: f, notes: [], kind: 'text' };
}
async function openFile(file, handle, confirmed) {
  if (!confirmed && !(await confirmLeave())) return;
  let r;
  try { r = await readDocFile(file); }
  catch (e) { return ask({ title: 'This file could not be opened', text: e.message || String(e) }); }
  // Write back into the same file only when nothing in it is lost.
  const keepHandle = r.kind === 'docx' && (r.ownFile || !r.notes.length) ? handle : null;
  loadDoc({ frag: r.frag, name: baseName(file.name), handle: keepHandle, setup: r.setup, saved: keepHandle ? 'Opened from ' + file.name : '' });
  $('#banner').hidden = true;
  if (r.notes.length) showBanner(`Opened "${file.name}". Some parts can't be edited here and were left out: ${r.notes.join(', ')}. Saving makes a new file, so the original stays as it was.`);
  else if (r.kind !== 'docx') showBanner(`Opened "${file.name}". Saving makes a Word file (.docx) next to it.`);
  else if (!keepHandle) S.saved = '';
  updateSaveState();
  return true;
}
async function save(askWhere = false) {
  try {
    const blob = await exportDocx(ed, S.setup, S.name);
    const res = await saveBlob(blob, safeName(S.name) + '.docx', DOCX_TYPES, askWhere ? null : S.handle, askWhere);
    if (!res) return false;
    if (!res.downloaded) { S.handle = res.handle; S.name = baseName(res.name); S.saved = 'Saved to ' + res.name; }
    else { S.saved = 'Downloaded ' + res.name; toast(`Saved "${res.name}" to your Downloads folder.`); }
    S.dirty = false; updateSaveState(); saveDraft();
    return true;
  } catch (e) { ask({ title: 'Saving did not work', text: (e && e.message) || String(e) }); return false; }
}
const EXPORT_CSS = `body{margin:0;background:#fff;color:#000}.doc{max-width:6.5in;margin:40px auto;padding:0 20px;font:11pt/1.15 Calibri,Carlito,"Segoe UI",Arial,sans-serif;white-space:pre-wrap;overflow-wrap:break-word;tab-size:8}
p{margin:0 0 8pt}p.title{font-size:26pt;line-height:1.1;margin:0 0 6pt}h1,h2,h3,h4{font-weight:normal;color:#2F5496;margin:12pt 0 4pt}h1{font-size:16pt}h2{font-size:13pt}h3{font-size:12pt;color:#1F3763}h4{font-size:11pt;font-style:italic}
blockquote{margin:10pt .6in 8pt;font-style:italic;color:#404040}pre{font:10pt/1.3 Consolas,monospace;background:#f2f2f2;padding:6pt 8pt;white-space:pre-wrap}ul,ol{margin:0 0 8pt;padding-left:.5in}li>ul,li>ol,ul>ul,ol>ol{margin:0}
a{color:#0563C1}table{border-collapse:collapse;width:100%;margin:0 0 8pt;table-layout:fixed}td,th{border:1px solid #808080;padding:2pt 5.4pt;vertical-align:top;text-align:left}td>p:last-child,th>p:last-child{margin:0}img{max-width:100%;height:auto}hr{border:0;border-top:1px solid #000}.page-break{break-after:page;height:0}`;
function cleanCopy() {
  const c = ed.cloneNode(true);
  c.removeAttribute('contenteditable');
  for (const e of c.querySelectorAll('[contenteditable]')) e.removeAttribute('contenteditable');
  for (const e of c.querySelectorAll('.img-sel,.cell-sel')) e.classList.remove('img-sel', 'cell-sel');
  for (const t of c.querySelectorAll('*')) { if (t.getAttribute('class') === '') t.removeAttribute('class'); for (const a of Array.from(t.attributes)) if (/^on/i.test(a.name)) t.removeAttribute(a.name); }
  return c;
}
function exportHtml() {
  const body = cleanCopy().innerHTML.replace(/\u200B/g, '');
  return `<!DOCTYPE html>\n<html lang="en">\n<head>\n<meta charset="utf-8">\n<meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src data:; style-src 'unsafe-inline'">\n<meta name="viewport" content="width=device-width, initial-scale=1">\n<title>${htmlEsc(S.name)}</title>\n<style>${EXPORT_CSS}</style>\n</head>\n<body><article class="doc">${body}</article></body>\n</html>\n`;
}
function exportText() {
  const c = cleanCopy();
  for (const li of c.querySelectorAll('li')) li.prepend(li.parentElement.tagName === 'OL' ? `${Array.from(li.parentElement.children).indexOf(li) + 1}. ` : '• ');
  for (const b of c.querySelectorAll('p,h1,h2,h3,h4,li,pre,blockquote,tr')) b.append('\n');
  for (const td of c.querySelectorAll('td,th')) if (td.nextElementSibling) td.append('\t');
  for (const br of c.querySelectorAll('br')) br.replaceWith('\n');
  return c.textContent.replace(/\u200B/g, '').replace(/[ \t]+\n/g, '\n').replace(/\n{3,}/g, '\n\n').trim() + '\n';
}
function exportMenu(anchor) {
  showMenu(anchor, [
    { label: 'Word document (.docx)…', icon: 'save', key: 'Ctrl+Shift+S', run: () => save(true) },
    { label: 'PDF (through Print)', icon: 'print', run: () => { toast('In the print window, choose "Save as PDF" as the printer.', 5000); setTimeout(() => window.print(), 300); } },
    { label: 'Web page (.html)', icon: 'download', run: () => saveBlob(new Blob([exportHtml()], { type: 'text/html' }), safeName(S.name) + '.html', [{ description: 'Web page', accept: { 'text/html': ['.html'] } }], null, true) },
    { label: 'Plain text (.txt)', icon: 'download', run: () => saveBlob(new Blob([exportText()], { type: 'text/plain' }), safeName(S.name) + '.txt', [{ description: 'Text', accept: { 'text/plain': ['.txt'] } }], null, true) },
  ]);
}
function insertMenu(anchor) {
  const now = new Date();
  showMenu(anchor, [
    { label: 'Horizontal line', icon: 'line', run: () => change(() => { document.execCommand('insertHorizontalRule'); }) },
    { label: 'Page break', icon: 'pagebreak', key: 'Ctrl+Enter', run: insertPageBreak },
    'sep',
    { label: "Today's date (" + now.toLocaleDateString(undefined, { dateStyle: 'long' }) + ')', run: () => change(() => document.execCommand('insertText', false, now.toLocaleDateString(undefined, { dateStyle: 'long' }))) },
    { label: 'Time (' + now.toLocaleTimeString(undefined, { timeStyle: 'short' }) + ')', run: () => change(() => document.execCommand('insertText', false, new Date().toLocaleTimeString(undefined, { timeStyle: 'short' }))) },
    'sep',
    { label: 'Special character…', run: specialChars },
  ]);
}
function specialChars() {
  const chars = '© ® ™ § ¶ † ‡ • · — – … ‘ ’ “ ” « » € £ ¥ ₹ ¢ ° ± × ÷ ≈ ≠ ≤ ≥ ∞ √ ∑ π µ Ω α β γ δ λ → ← ↑ ↓ ↔ ✓ ✗ ★ ☆ ♥ ☐ ☑ ½ ¼ ¾ ¹ ² ³'.split(' ');
  const grid = h('div', { style: 'display:grid;grid-template-columns:repeat(10,34px);gap:4px' });
  const d = ask({ title: 'Insert a character', body: grid, buttons: [{ label: 'Close', value: null }] });
  for (const c of chars) grid.append(h('button', { type: 'button', style: 'padding:4px 0;font-size:16px', onclick: () => { change(() => document.execCommand('insertText', false, c)); } }, c));
  return d;
}
function insertPageBreak() { change(() => document.execCommand('insertHTML', false, '<div class="page-break" contenteditable="false"></div><p><br></p>')); }

/* ---------- keyboard ---------- */
function onKey(e) {
  if (e.defaultPrevented) return;
  const mod = isMod(e), k = e.key.toLowerCase();
  if (e.key === 'Escape') { if (findOpen()) { closeFind(); e.preventDefault(); } deselectImage(); return; }
  if (!mod) return;
  const inEd = ed.contains(document.activeElement) || document.activeElement === ed;
  const go = fn => { e.preventDefault(); fn(); };
  if (k === 's' && e.shiftKey) return go(() => save(true));
  if (k === 's') return go(() => save());
  if (k === 'o') return go(openDoc);
  if (k === 'p') return go(() => window.print());
  if (k === 'f') return go(() => openFind(false));
  if (k === 'h') return go(() => openFind(true));
  if (k === '=' || k === '+') return go(() => zoomStep(1));
  if (k === '-') return go(() => zoomStep(-1));
  if (k === '0' && !e.altKey) return go(() => setZoom(1));
  if (!inEd) return;
  if (k === 'z' && !e.shiftKey) return go(undo);
  if (k === 'y' || (k === 'z' && e.shiftKey)) return go(redo);
  if (k === 'b' && !e.shiftKey) return go(() => exec('bold'));
  if (k === 'i' && !e.shiftKey) return go(() => exec('italic'));
  if (k === 'u' && !e.shiftKey) return go(() => exec('underline'));
  if (k === 'k') return go(linkDialog);
  if (k === '\\' || e.code === 'Space') return go(clearFormatting);
  if (k === 'enter') return go(insertPageBreak);
  if (e.shiftKey && k === 'l') return go(() => exec('justifyLeft'));
  if (e.shiftKey && k === 'e') return go(() => exec('justifyCenter'));
  if (e.shiftKey && k === 'r') return go(() => exec('justifyRight'));
  if (e.shiftKey && k === 'j') return go(() => exec('justifyFull'));
  if (e.shiftKey && e.code === 'Digit7') return go(() => exec('insertOrderedList'));
  if (e.shiftKey && e.code === 'Digit8') return go(() => exec('insertUnorderedList'));
  if (e.shiftKey && (k === '.' || k === '>')) return go(() => stepSize(1));
  if (e.shiftKey && (k === ',' || k === '<')) return go(() => stepSize(-1));
  if (e.altKey && /^Digit[0-4]$/.test(e.code)) return go(() => setBlockStyle(e.code === 'Digit0' ? 'Normal' : 'Heading' + e.code.slice(5)));
}
function stepSize(d) {
  const cur = parseFloat($('#sizeSel').value) || 11;
  const i = SIZES.findIndex(s => s >= cur);
  setSize(SIZES[clamp((i < 0 ? SIZES.length - 1 : i) + d, 0, SIZES.length - 1)]);
}
function onEdKey(e) {
  if (e.key === 'Tab' && !isMod(e) && !e.altKey) {
    e.preventDefault();
    if (curCell()) return moveCell(e.shiftKey ? -1 : 1);
    if (inList()) return indent(e.shiftKey ? -1 : 1);
    if (e.shiftKey) return indent(-1);
    return change(() => document.execCommand('insertText', false, '\t'), 'type');
  }
  if ((e.key === 'Backspace' || e.key === 'Delete') && selImg) { e.preventDefault(); const i = selImg; deselectImage(); change(() => i.remove()); return; }
  if (selImg && !['Shift', 'Control', 'Alt', 'Meta'].includes(e.key)) deselectImage();
}

/* ---------- wiring ---------- */
function buildSelects() {
  const fs = $('#fontSel');
  for (const f of FONTS) fs.append(h('option', { value: f, style: `font-family:"${f}"` }, f));
  const ss = $('#sizeSel');
  for (const s of SIZES) ss.append(h('option', { value: s }, s));
}
function wire() {
  document.execCommand('styleWithCSS', false, true);
  try { document.execCommand('defaultParagraphSeparator', false, 'p'); } catch {}
  ed.addEventListener('beforeinput', e => {
    const t = e.inputType || '';
    if (t === 'historyUndo') { e.preventDefault(); return undo(); }
    if (t === 'historyRedo') { e.preventDefault(); return redo(); }
    hist.push(/^insert(Text|CompositionText|ReplacementText)$/.test(t) ? 'type' : /^delete/.test(t) ? 'delete' : '');
  });
  ed.addEventListener('input', () => { if (!inCommand) afterChange(); });
  ed.addEventListener('paste', onPaste);
  ed.addEventListener('keydown', onEdKey);
  ed.addEventListener('click', e => {
    const img = e.target.closest('img');
    if (img && ed.contains(img)) return selectImage(img);
    deselectImage();
    const a = e.target.closest('a');
    if (a && isMod(e) && a.getAttribute('href') && /^(https?:|mailto:)/i.test(a.getAttribute('href'))) { e.preventDefault(); window.open(a.href, '_blank', 'noopener'); }
  });
  ed.addEventListener('contextmenu', e => {
    const img = e.target.closest('img');
    if (img && ed.contains(img)) { e.preventDefault(); selectImage(img); return imageMenu(img, { x: e.clientX, y: e.clientY }); }
    if (e.target.closest('td,th') && !e.shiftKey) {
      e.preventDefault();
      const cell = e.target.closest('td,th'), r = edRange();
      if (!r || !cell.contains(r.startContainer)) { const nr = document.createRange(); nr.selectNodeContents(cell); nr.collapse(true); const s = getSelection(); s.removeAllRanges(); s.addRange(nr); }
      S.lastRange = edRange() && edRange().cloneRange();
      showMenu(null, tableOps(), { at: { x: e.clientX, y: e.clientY } });
    }
  });
  ed.addEventListener('dragstart', e => { if (e.target.tagName === 'IMG') deselectImage(); });
  document.addEventListener('selectionchange', toolbarSoon);
  document.addEventListener('keydown', onKey);
  mainEl.addEventListener('scroll', positionHandle);
  addEventListener('resize', positionHandle);
  // A click in the page margin puts the cursor in the text instead of losing it.
  mainEl.addEventListener('mousedown', e => { if (e.target.classList && e.target.classList.contains('page')) { e.preventDefault(); restoreRange(); } });

  for (const b of $$('#bar [data-cmd]')) {
    b.addEventListener('mousedown', e => e.preventDefault());   // keep the text selection
    b.addEventListener('click', () => {
      const c = b.dataset.cmd;
      if (c === 'undo') return undo();
      if (c === 'redo') return redo();
      if (c === 'indent') return indent(1);
      if (c === 'outdent') return indent(-1);
      if (c === 'clear') return clearFormatting();
      exec(c);
    });
  }
  for (const id of ['bColor', 'bHilite', 'bMore', 'bLink', 'bImage', 'bTable', 'bInsert']) $('#' + id).addEventListener('mousedown', e => e.preventDefault());
  $('#styleSel').addEventListener('change', e => setBlockStyle(e.target.value));
  $('#fontSel').addEventListener('change', e => setFont(e.target.value));
  $('#sizeSel').addEventListener('change', e => setSize(parseFloat(e.target.value)));
  $('#bColor').addEventListener('click', e => colorMenu(e.currentTarget, setColor, { noneLabel: 'Automatic (black)' }));
  $('#bHilite').addEventListener('click', e => colorMenu(e.currentTarget, setHilite, { noneLabel: 'No highlight' }));
  $('#bMore').addEventListener('click', e => showMenu(e.currentTarget, [
    { label: 'Superscript', run: () => exec('superscript') }, { label: 'Subscript', run: () => exec('subscript') },
    { label: 'Code (fixed-width text)', run: inlineCode },
    'sep',
    { label: 'Bigger text', key: 'Ctrl+Shift+>', run: () => stepSize(1) }, { label: 'Smaller text', key: 'Ctrl+Shift+<', run: () => stepSize(-1) },
    'sep',
    { label: 'Remove link', run: () => { const a = currentLink(); if (a) change(() => keepSel(() => a.replaceWith(...a.childNodes))); } },
  ]));
  $('#bLink').addEventListener('click', linkDialog);
  $('#bImage').addEventListener('click', pickPicture);
  $('#bTable').addEventListener('click', e => tableGridMenu(e.currentTarget));
  $('#bInsert').addEventListener('click', e => insertMenu(e.currentTarget));
  $('#bNew').addEventListener('click', newDoc);
  $('#bOpen').addEventListener('click', openDoc);
  AutoSave.init({ app: APP, get: () => S, blob: () => exportDocx(ed, S.setup, S.name), refresh: updateSaveState, draft: saveDraft, save: () => save(), banner: showBanner });
  $('#bSave').addEventListener('click', () => save());
  $('#bExport').addEventListener('click', e => exportMenu(e.currentTarget));
  $('#bPrint').addEventListener('click', () => window.print());
  $('#bFind').addEventListener('click', () => (findOpen() ? closeFind() : openFind(false)));
  $('#bSetup').addEventListener('click', setupDialog);
  $('#bTheme').addEventListener('click', toggleTheme);
  $('#bHelp').addEventListener('click', () => aboutDialog({ name: NAME, version: VERSION, repo: 'github.com/Naga15/local-office',
    what: 'Write documents and open or save Word files (.docx), without an account or the internet.',
    shortcuts: [['Ctrl+S', 'Save'], ['Ctrl+Shift+S', 'Save as a new file'], ['Ctrl+O', 'Open'], ['Ctrl+P', 'Print or save as PDF'], ['Ctrl+F', 'Find'], ['Ctrl+H', 'Replace'],
      ['Ctrl+B / I / U', 'Bold, italic, underline'], ['Ctrl+K', 'Link'], ['Ctrl+Alt+1…4', 'Heading 1 to 4'], ['Ctrl+Alt+0', 'Normal text'],
      ['Ctrl+Shift+7 / 8', 'Numbered / bulleted list'], ['Tab / Shift+Tab', 'Indent (or next table cell)'], ['Ctrl+Enter', 'Page break'], ['Ctrl+\\', 'Clear formatting'], ['Ctrl+Z / Ctrl+Y', 'Undo / redo'], ['Ctrl+ + / −', 'Zoom']] }));
  $('#fileName').addEventListener('change', e => {
    const n = safeName(e.target.value); if (n === S.name) return;
    S.name = n; if (S.handle) { S.handle = null; toast('The next save will ask where to save it under the new name.'); }
    S.dirty = true; updateSaveState(); saveDraft();
  });
  $('#fileName').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); ed.focus(); } });
  $('#findQ').addEventListener('input', () => { findCur = 0; runFind(false); if (findMatches.length) runFind(true, 0); });
  $('#findQ').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); runFind(true, e.shiftKey ? -1 : 1); } });
  $('#findR').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); replaceOne(); } });
  $('#findCase').addEventListener('change', () => runFind(false));
  $('#findNext').addEventListener('click', () => runFind(true, 1));
  $('#findPrev').addEventListener('click', () => runFind(true, -1));
  $('#findClose').addEventListener('click', closeFind);
  $('#findRep').addEventListener('click', replaceOne);
  $('#findAll').addEventListener('click', replaceAll);
  $('#zoomIn').addEventListener('click', () => zoomStep(1));
  $('#zoomOut').addEventListener('click', () => zoomStep(-1));
  $('#zoomVal').addEventListener('click', () => setZoom(1));
  enableDrop(async (file, handle) => {
    if (/^image\//.test(file.type)) return insertPictureFiles([file]);
    await openFile(file, handle, false);
  });
  addEventListener('pagehide', () => { saveDraft(); });
  document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'hidden') saveDraft(); });
}

const WELCOME = `<p class="title">Welcome to Local Docs</p>
<p>Write here, just like in Word. Everything stays on this computer: Local Docs works without the internet and cannot send anything anywhere.</p>
<h2>Good to know</h2>
<ul><li><b>Save</b> makes a Word file (.docx) that opens in Word, Google Docs, Pages and LibreOffice.</li><li><b>Open</b> reads Word files, web pages and text files. You can also drag a file onto this window.</li><li>Your work is kept in this browser as you type, so closing the window does not lose it. Saving to a file is still the safe copy.</li><li><b>Export</b> makes a PDF (through Print), a web page or plain text.</li></ul>
<p>Select this text and start typing to replace it, or press <b>New</b> for an empty page.</p>`;

async function boot() {
  initTheme(); fillIcons(); buildSelects(); wire();
  const d = await getDraft(APP);
  if (d && typeof d.html === 'string') {
    loadDoc({ html: d.html, name: d.name, handle: d.handle || null, setup: d.setup, saved: d.saved || '' });
    if (d.dirty) {
      S.dirty = true; updateSaveState();
      showBanner(`Your unsaved changes from ${new Date(d.time).toLocaleString()} were kept.`, [{ label: 'Save them now', run: () => save() }]);
    }
    setZoom(d.zoom || 1);
  } else { loadDoc({ html: WELCOME, name: 'Welcome' }); setZoom(1); }
  updateCounts();
  const opened = takeOpenedFile();
  if (opened && await openFile(opened.file, null, false)) noteOpenedFile(opened.path, showBanner);
}

/* ---------- built-in self-test: open the page with ?selftest=1 ---------- */
async function docsSelftest() {
  await coreSelftest();
  initTheme(); fillIcons(); buildSelects(); wire(); applySetup();
  const c = document.createElement('canvas'); c.width = 40; c.height = 20; const g = c.getContext('2d'); g.fillStyle = '#c00'; g.fillRect(0, 0, 40, 20);
  const png = c.toDataURL('image/png');
  ed.innerHTML = `<p class="title">Report</p><h1>Heading <b>one</b></h1>
    <p style="text-align:center">Plain <b>bold</b> <i>italic</i> <u>under</u> <s>gone</s> <span style="color:#ff0000;font-size:18pt">red big</span> <span style="background-color:#ffff00">hi</span> x<sup>2</sup> <a href="https://example.com/a?b=1&amp;c=2">link</a>\tTab</p>
    <ul><li>one</li><li>two<ul><li>two-a</li></ul></li></ul><ol><li>first</li><li>second</li></ol><ol start="5"><li>five</li></ol>
    <table><thead><tr><th>H1</th><th>H2</th><th>H3</th></tr></thead><tbody><tr><td colspan="2">wide</td><td rowspan="2">tall</td></tr><tr><td style="background-color:#d9ead3">a</td><td>b</td></tr></tbody></table>
    <p>Picture: <img src="${png}" width="80" data-nw="40" data-nh="20" alt="red box"></p>
    <div class="page-break" contenteditable="false"></div><blockquote>A quote</blockquote><pre>line 1\nline 2</pre><hr><p style="margin-left:48px">Indented</p>`;
  normalize();
  const blob = await exportDocx(ed, { ...DEFAULT_SETUP, size: 'a4', pageNumbers: true }, 'Report');
  const files = await unzip(blob);
  const docXml = zipText(files, 'word/document.xml');
  let wellFormed = true; for (const n of files.keys()) if (/\.(xml|rels)$/.test(n)) { try { parseXml(zipText(files, n)); } catch { wellFormed = false; } }
  ok('docx: every XML part is well-formed', wellFormed);
  ok('docx: has the required parts', ['[Content_Types].xml', '_rels/.rels', 'word/document.xml', 'word/styles.xml', 'word/numbering.xml', 'word/_rels/document.xml.rels', 'word/footer1.xml'].every(n => files.has(n)));
  ok('docx: headings, title and quote styles', /w:pStyle w:val="Heading1"/.test(docXml) && /w:pStyle w:val="Title"/.test(docXml) && /w:pStyle w:val="Quote"/.test(docXml) && /w:pStyle w:val="Code"/.test(docXml));
  ok('docx: bold, italic, color, size, highlight', /<w:b\/>/.test(docXml) && /<w:i\/>/.test(docXml) && /<w:color w:val="FF0000"\/>/.test(docXml) && /<w:sz w:val="36"\/>/.test(docXml) && /w:fill="FFFF00"/.test(docXml));
  ok('docx: link, tab, superscript, centered', /<w:hyperlink r:id="rId\d+"/.test(docXml) && /<w:tab\/>/.test(docXml) && /superscript/.test(docXml) && /<w:jc w:val="center"\/>/.test(docXml));
  ok('docx: lists use numbering', (docXml.match(/<w:numPr>/g) || []).length === 6 && /<w:ilvl w:val="1"\/>/.test(docXml));
  ok('docx: table with merged cells', /<w:gridSpan w:val="2"\/>/.test(docXml) && /<w:vMerge w:val="restart"\/>/.test(docXml) && /<w:vMerge\/>/.test(docXml) && /<w:tblHeader\/>/.test(docXml));
  ok('docx: picture, page break, A4 page', /<w:drawing>/.test(docXml) && files.has('word/media/image1.png') && /<w:br w:type="page"\/>/.test(docXml) && /w:w="11909"/.test(docXml));
  const relsXml = zipText(files, 'word/_rels/document.xml.rels');
  ok('docx: link address kept exactly', relsXml.includes('Target="https://example.com/a?b=1&amp;c=2"'));
  const numXml = zipText(files, 'word/numbering.xml');
  ok('docx: numbered list restarts and start number', /<w:startOverride w:val="5"\/>/.test(numXml) && (numXml.match(/<w:num w:numId=/g) || []).length === 3);

  const back = await importDocx(blob);
  const box = h('div'); box.append(back.frag);
  const txt = box.textContent;
  ok('read back: text survives', ['Report', 'Heading one', 'red big', 'two-a', 'second', 'five', 'wide', 'tall', 'A quote', 'Indented'].every(t => txt.includes(t)), txt.slice(0, 300));
  ok('read back: title and heading', !!box.querySelector('p.title') && box.querySelector('h1') && box.querySelector('h1').textContent === 'Heading one');
  ok('read back: bold and color', !!box.querySelector('span[style*="bold"]') && /color: ?(rgb\(255, 0, 0\)|#FF0000)/i.test(box.innerHTML));
  ok('read back: size 18pt', /font-size: ?18pt/.test(box.innerHTML));
  ok('read back: link', box.querySelector('a') && box.querySelector('a').getAttribute('href') === 'https://example.com/a?b=1&c=2');
  ok('read back: nested bullets and numbered lists', box.querySelectorAll('ul').length === 2 && box.querySelector('ul li ul li') && box.querySelectorAll('ol').length === 2 && box.querySelectorAll('ol')[1].getAttribute('start') === '5');
  const tds = box.querySelectorAll('table td, table th');
  ok('read back: table merges', box.querySelector('td[colspan="2"]') && box.querySelector('td[rowspan="2"]') && tds.length === 7, box.querySelector('table') && box.querySelector('table').outerHTML.slice(0, 300));
  ok('read back: header row and cell color', !!box.querySelector('thead th') && /background-color/.test(box.querySelector('table').innerHTML));
  ok('read back: picture with size', box.querySelector('img') && box.querySelector('img').getAttribute('width') === '80' && /^data:image\/png;base64,/.test(box.querySelector('img').src));
  ok('read back: page break, quote, code, center', !!box.querySelector('.page-break') && !!box.querySelector('blockquote') && box.querySelector('pre') && /line 1\s*line 2/.test(box.querySelector('pre').textContent) && /text-align: ?center/.test(box.innerHTML));
  ok('read back: page setup', back.setup.size === 'a4' && back.setup.pageNumbers === true && back.ownFile && back.notes.length === 0);
  ok('read back: tab kept', box.textContent.includes('\t'));

  // Pasting: scripts, event handlers, outside pictures and odd links are removed.
  const dirty = new DOMParser().parseFromString(`<div><p onclick="x()">Hi <b>there</b><script>alert(1)<\/script></p><img src="https://example.com/x.png" alt="pic"><a href="javascript:alert(1)">bad</a><a href="example.org">ok</a><font color="red" size="5">big</font><style>p{}</style><table><tr><td>1</td></tr></table></div>`, 'text/html');
  const clean = fragHtml(cleanHtml(dirty.body));
  ok('paste cleaning', !/script|onclick|example\.com\/x|javascript|<style/i.test(clean) && /<b>there<\/b>/.test(clean) && /href="https:\/\/example\.org"/.test(clean) && /font-size: 18pt/.test(clean) && /<table>/.test(clean), clean);

  // Editing commands
  ed.innerHTML = '<p>alpha beta alpha</p><p>Gamma</p>';
  hist.reset(); ed.focus();
  let r = document.createRange(); r.selectNodeContents(ed.firstChild); getSelection().removeAllRanges(); getSelection().addRange(r);
  setBlockStyle('Heading2');
  ok('style: paragraph becomes heading 2', ed.firstElementChild.tagName === 'H2' && ed.firstElementChild.textContent === 'alpha beta alpha');
  undo();
  ok('undo puts it back', ed.firstElementChild.tagName === 'P');
  redo();
  ok('redo applies it again', ed.firstElementChild.tagName === 'H2');
  r = document.createRange(); r.selectNodeContents(ed.lastElementChild); getSelection().removeAllRanges(); getSelection().addRange(r);
  setSize(20);
  ok('font size on selection', /font-size: ?20pt/.test(ed.lastElementChild.innerHTML), ed.lastElementChild.innerHTML);
  exec('bold');
  ok('bold command', /font-weight: ?(bold|700)|<b>/.test(ed.lastElementChild.innerHTML), ed.lastElementChild.innerHTML);
  $('#findQ').value = 'alpha'; $('#findR').value = 'omega';
  ok('find counts matches', findAllIn('alpha', false).length === 2 && findAllIn('ALPHA', true).length === 0);
  const n = replaceAll();
  ok('replace all', n === 2 && ed.firstElementChild.textContent === 'omega beta omega');
  undo();
  ok('undo replace all', ed.firstElementChild.textContent === 'alpha beta alpha');
  ed.innerHTML = '<p>x</p>'; normalize();
  r = document.createRange(); r.setStart(ed.firstChild.firstChild, 1); r.collapse(true); getSelection().removeAllRanges(); getSelection().addRange(r);
  insertTable(2, 3);
  const t = ed.querySelector('table');
  ok('insert table', t && t.rows.length === 2 && t.rows[0].cells.length === 3);
  r = document.createRange(); r.selectNodeContents(t.rows[0].cells[1]); r.collapse(true); getSelection().removeAllRanges(); getSelection().addRange(r);
  const ops = tableOps(); ops.find(o => o.label === 'Insert column right').run();
  ok('table: add column', t.rows[0].cells.length === 4 && t.rows[1].cells.length === 4);
  r = document.createRange(); r.selectNodeContents(t.rows[0].cells[0]); r.collapse(true); getSelection().removeAllRanges(); getSelection().addRange(r);
  tableOps().find(o => o.label === 'Insert row below').run();
  ok('table: add row', t.rows.length === 3);
  ok('text export', /•|x/.test(exportText()));
  ok('html export keeps the privacy lock', /Content-Security-Policy/.test(exportHtml()) && !/contenteditable/.test(exportHtml()));
  const txtFile = new File(['one\ntwo\n\nthree'], 'notes.txt', { type: 'text/plain' });
  const rt = await readDocFile(txtFile); const tb = h('div'); tb.append(rt.frag);
  ok('open a text file', tb.querySelectorAll('p').length === 4 && tb.textContent.includes('three'));
  const hf = new File(['<html><body><h1>T</h1><p>a  \n b</p><script>x</script></body></html>'], 'p.html', { type: 'text/html' });
  const rh = await readDocFile(hf); const hb = h('div'); hb.append(rh.frag);
  ok('open a web page', hb.querySelector('h1') && hb.querySelector('p').textContent === 'a b' && !hb.querySelector('script'), hb.innerHTML);
  let refused = false; try { await readDocFile(new File([new Uint8Array([0xD0, 0xCF, 0x11, 0xE0])], 'old.doc')); } catch (e) { refused = /old Word file/.test(e.message); }
  ok('old .doc files get a clear message', refused);
}

if (SELFTEST) runSelftest(async () => { await docsSelftest(); await autoSaveSelftest(S, 'docx'); }); else boot().catch(e => { console.error(e); toast('Local Docs could not start: ' + e.message, 8000); });
