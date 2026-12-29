/* Shared core for Local Docs, Local Sheets and Local Slides.
   Everything here runs on this computer only: the page's Content-Security-Policy blocks every
   network connection, so no file, text or setting can be sent anywhere. */
'use strict';

const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => Array.from(r.querySelectorAll(s));
const IS_MAC = /Mac|iPhone|iPad/.test(navigator.platform || navigator.userAgent);
const SELFTEST = new URLSearchParams(location.search).has('selftest');
const sleep = ms => new Promise(r => setTimeout(r, ms));
const clamp = (v, a, b) => Math.min(b, Math.max(a, v));
const keyLabel = k => IS_MAC ? k.replace(/Ctrl\+/g, '⌘').replace(/Shift\+/g, '⇧').replace(/Alt\+/g, '⌥') : k;
const isMod = e => IS_MAC ? e.metaKey : e.ctrlKey;

function h(tag, attrs, ...kids) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs || {})) {
    if (v == null || v === false) continue;
    if (k === 'class') el.className = v;
    else if (k === 'html') el.innerHTML = v;
    else if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
    else if (k === 'style' && typeof v === 'object') Object.assign(el.style, v);
    else el.setAttribute(k, v === true ? '' : v);
  }
  for (const c of kids.flat()) if (c != null && c !== false) el.append(c.nodeType ? c : document.createTextNode(String(c)));
  return el;
}

/* ---------- icons (24x24 stroke drawings) ---------- */
const ICONS = {
  undo: 'M9 14L4 9l5-5M4 9h10.5a5.5 5.5 0 0 1 0 11H11', redo: 'M15 14l5-5-5-5M20 9H9.5a5.5 5.5 0 0 0 0 11H13',
  new: 'M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9zM14 3v6h6M12 12v6M9 15h6',
  open: 'M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z',
  save: 'M5 3h11l5 5v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2zM7 3v6h8V3M7 21v-7h10v7',
  download: 'M12 3v12M7 10l5 5 5-5M4 21h16',
  print: 'M6 9V3h12v6M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2M6 14h12v7H6z',
  search: 'M11 4a7 7 0 1 0 0 14a7 7 0 1 0 0-14zM21 21l-5-5',
  moon: 'M21 12.8A9 9 0 1 1 11.2 3a7 7 0 0 0 9.8 9.8z',
  help: 'M12 3a9 9 0 1 0 0 18a9 9 0 1 0 0-18zM9.1 9a3 3 0 0 1 5.8 1c0 2-3 3-3 3M12 17h.01',
  chevron: 'M6 9l6 6 6-6',
  alignLeft: 'M4 6h16M4 10h10M4 14h16M4 18h10', alignCenter: 'M4 6h16M7 10h10M4 14h16M7 18h10',
  alignRight: 'M4 6h16M10 10h10M4 14h16M10 18h10', justify: 'M4 6h16M4 10h16M4 14h16M4 18h16',
  bullets: 'M9 6h11M9 12h11M9 18h11M4 6h1M4 12h1M4 18h1',
  numbers: 'M10 6h10M10 12h10M10 18h10M4 5l1-1v5M6.5 19H4l2.3-2.6a1.2 1.2 0 1 0-2.1-1',
  indent: 'M4 6h16M10 10h10M10 14h10M4 18h16M4 9l3 3-3 3', outdent: 'M4 6h16M10 10h10M10 14h10M4 18h16M7 9l-3 3 3 3',
  link: 'M10 14a4 4 0 0 0 5.7 0l3-3a4 4 0 0 0-5.7-5.7l-1 1M14 10a4 4 0 0 0-5.7 0l-3 3a4 4 0 0 0 5.7 5.7l1-1',
  image: 'M4 5h16v14H4zM4 16l5-5 4 4 2-2 5 5M15 9.5h.01',
  table: 'M3 5h18v14H3zM3 10h18M3 15h18M9 5v14M15 5v14',
  line: 'M4 12h16', pagebreak: 'M6 3v5h12V3M6 21v-5h12v5M3 12h2M8 12h2M14 12h2M19 12h2',
  clear: 'M5 5h12M11 5l-3 14M15 14l5 5M20 14l-5 5',
  highlight: 'M9 11l-5 5v4h4l5-5M9 11l5-5 4 4-5 5z',
  page: 'M6 3h9l5 5v13H6zM15 3v5h5',
  x: 'M6 6l12 12M18 6L6 18', check: 'M5 12l5 5L20 7', plus: 'M12 5v14M5 12h14', minus: 'M5 12h14',
  trash: 'M4 7h16M10 11v6M14 11v6M6 7l1 13h10l1-13M9 7V4h6v3',
  docs: 'M7 3h7l4 4v14H7zM10 11h6M10 15h6M10 7h2', sheets: 'M4 4h16v16H4zM4 10h16M4 15h16M10 4v16',
  slides: 'M3 5h18v12H3zM12 17v4M8 21h8', play: 'M7 4l13 8-13 8z',
  sigma: 'M18 5H6l6 7-6 7h12', sort: 'M7 4v16M4 17l3 3 3-3M17 20V4M14 7l3-3 3 3', filter: 'M3 5h18l-7 8v6l-4 2v-8z',
  chart: 'M4 20V10M10 20V4M16 20v-7M3 20h18', copy: 'M8 8h12v12H8zM16 8V4H4v12h4',
  text: 'M5 6V4h14v2M12 4v16M9 20h6', shape: 'M4 4h9v9H4zM17 11a4 4 0 1 0 0 8a4 4 0 1 0 0-8z',
  up: 'M12 19V5M6 11l6-6 6 6', down: 'M12 5v14M6 13l6 6 6-6', front: 'M8 8h12v12H8zM4 4h12v4M4 4v12h4',
  freeze: 'M3 3h18v18H3zM3 9h18M9 3v18', merge: 'M3 5h18v14H3zM8 12h8M10 10l-2 2 2 2M14 10l2 2-2 2',
  wrap: 'M4 6h16M4 12h13a3 3 0 0 1 0 6h-4M15 16l-2 2 2 2M4 18h5',
  percent: 'M19 5L5 19M6.5 4a2.5 2.5 0 1 0 0 5a2.5 2.5 0 1 0 0-5zM17.5 15a2.5 2.5 0 1 0 0 5a2.5 2.5 0 1 0 0-5z',
  border: 'M3 3h18v18H3z', fill: 'M5 11l7-7 7 7-7 7zM19 15s2 2.4 2 3.5a2 2 0 0 1-4 0c0-1.1 2-3.5 2-3.5z',
  record: 'M12 4a8 8 0 1 0 0 16a8 8 0 1 0 0-16z', stop: 'M6 6h12v12H6z', pause: 'M8 5v14M16 5v14',
  camera: 'M4 7h3l2-3h6l2 3h3v12H4zM12 10a3.5 3.5 0 1 0 0 7a3.5 3.5 0 1 0 0-7z',
  crop: 'M6 2v14h14M2 6h14v14', arrow: 'M5 19L19 5M10 5h9v9', pen: 'M4 20l4-1L19 8l-3-3L5 16zM14 7l3 3',
  rect: 'M4 6h16v12H4z', ellipse: 'M12 6c4.4 0 8 2.7 8 6s-3.6 6-8 6-8-2.7-8-6 3.6-6 8-6z', blur: 'M4 4h16v16H4zM4 12h16M12 4v16',
  rotate: 'M20 11a8 8 0 1 0-2.3 5.7M20 4v7h-7', flip: 'M12 3v18M8 7L4 12l4 5M16 7l4 5-4 5', sun: 'M12 8a4 4 0 1 0 0 8a4 4 0 1 0 0-8zM12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4',
  person: 'M12 4a4 4 0 1 0 0 8a4 4 0 1 0 0-8zM4 21a8 8 0 0 1 16 0', wand: 'M4 20L16 8M14 4v2M18 6h2M18 2l-1 1M20 10h-2M12 6l2 2',
  resize: 'M4 9V4h5M20 15v5h-5M4 4l7 7M20 20l-7-7',
};
const icon = (name, cls = 'i') => `<svg class="${cls}" viewBox="0 0 24 24" aria-hidden="true"><path d="${ICONS[name] || ''}"/></svg>`;
function fillIcons(root = document) {
  for (const el of $$('[data-icon]', root)) { el.insertAdjacentHTML('afterbegin', icon(el.dataset.icon)); el.removeAttribute('data-icon'); }
  for (const el of $$('[data-key]', root)) { el.title = (el.title || '') + ' (' + keyLabel(el.dataset.key) + ')'; el.removeAttribute('data-key'); }
}

/* ---------- toast, theme ---------- */
let toastTimer = 0;
function toast(msg, ms = 3200) {
  let t = $('#toast');
  if (!t) { t = h('div', { id: 'toast', role: 'status' }); document.body.append(t); }
  t.textContent = msg; t.hidden = false;
  clearTimeout(toastTimer); toastTimer = setTimeout(() => { t.hidden = true; }, ms);
}
const THEME_KEY = 'local-office-theme';
function initTheme() {
  let pref = null;
  try { pref = localStorage.getItem(THEME_KEY); } catch {}
  const dark = pref ? pref === 'dark' : matchMedia('(prefers-color-scheme: dark)').matches;
  document.body.classList.toggle('dark', dark);
}
function toggleTheme() {
  const dark = !document.body.classList.contains('dark');
  document.body.classList.toggle('dark', dark);
  try { localStorage.setItem(THEME_KEY, dark ? 'dark' : 'light'); } catch {}
}

/* ---------- menus ---------- */
let openMenuEl = null;
function closeMenu() { if (openMenuEl) { openMenuEl.remove(); openMenuEl = null; } }
// items: {label, key, icon, run, disabled} | 'sep' | {head}
function showMenu(anchor, items, opts = {}) {
  closeMenu();
  const m = h('div', { class: 'menu', role: 'menu' });
  for (const it of items) {
    if (!it) continue;
    if (it === 'sep') { m.append(h('hr')); continue; }
    if (it.head) { m.append(h('div', { class: 'mh' }, it.head)); continue; }
    const b = h('button', { type: 'button', role: 'menuitem', disabled: it.disabled || null,
      html: (it.icon ? icon(it.icon) : '') + `<span></span>` + (it.key ? `<span class="k">${keyLabel(it.key)}</span>` : '') });
    b.querySelector('span').textContent = it.label;
    b.addEventListener('click', () => { closeMenu(); it.run && it.run(); });
    m.append(b);
  }
  document.body.append(m);
  const r = opts.at || anchor.getBoundingClientRect();
  const mw = m.offsetWidth, mh = m.offsetHeight;
  let x = opts.at ? r.x : r.left, y = opts.at ? r.y : r.bottom + 4;
  if (x + mw > innerWidth - 6) x = Math.max(6, (opts.at ? r.x : r.right) - mw);
  if (y + mh > innerHeight - 6) y = Math.max(6, (opts.at ? r.y : r.top) - mh - 4);
  m.style.left = x + 'px'; m.style.top = y + 'px';
  openMenuEl = m;
  const first = m.querySelector('button:not([disabled])'); first && first.focus({ preventScroll: true });
  m.addEventListener('keydown', e => {
    const bs = $$('button:not([disabled])', m), i = bs.indexOf(document.activeElement);
    if (e.key === 'ArrowDown') { e.preventDefault(); bs[(i + 1) % bs.length].focus(); }
    else if (e.key === 'ArrowUp') { e.preventDefault(); bs[(i - 1 + bs.length) % bs.length].focus(); }
    else if (e.key === 'Escape') { e.preventDefault(); closeMenu(); anchor && anchor.focus && anchor.focus(); }
  });
  return m;
}
document.addEventListener('mousedown', e => { if (openMenuEl && !openMenuEl.contains(e.target)) closeMenu(); }, true);
addEventListener('blur', closeMenu);
addEventListener('resize', closeMenu);

/* ---------- dialogs ---------- */
// ask({title, text, html, body: Node, buttons: [{label, value, primary, danger}]}) -> resolves to the clicked value (null on Escape)
function ask({ title, text, html, body, buttons = [{ label: 'OK', value: true, primary: true }], onOpen }) {
  return new Promise(resolve => {
    const d = h('dialog'), box = h('div', { class: 'dlg' });
    if (title) box.append(h('h2', {}, title));
    if (text) box.append(h('p', {}, text));
    if (html) box.append(h('div', { html }));
    if (body) box.append(body);
    const acts = h('div', { class: 'acts' });
    let result = null;
    for (const b of buttons) {
      acts.append(h('button', { type: 'button', class: (b.primary ? 'primary ' : '') + (b.danger ? 'danger' : ''),
        onclick: () => { if (b.check && !b.check(d)) return; result = b.value; d.close(); } }, b.label));
    }
    box.append(acts); d.append(box); document.body.append(d);
    d.addEventListener('close', () => { d.remove(); resolve(result); });
    d.addEventListener('keydown', e => {
      if (e.key === 'Enter' && !e.shiftKey && e.target.tagName !== 'TEXTAREA' && e.target.tagName !== 'BUTTON') {
        const p = buttons.find(b => b.primary); if (p) { e.preventDefault(); if (p.check && !p.check(d)) return; result = p.value; d.close(); }
      }
    });
    d.showModal();
    const f = box.querySelector('input, select, textarea') || acts.querySelector('.primary');
    f && f.focus();
    onOpen && onOpen(d);
  });
}
const confirmAsk = (title, text, okLabel = 'OK', danger = false) =>
  ask({ title, text, buttons: [{ label: 'Cancel', value: false }, { label: okLabel, value: true, primary: !danger, danger }] });

/* ---------- XML + ZIP (Word, Excel and PowerPoint files are ZIP folders of XML) ---------- */
const xmlEsc = s => String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '')
  .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const htmlEsc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
function parseXml(text) {
  const doc = new DOMParser().parseFromString(text, 'application/xml');
  if (doc.getElementsByTagName('parsererror').length) throw new Error('A part of this file is damaged and could not be read.');
  return doc;
}
// Children / descendants by local name, ignoring namespace prefixes (w:p, a:t ...).
const kids = (el, name) => el ? Array.from(el.children).filter(c => !name || c.localName === name) : [];
const kid = (el, name) => el ? Array.from(el.children).find(c => c.localName === name) || null : null;
const desc = (el, name) => el ? Array.from(el.getElementsByTagNameNS('*', name)) : [];
const attr = (el, name) => {
  if (!el) return null;
  for (const a of el.attributes) if (a.localName === name) return a.value;
  return null;
};

const CRC_T = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
function crc32(b) { let c = 0xFFFFFFFF; for (let i = 0; i < b.length; i++) c = CRC_T[(c ^ b[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
async function deflateRaw(data) {
  if (typeof CompressionStream !== 'function') return null;
  try { return new Uint8Array(await new Response(new Blob([data]).stream().pipeThrough(new CompressionStream('deflate-raw'))).arrayBuffer()); }
  catch { return null; }
}
// entries: [{name, data: string|Uint8Array}] -> Blob. XML is compressed; pictures (already compressed) are stored.
async function makeZip(entries, mime = 'application/zip') {
  const enc = new TextEncoder(), parts = [], central = [], now = new Date();
  const dt = ((now.getHours() << 11) | (now.getMinutes() << 5) | (now.getSeconds() >> 1)) & 0xFFFF;
  const dd = (((now.getFullYear() - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate()) & 0xFFFF;
  let off = 0;
  for (const e of entries) {
    const name = enc.encode(e.name), data = typeof e.data === 'string' ? enc.encode(e.data) : e.data, crc = crc32(data);
    let body = data, method = 0;
    if (!/\.(png|jpe?g|gif|zip|mp4|webm|m4a)$/i.test(e.name) && data.length > 200) {
      const z = await deflateRaw(data);
      if (z && z.length < data.length) { body = z; method = 8; }
    }
    const lh = new DataView(new ArrayBuffer(30));
    lh.setUint32(0, 0x04034b50, true); lh.setUint16(4, 20, true); lh.setUint16(6, 0x0800, true); lh.setUint16(8, method, true);
    lh.setUint16(10, dt, true); lh.setUint16(12, dd, true); lh.setUint32(14, crc, true); lh.setUint32(18, body.length, true); lh.setUint32(22, data.length, true);
    lh.setUint16(26, name.length, true); lh.setUint16(28, 0, true);
    parts.push(new Uint8Array(lh.buffer), name, body);
    const c = new DataView(new ArrayBuffer(46));
    c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true); c.setUint16(8, 0x0800, true); c.setUint16(10, method, true);
    c.setUint16(12, dt, true); c.setUint16(14, dd, true); c.setUint32(16, crc, true); c.setUint32(20, body.length, true); c.setUint32(24, data.length, true);
    c.setUint16(28, name.length, true); c.setUint32(42, off, true);
    central.push(new Uint8Array(c.buffer), name);
    off += 30 + name.length + body.length;
  }
  const cdSize = central.reduce((n, p) => n + p.length, 0), end = new DataView(new ArrayBuffer(22));
  end.setUint32(0, 0x06054b50, true); end.setUint16(8, entries.length, true); end.setUint16(10, entries.length, true);
  end.setUint32(12, cdSize, true); end.setUint32(16, off, true);
  return new Blob([...parts, ...central, new Uint8Array(end.buffer)], { type: mime });
}
// -> Map(name -> Uint8Array)
async function unzip(src) {
  const buf = src instanceof Uint8Array ? src : new Uint8Array(await src.arrayBuffer());
  const dv = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
  let e = buf.length - 22;
  while (e >= 0 && dv.getUint32(e, true) !== 0x06054b50) e--;
  if (e < 0) throw new Error('This file is not in a format this app can open.');
  const count = dv.getUint16(e + 10, true), dec = new TextDecoder(), out = new Map();
  let p = dv.getUint32(e + 16, true);
  for (let i = 0; i < count; i++) {
    if (dv.getUint32(p, true) !== 0x02014b50) throw new Error('The file is damaged.');
    const flags = dv.getUint16(p + 8, true), method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true),
          nl = dv.getUint16(p + 28, true), xl = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true), lo = dv.getUint32(p + 42, true);
    const name = dec.decode(buf.subarray(p + 46, p + 46 + nl)).replace(/\\/g, '/').replace(/^\//, '');
    p += 46 + nl + xl + cl;
    if (name.endsWith('/')) continue;
    if (flags & 1) throw new Error('This file is password-protected. Remove the password in the program that made it, then try again.');
    const ds = lo + 30 + dv.getUint16(lo + 26, true) + dv.getUint16(lo + 28, true), raw = buf.subarray(ds, ds + csize);
    if (method === 0) out.set(name, raw.slice());
    else if (method === 8) {
      if (typeof DecompressionStream !== 'function') throw new Error('This browser is too old to open this file.');
      out.set(name, new Uint8Array(await new Response(new Blob([raw]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).arrayBuffer()));
    }
  }
  return out;
}
const zipText = (files, name) => { const b = files.get(name); return b ? new TextDecoder().decode(b) : null; };
const zipXml = (files, name) => { const t = zipText(files, name); return t == null ? null : parseXml(t); };
// Package relationships: rels file -> Map(id -> {target (resolved path), type, external})
function readRels(files, partPath) {
  const dir = partPath.includes('/') ? partPath.slice(0, partPath.lastIndexOf('/') + 1) : '';
  const relPath = dir + '_rels/' + partPath.slice(dir.length) + '.rels', map = new Map(), x = zipXml(files, relPath);
  if (!x) return map;
  for (const r of desc(x.documentElement, 'Relationship')) {
    const ext = attr(r, 'TargetMode') === 'External', t = attr(r, 'Target') || '';
    map.set(attr(r, 'Id'), { target: ext ? t : resolvePath(dir, t), type: (attr(r, 'Type') || '').split('/').pop(), external: ext });
  }
  return map;
}
function resolvePath(dir, target) {
  const parts = (target.startsWith('/') ? target.slice(1) : dir + target).split('/'), out = [];
  for (const p of parts) { if (p === '..') out.pop(); else if (p && p !== '.') out.push(p); }
  return out.join('/');
}

/* ---------- pictures ---------- */
const MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp', svg: 'image/svg+xml', tif: 'image/tiff', tiff: 'image/tiff', emf: 'image/x-emf', wmf: 'image/x-wmf' };
const mimeOf = name => MIME[(name.split('.').pop() || '').toLowerCase()] || 'application/octet-stream';
const extOfMime = m => ({ 'image/png': 'png', 'image/jpeg': 'jpeg', 'image/gif': 'gif', 'image/bmp': 'bmp' })[m] || 'png';
function bytesToB64(bytes) {
  let s = '';
  for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  return btoa(s);
}
const bytesToDataUrl = (bytes, mime) => `data:${mime};base64,${bytesToB64(bytes)}`;
function dataUrlToBytes(url) {
  const m = /^data:([^;,]*)(;base64)?,(.*)$/s.exec(url || '');
  if (!m) return null;
  let bytes;
  if (m[2]) { const bin = atob(m[3]); bytes = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i); }
  else bytes = new TextEncoder().encode(decodeURIComponent(m[3]));
  return { mime: m[1] || 'application/octet-stream', bytes };
}
const blobToDataUrl = blob => new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(r.result); r.onerror = () => rej(r.error); r.readAsDataURL(blob); });
const loadImg = src => new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = () => rej(new Error('This picture could not be read.')); i.src = src; });
// Office programs read PNG, JPEG and GIF everywhere; anything else is turned into PNG. Very large pictures are scaled down.
async function officePicture(dataUrl, maxSide = 2400) {
  const img = await loadImg(dataUrl), m = /^data:([^;,]*)/.exec(dataUrl), mime = m ? m[1] : '';
  const big = Math.max(img.naturalWidth, img.naturalHeight) > maxSide;
  if (!big && /^image\/(png|jpeg|gif)$/.test(mime)) return { url: dataUrl, w: img.naturalWidth, h: img.naturalHeight };
  const s = big ? maxSide / Math.max(img.naturalWidth, img.naturalHeight) : 1;
  const c = document.createElement('canvas'); c.width = Math.max(1, Math.round(img.naturalWidth * s)); c.height = Math.max(1, Math.round(img.naturalHeight * s));
  c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
  const jpeg = mime === 'image/jpeg';
  return { url: c.toDataURL(jpeg ? 'image/jpeg' : 'image/png', 0.9), w: c.width, h: c.height };
}

/* ---------- opening and saving files ---------- */
const FS_OK = typeof window.showOpenFilePicker === 'function' && !SELFTEST;
function downloadBlob(blob, name) {
  const a = h('a', { href: URL.createObjectURL(blob), download: name });
  document.body.append(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 30000);
}
// types: [{description, accept: {mime: ['.ext']}}] -> {file, handle} or null
async function pickFile(types) {
  if (FS_OK) {
    try {
      const [handle] = await showOpenFilePicker({ types, excludeAcceptAllOption: false, multiple: false });
      return { file: await handle.getFile(), handle };
    } catch (e) { if (e.name === 'AbortError') return null; }
  }
  return new Promise(resolve => {
    const inp = h('input', { type: 'file', accept: types.flatMap(t => Object.values(t.accept).flat()).join(','), style: 'display:none' });
    inp.addEventListener('change', () => { resolve(inp.files[0] ? { file: inp.files[0], handle: null } : null); inp.remove(); });
    inp.addEventListener('cancel', () => { resolve(null); inp.remove(); });
    document.body.append(inp); inp.click();
  });
}
// Writes to the same file when the browser allows it (Chrome, Edge); otherwise downloads a copy.
// Returns {handle, name, downloaded} or null when the person cancelled.
async function saveBlob(blob, name, types, handle, askWhere) {
  if (handle && !askWhere) {
    try {
      if (handle.queryPermission && (await handle.queryPermission({ mode: 'readwrite' })) !== 'granted' &&
          (await handle.requestPermission({ mode: 'readwrite' })) !== 'granted') throw new Error('no permission');
      const w = await handle.createWritable(); await w.write(blob); await w.close();
      return { handle, name: handle.name, downloaded: false };
    } catch (e) { if (e.name === 'AbortError') return null; }
  }
  if (FS_OK && typeof window.showSaveFilePicker === 'function') {
    try {
      const hd = await showSaveFilePicker({ suggestedName: name, types });
      const w = await hd.createWritable(); await w.write(blob); await w.close();
      return { handle: hd, name: hd.name, downloaded: false };
    } catch (e) { if (e.name === 'AbortError') return null; }
  }
  downloadBlob(blob, name);
  return { handle: null, name, downloaded: true };
}
/* ---------- AutoSave: like the switch in Word. A moment after each change, the open file is written again. ----------
   It only writes to a file the person chose (with Open, or with Save in Chrome or Edge), and only when the
   app kept that file because nothing in it was lost on opening. Without a file, the work is still kept in
   this browser (see crash recovery below) and AutoSave starts after the first Save. */
const AutoSave = {
  on: true, timer: 0, busy: false, gen: 0, state: '', error: '', asked: null, cfg: null,
  // cfg: {app, get: () => state with handle/dirty/saved, blob: async () => Blob, refresh, draft, save, banner}
  init(cfg) {
    this.cfg = cfg;
    if (!SELFTEST) try { this.on = localStorage.getItem('lo-autosave-' + cfg.app) !== 'off'; } catch {}
    const b = document.getElementById('bAutoSave');
    if (b && !b.dataset.wired) { b.dataset.wired = '1'; b.addEventListener('click', e => { if (e.detail) b.blur(); this.toggle(); }); }   // after a mouse click, typing goes back to the document
    this.paint();
  },
  paint() {
    const b = document.getElementById('bAutoSave'); if (!b) return;
    b.setAttribute('aria-checked', String(this.on));
    b.querySelector('.st').textContent = this.on ? 'On' : 'Off';
    b.title = this.on ? 'AutoSave is on: changes are saved to your file as you work. Click to turn it off.'
      : 'AutoSave is off: press Save to write your changes to the file. Click to turn it on.';
  },
  async toggle() {
    this.on = !this.on;
    if (!SELFTEST) try { localStorage.setItem('lo-autosave-' + this.cfg.app, this.on ? 'on' : 'off'); } catch {}
    this.paint(); this.state = '';
    if (this.on) {
      const st = this.cfg.get();
      // This click lets the browser ask where to save, or ask to write to the file.
      if (!st.handle || st.dirty) await this.cfg.save();
      else toast('AutoSave is on. Changes are saved to ' + st.handle.name + ' as you work.');
    } else toast('AutoSave is off. Press Save (Ctrl+S) to save your changes.');
    this.cfg.refresh();
  },
  changed() {
    this.gen++;
    if (!this.on || SELFTEST || !this.cfg) return;
    clearTimeout(this.timer); this.timer = setTimeout(() => this.run(), 1500);
  },
  async canWrite(handle) {
    if (!handle || typeof handle.createWritable !== 'function') return false;
    if (typeof handle.queryPermission !== 'function') return true;
    try { return (await handle.queryPermission({ mode: 'readwrite' })) === 'granted'; } catch { return false; }
  },
  async run() {
    clearTimeout(this.timer);
    const st = this.cfg.get();
    if (!this.on || !st.dirty || !st.handle) return false;
    if (this.busy) { this.changed(); return false; }
    if (!(await this.canWrite(st.handle))) { this.state = 'blocked'; this.cfg.refresh(); this.askToWrite(st.handle); return false; }
    this.busy = true; this.state = 'saving'; this.cfg.refresh();
    const g = this.gen, handle = st.handle;
    try {
      const blob = await this.cfg.blob();
      const w = await handle.createWritable(); await w.write(blob); await w.close();
      if (this.cfg.get().handle === handle) {
        st.saved = 'Saved to ' + handle.name;
        if (this.gen === g) st.dirty = false;
      }
      this.state = '';
    } catch (e) { this.state = 'failed'; this.error = (e && e.message) || String(e); }
    finally { this.busy = false; }
    this.cfg.refresh(); this.cfg.draft();
    if (this.state === '' && this.cfg.get().dirty) this.changed();   // more changes came in while saving
    return this.state === '';
  },
  // Writing to a file needs the person's OK once per file (a browser rule), and only a click can ask for it.
  askToWrite(handle) {
    if (this.asked === handle) return;
    this.asked = handle;
    this.cfg.banner(`AutoSave needs your OK to save changes to "${handle.name}".`, [{ label: 'Allow', run: async () => {
      try { if ((await handle.requestPermission({ mode: 'readwrite' })) === 'granted') { this.state = ''; await this.run(); } }
      catch (e) { this.state = 'failed'; this.error = (e && e.message) || String(e); this.cfg.refresh(); }
    } }]);
  },
  // Words for the save state next to the file name, or '' to use the app's own.
  label(st) {
    if (!this.on || !st.handle) return '';
    if (this.state === 'blocked' && st.dirty) return 'AutoSave is waiting for your OK';
    if (this.state === 'failed' && st.dirty) return 'AutoSave could not save: press Save';
    if (this.busy || st.dirty) return 'Saving…';
    return '';
  },
  tip(st) { return this.on && this.state === 'failed' && st.dirty ? this.error : ''; },
};
// A small switch for AutoSave and a check that it writes the file, for each app's self-test.
async function autoSaveSelftest(st, ext) {
  let written = null, perm = 'granted';
  const fake = { name: 'autosave-test.' + ext, queryPermission: async () => perm, requestPermission: async () => perm,
    createWritable: async () => ({ write: async b => { written = b; }, close: async () => {} }) };
  const was = { handle: st.handle, dirty: st.dirty, saved: st.saved, on: AutoSave.on };
  AutoSave.on = true; AutoSave.paint(); AutoSave.asked = fake;
  st.handle = fake; st.dirty = true;
  ok('autosave: switch shows on', document.getElementById('bAutoSave').getAttribute('aria-checked') === 'true');
  await AutoSave.run();
  const head = written ? new Uint8Array(await written.slice(0, 2).arrayBuffer()) : [];
  ok('autosave: writes the file', head[0] === 0x50 && head[1] === 0x4B);
  ok('autosave: marks it saved', st.dirty === false && st.saved === 'Saved to ' + fake.name);
  written = null; perm = 'prompt'; st.dirty = true;
  await AutoSave.run();
  ok('autosave: waits for permission', written === null && st.dirty === true && /waiting/.test(document.getElementById('saveState').textContent));
  perm = 'granted'; AutoSave.on = false; AutoSave.state = '';
  await AutoSave.run();
  ok('autosave: off writes nothing', written === null && st.dirty === true);
  Object.assign(st, { handle: was.handle, dirty: was.dirty, saved: was.saved });
  AutoSave.on = was.on; AutoSave.asked = null; AutoSave.state = ''; AutoSave.paint(); AutoSave.cfg.refresh();
}

// A file handed over by the Windows program, for "Open with" in File Explorer. The program puts
// window.__LO_OPEN = {name, path, b64} into its own copy of the page, because a page cannot read
// a file from disk by its path. Returns {file, path} once, or null.
function takeOpenedFile() {
  const p = window.__LO_OPEN; window.__LO_OPEN = null;
  if (!p || typeof p.b64 !== 'string' || !p.name) return null;
  const bin = atob(p.b64), u = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i);
  return { file: new File([u], p.name), path: p.path || p.name };
}
// After an opened file has loaded: say where it came from, unless the app already showed a note about it.
function noteOpenedFile(path, show) {
  if (!document.getElementById('banner').hidden) return;
  show(`Opened ${path}. Saving asks where to keep it: choose this same file to replace it, or give it a new name.`);
}
const safeName = s => (String(s || '').replace(/[\\/:*?"<>|\u0000-\u001F]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 120)) || 'Untitled';
const baseName = n => n.replace(/\.[^.]+$/, '');
function enableDrop(onFile) {
  let depth = 0, overlay = null;
  const show = on => { if (on && !overlay) { overlay = h('div', { id: 'drop' }, 'Drop the file to open it'); document.body.append(overlay); } if (!on && overlay) { overlay.remove(); overlay = null; } };
  addEventListener('dragenter', e => { if (e.dataTransfer && Array.from(e.dataTransfer.types).includes('Files')) { depth++; show(true); } });
  addEventListener('dragleave', () => { if (--depth <= 0) { depth = 0; show(false); } });
  addEventListener('dragover', e => { if (overlay) e.preventDefault(); });
  addEventListener('drop', e => {
    if (!overlay) return;
    e.preventDefault(); depth = 0; show(false);
    const f = e.dataTransfer.files[0];
    if (f) {
      const item = e.dataTransfer.items && e.dataTransfer.items[0];
      Promise.resolve(item && item.getAsFileSystemHandle && !SELFTEST ? item.getAsFileSystemHandle().catch(() => null) : null)
        .then(handle => onFile(f, handle && handle.kind === 'file' ? handle : null));
    }
  });
}

/* ---------- crash recovery: unsaved work is kept in this browser until it is saved ---------- */
const RECOVERY_DB = SELFTEST ? 'local-office-selftest' : 'local-office';
function idb() {
  return new Promise((res, rej) => {
    const r = indexedDB.open(RECOVERY_DB, 1);
    r.onupgradeneeded = () => r.result.createObjectStore('drafts');
    r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
  });
}
async function idbDo(mode, fn) {
  const db = await idb();
  try {
    return await new Promise((res, rej) => {
      const tx = db.transaction('drafts', mode), st = tx.objectStore('drafts'), req = fn(st);
      tx.oncomplete = () => res(req && req.result); tx.onerror = () => rej(tx.error); tx.onabort = () => rej(tx.error);
    });
  } finally { db.close(); }
}
const putDraft = (app, value) => idbDo('readwrite', st => st.put(value, app)).then(() => true, () => false);
const getDraft = app => idbDo('readonly', st => st.get(app)).catch(() => null);
const clearDraft = app => idbDo('readwrite', st => st.delete(app)).catch(() => {});

/* ---------- undo history (snapshots) ---------- */
class History {
  constructor(get, set, { limit = 200, maxBytes = 60e6 } = {}) { this.get = get; this.set = set; this.limit = limit; this.maxBytes = maxBytes; this.reset(); }
  reset() { this.undoStack = []; this.redoStack = []; this.last = null; this.lastTime = 0; this.lastKind = ''; }
  // Call before a change. kind groups quick successive changes of the same kind (typing) into one step.
  push(kind = '') {
    const now = Date.now();
    if (kind && kind === this.lastKind && now - this.lastTime < 1200) { this.lastTime = now; return; }
    const s = this.get();
    if (this.undoStack.length && this.undoStack[this.undoStack.length - 1].data === s.data) { this.lastKind = kind; this.lastTime = now; return; }
    this.undoStack.push(s); this.redoStack = []; this.lastKind = kind; this.lastTime = now;
    let bytes = this.undoStack.reduce((n, x) => n + (x.data ? x.data.length : 0), 0);
    while (this.undoStack.length > this.limit || (bytes > this.maxBytes && this.undoStack.length > 3)) bytes -= (this.undoStack.shift().data || '').length;
  }
  undo() { if (!this.undoStack.length) return false; this.redoStack.push(this.get()); this.set(this.undoStack.pop()); this.lastKind = ''; return true; }
  redo() { if (!this.redoStack.length) return false; this.undoStack.push(this.get()); this.set(this.redoStack.pop()); this.lastKind = ''; return true; }
  get canUndo() { return this.undoStack.length > 0; }
  get canRedo() { return this.redoStack.length > 0; }
}

/* ---------- colors ---------- */
function toHex(c) {
  if (!c) return null;
  c = String(c).trim().toLowerCase();
  if (c === 'transparent' || c === 'inherit' || c === 'initial' || c === 'currentcolor') return null;
  let m = /^#([0-9a-f]{3})$/.exec(c);
  if (m) return m[1].split('').map(x => x + x).join('').toUpperCase();
  m = /^#([0-9a-f]{6})/.exec(c);
  if (m) return m[1].toUpperCase();
  m = /^rgba?\(\s*(\d+)[\s,]+(\d+)[\s,]+(\d+)(?:[\s,/]+([\d.]+%?))?\s*\)$/.exec(c);
  if (m) {
    if (m[4] != null && parseFloat(m[4]) === 0) return null;
    return [m[1], m[2], m[3]].map(v => clamp(+v, 0, 255).toString(16).padStart(2, '0')).join('').toUpperCase();
  }
  const NAMED = { black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00', gray: '808080', grey: '808080', orange: 'FFA500', purple: '800080', navy: '000080', teal: '008080', maroon: '800000', silver: 'C0C0C0', lime: '00FF00', aqua: '00FFFF', cyan: '00FFFF', fuchsia: 'FF00FF', magenta: 'FF00FF', olive: '808000', darkblue: '00008B', darkred: '8B0000', darkgreen: '006400', lightgray: 'D3D3D3', darkgray: 'A9A9A9', pink: 'FFC0CB' };
  return NAMED[c] || null;
}
const PALETTE = ['000000', '434343', '666666', '999999', 'B7B7B7', 'D9D9D9', 'EFEFEF', 'FFFFFF',
  '980000', 'FF0000', 'FF9900', 'FFFF00', '00FF00', '00FFFF', '4A86E8', '0000FF', '9900FF', 'FF00FF',
  'E6B8AF', 'F4CCCC', 'FCE5CD', 'FFF2CC', 'D9EAD3', 'D0E0E3', 'C9DAF8', 'CFE2F3', 'D9D2E9', 'EAD1DC',
  'CC4125', 'E06666', 'F6B26B', 'FFD966', '93C47D', '76A5AF', '6D9EEB', '6FA8DC', '8E7CC3', 'C27BA0',
  '85200C', '990000', 'B45F06', 'BF9000', '38761D', '134F5C', '1155CC', '0B5394', '351C75', '741B47'];
// Color picker menu: onPick(hex or null for "none")
function colorMenu(anchor, onPick, { noneLabel = 'No color' } = {}) {
  closeMenu();
  const m = h('div', { class: 'menu', style: 'min-width:0;padding:8px' });
  const none = h('button', { type: 'button', style: 'justify-content:center;margin-bottom:6px', onclick: () => { closeMenu(); onPick(null); } }, noneLabel);
  const grid = h('div', { style: 'display:grid;grid-template-columns:repeat(10,20px);gap:3px' });
  for (const c of PALETTE) grid.append(h('button', { type: 'button', title: '#' + c, 'aria-label': '#' + c,
    style: `width:20px;height:20px;padding:0;border-radius:4px;border:1px solid rgba(0,0,0,.15);background:#${c}`,
    onclick: () => { closeMenu(); onPick(c); } }));
  const custom = h('input', { type: 'color', value: '#2563eb', style: 'width:100%;height:28px;margin-top:8px;padding:0;border:0;background:none', title: 'More colors' });
  custom.addEventListener('change', () => { closeMenu(); onPick(custom.value.slice(1).toUpperCase()); });
  m.append(none, grid, custom); document.body.append(m);
  const r = anchor.getBoundingClientRect();
  m.style.left = Math.min(r.left, innerWidth - m.offsetWidth - 6) + 'px';
  m.style.top = (r.bottom + 4 + m.offsetHeight > innerHeight ? Math.max(6, r.top - m.offsetHeight - 4) : r.bottom + 4) + 'px';
  openMenuEl = m;
}

/* ---------- about + leave-page guard ---------- */
function aboutDialog({ name, version, what, shortcuts = [], repo = 'github.com/Naga15/local-office' }) {
  const sc = shortcuts.length ? '<h2 style="font-size:15px;margin-top:14px">Keyboard shortcuts</h2><div class="grid2">' +
    shortcuts.map(([k, d]) => `<kbd>${htmlEsc(keyLabel(k))}</kbd><span>${htmlEsc(d)}</span>`).join('') + '</div>' : '';
  return ask({ title: `${name} ${version}`, html:
    `<p>${htmlEsc(what)}</p>
     <p><b>Your files stay on your computer.</b> ${htmlEsc(name)} works without the internet, and this page is locked so it cannot
     connect to anything: no uploads, no tracking, no ads, no account.</p>
     <p><b>AutoSave</b> (the switch next to the name) saves your changes into your file as you work, once the file is open
     or saved in Chrome or Edge. Until then, and in other browsers, your work is kept in this browser until you press Save.</p>
     <p class="muted">Free and open source under the MIT licence${repo ? ` (${htmlEsc(repo)})` : ''}. Provided "as is", without warranty of any kind.
     Keep copies of important files.</p>
     <p class="muted">This is version ${htmlEsc(version)}. <a href="https://${htmlEsc(repo)}/releases/latest" target="_blank" rel="noopener">Check for updates</a>
     opens the download page in your browser. ${htmlEsc(name)} never checks by itself.</p>${sc}` });
}
function guardUnload(isDirty) {
  addEventListener('beforeunload', e => { if (!SELFTEST && isDirty()) { e.preventDefault(); e.returnValue = ''; } });
}

/* ---------- self-test harness (open the page with ?selftest=1) ---------- */
const TEST = { pass: 0, fail: 0, out: null };
function ok(name, cond, detail) {
  if (cond) TEST.pass++; else TEST.fail++;
  const line = (cond ? 'PASS ' : 'FAIL ') + name + (!cond && detail != null ? '  -> ' + String(detail).slice(0, 400) : '');
  if (TEST.out) TEST.out.textContent += '\n' + line;
  if (!cond) console.error(line);
}
async function runSelftest(fn) {
  const pre = h('pre', { id: 'selftest' }, 'SELFTEST running…'); document.body.prepend(pre); TEST.out = pre;
  try { await fn(); } catch (e) { ok('selftest crashed', false, (e && e.stack) || e); }
  pre.textContent += `\nSELFTEST DONE pass=${TEST.pass} fail=${TEST.fail}`;
  document.title = `SELFTEST DONE pass=${TEST.pass} fail=${TEST.fail}`;
}
// Shared checks: the privacy lock must block the internet, and the ZIP code must round-trip.
async function coreSelftest() {
  let blocked = false;
  try { await fetch('https://example.com/', { mode: 'no-cors' }); } catch { blocked = true; }
  ok('privacy lock blocks internet requests', blocked);
  const csp = $('meta[http-equiv="Content-Security-Policy"]');
  ok('privacy lock present', !!csp && /connect-src 'none'/.test(csp.content));
  const big = 'x'.repeat(5000) + 'é✓';
  const z = await makeZip([{ name: 'a.xml', data: big }, { name: 'img/b.png', data: new Uint8Array([1, 2, 3, 250]) }]);
  const back = await unzip(z);
  ok('zip round trip (compressed text)', zipText(back, 'a.xml') === big);
  ok('zip round trip (stored bytes)', back.get('img/b.png') && back.get('img/b.png').join() === '1,2,3,250');
  ok('path resolve', resolvePath('word/', '../media/x.png') === 'media/x.png' && resolvePath('ppt/slides/', '../media/a.png') === 'ppt/media/a.png');
  ok('colors', toHex('rgb(255, 0, 16)') === 'FF0010' && toHex('#abc') === 'AABBCC' && toHex('transparent') === null);
  const hs = new History(() => ({ data: String(hs._v) }), s => { hs._v = +s.data; }); hs._v = 1;
  hs.push(); hs._v = 2; hs.push(); hs._v = 3; hs.undo(); const a = hs._v; hs.undo(); const b = hs._v; hs.redo();
  ok('undo history', a === 2 && b === 1 && hs._v === 2);
  await putDraft('selftest', { v: 42 }); const d = await getDraft('selftest'); await clearDraft('selftest');
  ok('recovery storage', d && d.v === 42 && (await getDraft('selftest')) == null);
}
