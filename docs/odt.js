/* OpenDocument text (.odt, from LibreOffice Writer and others), read into the same editor blocks as .docx files:
   headings, paragraphs, bold/italic/underline/colours, lists, tables, links and pictures. */

function odfInText(el) {   // text of a node with ODF's encoded spaces, tabs and line breaks
  let s = '';
  for (const n of el.childNodes) {
    if (n.nodeType === 3) s += n.nodeValue;
    else if (n.nodeType === 1) {
      if (n.localName === 's') s += ' '.repeat(+attr(n, 'c') || 1);
      else if (n.localName === 'tab') s += '\t';
      else if (n.localName === 'line-break') s += '\n';
      else s += odfInText(n);
    }
  }
  return s;
}
const odtLen = v => { const m = /^(-?[\d.]+)(in|cm|mm|pt|px|pc)?$/.exec(v || ''); if (!m) return null; return +m[1] * ({ in: 96, cm: 96 / 2.54, mm: 96 / 25.4, pt: 96 / 72, pc: 16, px: 1 }[m[2] || 'px']); };

async function importOdt(blob) {
  const files = await unzip(blob);
  const mime = (zipText(files, 'mimetype') || '').trim();
  const content = zipXml(files, 'content.xml');
  if (!content || (mime && !/^application\/vnd\.oasis\.opendocument\.text(-template|-master)?$/.test(mime))) throw new Error('This is not an OpenDocument text file.');
  const root = content.documentElement, body = desc(root, 'text').find(e => e.parentElement && e.parentElement.localName === 'body');
  if (!body) throw new Error('This is not an OpenDocument text file.');
  const notes = new Set(), stylesXml = zipXml(files, 'styles.xml');
  // Styles: name -> { parent, text formatting, alignment, heading level, list style }
  const st = new Map(), listStyles = new Map();
  for (const s of [...desc(stylesXml && stylesXml.documentElement, 'style'), ...desc(root, 'style')]) {
    const tp = kid(s, 'text-properties'), pp = kid(s, 'paragraph-properties'), f = {};
    if (tp) {
      const w = attr(tp, 'font-weight'); if (w === 'bold' || +w >= 600) f.b = true; else if (w === 'normal') f.b = false;
      const it = attr(tp, 'font-style'); if (it === 'italic' || it === 'oblique') f.i = true; else if (it === 'normal') f.i = false;
      const u = attr(tp, 'text-underline-style'); if (u) f.u = u !== 'none';
      const lt = attr(tp, 'text-line-through-style'); if (lt) f.s = lt !== 'none';
      const c = attr(tp, 'color'); if (c && /^#[0-9a-f]{6}$/i.test(c)) f.color = c.slice(1).toUpperCase();
      const bg = attr(tp, 'background-color'); if (bg && /^#[0-9a-f]{6}$/i.test(bg)) f.bg = bg.slice(1).toUpperCase();
      const fs = attr(tp, 'font-size'); if (fs && /pt$/.test(fs)) f.size = parseFloat(fs);
      const fn = attr(tp, 'font-name') || attr(tp, 'font-family'); if (fn) f.font = fn.replace(/^'|'$/g, '');
      const pos = attr(tp, 'text-position'); if (pos) { if (/^super|^\d/.test(pos) && !/^-/.test(pos) && !/^0/.test(pos)) f.sup = true; else if (/^sub|^-/.test(pos)) f.sub = true; }
    }
    const align = pp && { center: 'center', end: 'right', right: 'right', justify: 'justify' }[attr(pp, 'text-align')];
    const ml = pp && odtLen(attr(pp, 'margin-left'));
    st.set(attr(s, 'name'), { parent: attr(s, 'parent-style-name'), display: attr(s, 'display-name') || attr(s, 'name'), f, align, ml, level: attr(s, 'default-outline-level'), list: attr(s, 'list-style-name'), family: attr(s, 'family') });
  }
  for (const ls of [...desc(stylesXml && stylesXml.documentElement, 'list-style'), ...desc(root, 'list-style')]) {
    const lv = new Map();
    for (const k of kids(ls)) lv.set(+attr(k, 'level') || 1, k.localName === 'list-level-style-number' ? { tag: 'OL', start: +attr(k, 'start-value') || 1 } : { tag: 'UL' });
    listStyles.set(attr(ls, 'name'), lv);
  }
  const chain = name => { const out = []; const seen = new Set(); while (name && st.has(name) && !seen.has(name)) { seen.add(name); out.push(st.get(name)); name = st.get(name).parent; } return out; };
  const fmtOf = name => { const f = {}; for (const s of chain(name).reverse()) Object.assign(f, s.f); return f; };
  const defSize = (() => { const d = desc(stylesXml && stylesXml.documentElement, 'default-style').find(e => attr(e, 'family') === 'paragraph'); const fs = d && attr(kid(d, 'text-properties'), 'font-size'); return fs ? parseFloat(fs) : 12; })();
  const ctx = { defSize, defFont: null };
  const blockFor = (el, name) => {
    if (el.localName === 'h') { const lvl = +attr(el, 'outline-level') || 1; return h('h' + Math.min(4, lvl)); }
    for (const s of chain(name)) {
      const d = (s.display || '').toLowerCase();
      if (d === 'title') return h('p', { class: 'title' });
      if (/^heading[ _]?([1-9])$/.test(d)) return h('h' + Math.min(4, +/([1-9])$/.exec(d)[1]));
      if (d === 'quotations' || d === 'quote') return h('blockquote');
      if (d === 'preformatted text' || d === 'preformatted_20_text') return h('pre');
    }
    return h('p');
  };
  const picture = fr => {
    const im = kid(fr, 'image'); if (!im) return null;
    const href = attr(im, 'href') || ''; if (/^[a-z]+:/i.test(href)) return null;
    const bytes = files.get(href.replace(/^\.\//, '')); if (!bytes) return null;
    const mime = mimeOf(href);
    if (!/^image\/(png|jpeg|gif|bmp|webp)$/.test(mime)) { notes.add('some pictures in other formats'); return document.createTextNode('[picture]'); }
    const img = h('img', { src: bytesToDataUrl(bytes, mime), alt: (kid(fr, 'desc') && kid(fr, 'desc').textContent) || attr(fr, 'name') || '' });
    const w = odtLen(attr(fr, 'width')); if (w) img.setAttribute('width', Math.round(w));
    return img;
  };
  // Inline content of a paragraph: spans, links, spaces, pictures.
  const inline = (el, f, out, link) => {
    for (const n of el.childNodes) {
      if (n.nodeType === 3) { if (n.nodeValue) out.push(wrapLink(styledNode(n.nodeValue, f, ctx), link)); continue; }
      if (n.nodeType !== 1) continue;
      const ln = n.localName;
      if (ln === 'span') inline(n, { ...f, ...fmtOf(attr(n, 'style-name')) }, out, link);
      else if (ln === 'a') { const href = attr(n, 'href') || ''; inline(n, f, out, /^(https?:|mailto:)/i.test(href) ? href : link); }
      else if (ln === 's') out.push(wrapLink(styledNode(' '.repeat(+attr(n, 'c') || 1), f, ctx), link));
      else if (ln === 'tab') out.push(wrapLink(styledNode('\t', f, ctx), link));
      else if (ln === 'line-break') out.push(h('br'));
      else if (ln === 'frame') { const p = picture(n); if (p) out.push(p); else if (desc(n, 'text-box').length) notes.add('text boxes'); }
      else if (ln === 'note') notes.add('footnotes');
      else if (ln === 'annotation') notes.add('comments');
      else if (/^(bookmark|bookmark-start|bookmark-end|reference-mark|soft-page-break|sequence-decls|annotation-end|change|change-start|change-end)$/.test(ln)) continue;
      else inline(n, f, out, link);   // fields (page numbers, dates...) keep their shown text
    }
  };
  const wrapLink = (node, link) => { if (!link) return node; const a = h('a', { href: link }); a.append(node); return a; };
  const para = el => {
    const name = attr(el, 'style-name'), b = blockFor(el, name), s = chain(name), al = s.map(x => x.align).find(Boolean), ml = s.map(x => x.ml).find(x => x != null);
    if (al) b.style.textAlign = al;
    if (ml >= 20 && b.tagName !== 'BLOCKQUOTE') b.style.marginLeft = Math.round(ml) + 'px';
    const out = []; inline(el, fmtOf(name), out, null);
    if (out.length) b.append(...out); else b.append(h('br'));
    return b;
  };
  const list = (el, level, styleName) => {
    const sn = attr(el, 'style-name') || styleName, lv = (listStyles.get(sn) || new Map()).get(level) || { tag: 'UL' };
    const L = h(lv.tag.toLowerCase()); if (lv.tag === 'OL' && lv.start > 1) L.setAttribute('start', lv.start);
    for (const it of kids(el)) {
      if (it.localName !== 'list-item' && it.localName !== 'list-header') continue;
      const li = h('li');
      for (const k of kids(it)) {
        if (k.localName === 'list') li.append(list(k, level + 1, sn));
        else if (k.localName === 'p' || k.localName === 'h') { const p = para(k); if (!li.childNodes.length && p.tagName === 'P' && !p.className) { li.append(...p.childNodes); if (p.style.textAlign) li.style.textAlign = p.style.textAlign; } else li.append(p); }
      }
      if (!li.childNodes.length) li.append(h('br'));
      L.append(li);
    }
    return L;
  };
  const table = el => {
    const t = h('table'), tbody = h('tbody'); t.append(tbody);
    const rows = el => kids(el).flatMap(k => k.localName === 'table-row' ? [k] : /^table-(header-rows|row-group|rows)$/.test(k.localName) ? rows(k) : []);
    const head = kid(el, 'table-header-rows');
    for (const tr of rows(el)) {
      const row = h('tr'), isHead = head && tr.parentElement === head;
      for (const tc of kids(tr)) {
        if (tc.localName !== 'table-cell') continue;
        const td = h(isHead ? 'th' : 'td');
        const cs = +attr(tc, 'number-columns-spanned') || 1, rs = +attr(tc, 'number-rows-spanned') || 1;
        if (cs > 1) td.colSpan = cs; if (rs > 1) td.rowSpan = rs;
        blocks(kids(tc), td);
        if (!td.childNodes.length) td.append(h('p', {}, h('br')));
        row.append(td);
      }
      if (isHead) { let th = t.querySelector('thead'); if (!th) { th = h('thead'); t.prepend(th); } th.append(row); } else tbody.append(row);
    }
    return t;
  };
  const blocks = (els, parent) => {
    for (const el of els) {
      const ln = el.localName;
      if (ln === 'p' || ln === 'h') parent.append(para(el));
      else if (ln === 'list') parent.append(list(el, 1, null));
      else if (ln === 'table') parent.append(table(el));
      else if (ln === 'section' || ln === 'index-body' || ln === 'soft-page-break') blocks(kids(el), parent);
      else if (/^(table-of-content|alphabetical-index|illustration-index|bibliography)$/.test(ln)) { const b = kid(el, 'index-body'); if (b) blocks(kids(b), parent); }
      else if (ln === 'frame') { const p = picture(el); if (p) parent.append(h('p', {}, p)); }
    }
  };
  const frag = document.createDocumentFragment();
  blocks(kids(body), frag);
  if (!frag.childNodes.length) frag.append(h('p', {}, h('br')));
  // Page size and margins from the first page layout.
  const setup = { size: 'letter', orient: 'portrait', margin: 'normal', pageNumbers: false };
  const pl = desc(stylesXml && stylesXml.documentElement, 'page-layout-properties')[0];
  if (pl) {
    let w = odtLen(attr(pl, 'page-width')) / 96, hgt = odtLen(attr(pl, 'page-height')) / 96;
    if (w && hgt) {
      if (attr(pl, 'print-orientation') === 'landscape' || w > hgt) { setup.orient = 'landscape'; [w, hgt] = [hgt, w]; }
      setup.size = Math.abs(w - 8.27) < 0.15 ? 'a4' : Math.abs(hgt - 14) < 0.2 ? 'legal' : 'letter';
    }
    const l = odtLen(attr(pl, 'margin-left')); if (l) setup.margin = Object.entries(MARGINS).reduce((best, [k, v]) => Math.abs(v - l / 96) < Math.abs(MARGINS[best] - l / 96) ? k : best, 'normal');
  }
  if (desc(stylesXml && stylesXml.documentElement, 'page-number').length) setup.pageNumbers = true;
  if (desc(stylesXml && stylesXml.documentElement, 'header').some(x => x.textContent.trim()) || desc(stylesXml && stylesXml.documentElement, 'footer').some(x => x.textContent.trim() && !desc(x, 'page-number').length)) notes.add('headers and footers');
  return { frag, setup, notes: [...notes], ownFile: false };
}
