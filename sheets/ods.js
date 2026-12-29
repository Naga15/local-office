/* OpenDocument spreadsheets (.ods, from LibreOffice Calc and others), read into the same workbook as .xlsx files.
   Formulas are turned from the OpenDocument form, of:=SUM([.A1:.B2];[$Sheet2.C3]), into the form used here, SUM(A1:B2,Sheet2!C3). */

function odsFormula(f) {
  let s = f.replace(/^(?:of|msoxl|ooow):/i, '').replace(/^=/, '');
  const sheetOf = n => { n = n.replace(/^\$/, ''); return /^'.*'$/.test(n) ? n : /^[A-Za-z_][\w.]*$/.test(n) ? n : `'${n.replace(/'/g, "''")}'`; };
  s = s.replace(/\[([^\]]+)\]/g, (whole, ref) => {
    let first = null;
    const parts = ref.split(':').map(part => {
      const m = part.match(/^(\$?(?:'(?:[^']|'')+'|[^.']+))?\.(\$?[A-Z]{1,3}\$?\d+|\$?[A-Z]{1,3}|\$?\d+)$/i);
      if (!m) return null;
      const sheet = m[1] ? sheetOf(m[1]) : '';
      const out = (sheet && sheet !== first ? sheet + '!' : '') + m[2].toUpperCase();
      if (first === null) first = sheet;
      return out;
    });
    return parts.includes(null) ? whole : parts.join(':');
  });
  let out = '', q = false;
  for (const ch of s) { if (ch === '"') q = !q; out += !q && ch === ';' ? ',' : ch; }
  return out;
}

// The text of a cell or paragraph, with ODF's encoded spaces, tabs and line breaks.
function odfText(el) {
  let s = '';
  for (const n of el.childNodes) {
    if (n.nodeType === 3) s += n.nodeValue;
    else if (n.nodeType === 1) {
      const ln = n.localName;
      if (ln === 's') s += ' '.repeat(+attr(n, 'c') || 1);
      else if (ln === 'tab') s += '\t';
      else if (ln === 'line-break') s += '\n';
      else if (ln === 'annotation' || ln === 'note') continue;
      else s += odfText(n);
    }
  }
  return s;
}
const odfLen = v => { const m = /^([\d.]+)(in|cm|mm|pt|px|pc)?$/.exec(v || ''); if (!m) return null; const k = { in: 96, cm: 96 / 2.54, mm: 96 / 25.4, pt: 96 / 72, pc: 16, px: 1 }[m[2] || 'px']; return +m[1] * k; };
const odfColor = c => (c && /^#[0-9a-f]{6}$/i.test(c) ? c.slice(1).toUpperCase() : null);

async function importOds(blob) {
  const files = await unzip(blob);
  const mime = (zipText(files, 'mimetype') || '').trim();
  const content = zipXml(files, 'content.xml');
  if (!content || (mime && mime !== 'application/vnd.oasis.opendocument.spreadsheet' && mime !== 'application/vnd.oasis.opendocument.spreadsheet-template'))
    throw new Error('This is not an OpenDocument spreadsheet.');
  const root = content.documentElement, ss = desc(root, 'spreadsheet')[0];
  if (!ss) throw new Error('This is not an OpenDocument spreadsheet.');
  const book = { sheets: [], styles: [{}], active: 0 }, notes = new Set();
  // Cell styles (bold, italic, colours, alignment, wrapping) and column widths.
  const cellStyle = new Map(), colWidth = new Map(), rowHeight = new Map();
  const stylesXml = zipXml(files, 'styles.xml');
  for (const st of [...desc(stylesXml && stylesXml.documentElement, 'style'), ...desc(root, 'style')]) {
    const fam = attr(st, 'family'), name = attr(st, 'name');
    if (fam === 'table-column') { const w = odfLen(attr(kid(st, 'table-column-properties'), 'column-width')); if (w) colWidth.set(name, Math.round(w)); continue; }
    if (fam === 'table-row') { const p = kid(st, 'table-row-properties'), hgt = odfLen(attr(p, 'row-height')); if (hgt && attr(p, 'use-optimal-row-height') !== 'true') rowHeight.set(name, Math.round(hgt)); continue; }
    if (fam !== 'table-cell') continue;
    const s = { ...(cellStyle.get(attr(st, 'parent-style-name')) || {}) }, tp = kid(st, 'text-properties'), cp = kid(st, 'table-cell-properties'), pp = kid(st, 'paragraph-properties');
    if (tp) {
      if (attr(tp, 'font-weight') === 'bold') s.b = true;
      if (attr(tp, 'font-style') === 'italic') s.i = true;
      const u = attr(tp, 'text-underline-style'); if (u && u !== 'none') s.u = true;
      const lt = attr(tp, 'text-line-through-style'); if (lt && lt !== 'none') s.s = true;
      const c = odfColor(attr(tp, 'color')); if (c && c !== '000000') s.color = c;
      const fs = parseFloat(attr(tp, 'font-size')); if (fs && /pt$/.test(attr(tp, 'font-size')) && fs !== 10) s.size = fs;
    }
    if (cp) {
      const bg = odfColor(attr(cp, 'background-color')); if (bg && bg !== 'FFFFFF') s.fill = bg;
      if (attr(cp, 'wrap-option') === 'wrap') s.wrap = true;
      const va = attr(cp, 'vertical-align'); if (va === 'middle') s.v = 'middle'; else if (va === 'top') s.v = 'top';
    }
    if (pp) { const a = attr(pp, 'text-align'); if (a === 'center') s.h = 'center'; else if (a === 'end' || a === 'right') s.h = 'right'; else if (a === 'start' || a === 'left') s.h = 'left'; }
    cellStyle.set(name, s);
  }
  const styleFor = (name, fmt) => { const s = { ...(cellStyle.get(name) || {}) }; if (fmt) s.fmt = fmt; return Object.keys(s).length ? styleIndex(book, s) : 0; };
  const rowsOf = el => kids(el).flatMap(k => k.localName === 'table-row' ? [k] : /^table-(header-rows|row-group|rows)$/.test(k.localName) ? rowsOf(k) : []);
  const colsOf = el => kids(el).flatMap(k => k.localName === 'table-column' ? [k] : /^table-(header-columns|column-group|columns)$/.test(k.localName) ? colsOf(k) : []);
  const MAXR = 1048576, MAXC = 16384;

  for (const tb of kids(ss, 'table')) {
    const sh = newSheet(attr(tb, 'name') || 'Sheet' + (book.sheets.length + 1));
    sh.defW = 64; sh.defH = 20;
    let c0 = 0;
    for (const col of colsOf(tb)) {
      const rep = Math.min(+attr(col, 'number-columns-repeated') || 1, MAXC - c0), w = colWidth.get(attr(col, 'style-name'));
      if (attr(col, 'visibility') === 'collapse') for (let k = 0; k < rep && k < 1024; k++) sh.colW.set(c0 + k, 0);
      else if (w && rep <= 1024) for (let k = 0; k < rep; k++) if (Math.abs(w - sh.defW) > 2) sh.colW.set(c0 + k, w);
      c0 += rep;
    }
    if (desc(tb, 'shapes').length || desc(tb, 'frame').length) notes.add('charts and pictures');
    let r = 0;
    for (const row of rowsOf(tb)) {
      const cellsEls = kids(row).filter(k => k.localName === 'table-cell' || k.localName === 'covered-table-cell');
      const hasData = cellsEls.some(k => k.localName === 'table-cell' && (attr(k, 'value-type') || attr(k, 'formula') || kids(k, 'p').length));
      let rrep = Math.min(+attr(row, 'number-rows-repeated') || 1, MAXR - r);
      if (!hasData) { const hgt = rowHeight.get(attr(row, 'style-name')); if (hgt && rrep <= 1024) for (let k = 0; k < rrep; k++) sh.rowH.set(r + k, hgt); r += rrep; continue; }
      rrep = Math.min(rrep, 1024);
      for (let k = 0; k < rrep; k++, r++) {
        if (attr(row, 'visibility') === 'collapse') sh.rowH.set(r, 0);
        else { const hgt = rowHeight.get(attr(row, 'style-name')); if (hgt) sh.rowH.set(r, hgt); }
        let c = 0;
        for (const ce of cellsEls) {
          let crep = Math.min(+attr(ce, 'number-columns-repeated') || 1, MAXC - c);
          if (ce.localName === 'covered-table-cell') { c += crep; continue; }
          const vt = attr(ce, 'value-type'), f = attr(ce, 'formula'), paras = kids(ce, 'p');
          if (!vt && !f && !paras.length) { c += crep; continue; }
          crep = Math.min(crep, 1024);
          if (desc(ce, 'annotation').length) notes.add('comments');
          const cell = {};
          let fmt = null;
          if (vt === 'float' || vt === 'currency') cell.v = +attr(ce, 'value');
          else if (vt === 'percentage') { cell.v = +attr(ce, 'value'); fmt = Number.isInteger(Math.round(cell.v * 1e6) / 1e4) ? '0%' : '0.00%'; }
          else if (vt === 'date') {
            const m = /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2}):(\d{2}))?/.exec(attr(ce, 'date-value') || '');
            if (m) { cell.v = dateToSerial(new Date(Date.UTC(+m[1], +m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0)))); fmt = m[4] && (+m[4] || +m[5]) ? DATE_FMT + ' h:mm' : DATE_FMT; }
          } else if (vt === 'time') {
            const m = /^-?PT(?:(\d+)H)?(?:(\d+)M)?(?:([\d.]+)S)?$/.exec(attr(ce, 'time-value') || '');
            if (m) { cell.v = ((+(m[1] || 0)) * 3600 + (+(m[2] || 0)) * 60 + parseFloat(m[3] || 0)) / 86400; fmt = 'h:mm'; }
          } else if (vt === 'boolean') cell.v = attr(ce, 'boolean-value') === 'true';
          else cell.v = vt === 'string' && attr(ce, 'string-value') != null ? attr(ce, 'string-value') : paras.map(odfText).join('\n');
          if (f) { cell.f = odsFormula(f); cell.cv = cell.v; delete cell.v; }
          const sIdx = styleFor(attr(ce, 'style-name') || attr(row, 'default-cell-style-name'), fmt);
          if (sIdx) cell.s = sIdx;
          const cs = +attr(ce, 'number-columns-spanned') || 1, rs = +attr(ce, 'number-rows-spanned') || 1;
          if (k === 0 && (cs > 1 || rs > 1)) sh.merges.push({ r1: r, c1: c, r2: r + rs - 1, c2: c + cs - 1 });
          for (let j = 0; j < crep; j++) sh.cells.set(cellKey(r, c + j), { ...cell });
          c += crep;
        }
      }
    }
    book.sheets.push(sh);
  }
  if (!book.sheets.length) book.sheets.push(newSheet('Sheet1'));
  const settings = zipText(files, 'settings.xml') || '';
  const act = /config:name="ActiveTable"[^>]*>([^<]+)</.exec(settings);
  if (act) { const i = book.sheets.findIndex(s => s.name === act[1]); if (i >= 0) book.active = i; }
  return { book, notes: [...notes], ownFile: false };
}
