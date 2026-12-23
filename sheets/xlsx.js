/* Excel (.xlsx) and CSV files: reading them into a workbook and writing a workbook out.
   Workbook: { sheets: [{ name, cells: Map("r,c" -> {v, f, s, cv}), colW, rowH, defW, defH, merges, freeze, charts }], styles: [style] } */

const DEF_W = 90, DEF_H = 22;
const XL_NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const CHART_COLORS = ['4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '264478', '9E480E', '636363', '997300'];
const BUILTIN_FMTS = { 0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 5: '$#,##0_);($#,##0)', 6: '$#,##0_);[Red]($#,##0)', 7: '$#,##0.00_);($#,##0.00)', 8: '$#,##0.00_);[Red]($#,##0.00)',
  9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 13: '# ??/??', 14: 'm/d/yyyy', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss', 22: 'm/d/yyyy h:mm',
  37: '#,##0 ;(#,##0)', 38: '#,##0 ;[Red](#,##0)', 39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)', 45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mmss.0', 48: '##0.0E+0', 49: '@' };
const FMT_IDS = Object.fromEntries(Object.entries(BUILTIN_FMTS).map(([k, v]) => [v, +k]));

function newSheet(name) { return { name, cells: new Map(), colW: new Map(), rowH: new Map(), defW: DEF_W, defH: DEF_H, merges: [], freeze: { r: 0, c: 0 }, charts: [] }; }
function newBook() { return { sheets: [newSheet('Sheet1')], styles: [{}], active: 0 }; }
const styleKey = st => JSON.stringify(Object.keys(st).sort().reduce((o, k) => { if (st[k] != null && st[k] !== false && st[k] !== '') o[k] = st[k]; return o; }, {}));
function styleIndex(book, st) {
  const key = styleKey(st);
  if (!book._styleMap || book._styleMap.size !== book.styles.length) book._styleMap = new Map(book.styles.map((s, i) => [styleKey(s), i]));
  if (book._styleMap.has(key)) return book._styleMap.get(key);
  book.styles.push(JSON.parse(key)); book._styleMap.set(key, book.styles.length - 1);
  return book.styles.length - 1;
}

/* ---------- chart data: which cells feed a chart ---------- */
// First column = categories (when there are two or more columns), first row = series names when it holds text.
function chartData(book, si, ch, calc) {
  const { r1, c1, r2, c2 } = ch.src, sh = book.sheets[si];
  const val = (r, c) => calc.value(si, r, c);
  const hasCats = c2 > c1;
  let headerRow = false;
  for (let c = hasCats ? c1 + 1 : c1; c <= c2; c++) { const v = val(r1, c); if (typeof v === 'string') headerRow = true; }
  if (r2 === r1) headerRow = false;
  const dr1 = headerRow ? r1 + 1 : r1;
  const cats = [];
  for (let r = dr1; r <= r2; r++) cats.push(hasCats ? formatValue(val(r, c1), styleOf(book, sh, r, c1).fmt).text : String(r - dr1 + 1));
  const series = [];
  for (let c = hasCats ? c1 + 1 : c1; c <= c2; c++) {
    const values = [];
    for (let r = dr1; r <= r2; r++) { const v = val(r, c); values.push(typeof v === 'number' ? v : null); }
    series.push({ name: headerRow ? toStr(val(r1, c)) : 'Series ' + (series.length + 1), values, col: c, nameRef: headerRow ? { r: r1, c } : null });
  }
  return { cats, series, catCol: hasCats ? c1 : null, r1: dr1, r2, headerRow };
}
const styleOf = (book, sh, r, c) => { const cell = sh.cells.get(cellKey(r, c)); return (cell && book.styles[cell.s || 0]) || {}; };

/* ====================================================================================
   WRITING .xlsx
   ==================================================================================== */
async function exportXlsx(book, calc) {
  calc.recalc();
  const strings = [], strIdx = new Map();
  const str = s => { if (!strIdx.has(s)) { strIdx.set(s, strings.length); strings.push(s); } return strIdx.get(s); };
  // styles
  const fonts = ['<font><sz val="11"/><name val="Calibri"/><family val="2"/></font>'], fontIdx = new Map([[fonts[0], 0]]);
  const fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'], fillIdx = new Map();
  const borders = ['<border><left/><right/><top/><bottom/><diagonal/></border>'], borderIdx = new Map([[borders[0], 0]]);
  const numFmts = [], fmtId = new Map();
  const xfs = book.styles.map((st, i) => {
    let nf = 0;
    if (st.fmt && st.fmt !== 'General') {
      if (FMT_IDS[st.fmt] != null && st.fmt !== 'm/d/yyyy') nf = FMT_IDS[st.fmt];
      else { if (!fmtId.has(st.fmt)) { fmtId.set(st.fmt, 164 + numFmts.length); numFmts.push(`<numFmt numFmtId="${164 + numFmts.length}" formatCode="${xmlEsc(st.fmt)}"/>`); } nf = fmtId.get(st.fmt); }
    }
    const f = `<font>${st.b ? '<b/>' : ''}${st.i ? '<i/>' : ''}${st.s ? '<strike/>' : ''}${st.u ? '<u/>' : ''}<sz val="${st.size || 11}"/>${st.color ? `<color rgb="FF${st.color}"/>` : ''}<name val="${xmlEsc(st.font || 'Calibri')}"/>${st.font ? '' : '<family val="2"/>'}</font>`;
    if (!fontIdx.has(f)) { fontIdx.set(f, fonts.length); fonts.push(f); }
    let fl = 0;
    if (st.fill) { const x = `<fill><patternFill patternType="solid"><fgColor rgb="FF${st.fill}"/><bgColor indexed="64"/></patternFill></fill>`; if (!fillIdx.has(x)) { fillIdx.set(x, fills.length); fills.push(x); } fl = fillIdx.get(x); }
    const side = (tag, v) => v ? `<${tag} style="${v}"><color rgb="FF${st.bc || '000000'}"/></${tag}>` : `<${tag}/>`;
    const bx = `<border>${side('left', st.bl)}${side('right', st.br)}${side('top', st.bt)}${side('bottom', st.bb)}<diagonal/></border>`;
    if (!borderIdx.has(bx)) { borderIdx.set(bx, borders.length); borders.push(bx); }
    const al = st.h || st.v || st.wrap ? `<alignment${st.h ? ` horizontal="${st.h}"` : ''}${st.v ? ` vertical="${st.v === 'middle' ? 'center' : st.v}"` : ''}${st.wrap ? ' wrapText="1"' : ''}/>` : '';
    const fi = fontIdx.get(f), bi = borderIdx.get(bx);
    return `<xf numFmtId="${nf}" fontId="${fi}" fillId="${fl}" borderId="${bi}" xfId="0"${nf ? ' applyNumberFormat="1"' : ''}${fi ? ' applyFont="1"' : ''}${fl ? ' applyFill="1"' : ''}${bi ? ' applyBorder="1"' : ''}${al ? ' applyAlignment="1">' + al + '</xf>' : '/>'}`;
  });
  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
    (numFmts.length ? `<numFmts count="${numFmts.length}">${numFmts.join('')}</numFmts>` : '') +
    `<fonts count="${fonts.length}">${fonts.join('')}</fonts><fills count="${fills.length}">${fills.join('')}</fills><borders count="${borders.length}">${borders.join('')}</borders>` +
    `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs>` +
    `<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;

  const entries = [], ctOver = [], wbRels = [], sheetsXml = [];
  let chartNo = 0, drawingNo = 0;
  book.sheets.forEach((sh, si) => {
    const n = si + 1;
    const keys = [...sh.cells.keys()].map(k => k.split(',').map(Number)).sort((a, b) => a[0] - b[0] || a[1] - b[1]);
    const ext = keys.length ? keys.reduce((m, [r, c]) => ({ r: Math.max(m.r, r), c: Math.max(m.c, c) }), { r: 0, c: 0 }) : { r: 0, c: 0 };
    const rows = new Map();
    for (const [r, c] of keys) { if (!rows.has(r)) rows.set(r, []); rows.get(r).push(c); }
    for (const r of sh.rowH.keys()) if (!rows.has(r)) rows.set(r, []);
    let data = '';
    for (const r of [...rows.keys()].sort((a, b) => a - b)) {
      const ht = sh.rowH.get(r);
      data += `<row r="${r + 1}"${ht != null ? ` ht="${ht === 0 ? 0 : +(ht * 0.75).toFixed(2)}" customHeight="1"${ht === 0 ? ' hidden="1"' : ''}` : ''}>`;
      for (const c of rows.get(r)) {
        const cell = sh.cells.get(cellKey(r, c)), ref = refName(r, c), s = cell.s ? ` s="${cell.s}"` : '';
        if (cell.f != null) {
          const v = calc.value(si, r, c);
          const f = `<f>${xmlEsc(toFileFormula(cell.f))}</f>`;
          if (isErr(v)) data += v === ERR.circ ? `<c r="${ref}"${s}>${f}</c>` : `<c r="${ref}"${s} t="e">${f}<v>${xmlEsc(v.code)}</v></c>`;
          else if (typeof v === 'string') data += `<c r="${ref}"${s} t="str">${f}<v>${xmlEsc(v)}</v></c>`;
          else if (typeof v === 'boolean') data += `<c r="${ref}"${s} t="b">${f}<v>${v ? 1 : 0}</v></c>`;
          else data += `<c r="${ref}"${s}>${f}<v>${v == null ? 0 : v}</v></c>`;
        } else if (cell.v == null || cell.v === '') data += `<c r="${ref}"${s}/>`;
        else if (typeof cell.v === 'number') data += `<c r="${ref}"${s}><v>${cell.v}</v></c>`;
        else if (typeof cell.v === 'boolean') data += `<c r="${ref}"${s} t="b"><v>${cell.v ? 1 : 0}</v></c>`;
        else data += `<c r="${ref}"${s} t="s"><v>${str(String(cell.v))}</v></c>`;
      }
      data += '</row>';
    }
    const cols = [...sh.colW.entries()].sort((a, b) => a[0] - b[0]).map(([c, w]) => `<col min="${c + 1}" max="${c + 1}" width="${w === 0 ? 0 : +Math.max(0, (w - 5) / 7).toFixed(2)}" customWidth="1"${w === 0 ? ' hidden="1"' : ''}/>`).join('');
    const fz = sh.freeze || { r: 0, c: 0 };
    const pane = fz.r || fz.c ? `<pane${fz.c ? ` xSplit="${fz.c}"` : ''}${fz.r ? ` ySplit="${fz.r}"` : ''} topLeftCell="${refName(fz.r, fz.c)}" activePane="${fz.r && fz.c ? 'bottomRight' : fz.r ? 'bottomLeft' : 'topRight'}" state="frozen"/>` : '';
    let drawing = '';
    if (sh.charts.length) {
      drawingNo++;
      const { xml, rels, charts } = drawingXml(book, si, sh, calc, chartNo);
      chartNo += charts.length;
      entries.push({ name: `xl/drawings/drawing${drawingNo}.xml`, data: xml }, { name: `xl/drawings/_rels/drawing${drawingNo}.xml.rels`, data: rels });
      ctOver.push(`<Override PartName="/xl/drawings/drawing${drawingNo}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`);
      for (const c of charts) { entries.push({ name: `xl/charts/chart${c.no}.xml`, data: c.xml }); ctOver.push(`<Override PartName="/xl/charts/chart${c.no}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`); }
      entries.push({ name: `xl/worksheets/_rels/sheet${n}.xml.rels`, data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing${drawingNo}.xml"/></Relationships>` });
      drawing = '<drawing r:id="rId1"/>';
    }
    const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet ${XL_NS}><dimension ref="${rangeName(0, 0, ext.r, ext.c)}"/>` +
      `<sheetViews><sheetView workbookViewId="0"${si === (book.active || 0) ? ' tabSelected="1"' : ''}>${pane}</sheetView></sheetViews>` +
      `<sheetFormatPr defaultRowHeight="${+((sh.defH || DEF_H) * 0.75).toFixed(2)}"${(sh.defH || DEF_H) !== 20 ? ' customHeight="1"' : ''} defaultColWidth="${+(((sh.defW || DEF_W) - 5) / 7).toFixed(2)}"/>` +
      (cols ? `<cols>${cols}</cols>` : '') + `<sheetData>${data}</sheetData>` +
      (sh.merges.length ? `<mergeCells count="${sh.merges.length}">${sh.merges.map(m => `<mergeCell ref="${rangeName(m.r1, m.c1, m.r2, m.c2)}"/>`).join('')}</mergeCells>` : '') +
      `<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>${drawing}</worksheet>`;
    entries.push({ name: `xl/worksheets/sheet${n}.xml`, data: xml });
    ctOver.push(`<Override PartName="/xl/worksheets/sheet${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`);
    wbRels.push(`<Relationship Id="rId${n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${n}.xml"/>`);
    sheetsXml.push(`<sheet name="${xmlEsc(sh.name)}" sheetId="${n}" r:id="rId${n}"/>`);
  });
  const ns = book.sheets.length;
  wbRels.push(`<Relationship Id="rId${ns + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`,
    `<Relationship Id="rId${ns + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>`);
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  entries.unshift(
    { name: '[Content_Types].xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>` +
      `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>` +
      `<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>${ctOver.join('')}` +
      `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>` },
    { name: '_rels/.rels', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>` +
      `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>` },
    { name: 'docProps/core.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>` },
    { name: 'docProps/app.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Local Sheets</Application></Properties>` },
    { name: 'xl/workbook.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook ${XL_NS}><bookViews><workbookView activeTab="${book.active || 0}"/></bookViews><sheets>${sheetsXml.join('')}</sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>` },
    { name: 'xl/_rels/workbook.xml.rels', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${wbRels.join('')}</Relationships>` },
    { name: 'xl/styles.xml', data: stylesXml },
    { name: 'xl/sharedStrings.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${strings.length}" uniqueCount="${strings.length}">${strings.map(s => `<si><t xml:space="preserve">${xmlEsc(s)}</t></si>`).join('')}</sst>` },
  );
  return makeZip(entries, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
}

// Pixel position -> cell + offset (EMU), using the sheet's column widths / row heights.
function axisLocate(sizes, def, px) {
  let i = 0, pos = 0;
  for (; i < 20000; i++) { const s = sizes.has(i) ? sizes.get(i) : def; if (pos + s > px) break; pos += s; }
  return { idx: i, off: Math.round((px - pos) * 9525) };
}
function axisPos(sizes, def, idx) { let p = idx * def; for (const [i, s] of sizes) if (i < idx) p += s - def; return p; }
function drawingXml(book, si, sh, calc, startNo) {
  const charts = [];
  let anchors = '', rels = '';
  sh.charts.forEach((ch, k) => {
    const no = startNo + k + 1, rid = 'rId' + (k + 1);
    const f = axisLocate(sh.colW, sh.defW || DEF_W, ch.x), t = axisLocate(sh.colW, sh.defW || DEF_W, ch.x + ch.w);
    const fr = axisLocate(sh.rowH, sh.defH || DEF_H, ch.y), tr = axisLocate(sh.rowH, sh.defH || DEF_H, ch.y + ch.h);
    anchors += `<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>${f.idx}</xdr:col><xdr:colOff>${f.off}</xdr:colOff><xdr:row>${fr.idx}</xdr:row><xdr:rowOff>${fr.off}</xdr:rowOff></xdr:from>` +
      `<xdr:to><xdr:col>${t.idx}</xdr:col><xdr:colOff>${t.off}</xdr:colOff><xdr:row>${tr.idx}</xdr:row><xdr:rowOff>${tr.off}</xdr:rowOff></xdr:to>` +
      `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${k + 2}" name="Chart ${k + 1}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>` +
      `<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">` +
      `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="${rid}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`;
    rels += `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart${no}.xml"/>`;
    charts.push({ no, xml: chartXml(book, si, sh, ch, calc) });
  });
  return {
    xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${anchors}</xdr:wsDr>`,
    rels: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`,
    charts,
  };
}
function chartXml(book, si, sh, ch, calc) {
  const d = chartData(book, si, ch, calc), q = quoteSheet(sh.name) + '!';
  const absRange = (r1, c1, r2, c2) => q + `$${colName(c1)}$${r1 + 1}` + (r1 === r2 && c1 === c2 ? '' : `:$${colName(c2)}$${r2 + 1}`);
  const fill = c => `<c:spPr><a:solidFill><a:srgbClr val="${c}"/></a:solidFill></c:spPr>`;
  const line = c => `<c:spPr><a:ln w="28575" cap="rnd"><a:solidFill><a:srgbClr val="${c}"/></a:solidFill><a:round/></a:ln></c:spPr>`;
  const cat = d.catCol != null
    ? `<c:cat><c:strRef><c:f>${xmlEsc(absRange(d.r1, d.catCol, d.r2, d.catCol))}</c:f><c:strCache><c:ptCount val="${d.cats.length}"/>${d.cats.map((v, i) => `<c:pt idx="${i}"><c:v>${xmlEsc(v)}</c:v></c:pt>`).join('')}</c:strCache></c:strRef></c:cat>` : '';
  const ser = (s, i) => {
    const color = CHART_COLORS[i % CHART_COLORS.length];
    const tx = s.nameRef ? `<c:tx><c:strRef><c:f>${xmlEsc(absRange(s.nameRef.r, s.nameRef.c, s.nameRef.r, s.nameRef.c))}</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>${xmlEsc(s.name)}</c:v></c:pt></c:strCache></c:strRef></c:tx>` : `<c:tx><c:v>${xmlEsc(s.name)}</c:v></c:tx>`;
    const val = `<c:val><c:numRef><c:f>${xmlEsc(absRange(d.r1, s.col, d.r2, s.col))}</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${s.values.length}"/>${s.values.map((v, k) => v == null ? '' : `<c:pt idx="${k}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numCache></c:numRef></c:val>`;
    if (ch.type === 'pie') {
      const dpts = s.values.map((v, k) => `<c:dPt><c:idx val="${k}"/><c:bubble3D val="0"/>${fill(CHART_COLORS[k % CHART_COLORS.length])}</c:dPt>`).join('');
      return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${tx}${dpts}${cat}${val}</c:ser>`;
    }
    if (ch.type === 'line') return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${tx}${line(color)}<c:marker><c:symbol val="circle"/><c:size val="5"/>${fill(color)}</c:marker>${cat}${val}<c:smooth val="0"/></c:ser>`;
    return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${tx}${fill(color)}<c:invertIfNegative val="0"/>${cat}${val}</c:ser>`;
  };
  const series = (ch.type === 'pie' ? d.series.slice(0, 1) : d.series).map(ser).join('');
  const axIds = '<c:axId val="500000001"/><c:axId val="500000002"/>';
  let plot;
  if (ch.type === 'pie') plot = `<c:pieChart><c:varyColors val="1"/>${series}<c:firstSliceAng val="0"/></c:pieChart>`;
  else if (ch.type === 'line') plot = `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${series}<c:marker val="1"/>${axIds}</c:lineChart>`;
  else plot = `<c:barChart><c:barDir val="${ch.type === 'bar' ? 'bar' : 'col'}"/><c:grouping val="clustered"/><c:varyColors val="0"/>${series}<c:gapWidth val="150"/>${axIds}</c:barChart>`;
  const axes = ch.type === 'pie' ? '' :
    `<c:catAx><c:axId val="500000001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${ch.type === 'bar' ? 'l' : 'b'}"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="500000002"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>` +
    `<c:valAx><c:axId val="500000002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${ch.type === 'bar' ? 'b' : 'l'}"/><c:majorGridlines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr></c:majorGridlines><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="500000001"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>`;
  const title = ch.title ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1400" b="0"/></a:pPr><a:r><a:rPr lang="en-US" sz="1400" b="0"/><a:t>${xmlEsc(ch.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>` : '<c:autoTitleDeleted val="1"/>';
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
    `<c:roundedCorners val="0"/><c:chart>${title}<c:plotArea><c:layout/>${plot}${axes}</c:plotArea><c:legend><c:legendPos val="${ch.type === 'pie' ? 'r' : 'b'}"/><c:overlay val="0"/></c:legend><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>` +
    `<c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr></c:chartSpace>`;
}

/* ====================================================================================
   READING .xlsx
   ==================================================================================== */
const THEME_DEFAULT = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72'];
function tintColor(hex, tint) {
  if (!tint) return hex;
  return [0, 2, 4].map(i => { let v = parseInt(hex.slice(i, i + 2), 16); v = tint < 0 ? v * (1 + tint) : v + (255 - v) * tint; return clamp(Math.round(v), 0, 255).toString(16).padStart(2, '0'); }).join('').toUpperCase();
}
const INDEXED = ['000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080'];
function readColor(el, theme) {
  if (!el) return null;
  const rgb = attr(el, 'rgb'), th = attr(el, 'theme'), ix = attr(el, 'indexed'), tint = parseFloat(attr(el, 'tint') || '0');
  if (rgb) return tintColor(rgb.slice(-6).toUpperCase(), tint);
  if (th != null) return tintColor(theme[+th] || '000000', tint);
  if (ix != null && INDEXED[+ix]) return INDEXED[+ix];
  return null;
}
async function importXlsx(blob) {
  const files = await unzip(blob);
  const pkg = readRels(files, '');
  const mainRel = [...pkg.values()].find(r => r.type === 'officeDocument');
  const wbPath = mainRel ? mainRel.target : 'xl/workbook.xml';
  const wb = zipXml(files, wbPath);
  if (!wb) throw new Error('This is not an Excel workbook.');
  const rels = readRels(files, wbPath), relOf = t => [...rels.values()].find(r => r.type === t);
  const notes = new Set();
  // theme colors
  const theme = THEME_DEFAULT.slice();
  const thRel = relOf('theme'), thXml = thRel && zipXml(files, thRel.target);
  if (thXml) {
    const cs = desc(thXml.documentElement, 'clrScheme')[0];
    if (cs) {
      const pick = n => { const e = kid(cs, n); const c = e && (kid(e, 'srgbClr') || kid(e, 'sysClr')); return c ? (attr(c, 'val') && attr(c, 'val').length === 6 ? attr(c, 'val') : attr(c, 'lastClr')) : null; };
      const order = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
      order.forEach((n, i) => { const v = pick(n); if (v) theme[i] = v.toUpperCase(); });
    }
  }
  // shared strings
  const strings = [];
  const ssRel = relOf('sharedStrings'), ss = ssRel && zipXml(files, ssRel.target);
  if (ss) for (const si of kids(ss.documentElement, 'si')) strings.push(kids(si).filter(k => k.localName === 't' || k.localName === 'r').map(k => k.localName === 't' ? k.textContent : (kid(k, 't') || { textContent: '' }).textContent).join(''));
  // styles
  const book = { sheets: [], styles: [{}], active: 0 };
  const xfMap = [];
  const stRel = relOf('styles'), st = stRel && zipXml(files, stRel.target);
  if (st) {
    const root = st.documentElement, fmts = { ...BUILTIN_FMTS };
    for (const n of desc(root, 'numFmt')) fmts[attr(n, 'numFmtId')] = attr(n, 'formatCode');
    const fonts = kids(kid(root, 'fonts'), 'font').map(f => ({
      b: !!kid(f, 'b') && attr(kid(f, 'b'), 'val') !== '0', i: !!kid(f, 'i') && attr(kid(f, 'i'), 'val') !== '0', s: !!kid(f, 'strike') && attr(kid(f, 'strike'), 'val') !== '0',
      u: !!kid(f, 'u') && attr(kid(f, 'u'), 'val') !== 'none', size: parseFloat(attr(kid(f, 'sz'), 'val')) || 11, font: attr(kid(f, 'name'), 'val'), color: readColor(kid(f, 'color'), theme) }));
    const fills = kids(kid(root, 'fills'), 'fill').map(f => { const p = kid(f, 'patternFill'); return p && attr(p, 'patternType') === 'solid' ? readColor(kid(p, 'fgColor'), theme) : null; });
    const borders = kids(kid(root, 'borders'), 'border').map(b => { const o = {}; for (const [tag, k] of [['left', 'bl'], ['right', 'br'], ['top', 'bt'], ['bottom', 'bb']]) { const e = kid(b, tag), s = e && attr(e, 'style'); if (s && s !== 'none') o[k] = /medium|thick|double/.test(s) ? (s === 'thick' ? 'thick' : 'medium') : 'thin'; } return o; });
    const defFont = fonts[0] || {};
    for (const xf of kids(kid(root, 'cellXfs'), 'xf')) {
      const f = fonts[+attr(xf, 'fontId') || 0] || {}, al = kid(xf, 'alignment'), s = {};
      if (f.b) s.b = true; if (f.i) s.i = true; if (f.u) s.u = true; if (f.s) s.s = true;
      if (f.size && f.size !== (defFont.size || 11)) s.size = f.size;
      if (f.font && f.font !== defFont.font) s.font = f.font;
      if (f.color && f.color !== '000000') s.color = f.color;
      const fill = fills[+attr(xf, 'fillId') || 0]; if (fill && fill !== 'FFFFFF') s.fill = fill;
      Object.assign(s, borders[+attr(xf, 'borderId') || 0] || {});
      const nf = fmts[attr(xf, 'numFmtId') || '0']; if (nf && nf !== 'General') s.fmt = nf === 'm/d/yyyy' ? DATE_FMT : nf;
      if (al) {
        const hz = attr(al, 'horizontal'); if (hz && /^(left|center|right)$/.test(hz)) s.h = hz; else if (hz === 'centerContinuous') s.h = 'center';
        const vt = attr(al, 'vertical'); if (vt === 'center') s.v = 'middle'; else if (vt === 'top') s.v = 'top';
        if (attr(al, 'wrapText') === '1' || attr(al, 'wrapText') === 'true') s.wrap = true;
      }
      xfMap.push(Object.keys(s).length ? styleIndex(book, s) : 0);
    }
  }
  const sheetEls = desc(wb.documentElement, 'sheet');
  if (desc(wb.documentElement, 'definedName').some(d => !/^_xlnm\./.test(attr(d, 'name') || ''))) notes.add('named ranges');
  const tabEl = desc(wb.documentElement, 'workbookView')[0];
  book.active = tabEl ? (+attr(tabEl, 'activeTab') || 0) : 0;
  let unknownFns = false;
  for (const se of sheetEls) {
    const rel = rels.get(attr(se, 'id'));
    if (!rel || rel.type !== 'worksheet') { notes.add('chart sheets'); continue; }
    const x = zipXml(files, rel.target); if (!x) continue;
    const root = x.documentElement, sh = newSheet(attr(se, 'name') || 'Sheet' + (book.sheets.length + 1));
    sh.defW = 64; sh.defH = 20;
    const fp = kid(root, 'sheetFormatPr');
    if (fp) {
      if (attr(fp, 'defaultColWidth')) sh.defW = Math.round(parseFloat(attr(fp, 'defaultColWidth')) * 7 + 5);
      else if (attr(fp, 'baseColWidth')) sh.defW = Math.round((parseFloat(attr(fp, 'baseColWidth')) + 0.71) * 7 + 5);
      if (attr(fp, 'defaultRowHeight')) sh.defH = Math.round(parseFloat(attr(fp, 'defaultRowHeight')) / 0.75);
    }
    for (const col of desc(kid(root, 'cols'), 'col')) {
      const lo = +attr(col, 'min') - 1, hi = Math.min(+attr(col, 'max') - 1, lo + 300);
      const hidden = attr(col, 'hidden') === '1', w = hidden ? 0 : Math.round(parseFloat(attr(col, 'width') || '8.43') * 7 + 5);
      if (attr(col, 'customWidth') === '1' || hidden || attr(col, 'width')) for (let c = lo; c <= hi; c++) if (w !== sh.defW) sh.colW.set(c, w);
      const sid = attr(col, 'style'); void sid;
    }
    const pane = desc(root, 'pane')[0];
    if (pane && /frozen/.test(attr(pane, 'state') || '')) sh.freeze = { r: Math.round(+attr(pane, 'ySplit') || 0), c: Math.round(+attr(pane, 'xSplit') || 0) };
    const shared = new Map();
    let rowNo = 0;
    for (const row of desc(kid(root, 'sheetData'), 'row')) {
      rowNo = attr(row, 'r') ? +attr(row, 'r') - 1 : rowNo + 1;
      const r = rowNo;
      if (attr(row, 'hidden') === '1') sh.rowH.set(r, 0);
      else if (attr(row, 'customHeight') === '1' && attr(row, 'ht')) sh.rowH.set(r, Math.round(parseFloat(attr(row, 'ht')) / 0.75));
      let colNo = -1;
      for (const c of kids(row, 'c')) {
        const ref = attr(c, 'r'), p = ref ? parseA1(ref) : { r, c: colNo + 1 };
        if (!p) continue;
        colNo = p.c;
        const t = attr(c, 't') || 'n', vEl = kid(c, 'v'), fEl = kid(c, 'f'), s = xfMap[+attr(c, 's') || 0] || 0;
        const cell = {};
        let raw = vEl ? vEl.textContent : null;
        if (t === 's') cell.v = raw != null ? strings[+raw] ?? '' : '';
        else if (t === 'inlineStr') cell.v = desc(c, 't').map(e => e.textContent).join('');
        else if (t === 'b') cell.v = raw === '1';
        else if (t === 'e') cell.v = raw != null ? (ERR_BY_CODE[raw] || ERR.value) : null;
        else if (t === 'str') cell.v = raw ?? '';
        else if (t === 'd') { const dt = raw ? new Date(raw) : null; cell.v = dt && !isNaN(dt) ? dateToSerial(new Date(Date.UTC(dt.getFullYear(), dt.getMonth(), dt.getDate(), dt.getHours(), dt.getMinutes(), dt.getSeconds()))) : null; }
        else cell.v = raw != null && raw !== '' ? +raw : null;
        if (fEl) {
          let ftext = fEl.textContent;
          const ft = attr(fEl, 't'), si = attr(fEl, 'si');
          if (ft === 'shared' && si != null) {
            if (ftext) shared.set(si, { f: ftext, r: p.r, c: p.c });
            else if (shared.has(si)) { const m = shared.get(si); ftext = shiftFormula(m.f, p.r - m.r, p.c - m.c); }
          }
          if (ftext) {
            ftext = ftext.replace(/_xlfn\.|_xlws\./g, '');
            cell.cv = cell.v; delete cell.v; cell.f = ftext;
            if (!unknownFns) { try { for (const tk of tokenize(ftext)) if (tk.type === 'func' && !FUNCS[tk.name]) unknownFns = true; } catch { unknownFns = true; } }
          }
        }
        if (s) cell.s = s;
        if (cell.f != null || (cell.v != null && cell.v !== '') || cell.s) sh.cells.set(cellKey(p.r, p.c), cell);
      }
    }
    for (const m of desc(kid(root, 'mergeCells'), 'mergeCell')) { const rg = parseRange(attr(m, 'ref') || ''); if (rg && (rg.r2 > rg.r1 || rg.c2 > rg.c1)) sh.merges.push(rg); }
    if (kid(root, 'conditionalFormatting')) notes.add('conditional formatting');
    if (kid(root, 'dataValidations')) notes.add('drop-down lists and data validation');
    if (kid(root, 'autoFilter')) notes.add('filters');
    // charts
    const srels = readRels(files, rel.target);
    for (const dEl of kids(root, 'drawing')) {
      const dr = srels.get(attr(dEl, 'id')); if (!dr) continue;
      const dx = zipXml(files, dr.target); if (!dx) continue;
      const drels = readRels(files, dr.target);
      for (const anc of kids(dx.documentElement).filter(e => /Anchor$/.test(e.localName))) {
        const chartEl = desc(anc, 'chart')[0];
        if (!chartEl) { if (desc(anc, 'pic').length) notes.add('pictures'); else if (desc(anc, 'sp').length) notes.add('shapes'); continue; }
        const cr = drels.get(attr(chartEl, 'id')); const cx = cr && zipXml(files, cr.target);
        const ch = cx && readChart(cx, sh, book, anc);
        if (ch) sh.charts.push(ch); else notes.add('some charts');
      }
    }
    if (srels && [...srels.values()].some(r => r.type === 'comments')) notes.add('comments');
    if ([...srels.values()].some(r => r.type === 'pivotTable')) notes.add('pivot tables');
    book.sheets.push(sh);
  }
  if (!book.sheets.length) book.sheets.push(newSheet('Sheet1'));
  book.active = clamp(book.active, 0, book.sheets.length - 1);
  if (unknownFns) notes.add('formulas using functions Local Sheets does not have (they show the value Excel last worked out)');
  const app = zipText(files, 'docProps/app.xml') || '';
  return { book, notes: [...notes], ownFile: /<Application>Local Sheets<\/Application>/.test(app) };
}
function readChart(cx, sh, book, anc) {
  const root = cx.documentElement, plot = desc(root, 'plotArea')[0]; if (!plot) return null;
  const kinds = kids(plot).map(e => e.localName);
  let type = null;
  for (const k of kinds) {
    if (/^bar(3D)?Chart$/.test(k)) { const bd = desc(kid(plot, k), 'barDir')[0]; type = bd && attr(bd, 'val') === 'bar' ? 'bar' : 'column'; break; }
    if (/^(line|line3D|area|area3D|scatter|radar)Chart$/.test(k)) { type = 'line'; break; }
    if (/^(pie|pie3D|doughnut|ofPie)Chart$/.test(k)) { type = 'pie'; break; }
  }
  if (!type) return null;
  const refs = [];
  for (const f of desc(plot, 'f')) {
    const txt = f.textContent.replace(/\$/g, ''), m = /^(?:(.+)!)?([A-Z]+\d+(?::[A-Z]+\d+)?)$/i.exec(txt);
    if (!m) return null;
    const sheet = m[1] ? unquote(m[1]) : sh.name;
    if (sheet.toLowerCase() !== sh.name.toLowerCase()) return null;
    const rg = parseRange(m[2]); if (rg) refs.push(rg);
  }
  if (!refs.length) return null;
  const src = refs.reduce((a, b) => ({ r1: Math.min(a.r1, b.r1), c1: Math.min(a.c1, b.c1), r2: Math.max(a.r2, b.r2), c2: Math.max(a.c2, b.c2) }));
  const title = desc(kid(desc(root, 'chart')[0], 'title'), 't').map(t => t.textContent).join('');
  const pos = (el, axis) => { const i = +(desc(el, axis)[0] || { textContent: 0 }).textContent, off = +(desc(el, axis + 'Off')[0] || { textContent: 0 }).textContent / 9525; return axis === 'col' ? axisPos(sh.colW, sh.defW, i) + off : axisPos(sh.rowH, sh.defH, i) + off; };
  const from = kid(anc, 'from'), to = kid(anc, 'to'), ext = kid(anc, 'ext');
  const x = from ? pos(from, 'col') : 40, y = from ? pos(from, 'row') : 40;
  let w = 480, hgt = 288;
  if (to) { w = pos(to, 'col') - x; hgt = pos(to, 'row') - y; }
  else if (ext) { w = +attr(ext, 'cx') / 9525; hgt = +attr(ext, 'cy') / 9525; }
  return { id: 'c' + Math.random().toString(36).slice(2, 9), type, title, src, x: Math.round(x), y: Math.round(y), w: Math.max(160, Math.round(w)), h: Math.max(120, Math.round(hgt)) };
}

/* ====================================================================================
   CSV
   ==================================================================================== */
function parseCsv(text) {
  text = text.replace(/^\uFEFF/, '');
  const first = text.split(/\r?\n/).slice(0, 5).join('\n');
  const count = ch => (first.match(new RegExp(ch === '|' ? '\\|' : ch, 'g')) || []).length;
  const delim = ['\t', ';', ',', '|'].reduce((best, ch) => count(ch) > count(best) ? ch : best, ',');
  const rows = []; let row = [], cur = '', q = false, i = 0;
  while (i < text.length) {
    const ch = text[i];
    if (q) {
      if (ch === '"') { if (text[i + 1] === '"') { cur += '"'; i += 2; continue; } q = false; i++; continue; }
      cur += ch; i++; continue;
    }
    if (ch === '"' && cur === '') { q = true; i++; continue; }
    if (ch === delim) { row.push(cur); cur = ''; i++; continue; }
    if (ch === '\r' || ch === '\n') { row.push(cur); rows.push(row); row = []; cur = ''; i += ch === '\r' && text[i + 1] === '\n' ? 2 : 1; continue; }
    cur += ch; i++;
  }
  if (cur !== '' || row.length) { row.push(cur); rows.push(row); }
  return rows;
}
function csvFromSheet(book, si, calc, delim = ',') {
  const sh = book.sheets[si], ext = sheetExtent(sh), lines = [];
  for (let r = 0; r <= ext.r; r++) {
    const out = [];
    for (let c = 0; c <= ext.c; c++) {
      const v = calc.value(si, r, c), st = styleOf(book, sh, r, c);
      let s = v == null ? '' : typeof v === 'number' && isDateFormat(st.fmt) ? formatValue(v, st.fmt).text : toStr(v);
      if (isErr(s)) s = s.code;
      out.push(/[",\n\r;\t]/.test(s) || s !== s.trim() ? '"' + s.replace(/"/g, '""') + '"' : s);
    }
    lines.push(out.join(delim));
  }
  return '\uFEFF' + lines.join('\r\n') + '\r\n';
}
