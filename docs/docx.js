/* Word (.docx) files: reading them into the editor and writing the editor back out.
   A .docx file is a ZIP folder of XML parts (word/document.xml, styles, numbering, pictures). */

const TWIP_IN = 1440, TWIP_PX = 15, EMU_PX = 9525;
const PAGE_SIZES = { letter: { w: 8.5, h: 11, label: 'Letter' }, a4: { w: 8.27, h: 11.69, label: 'A4' }, legal: { w: 8.5, h: 14, label: 'Legal' } };
const MARGINS = { normal: 1, moderate: 0.75, narrow: 0.5, wide: 1.5 };
const DOC_STYLES = {   // Word style id -> how it appears in the editor
  Normal: 'P', Title: 'P.title', Heading1: 'H1', Heading2: 'H2', Heading3: 'H3', Heading4: 'H4', Quote: 'BLOCKQUOTE', Code: 'PRE',
};
const FONT_SIZES = { 'xx-small': 7, 'x-small': 7.5, small: 10, medium: 12, large: 13.5, 'x-large': 18, 'xx-large': 24, 'xxx-large': 36 };
const FONT_TAG_SIZES = [0, 8, 10, 12, 14, 18, 24, 36];
const HILITE = { yellow: 'FFFF00', green: '00FF00', cyan: '00FFFF', magenta: 'FF00FF', blue: '0000FF', red: 'FF0000', darkBlue: '000080',
  darkCyan: '008080', darkGreen: '008000', darkMagenta: '800080', darkRed: '800000', darkYellow: '808000', darkGray: '808080', lightGray: 'C0C0C0', black: '000000', white: 'FFFFFF' };
const BLOCK_TAGS = new Set(['P', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'BLOCKQUOTE', 'PRE', 'UL', 'OL', 'LI', 'TABLE', 'HR', 'DIV', 'TR', 'TD', 'TH', 'TBODY', 'THEAD', 'TFOOT']);
const isBlockEl = n => n && n.nodeType === 1 && BLOCK_TAGS.has(n.tagName);

function styleOfBlock(el) {
  if (!el || el.nodeType !== 1) return 'Normal';
  switch (el.tagName) {
    case 'H1': return 'Heading1'; case 'H2': return 'Heading2'; case 'H3': return 'Heading3';
    case 'H4': case 'H5': case 'H6': return 'Heading4';
    case 'BLOCKQUOTE': return 'Quote'; case 'PRE': return 'Code';
    case 'P': return el.classList.contains('title') ? 'Title' : 'Normal';
    default: return 'Normal';
  }
}
function cssLenToPx(v) {
  if (!v) return 0;
  const m = /^(-?[\d.]+)(px|pt|in|cm|mm|em)?$/.exec(String(v).trim());
  if (!m) return 0;
  const n = parseFloat(m[1]);
  return { px: n, pt: n * 4 / 3, in: n * 96, cm: n * 96 / 2.54, mm: n * 96 / 25.4, em: n * 16 }[m[2] || 'px'];
}
function cssFontPt(v) {
  if (!v) return null;
  v = String(v).trim().toLowerCase();
  if (FONT_SIZES[v]) return FONT_SIZES[v];
  const m = /^([\d.]+)(px|pt|em|rem)?$/.exec(v);
  if (!m) return null;
  const n = parseFloat(m[1]);
  return m[2] === 'pt' ? n : m[2] === 'em' || m[2] === 'rem' ? n * 11 : n * 0.75;
}
const firstFamily = v => { if (!v) return null; const f = String(v).split(',')[0].trim().replace(/^["']|["']$/g, ''); return f && !/^(inherit|initial|serif|sans-serif|monospace|system-ui)$/i.test(f) ? f : null; };

/* ====================================================================================
   WRITING a .docx from the editor
   ==================================================================================== */
const W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';

async function exportDocx(root, setup, title = '') {
  const size = PAGE_SIZES[setup.size] || PAGE_SIZES.letter, land = setup.orient === 'landscape';
  const pw = land ? size.h : size.w, ph = land ? size.w : size.h, mg = MARGINS[setup.margin] ?? 1;
  const ctx = {
    rels: [], media: new Map(), docPr: 1, nums: [], bulletNum: 0, olNums: new Map(),
    contentTw: Math.round((pw - 2 * mg) * TWIP_IN), pictures: [],
  };
  ctx.relId = (type, target, external) => {
    const id = 'rId' + (100 + ctx.rels.length);
    ctx.rels.push({ id, type, target, external }); return id;
  };
  // Pictures are converted first (this may need to re-encode some), then the XML is written in one pass.
  for (const img of root.querySelectorAll('img')) {
    const src = img.getAttribute('src') || '';
    if (!src.startsWith('data:') || ctx.media.has(src)) continue;
    try {
      const p = await officePicture(src), data = dataUrlToBytes(p.url), n = ctx.media.size + 1;
      const name = `image${n}.${extOfMime(data.mime)}`;
      ctx.media.set(src, { name, bytes: data.bytes, rid: ctx.relId('image', 'media/' + name), w: p.w, h: p.h });
    } catch { /* unreadable picture: left out */ }
  }
  const body = blocksXml(root, ctx, {}, 0);
  const last = body[body.length - 1] || '';
  if (!body.length || last.startsWith('<w:tbl')) body.push('<w:p/>');
  const footer = !!setup.pageNumbers, footerId = footer ? ctx.relId('footer', 'footer1.xml') : null;
  const sect = `<w:sectPr>${footer ? `<w:footerReference w:type="default" r:id="${footerId}"/>` : ''}` +
    `<w:pgSz w:w="${Math.round(pw * TWIP_IN)}" w:h="${Math.round(ph * TWIP_IN)}"${land ? ' w:orient="landscape"' : ''}/>` +
    `<w:pgMar w:top="${Math.round(mg * TWIP_IN)}" w:right="${Math.round(mg * TWIP_IN)}" w:bottom="${Math.round(mg * TWIP_IN)}" w:left="${Math.round(mg * TWIP_IN)}" w:header="720" w:footer="720" w:gutter="0"/>` +
    `<w:cols w:space="720"/></w:sectPr>`;
  const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document ${W_NS}><w:body>${body.join('')}${sect}</w:body></w:document>`;

  const rels = [
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`,
    `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>`,
    `<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>`,
    ...ctx.rels.map(r => `<Relationship Id="${r.id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${r.type}" Target="${xmlEsc(r.target)}"${r.external ? ' TargetMode="External"' : ''}/>`),
  ];
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  const entries = [
    { name: '[Content_Types].xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>` +
      `<Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/><Default Extension="gif" ContentType="image/gif"/><Default Extension="bmp" ContentType="image/bmp"/>` +
      `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
      `<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>` +
      `<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>` +
      `<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>` +
      (footer ? `<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>` : '') +
      `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>` +
      `<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>` },
    { name: '_rels/.rels', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>` +
      `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>` +
      `<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>` },
    { name: 'docProps/core.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">` +
      `<dc:title>${xmlEsc(title)}</dc:title><dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>` },
    { name: 'docProps/app.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Local Docs</Application></Properties>` },
    { name: 'word/document.xml', data: docXml },
    { name: 'word/_rels/document.xml.rels', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>` },
    { name: 'word/styles.xml', data: stylesXml() },
    { name: 'word/numbering.xml', data: numberingXml(ctx) },
    { name: 'word/settings.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:settings ${W_NS}><w:defaultTabStop w:val="720"/><w:characterSpacingControl w:val="doNotCompress"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>` },
  ];
  if (footer) entries.push({ name: 'word/footer1.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:ftr ${W_NS}><w:p><w:pPr><w:jc w:val="center"/></w:pPr>` +
    `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:ftr>` });
  for (const m of ctx.media.values()) entries.push({ name: 'word/media/' + m.name, data: m.bytes });
  return makeZip(entries, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
}

function stylesXml() {
  const pStyle = (id, name, ppr, rpr, extra = '') => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>${extra}<w:qFormat/>${ppr ? `<w:pPr>${ppr}</w:pPr>` : ''}${rpr ? `<w:rPr>${rpr}</w:rPr>` : ''}</w:style>`;
  const heading = (n, size, color, italic) => pStyle(`Heading${n}`, `heading ${n}`,
    `<w:keepNext/><w:keepLines/><w:spacing w:before="240" w:after="80"/><w:outlineLvl w:val="${n - 1}"/>`,
    `<w:rFonts w:ascii="Calibri Light" w:hAnsi="Calibri Light" w:cs="Calibri Light"/>${italic ? '<w:i/>' : ''}<w:color w:val="${color}"/><w:sz w:val="${size}"/><w:szCs w:val="${size}"/>`, '<w:uiPriority w:val="9"/>');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:styles ${W_NS}>` +
    `<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault>` +
    `<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>` +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>` +
    `<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/><w:unhideWhenUsed/></w:style>` +
    `<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>` +
    `<w:style w:type="numbering" w:default="1" w:styleId="NoList"><w:name w:val="No List"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/></w:style>` +
    pStyle('Title', 'Title', '<w:spacing w:after="120" w:line="240" w:lineRule="auto"/><w:contextualSpacing/>', '<w:rFonts w:ascii="Calibri Light" w:hAnsi="Calibri Light" w:cs="Calibri Light"/><w:spacing w:val="-10"/><w:kern w:val="28"/><w:sz w:val="52"/><w:szCs w:val="52"/>', '<w:uiPriority w:val="10"/>') +
    heading(1, 32, '2F5496') + heading(2, 26, '2F5496') + heading(3, 24, '1F3763') + heading(4, 22, '2F5496', true) +
    pStyle('Quote', 'Quote', '<w:spacing w:before="200"/><w:ind w:left="864" w:right="864"/>', '<w:i/><w:iCs/><w:color w:val="404040"/>', '<w:uiPriority w:val="29"/>') +
    pStyle('Code', 'Code', '<w:shd w:val="clear" w:color="auto" w:fill="F2F2F2"/><w:spacing w:after="160" w:line="240" w:lineRule="auto"/>', '<w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:cs="Consolas"/><w:sz w:val="20"/><w:szCs w:val="20"/>') +
    pStyle('ListParagraph', 'List Paragraph', '<w:ind w:left="720"/><w:contextualSpacing/>', '', '<w:uiPriority w:val="34"/>') +
    `<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:basedOn w:val="DefaultParagraphFont"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>` +
    `<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:basedOn w:val="TableNormal"/><w:uiPriority w:val="39"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>` +
    `<w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="808080"/><w:left w:val="single" w:sz="4" w:space="0" w:color="808080"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="808080"/><w:right w:val="single" w:sz="4" w:space="0" w:color="808080"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="808080"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="808080"/></w:tblBorders></w:tblPr></w:style>` +
    `</w:styles>`;
}

function numberingXml(ctx) {
  const bullets = ['•', '◦', '▪'], fmts = ['decimal', 'lowerLetter', 'lowerRoman'];
  const lvls = kind => Array.from({ length: 9 }, (_, l) => `<w:lvl w:ilvl="${l}"><w:start w:val="1"/>` +
    (kind === 'bullet' ? `<w:numFmt w:val="bullet"/><w:lvlText w:val="${bullets[l % 3]}"/>` : `<w:numFmt w:val="${fmts[l % 3]}"/><w:lvlText w:val="%${l + 1}."/>`) +
    `<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (l + 1)}" w:hanging="360"/></w:pPr>` +
    (kind === 'bullet' ? `<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial" w:hint="default"/></w:rPr>` : '') + `</w:lvl>`).join('');
  let out = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:numbering ${W_NS}>` +
    `<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>${lvls('bullet')}</w:abstractNum>` +
    `<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="hybridMultilevel"/>${lvls('ordered')}</w:abstractNum>`;
  out += `<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>`;
  for (const n of ctx.nums) out += `<w:num w:numId="${n.id}"><w:abstractNumId w:val="1"/><w:lvlOverride w:ilvl="${n.level}"><w:startOverride w:val="${n.start}"/></w:lvlOverride></w:num>`;
  return out + `</w:numbering>`;
}

// Block-level children of `container` -> array of <w:p>/<w:tbl> strings.
function blocksXml(container, ctx, baseFmt, depth) {
  const out = [];
  let inline = [];
  const flush = () => {
    if (inline.length && inline.some(n => n.nodeType !== 3 || n.nodeValue.replace(/[\u200B\uFEFF]/g, '') !== '' )) {
      if (!inline.every(n => n.nodeType === 3 && !n.nodeValue.trim())) out.push(paraXml(inline, 'Normal', ctx, baseFmt, {}));
    }
    inline = [];
  };
  for (const n of Array.from(container.childNodes)) {
    if (n.nodeType === 3 || (n.nodeType === 1 && !isBlockEl(n))) { inline.push(n); continue; }
    if (n.nodeType !== 1) continue;
    flush();
    const t = n.tagName;
    if (t === 'UL' || t === 'OL') out.push(...listXml(n, ctx, baseFmt, depth));
    else if (t === 'TABLE') out.push(tableXml(n, ctx, baseFmt));
    else if (t === 'HR') out.push('<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="auto"/></w:pBdr></w:pPr></w:p>');
    else if (t === 'DIV' && n.classList.contains('page-break')) out.push('<w:p><w:r><w:br w:type="page"/></w:r></w:p>');
    else if ((t === 'DIV' || t === 'BLOCKQUOTE') && Array.from(n.children).some(isBlockEl)) {
      out.push(...blocksXml(n, ctx, baseFmt, depth).map(x => t === 'BLOCKQUOTE' ? x.replace(/^<w:p><w:pPr>(?!<w:pStyle)/, '<w:p><w:pPr><w:pStyle w:val="Quote"/>').replace(/^<w:p>(?!<w:pPr>)/, '<w:p><w:pPr><w:pStyle w:val="Quote"/></w:pPr>') : x));
    } else if (t === 'LI') out.push(...listItemXml(n, ctx, baseFmt, depth, null));
    else if (t === 'TR' || t === 'TBODY' || t === 'THEAD' || t === 'TFOOT' || t === 'TD' || t === 'TH') out.push(...blocksXml(n, ctx, baseFmt, depth));
    else out.push(paraXml(Array.from(n.childNodes), styleOfBlock(n), ctx, baseFmt, { align: n.style.textAlign || n.getAttribute('align'), indent: cssLenToPx(n.style.marginLeft) }));
  }
  flush();
  return out;
}

function pPrXml(style, { align, indent, num, ind } = {}) {
  let p = '';
  if (style && style !== 'Normal') p += `<w:pStyle w:val="${style}"/>`;
  if (num) p += `<w:numPr><w:ilvl w:val="${num.level}"/><w:numId w:val="${num.id}"/></w:numPr>`;
  if (ind) p += ind;
  else if (indent > 0) p += `<w:ind w:left="${Math.round(indent * TWIP_PX)}"/>`;
  const jc = { center: 'center', right: 'right', end: 'right', justify: 'both' }[String(align || '').toLowerCase()];
  if (jc) p += `<w:jc w:val="${jc}"/>`;
  return p ? `<w:pPr>${p}</w:pPr>` : '';
}
function paraXml(nodes, style, ctx, baseFmt, opts) {
  const fmt = style === 'Code' ? { ...baseFmt, pre: true } : baseFmt;
  let runs = '';
  for (const n of nodes) runs += inlineXml(n, fmt, ctx);
  return `<w:p>${pPrXml(style, opts)}${runs}</w:p>`;
}

function listXml(list, ctx, baseFmt, depth) {
  const out = [], ordered = list.tagName === 'OL';
  let num;
  if (ordered) {
    const parentOl = list.parentElement && list.parentElement.closest('ol');
    if (parentOl && ctx.olNums.has(parentOl) && list.closest('#doc, body') === parentOl.closest('#doc, body')) num = ctx.olNums.get(parentOl);
    else {
      num = 2 + ctx.nums.length;
      ctx.nums.push({ id: num, level: Math.min(depth, 8), start: Math.max(1, parseInt(list.getAttribute('start'), 10) || 1) });
    }
    ctx.olNums.set(list, num);
  } else num = 1;
  for (const c of Array.from(list.childNodes)) {
    if (c.nodeType !== 1) continue;
    if (c.tagName === 'LI') out.push(...listItemXml(c, ctx, baseFmt, depth, { id: num, level: Math.min(depth, 8) }));
    else if (c.tagName === 'UL' || c.tagName === 'OL') out.push(...listXml(c, ctx, baseFmt, depth + 1));
    else out.push(...blocksXml(c, ctx, baseFmt, depth));
  }
  return out;
}
// Adds a left indent to a paragraph's XML (kept in the order Word requires: ... ind, jc).
function withIndent(x, tw) {
  if (!x.startsWith('<w:p>') || x.includes('<w:ind ')) return x;
  const ind = `<w:ind w:left="${tw}"/>`;
  if (!x.startsWith('<w:p><w:pPr>')) return x.replace('<w:p>', `<w:p><w:pPr>${ind}</w:pPr>`);
  const end = x.indexOf('</w:pPr>'), jc = x.indexOf('<w:jc ');
  const at = jc > 0 && jc < end ? jc : end;
  return x.slice(0, at) + ind + x.slice(at);
}
function listItemXml(li, ctx, baseFmt, depth, num) {
  const out = [], inline = [], rest = [];
  let first = null;
  for (const c of Array.from(li.childNodes)) {
    if (!first && !rest.length && (c.nodeType === 3 || (c.nodeType === 1 && !isBlockEl(c)))) { inline.push(c); continue; }
    if (!first && !inline.some(n => n.nodeType !== 3 || n.nodeValue.trim()) && c.nodeType === 1 && /^(P|H[1-6]|BLOCKQUOTE|PRE|DIV)$/.test(c.tagName) && !Array.from(c.children).some(isBlockEl)) { first = c; inline.length = 0; continue; }
    rest.push(c);
  }
  const align = (first && first.style.textAlign) || li.style.textAlign;
  if (first) out.push(paraXml(Array.from(first.childNodes), styleOfBlock(first) === 'Normal' ? 'ListParagraph' : styleOfBlock(first), ctx, baseFmt, { num, align }));
  else out.push(paraXml(inline, 'ListParagraph', ctx, baseFmt, { num, align }));
  for (const c of rest) {
    if (c.nodeType !== 1) { if (c.nodeType === 3 && c.nodeValue.trim()) out.push(paraXml([c], 'ListParagraph', ctx, baseFmt, {})); continue; }
    if (c.tagName === 'UL' || c.tagName === 'OL') out.push(...listXml(c, ctx, baseFmt, depth + 1));
    else if (isBlockEl(c)) out.push(...blocksXml(h('div', {}, c.cloneNode(true)), ctx, baseFmt, depth).map(x => withIndent(x, 720 * (depth + 1))));
    else out.push(paraXml([c], 'ListParagraph', ctx, baseFmt, {}));
  }
  return out;
}

function tableXml(table, ctx, baseFmt) {
  const rows = Array.from(table.rows);
  // Lay out the grid, remembering cells that span rows so later rows get "continue" cells in their place.
  const grid = [], spans = [];   // spans[col] = remaining rows to fill below
  let ncols = 0;
  rows.forEach((tr, r) => {
    const line = []; let col = 0;
    const cells = Array.from(tr.cells);
    let ci = 0;
    while (ci < cells.length || (spans[col] && spans[col].left > 0)) {
      if (spans[col] && spans[col].left > 0) { line.push({ cont: true, span: spans[col].span, col }); spans[col].left--; col += spans[col].span; continue; }
      if (ci >= cells.length) break;
      const c = cells[ci++], cs = Math.max(1, c.colSpan || 1), rs = Math.max(1, c.rowSpan || 1);
      line.push({ cell: c, span: cs, rows: rs, col });
      if (rs > 1) spans[col] = { left: rs - 1, span: cs };
      col += cs;
    }
    ncols = Math.max(ncols, col);
    grid.push({ tr, line });
  });
  ncols = Math.max(1, ncols);
  // Column widths: from the first row's cell widths when set, else equal.
  const widths = Array(ncols).fill(0), first = grid[0] ? grid[0].line : [];
  for (const g of first) if (g.cell && g.span === 1) {
    const wpx = cssLenToPx(g.cell.style.width) || (/%$/.test(g.cell.style.width) ? parseFloat(g.cell.style.width) / 100 * (ctx.contentTw / TWIP_PX) : 0);
    if (wpx > 0) widths[g.col] = Math.round(wpx * TWIP_PX);
  }
  const known = widths.reduce((a, b) => a + b, 0), unknown = widths.filter(w => !w).length;
  const each = unknown ? Math.max(360, Math.round((ctx.contentTw - known) / unknown)) : 0;
  for (let i = 0; i < ncols; i++) if (!widths[i]) widths[i] = each;
  let x = `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="${widths.reduce((a, b) => a + b, 0)}" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr>`;
  x += `<w:tblGrid>${widths.map(w => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`;
  for (const g of grid) {
    const header = g.tr.parentElement && g.tr.parentElement.tagName === 'THEAD';
    x += `<w:tr>${header ? '<w:trPr><w:tblHeader/></w:trPr>' : ''}`;
    for (const c of g.line) {
      const w = widths.slice(c.col, c.col + c.span).reduce((a, b) => a + b, 0);
      let tcPr = `<w:tcW w:w="${w}" w:type="dxa"/>` + (c.span > 1 ? `<w:gridSpan w:val="${c.span}"/>` : '');
      if (c.cont) { x += `<w:tc><w:tcPr>${tcPr}<w:vMerge/></w:tcPr><w:p/></w:tc>`; continue; }
      if (c.rows > 1) tcPr += '<w:vMerge w:val="restart"/>';
      const fill = toHex(c.cell.style.backgroundColor);
      if (fill) tcPr += `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`;
      const va = { middle: 'center', bottom: 'bottom' }[c.cell.style.verticalAlign];
      if (va) tcPr += `<w:vAlign w:val="${va}"/>`;
      const inner = blocksXml(c.cell, ctx, c.cell.tagName === 'TH' ? { ...baseFmt, b: true } : baseFmt, 0);
      if (!inner.length || inner[inner.length - 1].startsWith('<w:tbl')) inner.push('<w:p/>');
      x += `<w:tc><w:tcPr>${tcPr}</w:tcPr>${inner.join('')}</w:tc>`;
    }
    x += '</w:tr>';
  }
  return x + '</w:tbl>';
}

// Formatting carried down the tree: {b, i, u, s, sup, sub, color, shd, size, font, pre}
function fmtOf(el, fmt) {
  const f = { ...fmt }, st = el.style, t = el.tagName;
  if (t === 'B' || t === 'STRONG') f.b = true;
  if (t === 'I' || t === 'EM' || t === 'CITE' || t === 'VAR') f.i = true;
  if (t === 'U' || t === 'INS') f.u = true;
  if (t === 'S' || t === 'STRIKE' || t === 'DEL') f.s = true;
  if (t === 'SUP') { f.sup = true; f.sub = false; }
  if (t === 'SUB') { f.sub = true; f.sup = false; }
  if (t === 'CODE' || t === 'KBD' || t === 'SAMP' || t === 'TT') f.font = 'Consolas';
  if (t === 'MARK') f.shd = 'FFFF00';
  if (t === 'FONT') {
    if (el.getAttribute('color')) f.color = toHex(el.getAttribute('color')) || f.color;
    if (el.getAttribute('face')) f.font = firstFamily(el.getAttribute('face')) || f.font;
    const sz = parseInt(el.getAttribute('size'), 10); if (sz >= 1 && sz <= 7) f.size = FONT_TAG_SIZES[sz];
  }
  if (st) {
    const fw = st.fontWeight; if (fw) f.b = fw === 'bold' || fw === 'bolder' || parseInt(fw, 10) >= 600;
    if (st.fontStyle) f.i = st.fontStyle === 'italic' || st.fontStyle === 'oblique';
    const td = st.textDecorationLine || st.textDecoration;
    if (td) { if (/underline/.test(td)) f.u = true; if (/line-through/.test(td)) f.s = true; if (td === 'none') { f.u = false; f.s = false; } }
    if (st.color) { const c = toHex(st.color); if (c) f.color = c; }
    if (st.backgroundColor) { const c = toHex(st.backgroundColor); f.shd = c; }
    if (st.fontSize) { const pt = cssFontPt(st.fontSize); if (pt) f.size = pt; }
    if (st.fontFamily) f.font = firstFamily(st.fontFamily) || f.font;
    if (st.verticalAlign === 'super') { f.sup = true; f.sub = false; }
    if (st.verticalAlign === 'sub') { f.sub = true; f.sup = false; }
  }
  return f;
}
function rPrXml(f, link) {
  let r = '';
  if (link) r += '<w:rStyle w:val="Hyperlink"/>';
  if (f.font) r += `<w:rFonts w:ascii="${xmlEsc(f.font)}" w:hAnsi="${xmlEsc(f.font)}" w:cs="${xmlEsc(f.font)}"/>`;
  if (f.b) r += '<w:b/><w:bCs/>';
  if (f.i) r += '<w:i/><w:iCs/>';
  if (f.s) r += '<w:strike/>';
  if (f.color && !(link && f.color === '0563C1')) r += `<w:color w:val="${f.color}"/>`;
  if (f.size) { const hp = Math.round(f.size * 2); r += `<w:sz w:val="${hp}"/><w:szCs w:val="${hp}"/>`; }
  if (f.u && !link) r += '<w:u w:val="single"/>';
  if (f.shd) r += `<w:shd w:val="clear" w:color="auto" w:fill="${f.shd}"/>`;
  if (f.sup) r += '<w:vertAlign w:val="superscript"/>';
  else if (f.sub) r += '<w:vertAlign w:val="subscript"/>';
  return r ? `<w:rPr>${r}</w:rPr>` : '';
}
function textRuns(text, f, link) {
  text = text.replace(/[\u200B\uFEFF]/g, '');
  if (!text) return '';
  const rpr = rPrXml(f, link);
  let x = '';
  const parts = text.split(/(\t|\r\n|\n|\r)/);
  for (const p of parts) {
    if (!p) continue;
    if (p === '\t') x += `<w:r>${rpr}<w:tab/></w:r>`;
    else if (/^(\r\n|\n|\r)$/.test(p)) x += `<w:r>${rpr}<w:br/></w:r>`;
    else x += `<w:r>${rpr}<w:t xml:space="preserve">${xmlEsc(p)}</w:t></w:r>`;
  }
  return x;
}
function inlineXml(n, fmt, ctx, link) {
  if (n.nodeType === 3) return textRuns(n.nodeValue, fmt, link);
  if (n.nodeType !== 1) return '';
  const t = n.tagName;
  if (t === 'BR') return n.nextSibling || n.previousSibling ? '<w:r><w:br/></w:r>' : '';
  if (t === 'IMG') return pictureXml(n, ctx);
  if (t === 'SCRIPT' || t === 'STYLE') return '';
  if (isBlockEl(n)) {   // a block inside inline content: keep its text in the paragraph
    return Array.from(n.childNodes).map(c => inlineXml(c, fmt, ctx, link)).join('') + (n.nextSibling ? '<w:r><w:br/></w:r>' : '');
  }
  const f = fmtOf(n, fmt);
  if (t === 'A' && n.getAttribute('href') && !link) {
    const href = n.getAttribute('href');
    const inner = Array.from(n.childNodes).map(c => inlineXml(c, f, ctx, true)).join('');
    if (/^(https?:|mailto:|tel:)/i.test(href)) return `<w:hyperlink r:id="${ctx.relId('hyperlink', href, true)}" w:history="1">${inner}</w:hyperlink>`;
    if (href.startsWith('#') && href.length > 1) return `<w:hyperlink w:anchor="${xmlEsc(href.slice(1))}" w:history="1">${inner}</w:hyperlink>`;
    return inner;
  }
  return Array.from(n.childNodes).map(c => inlineXml(c, f, ctx, link)).join('');
}
function pictureXml(img, ctx) {
  const m = ctx.media.get(img.getAttribute('src') || '');
  if (!m) return '';
  const nw = m.w || +img.dataset.nw || img.naturalWidth || 100, nh = m.h || +img.dataset.nh || img.naturalHeight || 100;
  let w = parseFloat(img.getAttribute('width')) || cssLenToPx(img.style.width) || 0;
  if (/%$/.test(img.style.width || '')) w = parseFloat(img.style.width) / 100 * ctx.contentTw / TWIP_PX;
  if (!w) w = +img.dataset.nw || nw;
  w = Math.min(w, ctx.contentTw / TWIP_PX);
  const hgt = w * nh / nw, cx = Math.round(w * EMU_PX), cy = Math.round(hgt * EMU_PX), id = ctx.docPr++;
  const alt = xmlEsc(img.getAttribute('alt') || '');
  return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>` +
    `<wp:docPr id="${id}" name="Picture ${id}" descr="${alt}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
    `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="${m.name}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${m.rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
}

/* ====================================================================================
   READING a .docx into the editor
   ==================================================================================== */
async function importDocx(blob) {
  const files = await unzip(blob);
  const pkg = readRels(files, '');
  const mainRel = [...pkg.values()].find(r => r.type === 'officeDocument');
  const main = mainRel ? mainRel.target : 'word/document.xml';
  const docXml = zipXml(files, main);
  if (!docXml) throw new Error('This is not a Word document.');
  const rels = readRels(files, main);
  const relOf = type => [...rels.values()].find(r => r.type === type);
  const ctx = { files, rels, notes: new Set(), styles: new Map(), numbering: new Map(), defSize: 10, defFont: null, imgCount: 0 };

  // Styles: id -> {name, basedOn, rPr}
  const stRel = relOf('styles'), stXml = stRel && zipXml(files, stRel.target);
  if (stXml) {
    const dd = desc(stXml.documentElement, 'rPrDefault')[0];
    const dsz = dd && desc(dd, 'sz')[0]; if (dsz) ctx.defSize = (+attr(dsz, 'val') || 20) / 2;
    const df = dd && desc(dd, 'rFonts')[0]; if (df && attr(df, 'ascii')) ctx.defFont = attr(df, 'ascii');
    for (const s of desc(stXml.documentElement, 'style')) {
      const name = attr(kid(s, 'name'), 'val') || '', id = attr(s, 'styleId');
      ctx.styles.set(id, { name: name.toLowerCase(), type: attr(s, 'type'), basedOn: attr(kid(s, 'basedOn'), 'val'), rPr: kid(s, 'rPr'), pPr: kid(s, 'pPr'), isDefault: attr(s, 'default') === '1' });
    }
    const normal = [...ctx.styles.values()].find(s => s.type === 'paragraph' && s.isDefault);
    const nsz = normal && normal.rPr && kid(normal.rPr, 'sz'); if (nsz) ctx.defSize = (+attr(nsz, 'val') || 20) / 2;
    const nf = normal && normal.rPr && kid(normal.rPr, 'rFonts'); if (nf && attr(nf, 'ascii')) ctx.defFont = attr(nf, 'ascii');
  }
  // Numbering: numId -> level -> {fmt, start}
  const nuRel = relOf('numbering'), nuXml = nuRel && zipXml(files, nuRel.target);
  if (nuXml) {
    const abs = new Map();
    for (const a of desc(nuXml.documentElement, 'abstractNum')) {
      const lv = new Map();
      for (const l of kids(a, 'lvl')) lv.set(+attr(l, 'ilvl'), { fmt: attr(kid(l, 'numFmt'), 'val') || 'decimal', start: +attr(kid(l, 'start'), 'val') || 1 });
      abs.set(attr(a, 'abstractNumId'), lv);
    }
    for (const n of desc(nuXml.documentElement, 'num')) {
      const lv = new Map(abs.get(attr(kid(n, 'abstractNumId'), 'val')) || []);
      for (const o of kids(n, 'lvlOverride')) {
        const so = kid(o, 'startOverride'), il = +attr(o, 'ilvl');
        if (so && lv.has(il)) lv.set(il, { ...lv.get(il), start: +attr(so, 'val') || 1 });
      }
      ctx.numbering.set(attr(n, 'numId'), lv);
    }
  }
  for (const r of rels.values()) {
    if (r.type === 'header' || r.type === 'footer') {
      const x = zipText(files, r.target) || '';
      const txt = (x.match(/<w:t(?:\s[^>]*)?>[^<]*/g) || []).map(t => t.replace(/^<w:t[^>]*>/, '')).join('').trim();
      if (txt && !/^\d+$/.test(txt)) ctx.notes.add('headers and footers');
    }
    if (r.type === 'comments') ctx.notes.add('comments');
    if (r.type === 'footnotes' || r.type === 'endnotes') { const x = zipText(files, r.target) || ''; if ((x.match(/<w:footnote |<w:endnote /g) || []).length > 2) ctx.notes.add('footnotes'); }
  }

  const body = desc(docXml.documentElement, 'body')[0];
  const frag = document.createDocumentFragment();
  convertBlocks(kids(body), frag, ctx);
  if (!frag.childNodes.length) frag.append(h('p', {}, h('br')));

  // Page setup from the last section
  const setup = { size: 'letter', orient: 'portrait', margin: 'normal', pageNumbers: false };
  const sp = kid(body, 'sectPr');
  if (sp) {
    const sz = kid(sp, 'pgSz'), mg = kid(sp, 'pgMar');
    if (sz) {
      let w = +attr(sz, 'w') / TWIP_IN, hgt = +attr(sz, 'h') / TWIP_IN;
      if (attr(sz, 'orient') === 'landscape' || w > hgt) { setup.orient = 'landscape'; [w, hgt] = [hgt, w]; }
      setup.size = Math.abs(w - 8.27) < 0.15 ? 'a4' : Math.abs(hgt - 14) < 0.2 ? 'legal' : 'letter';
    }
    if (mg) {
      const l = (+attr(mg, 'left') || 1440) / TWIP_IN;
      setup.margin = Object.entries(MARGINS).reduce((best, [k, v]) => Math.abs(v - l) < Math.abs(MARGINS[best] - l) ? k : best, 'normal');
    }
    for (const fr of kids(sp, 'footerReference')) {
      const r = rels.get(attr(fr, 'id')), x = r && zipText(files, r.target);
      if (x && /PAGE/.test(x)) setup.pageNumbers = true;
    }
  }
  const app = zipText(files, 'docProps/app.xml') || '';
  return { frag, setup, notes: [...ctx.notes], ownFile: /<Application>Local Docs<\/Application>/.test(app) };
}

function styleName(ctx, id) { const s = ctx.styles.get(id); return s ? s.name : String(id || '').toLowerCase(); }
function styleChain(ctx, id) {   // the style and the styles it is based on
  const out = [];
  for (let k = 0; id && k < 10; k++) { const s = ctx.styles.get(id); if (!s) break; out.push(s); id = s.basedOn; }
  return out;
}
function blockTagFor(ctx, pStyleId, pPr) {
  for (const s of styleChain(ctx, pStyleId)) {
    const n = s.name, m = /^heading ([1-9])$/.exec(n);
    if (m) return 'H' + Math.min(4, +m[1]);
    if (n === 'title') return 'P.title';
    if (n === 'quote' || n === 'intense quote') return 'BLOCKQUOTE';
    if (n === 'code' || n === 'html preformatted' || n === 'plain text') return 'PRE';
  }
  const ol = pPr && kid(pPr, 'outlineLvl');
  if (ol && +attr(ol, 'val') < 4) return 'H' + (+attr(ol, 'val') + 1);
  return 'P';
}
function makeBlock(tag) {
  if (tag === 'P.title') return h('p', { class: 'title' });
  return document.createElement(tag.toLowerCase());
}

function convertBlocks(els, parent, ctx) {
  let stack = [];   // open lists: [{level, numId, list, lastLi}]
  const closeTo = lvl => { while (stack.length && stack[stack.length - 1].level > lvl) stack.pop(); };
  for (const el of els) {
    const name = el.localName;
    if (name === 'p') {
      const pPr = kid(el, 'pPr'), pStyleId = attr(kid(pPr, 'pStyle'), 'val');
      let numPr = kid(pPr, 'numPr');
      if (!numPr) for (const s of styleChain(ctx, pStyleId)) { const np = s.pPr && kid(s.pPr, 'numPr'); if (np && kid(np, 'numId')) { numPr = np; break; } }
      const numId = numPr && attr(kid(numPr, 'numId'), 'val');
      const level = numPr ? (+attr(kid(numPr, 'ilvl'), 'val') || 0) : 0;
      const nodes = convertParagraph(el, ctx, pPr, pStyleId, !!(numId && numId !== '0'));
      if (numId && numId !== '0' && ctx.numbering.has(numId)) {
        const lv = ctx.numbering.get(numId).get(level) || { fmt: 'bullet', start: 1 };
        const tag = lv.fmt === 'bullet' || lv.fmt === 'none' ? 'UL' : 'OL';
        closeTo(level);
        let top = stack[stack.length - 1];
        if (top && top.level === level && (top.numId !== numId || top.list.tagName !== tag)) { stack.pop(); top = stack[stack.length - 1]; }
        if (!top || top.level < level) {
          const list = document.createElement(tag);
          if (tag === 'OL' && lv.start > 1) list.setAttribute('start', lv.start);
          if (top && top.lastLi) top.lastLi.append(list); else parent.append(list);
          top = { level, numId, list, lastLi: null }; stack.push(top);
        }
        const li = h('li');
        const [first, ...more] = nodes;
        if (first) {
          if (first.tagName === 'P' && !first.className) { li.append(...first.childNodes); if (first.style.textAlign) li.style.textAlign = first.style.textAlign; }
          else li.append(first);
        }
        if (!li.childNodes.length) li.append(h('br'));
        top.list.append(li); top.lastLi = li;
        for (const m of more) li.append(m);
        continue;
      }
      stack = [];
      parent.append(...nodes);
    } else if (name === 'tbl') { stack = []; parent.append(convertTable(el, ctx)); }
    else if (name === 'sdt') { const c = kid(el, 'sdtContent'); if (c) { stack = []; convertBlocks(kids(c), parent, ctx); } }
    else if (name === 'customXml' || name === 'ins' || name === 'smartTag') { stack = []; convertBlocks(kids(el), parent, ctx); }
    else if (name === 'AlternateContent') { const c = kid(el, 'Choice') || kid(el, 'Fallback'); if (c) convertBlocks(kids(c), parent, ctx); }
    else if (name === 'oMathPara') { ctx.notes.add('equations'); }
  }
}

// One <w:p> -> one or more editor blocks (a page break inside a paragraph splits it).
function convertParagraph(p, ctx, pPr, pStyleId, inList) {
  const tag = inList ? 'P' : blockTagFor(ctx, pStyleId, pPr);
  const out = [], extra = [];
  let cur = makeBlock(tag);
  const jc = attr(kid(pPr, 'jc'), 'val');
  const align = { center: 'center', right: 'right', end: 'right', both: 'justify', distribute: 'justify' }[jc];
  const ind = kid(pPr, 'ind'), left = ind ? (+(attr(ind, 'left') || attr(ind, 'start')) || 0) : 0;
  const style = b => { if (align) b.style.textAlign = align; if (!inList && left >= 200 && tag !== 'BLOCKQUOTE') b.style.marginLeft = Math.round(left / TWIP_PX) + 'px'; return b; };
  if (pPr && kid(pPr, 'pageBreakBefore') && attr(kid(pPr, 'pageBreakBefore'), 'val') !== '0') out.push(h('div', { class: 'page-break', contenteditable: 'false' }));
  // Paragraph mark formatting (pPr/rPr) is not applied to text; runs carry their own.
  const pstyleR = styleChain(ctx, pStyleId).find(s => s.rPr && tag === 'P');
  const st = { field: 0, inInstr: false, link: null };
  const emit = node => { cur.append(node); };
  const pageBreak = () => {
    out.push(style(cur)); out.push(h('div', { class: 'page-break', contenteditable: 'false' })); cur = makeBlock(tag);
  };
  const walk = (nodes, link) => {
    for (const n of nodes) {
      const ln = n.localName;
      if (ln === 'r') convertRun(n, ctx, st, emit, pageBreak, link, extra, pstyleR);
      else if (ln === 'hyperlink') {
        const rel = ctx.rels.get(attr(n, 'id'));
        const href = rel && rel.external ? rel.target : (attr(n, 'anchor') ? '#' + attr(n, 'anchor') : null);
        if (href && /^(https?:|mailto:|tel:|#)/i.test(href)) {
          const a = h('a', { href });
          const save = cur; cur = a;  // collect the link's runs into <a>
          walk(kids(n), a);
          cur = save; if (a.childNodes.length) cur.append(a);
        } else walk(kids(n), link);
      } else if (ln === 'ins' || ln === 'smartTag' || ln === 'customXml' || ln === 'fldSimple' || ln === 'dir' || ln === 'bdo') walk(kids(n), link);
      else if (ln === 'sdt') walk(kids(kid(n, 'sdtContent')), link);
      else if (ln === 'AlternateContent') walk(kids(kid(n, 'Choice') || kid(n, 'Fallback')), link);
      else if (ln === 'oMath') ctx.notes.add('equations');
    }
  };
  walk(kids(p), null);
  if (!cur.childNodes.length) cur.append(h('br'));
  out.push(style(cur));
  return out.concat(extra);
}

function runFormat(rPr, ctx, styleR) {
  const s = {};
  const val = (el) => { const v = attr(el, 'val'); return !(v === '0' || v === 'false' || v === 'none'); };
  const apply = r => {
    if (!r) return;
    const rs = attr(kid(r, 'rStyle'), 'val');
    if (rs) { const n = styleName(ctx, rs); if (n === 'strong') s.b = true; if (n === 'emphasis') s.i = true; for (const st of styleChain(ctx, rs)) if (st.rPr && st.name !== 'hyperlink') apply(st.rPr); }
    for (const c of kids(r)) {
      switch (c.localName) {
        case 'b': s.b = val(c); break; case 'i': s.i = val(c); break;
        case 'u': s.u = val(c); break; case 'strike': case 'dstrike': s.s = val(c); break;
        case 'color': { const v = attr(c, 'val'); s.color = v && v !== 'auto' && /^[0-9A-Fa-f]{6}$/.test(v) ? v.toUpperCase() : null; break; }
        case 'highlight': { const v = HILITE[attr(c, 'val')]; s.bg = v || null; break; }
        case 'shd': { const f = attr(c, 'fill'); if (f && f !== 'auto' && /^[0-9A-Fa-f]{6}$/.test(f) && f.toUpperCase() !== 'FFFFFF') s.bg = f.toUpperCase(); break; }
        case 'sz': s.size = (+attr(c, 'val') || 0) / 2; break;
        case 'rFonts': { const f = attr(c, 'ascii') || attr(c, 'hAnsi'); if (f) s.font = f; break; }
        case 'vertAlign': { const v = attr(c, 'val'); s.sup = v === 'superscript'; s.sub = v === 'subscript'; break; }
        case 'caps': s.caps = val(c); break;
        case 'vanish': s.hidden = val(c); break;
      }
    }
  };
  if (styleR && styleR.rPr) { /* paragraph style run formatting is shown by the block style itself */ }
  apply(rPr);
  return s;
}
function styledNode(text, f, ctx) {
  let node = document.createTextNode(f.caps ? text.toUpperCase() : text);
  const css = [];
  if (f.b) css.push('font-weight:bold');
  if (f.i) css.push('font-style:italic');
  const deco = [f.u && 'underline', f.s && 'line-through'].filter(Boolean);
  if (deco.length) css.push('text-decoration:' + deco.join(' '));
  if (f.color && f.color !== '000000') css.push('color:#' + f.color);
  if (f.bg) css.push('background-color:#' + f.bg);
  if (f.size && Math.abs(f.size - ctx.defSize) > 0.01) css.push(`font-size:${f.size}pt`);
  if (f.font && f.font !== ctx.defFont && !/^\+/.test(f.font)) css.push(`font-family:${/\s/.test(f.font) ? `"${f.font}"` : f.font}`);
  if (f.sup || f.sub) { const e = h(f.sup ? 'sup' : 'sub'); e.append(node); node = e; }
  if (css.length) { const sp = h('span', { style: css.join(';') }); sp.append(node); node = sp; }
  return node;
}
function convertRun(r, ctx, st, emit, pageBreak, link, extra, styleR) {
  const f = runFormat(kid(r, 'rPr'), ctx, styleR);
  if (f.hidden) return;
  let text = '';
  const flushText = () => { if (text) { emit(styledNode(text, f, ctx)); text = ''; } };
  for (const c of kids(r)) {
    switch (c.localName) {
      case 'fldChar': {
        const t = attr(c, 'fldCharType');
        if (t === 'begin') { st.field++; st.inInstr = true; } else if (t === 'separate') st.inInstr = false; else if (t === 'end') { st.field = Math.max(0, st.field - 1); st.inInstr = false; }
        break;
      }
      case 'instrText': break;
      case 't': if (!st.inInstr) text += c.textContent; break;
      case 'tab': if (!st.inInstr) text += '\t'; break;
      case 'noBreakHyphen': text += '\u2011'; break;
      case 'br': case 'cr':
        flushText();
        if (attr(c, 'type') === 'page') pageBreak(); else if (!st.inInstr) emit(h('br'));
        break;
      case 'drawing': case 'pict': case 'object': flushText(); convertDrawing(c, ctx, emit, extra); break;
      case 'AlternateContent': {
        flushText();
        const ch = kid(c, 'Choice'), fb = kid(c, 'Fallback');
        const pick = ch && desc(ch, 'blip').length ? ch : ch && desc(ch, 'txbxContent').length ? ch : fb || ch;
        if (pick) for (const k of kids(pick)) convertDrawing(k, ctx, emit, extra);
        break;
      }
      case 'footnoteReference': case 'endnoteReference': ctx.notes.add('footnotes'); break;
      case 'sym': { const ch = parseInt(attr(c, 'char'), 16); if (ch >= 0x20 && ch < 0xF000) text += String.fromCodePoint(ch); break; }
    }
  }
  flushText();
}
function convertDrawing(el, ctx, emit, extra) {
  // Text boxes: their paragraphs are placed after the paragraph that holds them.
  for (const tb of desc(el, 'txbxContent')) { const holder = document.createDocumentFragment(); convertBlocks(kids(tb), holder, ctx); extra.push(...holder.childNodes); ctx.notes.add('text boxes (their text was moved into the page)'); }
  const blips = desc(el, 'blip').concat(desc(el, 'imagedata'));
  for (const b of blips) {
    const id = attr(b, 'embed') || attr(b, 'id');
    const rel = id && ctx.rels.get(id);
    if (!rel || rel.external) continue;
    const bytes = ctx.files.get(rel.target);
    if (!bytes) continue;
    const mime = mimeOf(rel.target);
    if (!/^image\/(png|jpeg|gif|bmp|webp)$/.test(mime)) { ctx.notes.add('some pictures in older formats (EMF/WMF)'); emit(document.createTextNode('[picture]')); continue; }
    const ext = desc(el, 'extent')[0];
    let w = ext ? Math.round(+attr(ext, 'cx') / EMU_PX) : 0;
    if (!w) { const shape = b.closest && b.parentElement; const stl = shape && attr(shape, 'style') || ''; const m = /width:([\d.]+)(pt|px)/.exec(stl); if (m) w = Math.round(+m[1] * (m[2] === 'pt' ? 4 / 3 : 1)); }
    const img = h('img', { src: bytesToDataUrl(bytes, mime), alt: attr(desc(el, 'docPr')[0], 'descr') || '' });
    if (w) img.setAttribute('width', w);
    emit(img);
    ctx.imgCount++;
  }
}
function convertTable(tbl, ctx) {
  const table = h('table'), tbody = h('tbody'); table.append(tbody);
  let thead = null;
  const origin = [];   // grid column -> td that a vertical merge continues
  for (const tr of kids(tbl, 'tr')) {
    const row = h('tr'); let col = 0;
    const isHeader = !!desc(kid(tr, 'trPr'), 'tblHeader').length;
    const cells = [];
    for (const c of kids(tr)) {
      if (c.localName === 'tc') cells.push(c);
      else if (c.localName === 'sdt') cells.push(...desc(c, 'tc'));
    }
    for (const tc of cells) {
      const pr = kid(tc, 'tcPr'), span = +attr(kid(pr, 'gridSpan'), 'val') || 1, vm = kid(pr, 'vMerge');
      if (vm && attr(vm, 'val') !== 'restart') {
        const o = origin[col]; if (o) o.rowSpan = (o.rowSpan || 1) + 1;
        col += span; continue;
      }
      const td = h(isHeader ? 'th' : 'td');
      if (span > 1) td.colSpan = span;
      const fill = attr(kid(pr, 'shd'), 'fill');
      if (fill && fill !== 'auto' && /^[0-9A-Fa-f]{6}$/.test(fill) && fill.toUpperCase() !== 'FFFFFF') td.style.backgroundColor = '#' + fill;
      convertBlocks(kids(tc).filter(k => k.localName !== 'tcPr'), td, ctx);
      if (!td.childNodes.length) td.append(h('p', {}, h('br')));
      for (let k = 0; k < span; k++) origin[col + k] = vm ? td : null;
      row.append(td); col += span;
    }
    if (isHeader && !tbody.rows.length) { if (!thead) { thead = h('thead'); table.prepend(thead); } thead.append(row); }
    else tbody.append(row);
  }
  return table;
}
