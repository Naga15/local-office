/* PowerPoint (.pptx) files: reading a deck in and writing one out.
   Deck units are points: a 16:9 slide is 960 x 540 (1 pt = 12700 EMU).
   Deck: { w, h, theme, slides: [{ id, bg, bgImg, els, notes, hidden }] }; pictures live in a separate media Map (id -> {data, mime}). */
const EMU_PT = 12700;
const toPt = e => Math.round((+e || 0) / EMU_PT * 100) / 100;
const toEmu = p => Math.round((+p || 0) * EMU_PT);
const P_NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const RT = t => (t === 'core-properties' ? 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/' : 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/') + t;
const PCT = 'application/vnd.openxmlformats-officedocument.presentationml.';
const INSET = [7.2, 3.6, 7.2, 3.6];
const INDENT = 27;   // points per list level
const THEMES = {
  plain: { name: 'Plain', bg: 'FFFFFF', fg: '1F2937', muted: '6B7280', accent: '2563EB', head: 'Calibri', body: 'Calibri' },
  midnight: { name: 'Midnight', bg: '0F172A', fg: 'F1F5F9', muted: '94A3B8', accent: '38BDF8', head: 'Segoe UI Semibold', body: 'Segoe UI' },
  paper: { name: 'Paper', bg: 'FBF7EF', fg: '3B2F2F', muted: '7C6F64', accent: 'B45309', head: 'Georgia', body: 'Georgia' },
  forest: { name: 'Forest', bg: 'F0FDF4', fg: '14532D', muted: '4D7C0F', accent: '16A34A', head: 'Trebuchet MS', body: 'Trebuchet MS' },
  bold: { name: 'Bold', bg: '1E1B4B', fg: 'FFFFFF', muted: 'C7D2FE', accent: 'F59E0B', head: 'Arial Black', body: 'Arial' },
  slate: { name: 'Slate', bg: 'F8FAFC', fg: '0F172A', muted: '64748B', accent: '7C3AED', head: 'Segoe UI Semibold', body: 'Segoe UI' },
};
const EXT_OF = { 'image/png': 'png', 'image/jpeg': 'jpeg', 'image/gif': 'gif', 'image/bmp': 'bmp', 'image/svg+xml': 'svg', 'image/x-emf': 'emf', 'image/x-wmf': 'wmf', 'image/tiff': 'tiff', 'image/webp': 'webp' };
const newId = () => Math.random().toString(36).slice(2, 10);
const isDarkHex = hex => { const n = parseInt(hex || 'FFFFFF', 16); return ((n >> 16 & 255) * 299 + (n >> 8 & 255) * 587 + (n & 255) * 114) / 1000 < 140; };
function mixHex(a, b, t) {   // t = share of b
  const x = parseInt(a, 16), y = parseInt(b, 16);
  const ch = s => Math.round((x >> s & 255) * (1 - t) + (y >> s & 255) * t);
  return [16, 8, 0].map(s => ch(s).toString(16).padStart(2, '0')).join('').toUpperCase();
}
// Default text color: white on filled shapes and dark fills, else the theme's text color.
function textColorFor(el, deck, cellFill) {
  const f = cellFill !== undefined ? cellFill : el && el.type === 'shape' ? el.fill : null;
  if (f) return isDarkHex(f) ? 'FFFFFF' : '1F2937';
  if (el && el.text && el.text.tone === 'muted') return deck.theme.muted;
  if (el && el.text && el.text.color) return el.text.color;
  return deck.theme.fg;
}
const fontFor = (el, deck) => el && el.role === 'title' ? deck.theme.head : deck.theme.body;
const sizeFor = el => (el && el.text && el.text.sz) || (el && el.role === 'title' ? 40 : 18);

/* ====================================================================================
   WRITING .pptx
   ==================================================================================== */
const solidXml = c => `<a:solidFill><a:srgbClr val="${c}"/></a:solidFill>`;
const GRP_HEAD = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';
const relsXml = list => XML_HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  list.map(([id, type, target]) => `<Relationship Id="${id}" Type="${RT(type)}" Target="${xmlEsc(target)}"/>`).join('') + '</Relationships>';
function xfrmXml(el, tag = 'a:xfrm') {
  return `<${tag}${el.rot ? ` rot="${Math.round(((el.rot % 360) + 360) % 360 * 60000)}"` : ''}${el.flipH ? ' flipH="1"' : ''}${el.flipV ? ' flipV="1"' : ''}>` +
    `<a:off x="${toEmu(el.x)}" y="${toEmu(el.y)}"/><a:ext cx="${Math.max(0, toEmu(el.w))}" cy="${Math.max(0, toEmu(el.h))}"/></${tag}>`;
}
function lnXml(line, arrow) {
  if (!line) return '<a:ln><a:noFill/></a:ln>';
  return `<a:ln w="${toEmu(line.w || 1)}">${solidXml(line.c || '000000')}${line.dash ? `<a:prstDash val="${line.dash}"/>` : ''}` +
    `${arrow === 'both' ? '<a:headEnd type="triangle"/>' : ''}${arrow ? '<a:tailEnd type="triangle"/>' : ''}</a:ln>`;
}
function rPrXml(r, deck, el, tag = 'a:rPr', cellFill) {
  const sz = r.sz || sizeFor(el), color = r.c || textColorFor(el, deck, cellFill), font = r.f || fontFor(el, deck);
  return `<${tag} lang="en-US" sz="${Math.round(sz * 100)}" b="${r.b ? 1 : 0}"${r.i ? ' i="1"' : ''}${r.u ? ' u="sng"' : ''}${r.s ? ' strike="sngStrike"' : ''} dirty="0">` +
    `${solidXml(color)}<a:latin typeface="${xmlEsc(font)}"/><a:cs typeface="${xmlEsc(font)}"/>` +
    `</${tag}>`;
}
function paraXml(p, deck, el, cellFill) {
  const lvl = Math.min(8, p.lvl || 0), al = { l: 'l', ctr: 'ctr', r: 'r', just: 'just' }[p.al] || 'l';
  let bu = '<a:buNone/>', mar = lvl * INDENT, ind = 0;
  if (p.bu === 'num') { bu = '<a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod"/>'; mar = (lvl + 1) * INDENT; ind = -INDENT; }
  else if (p.bu) { bu = `<a:buFont typeface="Arial"/><a:buChar char="${xmlEsc(p.bu)}"/>`; mar = (lvl + 1) * INDENT; ind = -INDENT; }
  const ls = `<a:lnSpc><a:spcPct val="${Math.round((p.ls || 1) * 100000)}"/></a:lnSpc>`;
  const sb = p.sb ? `<a:spcBef><a:spcPts val="${Math.round(p.sb * 100)}"/></a:spcBef>` : '';
  const sa = p.sa ? `<a:spcAft><a:spcPts val="${Math.round(p.sa * 100)}"/></a:spcAft>` : '';
  const runs = p.runs.map(r => r.t === '\n' ? `<a:br>${rPrXml(r, deck, el, 'a:rPr', cellFill)}</a:br>` : r.t ? `<a:r>${rPrXml(r, deck, el, 'a:rPr', cellFill)}<a:t>${xmlEsc(r.t)}</a:t></a:r>` : '').join('');
  const last = p.runs.length ? p.runs[p.runs.length - 1] : (p.end || {});
  return `<a:p><a:pPr marL="${toEmu(mar)}" indent="${toEmu(ind)}"${lvl ? ` lvl="${lvl}"` : ''} algn="${al}">${ls}${sb}${sa}${bu}</a:pPr>${runs}${rPrXml(last, deck, el, 'a:endParaRPr', cellFill)}</a:p>`;
}
function txBodyXml(t, deck, el, tag = 'p:txBody', cellFill) {
  const paras = t && t.paras && t.paras.length ? t.paras : [{ runs: [] }];
  let body;
  if (tag === 'a:txBody') body = '<a:bodyPr/>';
  else {
    const ins = (t && t.inset) || INSET, anchor = { t: 't', ctr: 'ctr', b: 'b' }[t && t.anchor] || 't';
    body = `<a:bodyPr wrap="square" lIns="${toEmu(ins[0])}" tIns="${toEmu(ins[1])}" rIns="${toEmu(ins[2])}" bIns="${toEmu(ins[3])}" rtlCol="0" anchor="${anchor}">${t && t.autoH ? '<a:spAutoFit/>' : '<a:noAutofit/>'}</a:bodyPr>`;
  }
  return `<${tag}>${body}<a:lstStyle/>${paras.map(p => paraXml(p, deck, el, cellFill)).join('')}</${tag}>`;
}
function tableXml(el, deck, id, name) {
  const tb = el.table, border = tb.border || 'BFBFBF';
  const ln = side => border === 'none' ? `<a:${side} w="12700"><a:noFill/></a:${side}>` : `<a:${side} w="12700" cap="flat" cmpd="sng" algn="ctr">${solidXml(border)}<a:prstDash val="solid"/></a:${side}>`;
  const rows = tb.rows.map(row => `<a:tr h="${toEmu(row.h)}">${row.cells.map(c => {
    const span = (c.cs > 1 ? ` gridSpan="${c.cs}"` : '') + (c.rs > 1 ? ` rowSpan="${c.rs}"` : '') + (c.hm ? ' hMerge="1"' : '') + (c.vm ? ' vMerge="1"' : '');
    return `<a:tc${span}>${txBodyXml({ paras: c.paras }, deck, el, 'a:txBody', c.fill || null)}<a:tcPr marL="91440" marR="91440" marT="45720" marB="45720" anchor="${c.anchor === 'ctr' ? 'ctr' : c.anchor === 'b' ? 'b' : 't'}">` +
      `${ln('lnL')}${ln('lnR')}${ln('lnT')}${ln('lnB')}${c.fill ? solidXml(c.fill) : '<a:noFill/>'}</a:tcPr></a:tc>`;
  }).join('')}</a:tr>`).join('');
  return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${name}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>` +
    `${xfrmXml({ ...el, rot: 0, flipH: false, flipV: false }, 'p:xfrm')}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/>` +
    `<a:tblGrid>${tb.cols.map(w => `<a:gridCol w="${toEmu(w)}"/>`).join('')}</a:tblGrid>${rows}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
}
function elXml(el, deck, nextId, ctx) {
  const id = nextId(), label = { text: 'TextBox', shape: 'Shape', image: 'Picture', table: 'Table', line: 'Line' }[el.type] || 'Shape';
  const name = xmlEsc(el.role === 'title' ? `Title ${id}` : `${label} ${id}`);
  if (el.type === 'image') {
    const rid = ctx.imgRel(el.img);
    if (!rid) return '';
    const cr = el.crop ? `<a:srcRect l="${Math.round(el.crop.l * 1e5)}" t="${Math.round(el.crop.t * 1e5)}" r="${Math.round(el.crop.r * 1e5)}" b="${Math.round(el.crop.b * 1e5)}"/>` : '';
    return `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="${name}" descr="${xmlEsc(el.alt || '')}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>` +
      `<p:blipFill><a:blip r:embed="${rid}"/>${cr}<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrmXml(el)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${el.line ? lnXml(el.line) : ''}</p:spPr></p:pic>`;
  }
  if (el.type === 'line') {
    return `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>${xfrmXml(el)}<a:prstGeom prst="line"><a:avLst/></a:prstGeom>${lnXml(el.line || { c: deck.theme.fg, w: 2 }, el.arrow)}</p:spPr></p:cxnSp>`;
  }
  if (el.type === 'table') return tableXml(el, deck, id, name);
  const isTitle = el.role === 'title';
  const nv = isTitle ? '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr>' : `<p:cNvSpPr${el.type === 'text' ? ' txBox="1"' : ''}/><p:nvPr/>`;
  const geom = el.type === 'shape' ? (el.shape || 'rect') : 'rect';
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/>${nv}</p:nvSpPr><p:spPr>${xfrmXml(el)}<a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom>` +
    `${el.fill ? solidXml(el.fill) : '<a:noFill/>'}${lnXml(el.line)}</p:spPr>${txBodyXml(el.text, deck, el)}</p:sp>`;
}
function slideXml(s, deck, ctx) {
  let n = 1;
  const nextId = () => ++n;
  let bg;
  const bgRid = s.bgImg ? ctx.imgRel(s.bgImg) : null;
  if (bgRid) bg = `<p:bg><p:bgPr><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="${bgRid}"/><a:srcRect/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>`;
  else bg = `<p:bg><p:bgPr>${solidXml(s.bg || deck.theme.bg)}<a:effectLst/></p:bgPr></p:bg>`;
  const shapes = s.els.map(el => elXml(el, deck, nextId, ctx)).join('');
  return XML_HEAD + `<p:sld ${P_NS}${s.hidden ? ' show="0"' : ''}><p:cSld>${bg}<p:spTree>${GRP_HEAD}${shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
}
function notesSlideXml(text) {
  const paras = String(text).split(/\r?\n/).map(l => `<a:p>${l ? `<a:r><a:rPr lang="en-US" dirty="0"/><a:t>${xmlEsc(l)}</a:t></a:r>` : ''}<a:endParaRPr lang="en-US" dirty="0"/></a:p>`).join('');
  return XML_HEAD + `<p:notes ${P_NS}><p:cSld><p:spTree>${GRP_HEAD}` +
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>' +
    `<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${paras}</p:txBody></p:sp>` +
    '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>';
}
const CLR_MAP = '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>';
const lvlPr = (i, extra, rpr) => `<a:lvl${i}pPr ${extra} defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1">${rpr}</a:lvl${i}pPr>`;
function themeXml(th, name = 'Local Slides') {
  const acc = [th.accent, 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47'];
  const sc = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
  return XML_HEAD + `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="${xmlEsc(name)}"><a:themeElements>` +
    `<a:clrScheme name="${xmlEsc(name)}"><a:dk1><a:srgbClr val="${th.fg}"/></a:dk1><a:lt1><a:srgbClr val="${th.bg}"/></a:lt1><a:dk2><a:srgbClr val="${th.fg}"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>` +
    acc.map((c, i) => `<a:accent${i + 1}><a:srgbClr val="${c}"/></a:accent${i + 1}>`).join('') +
    '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>' +
    `<a:fontScheme name="${xmlEsc(name)}"><a:majorFont><a:latin typeface="${xmlEsc(th.head)}"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="${xmlEsc(th.body)}"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>` +
    `<a:fmtScheme name="Office"><a:fillStyleLst>${sc}${sc}${sc}</a:fillStyleLst>` +
    '<a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>' +
    '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>' +
    `<a:bgFillStyleLst>${sc}${sc}${sc}</a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`;
}
function phSpXml(id, type, x, y, w, h, prompt) {
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${type === 'title' ? 'Title Placeholder' : 'Text Placeholder'} ${id - 1}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="${type}"${type === 'body' ? ' idx="1"' : ''}/></p:nvPr></p:nvSpPr>` +
    `<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>` +
    `<p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0" anchor="${type === 'title' ? 'ctr' : 't'}"><a:normAutofit/></a:bodyPr><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${prompt}</a:t></a:r><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>`;
}
function masterXml(W, H) {
  const tx = (font, sz) => `<a:defRPr sz="${sz}" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="${font}"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr>`;
  const body = [1, 2, 3].map(i => lvlPr(i, `marL="${228600 + (i - 1) * 457200}" indent="-228600" algn="l"`, `<a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPts val="1000"/></a:spcBef><a:buFont typeface="Arial"/><a:buChar char="•"/>${tx('+mn-lt', [2800, 2400, 2000][i - 1])}`)).join('');
  return XML_HEAD + `<p:sldMaster ${P_NS}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>${GRP_HEAD}` +
    phSpXml(2, 'title', Math.round(W * 0.07), Math.round(H * 0.05), Math.round(W * 0.86), Math.round(H * 0.18), 'Click to edit the title') +
    phSpXml(3, 'body', Math.round(W * 0.07), Math.round(H * 0.26), Math.round(W * 0.86), Math.round(H * 0.64), 'Click to edit the text') +
    `</p:spTree></p:cSld>${CLR_MAP}<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>` +
    `<p:txStyles><p:titleStyle>${lvlPr(1, 'algn="l"', `<a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPct val="0"/></a:spcBef><a:buNone/>${tx('+mj-lt', 4400)}`)}</p:titleStyle>` +
    `<p:bodyStyle>${body}</p:bodyStyle><p:otherStyle>${lvlPr(1, 'marL="0" algn="l"', tx('+mn-lt', 1800))}</p:otherStyle></p:txStyles></p:sldMaster>`;
}
function layoutXml() {
  return XML_HEAD + `<p:sldLayout ${P_NS} type="titleOnly" preserve="1"><p:cSld name="Title Only"><p:spTree>${GRP_HEAD}` +
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Click to edit the title</a:t></a:r><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>' +
    '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>';
}
function notesMasterXml() {
  return XML_HEAD + `<p:notesMaster ${P_NS}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>${GRP_HEAD}` +
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="1143000"/><a:ext cx="5486400" cy="3086100"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="12700"><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln></p:spPr></p:sp>' +
    '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" sz="quarter" idx="3"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="4400550"/><a:ext cx="5486400" cy="3600450"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0"/><a:lstStyle/><a:p><a:pPr lvl="0"/><a:r><a:rPr lang="en-US"/><a:t>Click to edit notes</a:t></a:r></a:p></p:txBody></p:sp>' +
    `</p:spTree></p:cSld>${CLR_MAP}<p:notesStyle>${lvlPr(1, 'marL="0" algn="l"', '<a:defRPr sz="1200" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr>')}</p:notesStyle></p:notesMaster>`;
}
async function exportPptx(deck, media, title) {
  const W = toEmu(deck.w), H = toEmu(deck.h);
  const parts = [], over = [], exts = new Set();
  const add = (name, data, type) => { parts.push({ name, data }); if (type) over.push([name, type]); };
  const mediaParts = new Map();
  let mediaN = 0;
  const mediaPart = id => {
    if (mediaParts.has(id)) return mediaParts.get(id);
    const m = media.get(id);
    if (!m) return null;
    const { mime, bytes } = dataUrlToBytes(m.data), ext = EXT_OF[mime] || 'png';
    const name = `ppt/media/image${++mediaN}.${ext}`;
    exts.add(ext); parts.push({ name, data: bytes }); mediaParts.set(id, name);
    return name;
  };
  const hasNotes = deck.slides.some(s => s.notes && s.notes.trim());
  const slideParts = [];
  deck.slides.forEach((s, i) => {
    const n = i + 1, rels = [['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml']];
    const relFor = (type, target) => { const id = 'rId' + (rels.length + 1); rels.push([id, type, target]); return id; };
    const ctx = { imgRel: id => { const p = mediaPart(id); return p ? relFor('image', '../media/' + p.split('/').pop()) : null; } };
    slideParts.push({ name: `ppt/slides/slide${n}.xml`, data: slideXml(s, deck, ctx) });
    over.push([`ppt/slides/slide${n}.xml`, PCT + 'slide+xml']);
    if (s.notes && s.notes.trim()) {
      relFor('notesSlide', `../notesSlides/notesSlide${n}.xml`);
      add(`ppt/notesSlides/notesSlide${n}.xml`, notesSlideXml(s.notes), PCT + 'notesSlide+xml');
      add(`ppt/notesSlides/_rels/notesSlide${n}.xml.rels`, relsXml([['rId1', 'notesMaster', '../notesMasters/notesMaster1.xml'], ['rId2', 'slide', `../slides/slide${n}.xml`]]));
    }
    add(`ppt/slides/_rels/slide${n}.xml.rels`, relsXml(rels));
  });
  parts.push(...slideParts);
  const presRels = [['rId1', 'slideMaster', 'slideMasters/slideMaster1.xml']];
  deck.slides.forEach((s, i) => presRels.push(['rId' + (i + 2), 'slide', `slides/slide${i + 1}.xml`]));
  const k = deck.slides.length + 2;
  if (hasNotes) presRels.push(['rId' + k, 'notesMaster', 'notesMasters/notesMaster1.xml']);
  presRels.push(['rId' + (k + 1), 'presProps', 'presProps.xml'], ['rId' + (k + 2), 'viewProps', 'viewProps.xml'], ['rId' + (k + 3), 'theme', 'theme/theme1.xml'], ['rId' + (k + 4), 'tableStyles', 'tableStyles.xml']);
  const defStyle = `<p:defaultTextStyle>${lvlPr(1, 'marL="0" algn="l"', '<a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr>')}</p:defaultTextStyle>`;
  add('ppt/presentation.xml', XML_HEAD + `<p:presentation ${P_NS} saveSubsetFonts="1"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>` +
    (hasNotes ? `<p:notesMasterIdLst><p:notesMasterId r:id="rId${k}"/></p:notesMasterIdLst>` : '') +
    `<p:sldIdLst>${deck.slides.map((s, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 2}"/>`).join('')}</p:sldIdLst>` +
    `<p:sldSz cx="${W}" cy="${H}"/><p:notesSz cx="6858000" cy="9144000"/>${defStyle}</p:presentation>`, PCT + 'presentation.main+xml');
  add('ppt/_rels/presentation.xml.rels', relsXml(presRels));
  add('ppt/slideMasters/slideMaster1.xml', masterXml(W, H), PCT + 'slideMaster+xml');
  add('ppt/slideMasters/_rels/slideMaster1.xml.rels', relsXml([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'], ['rId2', 'theme', '../theme/theme1.xml']]));
  add('ppt/slideLayouts/slideLayout1.xml', layoutXml(), PCT + 'slideLayout+xml');
  add('ppt/slideLayouts/_rels/slideLayout1.xml.rels', relsXml([['rId1', 'slideMaster', '../slideMasters/slideMaster1.xml']]));
  add('ppt/theme/theme1.xml', themeXml(deck.theme), 'application/vnd.openxmlformats-officedocument.theme+xml');
  if (hasNotes) {
    add('ppt/notesMasters/notesMaster1.xml', notesMasterXml(), PCT + 'notesMaster+xml');
    add('ppt/notesMasters/_rels/notesMaster1.xml.rels', relsXml([['rId1', 'theme', '../theme/theme2.xml']]));
    add('ppt/theme/theme2.xml', themeXml(THEMES.plain, 'Notes'), 'application/vnd.openxmlformats-officedocument.theme+xml');
  }
  add('ppt/presProps.xml', XML_HEAD + `<p:presentationPr ${P_NS}/>`, PCT + 'presProps+xml');
  add('ppt/viewProps.xml', XML_HEAD + `<p:viewPr ${P_NS}><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr><p:gridSpacing cx="76200" cy="76200"/></p:viewPr>`, PCT + 'viewProps+xml');
  add('ppt/tableStyles.xml', XML_HEAD + '<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>', PCT + 'tableStyles+xml');
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  add('docProps/core.xml', XML_HEAD + '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    `<dc:title>${xmlEsc(title || '')}</dc:title><dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`, 'application/vnd.openxmlformats-package.core-properties+xml');
  add('docProps/app.xml', XML_HEAD + `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>Local Slides</Application><Slides>${deck.slides.length}</Slides></Properties>`, 'application/vnd.openxmlformats-officedocument.extended-properties+xml');
  const rootRels = relsXml([['rId1', 'officeDocument', 'ppt/presentation.xml'], ['rId2', 'core-properties', 'docProps/core.xml'], ['rId3', 'extended-properties', 'docProps/app.xml']]);
  const MIME_OF_EXT = Object.fromEntries(Object.entries(EXT_OF).map(([m, e]) => [e, m]));
  const types = XML_HEAD + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
    [...exts].map(e => `<Default Extension="${e}" ContentType="${MIME_OF_EXT[e]}"/>`).join('') +
    over.map(([n, t]) => `<Override PartName="/${n}" ContentType="${t}"/>`).join('') + '</Types>';
  return makeZip([{ name: '[Content_Types].xml', data: types }, { name: '_rels/.rels', data: rootRels }, ...parts], 'application/vnd.openxmlformats-officedocument.presentationml.presentation');
}

/* ====================================================================================
   READING .pptx
   ==================================================================================== */
const PRST_CLR = { black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00', gray: '808080', grey: '808080', darkGray: 'A9A9A9', lightGray: 'D3D3D3', orange: 'FFA500', navy: '000080' };
function hexToHsl(hex) {
  const n = parseInt(hex, 16), r = (n >> 16 & 255) / 255, g = (n >> 8 & 255) / 255, b = (n & 255) / 255;
  const mx = Math.max(r, g, b), mn = Math.min(r, g, b), l = (mx + mn) / 2;
  let hh = 0, s = 0;
  if (mx !== mn) { const d = mx - mn; s = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn); hh = mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4; hh /= 6; }
  return [hh, s, l];
}
function hslToHex(hh, s, l) {
  const f = t => { t = (t + 1) % 1; return t < 1 / 6 ? p + (q - p) * 6 * t : t < 1 / 2 ? q : t < 2 / 3 ? p + (q - p) * (2 / 3 - t) * 6 : p; };
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
  const rgb = s === 0 ? [l, l, l] : [f(hh + 1 / 3), f(hh), f(hh - 1 / 3)];
  return rgb.map(v => Math.round(clamp(v, 0, 1) * 255).toString(16).padStart(2, '0')).join('').toUpperCase();
}
const toLin = v => { v /= 255; return v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4; };
const fromLin = v => { v = clamp(v, 0, 1); return Math.round((v <= 0.0031308 ? v * 12.92 : 1.055 * v ** (1 / 2.4) - 0.055) * 255); };
function linMix(hex, fn) {
  const n = parseInt(hex, 16);
  return [16, 8, 0].map(sh => fromLin(fn(toLin(n >> sh & 255))).toString(16).padStart(2, '0')).join('').toUpperCase();
}
const tintHex = (hex, v) => linMix(hex, l => l * v + (1 - v));
const shadeHex = (hex, v) => linMix(hex, l => l * v);
// A color element (or a fill holding one) -> "RRGGBB"; ph is the color that "phClr" stands for.
function readClr(node, ctx, ph) {
  if (!node) return null;
  const c = /Clr$/.test(node.localName) ? node : kids(node).find(k => /Clr$/.test(k.localName));
  if (!c) return null;
  let hex = null;
  switch (c.localName) {
    case 'srgbClr': hex = attr(c, 'val'); break;
    case 'sysClr': hex = attr(c, 'lastClr') || (attr(c, 'val') === 'window' ? 'FFFFFF' : '000000'); break;
    case 'schemeClr': { const v = attr(c, 'val'); if (v === 'phClr') { hex = ph || null; break; } hex = ctx.colors[ctx.clrMap[v] || v] || ctx.colors[v] || null; break; }
    case 'prstClr': hex = PRST_CLR[attr(c, 'val')] || '000000'; break;
    case 'scrgbClr': hex = ['r', 'g', 'b'].map(k => Math.round(clamp(+attr(c, k) / 100000, 0, 1) * 255).toString(16).padStart(2, '0')).join(''); break;
    case 'hslClr': hex = hslToHex(+attr(c, 'hue') / 21600000, +attr(c, 'sat') / 100000, +attr(c, 'lum') / 100000); break;
  }
  if (!hex || !/^[0-9a-f]{6}$/i.test(hex)) return null;
  hex = hex.toUpperCase();
  for (const m of kids(c)) {
    const v = +attr(m, 'val') / 100000;
    if (m.localName === 'lumMod' || m.localName === 'lumOff') { const [hh, s, l] = hexToHsl(hex); hex = hslToHex(hh, s, clamp(m.localName === 'lumMod' ? l * v : l + v, 0, 1)); }
    else if (m.localName === 'tint') hex = tintHex(hex, v);
    else if (m.localName === 'shade') hex = shadeHex(hex, v);
  }
  return hex;
}
function readTheme(x) {
  const colors = { dk1: '000000', lt1: 'FFFFFF', dk2: '44546A', lt2: 'E7E6E6', accent1: '4472C4', accent2: 'ED7D31', accent3: 'A5A5A5', accent4: 'FFC000', accent5: '5B9BD5', accent6: '70AD47', hlink: '0563C1', folHlink: '954F72' };
  let major = 'Calibri Light', minor = 'Calibri';
  const lnW = [0.5, 1, 1.5];
  if (x) {
    const cs = desc(x.documentElement, 'clrScheme')[0];
    for (const k of kids(cs)) { const v = readClr(k, { colors: {}, clrMap: {} }); if (v) colors[k.localName] = v; }
    const mj = desc(x.documentElement, 'majorFont')[0], mn = desc(x.documentElement, 'minorFont')[0];
    if (mj && attr(kid(mj, 'latin'), 'typeface')) major = attr(kid(mj, 'latin'), 'typeface');
    if (mn && attr(kid(mn, 'latin'), 'typeface')) minor = attr(kid(mn, 'latin'), 'typeface');
    const lst = desc(x.documentElement, 'lnStyleLst')[0];
    if (lst) kids(lst, 'ln').forEach((l, i) => { if (attr(l, 'w')) lnW[i] = toPt(attr(l, 'w')); });
  }
  return { colors, major, minor, lnW };
}
const phTypeOf = sp => { const ph = desc(kid(sp, 'nvSpPr') || kid(sp, 'nvPicPr') || sp, 'ph')[0]; return ph ? { type: attr(ph, 'type') || 'obj', idx: attr(ph, 'idx') } : null; };
const normPh = t => t === 'ctrTitle' ? 'title' : t === 'subTitle' || t === 'obj' ? 'body' : t;
function findPh(part, ph, loose) {
  if (!part) return null;
  const tree = desc(part.xml.documentElement, 'spTree')[0];
  const sps = desc(tree, 'sp').filter(sp => phTypeOf(sp));
  if (ph.idx != null && !loose) { const hit = sps.find(sp => phTypeOf(sp).idx === ph.idx); if (hit) return hit; }
  const want = loose ? normPh(ph.type) : ph.type;
  return sps.find(sp => (loose ? normPh(phTypeOf(sp).type) : phTypeOf(sp).type) === want) || null;
}
function fontName(tf, ctx) { if (!tf) return null; if (/^\+mj/.test(tf)) return ctx.theme.major; if (/^\+mn/.test(tf)) return ctx.theme.minor; return tf; }
// The chain of level styles a paragraph inherits from, most specific first.
function levelChain(lists, lvl) { return lists.filter(Boolean).map(l => kid(l, `lvl${lvl + 1}pPr`)).filter(Boolean); }
function readParas(txBody, ctx, info) {
  const bodyPr = kid(txBody, 'bodyPr'), fit = kid(bodyPr, 'normAutofit');
  const scale = fit && attr(fit, 'fontScale') ? +attr(fit, 'fontScale') / 100000 : 1;
  const own = kid(txBody, 'lstStyle');
  const paras = [];
  for (const p of kids(txBody, 'p')) {
    const pPr = kid(p, 'pPr'), lvl = +(attr(pPr, 'lvl') || 0);
    const ownN = [pPr, ...levelChain([own], lvl)].filter(Boolean).length;
    const chain = [pPr, ...levelChain([own, ...info.lists], lvl)].filter(Boolean);
    const first = fn => { for (const x of chain) { const v = fn(x); if (v != null) return v; } return null; };
    const algn = first(x => attr(x, 'algn'));
    let bu = null;
    const buEl = first(x => kids(x).find(k => /^bu(None|Char|AutoNum|Blip)$/.test(k.localName)) || null);
    if (buEl && buEl.localName === 'buChar') bu = attr(buEl, 'char') || '•';
    else if (buEl && buEl.localName === 'buAutoNum') bu = 'num';
    else if (buEl && buEl.localName === 'buBlip') bu = '•';
    if (bu && bu !== 'num' && /[\uF000-\uF0FF]/.test(bu)) bu = '•';   // symbol-font bullets
    const sbEl = first(x => kid(x, 'spcBef')), lsEl = first(x => kid(x, 'lnSpc'));
    const defR = chain.map(x => kid(x, 'defRPr')), ownR = defR.slice(0, ownN).filter(Boolean), restR = defR.slice(ownN).filter(Boolean);
    const runProps = rPr => {
      const all = [rPr, ...ownR, ...restR].filter(Boolean);
      const get = fn => { for (const x of all) { const v = fn(x); if (v != null) return v; } return null; };
      const sz = get(x => attr(x, 'sz')), b = get(x => attr(x, 'b')), i = get(x => attr(x, 'i')), u = get(x => attr(x, 'u')), st = get(x => attr(x, 'strike'));
      const clrOf = list => { for (const x of list) { const f = kid(x, 'solidFill') || kid(x, 'gradFill'); if (f) return readClr(f.localName === 'gradFill' ? desc(f, 'gs')[0] : f, ctx); } return null; };
      let c = clrOf([rPr, ...ownR].filter(Boolean));
      if (!c) c = info.fontClr || null;
      if (!c) c = clrOf(restR);
      if (!c) c = ctx.theme.colors[ctx.clrMap.tx1 || 'dk1'] || '000000';
      const latin = get(x => attr(kid(x, 'latin'), 'typeface'));
      const out = { sz: Math.round((sz ? +sz / 100 : info.defSz || 18) * scale * 10) / 10, c };
      if (b === '1' || b === 'true') out.b = true;
      if (i === '1' || i === 'true') out.i = true;
      if (u && u !== 'none') out.u = true;
      if (st && st !== 'noStrike') out.s = true;
      const f = fontName(latin, ctx) || (info.role === 'title' ? ctx.theme.major : ctx.theme.minor);
      if (f) out.f = f;
      return out;
    };
    const runs = [];
    for (const r of kids(p)) {
      if (r.localName === 'r' || r.localName === 'fld') {
        let t = desc(r, 't').map(x => x.textContent).join('');
        if (r.localName === 'fld' && /slidenum/i.test(attr(r, 'type') || '')) t = String(info.slideNo || t);
        if (t) runs.push({ t, ...runProps(kid(r, 'rPr')) });
      } else if (r.localName === 'br') runs.push({ t: '\n', ...runProps(kid(r, 'rPr')) });
    }
    const para = { runs };
    if (!runs.length) { const e = runProps(kid(p, 'endParaRPr')); para.end = { sz: e.sz, c: e.c, f: e.f }; }
    if (algn && algn !== 'l') para.al = { ctr: 'ctr', r: 'r', just: 'just', dist: 'just' }[algn] || 'l';
    if (lvl) para.lvl = lvl;
    if (bu) para.bu = bu;
    if (sbEl) { const pts = kid(sbEl, 'spcPts'), pct = kid(sbEl, 'spcPct'); const v = pts ? +attr(pts, 'val') / 100 : pct ? +attr(pct, 'val') / 100000 * ((runs[0] && runs[0].sz) || 18) : 0; if (v) para.sb = Math.round(v * scale * 10) / 10; }
    if (lsEl) { const pct = kid(lsEl, 'spcPct'); if (pct) { const v = +attr(pct, 'val') / 100000; if (v && Math.abs(v - 1) > 0.01) para.ls = Math.round(v * 100) / 100; } }
    paras.push(para);
  }
  return paras;
}
function readBodyPr(bodyPrs) {
  const get = n => { for (const b of bodyPrs) { const v = attr(b, n); if (v != null) return v; } return null; };
  const ins = ['lIns', 'tIns', 'rIns', 'bIns'].map((n, i) => { const v = get(n); return v != null ? toPt(v) : INSET[i]; });
  const anchor = { t: 't', ctr: 'ctr', b: 'b', just: 't', dist: 'ctr' }[get('anchor')] || 't';
  const autoH = bodyPrs.length && !!kid(bodyPrs[0], 'spAutoFit');
  return { inset: ins, anchor, autoH };
}
function readXfrm(x, T) {
  if (!x) return null;
  const off = kid(x, 'off'), ext = kid(x, 'ext');
  if (!off || !ext) return null;
  let r = { x: toPt(attr(off, 'x')), y: toPt(attr(off, 'y')), w: toPt(attr(ext, 'cx')), h: toPt(attr(ext, 'cy')) };
  if (T) r = T(r);
  const out = { ...r, rot: attr(x, 'rot') ? +attr(x, 'rot') / 60000 : 0 };
  if (attr(x, 'flipH') === '1') out.flipH = true;
  if (attr(x, 'flipV') === '1') out.flipV = true;
  return out;
}
function readFillOf(spPr, styleEl, ctx) {
  const f = kids(spPr).find(k => /^(noFill|solidFill|gradFill|blipFill|pattFill|grpFill)$/.test(k.localName));
  if (f) {
    if (f.localName === 'noFill') return null;
    if (f.localName === 'solidFill') return readClr(f, ctx);
    if (f.localName === 'gradFill') { const gs = desc(f, 'gs'); return gs.length ? readClr(gs[Math.floor(gs.length / 2)], ctx) : null; }
    if (f.localName === 'pattFill') return readClr(kid(f, 'fgClr'), ctx);
    if (f.localName === 'grpFill') return ctx.grpFill || null;
    return undefined;
  }
  const ref = styleEl && kid(styleEl, 'fillRef');
  if (ref && +attr(ref, 'idx') > 0) return readClr(ref, ctx);
  return undefined;
}
const refW = (ref, ctx) => { const w = (ctx.theme.lnW || [0.5, 1, 1.5]); return w[clamp(+attr(ref, 'idx') - 1, 0, w.length - 1)] || 1; };
function readLineOf(spPr, styleEl, ctx) {
  const ln = kid(spPr, 'ln'), ref = styleEl && kid(styleEl, 'lnRef');
  const arrowOf = l => { const he = kid(l, 'headEnd'), te = kid(l, 'tailEnd'); const h1 = he && attr(he, 'type') && attr(he, 'type') !== 'none', t1 = te && attr(te, 'type') && attr(te, 'type') !== 'none'; return h1 && t1 ? 'both' : t1 ? 'end' : h1 ? 'start' : null; };
  if (ln) {
    if (kid(ln, 'noFill')) return { line: null, arrow: null };
    const c = readClr(kid(ln, 'solidFill') || kid(ln, 'gradFill') && desc(kid(ln, 'gradFill'), 'gs')[0], ctx) || (ref && +attr(ref, 'idx') > 0 ? readClr(ref, ctx) : null);
    const w = attr(ln, 'w') ? toPt(attr(ln, 'w')) : (ref ? refW(ref, ctx) : 0.75);
    const dash = attr(kid(ln, 'prstDash'), 'val');
    return { line: c ? { c, w: Math.max(0.25, w), ...(dash && dash !== 'solid' ? { dash } : {}) } : null, arrow: arrowOf(ln) };
  }
  if (ref && +attr(ref, 'idx') > 0) { const c = readClr(ref, ctx); return { line: c ? { c, w: refW(ref, ctx) } : null, arrow: null }; }
  return { line: undefined, arrow: null };
}
// One shape tree -> elements. T maps child coordinates (for groups).
function readTree(tree, ctx, out, T, fromMaster) {
  for (const node of kids(tree)) {
    try {
      switch (node.localName) {
        case 'sp': { const el = readSp(node, ctx, T, fromMaster); if (el) out.push(el); break; }
        case 'cxnSp': { const el = readLine(node, ctx, T); if (el) out.push(el); break; }
        case 'pic': { const el = readPic(node, ctx, T); if (el) out.push(el); break; }
        case 'graphicFrame': { const el = readFrame(node, ctx, T); if (el) out.push(el); break; }
        case 'grpSp': {
          const gx = kid(kid(node, 'grpSpPr'), 'xfrm');
          const off = kid(gx, 'off'), ext = kid(gx, 'ext'), chOff = kid(gx, 'chOff'), chExt = kid(gx, 'chExt');
          let T2 = T;
          if (off && ext && chOff && chExt) {
            const ox = toPt(attr(off, 'x')), oy = toPt(attr(off, 'y')), sx = (+attr(ext, 'cx') || 1) / (+attr(chExt, 'cx') || 1), sy = (+attr(ext, 'cy') || 1) / (+attr(chExt, 'cy') || 1);
            const cx = toPt(attr(chOff, 'x')), cy = toPt(attr(chOff, 'y'));
            const inner = r => ({ x: ox + (r.x - cx) * sx, y: oy + (r.y - cy) * sy, w: r.w * sx, h: r.h * sy });
            T2 = T ? r => T(inner(r)) : inner;
          }
          const gf = kid(node, 'grpSpPr'), prev = ctx.grpFill;
          ctx.grpFill = gf && kid(gf, 'solidFill') ? readClr(kid(gf, 'solidFill'), ctx) : prev;
          readTree(node, ctx, out, T2, fromMaster);
          ctx.grpFill = prev;
          break;
        }
        case 'AlternateContent': { const ch = kid(node, 'Fallback') || kid(node, 'Choice'); if (ch) readTree(ch, ctx, out, T, fromMaster); break; }
      }
    } catch (e) { console.error(e); ctx.notes.add('some shapes'); }
  }
}
function readSp(sp, ctx, T, fromMaster) {
  const ph = phTypeOf(sp);
  if (ph && fromMaster) return null;   // layout/master placeholders are only prompts
  if (ph && /^(dt|ftr|sldNum|hdr)$/.test(ph.type) && !desc(sp, 't').some(t => t.textContent.trim())) return null;
  const spPr = kid(sp, 'spPr'), styleEl = kid(sp, 'style');
  const lay = ph ? findPh(ctx.layout, ph) : null, mas = ph ? findPh(ctx.master, ph, true) : null;
  const xf = readXfrm(kid(spPr, 'xfrm'), T) || (lay && readXfrm(kid(kid(lay, 'spPr'), 'xfrm'), T)) || (mas && readXfrm(kid(kid(mas, 'spPr'), 'xfrm'), T));
  if (!xf) return null;
  const geomEl = kid(spPr, 'prstGeom'), custom = kid(spPr, 'custGeom');
  let geom = geomEl ? attr(geomEl, 'prst') : 'rect';
  if (custom) { geom = 'rect'; ctx.notes.add('freeform shapes (shown as boxes)'); }
  let fill = readFillOf(spPr, styleEl, ctx);
  if (fill === undefined && lay) fill = readFillOf(kid(lay, 'spPr'), null, ctx);
  if (fill === undefined) fill = null;
  let { line, arrow } = readLineOf(spPr, styleEl, ctx);
  if (line === undefined) line = null;
  const role = ph ? ({ title: 'title', ctrTitle: 'title', subTitle: 'subtitle' }[ph.type] || 'body') : null;
  const fontRef = styleEl && kid(styleEl, 'fontRef');
  const txBody = kid(sp, 'txBody');
  const lists = [lay && kid(kid(lay, 'txBody'), 'lstStyle'), mas && kid(kid(mas, 'txBody'), 'lstStyle')];
  const tx = ctx.txStyles;
  if (ph) lists.push(role === 'title' ? tx.title : tx.body); else lists.push(tx.other, ctx.defaultText);
  const info = { lists, role, fontClr: fontRef ? readClr(fontRef, ctx) : null, defSz: 18, slideNo: ctx.slideNo };
  const bodyPrs = [kid(txBody, 'bodyPr'), lay && kid(kid(lay, 'txBody'), 'bodyPr'), mas && kid(kid(mas, 'txBody'), 'bodyPr')].filter(Boolean);
  const el = { id: newId(), ...xf };
  const paras = txBody ? readParas(txBody, ctx, info) : [];
  const hasText = paras.some(p => p.runs.some(r => r.t.trim()));
  if (geom === 'line' || geom === 'straightConnector1') return { ...el, type: 'line', line: line || { c: '000000', w: 1 }, ...(arrow ? { arrow } : {}) };
  const isText = (geom === 'rect' && !fill && !line) || (ph && !fill && !line);
  el.type = isText ? 'text' : 'shape';
  if (!isText) el.shape = SHAPE_PATHS[geom] ? geom : 'rect';
  if (!isText && !SHAPE_PATHS[geom]) ctx.notes.add('some shape outlines (shown as boxes)');
  if (fill) el.fill = fill;
  if (line) el.line = line;
  if (role) el.role = role;
  if (txBody && (hasText || ph || isText)) el.text = { paras: paras.length ? paras : [{ runs: [] }], ...readBodyPr(bodyPrs) };
  if (isText && !hasText && !ph) return null;
  return el;
}
function readLine(cx, ctx, T) {
  const spPr = kid(cx, 'spPr'), xf = readXfrm(kid(spPr, 'xfrm'), T);
  if (!xf) return null;
  const { line, arrow } = readLineOf(spPr, kid(cx, 'style'), ctx);
  return { id: newId(), type: 'line', ...xf, line: line || { c: '000000', w: 1 }, ...(arrow ? { arrow } : {}) };
}
function readPic(pic, ctx, T) {
  const spPr = kid(pic, 'spPr');
  const ph = phTypeOf(pic), lay = ph ? findPh(ctx.layout, ph) : null;
  const xf = readXfrm(kid(spPr, 'xfrm'), T) || (lay && readXfrm(kid(kid(lay, 'spPr'), 'xfrm'), T));
  if (!xf) return null;
  if (desc(pic, 'videoFile').length || desc(pic, 'audioFile').length) ctx.notes.add('video and sound (only the still picture is kept)');
  const blip = desc(kid(pic, 'blipFill'), 'blip')[0], rel = blip && ctx.rels.get(attr(blip, 'embed'));
  if (!rel || rel.external) { ctx.notes.add('linked pictures'); return null; }
  const img = ctx.getMedia(rel.target);
  if (!img) return null;
  const el = { id: newId(), type: 'image', ...xf, img };
  const sr = kid(kid(pic, 'blipFill'), 'srcRect');
  if (sr && ['l', 't', 'r', 'b'].some(k => attr(sr, k))) el.crop = { l: +(attr(sr, 'l') || 0) / 1e5, t: +(attr(sr, 't') || 0) / 1e5, r: +(attr(sr, 'r') || 0) / 1e5, b: +(attr(sr, 'b') || 0) / 1e5 };
  const { line } = readLineOf(spPr, kid(pic, 'style'), ctx);
  if (line) el.line = line;
  const d = attr(kid(kid(pic, 'nvPicPr'), 'cNvPr'), 'descr'); if (d) el.alt = d;
  return el;
}
function readFrame(gf, ctx, T) {
  const xf = readXfrm(kid(gf, 'xfrm'), T);
  const gd = desc(gf, 'graphicData')[0], uri = attr(gd, 'uri') || '';
  if (!xf) return null;
  if (/\/table$/.test(uri)) {
    const tbl = desc(gd, 'tbl')[0], tblPr = kid(tbl, 'tblPr');
    // Plain table styles ("No Style") draw nothing; the others are drawn like PowerPoint's default accent style.
    const styleId = (desc(tblPr, 'tableStyleId')[0] || {}).textContent || '', plain = /2D5ABB26|5940675A/i.test(styleId);
    const firstRow = attr(tblPr, 'firstRow') === '1' && !plain, band = attr(tblPr, 'bandRow') === '1', styled = !plain && (!!styleId || firstRow);
    const acc = ctx.theme.colors.accent1;
    const cols = kids(kid(tbl, 'tblGrid'), 'gridCol').map(g => toPt(attr(g, 'w')));
    const info = { lists: [ctx.defaultText], role: null, defSz: 18 };
    const rows = kids(tbl, 'tr').map((tr, ri) => ({ h: toPt(attr(tr, 'h')), cells: kids(tr, 'tc').map(tc => {
      const tcPr = kid(tc, 'tcPr');
      let fill = tcPr ? readFillOf(tcPr, null, ctx) : undefined;
      if (fill === undefined && styled) fill = firstRow && ri === 0 ? acc : band && (ri % 2 === (firstRow ? 1 : 0)) ? tintHex(acc, 0.4) : tintHex(acc, 0.2);
      const cellInfo = { ...info, fontClr: fill && isDarkHex(fill) ? 'FFFFFF' : null };
      const paras = kid(tc, 'txBody') ? readParas(kid(tc, 'txBody'), ctx, cellInfo) : [{ runs: [] }];
      if (firstRow && ri === 0 && styled) for (const p of paras) for (const r of p.runs) if (r.b == null) r.b = true;
      const c = { paras };
      if (fill) c.fill = fill;
      if (+attr(tc, 'gridSpan') > 1) c.cs = +attr(tc, 'gridSpan');
      if (+attr(tc, 'rowSpan') > 1) c.rs = +attr(tc, 'rowSpan');
      if (attr(tc, 'hMerge') === '1') c.hm = true;
      if (attr(tc, 'vMerge') === '1') c.vm = true;
      const an = attr(tcPr, 'anchor'); if (an === 'ctr' || an === 'b') c.anchor = an;
      return c;
    }) }));
    const ln1 = desc(tbl, 'lnL')[0];
    const border = ln1 ? (kid(ln1, 'noFill') ? 'none' : readClr(kid(ln1, 'solidFill'), ctx) || 'BFBFBF') : styled ? 'FFFFFF' : 'none';
    return { id: newId(), type: 'table', ...xf, rot: 0, table: { cols, rows, border } };
  }
  if (/\/chart$/.test(uri)) ctx.notes.add('charts');
  else if (/\/diagram$/.test(uri)) ctx.notes.add('SmartArt');
  else ctx.notes.add('embedded objects');
  return null;
}
function readBg(part, ctx) {
  if (!part) return null;
  const bg = desc(part.xml.documentElement, 'bg')[0];
  if (!bg) return null;
  const pr = kid(bg, 'bgPr');
  if (pr) {
    const blip = desc(pr, 'blip')[0];
    if (blip) { const rel = part.rels.get(attr(blip, 'embed')); const img = rel && !rel.external ? ctx.getMedia(rel.target) : null; if (img) return { img }; }
    const fill = readFillOf(pr, null, ctx);
    return fill ? { color: fill } : null;
  }
  const ref = kid(bg, 'bgRef');
  if (ref) { const c = readClr(ref, ctx); return c ? { color: c } : null; }
  return null;
}
async function importPptx(blob) {
  const files = await unzip(blob);
  const main = [...readRels(files, '').values()].find(r => r.type === 'officeDocument');
  const presPath = main ? main.target : 'ppt/presentation.xml';
  const pres = zipXml(files, presPath);
  if (!pres || pres.documentElement.localName !== 'presentation') throw new Error('This is not a PowerPoint presentation.');
  const presRels = readRels(files, presPath);
  const sz = desc(pres.documentElement, 'sldSz')[0];
  const W = sz ? toPt(attr(sz, 'cx')) : 960, H = sz ? toPt(attr(sz, 'cy')) : 540;
  const notes = new Set(), media = new Map(), mediaByPart = new Map();
  const getMedia = path => {
    if (mediaByPart.has(path)) return mediaByPart.get(path);
    const bytes = files.get(path);
    if (!bytes) return null;
    const mime = mimeOf(path), id = 'm' + newId();
    if (!/^image\/(png|jpeg|gif|bmp|svg\+xml|webp)$/.test(mime)) notes.add('pictures in formats a browser cannot show (EMF, WMF or TIFF)');
    media.set(id, { data: bytesToDataUrl(bytes, mime), mime });
    mediaByPart.set(path, id);
    return id;
  };
  const partCache = new Map();
  const loadPart = path => { if (!partCache.has(path)) { const xml = zipXml(files, path); partCache.set(path, xml ? { path, xml, rels: readRels(files, path) } : null); } return partCache.get(path); };
  const relOf = (part, type) => part && [...part.rels.values()].find(r => r.type === type);
  const defaultText = kid(pres.documentElement, 'defaultTextStyle');
  let deckTheme = null;
  const slides = [];
  const sldIds = kids(kid(pres.documentElement, 'sldIdLst'), 'sldId');
  for (let i = 0; i < sldIds.length; i++) {
    const rel = presRels.get(sldIds[i].getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id'));
    const slide = rel && loadPart(rel.target);
    if (!slide) continue;
    const lr = relOf(slide, 'slideLayout'), layout = lr ? loadPart(lr.target) : null;
    const mr = relOf(layout, 'slideMaster'), master = mr ? loadPart(mr.target) : null;
    const tr = relOf(master, 'theme'), theme = readTheme(tr ? zipXml(files, tr.target) : null);
    const cm = master && kid(master.xml.documentElement, 'clrMap');
    const clrMap = {}; if (cm) for (const a of cm.attributes) clrMap[a.localName] = a.value;
    const txs = master && kid(master.xml.documentElement, 'txStyles');
    const ctx = { theme, colors: theme.colors, clrMap, notes, getMedia, layout, master, slideNo: i + 1, defaultText,
      txStyles: { title: kid(txs, 'titleStyle'), body: kid(txs, 'bodyStyle'), other: kid(txs, 'otherStyle') } };
    if (!deckTheme) deckTheme = { name: 'From file', bg: theme.colors[clrMap.bg1 || 'lt1'] || 'FFFFFF', fg: theme.colors[clrMap.tx1 || 'dk1'] || '000000', muted: theme.colors[clrMap.tx2 || 'dk2'] || '595959', accent: theme.colors.accent1, head: theme.major, body: theme.minor, key: 'file' };
    const els = [];
    const showMaster = attr(slide.xml.documentElement, 'showMasterSp') !== '0';
    const showMasterOnLayout = layout ? attr(layout.xml.documentElement, 'showMasterSp') !== '0' : true;
    if (showMaster && showMasterOnLayout && master) readTree(desc(master.xml.documentElement, 'spTree')[0], { ...ctx, rels: master.rels }, els, null, true);
    if (showMaster && layout) readTree(desc(layout.xml.documentElement, 'spTree')[0], { ...ctx, rels: layout.rels }, els, null, true);
    readTree(desc(slide.xml.documentElement, 'spTree')[0], { ...ctx, rels: slide.rels }, els, null, false);
    const bg = readBg(slide, ctx) || readBg(layout, ctx) || readBg(master, ctx);
    const s = { id: newId(), els, notes: '' };
    if (bg && bg.img) s.bgImg = bg.img; else if (bg && bg.color) s.bg = bg.color;
    if (attr(slide.xml.documentElement, 'show') === '0') s.hidden = true;
    const nr = relOf(slide, 'notesSlide'), np = nr && loadPart(nr.target);
    if (np) {
      const body = desc(np.xml.documentElement, 'sp').find(sp => { const t = phTypeOf(sp); return t && t.type === 'body'; });
      if (body) s.notes = kids(kid(body, 'txBody'), 'p').map(p => kids(p).map(r => r.localName === 'br' ? '\n' : desc(r, 't').map(t => t.textContent).join('')).join('')).join('\n').replace(/\s+$/, '');
    }
    if (desc(slide.xml.documentElement, 'timing').length) notes.add('animations');
    if (desc(slide.xml.documentElement, 'transition').length) notes.add('slide transitions');
    slides.push(s);
  }
  if (!slides.length) throw new Error('This presentation has no slides that Local Slides can read.');
  const app = zipText(files, 'docProps/app.xml') || '';
  return { deck: { w: W, h: H, theme: deckTheme, slides }, media, notes: [...notes], ownFile: /<Application>Local Slides<\/Application>/.test(app) };
}

/* ====================================================================================
   SHAPE OUTLINES (SVG paths for the preset shapes Local Slides can draw)
   ==================================================================================== */
const SHAPE_PATHS = {
  rect: (w, h) => `M0 0H${w}V${h}H0Z`,
  roundRect: (w, h) => { const r = Math.min(w, h) * 0.16667; return `M${r} 0H${w - r}Q${w} 0 ${w} ${r}V${h - r}Q${w} ${h} ${w - r} ${h}H${r}Q0 ${h} 0 ${h - r}V${r}Q0 0 ${r} 0Z`; },
  ellipse: (w, h) => `M0 ${h / 2}A${w / 2} ${h / 2} 0 1 0 ${w} ${h / 2}A${w / 2} ${h / 2} 0 1 0 0 ${h / 2}Z`,
  triangle: (w, h) => `M${w / 2} 0L${w} ${h}H0Z`,
  rtTriangle: (w, h) => `M0 0L${w} ${h}H0Z`,
  diamond: (w, h) => `M${w / 2} 0L${w} ${h / 2}L${w / 2} ${h}L0 ${h / 2}Z`,
  parallelogram: (w, h) => { const o = Math.min(w, h) * 0.25; return `M${o} 0H${w}L${w - o} ${h}H0Z`; },
  trapezoid: (w, h) => { const o = Math.min(w, h) * 0.25; return `M${o} 0H${w - o}L${w} ${h}H0Z`; },
  pentagon: (w, h) => `M${w / 2} 0L${w} ${h * 0.38}L${w * 0.81} ${h}H${w * 0.19}L0 ${h * 0.38}Z`,
  hexagon: (w, h) => { const o = Math.min(w, h) * 0.25; return `M${o} 0H${w - o}L${w} ${h / 2}L${w - o} ${h}H${o}L0 ${h / 2}Z`; },
  octagon: (w, h) => { const o = Math.min(w, h) * 0.29; return `M${o} 0H${w - o}L${w} ${o}V${h - o}L${w - o} ${h}H${o}L0 ${h - o}V${o}Z`; },
  star5: (w, h) => { const pts = []; for (let i = 0; i < 10; i++) { const a = -Math.PI / 2 + i * Math.PI / 5, r = i % 2 ? 0.19 : 0.5; pts.push(`${w / 2 + Math.cos(a) * w * r} ${h * 0.525 + Math.sin(a) * h * r * 1.05}`); } return 'M' + pts.join('L') + 'Z'; },
  rightArrow: (w, h) => { const hx = w - Math.min(w, h) * 0.5; return `M0 ${h * 0.25}H${hx}V0L${w} ${h / 2}L${hx} ${h}V${h * 0.75}H0Z`; },
  leftArrow: (w, h) => { const hx = Math.min(w, h) * 0.5; return `M${w} ${h * 0.25}H${hx}V0L0 ${h / 2}L${hx} ${h}V${h * 0.75}H${w}Z`; },
  upArrow: (w, h) => { const hy = Math.min(w, h) * 0.5; return `M${w * 0.25} ${h}V${hy}H0L${w / 2} 0L${w} ${hy}H${w * 0.75}V${h}Z`; },
  downArrow: (w, h) => { const hy = h - Math.min(w, h) * 0.5; return `M${w * 0.25} 0V${hy}H0L${w / 2} ${h}L${w} ${hy}H${w * 0.75}V0Z`; },
  chevron: (w, h) => { const o = Math.min(w, h) * 0.5; return `M0 0H${w - o}L${w} ${h / 2}L${w - o} ${h}H0L${o} ${h / 2}Z`; },
  homePlate: (w, h) => { const o = Math.min(w, h) * 0.5; return `M0 0H${w - o}L${w} ${h / 2}L${w - o} ${h}H0Z`; },
  plus: (w, h) => { const a = Math.min(w, h) * 0.25; return `M${a} 0H${w - a}V${a}H${w}V${h - a}H${w - a}V${h}H${a}V${h - a}H0V${a}H${a}Z`; },
  heart: (w, h) => `M${w / 2} ${h * 0.25}C${w / 2} ${-h * 0.1} 0 ${-h * 0.05} 0 ${h * 0.3}C0 ${h * 0.6} ${w * 0.35} ${h * 0.75} ${w / 2} ${h}C${w * 0.65} ${h * 0.75} ${w} ${h * 0.6} ${w} ${h * 0.3}C${w} ${-h * 0.05} ${w / 2} ${-h * 0.1} ${w / 2} ${h * 0.25}Z`,
  wedgeRectCallout: (w, h) => `M0 0H${w}V${h * 0.75}H${w * 0.4}L${w * 0.2} ${h}L${w * 0.25} ${h * 0.75}H0Z`,
  flowChartProcess: (w, h) => `M0 0H${w}V${h}H0Z`,
  flowChartDecision: (w, h) => `M${w / 2} 0L${w} ${h / 2}L${w / 2} ${h}L0 ${h / 2}Z`,
  flowChartTerminator: (w, h) => { const r = Math.min(h / 2, w / 2); return `M${r} 0H${w - r}A${r} ${h / 2} 0 0 1 ${w - r} ${h}H${r}A${r} ${h / 2} 0 0 1 ${r} 0Z`; },
  snip1Rect: (w, h) => { const o = Math.min(w, h) * 0.16667; return `M0 0H${w - o}L${w} ${o}V${h}H0Z`; },
  round2SameRect: (w, h) => { const r = Math.min(w, h) * 0.16667; return `M${r} 0H${w - r}Q${w} 0 ${w} ${r}V${h}H0V${r}Q0 0 ${r} 0Z`; },
  donut: (w, h) => { const t = Math.min(w, h) * 0.25; return `M0 ${h / 2}A${w / 2} ${h / 2} 0 1 0 ${w} ${h / 2}A${w / 2} ${h / 2} 0 1 0 0 ${h / 2}ZM${t} ${h / 2}A${w / 2 - t} ${h / 2 - t} 0 1 1 ${w - t} ${h / 2}A${w / 2 - t} ${h / 2 - t} 0 1 1 ${t} ${h / 2}Z`; },
};
SHAPE_PATHS.flowChartAlternateProcess = SHAPE_PATHS.roundRect;
