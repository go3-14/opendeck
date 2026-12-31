// Shared OOXML helpers: escaping, run/paragraph/table markup in schema order,
// standard package parts, and the zip assembler. Output is deterministic.

import { zipSync, strToU8 } from 'fflate'

export const MTIME = new Date('2026-01-15T09:00:00Z');
const CREATED = '2026-01-15T09:00:00Z';

export const NS = [
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"',
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"',
  'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"',
  'xmlns:w16cid="http://schemas.microsoft.com/office/word/2016/wordml/cid"',
  'xmlns:w10="urn:schemas-microsoft-com:office:word"',
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
  'xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"',
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
  'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"',
  'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"',
  'xmlns:v="urn:schemas-microsoft-com:vml"',
  'xmlns:o="urn:schemas-microsoft-com:office:office"',
  'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"',
  'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"',
  'mc:Ignorable="w14 w15 w16cid wp14"',
].join(' ');

export const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

export const REL = {
  officeDocument: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument',
  styles: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles',
  settings: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings',
  numbering: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering',
  footnotes: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes',
  endnotes: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes',
  header: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header',
  footer: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer',
  hyperlink: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
  image: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
  theme: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme',
  fontTable: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable',
  webSettings: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/webSettings',
  comments: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments',
  commentsExtended: 'http://schemas.microsoft.com/office/2011/relationships/commentsExtended',
  commentsIds: 'http://schemas.microsoft.com/office/2016/09/relationships/commentsIds',
  people: 'http://schemas.microsoft.com/office/2011/relationships/people',
  vbaProject: 'http://schemas.microsoft.com/office/2006/relationships/vbaProject',
  chart: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart',
  package: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/package',
  oleObject: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject',
  customXml: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml',
  customXmlProps: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps',
  diagramData: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData',
  diagramLayout: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramLayout',
  diagramQuickStyle: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramQuickStyle',
  diagramColors: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramColors',
  font: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/font',
  aFChunk: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/aFChunk',
  glossary: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/glossaryDocument',
  customProps: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties',
  coreProps: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
  extProps: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties',
};

const W = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';
export const CT = {
  document: W + 'document.main+xml',
  macroDocument: 'application/vnd.ms-word.document.macroEnabled.main+xml',
  template: W + 'template.main+xml',
  macroTemplate: 'application/vnd.ms-word.template.macroEnabledTemplate.main+xml',
  styles: W + 'styles+xml',
  settings: W + 'settings+xml',
  numbering: W + 'numbering+xml',
  footnotes: W + 'footnotes+xml',
  endnotes: W + 'endnotes+xml',
  header: W + 'header+xml',
  footer: W + 'footer+xml',
  comments: W + 'comments+xml',
  commentsExtended: W + 'commentsExtended+xml',
  commentsIds: W + 'commentsIds+xml',
  people: W + 'people+xml',
  fontTable: W + 'fontTable+xml',
  webSettings: W + 'webSettings+xml',
  glossary: W + 'document.glossary+xml',
  theme: 'application/vnd.openxmlformats-officedocument.theme+xml',
  vba: 'application/vnd.ms-office.vbaProject',
  chart: 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  png: 'image/png',
  oleBin: 'application/vnd.openxmlformats-officedocument.oleObject',
  odttf: 'application/vnd.openxmlformats-officedocument.obfuscatedFont',
  html: 'text/html',
  xml: 'application/xml',
  customXmlProps: 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml',
  customProps: 'application/vnd.openxmlformats-officedocument.custom-properties+xml',
  coreProps: 'application/vnd.openxmlformats-package.core-properties+xml',
  extProps: 'application/vnd.openxmlformats-officedocument.extended-properties+xml',
  diagramData: 'application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml',
  diagramLayout: 'application/vnd.openxmlformats-officedocument.drawingml.diagramLayout+xml',
  diagramStyle: 'application/vnd.openxmlformats-officedocument.drawingml.diagramStyle+xml',
  diagramColors: 'application/vnd.openxmlformats-officedocument.drawingml.diagramColors+xml',
};

export const esc = (s) => String(s)
  .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

// ---- run properties (CT_RPr order) ----
export function rPr(o = {}) {
  let x = '';
  if (o.rStyle) x += `<w:rStyle w:val="${o.rStyle}"/>`;
  if (o.font) x += `<w:rFonts w:ascii="${o.font}" w:hAnsi="${o.font}" w:eastAsia="${o.font}" w:cs="${o.font}"/>`;
  if (o.fontTheme) x += `<w:rFonts w:asciiTheme="${o.fontTheme}" w:hAnsiTheme="${o.fontTheme}"/>`;
  if (o.rFontsRaw) x += o.rFontsRaw;
  if (o.b) x += '<w:b/><w:bCs/>';
  if (o.i) x += '<w:i/><w:iCs/>';
  if (o.caps) x += '<w:caps/>';
  if (o.smallCaps) x += '<w:smallCaps/>';
  if (o.strike) x += '<w:strike/>';
  if (o.noProof) x += '<w:noProof/>';
  if (o.vanish) x += '<w:vanish/>';
  if (o.color) x += `<w:color w:val="${o.color}"/>`;
  if (o.themeColor) x += `<w:color w:val="${o.themeColor.val}" w:themeColor="${o.themeColor.theme}" w:themeShade="${o.themeColor.shade || '80'}"/>`;
  if (o.spacing) x += `<w:spacing w:val="${o.spacing}"/>`;
  if (o.sz) x += `<w:sz w:val="${o.sz * 2}"/><w:szCs w:val="${o.sz * 2}"/>`;
  if (o.highlight) x += `<w:highlight w:val="${o.highlight}"/>`;
  if (o.u) x += `<w:u w:val="${o.u}"/>`;
  if (o.vertAlign) x += `<w:vertAlign w:val="${o.vertAlign}"/>`;
  if (o.rtl) x += '<w:rtl/>';
  if (o.cs) x += '<w:cs/>';
  if (o.lang) x += `<w:lang w:val="${o.lang.val || o.lang}"${o.lang.bidi ? ` w:bidi="${o.lang.bidi}"` : ''}${o.lang.east ? ` w:eastAsia="${o.lang.east}"` : ''}/>`;
  if (o.tail) x += o.tail; // rPrChange / ins-del marks handled by caller
  return x;
}

// ---- paragraph properties (CT_PPr order) ----
export function pPr(o = {}) {
  let x = '';
  if (o.pStyle) x += `<w:pStyle w:val="${o.pStyle}"/>`;
  if (o.keepNext) x += '<w:keepNext/>';
  if (o.keepLines) x += '<w:keepLines/>';
  if (o.pageBreakBefore) x += '<w:pageBreakBefore/>';
  if (o.widowControl === false) x += '<w:widowControl w:val="0"/>';
  if (o.numPr) x += `<w:numPr><w:ilvl w:val="${o.numPr.ilvl || 0}"/><w:numId w:val="${o.numPr.numId}"/></w:numPr>`;
  if (o.pBdr) x += `<w:pBdr>${o.pBdr}</w:pBdr>`;
  if (o.shd) x += `<w:shd w:val="clear" w:color="auto" w:fill="${o.shd}"/>`;
  if (o.tabs) x += `<w:tabs>${o.tabs.map((t) => `<w:tab w:val="${t.val}"${t.leader ? ` w:leader="${t.leader}"` : ''} w:pos="${t.pos}"/>`).join('')}</w:tabs>`;
  if (o.bidi) x += '<w:bidi/>';
  if (o.spacing) x += `<w:spacing${o.spacing.before != null ? ` w:before="${o.spacing.before}"` : ''}${o.spacing.after != null ? ` w:after="${o.spacing.after}"` : ''}${o.spacing.line ? ` w:line="${o.spacing.line}" w:lineRule="auto"` : ''}/>`;
  if (o.ind) x += `<w:ind${Object.entries(o.ind).map(([k, v]) => ` w:${k}="${v}"`).join('')}/>`;
  if (o.contextualSpacing) x += '<w:contextualSpacing/>';
  if (o.jc) x += `<w:jc w:val="${o.jc}"/>`;
  if (o.textDirection) x += `<w:textDirection w:val="${o.textDirection}"/>`;
  if (o.outlineLvl != null) x += `<w:outlineLvl w:val="${o.outlineLvl}"/>`;
  const rp = o.rPrRaw ?? (o.rPr ? rPr(o.rPr) : '');
  if (rp) x += `<w:rPr>${rp}</w:rPr>`;
  if (o.sectPr) x += o.sectPr;
  if (o.pPrChange) x += o.pPrChange;
  return x ? `<w:pPr>${x}</w:pPr>` : '';
}

// ---- paragraphs and runs ----
export function R(text, o = {}) {
  const inner = String(text).split('\t').map((s) => `<w:t xml:space="preserve">${esc(s)}</w:t>`).join('<w:tab/>');
  const rp = rPr(o);
  return `<w:r>${rp ? `<w:rPr>${rp}</w:rPr>` : ''}${inner}</w:r>`;
}
export const P = (content, o = {}) => `<w:p>${pPr(o)}${content}</w:p>`;
export const PT = (text, o = {}, run = {}) => P(R(text, run), o);

// Paragraph with an EDITME lead paragraph is produced by callers.
export function fld(instr, result, o = {}) {
  const rp = rPr(o);
  const wrap = rp ? `<w:rPr>${rp}</w:rPr>` : '';
  return `<w:r>${wrap}<w:fldChar w:fldCharType="begin"/></w:r>`
    + `<w:r>${wrap}<w:instrText xml:space="preserve"> ${esc(instr)} </w:instrText></w:r>`
    + `<w:r>${wrap}<w:fldChar w:fldCharType="separate"/></w:r>`
    + `<w:r>${wrap}<w:t xml:space="preserve">${esc(result)}</w:t></w:r>`
    + `<w:r>${wrap}<w:fldChar w:fldCharType="end"/></w:r>`;
}
export const fldSimple = (instr, result) =>
  `<w:fldSimple w:instr=" ${esc(instr)} "><w:r><w:t xml:space="preserve">${esc(result)}</w:t></w:r></w:fldSimple>`;

export const bookmark = (id, name, inner) =>
  `<w:bookmarkStart w:id="${id}" w:name="${name}"/>${inner}<w:bookmarkEnd w:id="${id}"/>`;

export const footnoteRef = (id) =>
  `<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;

// ---- tables ----
const bdr = (tag, v = 'single', sz = 4, color = 'auto') => (v === 'nil'
  ? `<w:${tag} w:val="nil"/>`
  : `<w:${tag} w:val="${v}" w:sz="${sz}" w:space="0" w:color="${color}"/>`);

export function tcPr(o = {}) {
  let x = '';
  if (o.w) x += `<w:tcW w:w="${o.w}" w:type="dxa"/>`;
  if (o.span) x += `<w:gridSpan w:val="${o.span}"/>`;
  if (o.vMerge === 'restart') x += '<w:vMerge w:val="restart"/>';
  else if (o.vMerge === 'cont') x += '<w:vMerge/>';
  if (o.borders) x += `<w:tcBorders>${['top', 'left', 'bottom', 'right'].filter((k) => o.borders[k]).map((k) => bdr(k, ...o.borders[k])).join('')}</w:tcBorders>`;
  if (o.shd) x += `<w:shd w:val="clear" w:color="auto" w:fill="${o.shd}"/>`;
  if (o.noWrap) x += '<w:noWrap/>';
  if (o.vAlign) x += `<w:vAlign w:val="${o.vAlign}"/>`;
  return x ? `<w:tcPr>${x}</w:tcPr>` : '';
}
export const tc = (paras, o = {}) => `<w:tc>${tcPr(o)}${paras}</w:tc>`;

export function trPr(o = {}) {
  let x = '';
  if (o.cantSplit) x += '<w:cantSplit/>';
  if (o.h) x += `<w:trHeight w:val="${o.h}"/>`;
  if (o.header) x += '<w:tblHeader/>';
  return x ? `<w:trPr>${x}</w:trPr>` : '';
}
export const tr = (cells, o = {}) => `<w:tr>${trPr(o)}${cells.join('')}</w:tr>`;

export function tbl(rows, o = {}) {
  const widths = o.widths;
  const total = widths.reduce((a, b) => a + b, 0);
  let tp = '';
  if (o.style) tp += `<w:tblStyle w:val="${o.style}"/>`;
  tp += `<w:tblW w:w="${total}" w:type="dxa"/>`;
  if (o.jc) tp += `<w:jc w:val="${o.jc}"/>`;
  if (o.indent != null) tp += `<w:tblInd w:w="${o.indent}" w:type="dxa"/>`;
  if (o.borders) {
    const b = o.borders;
    tp += `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((k) => (b[k] ? bdr(k, ...b[k]) : '')).join('')}</w:tblBorders>`;
  }
  if (o.shd) tp += `<w:shd w:val="clear" w:color="auto" w:fill="${o.shd}"/>`;
  if (o.layoutFixed) tp += '<w:tblLayout w:type="fixed"/>';
  if (o.cellMar) tp += `<w:tblCellMar><w:left w:w="${o.cellMar}" w:type="dxa"/><w:right w:w="${o.cellMar}" w:type="dxa"/></w:tblCellMar>`;
  tp += '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>';
  if (o.caption) tp += `<w:tblCaption w:val="${esc(o.caption)}"/>`;
  if (o.desc) tp += `<w:tblDescription w:val="${esc(o.desc)}"/>`;
  const grid = `<w:tblGrid>${widths.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`;
  return `<w:tbl><w:tblPr>${tp}</w:tblPr>${grid}${rows.join('')}</w:tbl>`;
}

// ---- section properties (CT_SectPr order) ----
export function sectPr(o = {}) {
  let x = '';
  for (const [kind, refs] of [['header', o.headers || {}], ['footer', o.footers || {}]]) {
    for (const t of ['default', 'first', 'even']) {
      if (refs[t]) x += `<w:${kind}Reference w:type="${t}" r:id="${refs[t]}"/>`;
    }
  }
  if (o.type) x += `<w:type w:val="${o.type}"/>`;
  const pg = o.pgSz || { w: 12240, h: 15840 };
  x += `<w:pgSz w:w="${pg.w}" w:h="${pg.h}"${pg.orient ? ` w:orient="${pg.orient}"` : ''}/>`;
  const m = { top: 1440, right: 1440, bottom: 1440, left: 1440, header: 708, footer: 708, gutter: 0, ...(o.mar || {}) };
  x += `<w:pgMar w:top="${m.top}" w:right="${m.right}" w:bottom="${m.bottom}" w:left="${m.left}" w:header="${m.header}" w:footer="${m.footer}" w:gutter="${m.gutter}"/>`;
  if (o.pgNumType) x += `<w:pgNumType${o.pgNumType.fmt ? ` w:fmt="${o.pgNumType.fmt}"` : ''}${o.pgNumType.start != null ? ` w:start="${o.pgNumType.start}"` : ''}/>`;
  if (o.cols) x += `<w:cols w:num="${o.cols.num}" w:space="${o.cols.space || 720}"${o.cols.sep ? ' w:sep="1"' : ''}/>`;
  if (o.titlePg) x += '<w:titlePg/>';
  x += '<w:docGrid w:linePitch="360"/>';
  return `<w:sectPr>${x}</w:sectPr>`;
}

// ---- drawings ----
export function inlineImage({ id, rid, cx, cy, name, descr }) {
  return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">`
    + `<wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>`
    + `<wp:docPr id="${id}" name="${esc(name)}" descr="${esc(descr)}"/>`
    + `<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>`
    + picGraphic({ id, rid, cx, cy, name, descr })
    + `</wp:inline></w:drawing></w:r>`;
}
function picGraphic({ id, rid, cx, cy, name, descr }) {
  return `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">`
    + `<pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="${esc(name)}" descr="${esc(descr)}"/><pic:cNvPicPr/></pic:nvPicPr>`
    + `<pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>`
    + `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>`
    + `</pic:pic></a:graphicData></a:graphic>`;
}
export function anchorPos(pos = {}) {
  const h = pos.h || { rel: 'column', off: 0 };
  const v = pos.v || { rel: 'paragraph', off: 0 };
  return `<wp:simplePos x="0" y="0"/>`
    + `<wp:positionH relativeFrom="${h.rel}"><wp:posOffset>${h.off}</wp:posOffset></wp:positionH>`
    + `<wp:positionV relativeFrom="${v.rel}"><wp:posOffset>${v.off}</wp:posOffset></wp:positionV>`;
}
export function anchorImage({ id, rid, cx, cy, name, descr, pos, wrap = 'square', wrapText = 'bothSides', z = 251659264 }) {
  const wrapXml = wrap === 'square' ? `<wp:wrapSquare wrapText="${wrapText}"/>` : '<wp:wrapNone/>';
  return `<w:r><w:drawing><wp:anchor distT="114300" distB="114300" distL="114300" distR="114300" simplePos="0" relativeHeight="${z}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">`
    + anchorPos(pos)
    + `<wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>${wrapXml}`
    + `<wp:docPr id="${id}" name="${esc(name)}" descr="${esc(descr)}"/>`
    + `<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>`
    + picGraphic({ id, rid, cx, cy, name, descr })
    + `</wp:anchor></w:drawing></w:r>`;
}

// ---- standard parts ----
export const stdCoreXml = ({ title, subject = '', creator = 'Opendeck editor test fixtures', keywords = '' }) =>
  `${XML_HEAD}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">`
  + `<dc:title>${esc(title)}</dc:title><dc:subject>${esc(subject)}</dc:subject><dc:creator>${esc(creator)}</dc:creator>`
  + `<cp:keywords>${esc(keywords)}</cp:keywords><dc:description></dc:description><cp:lastModifiedBy>${esc(creator)}</cp:lastModifiedBy><cp:revision>1</cp:revision>`
  + `<dcterms:created xsi:type="dcterms:W3CDTF">${CREATED}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${CREATED}</dcterms:modified></cp:coreProperties>`;

export const stdAppXml = (pages = 1, words = 0) =>
  `${XML_HEAD}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">`
  + `<Template>Normal.dotm</Template><TotalTime>0</TotalTime><Pages>${pages}</Pages><Words>${words}</Words><Application>Microsoft Office Word</Application>`
  + `<DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop><Company></Company><LinksUpToDate>false</LinksUpToDate>`
  + `<SharedDoc>false</SharedDoc><HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0000</AppVersion></Properties>`;

export const stdThemeXml = () => {
  const clr = (n, v) => `<a:${n}><a:srgbClr val="${v}"/></a:${n}>`;
  const ln = `<a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>`;
  const fill = `<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>`;
  const eff = `<a:effectStyle><a:effectLst/></a:effectStyle>`;
  return `${XML_HEAD}<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Opendeck Fixture Theme"><a:themeElements>`
    + `<a:clrScheme name="Fixture Colors">`
    + `<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>`
    + clr('dk2', '1F3864') + clr('lt2', 'E7E6E6') + clr('accent1', '2E74B5') + clr('accent2', 'C55A11')
    + clr('accent3', '70AD47') + clr('accent4', 'BF9000') + clr('accent5', '7030A0') + clr('accent6', '00B0F0')
    + clr('hlink', '0563C1') + clr('folHlink', '954F72') + `</a:clrScheme>`
    + `<a:fontScheme name="Fixture Fonts"><a:majorFont><a:latin typeface="Georgia"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>`
    + `<a:minorFont><a:latin typeface="Verdana"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>`
    + `<a:fmtScheme name="Fixture Format"><a:fillStyleLst>${fill}${fill}${fill}</a:fillStyleLst>`
    + `<a:lnStyleLst>${ln}${ln}${ln}</a:lnStyleLst><a:effectStyleLst>${eff}${eff}${eff}</a:effectStyleLst>`
    + `<a:bgFillStyleLst>${fill}${fill}${fill}</a:bgFillStyleLst></a:fmtScheme>`
    + `</a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`;
};

export const stdSettingsXml = (extra = {}) => {
  // CT_Settings order: zoom, trackRevisions, documentProtection, defaultTabStop,
  // characterSpacingControl, footnotePr, endnotePr, compat, mathPr, themeFontLang,
  // clrSchemeMapping, decimalSymbol, listSeparator
  return `${XML_HEAD}<w:settings ${NS}>`
    + `<w:zoom w:percent="100"/>`
    + (extra.trackRevisions ? '<w:trackRevisions/>' : '')
    + (extra.documentProtection || '')
    + `<w:defaultTabStop w:val="720"/>` + (extra.evenAndOdd ? '<w:evenAndOddHeaders/>' : '') + `<w:characterSpacingControl w:val="doNotCompress"/>`
    + (extra.footnotePr || '') + (extra.endnotePr || '')
    + `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>`
    + `<w:compatSetting w:name="overrideTableStyleFontSizeAndJustification" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>`
    + `<w:compatSetting w:name="enableOpenTypeFeatures" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/></w:compat>`
    + (extra.mathPr || '')
    + `<w:themeFontLang w:val="en-US" w:bidi="ar-SA"/>`
    + `<w:clrSchemeMapping w:bg1="light1" w:t1="dark1" w:bg2="light2" w:t2="dark2" w:accent1="accent1" w:accent2="accent2" w:accent3="accent3" w:accent4="accent4" w:accent5="accent5" w:accent6="accent6" w:hyperlink="hyperlink" w:followedHyperlink="followedHyperlink"/>`
    + `<w:decimalSymbol w:val="."/><w:listSeparator w:val=","/></w:settings>`;
};

// style(): CT_Style child order: name, basedOn, next, link, uiPriority, semiHidden,
// unhideWhenUsed, qFormat, pPr, rPr, tblPr, trPr, tcPr, tblStylePr
export function style(o) {
  let x = `<w:name w:val="${o.name}"/>`;
  if (o.basedOn) x += `<w:basedOn w:val="${o.basedOn}"/>`;
  if (o.next) x += `<w:next w:val="${o.next}"/>`;
  if (o.link) x += `<w:link w:val="${o.link}"/>`;
  if (o.ui != null) x += `<w:uiPriority w:val="${o.ui}"/>`;
  if (o.semi) x += '<w:semiHidden/>';
  if (o.unhide) x += '<w:unhideWhenUsed/>';
  if (o.q) x += '<w:qFormat/>';
  if (o.pPr) x += `<w:pPr>${o.pPr}</w:pPr>`;
  if (o.rPr) x += `<w:rPr>${o.rPr}</w:rPr>`;
  if (o.tblPr) x += `<w:tblPr>${o.tblPr}</w:tblPr>`;
  if (o.tblStylePr) x += o.tblStylePr;
  const attrs = `w:type="${o.type}"${o.default ? ' w:default="1"' : ''} w:styleId="${o.id}"`;
  return `<w:style ${attrs}>${x}</w:style>`;
}

export function stdStylesXml(extra = '') {
  const base = [
    style({ type: 'paragraph', id: 'Normal', name: 'Normal', default: true, q: true, pPr: '<w:spacing w:after="160" w:line="259" w:lineRule="auto"/>' }),
    style({ type: 'character', id: 'DefaultParagraphFont', name: 'Default Paragraph Font', default: true, ui: 1, semi: true, unhide: true }),
    style({ type: 'table', id: 'TableNormal', name: 'Normal Table', default: true, ui: 99, semi: true, unhide: true,
      tblPr: '<w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar>' }),
    style({ type: 'numbering', id: 'NoList', name: 'No List', default: true, ui: 99, semi: true, unhide: true }),
    style({ type: 'paragraph', id: 'Heading1', name: 'heading 1', basedOn: 'Normal', next: 'Normal', ui: 9, q: true,
      pPr: '<w:keepNext/><w:keepLines/><w:spacing w:before="360" w:after="120"/><w:outlineLvl w:val="0"/>',
      rPr: '<w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"/><w:color w:val="2E74B5" w:themeColor="accent1" w:themeShade="BF"/><w:sz w:val="32"/><w:szCs w:val="32"/>' }),
    style({ type: 'paragraph', id: 'Heading2', name: 'heading 2', basedOn: 'Normal', next: 'Normal', ui: 9, unhide: true, q: true,
      pPr: '<w:keepNext/><w:keepLines/><w:spacing w:before="240" w:after="80"/><w:outlineLvl w:val="1"/>',
      rPr: '<w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"/><w:color w:val="2E74B5" w:themeColor="accent1" w:themeShade="BF"/><w:sz w:val="26"/><w:szCs w:val="26"/>' }),
    style({ type: 'paragraph', id: 'Heading3', name: 'heading 3', basedOn: 'Normal', next: 'Normal', ui: 9, unhide: true, q: true,
      pPr: '<w:keepNext/><w:keepLines/><w:spacing w:before="200" w:after="40"/><w:outlineLvl w:val="2"/>',
      rPr: '<w:b/><w:bCs/><w:color w:val="1F3864"/><w:sz w:val="24"/><w:szCs w:val="24"/>' }),
    style({ type: 'paragraph', id: 'Heading4', name: 'heading 4', basedOn: 'Normal', next: 'Normal', ui: 9, unhide: true, q: true,
      pPr: '<w:keepNext/><w:keepLines/><w:spacing w:before="160" w:after="40"/><w:outlineLvl w:val="3"/>',
      rPr: '<w:i/><w:iCs/><w:color w:val="404040"/>' }),
    style({ type: 'paragraph', id: 'Title', name: 'Title', basedOn: 'Normal', next: 'Normal', ui: 10, q: true,
      pPr: '<w:spacing w:after="120" w:line="240" w:lineRule="auto"/><w:contextualSpacing/>',
      rPr: '<w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"/><w:spacing w:val="-10"/><w:kern w:val="28"/><w:sz w:val="56"/><w:szCs w:val="56"/>' }),
    style({ type: 'character', id: 'Heading1Char', name: 'Heading 1 Char', ui: 9, rPr: '<w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"/><w:sz w:val="32"/>' }),
    style({ type: 'character', id: 'Hyperlink', name: 'Hyperlink', basedOn: 'DefaultParagraphFont', ui: 99, unhide: true, rPr: '<w:color w:val="0563C1" w:themeColor="hyperlink"/><w:u w:val="single"/>' }),
    style({ type: 'character', id: 'FootnoteReference', name: 'footnote reference', basedOn: 'DefaultParagraphFont', ui: 99, semi: true, unhide: true, rPr: '<w:vertAlign w:val="superscript"/>' }),
    style({ type: 'character', id: 'EndnoteReference', name: 'endnote reference', basedOn: 'DefaultParagraphFont', ui: 99, semi: true, unhide: true, rPr: '<w:vertAlign w:val="superscript"/>' }),
    style({ type: 'paragraph', id: 'FootnoteText', name: 'footnote text', basedOn: 'Normal', ui: 99, semi: true, unhide: true,
      pPr: '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/>', rPr: '<w:sz w:val="18"/><w:szCs w:val="18"/>' }),
    style({ type: 'paragraph', id: 'EndnoteText', name: 'endnote text', basedOn: 'Normal', ui: 99, semi: true, unhide: true,
      pPr: '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/>', rPr: '<w:sz w:val="20"/><w:szCs w:val="20"/>' }),
    style({ type: 'paragraph', id: 'CommentText', name: 'annotation text', basedOn: 'Normal', ui: 99, semi: true, unhide: true,
      pPr: '<w:spacing w:line="240" w:lineRule="auto"/>', rPr: '<w:sz w:val="20"/><w:szCs w:val="20"/>' }),
    style({ type: 'character', id: 'CommentReference', name: 'annotation reference', basedOn: 'DefaultParagraphFont', ui: 99, semi: true, unhide: true, rPr: '<w:sz w:val="16"/><w:szCs w:val="16"/>' }),
    style({ type: 'paragraph', id: 'Header', name: 'header', basedOn: 'Normal', ui: 99, unhide: true,
      pPr: '<w:tabs><w:tab w:val="center" w:pos="4680"/><w:tab w:val="right" w:pos="9360"/></w:tabs><w:spacing w:after="0" w:line="240" w:lineRule="auto"/>' }),
    style({ type: 'paragraph', id: 'Footer', name: 'footer', basedOn: 'Normal', ui: 99, unhide: true,
      pPr: '<w:tabs><w:tab w:val="center" w:pos="4680"/><w:tab w:val="right" w:pos="9360"/></w:tabs><w:spacing w:after="0" w:line="240" w:lineRule="auto"/>' }),
    style({ type: 'paragraph', id: 'TOCHeading', name: 'TOC Heading', basedOn: 'Heading1', next: 'Normal', ui: 39, unhide: true, q: true,
      pPr: '<w:outlineLvl w:val="9"/>' }),
    style({ type: 'paragraph', id: 'TOC1', name: 'toc 1', basedOn: 'Normal', next: 'Normal', ui: 39, unhide: true,
      pPr: '<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9350"/></w:tabs><w:spacing w:after="100"/>' }),
    style({ type: 'paragraph', id: 'TOC2', name: 'toc 2', basedOn: 'Normal', next: 'Normal', ui: 39, unhide: true,
      pPr: '<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9350"/></w:tabs><w:spacing w:after="100"/><w:ind w:left="220"/>' }),
    style({ type: 'paragraph', id: 'Caption', name: 'caption', basedOn: 'Normal', next: 'Normal', ui: 35, unhide: true, q: true,
      pPr: '<w:spacing w:after="200" w:line="240" w:lineRule="auto"/>', rPr: '<w:i/><w:iCs/><w:color w:val="44546A"/><w:sz w:val="18"/><w:szCs w:val="18"/>' }),
    style({ type: 'paragraph', id: 'ListParagraph', name: 'List Paragraph', basedOn: 'Normal', ui: 34, q: true, pPr: '<w:ind w:left="720"/><w:contextualSpacing/>' }),
  ].join('');
  return `${XML_HEAD}<w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia" w:hAnsiTheme="minorHAnsi" w:cstheme="minorBidi"/>`
    + `<w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault>`
    + `<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>`
    + base + extra + `</w:styles>`;
}

export const hdrFtrXml = (kind, bodyParas) =>
  `${XML_HEAD}<w:${kind} ${NS}>${bodyParas}</w:${kind}>`;

export const footnotesXml = (kind, items) => {
  // items: [{id, paras}] ; separators are always -1 and 0
  const sep = (id, type, tag) => `<w:${tag} w:type="${type}" w:id="${id}"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:${type === 'separator' ? 'separator' : 'continuationSeparator'}/></w:r></w:p></w:${tag}>`;
  const tag = kind === 'endnote' ? 'endnote' : 'footnote';
  const root = kind === 'endnote' ? 'endnotes' : 'footnotes';
  const body = sep(-1, 'separator', tag) + sep(0, 'continuationSeparator', tag)
    + items.map((it) => `<w:${tag} w:id="${it.id}">${it.paras}</w:${tag}>`).join('');
  return `${XML_HEAD}<w:${root} ${NS}>${body}</w:${root}>`;
};

// Footnote body paragraph that begins with the reference mark.
export const footnoteParas = (text, kind = 'footnote') => {
  const style = kind === 'endnote' ? 'EndnoteText' : 'FootnoteText';
  const refStyle = kind === 'endnote' ? 'EndnoteReference' : 'FootnoteReference';
  const refTag = kind === 'endnote' ? 'endnoteRef' : 'footnoteRef';
  return `<w:p><w:pPr><w:pStyle w:val="${style}"/></w:pPr><w:r><w:rPr><w:rStyle w:val="${refStyle}"/></w:rPr><w:${refTag}/></w:r>`
    + `<w:r><w:t xml:space="preserve"> ${esc(text)}</w:t></w:r></w:p>`;
};

// ---- package assembly ----
const DEFAULT_EXT = { png: CT.png, xlsx: CT.xlsx, bin: CT.oleBin, odttf: CT.odttf, html: null };

/**
 * parts: [{ path, data, ct, rel?: { type, id, target?, root? }, partRels?: [{id,type,target}] }]
 * docRels: extra document.xml.rels entries [{id,type,target,external?}]
 * Adds [Content_Types].xml first, _rels/.rels, word/_rels/document.xml.rels.
 */
export function assemble({ parts, docRels = [] }) {
  const files = {};
  const overrides = [];
  const defaults = new Map([['rels', 'application/vnd.openxmlformats-package.relationships+xml'], ['xml', CT.xml]]);
  const rootRels = [];
  const wordRels = [];
  for (const p of parts) {
    if (p.ct) {
      const ext = p.path.split('.').pop();
      if (ext in DEFAULT_EXT && DEFAULT_EXT[ext] === p.ct) defaults.set(ext, p.ct);
      else overrides.push(`<Override PartName="/${p.path}" ContentType="${p.ct}"/>`);
    }
    if (p.rel) {
      if (p.rel.root) {
        rootRels.push(relEntry(p.rel.id, p.rel.type, p.rel.target || p.path));
      } else {
        const target = p.rel.target || (p.path.startsWith('word/') ? p.path.slice(5) : p.path);
        wordRels.push(relEntry(p.rel.id, p.rel.type, target));
      }
    }
  }
  for (const r of docRels) wordRels.push(relEntry(r.id, r.type, r.target, r.external));
  // Document content type is always the first override for the main part.
  const contentTypes = `${XML_HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
    + [...defaults].filter(([, v]) => v).map(([e, t]) => `<Default Extension="${e}" ContentType="${t}"/>`).join('')
    + overrides.join('') + `</Types>`;
  files['[Content_Types].xml'] = strToU8(contentTypes);
  files['_rels/.rels'] = strToU8(`${XML_HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rootRels.join('')}</Relationships>`);
  files['word/_rels/document.xml.rels'] = strToU8(`${XML_HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${wordRels.join('')}</Relationships>`);
  for (const p of parts) {
    if (p.partRels) {
      const dir = p.path.slice(0, p.path.lastIndexOf('/'));
      const file = p.path.slice(p.path.lastIndexOf('/') + 1);
      files[`${dir}/_rels/${file}.rels`] = strToU8(`${XML_HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
        + p.partRels.map((r) => relEntry(r.id, r.type, r.target, r.external)).join('') + `</Relationships>`);
    }
  }
  for (const p of parts) {
    files[p.path] = typeof p.data === 'string' ? strToU8(p.data) : p.data;
  }
  return zipSync(files, { mtime: MTIME, level: 6 });
}

function relEntry(id, type, target, external) {
  return `<Relationship Id="${id}" Type="${type}" Target="${esc(target)}"${external ? ' TargetMode="External"' : ''}/>`;
}

// Standard root parts every package gets.
export function corePart(title, keywords = '') {
  return { path: 'docProps/core.xml', data: stdCoreXml({ title, keywords }), ct: CT.coreProps, rel: { root: true, type: REL.coreProps, id: 'rIdCore' } };
}
export function appPart() {
  return { path: 'docProps/app.xml', data: stdAppXml(), ct: CT.extProps, rel: { root: true, type: REL.extProps, id: 'rIdApp' } };
}
export function rootDocPart(mainPath, mainCT, bodyXml) {
  return { path: mainPath, data: `${XML_HEAD}<w:document ${NS}><w:body>${bodyXml}</w:body></w:document>`, ct: mainCT,
    rel: { root: true, type: REL.officeDocument, id: 'rIdDoc', target: mainPath } };
}
export const stylesPart = (xml = stdStylesXml()) => ({ path: 'word/styles.xml', data: xml, ct: CT.styles, rel: { type: REL.styles, id: 'rIdStyles' } });
export const settingsPart = (xml = stdSettingsXml()) => ({ path: 'word/settings.xml', data: xml, ct: CT.settings, rel: { type: REL.settings, id: 'rIdSettings' } });
export const themePart = () => ({ path: 'word/theme/theme1.xml', data: stdThemeXml(), ct: CT.theme, rel: { type: REL.theme, id: 'rIdTheme', target: 'theme/theme1.xml' } });
export const appEntry = corePart; // alias for readability in builders

export function makeMainDoc({ mainCT, body, sectPrXml = sectPr() }) {
  return `${XML_HEAD}<w:document ${NS}><w:body>${body}${sectPrXml}</w:body></w:document>`;
}
