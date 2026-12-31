// Samples 01-08: plain, styles, lists, tables, text boxes, tabs, images, headers/footers.
import { P, R, pPr, tbl, tr, tc, sectPr, inlineImage, anchorImage, footnoteRef, esc, REL, CT, XML_HEAD, NS, style, stdStylesXml, hdrFtrXml, fld, bookmark } from './lib/ooxml.mjs';
import { buildDoc, EDIT } from './lib/doc.mjs';
import { samplePng } from './lib/binary.mjs';

const H = (n, text) => P(R(text), { pStyle: `Heading${n}` });
const T = (text, o = {}) => P(R(text), o);
const filler = (n, label) => Array.from({ length: n }, (_, i) => T(`${label} filler paragraph ${i + 1}. Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore.`));

// ---------- 01 plain ----------
export function s01() {
  const name = '01-plain';
  const body = [
    EDIT(name),
    T('Plain paragraph in the default theme body font.'),
    P(R('Bold ', { b: true }) + R('italic ', { i: true }) + R('underline ', { u: 'single' })
      + R('double ', { u: 'double' }) + R('wave ', { u: 'wave' }) + R('strike ', { strike: true })
      + R('colour ', { color: 'C00000' }) + R('highlight ', { highlight: 'yellow' })
      + R('superscript', { vertAlign: 'superscript' }) + R(' and ') + R('subscript', { vertAlign: 'subscript' })),
    P(R('Marked bold run MK_PLAIN_1', { b: true, i: true, color: '1F3864' })),
    P(R('Times New Roman 12 ', { font: 'Times New Roman', sz: 12 }) + R('Courier New 10 ', { font: 'Courier New', sz: 10 })
      + R('Arial 16 ', { font: 'Arial', sz: 16 }) + R('small 8', { sz: 8 }) + R(' big 20', { sz: 20 })),
    P(R('All caps ', { caps: true }) + R('small caps ', { smallCaps: true }) + R('expanded ', { spacing: 20 })
      + R('condensed ', { spacing: -10 }) + R('no proof', { noProof: true })),
    P(R('Combined: ', { b: true }) + R('bold red underlined serif 14', { b: true, color: 'FF0000', u: 'single', font: 'Georgia', sz: 14, highlight: 'cyan' })),
    P(R('Left aligned paragraph with a first-line indent of half an inch and some extra text to wrap over the line.'), { jc: 'left', ind: { firstLine: 720 } }),
    P(R('Centered paragraph.'), { jc: 'center' }),
    P(R('Right aligned paragraph.'), { jc: 'right' }),
    P(R('Justified paragraph with a hanging indent, spacing before and after, and line spacing set to 1.5 lines so that the text wraps across several lines for the justification check.'), { jc: 'both', ind: { left: 720, hanging: 360 }, spacing: { before: 240, after: 240, line: 360 } }),
    P(R('Paragraph with a shaded background and a border.'), { shd: 'F2F2F2', pBdr: '<w:top w:val="single" w:sz="8" w:space="4" w:color="2E74B5"/><w:bottom w:val="single" w:sz="8" w:space="4" w:color="2E74B5"/>' }),
  ];
  return buildDoc({ name, title: 'Plain formatting sample', body: body.join(''), markers: ['MK_PLAIN_1'] });
}

// ---------- 02 styles + theme ----------
export function s02() {
  const name = '02-styles';
  const extra = [
    style({ type: 'paragraph', id: 'CalloutBox', name: 'Callout Box', basedOn: 'Normal', next: 'Normal', ui: 20, q: true,
      pPr: '<w:pBdr><w:left w:val="single" w:sz="24" w:space="8" w:color="2E74B5" w:themeColor="accent1"/></w:pBdr><w:shd w:val="clear" w:color="auto" w:fill="DEEAF6" w:themeFill="accent1" w:themeFillTint="33"/><w:spacing w:before="120" w:after="120"/><w:ind w:left="284" w:right="284"/>',
      rPr: '<w:i/><w:iCs/><w:color w:val="1F3864" w:themeColor="text2"/>' }),
    style({ type: 'character', id: 'EmphasisCode', name: 'Emphasis Code', basedOn: 'DefaultParagraphFont', ui: 21, q: true,
      rPr: '<w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:cs="Consolas"/><w:b/><w:bCs/><w:color w:val="C55A11" w:themeColor="accent2"/>' }),
    style({ type: 'table', id: 'GridAccent', name: 'Grid Accent Test', basedOn: 'TableNormal', ui: 59,
      tblPr: '<w:tblBorders><w:top w:val="single" w:sz="8" w:space="0" w:color="2E74B5" w:themeColor="accent1"/><w:left w:val="single" w:sz="4" w:space="0" w:color="2E74B5" w:themeColor="accent1"/><w:bottom w:val="single" w:sz="8" w:space="0" w:color="2E74B5" w:themeColor="accent1"/><w:right w:val="single" w:sz="4" w:space="0" w:color="2E74B5" w:themeColor="accent1"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="9DC3E6"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="9DC3E6"/></w:tblBorders>',
      tblStylePr: '<w:tblStylePr w:type="firstRow"><w:rPr><w:b/><w:bCs/><w:color w:val="FFFFFF"/></w:rPr><w:tblPr/><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="2E74B5" w:themeFill="accent1"/></w:tcPr></w:tblStylePr>'
        + '<w:tblStylePr w:type="band1Horz"><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="DEEAF6"/></w:tcPr></w:tblStylePr>' }),
  ].join('');
  const body = [
    EDIT(name),
    P(R('Document Title From Style'), { pStyle: 'Title' }),
    H(1, 'Heading 1 uses the major theme font'),
    T('Body text uses the minor theme font, Verdana in this fixture theme.'),
    H(2, 'Heading 2 with theme colour'),
    H(3, 'Heading 3 bold dark blue'),
    H(4, 'Heading 4 italic grey'),
    P(R('Callout paragraph MK_STYLE_1 with shading, border and indent from the custom paragraph style.'), { pStyle: 'CalloutBox' }),
    P(R('Inline run with a character style: ') + R('MK_STYLE_CHAR_1 config.yaml', { rStyle: 'EmphasisCode' }) + R(' inside a sentence.')),
    P(R('Theme colour run ') + R('accent colour text', { themeColor: { val: '2E74B5', theme: 'accent1', shade: 'BF' } })),
    tbl([
      tr([tc(P(R('MK_STYLE_TABLE_1 Item')), { w: 4680 }), tc(P(R('Value')), { w: 4680 })], { header: true }),
      tr([tc(P(R('Row one')), { w: 4680 }), tc(P(R('1')), { w: 4680 })]),
      tr([tc(P(R('Row two')), { w: 4680 }), tc(P(R('2')), { w: 4680 })]),
      tr([tc(P(R('Row three')), { w: 4680 }), tc(P(R('3')), { w: 4680 })]),
    ], { widths: [4680, 4680], style: 'GridAccent', caption: 'Styled table' }),
    P(''),
    T('Trailing paragraph after the table.'),
  ].join('');
  return buildDoc({ name, title: 'Styles and theme sample', body, extraStyles: extra,
    markers: ['MK_STYLE_1', 'MK_STYLE_CHAR_1', 'MK_STYLE_TABLE_1'] });
}

// ---------- 03 lists ----------
const lvl = (ilvl, fmt, text, left, hang, font) => `<w:lvl w:ilvl="${ilvl}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/>`
  + `<w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${left}" w:hanging="${hang}"/></w:pPr>`
  + (font ? `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:hint="default"/></w:rPr>` : '') + `</w:lvl>`;
function numberingXml() {
  const bullets = `<w:abstractNum w:abstractNumId="0"><w:nsid w:val="1A2B3C01"/><w:multiLevelType w:val="hybridMultilevel"/>`
    + lvl(0, 'bullet', '\uF0B7', 720, 360, 'Symbol') + lvl(1, 'bullet', 'o', 1440, 360, 'Courier New')
    + lvl(2, 'bullet', '\uF0A7', 2160, 360, 'Wingdings') + `</w:abstractNum>`;
  const numbered = `<w:abstractNum w:abstractNumId="1"><w:nsid w:val="1A2B3C02"/><w:multiLevelType w:val="hybridMultilevel"/>`
    + lvl(0, 'decimal', '%1.', 720, 360) + lvl(1, 'lowerLetter', '%2)', 1440, 360) + lvl(2, 'lowerRoman', '%3.', 2160, 180) + `</w:abstractNum>`;
  const outline = `<w:abstractNum w:abstractNumId="2"><w:nsid w:val="1A2B3C03"/><w:multiLevelType w:val="multilevel"/><w:tmpl w:val="1A2B3C99"/>`
    + lvl(0, 'decimal', '%1', 432, 432) + lvl(1, 'decimal', '%1.%2', 720, 720) + lvl(2, 'decimal', '%1.%2.%3', 1080, 1080) + `</w:abstractNum>`;
  const nums = `<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>`
    + `<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>`
    + `<w:num w:numId="3"><w:abstractNumId w:val="1"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>`
    + `<w:num w:numId="4"><w:abstractNumId w:val="2"/></w:num>`;
  return `${XML_HEAD}<w:numbering ${NS}>${bullets}${numbered}${outline}${nums}</w:numbering>`;
}
export function s03() {
  const name = '03-lists';
  const li = (numId, ilvl, text) => P(R(text), { pStyle: 'ListParagraph', numPr: { numId, ilvl } });
  const body = [
    EDIT(name),
    H(1, 'Bulleted list'),
    li(1, 0, 'Bullet level one MK_LIST_1'), li(1, 1, 'Bullet level two'), li(1, 2, 'Bullet level three'), li(1, 0, 'Back to level one'),
    H(1, 'Numbered list'),
    li(2, 0, 'First numbered item'), li(2, 0, 'Second numbered item'), li(2, 1, 'Sub item a'), li(2, 1, 'Sub item b'), li(2, 0, 'Third numbered item'),
    H(1, 'Restarted numbering'),
    li(3, 0, 'MK_LIST_RESTART_1 restarts at one again'), li(3, 0, 'Second item of the restarted list'),
    H(1, 'Three-level multilevel outline'),
    li(4, 0, 'Chapter heading one'), li(4, 1, 'Section one point one'), li(4, 2, 'Subsection one point one point one'),
    li(4, 2, 'Subsection one point one point two'), li(4, 1, 'Section one point two'), li(4, 0, 'Chapter heading two'), li(4, 1, 'Section two point one'),
  ].join('');
  return buildDoc({ name, title: 'Lists sample', body, parts: [{ path: 'word/numbering.xml', data: numberingXml(), ct: CT.numbering, rel: { type: REL.numbering, id: 'rIdNum' } }],
    markers: ['MK_LIST_1', 'MK_LIST_RESTART_1'] });
}

// ---------- 04 tables ----------
export function s04() {
  const name = '04-tables';
  const b = { top: ['single', 8, '1F3864'], bottom: ['single', 8, '1F3864'], left: ['single', 4, '1F3864'], right: ['single', 4, '1F3864'] };
  const mergedTable = tbl([
    tr([tc(P(R('Header A', { b: true })), { w: 2340, shd: 'BDD7EE' }), tc(P(R('Header B', { b: true })), { w: 2340, shd: 'BDD7EE' }),
      tc(P(R('Header C', { b: true })), { w: 2340, shd: 'BDD7EE' }), tc(P(R('Header D', { b: true })), { w: 2340, shd: 'BDD7EE' })], { header: true }),
    tr([tc(P(R('MK_TABLE_MERGE_1 spans two columns', { b: true })), { w: 4680, span: 2, shd: 'FFF2CC' }),
      tc(P(R('C2')), { w: 2340 }), tc(P(R('D2')), { w: 2340 })]),
    tr([tc(P(R('Group X')), { w: 2340, vMerge: 'restart', vAlign: 'center' }), tc(P(R('X1')), { w: 2340 }), tc(P(R('X2')), { w: 2340 }), tc(P(R('X3')), { w: 2340 })]),
    tr([tc(P(''), { w: 2340, vMerge: 'cont' }), tc(P(R('Y1')), { w: 2340 }), tc(P(R('Y2')), { w: 2340 }), tc(P(R('Y3')), { w: 2340 })]),
  ], { widths: [2340, 2340, 2340, 2340], borders: { top: ['single', 8, '1F3864'], bottom: ['single', 8, '1F3864'], left: ['single', 4, '1F3864'], right: ['single', 4, '1F3864'], insideH: ['single', 4, '8EAADB'], insideV: ['single', 4, '8EAADB'] }, caption: 'Merged cells' });

  const borderTable = tbl([
    tr([tc(P(R('Double outer, dashed inside', { b: true })), { w: 4680, shd: 'E2EFDA', borders: { top: ['double', 6, '375623'] } }), tc(P(R('Dotted cell')), { w: 4680, borders: { bottom: ['dotted', 8, 'C00000'] } })]),
    tr([tc(P(R('No borders on this cell')), { w: 4680, borders: { top: ['nil'], left: ['nil'], bottom: ['nil'], right: ['nil'] } }), tc(P(R('Thick green')), { w: 4680, shd: 'C6E0B4', borders: { left: ['single', 24, '70AD47'] } })]),
  ], { widths: [4680, 4680], borders: { top: ['double', 6, '375623'], bottom: ['double', 6, '375623'], left: ['double', 6, '375623'], right: ['double', 6, '375623'], insideH: ['dashed', 4, '375623'], insideV: ['dashed', 4, '375623'] } });

  const nested = tbl([
    tr([tc(P(R('Outer cell with nested table below')), { w: 9360, span: 1 })]),
    tr([tc(
      tbl([
        tr([tc(P(R('Inner A1')), { w: 2000 }), tc(P(R('MK_TABLE_NESTED_1 inner cell')), { w: 3000 })]),
        tr([tc(P(R('Inner B1')), { w: 2000 }), tc(P(R('Inner B2')), { w: 3000 })]),
      ], { widths: [2000, 3000], borders: { top: ['single', 4, 'C55A11'], bottom: ['single', 4, 'C55A11'], left: ['single', 4, 'C55A11'], right: ['single', 4, 'C55A11'], insideH: ['single', 4, 'C55A11'], insideV: ['single', 4, 'C55A11'] } })
      + P(R('Text after the inner table, still in the outer cell.')), { w: 9360 })]),
  ], { widths: [9360], borders: { top: ['single', 12, '000000'], bottom: ['single', 12, '000000'], left: ['single', 12, '000000'], right: ['single', 12, '000000'] } });

  const fixedTable = tbl([
    tr([tc(P(R('Fixed 1000 twips')), { w: 1000 }), tc(P(R('Fixed 3000 twips, long text that wraps inside the cell to show fixed layout behaviour')), { w: 3000 })]),
  ], { widths: [1000, 3000], layoutFixed: true, cellMar: 115, borders: { top: ['single', 4, 'auto'], bottom: ['single', 4, 'auto'], left: ['single', 4, 'auto'], right: ['single', 4, 'auto'], insideH: ['single', 4, 'auto'], insideV: ['single', 4, 'auto'] } });

  const longRows = [tr([tc(P(R('Item', { b: true })), { w: 2000, shd: 'D9D9D9' }), tc(P(R('MK_TABLE_HEADER_1 repeated on each page', { b: true })), { w: 7360, shd: 'D9D9D9' })], { header: true, cantSplit: true })];
  for (let i = 1; i <= 60; i++) {
    longRows.push(tr([tc(P(R(`Row ${i}`)), { w: 2000 }), tc(P(R(`Cell text for row ${i}, long enough to read as a data row in a long table.`)), { w: 7360 })], { cantSplit: true }));
  }
  const longTable = tbl(longRows, { widths: [2000, 7360], borders: { top: ['single', 4, '7F7F7F'], bottom: ['single', 4, '7F7F7F'], left: ['single', 4, '7F7F7F'], right: ['single', 4, '7F7F7F'], insideH: ['single', 4, 'BFBFBF'], insideV: ['single', 4, 'BFBFBF'] } });

  const body = [
    EDIT(name),
    H(1, 'Merged cells (gridSpan and vMerge)'), mergedTable, P(''),
    H(1, 'Borders and shading'), borderTable, P(''),
    H(1, 'Nested table'), nested, P(''),
    H(1, 'Fixed widths'), fixedTable, P(''),
    H(1, 'Long table with repeated header row'), longTable,
    P(''),
  ].join('');
  return buildDoc({ name, title: 'Tables sample', body, markers: ['MK_TABLE_MERGE_1', 'MK_TABLE_NESTED_1', 'MK_TABLE_HEADER_1'] });
}

// ---------- 05 text boxes ----------
const txbxParas = (marker, extra) => P(R(marker, { b: true })) + P(R(extra));
export function s05() {
  const name = '05-textboxes';
  const emu = (inch) => Math.round(inch * 914400);
  const wspTxbx = (marker, extra) => `<w:txbxContent>${txbxParas(marker, extra)}</w:txbxContent>`;

  const box1 = (id, { x, y, w, h, marker, fill, line, wrap, wrapText }) => {
    const xml = `<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>`
      + `<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="${251659264 + id}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">`
      + `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>${emu(x)}</wp:posOffset></wp:positionH>`
      + `<wp:positionV relativeFrom="paragraph"><wp:posOffset>${emu(y)}</wp:posOffset></wp:positionV>`
      + `<wp:extent cx="${emu(w)}" cy="${emu(h)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>`
      + (wrap === 'none' ? '<wp:wrapNone/>' : `<wp:wrapSquare wrapText="${wrapText || 'bothSides'}"/>`)
      + `<wp:docPr id="${id}" name="Text Box ${id}"/><wp:cNvGraphicFramePr/>`
      + `<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp>`
      + `<wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm>`
      + `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${fill}"/></a:solidFill>`
      + `<a:ln w="12700"><a:solidFill><a:srgbClr val="${line}"/></a:solidFill></a:ln></wps:spPr>`
      + `<wps:txbx>${wspTxbx(marker, `Text box ${id} body text, anchored to column ${x} inches.`)}</wps:txbx>`
      + `<wps:bodyPr rot="0" vert="horz" wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="t" anchorCtr="0"><a:noAutofit/></wps:bodyPr>`
      + `</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice>`
      + `<mc:Fallback><w:pict><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>`
      + `<v:shape id="TextBox${id}" o:spid="_x0000_s10${id}" type="#_x0000_t202" style="position:absolute;margin-left:${x * 72}pt;margin-top:${y * 72}pt;width:${w * 72}pt;height:${h * 72}pt;z-index:${id};mso-position-horizontal-relative:column;mso-position-vertical-relative:paragraph" fillcolor="#${fill}" strokecolor="#${line}" o:insetmode="auto">`
      + `<v:textbox>${wspTxbx(marker, `Text box ${id} body text, anchored to column ${x} inches.`)}</v:textbox>`
      + `<w10:wrap type="square"/></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>`;
    return xml;
  };

  const body = [
    EDIT(name),
    P(R('Paragraph that wraps around the first text box. ') + box1(1, { x: 3.7, y: 0.1, w: 2.8, h: 1.4, marker: 'MK_TEXTBOX_1', fill: 'FFF2CC', line: 'BF9000', wrapText: 'bothSides' })
      + R(filler(1, 'Wrapped').map(() => '').join('') + 'Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. Ut enim ad minim veniam, quis nostrud exercitation ullamco laboris nisi ut aliquip ex ea commodo consequat.')),
    T('Second paragraph of body text. Duis aute irure dolor in reprehenderit in voluptate velit esse cillum dolore eu fugiat nulla pariatur.'),
    P(R('Anchor with no wrapping: ') + box1(2, { x: 0.5, y: 0.2, w: 2.2, h: 0.9, marker: 'MK_TEXTBOX_2', fill: 'DEEAF6', line: '2E74B5', wrap: 'none' })),
    T('Final paragraph. Excepteur sint occaecat cupidatat non proident, sunt in culpa qui officia deserunt mollit anim id est laborum.'),
  ].join('');
  const vml = '';
  return buildDoc({ name, title: 'Text boxes sample', body, markers: ['MK_TEXTBOX_1', 'MK_TEXTBOX_2'] });
}

// ---------- 06 tabs ----------
export function s06() {
  const name = '06-tabs';
  const tabs = [
    { val: 'left', pos: 2880 }, { val: 'center', pos: 4680, leader: 'dot' },
    { val: 'right', pos: 8640, leader: 'underscore' }, { val: 'decimal', pos: 6480, leader: 'dot' },
  ];
  const body = [
    EDIT(name),
    T('Tab stops: left, centre, right and decimal, with leaders.'),
    P(R('Left\tat 2 inches'), { tabs: [{ val: 'left', pos: 2880 }] }),
    P(R('Centre\tcentred at 3.25in\tright at 6in'), { tabs: [{ val: 'center', pos: 4680 }, { val: 'right', pos: 8640 }] }),
    P(R('Dot leader to centre\tMK_TABS_1'), { tabs: [{ val: 'center', pos: 4680, leader: 'dot' }] }),
    P(R('Underscore leader to right\tEnd'), { tabs: [{ val: 'right', pos: 8640, leader: 'underscore' }] }),
    P(R('Amount\t12.50\t1,234.00'), { tabs: [{ val: 'left', pos: 2160 }, { val: 'decimal', pos: 4320 }, { val: 'decimal', pos: 6480 }] }),
    P(R('Decimal with leader\t3.14159\tsecond\t99.9'), { tabs: [{ val: 'decimal', pos: 4680, leader: 'dot' }, { val: 'decimal', pos: 7200, leader: 'hyphen' }] }),
    P(R('Item ') + R('\t') + R('Price\tTotal'), { tabs, ind: { left: 360 } }),
    T('Table of contents style row:'),
    P(R('Introduction\t1'), { tabs: [{ val: 'right', pos: 9350, leader: 'dot' }] }),
    P(R('Methods\t7'), { tabs: [{ val: 'right', pos: 9350, leader: 'dot' }] }),
    T('Paragraph after the tabbed block.'),
  ].join('');
  return buildDoc({ name, title: 'Tab stops sample', body, markers: ['MK_TABS_1'] });
}

// ---------- 07 images ----------
export function s07() {
  const name = '07-images';
  const img1 = samplePng('bars');
  const img2 = samplePng('rings');
  const parts = [
    { path: 'word/media/image1.png', data: img1, ct: CT.png, rel: { type: REL.image, id: 'rIdImg1' } },
    { path: 'word/media/image2.png', data: img2, ct: CT.png, rel: { type: REL.image, id: 'rIdImg2' } },
  ];
  const inlineP = P(inlineImage({ id: 101, rid: 'rIdImg1', cx: 2286000, cy: 1524000, name: 'Inline bars', descr: 'Inline bars picture MK_IMAGE_INLINE_1 alt text' }));
  const floatP = P(anchorImage({ id: 102, rid: 'rIdImg2', cx: 1371600, cy: 914400, name: 'Floating rings', descr: 'Floating rings picture MK_IMAGE_FLOAT_1 alt text', pos: { h: { rel: 'column', off: 3200400 }, v: { rel: 'paragraph', off: 0 } }, wrap: 'square', wrapText: 'bothSides' }));
  const body = [
    EDIT(name),
    H(1, 'Inline picture'),
    inlineP,
    P(R('Figure 1. Inline PNG with alt text MK_IMAGE_INLINE_1', { i: true, sz: 9 })),
    H(1, 'Floating picture with square wrapping'),
    P(R('The picture below floats to the right and text wraps around it. ') + floatP.replace('<w:p>', '').replace('</w:p>', '').replace(/^<w:pPr>.*?<\/w:pPr>/, '')
      + R('Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. Ut enim ad minim veniam, quis nostrud exercitation ullamco laboris nisi ut aliquip ex ea commodo consequat. Duis aute irure dolor in reprehenderit in voluptate velit esse cillum dolore eu fugiat nulla pariatur. Excepteur sint occaecat cupidatat non proident, sunt in culpa qui officia deserunt mollit anim id est laborum.')),
    P(R('Figure 2. Floating PNG with wrap, visible caption MK_IMAGE_FLOAT_1', { i: true, sz: 9 })),
    T('Lorem ipsum dolor sit amet, consectetur adipiscing elit. Sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. Ut enim ad minim veniam, quis nostrud exercitation.'),
    T('Second paragraph after the floating picture. Curabitur pretium tincidunt lacus, nulla gravida orci a odio nullam varius.'),
  ].join('');
  return buildDoc({ name, title: 'Images sample', body, parts, markers: ['MK_IMAGE_INLINE_1', 'MK_IMAGE_FLOAT_1'] });
}

// ---------- 08 headers and footers ----------
export function s08() {
  const name = '08-headers-footers';
  const pageFld = fld('PAGE', '1');
  const numFld = fld('NUMPAGES', '5');
  const parts = [
    { path: 'word/header1.xml', data: hdrFtrXml('hdr', P(R('Default header MK_HEADER_1 running head'), { pStyle: 'Header' })), ct: CT.header, rel: { type: REL.header, id: 'rIdH1' } },
    { path: 'word/header2.xml', data: hdrFtrXml('hdr', P(R('First page header MK_HEADER_FIRST_1'), { pStyle: 'Header' })), ct: CT.header, rel: { type: REL.header, id: 'rIdH2' } },
    { path: 'word/header3.xml', data: hdrFtrXml('hdr', P(R('Even page header MK_HEADER_EVEN_1'), { pStyle: 'Header' })), ct: CT.header, rel: { type: REL.header, id: 'rIdH3' } },
    { path: 'word/footer1.xml', data: hdrFtrXml('ftr', P(R('MK_FOOTER_1 Page ', {}) + pageFld + R(' of ') + numFld, { pStyle: 'Footer' })), ct: CT.footer, rel: { type: REL.footer, id: 'rIdF1' } },
    { path: 'word/footer2.xml', data: hdrFtrXml('ftr', P(R('MK_FOOTER_FIRST_1 first page footer'), { pStyle: 'Footer' })), ct: CT.footer, rel: { type: REL.footer, id: 'rIdF2' } },
    { path: 'word/footer3.xml', data: hdrFtrXml('ftr', P(R('MK_FOOTER_EVEN_1 even ') + fld('PAGE', '2') + R(' footer'), { pStyle: 'Footer' })), ct: CT.footer, rel: { type: REL.footer, id: 'rIdF3' } },
  ];
  const sect = sectPr({ headers: { default: 'rIdH1', first: 'rIdH2', even: 'rIdH3' }, footers: { default: 'rIdF1', first: 'rIdF2', even: 'rIdF3' }, titlePg: true });
  const paras = [EDIT(name)];
  for (let i = 1; i <= 140; i++) paras.push(T(`Body paragraph ${i}. Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua.`));
  return buildDoc({ name, title: 'Headers and footers sample', body: paras.join(''), sect, parts, settingsOpts: { evenAndOdd: true },
    markers: ['MK_HEADER_1', 'MK_HEADER_FIRST_1', 'MK_HEADER_EVEN_1', 'MK_FOOTER_1', 'MK_FOOTER_FIRST_1', 'MK_FOOTER_EVEN_1'] });
}
