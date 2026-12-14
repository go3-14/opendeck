// tests/make-fixtures.mjs
// Generates a small deck that exercises the renderer's inheritance features.
//
//   node tests/make-fixtures.mjs <output.pptx>
//   node tests/make-fixtures.mjs <output.pptx> --cjk   a one-slide deck with the CJK slide
//
// Slide 1  placeholders inheriting geometry/text styles from layout + master,
//          bullets, wrapping, slide-number field, master/layout decor shapes
// Slide 2  gradient background, group with child scaling, <p:style> fills,
//          rotated shape, dashed + arrowed connectors, rounded rectangle
// Slide 3  cropped image (top-left quadrant is red), table with a merged cell
// Slide 4  dark colour-map override (bg1 → dk1, tx1 → lt1) via bgRef
// Slide 5  four large pictures over a picture background (slow-to-load images)
// Slide 6  animation builds (entrance/exit on click) for the slideshow
// Slide 7  SmartArt fallback drawing, table style, freeform shape, drop shadow
// Slide 8  charts: clustered column, line, pie
// Also: speaker notes on slide 6; slide 2 has a fade, slide 3 a push transition
//
// --cjk writes a separate one-slide deck (same theme and master): Japanese and Chinese
// paragraphs without spaces wrapping inside their boxes, and a Latin word wider than its
// box. It is kept out of the 8-slide deck so the checks that count slides stay valid.
//
// What each slide should look like is listed in tests/README.md.

import fs from 'node:fs';
import crypto from 'node:crypto';
import zlib from 'node:zlib';
import JSZip from 'jszip';

const out = process.argv[2];
if (!out) throw new Error('usage: node tests/make-fixtures.mjs <output.pptx> [--cjk]');
const cjk = process.argv.includes('--cjk');

const IN = 914400;
const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

const rels = (items) =>
  `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items}</Relationships>`;
const rel = (id, type, target) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`;

// ─── PNG (4×4 quadrants: red, green / blue, yellow) ───────────────────────────
function crc32(buf) {
  let c;
  const table = [];
  for (let n = 0; n < 256; n++) {
    c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    table[n] = c >>> 0;
  }
  let crc = 0xffffffff;
  for (const b of buf) crc = table[(crc ^ b) & 0xff] ^ (crc >>> 8);
  return (crc ^ 0xffffffff) >>> 0;
}
function chunk(type, data) {
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length);
  const body = Buffer.concat([Buffer.from(type), data]);
  const crc = Buffer.alloc(4);
  crc.writeUInt32BE(crc32(body));
  return Buffer.concat([len, body, crc]);
}
function quadrantPng() {
  const colors = [[255, 0, 0], [0, 200, 0], [0, 0, 255], [255, 255, 0]];
  const w = 4;
  const rows = [];
  for (let y = 0; y < w; y++) {
    const row = [0];
    for (let x = 0; x < w; x++) row.push(...colors[(y >= 2 ? 2 : 0) + (x >= 2 ? 1 : 0)], 255);
    rows.push(Buffer.from(row));
  }
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(w, 0);
  ihdr.writeUInt32BE(w, 4);
  ihdr.set([8, 6, 0, 0, 0], 8);
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', ihdr),
    chunk('IDAT', zlib.deflateSync(Buffer.concat(rows))),
    chunk('IEND', Buffer.alloc(0)),
  ]);
}

/** Large tinted-noise PNG: slow to read and decode, so progressive painting is easy to observe. */
function noisyPng(w, h, [r, g, b]) {
  // Seeded generator (mulberry32) so the picture is identical on every run: the visual tests compare pixels.
  let seed = (w * 31 + h * 17 + r * 7 + g * 3 + b) >>> 0;
  const rand = () => { seed = (seed + 0x6d2b79f5) >>> 0; let t = seed; t = Math.imul(t ^ (t >>> 15), t | 1); t ^= t + Math.imul(t ^ (t >>> 7), t | 61); return ((t ^ (t >>> 14)) >>> 0) / 4294967296; };
  const noise = Uint8Array.from({ length: w * h * 3 }, () => (rand() * 256) | 0);
  const raw = Buffer.alloc(h * (w * 3 + 1));
  const base = [r, g, b];
  for (let y = 0; y < h; y++) {
    const o = y * (w * 3 + 1);
    raw[o] = 0;
    for (let i = 0; i < w * 3; i++) {
      raw[o + 1 + i] = Math.max(0, Math.min(255, base[i % 3] - 30 + (noise[y * w * 3 + i] % 61)));
    }
  }
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(w, 0);
  ihdr.writeUInt32BE(h, 4);
  ihdr.set([8, 2, 0, 0, 0], 8);
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk("IHDR", ihdr),
    chunk("IDAT", zlib.deflateSync(raw, { level: 1 })),
    chunk("IEND", Buffer.alloc(0)),
  ]);
}

// ─── Building blocks ──────────────────────────────────────────────────────────
const xfrm = (x, y, w, h, extra = '') =>
  `<a:xfrm${extra}><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm>`;
const grpHead = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>';
const solid = (c) => `<a:solidFill><a:srgbClr val="${c}"/></a:solidFill>`;
const scheme = (c) => `<a:solidFill><a:schemeClr val="${c}"/></a:solidFill>`;
const run = (t, attrs = '', inner = '') => `<a:r><a:rPr lang="en-US"${attrs}>${inner}</a:rPr><a:t>${t}</a:t></a:r>`;
const para = (runs, pPr = '') => `<a:p>${pPr}${runs}</a:p>`;
const tx = (paras, bodyPr = '<a:bodyPr/>', lst = '<a:lstStyle/>') => `<p:txBody>${bodyPr}${lst}${paras}</p:txBody>`;

const ph = (id, name, phAttrs, spPr, txBody) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr><p:ph ${phAttrs}/></p:nvPr></p:nvSpPr><p:spPr>${spPr}</p:spPr>${txBody}</p:sp>`;

const shape = (id, name, geom, spPr, body = '', style = '') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${spPr}` +
  `<a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom>` + // callers put xfrm/fill first; the parser does not depend on child order
  `</p:spPr>${style}${body}</p:sp>`;

const styleRef = (fill, ln, font) =>
  `<p:style><a:lnRef idx="${ln}"><a:schemeClr val="accent1"/></a:lnRef>` +
  `<a:fillRef idx="${fill}"><a:schemeClr val="${fill === 1 ? 'accent2' : 'accent1'}"/></a:fillRef>` +
  `<a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef>` +
  `<a:fontRef idx="minor"><a:schemeClr val="${font}"/></a:fontRef></p:style>`;

const connector = (id, geom, x, y, w, h, ln) =>
  `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="Connector ${id}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>` +
  `<p:spPr>${xfrm(x, y, w, h)}<a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom>${ln}</p:spPr></p:cxnSp>`;

const slideXml = (shapes, { bg = '', clrMapOvr = '<a:masterClrMapping/>', timing = '' } = {}) =>
  `${HEAD}<p:sld ${NS}><p:cSld>${bg}<p:spTree>${grpHead}${shapes}</p:spTree></p:cSld>` +
  `<p:clrMapOvr>${clrMapOvr}</p:clrMapOvr>${timing}</p:sld>`;

const sldNum = (id) =>
  ph(id, 'Slide Number', 'type="sldNum" idx="12"', '', tx(para('<a:fld id="{00000000-1234-1234-1234-123412341234}" type="slidenum"><a:rPr lang="en-US"/><a:t>‹#›</a:t></a:fld>')));

// ─── Theme ────────────────────────────────────────────────────────────────────
const phClrFill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
const themeXml =
  `${HEAD}<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Test"><a:themeElements>` +
  '<a:clrScheme name="C">' +
  '<a:dk1><a:srgbClr val="111111"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>' +
  '<a:dk2><a:srgbClr val="1F3864"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>' +
  '<a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2>' +
  '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>' +
  '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6>' +
  '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>' +
  '<a:fontScheme name="F"><a:majorFont><a:latin typeface="Calibri"/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/></a:minorFont></a:fontScheme>' +
  `<a:fmtScheme name="M"><a:fillStyleLst>${phClrFill}${phClrFill}${phClrFill}</a:fillStyleLst>` +
  `<a:lnStyleLst><a:ln w="6350">${phClrFill}</a:ln><a:ln w="12700">${phClrFill}</a:ln><a:ln w="19050">${phClrFill}</a:ln></a:lnStyleLst>` +
  `<a:effectStyleLst/><a:bgFillStyleLst>${phClrFill}${phClrFill}${phClrFill}</a:bgFillStyleLst></a:fmtScheme>` +
  '</a:themeElements></a:theme>';

// ─── Master and layouts ───────────────────────────────────────────────────────
const lvl = (n, marL, indent, bullet, sz) =>
  `<a:lvl${n}pPr marL="${marL}" indent="${indent}"><a:buFont typeface="Arial"/>${bullet}<a:defRPr sz="${sz}"/></a:lvl${n}pPr>`;

const masterXml =
  `${HEAD}<p:sldMaster ${NS}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>${grpHead}` +
  ph(2, 'Title', 'type="title"', xfrm(457200, 274638, 11277600, 1143000), tx(para(run('Title')), '<a:bodyPr anchor="ctr"/>')) +
  ph(3, 'Body', 'type="body" idx="1"', xfrm(457200, 1600200, 11277600, 4525963), tx(para(run('Body')))) +
  ph(4, 'Slide Number', 'type="sldNum" idx="12"', xfrm(8610600, 6356350, 2743200, 365125),
    tx(para('<a:fld id="{1}" type="slidenum"><a:rPr lang="en-US"/><a:t>‹#›</a:t></a:fld>'), '<a:bodyPr/>',
      '<a:lstStyle><a:lvl1pPr algn="r"><a:defRPr sz="1200"/></a:lvl1pPr></a:lstStyle>')) +
  // decor: orange strip along the bottom edge (not a placeholder → drawn on every slide)
  shape(5, 'Footer strip', 'rect', `${xfrm(0, 6492240, 12192000, 365760)}${scheme('accent2')}`) +
  '</p:spTree></p:cSld>' +
  '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>' +
  '<p:txStyles>' +
  `<p:titleStyle><a:lvl1pPr algn="l"><a:defRPr sz="4000" b="1">${scheme('tx2')}<a:latin typeface="+mj-lt"/></a:defRPr></a:lvl1pPr></p:titleStyle>` +
  `<p:bodyStyle>${lvl(1, 342900, -342900, '<a:buChar char="•"/>', 2400)}${lvl(2, 742950, -285750, '<a:buChar char="–"/>', 2000)}</p:bodyStyle>` +
  '<p:otherStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:otherStyle>' +
  '</p:txStyles></p:sldMaster>';

const layout1Xml =
  `${HEAD}<p:sldLayout ${NS}><p:cSld name="Title and Content"><p:spTree>${grpHead}` +
  ph(2, 'Title', 'type="title"', '', tx(para(run('Title')))) +
  ph(3, 'Content', 'idx="1"', '', tx(para(run('Content')))) +
  // decor: blue bar on the left edge
  shape(4, 'Left bar', 'rect', `${xfrm(0, 0, 137160, 6858000)}${scheme('accent1')}`) +
  '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>';

const layout2Xml =
  `${HEAD}<p:sldLayout ${NS}><p:cSld name="Title Only"><p:spTree>${grpHead}` +
  ph(2, 'Title', 'type="title"', xfrm(457200, 228600, 11277600, 1000000),
    tx(para(run('Title')), '<a:bodyPr/>', '<a:lstStyle><a:lvl1pPr algn="ctr"/></a:lstStyle>')) +
  '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>';

// ─── Slides ───────────────────────────────────────────────────────────────────
const slide1 = slideXml(
  ph(2, 'Title', 'type="title"', '', tx(para(run('Placeholder inheritance')))) +
  ph(3, 'Content', 'idx="1"', '', tx(
    para(run('First bullet point that is long enough to wrap onto a second line when it reaches the right edge of the box')) +
    para(run('Sub bullet'), '<a:pPr lvl="1"/>') +
    para(run('Bold ', ' b="1"') + run('and normal text')) +
    para(run('Numbered one'), '<a:pPr marL="342900" indent="-342900"><a:buAutoNum type="arabicPeriod"/></a:pPr>') +
    para(run('Numbered two'), '<a:pPr marL="342900" indent="-342900"><a:buAutoNum type="arabicPeriod"/></a:pPr>'))) +
  sldNum(4),
);

const slide2 = slideXml(
  ph(2, 'Title', 'type="title"', '', tx(para(run('Groups, styles, connectors')))) +
  // group: child space 2in×1in is scaled 3× to 6in×3in at (1in, 2in)
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="10" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
  `<p:grpSpPr><a:xfrm><a:off x="${IN}" y="${2 * IN}"/><a:ext cx="${6 * IN}" cy="${3 * IN}"/><a:chOff x="0" y="0"/><a:chExt cx="${2 * IN}" cy="${IN}"/></a:xfrm></p:grpSpPr>` +
  shape(11, 'Child A', 'rect', `${xfrm(0, 0, IN, IN)}${solid('4472C4')}`) +
  shape(12, 'Child B', 'ellipse', `${xfrm(IN, 0, IN, IN)}${solid('70AD47')}`) +
  '</p:grpSp>' +
  // no fill in spPr: fill and white text come from <p:style> (fillRef accent2, fontRef lt1)
  shape(13, 'Styled', 'roundRect', `${xfrm(8 * IN, 2 * IN, 3 * IN, IN, ' rot="1200000"')}`,
    tx(para(run('Style fill'), '<a:pPr algn="ctr"/>'), '<a:bodyPr anchor="ctr"/>'), styleRef(1, 1, 'lt1')) +
  connector(14, 'straightConnector1', IN, 5.5 * IN, 5 * IN, 0,
    '<a:ln w="38100"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill><a:prstDash val="dash"/><a:tailEnd type="triangle"/></a:ln>') +
  connector(15, 'bentConnector3', 7 * IN, 4.5 * IN, 3 * IN, IN, `<a:ln w="25400">${scheme('accent1')}<a:tailEnd type="triangle"/></a:ln>`),
  {
    bg: `<p:bg><p:bgPr><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs><a:gs pos="100000"><a:srgbClr val="BDD7EE"/></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill><a:effectLst/></p:bgPr></p:bg>`,
  },
);

const slide3 = slideXml(
  ph(2, 'Title', 'type="title"', '', tx(para(run('Image crop and table')))) +
  // crop to the top-left quadrant (red) → the whole 3in×3in picture must be red
  `<p:pic><p:nvPicPr><p:cNvPr id="10" name="Picture"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>` +
  `<p:blipFill><a:blip r:embed="rId2"/><a:srcRect r="50000" b="50000"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
  `<p:spPr>${xfrm(IN, 1.8 * IN, 3 * IN, 3 * IN)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>` +
  // table: first row has a merged 2-column cell
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="11" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>` +
  `<p:xfrm><a:off x="${5 * IN}" y="${2 * IN}"/><a:ext cx="${6 * IN}" cy="${IN}"/></p:xfrm>` +
  `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/>` +
  `<a:tblGrid><a:gridCol w="${2 * IN}"/><a:gridCol w="${2 * IN}"/><a:gridCol w="${2 * IN}"/></a:tblGrid>` +
  `<a:tr h="${0.5 * IN}"><a:tc gridSpan="2"><a:txBody><a:bodyPr/><a:lstStyle/><a:p>${run('Merged header')}</a:p></a:txBody><a:tcPr>${solid('DDEBF7')}</a:tcPr></a:tc>` +
  `<a:tc hMerge="1">${'<a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></a:txBody>'}<a:tcPr/></a:tc>` +
  `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p>${run('C1')}</a:p></a:txBody><a:tcPr>${solid('FCE4D6')}</a:tcPr></a:tc></a:tr>` +
  `<a:tr h="${0.5 * IN}">` +
  ['A2', 'B2', 'C2'].map((t) => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p>${run(t)}</a:p></a:txBody><a:tcPr/></a:tc>`).join('') +
  '</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>',
);

const slide4 = slideXml(
  ph(2, 'Title', 'type="title"', '', tx(para(run('Dark colour map')))) +
  shape(10, 'Text', 'rect', xfrm(IN, 2 * IN, 8 * IN, IN), tx(para(run('tx1 resolves to white on this slide')))),
  {
    bg: '<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>',
    clrMapOvr: '<a:overrideClrMapping bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>',
  },
);

// Slide 5: four large pictures over a picture background (used to check that a
// slide appears all at once instead of piece by piece).
const HEAVY_TINTS = [[220, 60, 60], [60, 200, 60], [60, 60, 220], [220, 200, 60]];
const heavyPic = (n, x, y) =>
  `<p:pic><p:nvPicPr><p:cNvPr id="${10 + n}" name="Heavy ${n}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>` +
  `<p:blipFill><a:blip r:embed="rId${n + 2}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
  `<p:spPr>${xfrm(x, y, 4.5 * IN, 2.2 * IN)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
const slide5 = slideXml(
  ph(2, "Title", "type=\"title\"", "", tx(para(run("Heavy images")))) +
  heavyPic(0, 0.6 * IN, 1.5 * IN) + heavyPic(1, 6.4 * IN, 1.5 * IN) +
  heavyPic(2, 0.6 * IN, 4 * IN) + heavyPic(3, 6.4 * IN, 4 * IN),
  { bg: "<p:bg><p:bgPr><a:blipFill><a:blip r:embed=\"rId6\"/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>" },
);

// Slide 6: animation builds. Red appears on click 1; on click 2 green appears and
// red leaves; blue appears on click 3. Used to check the slideshow's build steps.
const effect = (id, spid, cls, node) =>
  `<p:par><p:cTn id="${id}" presetID="1" presetClass="${cls}" presetSubtype="0" fill="hold" nodeType="${node}">` +
  `<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr>` +
  `<p:cTn id="${id + 1}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>` +
  `<p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>` +
  `<p:to><p:strVal val="${cls === 'exit' ? 'hidden' : 'visible'}"/></p:to></p:set></p:childTnLst></p:cTn></p:par>`;
const clickStep = (id, effects) =>
  `<p:par><p:cTn id="${id}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>` +
  `<p:par><p:cTn id="${id + 1}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>${effects}</p:childTnLst></p:cTn></p:par>` +
  `</p:childTnLst></p:cTn></p:par>`;
const timing =
  `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>` +
  `<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>` +
  clickStep(3, effect(5, 10, "entr", "clickEffect")) +
  clickStep(8, effect(10, 11, "entr", "clickEffect") + effect(12, 10, "exit", "withEffect")) +
  clickStep(13, effect(15, 12, "entr", "clickEffect")) +
  `</p:childTnLst></p:cTn></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`;
const slide6 = slideXml(
  ph(2, "Title", "type=\"title\"", "", tx(para(run("Animation builds")))) +
  shape(10, "Red", "rect", `${xfrm(IN, 2 * IN, 2.5 * IN, 2.5 * IN)}${solid("FF0000")}`) +
  shape(11, "Green", "rect", `${xfrm(4.5 * IN, 2 * IN, 2.5 * IN, 2.5 * IN)}${solid("00B050")}`) +
  shape(12, "Blue", "rect", `${xfrm(8 * IN, 2 * IN, 2.5 * IN, 2.5 * IN)}${solid("0070C0")}`),
  { timing },
);

// Slide 7: SmartArt fallback drawing, table style, freeform shape, drop shadow.
const DSP = 'http://schemas.microsoft.com/office/drawing/2008/diagram';
const DGM = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
const TABLE_STYLE_ID = '{11111111-2222-3333-4444-555555555555}';

const diagramFrame =
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="10" name="Diagram"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>` +
  `<p:xfrm><a:off x="${IN}" y="${1.6 * IN}"/><a:ext cx="${6 * IN}" cy="${IN}"/></p:xfrm>` +
  `<a:graphic><a:graphicData uri="${DGM}"><dgm:relIds xmlns:dgm="${DGM}" r:dm="rId8" r:lo="rId10" r:qs="rId11" r:cs="rId12"/></a:graphicData></a:graphic></p:graphicFrame>`;

const diagramData =
  `${HEAD}<dgm:dataModel xmlns:dgm="${DGM}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dgm:ptLst/>` +
  `<dgm:extLst><a:ext uri="http://schemas.microsoft.com/office/drawing/2008/diagram"><dsp:dataModelExt xmlns:dsp="${DSP}" relId="rId9" minVer="${DGM}"/></a:ext></dgm:extLst></dgm:dataModel>`;

const dspShape = (n, x, color, label) =>
  `<dsp:sp modelId="{0000000${n}-0000-0000-0000-000000000000}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr>` +
  `<dsp:spPr><a:xfrm><a:off x="${x}" y="0"/><a:ext cx="1800000" cy="900000"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>${solid(color)}</dsp:spPr>` +
  `<dsp:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1800">${solid('FFFFFF')}</a:rPr><a:t>${label}</a:t></a:r></a:p></dsp:txBody></dsp:sp>`;
const diagramDrawing =
  `${HEAD}<dsp:drawing xmlns:dgm="${DGM}" xmlns:dsp="${DSP}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">` +
  `<dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>` +
  dspShape(1, 0, '7030A0', 'Step A') + dspShape(2, 2400000, 'C55A11', 'Step B') + '</dsp:spTree></dsp:drawing>';

const borderLn = (tag, w, color) =>
  `<a:${tag}><a:ln w="${w}">${scheme(color)}</a:ln></a:${tag}>`;
const tableStyles =
  `${HEAD}<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="${TABLE_STYLE_ID}">` +
  `<a:tblStyle styleId="${TABLE_STYLE_ID}" styleName="Test style">` +
  '<a:wholeTbl><a:tcTxStyle><a:fontRef idx="minor"><a:prstClr val="black"/></a:fontRef><a:schemeClr val="dk1"/></a:tcTxStyle>' +
  `<a:tcStyle><a:tcBdr>${['left', 'right', 'top', 'bottom', 'insideH', 'insideV'].map((t) => borderLn(t, 12700, 'lt1')).join('')}</a:tcBdr>` +
  '<a:fill><a:solidFill><a:schemeClr val="accent1"><a:tint val="20000"/></a:schemeClr></a:solidFill></a:fill></a:tcStyle></a:wholeTbl>' +
  '<a:band1H><a:tcStyle><a:tcBdr/><a:fill><a:solidFill><a:schemeClr val="accent1"><a:tint val="40000"/></a:schemeClr></a:solidFill></a:fill></a:tcStyle></a:band1H>' +
  '<a:firstRow><a:tcTxStyle b="on"><a:fontRef idx="minor"><a:prstClr val="black"/></a:fontRef><a:schemeClr val="lt1"/></a:tcTxStyle>' +
  `<a:tcStyle><a:tcBdr>${borderLn('bottom', 38100, 'lt1')}</a:tcBdr><a:fill><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:fill></a:tcStyle></a:firstRow>` +
  '</a:tblStyle></a:tblStyleLst>';

const cell = (t) => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p>${run(t)}</a:p></a:txBody><a:tcPr/></a:tc>`;
const styledTable =
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="11" name="Styled table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>` +
  `<p:xfrm><a:off x="${4 * IN}" y="${4.2 * IN}"/><a:ext cx="${5 * IN}" cy="${1.5 * IN}"/></p:xfrm>` +
  `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>` +
  `<a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>${TABLE_STYLE_ID}</a:tableStyleId></a:tblPr>` +
  `<a:tblGrid><a:gridCol w="${2.5 * IN}"/><a:gridCol w="${2.5 * IN}"/></a:tblGrid>` +
  ['Header A|Header B', 'Banded 1|x', 'Plain|y'].map((r) => `<a:tr h="${0.5 * IN}">${r.split('|').map(cell).join('')}</a:tr>`).join('') +
  '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>';

// Freeform: a rectangle whose bottom edge is a half ellipse (line, line, arc, close).
const freeform =
  `<p:sp><p:nvSpPr><p:cNvPr id="12" name="Freeform"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(8 * IN, 1.6 * IN, 2 * IN, 2 * IN)}` +
  '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="100" h="100">' +
  '<a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="100" y="0"/></a:lnTo><a:lnTo><a:pt x="100" y="60"/></a:lnTo>' +
  '<a:arcTo wR="50" hR="40" stAng="0" swAng="10800000"/><a:close/></a:path></a:pathLst></a:custGeom>' +
  `${solid('00B0F0')}</p:spPr></p:sp>`;

// Drop shadow: 6pt at 45 degrees, 4pt blur, 60% black.
const shadowed =
  `<p:sp><p:nvSpPr><p:cNvPr id="13" name="Shadow"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(IN, 4.9 * IN, 2 * IN, IN)}` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${solid('FFC000')}` +
  '<a:effectLst><a:outerShdw blurRad="50800" dist="76200" dir="2700000" algn="tl" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="60000"/></a:srgbClr></a:outerShdw></a:effectLst>' +
  '</p:spPr></p:sp>';

const slide7 = slideXml(
  ph(2, 'Title', 'type="title"', '', tx(para(run('SmartArt, table style, freeform, shadow')))) +
  diagramFrame + styledTable + freeform + shadowed,
);

// Slide 8: charts (clustered column, line, pie) drawn from the values cached in the chart parts.
const C_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const strCache = (items) =>
  `<c:strCache><c:ptCount val="${items.length}"/>${items.map((c, i) => `<c:pt idx="${i}"><c:v>${c}</c:v></c:pt>`).join('')}</c:strCache>`;
const numCache = (items) =>
  `<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${items.length}"/>${items.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numCache>`;
const chartSer = (idx, name, spPr, cats, vals, extra = '') =>
  `<c:ser><c:idx val="${idx}"/><c:order val="${idx}"/><c:tx><c:strRef><c:f>Sheet1!$B$1</c:f>${strCache([name])}</c:strRef></c:tx>` +
  `<c:spPr>${spPr}</c:spPr>${extra}<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$4</c:f>${strCache(cats)}</c:strRef></c:cat>` +
  `<c:val><c:numRef><c:f>Sheet1!$B$2:$B$4</c:f>${numCache(vals)}</c:numRef></c:val></c:ser>`;
const axes =
  '<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>' +
  '<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>';
const chartDoc = (title, plot, legendPos) =>
  `${HEAD}<c:chartSpace xmlns:c="${C_NS}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL}"><c:chart>` +
  (title ? `<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>${title}</a:t></a:r></a:p></c:rich></c:tx></c:title>` : '') +
  `<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>${plot}</c:plotArea>` +
  (legendPos ? `<c:legend><c:legendPos val="${legendPos}"/></c:legend>` : '') +
  '<c:plotVisOnly val="1"/></c:chart></c:chartSpace>';

const cats = ['Q1', 'Q2', 'Q3'];
const columnChart = chartDoc('Sales',
  '<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>' +
  chartSer(0, 'North', solid('FF0000'), cats, [10, 20, 30]) + chartSer(1, 'South', solid('0000FF'), cats, [15, 25, 5]) +
  `<c:gapWidth val="100"/><c:axId val="1"/><c:axId val="2"/></c:barChart>${axes}`, 'b');
const lineChart = chartDoc('Trend',
  '<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>' +
  chartSer(0, 'Alpha', '<a:ln w="28575"><a:solidFill><a:srgbClr val="00B050"/></a:solidFill></a:ln>', cats, [5, 15, 10]) +
  chartSer(1, 'Beta', '<a:ln w="28575"><a:solidFill><a:srgbClr val="ED7D31"/></a:solidFill></a:ln>', cats, [8, 6, 18]) +
  `<c:marker val="1"/><c:axId val="1"/><c:axId val="2"/></c:lineChart>${axes}`, 'b');
const pieChart = chartDoc('Share',
  '<c:pieChart><c:varyColors val="1"/>' +
  chartSer(0, 'Share', '<a:ln w="19050"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln>', ['Red', 'Green', 'Blue'], [50, 30, 20],
    `<c:dPt><c:idx val="0"/><c:bubble3D val="0"/><c:spPr>${solid('FFC000')}</c:spPr></c:dPt>`) +
  '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="1"/><c:showBubbleSize val="0"/></c:dLbls>' +
  '<c:firstSliceAng val="0"/></c:pieChart>', 'r');

const chartFrame = (id, x, rId) =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Chart ${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>` +
  `<p:xfrm><a:off x="${Math.round(x * IN)}" y="${Math.round(1.6 * IN)}"/><a:ext cx="${4 * IN}" cy="${3.6 * IN}"/></p:xfrm>` +
  `<a:graphic><a:graphicData uri="${C_NS}"><c:chart xmlns:c="${C_NS}" r:id="${rId}"/></a:graphicData></a:graphic></p:graphicFrame>`;

const slide8 = slideXml(
  ph(2, 'Title', 'type="title"', '', tx(para(run('Charts')))) +
  chartFrame(10, 0.4, 'rId8') + chartFrame(11, 4.7, 'rId9') + chartFrame(12, 9, 'rId10'),
);

// CJK slide (written alone with --cjk, see the header): Japanese and Chinese paragraphs
// with no spaces must wrap inside their outlined boxes (issue #11), and in the third box a
// Latin word wider than the box has to be split.
const cjkBox = (id, x, w, lang, text) =>
  shape(id, `CJK ${id}`, 'rect', `${xfrm(Math.round(x * IN), 1.6 * IN, Math.round(w * IN), 4.4 * IN)}<a:noFill/><a:ln w="12700">${scheme('accent1')}</a:ln>`,
    tx(para(run(text, ' sz="2000"').replace('lang="en-US"', `lang="${lang}"`)), '<a:bodyPr wrap="square"/>'));
const slideCjk = slideXml(
  ph(2, 'Title', 'type="title"', '', tx(para(run('CJK line breaking')))) +
  cjkBox(10, 0.5, 4.2, 'ja-JP',
    'オープンデックは、PowerPoint と PDF のファイルを端末の中だけで表示する拡張機能です。サーバーへのアップロードは一切ありません。「安全」で、速く、軽い。') +
  cjkBox(11, 5, 4.2, 'zh-CN',
    '这个扩展程序完全在你的设备上显示演示文稿和文档，不会上传任何文件。它速度快、体积小，而且不需要注册账号。') +
  cjkBox(12, 9.5, 2.3, 'ja-JP', 'テスト Supercalifragilisticexpialidocious です。'),
);

// Speaker notes for slide 6, and slide transitions (slide 2: fade, slide 3: push from the right).
const notesXml =
  `${HEAD}<p:notes ${NS}><p:cSld><p:spTree>${grpHead}` +
  '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image"/><p:cNvSpPr/><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>' +
  '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/>' +
  '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>First note line</a:t></a:r></a:p><a:p><a:r><a:rPr lang="en-US"/><a:t>Second note line</a:t></a:r></a:p></p:txBody></p:sp>' +
  '</p:spTree></p:cSld></p:notes>';
const withTransition = (xml, effect) =>
  xml.replace('</p:clrMapOvr>', `</p:clrMapOvr><p:transition spd="med">${effect}</p:transition>`);

// ─── Package ──────────────────────────────────────────────────────────────────
const deck = cjk
  ? [[slideCjk, 2]]
  : [[slide1, 1], [slide2, 2], [slide3, 2], [slide4, 2], [slide5, 2], [slide6, 2], [slide7, 2], [slide8, 2]];
const nums = deck.map((_, i) => i + 1);

const zip = new JSZip();
zip.file('[Content_Types].xml', `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/></Types>`);
zip.file('_rels/.rels', rels(rel('rId1', 'officeDocument', 'ppt/presentation.xml')));
zip.file('ppt/presentation.xml',
  `${HEAD}<p:presentation ${NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>` +
  '<p:sldIdLst>' + nums.map((n) => `<p:sldId id="${255 + n}" r:id="rId${n + 1}"/>`).join('') +
  '</p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>');
zip.file('ppt/_rels/presentation.xml.rels', rels(
  rel('rId1', 'slideMaster', 'slideMasters/slideMaster1.xml') +
  nums.map((n) => rel(`rId${n + 1}`, 'slide', `slides/slide${n}.xml`)).join('') +
  rel('rId20', 'theme', 'theme/theme1.xml')));
zip.file('ppt/theme/theme1.xml', themeXml);
zip.file('ppt/slideMasters/slideMaster1.xml', masterXml);
zip.file('ppt/slideMasters/_rels/slideMaster1.xml.rels', rels(
  rel('rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml') +
  rel('rId2', 'slideLayout', '../slideLayouts/slideLayout2.xml') +
  rel('rId3', 'theme', '../theme/theme1.xml')));
zip.file('ppt/slideLayouts/slideLayout1.xml', layout1Xml);
zip.file('ppt/slideLayouts/slideLayout2.xml', layout2Xml);
for (const n of [1, 2]) {
  zip.file(`ppt/slideLayouts/_rels/slideLayout${n}.xml.rels`, rels(rel('rId1', 'slideMaster', '../slideMasters/slideMaster1.xml')));
}
deck.forEach(([xml, layout], i) => {
  const n = cjk ? 0 : i + 1; // 0: none of the per-slide extras below
  const file = i + 1;
  zip.file(`ppt/slides/slide${file}.xml`, n === 2 ? withTransition(xml, '<p:fade/>') : n === 3 ? withTransition(xml, '<p:push dir="l"/>') : xml);
  zip.file(`ppt/slides/_rels/slide${file}.xml.rels`, rels(
    rel('rId1', 'slideLayout', `../slideLayouts/slideLayout${layout}.xml`) +
    (n === 3 ? rel('rId2', 'image', '../media/image1.png') : '') +
    (n === 6 ? rel('rId9', 'notesSlide', '../notesSlides/notesSlide1.xml') : '') +
    (n === 8 ? [1, 2, 3].map((k) => rel(`rId${k + 7}`, 'chart', `../charts/chart${k}.xml`)).join('') : '') +
    (n === 7
      ? rel('rId8', 'diagramData', '../diagrams/data1.xml') +
        `<Relationship Id="rId9" Type="http://schemas.microsoft.com/office/2007/relationships/diagramDrawing" Target="../diagrams/drawing1.xml"/>`
      : '') +
    (n === 5 ? [0, 1, 2, 3, 4].map((k) => rel(`rId${k + 2}`, 'image', `../media/heavy${k}.png`)).join('') : '')));
});
zip.file('ppt/tableStyles.xml', tableStyles);
if (!cjk) {
  zip.file('ppt/media/image1.png', quadrantPng());
  zip.file('ppt/diagrams/data1.xml', diagramData);
  zip.file('ppt/diagrams/drawing1.xml', diagramDrawing);
  zip.file('ppt/notesSlides/notesSlide1.xml', notesXml);
  zip.file('ppt/charts/chart1.xml', columnChart);
  zip.file('ppt/charts/chart2.xml', lineChart);
  zip.file('ppt/charts/chart3.xml', pieChart);
  HEAVY_TINTS.forEach((tint, k) => zip.file(`ppt/media/heavy${k}.png`, noisyPng(1600, 1200, tint)));
  zip.file('ppt/media/heavy4.png', noisyPng(1920, 1080, [120, 120, 160]));
}

fs.writeFileSync(out, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
console.log(`wrote ${out}`);
