// Sample 25: long report (20 chapters, one section per chapter with its own header,
// 40 footnotes, 10 figures, 20 tables, TOC, footer page numbers).
import { P, R, fld, sectPr, bookmark, esc, REL, CT, hdrFtrXml, footnotesXml, footnoteParas, footnoteRef, inlineImage, tbl, tr, tc, XML_HEAD, NS, pPr } from './lib/ooxml.mjs';
import { buildDoc, EDIT } from './lib/doc.mjs';
import { makePng } from './lib/binary.mjs';

const CHAPTERS = [
  'Introduction', 'Background and Motivation', 'Related Work', 'Problem Statement', 'Requirements',
  'System Architecture', 'Data Model', 'Storage Layer', 'Query Processing', 'Indexing Strategies',
  'Concurrency Control', 'Failure Handling', 'Security Considerations', 'Performance Evaluation',
  'Operational Experience', 'Cost Analysis', 'Case Studies', 'Limitations', 'Future Work', 'Conclusions',
];
const SECTIONS = ['Overview', 'Design Decisions', 'Trade-offs and Measurements', 'Discussion'];
const SUBJ = ['The survey', 'Our team', 'The steering committee', 'This analysis', 'The prototype', 'Each participant',
  'The ingestion pipeline', 'The regional office', 'A typical operator', 'The replicated log', 'The benchmark harness',
  'Engineers on the platform group', 'The reviewers', 'The compaction scheduler', 'Customers in the pilot programme'];
const VERB = ['reviewed', 'compared', 'documented', 'revised', 'measured', 'summarised', 'evaluated', 'described',
  're-examined', 'benchmarked', 'audited', 'instrumented', 'simplified', 'validated', 'traced'];
const OBJ = ['the baseline figures from the previous quarter', 'several competing designs with similar guarantees',
  'the revised schedule and its dependencies', 'long-term maintenance costs for the storage tier',
  'the field observations collected over three months', 'the latency distribution under mixed load',
  'the assumptions behind the replication factor', 'the error budget for each service boundary',
  'the trade-off between write amplification and read latency', 'the operational runbook for failover',
  'the sizing guidance for memory-resident indexes', 'the migration path from the legacy format'];
const TAIL = ['which reflects the constraints of the original budget', 'although the sample was small',
  'because several measurements overlapped in time', 'while the schedule remained fixed',
  'and the results were consistent across regions', 'even though the workload changed midway',
  'so the conclusions are tentative', 'which matters most for large tenants', 'under a conservative reading of the data',
  'once the outliers were removed', 'as the earlier report had anticipated', 'provided the cache stayed warm'];
const CONN = ['However,', 'In addition,', 'As a result,', 'Consequently,', 'Notably,', 'By contrast,', 'Over time,',
  'In practice,', 'For this reason,', 'Taken together,', 'At this scale,', 'In the second phase,'];

function rng(seed) {
  return () => {
    seed |= 0; seed = (seed + 0x6d2b79f5) | 0;
    let t = Math.imul(seed ^ (seed >>> 15), 1 | seed);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

export function s25(opts = {}) {
  const name = '25-long-report';
  const PARAS = opts.paras ?? 12;          // paragraphs per section
  const SENTS = opts.sents ?? 6;           // sentences per paragraph (approx.)
  const pageOf = opts.pages || {};         // bookmark -> page number for the TOC (pass 2)
  const r = rng(20260115);
  const pick = (a) => a[Math.floor(r() * a.length)];
  const sentence = () => {
    let s = r() < 0.3 ? pick(CONN) + ' ' : '';
    s += `${pick(SUBJ)} ${pick(VERB)} ${pick(OBJ)}`;
    if (r() < 0.5) s += ` ${pick(TAIL)}`;
    s = s.charAt(0).toUpperCase() + s.slice(1);
    return s + '.';
  };
  const para = (extraRuns = '', pPrOpts = {}) => {
    const n = SENTS - 1 + Math.floor(r() * 4);
    const sents = Array.from({ length: n }, sentence).join(' ');
    return P(R(sents) + extraRuns, pPrOpts);
  };

  // ---- headings and TOC data ----
  const heads = [];
  let bmId = 100;
  CHAPTERS.forEach((t, i) => {
    heads.push({ lvl: 1, text: `${i + 1}. ${t}`, bm: `_Toc${2000 + i * 10}`, id: bmId++ });
    SECTIONS.forEach((s, j) => heads.push({ lvl: 2, text: `${i + 1}.${j + 1} ${s}`, bm: `_Toc${2000 + i * 10 + j + 1}`, id: bmId++ }));
  });
  const pageNum = (bm) => String(pageOf[bm] ?? 1);

  // ---- front matter ----
  const tocEntry = (h, first) => {
    const begin = first
      ? `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-2" \\h \\z \\u </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>`
      : '';
    return `<w:p>${pPr({ pStyle: h.lvl === 1 ? 'TOC1' : 'TOC2', tabs: [{ val: 'right', pos: 9350, leader: 'dot' }] })}${begin}`
      + `<w:hyperlink w:anchor="${h.bm}" w:history="1">${R(h.text)}<w:r><w:tab/></w:r>`
      + `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGEREF ${h.bm} \\h </w:instrText></w:r>`
      + `<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>${pageNum(h.bm)}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:hyperlink></w:p>`;
  };
  const tocBlock = `<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>`
    + P(R('Contents MK_REPORT_TOC_1'), { pStyle: 'TOCHeading' })
    + heads.map((h, i) => tocEntry(h, i === 0)).join('')
    + `<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:sdtContent></w:sdt>`;

  const front = [
    EDIT(name),
    P(R('Long Report on Distributed Storage Engines'), { pStyle: 'Title' }),
    P(R('A technical review of design, measurement and operations', { i: true, sz: 14 })),
    tocBlock,
  ];
  const frontSect = sectPr({ headers: { default: 'rIdHdr0' }, footers: { default: 'rIdFtr0' }, type: 'nextPage', pgNumType: { fmt: 'lowerRoman', start: 1 } });
  front.push(`<w:p>${pPr({ sectPr: frontSect })}</w:p>`);

  // ---- chapters ----
  const parts = [
    { path: 'word/header0.xml', data: hdrFtrXml('hdr', P(R('MK_REPORT_HDR_00 Contents'), { pStyle: 'Header' })), ct: CT.header, rel: { type: REL.header, id: 'rIdHdr0', target: 'header0.xml' } },
    { path: 'word/footer0.xml', data: hdrFtrXml('ftr', P(R('MK_REPORT_FTR_0 Contents'), { pStyle: 'Footer', jc: 'center' })), ct: CT.footer, rel: { type: REL.footer, id: 'rIdFtr0', target: 'footer0.xml' } },
    { path: 'word/footer1.xml', data: hdrFtrXml('ftr', P(R('MK_REPORT_FTR_1 Page ') + fld('PAGE', '1') + R(' of ') + fld('NUMPAGES', '200'), { pStyle: 'Footer', jc: 'center' })), ct: CT.footer, rel: { type: REL.footer, id: 'rIdFtr1', target: 'footer1.xml' } },
  ];
  const footnotes = [];
  let fnId = 0;
  let docPr = 500;
  let figN = 0;
  let tblN = 0;
  const chapterBodies = [];
  const pageBreakTemplate = [];

  CHAPTERS.forEach((title, ci) => {
    const c = ci + 1;
    const hdrRid = `rIdHdr${c}`;
    parts.push({ path: `word/header${c}.xml`, data: hdrFtrXml('hdr', P(R(`MK_REPORT_HDR_${String(c).padStart(2, '0')} Chapter ${c}: ${title}`), { pStyle: 'Header' })), ct: CT.header, rel: { type: REL.header, id: hdrRid, target: `header${c}.xml` } });
    const out = [];
    const h1 = heads[ci * 5];
    out.push(P(bookmark(h1.id, h1.bm, R(h1.text)), { pStyle: 'Heading1', pageBreakBefore: false }));
    for (let s = 0; s < SECTIONS.length; s++) {
      const h2 = heads[ci * 5 + 1 + s];
      out.push(P(bookmark(h2.id, h2.bm, R(h2.text)), { pStyle: 'Heading2' }));
      for (let p = 0; p < PARAS; p++) {
        let extra = '';
        if (s === 0 && p === 1) {
          fnId++;
          footnotes.push({ id: fnId, paras: footnoteParas(`Source note for chapter ${c}: ${sentence()} MK_REPORT_FN_${String(fnId).padStart(2, '0')}`) });
          extra += footnoteRef(fnId);
        }
        if (s === 1 && p === 2) {
          fnId++;
          footnotes.push({ id: fnId, paras: footnoteParas(`Second note in chapter ${c}: ${sentence()} MK_REPORT_FN_${String(fnId).padStart(2, '0')}`) });
          extra += footnoteRef(fnId);
        }
        out.push(para(extra));
        if (s === 0 && p === 3 && c <= 10) {
          // figure: generated PNG, alt text carries marker
          figN++;
          const imgNo = String(c).padStart(2, '0');
          const png = makePng(240, 140, (x, y) => [(x * 255 / 240) | 0, (y * 255 / 140) | 0, (c * 23) % 256]);
          parts.push({ path: `word/media/image${c}.png`, data: png, ct: CT.png, rel: { type: REL.image, id: `rIdImg${c}`, target: `media/image${c}.png` } });
          docPr += 1;
          out.push(P(inlineImage({ id: docPr, rid: `rIdImg${c}`, cx: 3200400, cy: 1866900, name: `Figure ${figN}`, descr: `MK_REPORT_IMG_${imgNo} chart for chapter ${c}` }), { jc: 'center', keepNext: true }));
          out.push(P(R(`Figure ${figN}: `, { b: true, sz: 9 }) + R(`MK_REPORT_IMG_${imgNo} measurement figure for chapter ${c}.`, { sz: 9, i: true }), { jc: 'center' }));
        }
        if (s === 2 && p === 2) {
          // table with caption, header row repeats
          tblN++;
          const tNo = String(tblN).padStart(2, '0');
          out.push(P(R(`Table ${tblN}: `, { b: true, sz: 9 }) + R(`MK_REPORT_TABLE_${tNo} summary for chapter ${c}.`, { sz: 9 }), { keepNext: true }));
          const rows = [tr([tc(P(R('Metric', { b: true, sz: 9 })), { w: 2340, shd: 'D9E2F3' }), tc(P(R('Baseline', { b: true, sz: 9 })), { w: 2340, shd: 'D9E2F3' }), tc(P(R('Current', { b: true, sz: 9 })), { w: 2340, shd: 'D9E2F3' }), tc(P(R('Change', { b: true, sz: 9 })), { w: 2340, shd: 'D9E2F3' })], { header: true })];
          for (let k = 1; k <= 6; k++) {
            const base = (c * 13 + k * 7) % 90 + 10;
            const cur = base + ((c + k) % 9) - 4;
            rows.push(tr([tc(P(R(`Measure ${k}`, { sz: 9 })), { w: 2340 }), tc(P(R(String(base), { sz: 9 })), { w: 2340 }), tc(P(R(String(cur), { sz: 9 })), { w: 2340 }), tc(P(R(`${cur - base >= 0 ? '+' : ''}${cur - base}`, { sz: 9 })), { w: 2340 })], { cantSplit: true }));
          }
          out.push(tbl(rows, { widths: [2340, 2340, 2340, 2340], borders: { top: ['single', 4, '8EAADB'], bottom: ['single', 4, '8EAADB'], left: ['single', 4, '8EAADB'], right: ['single', 4, '8EAADB'], insideH: ['single', 4, 'BFBFBF'], insideV: ['single', 4, 'BFBFBF'] }, caption: `Table ${tblN}` }));
          out.push(P(''));
        }
      }
    }
    chapterBodies.push({ c, out, hdrRid });
  });

  // Build body: front matter, chapters 1..19 each closed by a section break, chapter 20 by final sectPr.
  let body = front.join('');
  const sects = [];
  chapterBodies.forEach(({ c, out, hdrRid }, idx) => {
    const last = idx === chapterBodies.length - 1;
    if (!last) {
      const sp = sectPr({ headers: { default: hdrRid }, footers: { default: 'rIdFtr1' }, type: 'nextPage', pgNumType: { fmt: 'decimal', start: c === 1 ? 1 : undefined } });
      out.push(`<w:p>${pPr({ sectPr: sp })}</w:p>`);
    }
    body += out.join('');
  });
  const finalSect = sectPr({ headers: { default: `rIdHdr20` }, footers: { default: 'rIdFtr1' }, type: 'nextPage' });
  parts.push({ path: 'word/footnotes.xml', data: footnotesXml('footnote', footnotes), ct: CT.footnotes, rel: { type: REL.footnotes, id: 'rIdFn' } });
  const markers = [
    'MK_REPORT_TOC_1', 'MK_REPORT_FTR_0', 'MK_REPORT_FTR_1', 'MK_REPORT_HDR_00',
    ...CHAPTERS.map((_, i) => `MK_REPORT_HDR_${String(i + 1).padStart(2, '0')}`),
    ...Array.from({ length: fnId }, (_, i) => `MK_REPORT_FN_${String(i + 1).padStart(2, '0')}`),
    ...Array.from({ length: 10 }, (_, i) => `MK_REPORT_IMG_${String(i + 1).padStart(2, '0')}`),
    ...Array.from({ length: tblN }, (_, i) => `MK_REPORT_TABLE_${String(i + 1).padStart(2, '0')}`),
  ];
  // Pass the page map along so callers can read it back for the TOC.
  const built = buildDoc({ name, title: 'Long report sample', body, parts, sect: finalSect, markers });
  built.headings = heads;
  built.footnoteCount = fnId;
  built.tableCount = tblN;
  built.figureCount = figN;
  return built;
}
