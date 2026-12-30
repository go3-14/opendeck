// Samples 09-16: footnotes/endnotes, TOC, fields, equations, chart, comments, tracked changes, macros.
import { P, R, pPr, fld, fldSimple, bookmark, footnoteRef, footnoteParas, footnotesXml, inlineImage, esc, REL, CT, XML_HEAD, NS, hdrFtrXml, anchorPos, stdStylesXml } from './lib/ooxml.mjs';
import { buildDoc, EDIT } from './lib/doc.mjs';
import { makeXlsx, fakeBytes } from './lib/binary.mjs';

const T = (text, o = {}) => P(R(text), o);
const H = (n, text, o = {}) => P(R(text), { pStyle: `Heading${n}`, ...o });
const LOREM = 'Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. ';

// ---------- 09 footnotes and endnotes ----------
export function s09() {
  const name = '09-footnotes-endnotes';
  const body = [
    EDIT(name),
    P(R(LOREM + 'First footnote reference follows here.') + footnoteRef(1) + R(' Then a second note') + footnoteRef(2) + R(' in the same paragraph.')),
    P(R('A third footnote sits at the end of this sentence.') + footnoteRef(3) + R(' And an endnote') + `<w:r><w:rPr><w:rStyle w:val="EndnoteReference"/></w:rPr><w:endnoteReference w:id="1"/></w:r>` + R(' follows.')),
    P(R(LOREM + LOREM + 'Second endnote here') + `<w:r><w:rPr><w:rStyle w:val="EndnoteReference"/></w:rPr><w:endnoteReference w:id="2"/></w:r>` + R('.')),
  ].join('');
  const footnotes = footnotesXml('footnote', [
    { id: 1, paras: footnoteParas('MK_FOOTNOTE_1 explains the first note with a citation.') },
    { id: 2, paras: footnoteParas('Second footnote, one line.') },
    { id: 3, paras: footnoteParas('MK_FOOTNOTE_3 a longer footnote that carries its own paragraph and wraps over more than one line in the footnote area at the bottom of the page.') },
  ]);
  const endnotes = footnotesXml('endnote', [
    { id: 1, paras: footnoteParas('MK_ENDNOTE_1 endnote text collected at the end of the document.', 'endnote') },
    { id: 2, paras: footnoteParas('MK_ENDNOTE_2 second endnote.', 'endnote') },
  ]);
  const parts = [
    { path: 'word/footnotes.xml', data: footnotes, ct: CT.footnotes, rel: { type: REL.footnotes, id: 'rIdFn' } },
    { path: 'word/endnotes.xml', data: endnotes, ct: CT.endnotes, rel: { type: REL.endnotes, id: 'rIdEn' } },
  ];
  const settingsOpts = {
    footnotePr: '<w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>',
    endnotePr: '<w:endnotePr><w:endnote w:id="-1"/><w:endnote w:id="0"/></w:endnotePr>',
  };
  const paras = [body];
  for (let i = 0; i < 40; i++) paras.push(T(LOREM + LOREM + `Filler paragraph ${i + 1} so the page breaks and footnotes move.`));
  return buildDoc({ name, title: 'Footnotes and endnotes sample', body: paras.join(''), parts, settingsOpts,
    markers: ['MK_FOOTNOTE_1', 'MK_FOOTNOTE_3', 'MK_ENDNOTE_1', 'MK_ENDNOTE_2'] });
}

// ---------- 10 table of contents ----------
export function s10() {
  const name = '10-toc';
  const entries = [
    { lvl: 1, bm: '_Toc1001', text: 'MK_TOC_1 Introduction', page: 1 },
    { lvl: 2, bm: '_Toc1002', text: 'Background', page: 1 },
    { lvl: 2, bm: '_Toc1003', text: 'Scope of this document', page: 2 },
    { lvl: 1, bm: '_Toc1004', text: 'Method', page: 3 },
    { lvl: 2, bm: '_Toc1005', text: 'Data collection', page: 3 },
    { lvl: 2, bm: '_Toc1006', text: 'Analysis', page: 4 },
    { lvl: 1, bm: '_Toc1007', text: 'Results', page: 5 },
    { lvl: 1, bm: '_Toc1008', text: 'Conclusion', page: 6 },
  ];
  const tocPara = (e, first, last) => {
    const begin = first
      ? `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-2" \\h \\z \\u </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>`
      : '';
    const link = `<w:hyperlink w:anchor="${e.bm}" w:history="1">`
      + R(e.text) + `<w:r><w:tab/></w:r>`
      + `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGEREF ${e.bm} \\h </w:instrText></w:r>`
      + `<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>${e.page}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`
      + `</w:hyperlink>`;
    return `<w:p>${pPr({ pStyle: e.lvl === 1 ? 'TOC1' : 'TOC2', tabs: [{ val: 'right', pos: 9350, leader: 'dot' }] })}${begin}${link}</w:p>`;
  };
  const tocBlock = `<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>`
    + P(R('Contents'), { pStyle: 'TOCHeading' })
    + entries.map((e, i) => tocPara(e, i === 0, i === entries.length - 1)).join('')
    + `<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:sdtContent></w:sdt>`;
  const headingBody = entries.map((e, i) => P(bookmark(i + 1, e.bm, R(e.text)), { pStyle: `Heading${e.lvl}` })
    + T(LOREM + LOREM + `Section text for ${e.text.replace('MK_TOC_1 ', '')}.`)).join('');
  const body = [EDIT(name), tocBlock, `<w:p><w:r><w:br w:type="page"/></w:r></w:p>`, headingBody].join('');
  return buildDoc({ name, title: 'Table of contents sample', body, markers: ['MK_TOC_1'] });
}

// ---------- 11 fields ----------
export function s11() {
  const name = '11-fields';
  const ref = bookmark(10, 'RefTarget1', R('Target paragraph text MK_FIELD_REF_1'));
  const body = [
    EDIT(name),
    P(R('Date field: ') + fld('DATE \\@ "MMMM d, yyyy"', 'January 15, 2026') + R(' MK_FIELD_DATE_1')),
    P(ref, { pStyle: undefined }),
    P(R('Cross reference to the bookmark: ') + fld('REF RefTarget1 \\h', 'Target paragraph text MK_FIELD_REF_1')),
    P(R('Figure ') + fld('SEQ Figure \\* ARABIC', '1') + R(': caption with a SEQ field. ') + R('Figure ') + fld('SEQ Figure \\* ARABIC', '2') + R(' second caption.')),
    P(R('Mail merge field: ') + fld('MERGEFIELD FirstName \\* MERGEFORMAT', '«FirstName»') + R(' and ') + fld('MERGEFIELD Company \\* MERGEFORMAT', '«Company»') + R(' MK_FIELD_MERGE_1')),
    P(R('Simple field (fldSimple): ') + fldSimple('NUMPAGES', '9') + R(' MK_FIELD_SIMPLE_1 page total.')),
    P(R('Simple SEQ field: ') + fldSimple('SEQ Table \\* ARABIC', '3')),
    P(R('Internal hyperlink: ') + `<w:hyperlink w:anchor="RefTarget1" w:history="1"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>jump to the target MK_FIELD_HYPER_1</w:t></w:r></w:hyperlink>`),
    P(R('External hyperlink: ') + `<w:hyperlink r:id="rIdExt1" w:history="1"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>Example documentation page</w:t></w:r></w:hyperlink>`),
    P(R('Field-coded external link: ') + fld('HYPERLINK "https://example.org/fields/field-hyperlink"', 'Field hyperlink target')),
    P(R('Page field in body: ') + fld('PAGE', '1') + R('. Time field: ') + fld('TIME \\@ "HH:mm"', '09:00')),
  ].join('');
  const docRels = [{ id: 'rIdExt1', type: REL.hyperlink, target: 'https://example.com/opendeck/fields', external: true }];
  return buildDoc({ name, title: 'Fields sample', body, docRels, markers: ['MK_FIELD_DATE_1', 'MK_FIELD_REF_1', 'MK_FIELD_MERGE_1', 'MK_FIELD_SIMPLE_1', 'MK_FIELD_HYPER_1'] });
}

// ---------- 12 equations (OMML) ----------
const mr = (t) => `<m:r><m:t>${esc(t)}</m:t></m:r>`;
const frac = (n, d) => `<m:f><m:num>${n}</m:num><m:den>${d}</m:den></m:f>`;
const rad = (e) => `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${e}</m:e></m:rad>`;
const nary = (sub, sup, e) => `<m:nary><m:naryPr><m:chr m:val="\u2211"/></m:naryPr><m:sub>${sub}</m:sub><m:sup>${sup}</m:sup><m:e>${e}</m:e></m:nary>`;
const sSub = (base, s) => `<m:sSub><m:e>${base}</m:e><m:sub>${s}</m:sub></m:sSub>`;
const matrix = (rows) => `<m:m><m:mPr><m:baseJc m:val="center"/></m:mPr>${rows.map((r) => `<m:mr>${r.map((c) => `<m:e>${c}</m:e>`).join('')}</m:mr>`).join('')}</m:m>`;
const oMath = (inner) => `<m:oMath>${inner}</m:oMath>`;
const display = (inner) => `<m:oMathPara><m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr>${oMath(inner)}</m:oMathPara>`;

export function s12() {
  const name = '12-equations';
  const paras = [
    EDIT(name),
    P(R('Inline fraction ') + oMath(frac(mr('a'), mr('b'))) + R(' and inline root ') + oMath(rad(mr('x'))) + R(' in one sentence.')),
    P(R('Inline sum ') + oMath(nary(mr('i=1'), mr('n'), sSub(mr('x'), mr('i')))) + R(' is a display of a summation.')),
    P(R('Caption MK_EQUATION_INLINE_1 with an inline subscript ') + oMath(sSub(mr('E'), mr('0'))) + R('.')),
    P(R('Display fraction, centred:')),
    `<w:p><w:pPr><w:jc w:val="center"/></w:pPr>${display(frac(mr('x'), mr('y')))}</w:p>`,
    P(R('Display quadratic formula (MK_EQUATION_DISPLAY_1):')),
    `<w:p>${display(mr('x=') + frac(`<m:r><m:t>-b±</m:t></m:r>` + rad(mr('b²-4ac')), mr('2a')))}</w:p>`,
    P(R('Display summation with limits and a root:')),
    `<w:p>${display(nary(mr('k=0'), mr('∞'), frac(mr('1'), rad(mr('k!')))))}</w:p>`,
    P(R('Display 2x2 matrix:')),
    `<w:p>${display(mr('A=') + matrix([[mr('a'), mr('b')], [mr('c'), mr('d')]]))}</w:p>`,
    P(R('Display integral-like nested root:')),
    `<w:p>${display(rad(frac(mr('α+β'), mr('γ'))))}</w:p>`,
  ];
  return buildDoc({ name, title: 'Equations sample', body: paras.join(''), markers: ['MK_EQUATION_INLINE_1', 'MK_EQUATION_DISPLAY_1'] });
}

// ---------- 13 chart with embedded workbook ----------
export function s13() {
  const name = '13-chart';
  const cats = ['Q1', 'Q2', 'Q3', 'Q4'];
  const vals = [12.5, 18, 9.75, 22];
  const strCache = (arr) => `<c:strCache><c:ptCount val="${arr.length}"/>${arr.map((v, i) => `<c:pt idx="${i}"><c:v>${esc(v)}</c:v></c:pt>`).join('')}</c:strCache>`;
  const numCache = (arr) => `<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${arr.length}"/>${arr.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numCache>`;
  const chartXml = `${XML_HEAD}<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">`
    + `<c:date1904 val="0"/><c:lang val="en-US"/><c:roundedCorners val="0"/>`
    + `<c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1400" b="1"/></a:pPr><a:r><a:rPr lang="en-US" sz="1400" b="1"/><a:t>MK_CHART_1 Quarterly sales (thousands)</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`
    + `<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>`
    + `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>`
    + `<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>Sheet1!$B$1</c:f>${strCache(['Sales'])}</c:strRef></c:tx>`
    + `<c:spPr><a:solidFill><a:srgbClr val="2E74B5"/></a:solidFill></c:spPr><c:invertIfNegative val="0"/>`
    + `<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$5</c:f>${strCache(cats)}</c:strRef></c:cat>`
    + `<c:val><c:numRef><c:f>Sheet1!$B$2:$B$5</c:f>${numCache(vals)}</c:numRef></c:val></c:ser>`
    + `<c:gapWidth val="150"/><c:axId val="50010001"/><c:axId val="50010002"/></c:barChart>`
    + `<c:catAx><c:axId val="50010001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="50010002"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>`
    + `<c:valAx><c:axId val="50010002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="50010001"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>`
    + `</c:plotArea><c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>`
    + `<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>`;
  const xlsx = makeXlsx([['Quarter', 'Sales'], ...cats.map((c, i) => [c, vals[i]])]);
  const chartRels = `${XML_HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL.package}" Target="../embeddings/Microsoft_Excel_Worksheet1.xlsx"/></Relationships>`;
  const parts = [
    { path: 'word/charts/chart1.xml', data: chartXml, ct: CT.chart, rel: { type: REL.chart, id: 'rIdChart1', target: 'charts/chart1.xml' } },
    { path: 'word/charts/_rels/chart1.xml.rels', data: chartRels, partRels: null },
    { path: 'word/embeddings/Microsoft_Excel_Worksheet1.xlsx', data: xlsx, ct: CT.xlsx },
  ];
  // chart rels are written as part rels via partRels; use the raw file instead
  const chartParts = parts.filter((p) => p.path !== 'word/charts/_rels/chart1.xml.rels');
  const chartNoRelsParts = chartParts.map((p) => (p.path === 'word/charts/chart1.xml'
    ? { ...p, partRels: [{ id: 'rId1', type: REL.package, target: '../embeddings/Microsoft_Excel_Worksheet1.xlsx' }] } : p));
  const drawing = `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="5486400" cy="3200400"/><wp:effectExtent l="0" t="0" r="0" b="0"/>`
    + `<wp:docPr id="201" name="Chart 1" descr="Column chart of quarterly sales MK_CHART_ALT_1"/><wp:cNvGraphicFramePr/>`
    + `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rIdChart1"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
  const body = [
    EDIT(name),
    T('The chart below is a native Word chart with an embedded workbook.'),
    P(drawing, { jc: 'center' }),
    P(R('Figure 1. Quarterly sales (MK_CHART_CAPTION_1).', { i: true, sz: 9 }), { jc: 'center' }),
    T('Closing paragraph after the chart.'),
  ].join('');
  return buildDoc({ name, title: 'Chart sample', body, parts: chartNoRelsParts,
    markers: ['MK_CHART_1', 'MK_CHART_CAPTION_1', 'MK_CHART_ALT_1'] });
}

// ---------- 14 comments ----------
const CM_DATE = '2026-01-15T10:00:00Z';
const CM_DATE2 = '2026-01-15T11:30:00Z';
export function s14() {
  const name = '14-comments';
  const cs = (id) => `<w:commentRangeStart w:id="${id}"/>`;
  const ce = (id) => `<w:commentRangeEnd w:id="${id}"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="${id}"/></w:r>`;
  const body = [
    EDIT(name),
    P(R('The first sentence has a comment. ') + cs(0) + cs(1) + R('This anchored sentence MK_COMMENT_1 carries the thread.') + ce(1) + ce(0) + R(' The rest is ordinary text.')),
    P(R('A second comment marks a single word ') + cs(2) + R('MK_COMMENT_2') + ce(2) + R(' and is not replied to.')),
    T('Paragraph with no comment, to check the margin placement.'),
  ].join('');
  const cP = (id, paraId, text) => `<w:comment w:id="${id}" w:author="${id === 2 ? 'Grace Hopper' : 'Ada Lovelace'}" w:date="${id === 1 ? CM_DATE2 : CM_DATE}" w:initials="${id === 2 ? 'GH' : 'AL'}">`
    + `<w:p w14:paraId="${paraId}" w14:textId="77777777"><w:pPr><w:pStyle w:val="CommentText"/></w:pPr><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:annotationRef/></w:r><w:r><w:t xml:space="preserve">${esc(text)}</w:t></w:r></w:p></w:comment>`;
  // Comment 1 is a reply to comment 0 (uses parent paraId in commentsExtended).
  const comments = `${XML_HEAD}<w:comments ${NS}>`
    + cP(0, '1A000001', 'MK_COMMENT_1 Should this sentence cite a source?')
    + cP(1, '1A000002', 'Reply: yes, add the report from the appendix.')
    + cP(2, '1A000003', 'MK_COMMENT_2 Single word comment with no reply.') + `</w:comments>`;
  const ext = `${XML_HEAD}<w15:commentsEx ${NS}>`
    + `<w15:commentEx w15:paraId="1A000001" w15:done="0"/>`
    + `<w15:commentEx w15:paraId="1A000002" w15:paraIdParent="1A000001" w15:done="0"/>`
    + `<w15:commentEx w15:paraId="1A000003" w15:done="0"/></w15:commentsEx>`;
  const ids = `${XML_HEAD}<w16cid:commentsIds ${NS}>`
    + `<w16cid:commentId w16cid:paraId="1A000001" w16cid:durableId="2B000001"/>`
    + `<w16cid:commentId w16cid:paraId="1A000002" w16cid:durableId="2B000002"/>`
    + `<w16cid:commentId w16cid:paraId="1A000003" w16cid:durableId="2B000003"/></w16cid:commentsIds>`;
  const people = `${XML_HEAD}<w15:people ${NS}>`
    + `<w15:person w15:author="Ada Lovelace"><w15:presenceInfo w15:providerId="None" w15:userId="Ada Lovelace"/></w15:person>`
    + `<w15:person w15:author="Grace Hopper"><w15:presenceInfo w15:providerId="None" w15:userId="Grace Hopper"/></w15:person></w15:people>`;
  const parts = [
    { path: 'word/comments.xml', data: comments, ct: CT.comments, rel: { type: REL.comments, id: 'rIdCm' } },
    { path: 'word/commentsExtended.xml', data: ext, ct: CT.commentsExtended, rel: { type: REL.commentsExtended, id: 'rIdCmEx' } },
    { path: 'word/commentsIds.xml', data: ids, ct: CT.commentsIds, rel: { type: REL.commentsIds, id: 'rIdCmIds' } },
    { path: 'word/people.xml', data: people, ct: CT.people, rel: { type: REL.people, id: 'rIdPeople' } },
  ];
  return buildDoc({ name, title: 'Comments sample', body, parts, markers: ['MK_COMMENT_1', 'MK_COMMENT_2'] });
}

// ---------- 15 tracked changes ----------
const A1 = 'Ada Lovelace';
const A2 = 'Grace Hopper';
const D1 = '2026-01-15T09:30:00Z';
const D2 = '2026-01-16T14:00:00Z';
export function s15() {
  const name = '15-tracked-changes';
  const ins = (id, author, date, text) => `<w:ins w:id="${id}" w:author="${author}" w:date="${date}"><w:r><w:t xml:space="preserve">${esc(text)}</w:t></w:r></w:ins>`;
  const del = (id, author, date, text) => `<w:del w:id="${id}" w:author="${author}" w:date="${date}"><w:r><w:delText xml:space="preserve">${esc(text)}</w:delText></w:r></w:del>`;
  const body = [
    EDIT(name),
    P(R('Plain start. ') + ins(300, A1, D1, 'MK_TRACK_INS_1 inserted by Ada. ') + R('Then original text. ') + del(301, A2, D2, 'MK_TRACK_DEL_1 deleted by Grace. ') + R('End.')),
    P(R('Moved text: ') + `<w:moveFromRangeStart w:id="310" w:name="move1" w:author="${A2}" w:date="${D2}"/>`
      + `<w:moveFrom w:id="311" w:author="${A2}" w:date="${D2}"><w:r><w:delText xml:space="preserve">MK_TRACK_MOVE_1 this sentence moves. </w:delText></w:r></w:moveFrom>`
      + `<w:moveFromRangeEnd w:id="310"/>` + R('Middle sentence stays. ')
      + `<w:moveToRangeStart w:id="312" w:name="move2" w:author="${A1}" w:date="${D1}"/>`),
    P(`<w:moveToRangeEnd w:id="312"/>` + R('Moved destination (new location). ') + `<w:moveTo w:id="313" w:author="${A1}" w:date="${D1}"><w:r><w:t xml:space="preserve">MK_TRACK_MOVE_2 landed here. </w:t></w:r></w:moveTo>`),
    `<w:p><w:pPr><w:rPr><w:rFonts w:ascii="Calibri"/><w:rPrChange w:id="320" w:author="${A2}" w:date="${D2}"><w:rPr/></w:rPrChange></w:rPr></w:pPr>${R('Paragraph whose paragraph-mark formatting changed.')}</w:p>`,
    P(R('Bold formatting change: ') + `<w:r><w:rPr><w:b/><w:rPrChange w:id="321" w:author="${A2}" w:date="${D2}"><w:rPr/></w:rPrChange></w:rPr><w:t xml:space="preserve">MK_TRACK_FMT_1 was not bold before</w:t></w:r>`),
    P(R('Italic was added and bold was removed: ') + `<w:r><w:rPr><w:i/><w:rPrChange w:id="322" w:author="${A1}" w:date="${D1}"><w:rPr><w:b/></w:rPr></w:rPrChange></w:rPr><w:t xml:space="preserve">MK_TRACK_FMT_2 previously bold</w:t></w:r>`),
    P(R('Centred now, left before. MK_TRACK_PPR_1'), { jc: 'center', pPrChange: `<w:pPrChange w:id="330" w:author="${A2}" w:date="${D2}"><w:pPr><w:jc w:val="left"/></w:pPr></w:pPrChange>` }),
    P(R('This paragraph is entirely inserted, including its mark. MK_TRACK_PARA_1 ') + '', { rPrRaw: `<w:ins w:id="340" w:author="${A1}" w:date="${D1}"/>` }),
    P(ins(341, A1, D1, 'Inserted run inside an inserted paragraph.')),
    P(R('Deleted paragraph mark follows.'), { rPrRaw: `<w:del w:id="342" w:author="${A2}" w:date="${D2}"/>` }),
    T('Final paragraph with mixed change:'),
    P(del(350, A2, D2, 'Old wording ') + ins(351, A1, D2, 'new wording ') + R('keeps the rest.')),
  ].join('');
  return buildDoc({ name, title: 'Tracked changes sample', body, settingsOpts: { trackRevisions: true },
    markers: ['MK_TRACK_INS_1', 'MK_TRACK_DEL_1', 'MK_TRACK_MOVE_1', 'MK_TRACK_MOVE_2', 'MK_TRACK_FMT_1', 'MK_TRACK_FMT_2', 'MK_TRACK_PARA_1', 'MK_TRACK_PPR_1'] });
}

// ---------- 16 macro-enabled document (.docm) ----------
export function s16() {
  const name = '16-macros';
  const vba = fakeBytes('MK_VBA_1 Sub AutoOpen() ', 4096);
  const body = [EDIT(name), T('Macro-enabled document. Body marker MK_MACRO_BODY_1.')].join('');
  const parts = [{ path: 'word/vbaProject.bin', data: vba, ct: CT.vba }];
  const docRels = [{ id: 'rIdVba', type: REL.vbaProject, target: 'vbaProject.bin' }];
  return buildDoc({ name, title: 'Macro-enabled document', body, parts, docRels, ext: 'docm',
    main: { ct: CT.macroDocument }, markers: ['MK_VBA_1', 'MK_MACRO_BODY_1'] });
}
