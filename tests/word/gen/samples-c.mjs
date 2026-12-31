// Samples 17-24: RTL/CJK, form controls, sections, templates, SmartArt/OLE/customXml, unusual package features.
import { P, R, fld, sectPr, esc, REL, CT, XML_HEAD, NS, hdrFtrXml, inlineImage, bookmark, pPr } from './lib/ooxml.mjs';
import { buildDoc, EDIT } from './lib/doc.mjs';
import { samplePng, fakeBytes, obfuscateFont } from './lib/binary.mjs';

const T = (text, o = {}) => P(R(text), o);

// ---------- 17 RTL and CJK ----------
export function s17() {
  const name = '17-rtl';
  const ar = (t) => R(t, { rtl: true, cs: true, lang: { val: 'en-US', bidi: 'ar-SA' } });
  const he = (t) => R(t, { rtl: true, cs: true, lang: { val: 'en-US', bidi: 'he-IL' } });
  const body = [
    EDIT(name),
    P(ar('MK_RTL_AR_1 مرحباً بكم في محرر المستندات. هذه فقرة عربية لاختبار الحفظ.'), { bidi: true }),
    P(he('MK_RTL_HE_1 שלום עולם, זהו מסמך בדיקה לעורך. המשפט הזה כתוב מימין לשמאל.'), { bidi: true }),
    P(R('English before, ') + ar('العربية') + R(' middle, ') + he('עברית') + R(' and English after. MK_RTL_MIX_1'), {}),
    P(R('Mixed bidi paragraph: ', { b: true }) + ar('الكتاب على الطاولة') + R(' is the book on the table, and ') + he('הספר על השולחן') + R('.')),
    P(R('Right-to-left run inside an LTR paragraph: ') + R('MK_RTL_RUN_1 ', {}) + ar('نص عربي قصير')),
    P(R('MK_CJK_1 这是一个中文段落，用于测试编辑器的保存行为。日本語と中文が混在する文章です。', { rFontsRaw: '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="SimSun"/>', lang: { val: 'zh-CN', east: 'zh-CN' } })),
    P(R('MK_HI_1 यह एक हिन्दी अनुच्छेद है, जिसका उपयोग परीक्षण के लिए किया जाता है।', { rFontsRaw: '<w:rFonts w:cs="Mangal" w:hint="cs"/>', cs: true, lang: { val: 'hi-IN', bidi: 'hi-IN' } })),
    P(R('Thai-free and Korean: 한국어 문장입니다. MK_KO_1'), { }),
    P(R('Numbers in RTL: ') + R('١٢٣ and ٤٥٦', { rtl: true, cs: true, lang: { val: 'en-US', bidi: 'ar-SA' } }) + R(' versus 123 and 456.')),
    P(R('Right-aligned Arabic paragraph with explicit justification.', {}), { bidi: true, jc: 'both' }),
  ].join('');
  return buildDoc({ name, title: 'Right-to-left and CJK sample', body,
    markers: ['MK_RTL_AR_1', 'MK_RTL_HE_1', 'MK_RTL_MIX_1', 'MK_RTL_RUN_1', 'MK_CJK_1', 'MK_HI_1', 'MK_KO_1'] });
}

// ---------- 18 form controls ----------
export function s18() {
  const name = '18-form-controls';
  const sdtInline = (alias, tag, id, sdtType, content, mark = '') => `<w:sdt><w:sdtPr><w:alias w:val="${alias}"/><w:tag w:val="${tag}"/><w:id w:val="${id}"/>${sdtType}</w:sdtPr>`
    + `<w:sdtContent>${R(content)}</w:sdtContent></w:sdt>`;
  const checkbox = (id, marker) => `<w:sdt><w:sdtPr><w:alias w:val="Checkbox"/><w:tag w:val="${marker}"/><w:id w:val="${id}"/>`
    + `<w14:checkbox><w14:checked w14:val="1"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox></w:sdtPr>`
    + `<w:sdtContent><w:r><w:rPr><w:rFonts w:ascii="MS Gothic" w:eastAsia="MS Gothic" w:hAnsi="MS Gothic"/></w:rPr><w:t>\u2612</w:t></w:r></w:sdtContent></w:sdt>`;
  const legacyText = (n, def) => `<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="${n}"/><w:enabled/><w:calcOnExit w:val="0"/><w:textInput><w:default w:val="${def}"/></w:textInput></w:ffData></w:fldChar></w:r>`
    + `<w:r><w:instrText xml:space="preserve"> FORMTEXT </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>`
    + `<w:r><w:t>${esc(def)}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
  const legacyCheck = (n, checked) => `<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="${n}"/><w:enabled/><w:calcOnExit w:val="0"/><w:checkBox><w:sizeAuto/><w:default w:val="0"/>${checked ? '<w:checked/>' : ''}</w:checkBox></w:ffData></w:fldChar></w:r>`
    + `<w:r><w:instrText xml:space="preserve"> FORMCHECKBOX </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
  const items = (list) => list.map(([d, v]) => `<w:listItem w:displayText="${esc(d)}" w:value="${esc(v)}"/>`).join('');
  const body = [
    EDIT(name),
    P(R('Plain text control: ') + sdtInline('Full name', 'fullName', 1001, '<w:text/>', 'MK_FORM_TEXT_1 Ada Lovelace')),
    P(R('Rich text control, block level:')),
    `<w:sdt><w:sdtPr><w:alias w:val="Notes"/><w:tag w:val="notes"/><w:id w:val="1002"/></w:sdtPr><w:sdtContent>`
      + P(R('MK_FORM_RICH_1 ', { b: true }) + R('Rich text with ') + R('bold', { b: true }) + R(' and ') + R('italic', { i: true }) + R(' content.'))
      + P(R('Second paragraph inside the rich text control.')) + `</w:sdtContent></w:sdt>`,
    P(R('Checkbox control (w14): ') + checkbox(1003, 'MK_FORM_CHECK_1') + R(' MK_FORM_CHECK_1 accepted terms')),
    P(R('Drop-down list: ') + `<w:sdt><w:sdtPr><w:alias w:val="Department"/><w:tag w:val="dept"/><w:id w:val="1004"/><w:dropDownList><w:listItem w:displayText="Choose an item." w:value=""/>${items([['Engineering', 'eng'], ['MK_FORM_DROP_1 Finance', 'fin'], ['Design', 'des']])}</w:dropDownList></w:sdtPr>`
      + `<w:sdtContent>${R('MK_FORM_DROP_1 Finance')}</w:sdtContent></w:sdt>`),
    P(R('Combo box: ') + `<w:sdt><w:sdtPr><w:alias w:val="Region"/><w:tag w:val="region"/><w:id w:val="1005"/><w:comboBox><w:listItem w:displayText="MK_FORM_COMBO_1 North" w:value="n"/>${items([['South', 's'], ['East', 'e']])}</w:comboBox></w:sdtPr>`
      + `<w:sdtContent>${R('MK_FORM_COMBO_1 Custom entry')}</w:sdtContent></w:sdt>`),
    P(R('Date picker: ') + `<w:sdt><w:sdtPr><w:alias w:val="Start date"/><w:tag w:val="startDate"/><w:id w:val="1006"/><w:date w:fullDate="2026-01-15T00:00:00Z"><w:dateFormat w:val="d MMMM yyyy"/><w:lid w:val="en-US"/><w:storeMappedDataAs w:val="dateTime"/><w:calendar w:val="gregorian"/></w:date></w:sdtPr>`
      + `<w:sdtContent>${R('15 January 2026 MK_FORM_DATE_1')}</w:sdtContent></w:sdt>`),
    P(R('Legacy text field (FORMTEXT): ') + legacyText('Text1', 'MK_LEGACY_TEXT_1 typed value')),
    P(R('Legacy checkbox (FORMCHECKBOX): ') + legacyCheck('Check1', true) + R(' MK_LEGACY_CHECK_1 checked box')),
    P(R('Legacy unchecked box: ') + legacyCheck('Check2', false) + R(' second option')),
  ].join('');
  return buildDoc({ name, title: 'Form controls sample', body,
    markers: ['MK_FORM_TEXT_1', 'MK_FORM_RICH_1', 'MK_FORM_CHECK_1', 'MK_FORM_DROP_1', 'MK_FORM_COMBO_1', 'MK_FORM_DATE_1', 'MK_LEGACY_TEXT_1', 'MK_LEGACY_CHECK_1'] });
}

// ---------- 19 sections ----------
export function s19() {
  const name = '19-sections';
  const sect1 = sectPr({ pgNumType: { fmt: 'lowerRoman', start: 1 }, type: 'nextPage' });
  const sect2 = sectPr({ pgSz: { w: 15840, h: 12240, orient: 'landscape' }, mar: { top: 720, bottom: 720, left: 720, right: 720 }, pgNumType: { fmt: 'decimal', start: 1 }, type: 'nextPage' });
  const sect3 = sectPr({ cols: { num: 2, space: 720, sep: true }, type: 'continuous', pgNumType: { fmt: 'decimal' } });
  const finalSect = sectPr({ mar: { top: 1800, bottom: 1440, left: 2160, right: 1080 }, pgNumType: { fmt: 'upperRoman', start: 5 }, type: 'nextPage' });
  const lorem = 'Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. Ut enim ad minim veniam, quis nostrud exercitation ullamco laboris. ';
  const body = [
    EDIT(name),
    P(R('MK_SECTION_1 Section one, portrait, lower-roman page numbers. ' + lorem.repeat(3)), { sectPr: sect1 }),
    P(R('MK_SECTION_2 Section two, landscape with narrow margins and decimal page numbers. ' + lorem.repeat(4)), { sectPr: sect2 }),
    P(R('MK_SECTION_3 Section three, two equal columns with a separator line, continuous. ' + lorem.repeat(8))),
    P(R(lorem.repeat(6))),
    P(R('Column text continues. ' + lorem.repeat(4)), { sectPr: sect3 }),
    P(R('MK_SECTION_4 Section four, portrait, different left margin and upper-roman page numbers starting at V. ' + lorem.repeat(3))),
  ].join('');
  return buildDoc({ name, title: 'Sections sample', body, sect: finalSect, markers: ['MK_SECTION_1', 'MK_SECTION_2', 'MK_SECTION_3', 'MK_SECTION_4'] });
}

// ---------- 20 template.dotx ----------
export function s20() {
  const name = '20-template';
  const body = [
    EDIT(name),
    T('Template body with a placeholder: [Client name]. Marker MK_TEMPLATE_1.'),
    T('Second paragraph of the template. Replace the bracketed fields before use.'),
  ].join('');
  return buildDoc({ name, title: 'Template sample', body, ext: 'dotx', main: { ct: CT.template }, markers: ['MK_TEMPLATE_1'] });
}

// ---------- 21 template-macros.dotm ----------
export function s21() {
  const name = '21-template-macros';
  const vba = fakeBytes('MK_VBA_TEMPLATE_1 Sub NewMacros() ', 4096);
  const body = [EDIT(name), T('Macro-enabled template body. Marker MK_TEMPLATE_MACRO_1.')].join('');
  return buildDoc({ name, title: 'Macro-enabled template sample', body, ext: 'dotm', main: { ct: CT.macroTemplate },
    parts: [{ path: 'word/vbaProject.bin', data: vba, ct: CT.vba }],
    docRels: [{ id: 'rIdVba', type: REL.vbaProject, target: 'vbaProject.bin' }],
    markers: ['MK_VBA_TEMPLATE_1', 'MK_TEMPLATE_MACRO_1'] });
}

// ---------- 22 SmartArt, OLE, customXml ----------
const g = (n) => `{5A1E0000-0000-4000-8000-${String(n).padStart(12, '0')}}`;
const emptyT = '<dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></dgm:t>';
function diagramParts() {
  const doc = g(1);
  const nodeIds = [g(2), g(3), g(4)];
  const cx = [g(11), g(12), g(13)];
  const par = [g(21), g(22), g(23)];
  const sib = [g(31), g(32), g(33)];
  const labels = ['MK_SMARTART_1 Step one', 'Step two', 'Step three'];
  let pts = `<dgm:pt modelId="${doc}" type="doc"><dgm:prSet loTypeId="urn:microsoft.com/office/officeart/2005/8/layout/default" loCatId="list" qsTypeId="urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1" qsCatId="simple" csTypeId="urn:microsoft.com/office/officeart/2005/8/colors/accent1_2" csCatId="accent1" phldr="0"/><dgm:spPr/>${emptyT}</dgm:pt>`;
  labels.forEach((t, i) => {
    pts += `<dgm:pt modelId="${nodeIds[i]}"><dgm:prSet phldrT="[Text]"/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${esc(t)}</a:t></a:r></a:p></dgm:t></dgm:pt>`;
    pts += `<dgm:pt modelId="${par[i]}" type="parTrans" cxnId="${cx[i]}"><dgm:prSet/><dgm:spPr/>${emptyT}</dgm:pt>`;
    pts += `<dgm:pt modelId="${sib[i]}" type="sibTrans" cxnId="${cx[i]}"><dgm:prSet/><dgm:spPr/>${emptyT}</dgm:pt>`;
  });
  const cxns = nodeIds.map((n, i) => `<dgm:cxn modelId="${cx[i]}" srcId="${doc}" destId="${n}" srcOrd="${i}" destOrd="0" parTransId="${par[i]}" sibTransId="${sib[i]}"/>`).join('');
  const data = `${XML_HEAD}<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">`
    + `<dgm:ptLst>${pts}</dgm:ptLst><dgm:cxnLst>${cxns}</dgm:cxnLst><dgm:bg/><dgm:whole/>`
    + `<dgm:extLst><a:ext uri="http://schemas.microsoft.com/office/drawing/2008/diagram"><dsp:dataModelExt xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" relId="rIdDgmDrawing" minVer="http://schemas.openxmlformats.org/drawingml/2006/diagram"/></a:ext></dgm:extLst></dgm:dataModel>`;
  const shapes = labels.map((t, i) => `<dsp:sp modelId="${g(50 + i)}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr>`
    + `<dsp:spPr><a:xfrm><a:off x="${i * 1893200}" y="164400"/><a:ext cx="1800000" cy="1500000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`
    + `<a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:ln w="12700"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:ln></dsp:spPr>`
    + `<dsp:txBody><a:bodyPr spcFirstLastPara="0" vert="horz" wrap="square" lIns="68580" tIns="68580" rIns="68580" bIns="68580" anchor="ctr" anchorCtr="0"><a:noAutofit/></a:bodyPr><a:lstStyle/>`
    + `<a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1100"/><a:t>${esc(t)}</a:t></a:r></a:p></dsp:txBody></dsp:sp>`).join('');
  const drawing = `${XML_HEAD}<dsp:drawing xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">`
    + `<dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>${shapes}</dsp:spTree></dsp:drawing>`;
  const layout = `${XML_HEAD}<dgm:layoutDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" uniqueId="urn:microsoft.com/office/officeart/2005/8/layout/default">`
    + `<dgm:title val=""/><dgm:desc val=""/><dgm:catLst><dgm:cat type="list" pri="400"/></dgm:catLst>`
    + `<dgm:layoutNode name="diagram"><dgm:varLst><dgm:dir/><dgm:resizeHandles val="exact"/></dgm:varLst>`
    + `<dgm:alg type="snake"><dgm:param type="grDir" val="tL"/></dgm:alg><dgm:shape r:blip=""><dgm:adjLst/></dgm:shape><dgm:presOf/>`
    + `<dgm:constrLst><dgm:constr type="w" for="ch" forName="node" refType="w"/><dgm:constr type="h" for="ch" forName="node" refType="w" refFor="ch" refForName="node" fact="0.6"/></dgm:constrLst><dgm:ruleLst/>`
    + `<dgm:forEach name="Name0" axis="ch" ptType="node"><dgm:layoutNode name="node"><dgm:varLst><dgm:bulletEnabled val="1"/></dgm:varLst><dgm:alg type="tx"/><dgm:shape type="rect" r:blip=""><dgm:adjLst/></dgm:shape><dgm:presOf axis="desOrSelf" ptType="node"/><dgm:constrLst><dgm:constr type="tMarg" refType="primFontSz" fact="0.3"/></dgm:constrLst><dgm:ruleLst><dgm:rule type="primFontSz" val="5" fact="NaN" max="NaN"/></dgm:ruleLst></dgm:layoutNode></dgm:forEach>`
    + `</dgm:layoutNode></dgm:layoutDef>`;
  const quick = `${XML_HEAD}<dgm:styleDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" uniqueId="urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1">`
    + `<dgm:title val=""/><dgm:desc val=""/><dgm:catLst><dgm:cat type="simple" pri="10100"/></dgm:catLst>`
    + `<dgm:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></dgm:scene3d>`
    + `<dgm:styleLbl name="node1"><dgm:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></dgm:scene3d><dgm:sp3d/><dgm:txPr/>`
    + `<dgm:style><a:lnRef idx="2"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef><a:fillRef idx="1"><a:scrgbClr r="0" g="0" b="0"/></a:fillRef><a:effectRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></dgm:style></dgm:styleLbl></dgm:styleDef>`;
  const colors = `${XML_HEAD}<dgm:colorsDef xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" uniqueId="urn:microsoft.com/office/officeart/2005/8/colors/accent1_2">`
    + `<dgm:title val=""/><dgm:desc val=""/><dgm:catLst><dgm:cat type="accent1" pri="11200"/></dgm:catLst>`
    + `<dgm:styleLbl name="node1"><dgm:fillClrLst meth="repeat"><a:schemeClr val="accent1"/></dgm:fillClrLst><dgm:linClrLst meth="repeat"><a:schemeClr val="lt1"/></dgm:linClrLst>`
    + `<dgm:effectClrLst/><dgm:txLinClrLst/><dgm:txFillClrLst meth="repeat"><a:schemeClr val="lt1"/></dgm:txFillClrLst><dgm:txEffectClrLst/></dgm:styleLbl></dgm:colorsDef>`;
  return { data, layout, quick, colors, drawing };
}

export function s22() {
  const name = '22-smartart-ole';
  const dg = diagramParts();
  const oleBytes = fakeBytes('MK_OLE_1 embedded package bytes ', 2048);
  const logo = samplePng('logo', 100, 60);
  const customId = '{7C3B2A10-4F5E-4D6C-8B9A-0A1B2C3D4E5F}';
  const customXml = `${XML_HEAD}<root xmlns="urn:opendeck:test:bound"><customerName>MK_CUSTOMXML_1 Contoso Test Ltd</customerName></root>`;
  const itemProps = `${XML_HEAD}<ds:datastoreItem ds:itemID="${customId}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="urn:opendeck:test:bound"/></ds:schemaRefs></ds:datastoreItem>`;
  const diagramFrame = `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="5486400" cy="1828800"/><wp:effectExtent l="0" t="0" r="0" b="0"/>`
    + `<wp:docPr id="301" name="Diagram 1" descr="Three step process diagram"/><wp:cNvGraphicFramePr/>`
    + `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" r:dm="rIdDgmData" r:lo="rIdDgmLayout" r:qs="rIdDgmQs" r:cs="rIdDgmColors"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
  const oleRun = `<w:r><w:object w:dxaOrig="2160" w:dyaOrig="1440"><v:shape id="_x0000_i1025" style="width:108pt;height:72pt" o:ole="" type="#_x0000_t75">`
    + `<v:imagedata r:id="rIdOleImg" o:title="MK_OLE_1 preview"/></v:shape>`
    + `<o:OLEObject Type="Embed" ProgID="Package" ShapeID="_x0000_i1025" DrawAspect="Content" ObjectID="_1000000001" r:id="rIdOle1"/></w:object></w:r>`;
  const sdtBound = `<w:sdt><w:sdtPr><w:alias w:val="Customer"/><w:tag w:val="customerName"/><w:id w:val="3001"/>`
    + `<w:dataBinding w:prefixMappings="xmlns:ns0='urn:opendeck:test:bound'" w:xpath="/ns0:root[1]/ns0:customerName[1]" w:storeItemID="${customId}"/><w:text/></w:sdtPr>`
    + `<w:sdtContent>${R('MK_CUSTOMXML_1 Contoso Test Ltd')}</w:sdtContent></w:sdt>`;
  const body = [
    EDIT(name),
    T('SmartArt diagram (graphic frame with data, layout, quick style and colours parts):'),
    P(diagramFrame),
    T('Embedded OLE object (package) with VML preview image:'),
    P(oleRun + R(' MK_OLE_1 MK_OLE_CAPTION_1 caption for the embedded object.')),
    P(R('Data-bound content control: ') + sdtBound),
  ].join('');
  const parts = [
    { path: 'word/diagrams/data1.xml', data: dg.data, ct: CT.diagramData, rel: { type: REL.diagramData, id: 'rIdDgmData', target: 'diagrams/data1.xml' } },
    { path: 'word/diagrams/layout1.xml', data: dg.layout, ct: CT.diagramLayout, rel: { type: REL.diagramLayout, id: 'rIdDgmLayout', target: 'diagrams/layout1.xml' } },
    { path: 'word/diagrams/quickStyle1.xml', data: dg.quick, ct: CT.diagramStyle, rel: { type: REL.diagramQuickStyle, id: 'rIdDgmQs', target: 'diagrams/quickStyle1.xml' } },
    { path: 'word/diagrams/colors1.xml', data: dg.colors, ct: CT.diagramColors, rel: { type: REL.diagramColors, id: 'rIdDgmColors', target: 'diagrams/colors1.xml' } },
    { path: 'word/diagrams/drawing1.xml', data: dg.drawing, ct: 'application/vnd.ms-office.drawingml.diagramDrawing+xml', rel: { type: 'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing', id: 'rIdDgmDrawing', target: 'diagrams/drawing1.xml' } },
    { path: 'word/embeddings/oleObject1.bin', data: oleBytes, ct: CT.oleBin, rel: { type: REL.oleObject, id: 'rIdOle1', target: 'embeddings/oleObject1.bin' } },
    { path: 'word/media/image1.png', data: logo, ct: CT.png, rel: { type: REL.image, id: 'rIdOleImg', target: 'media/image1.png' } },
    { path: 'customXml/item1.xml', data: customXml, partRels: [{ id: 'rId1', type: REL.customXmlProps, target: 'itemProps1.xml' }] },
    { path: 'customXml/itemProps1.xml', data: itemProps, ct: CT.customXmlProps },
  ];
  // customXml item lives at package root, so the relationship from the document uses ../
  const docRels = [{ id: 'rIdCustomXml', type: REL.customXml, target: '../customXml/item1.xml' }];
  return buildDoc({ name, title: 'SmartArt, OLE and customXml sample', body, parts, docRels,
    markers: ['MK_SMARTART_1', 'MK_OLE_1', 'MK_OLE_CAPTION_1', 'MK_CUSTOMXML_1'] });
}

// ---------- 23 resume ----------
export function s23() {
  const name = '23-resume';
  const NAVY = '1F3864';
  const numbering = (() => {
    const lvl = (i, left) => `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="\u2022"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${left}" w:hanging="216"/></w:pPr><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr></w:lvl>`;
    return `${XML_HEAD}<w:numbering ${NS}><w:abstractNum w:abstractNumId="0"><w:nsid w:val="2D4E0001"/><w:multiLevelType w:val="hybridMultilevel"/>${lvl(0, 284)}${lvl(1, 568)}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
  })();
  const side = (x) => P(R(x, { color: 'FFFFFF', sz: 10 }), { spacing: { after: 60 } });
  const sideH = (x) => P(R(x.toUpperCase(), { b: true, color: 'BDD7EE', sz: 10, spacing: 10 }), { spacing: { before: 200, after: 80 }, pBdr: '<w:bottom w:val="single" w:sz="6" w:space="1" w:color="BDD7EE"/>' });
  const sideBullet = (x) => P(R(x, { color: 'FFFFFF', sz: 10 }), { pStyle: 'ListParagraph', numPr: { numId: 1, ilvl: 0 }, spacing: { after: 40 }, ind: { left: 284, hanging: 216 } });
  const link = (rid, text, mark) => `<w:hyperlink r:id="${rid}" w:history="1"><w:r><w:rPr><w:color w:val="BDD7EE"/><w:sz w:val="20"/><w:u w:val="single"/></w:rPr><w:t xml:space="preserve">${esc(text)}</w:t></w:r></w:hyperlink>`;
  const leftCell = [
    sideH('Contact'),
    side('Ada Lovelace, London'),
    side('+44 20 0000 0000'),
    P(link('rIdMail', 'ada@example.com')),
    P(link('rIdGit', 'MK_RESUME_LINK_1 github.com/example/ada'), { spacing: { after: 60 } }),
    sideH('Skills'),
    sideBullet('MK_RESUME_BULLET_1 Analytical engines'),
    sideBullet('Algorithms and notes'),
    sideBullet('Technical writing'),
    sideBullet('Mathematics'),
    sideH('Languages'),
    side('English (native)'),
    side('French (professional)'),
  ].join('');
  const dated = (title, dates) => P(R(title, { b: true }) + R('\t' + dates), { tabs: [{ val: 'right', pos: 5900 }], spacing: { before: 120, after: 0 } });
  const mainH = (x) => P(R(x.toUpperCase(), { b: true, color: NAVY, sz: 11, spacing: 10 }), { spacing: { before: 240, after: 80 }, pBdr: `<w:bottom w:val="single" w:sz="8" w:space="1" w:color="${NAVY}"/>` });
  const bullet = (x) => P(R(x, { sz: 10 }), { pStyle: 'ListParagraph', numPr: { numId: 1, ilvl: 0 }, spacing: { after: 40 }, ind: { left: 284, hanging: 216 } });
  const mainCell = [
    P(R('Ada Lovelace', { b: true, sz: 26, color: NAVY, font: 'Georgia' }), { spacing: { after: 40 } }),
    P(R('Analyst and writer on computing machines', { i: true, sz: 11, color: '595959' }), { spacing: { after: 120 } }),
    mainH('Summary'),
    P(R('Mathematician focused on analytical engines and their notation. Writes clear documentation and enjoys building small tools that make complex work legible.', { sz: 10 })),
    mainH('Experience'),
    dated('Senior Analyst, Analytical Engine Society', 'Jan 2022 – Present'),
    P(R('Acme Research Ltd', { i: true, sz: 10 }), { spacing: { after: 40 } }),
    bullet('Led a documentation project covering four notation systems.'),
    bullet('MK_RESUME_BULLET_2 Reduced onboarding time for new analysts by half.'),
    dated('Technical Writer, Engine Notes Group', 'Mar 2018 – Dec 2021'),
    P(R('Notes Collective', { i: true, sz: 10 }), { spacing: { after: 40 } }),
    bullet('Edited a quarterly journal of algorithmic methods.'),
    bullet('Built a review checklist adopted by three publishers.'),
    mainH('Education'),
    dated('MSc, Applied Mathematics', '2016 – 2018'),
    P(R('University of Example', { i: true, sz: 10 })),
    mainH('Projects'),
    P(R('Open notation toolkit ', { b: true, sz: 10 }) + R('— ', { sz: 10 }) + `<w:hyperlink r:id="rIdProj" w:history="1"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/><w:sz w:val="20"/></w:rPr><w:t>project repository</w:t></w:r></w:hyperlink>`),
  ].join('');
  const layout = `<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/><w:tblBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/><w:insideH w:val="nil"/><w:insideV w:val="nil"/></w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar><w:tblLook w:val="0000" w:firstRow="0" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/><w:tblCaption w:val="Resume layout"/></w:tblPr>`
    + `<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="6360"/></w:tblGrid>`
    + `<w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="${NAVY}"/><w:tcMar><w:top w:w="240" w:type="dxa"/><w:left w:w="200" w:type="dxa"/><w:right w:w="200" w:type="dxa"/></w:tcMar></w:tcPr>${leftCell}<w:p/></w:tc>`
    + `<w:tc><w:tcPr><w:tcW w:w="6360" w:type="dxa"/><w:tcMar><w:left w:w="360" w:type="dxa"/></w:tcMar></w:tcPr>${mainCell}</w:tc></w:tr></w:tbl>`;
  const rels = [
    { id: 'rIdMail', type: REL.hyperlink, target: 'mailto:ada@example.com', external: true },
    { id: 'rIdGit', type: REL.hyperlink, target: 'https://github.com/example/ada', external: true },
    { id: 'rIdProj', type: REL.hyperlink, target: 'https://example.com/notation-toolkit', external: true },
  ];
  const body = [EDIT(name), layout, P('')].join('');
  return buildDoc({ name, title: 'Resume sample', body, docRels: rels,
    parts: [{ path: 'word/numbering.xml', data: numbering, ct: CT.numbering, rel: { type: REL.numbering, id: 'rIdNum' } }],
    markers: ['MK_RESUME_LINK_1', 'MK_RESUME_BULLET_1', 'MK_RESUME_BULLET_2'] });
}

// ---------- 24 unusual package features ----------
export function s24() {
  const name = '24-unusual';
  const span = bookmark(20, 'SpanBookmark1', '');
  const fontGuid = '{4F2A9C10-7B3E-4D58-9A61-2C8E5B7D0F34}';
  const fontBytes = new Uint8Array(512);
  for (let i = 0; i < fontBytes.length; i++) fontBytes[i] = (i * 53 + 7) & 0xff;
  fontBytes.set(new TextEncoder().encode('MK_FONT_1 obfuscated font payload'), 64);
  const fontData = obfuscateFont(fontBytes, fontGuid);
  const fontTable = `${XML_HEAD}<w:fonts ${NS}>`
    + `<w:font w:name="Calibri"><w:panose1 w:val="020F0502020204030204"/><w:charset w:val="00"/><w:family w:val="swiss"/><w:pitch w:val="variable"/></w:font>`
    + `<w:font w:name="OpendeckTestFont"><w:panose1 w:val="00000000000000000000"/><w:charset w:val="00"/><w:family w:val="auto"/><w:pitch w:val="variable"/><w:embedRegular r:id="rIdFont1" w:fontKey="${fontGuid}"/></w:font></w:fonts>`;
  const glossary = `${XML_HEAD}<w:glossaryDocument ${NS}><w:docParts><w:docPart><w:docPartPr><w:name w:val="MK_GLOSSARY_1 Boilerplate"/><w:category><w:name w:val="General"/><w:gallery w:val="autoTxt"/></w:category><w:types><w:type w:val="bbPlcHdr"/></w:types><w:behaviors><w:behavior w:val="content"/></w:behaviors><w:guid w:val="{0B7D1C22-3A4E-4F5B-8C6D-7E8F9A0B1C2D}"/></w:docPartPr><w:docPartBody><w:p><w:r><w:t>Boilerplate text stored in the glossary part.</w:t></w:r></w:p></w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>`;
  const custom = `${XML_HEAD}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">`
    + `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="ProjectCode"><vt:lpwstr>MK_CUSTOM_1</vt:lpwstr></property>`
    + `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="3" name="Reviewed"><vt:bool>true</vt:bool></property></Properties>`;
  const altHtml = `<html><head><meta charset="utf-8"><title>chunk</title></head><body><p>MK_ALTCHUNK_1 paragraph inserted from an altChunk HTML part.</p></body></html>`;
  const body = [
    EDIT(name),
    `<w:p>${R('Bookmark starts here ')}<w:bookmarkStart w:id="20" w:name="SpanBookmark1"/>${R('and spans several paragraphs.')}</w:p>`,
    T('Middle paragraph inside the bookmark span.'),
    `<w:p>${R('Bookmark ends in this paragraph. MK_SPAN_BM_1 ')}<w:bookmarkEnd w:id="20"/></w:p>`,
    `<w:p>${R('Permission range: ')}<w:permStart w:id="5001" w:edGrp="everyone"/>${R('MK_PERM_1 this text is editable by everyone.')}<w:permEnd w:id="5001"/></w:p>`,
    `<w:p>${R('Ignorable extension element: ')}<x1:hint>MK_IGNORABLE_1 hidden from consumers that do not know x1</x1:hint></w:p>`,
    T('Document property custom.xml carries a ProjectCode value (MK_CUSTOM_1 in docProps/custom.xml).'),
    T('Font table embeds an obfuscated font part named OpendeckTestFont (MK_FONT_1).'),
    `<w:p>${R('Glossary part present with MK_GLOSSARY_1 docPart name.')}</w:p>`,
    `<w:altChunk r:id="rIdAlt1"/>`,
    T('Trailing paragraph after the altChunk.'),
  ].join('');
  const parts = [
    { path: 'word/fontTable.xml', data: fontTable, ct: CT.fontTable, rel: { type: REL.fontTable, id: 'rIdFontTable' }, partRels: [{ id: 'rIdFont1', type: REL.font, target: 'fonts/font1.odttf' }] },
    { path: 'word/fonts/font1.odttf', data: fontData, ct: CT.odttf },
    { path: 'word/glossary/document.xml', data: glossary, ct: CT.glossary, rel: { type: REL.glossary, id: 'rIdGloss', target: 'glossary/document.xml' } },
    { path: 'word/altChunk1.html', data: altHtml, ct: CT.html, rel: { type: REL.aFChunk, id: 'rIdAlt1', target: 'altChunk1.html' } },
    { path: 'docProps/custom.xml', data: custom, ct: CT.customProps, rel: { root: true, type: REL.customProps, id: 'rIdCustom', target: 'docProps/custom.xml' } },
  ];
  return buildDoc({ name, title: 'Unusual package features', body, parts,
    extraNs: 'xmlns:x1="urn:opendeck:test:ignorable"', ignorable: 'x1',
    settingsOpts: { documentProtection: '<w:documentProtection w:edit="readOnly" w:enforcement="0"/>' },
    markers: ['MK_SPAN_BM_1', 'MK_PERM_1', 'MK_IGNORABLE_1', 'MK_CUSTOM_1', 'MK_FONT_1', 'MK_GLOSSARY_1', 'MK_ALTCHUNK_1'] });
}
