import JSZip from 'jszip'

// A blank Word document, built here on demand (the Word screen loads it with import(), so
// it stays out of the main bundle). It holds what Word writes for a new document: the
// Normal, heading, title and list styles, a theme, and settings for Word 2013 and later.
// No author name is written anywhere.

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const CT = 'application/vnd.openxmlformats-officedocument'

/** Letter for the United States, Canada (English and French) and Mexico (Spanish); A4 elsewhere. */
const LETTER = new Set(['en-us', 'en-ca', 'es-mx', 'fr-ca'])

/** The page size for a language tag such as "en-US": Letter or A4. */
export function paperFor(locale: string): { width: number; height: number } {
  return LETTER.has(locale.toLowerCase()) ? { width: 12240, height: 15840 } : { width: 11906, height: 16838 }
}

/** The bytes of a new, empty document. Sizes are in twips (1/20 pt); the page follows the locale. */
export async function blankWord(locale: string = navigator.language || 'en-US'): Promise<ArrayBuffer> {
  const zip = new JSZip()
  const paper = paperFor(locale)
  const lang = /^[A-Za-z]{2,3}(-[A-Za-z0-9]{2,8})*$/.test(locale) ? locale : 'en-US'
  zip.file('[Content_Types].xml', contentTypes())
  zip.file('_rels/.rels', XML + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
    + `<Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/>`
    + `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>`
    + `<Relationship Id="rId3" Type="${REL}/extended-properties" Target="docProps/app.xml"/></Relationships>`)
  zip.file('docProps/core.xml', coreXml())
  zip.file('docProps/app.xml', XML + `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">`
    + `<Template>Normal.dotm</Template><TotalTime>0</TotalTime><Pages>1</Pages><Words>0</Words><Application>Opendeck</Application>`
    + `<DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop><LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc>`
    + `<HyperlinksChanged>false</HyperlinksChanged></Properties>`)
  zip.file('word/document.xml', XML + `<w:document ${W}><w:body><w:p/>`
    + `<w:sectPr><w:pgSz w:w="${paper.width}" w:h="${paper.height}"/>`
    + `<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>`
    + `<w:cols w:space="720"/><w:docGrid w:linePitch="360"/></w:sectPr></w:body></w:document>`)
  zip.file('word/_rels/document.xml.rels', XML + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
    + `<Relationship Id="rId1" Type="${REL}/styles" Target="styles.xml"/>`
    + `<Relationship Id="rId2" Type="${REL}/settings" Target="settings.xml"/>`
    + `<Relationship Id="rId3" Type="${REL}/webSettings" Target="webSettings.xml"/>`
    + `<Relationship Id="rId4" Type="${REL}/fontTable" Target="fontTable.xml"/>`
    + `<Relationship Id="rId5" Type="${REL}/theme" Target="theme/theme1.xml"/></Relationships>`)
  zip.file('word/styles.xml', stylesXml(lang))
  zip.file('word/settings.xml', settingsXml(lang))
  zip.file('word/webSettings.xml', XML + `<w:webSettings ${W}><w:optimizeForBrowser/><w:allowPNG/></w:webSettings>`)
  zip.file('word/fontTable.xml', XML + `<w:fonts ${W}>`
    + `<w:font w:name="Calibri"><w:panose1 w:val="020F0502020204030204"/><w:charset w:val="00"/><w:family w:val="swiss"/><w:pitch w:val="variable"/></w:font>`
    + `<w:font w:name="Times New Roman"><w:panose1 w:val="02020603050405020304"/><w:charset w:val="00"/><w:family w:val="roman"/><w:pitch w:val="variable"/></w:font>`
    + `</w:fonts>`)
  zip.file('word/theme/theme1.xml', themeXml())
  return await zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' })
}

function contentTypes(): string {
  const override = (part: string, type: string) => `<Override PartName="${part}" ContentType="${type}"/>`
  return XML + `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
    + `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>`
    + `<Default Extension="xml" ContentType="application/xml"/>`
    + override('/word/document.xml', `${CT}.wordprocessingml.document.main+xml`)
    + override('/word/styles.xml', `${CT}.wordprocessingml.styles+xml`)
    + override('/word/settings.xml', `${CT}.wordprocessingml.settings+xml`)
    + override('/word/webSettings.xml', `${CT}.wordprocessingml.webSettings+xml`)
    + override('/word/fontTable.xml', `${CT}.wordprocessingml.fontTable+xml`)
    + override('/word/theme/theme1.xml', `${CT}.theme+xml`)
    + override('/docProps/core.xml', 'application/vnd.openxmlformats-package.core-properties+xml')
    + override('/docProps/app.xml', `${CT}.extended-properties+xml`)
    + `</Types>`
}

function coreXml(): string {
  const now = new Date().toISOString().replace(/\.\d{3}Z$/, 'Z')
  return XML + `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">`
    + `<dc:title></dc:title><cp:revision>1</cp:revision>`
    + `<dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`
}

function settingsXml(lang: string): string {
  const compat = (name: string, value: string) => `<w:compatSetting w:name="${name}" w:uri="http://schemas.microsoft.com/office/word" w:val="${value}"/>`
  return XML + `<w:settings ${W}><w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/>`
    + `<w:characterSpacingControl w:val="doNotCompress"/>`
    + `<w:compat>${compat('compatibilityMode', '15')}${compat('overrideTableStyleFontSizeAndJustification', '1')}`
    + `${compat('enableOpenTypeFeatures', '1')}${compat('doNotFlipMirrorIndents', '1')}${compat('differentiateMultirowTableHeaders', '1')}</w:compat>`
    + `<w:themeFontLang w:val="${lang}"/>`
    + `<w:clrSchemeMapping w:bg1="light1" w:t1="dark1" w:bg2="light2" w:t2="dark2" w:accent1="accent1" w:accent2="accent2" w:accent3="accent3" w:accent4="accent4" w:accent5="accent5" w:accent6="accent6" w:hyperlink="hyperlink" w:followedHyperlink="followedHyperlink"/>`
    + `<w:decimalSymbol w:val="."/><w:listSeparator w:val=","/></w:settings>`
}

/** One paragraph or character style. `inner` is the pPr or rPr content, in schema order. */
function style(type: 'paragraph' | 'character' | 'table', id: string, name: string, o: {
  base?: string; next?: string; ui?: number; qf?: boolean; semi?: boolean; def?: boolean; p?: string; r?: string; t?: string
} = {}): string {
  const attrs = `w:type="${type}"${o.def ? ' w:default="1"' : ''} w:styleId="${id}"`
  return `<w:style ${attrs}><w:name w:val="${name}"/>`
    + (o.base ? `<w:basedOn w:val="${o.base}"/>` : '')
    + (o.next ? `<w:next w:val="${o.next}"/>` : '')
    + (o.ui !== undefined ? `<w:uiPriority w:val="${o.ui}"/>` : '')
    + (o.semi ? '<w:semiHidden/><w:unhideWhenUsed/>' : '')
    + (o.qf ? '<w:qFormat/>' : '')
    + (o.p ? `<w:pPr>${o.p}</w:pPr>` : '')
    + (o.r ? `<w:rPr>${o.r}</w:rPr>` : '')
    + (o.t ? `<w:tblPr>${o.t}</w:tblPr>` : '')
    + `</w:style>`
}

const HEADING_COLOR = '<w:color w:val="2F5496" w:themeColor="accent1" w:themeShade="BF"/>'

function stylesXml(lang: string): string {
  const styles = [
    style('paragraph', 'Normal', 'Normal', { def: true, qf: true }),
    style('character', 'DefaultParagraphFont', 'Default Paragraph Font', { def: true, ui: 1, semi: true }),
    style('table', 'TableNormal', 'Normal Table', {
      def: true, ui: 99, semi: true,
      t: '<w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar>',
    }),
    style('paragraph', 'Heading1', 'heading 1', {
      base: 'Normal', next: 'Normal', ui: 9, qf: true,
      p: '<w:keepNext/><w:keepLines/><w:spacing w:before="240" w:after="0"/><w:outlineLvl w:val="0"/>',
      r: `<w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia" w:cstheme="majorBidi"/>${HEADING_COLOR}<w:sz w:val="32"/><w:szCs w:val="32"/>`,
    }),
    style('paragraph', 'Heading2', 'heading 2', {
      base: 'Normal', next: 'Normal', ui: 9, semi: true, qf: true,
      p: '<w:keepNext/><w:keepLines/><w:spacing w:before="40" w:after="0"/><w:outlineLvl w:val="1"/>',
      r: `<w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia" w:cstheme="majorBidi"/>${HEADING_COLOR}<w:sz w:val="26"/><w:szCs w:val="26"/>`,
    }),
    style('paragraph', 'Heading3', 'heading 3', {
      base: 'Normal', next: 'Normal', ui: 9, semi: true, qf: true,
      p: '<w:keepNext/><w:keepLines/><w:spacing w:before="40" w:after="0"/><w:outlineLvl w:val="2"/>',
      r: `<w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia" w:cstheme="majorBidi"/><w:color w:val="1F3763" w:themeColor="accent1" w:themeShade="7F"/><w:sz w:val="24"/><w:szCs w:val="24"/>`,
    }),
    style('paragraph', 'Heading4', 'heading 4', {
      base: 'Normal', next: 'Normal', ui: 9, semi: true, qf: true,
      p: '<w:keepNext/><w:keepLines/><w:spacing w:before="40" w:after="0"/><w:outlineLvl w:val="3"/>',
      r: `<w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia" w:cstheme="majorBidi"/><w:i/><w:iCs/>${HEADING_COLOR}`,
    }),
    style('paragraph', 'Title', 'Title', {
      base: 'Normal', next: 'Normal', ui: 10, qf: true,
      p: '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/><w:contextualSpacing/>',
      r: '<w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia" w:cstheme="majorBidi"/><w:spacing w:val="-10"/><w:kern w:val="28"/><w:sz w:val="56"/><w:szCs w:val="56"/>',
    }),
    style('paragraph', 'Subtitle', 'Subtitle', {
      base: 'Normal', next: 'Normal', ui: 11, qf: true,
      p: '<w:spacing w:after="160"/>',
      r: '<w:color w:val="595959" w:themeColor="text1" w:themeTint="A6"/><w:spacing w:val="15"/><w:sz w:val="22"/><w:szCs w:val="22"/>',
    }),
    style('paragraph', 'Quote', 'Quote', {
      base: 'Normal', next: 'Normal', ui: 29, qf: true,
      p: '<w:spacing w:before="200" w:after="160"/><w:ind w:left="864" w:right="864"/><w:jc w:val="center"/>',
      r: '<w:i/><w:iCs/><w:color w:val="404040" w:themeColor="text1" w:themeTint="BF"/>',
    }),
    style('paragraph', 'NoSpacing', 'No Spacing', {
      base: 'Normal', ui: 1, qf: true,
      p: '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/>',
    }),
    style('paragraph', 'ListParagraph', 'List Paragraph', {
      base: 'Normal', ui: 34, qf: true,
      p: '<w:ind w:left="720"/><w:contextualSpacing/>',
    }),
    style('table', 'TableGrid', 'Table Grid', {
      base: 'TableNormal', ui: 39,
      p: '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/>',
      t: '<w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders>',
    }),
    style('character', 'Hyperlink', 'Hyperlink', {
      base: 'DefaultParagraphFont', ui: 99, semi: true,
      r: '<w:color w:val="0563C1" w:themeColor="hyperlink"/><w:u w:val="single"/>',
    }),
    style('paragraph', 'Header', 'header', {
      base: 'Normal', ui: 99, semi: true,
      p: '<w:tabs><w:tab w:val="center" w:pos="4680"/><w:tab w:val="right" w:pos="9360"/></w:tabs><w:spacing w:after="0" w:line="240" w:lineRule="auto"/>',
    }),
    style('paragraph', 'Footer', 'footer', {
      base: 'Normal', ui: 99, semi: true,
      p: '<w:tabs><w:tab w:val="center" w:pos="4680"/><w:tab w:val="right" w:pos="9360"/></w:tabs><w:spacing w:after="0" w:line="240" w:lineRule="auto"/>',
    }),
  ]
  return XML + `<w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr>`
    + `<w:rFonts w:asciiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia" w:hAnsiTheme="minorHAnsi" w:cstheme="minorBidi"/>`
    + `<w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="${lang}" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault>`
    + `<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>`
    + styles.join('') + `</w:styles>`
}

/** The Office 2013 theme: Calibri Light headings, Calibri body text, the standard colours. */
function themeXml(): string {
  const clr = (n: string, v: string) => `<a:${n}><a:srgbClr val="${v}"/></a:${n}>`
  const fill = `<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>`
  const line = `<a:ln w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>`
  const effect = `<a:effectStyle><a:effectLst/></a:effectStyle>`
  return XML + `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme"><a:themeElements>`
    + `<a:clrScheme name="Office">`
    + `<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>`
    + clr('dk2', '44546A') + clr('lt2', 'E7E6E6') + clr('accent1', '4472C4') + clr('accent2', 'ED7D31')
    + clr('accent3', 'A5A5A5') + clr('accent4', 'FFC000') + clr('accent5', '5B9BD5') + clr('accent6', '70AD47')
    + clr('hlink', '0563C1') + clr('folHlink', '954F72') + `</a:clrScheme>`
    + `<a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>`
    + `<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>`
    + `<a:fmtScheme name="Office"><a:fillStyleLst>${fill}${fill}${fill}</a:fillStyleLst>`
    + `<a:lnStyleLst>${line}${line}${line}</a:lnStyleLst><a:effectStyleLst>${effect}${effect}${effect}</a:effectStyleLst>`
    + `<a:bgFillStyleLst>${fill}${fill}${fill}</a:bgFillStyleLst></a:fmtScheme>`
    + `</a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`
}
