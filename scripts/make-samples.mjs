// Generates the three sample files behind "Or try a sample:" on the start screen, into
// public/samples/ (committed, and copied into the extension and the web app by their builds).
// The content is invented. The same bytes are written on every run.
//
//   node scripts/make-samples.mjs
import fs from 'node:fs'
import path from 'node:path'
import JSZip from 'jszip'
import { blankWord } from '../src/lib/newWord.ts'

const out = path.resolve(import.meta.dirname, '..', 'public', 'samples')
fs.mkdirSync(out, { recursive: true })

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const CT = 'application/vnd.openxmlformats-officedocument'
const DATE = new Date(Date.UTC(2026, 0, 1))
const rels = (list) => `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
  + list.map(([id, type, target]) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`).join('') + '</Relationships>'

/** Writes the zip with fixed dates, so a second run changes nothing. */
async function write(name, parts) {
  const zip = new JSZip()
  for (const [part, content] of Object.entries(parts)) zip.file(part, content, { date: DATE, createFolders: false })
  const bytes = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
  fs.writeFileSync(path.join(out, name), bytes)
}

// ─── Word: heading, list, table and a line that invites an edit ───────────────

async function word() {
  const base = await JSZip.loadAsync(await blankWord('en-GB'))
  const parts = {}
  for (const name of Object.keys(base.files)) if (!base.files[name].dir) parts[name] = await base.file(name).async('string')

  const run = (text) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`
  const p = (text, style, extra = '') => `<w:p>${style ? `<w:pPr><w:pStyle w:val="${style}"/>${extra}</w:pPr>` : ''}${run(text)}</w:p>`
  const item = (text) => p(text, 'ListParagraph', '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>')
  const row = (cells, header) => `<w:tr>${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="3005" w:type="dxa"/>${header ? '<w:shd w:val="clear" w:color="auto" w:fill="D9E2F3"/>' : ''}</w:tcPr>${p(c)}</w:tc>`).join('')}</w:tr>`
  const table = '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/></w:tblPr>'
    + '<w:tblGrid><w:gridCol w:w="3005"/><w:gridCol w:w="3005"/><w:gridCol w:w="3005"/></w:tblGrid>'
    + row(['Plant', 'Water', 'Light'], true) + row(['Basil', 'Every day', 'Sun']) + row(['Fern', 'Twice a week', 'Shade']) + row(['Cactus', 'Once a month', 'Sun'])
    + '</w:tbl>'

  const body = p('Garden club notes', 'Title')
    + p('This is a sample document. Press Edit, then change this sentence.')
    + p('Things to try', 'Heading1')
    + item('Press Edit and type something of your own.')
    + item('Press Save to keep a copy. Opendeck asks where to put it.')
    + item('Press Ctrl+F to find a word.')
    + p('Watering plan', 'Heading1')
    + table
    + p('The plants and the club are made up.')

  parts['word/document.xml'] = parts['word/document.xml'].replace('<w:body><w:p/>', `<w:body>${body}`)
  parts['word/numbering.xml'] = `${HEAD}<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">`
    + '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="singleLevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>'
    + '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>'
  parts['[Content_Types].xml'] = parts['[Content_Types].xml'].replace('</Types>', `<Override PartName="/word/numbering.xml" ContentType="${CT}.wordprocessingml.numbering+xml"/></Types>`)
  parts['word/_rels/document.xml.rels'] = parts['word/_rels/document.xml.rels'].replace('</Relationships>', `<Relationship Id="rId6" Type="${REL}/numbering" Target="numbering.xml"/></Relationships>`)
  // blankWord stamps the time it ran.
  parts['docProps/core.xml'] = parts['docProps/core.xml'].replace(/\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ/g, '2026-01-01T00:00:00Z')
  await write('sample.docx', parts)
}

// ─── PowerPoint: three slides with a chart, a build and speaker notes ─────────

async function slides() {
  const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    + `xmlns:r="${REL}" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"`
  const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
  const emu = (inches) => Math.round(inches * 914400)
  const solid = (c) => `<a:solidFill><a:srgbClr val="${c}"/></a:solidFill>`
  const off = (x, y, w, h) => `<a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/>`
  const group = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
  const shape = (id, x, y, w, h, text, { size = 2000, color = '1F2937', fill, bold, center } = {}) =>
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Shape ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>`
    + `<p:spPr><a:xfrm>${off(x, y, w, h)}</a:xfrm><a:prstGeom prst="${fill ? 'roundRect' : 'rect'}"><a:avLst/></a:prstGeom>${fill ? solid(fill) : '<a:noFill/>'}</p:spPr>`
    + `<p:txBody><a:bodyPr wrap="square" anchor="ctr"/><a:lstStyle/><a:p>${center ? '<a:pPr algn="ctr"/>' : ''}<a:r><a:rPr lang="en-US" sz="${size}"${bold ? ' b="1"' : ''}>${solid(color)}</a:rPr><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`
  const title = (text) => shape(2, 0.8, 0.5, 11.7, 1.1, text, { size: 3600, bold: true })
  const slide = (content, timing = '') => `${HEAD}<p:sld ${NS}><p:cSld><p:spTree>${group}${content}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>${timing}</p:sld>`

  // One click per box: each appears.
  const click = (id, spid) =>
    `<p:par><p:cTn id="${id}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>`
    + `<p:par><p:cTn id="${id + 1}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>`
    + `<p:par><p:cTn id="${id + 2}" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>`
    + `<p:set><p:cBhvr><p:cTn id="${id + 3}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl>`
    + '<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>'
    + '</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>'
  const timing = '<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
    + '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>'
    + click(3, 3) + click(7, 4) + click(11, 5)
    + '</p:childTnLst></p:cTn></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>'

  const points = (values, tag) => `<c:${tag}><c:ptCount val="${values.length}"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('')}</c:${tag}>`
  const chart = `${HEAD}<c:chartSpace xmlns:c="${C}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL}">`
    + '<c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>'
    + `<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>S!$B$1</c:f>${points(['Baskets picked'], 'strCache')}</c:strRef></c:tx><c:spPr>${solid('2563EB')}</c:spPr>`
    + `<c:cat><c:strRef><c:f>S!$A$2</c:f>${points(['June', 'July', 'August', 'September'], 'strCache')}</c:strRef></c:cat>`
    + `<c:val><c:numRef><c:f>S!$B$2</c:f>${points([12, 19, 27, 21], 'numCache')}</c:numRef></c:val></c:ser>`
    + '<c:axId val="1"/><c:axId val="2"/></c:barChart>'
    + '<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>'
    + '<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:crossAx val="1"/></c:valAx>'
    + '</c:plotArea><c:legend><c:legendPos val="b"/></c:legend><c:plotVisOnly val="1"/></c:chart></c:chartSpace>'
  const frame = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="3" name="Chart"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm>${off(1.6, 1.8, 10.1, 5)}</p:xfrm>`
    + `<a:graphic><a:graphicData uri="${C}"><c:chart xmlns:c="${C}" r:id="rId2"/></a:graphicData></a:graphic></p:graphicFrame>`

  const deck = [
    slide(title('Orchard report')
      + shape(3, 0.8, 2.2, 11.7, 1, 'A sample presentation. The orchard is made up.', { size: 2400 })
      + shape(4, 0.8, 3.6, 11.7, 1, 'Press F5 for the slideshow. In it, press S to see speaker notes.', { size: 2400 })),
    slide(title('Apples by month') + frame),
    slide(title('Next steps')
      + shape(3, 0.8, 2.6, 3.6, 2, '1. Pick', { size: 3200, color: 'FFFFFF', fill: '2563EB', center: true })
      + shape(4, 4.85, 2.6, 3.6, 2, '2. Sort', { size: 3200, color: 'FFFFFF', fill: '0F766E', center: true })
      + shape(5, 8.9, 2.6, 3.6, 2, '3. Share', { size: 3200, color: 'FFFFFF', fill: 'B45309', center: true })
      + shape(6, 0.8, 5.4, 11.7, 0.8, 'In the slideshow, each click shows one step.', { size: 2000 }), timing),
  ]
  const notes = [
    'These are speaker notes. Only you see them in the speaker view.',
    'August was the best month.',
    'Click three times, once for each step.',
  ]
  const notesXml = (text) => `${HEAD}<p:notes ${NS}><p:cSld><p:spTree>${group}`
    + '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/>'
    + `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:notes>`

  const fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
  const colors = { dk1: '111827', lt1: 'FFFFFF', dk2: '1F2937', lt2: 'F3F4F6', accent1: '2563EB', accent2: '0F766E', accent3: 'B45309', accent4: '7C3AED', accent5: 'DB2777', accent6: '4B5563', hlink: '2563EB', folHlink: '7C3AED' }
  const fonts = '<a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/>'
  const theme = `${HEAD}<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Sample"><a:themeElements>`
    + `<a:clrScheme name="Sample">${Object.entries(colors).map(([k, v]) => `<a:${k}><a:srgbClr val="${v}"/></a:${k}>`).join('')}</a:clrScheme>`
    + `<a:fontScheme name="Sample"><a:majorFont>${fonts}</a:majorFont><a:minorFont>${fonts}</a:minorFont></a:fontScheme>`
    + `<a:fmtScheme name="Sample"><a:fillStyleLst>${fill.repeat(3)}</a:fillStyleLst><a:lnStyleLst>${`<a:ln w="6350">${fill}</a:ln>`.repeat(3)}</a:lnStyleLst>`
    + `<a:effectStyleLst>${'<a:effectStyle><a:effectLst/></a:effectStyle>'.repeat(3)}</a:effectStyleLst><a:bgFillStyleLst>${fill.repeat(3)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`

  const clrMap = '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
  const override = (part, type) => `<Override PartName="/${part}" ContentType="${CT}.${type}+xml"/>`
  const parts = {
    '[Content_Types].xml': `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
      + override('ppt/presentation.xml', 'presentationml.presentation.main')
      + override('ppt/slideMasters/slideMaster1.xml', 'presentationml.slideMaster')
      + override('ppt/slideLayouts/slideLayout1.xml', 'presentationml.slideLayout')
      + override('ppt/theme/theme1.xml', 'theme')
      + override('ppt/charts/chart1.xml', 'drawingml.chart')
      + deck.map((_, i) => override(`ppt/slides/slide${i + 1}.xml`, 'presentationml.slide') + override(`ppt/notesSlides/notesSlide${i + 1}.xml`, 'presentationml.notesSlide')).join('')
      + '</Types>',
    '_rels/.rels': rels([['rId1', 'officeDocument', 'ppt/presentation.xml']]),
    'ppt/presentation.xml': `${HEAD}<p:presentation ${NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>`
      + `<p:sldIdLst>${deck.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 2}"/>`).join('')}</p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`,
    'ppt/_rels/presentation.xml.rels': rels([
      ['rId1', 'slideMaster', 'slideMasters/slideMaster1.xml'],
      ...deck.map((_, i) => [`rId${i + 2}`, 'slide', `slides/slide${i + 1}.xml`]),
      ['rId9', 'theme', 'theme/theme1.xml'],
    ]),
    'ppt/theme/theme1.xml': theme,
    'ppt/slideMasters/slideMaster1.xml': `${HEAD}<p:sldMaster ${NS}><p:cSld><p:bg><p:bgPr>${solid('FFFFFF')}<a:effectLst/></p:bgPr></p:bg><p:spTree>${group}</p:spTree></p:cSld>${clrMap}<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>`,
    'ppt/slideMasters/_rels/slideMaster1.xml.rels': rels([['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'], ['rId2', 'theme', '../theme/theme1.xml']]),
    'ppt/slideLayouts/slideLayout1.xml': `${HEAD}<p:sldLayout ${NS} type="blank"><p:cSld name="Blank"><p:spTree>${group}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`,
    'ppt/slideLayouts/_rels/slideLayout1.xml.rels': rels([['rId1', 'slideMaster', '../slideMasters/slideMaster1.xml']]),
    'ppt/charts/chart1.xml': chart,
  }
  deck.forEach((xml, i) => {
    const n = i + 1
    parts[`ppt/slides/slide${n}.xml`] = xml
    parts[`ppt/slides/_rels/slide${n}.xml.rels`] = rels([
      ['rId1', 'slideLayout', '../slideLayouts/slideLayout1.xml'],
      ...(xml.includes('r:id="rId2"') ? [['rId2', 'chart', '../charts/chart1.xml']] : []),
      ['rId3', 'notesSlide', `../notesSlides/notesSlide${n}.xml`],
    ])
    parts[`ppt/notesSlides/notesSlide${n}.xml`] = notesXml(notes[i])
    parts[`ppt/notesSlides/_rels/notesSlide${n}.xml.rels`] = rels([['rId1', 'slide', `../slides/slide${n}.xml`]])
  })
  await write('sample.pptx', parts)
}

// ─── PDF: two pages of selectable text ────────────────────────────────────────

function pdf() {
  const line = (size, y, text, font = 'F1') => `BT /${font} ${size} Tf 72 ${y} Td (${text}) Tj ET`
  const pages = [
    [
      '0.15 0.39 0.92 rg 72 752 451 6 re f 0.07 0.09 0.15 rg',
      line(30, 700, 'Library opening hours', 'F2'),
      line(13, 660, 'A sample PDF. The library is made up.'),
      line(13, 620, 'Drag over these words to select them, then press Ctrl+C.'),
      line(13, 596, 'Press Ctrl+F to search both pages.'),
      line(13, 550, 'Monday to Friday: 9 to 18'), line(13, 528, 'Saturday: 10 to 14'), line(13, 506, 'Sunday: closed'),
    ],
    [
      line(24, 720, 'Borrowing', 'F2'),
      line(13, 680, 'You can borrow ten books for three weeks.'),
      line(13, 656, 'Return them at the front desk or in the box by the door.'),
    ],
  ].map((lines) => lines.join('\n'))
  const stream = (body) => `<< /Length ${body.length} >>\nstream\n${body}\nendstream`
  const page = (content) => `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents ${content} 0 R /Resources << /Font << /F1 7 0 R /F2 8 0 R >> >> >>`
  const font = (name) => `<< /Type /Font /Subtype /Type1 /BaseFont /${name} >>`
  const objects = ['<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 >>', page(5), page(6), stream(pages[0]), stream(pages[1]), font('Helvetica'), font('Helvetica-Bold')]
  let text = '%PDF-1.4\n'
  const offsets = objects.map((body, i) => {
    const at = text.length
    text += `${i + 1} 0 obj\n${body}\nendobj\n`
    return at
  })
  const xref = text.length
  text += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n${offsets.map((o) => `${String(o).padStart(10, '0')} 00000 n \n`).join('')}`
  text += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`
  fs.writeFileSync(path.join(out, 'sample.pdf'), text, 'latin1')
}

await word()
await slides()
pdf()
for (const name of fs.readdirSync(out).sort()) console.log(`${name}  ${fs.statSync(path.join(out, name)).size} bytes`)
