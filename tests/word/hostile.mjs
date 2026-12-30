// Builds the hostile Word files for tests/checks/word-hostile.mjs. Each file is a sample from
// tests/word/make-samples.mjs with one part changed, or a small package made here with fflate.
// Everything is written into the folder given to buildHostile(); nothing is fetched.
import fs from 'node:fs'
import path from 'node:path'
import zlib from 'node:zlib'
import { Zip, ZipDeflate, strFromU8, strToU8, unzipSync } from 'fflate'

/** Script-shaped text: it must show as plain text and must never run. */
export const PAYLOAD = '"><img src=x onerror=window.__pwned=1>'
/** The text in 01-plain.docx that proves a document is on screen (from markers.json). */
export const PLAIN_MARKER = 'MK_PLAIN_1'

const NS_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const DOC_PART = 'word/document.xml'
const REL_BASE = `${NS_R}/`

const escText = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
const escAttr = (s) => escText(s).replace(/"/g, '&quot;')

// ─── Packages ────────────────────────────────────────────────────────────────

/**
 * Writes a zip. An entry is [name, data]: data is a string, bytes, or an iterable of byte
 * chunks, which is deflated as it is produced so a huge part never sits in memory whole.
 * Entries are an array of pairs, not an object, so names such as "__proto__" stay plain names.
 */
export function zipInto(entries, sink) {
  const zip = new Zip((err, chunk) => {
    if (err) throw err
    sink(chunk)
  })
  for (const [name, data] of entries) {
    const file = new ZipDeflate(name, { level: 6 })
    zip.add(file)
    if (typeof data === 'string' || data instanceof Uint8Array) {
      file.push(typeof data === 'string' ? strToU8(data) : data, true)
    } else {
      for (const chunk of data) file.push(chunk, false)
      file.push(new Uint8Array(0), true)
    }
  }
  zip.end()
}

function writeZip(file, entries) {
  const fd = fs.openSync(file, 'w')
  try {
    zipInto(entries, (chunk) => {
      for (let off = 0; off < chunk.length;) off += fs.writeSync(fd, chunk, off)
    })
  } finally {
    fs.closeSync(fd)
  }
  return file
}

/** The parts of a sample, as [name, bytes] pairs in their stored order. */
function loadSample(dir, name) {
  return Object.entries(unzipSync(new Uint8Array(fs.readFileSync(path.join(dir, name)))))
}

const text = (entries, name) => {
  const hit = entries.find(([n]) => n === name)
  if (!hit) throw new Error(`no part ${name}`)
  return strFromU8(hit[1])
}
const put = (entries, name, data) => {
  const i = entries.findIndex(([n]) => n === name)
  if (i < 0) entries.push([name, data])
  else entries[i] = [name, data]
  return entries
}
const edit = (entries, name, fn) => put(entries, name, strToU8(fn(text(entries, name))))
const drop = (entries, name) => entries.filter(([n]) => n !== name)

const relationship = (id, type, target, external = false) =>
  `<Relationship Id="${id}" Type="${type}" Target="${escAttr(target)}"${external ? ' TargetMode="External"' : ''}/>`
const addRels = (entries, xml) =>
  edit(entries, 'word/_rels/document.xml.rels', (s) => s.replace('</Relationships>', () => `${xml}</Relationships>`))
const addOverride = (entries, part, type) =>
  edit(entries, '[Content_Types].xml', (s) => s.replace('</Types>', () => `<Override PartName="${part}" ContentType="${type}"/></Types>`))
/** Puts XML just before the body's section properties (the only one in these samples). */
const inBody = (xml, fragment) => xml.replace('<w:sectPr', () => `${fragment}<w:sectPr`)
const docWith = (body) => `${XML_HEAD}<w:document xmlns:w="${NS_W}"><w:body>${body}<w:sectPr/></w:body></w:document>`

/** Nests the same element `depth` times around `center`, without quadratic string copies. */
function nest(depth, open, close, center) {
  const opens = []
  const closes = []
  for (let i = 0; i < depth; i++) {
    opens.push(open)
    closes.push(close)
  }
  return opens.join('') + center + closes.reverse().join('')
}

// ─── PNG ─────────────────────────────────────────────────────────────────────

/** A PNG whose header claims width x height but whose data is a few bytes. */
export function bogusPng(width, height) {
  const chunk = (type, data) => {
    const body = Buffer.concat([Buffer.from(type, 'ascii'), data])
    const out = Buffer.alloc(12 + data.length)
    out.writeUInt32BE(data.length, 0)
    body.copy(out, 4)
    out.writeUInt32BE(zlib.crc32(body) >>> 0, 8 + data.length)
    return out
  }
  const ihdr = Buffer.alloc(13)
  ihdr.writeUInt32BE(width, 0)
  ihdr.writeUInt32BE(height, 4)
  ihdr.set([8, 2, 0, 0, 0], 8)
  return Buffer.concat([
    Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]),
    chunk('IHDR', ihdr),
    chunk('IDAT', zlib.deflateSync(Buffer.alloc(64))),
    chunk('IEND', Buffer.alloc(0)),
  ])
}

// ─── Corruption ──────────────────────────────────────────────────────────────

/** A small seeded generator (mulberry32), so the same bytes are corrupted on every run. */
function random(seed) {
  let s = seed
  return () => {
    s = (s + 0x6d2b79f5) | 0
    let t = Math.imul(s ^ (s >>> 15), 1 | s)
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296
  }
}

// ─── The files ───────────────────────────────────────────────────────────────

/**
 * Builds every hostile file into `dir` from the samples in `samples`. Returns a map from file
 * name to path. `trackBase` is the origin of the test server that the external links point at.
 */
export function buildHostile({ dir, samples, trackBase }) {
  fs.mkdirSync(dir, { recursive: true })
  const files = {}
  const make = (name, entries) => {
    files[name] = writeZip(path.join(dir, name), entries)
  }
  const plain = () => loadSample(samples, '01-plain.docx')
  const images = () => loadSample(samples, '07-images.docx')
  const write = (name, bytes) => {
    files[name] = path.join(dir, name)
    fs.writeFileSync(files[name], bytes)
  }

  // 1. About 300 MB of spaces in document.xml, streamed so that memory stays small.
  make('bomb-300mb.docx', put(plain(), DOC_PART, (function* spaces() {
    yield strToU8(`${XML_HEAD}<w:document xmlns:w="${NS_W}"><w:body><w:p><w:r><w:t xml:space="preserve">`)
    const block = new Uint8Array(1 << 20).fill(32)
    for (let i = 0; i < 300; i++) yield block
    yield strToU8('</w:t></w:r></w:p><w:sectPr/></w:body></w:document>')
  })()))

  // 2. 60000 entries (the zip format counts up to 65535).
  const many = plain()
  for (let i = 0; i < 60000; i++) many.push([`extra/f${String(i).padStart(5, '0')}.txt`, 'x'])
  make('many-entries.docx', many)

  // 3. Entity expansion: ten levels, each ten times the one before (10^9 copies if expanded).
  let decls = '<!ENTITY e0 "lol">'
  for (let i = 1; i <= 9; i++) decls += `<!ENTITY e${i} "${`&e${i - 1};`.repeat(10)}">`
  make('entities.docx', put(plain(), DOC_PART, strToU8(
    `${XML_HEAD}<!DOCTYPE w:document [${decls}]><w:document xmlns:w="${NS_W}"><w:body><w:p><w:r><w:t>&e9;</w:t></w:r></w:p></w:body></w:document>`,
  )))

  // 4. 5000 nested tables, and 5000 nested block-level content controls.
  const cell = (inner) => nest(5000, '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>', '<w:p/></w:tc></w:tr></w:tbl>', inner)
  make('nested-tables.docx', put(plain(), DOC_PART, strToU8(docWith(cell('<w:p><w:r><w:t>DEEPEST</w:t></w:r></w:p>')))))
  const sdt = nest(5000, '<w:sdt><w:sdtPr/><w:sdtContent>', '</w:sdtContent></w:sdt>', '<w:p><w:r><w:t>DEEPEST</w:t></w:r></w:p>')
  make('nested-sdt.docx', put(plain(), DOC_PART, strToU8(docWith(sdt))))

  // 5. Four hyperlinks with unsafe or ordinary targets; each is clicked on its own.
  const links = [
    ['LINK_JS', 'javascript:window.__pwned=1'],
    ['LINK_DATA', 'data:text/html,<script>window.__pwned=1</script>'],
    ['LINK_FILE', 'file:///etc/passwd'],
    ['LINK_HTTPS', 'https://example.com/opendeck-hostile-test'],
  ]
  let linkRels = ''
  let linkBody = ''
  links.forEach(([label, target], i) => {
    linkRels += relationship(`rIdLink${i}`, `${REL_BASE}hyperlink`, target, true)
    linkBody += `<w:p><w:hyperlink r:id="rIdLink${i}" w:history="1"><w:r><w:t>${label}</w:t></w:r></w:hyperlink></w:p>`
  })
  const linked = addRels(plain(), linkRels)
  make('links.docx', put(linked, DOC_PART, strToU8(inBody(text(linked, DOC_PART), linkBody))))

  // 6. External parts: an image, an attached template, an altChunk and a linked OLE object.
  const track = trackBase
  let ext = addRels(plain(), [
    relationship('rIdTrackImg', `${REL_BASE}image`, `${track}/track.png`, true),
    relationship('rIdChunk', `${REL_BASE}aFChunk`, `${track}/chunk.html`, true),
    relationship('rIdOle', `${REL_BASE}oleObject`, `${track}/ole.bin`, true),
  ].join(''))
  ext = put(ext, 'word/_rels/settings.xml.rels', strToU8(`${XML_HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relationship('rIdTpl', `${REL_BASE}attachedTemplate`, `${track}/template.dotx`, true)}</Relationships>`))
  ext = edit(ext, 'word/settings.xml', (s) => s.replace(/(<w:settings[^>]*>)/, `$1<w:attachedTemplate xmlns:r="${NS_R}" r:id="rIdTpl"/>`))
  const drawing = `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/><wp:docPr id="901" name="external"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="track.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdTrackImg"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
  const ole = '<w:p><w:r><w:object><o:OLEObject Type="Link" ProgID="Excel.Sheet.12" ShapeID="_x0000_i1025" DrawAspect="Content" ObjectID="_1001" r:id="rIdOle" UpdateMode="Always"/></w:object></w:r></w:p>'
  const extBody = inBody(text(ext, DOC_PART), `${drawing}<w:altChunk r:id="rIdChunk"/>${ole}`)
  make('external.docx', put(ext, DOC_PART, strToU8(extBody)))

  // 7. Script-shaped text in the body, a style name, a font name, a bookmark name, the header
  // and the document title. The payload is escaped where the XML needs it.
  let inj = plain()
  inj = addRels(inj, relationship('rIdHdr', `${REL_BASE}header`, 'header1.xml') + relationship('rIdFonts', `${REL_BASE}fontTable`, 'fontTable.xml'))
  inj = addOverride(inj, '/word/header1.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml')
  inj = addOverride(inj, '/word/fontTable.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml')
  inj = put(inj, 'word/header1.xml', strToU8(`${XML_HEAD}<w:hdr xmlns:w="${NS_W}"><w:p><w:r><w:t xml:space="preserve">${escText(PAYLOAD)} HEADER</w:t></w:r></w:p></w:hdr>`))
  inj = put(inj, 'word/fontTable.xml', strToU8(`${XML_HEAD}<w:fonts xmlns:w="${NS_W}"><w:font w:name="${escAttr(PAYLOAD)}"/></w:fonts>`))
  inj = edit(inj, 'word/styles.xml', (s) => s.replace('</w:styles>', () => `<w:style w:type="paragraph" w:styleId="EvilStyle"><w:name w:val="${escAttr(PAYLOAD)}"/><w:basedOn w:val="Normal"/><w:qFormat/></w:style></w:styles>`))
  inj = edit(inj, 'docProps/core.xml', (s) => (/<dc:title/.test(s)
    ? s.replace(/<dc:title[^>]*(\/>|>[^<]*<\/dc:title>)/, () => `<dc:title>${escText(PAYLOAD)}</dc:title>`)
    : s.replace('</cp:coreProperties>', () => `<dc:title>${escText(PAYLOAD)}</dc:title></cp:coreProperties>`)))
  inj = edit(inj, DOC_PART, (s) => {
    const body = `<w:p><w:r><w:t xml:space="preserve">${escText(PAYLOAD)}</w:t></w:r></w:p>`
      + `<w:p><w:pPr><w:pStyle w:val="EvilStyle"/></w:pPr><w:bookmarkStart w:id="90" w:name="${escAttr(PAYLOAD)}"/><w:r><w:rPr><w:rFonts w:ascii="${escAttr(PAYLOAD)}"/></w:rPr><w:t>STYLED</w:t></w:r><w:bookmarkEnd w:id="90"/></w:p>`
    return inBody(s, body).replace('<w:sectPr>', () => `<w:sectPr><w:headerReference w:type="default" r:id="rIdHdr"/>`)
  })
  make('text-injection.docx', inj)

  // 8. Part names: a path up and an absolute path, a duplicate part, and prototype names.
  const dup = strToU8(docWith('<w:p><w:r><w:t>DUPLICATE_TEXT</w:t></w:r></w:p>'))
  make('part-names.docx', [
    ...plain(),
    ['../evil.xml', '<evil/>'],
    ['/abs/evil.xml', '<evil/>'],
    [DOC_PART, dup],
    ['__proto__', 'x'],
    ['constructor', 'x'],
    ['word/__proto__.xml', 'x'],
    ['word/constructor.xml', 'x'],
  ])

  // 9. Truncated copies of the image sample, and seeded single-byte corruptions.
  const imageBytes = fs.readFileSync(path.join(samples, '07-images.docx'))
  for (const pct of [10, 50, 90]) write(`truncated-${pct}.docx`, imageBytes.subarray(0, Math.floor((imageBytes.length * pct) / 100)))
  const rng = random(20261230)
  const corrupt = (source, tag) => {
    const bytes = fs.readFileSync(path.join(samples, source))
    for (let i = 0; i < 40; i++) {
      const copy = Buffer.from(bytes)
      const at = Math.floor(rng() * copy.length)
      copy[at] ^= 1 + Math.floor(rng() * 255)
      write(`corrupt-${tag}-${String(i).padStart(2, '0')}.docx`, copy)
    }
  }
  corrupt('01-plain.docx', '01')
  corrupt('07-images.docx', '07')

  // 10. Missing or broken core parts.
  make('no-document.docx', drop(plain(), DOC_PART))
  make('empty-document.docx', put(plain(), DOC_PART, new Uint8Array(0)))
  make('wrong-root.docx', put(plain(), DOC_PART, strToU8(`${XML_HEAD}<html xmlns="http://www.w3.org/1999/xhtml"><body>not a Word document</body></html>`)))
  make('no-content-types.docx', drop(plain(), '[Content_Types].xml'))

  // 11. An image that claims 60000 x 60000 pixels.
  make('huge-png.docx', put(images(), 'word/media/image1.png', bogusPng(60000, 60000)))

  return files
}

