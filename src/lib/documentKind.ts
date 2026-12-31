import { isPdfFile } from '@/lib/files'
import { looksLikePdf } from '@/lib/pdf'
import { openZip, readZipText } from '@/renderer/unzip.js'

/** Which screen a file opens in: `slides` covers presentations, `word` Word documents. */
export type DocumentKind = 'slides' | 'pdf' | 'word'

/** The main part's media type in [Content_Types].xml tells the Office formats apart. */
const WORD_MAIN = /application\/vnd\.(?:openxmlformats-officedocument\.wordprocessingml\.(?:document|template)|ms-word\.(?:document|template)\.macroEnabled(?:Template)?)\.main\+xml/i
const SLIDES_MAIN = /application\/vnd\.(?:openxmlformats-officedocument\.presentationml\.(?:presentation|slideshow|template)|ms-powerpoint\.(?:presentation|slideshow|template)\.macroEnabled)\.main\+xml/i
const SHEET_MAIN = /spreadsheetml\.(?:sheet|template)\.main\+xml|ms-excel\.(?:sheet|template)\.macroEnabled\.main\+xml/i

/** The start of an OLE compound file: a password-protected Office file, or a pre-2007 one. */
const OLE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]

/**
 * What a file is, read from its contents: .docx and .pptx are both ZIP archives, and a
 * file may carry the wrong extension. Throws a message for the user when it is none of them.
 */
export async function documentKind(bytes: ArrayBuffer, name: string): Promise<DocumentKind> {
  if (looksLikePdf(bytes) || isPdfFile(name)) return 'pdf'
  const head = new Uint8Array(bytes, 0, Math.min(OLE.length, bytes.byteLength))
  if (head.length === OLE.length && OLE.every((b, i) => head[i] === b)) {
    throw new Error('It is protected with a password, or was saved in an old Office format (.doc, .ppt). Remove the password or save it in the current format, then try again.')
  }
  const zip = await openZip(bytes)
  const types = await readZipText(zip, '[Content_Types].xml') ?? ''
  if (WORD_MAIN.test(types)) return 'word'
  if (SLIDES_MAIN.test(types)) return 'slides'
  if (SHEET_MAIN.test(types)) throw new Error('It is a spreadsheet, which Opendeck cannot open.')
  // Damaged or unusual files: go by the folder each format keeps its parts in.
  if (zip.file('word/document.xml')) return 'word'
  if (zip.file(/^ppt\//).length) return 'slides'
  throw new Error(`"${name}" is not a PowerPoint, Word or PDF file.`)
}
