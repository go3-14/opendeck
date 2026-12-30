import JSZip from 'jszip'

// A Word template keeps the same parts as a document; only the main part's type differs.
// Saving a template as a document needs both changes below, and nothing else in the file.

/** The main part's type in a template, and the type a document of the same kind has. */
const DOCUMENT_TYPE: Record<string, string> = {
  'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml':
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
  'application/vnd.ms-word.template.macroEnabledTemplate.main+xml':
    'application/vnd.ms-word.document.macroEnabled.main+xml',
}

/** The file name a template is saved under: report.dotx becomes report.docx. Other names stay. */
export function savedName(name: string): string {
  return name.replace(/\.dotx$/i, '.docx').replace(/\.dotm$/i, '.docm')
}

/**
 * The archive with its main part turned from a template into a document. Every other part is
 * kept as it is. A file that is not a template comes back as the same bytes.
 */
export async function asDocument(bytes: ArrayBuffer): Promise<ArrayBuffer> {
  const zip = await JSZip.loadAsync(bytes)
  const types = zip.file('[Content_Types].xml')
  if (!types) return bytes
  const xml = await types.async('string')
  const main = await mainPartName(zip)
  let changed = false
  const updated = xml.replace(/<Override\b[^>]*\/>/g, (tag) => {
    const part = /PartName="([^"]*)"/.exec(tag)?.[1]
    const type = /ContentType="([^"]*)"/.exec(tag)?.[1]
    if (part !== `/${main}` || !type || !(type in DOCUMENT_TYPE)) return tag
    changed = true
    return tag.replace(/ContentType="[^"]*"/, `ContentType="${DOCUMENT_TYPE[type]}"`)
  })
  if (!changed) return bytes
  zip.file('[Content_Types].xml', updated)
  return await zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' })
}

/** The part the package's root relationships name as the main document (word/document.xml by default). */
async function mainPartName(zip: JSZip): Promise<string> {
  const rels = zip.file('_rels/.rels')
  const xml = rels ? await rels.async('string') : ''
  const target = /<Relationship\b[^>]*Type="[^"]*\/officeDocument"[^>]*\/>/.exec(xml)?.[0]
  const path = target && /Target="([^"]*)"/.exec(target)?.[1]
  return (path ?? 'word/document.xml').replace(/^\//, '')
}
