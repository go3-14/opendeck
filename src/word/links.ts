// The pointers between the parts of a Word file (its .rels files). The editor library cannot
// deal with two things found in real files, so they are put right on the way in and out.
import JSZip from 'jszip'
import { openZip, readZipText } from '@/renderer/unzip.js'

/** The part a .rels file belongs to: word/_rels/document.xml.rels → word/document.xml; '' for the package. */
function ownerOf(relsName: string): string {
  const m = /^(?:(.*)\/)?_rels\/(.*)\.rels$/i.exec(relsName)
  if (!m || !m[2]) return ''
  return m[1] ? `${m[1]}/${m[2]}` : m[2]
}

/** A Target as a part name without a leading slash, or null when it names no part. */
function targetOf(owner: string, target: string): string | null {
  const path = target.split('#')[0]
  if (!path) return null
  let decoded = path
  try { decoded = decodeURIComponent(path) } catch { /* not an encoded name: taken as it is */ }
  const parts = decoded.startsWith('/') ? [] : owner.split('/').slice(0, -1)
  for (const seg of decoded.split('/')) {
    if (seg === '..') parts.pop()
    else if (seg !== '.' && seg !== '') parts.push(seg)
  }
  return parts.join('/')
}

interface Pointer { element: Element; id: string; target: string }

/** The pointers to parts inside the file. Null when the .rels file does not parse. */
function pointers(xml: string, owner: string): { doc: Document; list: Pointer[] } | null {
  const doc = new DOMParser().parseFromString(xml, 'text/xml')
  if (doc.getElementsByTagName('parsererror').length) return null
  const list: Pointer[] = []
  for (const element of doc.getElementsByTagNameNS('*', 'Relationship')) {
    if (element.getAttribute('TargetMode') === 'External') continue
    const target = targetOf(owner, element.getAttribute('Target') ?? '')
    if (target !== null) list.push({ element, id: element.getAttribute('Id') ?? '', target })
  }
  return { doc, list }
}

const rezip = (zip: JSZip) => zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' })

/**
 * The document without pointers to parts that are not in the file. WPS Office and some export
 * tools leave such pointers behind; the library shows the document but then refuses every edit.
 * A pointer that the text still uses (a picture that is missing, say) is left alone: taking it
 * away would damage the file. Without any, or when the file cannot be read, the same bytes.
 */
export async function withoutDeadLinks(bytes: ArrayBuffer): Promise<ArrayBuffer> {
  try {
    const zip = await openZip(bytes)
    // Part names are compared without regard to case, as Word does.
    const names = new Set(Object.keys(zip.files).filter((n) => !zip.files[n].dir).map((n) => n.toLowerCase()))
    let changed = false
    for (const relsName of Object.keys(zip.files).filter((n) => /\.rels$/i.test(n))) {
      const owner = ownerOf(relsName)
      const found = pointers((await readZipText(zip, relsName)) ?? '', owner)
      const dead = found?.list.filter((p) => !names.has(p.target.toLowerCase())) ?? []
      if (!found || !dead.length) continue
      const text = owner && zip.file(owner) ? (await readZipText(zip, owner)) ?? '' : ''
      const unused = dead.filter((p) => !text.includes(`"${p.id}"`) && !text.includes(`'${p.id}'`))
      if (!unused.length) continue
      for (const { element } of unused) element.remove()
      zip.file(relsName, new XMLSerializer().serializeToString(found.doc))
      changed = true
    }
    return changed ? await rezip(zip) : bytes
  } catch {
    return bytes // the editor says what is wrong with it
  }
}

const same = (a: Uint8Array, b: Uint8Array) => a.length === b.length && a.every((v, i) => v === b[i])

/**
 * Puts back .rels files the editor left out. It drops the one of a macro project, which points
 * to the data Word keeps beside the macros. A .rels file comes back only when the part it
 * belongs to is unchanged and everything it points to is still in the saved file.
 */
export async function withKeptLinks(opened: ArrayBuffer, saved: ArrayBuffer): Promise<ArrayBuffer> {
  const before = await openZip(opened)
  const after = await openZip(saved)
  let changed = false
  for (const relsName of Object.keys(before.files).filter((n) => /\.rels$/i.test(n) && !after.file(n))) {
    const owner = ownerOf(relsName)
    const was = before.file(owner)
    const now = after.file(owner)
    if (!was || !now || !same(await was.async('uint8array'), await now.async('uint8array'))) continue
    const found = pointers((await readZipText(before, relsName)) ?? '', owner)
    if (!found || found.list.some((p) => !after.file(p.target))) continue
    after.file(relsName, await before.file(relsName)!.async('uint8array'))
    changed = true
  }
  return changed ? rezip(after) : saved
}
