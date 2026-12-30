// Saving Word files. Bytes are checked before they reach the disk, and a write replaces
// the file only when it closes, so a failed save leaves the old file as it was.
import { openZip, readZipText } from '@/renderer/unzip.js'
import { mimeFor } from '@/lib/download'

const NOT_SAVED = 'The document was not saved: the new file did not pass its safety check. Your changes are still open.'

export class SaveError extends Error {
  constructor(message: string) {
    super(message)
    this.name = 'SaveError'
  }
}

/** A file we wrote or read, with the size and modified time it had then. */
export interface SaveTarget {
  handle: FileSystemFileHandle
  size: number
  modified: number
}

// Parts an edit may drop: pictures, charts and the like that the user removed, and parts
// that only exist to hold comments, notes and headers.
const DROPPABLE = [
  /^word\/media\//,
  /^word\/embeddings\//,
  /^word\/charts\//,
  /^word\/(diagrams|ink|activeX|drawings)\//,
  /^word\/(afchunk|altChunk)/i,
  /^word\/comments[^/]*\.xml$/,
  /^word\/(footnotes|endnotes)\.xml$/,
  /^word\/(header|footer)[^/]*\.xml$/,
  /^docProps\/thumbnail\./,
]

/** Whether a part may be missing from a saved file. A .rels file goes with the part it describes. */
function droppable(name: string): boolean {
  const rels = /^word\/_rels\/(.+)\.rels$/.exec(name)
  if (rels) return droppable(`word/${rels[1]}`)
  return DROPPABLE.some((pattern) => pattern.test(name))
}

/** The folder part of a name: 'word/document.xml' → 'word'. */
const folderOf = (name: string) => name.slice(0, Math.max(0, name.lastIndexOf('/')))

/** Resolves a relationship Target against the part that owns it, as a name without a leading slash. */
function resolveTarget(source: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1)
  const parts = folderOf(source) ? folderOf(source).split('/') : []
  for (const seg of target.split('/')) {
    if (seg === '..') parts.pop()
    else if (seg !== '.' && seg !== '') parts.push(seg)
  }
  return parts.join('/')
}

/** The XML document of a part, or throws when it is missing or does not parse. */
function parseXml(text: string | null): Document {
  if (text === null) throw new SaveError(NOT_SAVED)
  const doc = new DOMParser().parseFromString(text, 'text/xml')
  if (doc.getElementsByTagName('parsererror').length > 0 || doc.documentElement.localName === 'parsererror') {
    throw new SaveError(NOT_SAVED)
  }
  return doc
}

/** The main part: the one [Content_Types].xml names, or word/document.xml. */
function mainPartName(contentTypes: Document | null): string {
  if (!contentTypes) return 'word/document.xml'
  const override = [...contentTypes.getElementsByTagName('Override')].find((o) =>
    /(wordprocessingml|ms-word)\.[\w.]*main\+xml$/.test(o.getAttribute('ContentType') ?? ''))
  const part = override?.getAttribute('PartName')
  return part ? part.replace(/^\//, '') : 'word/document.xml'
}

/**
 * Throws a SaveError when `saved` must not be written. `opened` is the file the document was
 * last read or written from: every part of it must still be there, unless an edit may drop it.
 */
export async function checkBytes(opened: ArrayBuffer, saved: ArrayBuffer): Promise<void> {
  let before: Awaited<ReturnType<typeof openZip>>
  let after: Awaited<ReturnType<typeof openZip>>
  try {
    before = await openZip(opened)
    after = await openZip(saved)
  } catch {
    throw new SaveError(NOT_SAVED)
  }

  const files = (zip: typeof before) => Object.keys(zip.files).filter((n) => !zip.files[n].dir)
  const dropped = files(before).filter((n) => !after.file(n) && droppable(n))
  if (files(before).some((n) => !after.file(n) && !droppable(n))) throw new SaveError(NOT_SAVED)

  // A dropped part must not still be named by a relationship in the saved file.
  if (dropped.length) {
    const gone = new Set(dropped)
    for (const relsName of files(after).filter((n) => n.endsWith('.rels'))) {
      // word/_rels/document.xml.rels belongs to word/document.xml; _rels/.rels to the package itself.
      const m = /^(?:(.*)\/)?_rels\/(.+)\.rels$/.exec(relsName)
      const source = relsName === '_rels/.rels' ? '' : m ? (m[1] ? `${m[1]}/${m[2]}` : m[2]) : ''
      const xml = parseXml(await readZipText(after, relsName))
      for (const rel of xml.getElementsByTagName('Relationship')) {
        if (rel.getAttribute('TargetMode') === 'External') continue
        const target = resolveTarget(source, rel.getAttribute('Target') ?? '')
        if (gone.has(target)) throw new SaveError(NOT_SAVED)
      }
    }
  }

  const types = after.file('[Content_Types].xml')
  const contentTypes = types ? parseXml(await readZipText(after, '[Content_Types].xml')) : null
  const main = parseXml(await readZipText(after, mainPartName(contentTypes)))
  const root = main.documentElement
  if (root.localName !== 'document' || ![...root.children].some((c) => c.localName === 'body')) {
    throw new SaveError(NOT_SAVED)
  }
}

/** Whether the file on disk now has another size or modified time than the target's. */
export async function changedOnDisk(target: SaveTarget): Promise<boolean> {
  try {
    const file = await target.handle.getFile()
    return file.size !== target.size || file.lastModified !== target.modified
  } catch (err) {
    // A file that was deleted is written again; the user chose that location.
    if (err instanceof DOMException && err.name === 'NotFoundError') return false
    throw writeError(err)
  }
}

/**
 * Asks for permission to write to a file the document was opened from, unless it has it.
 * Throws a SaveError when it is refused. Must be called straight from a click.
 */
export async function allowWrite(handle: FileSystemFileHandle): Promise<void> {
  // Permission queries are not in the standard TypeScript DOM types yet.
  const asked = handle as FileSystemFileHandle & { queryPermission(o: { mode: 'readwrite' }): Promise<PermissionState>; requestPermission(o: { mode: 'readwrite' }): Promise<PermissionState> }
  const mode = { mode: 'readwrite' as const }
  if (await asked.queryPermission(mode) === 'granted') return
  if (await asked.requestPermission(mode) === 'granted') return
  throw new SaveError('Opendeck has no permission to write to this file. Your changes are still open.')
}

/** Replaces the file's bytes. The write is checked by reading the file back. */
export async function writeFile(handle: FileSystemFileHandle, bytes: ArrayBuffer): Promise<SaveTarget> {
  let stream: FileSystemWritableFileStream | null = null
  try {
    stream = await handle.createWritable()
    await stream.write(bytes)
    await stream.close()
  } catch (err) {
    if (stream) await stream.abort().catch(() => {})
    throw writeError(err)
  }
  const file = await handle.getFile()
  if (file.size !== bytes.byteLength) {
    throw new SaveError('The document was not saved: the file on disk does not have the size that was written. Your changes are still open.')
  }
  return { handle, size: file.size, modified: file.lastModified }
}

function writeError(err: unknown): SaveError {
  const name = err instanceof DOMException ? err.name : ''
  if (name === 'QuotaExceededError') {
    return new SaveError('There is not enough space on the disk to save the document. Your changes are still open.')
  }
  if (name === 'NotAllowedError' || name === 'SecurityError') {
    return new SaveError('Opendeck has no permission to write to this file. Your changes are still open.')
  }
  return new SaveError('The document could not be written. Your changes are still open.')
}

// The save dialog is not in the standard TypeScript DOM types yet.
interface SaveFilePickerOptions {
  suggestedName?: string
  types?: { description?: string; accept: Record<string, string[]> }[]
}
type SaveFilePickerWindow = { showSaveFilePicker?: (options: SaveFilePickerOptions) => Promise<FileSystemFileHandle> }

/** Whether this browser can ask for a file to save to (Firefox cannot). */
export function canPick(): boolean {
  return typeof window !== 'undefined' && typeof (window as SaveFilePickerWindow).showSaveFilePicker === 'function'
}

/**
 * Asks where to save. Null when the user cancels. The chosen file is empty from then on, so
 * have the bytes ready. Must follow a click within a few seconds.
 */
export async function pickFile(suggestedName: string): Promise<FileSystemFileHandle | null> {
  const picker = (window as SaveFilePickerWindow).showSaveFilePicker
  if (!picker) return null
  const ext = suggestedName.includes('.') ? `.${suggestedName.split('.').pop()!.toLowerCase()}` : '.docx'
  try {
    return await picker({
      suggestedName,
      types: [{ description: 'Word document', accept: { [mimeFor(suggestedName)]: [ext] } }],
    })
  } catch (err) {
    if (err instanceof DOMException && err.name === 'AbortError') return null
    throw err
  }
}
