import {
  openDocumentForExport, openFontBackedDocumentForExport, type FontBackedExportCapabilities, type FontRequest,
} from '@docx-editor.dev/core/export'
import { paintSemanticLayout } from '@docx-editor.dev/core/output'
import { packagedFonts } from '@docx-editor.dev/fonts'
import type { WordEditorInstance } from './editor'

// Printing a Word document. The editor only draws the pages near the one in view, so the
// whole document is laid out again from its bytes and every page is painted as real text
// into a hidden element that only the print stylesheet shows (.word-print in index.css).
// The layout measures text with the open editor's own measurer, which also knows the fonts
// installed on this computer, so the printed pages break where the ones on screen do.

/** Pages at 100%: one point is 96/72 CSS pixels. */
const SCALE = 96 / 72

type Layout = Awaited<ReturnType<FontBackedExportCapabilities['layout']>>
type ImageRecord = Parameters<FontBackedExportCapabilities['validatedImageBytes']>[0]

/** Every picture in a layout: records are plain data, so they are found by their shape. */
function pictures(layout: Layout) {
  const found = new Map<string, ImageRecord>()
  const seen = new Set<object>()
  const walk = (value: unknown) => {
    if (!value || typeof value !== 'object' || seen.has(value) || ArrayBuffer.isView(value)) return
    seen.add(value)
    const resource = (value as { resource?: { kind?: string; resourceKey?: string } }).resource
    if (resource?.kind === 'ready' && resource.resourceKey) found.set(resource.resourceKey, value as ImageRecord)
    for (const child of Array.isArray(value) ? value : Object.values(value)) walk(child)
  }
  walk(layout.pages)
  return found
}

/** Loads the fonts the layout was measured with, under names no other font uses. */
async function loadFonts(session: FontBackedExportCapabilities, added: FontFace[]) {
  const names = new Map<string, string>()
  await Promise.all(session.fontResolution.families.flatMap(({ family, faces }, i) => {
    const alias = `opendeck-print-${i}`
    return faces.map(async ({ weight, style }) => {
      const face = session.admittedFontFace({ family, weight, style } satisfies FontRequest)
      if (!face) return
      const font = new FontFace(alias, face.bytes.slice().buffer, { weight: String(weight), style })
      added.push(font)
      document.fonts.add(await font.load())
      names.set(family.toLowerCase(), alias)
    })
  }))
  return names
}

export interface PrintedDocument {
  pages: number
  /** Removes the pages and everything made for them. */
  dispose: () => void
}

/**
 * Lays out the whole document and paints every page into `container`.
 * Rejects when the file cannot be laid out or `signal` is aborted; nothing is left behind.
 */
export async function paintForPrint(
  bytes: ArrayBuffer, editor: WordEditorInstance, container: HTMLElement, signal?: AbortSignal,
): Promise<PrintedDocument> {
  const fonts: FontFace[] = []
  const urls: string[] = []
  const style = document.createElement('style')
  const refused = (reason: string) => new Error(`The document could not be prepared for printing (${reason}).`)
  // Two sessions over the same bytes: one only resolves the bundled and embedded fonts, the
  // other lays out the pages and hands out their pictures.
  const fontSession = await openFontBackedDocumentForExport(new Uint8Array(bytes.slice(0)), { fonts: packagedFonts(), signal })
  if (!fontSession.ok) throw refused(fontSession.reason)
  const opened = openDocumentForExport(new Uint8Array(bytes.slice(0)), { measurer: editor.surface?.textMeasurer?.(), producer: 'opendeck-print', signal })
  if (!opened.ok) {
    fontSession.session.dispose()
    throw refused(opened.reason)
  }
  const { session } = opened
  const dispose = () => {
    session.dispose()
    fontSession.session.dispose()
    fonts.forEach((f) => document.fonts.delete(f))
    urls.forEach((u) => URL.revokeObjectURL(u))
    container.replaceChildren()
    style.remove()
  }
  try {
    const layout = await session.layout()
    const names = await loadFonts(fontSession.session, fonts)
    signal?.throwIfAborted()
    const images = pictures(layout)
    const root = document.createElement('div')
    root.className = 'docx-pages'
    container.replaceChildren(root)
    paintSemanticLayout(root, layout, {
      scale: SCALE,
      ariaHidden: true,
      fieldShading: 'never',
      fontAlias: (family) => names.get(family.toLowerCase()),
      imageUrlPort: {
        create(handle, mime) {
          const record = images.get(handle.resourceKey)
          const data = record && session.validatedImageBytes(record)
          if (!data) return ''
          const url = URL.createObjectURL(new Blob([data.slice().buffer], { type: mime }))
          urls.push(url)
          return url
        },
        revoke: (url) => URL.revokeObjectURL(url),
      },
    })
    // One named page per sheet size, so mixed portrait and landscape sections print right.
    const sizes = new Map<string, string>()
    layout.pages.forEach((page, i) => {
      const size = `${page.box.width}pt ${page.box.height}pt`
      if (!sizes.has(size)) sizes.set(size, `word-${sizes.size}`)
      const el = root.children[i] as HTMLElement | undefined
      if (el) el.style.setProperty('page', sizes.get(size)!)
    })
    style.textContent = [...sizes].map(([size, name]) => `@page ${name} { size: ${size}; margin: 0 }`).join('\n')
    document.head.append(style)
    await Promise.all([...container.querySelectorAll('img')].map((img) => img.decode().catch(() => {})))
    signal?.throwIfAborted()
    return { pages: layout.pages.length, dispose }
  } catch (err) {
    dispose()
    throw err
  }
}
