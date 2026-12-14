// PDF support: pdf.js is loaded on demand, so PowerPoint users never download it.
// Each PDF page becomes a "slide-like" object (width, height, no shapes, no notes)
// so the slide list, zoom, search, slideshow, print and export work unchanged.

import type { Slide } from './pptx'

/* eslint-disable @typescript-eslint/no-explicit-any */

/** A PDF page, shaped like a slide so the rest of the viewer can treat it as one. */
export interface PdfPage {
  kind: 'pdf'
  width: number
  height: number
  shapes: never[]
  notes: string
  animation: null
  transition: null
  /** PDF pages are never hidden (PowerPoint slides can be). */
  hidden: false
  /**
   * Visible text in reading order, one entry per line (for search and copy). Null until
   * read: opening a PDF reads no text, readPdfText() does when it is first needed.
   */
  lines: string[] | null
  /** The pdf.js page proxy used by the renderer. Unusable once the document is disposed. */
  page: any
}

/** An open PDF: its pages as slides, and dispose(), which frees the document and its worker. */
export interface PdfDocument {
  slides: Slide[]
  dispose: () => void
}

export const isPdfPage = (slide: unknown): slide is PdfPage => (slide as PdfPage | undefined)?.kind === 'pdf'

/** True when the bytes start with the PDF header (the first KB may hold a few stray bytes). */
export function looksLikePdf(bytes: ArrayBuffer): boolean {
  const head = new Uint8Array(bytes, 0, Math.min(1024, bytes.byteLength))
  const text = String.fromCharCode(...head)
  return text.includes('%PDF-')
}

/** Raised when the user cancels the password prompt. */
export class PdfCancelled extends Error {
  constructor() {
    super('Password required')
    this.name = 'PdfCancelled'
  }
}

const dataUrl = (name: string) => new URL(`./pdfjs/${name}/`, window.location.href).href

let wasmAllowed: boolean | undefined
/**
 * True when this page may compile WebAssembly. An extension page whose CSP lacks
 * 'wasm-unsafe-eval' may not; pdf.js's worker runs under the same policy. pdf.js then
 * decodes JPEG 2000, JBIG2 and CCITT images with the JavaScript copies of its decoders
 * (public/pdfjs/wasm/*_nowasm_fallback.js). Telling it up front skips a fetch and a
 * failed compile per decoder, and the console warnings they cause.
 */
function canCompileWasm(): boolean {
  if (wasmAllowed === undefined) {
    try {
      // The smallest valid module: the magic number and version 1.
      new WebAssembly.Module(new Uint8Array([0x00, 0x61, 0x73, 0x6d, 0x01, 0x00, 0x00, 0x00]))
      wasmAllowed = true
    } catch {
      wasmAllowed = false
    }
  }
  return wasmAllowed
}

async function loadLibrary() {
  const pdfjs = await import('pdfjs-dist')
  if (!pdfjs.GlobalWorkerOptions.workerSrc) {
    const worker = await import('pdfjs-dist/build/pdf.worker.min.mjs?url')
    pdfjs.GlobalWorkerOptions.workerSrc = worker.default
  }
  return pdfjs
}

/** Collects the text of a page as lines, in the order pdf.js reports it. */
async function pageLines(page: any): Promise<string[]> {
  const content = await page.getTextContent()
  const lines: string[] = []
  let line = ''
  for (const item of content.items as any[]) {
    if (typeof item.str !== 'string') continue
    line += item.str
    if (item.hasEOL) {
      if (line.trim()) lines.push(line.trim())
      line = ''
    }
  }
  if (line.trim()) lines.push(line.trim())
  return lines
}

// Pages whose text is being read, so concurrent callers share one request per page.
const reading = new WeakMap<PdfPage, Promise<void>>()

/** Pages read at the same time; pdf.js answers them from one worker anyway. */
const READ_AHEAD = 4

/**
 * Reads the text of the given pages, once per page; afterwards their `lines` are set.
 * A page whose text cannot be read gets no lines rather than failing the rest.
 * `onProgress(done, total)` follows the pages still to read.
 */
export async function readPdfText(pages: PdfPage[], onProgress?: (done: number, total: number) => void): Promise<void> {
  const todo = pages.filter((p) => !p.lines)
  let done = 0
  const readOne = (p: PdfPage) => {
    let promise = reading.get(p)
    if (!promise) {
      promise = pageLines(p.page).then(
        (lines) => { p.lines = lines },
        (err) => {
          console.warn('[Opendeck] Could not read the text of a PDF page:', err)
          p.lines = []
        },
      )
      reading.set(p, promise)
    }
    return promise.then(() => onProgress?.(++done, todo.length))
  }
  for (let i = 0; i < todo.length; i += READ_AHEAD) {
    await Promise.all(todo.slice(i, i + READ_AHEAD).map(readOne))
  }
}

/**
 * Opens a PDF and returns one slide-like object per page.
 * `askPassword(wrong)` is called for protected files; return null to cancel.
 */
export async function loadPdf(
  bytes: ArrayBuffer,
  onProgress?: (message: string) => void,
  askPassword: (wrong: boolean) => Promise<string | null> = async () => null,
): Promise<PdfDocument> {
  onProgress?.('Loading the PDF reader…')
  const pdfjs = await loadLibrary()

  onProgress?.('Reading file…')
  const task = pdfjs.getDocument({
    // pdf.js takes ownership of the buffer it is given, so hand it a copy.
    data: new Uint8Array(bytes.slice(0)),
    cMapUrl: dataUrl('cmaps'),
    cMapPacked: true,
    standardFontDataUrl: dataUrl('standard_fonts'),
    wasmUrl: dataUrl('wasm'),
    useWasm: canCompileWasm(),
    iccUrl: dataUrl('iccs'),
  })
  let cancelled = false
  task.onPassword = (update: (password: string) => void, reason: number) => {
    // reason 1 = password needed, 2 = the one given was wrong
    askPassword(reason === 2).then((pw) => {
      if (pw === null) {
        cancelled = true
        void task.destroy()
      } else update(pw)
    })
  }

  let doc: any
  try {
    doc = await task.promise
  } catch (err) {
    if (cancelled) throw new PdfCancelled()
    throw err
  }

  let disposed = false
  const dispose = () => {
    if (disposed) return
    disposed = true
    // Ends the document's worker; pending pdf.js requests reject, and their callers
    // (renders, text layers, text reading) are expected to be finished or aborted.
    void task.destroy().catch(() => undefined)
  }

  try {
    // Only the page sizes are read here; text is read when search, copy or export needs it.
    const pages: PdfPage[] = []
    for (let n = 1; n <= doc.numPages; n++) {
      onProgress?.(`Reading page ${n} of ${doc.numPages}…`)
      const page = await doc.getPage(n)
      const view = page.getViewport({ scale: 1 })
      pages.push({
        kind: 'pdf',
        width: view.width,
        height: view.height,
        shapes: [],
        notes: '',
        animation: null,
        transition: null,
        hidden: false,
        lines: null,
        page,
      })
    }
    if (!pages.length) throw new Error('This PDF has no pages.')
    return { slides: pages as unknown as Slide[], dispose }
  } catch (err) {
    dispose()
    throw err
  }
}

/**
 * Fills `container` with pdf.js's invisible, selectable text for one page at the given
 * scale (CSS pixels per point). Returns a function that cancels a layer still being built.
 */
export async function renderPdfTextLayer(page: any, container: HTMLElement, scale: number): Promise<() => void> {
  const pdfjs = await loadLibrary()
  container.replaceChildren()
  container.classList.add('textLayer')
  container.style.setProperty('--total-scale-factor', String(scale))
  container.style.setProperty('--scale-round-x', '1px')
  container.style.setProperty('--scale-round-y', '1px')
  let layer: any
  try {
    layer = new pdfjs.TextLayer({
      textContentSource: page.streamTextContent(),
      container,
      viewport: page.getViewport({ scale }),
    })
  } catch {
    return () => undefined // the document was disposed while the library loaded
  }
  await layer.render().catch(() => undefined) // a cancelled layer rejects; nothing to show then
  return () => layer.cancel()
}
