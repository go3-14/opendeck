import JSZip from 'jszip'
import { unzipPptx } from '@/renderer/unzip.js'
import { parseThemeChain } from '@/renderer/parse-theme.js'
import { parseSlide, parseSlideSize } from '@/renderer/parse-slide.js'
import { renderSlide } from '@/renderer/render-canvas.js'
import { clearXmlCache } from '@/renderer/xml.js'
import { saveBlob } from './download'

export type Slide = ReturnType<typeof parseSlide>

/** Parsing gives the page a chance to paint (the progress message) at least this often. */
const YIELD_EVERY_MS = 50

/**
 * Lets the browser paint once, then continues. A hidden tab paints nothing and
 * throttles timers, so there it continues straight away.
 */
function nextFrame(): Promise<void> {
  if (document.hidden) return Promise.resolve()
  return new Promise((resolve) => {
    // rAF also stops if the tab is hidden while waiting; the timer covers that.
    const fallback = setTimeout(resolve, 100)
    requestAnimationFrame(() => {
      clearTimeout(fallback)
      setTimeout(resolve, 0) // after the frame is painted
    })
  })
}

/**
 * Whether the slide XML marks the slide hidden (show="0" on its root element),
 * read from the text so it works when the slide itself could not be parsed.
 */
function isHiddenSlideXml(xml: string): boolean {
  // The root element: the first tag that is not a declaration, comment or processing instruction.
  const tag = /<(?![?!])[^>]*>/.exec(xml)?.[0] ?? ''
  return /\sshow\s*=\s*(["'])0\1/.test(tag)
}

/**
 * Stands in for a slide that could not be parsed: same size as the others, no
 * shapes, and an `error` that render-canvas.js draws as a placeholder. It keeps
 * the slide's hidden flag, so the slideshow still skips it.
 */
function unreadableSlide(slideSize: { width: number; height: number }, notes: string | undefined, hidden: boolean, err: unknown): Slide {
  return {
    width: slideSize.width,
    height: slideSize.height,
    background: { type: 'solid', color: '#ffffff' },
    shapes: [],
    animation: null,
    transition: null,
    notes: notes || '',
    hidden,
    error: err instanceof Error ? err.message : String(err),
  } as Slide
}

/** unzip → parse theme + slides. Throws on invalid files; a slide that fails on its own becomes a placeholder. */
export async function loadPptx(
  bytes: ArrayBuffer,
  onProgress?: (message: string) => void,
): Promise<Slide[]> {
  clearXmlCache()
  onProgress?.('Reading file…')
  const {
    slideXmls, layoutXmls, masterXmls, themeXml, themeXmls, themePath, themePaths, media,
    slideRels, imageRels, vmlImages, diagrams, charts, links, notes, tableStylesXml, presentationXml, slidePaths, layoutPaths, masterPaths,
  } = await unzipPptx(bytes)

  if (!slideXmls.length) throw new Error('No slides found in this file.')

  const slideSize = parseSlideSize(presentationXml)
  const slides: Slide[] = []

  let lastYield = performance.now()
  for (let i = 0; i < slideXmls.length; i++) {
    onProgress?.(`Parsing slide ${i + 1} of ${slideXmls.length}…`)
    if (performance.now() - lastYield > YIELD_EVERY_MS) {
      await nextFrame()
      lastYield = performance.now()
    }
    try {
      const rels = slideRels.get(slidePaths[i]) ?? { layoutPath: null, masterPath: null }
      const layoutIdx = layoutPaths.indexOf(rels.layoutPath ?? '')
      const masterIdx = masterPaths.indexOf(rels.masterPath ?? '')
      const layoutXml = layoutXmls[layoutIdx >= 0 ? layoutIdx : 0] || null
      const masterXml = masterXmls[masterIdx >= 0 ? masterIdx : 0] || null
      const slideTheme = (rels.masterPath && themeXmls.get(rels.masterPath)) || themeXml

      const themeCtx = parseThemeChain(slideXmls[i], layoutXml, masterXml, slideTheme)
      slides.push(
        parseSlide(slideXmls[i], themeCtx, media, slideSize, imageRels.get(slidePaths[i]) || new Map(), {
          layoutXml,
          masterXml,
          // The theme actually used above, so its picture fills resolve against its own relationships.
          themeImageRels: imageRels.get((rels.masterPath && themePaths.get(rels.masterPath)) || themePath || ''),
          layoutImageRels: imageRels.get(layoutPaths[layoutIdx >= 0 ? layoutIdx : 0]) || new Map(),
          masterImageRels: imageRels.get(masterPaths[masterIdx >= 0 ? masterIdx : 0]) || new Map(),
          links: links.get(slidePaths[i]),
          layoutLinks: links.get(layoutPaths[layoutIdx >= 0 ? layoutIdx : 0]),
          masterLinks: links.get(masterPaths[masterIdx >= 0 ? masterIdx : 0]),
          slideNumber: i + 1,
          vmlImages: vmlImages.get(slidePaths[i]),
          layoutVmlImages: vmlImages.get(layoutPaths[layoutIdx >= 0 ? layoutIdx : 0]),
          masterVmlImages: vmlImages.get(masterPaths[masterIdx >= 0 ? masterIdx : 0]),
          diagrams: diagrams.get(slidePaths[i]),
          charts: charts.get(slidePaths[i]),
          notes: notes.get(slidePaths[i]),
          tableStylesXml,
          presentationXml,
        }),
      )
    } catch (err) {
      console.warn(`[Opendeck] Slide ${i + 1} could not be read:`, err)
      slides.push(unreadableSlide(slideSize, notes.get(slidePaths[i]), isHiddenSlideXml(slideXmls[i] ?? ''), err))
    }
  }
  // The models hold everything they need (nothing parses XML after this), so the
  // parsed documents can go instead of staying alive until the next file is opened.
  clearXmlCache()
  return slides
}

/** Renders every slide at 2x and downloads them as a ZIP of PNGs. */
export async function exportSlidesAsZip(
  slides: Slide[],
  filename: string,
  onProgress?: (done: number, total: number) => void,
): Promise<void> {
  const zip = new JSZip()
  const pad = String(slides.length).length

  for (let i = 0; i < slides.length; i++) {
    onProgress?.(i, slides.length)
    const canvas = document.createElement('canvas')
    await renderSlide(slides[i], canvas, 2, 1)
    const blob = await new Promise<Blob | null>((resolve) => canvas.toBlob(resolve, 'image/png'))
    if (blob) zip.file(`slide_${String(i + 1).padStart(pad, '0')}.png`, blob)
    await new Promise((r) => setTimeout(r, 0)) // let the UI breathe
  }
  onProgress?.(slides.length, slides.length)

  saveBlob(await zip.generateAsync({ type: 'blob' }), `${filename.replace(/\.[^.]+$/, '')}_slides.zip`)
}
