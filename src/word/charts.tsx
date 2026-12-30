import { useEffect, useMemo, useRef, useState } from 'react'
import { UndrawnDrawing, useWordZoom, type UndrawnElement } from '@/word/editor'
import { parseChart } from '@/renderer/parse-chart.js'
import { drawChart } from '@/renderer/render-chart.js'
import { parseThemeChain } from '@/renderer/parse-theme.js'
import { openZip, readZipText } from '@/renderer/unzip.js'

/** Draws the document's charts with Opendeck's own chart renderer. */

type Archive = () => ReturnType<typeof openZip>
type Chart = NonNullable<ReturnType<typeof parseChart>>

// Canvases are capped here: a larger one can fail to allocate on some devices.
const MAX_PIXELS = 4096
// Word's own drawing sizes are in points; the page is drawn at 96 px per inch.
const PX_PER_PT = 96 / 72

/** The OOXML tree the editor hands over (read-only): first node where `hit` returns a value. */
type Node = { localName?: unknown; attributes?: unknown; children?: unknown }
function search(root: unknown, hit: (n: Node) => string | null): string | null {
  const stack: unknown[] = [root]
  while (stack.length) {
    const n = stack.pop() as Node | null
    if (!n || typeof n !== 'object') continue
    const found = hit(n)
    if (found) return found
    if (Array.isArray(n.children)) stack.push(...n.children)
  }
  return null
}

/** The value of an attribute by local name, or null when absent or empty. */
function attr(n: Node, name: string): string | null {
  const list = Array.isArray(n.attributes) ? (n.attributes as { localName?: unknown; value?: unknown }[]) : []
  const value = list.find((a) => a.localName === name)?.value
  return typeof value === 'string' && value.trim() ? value.trim() : null
}

/** The relationship id of the chart inside a drawing (c:chart/@r:id). */
const chartRelId = (source: unknown) => search(source, (n) => (n.localName === 'chart' ? attr(n, 'id') : null))

/** The alt text of a drawing (wp:docPr/@descr). */
const altText = (source: unknown) => search(source, (n) => (n.localName === 'docPr' ? attr(n, 'descr') : null))

/** Resolves a relationship target against the part that owns it. */
function resolvePart(owner: string, target: string): string {
  const parts = target.startsWith('/') ? [] : owner.split('/').slice(0, -1)
  for (const seg of target.replace(/^\//, '').split('/')) {
    if (seg === '..') parts.pop()
    else if (seg && seg !== '.') parts.push(seg)
  }
  return parts.join('/')
}

/** The archive path of the chart a relationship points to, or null (external or missing). */
async function chartPath(zip: Awaited<ReturnType<typeof openZip>>, owner: string, id: string) {
  const dir = owner.slice(0, owner.lastIndexOf('/') + 1)
  const rels = await readZipText(zip, `${dir}_rels/${owner.slice(dir.length)}.rels`)
  if (!rels) return null
  const doc = new DOMParser().parseFromString(rels, 'text/xml')
  const rel = Array.from(doc.getElementsByTagName('Relationship')).find((r) => r.getAttribute('Id') === id)
  if (!rel || rel.getAttribute('TargetMode') === 'External') return null
  if (!(rel.getAttribute('Type') ?? '').endsWith('/chart')) return null
  return resolvePart(owner, rel.getAttribute('Target') ?? '')
}

/** Reads and parses one chart. Null when the kind is not drawn or anything in it cannot be read. */
async function loadChart(archive: Archive, source: unknown, owner: string): Promise<Chart | null> {
  const id = chartRelId(source)
  if (!id) return null
  const zip = await archive()
  const part = await chartPath(zip, owner, id)
  const xml = part ? await readZipText(zip, part) : null
  if (!xml) return null
  const theme = await readZipText(zip, 'word/theme/theme1.xml')
  return parseChart(xml, parseThemeChain(null, null, null, theme))
}

/** One archive per open document, opened on the first chart and shared by all of them. */
function archiveOnce(bytes: ArrayBuffer): Archive {
  let zip: ReturnType<typeof openZip> | null = null
  return () => (zip ??= openZip(bytes))
}

function useDevicePixelRatio() {
  const [dpr, setDpr] = useState(() => window.devicePixelRatio || 1)
  useEffect(() => {
    // The media query for the current ratio stops matching when the ratio changes.
    const query = matchMedia(`(resolution: ${dpr}dppx)`)
    const update = () => setDpr(window.devicePixelRatio || 1)
    query.addEventListener('change', update)
    return () => query.removeEventListener('change', update)
  }, [dpr])
  return dpr
}

/** Draws a parsed chart on a white canvas at the editor's zoom and screen density. */
function ChartCanvas({ chart, w, h, label, onFail }: { chart: Chart; w: number; h: number; label: string; onFail: () => void }) {
  const ref = useRef<HTMLCanvasElement>(null)
  const { zoom } = useWordZoom()
  const dpr = useDevicePixelRatio()

  useEffect(() => {
    const canvas = ref.current
    if (!canvas) return
    const scale = Math.min(dpr * PX_PER_PT * zoom, MAX_PIXELS / Math.max(w, h))
    canvas.width = Math.max(1, Math.round(w * scale))
    canvas.height = Math.max(1, Math.round(h * scale))
    const ctx = canvas.getContext('2d')
    if (!ctx) return
    try {
      ctx.fillStyle = '#fff'
      ctx.fillRect(0, 0, canvas.width, canvas.height)
      drawChart(ctx, { chart, x: 0, y: 0, w, h }, scale)
    } catch {
      onFail()
    }
  }, [chart, w, h, zoom, dpr, onFail])

  return <canvas ref={ref} role="img" aria-label={label} style={{ width: '100%', height: '100%', display: 'block' }} />
}

/**
 * One chart box. Until its chart is read, and for kinds Opendeck does not draw, it renders
 * nothing, so the editor keeps its own "not shown" box.
 */
function ChartBox({ element, archive }: { element: UndrawnElement; archive: Archive }) {
  const { source, ownerPartName, bounds } = element
  const [loaded, setLoaded] = useState<{ source: unknown; chart: Chart | null } | null>(null)

  useEffect(() => {
    let live = true
    loadChart(archive, source, ownerPartName.replace(/^\//, '')).catch(() => null).then((chart) => {
      if (live) setLoaded({ source, chart })
    })
    return () => { live = false }
  }, [archive, source, ownerPartName])

  const chart = loaded?.source === source ? loaded.chart : null
  const onFail = useMemo(() => () => setLoaded({ source, chart: null }), [source])
  if (!chart || !bounds || bounds.width <= 0 || bounds.height <= 0) return null
  return (
    <ChartCanvas
      chart={chart}
      w={bounds.width}
      h={bounds.height}
      label={chart.title || altText(source) || 'Chart'}
      onFail={onFail}
    />
  )
}

/** Replaces the editor's "Chart not shown" boxes with charts Opendeck draws. */
export function WordCharts({ bytes }: { bytes: ArrayBuffer }) {
  const archive = useMemo(() => archiveOnce(bytes), [bytes])
  return (
    <UndrawnDrawing kind="chart">
      {(element) => <ChartBox element={element} archive={archive} />}
    </UndrawnDrawing>
  )
}
