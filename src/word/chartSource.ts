import { parseChart } from '@/renderer/parse-chart.js'
import { drawChart } from '@/renderer/render-chart.js'
import { parseThemeChain } from '@/renderer/parse-theme.js'
import { openZip, readZipText } from '@/renderer/unzip.js'

// Reads the charts of a Word file, for the page on screen (charts.tsx) and on paper (print.ts).

export type Archive = () => ReturnType<typeof openZip>
export type Chart = NonNullable<ReturnType<typeof parseChart>>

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
export const altText = (source: unknown) => search(source, (n) => (n.localName === 'docPr' ? attr(n, 'descr') : null))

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
export async function loadChart(archive: Archive, source: unknown, owner: string): Promise<Chart | null> {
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
export function archiveOnce(bytes: ArrayBuffer): Archive {
  let zip: ReturnType<typeof openZip> | null = null
  return () => (zip ??= openZip(bytes))
}

// Canvases are capped here: a larger one can fail to allocate on some devices.
export const MAX_PIXELS = 4096
// Word's own drawing sizes are in points; the page is drawn at 96 px per inch.
export const PX_PER_PT = 96 / 72

/** Draws a chart w by h points large on a white background; `scale` is pixels per point. */
export function paintChart(canvas: HTMLCanvasElement, chart: Chart, w: number, h: number, scale: number) {
  const k = Math.min(scale, MAX_PIXELS / Math.max(w, h))
  canvas.width = Math.max(1, Math.round(w * k))
  canvas.height = Math.max(1, Math.round(h * k))
  const ctx = canvas.getContext('2d')
  if (!ctx) return
  ctx.fillStyle = '#fff'
  ctx.fillRect(0, 0, canvas.width, canvas.height)
  drawChart(ctx, { chart, x: 0, y: 0, w, h }, k)
}
