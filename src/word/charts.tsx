import { useEffect, useMemo, useRef, useState } from 'react'
import { altText, archiveOnce, loadChart, paintChart, PX_PER_PT, type Archive, type Chart } from '@/word/chartSource'
import { UndrawnDrawing, useWordZoom, type UndrawnElement } from '@/word/editor'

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
    try {
      paintChart(canvas, chart, w, h, dpr * PX_PER_PT * zoom)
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
