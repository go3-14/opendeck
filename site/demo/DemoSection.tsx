import { Component, Suspense, lazy, type ReactNode } from 'react'
import { useInView } from '../hooks/useInView'
import preview from '../../store/screenshots/1-view.jpg'

// The renderer is only downloaded once the demo is scrolled into view.
const Demo = lazy(() => import('./Demo'))

function Placeholder({ text }: { text: string }) {
  return (
    <div className="relative">
      <img src={preview} width={1280} height={800} alt="Opendeck showing a slide with a chart" className="block w-full opacity-60" />
      <p role="status" className="absolute inset-x-0 bottom-3 mx-auto w-fit rounded-full border bg-background px-4 py-1.5 text-sm shadow">{text}</p>
    </div>
  )
}

/** If the demo's code cannot be fetched, the screenshot stays. */
class Fallback extends Component<{ children: ReactNode }, { failed: boolean }> {
  state = { failed: false }
  static getDerivedStateFromError() {
    return { failed: true }
  }
  render() {
    return this.state.failed ? <Placeholder text="The demo could not be loaded. Try reloading the page." /> : this.props.children
  }
}

export function DemoSection() {
  const [ref, seen] = useInView<HTMLDivElement>(0.05)
  return (
    <div ref={ref} className="overflow-hidden rounded-xl border bg-card shadow-2xl shadow-primary/10">
      <Fallback>
        <Suspense fallback={<Placeholder text="Loading the demo…" />}>
          {seen ? <Demo /> : <Placeholder text="Loading the demo…" />}
        </Suspense>
      </Fallback>
    </div>
  )
}
