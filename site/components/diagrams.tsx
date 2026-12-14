// Diagrams drawn with plain HTML: they follow the theme, reflow on phones and read in order.
import { cn } from '@/lib/utils'
import { ArrowIcon, LockIcon } from './icons'

export interface Step {
  title: string
  text: string
}

/** Boxes joined by arrows: a row on wide screens, a column on narrow ones. */
export function Chain({ steps, className }: { steps: Step[]; className?: string }) {
  return (
    <ol className={cn('flex flex-col items-stretch gap-2 lg:flex-row', className)}>
      {steps.map((s, i) => (
        <li key={s.title} className="flex flex-1 flex-col items-center gap-2 lg:flex-row">
          {i > 0 && <ArrowIcon className="size-5 shrink-0 rotate-90 text-primary lg:rotate-0" />}
          <div className="w-full flex-1 self-stretch rounded-lg border bg-card p-4 text-center">
            <p className="font-semibold">{s.title}</p>
            <p className="mt-1 text-sm text-muted-foreground">{s.text}</p>
          </div>
        </li>
      ))}
    </ol>
  )
}

/** A chain inside a dashed frame: everything in it happens on the visitor's computer. */
export function FlowDiagram() {
  return (
    <figure className="rounded-2xl border-2 border-dashed border-primary/40 p-4 sm:p-6">
      <figcaption className="mb-4 flex items-center justify-center gap-2 text-sm font-medium">
        <LockIcon className="size-4 text-primary" /> All of this happens on your device. There is no server.
      </figcaption>
      <Chain
        steps={[
          { title: 'Your file', text: 'Picked, dropped, downloaded or right-clicked' },
          { title: 'Unpack', text: 'The zip is opened in memory' },
          { title: 'Read', text: 'Theme, layouts and slides become a model' },
          { title: 'Draw', text: 'Each slide is painted on a canvas' },
        ]}
      />
    </figure>
  )
}
