import { Button } from '@/components/ui/button'
import { ScrollArea } from '@/components/ui/scroll-area'
import { useWordOutline } from '@/word/editor'
import { cn } from '@/lib/utils'

/** The document's headings, at the left. Draws nothing when it has none. */
export function WordOutline() {
  const { items, selectedBlockId, goTo, isEmpty } = useWordOutline()
  if (isEmpty) return null
  return (
    <aside className="flex w-44 shrink-0 flex-col border-r">
      <h2 className="shrink-0 px-3 py-2 text-sm font-medium">Outline</h2>
      <ScrollArea className="min-h-0 flex-1">
        <nav aria-label="Outline" className="flex flex-col gap-0.5 p-2 pt-0">
          {items.map(({ heading, depth }) => {
            const current = heading.blockId === selectedBlockId
            return (
              <Button
                key={heading.blockId}
                variant="ghost"
                size="sm"
                title={heading.text}
                aria-current={current ? 'location' : undefined}
                className={cn('h-auto w-full justify-start truncate py-1 text-left font-normal', current && 'bg-accent text-accent-foreground')}
                // Each level indents a little more than the one above it.
                style={{ paddingLeft: `${0.5 + depth * 0.75}rem` }}
                onClick={() => goTo(heading.blockId)}
              >
                <span className="min-w-0 truncate">{heading.text}</span>
              </Button>
            )
          })}
        </nav>
      </ScrollArea>
    </aside>
  )
}
