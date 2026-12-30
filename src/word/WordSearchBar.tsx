import { useEffect, useRef } from 'react'
import { Button } from '@/components/ui/button'
import { Input } from '@/components/ui/input'
import { useWordSearch } from '@/word/editor'
import { cn } from '@/lib/utils'

/** Finds text in the open Word document. */
export function WordSearchBar({ onClose }: { onClose: () => void }) {
  const { query, setQuery, matches, activeIndex, next, previous, truncated, isPending, matchCase, setMatchCase, clear } = useWordSearch({ highlight: 'all' })
  const input = useRef<HTMLInputElement>(null)

  // The library's highlights stay until cleared. Closing unmounts the bar, so clear then.
  // A ref keeps the effect from running on every render if clear changes identity.
  const clearRef = useRef(clear)
  clearRef.current = clear
  useEffect(() => () => clearRef.current(), [])

  useEffect(() => {
    input.current?.focus()
    input.current?.select()
  }, [])

  // Moving to a match can take focus into the page. Give it back so Enter keeps working.
  const step = (move: () => boolean) => {
    move()
    input.current?.focus()
  }

  // While a new query is waiting for its debounce, the old count would be wrong, so say nothing.
  const count = !query.trim() || isPending ? ''
    : matches.length ? `${Math.max(activeIndex, 0) + 1} / ${matches.length}${truncated ? '+' : ''}`
    : 'No results'

  return (
    <div className="shrink-0 border-b" role="search">
      <div className="flex items-center gap-2 px-4 py-2">
        <Input
          ref={input}
          value={query}
          placeholder="Search document"
          aria-label="Search document"
          className="h-8 max-w-sm"
          onChange={(e) => setQuery(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === 'Enter') { e.preventDefault(); step(e.shiftKey ? previous : next) }
            else if (e.key === 'Escape') { e.preventDefault(); onClose() }
          }}
        />
        <span role="status" className="min-w-24 text-sm text-muted-foreground">{count}</span>
        <Button variant="ghost" size="sm" disabled={!matches.length} onClick={() => step(previous)}>Prev</Button>
        <Button variant="ghost" size="sm" disabled={!matches.length} onClick={() => step(next)}>Next</Button>
        <Button
          variant="ghost"
          size="sm"
          aria-pressed={matchCase}
          className={cn(matchCase && 'bg-accent text-accent-foreground')}
          onClick={() => setMatchCase(!matchCase)}
        >
          Match case
        </Button>
        <Button variant="ghost" size="sm" className="ml-auto" onClick={onClose}>Close</Button>
      </div>
    </div>
  )
}
