import { useEffect, useRef, useState } from 'react'
import { Button } from '@/components/ui/button'
import { Input } from '@/components/ui/input'
import { useWordSearch } from '@/word/editor'
import { cn } from '@/lib/utils'

/** Finds text in the open Word document, and replaces it when the document is being edited. */
export function WordSearchBar({ onClose, editing = false }: { onClose: () => void; editing?: boolean }) {
  const { query, setQuery, matches, activeIndex, next, previous, truncated, isPending, matchCase, setMatchCase, clear, replace, replaceAll } = useWordSearch({ highlight: 'all' })
  const input = useRef<HTMLInputElement>(null)
  const [replacement, setReplacement] = useState('')
  // The control that had the keyboard when the bar opened, given it back when the bar closes.
  const [from] = useState(() => document.activeElement)

  // The library's highlights stay until cleared. Closing unmounts the bar, so clear then.
  // A ref keeps the effect from running on every render if clear changes identity.
  const clearRef = useRef(clear)
  clearRef.current = clear
  useEffect(() => () => {
    clearRef.current()
    if (from instanceof HTMLElement && from.isConnected) from.focus()
  }, [])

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

  // Replace works on the match the caret is on; the first press only selects one.
  const replaceOne = () => { replace(replacement); input.current?.focus() }
  const replaceEvery = () => { replaceAll(replacement); input.current?.focus() }

  return (
    <div className="shrink-0 border-b bg-background" role="search" aria-label="Find in document" data-word-region="search">
      {/* Below 1100 px the field takes a line of its own and the buttons follow it. */}
      <div className="flex items-center gap-2 px-4 py-2 max-[1099px]:flex-wrap">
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
        {/* The count and the buttons go together, so a narrow window never splits Prev from Next. */}
        <div className="flex items-center gap-2 max-[1099px]:flex-wrap">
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
        </div>
        <Button variant="ghost" size="sm" className="ml-auto" onClick={onClose}>Close</Button>
      </div>
      {editing && (
        <div className="flex items-center gap-2 px-4 pb-2 max-[1099px]:flex-wrap">
          <Input
            value={replacement}
            placeholder="Replace with"
            aria-label="Replace with"
            className="h-8 max-w-sm"
            onChange={(e) => setReplacement(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter') { e.preventDefault(); replaceOne() }
              else if (e.key === 'Escape') { e.preventDefault(); onClose() }
            }}
          />
          <Button variant="ghost" size="sm" disabled={!matches.length} onClick={replaceOne}>Replace</Button>
          <Button variant="ghost" size="sm" disabled={!matches.length} onClick={replaceEvery}>Replace all</Button>
        </div>
      )}
    </div>
  )
}
