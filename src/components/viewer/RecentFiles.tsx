import {
  DropdownMenuGroup, DropdownMenuItem, DropdownMenuLabel, DropdownMenuSeparator,
} from '@/components/ui/dropdown-menu'
import { formatSize } from '@/lib/files'
import type { RecentEntry } from '@/lib/recent'

interface Props {
  recent: RecentEntry[]
  onOpen: (entry: RecentEntry) => void
}

/** The recent-files list on the start screen. */
export function RecentList({ recent, onOpen, onClear }: Props & { onClear: () => void }) {
  if (!recent.length) return null
  return (
    <section className="mt-4 w-full max-w-sm" aria-label="Recent files">
      <div className="mb-1 flex items-center justify-between text-xs text-muted-foreground">
        <span>Recent</span>
        <button
          type="button"
          className="underline-offset-2 hover:underline"
          onClick={onClear}
        >
          Clear
        </button>
      </div>
      <ul className="divide-y rounded-md border">
        {recent.map((entry) => (
          <li key={entry.id}>
            <button
              type="button"
              className="flex w-full items-center justify-between gap-3 px-3 py-2 text-left text-sm hover:bg-accent"
              onClick={() => onOpen(entry)}
            >
              <span className="truncate">{entry.name}</span>
              <span className="shrink-0 text-xs text-muted-foreground">{formatSize(entry.size)}</span>
            </button>
          </li>
        ))}
      </ul>
    </section>
  )
}

/** The "Recent" group in the More menu. */
export function RecentMenuGroup({ recent, onOpen }: Props) {
  if (!recent.length) return null
  return (
    <>
      <DropdownMenuSeparator />
      <DropdownMenuGroup>
        <DropdownMenuLabel>Recent</DropdownMenuLabel>
        {recent.map((entry) => (
          <DropdownMenuItem key={entry.id} onClick={() => onOpen(entry)}>
            <span className="max-w-64 truncate">{entry.name}</span>
          </DropdownMenuItem>
        ))}
      </DropdownMenuGroup>
      <DropdownMenuSeparator />
    </>
  )
}
