import {
  DropdownMenuGroup, DropdownMenuItem, DropdownMenuLabel, DropdownMenuSeparator,
} from '@/components/ui/dropdown-menu'
import { XIcon } from '@/components/ui/icons'
import { formatSize } from '@/lib/files'
import type { RecentEntry } from '@/lib/recent'

interface Props {
  recent: RecentEntry[]
  onOpen: (entry: RecentEntry) => void
}

/** The recent-files list on the start screen. */
export function RecentList({ recent, onOpen, onRemove, onClear }: Props & { onRemove: (entry: RecentEntry) => void; onClear: () => void }) {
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
          <li key={entry.id} className="flex items-stretch">
            <button
              type="button"
              className="flex min-w-0 flex-1 items-center justify-between gap-3 px-3 py-2 text-left text-sm hover:bg-accent"
              onClick={() => onOpen(entry)}
            >
              <span className="truncate">{entry.name}</span>
              <span className="shrink-0 text-xs text-muted-foreground">{formatSize(entry.size)}</span>
            </button>
            <button
              type="button"
              className="flex shrink-0 items-center px-2 text-muted-foreground hover:bg-accent hover:text-foreground"
              aria-label={`Remove ${entry.name} from Recent`}
              title="Remove from Recent"
              onClick={() => onRemove(entry)}
            >
              <XIcon className="size-3.5" aria-hidden />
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
