import type { RecentEntry } from '@/lib/recent'

export interface WordHeaderProps {
  filename: string
  /** The file exactly as it was opened, for "Download original". */
  original: { bytes: ArrayBuffer; name: string } | null
  outlineOpen: boolean
  onToggleOutline: () => void
  searchOpen: boolean
  onToggleSearch: () => void
  recent: RecentEntry[]
  onOpenRecent: (entry: RecentEntry) => void
  onChooseFile: () => void
  onOpenSettings: () => void
  onPrint: () => void
}

/** The toolbar above an open Word document. */
export function WordHeader({ filename }: WordHeaderProps) {
  return (
    <header className="flex h-12 shrink-0 items-center gap-2 border-b px-4">
      <span className="min-w-0 truncate text-sm font-medium">{filename}</span>
    </header>
  )
}
