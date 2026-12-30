import { Button } from '@/components/ui/button'
import {
  DropdownMenu, DropdownMenuCheckboxItem, DropdownMenuContent, DropdownMenuItem, DropdownMenuTrigger,
} from '@/components/ui/dropdown-menu'
import { RecentMenuGroup } from '@/components/viewer/RecentFiles'
import { REPORT_URL } from '@/components/viewer/MoreMenu'
import { mimeFor, saveBlob } from '@/lib/download'
import type { RecentEntry } from '@/lib/recent'
import { setInvertSlides, useTheme } from '@/lib/theme'

interface Props {
  original: { bytes: ArrayBuffer; name: string } | null
  recent: RecentEntry[]
  onOpenRecent: (entry: RecentEntry) => void
  onChooseFile: () => void
  onNewWord: () => void
  onOpenSettings: () => void
  onPrint: () => void
  /** Null while there is nothing of the user's to save. */
  onSaveAs: (() => void) | null
}

/** The Word header's More menu. */
export function WordMenu({ original, recent, onOpenRecent, onChooseFile, onNewWord, onOpenSettings, onPrint, onSaveAs }: Props) {
  const { invertSlides } = useTheme()
  // The file as it was opened, byte for byte.
  const downloadOriginal = () => {
    if (original) saveBlob(new Blob([original.bytes], { type: mimeFor(original.name) }), original.name)
  }
  return (
    <DropdownMenu>
      <DropdownMenuTrigger render={<Button variant="outline" size="sm" aria-label="More actions" />}>
        More
      </DropdownMenuTrigger>
      <DropdownMenuContent align="end" className="min-w-60">
        <DropdownMenuItem onClick={onChooseFile}>Open another file…</DropdownMenuItem>
        <DropdownMenuItem onClick={onNewWord}>New Word document</DropdownMenuItem>
        <RecentMenuGroup recent={recent} onOpen={onOpenRecent} />
        {onSaveAs && <DropdownMenuItem onClick={onSaveAs}>Save as…</DropdownMenuItem>}
        <DropdownMenuItem onClick={onPrint}>Print…</DropdownMenuItem>
        <DropdownMenuItem disabled={!original} onClick={downloadOriginal}>Download original</DropdownMenuItem>
        <DropdownMenuCheckboxItem checked={invertSlides} onCheckedChange={setInvertSlides}>
          Darken pages in dark mode
        </DropdownMenuCheckboxItem>
        <DropdownMenuItem onClick={onOpenSettings}>Settings…</DropdownMenuItem>
        <DropdownMenuItem onClick={() => window.open(REPORT_URL, '_blank', 'noopener,noreferrer')}>
          Report a problem
        </DropdownMenuItem>
      </DropdownMenuContent>
    </DropdownMenu>
  )
}
