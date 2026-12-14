import { Button } from '@/components/ui/button'
import {
  DropdownMenu, DropdownMenuCheckboxItem, DropdownMenuContent, DropdownMenuItem, DropdownMenuTrigger,
} from '@/components/ui/dropdown-menu'
import { ExportMenuItems } from '@/components/viewer/ExportMenuItems'
import { RecentMenuGroup } from '@/components/viewer/RecentFiles'
import type { ExportsState } from '@/hooks/useExports'
import type { RecentEntry } from '@/lib/recent'
import { setInvertSlides, useTheme } from '@/lib/theme'
import { version } from '../../../public/manifest.json'

/**
 * The bug-report form (.github/ISSUE_TEMPLATE/bug.yml) with its `version` field filled in.
 * Nothing else goes into the URL: no file name, no slide content, no settings.
 */
export const REPORT_URL = `https://github.com/go3-14/opendeck/issues/new?${new URLSearchParams({ template: 'bug.yml', version })}`

interface Props {
  recent: RecentEntry[]
  onOpenRecent: (entry: RecentEntry) => void
  onChooseFile: () => void
  onOpenSettings: () => void
  exports: ExportsState
}

/** The header's "More" menu. Its sections live in their own components. */
export function MoreMenu({ recent, onOpenRecent, onChooseFile, onOpenSettings, exports }: Props) {
  const themeState = useTheme()
  return (
    <DropdownMenu>
      <DropdownMenuTrigger render={<Button variant="outline" size="sm" aria-label="More actions" />}>
        More
      </DropdownMenuTrigger>
      <DropdownMenuContent align="end" className="min-w-60">
        <DropdownMenuItem onClick={onChooseFile}>Open another file…</DropdownMenuItem>
        <RecentMenuGroup recent={recent} onOpen={onOpenRecent} />
        <ExportMenuItems exports={exports} />
        <DropdownMenuCheckboxItem checked={themeState.invertSlides} onCheckedChange={setInvertSlides}>
          Invert slides in dark mode
        </DropdownMenuCheckboxItem>
        <DropdownMenuItem onClick={onOpenSettings}>Settings…</DropdownMenuItem>
        <DropdownMenuItem onClick={() => window.open(REPORT_URL, '_blank', 'noopener,noreferrer')}>
          Report a problem
        </DropdownMenuItem>
      </DropdownMenuContent>
    </DropdownMenu>
  )
}
