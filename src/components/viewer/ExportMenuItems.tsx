import { DropdownMenuGroup, DropdownMenuItem, DropdownMenuLabel, DropdownMenuSeparator } from '@/components/ui/dropdown-menu'
import type { ExportsState } from '@/hooks/useExports'

/** The copy, download, print and export items of the More menu. */
export function ExportMenuItems({ exports }: { exports: ExportsState }) {
  const { isPdfDocument, exportingPdf, exporting } = exports
  return (
    <>
      <DropdownMenuSeparator />
      <DropdownMenuGroup>
        <DropdownMenuLabel>This slide</DropdownMenuLabel>
        <DropdownMenuItem onClick={() => void exports.copyImage()}>Copy as image</DropdownMenuItem>
        <DropdownMenuItem onClick={() => void exports.copyText('slide')}>Copy text</DropdownMenuItem>
      </DropdownMenuGroup>
      <DropdownMenuSeparator />
      <DropdownMenuGroup>
        <DropdownMenuLabel>Whole presentation</DropdownMenuLabel>
        <DropdownMenuItem onClick={() => void exports.copyText('all')}>Copy text outline</DropdownMenuItem>
        <DropdownMenuItem disabled={!exports.canDownloadOriginal} onClick={exports.downloadOriginal}>
          {isPdfDocument ? 'Download original PDF' : 'Download original file'}
        </DropdownMenuItem>
        {!isPdfDocument && (
          <DropdownMenuItem disabled={!!exportingPdf} onClick={() => void exports.exportPdfFile()}>
            {exportingPdf ?? 'Export as PDF'}
          </DropdownMenuItem>
        )}
        <DropdownMenuItem onClick={() => void exports.exportMarkdown()}>Export as Markdown</DropdownMenuItem>
        <DropdownMenuItem onClick={() => void exports.printDeck()}>Print…</DropdownMenuItem>
        {!isPdfDocument && (
          <DropdownMenuItem onClick={() => void exports.printDeck(true)}>Print with notes…</DropdownMenuItem>
        )}
      </DropdownMenuGroup>
      <DropdownMenuSeparator />
      <DropdownMenuItem disabled={!!exporting} onClick={exports.exportAll}>
        {exporting ?? 'Export slides as PNGs'}
      </DropdownMenuItem>
    </>
  )
}
