import { useEffect, useState } from 'react'
import { Button } from '@/components/ui/button'
import { useWordStatus } from '@/word/editor'
import { scanWord } from '@/word/scan'

/**
 * Says which content stays in the file but is not shown here. Scans once the first pages are
 * drawn, so the scan never holds up the document. Draws nothing while scanning, when there is
 * nothing to say, or after Dismiss.
 */
export function WordNotice({ bytes }: { bytes: ArrayBuffer }) {
  const { opening, failure } = useWordStatus()
  const [found, setFound] = useState<string[]>([])
  const [dismissed, setDismissed] = useState(false)

  useEffect(() => {
    if (opening || failure) return
    let live = true
    void scanWord(bytes).then((list) => { if (live) setFound(list) })
    // A result that arrives after the document is closed is dropped.
    return () => { live = false }
  }, [bytes, opening, failure])

  if (dismissed || failure || !found.length) return null
  const ending = found.length === 1 ? 'It stays in the file.' : 'They stay in the file.'
  return (
    <div role="status" data-word-region="notice" className="flex items-center gap-3 border-b bg-muted px-4 py-2 text-sm">
      <p className="min-w-0 flex-1">Not shown here: {found.join(', ')}. {ending}</p>
      <Button variant="ghost" size="sm" onClick={() => setDismissed(true)}>Dismiss</Button>
    </div>
  )
}
