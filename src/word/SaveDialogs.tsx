import type { WordFile } from './useWordFile'

interface SaveDialogsProps {
  name: string
  file: WordFile
  /** Set while the user is asked about unsaved changes; answers whether to leave. */
  leaving: ((leave: boolean) => void) | null
}

/** The questions about saving: the file changed on disk, and unsaved changes on leaving. */
export function SaveDialogs(_props: SaveDialogsProps) {
  return null
}
