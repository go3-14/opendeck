/** What the header shows about the file. A failed save goes back to 'changed' with an error. */
export type SaveState = 'unchanged' | 'changed' | 'saving' | 'saved'

export interface WordFile {
  state: SaveState
  /** Counts edits, so work started before an edit can tell that it is out of date. */
  revision: number
  /** Saves to the file chosen earlier, or asks where. True when the document was written. */
  save: () => Promise<boolean>
  /** Asks where and saves there; later saves use that file. */
  saveAs: () => Promise<boolean>
  /** Why the last save failed, in words for the user. */
  error: string | null
  clearError: () => void
  /** Set after a save that downloaded a copy because the browser cannot write to files. */
  downloaded: boolean
  /** The file changed on disk since it was last read or written: the user decides. */
  conflict: { name: string; answer: (choice: 'replace' | 'copy' | 'cancel') => void } | null
}

export interface WordFileOptions {
  /** The bytes as opened. */
  opened: ArrayBuffer
  name: string
  /** True for a document opened from a recovery copy: it has unsaved changes from the start. */
  recovered: boolean
  onSaved: (bytes: ArrayBuffer, name: string) => void
}

/** The save state of the open document. */
export function useWordFile(_options: WordFileOptions): WordFile {
  const no = async () => false
  return { state: 'unchanged', revision: 0, save: no, saveAs: no, error: null, clearError: () => {}, downloaded: false, conflict: null }
}
