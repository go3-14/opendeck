// Recovery copies of unsaved Word documents, kept on this device only (IndexedDB), so
// changes survive a crash, a closed tab or a reload.

export interface RecoveryCopy {
  id: string
  name: string
  bytes: ArrayBuffer
  savedAt: number
}

// TODO(phase 5, recovery): see .claude/word/specs/phase5-brief.md
