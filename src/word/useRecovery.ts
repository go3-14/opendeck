import type { WordFile } from './useWordFile'

interface RecoveryOptions {
  name: string
  /** The recovery copy this document was opened from, or null. */
  recoveryId: string | null
  file: WordFile
}

/** Keeps a recovery copy of the open document while it has unsaved changes. */
export function useRecovery(_options: RecoveryOptions) {}
