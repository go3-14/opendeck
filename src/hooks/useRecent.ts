import { useCallback, useEffect, useState } from 'react'
import { clearRecent, listRecent, removeRecent, type RecentEntry } from '@/lib/recent'

/** The recent-files list, read from IndexedDB on start and after every change. */
export function useRecent() {
  const [recent, setRecent] = useState<RecentEntry[]>([])

  const refresh = useCallback(() => {
    listRecent().then(setRecent).catch(() => setRecent([]))
  }, [])
  useEffect(refresh, [refresh])

  const clear = useCallback(() => void clearRecent().then(refresh), [refresh])
  /** Forgets one file, bytes included. */
  const remove = useCallback((id: string) => void removeRecent(id).then(refresh, refresh), [refresh])

  return { recent, refresh, clear, remove }
}

export type RecentState = ReturnType<typeof useRecent>
