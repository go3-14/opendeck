import { useCallback, useEffect, useState } from 'react'
import { clearRecent, listRecent, type RecentEntry } from '@/lib/recent'

/** The recent-files list, read from IndexedDB on start and after every change. */
export function useRecent() {
  const [recent, setRecent] = useState<RecentEntry[]>([])

  const refresh = useCallback(() => {
    listRecent().then(setRecent).catch(() => setRecent([]))
  }, [])
  useEffect(refresh, [refresh])

  const clear = useCallback(() => void clearRecent().then(refresh), [refresh])

  return { recent, refresh, clear }
}

export type RecentState = ReturnType<typeof useRecent>
