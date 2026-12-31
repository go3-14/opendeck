// Recovery copies of unsaved Word documents, kept on this device only (IndexedDB), so
// changes survive a crash, a closed tab or a reload.

export interface RecoveryCopy {
  id: string
  name: string
  bytes: ArrayBuffer
  savedAt: number
}

const DB_NAME = 'opendeck-recovery'
const STORE = 'copies'
const MAX_AGE_MS = 30 * 24 * 60 * 60 * 1000
/** Larger documents are not kept, so the copy cannot fill the device. */
export const MAX_COPY_BYTES = 100 * 1024 * 1024
/** A copy whose document is still open in a tab is not offered; a reload may take a moment to release it. */
const RECHECK_MS = 500

const lockName = (id: string) => `opendeck-word-${id}`

function openDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(DB_NAME, 1)
    req.onupgradeneeded = () => req.result.createObjectStore(STORE, { keyPath: 'id' })
    req.onsuccess = () => resolve(req.result)
    req.onerror = () => reject(req.error)
  })
}

const done = (tx: IDBTransaction) =>
  new Promise<void>((resolve, reject) => {
    tx.oncomplete = () => resolve()
    tx.onerror = () => reject(tx.error)
    tx.onabort = () => reject(tx.error)
  })

/** Stores a copy, replacing the one with the same ID. Rejects if the copy cannot be stored. */
export async function keepCopy(copy: RecoveryCopy): Promise<void> {
  const db = await openDb()
  try {
    const tx = db.transaction(STORE, 'readwrite')
    tx.objectStore(STORE).put(copy)
    await done(tx)
  } finally {
    db.close()
  }
}

/** Deletes a copy. Storage errors are ignored: the copy is then offered again, which is harmless. */
export async function dropCopy(id: string): Promise<void> {
  try {
    const db = await openDb()
    try {
      const tx = db.transaction(STORE, 'readwrite')
      tx.objectStore(STORE).delete(id)
      await done(tx)
    } finally {
      db.close()
    }
  } catch {
    // Nothing to do: the copy stays until the next start or its 30 days run out.
  }
}

/**
 * Holds the lock of a copy while its document is open. The copy is not offered while the
 * lock is held. Returns the function that releases the lock.
 */
export function holdCopy(id: string): () => void {
  if (typeof navigator === 'undefined' || !navigator.locks) return () => {}
  let release: () => void = () => {}
  const held = new Promise<void>((resolve) => { release = resolve })
  navigator.locks.request(lockName(id), () => held).catch(() => {})
  return () => release()
}

/** The names of the locks held right now. Without Web Locks nothing is known: none are held. */
async function heldLocks(): Promise<Set<string>> {
  if (typeof navigator === 'undefined' || !navigator.locks) return new Set()
  const { held = [] } = await navigator.locks.query()
  return new Set(held.map((lock) => lock.name ?? ''))
}

/**
 * The copies to offer, newest first: copies older than 30 days are deleted first, and
 * copies whose document is still open in some tab are left out. Never rejects.
 */
export async function offeredCopies(): Promise<RecoveryCopy[]> {
  try {
    const db = await openDb()
    let all: RecoveryCopy[]
    try {
      const tx = db.transaction(STORE, 'readwrite')
      const store = tx.objectStore(STORE)
      all = await new Promise<RecoveryCopy[]>((resolve, reject) => {
        const req = store.getAll() as IDBRequest<RecoveryCopy[]>
        req.onsuccess = () => resolve(req.result)
        req.onerror = () => reject(req.error)
      })
      const cutoff = Date.now() - MAX_AGE_MS
      for (const copy of all) if (copy.savedAt < cutoff) store.delete(copy.id)
      await done(tx)
    } finally {
      db.close()
    }

    const fresh = all.filter((copy) => copy.savedAt >= Date.now() - MAX_AGE_MS)
    let held = await heldLocks()
    // A document that was open just before a reload may still hold its lock for a moment.
    if (fresh.some((copy) => held.has(lockName(copy.id)))) {
      await new Promise((resolve) => setTimeout(resolve, RECHECK_MS))
      held = await heldLocks()
    }
    return fresh
      .filter((copy) => !held.has(lockName(copy.id)))
      .sort((a, b) => b.savedAt - a.savedAt)
  } catch {
    return []
  }
}
