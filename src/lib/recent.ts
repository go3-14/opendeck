// Recently opened presentations, kept on this device only (IndexedDB), so a
// file can be reopened without finding it again. File bytes live in their own
// store so listing the recent files never loads them.

const DB_NAME = 'pptx_recent'
const META = 'meta'
const BYTES = 'bytes'

export const MAX_RECENT = 5
/** Larger files are not kept, so they cannot be reopened after a reload either. */
export const MAX_FILE_BYTES = 60 * 1024 * 1024
const MAX_TOTAL_BYTES = 200 * 1024 * 1024

export interface RecentEntry {
  id: string
  name: string
  size: number
  openedAt: number
  /** The slide that was showing when the file was last viewed (0-based). */
  lastIndex?: number
}

function openDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(DB_NAME, 1)
    req.onupgradeneeded = () => {
      req.result.createObjectStore(META, { keyPath: 'id' })
      req.result.createObjectStore(BYTES)
    }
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

const request = <T,>(req: IDBRequest<T>) =>
  new Promise<T>((resolve, reject) => {
    req.onsuccess = () => resolve(req.result)
    req.onerror = () => reject(req.error)
  })

/** Newest first. */
export async function listRecent(): Promise<RecentEntry[]> {
  const db = await openDb()
  try {
    const all = await request(db.transaction(META).objectStore(META).getAll() as IDBRequest<RecentEntry[]>)
    return all.sort((a, b) => b.openedAt - a.openedAt)
  } finally {
    db.close()
  }
}

/**
 * Remembers a file (replacing an earlier entry of the same name and size, whose last
 * slide is kept). Returns the entry's ID, or null if the file is too large to keep.
 */
export async function addRecent(name: string, bytes: ArrayBuffer): Promise<string | null> {
  if (bytes.byteLength > MAX_FILE_BYTES) return null
  const db = await openDb()
  try {
    const existing = await request(db.transaction(META).objectStore(META).getAll() as IDBRequest<RecentEntry[]>)
    const same = existing.find((e) => e.name === name && e.size === bytes.byteLength)
    const entry: RecentEntry = {
      id: same?.id ?? crypto.randomUUID(),
      name,
      size: bytes.byteLength,
      openedAt: Date.now(),
      lastIndex: same?.lastIndex,
    }

    // Keep the newest few that fit the size budget; drop the rest.
    const keep = [entry, ...existing.filter((e) => e.id !== entry.id).sort((a, b) => b.openedAt - a.openedAt)]
    let total = 0
    const kept = keep.filter((e, i) => {
      total += e.size
      return i < MAX_RECENT && total <= MAX_TOTAL_BYTES
    })
    const dropped = keep.filter((e) => !kept.includes(e))

    const tx = db.transaction([META, BYTES], 'readwrite')
    tx.objectStore(META).put(entry)
    tx.objectStore(BYTES).put(bytes, entry.id)
    for (const e of dropped) {
      tx.objectStore(META).delete(e.id)
      tx.objectStore(BYTES).delete(e.id)
    }
    await done(tx)
    return entry.id
  } finally {
    db.close()
  }
}

/** A remembered file with its bytes, or undefined if either is no longer stored. */
export async function loadRecent(id: string): Promise<{ entry: RecentEntry; bytes: ArrayBuffer } | undefined> {
  const db = await openDb()
  try {
    const tx = db.transaction([META, BYTES])
    const [entry, bytes] = await Promise.all([
      request(tx.objectStore(META).get(id) as IDBRequest<RecentEntry | undefined>),
      request(tx.objectStore(BYTES).get(id) as IDBRequest<ArrayBuffer | undefined>),
    ])
    return entry && bytes ? { entry, bytes } : undefined
  } finally {
    db.close()
  }
}

/** Remembers the slide last viewed in a file. Does nothing if the entry was removed. */
export async function setRecentIndex(id: string, index: number): Promise<void> {
  const db = await openDb()
  try {
    const tx = db.transaction(META, 'readwrite')
    const store = tx.objectStore(META)
    const entry = await request(store.get(id) as IDBRequest<RecentEntry | undefined>)
    if (entry && entry.lastIndex !== index) store.put({ ...entry, lastIndex: index })
    await done(tx)
  } finally {
    db.close()
  }
}

/** Forgets one file: its entry and its stored bytes. */
export async function removeRecent(id: string): Promise<void> {
  const db = await openDb()
  try {
    const tx = db.transaction([META, BYTES], 'readwrite')
    tx.objectStore(META).delete(id)
    tx.objectStore(BYTES).delete(id)
    await done(tx)
  } finally {
    db.close()
  }
}

export async function clearRecent(): Promise<void> {
  const db = await openDb()
  try {
    const tx = db.transaction([META, BYTES], 'readwrite')
    tx.objectStore(META).clear()
    tx.objectStore(BYTES).clear()
    await done(tx)
  } finally {
    db.close()
  }
}
