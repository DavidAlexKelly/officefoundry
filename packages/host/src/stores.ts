import type { DraftStore, PrefStore } from './types'

/** localStorage-backed preferences; `storage` events carry changes made in other tabs */
export function createLocalPrefStore(namespace = 'office'): PrefStore {
  const listeners = new Map<string, Set<(value: unknown) => void>>()
  const full = (key: string) => `${namespace}:${key}`
  const storage = (): Storage | null => {
    try {
      return globalThis.localStorage ?? null
    } catch {
      return null // storage disabled (sandboxed iframe without allow-same-origin)
    }
  }
  const memory = new Map<string, string>()
  const read = (key: string): string | null =>
    storage()?.getItem(full(key)) ?? memory.get(key) ?? null
  const notify = (key: string, value: unknown) => {
    for (const listener of listeners.get(key) ?? []) listener(value)
  }
  if (typeof window !== 'undefined') {
    window.addEventListener('storage', (event) => {
      if (!event.key?.startsWith(`${namespace}:`)) return
      const key = event.key.slice(namespace.length + 1)
      try {
        notify(key, event.newValue == null ? undefined : JSON.parse(event.newValue))
      } catch {
        /* a value another build wrote in another shape */
      }
    })
  }
  return {
    get<T>(key: string, fallback: T): T {
      const raw = read(key)
      if (raw == null) return fallback
      try {
        return JSON.parse(raw) as T
      } catch {
        return fallback
      }
    },
    set<T>(key: string, value: T): void {
      const raw = JSON.stringify(value)
      const s = storage()
      if (s) {
        try {
          s.setItem(full(key), raw)
        } catch {
          memory.set(key, raw) // quota: keep it for this session
        }
      } else memory.set(key, raw)
      notify(key, value)
    },
    subscribe(key, listener) {
      let set = listeners.get(key)
      if (!set) listeners.set(key, (set = new Set()))
      set.add(listener)
      return () => set.delete(listener)
    },
  }
}

const DB_NAME = 'office-drafts'
const STORE = 'drafts'

function openDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, 1)
    request.onupgradeneeded = () => request.result.createObjectStore(STORE)
    request.onsuccess = () => resolve(request.result)
    request.onerror = () => reject(request.error)
  })
}

function tx<T>(
  mode: IDBTransactionMode,
  run: (store: IDBObjectStore) => IDBRequest<T>,
): Promise<T> {
  return openDb().then(
    (db) =>
      new Promise<T>((resolve, reject) => {
        const request = run(db.transaction(STORE, mode).objectStore(STORE))
        request.onsuccess = () => resolve(request.result)
        request.onerror = () => reject(request.error)
      }),
  )
}

/** IndexedDB-backed recovery drafts; without IndexedDB they live for the page's lifetime */
export function createIndexedDbDraftStore(): DraftStore {
  const memory = new Map<string, { name: string; bytes: Uint8Array; savedAt: number }>()
  // a sandboxed frame (a Foundry widget) can refuse IndexedDB: reading it throws
  let usable = false
  try {
    usable = typeof indexedDB !== 'undefined' && indexedDB !== null
  } catch {
    usable = false
  }
  return {
    async put(key, draft) {
      const value = { name: draft.name, bytes: draft.bytes, savedAt: Date.now() }
      if (!usable) return void memory.set(key, value)
      await tx('readwrite', (s) => s.put(value, key)).catch(() => memory.set(key, value))
    },
    async get(key) {
      if (!usable) return memory.get(key) ?? null
      const value = await tx<{ name: string; bytes: Uint8Array; savedAt: number } | undefined>(
        'readonly',
        (s) => s.get(key),
      ).catch(() => memory.get(key))
      return value ?? null
    },
    async delete(key) {
      memory.delete(key)
      if (usable) await tx('readwrite', (s) => s.delete(key)).catch(() => undefined)
    },
  }
}
