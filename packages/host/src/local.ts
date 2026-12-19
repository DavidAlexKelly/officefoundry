import { createIndexedDbDraftStore, createLocalPrefStore } from './stores'
import { downloadSettledForTests } from './e2e'
import type {
  ExportRequest,
  HostDocument,
  OfficeHost,
  PickOptions,
  SaveRequest,
  SaveResult,
} from './types'

/**
 * A plain browser tab. Picked files keep their FileSystemFileHandle (Chrome,
 * Edge) so Save writes back into the same file; elsewhere Save downloads.
 * Ids are `local/<n>/<name>` so an editor that shows the basename of its
 * "path" shows the file name.
 */

interface FsHandle {
  name: string
  getFile(): Promise<File>
  createWritable(): Promise<{
    write(data: Blob | BufferSource): Promise<void>
    close(): Promise<void>
  }>
}
interface FsWindow {
  showOpenFilePicker?(options: unknown): Promise<FsHandle[]>
  showSaveFilePicker?(options: unknown): Promise<FsHandle>
}

let seq = 0
const handles = new Map<string, FsHandle>()
const localId = (name: string) => `local/${++seq}/${name}`

function pickerTypes(
  accept: readonly string[],
  description: string,
  mime = 'application/octet-stream',
) {
  return [{ description, accept: { [mime]: [...accept] } }]
}

function abortError(error: unknown): boolean {
  return error instanceof DOMException && error.name === 'AbortError'
}

/**
 * A file from the computer through <input type=file>, as a document no host
 * file holds (its id is a fresh local id): for hosts that save elsewhere
 */
export async function pickLocalFile(options: PickOptions): Promise<HostDocument | null> {
  const file = await inputPick(options.accept)
  if (!file) return null
  return {
    id: localId(file.name),
    name: file.name,
    bytes: new Uint8Array(await file.arrayBuffer()),
  }
}

/** <input type=file>, for browsers without the File System Access API */
function inputPick(accept: readonly string[]): Promise<File | null> {
  return new Promise((resolve) => {
    const input = document.createElement('input')
    input.type = 'file'
    input.accept = accept.join(',')
    input.style.display = 'none'
    let settled = false
    const done = (file: File | null) => {
      if (settled) return
      settled = true
      input.remove()
      resolve(file)
    }
    input.addEventListener('change', () => done(input.files?.[0] ?? null))
    input.addEventListener('cancel', () => done(null))
    document.body.appendChild(input)
    input.click()
  })
}

/** hand bytes to the browser's download manager */
export function downloadBytes(name: string, bytes: Uint8Array | Blob, mime: string): void {
  const blob = bytes instanceof Blob ? bytes : new Blob([bytes as BlobPart], { type: mime })
  const url = URL.createObjectURL(blob)
  const a = document.createElement('a')
  a.href = url
  a.download = name
  a.style.display = 'none'
  document.body.appendChild(a)
  a.click()
  a.remove()
  setTimeout(() => URL.revokeObjectURL(url), 30_000)
}

function extOf(name: string): string {
  const dot = name.lastIndexOf('.')
  return dot < 0 ? '' : name.slice(dot)
}

async function writeHandle(handle: FsHandle, bytes: Uint8Array | Blob): Promise<void> {
  const writable = await handle.createWritable()
  await writable.write(bytes instanceof Blob ? bytes : (bytes as BufferSource))
  await writable.close()
}

export function createLocalHost(): OfficeHost {
  const fsw = (typeof window !== 'undefined' ? window : {}) as FsWindow
  const prefs = createLocalPrefStore()

  async function saveAsNew(
    name: string,
    bytes: Uint8Array | Blob,
    mime: string,
  ): Promise<SaveResult> {
    if (fsw.showSaveFilePicker) {
      try {
        const handle = await fsw.showSaveFilePicker({
          suggestedName: name,
          types: pickerTypes([extOf(name) || '.bin'], name, mime),
        })
        await writeHandle(handle, bytes)
        const id = localId(handle.name)
        handles.set(id, handle)
        return { ok: true, id, name: handle.name }
      } catch (error) {
        if (abortError(error)) return { ok: false, canceled: true }
        return { ok: false, error: error instanceof Error ? error.message : String(error) }
      }
    }
    downloadBytes(name, bytes, mime)
    await downloadSettledForTests(name)
    return { ok: true, id: localId(name), name }
  }

  return {
    kind: 'local',
    async initialDocument(): Promise<HostDocument | null> {
      return null
    },
    async pickDocument(options: PickOptions): Promise<HostDocument | null> {
      if (fsw.showOpenFilePicker) {
        try {
          const [handle] = await fsw.showOpenFilePicker({
            types: pickerTypes(options.accept, options.description),
            excludeAcceptAllOption: false,
            multiple: false,
          })
          if (!handle) return null
          const file = await handle.getFile()
          const id = localId(file.name)
          handles.set(id, handle)
          return { id, name: file.name, bytes: new Uint8Array(await file.arrayBuffer()) }
        } catch (error) {
          if (abortError(error)) return null
          // a frame the picker is refused in (a cross-origin widget frame) still
          // has the plain file input
          if (!(error instanceof DOMException && error.name === 'SecurityError')) throw error
        }
      }
      return pickLocalFile(options)
    },
    async saveDocument(request: SaveRequest): Promise<SaveResult> {
      const handle = request.id ? handles.get(request.id) : undefined
      if (request.mode !== 'saveAs' && handle) {
        try {
          await writeHandle(handle, request.bytes)
          return { ok: true, id: request.id!, name: handle.name }
        } catch (error) {
          return { ok: false, error: error instanceof Error ? error.message : String(error) }
        }
      }
      // nothing to write back into: autosave waits for a real save
      if (request.mode === 'auto') return { ok: false, error: 'no-target' }
      return saveAsNew(request.name, request.bytes, request.mime)
    },
    async exportFile(request: ExportRequest): Promise<SaveResult> {
      return saveAsNew(request.name, request.bytes, request.mime)
    },
    async userName(): Promise<string> {
      return prefs.get('authorName', 'Author')
    },
    prefs,
    drafts: createIndexedDbDraftStore(),
  }
}

/** register a document that arrived another way (drag and drop) so later saves download */
export function adoptLocalFile(file: File, bytes: Uint8Array): HostDocument {
  return { id: localId(file.name), name: file.name, bytes }
}
