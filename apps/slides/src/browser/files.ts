/**
 * The PowerPoint back end (src/main, shared with the desktop build) reads and
 * writes decks by path. In the page those paths live in the in-memory file
 * system, and this module ties them to the host:
 *
 * - a deck the host hands over (File ▸ Open, the initial document) is put at
 *   /open/<n>/<name> and remembered with its host id;
 * - a Save As path is made up under /docs/<n>/<name>;
 * - when the back end finishes writing one of those paths, the bytes go to
 *   host.saveDocument (an id it already has: save over it; none: save as new);
 * - anything written under /exports/ (PDF, pictures, video) goes to
 *   host.exportFile and is dropped from memory;
 * - the back end's crash-recovery copies (/tmp/slides-autosave) are mirrored
 *   into the host's draft store, and put back before a deck opens, so the
 *   recovery prompt survives a reload.
 */
import { basename } from 'node:path'
import { createHash } from 'node:crypto'
import { getHost } from '@genoffice/host'
import {
  mkdirSync,
  onFileRemoved,
  onFileWritten,
  putFile,
  rmSync,
  takeFile,
} from '@genoffice/host/memfs'

const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
const MIME_BY_EXT: Record<string, string> = {
  pptx: PPTX_MIME,
  pptm: 'application/vnd.ms-powerpoint.presentation.macroEnabled.12',
  ppsx: 'application/vnd.openxmlformats-officedocument.presentationml.slideshow',
  potx: 'application/vnd.openxmlformats-officedocument.presentationml.template',
  pdf: 'application/pdf',
  html: 'text/html',
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  svg: 'image/svg+xml',
  mp4: 'video/mp4',
  webm: 'video/webm',
  txt: 'text/plain',
  rtf: 'application/rtf',
}
export const mimeOf = (name: string): string =>
  MIME_BY_EXT[name.split('.').pop()?.toLowerCase() ?? ''] ?? 'application/octet-stream'

interface Tracked {
  /** host id; null until the first save of a new document lands */
  id: string | null
  name: string
}
const tracked = new Map<string, Tracked>()
let seq = 0

/** where src/main/slides-main.ts (autosavePathFor) keeps a deck's recovery copy */
const RECOVERY_DIR = '/tmp/slides-autosave/'
const recoveryPathFor = (path: string): string =>
  `${RECOVERY_DIR}${createHash('sha1').update(path).digest('hex').slice(0, 16)}.pptx`
const draftKey = (recoveryPath: string): string => `slides:${recoveryPath}`

/**
 * Remember a document the host handed over; returns its path for the back end.
 * The path is stable for one host id, so a recovery copy written before a
 * reload is found again.
 */
/**
 * A file name as one path segment: a document name comes from the host (a
 * Foundry object property anyone with edit rights can set), so separators and
 * dot segments must not move the file elsewhere in the in-memory file system
 * (an `/exports/` path would leave as a download).
 */
export function safeFileName(name: string): string {
  const cleaned = String(name)
    // eslint-disable-next-line no-control-regex -- control characters are what is being removed
    .replace(/[\\/\u0000-\u001f]/g, '_')
    .replace(/^\.+/, '_')
    .slice(0, 255)
  return cleaned || 'Untitled'
}

export async function adoptHostDocument(doc: {
  id: string
  name: string
  bytes: Uint8Array
}): Promise<string> {
  const name = safeFileName(doc.name)
  // a file from the computer has no host id: its own folder still (an empty
  // segment would fold into its parent, and the save would miss the document)
  const path = `/open/${encodeURIComponent(doc.id || `local-${++seq}`)}/${name}`
  putFile(path, doc.bytes.slice())
  tracked.set(path, { id: doc.id, name })
  try {
    const recovery = recoveryPathFor(path)
    const draft = await getHost().drafts.get(draftKey(recovery))
    if (draft) putFile(recovery, draft.bytes)
  } catch {
    /* no draft store: no recovery */
  }
  return path
}

/** a file the user picked that is not a host document (picture, font, outline) */
export function adoptLocalFile(name: string, bytes: Uint8Array): string {
  const path = `/picked/${++seq}/${safeFileName(name)}`
  putFile(path, bytes)
  return path
}

/** a path a Save As will write a new document to */
export function newDocumentPath(name: string): string {
  const dir = `/docs/${++seq}`
  mkdirSync(dir, { recursive: true })
  const file = safeFileName(name)
  const path = `${dir}/${file}`
  tracked.set(path, { id: null, name: file })
  return path
}

/** a path an export will write to; the file leaves through host.exportFile */
export function newExportPath(name: string): string {
  const dir = `/exports/${++seq}`
  mkdirSync(dir, { recursive: true })
  return `${dir}/${safeFileName(name)}`
}

/** a folder an export of several files (slide pictures) writes into */
export function newExportDir(): string {
  const dir = `/exports/${++seq}`
  mkdirSync(dir, { recursive: true })
  return dir
}

/** the host document behind a path; its id is null until a new document's first save */
export function trackedDocument(path: string): { id: string | null; name: string } | null {
  return tracked.get(path) ?? null
}

/** the host id behind a path, for draft keys and titles */
export function hostIdOf(path: string): string | null {
  return tracked.get(path)?.id ?? null
}

type SaveErrorHandler = (message: string) => void
let onSaveError: SaveErrorHandler = (message) => console.error('[slides] save failed:', message)
export function setSaveErrorHandler(handler: SaveErrorHandler): void {
  onSaveError = handler
}

/** saves still being handed to the host, so the page can wait before it unloads */
const inFlight = new Set<Promise<void>>()
export const pendingSaves = (): Promise<unknown> => Promise.all([...inFlight])

type HostOutcome = { ok: true } | { ok: false; error?: string; canceled?: boolean }

/** host saves a caller is waiting on: their failure is the caller's to report */
const awaited = new Set<string>()
/** the host save of each path, while it runs */
const hostJobs = new Map<string, Promise<HostOutcome>>()

async function persist(path: string): Promise<HostOutcome> {
  const entry = tracked.get(path)
  if (!entry) return { ok: true }
  const bytes = takeFile(path)
  const result = await getHost().saveDocument({
    id: entry.id,
    name: entry.name,
    bytes,
    mime: mimeOf(entry.name),
    mode: entry.id ? 'save' : 'saveAs',
  })
  if (result.ok) {
    entry.id = result.id
    return { ok: true }
  }
  const error = result.error ?? 'The document could not be saved.'
  if (!result.canceled && !awaited.has(path)) onSaveError(error)
  return { ok: false, error, canceled: result.canceled }
}

/**
 * Wait until the bytes just written to `path` have reached the host. A Save
 * reports success only then: the in-memory file is not the user's document,
 * the host's copy is.
 */
export async function settleHostSave(path: string): Promise<HostOutcome> {
  const job = hostJobs.get(path)
  if (!job) return { ok: true }
  awaited.add(path)
  try {
    return await job
  } catch (error) {
    return { ok: false, error: error instanceof Error ? error.message : String(error) }
  } finally {
    awaited.delete(path)
  }
}

async function exportOut(path: string): Promise<void> {
  const name = basename(path)
  const bytes = takeFile(path)
  rmSync(path, { force: true })
  const result = await getHost().exportFile({ name, bytes, mime: mimeOf(name) })
  if (!result.ok && !result.canceled) onSaveError(result.error ?? 'The file could not be exported.')
}

let installed = false
export function installFileBridge(): void {
  if (installed) return
  installed = true
  onFileRemoved((path) => {
    if (path.startsWith(RECOVERY_DIR))
      void getHost()
        .drafts.delete(draftKey(path))
        .catch(() => undefined)
  })
  onFileWritten((path) => {
    let job: Promise<void> | null = null
    if (path.startsWith(RECOVERY_DIR)) {
      void getHost()
        .drafts.put(draftKey(path), { name: basename(path), bytes: takeFile(path) })
        .catch(() => undefined)
      return
    }
    if (path.startsWith('/exports/')) job = exportOut(path)
    else if (tracked.has(path)) {
      const hostJob = persist(path)
      hostJobs.set(path, hostJob)
      void hostJob
        .finally(() => {
          if (hostJobs.get(path) === hostJob) hostJobs.delete(path)
        })
        .catch(() => undefined)
      job = hostJob.then(() => undefined)
    }
    if (!job) return
    const settled = job.catch((error) => {
      if (!awaited.has(path)) onSaveError(error instanceof Error ? error.message : String(error))
    })
    inFlight.add(settled)
    void settled.finally(() => inFlight.delete(settled))
  })
}
