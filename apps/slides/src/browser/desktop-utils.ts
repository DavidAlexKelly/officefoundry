/**
 * Browser versions of the desktop helpers (packages/electron-utils) the
 * PowerPoint back end still calls. Paths are the page's in-memory files
 * (src/browser/files.ts); preferences live in the host's preference store.
 */
import { getHost } from '@genoffice/host'
import { writeFile } from 'node:fs/promises'
import type {
  Dialog,
  OpenDialogOptions,
  OpenDialogReturnValue,
  SaveDialogOptions,
  SaveDialogReturnValue,
} from './electron'

export { safeExternalUrl } from '../shared/safe-external-url'

/** no headless export in the page */
export const isHeadlessMode = (): boolean => false
export const isHiddenExportPath = (_path: string): boolean => false

/** the browser has no folder to suggest: the name alone */
export function saveAsSuggestion(_sourcePath: string | null | undefined, defaultName: string): string {
  return defaultName
}

export function showOpenDialogWithMemory(
  dialog: Dialog,
  _parent: unknown,
  options: OpenDialogOptions,
): Promise<OpenDialogReturnValue> {
  return dialog.showOpenDialog(options)
}

export function showSaveDialogWithMemory(
  dialog: Dialog,
  _parent: unknown,
  options: SaveDialogOptions,
  _fallbackDir?: unknown,
): Promise<SaveDialogReturnValue> {
  return dialog.showSaveDialog(options)
}

export function recoveryCopyDiskNewer(copyMtimeMs: number, originalMtimeMs: number): boolean {
  return originalMtimeMs >= copyMtimeMs
}

/** comment author: the host's user name, read once at startup (see installAuthorName) */
let authorName = 'Author'
export async function loadAuthorName(): Promise<void> {
  try {
    authorName = (await getHost().userName()) || authorName
  } catch {
    /* keep the default */
  }
}
export const configuredAuthorName = (_app?: unknown): string => authorName

const LEGACY_SKIP_KEY = 'slides.legacyImportSkip'
export function readLegacyImportSkip(_settingsPath: string, kind: string): boolean {
  return getHost().prefs.get<Record<string, boolean>>(LEGACY_SKIP_KEY, {})[kind] === true
}
export function writeLegacyImportSkip(_settingsPath: string, kind: string, skip: boolean): void {
  const map = { ...getHost().prefs.get<Record<string, boolean>>(LEGACY_SKIP_KEY, {}) }
  if (skip) map[kind] = true
  else delete map[kind]
  getHost().prefs.set(LEGACY_SKIP_KEY, map)
}

/** Every path the back end sees was put there by this page (a pick or a drop), so all are granted. */
export function sharedPathGrants() {
  return {
    grant(_wcId: number, _paths: readonly string[]): void {},
    has(_wcId: number, path: string): boolean {
      return typeof path === 'string' && path.startsWith('/')
    },
    release(_wcId: number): void {},
  }
}

export interface ScreenSource {
  id: string
  name: string
  kind: 'screen' | 'window'
  thumbnail: string
}
export interface ScreenCapture {
  mediaType: 'image/png'
  base64: string
  width: number
  height: number
}
/** Insert ▸ Screenshot needs the OS: the page reports it unavailable */
export async function listScreenSources(
  _selfSourceId?: string,
): Promise<{ status: 'ok' | 'denied'; sources: ScreenSource[] }> {
  return { status: 'denied', sources: [] }
}
export async function captureScreenSource(_id: string): Promise<ScreenCapture | null> {
  return null
}

/** the in-memory file system has no torn writes to guard against */
export async function atomicWriteFile(filePath: string, data: Uint8Array): Promise<void> {
  await writeFile(filePath, data)
}
export async function atomicWriteVia(
  filePath: string,
  write: (path: string) => Promise<void>,
): Promise<void> {
  await write(filePath)
}
