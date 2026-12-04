/**
 * The user's own fonts. The browser build downloads nothing: there is no font
 * catalog, and a font the user picks from their computer is copied into the
 * page's in-memory font dir, where the metrics registry finds it.
 */
import { basename, join } from 'node:path'
import { copyFileSync, mkdirSync, readFileSync } from 'node:fs'
import type { OpenedPptx } from '@genoffice/pptx-engine'
import type { FontCatalogEntry } from '../shared/ipc'
import { fontFileFamilies, setUserFontDir } from './fonts'
import { USER_FONT_DIR } from '../browser/font-paths'

/** The sfnt magic a real font file starts with; anything else is not one. */
const SFNT_MAGIC = new Set(['00010000', '4f54544f', '74746366', '74727565'])

export function fontStoreDir(): string {
  return USER_FONT_DIR
}

/** Wire the store dir into the font registry; call once at startup. */
export function initFontStore(): void {
  setUserFontDir(fontStoreDir())
}

/** No downloadable fonts in the browser build. */
export function listFontCatalog(): FontCatalogEntry[] {
  return []
}

export function downloadFontFamily(_family: string): Promise<void> {
  return Promise.reject(new Error('Font downloads are not available.'))
}

export function installLocalFontFiles(paths: string[]): string[] {
  const dir = fontStoreDir()
  mkdirSync(dir, { recursive: true })
  const installed: string[] = []
  for (const path of paths) {
    let head: string
    try {
      head = readFileSync(path).subarray(0, 4).toString('hex')
    } catch {
      continue
    }
    if (!SFNT_MAGIC.has(head)) continue
    const families = fontFileFamilies(path)
    const primary = families[0]
    if (!primary) continue
    const name = basename(path)
    const ext = name.match(/\.(ttc|otc|otf)$/i)?.[1]?.toLowerCase() ?? 'ttf'
    // Family-derived name is the registry index key; the suffix keeps one family's style files apart.
    const styleTag = /bold\s*italic/i.test(name)
      ? '-BoldItalic'
      : /bold/i.test(name)
        ? '-Bold'
        : /italic|oblique/i.test(name)
          ? '-Italic'
          : ''
    try {
      copyFileSync(path, join(dir, `${primary.replace(/[\\/:]/g, '')}${styleTag}.${ext}`))
      installed.push(...families)
    } catch {
      /* unreadable source: skip */
    }
  }
  return [...new Set(installed)]
}

/** Nothing to offer: the catalog is empty. */
export function missingCatalogFonts(_opened: OpenedPptx): string[] {
  return []
}
