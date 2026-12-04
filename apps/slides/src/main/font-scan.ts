/**
 * Font directory scan over the page's in-memory file system: the bundled
 * faces and the user's installed fonts live under /fonts (see
 * src/browser/fonts.ts). The desktop build walked the system font dirs in a
 * worker thread under a deadline; in the browser the tree is small and in
 * memory, so the walk is synchronous.
 */
import { readdirSync, statSync } from 'node:fs'
import { join } from 'node:path'

export type ScanTask =
  /** Font files anywhere under the dir (vendor subdirs included) */
  | { kind: 'flat'; dir: string }
  /** Office cloud fonts: <base>/<cache-id>/<sub>/<Family Name>/<numeric-id>.ttf */
  | { kind: 'cloud'; base: string; sub: string }

export type ScanResult =
  /** Paths relative to the scanned dir of the font files found; [] when unreadable */
  | { kind: 'flat'; files: string[] }
  /** Readable roots only; families carry absolute font paths and skip empty dirs */
  | { kind: 'cloud'; roots: Array<{ root: string; families: Array<[string, string[]]> }> }

const FONT_FILE = /\.(ttf|otf|ttc|otc)$/i
const MAX_DEPTH = 4
const MAX_FILES = 4000

const list = (dir: string): string[] | null => {
  try {
    return readdirSync(dir)
  } catch {
    return null
  }
}
const isFile = (p: string): boolean => {
  try {
    return statSync(p).isFile()
  } catch {
    return false
  }
}
const collect = (base: string, dir: string, depth: number, out: string[]): void => {
  const names = list(dir)
  if (names === null) return
  for (const n of names) {
    if (out.length >= MAX_FILES) return
    const p = join(dir, n)
    if (isFile(p)) {
      if (FONT_FILE.test(n)) out.push(p.slice(base.length + 1))
    } else if (depth > 1) {
      collect(base, p, depth - 1, out)
    }
  }
}
const fontFiles = (dir: string): string[] => {
  const out: string[] = []
  collect(dir, dir, MAX_DEPTH, out)
  return out
}

export function scanFontDirs(tasks: ScanTask[], _deadlineMs: number): Array<ScanResult | undefined> {
  return tasks.map((task): ScanResult => {
    if (task.kind === 'flat') return { kind: 'flat', files: fontFiles(task.dir) }
    const roots: Array<{ root: string; families: Array<[string, string[]]> }> = []
    for (const id of list(task.base) ?? []) {
      const root = join(task.base, id, task.sub)
      const fams = list(root)
      if (fams === null) continue
      const families = fams
        .map((f): [string, string[]] => [f, fontFiles(join(root, f)).map((n) => join(root, f, n))])
        .filter(([, files]) => files.length > 0)
      roots.push({ root, families })
    }
    return { kind: 'cloud', roots }
  })
}
