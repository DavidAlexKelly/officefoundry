/** node:path (POSIX) for the browser: ids the hosts hand out are '/'-separated */
export const sep = '/'

export function basename(path: string, ext?: string): string {
  const base =
    path
      .replace(/[\\/]+$/, '')
      .split(/[\\/]/)
      .pop() ?? ''
  return ext && base.endsWith(ext) ? base.slice(0, -ext.length) : base
}

export function dirname(path: string): string {
  const trimmed = path.replace(/[\\/]+$/, '')
  const at = Math.max(trimmed.lastIndexOf('/'), trimmed.lastIndexOf('\\'))
  return at < 0 ? '.' : at === 0 ? '/' : trimmed.slice(0, at)
}

export function extname(path: string): string {
  const base = basename(path)
  const dot = base.lastIndexOf('.')
  return dot <= 0 ? '' : base.slice(dot)
}

export function normalize(path: string): string {
  const absolute = path.startsWith('/')
  const parts: string[] = []
  for (const part of path.split('/')) {
    if (!part || part === '.') continue
    if (part === '..') parts.pop()
    else parts.push(part)
  }
  return (absolute ? '/' : '') + parts.join('/')
}

export function join(...parts: string[]): string {
  return normalize(parts.filter(Boolean).join('/')) || '.'
}

export const resolve = join

export function isAbsolute(path: string): boolean {
  return path.startsWith('/')
}

export function relative(from: string, to: string): string {
  return to.startsWith(`${from}/`) ? to.slice(from.length + 1) : to
}

export const posix = {
  sep,
  basename,
  dirname,
  extname,
  normalize,
  join,
  resolve,
  isAbsolute,
  relative,
}

export default posix
