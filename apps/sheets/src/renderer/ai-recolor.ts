/**
 * Colours for Excel's AI bridge: "Colours in use" (cell fills and font
 * colours, from the workbook's snapshot) and the bridge op `recolor`, which
 * the adapter turns into the workbook DSL's own format_range ops before they
 * are checked, so a recolour goes the ribbon's way and undoes as one step.
 *
 *   recolor {from, to, in?: ["fill","text"], sheetId?, range?, tolerance?}
 */
import { colorMatcher, normHex, paletteLines } from '@genoffice/host/ai-colors'
import { columnLabel } from '@genoffice/xlsx-gateway/domain/cell-address'

type Op = Record<string, unknown>

interface StyleLike {
  bg?: { rgb?: string | null } | null
  cl?: { rgb?: string | null } | null
}
interface CellLike {
  s?: string | StyleLike | null
}
export interface SnapshotLike {
  styles?: Record<string, StyleLike | null | undefined>
  sheets: Record<
    string,
    {
      id?: string
      name?: string
      cellData?: Record<string, Record<string, CellLike | null | undefined>>
    }
  >
}

/** one recolor expands to at most this many format_range ops */
export const RECOLOR_MAX_RANGES = 2000

const styleOf = (snap: SnapshotLike, cell: CellLike | null | undefined): StyleLike | null => {
  const s = cell?.s
  if (!s) return null
  return typeof s === 'string' ? (snap.styles?.[s] ?? null) : s
}

function eachColor(
  snap: SnapshotLike,
  sheetIds: readonly string[],
  visit: (sheetId: string, row: number, col: number, place: 'fill' | 'text', hex: string) => void,
  bounds?: { r0: number; c0: number; r1: number; c1: number } | null,
): void {
  for (const sheetId of sheetIds) {
    const cellData = snap.sheets[sheetId]?.cellData ?? {}
    for (const [r, row] of Object.entries(cellData)) {
      const ri = Number(r)
      if (bounds && (ri < bounds.r0 || ri > bounds.r1)) continue
      for (const [c, cell] of Object.entries(row ?? {})) {
        const ci = Number(c)
        if (bounds && (ci < bounds.c0 || ci > bounds.c1)) continue
        const style = styleOf(snap, cell)
        const fill = normHex(style?.bg?.rgb)
        if (fill) visit(sheetId, ri, ci, 'fill', fill)
        const text = normHex(style?.cl?.rgb)
        if (text) visit(sheetId, ri, ci, 'text', text)
      }
    }
  }
}

/** "Colours in use" over every sheet */
export function workbookPaletteLines(snap: SnapshotLike, max = 40): string {
  const uses: Array<{ hex: string; place: string }> = []
  eachColor(snap, Object.keys(snap.sheets), (_s, _r, _c, place, hex) =>
    uses.push({ hex, place: place === 'fill' ? 'cell fills' : 'font colours' }),
  )
  return paletteLines(uses, max)
}

function boundsOf(
  range: unknown,
): { r0: number; c0: number; r1: number; c1: number } | null | string {
  if (range === undefined) return null
  const m =
    typeof range === 'string'
      ? /^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/i.exec(range.trim())
      : null
  if (!m) return 'recolor: "range" must be A1 notation like "A1:D20".'
  const col = (s: string) =>
    [...s.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1
  const r0 = Number(m[2]) - 1
  const c0 = col(m[1]!)
  const r1 = m[4] ? Number(m[4]) - 1 : r0
  const c1 = m[3] ? col(m[3]) : c0
  return { r0: Math.min(r0, r1), c0: Math.min(c0, c1), r1: Math.max(r0, r1), c1: Math.max(c0, c1) }
}

/**
 * A recolor op as format_range ops: one per run of neighbouring cells in a
 * row that share the place to change. An error message when the fields are
 * wrong or nothing matches.
 */
export function expandRecolor(op: Op, snap: SnapshotLike): Op[] | string {
  const matcher = colorMatcher(op.from, op.tolerance ?? 0)
  if (typeof matcher === 'string') return matcher
  const to = normHex(op.to)
  if (!to) return 'recolor: "to" must be a colour like "#7F00FF".'
  const inList =
    op.in === undefined ? ['fill', 'text'] : typeof op.in === 'string' ? [op.in] : op.in
  if (!Array.isArray(inList) || !inList.length || inList.some((p) => p !== 'fill' && p !== 'text'))
    return 'recolor: "in" must list "fill", "text" or both.'
  const places = new Set(inList as string[])
  const allSheets = Object.keys(snap.sheets)
  let sheetIds = allSheets
  if (op.sheetId !== undefined) {
    if (typeof op.sheetId !== 'string' || !snap.sheets[op.sheetId])
      return `recolor: no sheet "${String(op.sheetId)}" (sheet ids: ${allSheets.join(', ')}).`
    sheetIds = [op.sheetId]
  }
  const bounds = boundsOf(op.range)
  if (typeof bounds === 'string') return bounds
  if (bounds && op.sheetId === undefined) return 'recolor: "range" needs "sheetId".'

  // sheet → place → row → sorted columns
  const hits = new Map<string, Map<string, Map<number, number[]>>>()
  eachColor(
    snap,
    sheetIds,
    (sheetId, row, col, place, hex) => {
      if (!places.has(place) || hex === to || !matcher.test(hex)) return
      const bySheet = hits.get(sheetId) ?? new Map<string, Map<number, number[]>>()
      const byRow = bySheet.get(place) ?? new Map<number, number[]>()
      const cols = byRow.get(row) ?? []
      cols.push(col)
      byRow.set(row, cols)
      bySheet.set(place, byRow)
      hits.set(sheetId, bySheet)
    },
    bounds,
  )
  const ops: Op[] = []
  const color = `#${to}`
  for (const [sheetId, bySheet] of hits)
    for (const [place, byRow] of bySheet)
      for (const [row, cols] of [...byRow].sort((a, b) => a[0] - b[0])) {
        cols.sort((a, b) => a - b)
        let start = cols[0]!
        let prev = start
        const flush = () => {
          const a = `${columnLabel(start)}${row + 1}`
          const b = `${columnLabel(prev)}${row + 1}`
          ops.push({
            op: 'format_range',
            sheetId,
            range: a === b ? a : `${a}:${b}`,
            format: place === 'fill' ? { fillColor: color } : { fontColor: color },
          })
        }
        for (const c of cols.slice(1)) {
          if (c === prev + 1) {
            prev = c
            continue
          }
          flush()
          start = c
          prev = c
        }
        flush()
      }
  if (ops.length === 0)
    return `recolor: no cell ${[...places].map((p) => (p === 'fill' ? 'fill' : 'font colour')).join(' or ')} is ${matcher.describe}; "Colours in use" in the context lists the colours there are.`
  if (ops.length > RECOLOR_MAX_RANGES)
    return `recolor: that is ${ops.length} separate ranges, more than ${RECOLOR_MAX_RANGES} at once; give "sheetId" and "range" to do it in parts.`
  return ops
}

/** a list with each recolor replaced by its format_range ops */
export function expandRecolors(ops: readonly Op[], snap: () => SnapshotLike | null): Op[] | string {
  if (!ops.some((op) => op?.op === 'recolor')) return ops as Op[]
  const data = snap()
  if (!data) return 'recolor: no workbook is open.'
  const out: Op[] = []
  for (const [i, op] of ops.entries()) {
    if (op?.op !== 'recolor') {
      out.push(op)
      continue
    }
    const expanded = expandRecolor(op, data)
    if (typeof expanded === 'string') return `op ${i + 1}: ${expanded}`
    out.push(...expanded)
  }
  return out
}

export const RECOLOR_GUIDE = `
Colours: "Colours in use" in the context lists the workbook's cell fills and font colours
with their families. To change a colour everywhere ("make the green cells purple"), use the
bridge op recolor instead of a format_range per cell:
recolor {from:"#RRGGBB"|["#RRGGBB",…]|family, to:"#RRGGBB", in?:("fill"|"text")[], sheetId?, range?, tolerance?:0..100}
  Families: red, orange, yellow, green, teal, blue, purple, pink, brown, gray, black, white.
  Default: fills and font colours on every sheet; range (with sheetId) narrows it.`
