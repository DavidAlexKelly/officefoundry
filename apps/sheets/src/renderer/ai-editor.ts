/**
 * Excel as the AI bridge drives it (@genoffice/host/ai): the workbook's
 * sheets, ids and a sample of each sheet's cells; the workbook DSL
 * (workbook-dsl.ts) as the op vocabulary; and the same validation and apply
 * path as the ribbon (proposeOperations, applyChangePlan). The bridge op
 * `recolor` (ai-recolor.ts) is expanded into format_range ops first.
 */
import type { AiCheck, AiEditor } from '@genoffice/host/ai'
import { columnLabel, formatAddress } from '@genoffice/xlsx-gateway/domain/cell-address'
import type { WorkbookOperation } from '@genoffice/xlsx-gateway/domain/workbook-dsl'
import type { ApplyOutcome, ChangePlan } from '@genoffice/xlsx-gateway/domain/workbook.types'
import { excelOpSignatures } from './ai-guide'
import {
  expandRecolors,
  RECOLOR_GUIDE,
  workbookPaletteLines,
  type SnapshotLike,
} from './ai-recolor'
import { proposeOperations, type PlanContext } from './plan-operations'
import {
  getActiveSheetInfo,
  readCells,
  type WorkbookReadContext,
} from './workbook/workbook-readers'

/** the grid sample per sheet: the active sheet gets more rows */
const ACTIVE_ROWS = 60
const OTHER_ROWS = 15
const SAMPLE_COLUMNS = 26
/** a selection up to this many cells comes in whole */
const SELECTION_CELLS = 600
const TEXT_MAX = 120

const GUIDE_PREFACE = `# Excel ops

Reply with {"type":"edit","summary":"…","ops":[…]}; each op is {"op":"<name>", …fields}.
The ops are checked together and run as one change the user can undo; if any op is refused
nothing changes.

Addressing: every op names its sheet by "sheetId" (the "id" of a sheet in the context, never
its name). Cells and ranges are A1 notation without the sheet ("B2", "A1:D20"); columns are
letters ("C"). Rows in set_row_height and the like are 1-based.
Values: set_cell / set_range write constants; formulas go through set_formula as "=…" text.
For many cells prefer set_range (a 2-D array of rows) or fill_range over one op per cell.
Ops that add, delete or move rows, columns or sheets cannot be mixed with cell edits in the
same reply: do the structural change first and the rest in a later turn.
Colors are "#RRGGBB". Number formats are Excel format codes ("0.00%", "#,##0", "yyyy-mm-dd").
The context's "selection" is what the user means by "this", "here" or "these cells".

The ops, one line each (? marks optional):
`

let guideText = ''

const clip = (text: string) => (text.length > TEXT_MAX ? `${text.slice(0, TEXT_MAX)}…` : text)

function cellText(cell: { value: unknown; formula?: string } | undefined): string {
  if (!cell) return ''
  const value = cell.value == null ? '' : clip(String(cell.value))
  return cell.formula ? `${value} {=${clip(cell.formula.replace(/^=/, ''))}}` : value
}

/** a block of rows as tab-separated text, empty rows and trailing empty columns dropped */
function sampleGrid(
  ctx: WorkbookReadContext,
  sheetId: string,
  startRow: number,
  rows: number,
  startColumn: number,
  columns: number,
): string {
  const addresses: string[] = []
  for (let r = startRow; r < startRow + rows; r++)
    for (let c = startColumn; c < startColumn + columns; c++) addresses.push(formatAddress(r, c))
  const cells = readCells(ctx, addresses, sheetId)
  const lines: string[] = []
  let width = 0
  const grid: string[][] = []
  for (let r = startRow; r < startRow + rows; r++) {
    const row: string[] = []
    for (let c = startColumn; c < startColumn + columns; c++)
      row.push(cellText(cells[formatAddress(r, c)]))
    let last = row.length
    while (last > 0 && row[last - 1] === '') last--
    width = Math.max(width, last)
    grid.push(row)
  }
  if (width === 0) return ''
  const header = ['', ...Array.from({ length: width }, (_, i) => columnLabel(startColumn + i))]
  lines.push(header.join('\t'))
  grid.forEach((row, i) => {
    if (row.slice(0, width).every((v) => v === '')) return
    lines.push([String(startRow + i + 1), ...row.slice(0, width)].join('\t'))
  })
  return lines.join('\n')
}

/** what the selection covers, as 0-based bounds; null for a whole-sheet or unreadable one */
function selectionBounds(a1: string): { r0: number; c0: number; r1: number; c1: number } | null {
  const m = /^(?:.*!)?\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/i.exec(a1.trim())
  if (!m) return null
  const col = (s: string) =>
    [...s.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1
  const r0 = Number(m[2]) - 1
  const c0 = col(m[1]!)
  const r1 = m[4] ? Number(m[4]) - 1 : r0
  const c1 = m[3] ? col(m[3]) : c0
  return { r0: Math.min(r0, r1), c0: Math.min(c0, c1), r1: Math.max(r0, r1), c1: Math.max(c0, c1) }
}

/** the rows and columns a sheet's data reaches on the grid now */
function liveExtent(ctx: WorkbookReadContext, sheetId: string): { rows: number; columns: number } {
  try {
    const sheet = ctx.univerRef.current?.univerAPI.getActiveWorkbook()?.getSheetBySheetId(sheetId)
    if (!sheet) return { rows: 0, columns: 0 }
    return { rows: sheet.getLastRow() + 1, columns: sheet.getLastColumn() + 1 }
  } catch {
    return { rows: 0, columns: 0 }
  }
}

/** the workbook as the AI function reads it */
export function workbookAiContext(ctx: WorkbookReadContext): string {
  const info = getActiveSheetInfo(ctx)
  if (info.mode === 'none') throw new Error('no workbook is open')
  const parts: string[] = []
  parts.push(
    JSON.stringify({
      activeSheet: { id: info.sheetId, name: info.sheetName },
      selection: info.selection ?? null,
      sheets: info.sheets,
      ...(info.merges?.length ? { mergedOnActiveSheet: info.merges } : {}),
      ...(info.charts?.length ? { charts: info.charts } : {}),
      ...(info.streaming
        ? {
            note: 'A large workbook: only part of it is loaded, so the samples may stop early.',
          }
        : {}),
    }),
  )
  const order = [
    ...info.sheets.filter((s) => s.id === info.sheetId),
    ...info.sheets.filter((s) => s.id !== info.sheetId),
  ]
  for (const sheet of order) {
    const active = sheet.id === info.sheetId
    // the file's extent, grown by what this session wrote past it
    const live = liveExtent(ctx, sheet.id)
    const usedRows = Math.max(sheet.rows ?? 0, live.rows)
    const usedColumns = Math.max(sheet.columns ?? 0, live.columns)
    const rows = Math.min(active ? ACTIVE_ROWS : OTHER_ROWS, usedRows)
    const columns = Math.min(SAMPLE_COLUMNS, usedColumns)
    const grid = rows > 0 && columns > 0 ? sampleGrid(ctx, sheet.id, 0, rows, 0, columns) : ''
    const total = usedRows > 0 ? ` of ${usedRows} rows × ${usedColumns} columns` : ''
    parts.push(
      `## Sheet "${sheet.name}" (id ${sheet.id})${active ? ', active' : ''}: first ${rows} rows${total}` +
        ` (tab-separated; formulas as {=…})\n${grid || '(empty)'}`,
    )
  }
  const palette = (() => {
    try {
      const snap = snapshotOf(ctx)
      return snap ? workbookPaletteLines(snap) : ''
    } catch {
      return ''
    }
  })()
  if (palette) parts.push(palette)
  const bounds =
    info.selection && !info.selection.includes('!') ? selectionBounds(info.selection) : null
  if (bounds) {
    const cells = (bounds.r1 - bounds.r0 + 1) * (bounds.c1 - bounds.c0 + 1)
    const below = bounds.r0 >= ACTIVE_ROWS || bounds.c1 >= SAMPLE_COLUMNS
    if (below && cells <= SELECTION_CELLS) {
      const grid = sampleGrid(
        ctx,
        info.sheetId,
        bounds.r0,
        bounds.r1 - bounds.r0 + 1,
        bounds.c0,
        bounds.c1 - bounds.c0 + 1,
      )
      parts.push(`## The selection ${info.selection}\n${grid || '(empty)'}`)
    }
  }
  return parts.join('\n\n')
}

/** the workbook's snapshot: every sheet's cells and the style table */
function snapshotOf(ctx: WorkbookReadContext): SnapshotLike | null {
  const workbook = ctx.univerRef.current?.univerAPI.getActiveWorkbook()
  return (workbook?.getSnapshot() as unknown as SnapshotLike | undefined) ?? null
}

/** one line per planned change, for the user */
export function planLines(plan: ChangePlan): string[] {
  const lines: string[] = []
  const cells = plan.cellChanges
  if (cells.length > 0) {
    const shown = cells.slice(0, 8).map((c) => {
      const after = c.after.formula ?? (c.after.value == null ? 'empty' : String(c.after.value))
      return `${c.address} → ${clip(after)}`
    })
    lines.push(
      `${cells.length} cell${cells.length === 1 ? '' : 's'}: ${shown.join(', ')}${cells.length > 8 ? ', …' : ''}`,
    )
  }
  for (const rename of plan.sheetRenames)
    lines.push(`rename sheet "${rename.before}" to "${rename.after}"`)
  for (const change of plan.structuralChanges) lines.push(change.label)
  for (const change of plan.formatChanges) lines.push(change.label || `format ${change.range}`)
  for (const warning of plan.warnings) lines.push(`note: ${warning}`)
  return lines
}

export interface SheetsAiHost {
  readContext(): WorkbookReadContext
  /** the plan context with the apply step the caller wants */
  planContext(apply: (plan: ChangePlan) => Promise<ApplyOutcome>): PlanContext
  /** carry a plan out (the ribbon's path) */
  applyPlan(plan: ChangePlan): Promise<ApplyOutcome>
  /** changes whenever the workbook does */
  revision(): number
}

export function createSheetsAiEditor(host: SheetsAiHost): AiEditor {
  const propose = (ops: unknown[], apply: (plan: ChangePlan) => Promise<ApplyOutcome>) => {
    const expanded = expandRecolors(ops as Array<Record<string, unknown>>, () =>
      snapshotOf(host.readContext()),
    )
    if (typeof expanded === 'string') return { ok: false as const, error: expanded }
    return proposeOperations(host.planContext(apply), expanded as WorkbookOperation[], 'AI edit')
  }

  return {
    app: 'excel',
    revision: () => host.revision(),
    context: async () => workbookAiContext(host.readContext()),
    guide: () => (guideText ||= `${GUIDE_PREFACE}${excelOpSignatures()}\n${RECOLOR_GUIDE}`),
    check: async (ops): Promise<AiCheck> => {
      const result = propose(ops, () => Promise.resolve({ ok: true }))
      return result.ok
        ? { ok: true, plan: planLines(result.plan), errors: [] }
        : { ok: false, plan: [], errors: [result.error] }
    },
    apply: async (ops): Promise<AiCheck> => {
      const result = propose(ops, (plan) => host.applyPlan(plan))
      if (!result.ok) return { ok: false, plan: [], errors: [result.error] }
      const outcome = await result.applied
      return outcome.ok
        ? { ok: true, plan: planLines(result.plan), errors: [] }
        : {
            ok: false,
            plan: [],
            errors: [
              outcome.reason ?? 'The changes could not be applied.',
              ...(outcome.partiallyApplied
                ? ['Some of the changes were made before it stopped; undo takes them back.']
                : []),
            ],
          }
    },
  }
}
