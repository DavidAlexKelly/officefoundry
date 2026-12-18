/**
 * Excel's side of the Foundry widget bridge (@genoffice/host/widget): when the
 * editor runs as a Workshop custom widget, the workbook's name, unsaved state
 * and the current selection are reported to Workshop, and Workshop's save
 * trigger runs File ▸ Save. Outside the widget runtime there is no bridge and
 * nothing here does anything.
 */
import { widgetBridge, type WidgetBridge } from '@genoffice/host/widget'

/** at most this many cells go to Workshop as selectedValues */
export const MAX_SELECTED_CELLS = 1000
/** at most this many characters go to Workshop as selectedText */
export const MAX_SELECTED_TEXT = 10_000

export interface CellRange {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

export interface SelectionReport {
  activeSheet: string
  selectedRange: string
  selectedValues: string[]
  selectedText: string
}

/** the minimal Univer facade surface the selection report reads */
export interface SelectionSource {
  getActiveWorkbook():
    | {
        getActiveSheet(): {
          getSheetName(): string
          getRange(
            row: number,
            column: number,
            numRows: number,
            numColumns: number,
          ): {
            getDisplayValues(): string[][]
          }
        } | null
        getActiveRange(): { getRange(): CellRange } | null
      }
    | null
    | undefined
}

function columnLetter(index: number): string {
  let label = ''
  for (let i = index; i >= 0; i = Math.floor(i / 26) - 1) {
    label = String.fromCharCode(65 + (i % 26)) + label
  }
  return label
}

/** "B2:D9", or "B2" for a single cell */
export function a1Range(range: CellRange): string {
  const start = `${columnLetter(range.startColumn)}${range.startRow + 1}`
  const end = `${columnLetter(range.endColumn)}${range.endRow + 1}`
  return start === end ? start : `${start}:${end}`
}

/**
 * The rows and columns whose values are read: the selection's top-left part
 * holding at most `maxCells` cells, whole rows first (a whole-column
 * selection is not read to the bottom of the sheet).
 */
export function cappedBlock(
  range: CellRange,
  maxCells = MAX_SELECTED_CELLS,
): { rows: number; columns: number } {
  const columns = Math.max(1, Math.min(range.endColumn - range.startColumn + 1, maxCells))
  const rows = Math.max(
    1,
    Math.min(range.endRow - range.startRow + 1, Math.floor(maxCells / columns)),
  )
  return { rows, columns }
}

/** values row-major, and as text with tabs between cells and newlines between rows */
export function selectionValues(values: string[][]): { values: string[]; text: string } {
  const flat = values.flat().map((value) => value ?? '')
  const text = values.map((row) => row.map((value) => value ?? '').join('\t')).join('\n')
  return { values: flat, text: text.slice(0, MAX_SELECTED_TEXT) }
}

/** what Workshop is told about the selection, or null when nothing is selected */
export function readSelection(api: SelectionSource): SelectionReport | null {
  const workbook = api.getActiveWorkbook()
  const sheet = workbook?.getActiveSheet()
  const range = workbook?.getActiveRange()?.getRange()
  if (!sheet || !range) return null
  const { rows, columns } = cappedBlock(range)
  let read: { values: string[]; text: string } = { values: [], text: '' }
  try {
    read = selectionValues(
      sheet.getRange(range.startRow, range.startColumn, rows, columns).getDisplayValues(),
    )
  } catch {
    // a range Univer cannot read yet (still loading): report the address only
  }
  return {
    activeSheet: sheet.getSheetName(),
    selectedRange: a1Range(range),
    selectedValues: read.values,
    selectedText: read.text,
  }
}

/**
 * Report the selection to Workshop: now and after each selection or sheet
 * change. Returns the disposer; a no-op outside the widget runtime.
 */
export function installSelectionReport(
  api: SelectionSource & {
    addEvent(event: string, callback: () => void): { dispose(): void }
    Event: { SelectionChanged: string; ActiveSheetChanged: string }
  },
  bridge: WidgetBridge | null = widgetBridge(),
): () => void {
  if (!bridge) return () => undefined
  let scheduled = false
  const report = () => {
    if (scheduled) return
    scheduled = true
    // selection drags fire many events; read the range once per frame
    requestAnimationFrame(() => {
      scheduled = false
      const selection = readSelection(api)
      if (selection) bridge.report(selection)
    })
  }
  const disposables = [
    api.addEvent(api.Event.SelectionChanged, report),
    api.addEvent(api.Event.ActiveSheetChanged, report),
  ]
  report()
  return () => {
    for (const disposable of disposables) disposable.dispose()
  }
}

/** report the workbook's name and unsaved state */
export function reportWorkbookState(
  state: { fileName: string | null; dirty: boolean },
  bridge: WidgetBridge | null = widgetBridge(),
): void {
  if (!bridge) return
  bridge.report({ ...(state.fileName ? { fileName: state.fileName } : {}), dirty: state.dirty })
}

/** run `save` when Workshop changes the save trigger; a no-op outside the widget runtime */
export function installSaveRequest(
  save: () => void,
  bridge: WidgetBridge | null = widgetBridge(),
): () => void {
  return bridge ? bridge.onSaveRequest(save) : () => undefined
}
