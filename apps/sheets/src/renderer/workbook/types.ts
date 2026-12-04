import type { CellScalar } from '@genoffice/xlsx-gateway/domain/workbook.types'

export type ProposedOperation = Record<string, unknown>

export interface SheetRef {
  readonly id: string
  readonly name: string
  /** Data extent (from the xlsx dimension or known cells); may drift slightly
   * after structural changes within the session */
  readonly rows?: number
  readonly columns?: number
  /** Worksheet XML above the gateway save-patch cap: readable, never editable. */
  readonly readOnlyOversized?: boolean
}

export interface ChartRef {
  readonly path: string
  readonly title: string
  readonly types: string
  readonly sheetId: string
}

/**
 * The user's selection captured when they sent the message. The grid selection
 * is live: users keep clicking around while the AI works, so reading it at
 * tool-call time would silently retarget "this column" mid-run.
 */
export interface FrozenSelection {
  /** A1 notation on the sheet it was taken from, clamped to the data extent so
   *  a whole-column click is not reported as a million rows */
  readonly a1: string
  readonly sheetId: string
  /** header names when the selection covers whole columns */
  readonly columns?: readonly string[]
}

export interface ActiveSheetInfo {
  readonly mode: 'demo' | 'lazy' | 'none'
  /** lazy mode only: the file is too large for a full load — cached values
   * stream in per viewport, and the live formula engine never sees the whole
   * data (formula writes over the file's sheets are gated) */
  readonly streaming?: boolean | undefined
  readonly sheetId: string
  readonly sheetName: string
  /** demo mode only: current revision, needed for the CAS-checked plan() call */
  readonly revision?: number
  /** non-empty cell addresses known to the caller without an extra read */
  readonly knownAddresses: readonly string[]
  /** lazy mode only: the viewport-backed range currently present in Univer */
  readonly loadedRange?: string | undefined
  /** every sheet in the workbook, active one included */
  readonly sheets: readonly SheetRef[]
  /** the selection to interpret "this column / these rows" against, in A1
   * notation (sheet-qualified when it is not the active sheet) */
  readonly selection?: string | undefined
  /** the selection above is the send-time snapshot rather than a live read */
  readonly selectionFrozen?: boolean | undefined
  /** header names of the columns the selection covers, when it covers whole
   * ones — what the user means by "this column" */
  readonly selectionColumns?: readonly string[] | undefined
  /** merged ranges on the active sheet (A1 notation) */
  readonly merges?: readonly string[] | undefined
  /** charts in the workbook (imported files only) */
  readonly charts?: readonly ChartRef[] | undefined
}

export interface FindCellsOptions {
  /** empty only when errorsOnly is set */
  readonly query: string
  readonly regex: boolean
  readonly lookIn: 'values' | 'formulas' | 'both'
  readonly errorsOnly: boolean
  readonly sheetId?: string | undefined
  readonly maxResults: number
}

export interface FindCellsMatch {
  readonly sheetName: string
  readonly address: string
  readonly value: CellScalar
  readonly formula?: string | undefined
}

export interface FindCellsOutcome {
  readonly matches: readonly FindCellsMatch[]
  /** the scan stopped at maxResults or the scan budget; more matches may exist */
  readonly truncated: boolean
  /** sheets whose background indexing hasn't finished — results there may be partial */
  readonly incompleteSheets: readonly string[]
  readonly error?: string
}

export interface SelectRangeOutcome {
  readonly ok: boolean
  readonly sheetName?: string
  readonly error?: string
}

export interface TraceCellSample {
  readonly address: string
  readonly value: CellScalar
  readonly formula?: string | undefined
}

export interface TraceRefInfo {
  /** display label like "B2:B9" or "Data!A1" */
  readonly label: string
  readonly cellCount: number
  readonly samples: readonly TraceCellSample[]
  /** some sampled value is a formula error (#REF!, #DIV/0!, …) */
  readonly hasError: boolean
  /** qualifier didn't match any sheet — external workbook or unresolvable */
  readonly external?: boolean
}

export interface TracePrecedentsOutcome {
  readonly formula?: string | undefined
  readonly value?: CellScalar
  readonly refs: readonly TraceRefInfo[]
  /** the formula had more references than the tracer reports */
  readonly truncatedRefs?: boolean
  /** formula also uses defined names / identifiers the tracer cannot resolve */
  readonly usesNames?: boolean
  readonly error?: string
}

export interface TraceDependentInfo {
  readonly sheetName: string
  readonly address: string
  readonly formula: string
  readonly value: CellScalar
}

export interface TraceDependentsOutcome {
  readonly dependents: readonly TraceDependentInfo[]
  readonly truncated: boolean
  readonly incompleteSheets: readonly string[]
  readonly error?: string
}

/** every file type create_document can produce */
