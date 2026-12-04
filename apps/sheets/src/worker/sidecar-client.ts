import type {
  ExternalLinksResult,
  ExternalLinksUpdateResult,
  WorkbookRangeRequest,
  WorkbookFormulaCellsRequest,
  WorkbookFilterRequest,
} from '../shared/desktop-api'

const PROTOCOL_VERSION = 1
const REQUEST_TIMEOUT_MS = 30_000
// Archive commands stream whole workbooks; large files need more headroom.
const ARCHIVE_TIMEOUT_MS = 180_000


interface SidecarResponse {
  readonly version: number
  readonly requestId: string
  readonly ok: boolean
  readonly result?: unknown
  readonly error?: {
    readonly code: string
    readonly message: string
  }
}

/** the engine's one entry point: a request line in, a response line out */
export type EngineCall = (line: string) => string

/**
 * The xlsx engine client, in-process: the engine is the sidecar compiled to
 * WebAssembly and runs in this worker, so a request is a function call. The
 * method set is the desktop sidecar client's, so the save pipeline shared
 * with it (xlsx-gateway) drives this one unchanged.
 */
export class XlsxSidecarClient {
  private queue: Promise<unknown> = Promise.resolve()

  constructor(private readonly call: EngineCall) {}

  /** the engine runs in this worker and does not crash independently of it */
  onProcessExit(_listener: () => void): () => void {
    return () => {}
  }

  async open(
    path: string,
    locale = 'zh',
    shortDateFormat?: string,
    progressive = false,
  ): Promise<unknown> {
    return this.request({
      command: 'open',
      path,
      locale,
      ...(progressive ? { progressive } : {}),
      ...(shortDateFormat === undefined ? {} : { shortDateFormat }),
    })
  }

  async readRange(input: WorkbookRangeRequest): Promise<unknown> {
    return this.request({ command: 'read_range', ...input })
  }

  async readFormulaCells(input: WorkbookFormulaCellsRequest): Promise<unknown> {
    return this.request({ command: 'read_formula_cells', ...input })
  }

  async filterRows(input: WorkbookFilterRequest): Promise<unknown> {
    return this.request({ command: 'filter_rows', ...input })
  }

  async findCells(
    input: Readonly<Record<string, unknown>> & { readonly sessionId: string },
  ): Promise<unknown> {
    return this.request({ command: 'find_cells', ...input })
  }

  async readRowOutline(input: WorkbookFormulaCellsRequest): Promise<unknown> {
    return this.request({ command: 'read_row_outline', ...input })
  }

  async close(sessionId: string): Promise<void> {
    // Skip the session's queued reads so close does not wait behind them;
    // each settles with the sidecar's authoritative "cancelled" failure.
    await this.request({ command: 'close', sessionId })
  }

  async readMedia(input: {
    readonly sessionId: string
    readonly visualId: string
  }): Promise<unknown> {
    return this.request({ command: 'read_media', ...input })
  }

  async convertWorkbook(input: { path: string; targetPath: string }): Promise<unknown> {
    return this.request({ command: 'convert_workbook', ...input }, ARCHIVE_TIMEOUT_MS)
  }

  async archiveManifest(path: string): Promise<unknown> {
    return this.request({ command: 'archive_manifest', path }, ARCHIVE_TIMEOUT_MS)
  }

  async readEntries(input: {
    readonly path: string
    readonly entries: readonly string[]
    readonly outputDir: string
  }): Promise<unknown> {
    return this.request({ command: 'read_entries', ...input }, ARCHIVE_TIMEOUT_MS)
  }

  async scanEntries(input: {
    readonly path: string
    readonly entries: readonly string[]
    readonly needle: string
  }): Promise<unknown> {
    return this.request({ command: 'scan_entries', ...input }, ARCHIVE_TIMEOUT_MS)
  }

  async saveArchive(input: {
    readonly sourcePath: string
    readonly targetPath: string
    readonly replacements: readonly { name: string; contentPath: string }[]
    readonly removals: readonly string[]
    readonly additions: readonly { name: string; contentPath: string }[]
  }): Promise<unknown> {
    return this.request({ command: 'save_archive', ...input }, ARCHIVE_TIMEOUT_MS)
  }

  /** IronCalc-backed recalculation: load the file, apply the pending edits,
   * evaluate, and return the requested cells' computed values. Fail-soft —
   * callers keep cached values when this errors. `reportStale` also returns
   * the formula cells whose cached `<v>` disagrees with the engine (and the
   * array spill cells it cannot refresh); the answer then carries
   * `auditSkipped` instead when the engine had to decline the audit, e.g. on
   * a `date1904` workbook. */
  async recalcCells(input: {
    readonly path: string
    readonly edits: readonly {
      readonly sheet: string
      readonly row: number
      readonly column: number
      readonly input: string
    }[]
    readonly reads: readonly {
      readonly sheet: string
      readonly range: {
        readonly startRow: number
        readonly endRow: number
        readonly startColumn: number
        readonly endColumn: number
      }
    }[]
    readonly reportStale?: boolean
  }): Promise<unknown> {
    return this.request({ command: 'recalc_cells', ...input }, ARCHIVE_TIMEOUT_MS)
  }

  /** External links (genoffice#2109): list the workbook's `[n]` links with
   * their resolved sources and, for each external-formula cell, the freshly
   * computed value when the source is reachable — the stored formula keeps
   * its indexed spelling, so the caller updates only the cached `<v>`. Cell
   * `row`/`column` are 0-based in the report (IronCalc, which computes the
   * values, addresses the same cells 1-based). */
  async updateExternalLinks(input: { readonly path: string }): Promise<ExternalLinksUpdateResult> {
    return this.request<ExternalLinksUpdateResult>(
      { command: 'update_external_links', ...input },
      ARCHIVE_TIMEOUT_MS,
    )
  }

  /** The link list only: no source is opened, nothing is evaluated. */
  async readExternalLinks(input: { readonly path: string }): Promise<unknown> {
    return this.request({ command: 'read_external_links', ...input }, ARCHIVE_TIMEOUT_MS)
  }

  /** The formula cells referencing each `[n]` link with the value a break
   * would freeze them at — a file-level scan, so `t="e"` error caches
   * survive (a model pass would lose them). */
  async readExternalLinkUsage(input: { readonly path: string }): Promise<unknown> {
    return this.request({ command: 'read_external_link_usage', ...input }, ARCHIVE_TIMEOUT_MS)
  }

  /**
   * The links panel's listing: identity fields only, and the targets are not
   * probed (no reachability) — opening a workbook must not stat a dead
   * network share. CLI's `readExternalLinks` above answers reachability for
   * its explicit link report; the panel's Update asks `updateExternalLinks`.
   */
  async listExternalLinks(input: { readonly path: string }): Promise<ExternalLinksResult> {
    return this.request<ExternalLinksResult>(
      { command: 'list_external_links', ...input },
      ARCHIVE_TIMEOUT_MS,
    )
  }

  start(): void {}

  stop(): void {}

  private request<T = unknown>(
    command: Readonly<Record<string, unknown>>,
    _timeoutMs: number = REQUEST_TIMEOUT_MS,
  ): Promise<T> {
    const run = async (): Promise<T> => {
      const payload = JSON.stringify({
        version: PROTOCOL_VERSION,
        requestId: crypto.randomUUID(),
        ...command,
      })
      const response = JSON.parse(this.call(payload)) as SidecarResponse
      if (response.ok) return response.result as T
      throw new Error(response.error?.message ?? 'XLSX engine request failed.')
    }
    // one request at a time, in order, as the desktop sidecar handled them
    const next = this.queue.then(run, run)
    this.queue = next.catch(() => undefined)
    return next
  }
}
