import { getHost, type HostDocument } from '@genoffice/host'
import { MEASUREMENT_UNIT_PREF, measurementUnitState } from '@genoffice/ui/measurement'
import { exposeSendForTests } from '@genoffice/host/e2e'
import { showMessageBox } from '@genoffice/ui/message-box'
import { tBrowser } from '../i18n/strings-browser'
import type {
  AutoSaveDefault,
  DesktopApi,
  DocTheme,
  MenuAction,
  RecoveryPromptPayload,
  UiTheme,
  WorkbookCellEdit,
  WorkbookExportPdfRequest,
  WorkbookFile,
  WorkbookSaveRequest,
} from '../../shared/desktop-api'
import type { OpenRequest, PreparedSave, SheetsBackend } from '../../worker/backend'
import { publicAssetUrl } from '@genoffice/host/asset-base'

/**
 * `window.desktopApi` for the browser: the desktop build's preload bridge
 * talked to an Electron main process; here the workbook engine runs in a Web
 * Worker (src/worker) and documents come from and go to the host
 * (packages/host — the local browser or Foundry). Nothing here reaches the
 * network: the only fetch is the engine's own .wasm, from this page's origin.
 */

// ---- the worker -------------------------------------------------------------

type BackendMethod = Exclude<keyof SheetsBackend, 'constructor'>
type Settle = { resolve: (value: unknown) => void; reject: (error: Error) => void }

let worker: Worker | null = null
let nextId = 1
const settles = new Map<number, Settle>()
let ready: Promise<unknown> | null = null

function post(message: Record<string, unknown>, transfer: Transferable[] = []): Promise<unknown> {
  if (!worker) {
    worker = new Worker(new URL('../../worker/worker.ts', import.meta.url), { type: 'module' })
    worker.onmessage = (event: MessageEvent) => {
      const { id, ok, value, error } = event.data as {
        id: number
        ok: boolean
        value?: unknown
        error?: string
      }
      const settle = settles.get(id)
      settles.delete(id)
      if (ok) settle?.resolve(value)
      else settle?.reject(new Error(error ?? 'The spreadsheet engine failed.'))
    }
    worker.onerror = (event) => {
      for (const settle of settles.values()) settle.reject(new Error(event.message))
      settles.clear()
    }
  }
  const id = nextId++
  return new Promise((resolve, reject) => {
    settles.set(id, { resolve, reject })
    worker!.postMessage({ id, ...message }, transfer)
  })
}

function call<M extends BackendMethod>(
  method: M,
  ...args: Parameters<SheetsBackend[M]>
): Promise<Awaited<ReturnType<SheetsBackend[M]>>> {
  ready ??= post({ method: 'init', wasmUrl: publicAssetUrl('xlsx-engine.wasm') })
  return ready.then(() => {
    const transfer: Transferable[] = []
    for (const arg of args) {
      const bytes = (arg as { bytes?: unknown } | null)?.bytes
      if (bytes instanceof Uint8Array) transfer.push(bytes.buffer)
    }
    return post({ method, args }, transfer)
  }) as Promise<Awaited<ReturnType<SheetsBackend[M]>>>
}

// ---- events -----------------------------------------------------------------

function channel<T>() {
  const listeners = new Set<(value: T) => void>()
  return {
    on(listener: (value: T) => void): () => void {
      listeners.add(listener)
      return () => listeners.delete(listener)
    },
    emit(value: T): void {
      for (const listener of [...listeners]) listener(value)
    },
  }
}

const menuActions = channel<MenuAction>()
const recoveryPrompts = channel<RecoveryPromptPayload>()

// under the e2e suite: the menu actions the desktop main process sent the window
exposeSendForTests((channel, action) => {
  if (channel === 'menu:action') sendMenuAction(action as MenuAction)
})

/** the File commands the desktop menu bar sent: the page's own menu and keys send them now */
export function sendMenuAction(action: MenuAction): void {
  menuActions.emit(action)
}

// ---- preferences ------------------------------------------------------------

const PREF_THEME = 'ui.theme'
const PREF_DOC_THEME = 'ui.documentTheme'
const PREF_AUTOSAVE = 'sheets.autoSaveDefault'

function watchPref<T>(key: string, handler: (value: T) => void): () => void {
  const off = getHost().prefs.subscribe(key, (value) => handler(value as T))
  return () => void off()
}

export function getUiTheme(): UiTheme {
  return getHost().prefs.get<UiTheme>(PREF_THEME, 'system')
}
export function setUiTheme(theme: UiTheme): void {
  getHost().prefs.set(PREF_THEME, theme)
}
export function getDocTheme(): DocTheme {
  return getHost().prefs.get<DocTheme>(PREF_DOC_THEME, 'follow')
}
export function setDocTheme(theme: DocTheme): void {
  getHost().prefs.set(PREF_DOC_THEME, theme)
}

// ---- documents and sessions ---------------------------------------------------

interface SessionMeta {
  /** host id of the document; null until the first save stores it somewhere */
  hostId: string | null
  /** the name the host knows the document by */
  name: string
  /** first save goes to a new .xlsx (converted .xls/.ods/.tsv, new workbook) */
  needsSaveAs: boolean
  /** a CSV session: plain Save writes the CSV back */
  csv: boolean
  draftKey: string
}

const sessions = new Map<string, SessionMeta>()
/** documents queued to open (the host's initial document, a dropped file) */
const queued: QueuedDocument[] = []
let initialChecked = false
/** the page's own new workbook, opened when there is no document to show */
let blankQueued = false

/** a document to open; `newBlank` is a new workbook no file holds yet */
type QueuedDocument = HostDocument & { newBlank?: true }
const transfers = new Map<string, { sessionId: string; edits: WorkbookCellEdit[] }>()

const WORKBOOK_ACCEPT = ['.xlsx', '.xlsm', '.xltx', '.xltm', '.xls', '.csv', '.tsv', '.ods', '.ots']

async function initialDocument(): Promise<void> {
  if (initialChecked) return
  initialChecked = true
  const doc = await getHost()
    .initialDocument('sheets')
    .catch(() => null)
  if (doc) queued.push(doc)
}

/** a file dropped on the page opens like File ▸ Open */
export function queueDroppedFile(doc: HostDocument): void {
  queued.push(doc)
  menuActions.emit('open')
}

function draftKeyOf(doc: { id: string | null; name: string }): string {
  return `sheets:${doc.id ?? doc.name}`
}

let recoveryReply: ((restore: boolean) => void) | null = null

async function askRecovery(name: string, savedAt: number): Promise<boolean> {
  return new Promise((resolve) => {
    recoveryReply = resolve
    recoveryPrompts.emit({
      title: 'Recover unsaved changes?',
      body: `${name} has changes from an earlier session that were never saved. Restore them, or open the last saved version?`,
      restoreLabel: 'Restore',
      discardLabel: 'Open Saved Version',
      fileName: name,
      savedAtMs: savedAt,
    })
  })
}

async function openDocument(doc: QueuedDocument): Promise<WorkbookFile> {
  const ext = doc.name.slice(doc.name.lastIndexOf('.') + 1).toLowerCase()
  const draftKey = draftKeyOf(doc)
  let request: OpenRequest = { name: doc.name, bytes: doc.bytes }
  let restored = false
  const draft = await getHost()
    .drafts.get(draftKey)
    .catch(() => null)
  if (draft && (await askRecovery(doc.name, draft.savedAt))) {
    request = { name: draft.name, bytes: draft.bytes }
    restored = true
  } else if (draft) {
    await getHost().drafts.delete(draftKey)
  }
  const file = await call('open', request)
  sessions.set(file.sessionId, {
    hostId: doc.readOnly || doc.newBlank ? null : doc.id,
    name: doc.name,
    needsSaveAs: file.needsSaveAs === true || doc.readOnly === true || doc.newBlank === true,
    csv: ext === 'csv' && !restored,
    draftKey,
  })
  if (doc.newBlank) return { ...file, needsSaveAs: true, unsavedNew: true }
  // a 0-byte .xlsx is an empty workbook, not a corrupt one: like the desktop,
  // Save writes it back even with no edits (the restore path)
  if (doc.bytes.byteLength === 0 && ext === 'xlsx') return { ...file, restoredFromRecovery: true }
  return restored ? { ...file, restoredFromRecovery: true, name: doc.name, path: doc.name } : file
}

function stemOf(name: string): string {
  return name.replace(/\.[^.]+$/, '')
}

function resolveEdits(request: WorkbookSaveRequest): WorkbookSaveRequest {
  if (request.editsTransferId === undefined) return request
  const transfer = transfers.get(request.editsTransferId)
  transfers.delete(request.editsTransferId)
  if (!transfer || transfer.sessionId !== request.sessionId)
    throw new Error('Unknown save transfer.')
  const { editsTransferId: _id, ...rest } = request
  return { ...rest, edits: transfer.edits }
}

async function saveWorkbook(input: WorkbookSaveRequest) {
  const request = resolveEdits(input)
  const meta = sessions.get(request.sessionId)
  if (!meta) throw new Error('Unknown workbook session.')
  const host = getHost()
  const macroEnabled = /\.xlsm$/i.test(meta.name)
  const csvInPlace = request.mode === 'save' && meta.csv && request.csvContent !== undefined
  const saveAs = request.mode === 'save-as' || (meta.needsSaveAs && !csvInPlace)
  // AutoSave of a workbook no host file holds yet: keep the work as a draft
  // instead of asking where to save in the middle of typing
  if (request.quiet && (saveAs || meta.hostId === null)) {
    await writeRecovery(request)
    return { canceled: true as const }
  }
  const prepared: PreparedSave = await call('prepareSave', request, macroEnabled)
  const xlsxName = `${stemOf(meta.name)}.${macroEnabled ? 'xlsm' : 'xlsx'}`
  const target = csvInPlace
    ? {
        name: meta.name,
        bytes: new TextEncoder().encode(`\uFEFF${request.csvContent ?? ''}`),
        mime: 'text/csv',
      }
    : {
        name: request.defaultName
          ? `${request.defaultName}.${macroEnabled ? 'xlsm' : 'xlsx'}`
          : xlsxName,
        bytes: prepared.bytes,
        mime: macroEnabled
          ? 'application/vnd.ms-excel.sheet.macroEnabled.12'
          : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      }
  const result = await host.saveDocument({
    id: saveAs ? null : meta.hostId,
    name: target.name,
    bytes: target.bytes,
    mime: target.mime,
    mode: saveAs ? 'saveAs' : request.quiet ? 'auto' : 'save',
  })
  if (!result.ok) {
    await call('discardSave', request.sessionId)
    if (result.canceled) return { canceled: true as const }
    throw new Error(result.error ?? 'The workbook could not be saved.')
  }
  const savedName = csvInPlace ? xlsxName : result.name
  let file = await call('commitSave', request.sessionId, savedName)
  sessions.delete(request.sessionId)
  if (csvInPlace) file = { ...file, name: meta.name, path: meta.name, csvPath: meta.name }
  const draftKey = draftKeyOf({ id: result.id, name: result.name })
  sessions.set(file.sessionId, {
    hostId: result.id,
    name: csvInPlace ? meta.name : result.name,
    needsSaveAs: false,
    csv: csvInPlace,
    draftKey,
  })
  await host.drafts.delete(meta.draftKey).catch(() => undefined)
  if (draftKey !== meta.draftKey) await host.drafts.delete(draftKey).catch(() => undefined)
  if (!csvInPlace) document.title = result.name
  return { canceled: false as const, file, touchedEntries: prepared.touchedEntries }
}

async function writeRecovery(input: WorkbookSaveRequest): Promise<{ ok: boolean }> {
  try {
    const request = resolveEdits(input)
    const meta = sessions.get(request.sessionId)
    if (!meta) return { ok: false }
    const bytes = await call('recoveryBytes', request)
    await getHost().drafts.put(meta.draftKey, { name: `${stemOf(meta.name)}.xlsx`, bytes })
    return { ok: true }
  } catch (error) {
    console.warn('[sheets] recovery copy failed:', error)
    return { ok: false }
  }
}

// ---- printing ---------------------------------------------------------------

/**
 * Prints the laid-out sheet HTML through the browser's print dialog, which
 * also offers Save as PDF. The HTML is the same document the desktop build
 * handed to Chromium's printToPDF.
 */
function printHtml(request: WorkbookExportPdfRequest): Promise<void> {
  return new Promise((resolve) => {
    const frame = document.createElement('iframe')
    frame.setAttribute('aria-hidden', 'true')
    // the printed document is built from file content: no scripts or forms run
    // in it and it cannot navigate; same-origin so this page can wait on it and print
    frame.setAttribute('sandbox', 'allow-same-origin allow-modals')
    frame.style.position = 'fixed'
    frame.style.width = '0'
    frame.style.height = '0'
    frame.style.border = '0'
    const size =
      typeof request.pageSize === 'string'
        ? `${request.pageSize} ${request.landscape ? 'landscape' : 'portrait'}`
        : request.landscape
          ? `${request.pageSize.height}in ${request.pageSize.width}in`
          : `${request.pageSize.width}in ${request.pageSize.height}in`
    const m = request.margins
    const pageCss = `<style>@page{size:${size};margin:${m.top}in ${m.right}in ${m.bottom}in ${m.left}in}html{zoom:${request.scale}}</style>`
    frame.srcdoc = request.html.includes('</head>')
      ? request.html.replace('</head>', `${pageCss}</head>`)
      : pageCss + request.html
    frame.onload = () => {
      const win = frame.contentWindow
      const done = () => {
        frame.remove()
        resolve()
      }
      if (!win) return done()
      win.addEventListener('afterprint', done, { once: true })
      win.focus()
      win.print()
      // Some browsers never fire afterprint for a frame; don't strand it.
      setTimeout(() => {
        if (frame.isConnected) done()
      }, 60_000)
    }
    document.body.appendChild(frame)
  })
}

// ---- the API ------------------------------------------------------------------

const unsupported = (what: string) => () =>
  Promise.reject(new Error(`${what} is not available in the browser version.`))

export function createBrowserDesktopApi(): DesktopApi {
  const host = getHost()
  return {
    openSourcePath: async () => undefined,
    getLanguage: async () => 'en',
    getNumberLocale: async () => navigator.language,
    onLanguageChanged: () => () => undefined,
    getTheme: async () => getUiTheme(),
    // the host's preferences reach every tab of the suite: a change made in another one applies here
    onThemeChanged: (handler) => watchPref<UiTheme>(PREF_THEME, handler),
    getDocumentTheme: async () => getDocTheme(),
    onDocumentThemeChanged: (handler) => watchPref<DocTheme>(PREF_DOC_THEME, handler),
    // the unit Docs' Preferences pick applies across the suite, as the desktop shell's did
    getMeasurementUnit: async () =>
      measurementUnitState(host.prefs.get(MEASUREMENT_UNIT_PREF, null)),
    onMeasurementUnitChanged: (handler) =>
      host.prefs.subscribe(MEASUREMENT_UNIT_PREF, (value) => handler(measurementUnitState(value))),
    getAutoSaveDefault: async () =>
      host.prefs.get<AutoSaveDefault>(PREF_AUTOSAVE, { on: false, updatedAt: 0 }),
    getCsvImportLimit: async () => 256,
    onAutoSaveDefaultChanged: (handler) => watchPref<AutoSaveDefault>(PREF_AUTOSAVE, handler),
    onChromePressed: () => () => undefined,
    async selectWorkbook(source) {
      await initialDocument()
      const doc: QueuedDocument | null =
        queued.shift() ??
        (await host.pickDocument({
          accept: WORKBOOK_ACCEPT,
          description: 'Spreadsheets',
          ...(source ? { source } : {}),
        }))
      if (!doc) return null
      const file = await openDocument(doc)
      document.title = file.name
      if (!doc.newBlank) host.opened?.({ id: doc.id, name: doc.name })
      return file
    },
    openEncryptedWorkbook: unsupported('Opening password-protected workbooks'),
    updateWorkbookPassword: unsupported('Workbook passwords'),
    async selectWorkbooksForMerge() {
      const doc = await host.pickDocument({ accept: WORKBOOK_ACCEPT, description: 'Spreadsheets' })
      if (!doc) return null
      const file = await call('open', { name: doc.name, bytes: doc.bytes })
      sessions.set(file.sessionId, {
        hostId: null,
        name: doc.name,
        needsSaveAs: true,
        csv: false,
        draftKey: `sheets:merge:${file.sessionId}`,
      })
      return [file]
    },
    openWorkbooksForMerge: async () => null,
    reopenWorkbook: async () => null,
    onSidecarCrashed: () => () => undefined,
    readWorkbookRange: (request) => call('readRange', request) as never,
    readWorkbookFormulas: (request) => call('readFormulas', request) as never,
    filterWorkbookRows: (request) => call('filterRows', request) as never,
    findWorkbookCells: (request) => call('findCells', request) as never,
    listWorkbookConnections: (request) => call('listConnections', request),
    refreshWorkbookConnection: unsupported('Refreshing web queries'),
    readWorkbookRowOutline: (request) => call('readRowOutline', request) as never,
    recalcWorkbook: (request) => call('recalc', request),
    listExternalLinks: (request) => call('listExternalLinks', request),
    updateExternalLinks: unsupported('Updating external links'),
    readExternalLinkUsage: (request) => call('readExternalLinkUsage', request) as never,
    selectExternalLinkSource: async () => null,
    listWorkbookTabs: async () => ({ tabs: [] }),
    armWorkbookPick: unsupported('Picking a range in another workbook'),
    sendWorkbookPickSelection: async () => undefined,
    cancelWorkbookPick: async () => undefined,
    onWorkbookPickArmed: () => () => undefined,
    onWorkbookPickSelected: () => () => undefined,
    onWorkbookPickCancelled: () => () => undefined,
    revealLinkSource: () => undefined,
    readWorkbookMedia: (request) => call('readMedia', request) as never,
    readPivotDefinition: (request) => call('readPivotDefinition', request),
    readSlicerState: (request) => call('readSlicerState', request),
    readWorkbookRedactions: (request) => call('readRedactions', request),
    readWorkbookQueries: (request) => call('readQueries', request),
    readLocalImage: unsupported('Reading images by path'),
    captureScreenSources: async () => ({ status: 'denied', sources: [] }),
    captureScreenSource: async () => null,
    saveWorkbookEdits: (request) => saveWorkbook(request),
    async beginSaveEditsTransfer(request) {
      transfers.set(request.transferId, { sessionId: request.sessionId, edits: [] })
    },
    async sendSaveEditsChunk(request) {
      const transfer = transfers.get(request.transferId)
      if (!transfer || transfer.sessionId !== request.sessionId)
        throw new Error('Unknown save transfer.')
      const edits = JSON.parse(request.editsJson) as WorkbookCellEdit[]
      for (const edit of edits) transfer.edits.push(edit)
    },
    async abortSaveEditsTransfer(request) {
      transfers.delete(request.transferId)
    },
    writeWorkbookRecovery: (request) => writeRecovery(request),
    autoRenameWorkbook: async () => ({ renamed: false }),
    async exportPdf(request) {
      await printHtml(request)
      return { canceled: false, path: request.fileName }
    },
    async printWorkbook(request) {
      await printHtml(request)
      return { ok: true }
    },
    listPrinters: async () => [],
    async exportCsv(request) {
      if (request.hasFormulas) {
        // Excel's CSV warning: offer keeping the formulas in an .xlsx first
        const { response } = await showMessageBox({
          type: 'warning',
          message: tBrowser('csvFormulaLossMsg'),
          detail: tBrowser('csvFormulaLossDetail'),
          buttons: [tBrowser('csvKeepXlsxBtn'), tBrowser('csvContinueBtn'), tBrowser('btnCancel')],
          defaultId: 0,
          cancelId: 2,
        })
        if (response === 0) return { canceled: true, saveAsXlsxInstead: true }
        if (response === 2) return { canceled: true }
      }
      const name = /\.csv$/i.test(request.fileName) ? request.fileName : `${request.fileName}.csv`
      const result = await host.exportFile({
        name,
        bytes: new TextEncoder().encode(`\uFEFF${request.content}`),
        mime: 'text/csv',
      })
      if (!result.ok) return { canceled: true }
      return { canceled: false, path: result.name }
    },
    async confirmCsvSave() {
      const { response } = await showMessageBox({
        type: 'question',
        message: tBrowser('csvKeepFormatMsg'),
        detail: tBrowser('csvKeepFormatDetail'),
        buttons: [tBrowser('csvContinueBtn'), tBrowser('csvKeepXlsxBtn'), tBrowser('btnCancel')],
        defaultId: 0,
        cancelId: 2,
      })
      return response === 0 ? 'csv' : response === 1 ? 'xlsx' : 'cancel'
    },
    async closeWorkbook(sessionId) {
      sessions.delete(sessionId)
      await call('close', sessionId)
    },
    async openExternal(url) {
      // links in cells open in a new tab; the editor itself never fetches them
      if (/^https?:\/\//i.test(url) || /^mailto:/i.test(url)) {
        window.open(url, '_blank', 'noopener,noreferrer')
      }
    },
    onMenuAction: (callback) => menuActions.on(callback),
    onWorkbookRenamed: () => () => undefined,
    notifyPendingEdits(count) {
      pendingEdits = count
    },
    onCloseSaveRequest: () => () => undefined,
    reportCloseSaveResult: () => undefined,
    onRecoveryPrompt: (callback) => recoveryPrompts.on(callback),
    replyRecoveryPrompt(restore) {
      const reply = recoveryReply
      recoveryReply = null
      reply?.(restore)
    },
    consumeNewBlankWorkbook: async () => false,
    async hasQueuedWorkbook() {
      await initialDocument()
      // nothing to open: a new workbook, as the desktop's New spreadsheet made
      // one (its first Save is a Save As; until then AutoSave keeps a draft)
      if (queued.length === 0 && !blankQueued) {
        blankQueued = true
        queued.push({ id: 'new', name: 'Book1.xlsx', bytes: new Uint8Array(0), newBlank: true })
      }
      return queued.length > 0
    },
    getUserDisplayName: () => host.userName(),
    onUserDisplayNameChanged: () => () => undefined,
    appendCopyEmf: async () => ({ ok: false }),
    isCopyEmfAvailable: async () => false,
    getPathForFile: (file) => file.name,
  }
}

let pendingEdits = 0

/** installs window.desktopApi and the unsaved-work guard on the tab */
export function installBrowserDesktopApi(): void {
  ;(window as unknown as { desktopApi: DesktopApi }).desktopApi = createBrowserDesktopApi()
  // the host asks for a document (Workshop chose another): it opens as File ▸ Open would
  getHost().onOpenRequest?.((doc) => queueDroppedFile(doc))
  window.addEventListener('beforeunload', (event) => {
    if (pendingEdits > 0) event.preventDefault()
  })
}
