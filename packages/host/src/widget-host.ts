/**
 * The host of an editor running as a Foundry custom widget in Workshop.
 *
 * Documents are objects of an ontology object type, as with the page-configured
 * Foundry host (foundry.ts), but the configuration comes from the widget's
 * parameters, which the Workshop builder sets (static values or variables):
 * the ontology, the object type and its properties, the two actions, and the
 * document to open (`documentId`). Requests go to the widget's own origin
 * with the runtime's placeholder token, which Foundry replaces with the
 * user's token (Foundry's `createFoundryWidgetTokenProvider` does the same).
 *
 * Workshop hears what is open and what is saved: documentLoaded whenever a
 * document comes on screen (at start, from File ▸ Open, or on Workshop's
 * request) with its primary key in `documentId` ('' for a file from the
 * computer), documentSaved, documentCreated (the new object's key) and
 * saveFailed. A different `documentId` chosen in Workshop opens in place,
 * after asking about unsaved changes.
 */
import { createFoundryHost, type FoundryConfig, type FoundryHost } from './foundry'
import type {
  DraftStore,
  HostDocument,
  OfficeApp,
  OfficeHost,
  PrefStore,
  SaveRequest,
  SaveResult,
} from './types'
import type { WidgetBridge } from './widget'

/** the token Foundry's widget runtime swaps for the user's own on each request */
const WIDGET_TOKEN = 'widgets-auth'

function text(value: unknown): string {
  return typeof value === 'string' ? value.trim() : ''
}

/** preferences for the widget's lifetime: the runtime has no persistent storage */
function memoryPrefStore(): PrefStore {
  const values = new Map<string, unknown>()
  const listeners = new Map<string, Set<(value: unknown) => void>>()
  return {
    get: <T>(key: string, fallback: T): T => (values.has(key) ? (values.get(key) as T) : fallback),
    set<T>(key: string, value: T) {
      values.set(key, value)
      for (const listener of listeners.get(key) ?? []) listener(value)
    },
    subscribe(key, listener) {
      const set = listeners.get(key) ?? new Set()
      set.add(listener)
      listeners.set(key, set)
      return () => set.delete(listener)
    },
  }
}

function memoryDraftStore(): DraftStore {
  const drafts = new Map<string, { name: string; bytes: Uint8Array; savedAt: number }>()
  return {
    async put(key, draft) {
      drafts.set(key, { ...draft, savedAt: Date.now() })
    },
    async get(key) {
      return drafts.get(key) ?? null
    },
    async delete(key) {
      drafts.delete(key)
    },
  }
}

export const MISSING_SETUP =
  'This widget is not set up yet: in Workshop, fill in its Setup parameters (ontology, object type, properties and actions).'

/** asked before a document chosen in Workshop replaces one with unsaved changes */
export const DISCARD_PROMPT =
  '{name} has unsaved changes. Open the document chosen in Workshop and lose them?'

export function createWidgetHost(bridge: WidgetBridge): OfficeHost {
  let foundry: FoundryHost | null = null
  let foundryKey = ''
  /** the document on screen: its primary key, '' for one no object holds, null before any */
  let openedId: string | null = null
  let openedName = ''
  /** initialDocument has run: from then on a new documentId is a request to switch */
  let started = false
  let readOnly = false
  const openListeners = new Set<(doc: HostDocument) => void>()

  function configFromParameters(): FoundryConfig | null {
    const v = bridge.values
    const ontology = text(v.ontology)
    const objectType = text(v.objectType)
    const file = text(v.fileProperty)
    const name = text(v.nameProperty)
    const saveVersionAction = text(v.saveVersionAction)
    const createDocumentAction = text(v.createDocumentAction)
    if (!ontology || !objectType || !file || !name || !saveVersionAction || !createDocumentAction)
      return null
    const version = text(v.versionProperty)
    const modified = text(v.modifiedProperty)
    const aiFunction = text(v.aiFunction)
    const aiFunctionVersion = text(v.aiFunctionVersion)
    return {
      baseUrl: location.origin,
      ontology,
      objectType,
      properties: {
        file,
        name,
        ...(version ? { version } : {}),
        ...(modified ? { modified } : {}),
      },
      saveVersionAction,
      createDocumentAction,
      ...(aiFunction ? { aiFunction } : {}),
      ...(aiFunctionVersion ? { aiFunctionVersion } : {}),
      getToken: () => Promise.resolve(WIDGET_TOKEN),
      documentId: () => Promise.resolve(text(bridge.values.documentId) || null),
    }
  }

  /** the Foundry host for the current setup parameters (rebuilt if they change) */
  function current(): FoundryHost | null {
    const config = configFromParameters()
    if (!config) return null
    const key = JSON.stringify({ ...config, getToken: undefined, documentId: undefined })
    if (!foundry || key !== foundryKey) {
      foundry = createFoundryHost(config)
      foundryKey = key
    }
    return foundry
  }

  const report = (eventId: string, updates: Record<string, string | boolean | null>) =>
    bridge.emit(eventId, updates)

  /** a document is on screen: Workshop's documentId follows it */
  function opened(doc: { id: string; name: string }): void {
    if (doc.id === openedId && doc.name === openedName) return
    openedId = doc.id
    openedName = doc.name
    report('documentLoaded', {
      documentId: doc.id,
      fileName: doc.name,
      dirty: false,
      lastError: '',
    })
  }

  const withReadOnly = (doc: HostDocument): HostDocument =>
    readOnly && doc.id ? { ...doc, readOnly: true } : doc

  // one switch at a time; a newer choice in Workshop supersedes an older one
  let switching = 0
  async function switchTo(id: string): Promise<void> {
    const host = current()
    if (!host) return
    const mine = ++switching
    if (bridge.reportedValue('dirty') === true) {
      const name = openedName || 'This document'
      if (!window.confirm(DISCARD_PROMPT.replace('{name}', name))) {
        // Workshop's variable goes back to the document still on screen
        report('documentLoaded', { documentId: openedId ?? '', fileName: openedName })
        return
      }
    }
    try {
      const doc = withReadOnly(await host.loadDocument(id))
      if (mine !== switching) return
      if (openListeners.size === 0) {
        // an editor that cannot open in place starts again on the new document
        bridge.reload()
        return
      }
      // reported once the editor has it on screen (opened); until then a
      // repeat of the same id is not a new request
      openedId = doc.id
      openedName = ''
      for (const listener of openListeners) listener(doc)
    } catch (error) {
      if (mine !== switching) return
      report('documentLoaded', {
        lastError: error instanceof Error ? error.message : String(error),
      })
    }
  }

  // a document chosen in Workshop after start-up: open it in place
  bridge.onParameters((values) => {
    if (!started) return
    const next = text(values.documentId)
    if (next && next !== openedId) void switchTo(next)
  })

  const prefs = memoryPrefStore()
  const drafts = memoryDraftStore()

  return {
    kind: 'foundry',
    // the AI function follows the setup parameters, so it is read when asked for
    get ai() {
      return current()?.ai
    },
    async initialDocument(app: OfficeApp): Promise<HostDocument | null> {
      await bridge.whenParameters()
      readOnly = bridge.values.readOnly === true
      const host = current()
      const id = text(bridge.values.documentId)
      if (!host || !id) {
        started = true
        if (!host && id) report('documentLoaded', { lastError: MISSING_SETUP })
        return null
      }
      try {
        const doc = await host.initialDocument(app)
        if (doc) opened(doc)
        return doc ? withReadOnly(doc) : null
      } catch (error) {
        const message = error instanceof Error ? error.message : String(error)
        report('documentLoaded', { lastError: message })
        throw error
      } finally {
        started = true
        // Workshop may have chosen another document while this one loaded
        const latest = text(bridge.values.documentId)
        if (latest && openedId !== null && latest !== openedId) void switchTo(latest)
      }
    },
    async pickDocument(options) {
      const doc = await (current() ?? foundryless()).pickDocument(options)
      return doc ? withReadOnly(doc) : null
    },
    opened,
    onOpenRequest(listener) {
      openListeners.add(listener)
      return () => openListeners.delete(listener)
    },
    async saveDocument(request: SaveRequest): Promise<SaveResult> {
      const host = current()
      if (!host) {
        report('saveFailed', { lastError: MISSING_SETUP })
        return { ok: false, error: MISSING_SETUP }
      }
      if (readOnly && request.id && request.mode !== 'saveAs') {
        const error = 'This document is read only here.'
        report('saveFailed', { lastError: error })
        return { ok: false, error }
      }
      const created = !request.id || request.mode === 'saveAs'
      const result = await host.saveDocument(request)
      if (result.ok) {
        openedId = result.id
        openedName = result.name
        report(created ? 'documentCreated' : 'documentSaved', {
          documentId: result.id,
          fileName: result.name,
          lastSavedAt: new Date().toISOString(),
          dirty: false,
          lastError: '',
        })
      } else if (!result.canceled && result.error !== 'no-target') {
        report('saveFailed', { lastError: result.error ?? 'Save failed' })
      }
      return result
    },
    exportFile(request) {
      return (current() ?? foundryless()).exportFile(request)
    },
    async userName() {
      return (await current()?.userName()) ?? 'Author'
    },
    prefs,
    drafts,
  }
}

/** a stand-in for picking and exporting before the setup parameters are filled in */
function foundryless(): OfficeHost {
  return createFoundryHost({
    baseUrl: location.origin,
    ontology: '',
    objectType: '',
    properties: { file: '', name: '' },
    saveVersionAction: '',
    createDocumentAction: '',
    getToken: () => Promise.resolve(WIDGET_TOKEN),
  })
}
