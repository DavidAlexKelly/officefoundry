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
 * Saves are reported back to Workshop: documentSaved, documentCreated (the new
 * object's primary key goes into `documentId`) and saveFailed. A different
 * `documentId` chosen in Workshop reloads the widget, which then opens it.
 */
import { createFoundryHost, type FoundryConfig } from './foundry'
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

export function createWidgetHost(bridge: WidgetBridge): OfficeHost {
  let foundry: OfficeHost | null = null
  let foundryKey = ''
  let openedId: string | null = null
  let readOnly = false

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
    return {
      baseUrl: location.origin,
      ontology,
      objectType,
      properties: { file, name, ...(version ? { version } : {}) },
      saveVersionAction,
      createDocumentAction,
      getToken: () => Promise.resolve(WIDGET_TOKEN),
      documentId: () => Promise.resolve(text(bridge.values.documentId) || null),
    }
  }

  /** the Foundry host for the current setup parameters (rebuilt if they change) */
  function current(): OfficeHost | null {
    const config = configFromParameters()
    if (!config) return null
    const key = JSON.stringify({ ...config, getToken: undefined, documentId: undefined })
    if (!foundry || key !== foundryKey) {
      foundry = createFoundryHost(config)
      foundryKey = key
    }
    return foundry
  }

  // a document chosen in Workshop after this one opened: reload to open it
  bridge.onParameters((values) => {
    const next = text(values.documentId) || null
    if (openedId !== null && next !== null && next !== openedId) bridge.reload()
  })

  const report = (eventId: string, updates: Record<string, string | boolean | null>) =>
    bridge.emit(eventId, updates)

  const prefs = memoryPrefStore()
  const drafts = memoryDraftStore()

  return {
    kind: 'foundry',
    async initialDocument(app: OfficeApp): Promise<HostDocument | null> {
      await bridge.whenParameters()
      readOnly = bridge.values.readOnly === true
      const host = current()
      const id = text(bridge.values.documentId)
      if (!host) {
        if (id) report('documentLoaded', { lastError: MISSING_SETUP })
        return null
      }
      if (!id) return null
      try {
        // the create action's `app` parameter names the editor; the PDF widget says "pdf"
        const doc = await host.initialDocument(bridge.widget === 'pdf' ? ('pdf' as OfficeApp) : app)
        openedId = doc?.id ?? null
        if (doc) report('documentLoaded', { fileName: doc.name, dirty: false, lastError: '' })
        return doc && readOnly ? { ...doc, readOnly: true } : doc
      } catch (error) {
        const message = error instanceof Error ? error.message : String(error)
        report('documentLoaded', { lastError: message })
        throw error
      }
    },
    pickDocument(options) {
      return (current() ?? foundryless()).pickDocument(options)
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
