import { createIndexedDbDraftStore, createLocalPrefStore } from './stores'
import { downloadSettledForTests } from './e2e'
import type {
  ExportRequest,
  HostDocument,
  OfficeApp,
  OfficeHost,
  PickOptions,
  SaveRequest,
  SaveResult,
} from './types'

/**
 * Foundry host: documents are objects of an ontology object type, their bytes
 * an attachment property, and every save applies an action that records the
 * new attachment as the object's next version (the PhotoAsset model).
 *
 * All requests go to the Foundry stack the widget is served from (`baseUrl`,
 * same origin by default) through the Ontology REST API v2:
 *
 *   GET  /api/v2/ontologies/{ontology}/objects/{type}/{pk}
 *   GET  /api/v2/ontologies/{ontology}/objects/{type}/{pk}/attachments/{prop}/content
 *   POST /api/v2/ontologies/attachments/upload?filename=…
 *   POST /api/v2/ontologies/{ontology}/actions/{action}/apply
 *   GET  /api/v2/admin/users/getCurrent
 *
 * Nothing else is contacted. The object type, property and action names are
 * configuration (see FoundryConfig and docs/foundry.md) so the editors stay
 * independent of a particular ontology.
 */

export interface FoundryConfig {
  /** Foundry stack URL; '' = the page's own origin */
  baseUrl: string
  /** ontology API name or RID */
  ontology: string
  /** object type API name of office documents, e.g. "OfficeDocument" */
  objectType: string
  /** properties of that object type */
  properties: {
    /** attachment property holding the current file */
    file: string
    /** string property with the file name */
    name: string
    /** optional string property with the current version label */
    version?: string
  }
  /** action that records a new version: parameters (document, file, name) */
  saveVersionAction: string
  /** action that creates a document: parameters (file, name, app); returns the new object */
  createDocumentAction: string
  /** bearer token for the stack; null sends none (the stack's session cookie authenticates) */
  getToken(): Promise<string | null>
  /** the object this page opened, when the URL does not say (Workshop widget parameter) */
  documentId?: () => Promise<string | null>
}

interface ApplyActionResponse {
  edits?: { addedObjects?: Array<{ primaryKey: string }> }
}

export class FoundryError extends Error {
  constructor(
    message: string,
    readonly status: number,
  ) {
    super(message)
  }
}

function joinUrl(base: string, path: string): string {
  return `${base.replace(/\/+$/, '')}${path}`
}

/** `?document=<pk>` (or `?objectId=`) on the widget URL names the object to open */
function documentIdFromUrl(): string | null {
  if (typeof location === 'undefined') return null
  const params = new URLSearchParams(location.search)
  return params.get('document') ?? params.get('objectId')
}

export function createFoundryHost(config: FoundryConfig): OfficeHost {
  const enc = encodeURIComponent
  const ontologyPath = `/api/v2/ontologies/${enc(config.ontology)}`

  async function call(path: string, init: RequestInit = {}): Promise<Response> {
    const token = await config.getToken()
    const response = await fetch(joinUrl(config.baseUrl, path), {
      ...init,
      credentials: 'same-origin',
      headers: { ...(token ? { Authorization: `Bearer ${token}` } : {}), ...(init.headers ?? {}) },
    })
    if (!response.ok) {
      const text = await response.text().catch(() => '')
      throw new FoundryError(`Foundry ${response.status}: ${text.slice(0, 300)}`, response.status)
    }
    return response
  }

  async function loadDocument(pk: string): Promise<HostDocument> {
    const objectPath = `${ontologyPath}/objects/${enc(config.objectType)}/${enc(pk)}`
    const object = (await (await call(objectPath)).json()) as Record<string, unknown>
    const content = await call(`${objectPath}/attachments/${enc(config.properties.file)}/content`)
    const name = String(object[config.properties.name] ?? 'Document')
    const version = config.properties.version ? object[config.properties.version] : undefined
    return {
      id: pk,
      name,
      bytes: new Uint8Array(await content.arrayBuffer()),
      ...(version == null ? {} : { version: String(version) }),
    }
  }

  async function upload(name: string, bytes: Uint8Array | Blob, mime: string): Promise<string> {
    const response = await call(`/api/v2/ontologies/attachments/upload?filename=${enc(name)}`, {
      method: 'POST',
      headers: { 'Content-Type': mime },
      body: bytes instanceof Blob ? bytes : new Blob([bytes as BlobPart], { type: mime }),
    })
    const { rid } = (await response.json()) as { rid: string }
    return rid
  }

  async function apply(
    action: string,
    parameters: Record<string, unknown>,
  ): Promise<ApplyActionResponse> {
    const response = await call(`${ontologyPath}/actions/${enc(action)}/apply`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ parameters, options: { returnEdits: 'ALL' } }),
    })
    return (await response.json()) as ApplyActionResponse
  }

  let app: OfficeApp = 'docs'

  async function create(name: string, bytes: Uint8Array | Blob, mime: string): Promise<SaveResult> {
    const rid = await upload(name, bytes, mime)
    const result = await apply(config.createDocumentAction, { file: rid, name, app })
    const pk = result.edits?.addedObjects?.[0]?.primaryKey
    if (!pk) return { ok: false, error: 'The create action returned no document' }
    return { ok: true, id: String(pk), name }
  }

  const failure = (error: unknown): SaveResult => ({
    ok: false,
    error: error instanceof Error ? error.message : String(error),
  })

  return {
    kind: 'foundry',
    async initialDocument(which: OfficeApp): Promise<HostDocument | null> {
      app = which
      const pk = documentIdFromUrl() ?? (await config.documentId?.()) ?? null
      return pk ? loadDocument(pk) : null
    },
    async pickDocument(_options: PickOptions): Promise<HostDocument | null> {
      // Documents are chosen in Workshop (the widget's object parameter), not
      // from inside the editor; a local file can still be imported.
      const { createLocalHost } = await import('./local')
      const picked = await createLocalHost().pickDocument(_options)
      return picked ? { ...picked, id: '' } : null
    },
    async saveDocument(request: SaveRequest): Promise<SaveResult> {
      try {
        if (request.mode === 'saveAs' || !request.id) {
          if (request.mode === 'auto') return { ok: false, error: 'no-target' }
          return await create(request.name, request.bytes, request.mime)
        }
        const rid = await upload(request.name, request.bytes, request.mime)
        await apply(config.saveVersionAction, {
          document: request.id,
          file: rid,
          name: request.name,
        })
        return { ok: true, id: request.id, name: request.name }
      } catch (error) {
        return failure(error)
      }
    },
    async exportFile(request: ExportRequest): Promise<SaveResult> {
      // exports (PDF, images, CSV) are downloads; they are not new versions
      const { downloadBytes } = await import('./local')
      downloadBytes(request.name, request.bytes, request.mime)
      await downloadSettledForTests(request.name)
      return { ok: true, id: '', name: request.name }
    },
    async userName(): Promise<string> {
      try {
        const user = (await (await call('/api/v2/admin/users/getCurrent')).json()) as {
          username?: string
          givenName?: string
          familyName?: string
        }
        const full = [user.givenName, user.familyName].filter(Boolean).join(' ')
        return full || user.username || 'Author'
      } catch {
        return 'Author'
      }
    },
    prefs: createLocalPrefStore('office-foundry'),
    drafts: createIndexedDbDraftStore(),
  }
}
