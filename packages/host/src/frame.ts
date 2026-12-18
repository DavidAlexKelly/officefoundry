/**
 * A host for an editor running in a frame of another editor's page (Word
 * shows a PDF in the PDF editor, framed in its own window). The frame does not
 * choose a host of its own: every operation that reaches the user's files is
 * relayed to the embedding page, which runs it on the host it already has
 * (local browser, Foundry or desktop). So a PDF saved from inside Word lands
 * where Word's documents land, and there is one place that decides.
 *
 * Preferences and recovery drafts are browser storage of the shared origin,
 * which the frame reads directly. Both sides check the other is the expected
 * window of the same origin; a message from anywhere else is ignored.
 *
 * In Foundry's custom widget runtime the page has an opaque origin ("null"),
 * and so does the frame it writes: there a message can be addressed only to
 * "*", and arrives from origin "null". The window check is what holds then
 * (see peerTarget / fromPeer).
 */
import { createIndexedDbDraftStore, createLocalPrefStore } from './stores'
import type {
  ExportRequest,
  HostDocument,
  OfficeApp,
  OfficeHost,
  PickOptions,
  SaveRequest,
} from './types'

const REQUEST = 'genoffice:frame-host'
const REPLY = 'genoffice:frame-host-reply'

type Method = 'initialDocument' | 'pickDocument' | 'saveDocument' | 'exportFile' | 'userName'
const METHODS: ReadonlySet<string> = new Set<Method>([
  'initialDocument',
  'pickDocument',
  'saveDocument',
  'exportFile',
  'userName',
])

interface RequestMessage {
  type: typeof REQUEST
  id: number
  method: Method
  args: unknown[]
}

interface ReplyMessage {
  type: typeof REPLY
  id: number
  ok: boolean
  value?: unknown
  error?: string
}

/**
 * This page's origin. `self.origin`, not `location.origin`: a frame whose
 * document its parent wrote (srcdoc, Word's PDF frame in a widget build) has
 * the address about:srcdoc, whose location.origin reads "null" while the
 * frame's origin is its parent's.
 */
function pageOrigin(): string {
  return typeof self !== 'undefined' && typeof self.origin === 'string'
    ? self.origin
    : location.origin
}

/**
 * The target origin for a message between the editor page and its frame:
 * this page's origin, or "*" where it is opaque and can be named no other way
 * (the receiving window is still the one the sender holds).
 */
export function peerTarget(): string {
  const origin = pageOrigin()
  return origin === 'null' ? '*' : origin
}

/**
 * Did this message come from a page of this one's origin? With an opaque
 * origin every sender reads "null"; callers check the sending window as well.
 */
export function fromPeer(event: MessageEvent): boolean {
  return event.origin === pageOrigin()
}

/**
 * The frame side: an OfficeHost whose file operations run in `parent`.
 * `kind` is the parent host's kind, which editors read to word their prompts.
 */
export function createFrameHost(
  parent: Window,
  kind: OfficeHost['kind'],
  origin?: string,
): OfficeHost {
  const target = origin ?? peerTarget()
  const fromParent = (event: MessageEvent) =>
    origin === undefined ? fromPeer(event) : event.origin === origin
  let seq = 0
  const pending = new Map<number, { resolve(value: unknown): void; reject(error: Error): void }>()
  window.addEventListener('message', (event: MessageEvent) => {
    if (event.source !== parent || !fromParent(event)) return
    const data = event.data as ReplyMessage
    if (data?.type !== REPLY) return
    const call = pending.get(data.id)
    if (!call) return
    pending.delete(data.id)
    if (data.ok) call.resolve(data.value)
    else call.reject(new Error(data.error ?? 'The host operation failed'))
  })
  const call = <T>(method: Method, ...args: unknown[]): Promise<T> =>
    new Promise<T>((resolve, reject) => {
      const id = ++seq
      pending.set(id, { resolve: resolve as (value: unknown) => void, reject })
      parent.postMessage({ type: REQUEST, id, method, args } satisfies RequestMessage, target)
    })
  return {
    kind,
    // the document the embedding page opened this frame for
    initialDocument: (app: OfficeApp) => call<HostDocument | null>('initialDocument', app),
    pickDocument: (options: PickOptions) => call<HostDocument | null>('pickDocument', options),
    saveDocument: (request: SaveRequest) => call('saveDocument', request),
    exportFile: (request: ExportRequest) => call('exportFile', request),
    userName: () => call<string>('userName'),
    prefs: createLocalPrefStore(),
    drafts: createIndexedDbDraftStore(),
  }
}

/**
 * The embedding side: answers `frame`'s host requests with `host` (whose
 * initialDocument is the document the frame shows). Returns a function that
 * stops answering.
 */
export function serveFrameHost(
  frame: () => Window | null,
  host: () => OfficeHost,
  origin?: string,
): () => void {
  const target = origin ?? peerTarget()
  const onMessage = (event: MessageEvent) => {
    const source = frame()
    if (!source || event.source !== source) return
    if (origin === undefined ? !fromPeer(event) : event.origin !== origin) return
    const data = event.data as RequestMessage
    if (data?.type !== REQUEST || !METHODS.has(data.method) || !Array.isArray(data.args)) return
    const reply = (message: Omit<ReplyMessage, 'type' | 'id'>) =>
      source.postMessage({ type: REPLY, id: data.id, ...message } satisfies ReplyMessage, target)
    const served = host()
    const run = served[data.method] as (...args: unknown[]) => Promise<unknown>
    Promise.resolve()
      .then(() => run.apply(served, data.args))
      .then(
        (value) => reply({ ok: true, value }),
        (error: unknown) =>
          reply({ ok: false, error: error instanceof Error ? error.message : String(error) }),
      )
  }
  window.addEventListener('message', onMessage)
  return () => window.removeEventListener('message', onMessage)
}
