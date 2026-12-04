import '@genoffice/host/buffer-global'
import { SheetsBackend } from './backend'
import { isEngineStopped, loadEngine } from './engine'
import { XlsxSidecarClient, type EngineCall } from './sidecar-client'

/**
 * The Excel worker: the xlsx engine (WebAssembly) and the workbook backend run
 * here, off the page's thread. The page talks to it with one message per call:
 * `{ id, method, args }` in, `{ id, ok, value | error }` out.
 */

type Method = Exclude<keyof SheetsBackend, 'constructor'>

let backend: Promise<SheetsBackend> | null = null
let engine: EngineCall | null = null
let engineUrl = ''

function start(wasmUrl: string): Promise<SheetsBackend> {
  engineUrl = wasmUrl
  backend ??= (async () => {
    const response = await fetch(wasmUrl)
    if (!response.ok) throw new Error(`The spreadsheet engine did not load (${response.status}).`)
    engine = await loadEngine(await response.arrayBuffer())
    return new SheetsBackend(new XlsxSidecarClient(engine))
  })()
  return backend
}

function transferablesOf(value: unknown): Transferable[] {
  if (value instanceof Uint8Array) return [value.buffer]
  if (value && typeof value === 'object' && 'bytes' in value) {
    const bytes = (value as { bytes: unknown }).bytes
    if (bytes instanceof Uint8Array) return [bytes.buffer]
  }
  return []
}

self.onmessage = async (event: MessageEvent) => {
  const { id, method, args, wasmUrl } = event.data as {
    id: number
    method: Method | 'init'
    args: unknown[]
    wasmUrl?: string
  }
  try {
    if (method === 'init') {
      await start(wasmUrl ?? '')
      self.postMessage({ id, ok: true, value: null })
      return
    }
    if (!backend && engineUrl) await start(engineUrl) // after a stopped engine
    if (!backend) throw new Error('The spreadsheet engine is not started.')
    const target = await backend
    const fn = target[method] as (...a: unknown[]) => unknown
    const value = await fn.apply(target, args)
    self.postMessage({ id, ok: true, value }, { transfer: transferablesOf(value) })
  } catch (error) {
    // a hostile workbook trapped the engine: drop it so the next call starts a fresh one
    if (engine && isEngineStopped(engine)) {
      engine = null
      backend = null
    }
    self.postMessage({ id, ok: false, error: error instanceof Error ? error.message : String(error) })
  }
}
