import { createWasi, mkdirSync, ProcExit } from '@genoffice/host/memfs'
import type { EngineCall } from './sidecar-client'

/**
 * Engines that trapped. The wasm32-wasip1 build aborts on panic (no unwinding),
 * so a panic or out-of-memory on a hostile workbook leaves the instance with
 * its state half-borrowed: every later call would fail too. The worker drops a
 * stopped engine and starts a fresh one.
 */
const stoppedEngines = new WeakSet<EngineCall>()
export const isEngineStopped = (engine: EngineCall): boolean => stoppedEngines.has(engine)

/**
 * The xlsx engine: the desktop sidecar's Rust crate compiled to WebAssembly
 * (wasm32-wasip1, single-threaded), instantiated once per worker over the
 * worker's in-memory file system.
 */
export async function loadEngine(
  wasm: BufferSource | WebAssembly.Module | Response,
): Promise<EngineCall> {
  // the engine stages its scratch files under TMPDIR
  mkdirSync('/tmp', { recursive: true })
  const wasi = createWasi({ TMPDIR: '/tmp' }, (line) => console.debug('[xlsx-engine]', line))
  const imports = { wasi_snapshot_preview1: wasi.imports } as unknown as WebAssembly.Imports
  let instance: WebAssembly.Instance
  if (wasm instanceof Response) {
    instance = (await WebAssembly.instantiateStreaming(wasm, imports)).instance
  } else if (wasm instanceof WebAssembly.Module) {
    instance = await WebAssembly.instantiate(wasm, imports)
  } else {
    instance = (await WebAssembly.instantiate(wasm, imports)).instance
  }
  const exports = instance.exports as {
    memory: WebAssembly.Memory
    _initialize?: () => void
    sidecar_alloc(len: number): number
    sidecar_free(ptr: number, len: number): void
    sidecar_handle(ptr: number, len: number): number
    sidecar_response_ptr(): number
  }
  wasi.bind(exports.memory)
  exports._initialize?.()
  const encoder = new TextEncoder()
  const decoder = new TextDecoder()
  const stopped = () => new Error('The spreadsheet engine stopped on a file it could not read.')
  const call: EngineCall = (line: string): string => {
    if (stoppedEngines.has(call)) throw stopped()
    const bytes = encoder.encode(line)
    try {
      const ptr = exports.sidecar_alloc(bytes.length)
      new Uint8Array(exports.memory.buffer, ptr, bytes.length).set(bytes)
      const len = exports.sidecar_handle(ptr, bytes.length)
      const out = exports.sidecar_response_ptr()
      const response = decoder.decode(new Uint8Array(exports.memory.buffer, out, len))
      exports.sidecar_free(ptr, bytes.length)
      return response
    } catch (error) {
      // a trap (panic, out of memory) or exit: the instance is not usable any more
      stoppedEngines.add(call)
      if (error instanceof ProcExit || error instanceof WebAssembly.RuntimeError)
        throw Object.assign(stopped(), { cause: error })
      throw error
    }
  }
  return call
}
