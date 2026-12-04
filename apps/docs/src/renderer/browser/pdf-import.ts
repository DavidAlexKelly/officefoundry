import type { PdfLoadErrorCode } from '@genoffice/pdf2docx'

/**
 * PDF import for File ▸ Open: the PDF is converted to a new .docx in the
 * browser (@genoffice/pdf2docx on PDFium wasm) and opened as an unsaved
 * document. PDFs are untrusted input, so the conversion runs in its own
 * module worker that is terminated after every file (or when it overruns
 * its time budget), and oversized files are refused before any parsing.
 */

/** largest PDF the import converts */
export const PDF_IMPORT_MAX_BYTES = 200 * 1024 * 1024
/** most pages the import converts (every page is held in memory until the whole file is analyzed) */
export const PDF_IMPORT_MAX_PAGES = 1000
/** a conversion still running after this long is stopped */
export const PDF_IMPORT_TIMEOUT_MS = 10 * 60 * 1000

export interface PdfImportRequest {
  bytes: ArrayBuffer
  maxPages: number
}

export type PdfImportResponse =
  | { ok: true; docx: ArrayBuffer; pages: number }
  | { ok: false; code: PdfLoadErrorCode | 'failed'; error: string }

export type PdfImportErrorCode = PdfLoadErrorCode | 'too-large' | 'failed'

export class PdfImportError extends Error {
  readonly code: PdfImportErrorCode

  constructor(code: PdfImportErrorCode, message: string) {
    super(message)
    this.name = 'PdfImportError'
    this.code = code
  }
}

/** a worker running the conversion; replaced in tests */
export type PdfImportWorkerFactory = () => Worker

const defaultWorker: PdfImportWorkerFactory = () =>
  new Worker(new URL('./pdf-import-worker.ts', import.meta.url), { type: 'module' })

/** convert PDF bytes to .docx bytes; failures throw PdfImportError */
export async function convertPdfToDocxInWorker(
  bytes: Uint8Array,
  createWorker: PdfImportWorkerFactory = defaultWorker,
  timeoutMs = PDF_IMPORT_TIMEOUT_MS,
): Promise<Uint8Array> {
  if (bytes.byteLength > PDF_IMPORT_MAX_BYTES) {
    throw new PdfImportError('too-large', `PDF is ${bytes.byteLength} bytes`)
  }
  if (typeof Worker === 'undefined' && createWorker === defaultWorker) {
    throw new PdfImportError('failed', 'Web Workers are not available')
  }
  let worker: Worker
  try {
    worker = createWorker()
  } catch (error) {
    throw new PdfImportError('failed', `could not start the PDF worker: ${String(error)}`)
  }
  // a copy goes to the worker: the caller's bytes stay usable
  const copy = bytes.slice().buffer as ArrayBuffer
  try {
    const response = await new Promise<PdfImportResponse>((resolve, reject) => {
      const timer = setTimeout(
        () => reject(new PdfImportError('failed', 'PDF conversion timed out')),
        timeoutMs,
      )
      worker.onmessage = (e: MessageEvent<PdfImportResponse>) => {
        clearTimeout(timer)
        resolve(e.data)
      }
      // a crash (out of memory on a hostile file, a wasm trap) ends the conversion
      worker.onerror = (e: ErrorEvent) => {
        clearTimeout(timer)
        e.preventDefault?.()
        reject(new PdfImportError('failed', e.message || 'PDF worker failed'))
      }
      worker.postMessage(
        { bytes: copy, maxPages: PDF_IMPORT_MAX_PAGES } satisfies PdfImportRequest,
        [copy],
      )
    })
    if (!response.ok) throw new PdfImportError(response.code, response.error)
    return new Uint8Array(response.docx)
  } finally {
    worker.terminate()
  }
}
