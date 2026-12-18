/**
 * The PDF editor framed in Word's window, and what it says to Word. Both sides
 * import this module; messages travel only between same-origin windows.
 */

export type EmbeddingHostKind = 'local' | 'foundry' | 'desktop'

/** the frame asks Word to close it (its document is saved) */
export const PDF_CLOSE_MESSAGE = 'genoffice:pdf-close'
/** the frame hands its PDF to Word to convert (docx: and edit it there) */
export const PDF_CONVERT_MESSAGE = 'genoffice:pdf-convert'
/** the frame has painted its own UI: Word takes its loading layer down */
export const PDF_READY_MESSAGE = 'genoffice:pdf-ready'
/** Word tells the frame its theme changed */
export const PDF_THEME_MESSAGE = 'genoffice:pdf-theme'
/** Word asks the frame to save its PDF (Workshop's save trigger while a PDF is open) */
export const PDF_SAVE_MESSAGE = 'genoffice:pdf-save'

export type PdfConvertTarget = 'docx' | 'pptx' | 'xlsx'

export interface PdfConvertMessage {
  type: typeof PDF_CONVERT_MESSAGE
  format: PdfConvertTarget
  /** the PDF's file name */
  name: string
  bytes: Uint8Array
}

const KINDS: readonly string[] = ['local', 'foundry', 'desktop']

/** the kind of host Word runs on, when this page is Word's PDF frame; null on its own */
export function embeddingHostKind(): EmbeddingHostKind | null {
  if (typeof window === 'undefined' || window.parent === window) return null
  const kind = new URLSearchParams(window.location.search).get('host')
  return kind && KINDS.includes(kind) ? (kind as EmbeddingHostKind) : null
}

/** a message to the embedding Word page */
export function postToEmbedder(message: { type: string } & Record<string, unknown>): void {
  if (!embeddingHostKind()) return
  window.parent.postMessage(message, window.location.origin)
}
