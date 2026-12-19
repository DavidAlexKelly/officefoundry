/**
 * The PDF editor running inside Word's page, and what the two say to each
 * other. Word opens a PDF by mounting the editor in its own page
 * (src/embedded.tsx; Word's side is Docs' browser/pdf-view.ts): there is no
 * frame, so no second page for a host such as Foundry's widget runtime to
 * refuse. Both sides import this module, and talk through it directly.
 *
 * Outside Word (the editor's own page) nothing here is set: the editor runs
 * on its own.
 */

export type EmbeddingHostKind = 'local' | 'foundry' | 'desktop'

/** the editor asks Word to close it (its document is saved) */
export const PDF_CLOSE_MESSAGE = 'genoffice:pdf-close'
/** the editor hands its PDF to Word to convert (docx: and edit it there) */
export const PDF_CONVERT_MESSAGE = 'genoffice:pdf-convert'
/** the editor has painted its own UI: Word takes its loading layer down */
export const PDF_READY_MESSAGE = 'genoffice:pdf-ready'

export type PdfConvertTarget = 'docx' | 'pptx' | 'xlsx'

export interface PdfConvertMessage {
  type: typeof PDF_CONVERT_MESSAGE
  format: PdfConvertTarget
  /** the PDF's file name */
  name: string
  bytes: Uint8Array
}

export type EditorMessage =
  { type: typeof PDF_CLOSE_MESSAGE } | { type: typeof PDF_READY_MESSAGE } | PdfConvertMessage

export interface Embedding {
  /** the kind of host Word runs on */
  kind: EmbeddingHostKind
  /** Word's UI theme when the editor opens ('light' | 'dark' | 'system') */
  theme: string
  /** what the editor says to Word */
  toWord(message: EditorMessage): void
}

let embedding: Embedding | null = null
const saveListeners = new Set<() => void>()
const themeListeners = new Set<(theme: string) => void>()

// ── Word's side ──────────────────────────────────────────────────────────

/** Word opens a PDF in the editor: from here on, the editor works for Word */
export function beginEmbedding(next: Embedding): void {
  embedding = next
  for (const listener of themeListeners) listener(next.theme)
}

/** Word closed the editor */
export function endEmbedding(): void {
  embedding = null
}

/** Word asks the editor to save its PDF (Workshop's save trigger while a PDF is open) */
export function requestEmbeddedSave(): void {
  if (!embedding) return
  for (const listener of saveListeners) listener()
}

/** Word's theme changed */
export function setEmbeddedTheme(theme: string): void {
  if (!embedding) return
  embedding.theme = theme
  for (const listener of themeListeners) listener(theme)
}

// ── the editor's side ────────────────────────────────────────────────────

/** the kind of host Word runs on, while the editor works inside Word; null on its own */
export function embeddingHostKind(): EmbeddingHostKind | null {
  return embedding?.kind ?? null
}

/** Word's theme, while the editor works inside Word */
export function embeddedTheme(): string | null {
  return embedding?.theme ?? null
}

/** a message to Word (nothing on the editor's own page) */
export function postToEmbedder(message: EditorMessage): void {
  embedding?.toWord(message)
}

/** run `listener` when Word asks for a save; returns the unsubscribe */
export function onEmbedderSave(listener: () => void): () => void {
  saveListeners.add(listener)
  return () => saveListeners.delete(listener)
}

/** run `listener` when Word's theme changes; returns the unsubscribe */
export function onEmbedderTheme(listener: (theme: string) => void): () => void {
  themeListeners.add(listener)
  return () => themeListeners.delete(listener)
}
