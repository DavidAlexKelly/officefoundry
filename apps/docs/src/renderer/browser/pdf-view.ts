import type { HostDocument, OfficeHost } from '@genoffice/host'
import { fromPeer, peerTarget, serveFrameHost } from '@genoffice/host/frame'
import { createLoadingCard } from '@genoffice/ui'
import {
  EMBED_META_NAME,
  PDF_CLOSE_MESSAGE,
  PDF_CONVERT_MESSAGE,
  PDF_READY_MESSAGE,
  PDF_SAVE_MESSAGE,
  PDF_THEME_MESSAGE,
  type PdfConvertMessage,
} from '@genoffice/pdf/embed'
import { t } from '../i18n/locale'
import { assetBase } from '@genoffice/host/asset-base'

/**
 * Word opens a PDF in the PDF editor (apps/pdf, built into Docs' dist/pdf),
 * framed over the whole window: the PDF stays a PDF, is edited and saved as
 * one, and is a Word document only when the user asks (Edit in Word).
 *
 * The frame has no host of its own. Its file operations come back here
 * (serveFrameHost) and run on Word's host, so a PDF saves where Word's
 * documents do. Its own requests (close, convert) arrive as messages from it;
 * nothing from another window is listened to.
 *
 * In a Foundry widget build the frame is not a page of its own: Workshop
 * serves the widget's page and the files it loads, but refuses any other page
 * opened inside the widget. There Word writes the frame's document itself
 * (srcdoc), which loads the PDF editor's scripts from the PDF widget's folder
 * through the loader the widget build writes (VITE_GENOFFICE_PDF_LOADER,
 * see tools/build-foundry-widgets.mjs).
 */

export interface PdfViewDeps {
  host(): OfficeHost
  /** the UI theme now ('light' | 'dark' | 'system') */
  theme(): string
  /** follow theme changes; returns the unsubscribe */
  watchTheme(listener: (theme: string) => void): () => void
  /** Edit in Word: convert the PDF and open the .docx in Word */
  openAsWord(name: string, pdf: Uint8Array): Promise<void>
  /** Convert to PowerPoint / Excel: the file leaves as an export */
  exportConverted(name: string, pdf: Uint8Array, format: 'pptx' | 'xlsx'): Promise<void>
}

interface OpenView {
  overlay: HTMLDivElement
  stop(): void
  /** ask the framed editor to save its PDF */
  save(): void
}

/** how long after the frame loads its loading bar may stay without word from it */
const LOADING_FALLBACK_MS = 20_000

let current: OpenView | null = null

/** the frame's address: the editor next to Word's page, told the host kind and theme */
export function pdfFrameUrl(hostKind: string, theme: string, base = assetBase()): string {
  const url = new URL('pdf/index.html', base)
  url.searchParams.set('host', hostKind)
  url.searchParams.set('theme', theme)
  return url.href
}

function escapeAttribute(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/"/g, '&quot;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
}

/**
 * The frame's document, written by Word (widget builds): the editor's loader
 * script by its full address, and the host kind and theme in the embed meta
 * (the frame has no address of its own to carry them).
 */
export function pdfFrameDocument(
  loader: string,
  hostKind: string,
  theme: string,
  base = assetBase(),
): string {
  const params = new URLSearchParams({ host: hostKind, theme }).toString()
  const src = new URL(loader, base).href
  return (
    '<!doctype html><html><head><meta charset="utf-8">' +
    `<meta name="${EMBED_META_NAME}" content="${escapeAttribute(params)}">` +
    '</head><body><div id="root"></div>' +
    `<script type="module" src="${escapeAttribute(src)}"></script>` +
    '</body></html>'
  )
}

/** save the PDF open over Word, if one is; false when none is open */
export function requestPdfSave(): boolean {
  if (!current) return false
  current.save()
  return true
}

/** is a PDF open over Word now? */
export function pdfViewOpen(): boolean {
  return current !== null
}

/** close the PDF view (its document was saved by the editor, or the user closed it) */
export function closePdfView(): void {
  const view = current
  current = null
  if (!view) return
  view.stop()
  view.overlay.remove()
}

/**
 * The tab is titled after the PDF while it is open. Word keeps titling the tab
 * after its own document (an effect in App), so what it sets meanwhile is
 * kept aside and put back when the PDF closes.
 */
function holdTitle(name: string): () => void {
  let wordTitle = document.title
  document.title = name
  const observer = new MutationObserver(() => {
    if (document.title === name) return
    wordTitle = document.title
    document.title = name
  })
  observer.observe(document.head, { subtree: true, childList: true, characterData: true })
  return () => {
    observer.disconnect()
    document.title = wordTitle
  }
}

export function openPdfView(doc: HostDocument, deps: PdfViewDeps): void {
  closePdfView()
  const host = deps.host()
  const overlay = document.createElement('div')
  overlay.className = 'pdf-view'
  const frame = document.createElement('iframe')
  frame.className = 'pdf-view-frame'
  frame.title = doc.name
  const loader = import.meta.env.VITE_GENOFFICE_PDF_LOADER
  if (loader) frame.srcdoc = pdfFrameDocument(loader, host.kind, deps.theme())
  else frame.src = pdfFrameUrl(host.kind, deps.theme())
  overlay.appendChild(frame)
  // the frame paints nothing until its bundle has loaded; a bar covers it
  // until then, and the editor's own opening bar takes over from there
  const loading = document.createElement('div')
  loading.className = 'gx-loading-layer'
  loading.appendChild(createLoadingCard(t('appLoadingPdf')).element)
  overlay.appendChild(loading)
  // down when the editor says it has painted; a frame that never says so
  // (it failed to start) is not hidden behind the bar for good
  let fallback: ReturnType<typeof setTimeout> | undefined
  const hideLoading = () => {
    clearTimeout(fallback)
    loading.remove()
  }
  frame.addEventListener(
    'load',
    () => {
      fallback = setTimeout(hideLoading, LOADING_FALLBACK_MS)
    },
    { once: true },
  )

  const frameWindow = () => frame.contentWindow
  // the frame's host: Word's, except that its document is this PDF
  const stopServing = serveFrameHost(frameWindow, () => ({
    kind: host.kind,
    initialDocument: async () => doc,
    pickDocument: (options) => host.pickDocument(options),
    saveDocument: (request) => host.saveDocument(request),
    exportFile: (request) => host.exportFile(request),
    userName: () => host.userName(),
    prefs: host.prefs,
    drafts: host.drafts,
  }))

  const onMessage = (event: MessageEvent) => {
    if (event.source !== frameWindow() || !fromPeer(event)) return
    const data = event.data as { type?: unknown } | null
    if (data?.type === PDF_READY_MESSAGE) {
      hideLoading()
      return
    }
    if (data?.type === PDF_CLOSE_MESSAGE) {
      if (current?.overlay === overlay) closePdfView()
      return
    }
    if (data?.type === PDF_CONVERT_MESSAGE) {
      const message = data as PdfConvertMessage
      if (!(message.bytes instanceof Uint8Array) || typeof message.name !== 'string') return
      if (message.format === 'docx') {
        // the editor saved the PDF before sending it: Word takes over, showing
        // its own progress while the conversion runs
        if (current?.overlay === overlay) closePdfView()
        void deps.openAsWord(message.name, message.bytes)
      } else if (message.format === 'pptx' || message.format === 'xlsx') {
        void deps.exportConverted(message.name, message.bytes, message.format)
      }
    }
  }
  window.addEventListener('message', onMessage)
  const stopTheme = deps.watchTheme((theme) =>
    frameWindow()?.postMessage({ type: PDF_THEME_MESSAGE, theme }, peerTarget()),
  )
  const stopTitle = holdTitle(doc.name)

  document.body.appendChild(overlay)
  current = {
    overlay,
    save: () => frameWindow()?.postMessage({ type: PDF_SAVE_MESSAGE }, peerTarget()),
    stop: () => {
      stopServing()
      clearTimeout(fallback)
      stopTheme()
      window.removeEventListener('message', onMessage)
      stopTitle()
    },
  }
  frame.focus()
}
