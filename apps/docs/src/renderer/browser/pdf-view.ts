import { getHost, setHost, type HostDocument, type OfficeHost } from '@genoffice/host'
import { createLoadingCard } from '@genoffice/ui'
import {
  PDF_CLOSE_MESSAGE,
  PDF_CONVERT_MESSAGE,
  beginEmbedding,
  endEmbedding,
  requestEmbeddedSave,
  setEmbeddedTheme,
  type EditorMessage,
} from '@genoffice/pdf/embed'
import { t } from '../i18n/locale'
import { setInputZone } from './input-zones'

/**
 * Word opens a PDF in the PDF editor (apps/pdf): the PDF stays a PDF, is
 * edited and saved as one, and is a Word document only when the user asks
 * (Edit in Word).
 *
 * The editor runs in Word's own page, not in a frame: a host such as
 * Foundry's widget runtime serves one page per widget and refuses any page
 * opened inside it. While a PDF is open the page is the editor's:
 *   - Word's elements are hidden and its style sheets switched off; the
 *     editor's (linked once, kept switched off while Word is on screen)
 *     switched on, so neither app's styles reach the other;
 *   - page input goes to the editor's listeners, not Word's (input-zones.ts);
 *   - the host is Word's, except that its initialDocument is this PDF, so a
 *     PDF saved in the editor goes where Word's documents go;
 *   - the editor talks to Word through @genoffice/pdf/embed.
 * Closing the editor gives everything back to Word.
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

type EditorModule = typeof import('@genoffice/pdf/embedded')

/** the editor's code, loaded the first time a PDF opens */
let editorModule: Promise<EditorModule> | null = null

/** the editor's style sheets, linked once and switched on only while it is open */
let editorSheets: Promise<HTMLLinkElement[]> | null = null

/** the open PDF's close; null while Word is on screen */
let current: { close(): void } | null = null

/** each open (and close) moves this on: an open still loading sees it was superseded */
let generation = 0

/** the attribute marking the editor's style sheets and elements */
const EDITOR_ATTR = 'data-pdf-editor'

/** save the PDF open over Word, if one is; false when none is open */
export function requestPdfSave(): boolean {
  if (!current) return false
  requestEmbeddedSave()
  return true
}

/** is a PDF open over Word now? */
export function pdfViewOpen(): boolean {
  return current !== null
}

/** close the PDF view (its document was saved by the editor, or the user closed it) */
export function closePdfView(): void {
  generation++
  const view = current
  current = null
  // with none open, an open still loading is cancelled: the page's input is Word's again
  if (view) view.close()
  else setInputZone('word')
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

/** link the editor's style sheets (switched off), once; resolves when they have loaded */
function linkEditorSheets(urls: readonly string[]): Promise<HTMLLinkElement[]> {
  editorSheets ??= Promise.all(
    urls.map(
      (href) =>
        new Promise<HTMLLinkElement>((resolve) => {
          const link = document.createElement('link')
          link.rel = 'stylesheet'
          link.href = href
          link.setAttribute(EDITOR_ATTR, '')
          // loaded now, applied only while the editor is open
          link.media = 'not all'
          const done = () => resolve(link)
          link.addEventListener('load', done, { once: true })
          link.addEventListener('error', done, { once: true })
          document.head.appendChild(link)
        }),
    ),
  )
  return editorSheets
}

/** how Word's elements are put out of sight while the editor is open */
const HIDE: ReadonlyArray<readonly [string, string]> = [
  // its contents are neither styled nor laid out again, so they keep their
  // sizes: nothing of Word's (zoom-to-fit, pagination, decorations) re-measures
  // a pane that is not on screen, and closing the PDF finds Word as it was
  ['content-visibility', 'hidden'],
  ['visibility', 'hidden'],
]

/**
 * Hand the page to the editor: Word's style sheets off and its elements
 * hidden, the editor's sheets on. Returns the way back.
 */
function handPageToEditor(sheets: readonly HTMLLinkElement[]): () => void {
  const switchedOff: Array<HTMLLinkElement | HTMLStyleElement> = []
  for (const el of document.querySelectorAll<HTMLLinkElement | HTMLStyleElement>(
    'link[rel~="stylesheet"], style',
  )) {
    if (el.hasAttribute(EDITOR_ATTR) || el.disabled) continue
    el.disabled = true
    switchedOff.push(el)
  }
  const hidden: Array<{ el: HTMLElement; prop: string; value: string; priority: string }> = []
  for (const el of Array.from(document.body.children)) {
    if (!(el instanceof HTMLElement) || el.hasAttribute(EDITOR_ATTR)) continue
    for (const [prop, value] of HIDE) {
      hidden.push({
        el,
        prop,
        value: el.style.getPropertyValue(prop),
        priority: el.style.getPropertyPriority(prop),
      })
      el.style.setProperty(prop, value, 'important')
    }
  }
  for (const sheet of sheets) sheet.media = 'all'
  return () => {
    for (const sheet of sheets) sheet.media = 'not all'
    for (const el of switchedOff) el.disabled = false
    for (const { el, prop, value, priority } of hidden) {
      if (value) el.style.setProperty(prop, value, priority)
      else el.style.removeProperty(prop)
    }
  }
}

/** Word's host, except that its document is this PDF */
function hostFor(doc: HostDocument, host: OfficeHost): OfficeHost {
  return {
    kind: host.kind,
    initialDocument: async () => doc,
    pickDocument: (options) => host.pickDocument(options),
    saveDocument: (request) => host.saveDocument(request),
    exportFile: (request) => host.exportFile(request),
    userName: () => host.userName(),
    prefs: host.prefs,
    drafts: host.drafts,
    ...(host.opened ? { opened: (opened) => host.opened?.(opened) } : {}),
  }
}

/** a bar over Word while the editor's code and styles load (Word's styles still apply) */
function showLoading(): HTMLDivElement {
  const overlay = document.createElement('div')
  overlay.className = 'pdf-view'
  const layer = document.createElement('div')
  layer.className = 'gx-loading-layer'
  layer.appendChild(createLoadingCard(t('appLoadingPdf')).element)
  overlay.appendChild(layer)
  document.body.appendChild(overlay)
  return overlay
}

export function openPdfView(doc: HostDocument, deps: PdfViewDeps): void {
  void showPdf(doc, deps)
}

async function showPdf(doc: HostDocument, deps: PdfViewDeps): Promise<void> {
  closePdfView()
  const mine = ++generation
  const loading = showLoading()
  // the editor's modules listen to the page as they load: from here, the page's input is its
  setInputZone('pdf')
  let editor: EditorModule
  let sheets: HTMLLinkElement[]
  try {
    editor = await (editorModule ??= import('@genoffice/pdf/embedded'))
    sheets = await linkEditorSheets(editor.PDF_EDITOR_STYLES)
  } catch (error) {
    editorModule = null
    loading.remove()
    if (mine === generation) setInputZone('word')
    console.error('[pdf-view] the PDF editor did not load', error)
    window.alert(t('appPdfEditorFailed', { name: doc.name }))
    return
  }
  loading.remove()
  if (mine !== generation) return

  const wordHost = deps.host()
  setHost(hostFor(doc, wordHost))
  const container = document.createElement('div')
  container.setAttribute(EDITOR_ATTR, '')
  // over the whole window, whatever space Word's hidden elements still take
  container.style.position = 'fixed'
  container.style.inset = '0'
  const giveBack = handPageToEditor(sheets)
  document.body.appendChild(container)

  let unmount: (() => void) | null = null
  const stopTheme = deps.watchTheme(setEmbeddedTheme)
  const stopTitle = holdTitle(doc.name)
  const close = () => {
    unmount?.()
    unmount = null
    container.remove()
    stopTheme()
    stopTitle()
    endEmbedding()
    if (getHost() !== wordHost) setHost(wordHost)
    setInputZone('word')
    giveBack()
    // the window may have changed size while the PDF was open
    window.dispatchEvent(new Event('resize'))
  }
  current = { close }

  // what the editor says to Word; closing waits for the editor's own event handler to finish
  const toWord = (message: EditorMessage) => {
    if (current?.close !== close) return
    if (message.type === PDF_CLOSE_MESSAGE) {
      setTimeout(() => {
        if (current?.close === close) closePdfView()
      }, 0)
    } else if (message.type === PDF_CONVERT_MESSAGE) {
      if (message.format === 'docx') {
        // the editor saved the PDF before sending it: Word takes over, showing
        // its own progress while the conversion runs
        setTimeout(() => {
          if (current?.close === close) closePdfView()
          void deps.openAsWord(message.name, message.bytes)
        }, 0)
      } else {
        void deps.exportConverted(message.name, message.bytes, message.format)
      }
    }
  }
  beginEmbedding({ kind: wordHost.kind, theme: deps.theme(), toWord })

  try {
    const stop = await editor.mountPdfEditor(container)
    if (current?.close === close) unmount = stop
    else stop()
  } catch (error) {
    console.error('[pdf-view] the PDF editor did not start', error)
    if (current?.close === close) closePdfView()
    window.alert(t('appPdfEditorFailed', { name: doc.name }))
  }
}
