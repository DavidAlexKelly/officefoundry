// eslint-disable-next-line @typescript-eslint/triple-slash-reference -- Word compiles this file without the editor's env.d.ts in its program
/// <reference path="./renderer/env.d.ts" />
/**
 * The PDF editor inside Word's page. Word imports this module when it first
 * opens a PDF and mounts the editor in an element of its own page
 * (Docs' browser/pdf-view.ts): one page, no frame, so it runs wherever Word
 * does, Foundry's widget runtime included.
 *
 * What the page around it must provide, Word arranges before mounting:
 *   - the host, whose initialDocument is the PDF to show (Word's host, with
 *     that one answer changed);
 *   - the embedding (shared/embed.ts): host kind, theme, and where the
 *     editor's messages to Word go;
 *   - the editor's styles (PDF_EDITOR_STYLES) in place of Word's, and page
 *     input to the editor rather than to Word.
 * The editor's own page (renderer/main.tsx) does the same for itself.
 */
// Node globals the back end expects, before any of it loads
import '@genoffice/host/buffer-global'
import '@genoffice/host/process-global'
import { createRoot } from 'react-dom/client'
import { BusyIndicator, installScreenTips } from '@genoffice/ui'
import App from './renderer/App'
import { LocaleProvider } from './renderer/i18n/locale'
import { openHostDocument, startPdfBackend } from './browser/backend'
import { PDF_READY_MESSAGE, postToEmbedder } from './shared/embed'
import tokens from '@genoffice/ui/tokens.css?url'
import progressBar from '@genoffice/ui/progress-bar.css?url'
import screentip from '@genoffice/ui/screentip.css?url'
import colorPicker from '@genoffice/ui/color-picker.css?url'
import dropdown from '@genoffice/ui/dropdown.css?url'
import ribbonCollapse from '@genoffice/ui/ribbon-collapse.css?url'
import markdown from '@genoffice/ui/markdown.css?url'
import editor from './renderer/styles.css?url'

/**
 * The editor's style sheets, as files (not injected): Word links them while
 * the editor is open and switches them off when it closes, so neither app's
 * styles reach the other. Same order as the editor's own page.
 */
export const PDF_EDITOR_STYLES: readonly string[] = [
  tokens,
  progressBar,
  screentip,
  colorPicker,
  dropdown,
  ribbonCollapse,
  markdown,
  editor,
]

let mountedBefore = false
let screenTipsInstalled = false

/**
 * Show the host's document in the editor, rendered into `container`.
 * Resolves once the editor is mounted; the returned function unmounts it.
 */
export async function mountPdfEditor(container: HTMLElement): Promise<() => void> {
  // the back end starts once and shows the host's document; later PDFs replace it
  if (mountedBefore) await openHostDocument()
  else await startPdfBackend()
  mountedBefore = true
  // tooltips for the editor's controls (Word's are off while the editor is open)
  if (!screenTipsInstalled) {
    installScreenTips()
    screenTipsInstalled = true
  }
  const lang = await window.pdfApi.getLanguage().catch(() => 'en' as const)
  const root = createRoot(container)
  root.render(
    <LocaleProvider initial={lang}>
      <App />
      <BusyIndicator />
    </LocaleProvider>,
  )
  // Word's loading layer comes down once the editor has painted
  requestAnimationFrame(() => postToEmbedder({ type: PDF_READY_MESSAGE }))
  return () => root.unmount()
}
