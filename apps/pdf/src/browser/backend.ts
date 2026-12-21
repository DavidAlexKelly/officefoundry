/**
 * Starts the PDF back end inside the page, in the order the desktop app's main
 * process and preload ran: the host bridge for saved files, the bundled fonts
 * text edits draw with, the IPC handlers (src/main), the few channels the
 * desktop shell answered, then the preload's window.pdfApi.
 */
import { readFile } from 'node:fs/promises'
import { basename } from 'node:path'
import { getHost } from '@genoffice/host'
import { putFile } from '@genoffice/host/memfs'
import { showMessageBox } from '@genoffice/ui/message-box'
import carlitoRegular from '@genoffice/ui/fonts/Carlito-Regular.ttf?url'
import carlitoBold from '@genoffice/ui/fonts/Carlito-Bold.ttf?url'
import carlitoItalic from '@genoffice/ui/fonts/Carlito-Italic.ttf?url'
import carlitoBoldItalic from '@genoffice/ui/fonts/Carlito-BoldItalic.ttf?url'
import {
  currentPdfPath,
  flushPdfSave,
  openPdfInPage,
  registerPdfIpc,
  setPdfFontsReady,
} from '../main/pdf-main'
import { PDF_CHANNELS, type UiTheme } from '../shared/ipc'
import {
  PDF_CONVERT_MESSAGE,
  type PdfConvertTarget,
  embeddedTheme as wordTheme,
  embeddingHostKind,
  onEmbedderTheme,
  postToEmbedder,
} from '../shared/embed'
import { loadAuthorName } from './desktop-utils'
import { ipcMain, webContents } from './electron'
import {
  adoptHostDocument,
  hostNameOf,
  installFileBridge,
  restoreUserData,
  setSaveErrorHandler,
} from './files'
import { publicAssetUrl } from '@genoffice/host/asset-base'

/**
 * Fonts a text edit draws with, at the paths the back end looks for them
 * (src/main/text-edit.ts EDIT_FONT_PATHS, and the system font index): Liberation
 * Sans from PDF.js' standard fonts (pdfjs/ next to the page) and Carlito.
 */
const LIBERATION_DIR = '/usr/share/fonts/truetype/liberation'
const CARLITO_DIR = '/usr/share/fonts/truetype/crosextra'
function bundledFonts(): Array<{ url: string; path: string }> {
  const pdfjsFont = (name: string) => publicAssetUrl(`pdfjs/standard_fonts/${name}`)
  return [
    ...['Regular', 'Bold', 'Italic', 'BoldItalic'].map((style) => ({
      url: pdfjsFont(`LiberationSans-${style}.ttf`),
      path: `${LIBERATION_DIR}/LiberationSans-${style}.ttf`,
    })),
    { url: carlitoRegular, path: `${CARLITO_DIR}/Carlito-Regular.ttf` },
    { url: carlitoBold, path: `${CARLITO_DIR}/Carlito-Bold.ttf` },
    { url: carlitoItalic, path: `${CARLITO_DIR}/Carlito-Italic.ttf` },
    { url: carlitoBoldItalic, path: `${CARLITO_DIR}/Carlito-BoldItalic.ttf` },
  ]
}

async function loadBundledFonts(): Promise<void> {
  await Promise.all(
    bundledFonts().map(async ({ url, path }) => {
      try {
        const response = await fetch(url)
        if (response.ok) putFile(path, new Uint8Array(await response.arrayBuffer()))
      } catch {
        /* that face is missing: text it would draw falls back or is refused */
      }
    }),
  )
}

export const PREF_THEME = 'ui.theme'

const isUiTheme = (value: unknown): value is UiTheme =>
  value === 'light' || value === 'dark' || value === 'system'

/** Word's theme, while the editor works inside Word */
function embeddedTheme(): UiTheme | null {
  const theme = wordTheme()
  return isUiTheme(theme) ? theme : null
}

/** what the desktop shell answered for every editor window */
function registerShellChannels(): void {
  const send = (channel: string, value: unknown) => webContents.fromId(1)?.send(channel, value)
  const embedded = embeddingHostKind() !== null
  let theme: UiTheme = embeddedTheme() ?? getHost().prefs.get<UiTheme>(PREF_THEME, 'system')
  ipcMain.handle(PDF_CHANNELS.getTheme, () => theme)
  if (embedded) {
    // Word's theme, each time Word opens the editor and while it is open
    onEmbedderTheme((next) => {
      if (!isUiTheme(next) || next === theme) return
      theme = next
      send(PDF_CHANNELS.themeChanged, theme)
    })
  } else {
    getHost().prefs.subscribe(PREF_THEME, (value) => {
      theme = (value as UiTheme) ?? 'system'
      send(PDF_CHANNELS.themeChanged, theme)
    })
  }
  // the toolbar's Close and the window's Ctrl+W have no shell to ask
  ipcMain.on('app:chrome-pressed', () => undefined)
}

const CONVERTIBLE: ReadonlySet<string> = new Set<PdfConvertTarget>(['docx', 'pptx', 'xlsx'])

/**
 * Convert ▸ Word / Excel / PowerPoint: Word converts (it has the converter and
 * opens a Word document itself); the file is the PDF as saved, so pending
 * edits are written first.
 */
function registerConvert(): void {
  ipcMain.handle(PDF_CHANNELS.convertOffice, async (event, format: unknown) => {
    if (typeof format !== 'string' || !CONVERTIBLE.has(format)) return
    const target = format as PdfConvertTarget
    if (!embeddingHostKind()) {
      await showMessageBox({
        type: 'info',
        message: 'Open this PDF from Word to convert it.',
        detail: 'Word converts PDFs to Word documents, presentations and workbooks.',
      })
      return
    }
    // the conversion needs the edits in the file, not saved: nothing asks where it goes
    if (!(await flushPdfSave(event.sender, true, true))) return
    const path = currentPdfPath()
    if (!path) return
    const bytes = new Uint8Array(await readFile(path))
    postToEmbedder({
      type: PDF_CONVERT_MESSAGE,
      format: target,
      name: hostNameOf(path) || basename(path),
      bytes,
    })
  })
}

let started: Promise<void> | null = null

export function startPdfBackend(): Promise<void> {
  started ??= (async () => {
    setSaveErrorHandler((message) => {
      void showMessageBox({
        type: 'error',
        message: 'The PDF could not be saved.',
        detail: message,
      })
    })
    installFileBridge()
    restoreUserData()
    // text edits wait for these (the save and edit handlers do), the page does not
    setPdfFontsReady(loadBundledFonts())
    await loadAuthorName()
    registerShellChannels()
    registerPdfIpc()
    registerConvert()
    await openHostDocument()
    await import('../preload/index')
  })()
  return started
}

/**
 * Show the host's document: at start, and each time Word opens another PDF
 * in the editor (the host's initialDocument is then that PDF).
 */
export async function openHostDocument(): Promise<void> {
  const initial = await getHost()
    .initialDocument('docs')
    .catch(() => null)
  openPdfInPage(initial ? adoptHostDocument(initial) : null)
}
