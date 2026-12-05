/**
 * Starts the PowerPoint back end inside the page, in the order the desktop
 * app's main process and preload ran: bundled fonts into the in-memory file
 * system, the host bridge for saved files, the IPC handlers (src/main), the
 * few channels the desktop shell answered, then the preload's window.slidesApi.
 */
import { getHost } from '@genoffice/host'
import { exposeSendForTests } from '@genoffice/host/e2e'
import { reportCommandState } from './menu-state'
import {
  MEASUREMENT_UNIT_CHANNELS,
  MEASUREMENT_UNIT_PREF,
  measurementUnitState,
} from '@genoffice/ui/measurement'
import { putFile } from '@genoffice/host/memfs'
import carlitoRegular from '@genoffice/ui/fonts/Carlito-Regular.ttf?url'
import carlitoBold from '@genoffice/ui/fonts/Carlito-Bold.ttf?url'
import carlitoItalic from '@genoffice/ui/fonts/Carlito-Italic.ttf?url'
import carlitoBoldItalic from '@genoffice/ui/fonts/Carlito-BoldItalic.ttf?url'
import { queueSlidesOpen, registerSlidesIpc } from '../main/slides-main'
import type { AutoSaveDefault, UiTheme } from '../shared/ipc'
import { loadAuthorName } from './desktop-utils'
import { ipcMain, webContents } from './electron'
import { BUNDLED_FONT_DIR } from './font-paths'
import { adoptHostDocument, installFileBridge, setSaveErrorHandler } from './files'
import { installMenuKeys } from './menu-keys'
import { showMessageBox } from '@genoffice/ui/message-box'
import { registerShowChannels } from './show-windows'

const BUNDLED_FONTS: Record<string, string> = {
  'Carlito-Regular.ttf': carlitoRegular,
  'Carlito-Bold.ttf': carlitoBold,
  'Carlito-Italic.ttf': carlitoItalic,
  'Carlito-BoldItalic.ttf': carlitoBoldItalic,
}

/** the metric twin of Calibri, measured by the text layout like a system font */
async function loadBundledFonts(): Promise<void> {
  await Promise.all(
    Object.entries(BUNDLED_FONTS).map(async ([name, url]) => {
      try {
        const response = await fetch(url)
        if (response.ok)
          putFile(`${BUNDLED_FONT_DIR}/${name}`, new Uint8Array(await response.arrayBuffer()))
      } catch {
        /* text falls back to estimated widths */
      }
    }),
  )
}

export const PREF_THEME = 'ui.theme'
const PREF_AUTOSAVE = 'slides.autoSaveDefault'

export function getUiTheme(): UiTheme {
  return getHost().prefs.get<UiTheme>(PREF_THEME, 'system')
}
export function setUiTheme(theme: UiTheme): void {
  getHost().prefs.set(PREF_THEME, theme)
  webContents.fromId(1)?.send('app:theme-changed', theme)
}

/** what the desktop shell answered for every editor window */
function registerShellChannels(): void {
  const prefs = getHost().prefs
  ipcMain.handle('app:get-theme', () => getUiTheme())
  prefs.subscribe(PREF_THEME, (value) => webContents.fromId(1)?.send('app:theme-changed', value))
  ipcMain.handle('app:get-auto-save-default', (): AutoSaveDefault =>
    prefs.get<AutoSaveDefault>(PREF_AUTOSAVE, { on: false, updatedAt: 0 }),
  )
  // the unit Docs' Preferences pick applies across the suite, as the desktop shell's did
  ipcMain.handle(MEASUREMENT_UNIT_CHANNELS.get, () =>
    measurementUnitState(prefs.get(MEASUREMENT_UNIT_PREF, null)),
  )
  prefs.subscribe(MEASUREMENT_UNIT_PREF, (value) =>
    webContents.fromId(1)?.send(MEASUREMENT_UNIT_CHANNELS.changed, measurementUnitState(value)),
  )
  // the commands' checked and enabled state, for the page's menu bar
  ipcMain.on('slides:command-state', (_event: unknown, value: unknown) => reportCommandState(value))
}

// under the e2e suite: what the desktop main process sent the window
exposeSendForTests((channel, ...args) => webContents.fromId(1)?.send(channel, ...args))

let started: Promise<void> | null = null

/**
 * `audience`: the page is Presenter View's audience window. It opens no
 * document of its own (the presenter sends the deck), saves nothing and takes
 * no menu keys.
 */
export function startSlidesBackend(options: { audience?: boolean } = {}): Promise<void> {
  const audience = options.audience === true
  started ??= (async () => {
    setSaveErrorHandler((message) => {
      void showMessageBox({
        type: 'error',
        message: 'The presentation could not be saved.',
        detail: message,
      })
    })
    if (!audience) installFileBridge()
    await Promise.all([loadBundledFonts(), loadAuthorName()])
    registerShellChannels()
    // Presenter View's two windows: this page opens the audience window, or is it
    registerShowChannels(audience ? 'audience' : 'presenter')
    registerSlidesIpc()
    if (!audience) {
      const initial = await getHost()
        .initialDocument('slides')
        .catch(() => null)
      if (initial) queueSlidesOpen(await adoptHostDocument(initial))
    }
    await import('../preload/index')
    if (!audience) installMenuKeys()
  })()
  return started
}
