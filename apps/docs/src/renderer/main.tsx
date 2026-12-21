import './widget-runtime'
// Word and the PDF editor share the page: before anything listens to it
import './browser/input-zones'
// Buffer for the shared engines: first, before any of them evaluates
import '@genoffice/host/buffer-global'
import '@genoffice/host/page-host'
// The editor's modules import each other in cycles; the extension list has to
// be the first of them to load, or it reads extensions that are not defined
// yet. (The desktop build's AI modules happened to load it first.)
import './editor/extensions'
import { flushSync } from 'react-dom'
import { createRoot } from 'react-dom/client'
import { htmlDir, htmlLang } from '@genoffice/i18n'
import { App } from './App'
import { installKeyLayer } from './key-layer'
import { setAuthorName } from './author-name'
import { LocaleProvider, setModuleLang } from './i18n/locale'
import type { DocTheme, UiTheme } from '../shared/ipc'
import { installBrowserDesktop } from './browser/desktop-api'
import { MenuBar } from './menu-bar/MenuBar'
import '@genoffice/ui/tokens.css'
import '@genoffice/ui/progress-bar.css'
import '@genoffice/ui/screentip.css'
import '@genoffice/ui/color-picker.css'
import '@genoffice/ui/dropdown.css'
import '@genoffice/ui/ribbon-collapse.css'
import '@genoffice/ui/markdown.css'
import '@genoffice/ui/image-viewer.css'
import '@genoffice/ui/ai-assistant.css'
import './styles.css'
import './fonts/fonts.css'
import './menu-bar/menu-bar.css'
import { installScreenTips } from '@genoffice/ui'
import { connectAppWideMeasurementUnit } from './units'
import { setAltChunkHtmlConverter } from '@genoffice/docx-engine'

// the browser stands in for the desktop bridge before anything reads it
installBrowserDesktop()
installScreenTips()
installKeyLayer()
// a w:altChunk of HTML is shown through the bridge's converter
setAltChunkHtmlConverter((html) => window.desktop.convertAltChunkHtml(html))

function applyTheme(theme: UiTheme): void {
  if (theme === 'system') document.documentElement.removeAttribute('data-theme')
  else document.documentElement.setAttribute('data-theme', theme)
}

function applyDocumentTheme(theme: DocTheme): void {
  // data-doc-theme drives the canvas/paper (genoffice#1811); absent means 'follow' the UI theme
  if (theme === 'follow') document.documentElement.removeAttribute('data-doc-theme')
  else document.documentElement.setAttribute('data-doc-theme', theme)
}

async function bootstrap(): Promise<void> {
  // the suite ships English only
  const lang = 'en' as const
  const desktop = window.desktop
  const [theme, docTheme] = await Promise.all([
    desktop.getTheme().catch(() => 'system' as const),
    desktop.getDocumentTheme().catch(() => 'follow' as const),
  ])
  setModuleLang(lang)
  document.documentElement.lang = htmlLang(lang)
  document.documentElement.dir = htmlDir(lang)
  applyTheme(theme)
  applyDocumentTheme(docTheme)
  desktop.onThemeChanged(applyTheme)
  desktop.onDocumentThemeChanged(applyDocumentTheme)
  if (
    desktop.getMeasurementUnit &&
    desktop.setMeasurementUnit &&
    desktop.onMeasurementUnitChanged
  ) {
    connectAppWideMeasurementUnit({
      get: () => desktop.getMeasurementUnit!(),
      set: (unit) => desktop.setMeasurementUnit!(unit),
      onChanged: (handler) => desktop.onMeasurementUnitChanged!(handler),
    })
  }
  await desktop
    .getAuthorName()
    .then(setAuthorName)
    .catch(() => {})
  desktop.onAuthorNameChanged(setAuthorName)
  const root = createRoot(document.getElementById('root')!)
  flushSync(() =>
    root.render(
      <LocaleProvider initial={lang}>
        <MenuBar />
        <App />
      </LocaleProvider>,
    ),
  )
}

void bootstrap()
