/**
 * First thing an editor page runs (each app's `widget-runtime.ts` calls
 * `startWidgetRuntime` from its first import). Outside Foundry's custom widget
 * runtime it only guards storage; inside it, it adapts the page to the runtime:
 *
 * - Browser storage: the runtime offers no localStorage, sessionStorage or
 *   IndexedDB (reading them can throw). Preferences then live in memory for
 *   the widget's lifetime; documents are saved to Foundry.
 * - Files next to the page: Foundry builds the widget's page itself, so
 *   `document.baseURI` is not the widget's folder. The folder is found from
 *   this module's own URL instead (every script of a widget build sits one
 *   folder below the widget's folder: ui/, logic/ or libs/), see asset-base.ts.
 * - A #root element for React, if the runtime's page has none.
 * - The Workshop bridge (widget.ts).
 *
 * The folder and #root also apply to a widget build's page that is not the
 * runtime's own: Word's PDF frame, whose document Word writes (it has no
 * address in the PDF widget's folder either), see Docs' pdf-view.ts.
 */
/// <reference types="vite/client" />
import { setAssetBase } from './asset-base'
import { connectWidget, isWidgetRuntime } from './widget'

class MemoryStorage implements Storage {
  private readonly map = new Map<string, string>()
  get length(): number {
    return this.map.size
  }
  clear(): void {
    this.map.clear()
  }
  getItem(key: string): string | null {
    return this.map.get(String(key)) ?? null
  }
  key(index: number): string | null {
    return [...this.map.keys()][index] ?? null
  }
  removeItem(key: string): void {
    this.map.delete(String(key))
  }
  setItem(key: string, value: string): void {
    this.map.set(String(key), String(value))
  }
}

function storageWorks(name: 'localStorage' | 'sessionStorage'): boolean {
  try {
    const storage = window[name]
    const probe = '__genoffice_probe__'
    storage.setItem(probe, '1')
    storage.removeItem(probe)
    return true
  } catch {
    return false
  }
}

/** replace a storage the page may not use with one in memory */
function guardStorage(): void {
  // IndexedDB has no simple stand-in: where reading it throws, it is absent
  // (recovery drafts then stay in memory, see stores.ts)
  try {
    void window.indexedDB
  } catch {
    try {
      Object.defineProperty(window, 'indexedDB', { configurable: true, value: undefined })
    } catch {
      /* stores.ts guards its own reads */
    }
  }
  for (const name of ['localStorage', 'sessionStorage'] as const) {
    if (storageWorks(name)) continue
    try {
      Object.defineProperty(window, name, {
        configurable: true,
        enumerable: true,
        value: new MemoryStorage(),
      })
    } catch (error) {
      console.warn(`[widget] ${name} is unavailable and could not be replaced`, error)
    }
  }
}

let started = false

export function startWidgetRuntime(app: 'docs' | 'sheets' | 'slides' | 'pdf'): void {
  if (started || typeof window === 'undefined') return
  started = true
  guardStorage()
  const runtime = isWidgetRuntime()
  const widgetBuild = import.meta.env?.VITE_GENOFFICE_WIDGET_BUILD === '1'
  if (!runtime && !widgetBuild) return
  // this module is bundled into a script one folder below the widget's folder.
  // The path is a variable: Vite would read `new URL('<literal>', import.meta.url)`
  // as an asset to bundle.
  const parent = '../'
  setAssetBase(new URL(parent, import.meta.url).href)
  if (!document.getElementById('root')) {
    const root = document.createElement('div')
    root.id = 'root'
    document.body.appendChild(root)
  }
  // the widget fills the space Workshop gives it
  document.documentElement.style.height = '100%'
  document.body.style.height = '100%'
  document.body.style.margin = '0'
  if (runtime) connectWidget(app)
}
