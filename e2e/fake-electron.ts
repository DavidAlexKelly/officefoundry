/**
 * What the suite's `app` is: a stand-in for Playwright's ElectronApplication
 * over a browser context showing the editor pages.
 *
 * `app.evaluate(fn, arg)` calls `fn` in this process with an object shaped
 * like the `electron` module. The parts the specs use map onto the page:
 *
 * - `Menu.getApplicationMenu()`: the page's menu bar (the editors expose its
 *   model to the suite, packages/host/src/e2e.ts); `item.click()` runs it.
 * - `webContents.send(channel, …)`: what the desktop main process sent the
 *   window, delivered through the same seam; `executeJavaScript` evaluates.
 * - `BrowserWindow`: one per page; bounds are the viewport.
 * - `clipboard`: the browser's clipboard.
 * - `dialog`: assignable like Electron's. `showOpenDialog` answers the page's
 *   file picker, `showSaveDialog` says where a Save As or a download goes,
 *   `showMessageBox` answers the page's confirm() and alert() prompts.
 * - `app.getPath` / `setPath`, `nativeTheme.themeSource`, `screen`, `shell`.
 *
 * Reads the function makes (the menu, the clipboard) are fetched from the
 * page before it runs, because Electron answers them synchronously; what it
 * does (a click, a send, a clipboard write) runs in the page after it
 * returns, in order.
 */
import type { BrowserContext, Dialog, Download, Page } from '@playwright/test'
import { EventEmitter } from 'node:events'
import { existsSync, readFileSync } from 'node:fs'
import { mkdir } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { crc32, deflateSync } from 'node:zlib'
import { basename, dirname, join } from 'node:path'

export type FakeElectronApplication = import('@playwright/test').ElectronApplication

interface MenuNode {
  label: string
  enabled: boolean
  checked?: boolean
  accelerator?: string
  type: 'normal' | 'separator' | 'submenu' | 'checkbox'
  submenu?: MenuNode[]
}

interface ClipboardState {
  text: string
  html: string
  png: string | null
}

type Op =
  | { kind: 'menu'; page: Page; path: number[] }
  | { kind: 'send'; page: Page; channel: string; args: unknown[] }
  | { kind: 'clipboard'; page: Page; text?: string; html?: string; png?: string | null }
  | { kind: 'viewport'; page: Page; width: number; height: number }
  | { kind: 'theme'; page: Page; source: 'light' | 'dark' | 'system' }
  | { kind: 'close'; page: Page }
  | { kind: 'goto'; page: Page; url: string }

type DialogFn = (...args: unknown[]) => unknown

interface Options {
  userDataDir: string
  origin: string
  settings: Record<string, unknown>
}

let pkSeq = 0

export class FakeApp {
  readonly ctx: BrowserContext
  readonly settings: Record<string, unknown>
  /** Foundry objects of this launch: primary key → file */
  readonly documents = new Map<string, { path: string; name: string }>()
  /** files the page picked, by name: a Save As of the same name goes back where it came from */
  private readonly picked = new Map<string, string>()
  /** downloads being stored, by the name the page gave them */
  private readonly downloads = new Map<string, Promise<void>>()
  /** the page load the desktop home screen's API started, until it is done */
  navigation: Promise<void> | null = null
  /** the UI theme the home screen's API last set */
  private theme = 'system'
  readonly saves: string[] = []
  readonly externalOpens: string[] = []
  private readonly paths: Record<string, string>
  private readonly origin: string
  private readonly emitter = new EventEmitter()
  /** what the page printed (Slides' print documents), in order */
  readonly printedHtml: string[] = []
  private closed = false
  private readonly proc: FakeProcess
  /** Electron's `dialog`: the specs replace its functions */
  readonly dialog: Record<string, DialogFn>
  /** Electron's `shell`: the specs replace its functions; the page's external links come here */
  readonly shell: Record<string, DialogFn> = {
    openExternal: async (url: unknown) => void this.externalOpens.push(String(url)),
    openPath: async () => '',
    showItemInFolder: () => undefined,
  }
  private readonly defaults: Record<string, DialogFn>

  constructor(context: BrowserContext, options: Options) {
    this.ctx = context
    this.settings = options.settings
    this.origin = options.origin
    const scratch = join(options.userDataDir, 'files')
    this.paths = {
      userData: options.userDataDir,
      temp: tmpdir(),
      home: scratch,
      documents: String(options.settings.defaultSaveDir ?? scratch),
      downloads: scratch,
      desktop: scratch,
    }
    this.proc = new FakeProcess(() => this.close())
    // eslint-disable-next-line @typescript-eslint/no-this-alias -- the dialog functions are plain object members a spec can replace
    const app = this
    this.dialog = {
      async showSaveDialog(...args: unknown[]) {
        const options = args.find(
          (a) => a && typeof a === 'object' && 'defaultPath' in (a as object),
        ) as { defaultPath?: string } | undefined
        return {
          canceled: false,
          filePath: options?.defaultPath ?? join(app.paths.documents, 'Untitled'),
        }
      },
      async showOpenDialog() {
        return { canceled: true, filePaths: [] }
      },
      async showMessageBox() {
        return { response: 0, checkboxChecked: false }
      },
      showMessageBoxSync() {
        return 0
      },
      showErrorBox() {},
    }
    this.defaults = { ...this.dialog }
    context.on('page', (page) => this.watch(page))
  }

  // ── documents ────────────────────────────────────────────────────────────

  /** a file on disk as a Foundry object; returns its primary key */
  adoptDocument(path: string): string {
    for (const [pk, doc] of this.documents) if (doc.path === path) return pk
    const pk = `e2e-${++pkSeq}`
    this.documents.set(pk, { path, name: basename(path) })
    this.picked.set(basename(path), path)
    return pk
  }

  recordSave(path: string): void {
    this.saves.push(path)
  }

  /** where a Save As (a create action) or a download of `name` goes; null when canceled */
  async saveAsTarget(name: string): Promise<string | null> {
    const fallback = this.picked.get(name) ?? join(this.defaultDir(), name)
    const answer = (await this.dialog.showSaveDialog(undefined, {
      defaultPath: fallback,
      title: 'Save As',
    })) as { canceled?: boolean; filePath?: string } | undefined
    if (!answer || answer.canceled || !answer.filePath) return null
    await mkdir(dirname(answer.filePath), { recursive: true })
    return answer.filePath
  }

  private defaultDir(): string {
    const last = [...this.documents.values()].pop()
    return this.settings.defaultSaveDir
      ? this.paths.documents
      : last
        ? dirname(last.path)
        : this.paths.documents
  }

  /** whether the spec replaced one of `dialog`'s functions */
  private stubbed(name: string): boolean {
    return this.dialog[name] !== this.defaults[name]
  }

  /**
   * The page's file pickers (window.showOpenFilePicker, <input type=file>)
   * answered by dialog.showOpenDialog, and its message boxes by
   * dialog.showMessageBox when a spec replaced it (otherwise the page draws
   * the box and the spec clicks it).
   */
  async installPickers(): Promise<void> {
    // the desktop home screen's window.aiOffice: a new document or an opened
    // file takes over the launch's page, as the desktop opened it in a tab
    await this.ctx.exposeBinding('__e2eShell', (source, op: string, arg?: string) => {
      if (op === 'setTheme') return this.setTheme(String(arg))
      if (op === 'getTheme') return this.theme
      const app = { newDoc: 'docs', newSheet: 'sheets', newSlide: 'slides' }[op]
      let url: string | null = null
      if (app) url = `${this.origin}/${app}/index.html`
      else if (op === 'openPath' && arg && existsSync(arg)) {
        const pk = encodeURIComponent(this.adoptDocument(arg))
        url = `${this.origin}/${appForPath(arg)}/index.html?document=${pk}`
      }
      if (!url) return false
      const page = source.page
      // after the call returns, so the spec's evaluate is not torn down with the page
      this.navigation = new Promise<void>((resolve) => setTimeout(resolve, 0))
        .then(() => page.goto(url))
        .then(
          () => undefined,
          () => undefined,
        )
      return true
    })
    await this.ctx.addInitScript(() => {
      const w = window as unknown as {
        aiOffice?: Record<string, unknown>
        __e2eShell: (op: string, arg?: string) => Promise<boolean>
      }
      w.aiOffice ??= {
        newDoc: () => w.__e2eShell('newDoc').then(() => undefined),
        newSheet: () => w.__e2eShell('newSheet').then(() => undefined),
        newSlide: () => w.__e2eShell('newSlide').then(() => undefined),
        openPath: (path: string) => w.__e2eShell('openPath', path),
        setTheme: (theme: string) => w.__e2eShell('setTheme', theme).then(() => undefined),
        getTheme: () => w.__e2eShell('getTheme'),
      }
    })
    // a link the page opens in a new tab is what the desktop handed shell.openExternal
    await this.ctx.exposeBinding('__e2eOpenExternal', async (_source, url: string) => {
      await this.shell.openExternal(url)
    })
    await this.ctx.addInitScript(() => {
      const w = window as unknown as {
        __e2eOpenExternal: (url: string) => Promise<void>
      }
      const native = window.open.bind(window)
      window.open = ((url?: string | URL, target?: string, features?: string) => {
        const href = url instanceof URL ? url.href : String(url ?? '')
        // the app's own tabs and popups (a compare result, the slide show's
        // audience window) open for real; links to other sites go to the shell
        const own = new URL(href, location.href).origin === location.origin
        if (!own && /^(https?|mailto):/i.test(href) && !/\bpopup\b/.test(features ?? '')) {
          void w.__e2eOpenExternal(href)
          return null
        }
        return native(url, target, features)
      }) as typeof window.open
    })
    // the print dialog's Save as PDF: the page printed with its print styles
    await this.ctx.exposeBinding('__e2ePrintPdf', async (source, name: string) => {
      const target = await this.saveAsTarget(name)
      if (!target) return null
      await source.page.pdf({ path: target, preferCSSPageSize: true, printBackground: true })
      this.recordSave(target)
      return target
    })
    await this.ctx.addInitScript(() => {
      const w = window as unknown as {
        GENOFFICE_E2E?: Record<string, unknown>
        __e2ePrintPdf: (name: string) => Promise<string | null>
      }
      w.GENOFFICE_E2E ??= {}
      w.GENOFFICE_E2E.printPdf = (name: string) => w.__e2ePrintPdf(name)
    })
    // a document the page prints (Slides): as the desktop's hidden print window,
    // announced with browser-window-created so a spec can take its print()
    await this.ctx.exposeBinding('__e2ePrintHtml', async (_source, html: string) => {
      this.printedHtml.push(html)
      const win = {
        webContents: {
          executeJavaScript: async (code: string) =>
            /document\.documentElement\.outerHTML/.test(code) ? html : undefined,
          print: (_options?: unknown, done?: (ok: boolean, why: string) => void) =>
            done?.(true, ''),
        },
      }
      this.emitter.emit('browser-window-created', {}, win)
      await new Promise<void>((resolve) => win.webContents.print({}, () => resolve()))
    })
    await this.ctx.addInitScript(() => {
      const w = window as unknown as {
        GENOFFICE_E2E?: Record<string, unknown>
        __e2ePrintHtml: (html: string) => Promise<void>
      }
      w.GENOFFICE_E2E ??= {}
      w.GENOFFICE_E2E.printHtml = (html: string) => w.__e2ePrintHtml(html)
    })
    // an export resolves in the page once its download is stored
    await this.ctx.exposeBinding('__e2eDownloaded', async (_source, name: string) => {
      const deadline = Date.now() + 15_000
      while (!this.downloads.has(name) && Date.now() < deadline)
        await new Promise((resolve) => setTimeout(resolve, 50))
      const job = this.downloads.get(name)
      this.downloads.delete(name)
      await job?.catch(() => undefined)
    })
    await this.ctx.addInitScript(() => {
      const w = window as unknown as {
        GENOFFICE_E2E?: Record<string, unknown>
        __e2eDownloaded: (name: string) => Promise<unknown>
      }
      w.GENOFFICE_E2E ??= {}
      w.GENOFFICE_E2E.downloaded = (name: string) => w.__e2eDownloaded(name)
    })
    await this.ctx.exposeBinding(
      '__e2eMessageBox',
      async (_source, options: Record<string, unknown>) => {
        if (!this.stubbed('showMessageBox')) return null
        const answer = (await this.dialog.showMessageBox(undefined, options)) as
          { response?: number; checkboxChecked?: boolean } | undefined
        return { response: answer?.response ?? 0, checkboxChecked: !!answer?.checkboxChecked }
      },
    )
    await this.ctx.addInitScript(() => {
      const w = window as unknown as {
        GENOFFICE_E2E?: Record<string, unknown>
        __e2eMessageBox: (options: unknown) => Promise<unknown>
      }
      w.GENOFFICE_E2E ??= {}
      w.GENOFFICE_E2E.messageBox = (options: unknown) => w.__e2eMessageBox(options)
    })
    // a name the page asks for (Save Current Theme) where the desktop showed a
    // save dialog: a spec's showSaveDialog answers it; otherwise the page's own box shows
    await this.ctx.exposeBinding(
      '__e2ePromptName',
      async (_source, options: { defaultValue: string; extension?: string }) => {
        if (!this.stubbed('showSaveDialog')) return undefined
        const file = options.extension
          ? `${options.defaultValue}.${options.extension}`
          : options.defaultValue
        const answer = (await this.dialog.showSaveDialog(undefined, { defaultPath: file })) as
          { canceled?: boolean; filePath?: string } | undefined
        if (!answer || answer.canceled || !answer.filePath) return null
        return basename(answer.filePath).replace(/\.[^.]*$/, '')
      },
    )
    await this.ctx.addInitScript(() => {
      const w = window as unknown as {
        GENOFFICE_E2E?: Record<string, unknown>
        __e2ePromptName: (options: unknown) => Promise<unknown>
      }
      w.GENOFFICE_E2E ??= {}
      w.GENOFFICE_E2E.promptName = (options: unknown) => w.__e2ePromptName(options)
    })
    await this.ctx.exposeBinding('__e2ePickFile', async (_source, accept: string[]) => {
      const answer = (await this.dialog.showOpenDialog(undefined, {
        properties: ['openFile'],
        filters: [{ name: 'Documents', extensions: accept.map((ext) => ext.replace(/^\./, '')) }],
      })) as { canceled?: boolean; filePaths?: string[] } | undefined
      const path = answer && !answer.canceled ? answer.filePaths?.[0] : undefined
      if (!path || !existsSync(path)) return null
      this.picked.set(basename(path), path)
      return { name: basename(path), base64: readFileSync(path).toString('base64') }
    })
    await this.ctx.addInitScript(() => {
      type Picked = { name: string; base64: string } | null
      const pick = (window as unknown as { __e2ePickFile: (accept: string[]) => Promise<Picked> })
        .__e2ePickFile
      ;(window as unknown as { showOpenFilePicker: unknown }).showOpenFilePicker =
        async (options?: { types?: Array<{ accept: Record<string, string[]> }> }) => {
          const accept = (options?.types ?? []).flatMap((type) => Object.values(type.accept).flat())
          const picked = await pick(accept)
          if (!picked) throw new DOMException('The user aborted a request.', 'AbortError')
          const bytes = Uint8Array.from(atob(picked.base64), (c) => c.charCodeAt(0))
          return [
            {
              kind: 'file',
              name: picked.name,
              getFile: async () => new File([bytes], picked.name),
            },
          ]
        }
    })
  }

  // ── pages ────────────────────────────────────────────────────────────────

  watch(page: Page): void {
    const marked = page as Page & { __e2eWatched?: boolean }
    if (marked.__e2eWatched) return
    marked.__e2eWatched = true
    page.on('dialog', (dialog) => {
      // a spec that listens for the dialog itself answers it
      if ((page as unknown as EventEmitter).listenerCount('dialog') > 1) return
      void this.answerDialog(dialog)
    })
    page.on('download', (download) => void this.saveDownload(download))
    page.on('filechooser', async (chooser) => {
      if (!this.stubbed('showOpenDialog')) return
      const answer = (await this.dialog.showOpenDialog(undefined, {
        properties: chooser.isMultiple() ? ['openFile', 'multiSelections'] : ['openFile'],
      })) as { canceled?: boolean; filePaths?: string[] } | undefined
      await chooser
        .setFiles(answer && !answer.canceled ? (answer.filePaths ?? []) : [])
        .catch(() => {})
    })
    this.emitter.emit('window', page)
  }

  private async answerDialog(dialog: Dialog): Promise<void> {
    try {
      if (dialog.type() === 'beforeunload') return await dialog.accept()
      if (!this.stubbed('showMessageBox')) return await dialog.accept()
      const buttons = dialog.type() === 'confirm' ? ['OK', 'Cancel'] : ['OK']
      const answer = (await this.dialog.showMessageBox(undefined, {
        type: dialog.type() === 'alert' ? 'info' : 'question',
        message: dialog.message(),
        buttons,
      })) as { response?: number } | undefined
      if (dialog.type() === 'prompt') return await dialog.accept(dialog.defaultValue())
      if ((answer?.response ?? 0) === 0) await dialog.accept()
      else await dialog.dismiss()
    } catch {
      /* the page went away */
    }
  }

  /**
   * The desktop home screen's theme switch: the editors' `ui.theme` preference
   * (the Foundry host's store), told to every open page as another tab's change.
   */
  private async setTheme(theme: string): Promise<boolean> {
    this.theme = theme
    const key = 'office-foundry:ui.theme'
    const value = JSON.stringify(theme)
    await Promise.all(
      this.pages().map((page) =>
        page
          .evaluate(
            ({ key, value }) => {
              localStorage.setItem(key, value)
              window.dispatchEvent(new StorageEvent('storage', { key, newValue: value }))
            },
            { key, value },
          )
          .catch(() => undefined),
      ),
    )
    return true
  }

  private saveDownload(download: Download): Promise<void> {
    const job = this.storeDownload(download)
    this.downloads.set(download.suggestedFilename(), job)
    return job.catch(() => undefined)
  }

  private async storeDownload(download: Download): Promise<void> {
    const target = await this.saveAsTarget(download.suggestedFilename())
    if (!target) return void (await download.cancel())
    await download.saveAs(target)
    this.recordSave(target)
  }

  pages(): Page[] {
    return this.ctx.pages().filter((page) => !page.isClosed())
  }

  /** the window the application menu acts on: the newest page still open */
  activePage(): Page | undefined {
    return this.pages().at(-1)
  }

  /** desktop addresses (`genoffice://docs/…`, `://docs/`) as the page addresses */
  pageMatching(urlPart: string): Page | undefined {
    const app = urlPart.match(/(?:^|\/\/|\/)(docs|sheets|slides)(?:\/|$)/)?.[1]
    const pages = this.pages()
    if (app) return pages.findLast((page) => page.url().includes(`/${app}/`))
    if (/shell|home/.test(urlPart)) return pages[0]
    return pages.findLast((page) => page.url().includes(urlPart))
  }

  private desktopUrl(page: Page): string {
    const url = page.url()
    return url.startsWith(this.origin) ? `genoffice:/${url.slice(this.origin.length)}` : url
  }

  // ── the ElectronApplication surface ──────────────────────────────────────

  async evaluate<R, A>(fn: (electron: never, arg: A) => R | Promise<R>, arg?: A): Promise<R> {
    if (typeof fn !== 'function') throw new Error('app.evaluate takes a function in the page build')
    const source = String(fn)
    const page = this.activePage()
    const menu = /\bMenu\b/.test(source) && page ? await readMenu(page) : null
    const clip = /\bclipboard\b/.test(source) && page ? await readClipboard(page) : null
    const ops: Op[] = []
    const electron = this.electron(ops, menu, clip)
    const result = await fn(electron as never, arg as A)
    for (const op of ops) await this.run(op)
    return result
  }

  firstWindow(): Promise<Page> {
    const page = this.pages()[0]
    return page ? Promise.resolve(page) : this.ctx.waitForEvent('page')
  }

  windows(): Page[] {
    return this.pages()
  }

  context(): BrowserContext {
    return this.ctx
  }

  async waitForEvent(event: string, options?: { timeout?: number } | number): Promise<Page> {
    if (event !== 'window' && event !== 'close')
      throw new Error(`waitForEvent(${event}) is not emulated`)
    const timeout = typeof options === 'number' ? options : options?.timeout
    if (event === 'close') return new Promise((resolve) => this.proc.once('exit', resolve))
    return this.ctx.waitForEvent('page', { timeout })
  }

  process(): FakeProcess {
    return this.proc
  }

  async close(): Promise<void> {
    if (this.closed) return
    this.closed = true
    await this.ctx.close().catch(() => {})
    this.proc.exited()
  }

  // ── the electron module ──────────────────────────────────────────────────

  private electron(ops: Op[], menu: MenuNode[] | null, clip: ClipboardState | null) {
    // eslint-disable-next-line @typescript-eslint/no-this-alias -- the fake module's functions are plain object members
    const fake = this
    const target = () => {
      const page = fake.activePage()
      if (!page) throw new Error('no window is open')
      return page
    }
    const contents = (page: Page, id: number) => ({
      id,
      getURL: () => fake.desktopUrl(page),
      getTitle: () => '',
      send: (channel: string, ...args: unknown[]) =>
        ops.push({ kind: 'send', page, channel, args }),
      executeJavaScript: (code: string) => page.evaluate(code),
      isFocused: () => page === fake.activePage(),
      isLoading: () => false,
      isDestroyed: () => page.isClosed(),
      focus: () => undefined,
      loadURL: async (url: string) => void ops.push({ kind: 'goto', page, url }),
    })
    const allContents = () => fake.pages().map((page, i) => contents(page, i + 1))
    const window = (page: Page, id: number) => {
      const size = () => page.viewportSize() ?? { width: 0, height: 0 }
      const setSize = (width: number, height: number) =>
        ops.push({ kind: 'viewport', page, width: Math.round(width), height: Math.round(height) })
      return {
        id,
        webContents: contents(page, id),
        getBounds: () => ({ x: 0, y: 0, ...size() }),
        getContentBounds: () => ({ x: 0, y: 0, ...size() }),
        getSize: () => [size().width, size().height],
        getContentSize: () => [size().width, size().height],
        setBounds: (b: { width?: number; height?: number }) =>
          setSize(b.width ?? size().width, b.height ?? size().height),
        setContentBounds: (b: { width?: number; height?: number }) =>
          setSize(b.width ?? size().width, b.height ?? size().height),
        setSize,
        setContentSize: setSize,
        isVisible: () => !page.isClosed(),
        isMinimized: () => false,
        isMaximized: () => false,
        isFullScreen: () => false,
        isFocused: () => page === fake.activePage(),
        isDestroyed: () => page.isClosed(),
        getTitle: () => '',
        focus: () => undefined,
        show: () => undefined,
        restore: () => undefined,
        minimize: () => undefined,
        maximize: () => undefined,
        close: () => ops.push({ kind: 'close', page }),
        destroy: () => ops.push({ kind: 'close', page }),
      }
    }
    const allWindows = () => fake.pages().map((page, i) => window(page, i + 1))
    const menuItems = (nodes: MenuNode[], path: number[]): unknown[] =>
      nodes.map((node, i) => ({
        ...node,
        role: undefined,
        visible: true,
        id: undefined,
        accelerator: node.accelerator,
        submenu: node.submenu ? { items: menuItems(node.submenu, [...path, i]) } : null,
        click: () => ops.push({ kind: 'menu', page: target(), path: [...path, i] }),
      }))
    const image = (png: string | null) => nativeImage(png)
    let theme: 'light' | 'dark' | 'system' = 'system'
    return {
      Menu: {
        getApplicationMenu: () => (menu ? { items: menuItems(menu, []) } : null),
        setApplicationMenu: () => undefined,
      },
      webContents: {
        getAllWebContents: allContents,
        getFocusedWebContents: () => allContents().at(-1) ?? null,
        fromId: (id: number) => allContents()[id - 1] ?? null,
      },
      BrowserWindow: {
        getAllWindows: allWindows,
        getFocusedWindow: () => allWindows().at(-1) ?? null,
        fromWebContents: (wc: { id: number }) => allWindows()[wc.id - 1] ?? null,
        fromId: (id: number) => allWindows()[id - 1] ?? null,
      },
      clipboard: {
        readText: () => clip?.text ?? '',
        readHTML: () => clip?.html ?? '',
        readImage: () => image(clip?.png ?? null),
        availableFormats: () =>
          [
            clip?.text ? 'text/plain' : '',
            clip?.html ? 'text/html' : '',
            clip?.png ? 'image/png' : '',
          ].filter(Boolean),
        writeText: (text: string) => ops.push({ kind: 'clipboard', page: target(), text }),
        writeHTML: (html: string) => ops.push({ kind: 'clipboard', page: target(), html }),
        writeImage: (img: { toPNG(): Buffer }) =>
          ops.push({ kind: 'clipboard', page: target(), png: img.toPNG().toString('base64') }),
        write: (data: { text?: string; html?: string; image?: { toPNG(): Buffer } }) =>
          ops.push({
            kind: 'clipboard',
            page: target(),
            text: data.text,
            html: data.html,
            png: data.image ? data.image.toPNG().toString('base64') : undefined,
          }),
        clear: () => ops.push({ kind: 'clipboard', page: target(), text: '' }),
      },
      nativeImage: {
        createFromBuffer: (buffer: Buffer) => image(buffer.toString('base64')),
        createFromDataURL: (url: string) => image(url.split(',')[1] ?? null),
        createEmpty: () => image(null),
        createFromBitmap: (bitmap: Buffer, size: { width: number; height: number }) =>
          image(pngFromBgra(bitmap, size.width, size.height).toString('base64')),
      },
      dialog: fake.dialog,
      nativeTheme: {
        get themeSource() {
          return theme
        },
        set themeSource(value: 'light' | 'dark' | 'system') {
          theme = value
          for (const page of fake.pages()) ops.push({ kind: 'theme', page, source: value })
        },
        get shouldUseDarkColors() {
          return theme === 'dark'
        },
      },
      screen: {
        getPrimaryDisplay: () => display(),
        getAllDisplays: () => [display()],
        getDisplayMatching: () => display(),
        getDisplayNearestPoint: () => display(),
      },
      shell: fake.shell,
      app: {
        getPath: (name: string) => fake.paths[name] ?? fake.paths.userData,
        setPath: (name: string, path: string) => {
          fake.paths[name] = path
        },
        getName: () => 'GenOffice',
        getVersion: () => '0.0.0-e2e',
        getLocale: () => 'en-US',
        isPackaged: false,
        focus: () => undefined,
        quit: () => void fake.close(),
        on: (event: string, listener: (...args: unknown[]) => void) =>
          fake.emitter.on(event, listener),
        emit: (event: string, ...args: unknown[]) => fake.emitter.emit(event, ...args),
      },
      ipcMain: { handle: () => undefined, removeHandler: () => undefined, on: () => undefined },
      systemPreferences: { getMediaAccessStatus: () => 'granted' },
    }
  }

  private async run(op: Op): Promise<void> {
    if (op.page.isClosed()) return
    switch (op.kind) {
      case 'menu':
        await op.page.evaluate((path) => {
          type Item = { click?: () => void; submenu?: Item[] }
          const seam = (window as unknown as { GENOFFICE_E2E?: { menu?: () => Item[] } })
            .GENOFFICE_E2E
          let items = seam?.menu?.() ?? []
          let item: Item | undefined
          for (const index of path) {
            item = items[index]
            items = item?.submenu ?? []
          }
          item?.click?.()
        }, op.path)
        return
      case 'send':
        await op.page.evaluate(
          ([channel, args]) => {
            const seam = (
              window as unknown as {
                GENOFFICE_E2E?: { send?: (channel: string, ...args: unknown[]) => void }
              }
            ).GENOFFICE_E2E
            if (!seam?.send) throw new Error(`the page takes no ${channel} messages`)
            seam.send(channel, ...args)
          },
          [op.channel, op.args] as const,
        )
        return
      case 'clipboard':
        await writeClipboard(op.page, op)
        return
      case 'viewport':
        await op.page.setViewportSize({ width: op.width, height: op.height })
        return
      case 'theme':
        await op.page.emulateMedia({ colorScheme: op.source === 'system' ? null : op.source })
        return
      case 'close':
        await op.page.close({ runBeforeUnload: false })
        return
      case 'goto':
        await op.page.goto(op.url)
        return
    }
  }
}

/** the parts of Node's ChildProcess the specs use to end a launch */
class FakeProcess extends EventEmitter {
  exitCode: number | null = null
  signalCode: string | null = null
  readonly pid = process.pid
  killed = false
  constructor(private readonly end: () => Promise<void>) {
    super()
  }
  kill(signal: string = 'SIGTERM'): boolean {
    this.killed = true
    this.signalCode = signal
    void this.end()
    return true
  }
  exited(): void {
    if (this.exitCode === null) this.exitCode = 0
    this.emit('exit', this.exitCode, this.signalCode)
  }
}

function display() {
  const size = { width: 1920, height: 1080 }
  return {
    id: 1,
    bounds: { x: 0, y: 0, ...size },
    workArea: { x: 0, y: 0, ...size },
    workAreaSize: size,
    size,
    scaleFactor: 1,
  }
}

function nativeImage(base64: string | null) {
  const buffer = base64 ? Buffer.from(base64, 'base64') : Buffer.alloc(0)
  const size = () =>
    buffer.length >= 24 && buffer.toString('latin1', 1, 4) === 'PNG'
      ? { width: buffer.readUInt32BE(16), height: buffer.readUInt32BE(20) }
      : { width: 0, height: 0 }
  return {
    isEmpty: () => buffer.length === 0,
    getSize: () => size(),
    toPNG: () => buffer,
    toDataURL: () => `data:image/png;base64,${buffer.toString('base64')}`,
  }
}

async function readMenu(page: Page): Promise<MenuNode[] | null> {
  return page
    .evaluate(() => {
      type Item = {
        label: string
        enabled: boolean
        checked?: boolean
        accelerator?: string
        type: string
        submenu?: Item[]
      }
      const seam = (window as unknown as { GENOFFICE_E2E?: { menu?: () => Item[] } }).GENOFFICE_E2E
      const plain = (items: Item[]): Item[] =>
        items.map(({ label, enabled, checked, accelerator, type, submenu }) => ({
          label,
          enabled,
          checked,
          accelerator,
          type,
          submenu: submenu ? plain(submenu) : undefined,
        }))
      return seam?.menu ? plain(seam.menu()) : null
    })
    .then((menu) => menu as MenuNode[] | null)
    .catch(() => null)
}

async function readClipboard(page: Page): Promise<ClipboardState> {
  return page
    .evaluate(async () => {
      const state = { text: '', html: '', png: null as string | null }
      try {
        for (const item of await navigator.clipboard.read()) {
          for (const type of item.types) {
            const blob = await item.getType(type)
            if (type === 'text/plain') state.text = await blob.text()
            else if (type === 'text/html') state.html = await blob.text()
            else if (type === 'image/png') {
              const bytes = new Uint8Array(await blob.arrayBuffer())
              let binary = ''
              for (const byte of bytes) binary += String.fromCharCode(byte)
              state.png = btoa(binary)
            }
          }
        }
      } catch {
        state.text = await navigator.clipboard.readText().catch(() => '')
      }
      return state
    })
    .catch(() => ({ text: '', html: '', png: null }))
}

async function writeClipboard(
  page: Page,
  data: { text?: string; html?: string; png?: string | null },
): Promise<void> {
  await page.evaluate(
    async ({ text, html, png }) => {
      const parts: Record<string, Blob> = {}
      if (text !== undefined) parts['text/plain'] = new Blob([text], { type: 'text/plain' })
      if (html !== undefined) parts['text/html'] = new Blob([html], { type: 'text/html' })
      if (png) {
        const bytes = Uint8Array.from(atob(png), (c) => c.charCodeAt(0))
        parts['image/png'] = new Blob([bytes], { type: 'image/png' })
      }
      if (!Object.keys(parts).length) parts['text/plain'] = new Blob([''], { type: 'text/plain' })
      await navigator.clipboard.write([new ClipboardItem(parts)])
    },
    { text: data.text, html: data.html, png: data.png },
  )
}

const APP_BY_EXT: Record<string, string> = {
  docx: 'docs',
  docm: 'docs',
  dotx: 'docs',
  dotm: 'docs',
  doc: 'docs',
  dot: 'docs',
  rtf: 'docs',
  odt: 'docs',
  ott: 'docs',
  txt: 'docs',
  htm: 'docs',
  html: 'docs',
  hwp: 'docs',
  hwpx: 'docs',
  pdf: 'docs',
  xlsx: 'sheets',
  xlsm: 'sheets',
  xltx: 'sheets',
  xls: 'sheets',
  csv: 'sheets',
  tsv: 'sheets',
  ods: 'sheets',
  pptx: 'slides',
  pptm: 'slides',
  potx: 'slides',
  ppsx: 'slides',
  ppt: 'slides',
  odp: 'slides',
}

/** the editor a file opens in */
export function appForPath(path: string): string {
  return APP_BY_EXT[path.split('.').pop()?.toLowerCase() ?? ''] ?? 'docs'
}

/** a PNG of a BGRA bitmap, as Electron's nativeImage.createFromBitmap takes */
function pngFromBgra(bitmap: Buffer, width: number, height: number): Buffer {
  const raw = Buffer.alloc((width * 4 + 1) * height)
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      const from = (y * width + x) * 4
      const to = y * (width * 4 + 1) + 1 + x * 4
      raw[to] = bitmap[from + 2]
      raw[to + 1] = bitmap[from + 1]
      raw[to + 2] = bitmap[from]
      raw[to + 3] = bitmap[from + 3]
    }
  }
  const chunk = (type: string, data: Buffer) => {
    const length = Buffer.alloc(4)
    length.writeUInt32BE(data.length)
    const body = Buffer.concat([Buffer.from(type, 'ascii'), data])
    const crc = Buffer.alloc(4)
    crc.writeUInt32BE(crc32(body))
    return Buffer.concat([length, body, crc])
  }
  const header = Buffer.alloc(13)
  header.writeUInt32BE(width, 0)
  header.writeUInt32BE(height, 4)
  header[8] = 8
  header[9] = 6
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', header),
    chunk('IDAT', deflateSync(raw)),
    chunk('IEND', Buffer.alloc(0)),
  ])
}
