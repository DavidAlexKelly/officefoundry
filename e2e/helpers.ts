/**
 * Shared launcher for the end-to-end suite, against the browser builds.
 *
 * The suite was written for the desktop build, where every test started the
 * Electron app and reached into its main process (`app.evaluate`) for the
 * application menu, the clipboard, native dialogs and windows. Here each
 * launch is a fresh Chromium profile showing one editor page, and `app` is a
 * stand-in with the same surface:
 *
 * - the page is the production build (`apps/<app>/dist`, `npm run build`),
 *   served from a local static server, with the Foundry host configured: the
 *   document passed as `openFile` is a Foundry object whose bytes are the file
 *   on disk, and every save writes the file back, so a spec that saves and
 *   then reads the file sees what the editor wrote. The Foundry REST calls are
 *   answered here (see foundry-mock.ts), so the production save path runs.
 * - `app.evaluate(fn)` runs `fn` in Node with an object shaped like the
 *   `electron` module (see fake-electron.ts): the application menu is the
 *   page's menu bar, `webContents.send` is what the desktop main process sent
 *   the window, the clipboard is the browser's, native dialogs answer the
 *   page's pickers, downloads and confirm() prompts.
 *
 * Build first: `npm run build`. Then `npm run test:e2e`.
 */
import { chromium, type BrowserContext, type Page } from '@playwright/test'
import { EventEmitter } from 'node:events'
import { existsSync } from 'node:fs'
import { mkdir, mkdtemp } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { appForPath, FakeApp, type FakeElectronApplication } from './fake-electron'
import { installFoundryMock } from './foundry-mock'
import { staticServer } from './static-server'

export const ROOT = resolve(__dirname, '..')
export const ARTIFACTS_DIR = resolve(__dirname, 'artifacts')
export type EditorApp = 'docs' | 'sheets' | 'slides'

/** what the desktop shell's tab had around the editor: the editor itself fills the window here */
export const WINDOW = { width: 1360, height: 860 }

export function appForFile(path: string): EditorApp {
  return appForPath(path) as EditorApp
}

interface LaunchOptions {
  /** reuse a previous profile to simulate a second launch (preferences and drafts persist) */
  userDataDir?: string
  /** the desktop build's UI language; the browser build is English only */
  lang?: string
  /** the desktop build's first-run flag: the browser build has no onboarding */
  onboardingSeen?: boolean
  /** desktop app-settings.json keys: authorName and defaultSaveDir are honoured */
  settings?: Record<string, unknown>
  /** the desktop build recorded a video per launch; kept for the call sites */
  videoDir?: string
  /** a document to open, as the Foundry object the page is shown for */
  openFile?: string
  /** the editor to start when there is no openFile; with neither, the launch starts on the home screen (e2e/home) */
  app?: EditorApp
  /** the desktop build's environment switches; none applies to a page */
  env?: Record<string, string>
}

export interface LaunchedApp {
  app: FakeElectronApplication
  page: Page
  userDataDir: string
}

/** Chromium for the suite: E2E_CHROMIUM, or the browser the installed Playwright ships */
function executablePath(): string | undefined {
  const path = process.env.E2E_CHROMIUM
  return path && existsSync(path) ? path : undefined
}

export async function launchShell(options: LaunchOptions = {}): Promise<LaunchedApp> {
  // no document and no editor named: the desktop build started on its home screen
  const home = !options.openFile && !options.app
  const which = options.openFile ? appForFile(options.openFile) : (options.app ?? 'docs')
  const dist = join(ROOT, 'apps', which, 'dist', 'index.html')
  if (!existsSync(dist))
    throw new Error(`Missing build output at ${dist}: run \`npm run build\` first`)
  const origin = await staticServer(ROOT)
  const userDataDir = options.userDataDir ?? (await mkdtemp(join(tmpdir(), 'genoffice-e2e-')))
  const context: BrowserContext = await chromium.launchPersistentContext(userDataDir, {
    executablePath: executablePath(),
    viewport: WINDOW,
    acceptDownloads: true,
    permissions: ['clipboard-read', 'clipboard-write'],
    locale: 'en-US',
    colorScheme: 'light',
  })
  const fake = new FakeApp(context, { userDataDir, origin, settings: options.settings ?? {} })
  await context.addInitScript(
    ({ debugHooks }) => {
      ;(window as { GENOFFICE_E2E?: object }).GENOFFICE_E2E = {}
      // GENOFFICE_DEBUG_HOOKS=1: the desktop preload's switch for the built
      // apps' debug hooks (Sheets' __genofficeDebug), set the same way here
      if (debugHooks) (window as { __genofficeDebugHooks?: boolean }).__genofficeDebugHooks = true
    },
    {
      debugHooks: (options.env?.GENOFFICE_DEBUG_HOOKS ?? process.env.GENOFFICE_DEBUG_HOOKS) === '1',
    },
  )
  await installFoundryMock(context, fake)
  await fake.installPickers()
  const page = context.pages()[0] ?? (await context.newPage())
  fake.watch(page)
  const query = options.openFile
    ? `?document=${encodeURIComponent(fake.adoptDocument(options.openFile))}`
    : ''
  await page.goto(home ? `${origin}/home/index.html` : `${origin}/${which}/index.html${query}`)
  await page.waitForLoadState('domcontentloaded')
  return { app: fake as unknown as FakeElectronApplication, page, userDataDir }
}

/** Close the launch. The desktop build saved a video here; the page build records none. */
export async function closeAndSaveVideo(
  launched: LaunchedApp,
  _name: string,
): Promise<string | undefined> {
  await launched.app.close()
  return undefined
}

export function screenshotPath(name: string): string {
  return join(ARTIFACTS_DIR, 'screenshots', `${name}.png`)
}

/**
 * The page of the launch whose address names `urlPart`. The desktop build
 * addressed editors as `genoffice://docs/…`; a part like `://docs/` matches
 * the page serving that editor.
 */
export async function waitForPageWithUrl(
  app: FakeElectronApplication,
  urlPart: string,
  timeoutMs = 30_000,
): Promise<Page> {
  const fake = app as unknown as FakeApp
  const deadline = Date.now() + timeoutMs
  for (;;) {
    // a document the home screen's API opened takes over the page: wait for it
    if (fake.navigation) await fake.navigation
    const hit = fake.pageMatching(urlPart)
    if (hit) return hit
    const remaining = deadline - Date.now()
    if (remaining <= 0) throw new Error(`No window with URL containing "${urlPart}"`)
    await fake.ctx.waitForEvent('page', { timeout: Math.min(remaining, 1_000) }).catch(() => {})
  }
}

export { EventEmitter }

/** the desktop build kept main-process evaluation results alive; the page build needs nothing */
export function holdEvaluations(_app: FakeElectronApplication): void {}

/**
 * What the Slides specs called `electron.launch` with: the app folder
 * (`apps/slides`) and an optional document among the arguments, and the
 * scratch profile in GENOFFICE_USER_DATA. Starts the same editor page.
 */
export async function launchDesktop(options: {
  args?: string[]
  env?: Record<string, string | undefined>
  executablePath?: string
  timeout?: number
}): Promise<FakeElectronApplication> {
  const args = options.args ?? []
  const app = args
    .map((arg) => arg.match(/apps[\\/](docs|sheets|slides)[\\/]?$/)?.[1])
    .find(Boolean) as EditorApp | undefined
  const openFile = args.find(
    (arg) => !arg.startsWith('-') && /\.[a-z0-9]{2,5}$/i.test(arg) && existsSync(arg),
  )
  const profile = options.env?.GENOFFICE_USER_DATA
  if (profile) await mkdir(profile, { recursive: true })
  const launched = await launchShell({ app, openFile, userDataDir: profile })
  return launched.app
}
