/**
 * Presenter View on two screens, in the browser: what the desktop shell's
 * presenter-show.ts did with a second BrowserWindow, done with a popup of the
 * app's own page (`?audience=<session id>`) and a BroadcastChannel (or
 * postMessage between the two windows where the channel cannot connect).
 *
 * The presenter page answers the `slides:presenter-*` channels: it opens the
 * audience window, sends it a copy of the deck when it says hello, forwards
 * show state and ink, and hands clicks and keys sent back to Presenter View
 * (`slides:audience-nav`). The audience page opens the deck it is sent as a
 * view-only session of its own back end, so AudienceView reads slides,
 * animations and transitions through the same channels as on the desktop.
 * The protocol and both state machines are in shared/show-link.ts.
 *
 * With the Window Management API, the audience window opens on a screen other
 * than the presenter's; the audience asks for full screen itself (a browser
 * grants it only after a click or key press in that window).
 */
import { basename } from 'node:path'
import { openSameOriginPopup, type PopupPlacement } from '@genoffice/host/link-guard'
import { savePptxCopy } from '@genoffice/pptx-engine'
import { openViewerDeck } from '../main/slides-main'
import { sessions } from '../main/session-state'
import type { AudienceNavAction, ShowInkEvent, ShowSyncState } from '../shared/ipc'
import {
  INITIAL_AUDIENCE_LINK,
  INITIAL_PRESENTER_LINK,
  audienceFullscreenScreen,
  audienceUrl,
  decodeAudienceMessage,
  decodePresenterMessage,
  encodeAudienceMessage,
  encodePresenterMessage,
  newShowSessionId,
  pickAudienceScreen,
  reduceAudienceLink,
  reducePresenterLink,
  chooseTransport,
  showChannelName,
  type AudienceEffect,
  type AudienceMessage,
  type AudienceLinkEvent,
  type AudiencePhase,
  type PresenterEffect,
  type PresenterLinkEvent,
  type PresenterMessage,
  type ShowScreen,
  type ShowTransport,
} from '../shared/show-link'
import { ipcMain, webContents } from './electron'

// ── Window Management API (not in TypeScript's DOM types yet) ─────────────

interface ScreenDetailed extends ShowScreen {
  label?: string
}
interface ScreenDetails {
  screens: ScreenDetailed[]
  currentScreen: ScreenDetailed
}
type WindowWithScreens = Window & { getScreenDetails?: () => Promise<ScreenDetails> }

const screenApi = (): WindowWithScreens['getScreenDetails'] =>
  typeof window === 'undefined'
    ? undefined
    : (window as WindowWithScreens).getScreenDetails?.bind(window)

async function windowManagementState(): Promise<PermissionState | 'unsupported'> {
  if (!screenApi() || !navigator.permissions?.query) return 'unsupported'
  try {
    const status = await navigator.permissions.query({
      name: 'window-management' as PermissionName,
    })
    return status.state
  } catch {
    return 'unsupported'
  }
}

/** Screen details when the user already allowed window management; never asks. */
async function grantedScreenDetails(): Promise<ScreenDetails | null> {
  if ((await windowManagementState()) !== 'granted') return null
  try {
    return (await screenApi()?.()) ?? null
  } catch {
    return null
  }
}

/** the screens beside this window (screen.isExtended needs no permission) */
const hasMoreScreens = (): boolean =>
  (window.screen as Screen & { isExtended?: boolean }).isExtended === true

function placementOn(target: ShowScreen): PopupPlacement {
  return {
    left: target.availLeft,
    top: target.availTop,
    width: target.availWidth,
    height: target.availHeight,
  }
}

// ── the line between the two windows ─────────────────────────────────────

/**
 * Both lines at once: the session's BroadcastChannel, and postMessage with the
 * other window (the popup, or this popup's opener). The channel is the usual
 * one; an editor embedded in another site's page has its channels partitioned
 * away from its own top-level popup, and there only the window line connects.
 * The first valid message picks the line (shared/show-link.ts chooseTransport).
 */
class ShowLine<In> {
  private readonly channel: BroadcastChannel | null
  private chosen: ShowTransport | null = null
  private readonly onWindowMessage: (event: MessageEvent) => void

  constructor(
    sessionId: string,
    private readonly peer: () => Window | null,
    decode: (data: unknown) => In | null,
    onMessage: (msg: In) => void,
  ) {
    const receive = (via: ShowTransport, data: unknown) => {
      const msg = decode(data)
      if (!msg) return
      const r = chooseTransport(this.chosen, via)
      this.chosen = r.chosen
      if (r.accept) onMessage(msg)
    }
    this.channel =
      typeof BroadcastChannel === 'undefined'
        ? null
        : new BroadcastChannel(showChannelName(sessionId))
    if (this.channel) this.channel.onmessage = (event) => receive('channel', event.data)
    this.onWindowMessage = (event) => {
      const from = this.peer()
      if (!from || event.source !== from || event.origin !== window.location.origin) return
      receive('window', event.data)
    }
    window.addEventListener('message', this.onWindowMessage)
  }

  post(data: unknown): void {
    if (this.chosen !== 'window') this.channel?.postMessage(data)
    if (this.chosen !== 'channel') {
      const to = this.peer()
      if (to && !to.closed) to.postMessage(data, window.location.origin)
    }
  }

  close(): void {
    this.channel?.close()
    window.removeEventListener('message', this.onWindowMessage)
  }
}

// ── the presenter's page ─────────────────────────────────────────────────

interface PresenterShow {
  line: ShowLine<AudienceMessage>
  win: Window | null
  state: typeof INITIAL_PRESENTER_LINK
  watch: number
  /** a Presenter View unmount's teardown, cancelled when the view mounts again (StrictMode) */
  pendingEnd: number | null
}

let show: PresenterShow | null = null
/** screen details read in the background while allowed, so the popup can be placed at once */
let knownScreens: ScreenDetails | null = null

function presenterDispatch(current: PresenterShow, ev: PresenterLinkEvent): void {
  const { state, effects } = reducePresenterLink(current.state, ev)
  current.state = state
  for (const effect of effects) runPresenterEffect(current, effect)
}

function runPresenterEffect(current: PresenterShow, effect: PresenterEffect): void {
  switch (effect.type) {
    case 'post':
      current.line.post(encodePresenterMessage(effect.msg))
      return
    case 'send-deck':
      void sendDeck(current)
      return
    case 'nav':
      webContents.fromId(1)?.send('slides:audience-nav', effect.action)
      return
    case 'close-window': {
      window.clearInterval(current.watch)
      if (current.win && !current.win.closed) current.win.close()
      // the end message is on its way; the line closes after it
      const { line } = current
      window.setTimeout(() => line.close(), 1000)
      if (show === current) show = null
      return
    }
  }
}

async function sendDeck(current: PresenterShow): Promise<void> {
  const session = sessions.get(1)
  if (!session) return
  try {
    const bytes = await savePptxCopy(session.opened)
    if (current.state.phase !== 'live') return
    const buffer = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength)
    current.line.post(
      encodePresenterMessage({
        kind: 'deck',
        bytes: buffer as ArrayBuffer,
        fitWidthPx: session.fitWidthPx,
        name: session.path ? basename(session.path) : 'Presentation.pptx',
      }),
    )
  } catch (error) {
    console.error('[slides] the audience window could not be sent the deck', error)
  }
}

/** Where the audience popup goes: another screen when the browser lets the page see them. */
function audiencePlacement(): PopupPlacement {
  const target = knownScreens
    ? pickAudienceScreen(knownScreens.screens, knownScreens.currentScreen)
    : null
  if (target) return { ...placementOn(target), fullscreen: true }
  const w = Math.round(Math.min(window.screen.availWidth * 0.6, 1280))
  return { width: w, height: Math.round((w * 9) / 16) }
}

/** After the popup opened on this screen: ask once to see the others, then move it there. */
async function moveToOtherScreen(win: Window): Promise<void> {
  if (knownScreens || !hasMoreScreens()) return
  if ((await windowManagementState()) !== 'prompt') return
  try {
    knownScreens = (await screenApi()?.()) ?? null
  } catch {
    return
  }
  const target = knownScreens
    ? pickAudienceScreen(knownScreens.screens, knownScreens.currentScreen)
    : null
  if (!target || win.closed) return
  try {
    win.moveTo(target.availLeft, target.availTop)
    win.resizeTo(target.availWidth, target.availHeight)
  } catch {
    /* the user drags it */
  }
}

function startPresenterShow(): { audience: boolean; blocked?: boolean; swap: false } {
  if (show) {
    if (show.pendingEnd != null) {
      window.clearTimeout(show.pendingEnd)
      show.pendingEnd = null
    }
    return { audience: !!show.win && !show.win.closed, swap: false }
  }
  const id = newShowSessionId((bytes) => crypto.getRandomValues(bytes))
  const current: PresenterShow = {
    line: new ShowLine(
      id,
      () => current.win,
      decodeAudienceMessage,
      (msg) =>
        presenterDispatch(
          current,
          msg.kind === 'hello' ? { type: 'hello' } : { type: 'nav', action: msg.action },
        ),
    ),
    win: null,
    state: INITIAL_PRESENTER_LINK,
    watch: 0,
    pendingEnd: null,
  }
  // synchronously, while the click that started the show still lets the page open a window
  current.win = openSameOriginPopup(audienceUrl(window.location.href, id), audiencePlacement())
  presenterDispatch(current, { type: 'opened', window: !!current.win })
  if (!current.win) {
    current.line.close()
    return { audience: false, blocked: true, swap: false }
  }
  show = current
  const win = current.win
  current.watch = window.setInterval(() => {
    if (win.closed && show === current) presenterDispatch(current, { type: 'audience-closed' })
  }, 400)
  void moveToOtherScreen(win)
  return { audience: true, swap: false }
}

function endPresenterShow(): void {
  const current = show
  if (!current || current.pendingEnd != null) return
  // deferred one task: a remount (StrictMode) starts the same show again
  current.pendingEnd = window.setTimeout(() => {
    current.pendingEnd = null
    presenterDispatch(current, { type: 'end' })
  }, 0)
}

function registerPresenterSide(): void {
  ipcMain.handle('slides:presenter-start', () => startPresenterShow())
  ipcMain.on('slides:presenter-sync', (_e, state: ShowSyncState) => {
    if (show) presenterDispatch(show, { type: 'sync', state })
  })
  ipcMain.on('slides:presenter-ink', (_e, ev: ShowInkEvent) => {
    if (show) presenterDispatch(show, { type: 'ink', ev })
  })
  // windows cannot be moved across screens from here once they are full screen
  ipcMain.handle('slides:presenter-swap', () => false)
  ipcMain.handle('slides:presenter-end', () => endPresenterShow())
  // the audience side's channels: this page is no audience window
  ipcMain.handle('slides:audience-ready', () => null)
  ipcMain.on('slides:audience-nav', () => undefined)
  // a presenter tab that goes away takes its audience window with it
  window.addEventListener('pagehide', () => {
    if (show) presenterDispatch(show, { type: 'end' })
  })
  // learn the screens now when that needs no question, so the popup opens in place
  void grantedScreenDetails().then((details) => {
    knownScreens ??= details
  })
}

// ── the audience page ────────────────────────────────────────────────────

let audience = INITIAL_AUDIENCE_LINK
let audienceLine: ShowLine<PresenterMessage> | null = null
/** a message came back from the presenter: hello was heard */
let heard = false
const phaseListeners = new Set<() => void>()

export function audiencePhase(): AudiencePhase {
  return audience.phase
}

export function subscribeAudiencePhase(listener: () => void): () => void {
  phaseListeners.add(listener)
  return () => phaseListeners.delete(listener)
}

function audienceDispatch(ev: AudienceLinkEvent): void {
  const before = audience.phase
  const { state, effects } = reduceAudienceLink(audience, ev)
  audience = state
  for (const effect of effects) runAudienceEffect(effect)
  if (audience.phase !== before) for (const listener of [...phaseListeners]) listener()
}

let lastOpened: { slides: unknown[]; size: { cx: number; cy: number } } | null = null

function runAudienceEffect(effect: AudienceEffect): void {
  const page = webContents.fromId(1)
  switch (effect.type) {
    case 'post':
      audienceLine?.post(encodeAudienceMessage(effect.msg))
      return
    case 'open-deck': {
      if (!page) return
      const name = basename(effect.name || 'Presentation.pptx')
      void openViewerDeck(page, `/show/${name}`, new Uint8Array(effect.bytes), effect.fitWidthPx)
        .then((slides) => {
          const session = sessions.get(page.id)
          lastOpened = { slides, size: session?.opened.deck.size ?? { cx: 0, cy: 0 } }
          audienceDispatch({ type: 'deck-opened', seq: effect.seq })
        })
        .catch((error) => {
          console.error('[slides] the audience window could not open the deck', error)
          audienceDispatch({ type: 'deck-failed', seq: effect.seq })
        })
      return
    }
    case 'deck-replaced':
      if (lastOpened) page?.send('slides:deck-changed', lastOpened)
      return
    case 'emit-sync':
      page?.send('slides:show-sync', effect.state)
      return
    case 'emit-ink':
      page?.send('slides:show-ink', effect.ev)
      return
    case 'close':
      audienceLine?.close()
      audienceLine = null
      // a window the presenter's page opened may close itself
      window.close()
      return
  }
}

function registerAudienceSide(): void {
  ipcMain.handle('slides:audience-ready', () => {
    // the view subscribed before asking: it gets the slide's ink as it stands
    webContents.fromId(1)?.send('slides:show-ink', { type: 'set', strokes: audience.ink })
    return audience.lastSync
  })
  ipcMain.on('slides:audience-nav', (_e, action: AudienceNavAction) => {
    if (audience.phase !== 'ended')
      audienceLine?.post(encodeAudienceMessage({ kind: 'nav', action }))
  })
  // the presenter page drives the show: nothing here starts or moves one
  ipcMain.handle('slides:presenter-start', () => ({ audience: false }))
  ipcMain.on('slides:presenter-sync', () => undefined)
  ipcMain.on('slides:presenter-ink', () => undefined)
  ipcMain.handle('slides:presenter-swap', () => false)
  ipcMain.handle('slides:presenter-end', () => undefined)
}

/** Joins the presenter's show: says hello until the deck arrives. */
export function connectAudience(sessionId: string): void {
  if (audienceLine) return
  audienceLine = new ShowLine(
    sessionId,
    () => window.opener as Window | null,
    decodePresenterMessage,
    (msg) => {
      heard = true
      audienceDispatch({ type: 'message', msg })
    },
  )
  audienceDispatch({ type: 'start' })
  // a hello lost to a busy presenter page is said again while nothing came back
  let tries = 0
  const retry = window.setInterval(() => {
    if (heard || audience.phase === 'ended' || ++tries > 10) window.clearInterval(retry)
    else audienceDispatch({ type: 'start' })
  }, 1000)
}

/**
 * Full screen for the audience window, from a click or key press there: on
 * the screen it stands on, or off the primary screen when the user allowed
 * the page to see the screens.
 */
export async function enterAudienceFullscreen(): Promise<void> {
  const root = document.documentElement
  // no screens to choose from: ask at once, while the gesture still counts
  if (!screenApi()) return root.requestFullscreen()
  const details = await grantedScreenDetails()
  const target = details ? audienceFullscreenScreen(details.screens, details.currentScreen) : null
  await root.requestFullscreen(target ? ({ screen: target } as FullscreenOptions) : undefined)
}

/** the show channels for this page's part: presenter (the editor) or audience window */
export function registerShowChannels(role: 'presenter' | 'audience'): void {
  if (role === 'presenter') registerPresenterSide()
  else registerAudienceSide()
}
