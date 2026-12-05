/**
 * Presenter View across two browser windows: the wire protocol and the two
 * sides' state machines, free of any browser API so they can be tested alone.
 *
 * The presenter's page opens the audience window (the app's own page with
 * `?audience=<session id>`) and both talk over a BroadcastChannel named for
 * that random session id. The audience says `hello` once its back end is up;
 * the presenter answers with a copy of the deck (pptx bytes, unsaved changes
 * included), the last show state and the slide's ink. From then on the
 * presenter sends absolute show state (the audience seeks idempotently) and
 * ink events; the audience sends back clicks and navigation keys. `end` closes
 * the audience window; the audience window closing ends the show.
 */
import type { AudienceNavAction, ShowInkEvent, ShowSyncState } from './ipc'

export const SHOW_LINK_PROTOCOL = 'genoffice-slides-show'
export const SHOW_LINK_VERSION = 1
/** the page's query parameter that boots the app as an audience window */
export const AUDIENCE_PARAM = 'audience'

const SESSION_ID = /^[0-9a-f]{32}$/

/** a fresh session id: 128 random bits as hex */
export function newShowSessionId(random: (bytes: Uint8Array) => Uint8Array): string {
  const bytes = random(new Uint8Array(16))
  return Array.from(bytes, (b) => b.toString(16).padStart(2, '0')).join('')
}

export function isShowSessionId(value: unknown): value is string {
  return typeof value === 'string' && SESSION_ID.test(value)
}

export function showChannelName(sessionId: string): string {
  return `${SHOW_LINK_PROTOCOL}:${sessionId}`
}

/** the audience window's address: this page with only the audience flag as its query */
export function audienceUrl(pageHref: string, sessionId: string): string {
  const url = new URL(pageHref)
  url.search = `?${AUDIENCE_PARAM}=${sessionId}`
  url.hash = ''
  return url.href
}

/** the session id when the page was opened as an audience window */
export function audienceSessionFrom(search: string): string | null {
  const id = new URLSearchParams(search).get(AUDIENCE_PARAM)
  return isShowSessionId(id) ? id : null
}

// ── messages ─────────────────────────────────────────────────────────────

export type InkStroke = Extract<ShowInkEvent, { type: 'set' }>['strokes'][number]

export type PresenterMessage =
  | { kind: 'deck'; bytes: ArrayBuffer; fitWidthPx: number; name: string }
  | { kind: 'sync'; state: ShowSyncState }
  | { kind: 'ink'; ev: ShowInkEvent }
  | { kind: 'end' }

export type AudienceMessage = { kind: 'hello' } | { kind: 'nav'; action: AudienceNavAction }

export type ShowLinkRole = 'presenter' | 'audience'

type Envelope = { proto: typeof SHOW_LINK_PROTOCOL; v: number; from: ShowLinkRole }

export function encodePresenterMessage(msg: PresenterMessage): Envelope & PresenterMessage {
  return { proto: SHOW_LINK_PROTOCOL, v: SHOW_LINK_VERSION, from: 'presenter', ...msg }
}

export function encodeAudienceMessage(msg: AudienceMessage): Envelope & AudienceMessage {
  return { proto: SHOW_LINK_PROTOCOL, v: SHOW_LINK_VERSION, from: 'audience', ...msg }
}

type Rec = Record<string, unknown>
const isRec = (v: unknown): v is Rec => typeof v === 'object' && v !== null && !Array.isArray(v)
const isNum = (v: unknown): v is number => typeof v === 'number' && Number.isFinite(v)
const isBool = (v: unknown): v is boolean => typeof v === 'boolean'
const isArrayBuffer = (v: unknown): v is ArrayBuffer =>
  Object.prototype.toString.call(v) === '[object ArrayBuffer]'
const isUnit = (v: unknown): v is number => isNum(v) && v >= -1 && v <= 2

function envelopeFrom(data: unknown, from: ShowLinkRole): Rec | null {
  if (!isRec(data)) return null
  if (data.proto !== SHOW_LINK_PROTOCOL || data.v !== SHOW_LINK_VERSION || data.from !== from)
    return null
  return data
}

function readSyncState(v: unknown): ShowSyncState | null {
  if (!isRec(v)) return null
  const { idx, played, playing, fresh, ended, black, white, triggers } = v
  if (!isNum(idx) || idx < 0 || !Number.isInteger(idx)) return null
  if (!isNum(played) || played < 0) return null
  if (!isBool(playing) || !isBool(fresh) || !isBool(ended) || !isBool(black)) return null
  if (white !== undefined && !isBool(white)) return null
  const state: ShowSyncState = { idx, played, playing, fresh, ended, black }
  if (white !== undefined) state.white = white
  if (triggers !== undefined) {
    if (!isRec(triggers)) return null
    const out: NonNullable<ShowSyncState['triggers']> = {}
    for (const [key, t] of Object.entries(triggers)) {
      if (!isRec(t) || !isNum(t.played) || !isBool(t.playing)) return null
      out[key] = { played: t.played, playing: t.playing }
    }
    state.triggers = out
  }
  return state
}

const isTool = (v: unknown): v is 'pen' | 'highlighter' => v === 'pen' || v === 'highlighter'

function readInkEvent(v: unknown): ShowInkEvent | null {
  if (!isRec(v)) return null
  switch (v.type) {
    case 'clear':
      return { type: 'clear' }
    case 'laser':
      return isNum(v.x) && isNum(v.y) ? { type: 'laser', x: v.x, y: v.y } : null
    case 'stroke-move':
      return isUnit(v.x) && isUnit(v.y) ? { type: 'stroke-move', x: v.x, y: v.y } : null
    case 'stroke-start': {
      if (!isUnit(v.x) || !isUnit(v.y) || typeof v.color !== 'string') return null
      if (v.tool !== undefined && !isTool(v.tool)) return null
      return {
        type: 'stroke-start',
        x: v.x,
        y: v.y,
        color: v.color,
        ...(v.tool ? { tool: v.tool } : {}),
      }
    }
    case 'set': {
      if (!Array.isArray(v.strokes)) return null
      const strokes: InkStroke[] = []
      for (const s of v.strokes) {
        if (!isRec(s) || !isTool(s.tool) || typeof s.color !== 'string') return null
        if (!Array.isArray(s.points) || !s.points.every(isNum)) return null
        strokes.push({ tool: s.tool, color: s.color, points: [...s.points] })
      }
      return { type: 'set', strokes }
    }
    default:
      return null
  }
}

function readNavAction(v: unknown): AudienceNavAction | null {
  if (v === 'next' || v === 'prev' || v === 'exit') return v
  if (isRec(v) && isRec(v.click) && isUnit(v.click.x) && isUnit(v.click.y))
    return { click: { x: v.click.x, y: v.click.y } }
  return null
}

/** a message the presenter sent, or null for anything else on the channel */
export function decodePresenterMessage(data: unknown): PresenterMessage | null {
  const m = envelopeFrom(data, 'presenter')
  if (!m) return null
  switch (m.kind) {
    case 'deck': {
      const bytes = m.bytes
      // by tag, not instanceof: a cloned buffer may come from another realm
      if (!isArrayBuffer(bytes) || !isNum(m.fitWidthPx) || m.fitWidthPx <= 0) return null
      const name = typeof m.name === 'string' ? m.name : ''
      return { kind: 'deck', bytes, fitWidthPx: m.fitWidthPx, name }
    }
    case 'sync': {
      const state = readSyncState(m.state)
      return state ? { kind: 'sync', state } : null
    }
    case 'ink': {
      const ev = readInkEvent(m.ev)
      return ev ? { kind: 'ink', ev } : null
    }
    case 'end':
      return { kind: 'end' }
    default:
      return null
  }
}

/** a message the audience window sent, or null for anything else on the channel */
export function decodeAudienceMessage(data: unknown): AudienceMessage | null {
  const m = envelopeFrom(data, 'audience')
  if (!m) return null
  if (m.kind === 'hello') return { kind: 'hello' }
  if (m.kind === 'nav') {
    const action = readNavAction(m.action)
    return action ? { kind: 'nav', action } : null
  }
  return null
}

// ── ink, as the audience must see it on arrival ─────────────────────────

/** The strokes on screen after an ink event (laser moves draw nothing that stays). */
export function applyInkEvent(strokes: readonly InkStroke[], ev: ShowInkEvent): InkStroke[] {
  switch (ev.type) {
    case 'clear':
      return []
    case 'set':
      return ev.strokes.map((s) => ({ ...s, points: [...s.points] }))
    case 'stroke-start':
      return [...strokes, { tool: ev.tool ?? 'pen', color: ev.color, points: [ev.x, ev.y] }]
    case 'stroke-move': {
      const last = strokes[strokes.length - 1]
      if (!last) return [...strokes]
      return [...strokes.slice(0, -1), { ...last, points: [...last.points, ev.x, ev.y] }]
    }
    default:
      return [...strokes]
  }
}

// ── the presenter's side ─────────────────────────────────────────────────

export type PresenterPhase = 'opening' | 'live' | 'blocked' | 'ended'

export interface PresenterLinkState {
  phase: PresenterPhase
  lastSync: ShowSyncState | null
  ink: InkStroke[]
}

export type PresenterLinkEvent =
  /** window.open's answer: a window, or none (the browser blocked the popup) */
  | { type: 'opened'; window: boolean }
  | { type: 'hello' }
  | { type: 'sync'; state: ShowSyncState }
  | { type: 'ink'; ev: ShowInkEvent }
  | { type: 'nav'; action: AudienceNavAction }
  /** the audience window was closed by its user */
  | { type: 'audience-closed' }
  /** the presenter left the show */
  | { type: 'end' }

export type PresenterEffect =
  | { type: 'post'; msg: Exclude<PresenterMessage, { kind: 'deck' }> }
  /** send the deck (bytes come from the back end, asynchronously) */
  | { type: 'send-deck' }
  /** hand the action to Presenter View */
  | { type: 'nav'; action: AudienceNavAction }
  | { type: 'close-window' }

export const INITIAL_PRESENTER_LINK: PresenterLinkState = {
  phase: 'opening',
  lastSync: null,
  ink: [],
}

export function reducePresenterLink(
  state: PresenterLinkState,
  ev: PresenterLinkEvent,
): { state: PresenterLinkState; effects: PresenterEffect[] } {
  if (state.phase === 'ended' || state.phase === 'blocked') {
    // a show that ended (or never got a window) talks to no one
    return { state, effects: [] }
  }
  switch (ev.type) {
    case 'opened':
      return ev.window
        ? { state, effects: [] }
        : { state: { ...state, phase: 'blocked' }, effects: [] }
    case 'hello': {
      // a reloaded audience window says hello again: it gets the whole picture again
      const effects: PresenterEffect[] = [{ type: 'send-deck' }]
      if (state.lastSync)
        effects.push({ type: 'post', msg: { kind: 'sync', state: state.lastSync } })
      effects.push({ type: 'post', msg: { kind: 'ink', ev: { type: 'set', strokes: state.ink } } })
      return { state: { ...state, phase: 'live' }, effects }
    }
    case 'sync':
      return {
        state: { ...state, lastSync: ev.state },
        effects:
          state.phase === 'live' ? [{ type: 'post', msg: { kind: 'sync', state: ev.state } }] : [],
      }
    case 'ink':
      return {
        state: { ...state, ink: applyInkEvent(state.ink, ev.ev) },
        effects: state.phase === 'live' ? [{ type: 'post', msg: { kind: 'ink', ev: ev.ev } }] : [],
      }
    case 'nav':
      return { state, effects: state.phase === 'live' ? [{ type: 'nav', action: ev.action }] : [] }
    case 'audience-closed':
      // closing the audience window ends the show, as Esc there does
      return {
        state: { ...state, phase: 'ended' },
        effects: [{ type: 'nav', action: 'exit' }, { type: 'close-window' }],
      }
    case 'end':
      return {
        state: { ...state, phase: 'ended' },
        effects: [{ type: 'post', msg: { kind: 'end' } }, { type: 'close-window' }],
      }
  }
}

// ── the audience's side ──────────────────────────────────────────────────

export type AudiencePhase = 'waiting' | 'loading' | 'showing' | 'ended'

export interface AudienceLinkState {
  phase: AudiencePhase
  lastSync: ShowSyncState | null
  ink: InkStroke[]
  /** decks received; an opened deck older than the newest is dropped */
  deckSeq: number
}

export type AudienceLinkEvent =
  | { type: 'start' }
  | { type: 'message'; msg: PresenterMessage }
  | { type: 'deck-opened'; seq: number }
  | { type: 'deck-failed'; seq: number }

export type AudienceEffect =
  | { type: 'post'; msg: AudienceMessage }
  | { type: 'open-deck'; seq: number; bytes: ArrayBuffer; fitWidthPx: number; name: string }
  /** a deck replaced the one on screen: the view reloads it */
  | { type: 'deck-replaced' }
  | { type: 'emit-sync'; state: ShowSyncState }
  | { type: 'emit-ink'; ev: ShowInkEvent }
  | { type: 'close' }

export const INITIAL_AUDIENCE_LINK: AudienceLinkState = {
  phase: 'waiting',
  lastSync: null,
  ink: [],
  deckSeq: 0,
}

export function reduceAudienceLink(
  state: AudienceLinkState,
  ev: AudienceLinkEvent,
): { state: AudienceLinkState; effects: AudienceEffect[] } {
  if (state.phase === 'ended') return { state, effects: [] }
  if (ev.type === 'start') return { state, effects: [{ type: 'post', msg: { kind: 'hello' } }] }
  if (ev.type === 'deck-opened') {
    if (ev.seq !== state.deckSeq) return { state, effects: [] }
    const replaced = state.phase === 'showing'
    return {
      state: { ...state, phase: 'showing' },
      effects: replaced ? [{ type: 'deck-replaced' }] : [],
    }
  }
  if (ev.type === 'deck-failed') {
    if (ev.seq !== state.deckSeq || state.phase === 'showing') return { state, effects: [] }
    return { state: { ...state, phase: 'waiting' }, effects: [] }
  }
  const { msg } = ev
  switch (msg.kind) {
    case 'deck': {
      const seq = state.deckSeq + 1
      return {
        state: {
          ...state,
          phase: state.phase === 'showing' ? 'showing' : 'loading',
          deckSeq: seq,
        },
        effects: [
          { type: 'open-deck', seq, bytes: msg.bytes, fitWidthPx: msg.fitWidthPx, name: msg.name },
        ],
      }
    }
    case 'sync':
      return {
        state: { ...state, lastSync: msg.state },
        effects: [{ type: 'emit-sync', state: msg.state }],
      }
    case 'ink':
      return {
        state: { ...state, ink: applyInkEvent(state.ink, msg.ev) },
        effects: [{ type: 'emit-ink', ev: msg.ev }],
      }
    case 'end':
      return { state: { ...state, phase: 'ended' }, effects: [{ type: 'close' }] }
  }
}

// ── screens (Window Management API) ──────────────────────────────────────

/** the part of a ScreenDetailed the show reads */
export interface ShowScreen {
  isPrimary: boolean
  availLeft: number
  availTop: number
  availWidth: number
  availHeight: number
}

/** A screen for the audience other than `avoid` (the presenter's), a non-primary one first. */
export function pickAudienceScreen<S extends ShowScreen>(
  screens: readonly S[],
  avoid: S | null | undefined,
): S | null {
  const others = screens.filter((s) => s !== avoid)
  return others.find((s) => !s.isPrimary) ?? others[0] ?? null
}

/** Where the audience window goes full screen: off the primary screen when there is another. */
export function audienceFullscreenScreen<S extends ShowScreen>(
  screens: readonly S[],
  current: S | null | undefined,
): S | null {
  if (current && !current.isPrimary) return current
  return pickAudienceScreen(screens, current) ?? current ?? null
}

// ── which line the two windows talk on ───────────────────────────────────

/**
 * The BroadcastChannel, or postMessage between the two windows. An editor
 * embedded in another site's page has its channels partitioned away from its
 * own top-level popup, so both sides listen on both lines and stay on the one
 * the first valid message came by; the other line is ignored from then on.
 */
export type ShowTransport = 'channel' | 'window'

export function chooseTransport(
  chosen: ShowTransport | null,
  via: ShowTransport,
): { accept: boolean; chosen: ShowTransport } {
  if (chosen && chosen !== via) return { accept: false, chosen }
  return { accept: true, chosen: via }
}
