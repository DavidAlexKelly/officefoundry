import { describe, expect, it } from 'vitest'
import type { ShowSyncState } from '../src/shared/ipc'
import {
  INITIAL_AUDIENCE_LINK,
  INITIAL_PRESENTER_LINK,
  SHOW_LINK_PROTOCOL,
  SHOW_LINK_VERSION,
  applyInkEvent,
  audienceFullscreenScreen,
  audienceSessionFrom,
  audienceUrl,
  chooseTransport,
  decodeAudienceMessage,
  decodePresenterMessage,
  encodeAudienceMessage,
  encodePresenterMessage,
  isShowSessionId,
  newShowSessionId,
  pickAudienceScreen,
  reduceAudienceLink,
  reducePresenterLink,
  showChannelName,
  type AudienceLinkEvent,
  type AudienceLinkState,
  type PresenterLinkEvent,
  type PresenterLinkState,
  type PresenterMessage,
} from '../src/shared/show-link'

const ID = '0123456789abcdef0123456789abcdef'
const SYNC: ShowSyncState = {
  idx: 2,
  played: 1,
  playing: false,
  fresh: true,
  ended: false,
  black: false,
  white: false,
  triggers: { t1: { played: 1, playing: true } },
}

/** a message as the other window receives it: structured-cloned */
const wire = <T>(msg: T): unknown => structuredClone(msg)

describe('session ids and URLs', () => {
  it('makes 128-bit hex ids', () => {
    const id = newShowSessionId((b) => b.fill(0xab))
    expect(id).toBe('ab'.repeat(16))
    expect(isShowSessionId(id)).toBe(true)
    expect(isShowSessionId('AB'.repeat(16))).toBe(false)
    expect(isShowSessionId('abc')).toBe(false)
    expect(isShowSessionId(42)).toBe(false)
  })

  it('names the channel after the session', () => {
    expect(showChannelName(ID)).toBe(`${SHOW_LINK_PROTOCOL}:${ID}`)
  })

  it('builds the audience URL from the page, dropping its query and hash', () => {
    expect(audienceUrl('https://app.example/slides/index.html?doc=1#x', ID)).toBe(
      `https://app.example/slides/index.html?audience=${ID}`,
    )
  })

  it('reads the session from the query only when it is well formed', () => {
    expect(audienceSessionFrom(`?audience=${ID}`)).toBe(ID)
    expect(audienceSessionFrom('?audience=nope')).toBeNull()
    expect(audienceSessionFrom('')).toBeNull()
  })
})

describe('messages', () => {
  it('round-trips every presenter message', () => {
    const bytes = new Uint8Array([80, 75, 3, 4]).buffer
    const msgs: PresenterMessage[] = [
      { kind: 'deck', bytes, fitWidthPx: 960, name: 'Deck.pptx' },
      { kind: 'sync', state: SYNC },
      { kind: 'ink', ev: { type: 'stroke-start', x: 0.1, y: 0.2, color: '#f00', tool: 'pen' } },
      { kind: 'ink', ev: { type: 'stroke-move', x: 0.3, y: 0.4 } },
      { kind: 'ink', ev: { type: 'laser', x: -1, y: -1 } },
      {
        kind: 'ink',
        ev: {
          type: 'set',
          strokes: [{ tool: 'highlighter', color: '#ff0', points: [0, 0, 1, 1] }],
        },
      },
      { kind: 'ink', ev: { type: 'clear' } },
      { kind: 'end' },
    ]
    for (const msg of msgs) {
      const decoded = decodePresenterMessage(wire(encodePresenterMessage(msg)))
      expect(decoded).toEqual(msg)
    }
  })

  it('round-trips every audience message', () => {
    for (const msg of [
      { kind: 'hello' },
      { kind: 'nav', action: 'next' },
      { kind: 'nav', action: 'prev' },
      { kind: 'nav', action: 'exit' },
      { kind: 'nav', action: { click: { x: 0.5, y: 0.25 } } },
    ] as const) {
      expect(decodeAudienceMessage(wire(encodeAudienceMessage(msg)))).toEqual(msg)
    }
  })

  it('stamps the protocol, version and sender', () => {
    expect(encodeAudienceMessage({ kind: 'hello' })).toEqual({
      proto: SHOW_LINK_PROTOCOL,
      v: SHOW_LINK_VERSION,
      from: 'audience',
      kind: 'hello',
    })
  })

  it('ignores its own side, other protocols and versions', () => {
    const hello = encodeAudienceMessage({ kind: 'hello' })
    expect(decodePresenterMessage(hello)).toBeNull()
    expect(decodeAudienceMessage(encodePresenterMessage({ kind: 'end' }))).toBeNull()
    expect(decodeAudienceMessage({ ...hello, proto: 'other' })).toBeNull()
    expect(decodeAudienceMessage({ ...hello, v: SHOW_LINK_VERSION + 1 })).toBeNull()
    expect(decodeAudienceMessage(null)).toBeNull()
    expect(decodeAudienceMessage('hello')).toBeNull()
  })

  it('refuses malformed payloads', () => {
    const p = (msg: Record<string, unknown>) =>
      decodePresenterMessage({
        proto: SHOW_LINK_PROTOCOL,
        v: SHOW_LINK_VERSION,
        from: 'presenter',
        ...msg,
      })
    expect(p({ kind: 'deck', bytes: 'PK', fitWidthPx: 960 })).toBeNull()
    expect(p({ kind: 'deck', bytes: new ArrayBuffer(1), fitWidthPx: 0 })).toBeNull()
    expect(p({ kind: 'sync', state: { ...SYNC, idx: -1 } })).toBeNull()
    expect(p({ kind: 'sync', state: { ...SYNC, idx: 1.5 } })).toBeNull()
    expect(p({ kind: 'sync', state: { ...SYNC, black: 'yes' } })).toBeNull()
    expect(p({ kind: 'sync', state: { ...SYNC, triggers: { a: { played: 'x' } } } })).toBeNull()
    expect(p({ kind: 'ink', ev: { type: 'stroke-start', x: 0, y: 0 } })).toBeNull()
    expect(
      p({ kind: 'ink', ev: { type: 'stroke-start', x: 0, y: 0, color: '#000', tool: 'brush' } }),
    ).toBeNull()
    expect(
      p({
        kind: 'ink',
        ev: { type: 'set', strokes: [{ tool: 'pen', color: '#000', points: ['a'] }] },
      }),
    ).toBeNull()
    expect(p({ kind: 'ink', ev: { type: 'paint' } })).toBeNull()
    expect(p({ kind: 'reload' })).toBeNull()
    const a = (msg: Record<string, unknown>) =>
      decodeAudienceMessage({
        proto: SHOW_LINK_PROTOCOL,
        v: SHOW_LINK_VERSION,
        from: 'audience',
        ...msg,
      })
    expect(a({ kind: 'nav', action: 'jump' })).toBeNull()
    expect(a({ kind: 'nav', action: { click: { x: 'a', y: 0 } } })).toBeNull()
    expect(a({ kind: 'nav', action: { click: { x: 50, y: 0 } } })).toBeNull()
  })

  it('keeps older presenters without the white flag', () => {
    const { white: _white, triggers: _triggers, ...old } = SYNC
    const decoded = decodePresenterMessage(encodePresenterMessage({ kind: 'sync', state: old }))
    expect(decoded).toEqual({ kind: 'sync', state: old })
  })
})

describe('applyInkEvent', () => {
  it('draws, extends, replaces and clears strokes', () => {
    let s = applyInkEvent([], { type: 'stroke-start', x: 0.1, y: 0.1, color: '#f00' })
    s = applyInkEvent(s, { type: 'stroke-move', x: 0.2, y: 0.3 })
    expect(s).toEqual([{ tool: 'pen', color: '#f00', points: [0.1, 0.1, 0.2, 0.3] }])
    expect(applyInkEvent(s, { type: 'laser', x: 0.5, y: 0.5 })).toEqual(s)
    expect(applyInkEvent([], { type: 'stroke-move', x: 0.2, y: 0.3 })).toEqual([])
    const set = [{ tool: 'highlighter' as const, color: '#ff0', points: [0, 0] }]
    expect(applyInkEvent(s, { type: 'set', strokes: set })).toEqual(set)
    expect(applyInkEvent(s, { type: 'clear' })).toEqual([])
  })
})

function runPresenter(
  events: PresenterLinkEvent[],
  from: PresenterLinkState = INITIAL_PRESENTER_LINK,
) {
  let state = from
  const effects = []
  for (const ev of events) {
    const r = reducePresenterLink(state, ev)
    state = r.state
    effects.push(...r.effects)
  }
  return { state, effects }
}

describe('presenter state machine', () => {
  it('stays quiet until the audience says hello, then sends deck, state and ink', () => {
    const before = runPresenter([
      { type: 'opened', window: true },
      { type: 'sync', state: SYNC },
      { type: 'ink', ev: { type: 'stroke-start', x: 0.1, y: 0.1, color: '#f00' } },
      { type: 'nav', action: 'next' },
    ])
    expect(before.state.phase).toBe('opening')
    expect(before.effects).toEqual([])
    const after = runPresenter([{ type: 'hello' }], before.state)
    expect(after.state.phase).toBe('live')
    expect(after.effects).toEqual([
      { type: 'send-deck' },
      { type: 'post', msg: { kind: 'sync', state: SYNC } },
      {
        type: 'post',
        msg: {
          kind: 'ink',
          ev: { type: 'set', strokes: [{ tool: 'pen', color: '#f00', points: [0.1, 0.1] }] },
        },
      },
    ])
  })

  it('forwards state and ink while live and hands navigation to the view', () => {
    const live = runPresenter([{ type: 'opened', window: true }, { type: 'hello' }]).state
    const r = runPresenter(
      [
        { type: 'sync', state: SYNC },
        { type: 'ink', ev: { type: 'clear' } },
        { type: 'nav', action: { click: { x: 0.5, y: 0.5 } } },
      ],
      live,
    )
    expect(r.effects).toEqual([
      { type: 'post', msg: { kind: 'sync', state: SYNC } },
      { type: 'post', msg: { kind: 'ink', ev: { type: 'clear' } } },
      { type: 'nav', action: { click: { x: 0.5, y: 0.5 } } },
    ])
    expect(r.state.lastSync).toEqual(SYNC)
  })

  it('answers a second hello (reloaded audience window) with everything again', () => {
    const live = runPresenter([
      { type: 'opened', window: true },
      { type: 'hello' },
      { type: 'sync', state: SYNC },
    ]).state
    const again = reducePresenterLink(live, { type: 'hello' })
    expect(again.effects[0]).toEqual({ type: 'send-deck' })
    expect(again.effects[1]).toEqual({ type: 'post', msg: { kind: 'sync', state: SYNC } })
  })

  it('ending the show tells the audience and closes its window, once', () => {
    const r = runPresenter([{ type: 'opened', window: true }, { type: 'hello' }, { type: 'end' }])
    expect(r.state.phase).toBe('ended')
    expect(r.effects.slice(-2)).toEqual([
      { type: 'post', msg: { kind: 'end' } },
      { type: 'close-window' },
    ])
    expect(reducePresenterLink(r.state, { type: 'end' }).effects).toEqual([])
    expect(reducePresenterLink(r.state, { type: 'sync', state: SYNC }).effects).toEqual([])
  })

  it('the audience window closing ends the show', () => {
    const r = runPresenter([
      { type: 'opened', window: true },
      { type: 'hello' },
      { type: 'audience-closed' },
    ])
    expect(r.state.phase).toBe('ended')
    expect(r.effects.slice(-2)).toEqual([{ type: 'nav', action: 'exit' }, { type: 'close-window' }])
  })

  it('a blocked popup leaves the show to this window', () => {
    const r = runPresenter([
      { type: 'opened', window: false },
      { type: 'hello' },
      { type: 'sync', state: SYNC },
    ])
    expect(r.state.phase).toBe('blocked')
    expect(r.effects).toEqual([])
  })
})

function runAudience(events: AudienceLinkEvent[], from: AudienceLinkState = INITIAL_AUDIENCE_LINK) {
  let state = from
  const effects = []
  for (const ev of events) {
    const r = reduceAudienceLink(state, ev)
    state = r.state
    effects.push(...r.effects)
  }
  return { state, effects }
}

describe('audience state machine', () => {
  const deck = { kind: 'deck' as const, bytes: new ArrayBuffer(4), fitWidthPx: 960, name: 'a.pptx' }

  it('says hello, opens the deck it is sent, then shows', () => {
    const r1 = runAudience([{ type: 'start' }, { type: 'message', msg: deck }])
    expect(r1.state.phase).toBe('loading')
    expect(r1.effects).toEqual([
      { type: 'post', msg: { kind: 'hello' } },
      { type: 'open-deck', seq: 1, bytes: deck.bytes, fitWidthPx: 960, name: 'a.pptx' },
    ])
    const r2 = runAudience([{ type: 'deck-opened', seq: 1 }], r1.state)
    expect(r2.state.phase).toBe('showing')
    expect(r2.effects).toEqual([])
  })

  it('keeps the last state and ink for a view that mounts later', () => {
    const r = runAudience([
      { type: 'message', msg: { kind: 'sync', state: SYNC } },
      {
        type: 'message',
        msg: { kind: 'ink', ev: { type: 'stroke-start', x: 0, y: 0, color: '#000' } },
      },
    ])
    expect(r.state.lastSync).toEqual(SYNC)
    expect(r.state.ink).toHaveLength(1)
    expect(r.effects.map((e) => e.type)).toEqual(['emit-sync', 'emit-ink'])
  })

  it('a newer deck wins over one still opening; a replaced deck reloads the view', () => {
    const r = runAudience([
      { type: 'message', msg: deck },
      { type: 'message', msg: deck },
      { type: 'deck-opened', seq: 1 },
    ])
    expect(r.state.phase).toBe('loading')
    const shown = runAudience([{ type: 'deck-opened', seq: 2 }], r.state)
    expect(shown.state.phase).toBe('showing')
    const replaced = runAudience(
      [
        { type: 'message', msg: deck },
        { type: 'deck-opened', seq: 3 },
      ],
      shown.state,
    )
    expect(replaced.state.phase).toBe('showing')
    expect(replaced.effects.at(-1)).toEqual({ type: 'deck-replaced' })
  })

  it('a deck that fails to open waits for another', () => {
    const r = runAudience([
      { type: 'message', msg: deck },
      { type: 'deck-failed', seq: 1 },
    ])
    expect(r.state.phase).toBe('waiting')
  })

  it('end closes the window and nothing after it counts', () => {
    const r = runAudience([{ type: 'message', msg: { kind: 'end' } }])
    expect(r.state.phase).toBe('ended')
    expect(r.effects).toEqual([{ type: 'close' }])
    expect(
      runAudience([{ type: 'start' }, { type: 'message', msg: deck }], r.state).effects,
    ).toEqual([])
  })
})

describe('screens', () => {
  const primary = { isPrimary: true, availLeft: 0, availTop: 0, availWidth: 1440, availHeight: 900 }
  const projector = {
    isPrimary: false,
    availLeft: 1440,
    availTop: 0,
    availWidth: 1920,
    availHeight: 1080,
  }
  const third = {
    isPrimary: false,
    availLeft: -1280,
    availTop: 0,
    availWidth: 1280,
    availHeight: 720,
  }

  it('puts the audience on a screen other than the presenter, non-primary first', () => {
    expect(pickAudienceScreen([primary, projector], primary)).toBe(projector)
    expect(pickAudienceScreen([primary, projector], projector)).toBe(primary)
    expect(pickAudienceScreen([projector, third, primary], third)).toBe(projector)
    expect(pickAudienceScreen([primary], primary)).toBeNull()
  })

  it('goes full screen off the primary screen when there is another', () => {
    expect(audienceFullscreenScreen([primary, projector], primary)).toBe(projector)
    expect(audienceFullscreenScreen([primary, projector], projector)).toBe(projector)
    expect(audienceFullscreenScreen([primary], primary)).toBe(primary)
    expect(audienceFullscreenScreen([], null)).toBeNull()
  })
})

describe('chooseTransport', () => {
  it('stays on the line the first message came by', () => {
    expect(chooseTransport(null, 'window')).toEqual({ accept: true, chosen: 'window' })
    expect(chooseTransport(null, 'channel')).toEqual({ accept: true, chosen: 'channel' })
    expect(chooseTransport('channel', 'channel')).toEqual({ accept: true, chosen: 'channel' })
    expect(chooseTransport('channel', 'window')).toEqual({ accept: false, chosen: 'channel' })
    expect(chooseTransport('window', 'channel')).toEqual({ accept: false, chosen: 'window' })
  })
})
