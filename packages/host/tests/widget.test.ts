import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

/** a stand-in for Foundry's widget runtime API */
function fakeRuntime() {
  const target = new EventTarget()
  const sent: Array<{ type: string; payload: any }> = []
  window.__PALANTIR_WIDGET_API__ = {
    sendMessage: (message) => sent.push(message as { type: string; payload: any }),
    addEventListener: (type, listener) => target.addEventListener(type, listener),
    removeEventListener: (type, listener) => target.removeEventListener(type, listener),
  }
  const params = (values: Record<string, unknown>) =>
    target.dispatchEvent(
      new CustomEvent('message', {
        detail: {
          type: 'host.update-parameters',
          payload: {
            parameters: Object.fromEntries(
              Object.entries(values).map(([id, value]) => [id, { type: 'loaded', value }]),
            ),
          },
        },
      }),
    )
  const events = () =>
    sent
      .filter((m) => m.type === 'widget.emit-event')
      .map((m) => m.payload as { eventId: string; parameterUpdates: Record<string, unknown> })
  return { sent, params, events }
}

const SETUP = {
  ontology: 'ont',
  objectType: 'Doc',
  fileProperty: 'file',
  nameProperty: 'name',
  saveVersionAction: 'save-doc',
  createDocumentAction: 'create-doc',
}

beforeEach(() => vi.resetModules())
afterEach(() => {
  delete window.__PALANTIR_WIDGET_API__
  vi.unstubAllGlobals()
  vi.useRealTimers()
})

describe('connectWidget', () => {
  it('is null outside the widget runtime', async () => {
    const { connectWidget, isWidgetRuntime } = await import('../src/widget')
    expect(isWidgetRuntime()).toBe(false)
    expect(connectWidget('docs')).toBeNull()
  })

  it('says it is ready and reads the parameters Workshop sends', async () => {
    const runtime = fakeRuntime()
    const { connectWidget } = await import('../src/widget')
    const bridge = connectWidget('sheets')!
    expect(bridge.widget).toBe('excel')
    expect(runtime.sent[0]).toEqual({ type: 'widget.ready', payload: { apiVersion: '1.0.0' } })
    runtime.params({ documentId: 'pk-1', readOnly: true })
    await bridge.whenParameters()
    expect(bridge.values).toMatchObject({ documentId: 'pk-1', readOnly: true })
  })

  it('reports changed state through the events that carry it, once', async () => {
    vi.useFakeTimers()
    const runtime = fakeRuntime()
    const { connectWidget } = await import('../src/widget')
    const bridge = connectWidget('docs')!
    bridge.report({ dirty: true, selectedText: 'hello', pageCount: 3, wordCount: 10 })
    bridge.report({ dirty: true })
    vi.advanceTimersByTime(300)
    const ids = runtime.events().map((e) => e.eventId)
    expect(ids.sort()).toEqual(['dirtyChanged', 'selectionChanged', 'statsChanged'])
    expect(runtime.events().find((e) => e.eventId === 'statsChanged')!.parameterUpdates).toEqual({
      pageCount: 3,
      wordCount: 10,
    })
    bridge.report({ dirty: true, pageCount: 3 })
    vi.advanceTimersByTime(300)
    expect(runtime.events()).toHaveLength(3)
  })

  it('runs the save handler when Workshop changes the save trigger, not on its first value', async () => {
    const runtime = fakeRuntime()
    const { connectWidget } = await import('../src/widget')
    const bridge = connectWidget('slides')!
    const save = vi.fn()
    bridge.onSaveRequest(save)
    runtime.params({ saveRequest: 4 })
    expect(save).not.toHaveBeenCalled()
    runtime.params({ saveRequest: 5 })
    expect(save).toHaveBeenCalledTimes(1)
  })
})

describe('createWidgetHost', () => {
  async function setup(values: Record<string, unknown>) {
    const runtime = fakeRuntime()
    const { connectWidget } = await import('../src/widget')
    const { createWidgetHost } = await import('../src/widget-host')
    const bridge = connectWidget('docs')!
    const host = createWidgetHost(bridge)
    runtime.params(values)
    return { runtime, host }
  }

  it('opens the document Workshop names, with the runtime token', async () => {
    const fetchMock = vi.fn(async (url: string, _init?: RequestInit) =>
      url.endsWith('/content')
        ? new Response(new Uint8Array([1, 2, 3]))
        : new Response(JSON.stringify({ name: 'Plan.docx' })),
    )
    vi.stubGlobal('fetch', fetchMock)
    const { runtime, host } = await setup({ ...SETUP, documentId: 'pk-7' })
    const doc = await host.initialDocument('docs')
    expect(doc).toMatchObject({ id: 'pk-7', name: 'Plan.docx' })
    expect(fetchMock.mock.calls[0]![0]).toBe(
      `${location.origin}/api/v2/ontologies/ont/objects/Doc/pk-7`,
    )
    const init = fetchMock.mock.calls[0]![1]!
    expect((init.headers as Record<string, string>).Authorization).toBe('Bearer widgets-auth')
    expect(runtime.events()[0]).toMatchObject({
      eventId: 'documentLoaded',
      parameterUpdates: { fileName: 'Plan.docx', dirty: false, lastError: '' },
    })
  })

  it('opens nothing and explains when the setup parameters are missing', async () => {
    const fetchMock = vi.fn()
    vi.stubGlobal('fetch', fetchMock)
    const { runtime, host } = await setup({ documentId: 'pk-7' })
    expect(await host.initialDocument('docs')).toBeNull()
    expect(fetchMock).not.toHaveBeenCalled()
    const result = await host.saveDocument({
      id: null,
      name: 'a.docx',
      bytes: new Uint8Array(),
      mime: 'x',
      mode: 'save',
    })
    expect(result.ok).toBe(false)
    expect(runtime.events().at(-1)!.eventId).toBe('saveFailed')
  })

  it('creates a new document and hands its key to Workshop', async () => {
    const fetchMock = vi.fn(async (url: string, _init?: RequestInit) =>
      url.includes('/attachments/upload')
        ? new Response(JSON.stringify({ rid: 'ri.att.1' }))
        : new Response(JSON.stringify({ edits: { addedObjects: [{ primaryKey: 'pk-new' }] } })),
    )
    vi.stubGlobal('fetch', fetchMock)
    const { runtime, host } = await setup({ ...SETUP })
    expect(await host.initialDocument('docs')).toBeNull()
    const result = await host.saveDocument({
      id: null,
      name: 'New.docx',
      bytes: new Uint8Array([1]),
      mime: 'x',
      mode: 'save',
    })
    expect(result).toMatchObject({ ok: true, id: 'pk-new' })
    expect(runtime.events().at(-1)).toMatchObject({
      eventId: 'documentCreated',
      parameterUpdates: { documentId: 'pk-new', fileName: 'New.docx', dirty: false },
    })
  })

  it('refuses to overwrite a read-only document', async () => {
    const fetchMock = vi.fn(async (url: string, _init?: RequestInit) =>
      url.endsWith('/content')
        ? new Response(new Uint8Array([1]))
        : new Response(JSON.stringify({ name: 'Plan.docx' })),
    )
    vi.stubGlobal('fetch', fetchMock)
    const { host } = await setup({ ...SETUP, documentId: 'pk-7', readOnly: true })
    expect((await host.initialDocument('docs'))?.readOnly).toBe(true)
    const calls = fetchMock.mock.calls.length
    const result = await host.saveDocument({
      id: 'pk-7',
      name: 'Plan.docx',
      bytes: new Uint8Array([1]),
      mime: 'x',
      mode: 'save',
    })
    expect(result.ok).toBe(false)
    expect(fetchMock.mock.calls.length).toBe(calls)
  })
})

describe('startWidgetRuntime', () => {
  it('replaces a storage the page may not use with one in memory', async () => {
    const original = Object.getOwnPropertyDescriptor(window, 'localStorage')
    Object.defineProperty(window, 'localStorage', {
      configurable: true,
      get() {
        throw new DOMException('denied', 'SecurityError')
      },
    })
    try {
      const { startWidgetRuntime } = await import('../src/widget-runtime')
      startWidgetRuntime('docs')
      window.localStorage.setItem('k', 'v')
      expect(window.localStorage.getItem('k')).toBe('v')
    } finally {
      if (original) Object.defineProperty(window, 'localStorage', original)
    }
  })
})
