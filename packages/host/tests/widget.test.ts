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
  document.body.replaceChildren()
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
      parameterUpdates: { documentId: 'pk-7', fileName: 'Plan.docx', dirty: false, lastError: '' },
    })
  })

  /** objects by primary key; any other request is the File ▸ Open list */
  function ontologyFetch(objects: Record<string, string>) {
    return vi.fn(async (url: string, _init?: RequestInit) => {
      const content = /\/objects\/Doc\/([^/]+)\/attachments\/file\/content$/.exec(url)
      if (content) return new Response(new Uint8Array([7]))
      const one = /\/objects\/Doc\/([^/?]+)$/.exec(url)
      if (one && one[1] !== 'search')
        return new Response(JSON.stringify({ name: objects[decodeURIComponent(one[1]!)] }))
      return new Response(
        JSON.stringify({
          data: Object.entries(objects).map(([pk, name]) => ({ __primaryKey: pk, name })),
        }),
      )
    })
  }

  it("File ▸ Open lists the Foundry documents and keeps the chosen one's key", async () => {
    const fetchMock = ontologyFetch({
      'pk-1': 'Plan.docx',
      'pk-2': 'Budget.xlsx',
      'pk-3': 'Scan.pdf',
    })
    vi.stubGlobal('fetch', fetchMock)
    const { runtime, host } = await setup({ ...SETUP })
    await host.initialDocument('docs')
    const picked = host.pickDocument({ accept: ['.docx', '.pdf'], description: 'Word documents' })
    await vi.waitFor(() =>
      expect(document.querySelectorAll('.gx-docpick li[data-index]').length).toBe(2),
    )
    const names = [...document.querySelectorAll('.gx-docpick li[data-index] span')].map(
      (span) => span.textContent,
    )
    expect(names).toEqual(['Plan.docx', 'Scan.pdf'])
    const search = fetchMock.mock.calls.find(([url]) => url.endsWith('/objects/Doc/search'))!
    expect(JSON.parse(String(search[1]!.body))).toMatchObject({ select: ['name'], pageSize: 100 })
    ;(document.querySelectorAll('.gx-docpick li[data-index]')[1] as HTMLElement).click()
    ;(document.querySelector('.gx-docpick-primary') as HTMLButtonElement).click()
    const doc = await picked
    expect(doc).toMatchObject({ id: 'pk-3', name: 'Scan.pdf' })
    expect(document.querySelector('.gx-docpick')).toBeNull()
    // the editor puts it on screen: Workshop's documentId follows
    host.opened!({ id: doc!.id, name: doc!.name })
    expect(runtime.events().at(-1)).toMatchObject({
      eventId: 'documentLoaded',
      parameterUpdates: { documentId: 'pk-3', fileName: 'Scan.pdf' },
    })
  })

  it('File ▸ Open can still take a file from this computer, as a new document', async () => {
    vi.stubGlobal('fetch', ontologyFetch({}))
    const { host } = await setup({ ...SETUP })
    await host.initialDocument('docs')
    const picked = host.pickDocument({ accept: ['.docx'], description: 'Word documents' })
    await vi.waitFor(() => expect(document.querySelector('.gx-docpick')).not.toBeNull())
    const input = new Promise<HTMLInputElement>((resolve) => {
      const observer = new MutationObserver(() => {
        const found = document.querySelector<HTMLInputElement>('input[type=file]')
        if (found) {
          observer.disconnect()
          resolve(found)
        }
      })
      observer.observe(document.body, { childList: true, subtree: true })
    })
    const local = [...document.querySelectorAll<HTMLButtonElement>('.gx-docpick button')].find(
      (button) => button.textContent === 'From this computer…',
    )!
    local.click()
    const fileInput = await input
    Object.defineProperty(fileInput, 'files', {
      value: [new File([new Uint8Array([1])], 'Mine.docx')],
    })
    fileInput.dispatchEvent(new Event('change'))
    expect(await picked).toMatchObject({ id: '', name: 'Mine.docx' })
  })

  it('Open from Foundry lists only Foundry; Open from This Computer goes straight to the computer', async () => {
    const fetchMock = ontologyFetch({ 'pk-1': 'Plan.docx' })
    vi.stubGlobal('fetch', fetchMock)
    const { host } = await setup({ ...SETUP })
    await host.initialDocument('docs')
    const fromFoundry = host.pickDocument({
      accept: ['.docx'],
      description: 'Word documents',
      source: 'host',
    })
    await vi.waitFor(() =>
      expect(document.querySelector('.gx-docpick li[data-index]')).not.toBeNull(),
    )
    const buttons = [...document.querySelectorAll('.gx-docpick button')].map((b) => b.textContent)
    expect(buttons).not.toContain('From this computer…')
    expect(document.querySelector('.gx-docpick h2')?.textContent).toBe('Open from Foundry')
    ;(document.querySelector('.gx-docpick-primary') as HTMLButtonElement).click()
    expect(await fromFoundry).toMatchObject({ id: 'pk-1' })

    const searches = fetchMock.mock.calls.length
    const fromComputer = host.pickDocument({
      accept: ['.docx'],
      description: 'Word documents',
      source: 'local',
    })
    const input = await vi.waitFor(() => {
      const found = document.querySelector<HTMLInputElement>('input[type=file]')
      if (!found) throw new Error('no file input yet')
      return found
    })
    expect(document.querySelector('.gx-docpick')).toBeNull()
    Object.defineProperty(input, 'files', { value: [new File([new Uint8Array([1])], 'Mine.docx')] })
    input.dispatchEvent(new Event('change'))
    expect(await fromComputer).toMatchObject({ id: '', name: 'Mine.docx' })
    expect(fetchMock.mock.calls.length).toBe(searches)
  })

  it('opens a document chosen in Workshop later, in place', async () => {
    vi.stubGlobal('fetch', ontologyFetch({ 'pk-1': 'One.docx', 'pk-2': 'Two.docx' }))
    const { runtime, host } = await setup({ ...SETUP, documentId: 'pk-1' })
    const requests: string[] = []
    host.onOpenRequest!((doc) => {
      requests.push(doc.id)
      host.opened!({ id: doc.id, name: doc.name })
    })
    await host.initialDocument('docs')
    // Workshop echoing the key it was told about is not a request
    runtime.params({ ...SETUP, documentId: 'pk-1' })
    runtime.params({ ...SETUP, documentId: 'pk-2' })
    await vi.waitFor(() => expect(requests).toEqual(['pk-2']))
    expect(runtime.events().at(-1)).toMatchObject({
      eventId: 'documentLoaded',
      parameterUpdates: { documentId: 'pk-2', fileName: 'Two.docx' },
    })
    expect(runtime.sent.some((m) => m.type === 'widget.reload')).toBe(false)
  })

  it('asks before a document chosen in Workshop replaces unsaved work', async () => {
    vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout'] })
    vi.stubGlobal('fetch', ontologyFetch({ 'pk-1': 'One.docx', 'pk-2': 'Two.docx' }))
    const confirm = vi.fn(() => false)
    vi.stubGlobal('confirm', confirm)
    const { connectWidget } = await import('../src/widget')
    const { runtime, host } = await setup({ ...SETUP, documentId: 'pk-1' })
    const requests: string[] = []
    host.onOpenRequest!((doc) => requests.push(doc.id))
    await host.initialDocument('docs')
    connectWidget('docs')!.report({ dirty: true })
    runtime.params({ ...SETUP, documentId: 'pk-2' })
    await vi.waitFor(() => expect(confirm).toHaveBeenCalled())
    expect(requests).toEqual([])
    // Workshop's variable goes back to the document still on screen
    expect(runtime.events().at(-1)).toMatchObject({
      eventId: 'documentLoaded',
      parameterUpdates: { documentId: 'pk-1' },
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
