import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

const CONFIG = {
  kind: 'foundry',
  ontology: 'ri.ontology.main.ontology.1',
  objectType: 'OfficeDocument',
  properties: { file: 'file', name: 'name' },
  saveVersionAction: 'save-office-document-version',
  createDocumentAction: 'create-office-document',
}

function pageConfig(json: unknown): void {
  const el = document.createElement('script')
  el.type = 'application/json'
  el.id = 'genoffice-host'
  el.textContent = JSON.stringify(json)
  document.head.append(el)
}

beforeEach(() => vi.resetModules())
afterEach(() => {
  document.getElementById('genoffice-host')?.remove()
  delete window.GENOFFICE_HOST
  vi.unstubAllGlobals()
})

describe('installPageHost', () => {
  it('stays a local browser tab when the page names no host', async () => {
    const { installPageHost } = await import('../src/boot')
    const { getHost } = await import('../src/index')
    expect(installPageHost()).toBe('local')
    expect(getHost().kind).toBe('local')
  })

  it('installs the Foundry host from the page config, with no token under session auth', async () => {
    pageConfig(CONFIG)
    const fetchMock = vi.fn(
      async () => new Response(JSON.stringify({ username: 'ada' }), { status: 200 }),
    )
    vi.stubGlobal('fetch', fetchMock)
    const { installPageHost } = await import('../src/boot')
    const { getHost } = await import('../src/index')
    expect(installPageHost()).toBe('foundry')
    expect(getHost().kind).toBe('foundry')
    expect(await getHost().userName()).toBe('ada')
    const [url, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit]
    // same origin, and the session cookie authenticates
    expect(url).toBe('/api/v2/admin/users/getCurrent')
    expect(init.headers).not.toHaveProperty('Authorization')
  })

  it('refuses parent auth without a parent origin', async () => {
    window.GENOFFICE_HOST = { ...CONFIG, kind: 'foundry', auth: 'parent' }
    const error = vi.spyOn(console, 'error').mockImplementation(() => undefined)
    const { installPageHost } = await import('../src/boot')
    expect(installPageHost()).toBe('local')
    expect(error).toHaveBeenCalled()
  })

  it('asks only the configured parent origin for the bearer token', async () => {
    window.GENOFFICE_HOST = {
      ...CONFIG,
      kind: 'foundry',
      auth: 'parent',
      parentOrigin: 'https://stack.example',
    }
    const fakeParent = { postMessage: vi.fn() }
    vi.spyOn(window, 'parent', 'get').mockReturnValue(fakeParent as unknown as Window)
    const fetchMock = vi.fn(async () => new Response('{}', { status: 200 }))
    vi.stubGlobal('fetch', fetchMock)
    const { installPageHost } = await import('../src/boot')
    const { getHost } = await import('../src/index')
    installPageHost()
    const pending = getHost().userName()
    await vi.waitFor(() => expect(fakeParent.postMessage).toHaveBeenCalled())
    const [request, origin] = fakeParent.postMessage.mock.calls[0] as [{ id: string }, string]
    expect(origin).toBe('https://stack.example')
    // a reply from another origin is ignored
    window.dispatchEvent(
      new MessageEvent('message', {
        origin: 'https://evil.example',
        source: fakeParent as unknown as Window,
        data: { type: 'genoffice:token', id: request.id, token: 'stolen' },
      }),
    )
    window.dispatchEvent(
      new MessageEvent('message', {
        origin: 'https://stack.example',
        source: fakeParent as unknown as Window,
        data: { type: 'genoffice:token', id: request.id, token: 'tok' },
      }),
    )
    await pending
    const init = (fetchMock.mock.calls[0] as unknown as [string, RequestInit])[1]
    expect(init.headers).toMatchObject({ Authorization: 'Bearer tok' })
  })
})
