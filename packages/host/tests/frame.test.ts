import { afterEach, describe, expect, it, vi } from 'vitest'
import { fromPeer, peerTarget, serveFrameHost } from '../src/frame'
import type { OfficeHost } from '../src/types'

const REQUEST = 'genoffice:frame-host'

/** pretend this page has the origin `origin` (self.origin: "null" when opaque) */
function withOrigin(origin: string) {
  Object.defineProperty(window, 'origin', { configurable: true, get: () => origin })
}

afterEach(() => {
  delete (window as { origin?: string }).origin
  document.body.innerHTML = ''
})

function frameWindow(): Window {
  const iframe = document.createElement('iframe')
  document.body.appendChild(iframe)
  return iframe.contentWindow!
}

function hostAnswering(name: string): OfficeHost {
  return { userName: () => Promise.resolve(name) } as unknown as OfficeHost
}

function request(source: Window, origin: string) {
  window.dispatchEvent(
    new MessageEvent('message', {
      source,
      origin,
      data: { type: REQUEST, id: 7, method: 'userName', args: [] },
    }),
  )
}

describe('frame messaging origins', () => {
  it("addresses the page's own origin, and hears only it", () => {
    withOrigin('https://foundry.example')
    expect(peerTarget()).toBe('https://foundry.example')
    expect(fromPeer(new MessageEvent('message', { origin: 'https://foundry.example' }))).toBe(true)
    expect(fromPeer(new MessageEvent('message', { origin: 'https://elsewhere.example' }))).toBe(
      false,
    )
  })

  it('addresses "*" from an opaque origin, and hears only other opaque pages', () => {
    withOrigin('null')
    expect(peerTarget()).toBe('*')
    expect(fromPeer(new MessageEvent('message', { origin: 'null' }))).toBe(true)
    expect(fromPeer(new MessageEvent('message', { origin: 'https://foundry.example' }))).toBe(false)
  })
})

describe('serveFrameHost', () => {
  it("answers the frame's request on the host, addressed to the page's origin", async () => {
    withOrigin('https://foundry.example')
    const frame = frameWindow()
    const post = vi.spyOn(frame, 'postMessage').mockImplementation(() => {})
    const stop = serveFrameHost(
      () => frame,
      () => hostAnswering('Ada'),
    )
    request(frame, 'https://foundry.example')
    await vi.waitFor(() => expect(post).toHaveBeenCalled())
    expect(post).toHaveBeenCalledWith(
      { type: 'genoffice:frame-host-reply', id: 7, ok: true, value: 'Ada' },
      'https://foundry.example',
    )
    stop()
  })

  it('answers with "*" when both pages are opaque (Foundry widget frame)', async () => {
    withOrigin('null')
    const frame = frameWindow()
    const post = vi.spyOn(frame, 'postMessage').mockImplementation(() => {})
    const stop = serveFrameHost(
      () => frame,
      () => hostAnswering('Ada'),
    )
    request(frame, 'null')
    await vi.waitFor(() => expect(post).toHaveBeenCalled())
    expect(post.mock.calls[0]![1]).toBe('*')
    stop()
  })

  it('ignores another window and another origin', async () => {
    withOrigin('https://foundry.example')
    const frame = frameWindow()
    const other = frameWindow()
    const post = vi.spyOn(frame, 'postMessage').mockImplementation(() => {})
    const stop = serveFrameHost(
      () => frame,
      () => hostAnswering('Ada'),
    )
    request(other, 'https://foundry.example')
    request(frame, 'https://elsewhere.example')
    await new Promise((resolve) => setTimeout(resolve, 20))
    expect(post).not.toHaveBeenCalled()
    stop()
  })
})
