import { describe, expect, it, vi } from 'vitest'
import {
  installLinkGuard,
  openSameOriginPopup,
  popupFeatures,
  safeExternalUrl,
  sameOriginPageUrl,
} from '../src/link-guard'

describe('safeExternalUrl', () => {
  it('keeps web and mail addresses only', () => {
    expect(safeExternalUrl('https://example.com/a')).toBe('https://example.com/a')
    expect(safeExternalUrl(' mailto:a@b.c ')).toBe('mailto:a@b.c')
    expect(safeExternalUrl('javascript:alert(1)')).toBeNull()
    expect(safeExternalUrl('data:text/html,x')).toBeNull()
    expect(safeExternalUrl('file:///etc/passwd')).toBeNull()
    expect(safeExternalUrl('//evil.example')).toBeNull()
    expect(safeExternalUrl(42)).toBeNull()
  })
})

const open = vi.fn()
window.open = open as unknown as typeof window.open
installLinkGuard()

describe('installLinkGuard', () => {
  const click = (attrs: Record<string, string>): boolean => {
    const a = document.createElement('a')
    for (const [k, v] of Object.entries(attrs)) a.setAttribute(k, v)
    a.textContent = 'x'
    document.body.append(a)
    const event = new MouseEvent('click', { bubbles: true, cancelable: true })
    a.dispatchEvent(event)
    a.remove()
    return event.defaultPrevented
  }

  it('never lets a link navigate the editor frame', () => {
    expect(click({ href: 'https://evil.example' })).toBe(true)
    expect(click({ href: '/elsewhere' })).toBe(true)
    expect(click({ href: 'https://evil.example', target: '_top' })).toBe(true)
    expect(click({ href: 'javascript:alert(1)', target: '_blank' })).toBe(true)
  })

  it('lets downloads, in-page jumps and new-tab web links through', () => {
    expect(click({ href: 'blob:x', download: 'a.pdf' })).toBe(false)
    expect(click({ href: '#section' })).toBe(false)
    expect(click({ href: 'https://example.com', target: '_blank' })).toBe(false)
  })

  it('opens only web and mail addresses, with no opener', () => {
    window.open('javascript:alert(1)')
    window.open('https://example.com', '_self')
    expect(open).toHaveBeenCalledTimes(1)
    expect(open).toHaveBeenCalledWith('https://example.com/', '_blank', 'noopener,noreferrer')
  })
})

describe('sameOriginPageUrl', () => {
  const base = 'https://app.example/slides/index.html'
  it('keeps pages of the same origin only', () => {
    expect(sameOriginPageUrl('?audience=ab', base)).toBe(
      'https://app.example/slides/index.html?audience=ab',
    )
    expect(sameOriginPageUrl('/other', base)).toBe('https://app.example/other')
    expect(sameOriginPageUrl('https://evil.example/', base)).toBeNull()
    expect(sameOriginPageUrl('//evil.example/x', base)).toBeNull()
    expect(sameOriginPageUrl('http://app.example/', base)).toBeNull()
    expect(sameOriginPageUrl('javascript:alert(1)', base)).toBeNull()
    expect(sameOriginPageUrl('data:text/html,x', base)).toBeNull()
    expect(sameOriginPageUrl(null, base)).toBeNull()
  })
})

describe('popupFeatures', () => {
  it('writes only popup geometry', () => {
    expect(popupFeatures()).toBe('popup')
    expect(
      popupFeatures({ left: 1920.4, top: 0, width: 1280, height: 720, fullscreen: true }),
    ).toBe('popup,left=1920,top=0,width=1280,height=720,fullscreen')
    expect(popupFeatures({ left: Number.NaN, width: Infinity })).toBe('popup')
  })
})

describe('openSameOriginPopup', () => {
  it('opens the app page in a popup through the native open, keeping the window', () => {
    const native = vi.fn(() => ({ closed: false }) as unknown as Window)
    window.open = native as unknown as typeof window.open
    // the guard captured the first window.open; reinstalling is a no-op
    installLinkGuard()
    const url = `${window.location.origin}/index.html?audience=ab`
    const opened = openSameOriginPopup('/index.html?audience=ab', { width: 800, height: 450 })
    // the guarded window.open is not the one used: the guard kept the native one
    expect(native).not.toHaveBeenCalled()
    expect(opened).toBeNull()
    expect(open).toHaveBeenLastCalledWith(url, '_blank', 'popup,width=800,height=450')
  })

  it('refuses other origins and schemes', () => {
    const before = open.mock.calls.length
    expect(openSameOriginPopup('https://evil.example/')).toBeNull()
    expect(openSameOriginPopup('javascript:alert(1)')).toBeNull()
    expect(open.mock.calls.length).toBe(before)
  })

  it('returns the window the browser opened', () => {
    const win = { closed: false } as unknown as Window
    open.mockReturnValueOnce(win)
    expect(openSameOriginPopup('/x')).toBe(win)
  })
})
