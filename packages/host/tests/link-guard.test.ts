import { describe, expect, it, vi } from 'vitest'
import { installLinkGuard, safeExternalUrl } from '../src/link-guard'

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

describe('installLinkGuard', () => {
  const open = vi.fn()
  window.open = open as unknown as typeof window.open
  installLinkGuard()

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
