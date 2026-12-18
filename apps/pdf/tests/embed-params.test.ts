import { afterEach, describe, expect, it } from 'vitest'
import { EMBED_META_NAME, embedParam } from '../src/shared/embed'

afterEach(() => {
  document.head.innerHTML = ''
  window.history.replaceState(null, '', '/')
})

describe('what Word tells its PDF frame', () => {
  it("is read from the frame's address", () => {
    window.history.replaceState(null, '', '/pdf/index.html?host=foundry&theme=dark')
    expect(embedParam('host')).toBe('foundry')
    expect(embedParam('theme')).toBe('dark')
  })

  it('is read from the embed meta of a document Word wrote (no address of its own)', () => {
    const meta = document.createElement('meta')
    meta.name = EMBED_META_NAME
    meta.content = 'host=foundry&theme=system'
    document.head.appendChild(meta)
    expect(embedParam('host')).toBe('foundry')
    expect(embedParam('theme')).toBe('system')
  })

  it('is nothing on a page of its own', () => {
    expect(embedParam('host')).toBeNull()
  })
})
