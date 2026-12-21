/** Export as HTML: one self-contained page that plays the deck and carries it. */
import { describe, expect, it } from 'vitest'
import { buildDeckHtml, deckFromHtml, DECK_HTML_TYPE } from '../src/main/deck-html'

const SVG = (text: string) =>
  `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 960 540"><text x="10" y="40">${text}</text></svg>`
const ZIP = new Uint8Array([0x50, 0x4b, 3, 4, 1, 2, 3, 250, 251, 252])

describe('deck HTML', () => {
  const html = buildDeckHtml({
    title: 'Q3 <Review>',
    pages: [{ svg: SVG('Welcome') }, { png: 'iVBORw0KGgo=' }],
    widthPx: 960,
    heightPx: 540,
    links: [[{ href: '#pg2', x: 0, y: 0, w: 0.5, h: 0.5 }], []],
    notes: ['Say hello\nthen go on', ''],
    deck: ZIP,
  })

  it('lays every slide out as its own section, text kept as text', () => {
    expect(html.startsWith('<!DOCTYPE html>')).toBe(true)
    expect(html).toContain('<title>Q3 &lt;Review&gt;</title>')
    expect(html.match(/<section class="slide"/g)).toHaveLength(2)
    expect(html).toContain('id="pg1"')
    expect(html).toContain('<text x="10" y="40">Welcome</text>')
    expect(html).toContain('src="data:image/png;base64,iVBORw0KGgo="')
    expect(html).toContain('aspect-ratio:1.7778')
  })

  it('keeps links and speaker notes', () => {
    expect(html).toContain('href="#pg2"')
    expect(html).toContain('<aside class="note">Say hello<br>then go on</aside>')
    expect(html).toContain('id="notes" type="button"')
  })

  it('loads nothing from the web', () => {
    expect(html).not.toMatch(/<(link|iframe)\b|src="https?:|url\(https?:/i)
  })

  it('carries the deck, and only a page made here gives one back', () => {
    expect(html).toContain(`type="${DECK_HTML_TYPE}"`)
    expect(deckFromHtml(html)).toEqual(ZIP)
    expect(deckFromHtml('<html><body><p>Hi</p></body></html>')).toBeNull()
    // the id alone is not enough: the element must be ours
    expect(deckFromHtml('<div id="genoffice-deck">UEsDBA==</div>')).toBeNull()
    // and what it holds must be a zip
    const notZip = html.replace(/(id="genoffice-deck">)[^<]+/, '$1aGVsbG8=')
    expect(deckFromHtml(notZip)).toBeNull()
  })

  it('leaves out notes controls and the deck when there are none', () => {
    const plain = buildDeckHtml({ title: 'T', pages: [{ svg: SVG('A') }], widthPx: 4, heightPx: 3 })
    expect(plain).not.toContain('id="notes" type="button"')
    expect(plain).not.toContain(DECK_HTML_TYPE)
    expect(plain).toContain('aspect-ratio:1.3333')
  })
})
