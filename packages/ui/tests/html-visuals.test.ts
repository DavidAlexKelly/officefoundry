/**
 * The pieces of renderPageVisuals that need no layout: the page's selectors
 * for html, body and :root name the wrappers that stand in for them, and
 * computed colours read as hex. Drawing itself needs a browser (e2e).
 */
import { describe, expect, it } from 'vitest'
import { hexOf, renderPageVisuals, rewriteSelector } from '../src/html-visuals'

describe('rewriteSelector', () => {
  it('points :root, html and body at the stand-ins', () => {
    expect(rewriteSelector(':root')).toBe('.pv-html')
    expect(rewriteSelector('html.dark body > main')).toBe('.pv-html.dark .pv-body > main')
    expect(rewriteSelector('body, header h1')).toBe('.pv-body, header h1')
    expect(rewriteSelector(':is(body) p')).toBe(':is(.pv-body) p')
  })

  it('leaves class names and other words alone', () => {
    expect(rewriteSelector('.body-text, #html, .tbody, tbody td')).toBe(
      '.body-text, #html, .tbody, tbody td',
    )
  })
})

describe('hexOf', () => {
  it('reads computed rgb() and rgba() colours', () => {
    expect(hexOf('rgb(13, 11, 16)')).toBe('#0d0b10')
    expect(hexOf('rgba(255, 255, 255, 0.5)')).toBe('#ffffff')
    expect(hexOf('transparent')).toBeNull()
  })
})

describe('renderPageVisuals', () => {
  it('returns a page without a style sheet unchanged', async () => {
    const html = '<html><body><h1>Plain</h1></body></html>'
    expect(await renderPageVisuals(html)).toEqual({ html, visuals: 0, pageColor: null })
  })
})
