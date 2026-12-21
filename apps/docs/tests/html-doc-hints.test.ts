/** A web page written for Word: page setup, header/footer, contents, breaks and styles. */
import { describe, expect, it } from 'vitest'
import {
  applyDocHints,
  cssLengthTwips,
  pageSetupOf,
  TOC_MARK,
} from '../src/renderer/html-doc-hints'
import { prepareHtmlForImport } from '../src/renderer/html-import'

const body = (html: string) => new DOMParser().parseFromString(html, 'text/html').body
const para = (el: Element | null) => JSON.parse(el?.getAttribute('data-para') ?? '{}')

describe('CSS lengths in twips', () => {
  it('reads the print units', () => {
    expect(cssLengthTwips('1in')).toBe(1440)
    expect(cssLengthTwips('2.54cm')).toBe(1440)
    expect(cssLengthTwips('12pt')).toBe(240)
    expect(cssLengthTwips('96px')).toBe(1440)
    expect(cssLengthTwips('0')).toBe(0)
    expect(cssLengthTwips('12')).toBeNull()
    expect(cssLengthTwips('auto')).toBeNull()
  })
})

describe('@page', () => {
  it('gives the paper and the margins', () => {
    const page = pageSetupOf('<style>@page { size: A4 landscape; margin: 2cm 1in }</style>')
    expect(page?.landscape).toBe(true)
    expect(page?.widthTw).toBeGreaterThan(page!.heightTw!)
    expect(page?.margins).toEqual({ top: 1134, right: 1440, bottom: 1134, left: 1440 })
  })
  it('is absent from a page without one', () => {
    expect(pageSetupOf('<style>p { color: red }</style>')).toBeUndefined()
  })
})

describe('document hints', () => {
  it('takes the header, footer and contents out of the text', () => {
    const b = body(
      '<header data-doc-header>Acme</header><footer data-doc-footer>Page {PAGE}</footer>' +
        '<nav data-toc></nav><h1>One</h1>',
    )
    const extras = applyDocHints(b)
    expect(extras).toEqual({ header: 'Acme', footer: 'Page {PAGE}', toc: true })
    expect(b.querySelector('header, footer, nav')).toBeNull()
    expect(b.querySelector('p')?.textContent).toBe(TOC_MARK)
  })

  it('breaks pages before, after and between blocks', () => {
    const b = body(
      '<h1>A</h1><h1 style="break-before: page">B</h1>' +
        '<p style="page-break-after: always">C</p><p>D</p>' +
        '<div data-page-break></div><section><h2>E</h2></section>',
    )
    applyDocHints(b)
    const [, h1b] = b.querySelectorAll('h1')
    expect(para(h1b).pageBreakBefore).toBe(true)
    expect(para(b.querySelectorAll('p')[1]!).pageBreakBefore).toBe(true)
    expect(para(b.querySelector('h2')).pageBreakBefore).toBe(true)
    expect(b.querySelector('[data-page-break]')).toBeNull()
  })

  it('gives paragraphs their named style and formatting', () => {
    const b = body(
      '<p data-style="Intense Quote" style="text-align: center; margin-left: 0.5in; background-color: #eef3ff">Q</p>' +
        '<div data-style="Quote"><p>R</p></div><blockquote data-style="Quote">S</blockquote>',
    )
    applyDocHints(b)
    const [q, r] = b.querySelectorAll('p')
    expect(para(q)).toEqual({
      styleId: 'IntenseQuote',
      align: 'center',
      indentLeft: 720,
      shadingFill: 'EEF3FF',
    })
    expect(para(r).styleId).toBe('Quote')
    // bare text in a block becomes a paragraph, which takes the style
    expect(para(b.querySelector('blockquote p')).styleId).toBe('Quote')
  })

  it('runs before the page is made inert (a contents <nav> is otherwise dropped)', () => {
    const { html, extras } = prepareHtmlForImport('<body><nav data-toc></nav><h1>A</h1></body>')
    expect(extras.toc).toBe(true)
    expect(html).toContain(TOC_MARK)
  })
})
