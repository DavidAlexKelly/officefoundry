/** Slides from a web page: headings start slides, lists and paragraphs are body text. */
import { describe, expect, it } from 'vitest'
import { outlineKindFor, parseOutline, OUTLINE_EXTENSIONS } from '../src/shared/outline-import'

const PNG = 'data:image/png;base64,iVBORw0KGgo='
const html = (body: string) => parseOutline(`<html><body>${body}</body></html>`, 'html')

describe('web page outline', () => {
  it('reads .html and .htm as web pages', () => {
    expect(outlineKindFor('HTML')).toBe('html')
    expect(outlineKindFor('htm')).toBe('html')
    expect(OUTLINE_EXTENSIONS).toContain('html')
  })

  it('starts a slide at each top heading; deeper headings, lists and paragraphs nest under it', () => {
    expect(
      html(`<h1>Plan</h1><p>Why we are here</p>
        <ul><li>Goals<ul><li>Grow</li></ul></li><li>Risks</li></ul>
        <h2>Detail</h2><p>Under detail</p>
        <h1>Next</h1><ol><li>Ship</li></ol>`),
    ).toEqual([
      {
        title: 'Plan',
        bullets: [
          { level: 0, text: 'Why we are here' },
          { level: 0, text: 'Goals' },
          { level: 1, text: 'Grow' },
          { level: 0, text: 'Risks' },
          { level: 0, text: 'Detail' },
          { level: 1, text: 'Under detail' },
        ],
      },
      { title: 'Next', bullets: [{ level: 0, text: 'Ship' }] },
    ])
  })

  it('uses the top heading level the page has', () => {
    const slides = html('<h2>One</h2><h3>Sub</h3><h2>Two</h2>')
    expect(slides.map((s) => s.title)).toEqual(['One', 'Two'])
    expect(slides[0]!.bullets).toEqual([{ level: 0, text: 'Sub' }])
  })

  it('makes each paragraph a slide on a page without headings', () => {
    expect(html('<p>First</p><p>Second</p>').map((s) => s.title)).toEqual(['First', 'Second'])
  })

  it('reads table rows as lines and keeps pictures the page carries, never web ones', () => {
    const [slide] = html(
      `<h1>Data</h1><table><tr><th>Region</th><th>Sales</th></tr></table>
       <p><img src="${PNG}"></p><img src="https://example.com/x.png"><img src="${PNG}">`,
    )
    expect(slide!.bullets).toEqual([{ level: 0, text: 'Region · Sales' }])
    expect(slide!.pictures).toEqual([PNG])
  })

  it('leaves out what a page shows that is not content', () => {
    const slides = html(
      '<nav>Home | About</nav><script>x()</script><h1>Real</h1><form><button>Go</button></form>',
    )
    expect(slides).toEqual([{ title: 'Real', bullets: [] }])
  })
})

describe('slides from a web page with pictures', () => {
  // a real 2×1 PNG, so the picture keeps a 2:1 shape on the slide
  const WIDE =
    'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAYAAAD0In+KAAAAEUlEQVR42mP8z8DwHwQYGBgAKe4E/OXvxXIAAAAASUVORK5CYII='

  it('places a picture beside the body text, keeping its shape', async () => {
    const { createBlankPptx, openPptx } = await import('@genoffice/pptx-engine')
    const { runTxn } = await import('@genoffice/pptx-ops')
    const { insertOutlineSlides } = await import('../src/main/outline-slides')
    const opened = await openPptx(await createBlankPptx())
    const outline = [{ title: 'Chart', bullets: [{ level: 0, text: 'Up 4%' }], pictures: [WIDE] }]
    expect(insertOutlineSlides(opened, 1, outline, (ops) => runTxn(opened, { ops }).applied)).toBe(
      'ok',
    )
    const elements = opened.deck.slides[1]!.elements
    const picture = elements.find((el) => el.type === 'picture')
    expect(picture).toBeDefined()
    const { cx } = opened.deck.size
    const box = picture!.transform.offset
    expect(box.x).toBeGreaterThan(cx * 0.5)
    expect(Math.round(box.cx / box.cy)).toBe(2)
    // the body keeps to the left of it
    const body = elements.find((el) => el.type !== 'picture' && el !== elements[0])!
    expect(body.transform.offset.x + body.transform.offset.cx).toBeLessThanOrEqual(box.x)
  })
})

describe('pictures drawn from a page (renderPageVisuals)', () => {
  it('gives each one a slide titled by its caption, the caption left out of the text', () => {
    const slides = html(`<h1>Gradient styles</h1>
      <figure><img data-page-visual data-page-visual-title="1. Linear"
        data-page-visual-detail="Colours blending in one direction." src="${PNG}">
        <figcaption data-page-visual-caption><strong>1. Linear</strong> Colours blending in one direction.</figcaption></figure>
      <figure><img data-page-visual src="${PNG}"></figure>`)
    expect(slides).toEqual([
      { title: 'Gradient styles', bullets: [] },
      {
        title: '1. Linear',
        bullets: [{ level: 0, text: 'Colours blending in one direction.' }],
        pictures: [PNG],
        feature: true,
      },
      // unnamed: carries on under the title before it
      { title: '1. Linear', bullets: [], pictures: [PNG], feature: true },
    ])
  })
})
