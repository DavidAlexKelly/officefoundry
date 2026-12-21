/**
 * Web pages and PowerPoint:
 * - File ▸ Export as HTML writes one self-contained page that plays the deck
 *   (arrow keys move between slides) and carries the deck itself;
 * - opening that page in PowerPoint gives back the deck, as a new document;
 * - any other web page opens as slides from its outline: each top heading a
 *   slide, its lists and paragraphs the body, pictures the page carries placed;
 *   what the page's style sheet draws (gradients, painted panels) comes as
 *   pictures, each a slide titled by its caption;
 * - a page written as slides (`<section data-slide>`) keeps its layout, as
 *   text boxes, shapes with their fills, pictures, background and notes.
 */
import { test, expect } from '@playwright/test'
import { copyFileSync, existsSync, mkdtempSync, readFileSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { pathToFileURL } from 'node:url'
import { launchShell, closeAndSaveVideo, ROOT } from './helpers'

const PNG_1PX =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='

test('a web page opens in PowerPoint as slides from its outline', async () => {
  test.setTimeout(120_000)
  const dir = mkdtempSync(join(tmpdir(), 'genoffice-slides-html-'))
  const page1 = join(dir, 'plan.html')
  writeFileSync(
    page1,
    `<!DOCTYPE html><html><body>
      <h1>Plan</h1><ul><li>Goals</li><li>Risks</li></ul>
      <h1>Numbers</h1><p>Up 4%</p><img src="data:image/png;base64,${PNG_1PX}">
      <h1>Next steps</h1><ol><li>Ship</li></ol>
    </body></html>`,
  )
  const launched = await launchShell({ openFile: page1, app: 'slides' })
  try {
    const { page } = launched
    await expect(page).toHaveTitle(/plan\.pptx/, { timeout: 60_000 })
    await expect(page.getByText('Slide 1 of 3')).toBeVisible()
  } finally {
    await closeAndSaveVideo(launched, 'slides-open-html')
  }
})

/** a page that is mostly styling: what the style sheet draws comes as pictures */
export const STYLED_PAGE = `<!DOCTYPE html><html><head><title>Styles</title><style>
  :root { --base: #7a0fc0; --deep: #14051f }
  body { margin: 0; background: #0d0b10; color: #ece8f0; font: 14px system-ui, sans-serif }
  main { display: grid; grid-template-columns: repeat(2, 1fr); gap: 20px; padding: 24px }
  figure { margin: 0 }
  .tile { position: relative; height: 200px; border-radius: 14px; overflow: hidden; background: var(--deep) }
  .linear { background: linear-gradient(135deg, #3f2fd0, var(--base), #c03fd0) }
  .blobs i { position: absolute; width: 60%; aspect-ratio: 1; border-radius: 50%; filter: blur(30px); background: var(--base) }
  figcaption strong { display: block }
</style></head><body>
  <h1>Gradient styles</h1>
  <main>
    <figure><div class="tile linear"></div>
      <figcaption><strong>1. Linear</strong><span>Colours blending in one direction.</span></figcaption></figure>
    <figure><div class="tile blobs"><i></i></div>
      <figcaption><strong>2. Blobs</strong><span>Blurred shapes on a dark panel.</span></figcaption></figure>
  </main>
  <script>document.title = 'script ran'</script>
</body></html>`

test('a styled page: each block its style sheet draws becomes a slide of its own', async () => {
  test.setTimeout(120_000)
  const dir = mkdtempSync(join(tmpdir(), 'genoffice-slides-html-'))
  const file = join(dir, 'styles.html')
  writeFileSync(file, STYLED_PAGE)
  const launched = await launchShell({ openFile: file, app: 'slides' })
  try {
    const { page } = launched
    await expect(page).toHaveTitle(/styles\.pptx/, { timeout: 60_000 })
    // the page's title slide, then one slide per drawn block
    await expect(page.getByText('Slide 1 of 3')).toBeVisible()
    // the slides as the deck has them: title and caption text, and a picture
    const slides = await page.evaluate(async () =>
      ((await window.slidesApi.getRenderSlides()) ?? []).map((slide) => ({
        text: slide.nodes
          .flatMap((n) => ('text' in n && n.text ? n.text.lines : []))
          .map((l) => l.runs.map((r) => r.text).join(''))
          .join(' | '),
        pictures: slide.nodes.filter((n) => n.type === 'picture').length,
      })),
    )
    expect(slides).toEqual([
      { text: 'Gradient styles', pictures: 0 },
      { text: '1. Linear | Colours blending in one direction.', pictures: 1 },
      { text: '2. Blobs | Blurred shapes on a dark panel.', pictures: 1 },
    ])
    // the page's script never ran
    await expect(page).toHaveTitle(/styles\.pptx/)
  } finally {
    await closeAndSaveVideo(launched, 'slides-open-styled-html')
  }
})

/** a page written as slides (see docs/ai-html.md) */
export const SLIDES_PAGE = `<!DOCTYPE html><html><head><title>Q3 Review</title><style>
  body { margin: 0; font-family: Inter, system-ui, sans-serif; color: #f4f4f8; background: #0b1020 }
  section[data-slide] { padding: 64px 80px; background: linear-gradient(135deg, #0b1020, #1d2b64) }
  h1 { font-size: 64px; margin: 0 0 16px; font-weight: 800 }
  .kicker { text-transform: uppercase; letter-spacing: .2em; color: #8fb3ff; font-size: 18px; font-weight: 600 }
  p.lead { font-size: 26px; color: #c9d3ee; max-width: 760px; line-height: 1.4 }
  .cards { display: flex; gap: 24px; margin-top: 40px }
  .card { flex: 1; background: #ffffff14; border: 1px solid #ffffff30; border-radius: 16px; padding: 24px }
  .card b { display: block; font-size: 44px; color: #fff }
  .card span { font-size: 18px; color: #aab6d8 }
  .accent { border-left: 6px solid #ff7a59; background: #1a2140; padding: 20px 24px; margin-top: 32px; font-size: 22px }
  .pill { display: inline-block; background: linear-gradient(90deg, #ff7a59, #ffb347); color: #1a1a1a; border-radius: 999px; padding: 8px 20px; font-weight: 700; margin-top: 24px }
  .glow { position: absolute; right: -80px; top: -80px; width: 360px; height: 360px; border-radius: 50%; background: #5b7cff; filter: blur(60px); opacity: .6 }
  ul.points { font-size: 26px; line-height: 1.5; margin-top: 24px }
  section.light { background: #fafafa; color: #1b1b1f }
</style></head><body>
<section data-slide>
  <div class="glow"></div>
  <div class="kicker">Quarterly review</div>
  <h1>Q3 at a glance</h1>
  <p class="lead">Revenue grew faster than plan while costs held flat, so margin <em>expanded</em> for the third quarter running.</p>
  <span class="pill">On track</span>
  <aside class="notes"><p>Open with the margin story.</p><p>Pause for questions.</p></aside>
</section>
<section data-slide>
  <h1>Key numbers</h1>
  <div class="cards">
    <div class="card"><b>$4.2M</b><span>Revenue, up 18%</span></div>
    <div class="card"><b>31%</b><span>Operating margin</span></div>
    <div class="card"><b>1,240</b><span>New customers</span></div>
  </div>
  <div class="accent">Churn fell to <strong>2.1%</strong>, the lowest on record.</div>
</section>
<section data-slide class="light">
  <h1>Next quarter</h1>
  <ul class="points"><li>Launch the self-serve plan</li><li>Hire two account managers</li><li>Cut onboarding time in half</li></ul>
  <ol><li>First</li><li>Second</li></ol>
</section>
</body></html>`

test('a page written as slides keeps its layout as PowerPoint objects', async () => {
  test.setTimeout(120_000)
  const dir = mkdtempSync(join(tmpdir(), 'genoffice-slides-html-'))
  const file = join(dir, 'review.html')
  writeFileSync(file, SLIDES_PAGE)
  const launched = await launchShell({ openFile: file, app: 'slides' })
  try {
    const { page } = launched
    await expect(page).toHaveTitle(/review\.pptx/, { timeout: 60_000 })
    await expect(page.getByText('Slide 1 of 3')).toBeVisible()
    const slides = await page.evaluate(async () =>
      ((await window.slidesApi.getRenderSlides()) ?? []).map((slide) => ({
        texts: slide.nodes
          .map((n) =>
            ('text' in n && n.text ? n.text.lines : [])
              .map((l) => l.runs.map((r) => r.text).join(''))
              .join(' '),
          )
          .filter(Boolean),
        shapes: slide.nodes.filter((n) => n.type === 'shape').length,
        pictures: slide.nodes.filter((n) => n.type === 'picture').length,
      })),
    )
    // text is text, in its own boxes: the kicker set in capitals as the page shows it
    expect(slides[0]!.texts.slice(0, 2)).toEqual(['QUARTERLY REVIEW', 'Q3 at a glance'])
    expect(slides[0]!.texts).toContain('On track')
    // the blurred glow is a picture; the gradient pill a shape holding its label
    expect(slides[0]!.pictures).toBe(1)
    expect(slides[0]!.shapes).toBe(1)
    // three cards, the callout and its accent bar are shapes; nothing drawn as a picture
    expect(slides[1]!.pictures).toBe(0)
    expect(slides[1]!.shapes).toBe(5)
    expect(slides[1]!.texts).toEqual(
      expect.arrayContaining([
        '$4.2M',
        'Operating margin',
        'Churn fell to 2.1%, the lowest on record.',
      ]),
    )
    expect(slides[2]!.texts).toHaveLength(3)
    // the speaker notes
    await expect(page.getByText('Open with the margin story.')).toBeVisible()
  } finally {
    await closeAndSaveVideo(launched, 'slides-open-slides-html')
  }
})

test('Export as HTML plays the deck in a browser and opens back as the deck', async () => {
  test.setTimeout(180_000)
  const dir = mkdtempSync(join(tmpdir(), 'genoffice-slides-html-'))
  const deck = join(dir, 'business.pptx')
  copyFileSync(join(ROOT, 'packages/pptx-engine/tests/fixtures/01_standard_business.pptx'), deck)
  const exported = join(dir, 'business.html')

  let launched = await launchShell({ openFile: deck })
  let total: number
  try {
    const { page } = launched
    const counter = page.getByText(/^Slide 1 of \d+$/)
    await expect(counter).toBeVisible({ timeout: 60_000 })
    total = Number(/of (\d+)/.exec((await counter.textContent()) ?? '')![1])
    await page.getByRole('button', { name: 'File', exact: true }).click()
    await page.getByRole('button', { name: 'Export as HTML…' }).click()
    await expect.poll(() => existsSync(exported), { timeout: 60_000 }).toBe(true)

    const html = readFileSync(exported, 'utf8')
    expect(html.match(/<section class="slide"/g)).toHaveLength(total)
    expect(html).toContain('id="genoffice-deck"')
    // the slides' text is text, not pictures of it
    expect(html).toMatch(/<text[\s>]/)

    // the page plays the deck by itself
    const viewer = await page.context().newPage()
    await viewer.goto(pathToFileURL(exported).href)
    await expect(viewer.locator('#count')).toHaveText(`1 / ${total}`)
    await expect(viewer.locator('#pg1')).toBeVisible()
    await viewer.keyboard.press('ArrowRight')
    await expect(viewer.locator('#count')).toHaveText(`2 / ${total}`)
    await expect(viewer.locator('#pg1')).toBeHidden()
    await expect(viewer.locator('#pg2')).toBeVisible()
    await viewer.keyboard.press('End')
    await expect(viewer.locator('#count')).toHaveText(`${total} / ${total}`)
    await viewer.close()
  } finally {
    await closeAndSaveVideo(launched, 'slides-export-html')
  }

  // opening the page gives back the deck: every slide, as a new document
  launched = await launchShell({ openFile: exported, app: 'slides' })
  try {
    const { page } = launched
    await expect(page).toHaveTitle(/business\.pptx/, { timeout: 60_000 })
    await expect(page.getByText(`Slide 1 of ${total}`)).toBeVisible()
  } finally {
    await closeAndSaveVideo(launched, 'slides-open-exported-html')
  }
})
