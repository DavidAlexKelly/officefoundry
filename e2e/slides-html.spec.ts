/**
 * Web pages and PowerPoint:
 * - File ▸ Export as HTML writes one self-contained page that plays the deck
 *   (arrow keys move between slides) and carries the deck itself;
 * - opening that page in PowerPoint gives back the deck, as a new document;
 * - any other web page opens as slides from its outline: each top heading a
 *   slide, its lists and paragraphs the body, pictures the page carries placed;
 *   what the page's style sheet draws (gradients, painted panels) comes as
 *   pictures, each a slide titled by its caption.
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
