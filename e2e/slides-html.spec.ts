/**
 * Web pages and PowerPoint:
 * - File ▸ Export as HTML writes one self-contained page that plays the deck
 *   (arrow keys move between slides) and carries the deck itself;
 * - opening that page in PowerPoint gives back the deck, as a new document;
 * - any other web page opens as slides from its outline: each top heading a
 *   slide, its lists and paragraphs the body, pictures the page carries placed.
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
