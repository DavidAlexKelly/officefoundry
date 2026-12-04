/**
 * Presenter View in two browser windows: the presenter's page opens the
 * audience show as a popup of the app's own page (`?audience=<session>`),
 * sends it the deck, and the two windows stay on the same slide until the
 * show ends from either side.
 */
import { test, expect, type Page } from '@playwright/test'
import { copyFile, mkdtemp } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { launchShell, closeAndSaveVideo } from './helpers'

const FIXTURE = resolve(
  __dirname,
  '../packages/pptx-engine/tests/fixtures/01_standard_business.pptx',
)

async function openPresenterView(page: Page): Promise<Page> {
  await page.locator('.mb-top', { hasText: 'Slide Show' }).click()
  const popup = page.context().waitForEvent('page')
  await page.locator('.mb-menu .mb-item', { hasText: 'Presenter View' }).first().click()
  return popup
}

test('Presenter View shows the slides in a second window and both windows follow each other', async () => {
  test.setTimeout(180_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-presenter-'))
  const deck = join(dir, 'deck.pptx')
  await copyFile(FIXTURE, deck)

  const launched = await launchShell({ openFile: deck })
  try {
    const { page } = launched
    await expect(page.locator('.mb-bar')).toBeVisible({ timeout: 60_000 })
    await expect(page.locator('.thumb').first()).toBeVisible({ timeout: 60_000 })

    const audience = await openPresenterView(page)
    expect(new URL(audience.url()).searchParams.get('audience')).toMatch(/^[0-9a-f]{32}$/)
    // the audience window gets the deck from the presenter and shows it
    await expect(audience.locator('.ss-stagebox')).toBeVisible({ timeout: 60_000 })
    await expect(page.locator('.pv-stagebox')).toBeVisible()

    const label = page.locator('.pv-nav-label')
    const total = await label.textContent()
    const count = Number(total?.match(/of (\d+)/)?.[1])
    expect(count).toBeGreaterThan(1)

    // the presenter moves on: so does the audience window
    const before = await audience.locator('.ss-stagebox').screenshot()
    await page.keyboard.press('ArrowRight')
    await expect(label).toHaveText(`Slide 2 of ${count}`)
    await expect
      .poll(async () => Buffer.compare(await audience.locator('.ss-stagebox').screenshot(), before))
      .not.toBe(0)

    // a key in the audience window moves the presenter back
    await audience.locator('body').press('ArrowLeft')
    await expect(label).toHaveText(`Slide 1 of ${count}`)

    // Esc in the presenter ends the show and closes the audience window
    await page.locator('.pv-stagebox').click()
    await page.keyboard.press('Escape')
    await audience.waitForEvent('close', { timeout: 15_000 })
    await expect(page.locator('.pv-stagebox')).toHaveCount(0)
  } finally {
    await closeAndSaveVideo(launched, 'slides-presenter-two-windows')
  }
})

test('closing the audience window ends Presenter View', async () => {
  test.setTimeout(180_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-presenter-'))
  const deck = join(dir, 'deck.pptx')
  await copyFile(FIXTURE, deck)

  const launched = await launchShell({ openFile: deck })
  try {
    const { page } = launched
    await expect(page.locator('.mb-bar')).toBeVisible({ timeout: 60_000 })
    await expect(page.locator('.thumb').first()).toBeVisible({ timeout: 60_000 })
    const audience = await openPresenterView(page)
    await expect(audience.locator('.ss-stagebox')).toBeVisible({ timeout: 60_000 })
    await audience.close()
    await expect(page.locator('.pv-stagebox')).toHaveCount(0, { timeout: 15_000 })
  } finally {
    await closeAndSaveVideo(launched, 'slides-presenter-audience-closed')
  }
})
