/**
 * A header or footer command chosen in Draft or Web Layout opens the strip in
 * Print Layout, and Merge All Windows brings the windows Arrange All made back
 * as tabs, unsaved edits included.
 */
import { test, expect, type Page } from '@playwright/test'
import JSZip from 'jszip'
import { mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { saveFromMenu } from './docs-objects-fixture'
import { clickMenu } from './docs-word-acceptance-kit'
import { DRAFT_FOOTER, DRAFT_HEADER, draftDocx } from './docs-draft-fixture'

const VIDEO_DIR = 'docs-draft-hf-and-gather-windows'

const part = async (docPath: string, name: string) =>
  (await JSZip.loadAsync(readFileSync(docPath))).file(name)?.async('string') ?? ''

const ribbonTab = (page: Page, name: string) =>
  page
    .locator('.ribbon-tab', { hasText: new RegExp(`^${name}$`) })
    .first()
    .click()

const ribbonButton = (page: Page, name: string) =>
  page.locator('.ribbon :is(.rb-big, .rb-small)', { hasText: new RegExp(`^${name}$`) })

test('a header or footer command in Draft and Web Layout opens the strip in Print Layout, and Draft comes back after it', async () => {
  test.setTimeout(240_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-draft-hf-')))
  const docPath = join(dir, 'report.docx')
  writeFileSync(docPath, await draftDocx())
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: VIDEO_DIR,
    openFile: docPath,
  })
  try {
    const { app } = launched
    const page = await waitForPageWithUrl(app, '://docs/')
    const canvas = page.locator('.doc-zoom')
    const strip = page.locator('.page-hf-editor')
    await expect(page.locator('.doc-page p', { hasText: 'Opening paragraph' })).toBeVisible({
      timeout: 30_000,
    })
    // the open-time respell kick focuses the body and shields keystrokes for a moment
    await page.waitForTimeout(1500)

    // View > Header and Footer, from Draft
    await clickMenu(app, ['View', 'Draft'])
    await expect(canvas).toHaveClass(/\bview-draft\b/)
    await clickMenu(app, ['View', 'Header and Footer'])
    await expect(canvas).toHaveClass(/\bview-print\b/)
    await expect(page.locator('.page-hf-header .page-hf-editor')).toBeFocused()
    await page.keyboard.press('End')
    await page.keyboard.type(' from draft')
    await page.screenshot({ path: test.info().outputPath('draft-header-open.png') })
    await page.keyboard.press('Escape')
    await expect(strip).toHaveCount(0)
    await expect(page.locator('.page-wrap > .page-hf-header')).toContainText(
      `${DRAFT_HEADER} from draft`,
    )
    // Draft comes back once the header is done
    await expect(canvas).toHaveClass(/\bview-draft\b/)

    // Insert > Footer > Edit Footer on the ribbon, from Web Layout
    await clickMenu(app, ['View', 'Web Layout'])
    await expect(canvas).toHaveClass(/\bview-web\b/)
    await ribbonTab(page, 'Insert')
    const footer = ribbonButton(page, 'Footer')
    await footer.scrollIntoViewIfNeeded()
    await footer.click()
    await page.locator('[data-rb-panel] button', { hasText: /^Edit Footer$/ }).click()
    await expect(canvas).toHaveClass(/\bview-print\b/)
    await expect(page.locator('.page-hf-footer .page-hf-editor')).toBeFocused()
    await page.keyboard.press('End')
    await page.keyboard.type(' from web')
    await page.keyboard.press('Escape')
    await expect(strip).toHaveCount(0)
    // from the other views the window stays where the command took it
    await expect(canvas).toHaveClass(/\bview-print\b/)

    await saveFromMenu(app)
    await expect
      .poll(() => part(docPath, 'word/header1.xml'), { timeout: 30_000 })
      .toContain(`${DRAFT_HEADER} from draft`)
    expect(await part(docPath, 'word/footer1.xml')).toContain(`${DRAFT_FOOTER} from web`)
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR).catch(() => {})
    rmSync(dir, { recursive: true, force: true })
  }
})
