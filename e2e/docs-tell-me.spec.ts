/**
 * Tell Me (Word's "Tell me what you want to do"): Alt+Q or the box in the
 * ribbon's tab row opens a search over every command; typing narrows it, Enter
 * runs the picked command on the document, and the command is listed under
 * Recently used the next time.
 */
import { test, expect } from '@playwright/test'
import { mkdtempSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo } from './helpers'
import { docxWith, para } from './docs-objects-fixture'

test('Tell Me finds a command by name and runs it on the document', async () => {
  test.setTimeout(120_000)
  const dir = mkdtempSync(join(tmpdir(), 'genoffice-tellme-e2e-'))
  const docPath = join(dir, 'tell-me.docx')
  writeFileSync(docPath, await docxWith(para('Alpha paragraph')))

  const launched = await launchShell({ openFile: docPath })
  try {
    const { page } = launched
    const editor = page.locator('.ProseMirror').first()
    await expect(editor).toContainText('Alpha paragraph', { timeout: 60_000 })
    await editor.click()

    await page.keyboard.press('Alt+q')
    const dialog = page.getByRole('dialog', { name: 'Tell Me' })
    await expect(dialog).toBeVisible()
    const input = dialog.getByRole('combobox')
    await expect(input).toBeFocused()

    await input.fill('page break')
    const first = dialog.getByRole('option').first()
    await expect(first).toContainText('Page Break')
    await input.press('Enter')
    await expect(dialog).toHaveCount(0)
    // the command ran on the document: the page break starts a second page
    await expect(page.getByText(/Page \d of 2\b/)).toBeVisible({ timeout: 15_000 })

    // the ribbon's box opens it too, with the command just run listed first
    await page.locator('.ribbon-tellme').click()
    await expect(dialog).toBeVisible()
    await expect(dialog.getByText('Recently used')).toBeVisible()
    await expect(dialog.getByRole('option').first()).toContainText('Page Break')
    await page.keyboard.press('Escape')
    await expect(dialog).toHaveCount(0)
  } finally {
    await closeAndSaveVideo(launched, 'docs-tell-me')
  }
})
