/**
 * Opening a PDF in Docs: the hosted document is a .pdf, and Word shows it in
 * the PDF editor, which runs inside Word's own page (no frame), still a PDF.
 * Closing it gives the page back to Word: its styles and its keys. Edit in Word
 * converts it to .docx in Word's PDF worker (PDFium wasm from the build's own
 * assets) and shows the text as an editable, unsaved document.
 */
import { test, expect } from '@playwright/test'
import { mkdtempSync, readFileSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo } from './helpers'
import { textPdf } from './pdf-fixture'

test('a hosted PDF opens in the PDF editor, and Edit in Word makes it editable text', async () => {
  test.setTimeout(180_000)
  const dir = mkdtempSync(join(tmpdir(), 'genoffice-pdf-e2e-'))
  const pdf = join(dir, 'quarterly.pdf')
  writeFileSync(pdf, textPdf(['Quarterly results from a PDF', 'Second line of the report']))

  const launched = await launchShell({ openFile: pdf })
  try {
    const { page } = launched
    // the PDF editor, in Word's page, renders the page with its text layer
    const frame = page.locator('[data-pdf-editor]')
    await expect(frame.locator('.textLayer').first()).toContainText(
      'Quarterly results from a PDF',
      { timeout: 120_000 },
    )
    await expect(page).toHaveTitle('quarterly.pdf')

    await frame.getByRole('button', { name: 'Edit in Word' }).click()
    await expect(page.locator('div[data-pdf-editor]')).toHaveCount(0)
    const editor = page.locator('.ProseMirror').first()
    await expect(editor).toContainText('Quarterly results from a PDF', { timeout: 120_000 })
    await expect(editor).toContainText('Second line of the report')
    // the text is the document's own, not a picture of the page: it can be edited
    await editor.click()
    await page.keyboard.press('Control+End')
    await page.keyboard.type(' edited')
    await expect(editor).toContainText('edited')
  } finally {
    await closeAndSaveVideo(launched, 'docs-open-pdf')
  }
})

test('a file that is not really a PDF ends on the could-not-open message', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'genoffice-pdf-e2e-'))
  const pdf = join(dir, 'broken.pdf')
  writeFileSync(pdf, Buffer.from('%PDF-1.4\nthis is not a pdf body\n'))

  const launched = await launchShell({ openFile: pdf })
  try {
    const frame = launched.page.locator('[data-pdf-editor]')
    await expect(frame.locator('.pdf-placeholder')).toContainText('Failed to open', {
      timeout: 120_000,
    })
  } finally {
    await closeAndSaveVideo(launched, 'docs-open-pdf-broken')
  }
})

test('a PDF edited in Word saves as a PDF, back where it came from', async () => {
  test.setTimeout(180_000)
  const dir = mkdtempSync(join(tmpdir(), 'genoffice-pdf-e2e-'))
  const pdf = join(dir, 'notes.pdf')
  writeFileSync(pdf, textPdf(['Highlight this sentence please']))

  const launched = await launchShell({ openFile: pdf })
  try {
    const { page } = launched
    const frame = page.locator('[data-pdf-editor]')
    const line = frame.locator('.textLayer span', { hasText: 'Highlight this sentence' }).first()
    await expect(line).toBeVisible({ timeout: 120_000 })
    // select the line's text, then Home ▸ Highlight
    const box = (await line.boundingBox())!
    await page.mouse.move(box.x + 2, box.y + box.height / 2)
    await page.mouse.down()
    await page.mouse.move(box.x + box.width - 2, box.y + box.height / 2, { steps: 8 })
    await page.mouse.up()
    await frame.locator('button.rb-highlight-main').click()
    await frame.getByRole('button', { name: 'Save', exact: true }).click()

    // the host wrote the saved PDF over the file: still a PDF, now with the highlight
    await expect
      .poll(() => readFileSync(pdf).toString('latin1'), { timeout: 60_000 })
      .toContain('/Highlight')
    expect(readFileSync(pdf).subarray(0, 5).toString('latin1')).toBe('%PDF-')
  } finally {
    await closeAndSaveVideo(launched, 'docs-open-pdf-save')
  }
})

test('Edit in Word after an edit converts it without saving the PDF or asking', async () => {
  test.setTimeout(180_000)
  const dir = mkdtempSync(join(tmpdir(), 'genoffice-pdf-e2e-'))
  const pdf = join(dir, 'draft.pdf')
  writeFileSync(pdf, textPdf(['Mark this line and convert']))
  const before = readFileSync(pdf)

  const launched = await launchShell({ openFile: pdf })
  try {
    const { page } = launched
    const frame = page.locator('[data-pdf-editor]')
    const line = frame.locator('.textLayer span', { hasText: 'Mark this line' }).first()
    await expect(line).toBeVisible({ timeout: 120_000 })
    const box = (await line.boundingBox())!
    await page.mouse.move(box.x + 2, box.y + box.height / 2)
    await page.mouse.down()
    await page.mouse.move(box.x + box.width - 2, box.y + box.height / 2, { steps: 8 })
    await page.mouse.up()
    await frame.locator('button.rb-highlight-main').click()

    // the conversion needs the edit in the page's copy, not a save: no prompt, no write
    await frame.getByRole('button', { name: 'Edit in Word' }).click()
    const editor = page.locator('.ProseMirror').first()
    await expect(editor).toContainText('Mark this line and convert', { timeout: 120_000 })
    await page.waitForTimeout(1500)
    expect(readFileSync(pdf).equals(before)).toBe(true)
  } finally {
    await closeAndSaveVideo(launched, 'docs-open-pdf-convert-unsaved')
  }
})

test('closing the PDF gives Word back its styles and its keys', async () => {
  test.setTimeout(180_000)
  const dir = mkdtempSync(join(tmpdir(), 'genoffice-pdf-e2e-'))
  const pdf = join(dir, 'memo.pdf')
  writeFileSync(pdf, textPdf(['A memo to close again']))

  const launched = await launchShell({ openFile: pdf })
  try {
    const { page } = launched
    const editor = page.locator('div[data-pdf-editor]')
    await expect(editor.locator('.textLayer').first()).toContainText('A memo to close again', {
      timeout: 120_000,
    })
    // while the PDF is open, Word's own sheets are off and its screen hidden
    await expect(page.locator('#root')).toHaveCSS('visibility', 'hidden')
    await editor.getByRole('button', { name: 'Close', exact: true }).click()
    await expect(editor).toHaveCount(0)
    await expect(page).not.toHaveTitle('memo.pdf')

    // Word is styled again: its ribbon lays out as a row, not unstyled stacked buttons
    const doc = page.locator('.ProseMirror').first()
    await expect(doc).toBeVisible()
    const editorSheetsOn = await page.evaluate(
      () =>
        [...document.querySelectorAll<HTMLLinkElement>('link[data-pdf-editor]')].filter(
          (link) => link.media !== 'not all',
        ).length,
    )
    expect(editorSheetsOn).toBe(0)
    const wordSheetsOff = await page.evaluate(
      () =>
        [...document.querySelectorAll<HTMLLinkElement | HTMLStyleElement>('link, style')].filter(
          (el) => !el.hasAttribute('data-pdf-editor') && el.disabled,
        ).length,
    )
    expect(wordSheetsOff).toBe(0)
    // and at the zoom it opens at: nothing re-fitted it while it was hidden
    await expect(page.locator('.zoom-value').first()).toHaveText('100%')

    // Word's keys answer again: typing goes into the document, and Ctrl+B bolds
    await doc.click()
    await page.keyboard.type('Back in Word')
    await expect(doc).toContainText('Back in Word')
    await page.keyboard.press('Shift+Home')
    await page.keyboard.press('Control+b')
    await expect(doc.locator('strong', { hasText: 'Back in Word' })).toHaveCount(1)
  } finally {
    await closeAndSaveVideo(launched, 'docs-open-pdf-close')
  }
})
