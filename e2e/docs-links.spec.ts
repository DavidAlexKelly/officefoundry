/**
 * Linked content and Edit > Links…: Insert > File with Link to File writes an
 * INCLUDETEXT field whose result is what was inserted; a picture inserted
 * linked names its file beside its own bytes; the Links dialog lists both,
 * reads their sources again, locks them, and breaks them; link fields that
 * came with the file are listed and can be locked and broken.
 */
import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import { mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, para, pictureRun, saveFromMenu } from './docs-objects-fixture'

/** the pictures of the page; the editor's own zero-size separators are images too */
const PICTURES = '.doc-page img:not(.ProseMirror-separator)'

type Item = { label: string; enabled: boolean; submenu?: Item[] }

const menuItem = (app: ElectronApplication, path: string[]): Promise<Item | undefined> =>
  app.evaluate(({ Menu }, trail) => {
    let items = Menu.getApplicationMenu()?.items ?? []
    let found: Electron.MenuItem | undefined
    for (const label of trail) {
      found = items.find((item) => item.label === label)
      items = found?.submenu?.items ?? []
    }
    return found ? { label: found.label, enabled: found.enabled } : undefined
  }, path)

const clickMenu = (app: ElectronApplication, path: string[]) =>
  app.evaluate(({ Menu }, trail) => {
    let items = Menu.getApplicationMenu()?.items ?? []
    let found: Electron.MenuItem | undefined
    for (const label of trail) {
      found = items.find((item) => item.label === label)
      items = found?.submenu?.items ?? []
    }
    found?.click()
  }, path)

const documentXml = async (file: string): Promise<string> =>
  (await (await JSZip.loadAsync(readFileSync(file))).file('word/document.xml')?.async('string')) ??
  ''

const fieldChars = (xml: string): string =>
  [...xml.matchAll(/w:fldCharType="(begin|separate|end)"/g)].map((m) => m[1][0]).join('')

async function openLinks(app: ElectronApplication, page: Page) {
  await expect.poll(async () => (await menuItem(app, ['Edit', 'Links…']))?.enabled).toBe(true)
  await clickMenu(app, ['Edit', 'Links…'])
  const dialog = page.locator('.links-dialog')
  await expect(dialog).toBeVisible({ timeout: 15_000 })
  return dialog
}

const fieldRuns = (instr: string, result: string) =>
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
  `<w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r>` +
  '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
  result +
  '<w:r><w:fldChar w:fldCharType="end"/></w:r>'

test('link fields a file came with are listed, and can be locked, set to update automatically and broken', async () => {
  test.setTimeout(240_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-links-')))
  const docPath = join(dir, 'fields.docx')
  writeFileSync(
    docPath,
    await docxWith(
      para('Host first') +
        // a picture brought in by a field: the paragraph stays a picture block
        `<w:p>${fieldRuns('INCLUDEPICTURE "https://example.com/logo.png" \\* MERGEFORMATINET', pictureRun(1, 20, 10, 60, 40))}</w:p>` +
        `<w:p><w:r><w:t xml:space="preserve">Total: </w:t></w:r>${fieldRuns('LINK Excel.Sheet.12 "C:\\\\data\\\\book.xlsx" "Sheet1!R1C1" \\t', '<w:r><w:t>42</w:t></w:r>')}</w:p>` +
        para('Host last'),
    ),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-links',
    openFile: docPath,
  })
  try {
    const { app } = launched
    const page = await waitForPageWithUrl(app, '://docs/')
    await expect(page.locator('.doc-page p', { hasText: 'Host last' })).toBeVisible({
      timeout: 30_000,
    })
    await expect(page.locator(PICTURES)).toHaveCount(1)
    await expect(page.locator('.doc-page')).toContainText('Total: 42')
    const dialog = await openLinks(app, page)
    const rows = dialog.locator('button.links-row')
    await expect(rows).toHaveCount(2)
    await expect(rows.nth(0)).toContainText('logo.png')
    await expect(rows.nth(0)).toContainText('Picture')
    await expect(rows.nth(1)).toContainText('book.xlsx')
    await expect(rows.nth(1)).toContainText('Sheet1!R1C1')
    await expect(rows.nth(1)).toContainText('Object')
    await page.screenshot({ path: test.info().outputPath('links-fields.png') })

    // the field of the picture block: nothing here reads a web address, it can be locked
    await expect(dialog.locator('button[name="update"]')).toBeDisabled()
    await dialog.locator('input[name="links-locked"]').check()
    await expect(rows.nth(0)).toContainText('Locked')

    // the LINK field: Automatic is its \a switch
    await rows.nth(1).click()
    await expect(dialog.locator('button[name="update"]')).toBeDisabled()
    const [automatic, manual] = [
      dialog.locator('input[name="links-update"]').nth(0),
      dialog.locator('input[name="links-update"]').nth(1),
    ]
    await expect(manual).toBeChecked()
    await automatic.check()
    await expect(rows.nth(1)).toContainText('Automatic')
    await saveFromMenu(app)
    await expect
      .poll(() => documentXml(docPath), { timeout: 30_000 })
      .toMatch(/"Sheet1!R1C1" \\t \\a/)
    let xml = await documentXml(docPath)
    expect(xml).toMatch(/w:fldLock="true"\/><\/w:r><w:r><w:instrText[^>]*> INCLUDEPICTURE/)
    expect(fieldChars(xml)).toBe('bsebse')

    page.once('dialog', (confirm) => void confirm.accept())
    await dialog.locator('button[name="break"]').click()
    await expect(rows).toHaveCount(1)
    await expect(rows.first()).toContainText('logo.png')
    page.once('dialog', (confirm) => void confirm.accept())
    await dialog.locator('button[name="break"]').click()
    await expect(rows).toHaveCount(0)
    await dialog.locator('button[name="close"]').click()
    await saveFromMenu(app)
    await expect.poll(() => documentXml(docPath), { timeout: 30_000 }).not.toContain('instrText')
    xml = await documentXml(docPath)
    expect(fieldChars(xml)).toBe('')
    expect(xml).toContain('Total: 42')
    expect(xml).toContain('<w:drawing>')
    await expect(page.locator(PICTURES)).toHaveCount(1)
    await expect(page.locator('.doc-page')).toContainText('Total: 42')
  } finally {
    await closeAndSaveVideo(launched, 'docs-links')
    rmSync(dir, { recursive: true, force: true })
  }
})

test('several links selected at once are locked and broken together; Open Source and Change Source take one', async () => {
  test.setTimeout(240_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-links-')))
  const docPath = join(dir, 'several.docx')
  const link = (book: string, result: string) =>
    `<w:p><w:r><w:t xml:space="preserve">${book}: </w:t></w:r>${fieldRuns(`LINK Excel.Sheet.12 "C:\\\\data\\\\${book}.xlsx" "Sheet1!R1C1" \\t`, `<w:r><w:t>${result}</w:t></w:r>`)}</w:p>`
  writeFileSync(
    docPath,
    await docxWith(
      para('Host first') +
        link('alpha', '1') +
        link('beta', '2') +
        link('gamma', '3') +
        para('End'),
    ),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-links',
    openFile: docPath,
  })
  try {
    const { app } = launched
    const page = await waitForPageWithUrl(app, '://docs/')
    await expect(page.locator('.doc-page p', { hasText: 'End' })).toBeVisible({ timeout: 30_000 })
    const dialog = await openLinks(app, page)
    const rows = dialog.locator('button.links-row')
    const selected = dialog.locator('button.links-row[aria-selected="true"]')
    await expect(rows).toHaveCount(3)
    await expect(selected).toHaveCount(1)
    await expect(dialog.locator('button[name="open"]')).toBeEnabled()

    await rows.nth(2).click({ modifiers: ['Shift'] })
    await expect(selected).toHaveCount(3)
    await expect(dialog.locator('button[name="open"]')).toBeDisabled()
    await expect(dialog.locator('button[name="change"]')).toBeDisabled()
    await expect(dialog.locator('.links-source')).toHaveText('')
    await page.screenshot({ path: test.info().outputPath('links-several.png') })
    await dialog.locator('input[name="links-locked"]').check()
    for (let i = 0; i < 3; i++) await expect(rows.nth(i)).toContainText('Locked')
    await saveFromMenu(app)
    await expect
      .poll(async () => (await documentXml(docPath)).match(/w:fldLock="true"/g)?.length ?? 0, {
        timeout: 30_000,
      })
      .toBe(3)

    // the middle one is taken out of the selection: the other two go, it stays
    await rows.nth(1).click({ modifiers: ['ControlOrMeta'] })
    await expect(selected).toHaveCount(2)
    await expect(rows.nth(1)).toHaveAttribute('aria-selected', 'false')
    page.once('dialog', (confirm) => void confirm.accept())
    await dialog.locator('button[name="break"]').click()
    await expect(rows).toHaveCount(1)
    await expect(rows.first()).toContainText('beta.xlsx')
    await expect(selected).toHaveCount(1)
    await dialog.locator('button[name="close"]').click()
    await saveFromMenu(app)
    await expect.poll(() => documentXml(docPath), { timeout: 30_000 }).not.toContain('alpha.xlsx')
    const xml = await documentXml(docPath)
    expect(fieldChars(xml)).toBe('bse')
    expect(xml).toContain('beta.xlsx')
    expect(xml).not.toContain('gamma.xlsx')
    await expect(page.locator('.doc-page')).toContainText('alpha: 1')
    await expect(page.locator('.doc-page')).toContainText('gamma: 3')
  } finally {
    await closeAndSaveVideo(launched, 'docs-links')
    rmSync(dir, { recursive: true, force: true })
  }
})
