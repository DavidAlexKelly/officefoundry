/**
 * Web pages in Word: an .html file opens as a new, unsaved document filled the
 * way pasting the page fills one (headings, lists, tables, runs, pictures
 * carried in the file); a picture on the web is not fetched. A document
 * exported with File ▸ Export as HTML opens back with its content.
 */
import { test, expect, type Page } from '@playwright/test'
import { existsSync, mkdtempSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo } from './helpers'
import { docxWith, para } from './docs-objects-fixture'

const PNG_1PX =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='

async function menu(page: Page, top: string, item: string) {
  await page.locator('.mb-top', { hasText: top }).click()
  await page.getByRole('menuitem', { name: item, exact: true }).click()
}

test('a web page opens as a new document, and an exported page opens back', async () => {
  test.setTimeout(150_000)
  const dir = mkdtempSync(join(tmpdir(), 'genoffice-html-e2e-'))
  const page1 = join(dir, 'notes.html')
  writeFileSync(
    page1,
    `<!DOCTYPE html><html><head><title>Notes</title><script>document.title='x'</script></head><body>
      <h1>Project notes</h1>
      <p>Some <b>bold</b> and <i>italic</i> text.</p>
      <ul><li>First point</li><li>Second point</li></ul>
      <table><tr><td>Cell A</td><td>Cell B</td></tr></table>
      <p><img src="data:image/png;base64,${PNG_1PX}" width="40" height="40" alt="dot"></p>
      <p><img src="https://example.com/remote.png" alt="Remote chart"></p>
    </body></html>`,
  )

  const remote: string[] = []
  let launched = await launchShell({ openFile: page1 })
  try {
    const { page } = launched
    page.on('request', (r) => r.url().includes('example.com') && remote.push(r.url()))
    const editor = page.locator('.ProseMirror').first()
    await expect(editor.locator('h1')).toHaveText('Project notes', { timeout: 60_000 })
    await expect(editor.locator('strong, b').first()).toHaveText('bold')
    await expect(editor).toContainText('Second point')
    await expect(editor.locator('table')).toContainText('Cell B')
    await expect(editor.locator('img[src^="data:"], img[src^="blob:"]').first()).toBeAttached()
    // the web picture stays on the web: its description stands in for it
    await expect(editor).toContainText('[Remote chart]')
    expect(remote).toEqual([])
    // a new document named after the page, not the page itself
    await expect(page).toHaveTitle(/notes\.docx/)
  } finally {
    await closeAndSaveVideo(launched, 'docs-open-html')
  }

  // round trip: a document exported as HTML opens back with its content
  const docPath = join(dir, 'report.docx')
  writeFileSync(
    docPath,
    await docxWith(
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Quarterly report</w:t></w:r></w:p>` +
        para('Revenue grew in every region.'),
    ),
  )
  launched = await launchShell({ openFile: docPath })
  try {
    const { page } = launched
    await expect(page.locator('.ProseMirror').first()).toContainText('Revenue grew', {
      timeout: 60_000,
    })
    await menu(page, 'File', 'Export as HTML…')
    await expect.poll(() => existsSync(join(dir, 'report.html')), { timeout: 30_000 }).toBe(true)
  } finally {
    await closeAndSaveVideo(launched, 'docs-open-html-export')
  }
  launched = await launchShell({ openFile: join(dir, 'report.html') })
  try {
    const editor = launched.page.locator('.ProseMirror').first()
    await expect(editor.locator('h1')).toHaveText('Quarterly report', { timeout: 60_000 })
    await expect(editor).toContainText('Revenue grew in every region.')
    await expect(launched.page).toHaveTitle(/report\.docx/)
  } finally {
    await closeAndSaveVideo(launched, 'docs-open-html-back')
  }
})
