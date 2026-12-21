/**
 * Web pages in Word: an .html file opens as a new, unsaved document filled the
 * way pasting the page fills one (headings, lists, tables, runs, pictures
 * carried in the file); a picture on the web is not fetched. What a page's
 * style sheet draws comes as pictures, its text and page keep their colours. A document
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

test('a styled page keeps its look: drawn blocks as pictures, its colours, its page colour', async () => {
  test.setTimeout(120_000)
  const dir = mkdtempSync(join(tmpdir(), 'genoffice-html-e2e-'))
  const file = join(dir, 'styles.html')
  writeFileSync(file, STYLED_PAGE)
  const launched = await launchShell({ openFile: file })
  try {
    const { page } = launched
    const editor = page.locator('.ProseMirror').first()
    await expect(editor).toContainText('Gradient styles', { timeout: 60_000 })
    await expect(page).toHaveTitle(/styles\.docx/)
    const pictures = editor.locator('img[src^="data:"], img[src^="blob:"]')
    await expect(pictures).toHaveCount(2)
    // shown at the size the page drew them, not as a few pixels
    expect((await pictures.first().boundingBox())!.width).toBeGreaterThan(200)
    // the captions stay text; the dark page and its light text come along
    await expect(editor).toContainText('1. Linear')
    await expect(editor).toContainText('Blurred shapes on a dark panel.')
    await expect(page.locator('[style*="--page-bg: #0D0B10"]').first()).toBeAttached()
  } finally {
    await closeAndSaveVideo(launched, 'docs-open-styled-html')
  }
})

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
