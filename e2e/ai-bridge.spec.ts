/**
 * The AI bridge (docs/ai-bridge.md) in each editor, with a stand-in for the
 * AIP Logic function (window.__GENOFFICE_AI__): Ask AI on the Home tab opens
 * the panel; a request goes to the function with the document's state and the
 * editor's op reference; the ops it returns are checked, shown, and made on
 * Apply; refused ops go back to the function once with the reasons.
 */
import { test, expect, type Page } from '@playwright/test'
import { copyFileSync, mkdtempSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, ROOT, waitForPageWithUrl } from './helpers'

function scratchCopy(source: string, name: string): string {
  const dir = mkdtempSync(join(tmpdir(), 'genoffice-ai-'))
  const file = join(dir, name)
  copyFileSync(join(ROOT, source), file)
  return file
}

/** install the stand-in function: `reply` runs in the page on each call */
async function installFunction(page: Page, reply: string): Promise<void> {
  await page.evaluate((body) => {
    const w = window as unknown as Record<string, unknown>
    const calls: unknown[] = []
    w.__aiCalls = calls
    // eslint-disable-next-line @typescript-eslint/no-implied-eval
    const respond = new Function('input', 'calls', body) as (i: unknown, c: unknown[]) => unknown
    w.__GENOFFICE_AI__ = (input: unknown) => {
      calls.push(input)
      return respond(input, calls)
    }
  }, reply)
}

async function ask(page: Page, request: string): Promise<void> {
  const panel = page.getByRole('dialog', { name: 'Ask AI' })
  if (!(await panel.isVisible()))
    await page.locator('button', { hasText: 'Ask AI' }).first().click()
  await expect(panel).toBeVisible()
  await panel.getByPlaceholder(/Ask for a change/).fill(request)
  await panel.getByPlaceholder(/Ask for a change/).press('Enter')
}

const calls = (page: Page) =>
  page.evaluate(() => (window as unknown as { __aiCalls: Array<Record<string, string>> }).__aiCalls)

test('Word: the function inserts a heading and the user applies it', async () => {
  test.setTimeout(120_000)
  const file = scratchCopy('fixtures/generated/simple.docx', 'ai.docx')
  const launched = await launchShell({ onboardingSeen: true, openFile: file })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    await expect(page.locator('.doc-page').first()).not.toBeEmpty({ timeout: 30_000 })
    // first reply refused (no such block), the second fixed
    await installFunction(
      page,
      `return calls.length === 1
        ? { type: 'edit', summary: 'Add a heading', ops: [{ op: 'insertHtml', after: 9999, html: '<h2>Agenda from AI</h2>' }] }
        : { type: 'edit', summary: 'Add a heading', ops: [{ op: 'insertHtml', after: -1, html: '<h2>Agenda from AI</h2>' }] }`,
    )
    await ask(page, 'Put an Agenda heading at the top')
    const panel = page.getByRole('dialog', { name: 'Ask AI' })
    await expect(panel.getByText('Add a heading')).toBeVisible()
    const sent = await calls(page)
    expect(sent).toHaveLength(2)
    expect(sent[0]!.app).toBe('word')
    expect(sent[0]!.context).toContain('Document block list')
    expect(sent[0]!.guide).toContain('insertHtml')
    expect(sent[1]!.feedback).toContain('"after" must be a block index')
    // nothing changes until Apply
    await expect(page.locator('.doc-page').first()).not.toContainText('Agenda from AI')
    await panel.getByRole('button', { name: 'Apply' }).click()
    await expect(panel.getByText('Applied. Undo reverses it.')).toBeVisible()
    await expect(page.locator('.doc-page h2').first()).toHaveText('Agenda from AI')
  } finally {
    await closeAndSaveVideo(launched, 'ai-bridge-word')
  }
})

test('Excel: the function writes a cell of the active sheet by its id', async () => {
  test.setTimeout(120_000)
  const file = scratchCopy('apps/sheets/fixtures/generated/compatibility-basic.xlsx', 'ai.xlsx')
  const launched = await launchShell({ onboardingSeen: true, openFile: file })
  try {
    const page = await waitForPageWithUrl(launched.app, '://sheets/')
    await expect(page).toHaveTitle(/ai\.xlsx/, { timeout: 60_000 })
    await installFunction(
      page,
      `const head = JSON.parse(input.context.split('\\n\\n')[0])
       if (input.request.startsWith('What')) return { type: 'answer', text: 'checked' }
       return { type: 'edit', summary: 'Note in H2', ops: [{ op: 'set_cell', sheetId: head.activeSheet.id, address: 'H2', value: 'from AI' }] }`,
    )
    await ask(page, 'Write "from AI" in H2')
    const panel = page.getByRole('dialog', { name: 'Ask AI' })
    await expect(panel.getByText('Note in H2')).toBeVisible()
    const [first] = await calls(page)
    expect(first!.app).toBe('excel')
    expect(first!.guide).toContain('set_cell {sheetId:string, address:string')
    expect(first!.context).toMatch(/## Sheet ".+" \(id .+\), active/)
    await panel.getByRole('button', { name: 'Apply' }).click()
    await expect(panel.getByText('Applied. Undo reverses it.')).toBeVisible()
    // the next turn's context shows the cell, and the conversation so far
    await ask(page, 'What is in H2?')
    await expect(panel.getByText('checked')).toBeVisible()
    const second = (await calls(page))[1]!
    expect(second.context).toContain('from AI')
    expect(JSON.parse(second.history)[0]).toEqual({ role: 'user', text: 'Write "from AI" in H2' })
  } finally {
    await closeAndSaveVideo(launched, 'ai-bridge-excel')
  }
})

test('PowerPoint: the function rewrites a title and adds a slide written as HTML', async () => {
  test.setTimeout(120_000)
  const file = scratchCopy(
    'packages/pptx-engine/tests/fixtures/01_standard_business.pptx',
    'ai.pptx',
  )
  const launched = await launchShell({ onboardingSeen: true, openFile: file })
  try {
    const page = launched.page
    await expect(page).toHaveTitle(/ai\.pptx/, { timeout: 60_000 })
    const before = await page.evaluate(
      async () => (await window.slidesApi.getRenderSlides())?.length ?? 0,
    )
    await installFunction(
      page,
      `const deck = JSON.parse(input.context)
       const slide = deck.slides[0]
       const box = slide.elements.find((e) => e.text)
       return { type: 'edit', summary: 'New title and a closing slide', ops: [
         { op: 'setText', target: { slide: slide.id, el: box.id }, paragraphs: [{ runs: [{ text: 'Rewritten by AI' }] }] },
         { op: 'insertSlidesFromHtml', after: deck.slideCount - 1,
           html: '<section data-slide><h1 style="position:absolute;left:80px;top:80px">Thank you</h1></section>' },
       ] }`,
    )
    await ask(page, 'Retitle the first slide and add a closing slide')
    const panel = page.getByRole('dialog', { name: 'Ask AI' })
    await expect(panel.getByText('New title and a closing slide')).toBeVisible()
    const [first] = await calls(page)
    expect(first!.app).toBe('powerpoint')
    expect(first!.guide).toContain('insertSlidesFromHtml')
    expect(JSON.parse(first!.context).slides[0].id).toMatch(/^s_/)
    await panel.getByRole('button', { name: 'Apply' }).click()
    await expect(panel.getByText('Applied. Undo reverses it.')).toBeVisible()
    const slides = await page.evaluate(async () =>
      ((await window.slidesApi.getRenderSlides()) ?? []).map((s) =>
        // the words of each slide's text, as the renderer lays them out in runs
        [...JSON.stringify(s.nodes).matchAll(/"text":"([^"]*)"/g)].map((m) => m[1]).join(''),
      ),
    )
    expect(slides).toHaveLength(before + 1)
    expect(slides[0]).toContain('Rewritten by AI')
    expect(slides[slides.length - 1]).toContain('Thank you')
    // one undo step takes back both
    const undone = await page.evaluate(async () => (await window.slidesApi.undo())?.length ?? 0)
    expect(undone).toBe(before)
  } finally {
    await closeAndSaveVideo(launched, 'ai-bridge-slides')
  }
})
