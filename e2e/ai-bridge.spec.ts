/**
 * The AI bridge (docs/ai-bridge.md) in each editor, with a stand-in for the
 * AIP Logic function (window.__GENOFFICE_AI__): Ask AI on the Home tab opens
 * the panel; a request goes to the function with the document's state and the
 * editor's op reference; the ops it returns are checked, shown, and made on
 * Apply; refused ops go back to the function once with the reasons.
 */
import { test, expect, type Page } from '@playwright/test'
import { copyFileSync, mkdtempSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { buildDocx } from '../packages/docx-engine/tests/helpers/build-docx'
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

/** a document with a green text box over its first paragraph, and green words */
async function greenBoxDocx(): Promise<string> {
  const box =
    '<w:p><w:r><w:t>Rules of play</w:t></w:r><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" ' +
    'simplePos="0" relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
    '<wp:simplePos x="0" y="0"/>' +
    '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
    '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
    '<wp:extent cx="1905000" cy="952500"/><wp:wrapNone/><wp:docPr id="1" name="Box 1"/>' +
    '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
    '<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="952500"/></a:xfrm>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="3A7D44"/></a:solidFill></wps:spPr>' +
    '<wps:txbx><w:txbxContent><w:p><w:r><w:t>Turn order</w:t></w:r></w:p></w:txbxContent></wps:txbx>' +
    '<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>'
  const words =
    '<w:p><w:r><w:rPr><w:color w:val="3A7D44"/></w:rPr><w:t>Green words</w:t></w:r></w:p>'
  const dir = mkdtempSync(join(tmpdir(), 'genoffice-ai-'))
  const file = join(dir, 'boxes.docx')
  writeFileSync(file, await buildDocx({ bodyXml: box + words }))
  return file
}

test('Word: the function recolours the green box, puts it behind the text and moves it', async () => {
  test.setTimeout(120_000)
  const launched = await launchShell({ onboardingSeen: true, openFile: await greenBoxDocx() })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    const textbox = page.locator('.doc-textbox').first()
    await expect(textbox).toContainText('Turn order', { timeout: 30_000 })
    const start = (await textbox.boundingBox())!
    await installFunction(
      page,
      `return { type: 'edit', summary: 'Green is now purple; the box sits behind the text', ops: [
        { op: 'recolor', from: 'green', to: '#7F00FF' },
        { op: 'setShapeWrap', shape: 's0.0', wrap: 'behind' },
        { op: 'moveShape', shape: 's0.0', dx: 36, dy: 18 },
      ] }`,
    )
    await ask(
      page,
      'Recolour all the green to #7F00FF and put the box behind the text, a bit lower and right',
    )
    const panel = page.getByRole('dialog', { name: 'Ask AI' })
    await expect(panel.getByText('Green is now purple')).toBeVisible()
    const sent = await calls(page)
    expect(sent[0]!.context).toContain('s0.0 text box, fill #3A7D44')
    expect(sent[0]!.context).toContain('#3A7D44 (green): 1 shape fills, 1 text runs')
    expect(sent[0]!.guide).toContain('recolor {from, to, in?, tolerance?}')
    await panel.getByRole('button', { name: 'Apply' }).click()
    await expect(panel.getByText('Applied. Undo reverses it.')).toBeVisible()
    const look = await textbox.evaluate((el) => {
      const shape = (el.closest('.doc-textbox') as HTMLElement) ?? el
      return { fill: getComputedStyle(shape).backgroundColor }
    })
    expect(look.fill).toBe('rgb(127, 0, 255)')
    const moved = (await textbox.boundingBox())!
    // 36pt right and 18pt down are 48px and 24px at 100%
    expect(moved.x - start.x).toBeGreaterThan(40)
    expect(moved.y - start.y).toBeGreaterThan(16)
    await expect(page.getByText('Green words')).toHaveCSS('color', 'rgb(127, 0, 255)')
  } finally {
    await closeAndSaveVideo(launched, 'ai-bridge-word-shapes')
  }
})

test('Word: the function lines a box up with the right margin', async () => {
  test.setTimeout(120_000)
  const launched = await launchShell({ onboardingSeen: true, openFile: await greenBoxDocx() })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    const textbox = page.locator('.doc-textbox').first()
    await expect(textbox).toContainText('Turn order', { timeout: 30_000 })
    const words = (await page.getByText('Rules of play').boundingBox())!
    await installFunction(
      page,
      `return { type: 'edit', summary: 'Box to the right', ops: [
        { op: 'alignShape', shape: 's0.0', align: 'right', relativeTo: 'margin' },
      ] }`,
    )
    await ask(page, 'Move the box to the right margin')
    const panel = page.getByRole('dialog', { name: 'Ask AI' })
    await panel.getByRole('button', { name: 'Apply' }).click()
    await expect(panel.getByText('Applied. Undo reverses it.')).toBeVisible()
    const box = (await textbox.boundingBox())!
    const column = await page
      .locator('.ProseMirror p')
      .first()
      .evaluate((el) => el.getBoundingClientRect().right)
    // its right edge on the text column's right edge, well right of where it began
    expect(Math.abs(box.x + box.width - column)).toBeLessThan(4)
    expect(box.x).toBeGreaterThan(words.x + 100)
  } finally {
    await closeAndSaveVideo(launched, 'ai-bridge-word-align')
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

test('Word: the function reads a block, then comments on it, writes the footer and restyles headings', async () => {
  test.setTimeout(120_000)
  const file = scratchCopy('fixtures/generated/simple.docx', 'ai-read.docx')
  const launched = await launchShell({ onboardingSeen: true, openFile: file })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    await expect(page.locator('.doc-page').first()).not.toBeEmpty({ timeout: 30_000 })
    await installFunction(
      page,
      `if (input.request.startsWith('What')) return { type: 'answer', text: 'looked' }
       if (!input.context.includes('Read 1')) return { type: 'read', items: [{ blocks: [0, 0] }] }
       return { type: 'edit', summary: 'Commented, footer and headings', ops: [
         { op: 'addComment', block: 0, text: 'Which version is this?' },
         { op: 'setHeaderFooter', kind: 'footer', text: 'Page {PAGE} of {NUMPAGES}' },
         { op: 'defineStyle', styleId: 'Heading1', run: { color: '#7F00FF' } },
       ] }`,
    )
    await ask(page, 'Ask about the version, number the pages and make headings purple')
    const panel = page.getByRole('dialog', { name: 'Ask AI' })
    await expect(panel.getByText('Commented, footer and headings')).toBeVisible()
    const sent = await calls(page)
    expect(sent).toHaveLength(2)
    expect(sent[0]!.guide).toContain('"type":"read"')
    expect(sent[0]!.guide).not.toMatch(/\bread_blocks\b|\bapply_ops\b|\bset_page_setup\b/)
    expect(sent[1]!.context).toContain('Read 1 ([{"blocks":[0,0]}])')
    expect(sent[1]!.context).toContain('Blocks 0-0')
    await panel.getByRole('button', { name: 'Apply' }).click()
    await expect(panel.getByText('Applied. Undo reverses it.')).toBeVisible()
    // the next turn's context carries the comment and the footer
    await ask(page, 'What did you change?')
    await expect(panel.getByText('looked')).toBeVisible()
    const after = (await calls(page)).at(-1)!
    expect(after.context).toContain('Which version is this?')
    expect(after.context).toContain('Page {PAGE} of {NUMPAGES}')
  } finally {
    await closeAndSaveVideo(launched, 'ai-bridge-word-read')
  }
})

test('Word: the function fits the box around the paragraph after it', async () => {
  test.setTimeout(120_000)
  const launched = await launchShell({ onboardingSeen: true, openFile: await greenBoxDocx() })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    const textbox = page.locator('.doc-textbox').first()
    await expect(textbox).toContainText('Turn order', { timeout: 30_000 })
    await installFunction(
      page,
      `return { type: 'edit', summary: 'Box around the green words', ops: [
        { op: 'setShapeWrap', shape: 's0.0', wrap: 'behind' },
        { op: 'fitShapeToText', shape: 's0.0', fromBlock: 1, padding: 6 },
      ] }`,
    )
    await ask(page, 'Put the box behind the green words')
    const panel = page.getByRole('dialog', { name: 'Ask AI' })
    await panel.getByRole('button', { name: 'Apply' }).click()
    await expect(panel.getByText('Applied. Undo reverses it.')).toBeVisible()
    const box = (await textbox.boundingBox())!
    const words = (await page.getByText('Green words', { exact: true }).boundingBox())!
    // the box takes in the words with a little room on every side
    expect(box.x).toBeLessThanOrEqual(words.x)
    expect(box.y).toBeLessThanOrEqual(words.y)
    expect(box.x + box.width).toBeGreaterThanOrEqual(words.x + words.width - 1)
    expect(box.y + box.height).toBeGreaterThanOrEqual(words.y + words.height - 1)
    expect(box.width - words.width).toBeLessThan(40)
  } finally {
    await closeAndSaveVideo(launched, 'ai-bridge-word-fit')
  }
})

test('Excel: the function recolours green cells purple', async () => {
  test.setTimeout(120_000)
  const file = scratchCopy(
    'apps/sheets/fixtures/generated/compatibility-basic.xlsx',
    'ai-colors.xlsx',
  )
  const launched = await launchShell({ onboardingSeen: true, openFile: file })
  try {
    const page = await waitForPageWithUrl(launched.app, '://sheets/')
    await expect(page).toHaveTitle(/ai-colors\.xlsx/, { timeout: 60_000 })
    await installFunction(
      page,
      `const head = JSON.parse(input.context.split('\\n\\n')[0])
       const sheetId = head.activeSheet.id
       if (input.request.startsWith('What')) return { type: 'answer', text: 'checked' }
       if (input.request.startsWith('Paint'))
         return { type: 'edit', summary: 'Painted', ops: [{ op: 'format_range', sheetId, range: 'J1:K2', format: { fillColor: '#3A7D44' } }] }
       return { type: 'edit', summary: 'Purple now', ops: [{ op: 'recolor', from: 'green', to: '#7F00FF', in: ['fill'] }] }`,
    )
    const panel = page.getByRole('dialog', { name: 'Ask AI' })
    await ask(page, 'Paint J1:K2 green')
    await panel.getByRole('button', { name: 'Apply' }).click()
    await expect(panel.getByText('Applied. Undo reverses it.')).toBeVisible()
    await ask(page, 'Make the green cells purple')
    await expect(panel.getByText('Purple now')).toBeVisible()
    expect((await calls(page)).at(-1)!.context).toContain('#3A7D44 (green): 4 cell fills')
    await panel.getByRole('button', { name: 'Apply' }).last().click()
    await expect(panel.getByText('Applied. Undo reverses it.').last()).toBeVisible()
    await ask(page, 'What colours are there?')
    await expect(panel.getByText('checked')).toBeVisible()
    const context = (await calls(page)).at(-1)!.context
    expect(context).toContain('#7F00FF (purple): 4 cell fills')
    expect(context).not.toContain('#3A7D44')
  } finally {
    await closeAndSaveVideo(launched, 'ai-bridge-excel-recolor')
  }
})

test('PowerPoint: the function recolours a colour of the deck', async () => {
  test.setTimeout(120_000)
  const file = scratchCopy(
    'packages/pptx-engine/tests/fixtures/01_standard_business.pptx',
    'ai-colors.pptx',
  )
  const launched = await launchShell({ onboardingSeen: true, openFile: file })
  try {
    const page = launched.page
    await expect(page).toHaveTitle(/ai-colors\.pptx/, { timeout: 60_000 })
    await installFunction(
      page,
      `const deck = JSON.parse(input.context)
       if (input.request.startsWith('What')) return { type: 'answer', text: 'checked' }
       const first = deck.colorsInUse[0].slice(0, 7)
       return { type: 'edit', summary: 'Swapped ' + first, ops: [{ op: 'recolor', from: first, to: '#7F00FF' }] }`,
    )
    await ask(page, 'Make the most used colour purple')
    const panel = page.getByRole('dialog', { name: 'Ask AI' })
    await expect(panel.getByText(/^Swapped #/)).toBeVisible()
    const [first] = await calls(page)
    const colours = JSON.parse(first!.context).colorsInUse as string[]
    expect(colours.length).toBeGreaterThan(0)
    expect(first!.guide).toContain('recolor')
    await panel.getByRole('button', { name: 'Apply' }).click()
    await expect(panel.getByText('Applied. Undo reverses it.')).toBeVisible()
    await ask(page, 'What colours are there now?')
    await expect(panel.getByText('checked')).toBeVisible()
    const now = JSON.parse((await calls(page)).at(-1)!.context).colorsInUse as string[]
    expect(now.some((line) => line.startsWith('#7F00FF'))).toBe(true)
    expect(now.some((line) => line.startsWith(colours[0]!.slice(0, 7)))).toBe(false)
  } finally {
    await closeAndSaveVideo(launched, 'ai-bridge-slides-recolor')
  }
})
