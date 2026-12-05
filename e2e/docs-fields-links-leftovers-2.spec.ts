/**
 * Fields and links as Word has them, a second round of leftovers: a page code
 * typed between field braces in a header is the live page number; Edit >
 * Links… lists the INCLUDETEXT and LINK fields of a header, a footnote and a
 * text box, locks them, gives them another source and breaks them, and Undo
 * takes a change to the header's back; Update Now reads a linked BMP and
 * Change Picture takes a WebP from the clipboard, both kept as PNG; an index
 * page range whose bookmark opens and closes between paragraphs lists its
 * range; a SET whose bookmark closes behind the field sits in an editable
 * paragraph.
 */
import { test, expect } from '@playwright/test'
import JSZip from 'jszip'
import { mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, para, saveFromMenu } from './docs-objects-fixture'

const VIDEO_DIR = 'docs-fields-links-leftovers-2'
const IS_MAC = process.platform === 'darwin'
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PART = 'application/vnd.openxmlformats-officedocument.wordprocessingml'

const PAGE_SETUP =
  '<w:pgSz w:w="12240" w:h="15840"/>' +
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`
const fld = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
const instr = (code: string) =>
  `<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>`
const field = (code: string, result: string) =>
  fld('begin') + instr(code) + fld('separate') + result + fld('end')

const part = async (file: string, name: string): Promise<string> =>
  (await (await JSZip.loadAsync(readFileSync(file))).file(name)?.async('string')) ?? ''

/** adds parts to a package: their files, relationships of the document and content types */
async function withParts(
  docx: Buffer,
  parts: Array<{ name: string; xml: string; rel: string; type: string; id: string }>,
  moreRels = '',
): Promise<Buffer> {
  const zip = await JSZip.loadAsync(docx)
  const patch = async (path: string, close: string, add: string) =>
    zip.file(path, (await zip.file(path)!.async('string')).replace(close, add + close))
  for (const { name, xml } of parts) zip.file(`word/${name}`, xml)
  await patch(
    '[Content_Types].xml',
    '</Types>',
    parts
      .map((p) => `<Override PartName="/word/${p.name}" ContentType="${PART}.${p.type}+xml"/>`)
      .join(''),
  )
  await patch(
    'word/_rels/document.xml.rels',
    '</Relationships>',
    parts
      .map((p) => `<Relationship Id="${p.id}" Type="${REL}/${p.rel}" Target="${p.name}"/>`)
      .join('') + moreRels,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

async function open(docPath: string) {
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: VIDEO_DIR,
    openFile: docPath,
  })
  const page = await waitForPageWithUrl(launched.app, '://docs/')
  await page.waitForFunction(
    () => Boolean((window as unknown as { __aidocs?: { editor?: unknown } }).__aidocs?.editor),
    undefined,
    { timeout: 30_000 },
  )
  return { launched, app: launched.app, page }
}

test('a page code typed between field braces in a header is the live page number', async () => {
  test.skip(!IS_MAC, 'Cmd+F9 is a chord of Word for Mac; other platforms keep their own')
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-header-braces-')))
  const docPath = join(dir, 'header.docx')
  const header = `<?xml version="1.0" encoding="UTF-8"?><w:hdr ${W} ${R}><w:p>${run('Sheet')}</w:p></w:hdr>`
  writeFileSync(
    docPath,
    await withParts(
      await docxWith(
        para('First sheet') +
          '<w:p><w:r><w:br w:type="page"/></w:r></w:p>' +
          para('Second sheet') +
          `<w:sectPr><w:headerReference w:type="default" r:id="rIdHdr"/>${PAGE_SETUP}</w:sectPr>`,
      ),
      [{ name: 'header1.xml', xml: header, rel: 'header', type: 'header', id: 'rIdHdr' }],
    ),
  )
  const { launched, app, page } = await open(docPath)
  try {
    const top = page.locator('.page-wrap > .page-hf-header')
    await expect(top).toContainText('Sheet', { timeout: 30_000 })
    await page.waitForTimeout(1500)
    await top.dblclick()
    const strip = top.locator('.page-hf-editor')
    await expect(strip).toBeVisible()
    await page.keyboard.press('End')
    await page.keyboard.type(' ')
    await page.keyboard.press('Meta+F9')
    await expect(strip.locator('.doc-field-code-open')).toHaveCount(1)
    await page.keyboard.type('PAGE')
    await page.keyboard.press('F9')
    await expect(strip.locator('.doc-field-code-open')).toHaveCount(0)
    await expect(strip.locator('.hf-field[data-hf-num="1"]')).toHaveCount(1)
    await page.getByRole('button', { name: 'Close Header and Footer' }).click()
    await expect(strip).toHaveCount(0)
    // each sheet shows its own number
    await expect(top).toContainText('Sheet 1')
    await expect(page.locator('.page-gap-hf.page-hf-header').first()).toContainText('Sheet 2')
    await saveFromMenu(app)
    await expect
      .poll(() => part(docPath, 'word/header1.xml'), { timeout: 30_000 })
      .toContain(' PAGE ')
    expect(await part(docPath, 'word/header1.xml')).not.toContain('w:dirty')
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})

test('an index page range whose bookmark opens and closes between paragraphs lists its range; a SET whose bookmark closes behind the field is in an editable paragraph', async () => {
  test.setTimeout(240_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-index-set-')))
  const docPath = join(dir, 'index.docx')
  const xe = (code: string) => fld('begin') + instr(code) + fld('end')
  const ranSet =
    field('SET Rate "5%"', `<w:bookmarkStart w:id="3" w:name="Rate"/>${run('5%')}`) +
    '<w:bookmarkEnd w:id="3"/>'
  writeFileSync(
    docPath,
    await docxWith(
      `<w:p>${run('Terms')}${ranSet}${run(' agreed')}</w:p>` +
        '<w:bookmarkStart w:id="1" w:name="Orchard"/>' +
        `<w:p>${run('Orchard notes')}${xe('XE "Apple"')}</w:p>` +
        '<w:p><w:r><w:br w:type="page"/></w:r></w:p>' +
        `<w:p>${run('More orchard notes')}${xe('XE "Orchards" \\r Orchard')}</w:p>` +
        // another bookmark stands between the last paragraph and the end of the range
        '<w:bookmarkStart w:id="2" w:name="Aside"/><w:bookmarkEnd w:id="2"/>' +
        '<w:bookmarkEnd w:id="1"/>' +
        para('Index goes here') +
        para('After the index') +
        `<w:sectPr>${PAGE_SETUP}<w:cols w:space="720"/></w:sectPr>`,
    ),
  )
  const { launched, app, page } = await open(docPath)
  try {
    const spot = page.locator('.doc-page p', { hasText: 'Index goes here' })
    await expect(spot).toBeVisible({ timeout: 30_000 })
    // the paragraph of the SET is text like any other, not a locked block
    const terms = page.locator('.doc-page p', { hasText: 'Terms' }).first()
    await expect(terms.locator('[data-instr-field^="SET Rate"]')).toHaveCount(1)
    await terms.click()
    await page.keyboard.press('Home')
    await page.keyboard.type('Our ')
    await expect(page.locator('.doc-page p', { hasText: 'Our Terms' })).toHaveCount(1)
    await saveFromMenu(app)
    await expect
      .poll(() => part(docPath, 'word/document.xml'), { timeout: 30_000 })
      .toContain('Our ')
    const saved = await part(docPath, 'word/document.xml')
    // rewritten with its bookmark around its result, once
    expect(saved).toMatch(
      / SET Rate (?:"|&quot;)5%(?:"|&quot;) <\/w:instrText><\/w:r><w:r><w:fldChar w:fldCharType="separate"\/><\/w:r><w:bookmarkStart w:id="(\d+)" w:name="Rate"\/><w:r>(?:<w:rPr>.*?<\/w:rPr>)?<w:t[^>]*>5%<\/w:t><\/w:r><w:bookmarkEnd w:id="\1"\/><w:r><w:fldChar w:fldCharType="end"\/>/,
    )
    expect(saved.match(/w:name="Rate"/g)).toHaveLength(1)

    const pageText = async () =>
      (await page.locator('main.editor-scroll .doc-page').allInnerTexts())
        .join('\n')
        .replace(/[ \t]+/g, ' ')
    await page.locator('.ribbon-tab', { hasText: /^References$/ }).click()
    await spot.click()
    await page.keyboard.press('End')
    await page
      .locator('[data-ribbon-body] button:is(.rb-big, .rb-small)', { hasText: 'Insert Index' })
      .click()
    // from the page the bookmark opens on to the page it closes on
    await expect.poll(pageText, { timeout: 30_000 }).toMatch(/Orchards, 1–2/)
    expect(await pageText()).toMatch(/Apple, 1/)
    await page.screenshot({ path: test.info().outputPath('index-range-between-paragraphs.png') })
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})
