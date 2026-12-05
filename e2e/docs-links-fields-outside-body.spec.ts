/**
 * Links and pictures outside the body flow: the linked pictures of a header
 * (a floating logo and a picture in its line of text) are listed under
 * Edit > Links… and updated, relinked and broken there, each change read back
 * from the saved header part; Change Picture works on a picture in a text box.
 */
import { test, expect } from '@playwright/test'
import JSZip from 'jszip'
import { mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, para, saveFromMenu } from './docs-objects-fixture'

const VIDEO_DIR = 'docs-links-fields-outside-body'

const PNG_1PX =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='

const SECT_PR = (refs = '') =>
  `<w:sectPr>${refs}<w:pgSz w:w="12240" w:h="15840"/>` +
  '<w:pgMar w:top="2160" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`

const graphic = (id: number, embed: string, link?: string) =>
  `<wp:extent cx="762000" cy="381000"/><wp:docPr id="${id}" name="Picture ${id}"/><wp:cNvGraphicFramePr/>` +
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  `<pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="Picture ${id}"/><pic:cNvPicPr/></pic:nvPicPr>` +
  `<pic:blipFill><a:blip r:embed="${embed}"${link ? ` r:link="${link}"` : ''}/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
  '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="762000" cy="381000"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>' +
  '</a:graphicData></a:graphic>'
const inlinePicture = (id: number, embed: string, link?: string) =>
  `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">${graphic(id, embed, link)}</wp:inline></w:drawing></w:r>`

const part = async (file: string, name: string): Promise<string> =>
  (await (await JSZip.loadAsync(readFileSync(file))).file(name)?.async('string')) ?? ''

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

const TEXTBOX =
  '<w:p><w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
  '<mc:Choice Requires="wps"><w:drawing>' +
  '<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/>' +
  '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
  '<wp:positionV relativeFrom="paragraph"><wp:posOffset>300000</wp:posOffset></wp:positionV>' +
  '<wp:extent cx="3000000" cy="1200000"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapTopAndBottom/>' +
  '<wp:docPr id="21" name="Text Box 21"/><wp:cNvGraphicFramePr/>' +
  '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  '<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3000000" cy="1200000"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:ln w="9525"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></wps:spPr>' +
  `<wps:txbx><w:txbxContent><w:p>${run('Boxed ')}${inlinePicture(12, 'rIdImg')}</w:p></w:txbxContent></wps:txbx>` +
  '<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice></mc:AlternateContent></w:r></w:p>'

test('Change Picture works on a picture in a text box: the box keeps it in its line', async () => {
  test.setTimeout(240_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-box-picture-')))
  const docPath = join(dir, 'boxed.docx')
  writeFileSync(
    docPath,
    await docxWith(para('Host first') + TEXTBOX + para('Host last') + SECT_PR()),
  )
  const { launched, app, page } = await open(docPath)
  try {
    await expect(page.locator('.doc-page p', { hasText: 'Host last' })).toBeVisible({
      timeout: 30_000,
    })
    const picture = page.locator('.doc-page .doc-textbox img.doc-inline-img')
    await expect(picture).toHaveCount(1)
    const src = await picture.getAttribute('src')
    // handed to the page as the clipboard's content: the system clipboard is shared with
    // whatever else runs on the machine
    await page.evaluate(async () => {
      const canvas = document.createElement('canvas')
      canvas.width = canvas.height = 20
      const ctx = canvas.getContext('2d')!
      ctx.fillStyle = 'rgb(0, 120, 220)'
      ctx.fillRect(0, 0, 20, 20)
      const png = await new Promise<Blob>((resolve) => canvas.toBlob((blob) => resolve(blob!)))
      navigator.clipboard.read = async () => [new ClipboardItem({ 'image/png': png })]
    })
    await picture.click()
    await picture.click({ button: 'right' })
    const menu = page.locator('.ctx-menu')
    await menu.waitFor({ timeout: 15_000 })
    const item = menu.locator('.ctx-item', { hasText: 'Change Picture' })
    await expect(item).toBeEnabled()
    await item.hover()
    const items = menu.locator('.ctx-submenu .ctx-item')
    await expect(items.locator('.ctx-label')).toHaveText([
      'From a File…',
      'From Icons…',
      'From Clipboard…',
    ])
    await page.screenshot({ path: test.info().outputPath('box-change-picture-menu.png') })
    await items.nth(2).click()
    await expect.poll(() => picture.getAttribute('src'), { timeout: 15_000 }).not.toBe(src)
    await expect(picture).toHaveCount(1)
    await expect(page.locator('.doc-page .doc-textbox').first()).toContainText('Boxed')
    // the box hands its content to the document when the caret leaves it
    await page.locator('.doc-page p', { hasText: 'Host last' }).click()

    await saveFromMenu(app)
    const boxOf = async () =>
      /<w:txbxContent>.*?<\/w:txbxContent>/s.exec(await part(docPath, 'word/document.xml'))?.[0] ??
      ''
    await expect.poll(boxOf, { timeout: 30_000 }).not.toContain('r:embed="rIdImg"')
    const box = await boxOf()
    expect(box).toContain('Boxed ')
    expect(box.match(/<w:drawing>/g)).toHaveLength(1)
    expect(await part(docPath, 'word/document.xml')).not.toContain('aidocs-new-pic-')
    // the old picture was used nowhere else, so the save drops its relationship: one is left
    const rels = await part(docPath, 'word/_rels/document.xml.rels')
    const rId = /<a:blip r:embed="([^"]+)"/.exec(box)?.[1]
    const target = new RegExp(`Id="${rId}"[^>]*Target="(media/[^"]+)"`).exec(rels)?.[1]
    expect(target).toBeTruthy()
    expect(rels.match(/media\//g)).toHaveLength(1)
    const saved = await JSZip.loadAsync(readFileSync(docPath))
    const bytes = await saved.file(`word/${target}`)?.async('base64')
    expect(bytes).toBeTruthy()
    expect(bytes).not.toBe(PNG_1PX)
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR).catch(() => {})
    rmSync(dir, { recursive: true, force: true })
  }
})
