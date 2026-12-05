/**
 * Templates: a macro-enabled template picked from New from Template makes a
 * document without its macros. (The desktop's gallery of a templates folder
 * on disk has no browser counterpart.)
 */
import { test, expect, type ElectronApplication } from '@playwright/test'
import { execFileSync } from 'node:child_process'
import { existsSync, mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, para } from './docs-objects-fixture'

const DOCUMENT_MAIN =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'
const MACRO_TEMPLATE_MAIN = 'application/vnd.ms-word.template.macroEnabledTemplate.main+xml'
const VBA_REL = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject'

/** a macro-enabled template: the document package declared as one, with a VBA project part */
async function dotm(body: string): Promise<Buffer> {
  const zip = await JSZip.loadAsync(await docxWith(body))
  const types = await zip.file('[Content_Types].xml')!.async('string')
  zip.file(
    '[Content_Types].xml',
    types
      .replace(DOCUMENT_MAIN, MACRO_TEMPLATE_MAIN)
      .replace(
        '</Types>',
        '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>' +
          '<Override PartName="/word/vbaData.xml" ContentType="application/vnd.ms-word.vbaData+xml"/></Types>',
      ),
  )
  const rels = await zip.file('word/_rels/document.xml.rels')!.async('string')
  zip.file(
    'word/_rels/document.xml.rels',
    rels.replace(
      '</Relationships>',
      `<Relationship Id="rIdVba" Type="${VBA_REL}" Target="vbaProject.bin"/></Relationships>`,
    ),
  )
  zip.file('word/vbaProject.bin', Buffer.from('stand-in for a VBA project'))
  zip.file(
    'word/vbaData.xml',
    '<wne:vbaSuppData xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml"/>',
  )
  zip.file(
    'word/_rels/vbaProject.bin.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2006/relationships/wordVbaData" Target="vbaData.xml"/></Relationships>',
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

const clickFile = (app: ElectronApplication, label: string) =>
  expect
    .poll(
      () =>
        app.evaluate(({ Menu }, label) => {
          const file = Menu.getApplicationMenu()?.items.find((item) => item.label === 'File')
          const item = file?.submenu?.items.find((candidate) => candidate.label === label)
          if (!item?.enabled) return false
          item.click()
          return true
        }, label),
      { timeout: 15_000 },
    )
    .toBe(true)

const saveTo = (app: ElectronApplication, file: string) =>
  app.evaluate(({ dialog }, file) => {
    dialog.showSaveDialog = async () => ({ canceled: false, filePath: file })
  }, file)

const parts = async (file: string) => Object.keys((await JSZip.loadAsync(readFileSync(file))).files)
const part = async (file: string, name: string) =>
  ((await JSZip.loadAsync(readFileSync(file))).file(name)?.async('string') ?? '') as Promise<string>

/** LibreOffice as a reader that is not this application: whether it converts the file; null where it is not installed */
function officeReads(file: string, outDir: string): boolean | null {
  try {
    execFileSync('soffice', ['--headless', '--convert-to', 'pdf', '--outdir', outDir, file], {
      stdio: 'ignore',
      timeout: 120_000,
    })
    return existsSync(
      join(
        outDir,
        file
          .split('/')
          .pop()!
          .replace(/\.docx$/, '.pdf'),
      ),
    )
  } catch (err) {
    return (err as NodeJS.ErrnoException).code === 'ENOENT' ? null : false
  }
}

test('a macro-enabled template makes a document that holds no macros', async () => {
  test.setTimeout(240_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-template-dotm-')))
  const docPath = join(dir, 'start.docx')
  const madePath = join(dir, 'from-dotm.docx')
  writeFileSync(docPath, await docxWith(para('Start document')))
  let launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-template-gallery',
    openFile: docPath,
  })
  try {
    const { app } = launched
    const page = await waitForPageWithUrl(app, '/docs/')
    await expect(page.locator('.doc-page p', { hasText: 'Start document' })).toBeVisible({
      timeout: 30_000,
    })
    // the browser build has no templates folder: the gallery's Browse picks the file
    const dotmPath = join(dir, 'Report.dotm')
    writeFileSync(dotmPath, await dotm(para('Macro report') + para('Second line')))
    expect(await parts(dotmPath)).toContain('word/vbaProject.bin')

    await clickFile(app, 'New from Template…')
    const gallery = page.locator('.template-gallery-dialog')
    await expect(gallery).toBeVisible()
    await app.evaluate(({ dialog }, file) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [file] })
    }, dotmPath)
    await gallery.locator('button[name="browse"]').click()
    await expect(page.locator('.doc-page')).toContainText('Macro report', { timeout: 30_000 })
    await expect(page.locator('.doc-page')).not.toContainText('Start document')
    await expect(page.locator('body')).toContainText(
      'The new document was made without the macros of the template',
    )

    await page.locator('.doc-page p', { hasText: 'Second line' }).click()
    await page.keyboard.press('End')
    await page.keyboard.type(' edited')
    await saveTo(app, madePath)
    await clickFile(app, 'Save As…')
    await expect.poll(() => existsSync(madePath), { timeout: 30_000 }).toBe(true)
    const names = await parts(madePath)
    expect(names.filter((name) => /vba/i.test(name))).toEqual([])
    const types = await part(madePath, '[Content_Types].xml')
    expect(types).toContain(DOCUMENT_MAIN)
    expect(types).not.toMatch(/macroEnabled|vbaData/)
    expect(await part(madePath, 'word/_rels/document.xml.rels')).not.toContain('vbaProject')
    expect(await part(madePath, 'word/document.xml')).toContain('Second line edited')
    // the template itself is as it was
    expect(await parts(dotmPath)).toContain('word/vbaProject.bin')
    expect(officeReads(madePath, dir)).not.toBe(false)

    // the document reopens as an ordinary one
    await closeAndSaveVideo(launched, 'docs-template-gallery')
    launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'docs-template-gallery',
      openFile: madePath,
    })
    const reopened = await waitForPageWithUrl(launched.app, '/docs/')
    await expect(reopened.locator('.doc-page')).toContainText('Second line edited', {
      timeout: 30_000,
    })
  } finally {
    await closeAndSaveVideo(launched, 'docs-template-gallery')
    rmSync(dir, { recursive: true, force: true })
  }
})
