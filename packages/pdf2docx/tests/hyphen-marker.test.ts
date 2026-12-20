/**
 * PDFium voices a line-end hyphen as its 0x02 marker. Some producers' markers
 * come through without the generated flag, and the control-code cleanup then
 * dropped them with the line flag riding on them: the word rebuilt split in
 * two ("struc tured").
 */
import { parseDocx } from '@genoffice/docx-engine'
import { expect, it } from 'vitest'
import { convertPdfToDocx } from '../src'
import { extractPage, withPdfDocument } from '../src/extract'
import { loadPdfium } from './helpers/wasm'

async function hyphenatedPdf(): Promise<Uint8Array> {
  const { PDFDocument, StandardFonts } = await import('pdf-lib')
  const doc = await PDFDocument.create()
  const page = doc.addPage([612, 792])
  const font = await doc.embedFont(StandardFonts.Helvetica)
  const lines = ['The Core Rules are carefully struc-', 'tured to follow the sequence of play.']
  lines.forEach((text, i) => page.drawText(text, { x: 72, y: 700 - i * 14, size: 12, font }))
  return doc.save()
}

it('keeps the line-end hyphen marker in the char stream', async () => {
  const pdfium = await loadPdfium()
  const chars = withPdfDocument(
    pdfium,
    await hyphenatedPdf(),
    (doc) => extractPage(pdfium, doc, 0).chars,
  )
  expect(chars.some((c) => c.isHyphen && c.code === 0x02)).toBe(true)
})

it('joins a word hyphenated across lines', async () => {
  const pdfium = await loadPdfium()
  const result = await convertPdfToDocx(await hyphenatedPdf(), { pdfium })
  const parsed = await parseDocx(result.docx)
  // a soft hyphen marks where the source broke the word
  const text = JSON.stringify(parsed.blocks).replaceAll('\u00ad', '').replaceAll('\\u00ad', '')
  expect(JSON.stringify(parsed.blocks)).toMatch(/struc(\u00ad|\\u00ad)tured/)
  expect(text).toContain('structured')
  expect(text).not.toContain('struc tured')
})
