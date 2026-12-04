import { describe, expect, it } from 'vitest'
import { convertPdfToDocx, PdfLoadError } from '../src'
import { loadPdfium } from './helpers/wasm'

async function pagesPdf(count: number): Promise<Uint8Array> {
  const { PDFDocument, StandardFonts } = await import('pdf-lib')
  const doc = await PDFDocument.create()
  const font = await doc.embedFont(StandardFonts.Helvetica)
  for (let i = 0; i < count; i++) {
    doc.addPage([612, 792]).drawText(`Page ${i + 1}`, { x: 72, y: 700, size: 12, font })
  }
  return doc.save()
}

describe('maxPages', () => {
  it('refuses a document over the cap before converting any page', async () => {
    const pdfium = await loadPdfium()
    const progress: number[] = []
    await expect(
      convertPdfToDocx(await pagesPdf(3), {
        pdfium,
        maxPages: 2,
        onProgress: (page) => progress.push(page),
      }),
    ).rejects.toSatisfy((err) => err instanceof PdfLoadError && err.code === 'too-many-pages')
    expect(progress).toEqual([])
  })

  it('converts a document at the cap', async () => {
    const pdfium = await loadPdfium()
    const result = await convertPdfToDocx(await pagesPdf(2), { pdfium, maxPages: 2 })
    expect(result.pages).toBe(2)
  })
})
