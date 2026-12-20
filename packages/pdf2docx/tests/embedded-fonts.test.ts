/**
 * The PDF's faces travel with the converted document: glyph outlines from
 * PDFium become TrueType fonts embedded in the docx font table, so a machine
 * without the family sets the text in the PDF's own widths instead of
 * rewrapping it in a substitute.
 */
import { readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import { strFromU8, unzipSync } from 'fflate'
import { isSfnt, parseDocx, sfntLineMetrics } from '../../docx-engine/src/index'
import {
  convertPdfToDocx,
  convertPdfToDocxParallel,
  convertPdfToPptx,
  localRangeWorker,
  PdfRangeSession,
} from '../src'
import { contoursOf, cubicToQuads, embeddingAllowed, mergeFaces } from '../src/fonts/glyphs'
import type { FaceGlyphs } from '../src/fonts/glyphs'
import { buildTrueType, postScriptName } from '../src/fonts/ttf'
import { weightVariantOfPsName } from '../src/extract/fontname'
import { loadPdfium } from './helpers/wasm'

const SAMPLE = new URL('fixtures/invoice-text-merge.pdf', import.meta.url)

// ── a parsed sfnt, enough to check what the writer wrote ──
function tables(font: Uint8Array): Map<string, DataView> {
  const v = new DataView(font.buffer, font.byteOffset, font.byteLength)
  const out = new Map<string, DataView>()
  for (let i = 0; i < v.getUint16(4); i++) {
    const rec = 12 + i * 16
    const tag = String.fromCharCode(...font.subarray(rec, rec + 4))
    out.set(
      tag,
      new DataView(font.buffer, font.byteOffset + v.getUint32(rec + 8), v.getUint32(rec + 12)),
    )
  }
  return out
}

/** the glyph id format 4 maps a BMP code to (0 when unmapped) */
function cmapLookup(font: Uint8Array, code: number): number {
  const cmap = tables(font).get('cmap')!
  const n = cmap.getUint16(2)
  for (let i = 0; i < n; i++) {
    if (cmap.getUint16(4 + i * 8) !== 3 || cmap.getUint16(6 + i * 8) !== 1) continue
    const off = cmap.getUint32(8 + i * 8)
    const segX2 = cmap.getUint16(off + 6)
    const ends = off + 14
    const starts = ends + segX2 + 2
    const deltas = starts + segX2
    for (let s = 0; s < segX2 / 2; s++) {
      if (code > cmap.getUint16(ends + s * 2)) continue
      if (code < cmap.getUint16(starts + s * 2)) return 0
      return (code + cmap.getUint16(deltas + s * 2)) & 0xffff
    }
  }
  return 0
}

const square = (x0: number, y0: number, x1: number, y1: number): number[] => [
  x0,
  y0,
  1,
  x1,
  y0,
  1,
  x1,
  y1,
  1,
  x0,
  y1,
  1,
]

const face = (over: Partial<FaceGlyphs> = {}): FaceGlyphs => ({
  family: 'Test Sans',
  bold: false,
  italic: false,
  ascent: 900,
  descent: -250,
  italicAngle: 0,
  glyphs: [
    { code: 0x20, advance: 260, contours: [] },
    { code: 0x41, advance: 640, contours: [square(20, 0, 620, 700)] },
    { code: 0x42, advance: 600, contours: [square(60, 0, 560, 700), square(160, 100, 460, 600)] },
  ],
  ...over,
})

describe('cubic → quadratic conversion', () => {
  it('ends every piece on the curve and stays within the tolerance', () => {
    const quads = cubicToQuads(0, 0, 0, 500, 500, 500, 500, 0)
    expect(quads.length).toBeGreaterThan(1)
    expect(quads[quads.length - 1]!.slice(2)).toEqual([500, 0])
    // the curve's apex (t = ½) is (250, 375): some piece passes it
    const near = quads.some(([, , ex, ey]) => Math.hypot(ex - 250, ey - 375) < 1e-6)
    expect(near).toBe(true)
  })

  it('keeps a straight cubic as one piece', () => {
    expect(cubicToQuads(0, 0, 100, 0, 200, 0, 300, 0)).toHaveLength(1)
  })

  it('turns moveto/lineto/bezier segments into closed contours', () => {
    const contours = contoursOf([
      { type: 2, x: 0, y: 0, close: false },
      { type: 0, x: 100, y: 0, close: false },
      { type: 1, x: 100, y: 50, close: false },
      { type: 1, x: 50, y: 100, close: false },
      { type: 1, x: 0, y: 100, close: false },
      { type: 0, x: 0, y: 0, close: true },
    ])
    expect(contours).toHaveLength(1)
    const c = contours[0]!
    // starts on the curve at the moveto, has off-curve points, no repeated start
    expect(c.slice(0, 3)).toEqual([0, 0, 1])
    expect(c.filter((_, i) => i % 3 === 2).includes(0)).toBe(true)
    expect(c.slice(-3)).not.toEqual([0, 0, 1])
  })
})

describe('TrueType writer', () => {
  it('writes a checksummed sfnt that maps the codes to their glyphs', () => {
    const font = buildTrueType(face())!
    expect(isSfnt(font)).toBe(true)
    // the whole file sums to the magic once head.checkSumAdjustment is in
    let sum = 0
    for (let i = 0; i < font.length; i += 4) {
      sum = (sum + new DataView(font.buffer).getUint32(i)) >>> 0
    }
    expect(sum).toBe(0xb1b0afba)
    expect([...tables(font).keys()]).toEqual([
      'OS/2',
      'cmap',
      'glyf',
      'head',
      'hhea',
      'hmtx',
      'loca',
      'maxp',
      'name',
      'post',
    ])
    // glyphs follow the sorted codes from 1; a no-break space joins the space
    expect(cmapLookup(font, 0x20)).toBe(1)
    expect(cmapLookup(font, 0x41)).toBe(2)
    expect(cmapLookup(font, 0x42)).toBe(3)
    expect(cmapLookup(font, 0xa0)).toBe(4)
    expect(cmapLookup(font, 0x43)).toBe(0)
    const hmtx = tables(font).get('hmtx')!
    expect(hmtx.getUint16(2 * 4)).toBe(640) // glyph 2 ('A')
    expect(hmtx.getUint16(1 * 4)).toBe(260) // the space
    expect(sfntLineMetrics(font)).toMatchObject({ ascent: 0.9, descent: 0.25 })
  })

  it('marks the style in head, OS/2 and the name table', () => {
    const font = buildTrueType(face({ bold: true, italic: true, italicAngle: -12 }))!
    const t = tables(font)
    expect(t.get('head')!.getUint16(44)).toBe(3) // macStyle bold | italic
    expect(t.get('OS/2')!.getUint16(4)).toBe(700)
    expect(t.get('OS/2')!.getUint16(62) & 0x21).toBe(0x21)
    const names = strFromU8(
      new Uint8Array(
        t.get('name')!.buffer,
        t.get('name')!.byteOffset,
        t.get('name')!.byteLength,
      ).filter((b) => b !== 0),
    )
    expect(names).toContain('Test Sans')
    expect(names).toContain('Bold Italic')
    expect(names).toContain('TestSans-BoldItalic')
  })

  it('writes nothing for a face without glyphs', () => {
    expect(buildTrueType(face({ glyphs: [] }))).toBeNull()
  })

  it('makes PostScript names from any family', () => {
    expect(postScriptName('Roboto Medium', 'Regular')).toBe('RobotoMedium-Regular')
    expect(postScriptName('微软雅黑', 'Bold')).toBe('Font-Bold')
  })
})

describe('embedding license and weights', () => {
  const sfntWithFsType = (fsType: number): Uint8Array => {
    const b = new Uint8Array(12 + 16 + 10)
    const v = new DataView(b.buffer)
    v.setUint32(0, 0x00010000)
    v.setUint16(4, 1)
    v.setUint32(12, 0x4f532f32)
    v.setUint32(20, 28)
    v.setUint32(24, 10)
    v.setUint16(28 + 8, fsType)
    return b
  }

  it('refuses restricted and bitmap-only fonts, allows the rest', () => {
    expect(embeddingAllowed(sfntWithFsType(0x0002))).toBe(false)
    expect(embeddingAllowed(sfntWithFsType(0x0200))).toBe(false)
    expect(embeddingAllowed(sfntWithFsType(0x0008))).toBe(true)
    expect(embeddingAllowed(sfntWithFsType(0))).toBe(true)
    // a Type 1 program carries no fsType: the PDF already distributes it
    expect(embeddingAllowed(new Uint8Array([0x80, 0x01, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]))).toBe(true)
    expect(embeddingAllowed(null)).toBe(false)
  })

  it('reads the weights beyond regular and bold from PS names', () => {
    expect(weightVariantOfPsName('Roboto-Medium')).toBe('Medium')
    expect(weightVariantOfPsName('ABCDEF+Roboto-LightItalic')).toBe('Light')
    expect(weightVariantOfPsName('Montserrat-SemiBold')).toBe('SemiBold')
    expect(weightVariantOfPsName('Roboto-Regular')).toBeNull()
    expect(weightVariantOfPsName('Roboto-BoldItalic')).toBeNull()
    expect(weightVariantOfPsName('Helvetica')).toBeNull()
  })

  it('merges range workers’ faces per slot, first outline first', () => {
    const merged = mergeFaces([
      face({ glyphs: [{ code: 0x41, advance: 1, contours: [] }] }),
      face({
        glyphs: [
          { code: 0x41, advance: 2, contours: [] },
          { code: 0x42, advance: 3, contours: [] },
        ],
      }),
      face({ bold: true, glyphs: [{ code: 0x41, advance: 4, contours: [] }] }),
    ])
    expect(merged).toHaveLength(2)
    expect(merged[0]!.glyphs.map((g) => g.advance)).toEqual([1, 3])
  })
})

describe('converted documents', () => {
  const fontParts = (docx: Uint8Array): string[] =>
    Object.keys(unzipSync(docx)).filter((p) => p.startsWith('word/fonts/'))

  it('embed the faces the text is set in, covering its characters', async () => {
    const pdfium = await loadPdfium()
    const pdf = new Uint8Array(readFileSync(SAMPLE))
    const { docx } = await convertPdfToDocx(pdf, { pdfium })
    expect(fontParts(docx).length).toBeGreaterThan(0)
    const parsed = await parseDocx(docx)
    const fonts = parsed.embeddedFonts ?? []
    expect(fonts.length).toBeGreaterThan(0)
    const families = new Set(fonts.map((f) => f.family))
    // every embedded family is one the body names, and each face covers the
    // characters set in it
    const used = new Map<string, Set<number>>()
    const xml = strFromU8(unzipSync(docx)['word/document.xml']!)
    for (const run of xml.matchAll(/<w:r>.*?<\/w:r>/gs)) {
      const family = /w:ascii="([^"]+)"/.exec(run[0])?.[1]
      if (!family || !families.has(family) || /<w:b\/>|<w:i\/>/.test(run[0])) continue
      const text = [...run[0].matchAll(/<w:t[^>]*>([^<]*)/g)].map((m) => m[1]).join('')
      const set = used.get(family) ?? new Set()
      for (const ch of text) set.add(ch.codePointAt(0)!)
      used.set(family, set)
    }
    expect(used.size).toBeGreaterThan(0)
    for (const [family, codes] of used) {
      const font = fonts.find((f) => f.family === family && !f.bold && !f.italic)
      if (!font) continue
      const missing = [...codes].filter(
        (c) => c < 0xffff && c > 0x20 && cmapLookup(font.data, c) === 0,
      )
      expect(missing.length).toBeLessThanOrEqual(codes.size * 0.05)
    }
    const settings = strFromU8(unzipSync(docx)['word/settings.xml']!)
    expect(settings).toContain('<w:embedTrueTypeFonts/>')
  })

  it('embeds the same faces when the pages are converted in parallel', async () => {
    const m = await loadPdfium()
    const pdf = new Uint8Array(readFileSync(SAMPLE))
    const seq = await convertPdfToDocx(pdf, { pdfium: m })
    const workers = [0, 1].map((i) => localRangeWorker(new PdfRangeSession(m, pdf, {}, i, 2)))
    const par = await convertPdfToDocxParallel(workers)
    const table = (d: Uint8Array) => strFromU8(unzipSync(d)['word/fontTable.xml']!)
    expect(table(par.docx)).toBe(table(seq.docx))
    expect(fontParts(par.docx)).toEqual(fontParts(seq.docx))
  })

  it('leave slides without embedded faces', async () => {
    const pdfium = await loadPdfium()
    const pdf = new Uint8Array(readFileSync(SAMPLE))
    const { pptx } = await convertPdfToPptx(pdf, { pdfium })
    expect(Object.keys(unzipSync(pptx)).some((p) => p.includes('/fonts/'))).toBe(false)
  })
})
