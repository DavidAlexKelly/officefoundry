/**
 * Glyph outlines of the PDF's embedded fonts, collected while the text is
 * extracted, so the rebuilt document can carry the faces it is set in.
 *
 * A converted page holds its lines only while the viewer sets them in the
 * PDF's own font. PDFs embed their fonts and machines rarely have them
 * installed (Roboto, Myriad, a house face), so Word substitutes a face with
 * other advances, the lines rewrap, and every page spills onto the next.
 * The font programs themselves cannot be copied across: PDF subsets drop the
 * cmap, keep glyphs at subset-local ids, or are bare Type 1/CFF that Word does
 * not embed. PDFium resolves any of them to outlines per Unicode character,
 * though, and those outlines (with the PDF's own advance widths) are enough to
 * write a plain TrueType face for each family and style the text uses.
 */
import type { PdfiumModule } from '../extract/pdfium'

/** glyph space of the collected outlines and of the faces built from them */
export const GLYPH_UNITS_PER_EM = 1000

/** one glyph: TrueType-ready quadratic contours in GLYPH_UNITS_PER_EM units, y up */
export interface CollectedGlyph {
  code: number
  /** advance width (the PDF's /Widths) */
  advance: number
  /** each contour is a flat [x, y, onCurve(1|0), ...] list, implicitly closed */
  contours: number[][]
}

/** the glyphs one family/style slot uses across the document */
export interface FaceGlyphs {
  family: string
  bold: boolean
  italic: boolean
  /** typographic ascent/descent of the source font (units per em; descent < 0) */
  ascent: number
  descent: number
  /** degrees, counter-clockwise; negative for a right-leaning italic */
  italicAngle: number
  glyphs: CollectedGlyph[]
}

/** slot key a span's family/bold/italic resolves to */
export const faceKey = (family: string, bold: boolean, italic: boolean): string =>
  `${family}\u0000${bold ? 1 : 0}${italic ? 1 : 0}`

// families every Word installation has: their embedded subsets add bytes and
// nothing else (an installed face wins over an embedded one of the same name)
const SYSTEM_FAMILIES = new Set(
  [
    'Arial',
    'Arial Narrow',
    'Calibri',
    'Calibri Light',
    'Cambria',
    'Candara',
    'Consolas',
    'Constantia',
    'Corbel',
    'Courier New',
    'Georgia',
    'Segoe UI',
    'Symbol',
    'Tahoma',
    'Times New Roman',
    'Trebuchet MS',
    'Verdana',
    'Wingdings',
  ].map((f) => f.toLowerCase()),
)

// PDFium path segment types (fpdf_edit.h)
const SEG_LINETO = 0
const SEG_BEZIERTO = 1
const SEG_MOVETO = 2

/** cubic → quadratic approximation tolerance, in font units */
const QUAD_TOLERANCE = 1
/** a glyph with more points than this is not text (and too big for one face) */
const MAX_GLYPH_POINTS = 4000
/** the document's faces stop taking glyphs past this (CJK documents) */
const MAX_GLYPHS_PER_FACE = 3000
/** space advance when the subset has no space glyph: a quarter em */
const DEFAULT_SPACE_ADVANCE = 250

/** OS/2 fsType: restricted-license embedding; bitmap-only embedding */
const FS_TYPE_RESTRICTED = 0x0002
const FS_TYPE_BITMAP_ONLY = 0x0200

/** ascent/descent sanity range, units per em */
const MIN_ASCENT = 500
const MAX_ASCENT = 1500

interface FontState {
  /** false: not embedded, a system face, or licensed against embedding */
  usable: boolean
  ascent: number
  descent: number
  italicAngle: number
}

/**
 * Collects the outline of every (face, character) the document's visible text
 * uses, once. One collector per document: font handles are the document's.
 */
export class GlyphCollector {
  private readonly faces = new Map<string, FaceGlyphs>()
  private readonly seen = new Set<string>()
  private readonly fonts = new Map<number, FontState>()
  private scratch = 0

  constructor(private readonly m: PdfiumModule) {}

  /** the faces collected so far, and forget them (a range worker ships them once) */
  take(): FaceGlyphs[] {
    const out = [...this.faces.values()].filter((f) => f.glyphs.length > 0)
    this.faces.clear()
    return out
  }

  dispose(): void {
    if (this.scratch) this.m._free(this.scratch)
    this.scratch = 0
  }

  /**
   * The family a face of a weight beyond regular/bold is embedded under
   * ('Roboto' + 'Medium' → 'Roboto Medium'), when it can be embedded at all;
   * else the family unchanged.
   */
  familyFor(font: number, family: string, variant: string): string {
    if (!family || !this.fontState(font, family).usable) return family
    const words = family.toLowerCase().split(/\s+/)
    if (words.includes(variant.toLowerCase())) return family
    return `${family} ${variant}`
  }

  add(font: number, family: string, bold: boolean, italic: boolean, code: number): void {
    if (!font || !family || code < 0x20 || code > 0x10ffff) return
    const key = faceKey(family, bold, italic)
    const seenKey = `${key}\u0000${code}`
    if (this.seen.has(seenKey)) return
    this.seen.add(seenKey)
    const state = this.fontState(font, family)
    if (!state.usable) return
    let face = this.faces.get(key)
    if (!face) {
      face = {
        family,
        bold,
        italic,
        ascent: state.ascent,
        descent: state.descent,
        italicAngle: state.italicAngle,
        glyphs: [],
      }
      this.faces.set(key, face)
      // a face always carries a space: Word sets the line's spaces in the
      // run's font, and a fallback's space is a different width
      if (code !== 0x20) this.addGlyph(face, font, 0x20, `${key}\u0000${0x20}`)
    }
    this.addGlyph(face, font, code, seenKey)
  }

  private addGlyph(face: FaceGlyphs, font: number, code: number, seenKey: string): void {
    this.seen.add(seenKey)
    if (face.glyphs.length >= MAX_GLYPHS_PER_FACE) return
    const glyph = this.readGlyph(font, code)
    if (glyph) face.glyphs.push(glyph)
  }

  private buf(): number {
    if (!this.scratch) this.scratch = this.m._malloc(16)
    return this.scratch
  }

  private fontState(font: number, family: string): FontState {
    let state = this.fonts.get(font)
    if (state) return state
    const m = this.m
    const usable =
      !SYSTEM_FAMILIES.has(family.toLowerCase()) &&
      m._FPDFFont_GetIsEmbedded(font) === 1 &&
      embeddingAllowed(readFontData(m, font))
    const p = this.buf()
    let ascent = 0
    let descent = 0
    if (m._FPDFFont_GetAscent(font, GLYPH_UNITS_PER_EM, p)) ascent = m.HEAPF32[p >> 2]!
    if (m._FPDFFont_GetDescent(font, GLYPH_UNITS_PER_EM, p)) descent = m.HEAPF32[p >> 2]!
    if (!(ascent >= MIN_ASCENT && ascent <= MAX_ASCENT)) ascent = 800
    if (!(descent < 0 && descent >= -MAX_ASCENT)) descent = -200
    let italicAngle = 0
    if (m._FPDFFont_GetItalicAngle(font, p)) italicAngle = m.HEAPU32[p >> 2]! | 0
    state = { usable, ascent: Math.round(ascent), descent: Math.round(descent), italicAngle }
    this.fonts.set(font, state)
    return state
  }

  private readGlyph(font: number, code: number): CollectedGlyph | null {
    const m = this.m
    const p = this.buf()
    let advance: number
    if (m._FPDFFont_GetGlyphWidth(font, code, GLYPH_UNITS_PER_EM, p)) {
      advance = m.HEAPF32[p >> 2]!
    } else if (code === 0x20) {
      advance = DEFAULT_SPACE_ADVANCE
    } else {
      return null
    }
    // a subset whose /Widths leave the space out reports 0: a zero-width space
    // would glue the words together wherever the face is used
    if (code === 0x20 && !(advance > 0)) advance = DEFAULT_SPACE_ADVANCE
    if (!Number.isFinite(advance) || advance < 0 || advance > 10 * GLYPH_UNITS_PER_EM) return null
    const contours: number[][] = []
    const path = code === 0x20 ? 0 : m._FPDFFont_GetGlyphPath(font, code, GLYPH_UNITS_PER_EM)
    if (path) {
      const count = m._FPDFGlyphPath_CountGlyphSegments(path)
      if (count > MAX_GLYPH_POINTS) return null
      const segs: Array<{ type: number; x: number; y: number; close: boolean }> = []
      for (let i = 0; i < count; i++) {
        const seg = m._FPDFGlyphPath_GetGlyphPathSegment(path, i)
        if (!seg || !m._FPDFPathSegment_GetPoint(seg, p, p + 4)) return null
        segs.push({
          type: m._FPDFPathSegment_GetType(seg),
          // glyph paths are in em units whatever the requested size
          x: m.HEAPF32[p >> 2]! * GLYPH_UNITS_PER_EM,
          y: m.HEAPF32[(p >> 2) + 1]! * GLYPH_UNITS_PER_EM,
          close: m._FPDFPathSegment_GetClose(seg) === 1,
        })
      }
      contours.push(...contoursOf(segs))
    } else if (code !== 0x20 && code !== 0xa0 && !isBlankCode(code)) {
      // an ink glyph PDFium cannot outline (Type 3): leave it to the fallback
      return null
    }
    return { code, advance: Math.round(advance), contours }
  }
}

const isBlankCode = (code: number): boolean =>
  code === 0x2002 || code === 0x2003 || code === 0x2009 || code === 0x200a || code === 0x3000

function readFontData(m: PdfiumModule, font: number): Uint8Array | null {
  const lenPtr = m._malloc(8)
  try {
    m.HEAPU32[lenPtr >> 2] = 0
    m.HEAPU32[(lenPtr >> 2) + 1] = 0
    m._FPDFFont_GetFontData(font, 0, 0, lenPtr)
    const len = m.HEAPU32[lenPtr >> 2]!
    if (len <= 0 || len > 64 * 1024 * 1024) return null
    const buf = m._malloc(len)
    try {
      if (!m._FPDFFont_GetFontData(font, buf, len, lenPtr)) return null
      return m.HEAPU8.slice(buf, buf + len)
    } finally {
      m._free(buf)
    }
  } finally {
    m._free(lenPtr)
  }
}

/**
 * The font's license lets a document carry it: an sfnt's OS/2 fsType must not
 * be restricted or bitmap-only. Type 1 and bare CFF programs carry no such
 * field; the PDF embedding them already distributes them with the document.
 */
export function embeddingAllowed(data: Uint8Array | null): boolean {
  if (!data) return false
  const fsType = sfntFsType(data)
  if (fsType === null) return true
  if ((fsType & 0x000f) === FS_TYPE_RESTRICTED) return false
  return (fsType & FS_TYPE_BITMAP_ONLY) === 0
}

function sfntFsType(data: Uint8Array): number | null {
  if (data.length < 12) return null
  const view = new DataView(data.buffer, data.byteOffset, data.byteLength)
  const magic = view.getUint32(0)
  if (magic !== 0x00010000 && magic !== 0x4f54544f && magic !== 0x74727565) return null
  const numTables = view.getUint16(4)
  for (let i = 0; i < numTables; i++) {
    const rec = 12 + i * 16
    if (rec + 16 > data.length) return null
    if (view.getUint32(rec) !== 0x4f532f32) continue // 'OS/2'
    const offset = view.getUint32(rec + 8)
    if (offset + 10 > data.length) return null
    return view.getUint16(offset + 8)
  }
  return null
}

interface Seg {
  type: number
  x: number
  y: number
  close: boolean
}

/**
 * PDFium's segment list (moveto / lineto / cubic bezier triples) → TrueType
 * contours of on- and off-curve points. Cubics are split into quadratics
 * within QUAD_TOLERANCE.
 */
export function contoursOf(segs: readonly Seg[]): number[][] {
  const out: number[][] = []
  let cur: number[] | null = null
  let px = 0
  let py = 0
  const finish = () => {
    if (cur && cur.length >= 9) {
      // drop a closing point that repeats the start
      const n = cur.length
      if (cur[n - 1] === 1 && cur[n - 3] === cur[0] && cur[n - 2] === cur[1]) cur.length = n - 3
      if (cur.length >= 9) out.push(cur)
    }
    cur = null
  }
  const on = (x: number, y: number) => {
    cur!.push(Math.round(x), Math.round(y), 1)
  }
  for (let i = 0; i < segs.length; i++) {
    const s = segs[i]!
    if (s.type === SEG_MOVETO || !cur) {
      finish()
      cur = []
      px = s.x
      py = s.y
      on(px, py)
      if (s.type === SEG_MOVETO) continue
    }
    if (s.type === SEG_LINETO) {
      px = s.x
      py = s.y
      on(px, py)
    } else if (s.type === SEG_BEZIERTO) {
      const c1 = s
      const c2 = segs[i + 1]
      const end = segs[i + 2]
      if (!c2 || !end || c2.type !== SEG_BEZIERTO || end.type !== SEG_BEZIERTO) break
      i += 2
      for (const [qx, qy, ex, ey] of cubicToQuads(px, py, c1.x, c1.y, c2.x, c2.y, end.x, end.y)) {
        cur!.push(Math.round(qx), Math.round(qy), 0)
        on(ex, ey)
      }
      px = end.x
      py = end.y
      if (end.close) finish()
      continue
    }
    if (s.close) finish()
  }
  finish()
  return out
}

/** one cubic → n quadratics [ctrlX, ctrlY, endX, endY], max error ≤ QUAD_TOLERANCE */
export function cubicToQuads(
  x0: number,
  y0: number,
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  x3: number,
  y3: number,
): Array<[number, number, number, number]> {
  // the single-quadratic error of a cubic piece is √3/36·|P3 − 3P2 + 3P1 − P0|,
  // and splitting into n equal pieces divides it by n³
  const dx = x3 - 3 * x2 + 3 * x1 - x0
  const dy = y3 - 3 * y2 + 3 * y1 - y0
  const err = (Math.sqrt(3) / 36) * Math.hypot(dx, dy)
  const n = Math.min(16, Math.max(1, Math.ceil(Math.cbrt(err / QUAD_TOLERANCE))))
  const at = (t: number): [number, number] => {
    const u = 1 - t
    return [
      u * u * u * x0 + 3 * u * u * t * x1 + 3 * u * t * t * x2 + t * t * t * x3,
      u * u * u * y0 + 3 * u * u * t * y1 + 3 * u * t * t * y2 + t * t * t * y3,
    ]
  }
  const deriv = (t: number): [number, number] => {
    const u = 1 - t
    return [
      3 * u * u * (x1 - x0) + 6 * u * t * (x2 - x1) + 3 * t * t * (x3 - x2),
      3 * u * u * (y1 - y0) + 6 * u * t * (y2 - y1) + 3 * t * t * (y3 - y2),
    ]
  }
  const out: Array<[number, number, number, number]> = []
  for (let k = 0; k < n; k++) {
    const t0 = k / n
    const t1 = (k + 1) / n
    const h = t1 - t0
    // the piece as its own cubic: endpoints plus derivative-scaled controls
    const [ax, ay] = at(t0)
    const [bx, by] = at(t1)
    const [d0x, d0y] = deriv(t0)
    const [d1x, d1y] = deriv(t1)
    const c1x = ax + (d0x * h) / 3
    const c1y = ay + (d0y * h) / 3
    const c2x = bx - (d1x * h) / 3
    const c2y = by - (d1y * h) / 3
    out.push([(3 * (c1x + c2x) - ax - bx) / 4, (3 * (c1y + c2y) - ay - by) / 4, bx, by])
  }
  return out
}

/** faces collected by several range workers, one per slot; the first outline of a code wins */
export function mergeFaces(faces: readonly FaceGlyphs[]): FaceGlyphs[] {
  const out = new Map<string, { face: FaceGlyphs; codes: Set<number> }>()
  for (const face of faces) {
    const key = faceKey(face.family, face.bold, face.italic)
    let slot = out.get(key)
    if (!slot) {
      slot = { face: { ...face, glyphs: [] }, codes: new Set() }
      out.set(key, slot)
    }
    for (const g of face.glyphs) {
      if (slot.codes.has(g.code)) continue
      slot.codes.add(g.code)
      slot.face.glyphs.push(g)
    }
  }
  return [...out.values()].map((s) => s.face)
}
