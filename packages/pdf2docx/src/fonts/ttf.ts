/**
 * A minimal TrueType writer: one face from collected glyph outlines, with the
 * tables Windows (GDI/DirectWrite), macOS and browsers require to load an
 * embedded font — head, hhea, maxp, OS/2, hmtx, cmap, loca, glyf, name, post.
 * No hinting: the outlines render unhinted, which is how Word draws scaled
 * text anyway.
 */
import { GLYPH_UNITS_PER_EM, type FaceGlyphs } from './glyphs'

const MAX_UINT16 = 0xffff
/** 2024-01-01T00:00:00Z in the sfnt LONGDATETIME epoch (1904) */
const FONT_DATE = 3786825600

interface Glyph {
  advance: number
  contours: number[][]
  xMin: number
  yMin: number
  xMax: number
  yMax: number
  points: number
}

/** big-endian byte sink */
class Out {
  private bytes: number[] = []
  u8(v: number): this {
    this.bytes.push(v & 0xff)
    return this
  }
  u16(v: number): this {
    return this.u8(v >> 8).u8(v)
  }
  i16(v: number): this {
    return this.u16(v < 0 ? v + 0x10000 : v)
  }
  u32(v: number): this {
    return this.u16((v >>> 16) & MAX_UINT16).u16(v & MAX_UINT16)
  }
  /** 16.16 fixed */
  fixed(v: number): this {
    return this.u32(Math.round(v * 65536) >>> 0)
  }
  zeros(n: number): this {
    for (let i = 0; i < n; i++) this.bytes.push(0)
    return this
  }
  ascii(s: string, n: number): this {
    for (let i = 0; i < n; i++) this.u8(i < s.length ? s.charCodeAt(i) : 0x20)
    return this
  }
  raw(b: Uint8Array | number[]): this {
    for (const v of b) this.bytes.push(v)
    return this
  }
  get length(): number {
    return this.bytes.length
  }
  done(): Uint8Array {
    return Uint8Array.from(this.bytes)
  }
}

const clampI16 = (v: number): number => Math.max(-32768, Math.min(32767, Math.round(v)))

function glyphOf(advance: number, contours: number[][]): Glyph {
  let xMin = 0
  let yMin = 0
  let xMax = 0
  let yMax = 0
  let points = 0
  let first = true
  const kept: number[][] = []
  for (const c of contours) {
    const pts: number[] = []
    for (let i = 0; i + 2 < c.length; i += 3) {
      const x = clampI16(c[i]!)
      const y = clampI16(c[i + 1]!)
      pts.push(x, y, c[i + 2] ? 1 : 0)
      if (first) {
        xMin = xMax = x
        yMin = yMax = y
        first = false
      } else {
        xMin = Math.min(xMin, x)
        xMax = Math.max(xMax, x)
        yMin = Math.min(yMin, y)
        yMax = Math.max(yMax, y)
      }
    }
    if (pts.length >= 9) {
      kept.push(pts)
      points += pts.length / 3
    }
  }
  return {
    advance: Math.max(0, Math.min(MAX_UINT16, advance)),
    contours: kept,
    xMin,
    yMin,
    xMax,
    yMax,
    points,
  }
}

/** glyf entry of a simple glyph; empty for a glyph without contours */
function glyfEntry(g: Glyph): Uint8Array {
  if (g.contours.length === 0) return new Uint8Array(0)
  const o = new Out()
  o.i16(g.contours.length).i16(g.xMin).i16(g.yMin).i16(g.xMax).i16(g.yMax)
  let end = -1
  for (const c of g.contours) {
    end += c.length / 3
    o.u16(end)
  }
  o.u16(0) // instructionLength
  // flags: on-curve bit only; every coordinate written as a signed 16-bit delta
  for (const c of g.contours) for (let i = 2; i < c.length; i += 3) o.u8(c[i] ? 1 : 0)
  let prev = 0
  for (const c of g.contours) {
    for (let i = 0; i < c.length; i += 3) {
      o.i16(c[i]! - prev)
      prev = c[i]!
    }
  }
  prev = 0
  for (const c of g.contours) {
    for (let i = 1; i < c.length; i += 3) {
      o.i16(c[i]! - prev)
      prev = c[i]!
    }
  }
  while (o.length % 4 !== 0) o.u8(0)
  return o.done()
}

/** cmap: format 4 (BMP) under 3/1 and 0/3, format 12 under 3/10 when astral codes exist */
function cmapTable(codes: number[]): Uint8Array {
  // glyph ids follow the sorted codes from 1
  const astral = codes.some((c) => c > 0xffff)
  // runs of consecutive codes: consecutive glyph ids too, so one idDelta each
  const runs: Array<{ start: number; end: number; gid: number }> = []
  codes.forEach((code, i) => {
    if (code > 0xfffe) return
    const last = runs[runs.length - 1]
    if (last && last.end + 1 === code) last.end = code
    else runs.push({ start: code, end: code, gid: i + 1 })
  })
  runs.push({ start: 0xffff, end: 0xffff, gid: 0 })
  const segX2 = runs.length * 2
  let searchRange = 2
  let entrySelector = 0
  while (searchRange * 2 <= segX2) {
    searchRange *= 2
    entrySelector++
  }
  const f4 = new Out()
  f4.u16(4)
    .u16(16 + runs.length * 8)
    .u16(0)
  f4.u16(segX2)
    .u16(searchRange)
    .u16(entrySelector)
    .u16(segX2 - searchRange)
  for (const r of runs) f4.u16(r.end)
  f4.u16(0)
  for (const r of runs) f4.u16(r.start)
  for (const r of runs) f4.u16(r.start === 0xffff ? 1 : (r.gid - r.start) & MAX_UINT16)
  for (let i = 0; i < runs.length; i++) f4.u16(0)

  let f12: Uint8Array | null = null
  if (astral) {
    const groups: Array<{ start: number; end: number; gid: number }> = []
    codes.forEach((code, i) => {
      const last = groups[groups.length - 1]
      if (last && last.end + 1 === code) last.end = code
      else groups.push({ start: code, end: code, gid: i + 1 })
    })
    const o = new Out()
    o.u16(12)
      .u16(0)
      .u32(16 + groups.length * 12)
      .u32(0)
      .u32(groups.length)
    for (const g of groups) o.u32(g.start).u32(g.end).u32(g.gid)
    f12 = o.done()
  }

  const f4b = f4.done()
  const subtables: Array<[number, number, Uint8Array]> = [
    [0, 3, f4b],
    [3, 1, f4b],
  ]
  if (f12) subtables.push([3, 10, f12])
  const o = new Out()
  o.u16(0).u16(subtables.length)
  // 0/3 and 3/1 share one format 4 body
  const headerLen = 4 + subtables.length * 8
  const f4Offset = headerLen
  const f12Offset = headerLen + f4b.length
  for (const [pid, eid, body] of subtables) {
    o.u16(pid)
      .u16(eid)
      .u32(body === f4b ? f4Offset : f12Offset)
  }
  o.raw(f4b)
  if (f12) o.raw(f12)
  return o.done()
}

function nameTable(records: Array<[number, string]>): Uint8Array {
  const strings = records.map(([, s]) => {
    const b: number[] = []
    for (const ch of s) {
      const cp = ch.codePointAt(0)!
      if (cp > 0xffff) {
        const v = cp - 0x10000
        const hi = 0xd800 + (v >> 10)
        const lo = 0xdc00 + (v & 0x3ff)
        b.push(hi >> 8, hi & 0xff, lo >> 8, lo & 0xff)
      } else {
        b.push(cp >> 8, cp & 0xff)
      }
    }
    return b
  })
  const o = new Out()
  o.u16(0)
    .u16(records.length)
    .u16(6 + records.length * 12)
  let offset = 0
  records.forEach(([id], i) => {
    o.u16(3).u16(1).u16(0x409).u16(id).u16(strings[i]!.length).u16(offset)
    offset += strings[i]!.length
  })
  for (const s of strings) o.raw(s)
  return o.done()
}

/** a PostScript name: printable ASCII without spaces or delimiters, ≤ 63 chars */
export function postScriptName(family: string, style: string): string {
  const clean = (s: string) => s.replace(/[^\x21-\x7e]|[[\](){}<>/%]/g, '')
  const base = clean(family) || 'Font'
  return `${base}-${clean(style)}`.slice(0, 63)
}

const styleName = (bold: boolean, italic: boolean): string =>
  bold && italic ? 'Bold Italic' : bold ? 'Bold' : italic ? 'Italic' : 'Regular'

function checksum(data: Uint8Array): number {
  let sum = 0
  const padded = data.length + ((4 - (data.length % 4)) % 4)
  for (let i = 0; i < padded; i += 4) {
    const v =
      ((data[i] ?? 0) << 24) |
      ((data[i + 1] ?? 0) << 16) |
      ((data[i + 2] ?? 0) << 8) |
      (data[i + 3] ?? 0)
    sum = (sum + (v >>> 0)) >>> 0
  }
  return sum
}

/** Unicode ranges (OS/2 ulUnicodeRange bit) for the blocks text commonly uses */
const UNICODE_RANGES: Array<[number, number, number]> = [
  [0x0000, 0x007f, 0],
  [0x0080, 0x00ff, 1],
  [0x0100, 0x017f, 2],
  [0x0180, 0x024f, 3],
  [0x0370, 0x03ff, 7],
  [0x0400, 0x04ff, 9],
  [0x2000, 0x206f, 31],
  [0x20a0, 0x20cf, 33],
  [0x2100, 0x214f, 37],
  [0x2190, 0x21ff, 37],
  [0x2200, 0x22ff, 38],
  [0x2500, 0x257f, 43],
  [0x25a0, 0x25ff, 45],
  [0x2600, 0x26ff, 46],
]

/**
 * The face as a TrueType font file, or null when it has no glyphs. Glyph 0 is
 * an empty .notdef; glyphs 1… follow the faces' code points in order.
 */
export function buildTrueType(face: FaceGlyphs): Uint8Array | null {
  const byCode = new Map<number, { advance: number; contours: number[][] }>()
  for (const g of face.glyphs) if (!byCode.has(g.code)) byCode.set(g.code, g)
  // a no-break space is a space
  const space = byCode.get(0x20)
  if (space && !byCode.has(0xa0)) byCode.set(0xa0, { advance: space.advance, contours: [] })
  const codes = [...byCode.keys()].sort((a, b) => a - b)
  if (codes.length === 0) return null
  const em = GLYPH_UNITS_PER_EM
  const glyphs: Glyph[] = [glyphOf(Math.round(em / 2), [])]
  for (const code of codes) {
    const g = byCode.get(code)!
    glyphs.push(glyphOf(g.advance, g.contours))
  }
  if (glyphs.length > MAX_UINT16) return null

  // ── glyf + loca ──
  const glyfParts = glyphs.map(glyfEntry)
  const loca = new Out()
  let off = 0
  for (const part of glyfParts) {
    loca.u32(off)
    off += part.length
  }
  loca.u32(off)
  const glyf = new Out()
  for (const part of glyfParts) glyf.raw(part)

  const inked = glyphs.filter((g) => g.contours.length > 0)
  const xMin = Math.min(0, ...inked.map((g) => g.xMin))
  const yMin = Math.min(0, ...inked.map((g) => g.yMin))
  const xMax = Math.max(0, ...inked.map((g) => g.xMax))
  const yMax = Math.max(0, ...inked.map((g) => g.yMax))
  const advanceMax = Math.max(...glyphs.map((g) => g.advance))
  const minLsb = Math.min(0, ...inked.map((g) => g.xMin))
  const minRsb = Math.min(0, ...inked.map((g) => g.advance - g.xMax))
  const xMaxExtent = Math.max(0, ...inked.map((g) => g.xMax))
  const ascent = clampI16(face.ascent)
  const descent = clampI16(face.descent)
  const bold = face.bold
  const italic = face.italic

  // ── head ──
  const head = new Out()
  head.fixed(1).fixed(1).u32(0).u32(0x5f0f3cf5)
  head.u16(0x000b) // baseline y=0, lsb at x=0 for hinting, integer ppem, … (no instructions anyway)
  // created/modified: 2024-01-01, in seconds since 1904
  head.u16(em).u32(0).u32(FONT_DATE).u32(0).u32(FONT_DATE)
  head.i16(xMin).i16(yMin).i16(xMax).i16(yMax)
  head.u16((bold ? 1 : 0) | (italic ? 2 : 0))
  head.u16(8).i16(2).i16(1).i16(0)

  // ── hhea ──
  const hhea = new Out()
  hhea.fixed(1).i16(ascent).i16(descent).i16(0)
  hhea.u16(advanceMax).i16(minLsb).i16(minRsb).i16(xMaxExtent)
  hhea
    .i16(italic ? 100 : 1)
    .i16(italic ? Math.round(100 * Math.tan((-face.italicAngle * Math.PI) / 180)) : 0)
  hhea.i16(0).zeros(8).i16(0).u16(glyphs.length)

  // ── maxp (1.0: TrueType outlines) ──
  const maxp = new Out()
  maxp.fixed(1).u16(glyphs.length)
  maxp.u16(Math.max(0, ...glyphs.map((g) => g.points)))
  maxp.u16(Math.max(0, ...glyphs.map((g) => g.contours.length)))
  maxp.u16(0).u16(0).u16(2).zeros(16)

  // ── hmtx ──
  const hmtx = new Out()
  for (const g of glyphs) hmtx.u16(g.advance).i16(g.contours.length > 0 ? g.xMin : 0)

  // ── OS/2 (version 4) ──
  const os2 = new Out()
  const spaced = glyphs.slice(1).filter((g) => g.advance > 0)
  const avg = spaced.length ? spaced.reduce((n, g) => n + g.advance, 0) / spaced.length : em / 2
  let range1 = 0
  let range2 = 0
  for (const code of codes) {
    for (const [lo, hi, bit] of UNICODE_RANGES) {
      if (code < lo || code > hi) continue
      if (bit < 32) range1 |= 1 << bit
      else range2 |= 1 << (bit - 32)
    }
  }
  const glyphFor = (code: number): Glyph | undefined => {
    const i = codes.indexOf(code)
    return i >= 0 ? glyphs[i + 1] : undefined
  }
  const xHeight = glyphFor(0x78)?.yMax ?? Math.round(ascent * 0.7)
  const capHeight = glyphFor(0x48)?.yMax ?? Math.round(ascent * 0.9)
  os2
    .u16(4)
    .i16(Math.round(avg))
    .u16(bold ? 700 : 400)
    .u16(5)
  os2.u16(0x0008) // fsType: editable embedding
  const sub = Math.round(em * 0.65)
  os2
    .i16(sub)
    .i16(sub)
    .i16(0)
    .i16(Math.round(em * 0.14))
  os2
    .i16(sub)
    .i16(sub)
    .i16(0)
    .i16(Math.round(em * 0.48))
  os2.i16(Math.round(em * 0.05)).i16(Math.round(em * 0.26))
  os2.i16(0) // sFamilyClass
  os2.zeros(10) // panose: any
  os2
    .u32(range1 >>> 0)
    .u32(range2 >>> 0)
    .u32(0)
    .u32(0)
  os2.ascii('NONE', 4)
  // fsSelection: italic / bold / regular, + USE_TYPO_METRICS
  os2.u16((italic ? 0x01 : 0) | (bold ? 0x20 : 0) | (!bold && !italic ? 0x40 : 0) | 0x80)
  os2.u16(Math.min(codes[0]!, MAX_UINT16)).u16(Math.min(codes[codes.length - 1]!, MAX_UINT16))
  os2.i16(ascent).i16(descent).i16(0)
  os2.u16(Math.max(ascent, yMax)).u16(Math.max(-descent, -yMin))
  os2.u32(1).u32(0) // code pages: Latin 1
  os2.i16(xHeight).i16(capHeight).u16(0).u16(0x20).u16(1)

  // ── post (3.0: no glyph names) ──
  const post = new Out()
  post
    .fixed(3)
    .fixed(face.italicAngle)
    .i16(-Math.round(em * 0.1))
    .i16(Math.round(em * 0.05))
  post.u32(0).zeros(16)

  // ── name ──
  const style = styleName(bold, italic)
  const ps = postScriptName(face.family, style)
  const name = nameTable([
    [1, face.family],
    [2, style],
    [3, `${ps};converted`],
    [4, style === 'Regular' ? face.family : `${face.family} ${style}`],
    [5, 'Version 1.000'],
    [6, ps],
  ])

  const tables: Array<[string, Uint8Array]> = [
    ['OS/2', os2.done()],
    ['cmap', cmapTable(codes)],
    ['glyf', glyf.done()],
    ['head', head.done()],
    ['hhea', hhea.done()],
    ['hmtx', hmtx.done()],
    ['loca', loca.done()],
    ['maxp', maxp.done()],
    ['name', name],
    ['post', post.done()],
  ]
  return assemble(tables)
}

function assemble(tables: Array<[string, Uint8Array]>): Uint8Array {
  tables.sort((a, b) => (a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0))
  const n = tables.length
  let searchRange = 1
  let entrySelector = 0
  while (searchRange * 2 <= n) {
    searchRange *= 2
    entrySelector++
  }
  searchRange *= 16
  const dir = new Out()
  dir
    .u32(0x00010000)
    .u16(n)
    .u16(searchRange)
    .u16(entrySelector)
    .u16(n * 16 - searchRange)
  let offset = 12 + n * 16
  const placed: Array<{ tag: string; data: Uint8Array; offset: number }> = []
  for (const [tag, data] of tables) {
    placed.push({ tag, data, offset })
    offset += data.length + ((4 - (data.length % 4)) % 4)
  }
  for (const { tag, data, offset: at } of placed) {
    dir.ascii(tag, 4).u32(checksum(data)).u32(at).u32(data.length)
  }
  const out = new Uint8Array(offset)
  out.set(dir.done(), 0)
  let headAt = -1
  for (const { tag, data, offset: at } of placed) {
    out.set(data, at)
    if (tag === 'head') headAt = at
  }
  // head.checkSumAdjustment makes the whole file sum to 0xB1B0AFBA
  const adjust = (0xb1b0afba - checksum(out)) >>> 0
  new DataView(out.buffer).setUint32(headAt + 8, adjust)
  return out
}
