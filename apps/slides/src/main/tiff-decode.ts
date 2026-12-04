/**
 * TIFF → PNG transcoding. Browsers cannot decode TIFF, so pictures embedded as
 * ppt/media/*.tif(f) would render as blank placeholders. Decode with UTIF
 * (pure JS) and re-encode as PNG for display; the original
 * TIFF bytes stay untouched in the package so saving preserves them
 * byte-for-byte.
 */
import { zlibSync } from 'fflate'
import UTIF from 'utif2'

const CRC_TABLE = (() => {
  const table = new Uint32Array(256)
  for (let n = 0; n < 256; n++) {
    let c = n
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1
    table[n] = c >>> 0
  }
  return table
})()

function crc32(bytes: Uint8Array): number {
  let c = 0xffffffff
  for (let i = 0; i < bytes.length; i++) c = CRC_TABLE[(c ^ bytes[i]) & 0xff] ^ (c >>> 8)
  return (c ^ 0xffffffff) >>> 0
}

function chunk(type: string, data: Uint8Array): Uint8Array {
  const out = new Uint8Array(12 + data.length)
  const view = new DataView(out.buffer)
  view.setUint32(0, data.length)
  for (let i = 0; i < 4; i++) out[4 + i] = type.charCodeAt(i)
  out.set(data, 8)
  view.setUint32(8 + data.length, crc32(out.subarray(4, 8 + data.length)))
  return out
}

/** RGBA pixels → PNG bytes, synchronously (the media resolver is synchronous) */
function encodePng(rgba: Uint8Array, width: number, height: number): Uint8Array {
  const header = new Uint8Array(13)
  const hv = new DataView(header.buffer)
  hv.setUint32(0, width)
  hv.setUint32(4, height)
  header[8] = 8 // bit depth
  header[9] = 6 // RGBA
  const stride = width * 4
  const raw = new Uint8Array((stride + 1) * height)
  for (let y = 0; y < height; y++)
    raw.set(rgba.subarray(y * stride, (y + 1) * stride), y * (stride + 1) + 1)
  const parts = [
    new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', header),
    chunk('IDAT', zlibSync(raw, { level: 6 })),
    chunk('IEND', new Uint8Array(0)),
  ]
  const png = new Uint8Array(parts.reduce((n, p) => n + p.length, 0))
  let at = 0
  for (const part of parts) {
    png.set(part, at)
    at += part.length
  }
  return png
}

export interface DecodedTiff {
  png: Uint8Array
  width: number
  height: number
}

/** Pixel budget: a crafted ppt/media/*.tif with giant IFD dims would exhaust
 *  the tab's memory (UTIF's buffer, toRGBA8's w*h*4 bytes and the PNG rows are
 *  all alive at once). Fail closed (blank placeholder) past 80MP or 32767px
 *  per side (a 600 dpi A3 scan is ~69MP). */
const MAX_TIFF_PIXELS = 80 * 1024 * 1024
/** more pages than any real TIFF in a deck carries */
const MAX_TIFF_IFDS = 256

/**
 * Walk the top-level IFD chain before UTIF does: UTIF follows "next IFD"
 * offsets with no visited set, so a chain that points back on itself loops
 * forever. False for a cycle, an offset outside the file, or too many pages.
 */
export function tiffIfdChainOk(bytes: Uint8Array): boolean {
  if (bytes.length < 8) return false
  const little = bytes[0] === 0x49 && bytes[1] === 0x49
  const big = bytes[0] === 0x4d && bytes[1] === 0x4d
  if (!little && !big) return false
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const u16 = (at: number) => view.getUint16(at, little)
  const u32 = (at: number) => view.getUint32(at, little)
  if (u16(2) !== 42) return false // BigTIFF (43) is not decoded either
  const seen = new Set<number>()
  let ifd = u32(4)
  while (ifd !== 0) {
    if (seen.has(ifd) || seen.size >= MAX_TIFF_IFDS) return false
    seen.add(ifd)
    if (ifd + 2 > bytes.length) return false
    const next = ifd + 2 + u16(ifd) * 12
    if (next + 4 > bytes.length) return false
    ifd = u32(next)
  }
  return seen.size > 0
}
const MAX_TIFF_DIM = 32767

function tiffDimsOk(width: unknown, height: unknown): width is number {
  return (
    typeof width === 'number' &&
    typeof height === 'number' &&
    Number.isInteger(width) &&
    Number.isInteger(height) &&
    width > 0 &&
    height > 0 &&
    width <= MAX_TIFF_DIM &&
    height <= MAX_TIFF_DIM &&
    width * height <= MAX_TIFF_PIXELS
  )
}

export function tiffToPng(bytes: Uint8Array): DecodedTiff | null {
  try {
    if (!tiffIfdChainOk(bytes)) return null
    const buf = Buffer.from(bytes)
    const ifds = UTIF.decode(buf)
    if (!ifds.length) return null
    // Multi-page/multi-resolution TIFFs: pick the largest page within budget.
    // UTIF only fills .width/.height during decodeImage (which allocates the
    // pixels), so read the raw header tags (t256/t257) for the budget check
    // and decodeImage solely the chosen page.
    const headerDims = (ifd: Record<string, unknown>): { width: unknown; height: unknown } => ({
      width: Array.isArray(ifd.t256) ? ifd.t256[0] : (ifd as { width?: unknown }).width,
      height: Array.isArray(ifd.t257) ? ifd.t257[0] : (ifd as { height?: unknown }).height,
    })
    let page: (typeof ifds)[number] | null = null
    let pagePixels = 0
    for (const ifd of ifds) {
      const dims = headerDims(ifd)
      if (!tiffDimsOk(dims.width, dims.height)) continue
      const cur = dims.width * (dims.height as number)
      if (!page || cur > pagePixels) {
        page = ifd
        pagePixels = cur
      }
    }
    if (!page) return null
    UTIF.decodeImage(buf, page)
    const width = page.width as number
    const height = page.height as number
    if (!tiffDimsOk(width, height)) return null
    const rgba = UTIF.toRGBA8(page)
    return { png: encodePng(rgba, width, height), width, height }
  } catch {
    return null
  }
}
