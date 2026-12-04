/**
 * node:zlib for the browser: the synchronous calls the engines make, on fflate.
 * Results are Buffers, as Node returns them.
 */
import { Buffer } from 'buffer'
import {
  deflateSync as rawDeflate,
  gunzipSync as fflateGunzip,
  gzipSync as fflateGzip,
  inflateSync as rawInflate,
  unzlibSync,
  zlibSync,
} from 'fflate'

type Input = Uint8Array | ArrayBuffer | string
interface Options {
  level?: number
}

function bytes(input: Input): Uint8Array {
  if (typeof input === 'string') return new TextEncoder().encode(input)
  return input instanceof Uint8Array ? input : new Uint8Array(input)
}

const level = (options?: Options) =>
  (options?.level === undefined || options.level < 0 ? 6 : Math.min(9, options.level)) as
    0 | 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9

const out = (data: Uint8Array) => Buffer.from(data.buffer, data.byteOffset, data.byteLength)

export const inflateSync = (input: Input) => out(unzlibSync(bytes(input)))
export const inflateRawSync = (input: Input) => out(rawInflate(bytes(input)))
export const deflateSync = (input: Input, options?: Options) =>
  out(zlibSync(bytes(input), { level: level(options) }))
export const deflateRawSync = (input: Input, options?: Options) =>
  out(rawDeflate(bytes(input), { level: level(options) }))
export const gzipSync = (input: Input, options?: Options) =>
  out(fflateGzip(bytes(input), { level: level(options) }))
export const gunzipSync = (input: Input) => out(fflateGunzip(bytes(input)))
export const unzipSync = (input: Input) => {
  const data = bytes(input)
  return data[0] === 0x1f && data[1] === 0x8b ? gunzipSync(data) : inflateSync(data)
}

export function brotliDecompressSync(): never {
  throw new Error('brotli is not available in the browser')
}

const CRC_TABLE = (() => {
  const table = new Uint32Array(256)
  for (let n = 0; n < 256; n++) {
    let c = n
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1
    table[n] = c >>> 0
  }
  return table
})()

export function crc32(input: Input, initial = 0): number {
  const data = bytes(input)
  let crc = (initial ^ 0xffffffff) >>> 0
  for (let i = 0; i < data.length; i++) crc = CRC_TABLE[(crc ^ data[i]) & 0xff] ^ (crc >>> 8)
  return (crc ^ 0xffffffff) >>> 0
}

export const constants = { Z_BEST_COMPRESSION: 9, Z_DEFAULT_COMPRESSION: -1, Z_NO_COMPRESSION: 0 }

export default {
  inflateSync,
  inflateRawSync,
  deflateSync,
  deflateRawSync,
  gzipSync,
  gunzipSync,
  unzipSync,
  brotliDecompressSync,
  crc32,
  constants,
}
