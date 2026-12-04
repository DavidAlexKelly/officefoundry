import { deflateRawSync as nodeDeflateRaw, gzipSync as nodeGzip } from 'node:zlib'
import { describe, expect, it } from 'vitest'
import { deflateSync, gunzipSync, inflateRawSync, inflateSync } from '../src/node-shims/zlib'

const text = 'hello browser zlib '.repeat(5000)
const bomb = new Uint8Array(8 * 1024 * 1024) // 8 MB of zeros, a few KB compressed

describe('zlib shim', () => {
  it('round-trips like node:zlib', () => {
    expect(inflateSync(deflateSync(text)).toString()).toBe(text)
    expect(inflateRawSync(nodeDeflateRaw(Buffer.from(text))).toString()).toBe(text)
    expect(gunzipSync(nodeGzip(Buffer.from(text))).toString()).toBe(text)
  })

  it('throws once the output passes maxOutputLength', () => {
    const raw = nodeDeflateRaw(bomb)
    const gz = nodeGzip(bomb)
    expect(raw.length).toBeLessThan(64 * 1024)
    expect(() => inflateRawSync(raw, { maxOutputLength: 1024 * 1024 })).toThrow(RangeError)
    expect(() => gunzipSync(gz, { maxOutputLength: 1024 * 1024 })).toThrow(RangeError)
    expect(inflateRawSync(raw, { maxOutputLength: bomb.length }).length).toBe(bomb.length)
  })

  it('handles empty input', () => {
    expect(inflateRawSync(nodeDeflateRaw(Buffer.alloc(0))).length).toBe(0)
  })
})
