import { describe, expect, it } from 'vitest'
import {
  base64ToBytes,
  basename,
  bytesToBase64,
  createLocalPrefStore,
  getHost,
  mimeOf,
} from '../src'

describe('host helpers', () => {
  it('round-trips base64', () => {
    const bytes = new Uint8Array([0, 1, 2, 250, 255])
    expect(base64ToBytes(bytesToBase64(bytes))).toEqual(bytes)
    expect(base64ToBytes(`data:application/pdf;base64,${bytesToBase64(bytes)}`)).toEqual(bytes)
  })
  it('names files from host ids', () => {
    expect(basename('local/3/Budget.xlsx')).toBe('Budget.xlsx')
    expect(mimeOf('a.DOCX')).toContain('wordprocessingml')
  })
  it('keeps preferences and tells subscribers', () => {
    const prefs = createLocalPrefStore('test')
    const seen: unknown[] = []
    prefs.subscribe('theme', (v) => seen.push(v))
    prefs.set('theme', 'dark')
    expect(prefs.get('theme', 'light')).toBe('dark')
    expect(seen).toEqual(['dark'])
  })
  it('defaults to the local host', () => {
    expect(getHost().kind).toBe('local')
  })
})
