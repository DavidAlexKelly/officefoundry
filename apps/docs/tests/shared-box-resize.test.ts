/**
 * A drawing sharing its paragraph with others (a converted PDF page anchors
 * all its panels in one) gets its own corner grip when selected; lines, turned
 * shapes and group members keep the sizes they have.
 */
import { describe, expect, it } from 'vitest'
import type { TextboxDisplay } from '@genoffice/docx-engine'
import { resizableSharedBox } from '../src/renderer/editor/shared-box-resize'

const box = (extra: Partial<TextboxDisplay>): TextboxDisplay => ({
  paras: [],
  floating: true,
  widthPx: 326,
  heightPx: 25,
  ...extra,
})

describe('resizableSharedBox', () => {
  it('a panel, a picture or a shape can be sized from its corner', () => {
    expect(resizableSharedBox(box({ picture: true, fillImageDataUrl: 'data:,' }))).toBe(true)
    expect(resizableSharedBox(box({ prst: 'roundRect', fill: 'C8D8CC' }))).toBe(true)
  })

  it('lines, turned shapes and group members are not', () => {
    expect(resizableSharedBox(box({ prst: 'line' }))).toBe(false)
    expect(resizableSharedBox(box({ lineVert: true }))).toBe(false)
    expect(resizableSharedBox(box({ rotDeg: 30 }))).toBe(false)
    expect(resizableSharedBox(box({ grouped: true }))).toBe(false)
    expect(resizableSharedBox(box({ widthPx: 0 }))).toBe(false)
    expect(resizableSharedBox(undefined)).toBe(false)
  })
})
