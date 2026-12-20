/**
 * Backdrop panels on the dark page: a text-free filled box behind the body
 * text is remapped with that text (an SVG filter carrying the dark page's own
 * mapping), so authored black text over a light panel does not turn white on
 * a panel that stayed light.
 */
import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'
import type { TextboxDisplay } from '@genoffice/docx-engine'
import { darkPageColor, darkPageFilterMatrices } from '../src/renderer/editor/dark-page'
import {
  renderTextboxSpec,
  TEXTBOX_PANEL_CLASS,
  textboxIsPanel,
} from '../src/renderer/editor/protected-render'

/** a w×h PNG data URL (signature + IHDR only: textboxIsPanel reads no further) */
function pngUrl(w: number, h: number): string {
  const b = [137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 13, 73, 72, 68, 82]
  for (const v of [w, h]) b.push((v >>> 24) & 255, (v >>> 16) & 255, (v >>> 8) & 255, v & 255)
  b.push(8, 2, 0, 0, 0)
  return `data:image/png;base64,${btoa(String.fromCharCode(...b))}`
}

const panel = (extra: Partial<TextboxDisplay>): TextboxDisplay => ({
  paras: [{ runs: [] }],
  fill: 'E1ECEA',
  floating: true,
  behind: true,
  ...extra,
})

describe('textboxIsPanel', () => {
  it('a text-free solid-filled box behind the text is a panel', () => {
    expect(textboxIsPanel(panel({}))).toBe(true)
    expect(textboxIsPanel(panel({ paras: [{ runs: [{ text: '  ' }] }] }))).toBe(true)
  })

  it('a box with its own text keeps its authored colours (filled-box island)', () => {
    expect(textboxIsPanel(panel({ paras: [{ runs: [{ text: 'Note' }] }] }))).toBe(false)
  })

  it('only behind-text floating boxes', () => {
    expect(textboxIsPanel(panel({ behind: false }))).toBe(false)
    expect(textboxIsPanel(panel({ floating: false }))).toBe(false)
  })

  it('an unfilled box is no panel', () => {
    expect(textboxIsPanel(panel({ fill: undefined }))).toBe(false)
  })

  it('a stretched swatch picture fill is a panel, a photo is not', () => {
    expect(textboxIsPanel(panel({ fill: undefined, fillImageDataUrl: pngUrl(2, 2) }))).toBe(true)
    expect(textboxIsPanel(panel({ fill: undefined, fillImageDataUrl: pngUrl(640, 480) }))).toBe(
      false,
    )
    expect(
      textboxIsPanel(panel({ fill: undefined, fillImageDataUrl: 'data:image/jpeg;base64,/9j/' })),
    ).toBe(false)
  })

  it('the rendered box carries the panel class', () => {
    const spec = renderTextboxSpec(panel({})) as [string, Record<string, string>]
    expect(spec[1].class.split(' ')).toContain(TEXTBOX_PANEL_CLASS)
    const own = renderTextboxSpec(panel({ paras: [{ runs: [{ text: 'x' }] }] })) as [
      string,
      Record<string, string>,
    ]
    expect(own[1].class.split(' ')).not.toContain(TEXTBOX_PANEL_CLASS)
  })
})

describe('darkPageFilterMatrices', () => {
  /** feColorMatrix on one sRGB colour: each primitive clamps its result */
  function applyFilter(hex: string): string {
    let c = [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255)
    for (const values of darkPageFilterMatrices()) {
      const m = values.split(' ').map(Number)
      c = [0, 1, 2].map((r) =>
        Math.min(
          1,
          Math.max(
            0,
            m[r * 5]! * c[0]! + m[r * 5 + 1]! * c[1]! + m[r * 5 + 2]! * c[2]! + m[r * 5 + 4]!,
          ),
        ),
      )
    }
    return `#${c
      .map((v) =>
        Math.round(v * 255)
          .toString(16)
          .padStart(2, '0'),
      )
      .join('')}`
  }

  it('paints exactly the colour the text and shading twins use', () => {
    for (const hex of ['#ffffff', '#000000', '#e1ecea', '#c8d8cc', '#ff0000', '#231f20', '#808080'])
      expect(applyFilter(hex)).toBe(darkPageColor(hex))
  })

  it('styles.css applies the filter to panels on the dark page only', () => {
    const css = readFileSync(
      join(dirname(fileURLToPath(import.meta.url)), '../src/renderer/styles.css'),
      'utf8',
    )
    expect(css).toMatch(
      /\.page-dark \.doc-textbox-panel[^{]*\{\s*filter: url\('#docs-dark-page-remap'\)/,
    )
  })
})
