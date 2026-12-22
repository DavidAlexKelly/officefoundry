import { describe, expect, it } from 'vitest'
import {
  addElement,
  createBlankPptx,
  openPptx,
  patchSlideXml,
  savePptx,
} from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/executor'
import { deckPaletteLines } from '../src/ops/recolor-ops'
import '../src/ops/index'

const GREEN = '#3A7D44'
const PURPLE = '#7F00FF'

async function deck() {
  const opened = await openPptx(await createBlankPptx())
  const slide = opened.deck.slides[0]!
  addElement(slide, {
    kind: 'rect',
    offset: { x: 0, y: 0, cx: 1828800, cy: 914400 },
    fillColor: GREEN,
    stroke: { color: '#1E4D2B', widthEmu: 12700 },
  })
  addElement(slide, {
    kind: 'rect',
    offset: { x: 0, y: 1000000, cx: 1828800, cy: 914400 },
    fillColor: '#C00000',
  })
  addElement(slide, {
    kind: 'textbox',
    offset: { x: 2000000, y: 0, cx: 1828800, cy: 914400 },
    paragraphs: [
      {
        runs: [
          { text: 'Green ', color: GREEN },
          { text: 'black', color: '#000000' },
        ],
      },
    ],
  })
  return opened
}

const colors = (xml: string) =>
  [...xml.matchAll(/<a:srgbClr val="([0-9A-F]{6})"/gi)].map((m) => m[1]!.toUpperCase())

describe('recolor', () => {
  it('lists the colours in use with their families', async () => {
    const opened = await deck()
    const text = deckPaletteLines(opened.deck.slides)
    expect(text).toContain('#3A7D44 (green): 1 fills, 1 text runs')
    expect(text).toContain('#1E4D2B (green): 1 outlines')
    expect(text).toContain('#C00000 (red): 1 fills')
  })

  it('turns every green fill, outline and run purple, and leaves the rest', async () => {
    const opened = await deck()
    const r = runTxn(opened, { ops: [{ op: 'recolor', from: 'green', to: PURPLE }] })
    expect(r.failures ?? []).toEqual([])
    expect(r.applied).toBe(true)
    expect(r.records![0]!.after).toEqual({ fill: 1, line: 1, text: 1 })
    const reopened = await openPptx(await savePptx(opened))
    const xml = patchSlideXml(reopened.deck.slides[0]!)
    expect(colors(xml)).not.toContain('3A7D44')
    expect(colors(xml)).not.toContain('1E4D2B')
    expect(colors(xml).filter((c) => c === '7F00FF')).toHaveLength(3)
    expect(colors(xml)).toContain('C00000')
    expect(colors(xml)).toContain('000000')
  })

  it('keeps to the places asked, and refuses a colour nothing uses', async () => {
    const opened = await deck()
    const r = runTxn(opened, { ops: [{ op: 'recolor', from: GREEN, to: PURPLE, in: ['text'] }] })
    expect(r.records![0]!.after).toEqual({ fill: 0, line: 0, text: 1 })
    const none = runTxn(opened, { ops: [{ op: 'recolor', from: '#123456', to: PURPLE }] })
    expect(none.applied).toBe(false)
    expect(none.failures![0]!.error).toContain('Colours in use')
  })
})
