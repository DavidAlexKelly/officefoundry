/**
 * Flowchart detection: labelled node boxes joined by arrowheads rasterize as
 * one picture; a table's header fills and a page of shaded paragraphs do not.
 */
import { describe, expect, it } from 'vitest'
import { detectFlowchartRegions, mergeRegions } from '../src/analyze'
import type { PdfChar, RawPath } from '../src/ir'
import { mkText } from './helpers/chars'

const PAGE = { x0: 0, y0: 0, x1: 612, y1: 858 }

const rect = (x0: number, y0: number, x1: number, y1: number, fill = '231F20'): RawPath => ({
  subpaths: [
    {
      points: [
        { x: x0, y: y0 },
        { x: x1, y: y0 },
        { x: x1, y: y1 },
        { x: x0, y: y1 },
      ],
      closed: true,
      hasCurves: false,
    },
  ],
  filled: true,
  stroked: false,
  fillColor: fill,
  strokeColor: '000000',
  strokeWidth: 0,
})

/** downward arrowhead (filled triangle) centred on x below y */
const arrowhead = (x: number, y: number): RawPath => ({
  subpaths: [
    {
      points: [
        { x: x - 5, y },
        { x: x + 5, y },
        { x, y: y - 6 },
      ],
      closed: true,
      hasCurves: false,
    },
  ],
  filled: true,
  stroked: false,
  fillColor: '231F20',
  strokeColor: '000000',
  strokeWidth: 0,
})

/** four stacked boxes with an arrowhead in each gap, labels inside */
function chart(): { paths: RawPath[]; chars: PdfChar[] } {
  const paths: RawPath[] = []
  const chars: PdfChar[] = []
  for (let i = 0; i < 4; i++) {
    const top = 500 - i * 50
    paths.push(rect(160, top - 34, 320, top, i % 2 ? 'C7C8CA' : '231F20'))
    if (i < 3) paths.push(arrowhead(240, top - 36))
    chars.push(...mkText(`Activate FE/Group ${i}`, 170, { y: top - 20, fontSize: 9 }).chars)
  }
  // row title left of the chart, side note right of it
  chars.push(...mkText('1) Action', 118, { y: 470, fontSize: 9 }).chars)
  chars.push(...mkText('*Only if FE', 328, { y: 470, fontSize: 7 }).chars)
  return { paths, chars }
}

describe('detectFlowchartRegions', () => {
  it('finds boxes joined by arrows, with their row titles and side notes', () => {
    const { paths, chars } = chart()
    const regions = detectFlowchartRegions(paths, chars, PAGE)
    expect(regions).toHaveLength(1)
    const r = regions[0]!
    expect(r.x0).toBeLessThanOrEqual(118)
    expect(r.x1).toBeGreaterThanOrEqual(360)
    expect(r.y0).toBeLessThanOrEqual(316)
    expect(r.y1).toBeGreaterThanOrEqual(500)
  })

  it('leaves boxes without arrows alone (table header fills, callout cards)', () => {
    const { paths, chars } = chart()
    const noArrows = paths.filter((p) => p.subpaths[0]!.points.length === 4)
    expect(detectFlowchartRegions(noArrows, chars, PAGE)).toEqual([])
  })

  it('does not take a page heading bar as a node', () => {
    const paths = [rect(50, 700, 560, 714), ...chart().paths.slice(1)]
    // only three node boxes remain under the full-width bar
    expect(detectFlowchartRegions(paths, chart().chars, PAGE)).toEqual([])
  })

  it('vetoes a region whose loose text is a paragraph', () => {
    const { paths, chars } = chart()
    // three tightly stacked wide lines beside the chart, outside every node
    for (let i = 0; i < 3; i++)
      chars.push(
        ...mkText('Body paragraph text that runs on across the column', 330, {
          y: 440 - i * 11,
          fontSize: 9,
        }).chars,
      )
    // a wide node beside the chart pulls the paragraph inside the region
    paths.push(rect(330, 300, 560, 320))
    expect(detectFlowchartRegions(paths, chars, PAGE)).toEqual([])
  })
})

describe('mergeRegions', () => {
  it('unions overlapping regions until none touch', () => {
    const merged = mergeRegions([
      { x0: 0, y0: 0, x1: 10, y1: 10 },
      { x0: 20, y0: 0, x1: 30, y1: 10 },
      { x0: 8, y0: 0, x1: 22, y1: 10 },
      { x0: 100, y0: 100, x1: 110, y1: 110 },
    ])
    expect(merged).toHaveLength(2)
  })
})
