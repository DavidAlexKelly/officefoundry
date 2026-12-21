/** A web page written as slides: what its boxes are painted with, as PowerPoint fills. */
import { describe, expect, it } from 'vitest'
import {
  backgroundOp,
  geometryOf,
  hasSlideSections,
  insertPlannedSlides,
  itemOps,
  ooxmlAngle,
  parseGradient,
  splitTopLevel,
  type SlidePlan,
} from '../src/main/html-slides'

describe('pages written as slides', () => {
  it('are told by data-slide', () => {
    expect(hasSlideSections('<section data-slide><h1>A</h1></section>')).toBe(true)
    expect(hasSlideSections('<div class="x" data-slide="1">')).toBe(true)
    expect(hasSlideSections('<section data-slides>')).toBe(false)
    expect(hasSlideSections('<p>data-slide</p>')).toBe(false)
  })
})

describe('gradients', () => {
  it('splits at top-level commas only', () => {
    expect(splitTopLevel('a(1, 2), b')).toEqual(['a(1, 2)', 'b'])
  })

  it('reads a linear gradient, angle and stops', () => {
    expect(
      parseGradient('linear-gradient(135deg, rgb(11, 16, 32) 0%, rgb(29, 43, 100) 100%)'),
    ).toEqual({
      stops: [
        { pos: 0, color: '#0b1020' },
        { pos: 1, color: '#1d2b64' },
      ],
      angleDeg: 135,
    })
    const g = parseGradient(
      'linear-gradient(to right, rgb(255, 0, 0), rgba(0, 0, 255, 0.5), rgb(0, 0, 0))',
    )
    expect(g?.angleDeg).toBe(90)
    expect(g?.stops.map((s) => s.pos)).toEqual([0, 0.5, 1])
    expect(g?.stops[1]!.color).toBe('#0000ff80')
  })

  it('defaults to top to bottom, and reads a plain radial', () => {
    expect(parseGradient('linear-gradient(rgb(0, 0, 0), rgb(255, 255, 255))')?.angleDeg).toBe(180)
    expect(parseGradient('radial-gradient(rgb(0, 0, 0), rgb(255, 255, 255))')?.radial).toBe(true)
  })

  it('leaves what PowerPoint cannot fill with to a picture', () => {
    expect(parseGradient('radial-gradient(at 30% 20%, rgb(0, 0, 0), rgb(1, 1, 1))')).toBeNull()
    expect(parseGradient('linear-gradient(red, blue), linear-gradient(green, red)')).toBeNull()
    expect(parseGradient('linear-gradient(rgb(0, 0, 0) 10px, rgb(1, 1, 1))')).toBeNull()
    expect(parseGradient('url("data:image/png;base64,AA")')).toBeNull()
    expect(parseGradient('repeating-linear-gradient(rgb(0, 0, 0), rgb(1, 1, 1))')).toBeNull()
  })

  it("turns CSS angles into PowerPoint's", () => {
    expect(ooxmlAngle(180)).toBe(90)
    expect(ooxmlAngle(90)).toBe(0)
    expect(ooxmlAngle(0)).toBe(270)
  })
})

describe('corner radius', () => {
  it('makes rectangles, rounded rectangles and ellipses', () => {
    expect(geometryOf('0px', 100, 50)).toEqual({ kind: 'rect' })
    expect(geometryOf('10px', 100, 50)).toEqual({ kind: 'roundRect', adj: 20000 })
    expect(geometryOf('999px', 100, 40)).toEqual({ kind: 'roundRect', adj: 50000 })
    expect(geometryOf('50%', 100, 40)).toEqual({ kind: 'ellipse' })
    expect(geometryOf('40px', 80, 80)).toEqual({ kind: 'ellipse' })
  })
})

describe('the plan as ops', () => {
  const k = 9525 // EMU per px on a 13.333 in slide 1280 px wide

  it('makes text boxes in points, at the measured place', () => {
    const { make } = itemOps(
      {
        kind: 'text',
        box: { x: 80, y: 64, w: 400, h: 80 },
        text: {
          paragraphs: [
            {
              runs: [{ text: 'Hi', sizePx: 64, bold: true, color: '#ffffff' }],
              align: 'left',
              lineHeight: 1.5,
            },
          ],
          insets: { l: 0, t: 0, r: 0, b: 0 },
          wrap: false,
        },
      },
      2,
      k,
    )
    expect(make).toMatchObject({
      op: 'addElement',
      target: { slide: 2 },
      kind: 'textbox',
      offset: { x: 80 * k, y: 64 * k, cx: 400 * k, cy: 80 * k },
      paragraphs: [
        {
          runs: [{ text: 'Hi', fontSize: 48, bold: true, color: '#ffffff' }],
          align: 'left',
          lineSpacingPct: 125,
        },
      ],
      bodyPr: { wrap: 'none', anchor: 't' },
    })
  })

  it('fills a gradient shape once it is made', () => {
    const { make, then } = itemOps(
      {
        kind: 'shape',
        box: { x: 0, y: 0, w: 100, h: 40 },
        geometry: { kind: 'roundRect', adj: 50000 },
        paint: {
          kind: 'gradient',
          gradient: {
            stops: [
              { pos: 0, color: '#ff7a59' },
              { pos: 1, color: '#ffb347' },
            ],
            angleDeg: 90,
          },
        },
      },
      0,
      k,
    )
    expect(make).toMatchObject({ kind: 'roundRect', fill: '#ff7a59', adjustments: { adj: 50000 } })
    expect(then?.('e_1')).toEqual({
      op: 'setFill',
      target: { slide: 0, el: 'e_1' },
      fill: {
        stops: [
          { pos: 0, color: '#ff7a59' },
          { pos: 1, color: '#ffb347' },
        ],
        angle: 0,
      },
    })
  })

  it('sets a two-stop gradient background', () => {
    expect(
      backgroundOp(
        {
          kind: 'gradient',
          gradient: {
            stops: [
              { pos: 0, color: '#000000' },
              { pos: 1, color: '#ffffffcc' },
            ],
            angleDeg: 180,
          },
        },
        1,
      ),
    ).toEqual({
      op: 'setBackground',
      target: { slide: 1 },
      kind: 'gradient',
      from: '#000000',
      to: '#ffffff',
      angleDeg: 90,
    })
  })

  it('adds each slide, keeps going past an object the deck refuses, and sets notes', () => {
    const plan: SlidePlan = {
      background: { kind: 'solid', color: '#0b1020' },
      items: [
        { kind: 'picture', box: { x: 0, y: 0, w: 10, h: 10 }, dataUrl: 'data:bad' },
        {
          kind: 'shape',
          box: { x: 0, y: 0, w: 10, h: 10 },
          geometry: { kind: 'rect' },
          paint: {
            kind: 'gradient',
            gradient: {
              stops: [
                { pos: 0, color: '#000000' },
                { pos: 1, color: '#ffffff' },
              ],
              angleDeg: 0,
            },
          },
        },
      ],
      notes: 'Say hello',
    }
    const seen: string[][] = []
    const ok = insertPlannedSlides([plan], 1, k, (ops) => {
      seen.push(ops.map((o) => o.op as string))
      const refused = ops.some((o) => o.op === 'addPicture')
      return { applied: !refused, created: ops.map((o, i) => (refused ? undefined : `e_${i}`)) }
    })
    expect(ok).toBe(true)
    expect(seen).toEqual([
      ['addBlankSlide'],
      ['setBackground'],
      ['addPicture', 'addElement'],
      ['addPicture'],
      ['addElement'],
      ['setFill'],
      ['setNotes'],
    ])
  })
})
