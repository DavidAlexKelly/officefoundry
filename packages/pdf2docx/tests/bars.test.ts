/** Heading bars → paragraph shading (pure geometry + rebuild output, no wasm). */
import { describe, expect, it } from 'vitest'
import { flatColorOf } from '../src/extract'
import { shadeBarParagraphs, type BarCandidate } from '../src/analyze/bars'
import type { Rect } from '../src/geometry'
import type { IrPage, Line, PageSection, TextBlock } from '../src/ir'
import { pagesToSaveBlocks } from '../src/rebuild'

function line(text: string, box: Rect): Line {
  return {
    spans: [
      {
        text,
        box,
        fontSize: 14,
        fontFamily: 'Helvetica',
        bold: true,
        italic: false,
        color: '222222',
        dir: 'ltr',
        script: 'latin',
      },
    ],
    box,
    baseline: box.y0 + 3,
    endsWithHyphen: false,
  }
}

function block(lines: Line[], over: Partial<TextBlock> = {}): TextBlock {
  return {
    kind: 'text',
    lines,
    box: {
      x0: Math.min(...lines.map((l) => l.box.x0)),
      y0: Math.min(...lines.map((l) => l.box.y0)),
      x1: Math.max(...lines.map((l) => l.box.x1)),
      y1: Math.max(...lines.map((l) => l.box.y1)),
    },
    align: 'left',
    firstLineIndentPt: 0,
    dir: 'ltr',
    ...over,
  }
}

const COL: Rect = { x0: 72, y0: 72, x1: 300, y1: 720 }

function section(blocks: TextBlock[]): PageSection {
  return { box: COL, columns: [{ box: COL, blocks }], gutterWidthsPt: [], dir: 'ltr' }
}

function bar(box: Rect, color = 'C9D3C5'): BarCandidate & { taken: boolean } {
  const c = { box, color, taken: false, take: () => (c.taken = true) }
  return c
}

describe('flatColorOf', () => {
  it('names the colour of a one-colour opaque picture', () => {
    const px = new Uint8Array(4 * 6)
    for (let i = 0; i < px.length; i += 4) px.set([0xc9, 0xd3, 0xc5, 255], i)
    px[4] = 0xcb // within tolerance
    expect(flatColorOf(px)).toBe('C9D3C5')
  })

  it('refuses a picture with detail or transparency', () => {
    expect(flatColorOf(new Uint8Array([0, 0, 0, 255, 200, 200, 200, 255]))).toBeNull()
    expect(flatColorOf(new Uint8Array([0, 0, 0, 255, 0, 0, 0, 0]))).toBeNull()
  })
})

describe('shadeBarParagraphs', () => {
  it('shades a heading that sits on a bar and takes the bar off the page', () => {
    const heading = block([line('1.0 OVERVIEW', { x0: 80, y0: 600, x1: 200, y1: 614 })], {
      spacingBeforePt: 20,
    })
    const next = block([line('body text', { x0: 72, y0: 570, x1: 280, y1: 580 })], {
      spacingBeforePt: 14,
    })
    const b = bar({ x0: 74, y0: 596, x1: 290, y1: 620 })
    expect(shadeBarParagraphs([section([heading, next])], [b])).toBe(1)
    expect(heading.shadingFill).toBe('C9D3C5')
    expect(heading.barBox).toEqual(b.box)
    expect(b.taken).toBe(true)
    // the bar's padding moves out of the gaps and into the paragraph
    expect(heading.spacingBeforePt).toBe(14)
    expect(next.spacingBeforePt).toBe(10)
  })

  it('leaves panels, white fills and bars holding two blocks alone', () => {
    const a = block([line('A', { x0: 80, y0: 600, x1: 120, y1: 614 })])
    const c = block([line('C', { x0: 80, y0: 560, x1: 120, y1: 574 })])
    const panel = bar({ x0: 74, y0: 400, x1: 290, y1: 620 })
    const white = bar({ x0: 74, y0: 596, x1: 290, y1: 620 }, 'FFFFFF')
    const both = bar({ x0: 74, y0: 556, x1: 290, y1: 620 })
    expect(shadeBarParagraphs([section([a, c])], [panel, white, both])).toBe(0)
    expect(a.shadingFill).toBeUndefined()
    expect([panel.taken, white.taken, both.taken]).toEqual([false, false, false])
  })

  it('leaves a bar much wider than its text alone (a panel behind a word)', () => {
    const word = block([line('Note', { x0: 200, y0: 600, x1: 230, y1: 614 })])
    const wide = bar({ x0: 74, y0: 596, x1: 290, y1: 620 })
    expect(shadeBarParagraphs([section([word])], [wide])).toBe(0)
  })

  it('splits two headings read as one paragraph at their bars', () => {
    const joined = block([
      line('FIRST', { x0: 80, y0: 600, x1: 160, y1: 614 }),
      line('SECOND', { x0: 80, y0: 570, x1: 170, y1: 584 }),
    ])
    const one = bar({ x0: 74, y0: 596, x1: 290, y1: 618 })
    const two = bar({ x0: 74, y0: 566, x1: 290, y1: 588 })
    const sec = section([joined])
    expect(shadeBarParagraphs([sec], [one, two])).toBe(2)
    const blocks = sec.columns[0]!.blocks as TextBlock[]
    expect(blocks).toHaveLength(2)
    expect(blocks.map((b) => b.lines[0]!.spans[0]!.text)).toEqual(['FIRST', 'SECOND'])
    expect(blocks.every((b) => b.shadingFill === 'C9D3C5')).toBe(true)
  })
})

describe('rebuild of a bar heading', () => {
  it('paints the bar as shading with same-colour borders padding the text', () => {
    const heading = block([line('1.0 OVERVIEW', { x0: 80, y0: 600, x1: 200, y1: 614 })], {
      shadingFill: 'C9D3C5',
      barBox: { x0: 74, y0: 594, x1: 290, y1: 622 },
    })
    const page: IrPage = {
      index: 0,
      widthPt: 612,
      heightPt: 792,
      rotation: 0,
      blocks: [heading],
      sections: [section([heading])],
      degraded: false,
      scanned: false,
      hasStructTree: false,
    }
    const { blocks } = pagesToSaveBlocks([page])
    const para = blocks.find(
      (b) => b.kind === 'generated' && JSON.stringify(b).includes('OVERVIEW'),
    )
    expect(para?.kind).toBe('generated')
    const format = (para?.kind === 'generated' ? para.block.format : undefined) ?? {}
    expect(format.shadingFill).toBe('C9D3C5')
    expect(format.borders).toBe('tlbr')
    const lines = format.borderLines as Record<string, { color: string; spacePt: number }>
    for (const side of ['t', 'l', 'b', 'r']) {
      expect(lines[side]!.color).toBe('C9D3C5')
      expect(lines[side]!.spacePt).toBeGreaterThanOrEqual(0)
      expect(lines[side]!.spacePt).toBeLessThanOrEqual(31)
    }
    // the bar reaches past the text on the right
    expect(lines.r!.spacePt).toBeGreaterThan(0)
  })
})
