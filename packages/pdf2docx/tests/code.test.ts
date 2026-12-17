/** Code listings: monospace blocks keep their lines, indentation and plate (no wasm). */
import { describe, expect, it } from 'vitest'
import { analyzeChars, detectListBlocks, groupIntoBlocks } from '../src/analyze'
import { isCodeBlock, shadeCodeListings } from '../src/analyze/code'
import { detectFurniture, type FurniturePage } from '../src/analyze/furniture'
import type { Fill, PdfChar, TextBlock } from '../src/ir'
import { mkText } from './helpers/chars'

const MONO = { fontFamily: 'DejaVu Sans Mono', fontSize: 9, width: 9 * 0.6, spaceEms: 0.6 }
const PITCH = 11

/** lines of code at a 11pt pitch; `null` is a blank line */
function codeChars(lines: Array<string | null>, x = 80, top = 600): PdfChar[] {
  const chars: PdfChar[] = []
  lines.forEach((text, i) => {
    if (text === null) return
    const indent = text.length - text.trimStart().length
    chars.push(
      ...mkText(text.trimStart(), x + indent * MONO.width, { ...MONO, y: top - i * PITCH }).chars,
    )
  })
  return chars
}

const blocksOf = (chars: PdfChar[]): TextBlock[] =>
  detectListBlocks(groupIntoBlocks(analyzeChars(chars), { bodyLeft: 72, bodyRight: 540 }), {
    next: 0,
  })

const linesOf = (b: TextBlock): string[] => b.lines.map((l) => l.spans.map((s) => s.text).join(''))

describe('code listings', () => {
  it('keeps every line, its indentation and the blank lines between', () => {
    const blocks = blocksOf(
      codeChars([
        'import os',
        null,
        'def main():',
        '    if os.environ:',
        '        print("set")',
        '    return 0',
      ]),
    )
    expect(blocks).toHaveLength(1)
    const [code] = blocks
    expect(code!.preformatted).toBe(true)
    expect(code!.align).toBe('left')
    expect(linesOf(code!).map((t) => t.trimEnd())).toEqual([
      'import os',
      '',
      'def main():',
      '    if os.environ:',
      '        print("set")',
      '    return 0',
    ])
    expect(code!.lines.slice(1).every((l) => l.hardBreakBefore)).toBe(true)
  })

  it('joins a listing split at a wider gap into one block', () => {
    const blocks = blocksOf(codeChars(['a = 1', null, null, 'b = 2', 'c = 3']))
    expect(blocks).toHaveLength(1)
    expect(linesOf(blocks[0]!).map((t) => t.trim())).toEqual(['a = 1', '', '', 'b = 2', 'c = 3'])
  })

  it('leaves prose and numbered lines in proportional faces alone', () => {
    const chars = [
      ...mkText('1. First step of the list', 72, { y: 600 }).chars,
      ...mkText('2. Second step of the list', 72, { y: 586 }).chars,
      ...mkText('3. Third step of the list', 72, { y: 572 }).chars,
    ]
    const blocks = blocksOf(chars)
    expect(blocks.some((b) => b.preformatted)).toBe(false)
    expect(blocks.every((b) => b.list)).toBe(true)
  })

  it('does not take a single monospace word in prose for a listing', () => {
    const chars = [
      ...mkText('Run the command', 72, { y: 600 }).chars,
      ...mkText('make', 160, { ...MONO, y: 600 }).chars,
      ...mkText('before you commit any change to the tree.', 190, { y: 600 }).chars,
    ]
    const [block] = blocksOf(chars)
    expect(isCodeBlock(block!)).toBe(false)
  })

  it('shades a listing with the plate it sits on', () => {
    const [code] = blocksOf(codeChars(['x = 1', 'y = 2']))
    const plate: Fill = {
      box: { x0: code!.box.x0 - 6, x1: 540, y0: code!.box.y0 - 6, y1: code!.box.y1 + 6 },
      color: 'f5f5f5',
      z: 0,
    }
    const page: Fill = { box: { x0: 0, x1: 612, y0: 0, y1: 792 }, color: 'EEEEEE', z: 0 }
    const used = shadeCodeListings([code!], [page, plate], 612 * 792)
    expect(code!.shadingFill).toBe('F5F5F5')
    expect([...used]).toEqual([plate])
  })
})

describe('furniture: repeated body text', () => {
  it('does not take a repeated paragraph line near the top for a header', () => {
    const HEIGHT = 792
    const para = (y: number): PdfChar[] =>
      [0, 1, 2, 3, 4, 5, 6, 7, 8].flatMap(
        (i) => mkText(`queue, validates the payload ${i}`, 72, { y: y - i * 14 }).chars,
      )
    const pages: FurniturePage[] = [0, 1, 2, 3].map((index) => ({
      index,
      heightPt: HEIGHT,
      // the first line of the page is the same on every page, but it opens
      // a paragraph that runs far below the header band
      chars: [
        ...mkText('queue, validates the payload', 72, { y: HEIGHT - 60 }).chars,
        ...para(HEIGHT - 74),
      ],
    }))
    const { hf, droppedLines } = detectFurniture(pages)
    expect(hf).toHaveLength(0)
    expect(droppedLines).toBe(0)
  })
})
