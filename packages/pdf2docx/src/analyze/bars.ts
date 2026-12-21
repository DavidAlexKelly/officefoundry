/**
 * Heading bars → paragraph shading. A contents page or a rulebook sets its
 * headings on coloured bars: a filled rectangle (or a one-colour picture) a
 * little larger than the heading's text. Rebuilt as a picture pinned to the
 * page, the bar stays put while the text reflows around it, and the two drift
 * apart. Rebuilt as the paragraph's own shading (plus borders in the same
 * colour whose spacing pads the text the way the bar does), it is part of the
 * paragraph and moves with it.
 *
 * A bar qualifies when it holds exactly one text block of its column, hugs it
 * (no wider margin around the text than a padded bar has), and is not page
 * background. A block whose lines sit on several bars (two headings set one
 * under the other, read as one paragraph) is split at the bars first.
 */
import type { Rect } from '../geometry'
import type { PageBlock, PageSection, TextBlock } from '../ir'

/** a bar the pass may take: where it is, its colour, and how to drop the picture */
export interface BarCandidate {
  box: Rect
  /** hex RRGGBB */
  color: string
  /** removes the bar's picture from the page once its paragraph paints it */
  take: () => void
}

/** a text edge may poke out of its bar by this much (ink boxes overshoot) */
const EDGE_TOL_PT = 3
/** most padding a bar shows above or below its text (w:space tops out at 31pt) */
const MAX_PAD_V_PT = 14
/** most padding a bar shows beside its text */
const MAX_PAD_H_PT = 31
/** taller than this it is a panel, not a heading bar */
const MAX_BAR_HEIGHT_PT = 72
/** near-white fills are paper */
const WHITE_RE = /^F[A-F]F[A-F]F[A-F]$/i

const centerY = (r: Rect) => (r.y0 + r.y1) / 2
const centerX = (r: Rect) => (r.x0 + r.x1) / 2
const holdsPoint = (r: Rect, x: number, y: number) =>
  x >= r.x0 && x <= r.x1 && y >= r.y0 && y <= r.y1

function unionBox(boxes: readonly Rect[]): Rect {
  return {
    x0: Math.min(...boxes.map((b) => b.x0)),
    y0: Math.min(...boxes.map((b) => b.y0)),
    x1: Math.max(...boxes.map((b) => b.x1)),
    y1: Math.max(...boxes.map((b) => b.y1)),
  }
}

/** whether `bar` hugs `box` the way a heading bar hugs its heading */
function hugs(bar: Rect, box: Rect): boolean {
  const barH = bar.y1 - bar.y0
  if (barH > MAX_BAR_HEIGHT_PT) return false
  // the text lies inside the bar
  if (bar.x0 > box.x0 + EDGE_TOL_PT || bar.x1 < box.x1 - EDGE_TOL_PT) return false
  if (bar.y0 > box.y0 + EDGE_TOL_PT || bar.y1 < box.y1 - EDGE_TOL_PT) return false
  // and the bar is not much more than the text: padding, not a panel
  if (box.y0 - bar.y0 > MAX_PAD_V_PT + EDGE_TOL_PT) return false
  if (bar.y1 - box.y1 > MAX_PAD_V_PT + EDGE_TOL_PT) return false
  return box.x0 - bar.x0 <= MAX_PAD_H_PT + EDGE_TOL_PT
}

/**
 * Splits a block whose lines sit on two or more bars into one block per bar
 * (lines in reading order, each group contiguous). Returns null when the
 * block's lines do not divide that way.
 */
function splitAtBars(block: TextBlock, bars: readonly BarCandidate[]): TextBlock[] | null {
  if (block.lines.length < 2 || block.tocEntry || block.list) return null
  const barOf = block.lines.map((line) => {
    const x = centerX(line.box)
    const y = centerY(line.box)
    return bars.findIndex((bar) => holdsPoint(bar.box, x, y))
  })
  if (barOf.some((i) => i < 0)) return null
  const groups: number[][] = []
  barOf.forEach((bar, i) => {
    const last = groups[groups.length - 1]
    if (last && barOf[last[0]!] === bar) last.push(i)
    else groups.push([i])
  })
  if (groups.length < 2) return null
  // each bar appears once: lines of one bar are never split by another
  if (new Set(groups.map((g) => barOf[g[0]!])).size !== groups.length) return null
  const pieces = groups.map((g, gi): TextBlock => {
    const lines = g.map((i) => block.lines[i]!)
    const first = lines[0]!
    const piece: TextBlock = {
      ...block,
      lines: [{ ...first, hardBreakBefore: false }, ...lines.slice(1)],
      box: unionBox(lines.map((l) => l.box)),
    }
    if (gi > 0) delete piece.spacingBeforePt
    return piece
  })
  // the gaps between the new paragraphs are the gaps between their lines
  for (let i = 1; i < pieces.length; i++) {
    const gap = pieces[i - 1]!.box.y0 - pieces[i]!.box.y1
    if (gap > 0) pieces[i]!.spacingBeforePt = gap
  }
  return pieces
}

/**
 * Shade the headings sitting on bars. Every taken bar's picture leaves the
 * page (its `take`); returns how many headings now paint their own bar.
 */
export function shadeBarParagraphs(
  sections: readonly PageSection[],
  candidates: readonly BarCandidate[],
): number {
  const bars = candidates.filter(
    (c) => !WHITE_RE.test(c.color) && c.box.y1 - c.box.y0 <= MAX_BAR_HEIGHT_PT,
  )
  if (bars.length === 0) return 0
  let shaded = 0
  const taken = new Set<BarCandidate>()
  for (const section of sections) {
    for (const column of section.columns) {
      // two headings read as one paragraph: split them at their bars
      const blocks: PageBlock[] = []
      for (const block of column.blocks) {
        const pieces = block.kind === 'text' ? splitAtBars(block, bars) : null
        blocks.push(...(pieces ?? [block]))
      }
      column.blocks = blocks

      const texts = blocks.filter((b): b is TextBlock => b.kind === 'text')
      for (const bar of bars) {
        if (taken.has(bar)) continue
        const inside = texts.filter((t) => holdsPoint(bar.box, centerX(t.box), centerY(t.box)))
        if (inside.length !== 1) continue
        const block = inside[0]!
        if (block.shadingFill || block.border || block.list || block.lines.length === 0) continue
        if (!hugs(bar.box, block.box)) continue
        block.shadingFill = bar.color.toUpperCase()
        block.barBox = { ...bar.box }
        taken.add(bar)
        shaded++
        // the bar's padding above and below the text is now the paragraph's
        // own (border spacing): the measured gaps around it already held it
        const padTop = Math.max(0, bar.box.y1 - block.box.y1)
        const padBottom = Math.max(0, block.box.y0 - bar.box.y0)
        if (block.spacingBeforePt !== undefined) {
          block.spacingBeforePt = Math.max(0, block.spacingBeforePt - padTop)
        }
        const next = blocks[blocks.indexOf(block) + 1]
        if (next && next.kind === 'text' && next.spacingBeforePt !== undefined) {
          next.spacingBeforePt = Math.max(0, next.spacingBeforePt - padBottom)
        }
      }
    }
  }
  for (const bar of taken) bar.take()
  return shaded
}
