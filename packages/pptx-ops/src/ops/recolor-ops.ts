/**
 * recolor: one colour (a list of them, or a colour family) to another across
 * the deck or some slides, in shape fills, outlines and text. Fills and
 * outlines go through setFill / setStroke, so a group's children and the
 * dirty tracking come out the way those ops leave them; text recolours only
 * the runs of the matching colour, the rest of the paragraph keeps its own.
 */
import { colorMatcher, normHex, paletteLines, type ColorMatcher } from '@genoffice/host/ai-colors'
import {
  editTableCellText,
  type Fill,
  type Paragraph,
  type Slide,
  type SlideElement,
  type TableElement,
  type TextElement,
} from '@genoffice/pptx-engine'
import { GuidedError, lookup, register, resolveSlide, type Op, type OpContext } from './registry'

const PLACES = ['fill', 'line', 'text'] as const
type Place = (typeof PLACES)[number]

const solid = (fill: Fill | undefined): string | null =>
  fill?.type === 'solid' ? normHex(fill.color) : null

interface Plan {
  matcher: ColorMatcher
  to: string
  places: Set<Place>
  slides: number[]
}

function planOf(op: Op, ctx: OpContext): Plan {
  const matcher = colorMatcher(op.from, op.tolerance ?? 0)
  if (typeof matcher === 'string') throw new GuidedError(matcher)
  const to = normHex(op.to)
  if (!to) throw new GuidedError('op "recolor" needs "to": a colour like "#7F00FF".')
  const inList = op.in === undefined ? [...PLACES] : typeof op.in === 'string' ? [op.in] : op.in
  if (!Array.isArray(inList) || !inList.length || inList.some((p) => !PLACES.includes(p as Place)))
    throw new GuidedError(`op "recolor": "in" must list places from ${PLACES.join(', ')}.`)
  const count = ctx.opened.deck.slides.length
  let indexes: number[]
  if (op.slides === undefined) indexes = Array.from({ length: count }, (_v, i) => i)
  else {
    const list = Array.isArray(op.slides) ? op.slides : [op.slides]
    indexes = list.map((ref) => {
      try {
        return resolveSlide(ctx, { op: 'recolor', target: { slide: ref } } as Op).index
      } catch {
        throw new GuidedError(
          `op "recolor": no slide ${JSON.stringify(ref)} in "slides" (slide ids or 0-based indexes).`,
        )
      }
    })
  }
  return { matcher, to: `#${to}`, places: new Set(inList as Place[]), slides: indexes }
}

/** recolour the runs of matching colour; how many changed */
function recolorRuns(paragraphs: Paragraph[], matcher: ColorMatcher, to: string): number {
  let n = 0
  for (const p of paragraphs)
    for (const r of p.runs) {
      if (!r.text || r.rawXml || !r.color || !matcher.test(r.color)) continue
      if (normHex(r.color) === normHex(to)) continue
      r.color = to
      delete r.colorFollowsTheme
      delete r.colorInherited
      delete r.colorNodeXml
      n++
    }
  return n
}

interface Counts {
  fill: number
  line: number
  text: number
}

function visit(
  ctx: OpContext,
  index: number,
  slide: Slide,
  el: SlideElement,
  plan: Plan,
  counts: Counts,
  dryRun: boolean,
  groupId?: string,
): void {
  if (el.type === 'group') {
    for (const child of el.children) visit(ctx, index, slide, child, plan, counts, dryRun, el.id)
    return
  }
  const target = { slide: index, el: el.id }
  const sub = (op: Op) => {
    if (dryRun) return
    const full = { ...op, target, ...(groupId ? { group: groupId } : {}) }
    lookup(String(op.op)).apply(full, ctx)
  }
  if (el.type === 'text' || el.type === 'shape') {
    const te = el as TextElement
    const fill = solid(te.fill)
    if (plan.places.has('fill') && fill && plan.matcher.test(fill) && `#${fill}` !== plan.to) {
      sub({ op: 'setFill', fill: plan.to })
      counts.fill++
    }
    const line = solid(te.stroke?.fill)
    if (plan.places.has('line') && line && plan.matcher.test(line) && `#${line}` !== plan.to) {
      sub({ op: 'setStroke', stroke: { color: plan.to, widthEmu: te.stroke!.width || 12700 } })
      counts.line++
    }
    if (plan.places.has('text') && te.text?.paragraphs.length) {
      const paragraphs = dryRun ? structuredClone(te.text.paragraphs) : te.text.paragraphs
      const n = recolorRuns(paragraphs, plan.matcher, plan.to)
      if (n && !dryRun) {
        if (groupId) {
          // a group child is written back from its model, like setGroupChildFont does
          ;(el as { dirty?: boolean }).dirty = true
          const group = slide.elements.find((e) => e.id === groupId) as
            { dirty?: boolean } | undefined
          if (group) group.dirty = true
        } else el.dirty = true
      }
      counts.text += n
    }
    return
  }
  if (el.type === 'picture') {
    const line = solid((el as { stroke?: { fill: Fill } }).stroke?.fill)
    if (plan.places.has('line') && line && plan.matcher.test(line) && `#${line}` !== plan.to) {
      const width = (el as { stroke?: { width: number } }).stroke!.width || 12700
      sub({ op: 'setStroke', stroke: { color: plan.to, widthEmu: width } })
      counts.line++
    }
    return
  }
  if (el.type === 'table' && !groupId && plan.places.has('text')) {
    const table = el as TableElement
    table.rows.forEach((row, r) =>
      row.forEach((cell, c) => {
        if (cell.merged || !cell.text?.paragraphs.length) return
        const paragraphs = dryRun ? structuredClone(cell.text.paragraphs) : cell.text.paragraphs
        const n = recolorRuns(paragraphs, plan.matcher, plan.to)
        if (n && !dryRun) editTableCellText(slide, el.id, r, c, cell.text.paragraphs)
        counts.text += n
      }),
    )
  }
}

function run(op: Op, ctx: OpContext, dryRun: boolean): Counts {
  const plan = planOf(op, ctx)
  const counts: Counts = { fill: 0, line: 0, text: 0 }
  for (const index of plan.slides) {
    const slide = ctx.opened.deck.slides[index]!
    for (const el of slide.elements) visit(ctx, index, slide, el, plan, counts, dryRun)
  }
  if (counts.fill + counts.line + counts.text === 0)
    throw new GuidedError(
      `op "recolor": nothing in ${[...plan.places].join(', ')} is ${plan.matcher.describe}; "Colours in use" in the context lists the colours there are.`,
    )
  return counts
}

register({
  name: 'recolor',
  validate(op, ctx) {
    run(op, ctx, true)
  },
  apply(op, ctx) {
    const counts = run(op, ctx, false)
    return { op, after: counts }
  },
})

/** "Colours in use" across the deck: fills, outlines and text runs */
export function deckPaletteLines(slides: readonly Slide[], max = 40): string {
  const uses: Array<{ hex: string; place: string }> = []
  const walk = (el: SlideElement) => {
    if (el.type === 'group') return el.children.forEach(walk)
    const te = el as TextElement
    const fill = solid(te.fill)
    if (fill) uses.push({ hex: fill, place: 'fills' })
    const line = solid(te.stroke?.fill)
    if (line) uses.push({ hex: line, place: 'outlines' })
    const paras: Paragraph[][] = []
    if (te.text?.paragraphs) paras.push(te.text.paragraphs)
    if (el.type === 'table')
      for (const row of (el as TableElement).rows)
        for (const cell of row) if (cell.text?.paragraphs) paras.push(cell.text.paragraphs)
    for (const list of paras)
      for (const p of list)
        for (const r of p.runs)
          if (r.text?.trim() && r.color) uses.push({ hex: r.color, place: 'text runs' })
  }
  for (const slide of slides) slide.elements.forEach(walk)
  return paletteLines(uses, max)
}
