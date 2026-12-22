import {
  elementDurableId,
  getSlideNotes,
  groupChildDurableId,
  slideDurableId,
  type OpenedPptx,
  type SlideElement,
  type TextBody,
} from '@genoffice/pptx-engine'
import { deckPaletteLines } from '@genoffice/pptx-ops'

/**
 * The deck as the AI bridge's function reads it (see @genoffice/host/ai):
 * JSON, every slide with its elements — id (what ops target), kind, frame in
 * EMU, text, fill — and its notes. The slide on screen and its neighbours
 * come in full; in a long deck the others carry their titles and element ids
 * only, so the context stays small. `colorsInUse` lists the deck's colours
 * with their families, for the recolor op.
 */

/** slides either side of the current one that come in full in a long deck */
const NEAR = 3
/** decks up to this long come in full */
const FULL_DECK = 30
const TEXT_MAX = 400

function textOf(body: TextBody | undefined): string {
  if (!body) return ''
  return body.paragraphs.map((p) => p.runs.map((r) => r.text ?? '').join('')).join('\n')
}

const clip = (s: string, n: number) => (s.length > n ? `${s.slice(0, n)}…` : s)

interface ElementView {
  id: string
  kind: string
  name?: string
  placeholder?: string
  /** x, y, cx, cy in EMU */
  box: [number, number, number, number]
  rotation?: number
  shape?: string
  fill?: string
  text?: string
  table?: string[][]
  children?: ElementView[]
}

/** the id ops address an element by: durable across edits where the file gives one */
function refOf(el: SlideElement, parent?: SlideElement): string {
  return (parent ? groupChildDurableId(parent, el) : elementDurableId(el)) ?? el.id
}

function viewOf(el: SlideElement, full: boolean, parent?: SlideElement): ElementView {
  const o = el.transform.offset
  const view: ElementView = {
    id: refOf(el, parent),
    kind: el.type === 'passthrough' ? `protected ${el.kind}` : el.type,
    box: [o.x, o.y, o.cx, o.cy],
  }
  if (el.name) view.name = el.name
  if (el.placeholder) view.placeholder = el.placeholder
  if (el.transform.rot) view.rotation = el.transform.rot / 60000
  if (el.type === 'text' || el.type === 'shape') {
    if (el.presetGeometry && el.presetGeometry !== 'rect') view.shape = el.presetGeometry
    if (el.fill?.type === 'solid') view.fill = el.fill.color
    else if (el.fill?.type === 'gradient') view.fill = 'gradient'
    const text = textOf(el.text)
    if (text) view.text = full ? clip(text, TEXT_MAX) : clip(text, 60)
  } else if (el.type === 'table' && full) {
    view.table = el.rows
      .slice(0, 20)
      .map((row) => row.slice(0, 10).map((c) => clip(textOf(c.text), 80)))
  } else if (el.type === 'group' && full) {
    view.children = el.children.map((c) => viewOf(c, full, el))
  } else if (el.type === 'chart') {
    view.kind = 'chart'
  }
  return view
}

/** the first title placeholder's text, else the first text on the slide */
function titleOf(elements: readonly SlideElement[]): string {
  const title = elements.find(
    (e) => (e.type === 'text' || e.type === 'shape') && /title/i.test(e.placeholder ?? ''),
  )
  const any =
    title ??
    elements.find((e) => (e.type === 'text' || e.type === 'shape') && textOf(e.text).trim())
  return any && (any.type === 'text' || any.type === 'shape')
    ? clip(textOf(any.text).split('\n')[0] ?? '', 120)
    : ''
}

export function deckAiContext(
  opened: OpenedPptx,
  current: number,
  selection: readonly string[] = [],
): string {
  const { slides, size } = opened.deck
  const long = slides.length > FULL_DECK
  const palette = deckPaletteLines(slides)
  return JSON.stringify({
    slideSize: { cx: size.cx, cy: size.cy, unit: 'EMU', emuPerPx: Math.round(size.cx / 1280) },
    slideCount: slides.length,
    currentSlide: current,
    selectedElements: selection.map((id) => {
      const el = slides[current]?.elements.find((e) => e.id === id)
      return el ? refOf(el) : id
    }),
    slides: slides.map((slide, index) => {
      const full = !long || Math.abs(index - current) <= NEAR
      const notes = full ? getSlideNotes(opened.archive, slide.path) : ''
      return {
        index,
        id: slideDurableId(slide),
        title: titleOf(slide.elements),
        ...(full ? {} : { summarized: true }),
        elements: slide.elements.map((e) => viewOf(e, full)),
        ...(notes ? { notes: clip(notes, 1000) } : {}),
      }
    }),
    ...(palette ? { colorsInUse: palette.split('\n').slice(1) } : {}),
  })
}
