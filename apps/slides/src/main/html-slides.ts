import {
  alphaOf,
  drawElement,
  firstFamily,
  hexOf,
  layOutPage,
  type LaidOutPage,
} from '@genoffice/ui/html-visuals'
import type { TxnRequest } from '@genoffice/pptx-ops'

/**
 * A web page written as slides: each `<section data-slide>` (any element
 * with `data-slide`) is one slide, laid out at the deck's size (1280 px
 * wide, the deck's shape high). What is in it is rebuilt as PowerPoint's own
 * objects where they are, so the deck stays editable:
 *
 * - text becomes text boxes (runs keep weight, slant, underline, colour,
 *   size and family; paragraphs keep alignment and line spacing), lists
 *   become bulleted text;
 * - boxes painted with a colour or a simple gradient (one linear, or a plain
 *   radial) become rectangles, rounded rectangles or ellipses with that fill
 *   and their border; text in them becomes the shape's own text;
 * - what PowerPoint has no object for (other gradients, pictures, drawings
 *   in ::before/::after, filters, rotation, svg, canvas, gradient text) is
 *   drawn as a picture in its place;
 * - the slide's own paint becomes its background;
 * - `<aside class="notes">` or `[data-notes]` becomes the speaker notes.
 *
 * The page's scripts never run, and nothing is fetched (see html-visuals).
 */

export const SLIDE_SELECTOR = '[data-slide]'
const NOTES_SELECTOR = 'aside.notes, [data-notes]'
/** the width a slide is laid out at, in CSS px */
export const SLIDE_WIDTH_PX = 1280
const MAX_SLIDES = 200

/** a page written as slides */
export function hasSlideSections(html: string): boolean {
  return /<[a-z][^>]*\sdata-slide(?=[\s=>/])/i.test(html)
}

export interface Box {
  x: number
  y: number
  w: number
  h: number
}
export interface PlanRun {
  text: string
  bold?: boolean
  italic?: boolean
  underline?: boolean
  sizePx: number
  family?: string
  color?: string
}
export type PlanAlign = 'left' | 'center' | 'right' | 'justify'
export interface PlanParagraph {
  runs: PlanRun[]
  align?: PlanAlign
  /** CSS line-height as a multiple of the font size */
  lineHeight?: number
  bullet?: string
  /** bullet indent: text start and bullet start from the box's left (px) */
  marginPx?: number
  hangPx?: number
  spaceAfterPx?: number
}
export interface PlanText {
  paragraphs: PlanParagraph[]
  insets: { l: number; t: number; r: number; b: number }
  wrap: boolean
  /** held in the middle of its box (a button's label) */
  middle?: boolean
}
export interface Gradient {
  stops: { pos: number; color: string }[]
  /** CSS angle: 0 = to top, 90 = to right */
  angleDeg: number
  radial?: boolean
}
export type Paint = { kind: 'solid'; color: string } | { kind: 'gradient'; gradient: Gradient }
export type Geometry = { kind: 'rect' } | { kind: 'roundRect'; adj: number } | { kind: 'ellipse' }
export type PlanItem =
  | {
      kind: 'shape'
      box: Box
      geometry: Geometry
      paint?: Paint
      stroke?: { color: string; widthPx: number }
      text?: PlanText
    }
  | { kind: 'text'; box: Box; text: PlanText }
  | { kind: 'picture'; box: Box; dataUrl: string }
export type PlanBackground =
  | { kind: 'solid'; color: string }
  | { kind: 'gradient'; gradient: Gradient }
  | { kind: 'image'; dataUrl: string }
export interface SlidePlan {
  background?: PlanBackground
  items: PlanItem[]
  notes?: string
}

// ── paint parsing (pure) ────────────────────────────────────────────────

/** split at the commas outside parentheses */
export function splitTopLevel(value: string): string[] {
  const parts: string[] = []
  let depth = 0
  let start = 0
  for (let i = 0; i < value.length; i++) {
    const c = value[i]
    if (c === '(') depth++
    else if (c === ')') depth--
    else if (c === ',' && depth === 0) {
      parts.push(value.slice(start, i).trim())
      start = i + 1
    }
  }
  parts.push(value.slice(start).trim())
  return parts
}

const SIDE_ANGLES: Record<string, number> = {
  'to top': 0,
  'to right': 90,
  'to bottom': 180,
  'to left': 270,
  'to top right': 45,
  'to right top': 45,
  'to bottom right': 135,
  'to right bottom': 135,
  'to bottom left': 225,
  'to left bottom': 225,
  'to top left': 315,
  'to left top': 315,
}

function angleOf(text: string): number | null {
  const m = /^(-?[\d.]+)(deg|turn|rad|grad)$/.exec(text.trim())
  if (!m) return null
  const n = Number.parseFloat(m[1]!)
  const deg =
    m[2] === 'turn' ? n * 360 : m[2] === 'rad' ? (n * 180) / Math.PI : m[2] === 'grad' ? n * 0.9 : n
  return ((deg % 360) + 360) % 360
}

/** #rrggbb, or #rrggbbaa when translucent; null when not a colour */
export function colorWithAlpha(color: string, opacity = 1): string | null {
  const hex = hexOf(color)
  if (!hex) return null
  const alpha = Math.max(0, Math.min(1, alphaOf(color) * opacity))
  if (alpha >= 0.995) return hex
  return (
    hex +
    Math.round(alpha * 255)
      .toString(16)
      .padStart(2, '0')
  )
}

/**
 * A computed background-image PowerPoint can fill with: one linear gradient,
 * or one radial gradient with no shape or position given. Stops without a
 * position are spread evenly; px positions are not representable (null).
 */
export function parseGradient(value: string): Gradient | null {
  const parts = splitTopLevel(value)
  if (parts.length !== 1) return null
  const m = /^(linear|radial)-gradient\((.*)\)$/s.exec(parts[0]!)
  if (!m) return null
  const radial = m[1] === 'radial'
  const args = splitTopLevel(m[2]!)
  let angleDeg = 180
  const first = args[0]!.toLowerCase()
  if (!radial) {
    const side = SIDE_ANGLES[first.replace(/\s+/g, ' ')]
    const angle = angleOf(first)
    if (side !== undefined) angleDeg = side
    else if (angle !== null) angleDeg = angle
    if (side !== undefined || angle !== null) args.shift()
  } else if (
    !/^(rgb|#|hsl|[a-z]+$)/.test(first) ||
    /^(circle|ellipse|closest|farthest)/.test(first)
  ) {
    if (/^(circle|ellipse)$/.test(first) || /^(circle|ellipse) (farthest-corner)$/.test(first))
      args.shift()
    else return null
  }
  const stops: { pos: number | null; color: string }[] = []
  for (const arg of args) {
    const s = /^(.*\))\s*(?:(-?[\d.]+)%)?(?:\s+(-?[\d.]+)%)?$/.exec(arg.trim())
    if (!s) return null
    const color = colorWithAlpha(s[1]!)
    if (!color) return null
    if (s[2] !== undefined && /\d(px|em|rem)/.test(arg)) return null
    stops.push({ pos: s[2] !== undefined ? Number.parseFloat(s[2]) / 100 : null, color })
    if (s[3] !== undefined) stops.push({ pos: Number.parseFloat(s[3]) / 100, color })
  }
  if (stops.length < 2) return null
  // unpositioned stops: the ends at 0 and 1, the rest spread between neighbours
  if (stops[0]!.pos === null) stops[0]!.pos = 0
  if (stops[stops.length - 1]!.pos === null) stops[stops.length - 1]!.pos = 1
  for (let i = 1; i < stops.length - 1; i++) {
    if (stops[i]!.pos !== null) continue
    let j = i
    while (stops[j]!.pos === null) j++
    const from = stops[i - 1]!.pos!
    const to = stops[j]!.pos!
    for (let k = i; k < j; k++) stops[k]!.pos = from + ((to - from) * (k - i + 1)) / (j - i + 1)
  }
  return {
    stops: stops.map((s) => ({ pos: Math.max(0, Math.min(1, s.pos!)), color: s.color })),
    angleDeg,
    ...(radial ? { radial: true } : {}),
  }
}

/** the shape a box's corner radius makes */
export function geometryOf(radius: string, w: number, h: number): Geometry {
  const short = Math.min(w, h)
  if (short <= 0) return { kind: 'rect' }
  const pct = /^([\d.]+)%/.exec(radius)
  if (pct && Number.parseFloat(pct[1]!) >= 50) return { kind: 'ellipse' }
  const r = pct ? (Number.parseFloat(pct[1]!) / 100) * short : Number.parseFloat(radius) || 0
  if (r < 0.5) return { kind: 'rect' }
  if (r >= short / 2 && Math.abs(w - h) < 1) return { kind: 'ellipse' }
  return { kind: 'roundRect', adj: Math.min(50000, Math.round((r / short) * 100000)) }
}

/** PowerPoint's linear angle (0 = left to right, clockwise) from CSS's (0 = to top) */
export function ooxmlAngle(cssDeg: number): number {
  return (((cssDeg - 90) % 360) + 360) % 360
}

// ── reading the laid-out slide (DOM) ────────────────────────────────────

const ELEMENT = 1
const TEXT = 3

interface Ctx {
  slide: DOMRect
  css: string
  items: PlanItem[]
}

function rel(
  r: DOMRect | { left: number; top: number; width: number; height: number },
  ctx: Ctx,
): Box {
  return { x: r.left - ctx.slide.left, y: r.top - ctx.slide.top, w: r.width, h: r.height }
}

function px(value: string): number {
  return Number.parseFloat(value) || 0
}

function hidden(style: CSSStyleDeclaration): boolean {
  return style.display === 'none' || style.visibility === 'hidden' || px(style.opacity) === 0
}

/** pure translation: the box as measured is where it is */
function onlyMoved(transform: string): boolean {
  if (transform === 'none') return true
  const m = /^matrix\(([^)]+)\)$/.exec(transform)
  if (!m) return false
  const [a, b, c, d] = m[1]!.split(',').map((v) => Number.parseFloat(v))
  return a === 1 && b === 0 && c === 0 && d === 1
}

/** drawn for its looks in a way only a picture keeps */
function isOrnament(el: Element, style: CSSStyleDeclaration): boolean {
  const tag = el.tagName.toLowerCase()
  if (tag === 'svg' || tag === 'canvas' || tag === 'img' || tag === 'picture') return true
  if (style.filter !== 'none' || !onlyMoved(style.transform)) return true
  if (style.clipPath && style.clipPath !== 'none') return true
  const mask = style.maskImage || style.getPropertyValue('-webkit-mask-image')
  if (mask && mask !== 'none') return true
  if (style.mixBlendMode && style.mixBlendMode !== 'normal') return true
  const clip = style.backgroundClip || style.getPropertyValue('-webkit-background-clip')
  return clip === 'text'
}

function blurOutset(style: CSSStyleDeclaration): number {
  let out = 0
  for (const m of style.filter.matchAll(/blur\(([\d.]+)px\)/g)) out += 2 * Number.parseFloat(m[1]!)
  for (const m of style.filter.matchAll(/drop-shadow\(([^)]*\))?[^)]*\)/g)) {
    const nums = (m[0].match(/-?[\d.]+px/g) ?? []).map((v) => Math.abs(px(v)))
    out += nums.reduce((a, b) => a + b, 0)
  }
  return Math.min(out, 200)
}

function pseudoPaints(el: Element, which: '::before' | '::after'): boolean {
  const ps = getComputedStyle(el, which)
  if (ps.content === 'none' || ps.content === 'normal' || ps.display === 'none') return false
  return (
    ps.backgroundImage !== 'none' ||
    alphaOf(ps.backgroundColor) > 0 ||
    px(ps.borderTopWidth) +
      px(ps.borderRightWidth) +
      px(ps.borderBottomWidth) +
      px(ps.borderLeftWidth) >
      0
  )
}

/** the box's own paint: a fill PowerPoint has, or 'picture' */
function boxPaint(
  el: Element,
  style: CSSStyleDeclaration,
  opacity: number,
): Paint | 'picture' | null {
  if (pseudoPaints(el, '::before') || pseudoPaints(el, '::after')) return 'picture'
  if (style.backgroundImage !== 'none') {
    const gradient = parseGradient(style.backgroundImage)
    if (!gradient || alphaOf(style.backgroundColor) > 0) return 'picture'
    if (opacity < 1)
      for (const s of gradient.stops) s.color = colorWithAlpha(rgbOf(s.color), opacity) ?? s.color
    return { kind: 'gradient', gradient }
  }
  const color = colorWithAlpha(style.backgroundColor, opacity)
  return color && alphaOf(style.backgroundColor) > 0 ? { kind: 'solid', color } : null
}

function rgbOf(hex: string): string {
  const h = hex.replace('#', '')
  const n = (i: number) => Number.parseInt(h.slice(i, i + 2), 16)
  const a = h.length >= 8 ? n(6) / 255 : 1
  return `rgba(${n(0)}, ${n(2)}, ${n(4)}, ${a})`
}

interface Borders {
  stroke?: { color: string; widthPx: number }
  /** sides drawn as strips: borders that differ side to side */
  strips: { box: Box; color: string }[]
}

function bordersOf(style: CSSStyleDeclaration, box: Box, opacity: number): Borders {
  const sides = (['Top', 'Right', 'Bottom', 'Left'] as const).map((side) => {
    const width = px(style.getPropertyValue(`border-${side.toLowerCase()}-width`))
    const kind = style.getPropertyValue(`border-${side.toLowerCase()}-style`)
    const color = colorWithAlpha(
      style.getPropertyValue(`border-${side.toLowerCase()}-color`),
      opacity,
    )
    const shown =
      width > 0 && kind !== 'none' && kind !== 'hidden' && color && !color.endsWith('00')
    return shown ? { width, color: color! } : null
  })
  if (sides.every((s) => !s)) return { strips: [] }
  const [t, r, b, l] = sides
  if (sides.every((s) => s && s.width === t!.width && s.color === t!.color))
    return { stroke: { color: t!.color, widthPx: t!.width }, strips: [] }
  const strips: Borders['strips'] = []
  if (t) strips.push({ box: { x: box.x, y: box.y, w: box.w, h: t.width }, color: t.color })
  if (b)
    strips.push({
      box: { x: box.x, y: box.y + box.h - b.width, w: box.w, h: b.width },
      color: b.color,
    })
  if (l) strips.push({ box: { x: box.x, y: box.y, w: l.width, h: box.h }, color: l.color })
  if (r)
    strips.push({
      box: { x: box.x + box.w - r.width, y: box.y, w: r.width, h: box.h },
      color: r.color,
    })
  return { strips }
}

/** laid out as text in a line (not a box of its own) */
function isInline(node: Node): boolean {
  if (node.nodeType === TEXT) return true
  if (node.nodeType !== ELEMENT) return false
  const el = node as Element
  if (/^(IMG|SVG|CANVAS|PICTURE|svg)$/.test(el.tagName)) return false
  const style = getComputedStyle(el)
  if (style.display === 'inline' || style.display === 'contents') {
    return [...el.childNodes].every((c) => c.nodeType !== ELEMENT || isInline(c))
  }
  return false
}

function hasText(nodes: Node[]): boolean {
  return nodes.some((n) => (n.textContent ?? '').replace(/[ \t\n\r\f]+/g, '').length > 0)
}

const GENERIC_FAMILIES: Record<string, string> = {
  monospace: 'Consolas',
  'ui-monospace': 'Consolas',
  serif: 'Georgia',
  'ui-serif': 'Georgia',
}

function familyOf(value: string): string | undefined {
  const named = firstFamily(value)
  if (named) return named
  const generic = value.split(',').pop()?.trim().toLowerCase() ?? ''
  return GENERIC_FAMILIES[generic]
}

function alignOf(style: CSSStyleDeclaration): PlanAlign {
  const a = style.textAlign
  if (a === 'center' || a === '-webkit-center') return 'center'
  if (a === 'right' || (a === 'end' && style.direction !== 'rtl')) return 'right'
  if (a === 'justify') return 'justify'
  return 'left'
}

function transformText(text: string, transform: string): string {
  if (transform === 'uppercase') return text.toUpperCase()
  if (transform === 'lowercase') return text.toLowerCase()
  if (transform === 'capitalize')
    return text.replace(/(^|\s)(\S)/g, (_, s, c) => s + c.toUpperCase())
  return text
}

/** the runs of some inline content, split into paragraphs at <br> */
function paragraphsOf(nodes: Node[], container: Element): PlanParagraph[] {
  const containerStyle = getComputedStyle(container)
  const align = alignOf(containerStyle)
  const lh = px(containerStyle.lineHeight)
  const lineHeight = lh > 0 ? lh / px(containerStyle.fontSize) : undefined
  const make = (): PlanParagraph => ({ runs: [], align, ...(lineHeight ? { lineHeight } : {}) })
  const paragraphs: PlanParagraph[] = [make()]
  const current = () => paragraphs[paragraphs.length - 1]!
  const underlined = (el: Element) => {
    for (let a: Element | null = el; a; a = a.parentElement) {
      if (getComputedStyle(a).textDecorationLine.includes('underline')) return true
      if (a === container) break
    }
    return false
  }
  const push = (text: string, from: Element) => {
    if (!text) return
    const st = getComputedStyle(from)
    const run: PlanRun = { text: transformText(text, st.textTransform), sizePx: px(st.fontSize) }
    if ((Number.parseInt(st.fontWeight, 10) || 400) >= 600) run.bold = true
    if (st.fontStyle === 'italic' || st.fontStyle.startsWith('oblique')) run.italic = true
    if (underlined(from)) run.underline = true
    const color = hexOf(st.color)
    if (color) run.color = color
    const family = familyOf(st.fontFamily)
    if (family) run.family = family
    current().runs.push(run)
  }
  const visit = (node: Node) => {
    if (node.nodeType === TEXT) {
      const parent = node.parentElement ?? container
      const st = getComputedStyle(parent)
      const raw = node.textContent ?? ''
      if (/^(pre|pre-wrap|pre-line|break-spaces)$/.test(st.whiteSpace)) {
        raw.split('\n').forEach((line, i) => {
          if (i > 0) paragraphs.push(make())
          push(st.whiteSpace === 'pre-line' ? line.replace(/[ \t]+/g, ' ') : line, parent)
        })
      } else {
        push(raw.replace(/[ \t\n\r\f]+/g, ' '), parent)
      }
      return
    }
    if (node.nodeType !== ELEMENT) return
    const el = node as Element
    if (el.tagName === 'BR') {
      paragraphs.push(make())
      return
    }
    if (hidden(getComputedStyle(el))) return
    for (const child of el.childNodes) visit(child)
  }
  for (const node of nodes) visit(node)
  return paragraphs
    .map(tidy)
    .filter((p, i, all) => p.runs.length > 0 || (i > 0 && i < all.length - 1))
}

/** collapsed spaces: none at a paragraph's ends, none doubled between runs; like runs merged */
function tidy(p: PlanParagraph): PlanParagraph {
  const runs: PlanRun[] = []
  for (const run of p.runs) {
    let text = run.text
    const prev = runs[runs.length - 1]
    if (!prev || prev.text.endsWith(' ')) text = text.replace(/^ +/, '')
    if (!text) continue
    const same =
      prev &&
      prev.bold === run.bold &&
      prev.italic === run.italic &&
      prev.underline === run.underline &&
      prev.sizePx === run.sizePx &&
      prev.family === run.family &&
      prev.color === run.color
    if (same) prev.text += text
    else runs.push({ ...run, text })
  }
  const last = runs[runs.length - 1]
  if (last) {
    last.text = last.text.replace(/ +$/, '')
    if (!last.text) runs.pop()
  }
  return { ...p, runs }
}

function contentBox(el: Element): DOMRect {
  const r = el.getBoundingClientRect()
  const st = getComputedStyle(el)
  const l = px(st.borderLeftWidth) + px(st.paddingLeft)
  const t = px(st.borderTopWidth) + px(st.paddingTop)
  const rr = px(st.borderRightWidth) + px(st.paddingRight)
  const b = px(st.borderBottomWidth) + px(st.paddingBottom)
  return new DOMRect(
    r.left + l,
    r.top + t,
    Math.max(0, r.width - l - rr),
    Math.max(0, r.height - t - b),
  )
}

/** where some inline content is drawn: the union of its line boxes, and how many lines */
function textRect(nodes: Node[]): { rect: DOMRect; lines: number } | null {
  const range = document.createRange()
  range.setStartBefore(nodes[0]!)
  range.setEndAfter(nodes[nodes.length - 1]!)
  const rects = [...range.getClientRects()].filter((r) => r.width > 0 && r.height > 0)
  if (rects.length === 0) return null
  let left = Infinity
  let top = Infinity
  let right = -Infinity
  let bottom = -Infinity
  const tops: number[] = []
  for (const r of rects) {
    left = Math.min(left, r.left)
    top = Math.min(top, r.top)
    right = Math.max(right, r.right)
    bottom = Math.max(bottom, r.bottom)
    if (!tops.some((t) => Math.abs(t - r.top) < r.height / 2)) tops.push(r.top)
  }
  return { rect: new DOMRect(left, top, right - left, bottom - top), lines: tops.length }
}

/**
 * Text of inline content in a container: its box (horizontally the
 * container's content box, where its lines wrap; vertically where the lines
 * are) and paragraphs. A box of several lines gets a little room, since the
 * slide's fonts may not measure exactly like the page's.
 */
function textOf(
  nodes: Node[],
  container: Element,
  ctx: Ctx,
): { box: Box; text: PlanText; rect: DOMRect } | null {
  if (!hasText(nodes)) return null
  const measured = textRect(nodes)
  if (!measured) return null
  const paragraphs = paragraphsOf(nodes, container)
  if (paragraphs.every((p) => p.runs.length === 0)) return null
  const st = getComputedStyle(container)
  const whole = nodes.length === [...container.childNodes].length
  const flow = !/flex|grid/.test(st.display) || whole
  const cb = contentBox(container)
  let left = flow ? cb.left : measured.rect.left
  let width = flow ? cb.width : measured.rect.width
  const wrap = measured.lines > 1
  if (!flow || width < measured.rect.width) {
    left = measured.rect.left
    width = measured.rect.width
  }
  if (wrap) {
    const room = width * 0.04
    const align = paragraphs[0]?.align
    if (align === 'center') left -= room / 2
    else if (align === 'right') left -= room
    width += room
  }
  const rect = new DOMRect(left, measured.rect.top, width, measured.rect.height)
  return {
    box: rel(rect, ctx),
    text: { paragraphs, insets: { l: 0, t: 0, r: 0, b: 0 }, wrap },
    rect,
  }
}

function bulletOf(li: Element, list: Element, index: number): string | undefined {
  const before = getComputedStyle(li, '::before')
  const content = before.content
  const quoted = /^"(.+)"$/.exec(content ?? '')
  if (quoted && before.display !== 'none')
    return quoted[1]!.replace(/\\"/g, '"').trim() || undefined
  const type = getComputedStyle(li).listStyleType
  if (type === 'none' || getComputedStyle(li).display !== 'list-item') return undefined
  if (type === 'circle') return '\u25E6'
  if (type === 'square') return '\u25AA'
  if (/decimal|alpha|roman|latin/.test(type)) {
    const start = Number.parseInt(list.getAttribute('start') ?? '1', 10) || 1
    const value = Number.parseInt(li.getAttribute('value') ?? '', 10)
    return `${Number.isFinite(value) ? value : start + index}.`
  }
  return '\u2022'
}

/** a list of plain items: one text box of bulleted paragraphs */
function listItem(list: Element, ctx: Ctx): boolean {
  const lis = [...list.children].filter((c) => c.tagName === 'LI' && !hidden(getComputedStyle(c)))
  if (lis.length === 0) return false
  if (!lis.every((li) => [...li.childNodes].every(isInline))) return false
  const lb = contentBox(list)
  const outer = list.getBoundingClientRect()
  const paragraphs: PlanParagraph[] = []
  let top = Infinity
  let bottom = -Infinity
  let wrap = false
  lis.forEach((li, i) => {
    const nodes = [...li.childNodes]
    const measured = nodes.length > 0 ? textRect(nodes) : null
    if (!measured) return
    top = Math.min(top, measured.rect.top)
    bottom = Math.max(bottom, measured.rect.bottom)
    if (measured.lines > 1) wrap = true
    const liBox = contentBox(li)
    for (const p of paragraphsOf(nodes, li)) {
      if (p.runs.length === 0) continue
      const bullet = bulletOf(li, list, i)
      const margin = Math.max(0, liBox.left - outer.left)
      paragraphs.push({
        ...p,
        ...(bullet ? { bullet } : {}),
        marginPx: margin,
        hangPx: bullet
          ? Math.min(margin, Math.max(18, px(getComputedStyle(li).fontSize) * 1.2))
          : 0,
        spaceAfterPx: px(getComputedStyle(li).marginBottom),
      })
    }
  })
  if (paragraphs.length === 0) return false
  const width = Math.max(lb.right, outer.right) - outer.left
  const rect = new DOMRect(outer.left, top, wrap ? width * 1.04 : width, bottom - top)
  ctx.items.push({
    kind: 'text',
    box: rel(rect, ctx),
    text: { paragraphs, insets: { l: 0, t: 0, r: 0, b: 0 }, wrap },
  })
  return true
}

async function pictureOf(
  el: Element,
  ctx: Ctx,
  options: { hideChildren?: boolean; outsetPx?: number } = {},
): Promise<void> {
  const drawing = await drawElement(el, ctx.css, { scale: PICTURE_SCALE, ...options })
  if (!drawing) return
  const box = rel(
    { left: drawing.left, top: drawing.top, width: drawing.widthPx, height: drawing.heightPx },
    ctx,
  )
  // the slide clips what overflows it: so does the picture
  const clipped = await cropToSlide(drawing.dataUrl, box, ctx.slide.width, ctx.slide.height)
  if (clipped) ctx.items.push({ kind: 'picture', ...clipped })
}

const PICTURE_SCALE = 2

/** the part of a picture inside the slide; null when none of it is */
async function cropToSlide(
  dataUrl: string,
  box: Box,
  width: number,
  height: number,
): Promise<{ box: Box; dataUrl: string } | null> {
  const x0 = Math.max(0, box.x)
  const y0 = Math.max(0, box.y)
  const x1 = Math.min(width, box.x + box.w)
  const y1 = Math.min(height, box.y + box.h)
  if (x1 - x0 < 1 || y1 - y0 < 1) return null
  if (x0 === box.x && y0 === box.y && x1 === box.x + box.w && y1 === box.y + box.h)
    return { box, dataUrl }
  const image = new Image()
  image.src = dataUrl
  try {
    await image.decode()
  } catch {
    return { box, dataUrl }
  }
  const sx = image.naturalWidth / box.w
  const sy = image.naturalHeight / box.h
  const canvas = document.createElement('canvas')
  canvas.width = Math.max(1, Math.round((x1 - x0) * sx))
  canvas.height = Math.max(1, Math.round((y1 - y0) * sy))
  const c = canvas.getContext('2d')
  if (!c) return { box, dataUrl }
  c.drawImage(
    image,
    (x0 - box.x) * sx,
    (y0 - box.y) * sy,
    canvas.width,
    canvas.height,
    0,
    0,
    canvas.width,
    canvas.height,
  )
  return { box: { x: x0, y: y0, w: x1 - x0, h: y1 - y0 }, dataUrl: canvas.toDataURL('image/png') }
}

function opacityOf(el: Element, slide: Element): number {
  let o = 1
  for (let a: Element | null = el; a && a !== slide.parentElement; a = a.parentElement) {
    o *= px(getComputedStyle(a).opacity) || (getComputedStyle(a).opacity === '0' ? 0 : 1)
  }
  return o
}

/** one element of the slide, as items */
async function readBox(el: Element, ctx: Ctx, slide: Element): Promise<void> {
  const style = getComputedStyle(el)
  if (hidden(style) || el.matches(NOTES_SELECTOR)) return
  if (style.display === 'contents') {
    await readChildren(el, ctx, slide)
    return
  }
  const r = el.getBoundingClientRect()
  const box = rel(r, ctx)
  if (box.w < 0.5 || box.h < 0.5) {
    // a zero-size box can still hold content that overflows it
    if (style.overflow === 'visible') await readChildren(el, ctx, slide)
    return
  }
  if (
    box.x >= ctx.slide.width ||
    box.y >= ctx.slide.height ||
    box.x + box.w <= 0 ||
    box.y + box.h <= 0
  )
    return
  if (isOrnament(el, style)) {
    await pictureOf(el, ctx, { outsetPx: blurOutset(style) })
    return
  }
  const opacity = opacityOf(el, slide)
  const paint = boxPaint(el, style, opacity)
  const borders = bordersOf(style, box, opacity)
  const inlineOnly = [...el.childNodes].every(isInline)
  if (paint === 'picture') {
    await pictureOf(el, ctx, { hideChildren: true })
    if (inlineOnly) {
      const text = textOf([...el.childNodes], el, ctx)
      if (text) ctx.items.push({ kind: 'text', box: text.box, text: text.text })
    } else await readChildren(el, ctx, slide)
    return
  }
  if (paint || borders.stroke) {
    // a centred stroke: inset by half its width, so its outside edge is the box's
    const inset = borders.stroke ? borders.stroke.widthPx / 2 : 0
    const shapeBox = {
      x: box.x + inset,
      y: box.y + inset,
      w: box.w - 2 * inset,
      h: box.h - 2 * inset,
    }
    const item: Extract<PlanItem, { kind: 'shape' }> = {
      kind: 'shape',
      box: shapeBox,
      geometry: geometryOf(style.borderTopLeftRadius, box.w, box.h),
      ...(paint ? { paint } : {}),
      ...(borders.stroke ? { stroke: borders.stroke } : {}),
    }
    ctx.items.push(item)
    for (const strip of borders.strips)
      ctx.items.push({
        kind: 'shape',
        box: strip.box,
        geometry: { kind: 'rect' },
        paint: { kind: 'solid', color: strip.color },
      })
    if (inlineOnly) {
      const text = textOf([...el.childNodes], el, ctx)
      if (text) {
        // the shape's own text, held where the page put it by the insets
        const cb = contentBox(el)
        const above = text.rect.top - ctx.slide.top - shapeBox.y
        const below = shapeBox.y + shapeBox.h - (text.rect.bottom - ctx.slide.top)
        // text as far from the top as from the bottom stays in the middle
        // when the slide's font sets it a little taller or shorter
        const middle = Math.abs(above - below) < 3
        const l = Math.max(0, cb.left - ctx.slide.left - shapeBox.x)
        const r = Math.max(0, shapeBox.x + shapeBox.w - (cb.right - ctx.slide.left))
        item.text = {
          ...text.text,
          insets: middle ? { l, r, t: 0, b: 0 } : { l, r, t: Math.max(0, above), b: 0 },
          ...(middle ? { middle: true } : {}),
        }
      }
      return
    }
    await readChildren(el, ctx, slide)
    return
  }
  for (const strip of borders.strips)
    ctx.items.push({
      kind: 'shape',
      box: strip.box,
      geometry: { kind: 'rect' },
      paint: { kind: 'solid', color: strip.color },
    })
  if ((el.tagName === 'UL' || el.tagName === 'OL') && listItem(el, ctx)) return
  if (inlineOnly) {
    const text = textOf([...el.childNodes], el, ctx)
    if (text) ctx.items.push({ kind: 'text', box: text.box, text: text.text })
    return
  }
  await readChildren(el, ctx, slide)
}

/** a box's children in order: runs of inline content as text, the rest as boxes */
async function readChildren(el: Element, ctx: Ctx, slide: Element): Promise<void> {
  let run: Node[] = []
  const flush = () => {
    if (run.length > 0) {
      const text = textOf(run, el, ctx)
      if (text) ctx.items.push({ kind: 'text', box: text.box, text: text.text })
    }
    run = []
  }
  for (const node of [...el.childNodes]) {
    if (node.nodeType !== ELEMENT && node.nodeType !== TEXT) continue
    if (isInline(node)) {
      run.push(node)
      continue
    }
    flush()
    await readBox(node as Element, ctx, slide)
  }
  flush()
}

function notesOf(slide: Element): string | undefined {
  const parts: string[] = []
  for (const note of slide.querySelectorAll(NOTES_SELECTOR)) {
    const blocks = [...note.querySelectorAll('p, li')]
    const lines = (blocks.length > 0 ? blocks : [note]).map((b) =>
      (b.textContent ?? '').replace(/\s+/g, ' ').trim(),
    )
    parts.push(...lines.filter(Boolean))
  }
  return parts.length > 0 ? parts.join('\n') : undefined
}

async function backgroundOf(
  slide: Element,
  page: LaidOutPage,
  ctx: Ctx,
): Promise<PlanBackground | undefined> {
  for (const el of [slide, page.bodyEl, page.htmlEl]) {
    const style = getComputedStyle(el)
    const paint = boxPaint(el, style, 1)
    if (!paint) continue
    if (paint !== 'picture') {
      if (paint.kind === 'solid') return { kind: 'solid', color: paint.color.slice(0, 7) }
      const g = paint.gradient
      if (g.stops.length === 2 && g.stops[0]!.pos === 0 && g.stops[1]!.pos === 1)
        return { kind: 'gradient', gradient: g }
    }
    // a slide's own paint PowerPoint has no fill for: drawn, as the background
    if (el === slide) {
      const drawing = await drawElement(slide, ctx.css, {
        scale: PICTURE_SCALE,
        hideChildren: true,
      })
      if (drawing) return { kind: 'image', dataUrl: drawing.dataUrl }
    }
    if (paint !== 'picture' && paint.kind === 'gradient')
      return { kind: 'solid', color: paint.gradient.stops[0]!.color.slice(0, 7) }
    const color = hexOf(style.backgroundColor)
    if (color && alphaOf(style.backgroundColor) > 0) return { kind: 'solid', color }
  }
  return undefined
}

/**
 * The slides of a page written as slides, each laid out at `widthPx` by
 * `heightPx`; null when the page has none or cannot be laid out here.
 */
export async function planHtmlSlides(
  html: string,
  widthPx: number,
  heightPx: number,
): Promise<SlidePlan[] | null> {
  const extraCss =
    `.pv-body{margin:0!important}` +
    `${SLIDE_SELECTOR}{display:block!important;position:relative!important;box-sizing:border-box!important;` +
    `width:${widthPx}px!important;height:${heightPx}px!important;min-height:0!important;max-height:none!important;` +
    `margin:0!important;overflow:hidden!important;flex:none!important;transform:none!important}` +
    `${SLIDE_SELECTOR} :is(${NOTES_SELECTOR}){display:none!important}`
  const page = await layOutPage(html, { widthPx, extraCss, withoutSheet: true }).catch(() => null)
  if (!page) return null
  try {
    const slides = [...page.bodyEl.querySelectorAll(SLIDE_SELECTOR)]
      .filter((s) => !s.parentElement?.closest(SLIDE_SELECTOR))
      .slice(0, MAX_SLIDES)
    if (slides.length === 0) return null
    const plans: SlidePlan[] = []
    for (const slide of slides) {
      const ctx: Ctx = { slide: slide.getBoundingClientRect(), css: page.css, items: [] }
      const background = await backgroundOf(slide, page, ctx)
      // the slide's own borders, over its background
      for (const strip of bordersOf(
        getComputedStyle(slide),
        { x: 0, y: 0, w: widthPx, h: heightPx },
        1,
      ).strips)
        ctx.items.push({
          kind: 'shape',
          box: strip.box,
          geometry: { kind: 'rect' },
          paint: { kind: 'solid', color: strip.color },
        })
      await readChildren(slide, ctx, slide)
      const notes = notesOf(slide)
      plans.push({
        ...(background ? { background } : {}),
        items: ctx.items,
        ...(notes ? { notes } : {}),
      })
    }
    return plans
  } finally {
    page.dispose()
  }
}

// ── the plan as ops (pure) ──────────────────────────────────────────────

type Op = TxnRequest['ops'][number]

function paragraphOps(paragraphs: PlanParagraph[], emuPerPx: number): unknown[] {
  const pt = (v: number) => Math.round(((v * emuPerPx) / 12700) * 2) / 2
  return paragraphs.map((p) => ({
    runs: p.runs.map((r) => ({
      text: r.text,
      fontSize: Math.max(1, pt(r.sizePx)),
      ...(r.bold ? { bold: true } : {}),
      ...(r.italic ? { italic: true } : {}),
      ...(r.underline ? { underline: true } : {}),
      ...(r.color ? { color: r.color } : {}),
      ...(r.family ? { fontFamily: r.family } : {}),
    })),
    ...(p.align ? { align: p.align } : {}),
    // PowerPoint's single spacing is 1.2 lines of the font size
    ...(p.lineHeight ? { lineSpacingPct: Math.round((p.lineHeight / 1.2) * 100) } : {}),
    ...(p.spaceAfterPx ? { spaceAfterPt: pt(p.spaceAfterPx) } : {}),
    ...(p.bullet
      ? { bullet: { type: 'char', char: p.bullet } }
      : p.marginPx !== undefined
        ? { bullet: { type: 'none' } }
        : {}),
    ...(p.marginPx !== undefined ? { marL: Math.round(p.marginPx * emuPerPx) } : {}),
    ...(p.hangPx ? { indent: -Math.round(p.hangPx * emuPerPx) } : {}),
  }))
}

function offsetOf(box: Box, emuPerPx: number) {
  return {
    x: Math.round(box.x * emuPerPx),
    y: Math.round(box.y * emuPerPx),
    cx: Math.max(1, Math.round(box.w * emuPerPx)),
    cy: Math.max(1, Math.round(box.h * emuPerPx)),
  }
}

function bodyPrOf(text: PlanText, emuPerPx: number) {
  const e = (v: number) => Math.round(v * emuPerPx)
  return {
    wrap: text.wrap ? 'square' : 'none',
    anchor: text.middle ? 'ctr' : 't',
    insetsEmu: {
      l: e(text.insets.l),
      t: e(text.insets.t),
      r: e(text.insets.r),
      b: e(text.insets.b),
    },
  }
}

function gradientFill(g: Gradient) {
  return {
    stops: g.stops.map((s) => ({ pos: s.pos, color: s.color })),
    angle: Math.round(ooxmlAngle(g.angleDeg) * 60000),
    ...(g.radial ? { radial: true } : {}),
  }
}

/** the ops that make one planned item on `slide` (its follow-up fill, if any, after it is made) */
export function itemOps(
  item: PlanItem,
  slide: number,
  emuPerPx: number,
): { make: Op; then?: (id: string) => Op } {
  const target = { slide }
  const offset = offsetOf(item.box, emuPerPx)
  if (item.kind === 'picture')
    return { make: { op: 'addPicture', target, bytes: item.dataUrl, offset } as Op }
  if (item.kind === 'text') {
    return {
      make: {
        op: 'addElement',
        target,
        kind: 'textbox',
        offset,
        paragraphs: paragraphOps(item.text.paragraphs, emuPerPx),
        bodyPr: bodyPrOf(item.text, emuPerPx),
      } as Op,
    }
  }
  const paint = item.paint
  const make = {
    op: 'addElement',
    target,
    kind: item.geometry.kind,
    offset,
    ...(paint?.kind === 'solid' ? { fill: paint.color } : {}),
    ...(paint?.kind === 'gradient' ? { fill: paint.gradient.stops[0]!.color } : {}),
    ...(item.stroke
      ? {
          stroke: {
            color: item.stroke.color,
            widthEmu: Math.max(1, Math.round(item.stroke.widthPx * emuPerPx)),
          },
        }
      : {}),
    ...(item.geometry.kind === 'roundRect' ? { adjustments: { adj: item.geometry.adj } } : {}),
    ...(item.text
      ? {
          paragraphs: paragraphOps(item.text.paragraphs, emuPerPx),
          bodyPr: bodyPrOf(item.text, emuPerPx),
        }
      : { bodyPr: { insetsEmu: { l: 0, t: 0, r: 0, b: 0 } } }),
  } as Op
  if (paint?.kind !== 'gradient') return { make }
  const fill = gradientFill(paint.gradient)
  return { make, then: (id) => ({ op: 'setFill', target: { slide, el: id }, fill }) as Op }
}

export function backgroundOp(background: PlanBackground, slide: number): Op {
  const target = { slide }
  if (background.kind === 'solid')
    return { op: 'setBackground', target, kind: 'solid', color: background.color } as Op
  if (background.kind === 'image')
    return {
      op: 'setBackground',
      target,
      kind: 'image',
      source: { bytes: background.dataUrl },
    } as Op
  const g = background.gradient
  return {
    op: 'setBackground',
    target,
    kind: 'gradient',
    from: g.stops[0]!.color.slice(0, 7),
    to: g.stops[g.stops.length - 1]!.color.slice(0, 7),
    angleDeg: ooxmlAngle(g.angleDeg),
    ...(g.radial ? { radial: true } : {}),
  } as Op
}

/** a step's outcome: whether it applied, and the ids of what each op made */
export type RunOps = (ops: Op[]) => { applied: boolean; created: (string | undefined)[] }

/**
 * The planned slides into the deck after slide `first - 1`. Every step is
 * tried on its own when a batch is refused, so one object the deck cannot
 * take costs only that object. False when a slide could not be added.
 */
export function insertPlannedSlides(
  plans: readonly SlidePlan[],
  first: number,
  emuPerPx: number,
  run: RunOps,
): boolean {
  const each = (ops: Op[]) => {
    if (ops.length === 0) return [] as (string | undefined)[]
    const all = run(ops)
    if (all.applied) return all.created
    return ops.map((op) => {
      const one = run([op])
      return one.applied ? one.created[0] : undefined
    })
  }
  for (const [j, plan] of plans.entries()) {
    const slide = first + j
    if (!run([{ op: 'addBlankSlide', target: { slide: slide - 1 } } as Op]).applied) return false
    if (plan.background) each([backgroundOp(plan.background, slide)])
    const made = plan.items.map((item) => itemOps(item, slide, emuPerPx))
    const created = each(made.map((m) => m.make))
    const follow: Op[] = []
    made.forEach((m, i) => {
      const id = created[i]
      if (m.then && id) follow.push(m.then(id))
    })
    each(follow)
    if (plan.notes) each([{ op: 'setNotes', target: { slide }, text: plan.notes } as Op])
  }
  return true
}
