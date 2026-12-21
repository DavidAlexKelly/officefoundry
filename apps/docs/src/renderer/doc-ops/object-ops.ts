/**
 * Shapes, text boxes and colours for the AI bridge: what the model reads
 * about them (shapesContext, paletteContext) and the ops that change them.
 *
 * A shape is one box of a top-level docProtected node's `textboxes` (a
 * paragraph anchoring several drawings packs them into one node), addressed
 * as `s<block>.<box>`. The save path diffs those boxes against the file it
 * opened (fill, outline, rotation, flips, wrap, rank, size, text) and patches
 * the drawing XML, so editing the box model is editing the file, exactly as
 * the ribbon's Shape Format controls do.
 *
 * Two kinds of op:
 *  - model ops (recolor, setShapeStyle, setShapeWrap, setShapeSize,
 *    setShapeText) build one transaction from the document alone, so a dry
 *    run plans them in full;
 *  - placement ops (moveShape, alignShape, arrangeShape) select the shapes and
 *    run the editor's own Arrange commands, which measure the laid-out page;
 *    a dry run checks their fields and shapes only.
 */
import type { Editor } from '@tiptap/core'
import type { Mark, Node as PmNode } from '@tiptap/pm/model'
import type { Transaction } from '@tiptap/pm/state'
import type { ImageWrap, Run, TextboxDisplay, TextboxParaDisplay } from '@genoffice/docx-engine'
import {
  ALIGN_MODES,
  alignSelectedObjects,
  shiftSelectedObjects,
  type AlignMode,
} from '../editor/object-align'
import { setObjectUnits, type ObjectUnit } from '../editor/object-multi-select'
import {
  bringForward,
  bringToFront,
  SHAPE_INLINE_WRAP,
  sendBackward,
  sendToBack,
  shapeWrapOf,
  withWrapFields,
} from '../editor/floating-z-order'

type Op = Record<string, unknown>

const PX_PER_PT = 96 / 72
const EMU_PER_PT = 12700
const HEX = /^#?([0-9a-f]{6})$/i

export const MODEL_OBJECT_OPS = [
  'recolor',
  'setShapeStyle',
  'setShapeWrap',
  'setShapeSize',
  'setShapeText',
] as const
export const PLACEMENT_OBJECT_OPS = ['moveShape', 'alignShape', 'arrangeShape'] as const
export const OBJECT_OPS: ReadonlySet<string> = new Set([
  ...MODEL_OBJECT_OPS,
  ...PLACEMENT_OBJECT_OPS,
])

// ---------------------------------------------------------------- shapes

export interface ShapeRef {
  id: string
  /** the docProtected node's position and top-level block index */
  pos: number
  block: number
  /** the box's index among the node's boxes */
  index: number
  box: TextboxDisplay
}

export const shapeIdOf = (block: number, index: number): string => `s${block}.${index}`

/** every shape of the body, in document order */
export function listShapes(doc: PmNode): ShapeRef[] {
  const out: ShapeRef[] = []
  doc.forEach((node, pos, block) => {
    const boxes = node.attrs?.textboxes as TextboxDisplay[] | null | undefined
    if (node.type.name !== 'docProtected' || !Array.isArray(boxes)) return
    boxes.forEach((box, index) => out.push({ id: shapeIdOf(block, index), pos, block, index, box }))
  })
  return out
}

const boxText = (box: TextboxDisplay): string =>
  box.paras
    .map((p) => p.runs.map((r) => r.text).join(''))
    .filter(Boolean)
    .join(' / ')

const clip = (s: string, n: number): string => (s.length > n ? `${s.slice(0, n - 1)}…` : s)
const pt = (px: number): string => `${Math.round(px * 0.75 * 10) / 10}pt`
const hex = (h: string | undefined): string | null =>
  h && HEX.test(h) ? `#${h.replace('#', '').toUpperCase()}` : null

function shapeKind(box: TextboxDisplay): string {
  if (box.picture) return 'picture'
  if (box.wordArtId || box.textOutline) return 'WordArt'
  if (box.lineDiag || box.lineVert || box.prst === 'line') return 'line'
  if (box.prst && box.prst !== 'rect') return `${box.prst} shape`
  return boxText(box) ? 'text box' : 'box'
}

function describeShape(s: ShapeRef): string {
  const b = s.box
  const parts = [`${s.id} ${shapeKind(b)}`]
  parts.push(`fill ${b.fillImageDataUrl ? 'picture' : (hex(b.fill) ?? 'none')}`)
  const outline = hex(b.borderColor)
  if (outline) parts.push(`outline ${outline}${b.borderWidthPx ? ` ${pt(b.borderWidthPx)}` : ''}`)
  parts.push(`wrap ${shapeWrapOf(b) ?? 'inline'}`)
  if (b.widthPx) parts.push(`${pt(b.widthPx)} × ${b.heightPx ? pt(b.heightPx) : 'auto'}`)
  if (b.offsetXEmu != null || b.offsetYEmu != null) {
    const x = Math.round((b.offsetXEmu ?? 0) / EMU_PER_PT)
    const y = Math.round((b.offsetYEmu ?? 0) / EMU_PER_PT)
    parts.push(`at ${x},${y}pt${b.pagePinned || b.pageRelV ? ' on its page' : ' from its anchor'}`)
  }
  if (b.rotDeg) parts.push(`rotated ${b.rotDeg}°`)
  if (b.z) parts.push(`z ${b.z}`)
  if (b.readOnly) parts.push('text read-only')
  const text = boxText(b)
  return `${parts.join(', ')}${text ? ` — "${clip(text, 80)}"` : ''}`
}

const SHAPES_MAX = 300

/** the "Shapes and text boxes" section of the model's context ('' with none) */
export function shapesContext(doc: PmNode): string {
  const shapes = listShapes(doc)
  if (shapes.length === 0) return ''
  const lines = shapes.slice(0, SHAPES_MAX).map(describeShape)
  if (shapes.length > SHAPES_MAX) lines.push(`… and ${shapes.length - SHAPES_MAX} more`)
  return [
    `Shapes and text boxes (${shapes.length}; s<block>.<n> is the nth drawing anchored in that block of the block list; positions are offsets in points):`,
    ...lines,
  ].join('\n')
}

// ---------------------------------------------------------------- colours

export const COLOR_PLACES = [
  'text',
  'textShading',
  'paragraphShading',
  'cellFill',
  'cellText',
  'shapeFill',
  'shapeOutline',
  'shapeText',
] as const
export type ColorPlace = (typeof COLOR_PLACES)[number]

const PLACE_LABEL: Record<ColorPlace, string> = {
  text: 'text runs',
  textShading: 'text shadings',
  paragraphShading: 'paragraph shadings',
  cellFill: 'table-cell fills',
  cellText: 'table-cell text colours',
  shapeFill: 'shape fills',
  shapeOutline: 'shape outlines',
  shapeText: 'shape text runs',
}

const norm = (value: unknown): string | null => {
  const m = typeof value === 'string' ? HEX.exec(value.trim()) : null
  return m ? m[1].toUpperCase() : null
}

function rgbOf(h: string): [number, number, number] {
  const n = parseInt(h, 16)
  return [(n >> 16) & 255, (n >> 8) & 255, n & 255]
}

/** a colour's everyday name, for "make the green ones purple" */
export function colorFamily(h: string): string {
  const [r, g, b] = rgbOf(h).map((v) => v / 255)
  const max = Math.max(r, g, b)
  const min = Math.min(r, g, b)
  const l = (max + min) / 2
  const d = max - min
  const s = d === 0 ? 0 : d / (1 - Math.abs(2 * l - 1))
  if (l < 0.1) return 'black'
  if (l > 0.94) return 'white'
  if (s < 0.15) return 'gray'
  const sector = max === r ? ((g - b) / d) % 6 : max === g ? (b - r) / d + 2 : (r - g) / d + 4
  const hue = (sector * 60 + 360) % 360
  if (hue >= 15 && hue < 45 && l < 0.4) return 'brown'
  if (hue < 15 || hue >= 345) return 'red'
  if (hue < 45) return 'orange'
  if (hue < 70) return 'yellow'
  if (hue < 165) return 'green'
  if (hue < 195) return 'teal'
  if (hue < 255) return 'blue'
  if (hue < 290) return 'purple'
  return 'pink'
}

export const COLOR_FAMILIES = [
  'red',
  'orange',
  'yellow',
  'green',
  'teal',
  'blue',
  'purple',
  'pink',
  'brown',
  'gray',
  'black',
  'white',
] as const

interface ColorSite {
  place: ColorPlace
  color: string
}

/** each colour use of the body, by place (headers and footers are not part of it) */
function eachColor(doc: PmNode, visit: (site: ColorSite) => void): void {
  const runColors = (runs: Run[], place: ColorPlace) => {
    for (const run of runs) {
      const c = norm(run.color)
      if (c) visit({ place, color: c })
    }
  }
  doc.descendants((node) => {
    if (node.isText) {
      for (const mark of node.marks) {
        if (mark.type.name !== 'docTextStyle') continue
        const c = norm(mark.attrs.color)
        if (c) visit({ place: 'text', color: c })
        const sh = norm(mark.attrs.shading)
        if (sh) visit({ place: 'textShading', color: sh })
      }
      return false
    }
    const name = node.type.name
    if (name === 'docTableCell' || name === 'docTableHeader') {
      const fill = norm(node.attrs.fill)
      if (fill) visit({ place: 'cellFill', color: fill })
      const color = norm(node.attrs.color)
      if (color) visit({ place: 'cellText', color })
    }
    const shading = norm(node.attrs?.shadingFill)
    if (shading && name !== 'docProtected') visit({ place: 'paragraphShading', color: shading })
    if (name === 'docProtected') {
      for (const box of (node.attrs.textboxes as TextboxDisplay[] | null) ?? []) {
        const fill = norm(box.fill)
        if (fill && !box.fillImageDataUrl) visit({ place: 'shapeFill', color: fill })
        const outline = norm(box.borderColor)
        if (outline) visit({ place: 'shapeOutline', color: outline })
        for (const para of box.paras) {
          runColors(para.runs, 'shapeText')
          const ps = norm(para.shadingFill)
          if (ps) visit({ place: 'paragraphShading', color: ps })
        }
      }
      return false
    }
    return true
  })
}

const PALETTE_MAX = 40

/** the "Colours in use" section: each colour, its family and where it is used, most used first */
export function paletteContext(doc: PmNode): string {
  const uses = new Map<string, Map<ColorPlace, number>>()
  eachColor(doc, ({ place, color }) => {
    const byPlace = uses.get(color) ?? new Map<ColorPlace, number>()
    byPlace.set(place, (byPlace.get(place) ?? 0) + 1)
    uses.set(color, byPlace)
  })
  if (uses.size === 0) return ''
  const total = (m: Map<ColorPlace, number>) => [...m.values()].reduce((a, b) => a + b, 0)
  const rows = [...uses].sort((a, b) => total(b[1]) - total(a[1]))
  const lines = rows.slice(0, PALETTE_MAX).map(([color, byPlace]) => {
    const where = [...byPlace].map(([place, n]) => `${n} ${PLACE_LABEL[place]}`).join(', ')
    return `#${color} (${colorFamily(color)}): ${where}`
  })
  if (rows.length > PALETTE_MAX) lines.push(`… and ${rows.length - PALETTE_MAX} more colours`)
  return [
    'Colours in use (direct formatting of the body; recolor changes them all at once):',
    ...lines,
  ].join('\n')
}

// ---------------------------------------------------------------- the guide

export const OBJECT_OPS_GUIDE = `Shapes, text boxes and colours:

The context lists every shape and text box as "Shapes and text boxes" (ids s<block>.<n>)
and every colour as "Colours in use". Shapes are not reachable with the block ops above
(they are protected blocks); use these ops. "shape" is an id, a list of ids, or "all".
Colours are "#RRGGBB". Lengths are points.

recolor {from, to, in?, tolerance?}
  Swaps colours everywhere at once: from is a colour, a list of colours, or a colour family
  (${COLOR_FAMILIES.join(', ')}), matched by hue so every shade of it changes.
  in narrows where: any of ${COLOR_PLACES.join(', ')} (default: all).
  tolerance (0-100, default 0) also takes colours that close to a "from" colour.
  "Make the green boxes purple" is recolor {from:"green", to:"#7F00FF", in:["shapeFill"]};
  "all the green" leaves "in" out.
setShapeStyle {shape, fill?, outline?, outlineWidth?, rotation?, flipH?, flipV?, textDirection?}
  fill / outline: "#RRGGBB", or null for none. rotation: degrees clockwise.
  textDirection: "horizontal", "vert" or "vert270".
setShapeWrap {shape, wrap}
  wrap: "inline", "square-left", "square-right", "topBottom", "front" (in front of text)
  or "behind" (behind text).
setShapeSize {shape, width?, height?}
setShapeText {shape, color?, bold?, italic?, underline?, fontSize?, fontFamily?, align?,
  find?, replace?}
  Formats all the text of the shapes (align: left, center, right, justify); find/replace
  changes their words. Shapes marked "text read-only" keep their text.
moveShape {shape, dx?, dy?}
  Moves shapes by that many points (dx right, dy down) on the page.
alignShape {shape, align, relativeTo?}
  align: ${ALIGN_MODES.join(', ')}; relativeTo: "page", "margin" (default) or "objects"
  (several shapes against each other).
arrangeShape {shape, order}
  order: "front", "back", "forward" or "backward" among overlapping objects.`

// ---------------------------------------------------------------- checks

export interface ObjectOutcome {
  error?: string
  plan?: string
}

type Shapes = { refs: ShapeRef[] } | { error: string }

function resolveShapes(doc: PmNode, op: Op, name: string): Shapes {
  const all = listShapes(doc)
  const want = op.shape
  if (want === 'all') {
    if (all.length === 0) return { error: `${name}: the document has no shapes.` }
    return { refs: all }
  }
  const ids = typeof want === 'string' ? [want] : Array.isArray(want) ? want : null
  if (!ids || ids.length === 0 || ids.some((id) => typeof id !== 'string'))
    return { error: `${name}: "shape" must be a shape id like "s12.0", a list of them, or "all".` }
  const byId = new Map(all.map((s) => [s.id, s]))
  const missing = (ids as string[]).filter((id) => !byId.has(id))
  if (missing.length)
    return {
      error: `${name}: no shape ${missing.map((m) => `"${m}"`).join(', ')}. ${
        all.length
          ? `Shapes: ${all
              .slice(0, 20)
              .map((s) => s.id)
              .join(', ')}${all.length > 20 ? ', …' : ''}.`
          : 'The document has no shapes.'
      }`,
    }
  return { refs: [...new Set(ids as string[])].map((id) => byId.get(id)!) }
}

const isNum = (v: unknown): v is number => typeof v === 'number' && Number.isFinite(v)
const isBool = (v: unknown): v is boolean => typeof v === 'boolean'

function colorField(op: Op, key: string, name: string, nullable: boolean): string | null {
  const v = op[key]
  if (v === undefined) return null
  if (v === null && nullable) return null
  return norm(v)
    ? null
    : `${name}: "${key}" must be a colour like "#7F00FF"${nullable ? ' or null' : ''}.`
}

// ---------------------------------------------------------------- recolor

interface ColorMatcher {
  test(c: string): boolean
  describe: string
}

function matcherOf(op: Op): ColorMatcher | string {
  const from = op.from
  const tolerance = op.tolerance ?? 0
  if (!isNum(tolerance) || tolerance < 0 || tolerance > 100)
    return 'recolor: "tolerance" must be a number from 0 to 100.'
  if (
    typeof from === 'string' &&
    (COLOR_FAMILIES as readonly string[]).includes(from.toLowerCase())
  ) {
    const family = from.toLowerCase()
    return { test: (c) => colorFamily(c) === family, describe: `every ${family}` }
  }
  const list = typeof from === 'string' ? [from] : Array.isArray(from) ? from : null
  const colors = list?.map(norm)
  if (!colors || colors.length === 0 || colors.some((c) => !c))
    return `recolor: "from" must be a colour like "#3A7D44", a list of them, or a colour family (${COLOR_FAMILIES.join(', ')}).`
  // tolerance 100 reaches the far corner of the RGB cube
  const reach = (tolerance / 100) * Math.sqrt(3 * 255 * 255)
  const rgbs = (colors as string[]).map(rgbOf)
  return {
    test: (c) => {
      const [r, g, b] = rgbOf(c)
      return rgbs.some(([R, G, B]) => Math.hypot(r - R, g - G, b - B) <= reach)
    },
    describe: (colors as string[]).map((c) => `#${c}`).join(', '),
  }
}

function placesOf(op: Op): Set<ColorPlace> | string {
  if (op.in === undefined) return new Set(COLOR_PLACES)
  const list = typeof op.in === 'string' ? [op.in] : Array.isArray(op.in) ? op.in : null
  if (
    !list ||
    list.length === 0 ||
    list.some((p) => !(COLOR_PLACES as readonly unknown[]).includes(p))
  )
    return `recolor: "in" must list places from ${COLOR_PLACES.join(', ')}.`
  return new Set(list as ColorPlace[])
}

/** recolour on tr; the count of changes per place */
function recolorOn(
  tr: Transaction,
  match: ColorMatcher,
  to: string,
  places: Set<ColorPlace>,
): Map<ColorPlace, number> {
  const counts = new Map<ColorPlace, number>()
  const hit = (place: ColorPlace, value: unknown): boolean => {
    if (!places.has(place)) return false
    const c = norm(value)
    if (!c || c === to || !match.test(c)) return false
    counts.set(place, (counts.get(place) ?? 0) + 1)
    return true
  }
  const doc = tr.doc
  doc.descendants((node, pos) => {
    if (node.isText) {
      for (const mark of node.marks) {
        if (mark.type.name !== 'docTextStyle') continue
        const attrs: Record<string, unknown> = { ...mark.attrs }
        let changed = false
        if (hit('text', attrs.color)) {
          attrs.color = to
          changed = true
        }
        if (hit('textShading', attrs.shading)) {
          attrs.shading = to
          if (attrs.shadingDisplay) attrs.shadingDisplay = to
          changed = true
        }
        if (changed) tr.addMark(pos, pos + node.nodeSize, (mark as Mark).type.create(attrs))
      }
      return false
    }
    const name = node.type.name
    const attrs: Record<string, unknown> = { ...node.attrs }
    let changed = false
    if (name === 'docTableCell' || name === 'docTableHeader') {
      if (hit('cellFill', attrs.fill)) {
        attrs.fill = to
        changed = true
      }
      if (hit('cellText', attrs.color)) {
        attrs.color = to
        changed = true
      }
    }
    if (
      name !== 'docProtected' &&
      'shadingFill' in attrs &&
      hit('paragraphShading', attrs.shadingFill)
    ) {
      attrs.shadingFill = to
      if (attrs.shadingDisplay) attrs.shadingDisplay = to
      changed = true
    }
    if (name === 'docProtected' && Array.isArray(attrs.textboxes)) {
      let boxesChanged = false
      const boxes = (attrs.textboxes as TextboxDisplay[]).map((box) => {
        const next: TextboxDisplay = { ...box }
        let changedBox = false
        if (!box.fillImageDataUrl && hit('shapeFill', box.fill)) {
          next.fill = to
          changedBox = true
        }
        if (hit('shapeOutline', box.borderColor)) {
          next.borderColor = to
          changedBox = true
        }
        if (!box.readOnly) {
          const paras = box.paras.map((para) => {
            let paraChanged = false
            const runs = para.runs.map((run) => {
              if (!hit('shapeText', run.color)) return run
              paraChanged = true
              return { ...run, color: to }
            })
            const p: TextboxParaDisplay = paraChanged ? { ...para, runs } : para
            if (hit('paragraphShading', para.shadingFill)) return { ...p, shadingFill: to }
            return p
          })
          if (paras.some((p, i) => p !== box.paras[i])) {
            next.paras = paras
            changedBox = true
          }
        }
        if (changedBox) boxesChanged = true
        return changedBox ? next : box
      })
      if (boxesChanged) {
        attrs.textboxes = boxes
        changed = true
      }
    }
    if (changed) tr.setNodeMarkup(pos, undefined, aiMarked(node, attrs))
    return name !== 'docProtected'
  })
  return counts
}

/** the yellow AI mark, on the nodes that carry it */
function aiMarked(node: PmNode, attrs: Record<string, unknown>): Record<string, unknown> {
  return 'aiChanged' in node.attrs ? { ...attrs, aiChanged: true } : attrs
}

// ---------------------------------------------------------------- shape edits

/** write edited boxes back; box 0 also mirrors its wrap into the node's imageWrap (the ribbon's contract) */
function writeBoxes(
  tr: Transaction,
  refs: ShapeRef[],
  edit: (box: TextboxDisplay) => TextboxDisplay | null,
): number {
  let changed = 0
  const byPos = new Map<number, ShapeRef[]>()
  for (const ref of refs) byPos.set(ref.pos, [...(byPos.get(ref.pos) ?? []), ref])
  for (const [pos, list] of byPos) {
    const node = tr.doc.nodeAt(pos)
    if (!node) continue
    const boxes = [...(node.attrs.textboxes as TextboxDisplay[])]
    const attrs: Record<string, unknown> = { ...node.attrs }
    let any = false
    for (const ref of list) {
      const next = edit(boxes[ref.index])
      if (!next) continue
      boxes[ref.index] = next
      any = true
      changed++
      if (ref.index === 0) attrs.imageWrap = shapeWrapOf(next) ?? SHAPE_INLINE_WRAP
    }
    if (any) tr.setNodeMarkup(pos, undefined, aiMarked(node, { ...attrs, textboxes: boxes }))
  }
  return changed
}

const VERTS = ['horizontal', 'vert', 'vert270'] as const

function styleEdit(op: Op): ((box: TextboxDisplay) => TextboxDisplay | null) | string {
  const name = 'setShapeStyle'
  for (const [key, nullable] of [
    ['fill', true],
    ['outline', true],
  ] as const) {
    const error = colorField(op, key, name, nullable)
    if (error) return error
  }
  if (
    op.outlineWidth !== undefined &&
    !(isNum(op.outlineWidth) && op.outlineWidth >= 0 && op.outlineWidth <= 50)
  )
    return `${name}: "outlineWidth" must be points from 0 to 50.`
  if (op.rotation !== undefined && !isNum(op.rotation))
    return `${name}: "rotation" must be degrees.`
  for (const key of ['flipH', 'flipV'])
    if (op[key] !== undefined && !isBool(op[key])) return `${name}: "${key}" must be true or false.`
  if (op.textDirection !== undefined && !(VERTS as readonly unknown[]).includes(op.textDirection))
    return `${name}: "textDirection" must be ${VERTS.join(', ')}.`
  const keys = ['fill', 'outline', 'outlineWidth', 'rotation', 'flipH', 'flipV', 'textDirection']
  if (!keys.some((k) => op[k] !== undefined))
    return `${name}: give at least one of ${keys.join(', ')}.`
  return (box) => {
    const next: TextboxDisplay = { ...box }
    if (op.fill !== undefined) {
      if (op.fill === null) delete next.fill
      else next.fill = norm(op.fill)!
    }
    if (op.outline !== undefined) {
      if (op.outline === null) delete next.borderColor
      else next.borderColor = norm(op.outline)!
    }
    if (op.outlineWidth !== undefined) {
      const px = Math.round((op.outlineWidth as number) * PX_PER_PT * 100) / 100
      if (px) next.borderWidthPx = px
      else delete next.borderWidthPx
    }
    if (op.rotation !== undefined) {
      const deg = (((op.rotation as number) % 360) + 360) % 360
      if (deg) next.rotDeg = deg
      else delete next.rotDeg
    }
    for (const key of ['flipH', 'flipV'] as const) {
      if (op[key] === undefined) continue
      if (op[key]) next[key] = true
      else delete next[key]
    }
    if (op.textDirection !== undefined) {
      if (op.textDirection === 'horizontal') delete next.vert
      else next.vert = op.textDirection as TextboxDisplay['vert']
    }
    return next
  }
}

const WRAPS = ['inline', 'square-left', 'square-right', 'topBottom', 'front', 'behind'] as const

function wrapEdit(op: Op): ((box: TextboxDisplay) => TextboxDisplay | null) | string {
  if (!(WRAPS as readonly unknown[]).includes(op.wrap))
    return `setShapeWrap: "wrap" must be ${WRAPS.join(', ')}.`
  const mode = op.wrap === 'inline' ? null : (op.wrap as ImageWrap)
  return (box) => (shapeWrapOf(box) === mode ? null : withWrapFields(box, mode))
}

function sizeEdit(op: Op): ((box: TextboxDisplay) => TextboxDisplay | null) | string {
  const ok = (v: unknown) => v === undefined || (isNum(v) && v > 0 && v <= 2000)
  if (!ok(op.width) || !ok(op.height))
    return 'setShapeSize: "width" and "height" must be points from 1 to 2000.'
  if (op.width === undefined && op.height === undefined)
    return 'setShapeSize: give "width", "height" or both.'
  return (box) => {
    const next: TextboxDisplay = { ...box }
    if (op.width !== undefined) next.widthPx = Math.round((op.width as number) * PX_PER_PT)
    if (op.height !== undefined) {
      next.heightPx = Math.round((op.height as number) * PX_PER_PT)
      next.minHeightPx = next.heightPx
    }
    return next
  }
}

const ALIGNS = ['left', 'center', 'right', 'justify'] as const

function textEdit(op: Op): ((box: TextboxDisplay) => TextboxDisplay | null) | string {
  const name = 'setShapeText'
  const error = colorField(op, 'color', name, true)
  if (error) return error
  for (const key of ['bold', 'italic', 'underline'])
    if (op[key] !== undefined && !isBool(op[key])) return `${name}: "${key}" must be true or false.`
  if (op.fontSize !== undefined && !(isNum(op.fontSize) && op.fontSize >= 1 && op.fontSize <= 1638))
    return `${name}: "fontSize" must be points from 1 to 1638.`
  if (op.fontFamily !== undefined && (typeof op.fontFamily !== 'string' || !op.fontFamily.trim()))
    return `${name}: "fontFamily" must be a font name.`
  if (op.align !== undefined && !(ALIGNS as readonly unknown[]).includes(op.align))
    return `${name}: "align" must be ${ALIGNS.join(', ')}.`
  if (op.find !== undefined && (typeof op.find !== 'string' || !op.find))
    return `${name}: "find" must be the text to replace.`
  if (op.find !== undefined && typeof op.replace !== 'string')
    return `${name}: "replace" must go with "find".`
  const keys = ['color', 'bold', 'italic', 'underline', 'fontSize', 'fontFamily', 'align', 'find']
  if (!keys.some((k) => op[k] !== undefined))
    return `${name}: give at least one of ${keys.join(', ')}.`
  const run = (r: Run): Run => {
    const next: Run = { ...r }
    if (op.color !== undefined) {
      if (op.color === null) delete next.color
      else next.color = norm(op.color)!
    }
    for (const key of ['bold', 'italic', 'underline'] as const) {
      if (op[key] === undefined) continue
      if (op[key]) next[key] = true
      else delete next[key]
    }
    if (op.fontSize !== undefined) next.sizeHalfPoints = Math.round((op.fontSize as number) * 2)
    if (op.fontFamily !== undefined) {
      next.font = String(op.fontFamily).trim()
      next.fontAscii = next.font
    }
    if (op.find !== undefined)
      next.text = r.text.split(op.find as string).join(op.replace as string)
    return next
  }
  return (box) => {
    if (box.readOnly) return null
    const paras = box.paras.map((p) => ({
      ...p,
      runs: p.runs.map(run),
      ...(op.align !== undefined ? { align: op.align as TextboxParaDisplay['align'] } : {}),
    }))
    if (JSON.stringify(paras) === JSON.stringify(box.paras)) return null
    return { ...box, paras }
  }
}

// ---------------------------------------------------------------- running

const plural = (n: number, one: string, many = `${one}s`) => `${n} ${n === 1 ? one : many}`

/**
 * Check one object op against the editor's document, and unless dryRun carry
 * it out. A model op builds and dispatches one transaction; a placement op
 * selects its shapes and runs the editor's Arrange command.
 */
export function runObjectOp(editor: Editor, op: Op, dryRun: boolean): ObjectOutcome {
  const name = String(op.op)
  if (name === 'recolor') {
    const match = matcherOf(op)
    if (typeof match === 'string') return { error: match }
    const to = norm(op.to)
    if (!to) return { error: 'recolor: "to" must be a colour like "#7F00FF".' }
    const places = placesOf(op)
    if (typeof places === 'string') return { error: places }
    const tr = editor.state.tr
    const counts = recolorOn(tr, match, to, places)
    const total = [...counts.values()].reduce((a, b) => a + b, 0)
    if (total === 0)
      return {
        error: `recolor: nothing in ${[...places].join(', ')} is ${match.describe}; "Colours in use" in the context lists the colours there are.`,
      }
    if (!dryRun) editor.view.dispatch(tr)
    const where = [...counts].map(([p, n]) => `${n} ${PLACE_LABEL[p]}`).join(', ')
    return { plan: `recolor ${match.describe} to #${to}: ${where}` }
  }

  const shapes = resolveShapes(editor.state.doc, op, name)
  if ('error' in shapes) return { error: shapes.error }
  const { refs } = shapes
  const ids = refs.length > 6 ? plural(refs.length, 'shape') : refs.map((r) => r.id).join(', ')

  const edit =
    name === 'setShapeStyle'
      ? styleEdit(op)
      : name === 'setShapeWrap'
        ? wrapEdit(op)
        : name === 'setShapeSize'
          ? sizeEdit(op)
          : name === 'setShapeText'
            ? textEdit(op)
            : null
  if (typeof edit === 'string') return { error: edit }
  if (edit) {
    const tr = editor.state.tr
    const changed = writeBoxes(tr, refs, edit)
    if (changed === 0)
      return {
        error: `${name}: ${ids} ${refs.length === 1 ? 'is' : 'are'} already like that${
          name === 'setShapeText' && refs.some((r) => r.box.readOnly)
            ? ' (or the text is read-only)'
            : ''
        }.`,
      }
    if (!dryRun) editor.view.dispatch(tr)
    return { plan: `${name} on ${ids}${changed < refs.length ? ` (${changed} changed)` : ''}` }
  }

  // placement ops
  let place: () => boolean
  if (name === 'moveShape') {
    const dx = op.dx ?? 0
    const dy = op.dy ?? 0
    if (!isNum(dx) || !isNum(dy) || Math.abs(dx) > 2000 || Math.abs(dy) > 2000)
      return { error: 'moveShape: "dx" and "dy" must be points (up to 2000 either way).' }
    if (!dx && !dy) return { error: 'moveShape: give "dx", "dy" or both.' }
    place = () => shiftSelectedObjects(editor, dx * PX_PER_PT, dy * PX_PER_PT)
  } else if (name === 'alignShape') {
    if (!(ALIGN_MODES as readonly unknown[]).includes(op.align))
      return { error: `alignShape: "align" must be ${ALIGN_MODES.join(', ')}.` }
    const frame = op.relativeTo ?? 'margin'
    if (frame !== 'page' && frame !== 'margin' && frame !== 'objects')
      return { error: 'alignShape: "relativeTo" must be page, margin or objects.' }
    if (frame === 'objects' && refs.length < 2)
      return { error: 'alignShape: relativeTo "objects" needs two shapes or more.' }
    place = () => alignSelectedObjects(editor, op.align as AlignMode, frame)
  } else if (name === 'arrangeShape') {
    const orders = {
      front: bringToFront,
      back: sendToBack,
      forward: bringForward,
      backward: sendBackward,
    }
    const order = orders[op.order as keyof typeof orders]
    if (!order) return { error: 'arrangeShape: "order" must be front, back, forward or backward.' }
    if (refs.length > 1 && (op.order === 'forward' || op.order === 'backward'))
      return { error: 'arrangeShape: forward and backward take one shape at a time.' }
    place = () => {
      // front/back are document-wide ranks: one shape at a time keeps their order among themselves
      for (const ref of refs) {
        select(editor, [ref])
        order(editor)
      }
      return true
    }
  } else return { error: `unknown op "${name}"` }

  if (dryRun) return { plan: `${name} on ${ids}` }
  if (name !== 'arrangeShape') select(editor, refs)
  const before = editor.state.doc
  place()
  if (editor.state.doc === before)
    return {
      error: `${name}: ${ids} did not move (it may be in line with the text: setShapeWrap first).`,
    }
  return { plan: `${name} on ${ids}` }
}

/** select the shapes together, the first as the primary object */
function select(editor: Editor, refs: ShapeRef[]): void {
  const units: ObjectUnit[] = refs.map((r) => ({ pos: r.pos, box: r.index }))
  editor.view.dispatch(setObjectUnits(editor.state.tr, units))
}
