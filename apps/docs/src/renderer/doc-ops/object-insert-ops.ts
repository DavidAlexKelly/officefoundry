/**
 * New drawings for the AI bridge, and the ops that take them away, copy them
 * or put them together: insertShape, insertTextBox, insertPicture,
 * deleteShape, duplicateShape, groupShapes, ungroupShapes and fitShapeToText.
 *
 * A new shape or text box is the same docProtected paragraph the ribbon's
 * Insert tab makes; grouping and fitting run the editor's own Arrange
 * commands on the laid-out page, so a dry run checks their fields only.
 */
import type { Editor } from '@tiptap/core'
import type { TextboxDisplay } from '@genoffice/docx-engine'
import { insertShapeAt } from '../components/ribbon-tabs'
import { groupSelectedObjects, ungroupSelectedObjects } from '../editor/object-group'
import { pageZoom, shiftSelectedObjects } from '../editor/object-align'
import { setObjectUnits, type ObjectUnit } from '../editor/object-multi-select'
import { insertPosition, pictureNode, resolveFloat, textBoxNode } from './floating-ops'
import { listShapes, type ShapeRef } from './object-ops'

type Op = Record<string, unknown>

export const INSERT_OBJECT_OPS: ReadonlySet<string> = new Set([
  'insertShape',
  'insertTextBox',
  'insertPicture',
  'deleteShape',
  'duplicateShape',
  'groupShapes',
  'ungroupShapes',
  'fitShapeToText',
])

/** Word's preset names for the shapes a request is likely to name */
export const SHAPE_KINDS = [
  'rect',
  'roundRect',
  'ellipse',
  'triangle',
  'rtTriangle',
  'diamond',
  'pentagon',
  'hexagon',
  'octagon',
  'star5',
  'rightArrow',
  'leftArrow',
  'upArrow',
  'downArrow',
  'chevron',
  'heart',
  'cloud',
  'wedgeRectCallout',
  'wedgeRoundRectCallout',
  'line',
  'straightConnector1',
] as const

export const INSERT_OBJECT_OPS_GUIDE = `New shapes, text boxes and pictures:

insertShape {kind, after?, width?, height?}
  A new shape after block "after" (default: the end), floating over the text. kind: one of
  ${SHAPE_KINDS.join(', ')}. width/height in points (default 142 × 85). The new shape is
  blue with white text: follow it with setShapeStyle and setShapeText on its id, which is
  "s<block>.0" with <block> = after + 1.
insertTextBox {text, after?, width, height, x, y, anchor?, wrap?, fill?, borderColor?,
  fontSize?, bold?, color?, align?}
  A text box (text: "\\n" between paragraphs); x/y in points from the anchor: paragraph
  (default) or page. wrap: topAndBottom (default for paragraph) or none (over the text).
  fill/borderColor null for none.
insertPicture {src, after?, width?, height?, float?, altText?}
  src: a "data:image/png;base64,…", "data:image/jpeg;base64,…" or "data:image/svg+xml,…"
  URL (an SVG you write is how to draw a diagram or icon). Only one of width/height keeps
  the picture's proportions. float {anchor?: paragraph|page|margin, x, y, wrap?: square|
  tight|topAndBottom|behind|inFront} places it off the text line.
deleteShape {shape}
  Deletes shapes whose paragraph holds nothing else.
duplicateShape {shape, dx?, dy?}
  A copy of a shape (its kind, size, colours and text) after its block, moved by dx/dy
  points (default 12 each way).
groupShapes {shape: [ids]} · ungroupShapes {shape}
  Shapes that are grouped move and resize together.
fitShapeToText {shape, fromBlock, toBlock?, padding?}
  Moves and resizes a shape to sit around blocks fromBlock..toBlock with padding points
  of room (default 6). This is the way to line a panel or a highlight box up with the
  text it belongs behind.`

export interface InsertOutcome {
  error?: string
  plan?: string
}

const isNum = (v: unknown): v is number => typeof v === 'number' && Number.isFinite(v)
const isInt = (v: unknown): v is number => Number.isInteger(v)
const PX_PER_PT = 96 / 72
const EMU_PER_PT = 12700

function shapesOf(editor: Editor, want: unknown, name: string): ShapeRef[] | string {
  const all = listShapes(editor.state.doc)
  const ids = typeof want === 'string' ? [want] : Array.isArray(want) ? want : null
  if (!ids || ids.length === 0 || ids.some((id) => typeof id !== 'string'))
    return `${name}: "shape" must be a shape id like "s12.0" or a list of them.`
  const byId = new Map(all.map((s) => [s.id, s]))
  const missing = (ids as string[]).filter((id) => !byId.has(id))
  if (missing.length)
    return `${name}: no shape ${missing.map((m) => `"${m}"`).join(', ')}${
      all.length
        ? `. Shapes: ${all
            .slice(0, 20)
            .map((s) => s.id)
            .join(', ')}`
        : '; the document has none'
    }.`
  return [...new Set(ids as string[])].map((id) => byId.get(id)!)
}

function select(editor: Editor, refs: ShapeRef[]): void {
  const units: ObjectUnit[] = refs.map((r) => ({ pos: r.pos, box: r.index }))
  editor.view.dispatch(setObjectUnits(editor.state.tr, units))
}

/** where "after" puts a new block, and the index it gets */
function placeOf(
  editor: Editor,
  after: unknown,
  name: string,
): { pos: number; index: number } | string {
  const at = insertPosition(editor, after)
  if ('error' in at) return `${name}: ${at.error.replace('afterBlockIndex', '"after"')}.`
  return { pos: at.pos, index: at.after + 1 }
}

/** the boxes of the new block at `index`, written with `edit` */
function editNewBox(editor: Editor, index: number, edit: (box: TextboxDisplay) => TextboxDisplay) {
  const doc = editor.state.doc
  if (index >= doc.childCount) return
  let pos = 0
  doc.forEach((_n, offset, i) => {
    if (i === index) pos = offset
  })
  const node = doc.child(index)
  const boxes = node.attrs.textboxes as TextboxDisplay[] | null
  if (!boxes?.length) return
  editor.view.dispatch(
    editor.state.tr.setNodeMarkup(pos, undefined, {
      ...node.attrs,
      textboxes: [edit(boxes[0]!), ...boxes.slice(1)],
    }),
  )
}

// ---------------------------------------------------------------- pictures

interface Decoded {
  base64: string
  mime: 'image/png' | 'image/jpeg' | 'image/gif'
  width: number
  height: number
}

const PICTURE_MAX_BYTES = 8 * 1024 * 1024

/** the picture a data: URL holds; an SVG is drawn to a PNG at twice its size */
async function decodePicture(src: string): Promise<Decoded | string> {
  const m = /^data:([a-z/+.-]+)(;base64)?,(.*)$/is.exec(src.trim())
  if (!m)
    return 'insertPicture: "src" must be a data: URL (data:image/png;base64,… or data:image/svg+xml,…).'
  const mime = m[1]!.toLowerCase()
  const base64 = !!m[2]
  const body = m[3]!
  if (body.length > PICTURE_MAX_BYTES * 1.4)
    return 'insertPicture: the picture is larger than 8 MB.'
  if (mime === 'image/svg+xml') {
    let svg: string
    try {
      svg = base64 ? atob(body) : decodeURIComponent(body)
    } catch {
      return 'insertPicture: the SVG data cannot be read.'
    }
    return rasterSvg(svg)
  }
  if (mime !== 'image/png' && mime !== 'image/jpeg' && mime !== 'image/gif')
    return 'insertPicture: the picture must be PNG, JPEG, GIF or SVG.'
  if (!base64) return 'insertPicture: a PNG, JPEG or GIF must be base64 (";base64,").'
  const size = await naturalSize(`data:${mime};base64,${body}`)
  if (!size) return 'insertPicture: that picture cannot be read.'
  return { base64: body.replace(/\s+/g, ''), mime, ...size }
}

function loadImage(url: string): Promise<HTMLImageElement | null> {
  return new Promise((resolve) => {
    const img = new Image()
    img.onload = () => resolve(img)
    img.onerror = () => resolve(null)
    img.src = url
  })
}

async function naturalSize(url: string): Promise<{ width: number; height: number } | null> {
  const img = await loadImage(url)
  return img && img.naturalWidth > 0 ? { width: img.naturalWidth, height: img.naturalHeight } : null
}

async function rasterSvg(svg: string): Promise<Decoded | string> {
  if (!/<svg[\s>]/i.test(svg)) return 'insertPicture: the SVG has no <svg> element.'
  // an SVG drawn into a canvas reaches nothing outside itself; still, keep it to plain drawing
  if (/<(script|foreignObject)[\s>]|\shref\s*=\s*["']?(?!#|data:)/i.test(svg))
    return 'insertPicture: the SVG may only draw (no scripts, foreignObject or outside links).'
  const doc = new DOMParser().parseFromString(svg, 'image/svg+xml')
  const root = doc.documentElement
  if (root.nodeName.toLowerCase() !== 'svg') return 'insertPicture: the SVG cannot be read.'
  const view = (root.getAttribute('viewBox') ?? '').split(/[\s,]+/).map(Number)
  const dim = (attr: string, fallback: number | undefined) => {
    const v = parseFloat(root.getAttribute(attr) ?? '')
    return Number.isFinite(v) && v > 0 ? v : fallback
  }
  const width = dim('width', view.length === 4 ? view[2] : undefined) ?? 300
  const height = dim('height', view.length === 4 ? view[3] : undefined) ?? 150
  if (!root.getAttribute('xmlns')) root.setAttribute('xmlns', 'http://www.w3.org/2000/svg')
  root.setAttribute('width', String(width))
  root.setAttribute('height', String(height))
  const text = new XMLSerializer().serializeToString(root)
  const img = await loadImage(`data:image/svg+xml;charset=utf-8,${encodeURIComponent(text)}`)
  if (!img) return 'insertPicture: the SVG cannot be drawn.'
  const scale = 2
  const canvas = document.createElement('canvas')
  canvas.width = Math.max(1, Math.round(width * scale))
  canvas.height = Math.max(1, Math.round(height * scale))
  const ctx = canvas.getContext('2d')
  if (!ctx) return 'insertPicture: the SVG cannot be drawn here.'
  ctx.drawImage(img, 0, 0, canvas.width, canvas.height)
  const png = canvas.toDataURL('image/png').split(',')[1] ?? ''
  return { base64: png, mime: 'image/png', width: Math.round(width), height: Math.round(height) }
}

// ---------------------------------------------------------------- running

export async function runInsertOp(editor: Editor, op: Op, dryRun: boolean): Promise<InsertOutcome> {
  const name = String(op.op)
  switch (name) {
    case 'insertShape': {
      const kind = op.kind ?? 'rect'
      if (typeof kind !== 'string' || !(SHAPE_KINDS as readonly string[]).includes(kind))
        return { error: `insertShape: "kind" must be one of ${SHAPE_KINDS.join(', ')}.` }
      const ok = (v: unknown) => v === undefined || (isNum(v) && v > 0 && v <= 2000)
      if (!ok(op.width) || !ok(op.height))
        return { error: 'insertShape: "width" and "height" must be points from 1 to 2000.' }
      const at = placeOf(editor, op.after, name)
      if (typeof at === 'string') return { error: at }
      if (!dryRun) {
        const done = insertShapeAt(editor, kind, {
          widthEmu: Math.round(((op.width as number | undefined) ?? 142) * EMU_PER_PT),
          heightEmu: Math.round(((op.height as number | undefined) ?? 85) * EMU_PER_PT),
          atPos: at.pos,
        })
        if (done === null) return { error: 'insertShape: the shape could not be inserted there.' }
      }
      return { plan: `insert a ${kind} as s${at.index}.0` }
    }
    case 'insertTextBox': {
      const input = { ...op }
      for (const k of ['width', 'height', 'x', 'y', 'fontSize'])
        if (isNum(input[k])) input[k] = `${input[k] as number}pt`
      if (input.x === undefined) input.x = '0pt'
      if (input.y === undefined) input.y = '0pt'
      const built = textBoxNode(input)
      if ('error' in built) return { error: `insertTextBox: ${built.error}.` }
      const at = placeOf(editor, op.after, name)
      if (typeof at === 'string') return { error: at }
      if (!dryRun && !editor.commands.insertContentAt(at.pos, built.node))
        return { error: 'insertTextBox: the text box could not be inserted there.' }
      return { plan: `insert a text box as s${at.index}.0` }
    }
    case 'insertPicture': {
      if (typeof op.src !== 'string')
        return { error: 'insertPicture: "src" is the picture as a data: URL.' }
      let float
      if (op.float !== undefined) {
        const f = { ...(op.float as Record<string, unknown>) }
        for (const k of ['x', 'y']) if (isNum(f[k])) f[k] = `${f[k] as number}pt`
        const resolved = resolveFloat(f)
        if ('error' in resolved) return { error: `insertPicture: ${resolved.error}.` }
        float = resolved.float
      }
      const at = placeOf(editor, op.after, name)
      if (typeof at === 'string') return { error: at }
      const picture = await decodePicture(op.src)
      if (typeof picture === 'string') return { error: picture }
      const built = pictureNode({
        base64: picture.base64,
        mime: picture.mime,
        naturalWidth: picture.width,
        naturalHeight: picture.height,
        width: isNum(op.width) ? `${op.width}pt` : op.width,
        height: isNum(op.height) ? `${op.height}pt` : op.height,
        float,
        altText: typeof op.altText === 'string' ? op.altText : undefined,
      })
      if ('error' in built) return { error: `insertPicture: ${built.error}.` }
      if (!dryRun && !editor.commands.insertContentAt(at.pos, built.node))
        return { error: 'insertPicture: the picture could not be inserted there.' }
      return {
        plan: `insert a ${built.widthPx}×${built.heightPx}px picture after block ${at.index - 1}`,
      }
    }
    case 'deleteShape': {
      const refs = shapesOf(editor, op.shape, name)
      if (typeof refs === 'string') return { error: refs }
      const doc = editor.state.doc
      for (const ref of refs) {
        const node = doc.nodeAt(ref.pos)!
        const boxes = (node.attrs.textboxes as TextboxDisplay[] | null)?.length ?? 0
        const all = refs.filter((r) => r.pos === ref.pos).length
        if (boxes !== all)
          return {
            error: `deleteShape: ${ref.id} shares its paragraph with other drawings, so it cannot be deleted alone; delete them all (${Array.from({ length: boxes }, (_, i) => `s${ref.block}.${i}`).join(', ')}), or make it invisible with setShapeStyle {fill:null, outline:null}.`,
          }
      }
      if (!dryRun) {
        const tr = editor.state.tr
        const blocks = [...new Set(refs.map((r) => r.pos))].sort((a, b) => b - a)
        for (const pos of blocks) {
          const node = tr.doc.nodeAt(pos)!
          tr.delete(pos, pos + node.nodeSize)
        }
        // a document is never left without a block to type in
        if (tr.doc.childCount === 0) tr.insert(0, editor.schema.nodes.docParagraph!.create())
        editor.view.dispatch(tr)
      }
      return { plan: `delete ${refs.map((r) => r.id).join(', ')}` }
    }
    case 'duplicateShape': {
      const refs = shapesOf(editor, op.shape, name)
      if (typeof refs === 'string') return { error: refs }
      if (refs.length !== 1) return { error: 'duplicateShape: one shape at a time.' }
      const ref = refs[0]!
      const box = ref.box
      if (!box.prst)
        return { error: `duplicateShape: ${ref.id} is not a shape that can be copied.` }
      const dx = op.dx ?? 12
      const dy = op.dy ?? 12
      if (!isNum(dx) || !isNum(dy)) return { error: 'duplicateShape: "dx" and "dy" are points.' }
      if (dryRun) return { plan: `copy ${ref.id} to s${ref.block + 1}.0` }
      const at = insertPosition(editor, ref.block)
      if ('error' in at) return { error: `duplicateShape: ${at.error}.` }
      const done = insertShapeAt(editor, box.prst, {
        widthEmu: Math.round((box.widthPx ?? 180) * 9525),
        heightEmu: Math.round((box.heightPx ?? box.minHeightPx ?? 80) * 9525),
        atPos: at.pos,
      })
      if (done === null) return { error: 'duplicateShape: the copy could not be inserted.' }
      const index = ref.block + 1
      editNewBox(
        editor,
        index,
        (fresh) =>
          ({
            ...box,
            shapeId: fresh.shapeId,
            offsetXEmu: fresh.offsetXEmu,
            offsetYEmu: fresh.offsetYEmu,
            groupId: undefined,
          }) as TextboxDisplay,
      )
      const copy = listShapes(editor.state.doc).find((s) => s.block === index)
      if (copy && (dx || dy)) {
        select(editor, [copy])
        shiftSelectedObjects(editor, dx * PX_PER_PT, dy * PX_PER_PT)
      }
      return { plan: `copy ${ref.id} to s${index}.0` }
    }
    case 'groupShapes':
    case 'ungroupShapes': {
      const refs = shapesOf(editor, op.shape, name)
      if (typeof refs === 'string') return { error: refs }
      if (name === 'groupShapes' && refs.length < 2)
        return { error: 'groupShapes: give two shapes or more.' }
      if (dryRun)
        return {
          plan: `${name === 'groupShapes' ? 'group' : 'ungroup'} ${refs.map((r) => r.id).join(', ')}`,
        }
      select(editor, refs)
      const done =
        name === 'groupShapes' ? groupSelectedObjects(editor) : ungroupSelectedObjects(editor)
      if (!done)
        return {
          error:
            name === 'groupShapes'
              ? 'groupShapes: those shapes cannot be grouped (each must float, in its own paragraph, and not be in a group already).'
              : 'ungroupShapes: those shapes are not in a group.',
        }
      return {
        plan: `${name === 'groupShapes' ? 'group' : 'ungroup'} ${refs.map((r) => r.id).join(', ')}`,
      }
    }
    case 'fitShapeToText':
      return fitShape(editor, op, dryRun)
  }
  return { error: `unknown op "${name}"` }
}

function fitShape(editor: Editor, op: Op, dryRun: boolean): InsertOutcome {
  const refs = shapesOf(editor, op.shape, 'fitShapeToText')
  if (typeof refs === 'string') return { error: refs }
  if (refs.length !== 1) return { error: 'fitShapeToText: one shape at a time.' }
  const ref = refs[0]!
  const count = editor.state.doc.childCount
  const from = op.fromBlock
  const to = op.toBlock ?? from
  if (!isInt(from) || !isInt(to) || from < 0 || to < from || to >= count)
    return {
      error: `fitShapeToText: fromBlock and toBlock must be block indexes, 0 to ${count - 1}.`,
    }
  const padding = op.padding ?? 6
  if (!isNum(padding) || padding < 0 || padding > 200)
    return { error: 'fitShapeToText: "padding" is points, 0 to 200.' }
  if (dryRun) return { plan: `fit ${ref.id} around blocks ${from}–${to}` }

  const { view } = editor
  const zoom = pageZoom()
  // the text's extent: each block's own lines, not the full column width of a paragraph
  let left = Infinity
  let top = Infinity
  let right = -Infinity
  let bottom = -Infinity
  editor.state.doc.forEach((node, pos, index) => {
    if (index < from || index > to) return
    const dom = view.nodeDOM(pos)
    if (!(dom instanceof HTMLElement)) return
    const range = document.createRange()
    range.selectNodeContents(dom)
    const rects = [...range.getClientRects()].filter((r) => r.width > 0 && r.height > 0)
    const own = rects.length ? rects : [dom.getBoundingClientRect()]
    for (const r of own) {
      left = Math.min(left, r.left)
      top = Math.min(top, r.top)
      right = Math.max(right, r.right)
      bottom = Math.max(bottom, r.bottom)
    }
  })
  if (!Number.isFinite(left))
    return { error: 'fitShapeToText: those blocks are not laid out on screen yet.' }
  const pad = padding * PX_PER_PT
  const widthPx = Math.round((right - left) / zoom + 2 * pad)
  const heightPx = Math.round((bottom - top) / zoom + 2 * pad)

  // size first, then move the corner where the text starts
  const node = editor.state.doc.nodeAt(ref.pos)!
  const boxes = [...(node.attrs.textboxes as TextboxDisplay[])]
  boxes[ref.index] = { ...boxes[ref.index]!, widthPx, heightPx, minHeightPx: heightPx }
  editor.view.dispatch(
    editor.state.tr.setNodeMarkup(ref.pos, undefined, { ...node.attrs, textboxes: boxes }),
  )
  select(editor, [ref])
  const dom = view.nodeDOM(ref.pos)
  const el =
    dom instanceof HTMLElement ? dom.querySelectorAll<HTMLElement>('.doc-textbox')[ref.index] : null
  const now = el?.getBoundingClientRect()
  if (!now) return { error: 'fitShapeToText: the shape is not laid out on screen yet.' }
  const dx = (left - now.left) / zoom - pad
  const dy = (top - now.top) / zoom - pad
  if (Math.abs(dx) >= 0.5 || Math.abs(dy) >= 0.5) {
    if (!shiftSelectedObjects(editor, dx, dy))
      return { error: `fitShapeToText: ${ref.id} could not be moved (setShapeWrap it first).` }
  }
  return {
    plan: `fit ${ref.id} around blocks ${from}–${to} (${Math.round(widthPx * 0.75)}×${Math.round(heightPx * 0.75)}pt)`,
  }
}
