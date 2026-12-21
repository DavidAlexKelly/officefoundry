import { listSlideLayouts, type OpenedPptx } from '@genoffice/pptx-engine'
import { imageSizeFromBytes } from '@genoffice/pptx-render'
import type { TxnRequest } from '@genoffice/pptx-ops'
import { outlineLayoutPath, outlinePlaceholders, type OutlineSlide } from '../shared/outline-import'

/**
 * One title-and-content slide per outline item, from `first` on. Where the
 * slide has no title or body placeholder to fill (a new blank deck has only a
 * Blank layout) the text goes into a title box over a bulleted body box. The ops of a transaction are all checked against
 * the deck as it stood before it, so each new slide is made and filled in its
 * own steps. 'failed' = a step was refused and the caller puts the deck back.
 */
export function insertOutlineSlides(
  opened: OpenedPptx,
  first: number,
  outline: readonly OutlineSlide[],
  run: (ops: TxnRequest['ops']) => boolean,
): 'ok' | 'failed' {
  const layout = outlineLayoutPath(listSlideLayouts(opened.archive))
  const done = outline.every((item, j) => {
    const index = first + j
    const after = { slide: index - 1 }
    if (!layout) {
      const boxes = textBoxes(opened, index, item)
      if (!run([{ op: 'addBlankSlide', target: after }])) return false
      if (boxes.length > 0 && !run(boxes)) return false
      const pictures = pictureOps(opened, index, item)
      if (pictures.length > 0) run(pictures)
      return true
    }
    if (!run([{ op: 'addSlideWithLayout', target: after, layout }])) return false
    const pictures = pictureOps(opened, index, item)
    // a picture the deck cannot take is left out, not the slide
    if (pictures.length > 0) run(pictures)
    // a layout that leaves its placeholders' place to the master gives the new slide none
    const { title, body } = outlinePlaceholders(opened.deck.slides[index]?.elements ?? [])
    const boxes = textBoxes(opened, index, item, { title: !title, body: !body })
    if (boxes.length > 0 && !run(boxes)) return false
    if (title && item.title) {
      const paragraphs = [{ runs: [{ text: item.title }] }]
      if (!run([{ op: 'setText', target: { slide: index, el: title }, paragraphs }])) return false
    }
    if (!body || item.bullets.length === 0) return true
    const paragraphs = item.feature
      ? // the picture's caption: one plain line under the title
        item.bullets.map((b) => ({
          runs: [{ text: b.text, fontSize: CAPTION_PT }],
          level: 0,
          bullet: 'none' as const,
        }))
      : item.bullets.map((b) => ({ runs: [{ text: b.text }], level: b.level }))
    if (!run([{ op: 'setText', target: { slide: index, el: body }, paragraphs }])) return false
    // pictures take the right part of the slide: the text keeps to the left
    if (pictures.length > 0) {
      const { cx, cy } = opened.deck.size
      run([{ op: 'setTransform', target: { slide: index, el: body }, box: bodyBox(cx, cy, item) }])
    }
    return true
  })
  return done ? 'ok' : 'failed'
}

const TITLE_PT = 40
const BODY_PT = 24

function textBoxes(
  opened: OpenedPptx,
  index: number,
  item: OutlineSlide,
  want = { title: true, body: true },
): TxnRequest['ops'] {
  const { cx, cy } = opened.deck.size
  const x = Math.round(cx * 0.06)
  const width = cx - 2 * x
  const target = { slide: index }
  const ops: TxnRequest['ops'] = []
  if (want.title && item.title)
    ops.push({
      op: 'addElement',
      target,
      kind: 'textbox',
      offset: { x, y: Math.round(cy * 0.06), cx: width, cy: Math.round(cy * 0.16) },
      paragraphs: [{ runs: [{ text: item.title, fontSize: TITLE_PT }] }],
    })
  if (want.body && item.bullets.length > 0)
    ops.push({
      op: 'addElement',
      target,
      kind: 'textbox',
      offset: bodyBox(cx, cy, item),
      paragraphs: item.bullets.map((b) =>
        item.feature
          ? { runs: [{ text: b.text, fontSize: CAPTION_PT }], level: 0 }
          : {
              runs: [{ text: b.text, fontSize: Math.max(BODY_PT - 2 * b.level, 14) }],
              level: b.level,
              bullet: { type: 'char', char: '\u2022' },
            },
      ),
    })
  return ops
}

function base64Bytes(dataUrl: string): Uint8Array | null {
  const comma = dataUrl.indexOf(',')
  if (comma < 0) return null
  try {
    const raw = atob(dataUrl.slice(comma + 1))
    const bytes = new Uint8Array(raw.length)
    for (let i = 0; i < raw.length; i++) bytes[i] = raw.charCodeAt(i)
    return bytes
  } catch {
    return null
  }
}

/**
 * The pictures a web page carried, in the slide's free area: beside the body
 * text when there is some (the right part of the slide), else under the
 * title. Side by side, each fitted into its share keeping its shape.
 */
function pictureOps(opened: OpenedPptx, index: number, item: OutlineSlide): TxnRequest['ops'] {
  const pictures = item.pictures ?? []
  if (pictures.length === 0) return []
  const { cx, cy } = opened.deck.size
  const area = item.feature
    ? // the slide is the picture: below its caption, as large as fits
      {
        x: Math.round(cx * 0.08),
        y: Math.round(cy * (item.bullets.length > 0 ? 0.36 : 0.26)),
        cx: Math.round(cx * 0.84),
        cy: Math.round(cy * (item.bullets.length > 0 ? 0.58 : 0.68)),
      }
    : {
        x: Math.round(cx * (item.bullets.length > 0 ? 0.58 : 0.1)),
        y: Math.round(cy * 0.28),
        cx: Math.round(cx * (item.bullets.length > 0 ? 0.36 : 0.8)),
        cy: Math.round(cy * 0.62),
      }
  const gap = Math.round(cx * 0.02)
  const share = (area.cx - gap * (pictures.length - 1)) / pictures.length
  const ops: TxnRequest['ops'] = []
  pictures.forEach((src, i) => {
    const bytes = base64Bytes(src)
    if (!bytes) return
    const size = imageSizeFromBytes(bytes) ?? { w: 4, h: 3 }
    const scale = Math.min(share / size.w, area.cy / size.h)
    const w = Math.max(1, Math.round(size.w * scale))
    const h = Math.max(1, Math.round(size.h * scale))
    ops.push({
      op: 'addPicture',
      target: { slide: index },
      bytes: src,
      offset: {
        x: Math.round(area.x + i * (share + gap) + (share - w) / 2),
        y: Math.round(area.y + (area.cy - h) / 2),
        cx: w,
        cy: h,
      },
    })
  })
  return ops
}

/** the body text's box: the full width, or the left part when pictures sit beside it */
/**
 * The body text's box: the full width; beside the pictures when there are
 * some; a caption line under the title when the slide features one picture.
 */
/** the caption under a featured picture's title */
const CAPTION_PT = 18

function bodyBox(cx: number, cy: number, item: OutlineSlide) {
  const x = Math.round(cx * 0.06)
  if (item.feature) return { x, y: Math.round(cy * 0.24), cx: cx - 2 * x, cy: Math.round(cy * 0.1) }
  const besidePictures = (item.pictures?.length ?? 0) > 0
  return {
    x,
    y: Math.round(cy * 0.26),
    cx: besidePictures ? Math.round(cx * 0.5) : cx - 2 * x,
    cy: Math.round(cy * 0.66),
  }
}
