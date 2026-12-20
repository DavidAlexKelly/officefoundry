import type { RelSize, TextboxDisplay } from '@genoffice/docx-engine'
import { NodeSelection, Plugin, PluginKey } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import { isSharedDrawing } from './object-multi-select'
import { selectBoxAt, selectedBoxIndex } from './selected-box'
import { boxWithSize, type ShapeSide } from './shape-size'

/**
 * Corner resize grip for a drawing that shares its paragraph with others.
 *
 * A paragraph anchoring several drawings (a converted PDF page anchors all its
 * panels and bars in one) renders them without the single-shape chrome layer,
 * so the selected one had no size handle. This grip stands over the selected
 * drawing's bottom-right corner, outside the document DOM, and a drag sets that
 * drawing's own size; the paragraph's other drawings stay as they are.
 */
export const SHARED_BOX_GRIP_CLASS = 'doc-shared-box-grip'

const MIN_W_PX = 8
const MIN_H_PX = 4

const key = new PluginKey('sharedBoxResize')

interface Target {
  pos: number
  index: number
  box: TextboxDisplay
  el: HTMLElement
}

/** a drawing of a shared paragraph that a corner drag can size: not a line, not turned, not grouped */
export function resizableSharedBox(box: TextboxDisplay | undefined): box is TextboxDisplay {
  return (
    !!box &&
    !box.grouped &&
    !box.rotDeg &&
    !box.lineVert &&
    !box.lineDiag &&
    !(box.prst ?? '').startsWith('line') &&
    (box.widthPx ?? 0) > 0
  )
}

function zoomOf(): number {
  const el = document.querySelector('.doc-zoom')
  return el ? parseFloat(getComputedStyle(el).zoom || '1') || 1 : 1
}

/** the selected drawing of a shared paragraph, with the element that shows it */
function targetOf(view: EditorView): Target | null {
  const sel = view.state.selection
  if (!view.editable || !(sel instanceof NodeSelection)) return null
  const index = selectedBoxIndex(view.state)
  if (!isSharedDrawing(sel.node, index)) return null
  const box = (sel.node.attrs.textboxes as TextboxDisplay[])[index]
  if (!resizableSharedBox(box)) return null
  const wrapper = view.nodeDOM(sel.from)
  if (!(wrapper instanceof HTMLElement)) return null
  const el = wrapper.querySelectorAll<HTMLElement>('.doc-textbox')[index]
  return el ? { pos: sel.from, index, box, el } : null
}

export function sharedBoxResizePlugin(): Plugin {
  return new Plugin({
    key,
    view(view) {
      const grip = document.createElement('div')
      grip.className = SHARED_BOX_GRIP_CLASS
      grip.hidden = true
      document.body.appendChild(grip)
      let target: Target | null = null
      let frame = 0

      const place = () => {
        frame = 0
        if (!target || !target.el.isConnected) {
          grip.hidden = true
          return
        }
        const r = target.el.getBoundingClientRect()
        grip.hidden = r.width === 0 && r.height === 0
        grip.style.left = `${r.right}px`
        grip.style.top = `${r.bottom}px`
      }
      const schedule = () => {
        if (!frame) frame = requestAnimationFrame(place)
      }
      const refresh = () => {
        target = targetOf(view)
        if (!target) grip.hidden = true
        else schedule()
      }

      const onDown = (event: MouseEvent) => {
        if (event.button !== 0 || !target) return
        event.preventDefault()
        event.stopPropagation()
        const { pos, index, box, el } = target
        const zoom = zoomOf()
        const startW = box.widthPx ?? el.getBoundingClientRect().width / zoom
        const startH = box.heightPx ?? el.getBoundingClientRect().height / zoom
        const startX = event.clientX
        const startY = event.clientY
        const was = { width: el.style.width, height: el.style.height }
        const sizeAt = (e: MouseEvent) => ({
          w: Math.max(MIN_W_PX, startW + (e.clientX - startX) / zoom),
          h: Math.max(MIN_H_PX, startH + (e.clientY - startY) / zoom),
        })
        const onMove = (e: MouseEvent) => {
          const { w, h } = sizeAt(e)
          el.style.width = `${w}px`
          el.style.height = `${h}px`
          place()
        }
        const onUp = (e: MouseEvent) => {
          window.removeEventListener('mousemove', onMove)
          window.removeEventListener('mouseup', onUp)
          el.style.width = was.width
          el.style.height = was.height
          const { w, h } = sizeAt(e)
          const node = view.state.doc.nodeAt(pos)
          const boxes = node?.attrs.textboxes as TextboxDisplay[] | null | undefined
          if (!node || !boxes?.[index]) return
          if (Math.abs(w - startW) < 0.5 && Math.abs(h - startH) < 0.5) return
          const current = boxes[index]
          // a dragged side is absolute from here on; one left alone keeps its share of the page
          const side = (px: number, start: number, rel: RelSize | undefined): ShapeSide => ({
            px,
            rel: Math.abs(px - start) < 0.5 ? (rel ?? null) : null,
          })
          const next = boxWithSize(current, {
            w: side(w, startW, current.sizeRel?.w),
            h: side(h, startH, current.sizeRel?.h),
          })
          const tr = view.state.tr.setNodeMarkup(pos, undefined, {
            ...node.attrs,
            textboxes: boxes.map((b, i) => (i === index ? next : b)),
          })
          view.dispatch(selectBoxAt(tr, pos, index))
          view.focus()
        }
        window.addEventListener('mousemove', onMove)
        window.addEventListener('mouseup', onUp)
      }

      grip.addEventListener('mousedown', onDown)
      // the grip stands in client space: it follows the page as it scrolls or lays out again
      window.addEventListener('scroll', schedule, true)
      window.addEventListener('resize', schedule)
      refresh()
      return {
        update: refresh,
        destroy() {
          if (frame) cancelAnimationFrame(frame)
          window.removeEventListener('scroll', schedule, true)
          window.removeEventListener('resize', schedule)
          grip.removeEventListener('mousedown', onDown)
          grip.remove()
        },
      }
    },
  })
}
