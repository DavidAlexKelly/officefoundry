/**
 * PowerPoint as a Foundry custom widget: reports the deck's state to Workshop
 * (file name, unsaved changes, selected text, current slide, slide count) and
 * runs a save when Workshop changes the widget's save trigger. Outside
 * Foundry's widget runtime `widgetBridge()` is null and nothing happens.
 */
import { useEffect, useRef } from 'react'
import type { RenderNode, RenderSlide, TextLine } from '@genoffice/pptx-render'
import { widgetBridge } from '@genoffice/host/widget'

/** Workshop variables hold the text; a slide's worth is plenty */
export const SELECTED_TEXT_LIMIT = 10_000

function linesText(lines: readonly TextLine[] | undefined): string {
  if (!lines) return ''
  let out = ''
  lines.forEach((line, i) => {
    if (i > 0) out += line.paraStart ? '\n' : (line.trailingText ?? (line.trailingSpace ? ' ' : ''))
    for (const run of line.runs) out += run.text
  })
  return out
}

/** the text a node shows: its text box, a group's children, a table's cells */
export function nodeText(node: RenderNode): string {
  const parts: string[] = []
  const anyNode = node as RenderNode & {
    text?: { lines?: TextLine[] }
    children?: RenderNode[]
    cells?: Array<{ text?: { lines?: TextLine[] } }>
  }
  const own = linesText(anyNode.text?.lines)
  if (own) parts.push(own)
  for (const child of anyNode.children ?? []) {
    const text = nodeText(child)
    if (text) parts.push(text)
  }
  if (anyNode.cells) {
    const cells = anyNode.cells.map((cell) => linesText(cell.text?.lines)).filter(Boolean)
    if (cells.length) parts.push(cells.join('\t'))
  }
  return parts.join('\n')
}

/** the text of the selected shapes on a slide, in slide order */
export function selectedShapesText(
  slide: RenderSlide | undefined,
  selectedIds: readonly string[],
): string {
  if (!slide || selectedIds.length === 0) return ''
  const wanted = new Set(selectedIds)
  const parts: string[] = []
  const visit = (nodes: readonly RenderNode[]) => {
    for (const node of nodes) {
      if (wanted.has(node.id)) {
        const text = nodeText(node)
        if (text) parts.push(text)
      } else if ('children' in node && Array.isArray(node.children)) visit(node.children)
    }
  }
  visit(slide.nodes)
  return parts.join('\n').slice(0, SELECTED_TEXT_LIMIT)
}

export interface WidgetSyncState {
  fileName: string
  dirty: boolean
  /** 0-based index of the slide on screen */
  current: number
  slides: readonly RenderSlide[]
  selectedIds: readonly string[]
  /** a text box (or table cell) is being edited: the selection is the caret's */
  editingText: boolean
  /** the File ▸ Save flow */
  save: () => Promise<boolean>
}

export function useWidgetSync(state: WidgetSyncState): void {
  const bridge = widgetBridge()
  const saveRef = useRef(state.save)
  saveRef.current = state.save

  useEffect(() => {
    if (!bridge) return
    return bridge.onSaveRequest(() => void saveRef.current())
  }, [bridge])

  const { fileName, dirty, current, slides, selectedIds, editingText } = state
  const slideCount = slides.length
  useEffect(() => {
    bridge?.report({
      fileName,
      dirty,
      slideCount,
      currentSlide: slideCount ? current + 1 : 0,
    })
  }, [bridge, fileName, dirty, current, slideCount])

  const slide = slides[current]
  useEffect(() => {
    if (!bridge || editingText) return
    bridge.report({ selectedText: selectedShapesText(slide, selectedIds) })
  }, [bridge, editingText, slide, selectedIds])

  // while a text box is edited, the caret's selection is the selected text
  useEffect(() => {
    if (!bridge || !editingText) return
    const onSelection = () =>
      bridge.report({
        selectedText: (document.getSelection()?.toString() ?? '').slice(0, SELECTED_TEXT_LIMIT),
      })
    onSelection()
    document.addEventListener('selectionchange', onSelection)
    return () => document.removeEventListener('selectionchange', onSelection)
  }, [bridge, editingText])
}
