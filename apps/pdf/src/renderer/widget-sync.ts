/**
 * The PDF editor's side of the Foundry widget bridge (@genoffice/host/widget):
 * when the editor runs as the PDF widget in Workshop, it reports the open
 * file's name, unsaved changes, the current page, the page count and the
 * selected text, and saves when Workshop changes the widget's save trigger.
 *
 * Outside the widget runtime, and when the editor is framed inside Word (its
 * frame has no widget bridge), all of this does nothing.
 */
import { useEffect, useRef } from 'react'
import { widgetBridge, type WidgetBridge } from '@genoffice/host/widget'
import { PDF_SAVE_MESSAGE, embeddingHostKind } from '../shared/embed'

/** longest selection reported to Workshop */
export const SELECTED_TEXT_LIMIT = 10_000

export interface PdfWidgetState {
  /** the open file's path ('' with no document) */
  filePath: string
  dirty: boolean
  /** 1-based */
  currentPage: number
  pageCount: number
}

/** the file name of a path in the in-page file system */
export function fileNameOf(path: string): string {
  return path.split(/[\\/]/).pop() ?? ''
}

/** the page's selected text, trimmed to SELECTED_TEXT_LIMIT */
export function selectedTextNow(selection: Selection | null): string {
  const text = selection?.toString() ?? ''
  return text.length > SELECTED_TEXT_LIMIT ? text.slice(0, SELECTED_TEXT_LIMIT) : text
}

/**
 * Report `state` to Workshop while it changes, and run `save` (the ⌘S path)
 * on each save request. `bridge` is for tests; the editor uses the page's.
 */
export function useWidgetSync(
  state: PdfWidgetState,
  save: () => unknown,
  bridge: WidgetBridge | null = widgetBridge(),
): void {
  const { filePath, dirty, currentPage, pageCount } = state

  useEffect(() => {
    if (!bridge || !filePath) return
    bridge.report({ fileName: fileNameOf(filePath), dirty, currentPage, pageCount })
  }, [bridge, filePath, dirty, currentPage, pageCount])

  // the text layer's selection is the page's selection
  useEffect(() => {
    if (!bridge) return
    const onChange = () => bridge.report({ selectedText: selectedTextNow(document.getSelection()) })
    document.addEventListener('selectionchange', onChange)
    return () => document.removeEventListener('selectionchange', onChange)
  }, [bridge])

  // the latest save closure: the editor's save reads this render's state
  const saveRef = useRef(save)
  saveRef.current = save
  useEffect(() => {
    if (!bridge) return
    return bridge.onSaveRequest(() => void saveRef.current())
  }, [bridge])
}

/**
 * Framed in Word, save when Word asks (Workshop's save trigger reaches Word,
 * whose PDF view forwards it here). Only Word's own window is heard.
 */
export function useEmbedderSaveRequest(save: () => unknown): void {
  const saveRef = useRef(save)
  saveRef.current = save
  useEffect(() => {
    if (!embeddingHostKind()) return
    const onMessage = (event: MessageEvent) => {
      if (event.source !== window.parent || event.origin !== window.location.origin) return
      if ((event.data as { type?: unknown } | null)?.type !== PDF_SAVE_MESSAGE) return
      void saveRef.current()
    }
    window.addEventListener('message', onMessage)
    return () => window.removeEventListener('message', onMessage)
  }, [])
}
