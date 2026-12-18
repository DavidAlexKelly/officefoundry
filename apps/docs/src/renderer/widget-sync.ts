/**
 * Word as a Foundry custom widget: reports the editor's state to Workshop and
 * saves when Workshop asks (see @genoffice/host/widget). Outside the widget
 * runtime there is no bridge and this does nothing.
 */
import { useEffect, useRef } from 'react'
import type { Editor } from '@tiptap/core'
import { widgetBridge, type WidgetBridge } from '@genoffice/host/widget'
import { requestPdfSave } from './browser/pdf-view'

/** longest selection sent to Workshop, in characters */
export const MAX_SELECTED_TEXT = 10_000

/** how often the unsaved-changes flag is read (it lives in refs, not state) */
const DIRTY_POLL_MS = 1000

export function selectedTextOf(editor: Editor): string {
  const { from, to, empty } = editor.state.selection
  if (empty) return ''
  // a long selection only needs its head: stop reading past the cap
  const end = Math.min(to, from + MAX_SELECTED_TEXT * 4)
  return editor.state.doc.textBetween(from, end, '\n', ' ').slice(0, MAX_SELECTED_TEXT)
}

export interface WidgetSyncInput {
  editor: Editor | null
  fileName: string | null
  pageCount: number
  wordCount: number
  /** the close guard's check: does the document have unsaved changes? */
  isDirty: () => boolean
  /** the Save command's path (Ctrl+S) */
  save: () => void
}

export function useWidgetSync(
  input: WidgetSyncInput,
  bridge: WidgetBridge | null = widgetBridge(),
): void {
  const { editor, fileName, pageCount, wordCount } = input
  const latest = useRef(input)
  latest.current = input

  useEffect(() => {
    if (!bridge || fileName === null) return
    bridge.report({ fileName })
  }, [bridge, fileName])

  useEffect(() => {
    bridge?.report({ pageCount, wordCount })
  }, [bridge, pageCount, wordCount])

  useEffect(() => {
    if (!bridge || !editor) return
    const onSelection = () => bridge.report({ selectedText: selectedTextOf(editor) })
    onSelection()
    editor.on('selectionUpdate', onSelection)
    return () => {
      editor.off('selectionUpdate', onSelection)
    }
  }, [bridge, editor])

  useEffect(() => {
    if (!bridge) return
    const poll = () => bridge.report({ dirty: latest.current.isDirty() })
    poll()
    const timer = window.setInterval(poll, DIRTY_POLL_MS)
    return () => window.clearInterval(timer)
  }, [bridge])

  useEffect(() => {
    if (!bridge) return
    // a PDF open over Word is what the user is working on: it saves, not the page behind it
    return bridge.onSaveRequest(() => {
      if (!requestPdfSave()) latest.current.save()
    })
  }, [bridge])
}
