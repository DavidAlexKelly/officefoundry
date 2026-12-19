import { Editor, Node } from '@tiptap/core'
import { TextSelection } from '@tiptap/pm/state'
import { createElement } from 'react'
import { flushSync } from 'react-dom'
import { createRoot } from 'react-dom/client'
import { afterEach, describe, expect, it, vi } from 'vitest'
import type { WidgetBridge, WidgetReport } from '@genoffice/host/widget'
import {
  MAX_SELECTED_TEXT,
  selectedTextOf,
  useWidgetSync,
  type WidgetSyncInput,
} from '../src/renderer/widget-sync'

// the PDF view's frame plumbing is not under test: only whether a PDF is open
const pdfView = vi.hoisted(() => ({ requestPdfSave: vi.fn(() => false) }))
vi.mock('../src/renderer/browser/pdf-view', () => pdfView)

function mockBridge() {
  const reports: WidgetReport[] = []
  let saveHandler: (() => void) | null = null
  const bridge = {
    widget: 'word',
    values: {},
    whenParameters: () => Promise.resolve(),
    onParameters: () => () => {},
    emit: vi.fn(),
    report: (state: WidgetReport) => reports.push(state),
    onSaveRequest: (handler: () => void) => {
      saveHandler = handler
      return () => (saveHandler = null)
    },
    reload: vi.fn(),
    reportedValue: () => undefined,
  } as unknown as WidgetBridge
  return { bridge, reports, requestSave: () => saveHandler?.() }
}

// the smallest schema a text selection needs
const Doc = Node.create({ name: 'doc', topNode: true, content: 'paragraph+' })
const Paragraph = Node.create({
  name: 'paragraph',
  group: 'block',
  content: 'text*',
  parseHTML: () => [{ tag: 'p' }],
  renderHTML: () => ['p', 0],
})
const Text = Node.create({ name: 'text', group: 'inline' })

function textEditor(text: string): Editor {
  return new Editor({
    element: document.createElement('div'),
    extensions: [Doc, Paragraph, Text],
    content: `<p>${text}</p>`,
  })
}

const merged = (reports: WidgetReport[]) => Object.assign({}, ...reports) as WidgetReport

let unmount: (() => void) | null = null
afterEach(() => {
  unmount?.()
  unmount = null
})

function mount(input: WidgetSyncInput, bridge: WidgetBridge | null) {
  const host = document.createElement('div')
  const root = createRoot(host)
  const Probe = () => {
    useWidgetSync(input, bridge)
    return null
  }
  flushSync(() => root.render(createElement(Probe)))
  unmount = () => root.unmount()
}

describe('Word widget sync', () => {
  it('reports the file, counts, selection and unsaved state', () => {
    const editor = textEditor('Hello widget world')
    const { bridge, reports } = mockBridge()
    mount(
      {
        editor,
        fileName: 'Plan.docx',
        pageCount: 3,
        wordCount: 120,
        isDirty: () => true,
        save: () => {},
      },
      bridge,
    )
    editor.view.dispatch(
      editor.state.tr.setSelection(TextSelection.create(editor.state.doc, 7, 13)),
    )
    expect(merged(reports)).toMatchObject({
      fileName: 'Plan.docx',
      pageCount: 3,
      wordCount: 120,
      dirty: true,
      selectedText: 'widget',
    })
    editor.destroy()
  })

  it('runs the save path when Workshop asks', () => {
    const save = vi.fn()
    const { bridge, requestSave } = mockBridge()
    mount(
      { editor: null, fileName: null, pageCount: 1, wordCount: 0, isDirty: () => false, save },
      bridge,
    )
    requestSave()
    expect(save).toHaveBeenCalledTimes(1)
  })

  it('saves the PDF open over Word instead of the page behind it', () => {
    pdfView.requestPdfSave.mockReturnValueOnce(true)
    const save = vi.fn()
    const { bridge, requestSave } = mockBridge()
    mount(
      { editor: null, fileName: null, pageCount: 1, wordCount: 0, isDirty: () => false, save },
      bridge,
    )
    requestSave()
    expect(pdfView.requestPdfSave).toHaveBeenCalled()
    expect(save).not.toHaveBeenCalled()
  })

  it('does nothing outside the widget runtime', () => {
    const save = vi.fn()
    expect(() =>
      mount(
        { editor: null, fileName: 'a.docx', pageCount: 1, wordCount: 0, isDirty: () => true, save },
        null,
      ),
    ).not.toThrow()
    expect(save).not.toHaveBeenCalled()
  })

  it('caps a long selection', () => {
    const editor = textEditor('x'.repeat(MAX_SELECTED_TEXT + 500))
    editor.commands.selectAll()
    expect(selectedTextOf(editor)).toHaveLength(MAX_SELECTED_TEXT)
    editor.destroy()
  })
})
