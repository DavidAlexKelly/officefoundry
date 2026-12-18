// @vitest-environment jsdom
/**
 * The PDF widget's Workshop sync: state goes out through the bridge's report,
 * a save request runs the editor's save, and without a bridge nothing happens.
 */
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest'
import type { WidgetBridge, WidgetReport } from '@genoffice/host/widget'
import {
  fileNameOf,
  selectedTextNow,
  SELECTED_TEXT_LIMIT,
  useWidgetSync,
  type PdfWidgetState,
} from '../src/renderer/widget-sync'

beforeAll(() => {
  ;(globalThis as Record<string, unknown>).IS_REACT_ACT_ENVIRONMENT = true
})

let root: Root | null = null
afterEach(async () => {
  if (root) await act(async () => root?.unmount())
  root = null
})

function fakeBridge() {
  const reports: WidgetReport[] = []
  let saveHandler: (() => void) | null = null
  const bridge = {
    widget: 'pdf',
    values: {},
    whenParameters: () => Promise.resolve(),
    onParameters: () => () => {},
    emit: () => {},
    report: (state: WidgetReport) => reports.push(state),
    onSaveRequest: (handler: () => void) => {
      saveHandler = handler
      return () => (saveHandler = null)
    },
    reload: () => {},
  } as WidgetBridge
  return { bridge, reports, requestSave: () => saveHandler?.(), hasHandler: () => !!saveHandler }
}

async function mount(state: PdfWidgetState, save: () => unknown, bridge: WidgetBridge | null) {
  function Probe(props: { state: PdfWidgetState }) {
    useWidgetSync(props.state, save, bridge)
    return null
  }
  const container = document.createElement('div')
  root ??= createRoot(container)
  await act(async () => root!.render(createElement(Probe, { state })))
}

const STATE: PdfWidgetState = {
  filePath: '/docs/Report.pdf',
  dirty: false,
  currentPage: 1,
  pageCount: 4,
}

describe('useWidgetSync', () => {
  it('reports the file name, unsaved changes and pages, and again when they change', async () => {
    const { bridge, reports } = fakeBridge()
    await mount(STATE, () => {}, bridge)
    expect(reports.at(-1)).toEqual({
      fileName: 'Report.pdf',
      dirty: false,
      currentPage: 1,
      pageCount: 4,
    })
    await mount({ ...STATE, dirty: true, currentPage: 3 }, () => {}, bridge)
    expect(reports.at(-1)).toEqual({
      fileName: 'Report.pdf',
      dirty: true,
      currentPage: 3,
      pageCount: 4,
    })
  })

  it('reports nothing before a document is open', async () => {
    const { bridge, reports } = fakeBridge()
    await mount({ ...STATE, filePath: '' }, () => {}, bridge)
    expect(reports).toEqual([])
  })

  it('runs the latest save on a save request', async () => {
    const { bridge, requestSave } = fakeBridge()
    const first = vi.fn()
    const second = vi.fn()
    await mount(STATE, first, bridge)
    await mount({ ...STATE, dirty: true }, second, bridge)
    requestSave()
    expect(first).not.toHaveBeenCalled()
    expect(second).toHaveBeenCalledTimes(1)
  })

  it('reports the selected text on selection changes', async () => {
    const { bridge, reports } = fakeBridge()
    await mount(STATE, () => {}, bridge)
    const text = document.createElement('p')
    text.textContent = 'Quarterly results'
    document.body.appendChild(text)
    const range = document.createRange()
    range.selectNodeContents(text)
    document.getSelection()!.removeAllRanges()
    document.getSelection()!.addRange(range)
    document.dispatchEvent(new Event('selectionchange'))
    expect(reports.at(-1)).toEqual({ selectedText: 'Quarterly results' })
    text.remove()
  })

  it('stops listening for save requests when unmounted', async () => {
    const { bridge, hasHandler } = fakeBridge()
    await mount(STATE, () => {}, bridge)
    expect(hasHandler()).toBe(true)
    await act(async () => root?.unmount())
    root = null
    expect(hasHandler()).toBe(false)
  })

  it('does nothing without a bridge', async () => {
    const save = vi.fn()
    await mount(STATE, save, null)
    expect(save).not.toHaveBeenCalled()
  })
})

describe('helpers', () => {
  it('takes the file name from a path', () => {
    expect(fileNameOf('/a/b/c.pdf')).toBe('c.pdf')
    expect(fileNameOf('C:\\x\\y.pdf')).toBe('y.pdf')
    expect(fileNameOf('')).toBe('')
  })

  it('caps the selected text', () => {
    const long = 'x'.repeat(SELECTED_TEXT_LIMIT + 50)
    expect(selectedTextNow({ toString: () => long } as Selection)).toHaveLength(SELECTED_TEXT_LIMIT)
    expect(selectedTextNow(null)).toBe('')
  })
})
