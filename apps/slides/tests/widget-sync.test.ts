// @vitest-environment jsdom
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { afterEach, describe, expect, it, vi } from 'vitest'
import type { RenderNode, RenderSlide } from '@genoffice/pptx-render'

const bridge = {
  report: vi.fn(),
  onSaveRequest: vi.fn((handler: () => void) => {
    saveRequest = handler
    return () => {}
  }),
}
let saveRequest: () => void = () => {}
let bridgeOn = true
vi.mock('@genoffice/host/widget', () => ({ widgetBridge: () => (bridgeOn ? bridge : null) }))

const { nodeText, selectedShapesText, useWidgetSync } = await import('../src/renderer/widget-sync')

const line = (text: string, paraStart = true) => ({
  runs: [{ text }],
  top: 0,
  height: 10,
  paraStart,
})
const textNode = (id: string, ...lines: ReturnType<typeof line>[]) =>
  ({ id, type: 'shape', box: {}, text: { lines } }) as unknown as RenderNode
const slide = (...nodes: RenderNode[]) => ({ nodes }) as unknown as RenderSlide

describe('slides widget sync', () => {
  afterEach(() => {
    vi.clearAllMocks()
    bridgeOn = true
    document.body.innerHTML = ''
  })

  it('reads text from text boxes, groups and tables', () => {
    expect(nodeText(textNode('a', line('Hello'), line('world', false)))).toBe('Helloworld')
    const group = {
      id: 'g',
      type: 'group',
      children: [textNode('a', line('One')), textNode('b', line('Two'))],
    } as unknown as RenderNode
    expect(nodeText(group)).toBe('One\nTwo')
    const table = {
      id: 't',
      type: 'table',
      cells: [{ text: { lines: [line('x')] } }, { text: { lines: [line('y')] } }],
    } as unknown as RenderNode
    expect(nodeText(table)).toBe('x\ty')
  })

  it('collects the selected shapes, nested ones included', () => {
    const deck = slide(textNode('a', line('Title')), {
      id: 'g',
      type: 'group',
      children: [textNode('b', line('Inside'))],
    } as unknown as RenderNode)
    expect(selectedShapesText(deck, ['b', 'a'])).toBe('Title\nInside')
    expect(selectedShapesText(deck, [])).toBe('')
  })

  function mount(props: Parameters<typeof useWidgetSync>[0]) {
    const host = document.createElement('div')
    document.body.appendChild(host)
    const root = createRoot(host)
    const Probe = (p: typeof props) => {
      useWidgetSync(p)
      return null
    }
    act(() => root.render(createElement(Probe, props)))
    return root
  }

  it('reports the deck and saves on request', async () => {
    const save = vi.fn(async () => true)
    const deck = [slide(textNode('a', line('Title'))), slide()]
    mount({
      fileName: 'Plan.pptx',
      dirty: true,
      current: 1,
      slides: deck,
      selectedIds: [],
      editingText: false,
      save,
    })
    expect(bridge.report).toHaveBeenCalledWith({
      fileName: 'Plan.pptx',
      dirty: true,
      slideCount: 2,
      currentSlide: 2,
    })
    expect(bridge.report).toHaveBeenCalledWith({ selectedText: '' })
    saveRequest()
    expect(save).toHaveBeenCalledTimes(1)
  })

  it('does nothing outside the widget runtime', () => {
    bridgeOn = false
    mount({
      fileName: 'Plan.pptx',
      dirty: false,
      current: 0,
      slides: [],
      selectedIds: [],
      editingText: false,
      save: async () => true,
    })
    expect(bridge.report).not.toHaveBeenCalled()
    expect(bridge.onSaveRequest).not.toHaveBeenCalled()
  })
})
