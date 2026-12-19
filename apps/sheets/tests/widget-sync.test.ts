import { describe, expect, it, vi } from 'vitest'
import type { WidgetBridge } from '@genoffice/host/widget'
import {
  a1Range,
  cappedBlock,
  installSaveRequest,
  readSelection,
  reportWorkbookState,
  selectionValues,
  type SelectionSource,
} from '../src/renderer/widget-sync'

function fakeBridge(): WidgetBridge & { reports: unknown[]; fireSave: () => void } {
  const reports: unknown[] = []
  let saveHandler: (() => void) | null = null
  return {
    widget: 'excel',
    values: {},
    whenParameters: () => Promise.resolve(),
    onParameters: () => () => undefined,
    emit: () => undefined,
    report: (state) => void reports.push(state),
    onSaveRequest(handler) {
      saveHandler = handler
      return () => (saveHandler = null)
    },
    reload: () => undefined,
    reportedValue: () => undefined,
    reports,
    fireSave: () => saveHandler?.(),
  }
}

describe('Excel widget sync', () => {
  it('names ranges in A1 form', () => {
    expect(a1Range({ startRow: 1, endRow: 8, startColumn: 1, endColumn: 3 })).toBe('B2:D9')
    expect(a1Range({ startRow: 0, endRow: 0, startColumn: 26, endColumn: 26 })).toBe('AA1')
  })

  it('reads at most the cap, whole rows first', () => {
    expect(cappedBlock({ startRow: 0, endRow: 1_048_575, startColumn: 0, endColumn: 3 })).toEqual({
      rows: 250,
      columns: 4,
    })
    expect(cappedBlock({ startRow: 0, endRow: 2, startColumn: 0, endColumn: 1 })).toEqual({
      rows: 3,
      columns: 2,
    })
  })

  it('flattens values row-major and joins text with tabs and newlines', () => {
    expect(
      selectionValues([
        ['a', '1'],
        ['b', '2'],
      ]),
    ).toEqual({
      values: ['a', '1', 'b', '2'],
      text: 'a\t1\nb\t2',
    })
  })

  it('reads the active sheet and selection from Univer', () => {
    const getRange = vi.fn(() => ({ getDisplayValues: () => [['3'], ['1'], ['2']] }))
    const api: SelectionSource = {
      getActiveWorkbook: () => ({
        getActiveSheet: () => ({ getSheetName: () => 'Data', getRange }),
        getActiveRange: () => ({
          getRange: () => ({ startRow: 1, endRow: 3, startColumn: 1, endColumn: 1 }),
        }),
      }),
    }
    expect(readSelection(api)).toEqual({
      activeSheet: 'Data',
      selectedRange: 'B2:B4',
      selectedValues: ['3', '1', '2'],
      selectedText: '3\n1\n2',
    })
    expect(getRange).toHaveBeenCalledWith(1, 1, 3, 1)
  })

  it('reports name and unsaved state, and runs saves Workshop asks for', () => {
    const bridge = fakeBridge()
    reportWorkbookState({ fileName: 'Budget.xlsx', dirty: true }, bridge)
    expect(bridge.reports).toEqual([{ fileName: 'Budget.xlsx', dirty: true }])
    const save = vi.fn()
    const dispose = installSaveRequest(save, bridge)
    bridge.fireSave()
    expect(save).toHaveBeenCalledOnce()
    dispose()
    bridge.fireSave()
    expect(save).toHaveBeenCalledOnce()
  })

  it('does nothing outside the widget runtime', () => {
    expect(() => reportWorkbookState({ fileName: 'x.xlsx', dirty: false }, null)).not.toThrow()
    const save = vi.fn()
    installSaveRequest(save, null)()
    expect(save).not.toHaveBeenCalled()
  })
})
