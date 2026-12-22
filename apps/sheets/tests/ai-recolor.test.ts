/**
 * Excel's AI recolor: the colours a workbook uses, and one recolor turned
 * into format_range ops over runs of neighbouring cells.
 */
import { describe, expect, it } from 'vitest'
import { expandRecolor, expandRecolors, workbookPaletteLines } from '../src/renderer/ai-recolor'

const snap = {
  styles: {
    g: { bg: { rgb: '#3A7D44' } },
    t: { cl: { rgb: '#3A7D44' } },
    r: { bg: { rgb: '#C00000' } },
  },
  sheets: {
    s1: {
      cellData: {
        0: { 0: { s: 'g' }, 1: { s: 'g' }, 2: { s: 'g' }, 4: { s: 'g' } },
        1: { 0: { s: 't' }, 1: { s: 'r' } },
      },
    },
    s2: { cellData: { 3: { 2: { s: { bg: { rgb: '#2E8B57' } } } } } },
  },
}

describe('Excel recolor', () => {
  it('lists the colours in use with their families', () => {
    const text = workbookPaletteLines(snap)
    expect(text).toContain('#3A7D44 (green): 4 cell fills, 1 font colours')
    expect(text).toContain('#C00000 (red): 1 cell fills')
  })

  it('turns a family into format_range ops over runs of cells', () => {
    const ops = expandRecolor({ op: 'recolor', from: 'green', to: '#7F00FF' }, snap)
    expect(ops).toEqual([
      { op: 'format_range', sheetId: 's1', range: 'A1:C1', format: { fillColor: '#7F00FF' } },
      { op: 'format_range', sheetId: 's1', range: 'E1', format: { fillColor: '#7F00FF' } },
      { op: 'format_range', sheetId: 's1', range: 'A2', format: { fontColor: '#7F00FF' } },
      { op: 'format_range', sheetId: 's2', range: 'C4', format: { fillColor: '#7F00FF' } },
    ])
  })

  it('keeps to a sheet, a range and a place, and says when nothing matches', () => {
    const ops = expandRecolor(
      {
        op: 'recolor',
        from: '#3A7D44',
        to: '#7F00FF',
        in: ['fill'],
        sheetId: 's1',
        range: 'B1:E1',
      },
      snap,
    )
    expect(ops).toEqual([
      { op: 'format_range', sheetId: 's1', range: 'B1:C1', format: { fillColor: '#7F00FF' } },
      { op: 'format_range', sheetId: 's1', range: 'E1', format: { fillColor: '#7F00FF' } },
    ])
    expect(expandRecolor({ op: 'recolor', from: 'blue', to: '#7F00FF' }, snap)).toMatch(
      /Colours in use/,
    )
    expect(
      expandRecolors([{ op: 'set_cell' }, { op: 'recolor', from: 'x', to: '#000000' }], () => snap),
    ).toMatch(/^op 2: recolor: "from"/)
  })
})
