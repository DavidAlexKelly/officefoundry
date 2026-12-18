import { describe, expect, it } from 'vitest'
import type { FWorksheet } from '@univerjs/sheets/facade'
import { looksLikeHeaderRow, numericRunBeside } from '../src/renderer/ribbon-actions'

type Cell = string | number | null

/** a worksheet stand-in over a grid of values, enough for the region helpers */
function sheetOf(grid: Cell[][]): FWorksheet {
  const at = (r: number, c: number): Cell => grid[r]?.[c] ?? null
  return {
    getRange: (row: number, column: number, height = 1, width = 1) => ({
      getValue: () => at(row, column),
      getValues: () =>
        Array.from({ length: height }, (_, r) =>
          Array.from({ length: width }, (_, c) => at(row + r, column + c)),
        ),
    }),
  } as unknown as FWorksheet
}

describe('looksLikeHeaderRow', () => {
  it('spots a text row over numbers', () => {
    expect(
      looksLikeHeaderRow([
        ['Name', 'Val'],
        ['b', 2],
        ['a', 1],
      ]),
    ).toBe(true)
  })

  it('leaves all-text data alone', () => {
    expect(looksLikeHeaderRow([['b'], ['a'], ['c']])).toBe(false)
  })
})

describe('numericRunBeside', () => {
  it('sums the numbers above', () => {
    const sheet = sheetOf([['Total'], [3], [1], [2], [null]])
    expect(numericRunBeside(sheet, 4, 0)).toBe('A2:A4')
  })

  it('falls back to the numbers on the left', () => {
    const sheet = sheetOf([
      [null, null, null],
      [5, 6, null],
    ])
    expect(numericRunBeside(sheet, 1, 2)).toBe('A2:B2')
  })

  it('is null with nothing to sum', () => {
    expect(numericRunBeside(sheetOf([['a'], [null]]), 1, 0)).toBeNull()
  })
})
