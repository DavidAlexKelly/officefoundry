import { describe, expect, it } from 'vitest'
import { workbookOperationSchema } from '@genoffice/xlsx-gateway/domain/workbook-dsl'
import { excelOpSignatures } from '../src/renderer/ai-guide'

describe('the Excel op reference for the AI bridge', () => {
  it('has one line per DSL op, with its fields', () => {
    const lines = excelOpSignatures().split('\n')
    expect(lines).toHaveLength(workbookOperationSchema.options.length)
    expect(lines[0]).toBe(
      'set_cell {sheetId:string, address:string, value:string|number|boolean|null, expectedValue?:string|number|boolean|null}',
    )
    expect(lines.find((line) => line.startsWith('sort_range '))).toBe(
      'sort_range {sheetId:string, range:string, byColumn:string, order:"asc"|"desc", hasHeader?:boolean}',
    )
  })
})
