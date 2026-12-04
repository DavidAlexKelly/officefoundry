import JSZip from 'jszip'
import { mergeDataFromRows } from '@genoffice/docx-engine'
import { decodeCsvBuffer, parseCsv } from '@genoffice/xlsx-gateway/gateway/csv-import'
import type { MergeDataSource } from '../../shared/ipc'

/**
 * A mail merge's data source, read in the page: a .csv through the CSV reader
 * Sheets opens a .csv with, or the first worksheet of an .xlsx. The first row
 * names the fields; the rows below it are the records.
 */
export async function readMergeDataSource(name: string, bytes: Uint8Array): Promise<MergeDataSource> {
  const extension = name.toLowerCase().match(/\.([a-z0-9]+)$/)?.[1] ?? ''
  const rows =
    extension === 'csv'
      ? parseCsv(decodeCsvBuffer(bytes))
      : extension === 'xlsx'
        ? await readFirstSheetRows(bytes)
        : null
  if (!rows) throw new Error(`unsupported data source: ${name}`)
  const data = mergeDataFromRows(namedHeaders(rows))
  return { path: name, name, fields: [...data.fields], records: [...data.records] }
}

/** an empty header cell is named ColumnN; a repeated one gets a number, the way Word names them */
function namedHeaders(rows: readonly (readonly string[])[]): readonly (readonly string[])[] {
  const header = rows[0]
  if (!header) return []
  const seen = new Map<string, number>()
  const names = header.map((raw, index) => {
    const name = raw.trim() || `Column${index + 1}`
    const count = seen.get(name) ?? 0
    seen.set(name, count + 1)
    return count === 0 ? name : `${name}${count + 1}`
  })
  return [names, ...rows.slice(1)]
}

const MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

function columnIndex(ref: string): number {
  let index = 0
  for (const ch of ref.replace(/\d+$/, '')) index = index * 26 + (ch.charCodeAt(0) - 64)
  return index - 1
}

function textOf(el: Element): string {
  return Array.from(el.getElementsByTagNameNS(MAIN_NS, 't'))
    .map((t) => t.textContent ?? '')
    .join('')
}

/** the cell text of the workbook's first worksheet, as displayed values (formulas' cached results) */
async function readFirstSheetRows(bytes: Uint8Array): Promise<string[][]> {
  const zip = await JSZip.loadAsync(bytes)
  const parse = async (path: string) => {
    const text = await zip.file(path)?.async('string')
    return text ? new DOMParser().parseFromString(text, 'application/xml') : null
  }
  const workbook = await parse('xl/workbook.xml')
  const rels = await parse('xl/_rels/workbook.xml.rels')
  if (!workbook) throw new Error('not a workbook')
  const sheet = workbook.getElementsByTagNameNS(MAIN_NS, 'sheet')[0]
  const relId = sheet?.getAttributeNS(REL_NS, 'id')
  const target = rels
    ? Array.from(rels.getElementsByTagName('Relationship')).find((r) => r.getAttribute('Id') === relId)?.getAttribute('Target')
    : null
  const sheetPath = target ? (target.startsWith('/') ? target.slice(1) : `xl/${target}`) : 'xl/worksheets/sheet1.xml'
  const shared = await parse('xl/sharedStrings.xml')
  const strings = shared ? Array.from(shared.getElementsByTagNameNS(MAIN_NS, 'si')).map(textOf) : []
  const worksheet = await parse(sheetPath)
  if (!worksheet) throw new Error('no worksheet')
  const rows: string[][] = []
  for (const row of Array.from(worksheet.getElementsByTagNameNS(MAIN_NS, 'row'))) {
    const rowIndex = Number(row.getAttribute('r') ?? rows.length + 1) - 1
    const values: string[] = []
    for (const cell of Array.from(row.getElementsByTagNameNS(MAIN_NS, 'c'))) {
      const ref = cell.getAttribute('r')
      const col = ref ? columnIndex(ref) : values.length
      const type = cell.getAttribute('t')
      const v = cell.getElementsByTagNameNS(MAIN_NS, 'v')[0]?.textContent ?? ''
      values[col] =
        type === 's'
          ? (strings[Number(v)] ?? '')
          : type === 'inlineStr'
            ? textOf(cell)
            : type === 'b'
              ? v === '1'
                ? 'TRUE'
                : 'FALSE'
              : v
    }
    rows[rowIndex] = Array.from(values, (value) => value ?? '')
  }
  return Array.from(rows, (row) => row ?? []).filter((row, i) => i === 0 || row.some((cell) => cell !== ''))
}
