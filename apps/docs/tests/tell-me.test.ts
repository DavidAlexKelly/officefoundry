/** Tell Me: command search ranking. */
import { describe, expect, it } from 'vitest'
import {
  dedupeCommands,
  noteCommandRun,
  recentCommandIds,
  searchCommands,
  tellMeScore,
  type TellMeItem,
} from '../src/renderer/tell-me'

const item = (id: string, label: string, path = ''): TellMeItem => ({
  id,
  label,
  menu: path ? path.split(' ▸ ')[0]! : null,
  path,
})

const ITEMS: TellMeItem[] = [
  item('insert-table', 'Table…', 'Insert ▸ Table…'),
  item('table-delete-table', 'Delete Table', 'Table ▸ Delete ▸ Delete Table'),
  item('track-changes', 'Track Changes', 'Tools ▸ Track Changes'),
  item('line-spacing:1.5', '1.5', 'Format ▸ Line Spacing ▸ 1.5'),
  item('insert-link', 'Hyperlink…', 'Insert ▸ Hyperlink…'),
  item('strikethrough', 'Strikethrough'),
  item('paragraph-dialog', 'Paragraph…', 'Format ▸ Paragraph…'),
]

const ids = (query: string) => searchCommands(ITEMS, query).map((hit) => hit.id)

describe('Tell Me search', () => {
  it('finds commands by label, best match first', () => {
    expect(ids('table')[0]).toBe('insert-table')
    expect(ids('table')).toContain('table-delete-table')
    expect(ids('track')).toEqual(['track-changes'])
  })

  it('needs every word, found in the label or where the command lives', () => {
    expect(ids('delete table')).toEqual(['table-delete-table'])
    expect(ids('line spacing')).toEqual(
      expect.arrayContaining(['line-spacing:1.5', 'paragraph-dialog']),
    )
    expect(ids('insert link')).toEqual(['insert-link'])
    expect(ids('insert chart')).toEqual([])
    expect(ids('insert hyper')).toEqual(['insert-link'])
  })

  it('matches inside a word only from three letters, and ignores case and accents', () => {
    expect(ids('ike')).toEqual(['strikethrough'])
    expect(ids('ik')).toEqual([])
    expect(ids('TRÄCK')).toEqual(['track-changes'])
  })

  it('finds a dialog by the words people search it with', () => {
    expect(ids('indent')).toEqual(['paragraph-dialog'])
    expect(ids('spacing')).toContain('paragraph-dialog')
  })

  it('scores nothing for an empty query', () => {
    expect(tellMeScore(ITEMS[0]!, '   ')).toBe(0)
    expect(ids('')).toEqual([])
  })

  it('lists a command once', () => {
    const twice = [...ITEMS, item('strikethrough', 'Strikethrough', 'Format ▸ Strikethrough')]
    expect(dedupeCommands(twice).filter((hit) => hit.id === 'strikethrough')).toHaveLength(1)
  })

  it('remembers what was run, most recent first', () => {
    noteCommandRun('a')
    noteCommandRun('b')
    noteCommandRun('a')
    expect(recentCommandIds().slice(0, 2)).toEqual(['a', 'b'])
  })
})
