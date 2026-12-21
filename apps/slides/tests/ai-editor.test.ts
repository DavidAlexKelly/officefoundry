import { describe, expect, it, vi } from 'vitest'

vi.mock('@genoffice/pptx-ops/op-docs', () => ({ opSignatureIndex: () => '## text\nsetText {…}' }))

const { groupOps } = await import('../src/renderer/ai-editor')

describe('the PowerPoint AI bridge', () => {
  it('batches deck ops and runs each HTML op on its own, in order', () => {
    const op = (name: string) => ({ op: name })
    const groups = groupOps([
      op('setText'),
      op('setFill'),
      op('insertSlidesFromHtml'),
      op('deleteSlide'),
    ])
    expect(groups).toEqual([
      { ops: [op('setText'), op('setFill')], start: 0 },
      { html: op('insertSlidesFromHtml') },
      { ops: [op('deleteSlide')], start: 3 },
    ])
  })

  it('splits long lists into transactions of at most 50 ops', () => {
    const groups = groupOps(Array.from({ length: 120 }, () => ({ op: 'setText' })))
    expect(groups.map((g) => ('ops' in g ? [g.start, g.ops.length] : null))).toEqual([
      [0, 50],
      [50, 50],
      [100, 20],
    ])
  })
})
