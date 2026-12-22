/**
 * The Word AI bridge's ops beyond the blocks: clean-up (tidy, makeConsistent),
 * new and removed shapes, the app's own state (page setup, styles, headers and
 * footers, watermark, comments, notes, Track Changes), reads, and a guide
 * that names only what the bridge offers.
 */
import { Editor } from '@tiptap/core'
import { parseDocx, type CommentInfo, type NoteInfo } from '@genoffice/docx-engine'
import { afterEach, describe, expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { bridgeTerms, createDocsAiEditor } from '../src/renderer/ai-editor'
import { readItems, runAppOp, type DocsAppAccess } from '../src/renderer/doc-ops/app-ops'
import { runInsertOp } from '../src/renderer/doc-ops/object-insert-ops'
import { listShapes } from '../src/renderer/doc-ops/object-ops'
import { runTidyOp } from '../src/renderer/doc-ops/tidy-ops'
import { blocksToPmDoc } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import type { ReviewContext } from '../src/renderer/review-actions'

const p = (t: string, rPr = '') =>
  `<w:p><w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${t}</w:t></w:r></w:p>`
const empty = '<w:p/>'

const editors = new Set<Editor>()
afterEach(() => {
  for (const e of editors) e.destroy()
  editors.clear()
})

async function open(bodyXml: string) {
  const parsed = await parseDocx(await buildDocx({ bodyXml }))
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  editors.add(editor)
  return { editor, parsed }
}

const texts = (editor: Editor) => {
  const out: string[] = []
  editor.state.doc.forEach((n) => out.push(n.textContent))
  return out
}

describe('tidy', () => {
  it('removes empty paragraphs, joins broken lines and collapses spaces', async () => {
    const { editor } = await open(
      p('The rules of the') +
        p('game are simple.') +
        empty +
        empty +
        p('Roll  the   dice.') +
        p('End.'),
    )
    const done = runTidyOp(editor, { op: 'tidy' }, false)
    expect(done.error).toBeUndefined()
    expect(texts(editor)).toEqual(['The rules of the game are simple.', 'Roll the dice.', 'End.'])
    expect(done.plan).toContain('2 empty paragraph(s) removed')
    expect(done.plan).toContain('1 broken line(s) joined')
  })

  it('joins a hyphenated break without the hyphen, and leaves finished sentences apart', async () => {
    const { editor } = await open(
      p('An exam-') + p('ple of it.') + p('Next sentence') + p('Capital start.'),
    )
    runTidyOp(editor, { op: 'tidy', joinBrokenLines: true }, false)
    expect(texts(editor)).toEqual(['An example of it.', 'Next sentence', 'Capital start.'])
  })

  it('a dry run changes nothing, and a clean document has nothing to tidy', async () => {
    const { editor } = await open(p('One.') + empty + p('Two.'))
    expect(runTidyOp(editor, { op: 'tidy' }, true).plan).toContain('1 empty paragraph(s)')
    expect(texts(editor)).toEqual(['One.', '', 'Two.'])
    runTidyOp(editor, { op: 'tidy' }, false)
    expect(runTidyOp(editor, { op: 'tidy' }, false).error).toMatch(/nothing to tidy/)
  })
})

describe('makeConsistent', () => {
  it('gives the other paragraphs the font, size and colour of the model one', async () => {
    const { editor } = await open(
      p(
        'Model',
        '<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:color w:val="112233"/><w:sz w:val="28"/>',
      ) +
        p('Odd one', '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/>') +
        p('Plain'),
    )
    const done = runTidyOp(editor, { op: 'makeConsistent', like: 0 }, false)
    expect(done.error).toBeUndefined()
    expect(done.plan).toContain('2 block(s)')
    const marks: Array<Record<string, unknown>> = []
    editor.state.doc.forEach((n) =>
      n.forEach((c) =>
        marks.push(c.marks.find((m) => m.type.name === 'docTextStyle')?.attrs ?? {}),
      ),
    )
    expect(marks[1]!.color).toBe(marks[0]!.color)
    expect(marks[2]!.sizeHalfPoints).toBe(marks[0]!.sizeHalfPoints)
    expect(runTidyOp(editor, { op: 'makeConsistent', like: 0 }, false).error).toMatch(/already/)
  })
})

describe('new and removed shapes', () => {
  it('inserts a shape where asked and deletes it again', async () => {
    const { editor } = await open(p('Before') + p('After'))
    const added = await runInsertOp(editor, { op: 'insertShape', kind: 'ellipse', after: 0 }, false)
    expect(added.error).toBeUndefined()
    const shapes = listShapes(editor.state.doc)
    expect(shapes.map((s) => s.id)).toEqual(['s1.0'])
    expect(shapes[0]!.box.prst).toBe('ellipse')
    const gone = await runInsertOp(editor, { op: 'deleteShape', shape: 's1.0' }, false)
    expect(gone.error).toBeUndefined()
    expect(listShapes(editor.state.doc)).toEqual([])
    expect(texts(editor)).toEqual(['Before', 'After'])
  })

  it('inserts a text box and refuses unknown kinds', async () => {
    const { editor } = await open(p('Text'))
    const box = await runInsertOp(
      editor,
      { op: 'insertTextBox', text: 'Note', width: 100, height: 40, x: 0, y: 0, fill: '#FFEEAA' },
      false,
    )
    expect(box.error).toBeUndefined()
    expect(listShapes(editor.state.doc)[0]!.box.fill).toBe('FFEEAA')
    const bad = await runInsertOp(editor, { op: 'insertShape', kind: 'blob' }, true)
    expect(bad.error).toMatch(/"kind" must be one of/)
  })
})

/** an app access that records what the ops asked of it */
function fakeAccess(editor: Editor) {
  const calls: string[] = []
  let comments: CommentInfo[] = []
  let footnotes: NoteInfo[] = []
  let track = false
  const review = {
    get editor() {
      return editor
    },
    get comments() {
      return comments
    },
    setComments: (next: CommentInfo[] | ((prev: CommentInfo[]) => CommentInfo[])) => {
      comments = typeof next === 'function' ? next(comments) : next
    },
    setCommentsDirty: () => {},
    setCommentComposing: () => {},
    dirtyRef: { current: false },
    setStatus: () => {},
    get footnotes() {
      return footnotes
    },
    endnotes: [] as NoteInfo[],
    setFootnotes: (next: NoteInfo[] | ((prev: NoteInfo[]) => NoteInfo[])) => {
      footnotes = typeof next === 'function' ? next(footnotes) : next
    },
    setEndnotes: () => {},
    setNotesDirty: () => {},
    storyRevisions: () => [],
    applyStoryRevisions: () => {},
  } as unknown as ReviewContext
  const section = {
    settings: {
      pageWidth: 11906,
      pageHeight: 16838,
      marginTop: 1440,
      marginRight: 1440,
      marginBottom: 1440,
      marginLeft: 1440,
    },
    sectPrXml: '<w:sectPr/>',
    marginTop: 1440,
    marginRight: 1440,
    marginBottom: 1440,
    marginLeft: 1440,
    pageWidth: 11906,
    pageHeight: 16838,
  }
  const access: DocsAppAccess = {
    pageSetup: {
      list: () => [
        { index: 0, firstBlock: 0, lastBlock: editor.state.doc.childCount - 1 } as never,
      ],
      current: () => section as never,
      set: (i, r) => {
        calls.push(
          `page ${i} ${r.settings.pageWidth > r.settings.pageHeight ? 'landscape' : 'portrait'}`,
        )
        return null
      },
      insertBreak: (type, after) => {
        calls.push(`break ${type} ${after}`)
        return null
      },
    },
    styles: () => [{ styleId: 'Heading1', name: 'heading 1', type: 'paragraph', headingLevel: 1 }],
    defineStyle: (up) => {
      calls.push(`style ${up.styleId} ${JSON.stringify(up.rPr ?? {})}`)
      return null
    },
    headerFooter: {
      sections: () => 1,
      get: () => ({ text: 'Old header' }) as never,
      set: (si, kind, variant, next) => {
        calls.push(`${kind} ${variant} ${si} ${JSON.stringify(next.text)}`)
        return true
      },
      context: () => null,
    },
    watermark: {
      current: () => null,
      set: (spec) =>
        calls.push(
          `watermark ${spec && typeof spec === 'object' && 'text' in spec ? spec.text : 'none'}`,
        ),
    },
    review: () => review,
    trackChanges: () => track,
    setTrackChanges: (on) => {
      track = on
      calls.push(`track ${on}`)
    },
  }
  return { access, calls, comments: () => comments, footnotes: () => footnotes }
}

describe('the app ops', () => {
  it('reach page setup, styles, headers, the watermark and Track Changes', async () => {
    const { editor } = await open(p('Body text.'))
    const { access, calls } = fakeAccess(editor)
    const ops = [
      { op: 'setPageSetup', orientation: 'landscape' },
      { op: 'insertSectionBreak', after: 0, type: 'continuous' },
      { op: 'defineStyle', styleId: 'Heading1', run: { color: '#7F00FF' } },
      { op: 'setHeaderFooter', kind: 'footer', text: 'Page {PAGE} of {NUMPAGES}' },
      { op: 'setWatermark', text: 'DRAFT' },
      { op: 'setTrackChanges', on: true },
    ]
    for (const op of ops) expect(runAppOp(editor, access, op, false).error).toBeUndefined()
    expect(calls[0]).toBe('page 0 landscape')
    expect(calls[1]).toBe('break continuous 0')
    expect(calls[2]).toContain('style Heading1')
    expect(calls[2]).toContain('7F00FF')
    expect(calls[3]).toMatch(/^footer default 0 "Page/)
    expect(calls).toContain('watermark DRAFT')
    expect(calls).toContain('track true')
  })

  it('checks fields before anything changes', async () => {
    const { editor } = await open(p('Body.'))
    const { access, calls } = fakeAccess(editor)
    expect(
      runAppOp(editor, access, { op: 'setPageSetup', paper: 'Huge' }, false).error,
    ).toBeTruthy()
    expect(
      runAppOp(editor, access, { op: 'setHeaderFooter', kind: 'side', text: '' }, false).error,
    ).toMatch(/header or footer/)
    expect(runAppOp(editor, access, { op: 'acceptChanges' }, true).error).toMatch(
      /no tracked changes/,
    )
    expect(runAppOp(editor, null, { op: 'setWatermark', text: 'X' }, false).error).toMatch(
      /not available/,
    )
    expect(calls).toEqual([])
  })

  it('adds, replies to and resolves a comment, and adds and edits a footnote', async () => {
    const { editor } = await open(p('The deadline is Friday.'))
    const fake = fakeAccess(editor)
    const add = runAppOp(
      editor,
      fake.access,
      { op: 'addComment', block: 0, on: 'Friday', text: 'Which Friday?' },
      false,
    )
    expect(add.error).toBeUndefined()
    expect(add.plan).toContain('Friday')
    const id = fake.comments()[0]!.id
    expect(
      runAppOp(editor, fake.access, { op: 'replyComment', id, text: 'The 12th.' }, false).error,
    ).toBeUndefined()
    expect(runAppOp(editor, fake.access, { op: 'resolveComment', id }, false).error).toBeUndefined()
    expect(fake.comments().map((c) => [c.author, c.text, !!c.done])).toEqual([
      ['Ask AI', 'Which Friday?', true],
      ['Ask AI', 'The 12th.', true],
    ])

    const note = runAppOp(
      editor,
      fake.access,
      { op: 'insertNote', kind: 'footnote', block: 0, afterText: 'Friday', text: 'Local time.' },
      false,
    )
    expect(note.error).toBeUndefined()
    const nid = fake.footnotes()[0]!.id
    let refs = 0
    editor.state.doc.descendants((n) => {
      if (n.type.name === 'docNoteRef') refs++
    })
    expect(refs).toBe(1)
    runAppOp(
      editor,
      fake.access,
      { op: 'editNote', kind: 'footnote', id: nid, find: 'Local', replace: 'UK' },
      false,
    )
    expect(fake.footnotes()[0]!.text).toBe('UK time.')
  })

  it('reads blocks in full, and the comments', async () => {
    const long = 'word '.repeat(400).trim()
    const { editor } = await open(p('Short.') + p(long))
    const fake = fakeAccess(editor)
    runAppOp(editor, fake.access, { op: 'addComment', block: 0, text: 'Hm.' }, false)
    const text = readItems(editor, fake.access, [{ blocks: [1, 1] }, 'comments'])
    expect(text).toContain(long)
    expect(text).toContain('Hm.')
    expect(readItems(editor, fake.access, ['nonsense'])).toMatch(/Unknown read item/)
  })
})

describe('the guide', () => {
  it('names only ops and reads the bridge offers', async () => {
    const { editor } = await open(p('Body.'))
    const ai = createDocsAiEditor({ editor: () => editor, blocks: () => [], styles: () => [] })
    const guide = ai.guide()
    for (const op of [
      'insertPicture',
      'setPageSetup',
      'defineStyle',
      'setHeaderFooter',
      'addComment',
      'acceptChanges',
      'insertNote',
      'tidy',
      'fitShapeToText',
      '"type":"read"',
    ])
      expect(guide).toContain(op)
    expect(guide.match(/\b[a-z]+_[a-z_]+\b/g) ?? []).toEqual([])
    expect(bridgeTerms('use read_blocks and set_page_setup')).toBe(
      'use a read of blocks and setPageSetup',
    )
  })

  it('answers a read through the editor', async () => {
    const { editor } = await open(p('First.') + p('Second.'))
    const ai = createDocsAiEditor({ editor: () => editor, blocks: () => [], styles: () => [] })
    expect(await ai.read!([{ blocks: [0, 1] }])).toContain('Second.')
  })
})
