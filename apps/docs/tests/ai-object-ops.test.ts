/**
 * The AI bridge's shape and colour ops: what the model reads about shapes and
 * colours, and that recolor / setShapeStyle / setShapeWrap / setShapeSize /
 * setShapeText reach the saved file.
 */
import { Editor } from '@tiptap/core'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import JSZip from 'jszip'
import { afterEach, describe, expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { createDocsAiEditor } from '../src/renderer/ai-editor'
import {
  colorFamily,
  listShapes,
  paletteContext,
  runObjectOp,
  shapesContext,
} from '../src/renderer/doc-ops/object-ops'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'

const GREEN = '3A7D44'
const PURPLE = '7F00FF'

const box = (id: number, opts: { fill?: string; text?: string; behind?: boolean } = {}) =>
  '<w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" ' +
  `relativeHeight="25165926${id}" behindDoc="${opts.behind ? 1 : 0}" locked="0" layoutInCell="1" allowOverlap="1">` +
  '<wp:simplePos x="0" y="0"/>' +
  '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
  '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
  `<wp:extent cx="1905000" cy="952500"/><wp:wrapNone/><wp:docPr id="${id}" name="Box ${id}"/>` +
  '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  '<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="952500"/></a:xfrm>' +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${opts.fill ?? GREEN}"/></a:solidFill>` +
  '<a:ln w="9525"><a:solidFill><a:srgbClr val="1E4D2B"/></a:solidFill></a:ln></wps:spPr>' +
  (opts.text
    ? `<wps:txbx><w:txbxContent><w:p><w:r><w:rPr><w:color w:val="${GREEN}"/></w:rPr><w:t>${opts.text}</w:t></w:r></w:p></w:txbxContent></wps:txbx>`
    : '') +
  '<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>'

const greenText = (t: string) =>
  `<w:p><w:r><w:rPr><w:color w:val="${GREEN}"/></w:rPr><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`
const plain = (t: string) => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`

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
  const save = async () => {
    const saved = await saveDocx(
      parsed,
      pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks).saveBlocks,
    )
    return (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string')
  }
  return { editor, save }
}

const run = (editor: Editor, op: Record<string, unknown>, dryRun = false) =>
  runObjectOp(editor, op, dryRun)

describe('what the model reads', () => {
  it('lists each shape with an id, fill, outline, wrap, size and text', async () => {
    const { editor } = await open(box(1, { text: 'Turn order' }) + plain('Body') + box(2))
    const ids = listShapes(editor.state.doc).map((s) => s.id)
    expect(ids).toEqual(['s0.0', 's2.0'])
    const text = shapesContext(editor.state.doc)
    expect(text).toContain('s0.0 text box, fill #3A7D44, outline #1E4D2B')
    expect(text).toContain('wrap front')
    expect(text).toContain('150pt × 75pt')
    expect(text).toContain('"Turn order"')
    expect(text).toMatch(/s2\.0 box, fill #3A7D44/)
  })

  it('lists the colours in use with their family and where they are', async () => {
    const { editor } = await open(box(1) + greenText('Green words'))
    const text = paletteContext(editor.state.doc)
    expect(text).toContain('#3A7D44 (green): 1 shape fills, 1 text runs')
    expect(text).toContain('#1E4D2B (green): 1 shape outlines')
  })

  it('names colour families by hue', () => {
    expect(colorFamily('3A7D44')).toBe('green')
    expect(colorFamily('7F00FF')).toBe('purple')
    expect(colorFamily('C00000')).toBe('red')
    expect(colorFamily('1F4E79')).toBe('blue')
    expect(colorFamily('808080')).toBe('gray')
    expect(colorFamily('FFFFFF')).toBe('white')
  })

  it('puts shapes and colours in the adapter context and the ops in its guide', async () => {
    const { editor } = await open(box(1) + greenText('Green words'))
    const ai = createDocsAiEditor({ editor: () => editor, blocks: () => [], styles: () => [] })
    const context = await ai.context()
    expect(context).toContain('Shapes and text boxes (1;')
    expect(context).toContain('Colours in use')
    const guide = ai.guide()
    for (const op of ['recolor', 'setShapeStyle', 'setShapeWrap', 'moveShape', 'alignShape'])
      expect(guide).toContain(op)
    expect(guide).toContain('act: make the change')
  })
})

describe('recolor', () => {
  it('turns every green into purple, in shapes and text, and the file says so', async () => {
    const { editor, save } = await open(box(1, { text: 'Inside' }) + greenText('Green words'))
    const done = run(editor, { op: 'recolor', from: 'green', to: '#7F00FF' })
    expect(done.error).toBeUndefined()
    expect(done.plan).toContain('1 shape fills')
    expect(done.plan).toContain('1 shape outlines')
    expect(done.plan).toContain('1 text runs')
    expect(done.plan).toContain('1 shape text runs')
    const xml = await save()
    expect(xml).not.toContain(GREEN)
    expect(xml).not.toContain('1E4D2B')
    expect(xml).toContain(`<a:srgbClr val="${PURPLE}"/>`)
    expect(xml).toContain(`<w:color w:val="${PURPLE}"/>`)
  })

  it('reaches only the places named', async () => {
    const { editor, save } = await open(box(1) + greenText('Green words'))
    run(editor, { op: 'recolor', from: '#3A7D44', to: '#7F00FF', in: ['shapeFill'] })
    const xml = await save()
    expect(xml).toContain(`<a:solidFill><a:srgbClr val="${PURPLE}"/></a:solidFill>`)
    expect(xml).toContain(`<w:color w:val="${GREEN}"/>`)
    expect(xml).toContain('1E4D2B')
  })

  it('takes near shades with a tolerance and leaves the rest', async () => {
    const { editor } = await open(box(1, { fill: '3B7E45' }) + box(2, { fill: '4472C4' }))
    expect(
      run(editor, { op: 'recolor', from: '#3A7D44', to: '#7F00FF', in: ['shapeFill'] }).error,
    ).toMatch(/nothing in shapeFill/)
    run(editor, { op: 'recolor', from: '#3A7D44', to: '#7F00FF', in: ['shapeFill'], tolerance: 2 })
    const fills = listShapes(editor.state.doc).map((s) => s.box.fill)
    expect(fills).toEqual([PURPLE, '4472C4'])
  })

  it('plans without changing anything on a dry run, and refuses bad fields', async () => {
    const { editor } = await open(box(1))
    const before = editor.state.doc
    expect(run(editor, { op: 'recolor', from: 'green', to: '#7F00FF' }, true).plan).toContain(
      'every green',
    )
    expect(editor.state.doc).toBe(before)
    expect(run(editor, { op: 'recolor', from: 'greenish', to: '#7F00FF' }).error).toMatch(/family/)
    expect(run(editor, { op: 'recolor', from: 'green', to: 'purple' }).error).toMatch(/"to"/)
    expect(
      run(editor, { op: 'recolor', from: 'green', to: '#7F00FF', in: ['walls'] }).error,
    ).toMatch(/"in"/)
  })
})

describe('shape ops', () => {
  it('puts a shape behind the text, and saves it there', async () => {
    const { editor, save } = await open(box(1) + plain('Body'))
    expect(run(editor, { op: 'setShapeWrap', shape: 's0.0', wrap: 'behind' }).error).toBeUndefined()
    expect(listShapes(editor.state.doc)[0].box.behind).toBe(true)
    expect(await save()).toContain('behindDoc="1"')
    expect(run(editor, { op: 'setShapeWrap', shape: 's0.0', wrap: 'behind' }).error).toMatch(
      /already/,
    )
  })

  it('sets fill, outline and rotation on every shape', async () => {
    const { editor, save } = await open(box(1) + plain('Body') + box(2))
    const done = run(editor, {
      op: 'setShapeStyle',
      shape: 'all',
      fill: '#7F00FF',
      outline: null,
      rotation: 90,
    })
    expect(done.plan).toBe('setShapeStyle on s0.0, s2.0')
    const xml = await save()
    expect(xml.match(new RegExp(`srgbClr val="${PURPLE}"`, 'g'))).toHaveLength(2)
    expect(xml).not.toContain('1E4D2B')
    expect(xml).toContain('rot="5400000"')
  })

  it('resizes a shape in points', async () => {
    const { editor, save } = await open(box(1))
    run(editor, { op: 'setShapeSize', shape: 's0.0', width: 100, height: 40 })
    const xml = await save()
    // the box model keeps whole pixels: 100pt is 133px, 40pt 53px
    expect(xml).toContain('<wp:extent cx="1266825" cy="504825"/>')
  })

  it("formats a text box's words and replaces them", async () => {
    const { editor, save } = await open(box(1, { text: 'Turn order' }))
    run(editor, {
      op: 'setShapeText',
      shape: 's0.0',
      color: '#7F00FF',
      bold: true,
      find: 'Turn',
      replace: 'Round',
    })
    const xml = await save()
    expect(xml).toContain('Round order')
    expect(xml).toContain(`<w:color w:val="${PURPLE}"/>`)
    expect(xml).toContain('<w:b/>')
  })

  it('names the shapes there are when an id is wrong, and checks fields', async () => {
    const { editor } = await open(box(1))
    expect(run(editor, { op: 'setShapeStyle', shape: 's9.0', fill: '#7F00FF' }).error).toMatch(
      /no shape "s9.0". Shapes: s0.0/,
    )
    expect(run(editor, { op: 'setShapeStyle', shape: 's0.0' }).error).toMatch(/at least one/)
    expect(run(editor, { op: 'setShapeWrap', shape: 's0.0', wrap: 'sideways' }).error).toMatch(
      /"wrap"/,
    )
    expect(run(editor, { op: 'moveShape', shape: 's0.0' }).error).toMatch(/"dx", "dy"/)
    expect(run(editor, { op: 'alignShape', shape: 's0.0', align: 'diagonal' }).error).toMatch(
      /"align"/,
    )
    expect(run(editor, { op: 'arrangeShape', shape: 's0.0', order: 'up' }).error).toMatch(/"order"/)
    expect(run(editor, { op: 'moveShape', shape: 's0.0', dx: 10 }, true).plan).toBe(
      'moveShape on s0.0',
    )
  })

  it('brings a shape to the front through the editor', async () => {
    const { editor } = await open(box(1) + plain('Body') + box(2))
    const z = () => listShapes(editor.state.doc).map((s) => s.box.z ?? 0)
    const [first, second] = z()
    expect(first).toBeLessThan(second)
    expect(run(editor, { op: 'arrangeShape', shape: 's0.0', order: 'front' }).error).toBeUndefined()
    expect(z()[0]).toBeGreaterThan(z()[1])
  })
})

describe('through the adapter', () => {
  it('checks and applies a mixed list in order, and undo takes it all back', async () => {
    const { editor } = await open(box(1) + greenText('Green words'))
    const ai = createDocsAiEditor({ editor: () => editor, blocks: () => [], styles: () => [] })
    const ops = [
      { op: 'recolor', from: 'green', to: '#7F00FF', in: ['shapeFill', 'text'] },
      { op: 'setShapeWrap', shape: 's0.0', wrap: 'behind' },
    ]
    const check = await ai.check(ops)
    expect(check.ok).toBe(true)
    expect(check.plan).toHaveLength(2)
    const before = editor.state.doc
    const done = await ai.apply(ops)
    expect(done.ok).toBe(true)
    const [shape] = listShapes(editor.state.doc)
    expect(shape.box).toMatchObject({ fill: PURPLE, behind: true })
    editor.commands.undo()
    expect(editor.state.doc.eq(before)).toBe(true)
  })

  it('refuses the whole list when one op is wrong', async () => {
    const { editor } = await open(box(1))
    const ai = createDocsAiEditor({ editor: () => editor, blocks: () => [], styles: () => [] })
    const before = editor.state.doc
    const done = await ai.apply([
      { op: 'setShapeStyle', shape: 's0.0', fill: '#7F00FF' },
      { op: 'setShapeWrap', shape: 's7.0', wrap: 'behind' },
    ])
    expect(done.ok).toBe(false)
    expect(done.errors?.[0]).toMatch(/op 2: setShapeWrap: no shape "s7.0"/)
    expect(editor.state.doc.eq(before)).toBe(true)
  })
})
