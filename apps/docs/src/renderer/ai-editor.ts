/**
 * Word as the AI bridge drives it (@genoffice/host/ai): the document's block
 * list and selection (buildDocContext), the doc-ops vocabulary (OPS_GUIDE)
 * and its atomic, dry-runnable batches (executeOps).
 *
 * Besides the doc ops there are two bridge ops for content, written as the
 * restricted HTML of HTML_RULES:
 *
 *   insertHtml     {after: blockIndex | -1, html}
 *   replaceBlocks  {startIndex, endIndex, html}
 *
 * and the shape and colour ops of doc-ops/object-ops (recolor, setShapeStyle,
 * moveShape, …), which reach the drawings the doc ops leave alone.
 *
 * A list runs in order as groups: doc ops batched together, each content or
 * object op on its own. Later groups see what earlier ones did, so their block indexes are
 * read against the document as it is by then.
 */
import type { Editor } from '@tiptap/core'
import { closeHistory } from '@tiptap/pm/history'
import type { Node as ProseMirrorNode } from '@tiptap/pm/model'
import type { Block, StyleInfo } from '@genoffice/docx-engine'
import type { AiCheck, AiEditor } from '@genoffice/host/ai'
import {
  OBJECT_OPS,
  OBJECT_OPS_GUIDE,
  paletteContext,
  runObjectOp,
  shapesContext,
} from './doc-ops/object-ops'
import { executeOps } from './doc-ops/ops'
import type { AiStyleAccess } from './doc-ops/style-ops'
import {
  buildDocContext,
  findNumId,
  HTML_RULES,
  insertBlocksAfter,
  OPS_GUIDE,
  parseHtmlFragment,
  replaceBlockRange,
} from './doc-ops/protocol'

type Op = Record<string, unknown>
type Group =
  { content: Op; index: number } | { object: Op; index: number } | { ops: Op[]; start: number }

const CONTENT_OPS = new Set(['insertHtml', 'replaceBlocks'])

/** ops in the order they run: doc ops batched, each content or object op alone */
export function groupWordOps(ops: readonly Op[]): Group[] {
  const groups: Group[] = []
  ops.forEach((op, index) => {
    if (CONTENT_OPS.has(String(op.op))) {
      groups.push({ content: op, index })
      return
    }
    if (OBJECT_OPS.has(String(op.op))) {
      groups.push({ object: op, index })
      return
    }
    const last = groups[groups.length - 1]
    if (last && 'ops' in last) last.ops.push(op)
    else groups.push({ ops: [op], start: index })
  })
  return groups
}

const GUIDE_PREFACE = `# Word ops

Reply with {"type":"edit","summary":"…","ops":[…]}; each op is {"op":"<name>", …fields}.
When the request is clear enough to act on, act: make the change and say in the summary
what you changed. Ask (type "clarify") only when the request cannot be read one sensible
way; never ask for something the context already shows, such as a colour in "Colours in
use" or a shape in "Shapes and text boxes".
The ops run in order as one change the user can undo; if any op is refused nothing changes.
Block indexes come from the "Document block list" in the context. Ops run one after another,
so an op after an insertHtml or replaceBlocks that adds or removes blocks must use the
indexes as they are after it; it is simplest to put content ops last, from the end of the
document to the start.

Content ops (new or rewritten text, lists, tables, code, quotes, formulas):

insertHtml {after: <block index, or -1 for the start of the document>, html}
  Inserts new blocks after that block.
replaceBlocks {startIndex, endIndex, html}
  Replaces blocks startIndex..endIndex (inclusive) with new ones; they keep the formatting
  of the blocks they replace. Use it for rewrites, translations and table changes.

Where the reference below names tools: replace_blocks is the replaceBlocks op and
apply_ops is this list of ops. read_blocks, replace_selection, insert_picture and
set_page_setup are not available here: the context holds what you can read, and dryRun is
not needed (every reply is checked before the user sees it).

`

let guideText = ''

export interface DocsAiHost {
  /** the main editor, while a document is open */
  editor(): Editor | null
  /** the opened file's blocks (for list numbering) */
  blocks(): readonly Block[]
  /** the document's styles, for applyStyle */
  styles(): readonly StyleInfo[]
}

const isIndex = (value: unknown): value is number => Number.isInteger(value)

export function createDocsAiEditor(host: DocsAiHost): AiEditor {
  let seenDoc: ProseMirrorNode | null = null
  let revision = 0

  const editorOrThrow = (): Editor => {
    const editor = host.editor()
    if (!editor || editor.isDestroyed) throw new Error('no document is open')
    return editor
  }

  const styles: AiStyleAccess = {
    list: () =>
      host.styles().map((s) => ({
        styleId: s.styleId,
        name: s.name,
        type: s.type,
        ...(s.basedOn ? { basedOn: s.basedOn } : {}),
        ...(s.headingLevel != null ? { headingLevel: s.headingLevel } : {}),
      })),
    upsert: () =>
      'Defining or changing styles is not available here; use applyStyle with an existing style.',
  }

  const numIds = () => {
    const blocks = host.blocks() as Block[]
    return { bullet: findNumId(blocks, 'bullet'), ordered: findNumId(blocks, 'ordered') }
  }

  /** a content op checked (and, unless dryRun, carried out); an error message, or a plan line */
  const content = (editor: Editor, op: Op, dryRun: boolean): { error?: string; plan?: string } => {
    const name = String(op.op)
    const count = editor.state.doc.childCount
    const html = typeof op.html === 'string' ? op.html : ''
    if (!html.trim()) return { error: `${name}: "html" is required.` }
    const nodes = parseHtmlFragment(html, numIds())
    if (nodes.length === 0)
      return { error: `${name}: the html holds no blocks. ${HTML_RULES.split('\n')[1]}` }
    if (name === 'insertHtml') {
      const after = op.after
      if (!isIndex(after) || after < -1 || after >= count)
        return { error: `insertHtml: "after" must be a block index from -1 to ${count - 1}.` }
      if (!dryRun) {
        if (after === -1) {
          const pm = nodes.map((n) => editor.schema.nodeFromJSON(n))
          editor.view.dispatch(editor.state.tr.insert(0, pm))
        } else if (!insertBlocksAfter(editor, after, nodes))
          return { error: 'insertHtml: nothing was inserted.' }
      }
      return {
        plan: `insert ${nodes.length} block(s) ${after === -1 ? 'at the start' : `after block ${after}`}`,
      }
    }
    const { startIndex: start, endIndex: end } = op
    if (!isIndex(start) || !isIndex(end) || start < 0 || end < start || end >= count)
      return {
        error: `replaceBlocks: "startIndex" and "endIndex" must be block indexes with 0 <= startIndex <= endIndex <= ${count - 1}.`,
      }
    if (!dryRun && !replaceBlockRange(editor, start, end, nodes))
      return { error: 'replaceBlocks: nothing was replaced.' }
    return { plan: `replace blocks ${start}–${end} with ${nodes.length} block(s)` }
  }

  const run = (raw: unknown[], dryRun: boolean): AiCheck & { changed: boolean } => {
    const editor = editorOrThrow()
    const before = editor.state.doc
    const plan: string[] = []
    const errors: string[] = []
    for (const group of groupWordOps(raw as Op[])) {
      if ('content' in group || 'object' in group) {
        const done =
          'content' in group
            ? content(editor, group.content, dryRun)
            : runObjectOp(editor, group.object, dryRun)
        if (done.error) errors.push(`op ${group.index + 1}: ${done.error}`)
        if (done.plan) plan.push(done.plan)
      } else {
        const outcome = executeOps(editor, group.ops, { source: 'ai', dryRun, styles })
        if (!outcome.ok)
          errors.push(
            group.start > 0
              ? `ops ${group.start + 1}–${group.start + group.ops.length}: ${outcome.error ?? 'refused'}`
              : (outcome.error ?? 'refused'),
          )
        plan.push(...(outcome.plan ?? []))
      }
      if (errors.length && !dryRun) break
    }
    return { ok: errors.length === 0, plan, errors, changed: editor.state.doc !== before }
  }

  return {
    app: 'word',
    revision: () => {
      const doc = host.editor()?.state.doc ?? null
      if (doc !== seenDoc) {
        seenDoc = doc
        revision++
      }
      return revision
    },
    context: async () => {
      const editor = editorOrThrow()
      const doc = editor.state.doc
      return [buildDocContext(editor), shapesContext(doc), paletteContext(doc)]
        .filter(Boolean)
        .join('\n\n')
    },
    guide: () =>
      (guideText ||= `${GUIDE_PREFACE}${OPS_GUIDE}\n\n${OBJECT_OPS_GUIDE}\n\n${HTML_RULES}`),
    check: async (ops) => {
      const { changed: _, ...check } = run(ops, true)
      return check
    },
    apply: async (ops) => {
      // a step of its own: undo takes back these changes and nothing the user typed before
      const editor = editorOrThrow()
      editor.view.dispatch(closeHistory(editor.state.tr))
      const { changed, ...result } = run(ops, false)
      // put back what earlier groups changed: the list goes in whole or not at all
      if (!result.ok && changed) editor.commands.undo()
      return result
    },
  }
}
