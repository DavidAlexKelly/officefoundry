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
 * the shape and colour ops of doc-ops/object-ops (recolor, setShapeStyle,
 * moveShape, …) and doc-ops/object-insert-ops (insertShape, insertPicture,
 * fitShapeToText, …), which reach the drawings the doc ops leave alone; the
 * clean-up ops of doc-ops/tidy-ops; and the ops of doc-ops/app-ops for what
 * lives outside the blocks (page setup, styles, headers and footers,
 * comments, tracked changes, notes), which go through the app's own state.
 *
 * A list runs in order as groups: doc ops batched together, every other op on
 * its own. Later groups see what earlier ones did, so their block indexes are
 * read against the document as it is by then.
 *
 * A `read` reply ({blocks:[a,b]}, "comments", "notes", …) is answered by
 * doc-ops/app-ops readItems.
 */
import type { Editor } from '@tiptap/core'
import { closeHistory } from '@tiptap/pm/history'
import type { Node as ProseMirrorNode } from '@tiptap/pm/model'
import type { Block, StyleInfo } from '@genoffice/docx-engine'
import type { AiCheck, AiEditor } from '@genoffice/host/ai'
import {
  AI_AUTHOR,
  APP_OPS,
  APP_OPS_GUIDE,
  appContextParts,
  READ_GUIDE,
  readItems,
  runAppOp,
  type DocsAppAccess,
} from './doc-ops/app-ops'
import {
  INSERT_OBJECT_OPS,
  INSERT_OBJECT_OPS_GUIDE,
  runInsertOp,
} from './doc-ops/object-insert-ops'
import {
  OBJECT_OPS,
  OBJECT_OPS_GUIDE,
  paletteContext,
  runObjectOp,
  shapesContext,
} from './doc-ops/object-ops'
import { executeOps } from './doc-ops/ops'
import type { AiStyleAccess } from './doc-ops/style-ops'
import { runTidyOp, TIDY_OPS, TIDY_OPS_GUIDE } from './doc-ops/tidy-ops'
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
type Kind = 'content' | 'object' | 'insert' | 'tidy' | 'app'
type Group = { kind: Kind; op: Op; index: number } | { ops: Op[]; start: number }

const CONTENT_OPS = new Set(['insertHtml', 'replaceBlocks'])

function kindOf(name: string): Kind | null {
  if (CONTENT_OPS.has(name)) return 'content'
  if (OBJECT_OPS.has(name)) return 'object'
  if (INSERT_OBJECT_OPS.has(name)) return 'insert'
  if (TIDY_OPS.has(name)) return 'tidy'
  if (APP_OPS.has(name)) return 'app'
  return null
}

/** ops in the order they run: doc ops batched, every other op alone */
export function groupWordOps(ops: readonly Op[]): Group[] {
  const groups: Group[] = []
  ops.forEach((op, index) => {
    const kind = kindOf(String(op.op))
    if (kind) {
      groups.push({ kind, op, index })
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

Every reply is checked before the user sees it, so there is no dry run to ask for.

`

/**
 * The doc-ops reference and its context lines were written for a tool-calling
 * agent; here the same things are ops of one list, or a read.
 */
const BRIDGE_TERMS: Array<[RegExp, string]> = [
  [/apply_ops runs a list of ops as ONE atomic transaction/g, 'The ops run as ONE atomic change'],
  [/ Pass dryRun: true to validate and see the plan without changing the document\./g, ''],
  [/the apply_ops formatting commands/g, 'the formatting ops'],
  [/use read_blocks to get the <table>/g, 'read the <table> (a read of its block)'],
  [/\bread_blocks output\b/g, 'the HTML a read of blocks returns'],
  [/\(and read_blocks for full text if needed\)/g, '(and a read of blocks for full text)'],
  [/\bread_blocks\b/g, 'a read of blocks'],
  [/\bread_comments\b/g, 'a read of "comments"'],
  [/\bread_notes\b/g, 'a read of "notes"'],
  [/\bread_revisions\b/g, 'a read of "revisions"'],
  [/\bget_document_context\b/g, 'the context'],
  [/replace_selection for a selected span/g, 'replaceBlocks on the selected block'],
  [/\breplace_selection\b/g, 'replaceBlocks'],
  [/\breplace_blocks\b/g, 'replaceBlocks'],
  [/\binsert_content\b/g, 'insertHtml'],
  [/\binsert_picture\b/g, 'insertPicture'],
  [/\bset_page_setup\b/g, 'setPageSetup'],
  [/\binsert_section_break\b/g, 'insertSectionBreak'],
  [/\bset_header_footer\b/g, 'setHeaderFooter'],
  [/\bdefine_style\b/g, 'defineStyle'],
  [/\badd_comment\b/g, 'addComment'],
  [/\breply_comment\b/g, 'replyComment'],
  [/\bresolve_comment\b/g, 'resolveComment'],
  [/\bdelete_comment\b/g, 'deleteComment'],
  [/\binsert_footnote\b/g, 'insertNote'],
  [/\binsert_endnote\b/g, 'insertNote'],
  [/\bedit_note\b/g, 'editNote'],
  [/\bdelete_note\b/g, 'deleteNote'],
  [/\bapply_ops\b/g, 'the ops'],
]

/** a text in the bridge's terms */
export function bridgeTerms(text: string): string {
  let out = text
  for (const [from, to] of BRIDGE_TERMS) out = out.replace(from, to)
  return out
}

let guideText = ''

export interface DocsAiHost {
  /** the main editor, while a document is open */
  editor(): Editor | null
  /** the opened file's blocks (for list numbering) */
  blocks(): readonly Block[]
  /** the document's styles, for applyStyle */
  styles(): readonly StyleInfo[]
  /** page setup, styles, headers and footers, comments, notes: the app's own state */
  app?(): DocsAppAccess | null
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

  const access = () => host.app?.() ?? null

  const styles: AiStyleAccess = {
    list: () =>
      access()?.styles() ??
      host.styles().map((s) => ({
        styleId: s.styleId,
        name: s.name,
        type: s.type,
        ...(s.basedOn ? { basedOn: s.basedOn } : {}),
        ...(s.headingLevel != null ? { headingLevel: s.headingLevel } : {}),
      })),
    upsert: (up) =>
      access()?.defineStyle(up) ??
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

  const single = (editor: Editor, kind: Kind, op: Op, dryRun: boolean) => {
    switch (kind) {
      case 'content':
        return content(editor, op, dryRun)
      case 'object':
        return runObjectOp(editor, op, dryRun)
      case 'insert':
        return runInsertOp(editor, op, dryRun)
      case 'tidy':
        return runTidyOp(editor, op, dryRun)
      case 'app':
        return runAppOp(editor, access(), op, dryRun)
    }
  }

  const run = async (raw: unknown[], dryRun: boolean): Promise<AiCheck & { changed: boolean }> => {
    const editor = editorOrThrow()
    const before = editor.state.doc
    const plan: string[] = []
    const errors: string[] = []
    for (const group of groupWordOps(raw as Op[])) {
      if ('kind' in group) {
        const done = await single(editor, group.kind, group.op, dryRun)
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
      const app = appContextParts(editor, access())
      return bridgeTerms(
        [
          buildDocContext(editor, undefined, app.comments, app.hf, app.sections),
          ...app.extra,
          shapesContext(doc),
          paletteContext(doc),
        ]
          .filter(Boolean)
          .join('\n\n'),
      )
    },
    guide: () =>
      (guideText ||= bridgeTerms(
        [
          GUIDE_PREFACE + OPS_GUIDE,
          OBJECT_OPS_GUIDE,
          INSERT_OBJECT_OPS_GUIDE,
          TIDY_OPS_GUIDE,
          APP_OPS_GUIDE,
          READ_GUIDE,
          HTML_RULES,
        ].join('\n\n'),
      )),
    read: async (items) => bridgeTerms(readItems(editorOrThrow(), access(), items)),
    check: async (ops) => {
      const { changed: _, ...check } = await run(ops, true)
      return check
    },
    apply: async (ops) => {
      // a step of its own: undo takes back these changes and nothing the user typed before
      const editor = editorOrThrow()
      editor.view.dispatch(closeHistory(editor.state.tr))
      // what Track Changes records of this list is the AI's, for the user to accept or reject
      const tracking = editor.storage.trackChanges as { author?: string } | undefined
      const author = tracking?.author
      if (tracking) tracking.author = AI_AUTHOR
      let outcome: AiCheck & { changed: boolean }
      try {
        outcome = await run(ops, false)
      } finally {
        if (tracking) tracking.author = author
      }
      const { changed, ...result } = outcome
      // put back what earlier groups changed: the list goes in whole or not at all
      if (!result.ok && changed) editor.commands.undo()
      return result
    },
  }
}
