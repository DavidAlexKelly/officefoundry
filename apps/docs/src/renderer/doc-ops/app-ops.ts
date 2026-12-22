/**
 * The Word AI bridge's ops for what lives outside the body's blocks: page
 * setup, style definitions, headers and footers, the watermark, comments,
 * tracked changes and footnotes / endnotes, plus what a `read` reply can ask
 * for. Each op goes through the app's own state (DocsAppAccess, built by
 * App.tsx from the same functions its ribbon and panes use), so it saves the
 * way a change made by hand does.
 */
import type { Editor } from '@tiptap/core'
import type { HeaderFooter, StyleUpsert, WatermarkSpec } from '@genoffice/docx-engine'
import { nextNoteId } from '@genoffice/docx-engine'
import type { HfView } from '../doc-state'
import { applyHfText, hfEditText } from '../editor/hf-text'
import type { ReviewContext } from '../review-actions'
import {
  addCommentAt,
  deleteComment,
  editComment,
  replyToComment,
  resolveComment,
} from '../review-actions'
import { resolveCommentAnchor } from './comment-ops'
import { resolveWatermark, type Watermark } from './floating-ops'
import {
  buildNotesContext,
  editNoteText,
  noteInsertPos,
  removeNoteRefs,
  renumber,
  type NoteKind,
} from './note-ops'
import { resolvePageSetup, type AiPageSetupAccess, type SectionBreakType } from './page-setup'
import { buildCommentsContext, serializeRangeToHtml, type AiHfState } from './protocol'
import {
  applyRevisionSelection,
  describePending,
  listRevisionEntries,
  validateSelector,
} from './revision-ops'
import { describeStyles, resolveStyleDefinition, type AiStyleInfo } from './style-ops'

type Op = Record<string, unknown>
type HfKind = 'header' | 'footer'

/** what the app lends the bridge; every member reads the live state */
export interface DocsAppAccess {
  pageSetup: AiPageSetupAccess
  /** the file's styles and the definitions waiting for the next save */
  styles(): AiStyleInfo[]
  /** queue a style definition (one undo step); an error message, or null */
  defineStyle(up: StyleUpsert): string | null
  headerFooter: {
    sections(): number
    get(section: number, kind: HfKind, variant: HfView): HeaderFooter | null
    set(section: number, kind: HfKind, variant: HfView, next: HeaderFooter): boolean
    /** the text of the first section's parts, for the context */
    context(): AiHfState | null
  }
  watermark: {
    current(): string | null
    set(spec: Watermark | null): void
  }
  review(): ReviewContext
  trackChanges(): boolean
  setTrackChanges(on: boolean): void
}

export const APP_OPS: ReadonlySet<string> = new Set([
  'setPageSetup',
  'insertSectionBreak',
  'defineStyle',
  'setHeaderFooter',
  'setWatermark',
  'addComment',
  'replyComment',
  'editComment',
  'resolveComment',
  'deleteComment',
  'acceptChanges',
  'rejectChanges',
  'setTrackChanges',
  'insertNote',
  'editNote',
  'deleteNote',
])

/** the author of the comments and tracked changes the AI makes */
export const AI_AUTHOR = 'Ask AI'

export const APP_OPS_GUIDE = `Page setup, styles, headers and footers, comments, tracked changes and notes:

Lengths are a number of points or a string with a unit ("2.54cm", "1in", "72pt").
setPageSetup {section?, paper?, orientation?, width?, height?, margins?, columns?, titlePg?,
  pageNumberStart?, pageNumberFormat?}
  section: an index from "Page setup" in the context, or "all" (default: all).
  paper: A3, A4, A5, B5, Letter, Legal or Tabloid; orientation: portrait or landscape;
  margins: {top?, right?, bottom?, left?, header?, footer?, gutter?};
  columns: {count, spacing?}; titlePg: a different first-page header and footer;
  pageNumberFormat: decimal, lowerRoman, upperRoman, lowerLetter, upperLetter.
insertSectionBreak {after, type?}
  A section break after block "after" (-1 = before the first block); type: nextPage
  (default), continuous, evenPage or oddPage. Use it before giving part of the document its
  own page setup (landscape pages, a different number of columns).
defineStyle {styleId, name?, type?, basedOn?, next?, paragraph?, run?}
  Changes a style everywhere it is used, or makes a new one (then applyStyle uses it).
  "Make every heading purple" is defineStyle on Heading1, Heading2, … with run {color}.
  paragraph: {align?, spaceBefore?, spaceAfter?, indentLeft?, indentRight?,
    firstLineIndent?, lineSpacing?, keepNext?, keepLines?, pageBreakBefore?, outlineLevel?};
  run: {fontFamily?, fontSize?, color?, bold?, italic?, underline?, strike?, caps?,
    smallCaps?, highlight?}; null clears a field.
setHeaderFooter {kind, text, section?, variant?}
  kind: header or footer; text: plain text, "\\n" between lines, {PAGE} and {NUMPAGES} for
  live page numbers ("Page {PAGE} of {NUMPAGES}"), "" to empty it. variant: default, first
  (switches the different first page on) or even (switches different odd and even pages
  on). section: default 0. Its line alignment and pictures stay.
setWatermark {text, color?, fontFamily?, opacity?, diagonal?, bold?, italic?}
  text null removes the watermark.
addComment {block, text, on?, occurrence?}
  A comment on block "block" (on: the words it is about, default the whole block).
replyComment {id, text} · editComment {id, text} · resolveComment {id, done?} ·
deleteComment {id}
  ids from "Unresolved comments". To address a comment: make the change, reply with one
  sentence saying what changed, then resolve it. A question gets a reply and no resolve.
acceptChanges / rejectChanges {all?, ids?, author?, type?, fromBlock?, toBlock?}
  Tracked changes from "Tracked changes" (a read of "revisions" lists them with ids).
  type: insertion, deletion, formatting, move, paragraph.
setTrackChanges {on}
  Track Changes on or off; while it is on, your edits are recorded as tracked changes
  under "${AI_AUTHOR}" for the user to accept or reject.
insertNote {kind, block, text, afterText?} · editNote {kind, id, text?, find?, replace?} ·
deleteNote {kind, id}
  kind: footnote or endnote. A note's mark goes after afterText in the block, else at its
  end. ids from "Footnotes" / "Endnotes".`

export const READ_GUIDE = `Reading more:

The context abridges long blocks and leaves some parts out. To see more before you act,
reply {"type":"read","items":[...]}; the result is added to the context and you are asked
again (up to 4 reads a turn). Items:
  {"blocks":[start, end]}  the full HTML of those blocks (up to 60 at a time)
  "comments"  every comment thread, resolved ones and replies included
  "notes"     every footnote and endnote
  "headers"   every header and footer of every section
  "revisions" every pending tracked change with its id
  "styles"    every style of the document
Read only what the request needs.`

export interface AppOutcome {
  error?: string
  plan?: string
}

const isInt = (v: unknown): v is number => Number.isInteger(v)
const str = (v: unknown) => (typeof v === 'string' ? v : '')

/** check one app op, and unless dryRun carry it out */
export function runAppOp(
  editor: Editor,
  access: DocsAppAccess | null,
  op: Op,
  dryRun: boolean,
): AppOutcome {
  const name = String(op.op)
  if (!access) return { error: `${name}: not available in this editor.` }
  try {
    return dispatch(editor, access, name, op, dryRun)
  } catch (error) {
    return { error: `${name}: ${error instanceof Error ? error.message : String(error)}` }
  }
}

function dispatch(
  editor: Editor,
  access: DocsAppAccess,
  name: string,
  op: Op,
  dryRun: boolean,
): AppOutcome {
  switch (name) {
    case 'setPageSetup': {
      const sections = access.pageSetup.list()
      if (sections.length === 0) return { error: 'setPageSetup: the document has no sections.' }
      const which =
        op.section === undefined || op.section === 'all'
          ? sections.map((s) => s.index)
          : isInt(op.section) && op.section >= 0 && op.section < sections.length
            ? [op.section]
            : null
      if (!which)
        return {
          error: `setPageSetup: "section" must be "all" or 0 to ${sections.length - 1}.`,
        }
      const input = { ...op }
      delete input.op
      delete input.section
      const plans: string[] = []
      for (const index of which) {
        const current = access.pageSetup.current(index)
        if (!current) return { error: `setPageSetup: section ${index} does not exist.` }
        const resolved = resolvePageSetup(input, current)
        if ('error' in resolved) return { error: `setPageSetup: ${resolved.error}.` }
        if (!dryRun) {
          const error = access.pageSetup.set(index, resolved)
          if (error) return { error: `setPageSetup: ${error}.` }
        }
        plans.push(String(index))
      }
      return { plan: `page setup of section ${plans.join(', ')}` }
    }
    case 'insertSectionBreak': {
      const count = editor.state.doc.childCount
      const after = op.after
      const type = (op.type ?? 'nextPage') as SectionBreakType
      if (!isInt(after) || after < -1 || after >= count)
        return {
          error: `insertSectionBreak: "after" must be a block index from -1 to ${count - 1}.`,
        }
      if (!['nextPage', 'continuous', 'evenPage', 'oddPage'].includes(type))
        return {
          error: 'insertSectionBreak: "type" must be nextPage, continuous, evenPage or oddPage.',
        }
      if (!dryRun) {
        const error = access.pageSetup.insertBreak(type, after)
        if (error) return { error: `insertSectionBreak: ${error}.` }
      }
      return { plan: `${type} section break after block ${after}` }
    }
    case 'defineStyle': {
      const input = { ...op }
      delete input.op
      const resolved = resolveStyleDefinition(input, access.styles())
      if ('error' in resolved) return { error: `defineStyle: ${resolved.error}.` }
      if (!dryRun) {
        const error = access.defineStyle(resolved.value.upsert)
        if (error) return { error: `defineStyle: ${error}.` }
      }
      const { styleId } = resolved.value.upsert
      return { plan: `${resolved.value.existing ? 'change' : 'new'} style ${styleId}` }
    }
    case 'setHeaderFooter': {
      const kind = op.kind
      if (kind !== 'header' && kind !== 'footer')
        return { error: 'setHeaderFooter: "kind" must be header or footer.' }
      if (typeof op.text !== 'string')
        return { error: 'setHeaderFooter: "text" must be a string ("" empties it).' }
      const variant = (op.variant ?? 'default') as HfView
      if (!['default', 'first', 'even'].includes(variant))
        return { error: 'setHeaderFooter: "variant" must be default, first or even.' }
      const sections = access.headerFooter.sections()
      const section = op.section ?? 0
      if (!isInt(section) || section < 0 || section >= Math.max(1, sections))
        return {
          error: `setHeaderFooter: "section" must be 0 to ${Math.max(0, sections - 1)}.`,
        }
      if (!dryRun) {
        const current = access.headerFooter.get(section, kind, variant)
        const next = applyHfText(current, op.text.replace(/\\n/g, '\n'))
        if (!access.headerFooter.set(section, kind, variant, next))
          return { error: `setHeaderFooter: the ${kind} of section ${section} cannot be written.` }
        // a first-page header shows only with the section's different first page on
        const sectionNow = access.pageSetup.current(section)
        if (variant === 'first' && sectionNow && !sectionNow.titlePg) {
          const resolved = resolvePageSetup({ titlePg: true }, sectionNow)
          if (!('error' in resolved)) access.pageSetup.set(section, resolved)
        }
      }
      return { plan: `${variant === 'default' ? '' : `${variant}-page `}${kind} text` }
    }
    case 'setWatermark': {
      const input = { ...op }
      delete input.op
      if (input.text === undefined) input.text = null
      const resolved = resolveWatermark(input)
      if ('error' in resolved) return { error: `setWatermark: ${resolved.error}.` }
      if (!dryRun) access.watermark.set(resolved.spec as WatermarkSpec | null)
      return { plan: resolved.spec ? `watermark "${resolved.spec.text}"` : 'remove the watermark' }
    }
    case 'addComment': {
      const text = str(op.text).trim()
      if (!text) return { error: 'addComment: "text" is the comment.' }
      const anchor = resolveCommentAnchor(editor, {
        blockIndex: op.block,
        text: op.on,
        occurrence: op.occurrence,
      })
      if ('error' in anchor) return { error: `addComment: ${anchor.error}.` }
      if (!dryRun && !addCommentAt(access.review(), anchor, text, AI_AUTHOR))
        return { error: 'addComment: that range holds no text.' }
      return { plan: `comment on "${anchor.excerpt}"` }
    }
    case 'replyComment':
    case 'editComment':
    case 'resolveComment':
    case 'deleteComment': {
      const id = str(op.id)
      const review = access.review()
      const comment = review.comments.find((c) => c.id === id)
      if (!comment)
        return {
          error: `${name}: no comment "${id}". Comments: ${
            review.comments
              .filter((c) => !c.parentId)
              .map((c) => c.id)
              .join(', ') || 'none'
          }.`,
        }
      if (name === 'resolveComment') {
        const done = op.done ?? true
        if (typeof done !== 'boolean') return { error: 'resolveComment: "done" is true or false.' }
        if (!dryRun) resolveComment(review, comment.parentId ?? id, done)
        return { plan: `${done ? 'resolve' : 'reopen'} comment ${id}` }
      }
      if (name === 'deleteComment') {
        if (!dryRun) deleteComment(review, id)
        return { plan: `delete comment ${id}` }
      }
      const text = str(op.text).trim()
      if (!text) return { error: `${name}: "text" is required.` }
      if (name === 'editComment') {
        if (!dryRun) editComment(review, id, text)
        return { plan: `edit comment ${id}` }
      }
      if (!dryRun && !replyToComment(review, comment.parentId ?? id, text, AI_AUTHOR))
        return { error: `replyComment: comment ${id} has lost its place in the text.` }
      return { plan: `reply to comment ${id}` }
    }
    case 'acceptChanges':
    case 'rejectChanges': {
      const input = { ...op }
      delete input.op
      if (Object.keys(input).length === 0) input.all = true
      const selector = validateSelector(input)
      if ('error' in selector) return { error: `${name}: ${selector.error}.` }
      const mode = name === 'acceptChanges' ? 'accept' : 'reject'
      const review = access.review()
      const stories = {
        list: () => review.storyRevisions(),
        apply: (
          targets: Parameters<ReviewContext['applyStoryRevisions']>[0],
          m: 'accept' | 'reject',
          all?: boolean,
        ) => review.applyStoryRevisions(targets, m, all),
      }
      if (dryRun) {
        const entries = listRevisionEntries(editor.state.doc, review.storyRevisions())
        if (entries.length === 0) return { error: `${name}: the document has no tracked changes.` }
        return { plan: `${mode} tracked changes` }
      }
      const done = applyRevisionSelection(editor, selector, mode, stories)
      if ('error' in done) return { error: `${name}: ${done.error}.` }
      return { plan: `${mode} ${done.entries.length} tracked change(s)` }
    }
    case 'setTrackChanges': {
      if (typeof op.on !== 'boolean') return { error: 'setTrackChanges: "on" is true or false.' }
      if (!dryRun) {
        access.setTrackChanges(op.on)
        // later ops of the same list are recorded at once, before the app re-renders
        const storage = editor.storage.trackChanges as { enabled: boolean } | undefined
        if (storage) storage.enabled = op.on
      }
      return { plan: `Track Changes ${op.on ? 'on' : 'off'}` }
    }
    case 'insertNote':
    case 'editNote':
    case 'deleteNote':
      return noteOp(editor, access.review(), name, op, dryRun)
  }
  return { error: `unknown op "${name}"` }
}

function noteOp(
  editor: Editor,
  review: ReviewContext,
  name: string,
  op: Op,
  dryRun: boolean,
): AppOutcome {
  const kind = op.kind as NoteKind
  if (kind !== 'footnote' && kind !== 'endnote')
    return { error: `${name}: "kind" must be footnote or endnote.` }
  const list = kind === 'footnote' ? review.footnotes : review.endnotes
  const setList = kind === 'footnote' ? review.setFootnotes : review.setEndnotes
  if (name === 'insertNote') {
    const text = str(op.text).trim()
    if (!text) return { error: 'insertNote: "text" is the note.' }
    const at = noteInsertPos(
      editor.state.doc,
      op.block as number,
      typeof op.afterText === 'string' ? op.afterText : undefined,
    )
    if ('error' in at) return { error: `insertNote: ${at.error.replace(/; call.*$/, '')}.` }
    if (!dryRun) {
      const id = nextNoteId(list)
      setList((prev) => [...prev, { id, text, created: true }])
      const type = editor.schema.nodes.docNoteRef!
      const tr = editor.state.tr.insert(at.pos, type.create({ kind, id, num: 1 }))
      renumber(tr, kind)
      editor.view.dispatch(tr)
      review.setNotesDirty(true)
    }
    return { plan: `${kind} in block ${String(op.block)}` }
  }
  const id = str(op.id)
  const note = list.find((n) => n.id === id)
  if (!note)
    return {
      error: `${name}: no ${kind} "${id}". ${kind}s: ${list.map((n) => n.id).join(', ') || 'none'}.`,
    }
  if (name === 'deleteNote') {
    if (!dryRun) {
      setList((prev) => prev.filter((n) => n.id !== id))
      removeNoteRefs(editor, kind, id)
      const tr = editor.state.tr
      renumber(tr, kind)
      if (tr.docChanged) editor.view.dispatch(tr)
      review.setNotesDirty(true)
    }
    return { plan: `delete ${kind} ${id}` }
  }
  let next = note
  if (typeof op.text === 'string' && op.text.trim()) next = { ...note, text: op.text.trim() }
  else if (typeof op.find === 'string' && op.find && typeof op.replace === 'string') {
    const edited = editNoteText(note, op.find, op.replace)
    if (edited.count === 0) return { error: `editNote: "${op.find}" is not in ${kind} ${id}.` }
    next = edited.note
  } else return { error: 'editNote: give "text", or "find" and "replace".' }
  if (!dryRun) {
    setList((prev) => prev.map((n) => (n.id === id ? next : n)))
    review.setNotesDirty(true)
  }
  return { plan: `edit ${kind} ${id}` }
}

// ---------------------------------------------------------------- the context

/** what the context gains with the app's state: page setup, headers, comments, notes, changes */
export function appContextParts(
  editor: Editor,
  access: DocsAppAccess | null,
): {
  hf?: AiHfState
  sections?: ReturnType<AiPageSetupAccess['list']>
  comments?: ReviewContext['comments']
  extra: string[]
} {
  if (!access) return { extra: [] }
  const review = access.review()
  const extra: string[] = []
  const notes = buildNotesContext(editor.state.doc, review.footnotes, review.endnotes)
  if (notes) extra.push(notes)
  const pending = listRevisionEntries(editor.state.doc, review.storyRevisions())
  if (pending.length)
    extra.push(`Tracked changes: ${describePending(pending)} (read "revisions" for the list).`)
  extra.push(`Track Changes is ${access.trackChanges() ? 'on' : 'off'}.`)
  const watermark = access.watermark.current()
  if (watermark) extra.push(`Watermark: "${watermark}".`)
  return {
    hf: access.headerFooter.context() ?? undefined,
    sections: access.pageSetup.list(),
    comments: review.comments,
    extra,
  }
}

// ---------------------------------------------------------------- reads

const READ_BLOCKS_MAX = 60

/** the answer to a `read` reply */
export function readItems(editor: Editor, access: DocsAppAccess | null, items: unknown[]): string {
  const out: string[] = []
  for (const item of items) out.push(readItem(editor, access, item))
  return out.join('\n\n')
}

function readItem(editor: Editor, access: DocsAppAccess | null, item: unknown): string {
  const count = editor.state.doc.childCount
  const blocks =
    item && typeof item === 'object' && 'blocks' in item
      ? (item as { blocks: unknown }).blocks
      : null
  if (blocks) {
    const [start, end] = Array.isArray(blocks) ? blocks : [blocks, blocks]
    if (!isInt(start) || !isInt(end ?? start) || start < 0 || (end ?? start) < start)
      return `blocks: give [start, end] block indexes, 0 to ${count - 1}.`
    const last = Math.min(count - 1, end ?? start, start + READ_BLOCKS_MAX - 1)
    if (start >= count) return `blocks: the document has ${count} blocks (0 to ${count - 1}).`
    const html = serializeRangeToHtml(editor, start, last)
    const more = last < (end ?? start) ? ` (read stops at ${last}: ask again for the rest)` : ''
    return `Blocks ${start}-${last}${more}:\n${html}`
  }
  const what = typeof item === 'string' ? item.toLowerCase() : ''
  if (!access && what) return `${what}: not available in this editor.`
  switch (what) {
    case 'comments':
      return buildCommentsContext(editor, access!.review().comments, true)
    case 'notes': {
      const review = access!.review()
      return (
        buildNotesContext(editor.state.doc, review.footnotes, review.endnotes) ||
        'The document has no footnotes or endnotes.'
      )
    }
    case 'headers':
    case 'footers':
    case 'headers and footers': {
      const hf = access!.headerFooter
      const lines: string[] = []
      for (let si = 0; si < Math.max(1, hf.sections()); si++)
        for (const kind of ['header', 'footer'] as const)
          for (const variant of ['default', 'first', 'even'] as const) {
            const value = hf.get(si, kind, variant)
            if (!value) continue
            const text = hfEditText(value)
            if (variant !== 'default' && !text) continue
            lines.push(
              `section ${si} ${variant} ${kind}: ${text ? JSON.stringify(text) : '(empty)'}`,
            )
          }
      return lines.length ? `Headers and footers:\n${lines.join('\n')}` : 'No headers or footers.'
    }
    case 'revisions': {
      const entries = listRevisionEntries(editor.state.doc, access!.review().storyRevisions())
      if (entries.length === 0) return 'The document has no tracked changes.'
      return `Tracked changes:\n${entries
        .map(
          (e) =>
            `${e.id} ${e.type} by ${e.author}${e.date ? ` (${e.date})` : ''}${
              e.blockIndex != null
                ? ` in block ${e.blockIndex}`
                : e.story
                  ? ' outside the body'
                  : ''
            }: ${JSON.stringify(e.text ?? '')}`,
        )
        .join('\n')}`
    }
    case 'styles':
      return `Styles:\n${describeStyles(access!.styles())}`
  }
  return `Unknown read item ${JSON.stringify(item)}: use {"blocks":[start,end]}, "comments", "notes", "headers", "revisions" or "styles".`
}
