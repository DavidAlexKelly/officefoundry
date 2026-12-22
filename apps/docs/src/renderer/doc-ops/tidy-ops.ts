/**
 * Clean-up ops for the AI bridge, aimed at documents converted from PDFs and
 * web pages: `tidy` removes empty paragraphs, joins lines a conversion broke
 * mid-sentence and collapses doubled spaces; `makeConsistent` gives the
 * paragraphs that are meant to look alike one block's paragraph and character
 * formatting. Both build one transaction from the document alone, so a dry run
 * plans them in full.
 */
import type { Editor } from '@tiptap/core'
import type { Mark, Node as PmNode } from '@tiptap/pm/model'
import type { Transaction } from '@tiptap/pm/state'

type Op = Record<string, unknown>

export const TIDY_OPS: ReadonlySet<string> = new Set(['tidy', 'makeConsistent'])

export const TIDY_OPS_GUIDE = `Clean-up (documents converted from PDFs or web pages):

tidy {removeEmptyParagraphs?, joinBrokenLines?, collapseSpaces?, fromBlock?, toBlock?}
  With none of the three flags, does all three. removeEmptyParagraphs drops paragraphs
  with no text (never one holding a bookmark, a comment or a page break, nor the last
  block); joinBrokenLines joins a paragraph that stops mid-sentence to the next one when
  that one starts in lower case and looks the same (a hyphen at the break goes);
  collapseSpaces turns runs of spaces into one. fromBlock/toBlock narrow it.
makeConsistent {like, blocks?, include?}
  Gives blocks the look of block "like": the same paragraph formatting and the same font,
  size and colour. blocks: a list of indexes, default every block of the same kind and
  style as "like". include narrows what is copied: any of font, size, color, align,
  spacing, indent, lineSpacing (default all).`

const TEXT_TYPES = new Set(['docParagraph'])
const SENTENCE_END = /[.!?:;…"”'’)\]]\s*$/
const LOWER_START = /^\s*\p{Ll}/u

export interface TidyOutcome {
  error?: string
  plan?: string
}

const isInt = (v: unknown): v is number => Number.isInteger(v)

function rangeOf(op: Op, count: number, name: string): [number, number] | string {
  const from = op.fromBlock ?? 0
  const to = op.toBlock ?? count - 1
  if (!isInt(from) || !isInt(to) || from < 0 || to >= count || from > to)
    return `${name}: fromBlock and toBlock must be block indexes with 0 <= fromBlock <= toBlock <= ${count - 1}.`
  return [from, to]
}

/** top-level blocks with their positions, in a range */
function blocksIn(
  doc: PmNode,
  from: number,
  to: number,
): Array<{ node: PmNode; pos: number; index: number }> {
  const out: Array<{ node: PmNode; pos: number; index: number }> = []
  doc.forEach((node, pos, index) => {
    if (index >= from && index <= to) out.push({ node, pos, index })
  })
  return out
}

const keepsEmpty = (node: PmNode): boolean => {
  const a = node.attrs
  return !!(
    a.pageBreakBefore ||
    (Array.isArray(a.bookmarks) && a.bookmarks.length) ||
    (Array.isArray(a.hiddenBookmarks) && a.hiddenBookmarks.length) ||
    (Array.isArray(a.commentStarts) && a.commentStarts.length) ||
    (Array.isArray(a.commentEnds) && a.commentEnds.length)
  )
}

const isEmptyParagraph = (node: PmNode): boolean => {
  if (!TEXT_TYPES.has(node.type.name) || keepsEmpty(node)) return false
  let onlySpace = true
  node.forEach((child) => {
    if (!child.isText || (child.text ?? '').trim()) onlySpace = false
  })
  return onlySpace
}

const looksAlike = (a: PmNode, b: PmNode): boolean =>
  a.type === b.type &&
  (a.attrs.styleId ?? null) === (b.attrs.styleId ?? null) &&
  (a.attrs.align ?? null) === (b.attrs.align ?? null) &&
  (a.attrs.indentLeft ?? null) === (b.attrs.indentLeft ?? null)

function tidyOn(
  tr: Transaction,
  range: [number, number],
  want: { empty: boolean; join: boolean; spaces: boolean },
): { removed: number; joined: number; spaces: number } {
  let removed = 0
  let joined = 0
  let spaces = 0
  // last to first, so earlier positions hold while later blocks change
  const blocks = blocksIn(tr.doc, range[0], range[1]).reverse()
  if (want.spaces) {
    for (const { node, pos } of blocks) {
      node.descendants((child, offset) => {
        if (!child.isText) return true
        const text = child.text ?? ''
        const next = text.replace(/ {2,}/g, ' ')
        if (next === text) return false
        const at = tr.mapping.map(pos + 1 + offset)
        tr.replaceWith(at, at + text.length, tr.doc.type.schema.text(next, child.marks))
        spaces += text.length - next.length
        return false
      })
    }
  }
  if (want.join) {
    const live = blocksIn(tr.doc, range[0], range[1])
    // positions of `live` are in the document as it is now: map through later steps only
    const mapFrom = tr.steps.length
    const map = (pos: number) => tr.mapping.slice(mapFrom).map(pos)
    for (let i = live.length - 2; i >= 0; i--) {
      const a = live[i]!
      const b = live[i + 1]!
      if (!TEXT_TYPES.has(a.node.type.name) || !looksAlike(a.node, b.node)) continue
      const aText = a.node.textContent
      const bText = b.node.textContent
      if (!aText.trim() || !bText.trim() || SENTENCE_END.test(aText) || !LOWER_START.test(bText))
        continue
      const endOfA = map(a.pos + a.node.nodeSize - 1)
      if (/\p{L}-$/u.test(aText)) tr.delete(endOfA - 1, endOfA)
      else if (!/\s$/.test(aText)) tr.insertText(' ', endOfA)
      tr.join(map(a.pos + a.node.nodeSize))
      joined++
    }
  }
  if (want.empty) {
    const live = blocksIn(tr.doc, range[0], range[1]).reverse()
    const last = tr.doc.childCount - 1
    for (const { node, pos, index } of live) {
      if (index === last || !isEmptyParagraph(node)) continue
      // an empty paragraph between two tables keeps them two tables
      const before = index > 0 ? tr.doc.child(index - 1) : null
      const after = index < last ? tr.doc.child(index + 1) : null
      if (before?.type.name === 'docTable' && after?.type.name === 'docTable') continue
      tr.delete(pos, pos + node.nodeSize)
      removed++
    }
  }
  return { removed, joined, spaces }
}

// ---------------------------------------------------------------- makeConsistent

const PARA_FIELDS: Record<string, string[]> = {
  align: ['align'],
  spacing: ['spaceBefore', 'spaceAfter', 'spaceBeforeAuto', 'spaceAfterAuto', 'contextualSpacing'],
  indent: ['indentLeft', 'indentRight', 'indentFirstLine', 'indentFirstLineChars'],
  lineSpacing: ['lineSpacing', 'lineRule', 'lineRawTwips'],
}
const RUN_FIELDS: Record<string, string[]> = {
  font: ['font', 'fontAscii', 'eastAsiaFont', 'csFont'],
  size: ['sizeHalfPoints'],
  color: ['color', 'themeColor'],
}
const INCLUDES = [...Object.keys(PARA_FIELDS), ...Object.keys(RUN_FIELDS)]

/** the docTextStyle attrs most of the block's characters carry */
function dominantStyle(node: PmNode): Record<string, unknown> | null {
  const weight = new Map<string, { attrs: Record<string, unknown>; n: number }>()
  node.descendants((child) => {
    if (!child.isText) return true
    const mark = child.marks.find((m) => m.type.name === 'docTextStyle')
    const attrs = (mark?.attrs ?? {}) as Record<string, unknown>
    const key = JSON.stringify(
      Object.values(RUN_FIELDS)
        .flat()
        .map((k) => attrs[k] ?? null),
    )
    const entry = weight.get(key) ?? { attrs, n: 0 }
    entry.n += (child.text ?? '').length
    weight.set(key, entry)
    return false
  })
  let best: { attrs: Record<string, unknown>; n: number } | null = null
  for (const entry of weight.values()) if (!best || entry.n > best.n) best = entry
  return best?.attrs ?? null
}

function consistentOn(
  tr: Transaction,
  like: PmNode,
  targets: Array<{ node: PmNode; pos: number }>,
  include: Set<string>,
): number {
  const paraKeys = [...include].flatMap((k) => PARA_FIELDS[k] ?? [])
  const runKeys = [...include].flatMap((k) => RUN_FIELDS[k] ?? [])
  const model = dominantStyle(like)
  const markType = tr.doc.type.schema.marks.docTextStyle
  let changed = 0
  for (const { node, pos } of targets) {
    let touched = false
    if (paraKeys.length) {
      const attrs = { ...node.attrs }
      for (const k of paraKeys) if (k in like.attrs) attrs[k] = like.attrs[k]
      if (paraKeys.some((k) => attrs[k] !== node.attrs[k])) {
        tr.setNodeMarkup(
          pos,
          undefined,
          'aiChanged' in attrs ? { ...attrs, aiChanged: true } : attrs,
        )
        touched = true
      }
    }
    if (runKeys.length && model && markType) {
      node.descendants((child, offset) => {
        if (!child.isText) return true
        const mark = child.marks.find((m) => m.type.name === 'docTextStyle') as Mark | undefined
        const attrs: Record<string, unknown> = { ...(mark?.attrs ?? {}) }
        for (const k of runKeys) attrs[k] = model[k] ?? null
        if (runKeys.some((k) => (attrs[k] ?? null) !== (mark?.attrs[k] ?? null))) {
          const from = pos + 1 + offset
          tr.addMark(from, from + child.nodeSize, markType.create(attrs))
          touched = true
        }
        return false
      })
    }
    if (touched) changed++
  }
  return changed
}

// ---------------------------------------------------------------- running

export function runTidyOp(editor: Editor, op: Op, dryRun: boolean): TidyOutcome {
  const name = String(op.op)
  const doc = editor.state.doc
  const count = doc.childCount
  if (name === 'tidy') {
    for (const k of ['removeEmptyParagraphs', 'joinBrokenLines', 'collapseSpaces'])
      if (op[k] !== undefined && typeof op[k] !== 'boolean')
        return { error: `tidy: "${k}" must be true or false.` }
    const none =
      op.removeEmptyParagraphs === undefined &&
      op.joinBrokenLines === undefined &&
      op.collapseSpaces === undefined
    const want = {
      empty: none || op.removeEmptyParagraphs === true,
      join: none || op.joinBrokenLines === true,
      spaces: none || op.collapseSpaces === true,
    }
    const range = rangeOf(op, count, 'tidy')
    if (typeof range === 'string') return { error: range }
    const tr = editor.state.tr
    const done = tidyOn(tr, range, want)
    if (!tr.docChanged) return { error: 'tidy: there was nothing to tidy.' }
    if (!dryRun) editor.view.dispatch(tr)
    const parts = [
      want.empty ? `${done.removed} empty paragraph(s) removed` : '',
      want.join ? `${done.joined} broken line(s) joined` : '',
      want.spaces ? `${done.spaces} extra space(s) removed` : '',
    ].filter(Boolean)
    return { plan: `tidy: ${parts.join(', ')}` }
  }
  if (name === 'makeConsistent') {
    if (!isInt(op.like) || op.like < 0 || op.like >= count)
      return { error: `makeConsistent: "like" must be a block index from 0 to ${count - 1}.` }
    const like = doc.child(op.like)
    if (!like.isTextblock)
      return { error: `makeConsistent: block ${op.like} is not a paragraph or heading.` }
    const include = op.include === undefined ? INCLUDES : op.include
    if (
      !Array.isArray(include) ||
      include.length === 0 ||
      include.some((k) => !INCLUDES.includes(k as string))
    )
      return { error: `makeConsistent: "include" must list any of ${INCLUDES.join(', ')}.` }
    let indexes: number[]
    if (op.blocks === undefined) {
      indexes = []
      doc.forEach((node, _pos, index) => {
        if (
          index !== op.like &&
          node.type === like.type &&
          (node.attrs.styleId ?? null) === (like.attrs.styleId ?? null) &&
          (node.attrs.level ?? null) === (like.attrs.level ?? null) &&
          node.textContent.trim()
        )
          indexes.push(index)
      })
    } else if (
      Array.isArray(op.blocks) &&
      op.blocks.every((i) => isInt(i) && i >= 0 && i < count)
    ) {
      indexes = (op.blocks as number[]).filter((i) => i !== op.like)
    } else
      return { error: `makeConsistent: "blocks" must be block indexes from 0 to ${count - 1}.` }
    const targets: Array<{ node: PmNode; pos: number }> = []
    doc.forEach((node, pos, index) => {
      if (indexes.includes(index) && node.isTextblock) targets.push({ node, pos })
    })
    if (targets.length === 0)
      return { error: `makeConsistent: no other paragraph looks like block ${op.like}.` }
    const tr = editor.state.tr
    const changed = consistentOn(tr, like, targets, new Set(include as string[]))
    if (changed === 0)
      return { error: `makeConsistent: those blocks already look like block ${op.like}.` }
    if (!dryRun) editor.view.dispatch(tr)
    return { plan: `make ${changed} block(s) look like block ${op.like}` }
  }
  return { error: `unknown op "${name}"` }
}
