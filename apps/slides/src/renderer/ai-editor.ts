/**
 * PowerPoint as the AI bridge drives it (@genoffice/host/ai): the deck's
 * state from the main process (main/ai-context.ts), the op vocabulary of
 * @genoffice/pptx-ops, and its transactions' dry run and apply.
 *
 * Besides the deck ops there is one bridge op, `insertSlidesFromHtml`, which
 * makes slides from a page written as slides (docs/ai-html.md). A list that
 * mixes the two runs as groups in order: deck ops in transactions of at most
 * 50, each HTML op on its own, all of it one undo step.
 */
import type { AiCheck, AiEditor } from '@genoffice/host/ai'
import { opSignatureIndex } from '@genoffice/pptx-ops/op-docs'
import type { RenderSlide } from '@genoffice/pptx-render'
import type { ApplyTxnResult } from '../shared/ipc'

const TXN_MAX = 50
const HTML_OP = 'insertSlidesFromHtml'

type Op = Record<string, unknown>
type Group = { html: Op } | { ops: Op[]; start: number }

/** ops in the order they run: deck ops batched, each HTML op alone */
export function groupOps(ops: readonly Op[]): Group[] {
  const groups: Group[] = []
  ops.forEach((op, index) => {
    if (op.op === HTML_OP) {
      groups.push({ html: op })
      return
    }
    const last = groups[groups.length - 1]
    if (last && 'ops' in last && last.ops.length < TXN_MAX) last.ops.push(op)
    else groups.push({ ops: [op], start: index })
  })
  return groups
}

const GUIDE_PREFACE = `# PowerPoint ops

Reply with {"type":"edit","summary":"…","ops":[…]}; each op is {"op":"<name>", …fields}.
Ops run in order as one undo step; if any op is refused nothing changes.

Addressing: \`target:{slide, el}\`. \`slide\` is the slide's \`id\` from the context
("s_<n>", durable) or its 0-based \`index\`; prefer ids when the batch adds, deletes or
moves slides. \`el\` is an element \`id\` from the context. A child of a group takes
\`group:"<group id>"\` beside the target.

Units: geometry is EMU (the context gives the slide size and emuPerPx; 1 pt = 12700 EMU).
Font sizes are points; colors "#RRGGBB"; angles degrees unless the field says otherwise.
"selectedElements" and "currentSlide" say what the user is looking at: "this", "it" and
"here" usually mean them.

"colorsInUse" lists the deck's colours with their families and where they are. To change a
colour everywhere ("make the green boxes purple"), use one recolor op, not a setFill per
element: {"op":"recolor","from":"green","to":"#7F00FF","in":["fill","line"]}.

To restyle or rewrite existing slides, use the ops below on the elements in the context.
To add whole new slides with designed content, use the bridge op:

insertSlidesFromHtml {after:<slide index, -1 for first>, html:"<!doctype html>…"}
  One <section data-slide> per slide, 1280px wide by the deck's height in px (cy/emuPerPx).
  Text, shapes, tables, pictures (data: URLs) and CSS (fills, gradients, borders, shadows)
  become native, editable slide objects. Write layout with absolute positions or flex/grid;
  keep text in real text elements. Speaker notes: <aside class="notes"><p>…</p></aside> in the section.

The deck ops, one signature line each (fields beside target; ? marks optional):
`

let guideText = ''

function failuresOf(result: ApplyTxnResult | null, offset: number, what: string): string[] {
  if (!result) return [`${what}: the deck could not be reached.`]
  return (result.failures ?? []).map((f) => `op ${offset + f.index + 1}: ${f.error}`)
}

export interface SlidesAiHost {
  /** changes whenever the deck does */
  revision(): number
  current(): number
  selection(): string[]
  /** show the deck the main process now holds */
  applyDeck(slides: RenderSlide[], goTo?: number): void
}

export function createSlidesAiEditor(host: SlidesAiHost): AiEditor {
  const api = () => window.slidesApi

  const run = async (raw: unknown[], dryRun: boolean): Promise<AiCheck & { changed: boolean }> => {
    const ops = raw as Op[]
    let changed = false
    const plan: string[] = []
    const errors: string[] = []
    let slides: RenderSlide[] | undefined
    let index = 0
    for (const group of groupOps(ops)) {
      if ('html' in group) {
        const at = index++
        const html = typeof group.html.html === 'string' ? group.html.html : ''
        if (!html.trim()) {
          errors.push(`op ${at + 1} (${HTML_OP}): "html" must be a page of <section data-slide>.`)
          continue
        }
        const after = group.html.after
        const result = await api().aiInsertHtml({
          html,
          ...(typeof after === 'number' ? { after } : {}),
          dryRun,
        })
        const failed = failuresOf(result, at, HTML_OP).map((e) =>
          e.replace(/^op \d+/, `op ${at + 1} (${HTML_OP})`),
        )
        errors.push(...failed)
        plan.push(...(result?.plan ?? []))
        if (result?.applied) changed = true
        if (result?.slides) slides = result.slides
      } else {
        index += group.ops.length
        const result = await api().applyTxn({ ops: group.ops, dryRun })
        errors.push(...failuresOf(result, group.start, 'transaction'))
        if (result && !dryRun && !result.applied && !result.failures?.length)
          errors.push(`ops ${group.start + 1}–${group.start + group.ops.length}: not applied.`)
        plan.push(
          ...(result?.plan ??
            result?.records?.map((r) => (r.target ? `${r.op} ${r.target}` : r.op)) ??
            []),
        )
        if (result?.applied) changed = true
        if (result?.slides) slides = result.slides
      }
      // a failed group stops the run: later groups were planned against its result
      if (errors.length && !dryRun) break
    }
    if (slides) host.applyDeck(slides, Math.min(host.current(), slides.length - 1))
    return { ok: errors.length === 0, plan, errors, changed }
  }

  return {
    app: 'powerpoint',
    revision: () => host.revision(),
    context: async () => {
      const text = await api().aiContext({ current: host.current(), selection: host.selection() })
      if (text == null) throw new Error('no presentation is open')
      return text
    },
    guide: () => (guideText ||= GUIDE_PREFACE + opSignatureIndex()),
    check: async (ops) => {
      const { changed: _, ...check } = await run(ops, true)
      return check
    },
    apply: async (ops) => {
      await api().beginHistoryBatch()
      let result: AiCheck & { changed: boolean }
      try {
        result = await run(ops, false)
      } finally {
        await api().endHistoryBatch()
      }
      if (!result.ok && result.changed) {
        // put back what the earlier groups changed: the batch is one undo step
        const restored = await api().undo()
        if (restored) host.applyDeck(restored, Math.min(host.current(), restored.length - 1))
      }
      const { changed: _, ...outcome } = result
      return outcome
    },
  }
}
