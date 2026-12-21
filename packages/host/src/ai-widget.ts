/**
 * The AI bridge through Workshop variables, for an AIP Logic function run
 * outside the editor (by a Workshop button, an automation, another widget):
 *
 * - changing `aiContextRequest` publishes the open document's state in
 *   `aiContext` (event aiContextReady): the function's `context` input;
 * - a response written to `aiRequest` (the function's output, as JSON) is
 *   checked against the document and shown in the AI panel for the user to
 *   apply or discard; with `aiAutoApply` it is applied straight away;
 * - `aiResult` then says what became of it (event aiFinished):
 *   {"status": "applied" | "discarded" | "refused" | "answered", "plan": [...],
 *    "errors": [...], "summary"?, "question"?, "text"?}.
 */
import { acceptProposal, getAiEditor, offerAiOutcome, outcomeOfResponse, type AiCheck } from './ai'
import type { WidgetBridge } from './widget'

type Status = 'applied' | 'discarded' | 'refused' | 'answered'

function result(status: Status, check?: Partial<AiCheck>, extra: Record<string, unknown> = {}) {
  return JSON.stringify({ status, plan: check?.plan ?? [], errors: check?.errors ?? [], ...extra })
}

export function connectAiWidget(bridge: WidgetBridge): void {
  let lastContext = bridge.values.aiContextRequest
  let lastRequest = bridge.values.aiRequest
  let seen = false

  const finish = (text: string) => bridge.emit('aiFinished', { aiResult: text })

  async function publishContext(): Promise<void> {
    const editor = getAiEditor()
    if (!editor) return
    const context = await editor.context().catch((error: unknown) => {
      const why = error instanceof Error ? error.message : String(error)
      return JSON.stringify({ error: `The document could not be read: ${why}` })
    })
    bridge.emit('aiContextReady', { aiContext: context })
  }

  async function carryOut(raw: string): Promise<void> {
    const editor = getAiEditor()
    if (!editor) {
      finish(result('refused', { errors: ['No document is open.'] }))
      return
    }
    const outcome = await outcomeOfResponse(editor, raw)
    if (outcome.type === 'error') {
      finish(result('refused', { errors: [outcome.message] }))
      return
    }
    if (outcome.type === 'proposal' && bridge.values.aiAutoApply === true) {
      const check = await acceptProposal(editor, outcome)
      finish(result(check.ok ? 'applied' : 'refused', check, { summary: outcome.summary }))
      return
    }
    const shown = offerAiOutcome({
      outcome,
      settle: (check) =>
        finish(
          result(check.discarded ? 'discarded' : check.ok ? 'applied' : 'refused', check, {
            ...(outcome.type === 'proposal' ? { summary: outcome.summary } : {}),
          }),
        ),
    })
    if (outcome.type !== 'proposal') {
      finish(
        result(
          'answered',
          undefined,
          outcome.type === 'clarify' ? { question: outcome.question } : { text: outcome.text },
        ),
      )
      return
    }
    if (!shown)
      finish(
        result('refused', { errors: ['The AI panel is not available to review the changes.'] }),
      )
  }

  bridge.onParameters((values) => {
    // the first values Workshop sends are the variables' current values, not requests
    if (!seen) {
      seen = true
      lastContext = values.aiContextRequest
      lastRequest = values.aiRequest
      return
    }
    if (values.aiContextRequest !== lastContext) {
      lastContext = values.aiContextRequest
      void publishContext()
    }
    if (values.aiRequest !== lastRequest) {
      lastRequest = values.aiRequest
      if (typeof values.aiRequest === 'string' && values.aiRequest.trim())
        void carryOut(values.aiRequest)
    }
  })
}
