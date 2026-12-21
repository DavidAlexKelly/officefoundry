import { useEffect, useRef, useState, type KeyboardEvent } from 'react'
import { getHost } from '@genoffice/host'
import {
  acceptProposal,
  getAiEditor,
  onAiEditor,
  onAiOutcomeOffered,
  pageAiTransport,
  runAiTurn,
  type AiCheck,
  type AiEditor,
  type AiProposal,
  type AiTransport,
  type AiTurn,
  type OfferedOutcome,
} from '@genoffice/host/ai'
import { aiStrings } from './i18n/strings-ai'

/**
 * The Ask AI panel: the user's request goes to the AI function with the open
 * document's state (see @genoffice/host/ai); what comes back is shown here —
 * planned changes to apply or discard, a question to answer, or a reply.
 * Each editor renders it once and opens it with openAiAssistant().
 */

const S = aiStrings.en
const OPEN_EVENT = 'genoffice:ai-open'

/** open the panel (ribbon buttons and commands call this) */
export function openAiAssistant(): void {
  window.dispatchEvent(new CustomEvent(OPEN_EVENT))
}

/** the AI function this page reaches, if any */
export function aiTransport(): AiTransport | null {
  return getHost().ai ?? pageAiTransport()
}

type Entry =
  | { kind: 'user'; text: string }
  | { kind: 'answer'; text: string }
  | { kind: 'clarify'; text: string }
  | { kind: 'error'; text: string }
  | {
      kind: 'proposal'
      proposal: AiProposal
      status: 'pending' | 'working' | 'applied' | 'discarded' | 'failed'
      error?: string
      settle?: OfferedOutcome['settle']
    }

/** the conversation as the function reads it back */
function historyOf(entries: readonly Entry[]): AiTurn[] {
  const turns: AiTurn[] = []
  for (const e of entries) {
    if (e.kind === 'user') turns.push({ role: 'user', text: e.text })
    else if (e.kind === 'answer' || e.kind === 'clarify')
      turns.push({ role: 'assistant', text: e.text })
    else if (e.kind === 'proposal')
      turns.push({
        role: 'assistant',
        text: `${e.proposal.summary || 'Proposed changes'} (${e.status === 'applied' ? 'applied' : e.status === 'discarded' ? 'discarded by the user' : 'not applied'})`,
      })
  }
  return turns
}

function countLabel(n: number): string {
  return n === 1 ? S.aiOneChange : S.aiChanges.replace('{count}', String(n))
}

export function AiAssistant() {
  const [open, setOpen] = useState(false)
  const [entries, setEntries] = useState<Entry[]>([])
  const [draft, setDraft] = useState('')
  const [busy, setBusy] = useState(false)
  const [editor, setEditor] = useState<AiEditor | null>(() => getAiEditor())
  const inputRef = useRef<HTMLTextAreaElement>(null)
  const listRef = useRef<HTMLDivElement>(null)
  const entriesRef = useRef(entries)
  entriesRef.current = entries

  useEffect(() => onAiEditor(setEditor), [])
  useEffect(() => {
    const show = () => setOpen(true)
    window.addEventListener(OPEN_EVENT, show)
    return () => window.removeEventListener(OPEN_EVENT, show)
  }, [])
  // a response from outside the editor (a Workshop variable) is reviewed here
  useEffect(
    () =>
      onAiOutcomeOffered(({ outcome, settle }) => {
        setOpen(true)
        setEntries((list) => [
          ...list,
          outcome.type === 'proposal'
            ? { kind: 'proposal', proposal: outcome, status: 'pending', settle }
            : outcome.type === 'clarify'
              ? { kind: 'clarify', text: outcome.question }
              : outcome.type === 'answer'
                ? { kind: 'answer', text: outcome.text }
                : { kind: 'error', text: outcome.message },
        ])
      }),
    [],
  )
  useEffect(() => {
    if (open) inputRef.current?.focus()
  }, [open])
  useEffect(() => {
    const list = listRef.current
    if (list) list.scrollTop = list.scrollHeight
  }, [entries, busy])

  const transport = aiTransport()

  async function send(): Promise<void> {
    const request = draft.trim()
    if (!request || busy || !editor || !transport) return
    const history = historyOf(entriesRef.current)
    setDraft('')
    setEntries((list) => [...list, { kind: 'user', text: request }])
    setBusy(true)
    try {
      const outcome = await runAiTurn(editor, transport, request, { history })
      setEntries((list) => [
        ...list,
        outcome.type === 'proposal'
          ? { kind: 'proposal', proposal: outcome, status: 'pending' }
          : outcome.type === 'clarify'
            ? { kind: 'clarify', text: outcome.question }
            : outcome.type === 'answer'
              ? { kind: 'answer', text: outcome.text }
              : { kind: 'error', text: outcome.message },
      ])
    } finally {
      setBusy(false)
    }
  }

  function update(index: number, patch: Partial<Extract<Entry, { kind: 'proposal' }>>): void {
    setEntries((list) =>
      list.map((e, i) => (i === index && e.kind === 'proposal' ? { ...e, ...patch } : e)),
    )
  }

  async function apply(index: number): Promise<void> {
    const entry = entriesRef.current[index]
    if (entry?.kind !== 'proposal' || !editor) return
    update(index, { status: 'working' })
    const check: AiCheck = await acceptProposal(editor, entry.proposal).catch((error) => ({
      ok: false,
      plan: [],
      errors: [error instanceof Error ? error.message : String(error)],
    }))
    entry.settle?.(check)
    update(
      index,
      check.ok ? { status: 'applied' } : { status: 'failed', error: check.errors.join('\n') },
    )
  }

  function discard(index: number): void {
    const entry = entriesRef.current[index]
    if (entry?.kind !== 'proposal') return
    entry.settle?.({ ok: false, plan: [], errors: [], discarded: true })
    update(index, { status: 'discarded' })
  }

  function onKeyDown(event: KeyboardEvent<HTMLTextAreaElement>): void {
    if (event.key === 'Enter' && !event.shiftKey && !event.nativeEvent.isComposing) {
      event.preventDefault()
      void send()
    } else if (event.key === 'Escape') {
      setOpen(false)
    }
  }

  if (!open) return null
  const blocked = !transport ? S.aiNotSetUp : !editor ? S.aiNoDocument : null
  return (
    <section className="ai-assistant" role="dialog" aria-label={S.aiTitle}>
      <header className="ai-assistant-head">
        <span className="ai-assistant-title">{S.aiTitle}</span>
        <button
          type="button"
          className="ai-assistant-link"
          onClick={() => setEntries([])}
          disabled={busy || entries.length === 0}
        >
          {S.aiNewChat}
        </button>
        <button
          type="button"
          className="ai-assistant-close"
          aria-label={S.aiClose}
          title={S.aiClose}
          onClick={() => setOpen(false)}
        >
          ×
        </button>
      </header>
      <div className="ai-assistant-list" ref={listRef} aria-live="polite">
        {entries.length === 0 && <p className="ai-assistant-hint">{blocked ?? S.aiIntro}</p>}
        {entries.map((entry, i) => {
          if (entry.kind === 'user')
            return (
              <p key={i} className="ai-msg ai-msg-user">
                {entry.text}
              </p>
            )
          if (entry.kind === 'answer' || entry.kind === 'clarify')
            return (
              <p key={i} className={`ai-msg ai-msg-${entry.kind}`}>
                {entry.text}
              </p>
            )
          if (entry.kind === 'error')
            return (
              <p key={i} className="ai-msg ai-msg-error" role="alert">
                {entry.text}
              </p>
            )
          const { proposal, status } = entry
          return (
            <div key={i} className="ai-proposal" data-status={status}>
              {proposal.summary && <p className="ai-proposal-summary">{proposal.summary}</p>}
              <details className="ai-proposal-plan">
                <summary>{countLabel(proposal.plan.length || proposal.ops.length)}</summary>
                <ul>
                  {proposal.plan.map((line, j) => (
                    <li key={j}>{line}</li>
                  ))}
                </ul>
              </details>
              {status === 'pending' || status === 'working' ? (
                <div className="ai-proposal-actions">
                  <button
                    type="button"
                    className="ai-btn ai-btn-primary"
                    disabled={status === 'working'}
                    onClick={() => void apply(i)}
                  >
                    {S.aiApply}
                  </button>
                  <button
                    type="button"
                    className="ai-btn"
                    disabled={status === 'working'}
                    onClick={() => discard(i)}
                  >
                    {S.aiDiscard}
                  </button>
                </div>
              ) : (
                <p className={`ai-proposal-status ai-proposal-${status}`}>
                  {status === 'applied'
                    ? S.aiApplied
                    : status === 'discarded'
                      ? S.aiDiscarded
                      : entry.error}
                </p>
              )}
            </div>
          )
        })}
        {busy && <p className="ai-msg ai-msg-busy">{S.aiThinking}</p>}
      </div>
      <div className="ai-assistant-compose">
        <textarea
          ref={inputRef}
          className="ai-assistant-input"
          rows={2}
          value={draft}
          placeholder={S.aiPlaceholder}
          disabled={!!blocked}
          onChange={(e) => setDraft(e.target.value)}
          onKeyDown={onKeyDown}
        />
        <button
          type="button"
          className="ai-btn ai-btn-primary"
          disabled={!!blocked || busy || !draft.trim()}
          onClick={() => void send()}
        >
          {S.aiSend}
        </button>
      </div>
    </section>
  )
}
