/**
 * The AI bridge: a request in the user's words, and the open document's
 * state, go to an AIP Logic function; what comes back is a structured
 * response the editor carries out with its own operations.
 *
 *   editor ──context──▶ AIP Logic function ──response──▶ editor
 *
 * The function gets one call per turn (see AiFunctionInput) and answers with
 * one of three things (AiResponse):
 *
 * - `edit`: a summary for the user and a list of ops in the editor's own
 *   vocabulary (the `guide` it was sent lists them). The editor checks every
 *   op without changing anything; ops it refuses go back to the function once,
 *   with the reasons, for a corrected list. The user then sees the summary and
 *   the planned changes and applies them (one undo step) or discards them.
 * - `clarify`: a question for the user, when the request could mean more than
 *   one thing. The answer goes back with the conversation so far.
 * - `answer`: a reply in words, when the user asked about the document rather
 *   than for a change to it.
 * - `read`: more of the document before deciding (the context abridges long
 *   documents): the editor answers with what was asked for and the function is
 *   called again with it added to the context, up to MAX_READS times a turn.
 *
 * A document that changed while the function was working is checked again
 * before anything is applied (see acceptProposal).
 *
 * The function's output may be the response object, or a string holding it as
 * JSON (an AIP Logic struct field can hold the ops as a JSON string, since
 * each op has its own shape).
 */

export type AiApp = 'word' | 'excel' | 'powerpoint'

/** one earlier message of the conversation */
export interface AiTurn {
  role: 'user' | 'assistant'
  text: string
}

/** what the AIP Logic function is called with (its parameter names) */
export interface AiFunctionInput {
  /** which editor: word, excel or powerpoint */
  app: AiApp
  /** the user's request, in their words */
  request: string
  /** the open document's state, for this editor (see each editor's guide) */
  context: string
  /** the editor's op reference; '' when the function holds its own copy */
  guide: string
  /** earlier turns of this conversation as a JSON array of {role, text}; '[]' for none */
  history: string
  /** '' normally; why the previous reply could not be used, when asking again */
  feedback: string
}

export type AiResponse =
  | { type: 'edit'; summary: string; ops: unknown[] }
  | { type: 'clarify'; question: string }
  | { type: 'answer'; text: string }
  | { type: 'read'; items: unknown[] }

/** how an editor's ops fared when checked or applied */
export interface AiCheck {
  ok: boolean
  /** one line per planned change, for the user */
  plan: string[]
  /** why ops were refused, for the function (each names the op) */
  errors: string[]
}

/** an open editor, as the bridge drives it */
export interface AiEditor {
  readonly app: AiApp
  /** changes whenever the document does */
  revision(): number
  /** the document's state for the function (selection first, then a skeleton) */
  context(): Promise<string>
  /** the op reference: what ops exist and how each is shaped */
  guide(): string
  /** validate and plan the ops; nothing changes */
  check(ops: unknown[]): Promise<AiCheck>
  /** carry the ops out as one undo step */
  apply(ops: unknown[]): Promise<AiCheck>
  /**
   * what a `read` reply asks for, in full (each item in the editor's own
   * terms, which its guide describes); absent when the context is all there is
   */
  read?(items: unknown[]): Promise<string>
}

/** the way to the AIP Logic function */
export interface AiTransport {
  run(input: AiFunctionInput): Promise<unknown>
}

// ── the response ─────────────────────────────────────────────────────────

const FENCE = /^\s*```(?:json)?\s*([\s\S]*?)\s*```\s*$/

function fromJsonText(value: unknown): unknown {
  if (typeof value !== 'string') return value
  const text = (FENCE.exec(value)?.[1] ?? value).trim()
  if (!text.startsWith('{') && !text.startsWith('[')) return value
  try {
    return JSON.parse(text)
  } catch {
    return value
  }
}

const str = (value: unknown): string => (typeof value === 'string' ? value.trim() : '')

/**
 * The function's output as a response. Accepts the object itself, a JSON
 * string of it (fenced or not), Foundry's `{value: …}` wrapper, and ops given
 * as a JSON string.
 */
export function parseAiResponse(
  raw: unknown,
): { ok: true; response: AiResponse } | { ok: false; error: string } {
  let value = fromJsonText(raw)
  if (value && typeof value === 'object' && !Array.isArray(value) && 'value' in value) {
    const keys = Object.keys(value)
    if (keys.length === 1) value = fromJsonText((value as { value: unknown }).value)
  }
  if (Array.isArray(value)) value = { type: 'edit', summary: '', ops: value }
  if (!value || typeof value !== 'object')
    return typeof value === 'string' && value.trim()
      ? { ok: true, response: { type: 'answer', text: value.trim() } }
      : { ok: false, error: 'The reply was empty.' }
  const o = value as Record<string, unknown>
  const type =
    str(o.type).toLowerCase() || (o.ops != null ? 'edit' : o.question ? 'clarify' : 'answer')
  if (type === 'clarify') {
    const question = str(o.question) || str(o.text)
    return question
      ? { ok: true, response: { type: 'clarify', question } }
      : { ok: false, error: 'A "clarify" reply needs a "question".' }
  }
  if (type === 'answer') {
    const text = str(o.text) || str(o.answer) || str(o.summary)
    return text
      ? { ok: true, response: { type: 'answer', text } }
      : { ok: false, error: 'An "answer" reply needs a "text".' }
  }
  if (type === 'read') {
    const items = fromJsonText(o.items ?? o.read)
    const list = Array.isArray(items) ? items : items != null ? [items] : []
    return list.length
      ? { ok: true, response: { type: 'read', items: list } }
      : { ok: false, error: 'A "read" reply needs "items": what to read.' }
  }
  if (type === 'edit') {
    const ops = fromJsonText(o.ops)
    if (!Array.isArray(ops) || ops.length === 0)
      return { ok: false, error: 'An "edit" reply needs "ops": a non-empty JSON array of ops.' }
    if (!ops.every((op) => op && typeof op === 'object' && !Array.isArray(op)))
      return { ok: false, error: 'Every entry of "ops" must be an object with an "op" field.' }
    return { ok: true, response: { type: 'edit', summary: str(o.summary), ops } }
  }
  return {
    ok: false,
    error: `Unknown reply type "${type}": use "edit", "clarify", "answer" or "read".`,
  }
}

// ── a turn ───────────────────────────────────────────────────────────────

/** ops the editor accepted, waiting for the user */
export interface AiProposal {
  type: 'proposal'
  summary: string
  ops: unknown[]
  plan: string[]
  /** the document's revision the ops were checked against */
  revision: number
}

export type AiOutcome =
  | AiProposal
  | { type: 'clarify'; question: string }
  | { type: 'answer'; text: string }
  | { type: 'error'; message: string }

export interface AiTurnOptions {
  /** earlier turns of this conversation */
  history?: readonly AiTurn[]
  /** send the op reference with the request (default true) */
  sendGuide?: boolean
}

const message = (error: unknown) => (error instanceof Error ? error.message : String(error))

/** reads a turn may make before it has to edit, ask or answer */
export const MAX_READS = 4

/**
 * One turn: the request and the document's state to the function, and its
 * reply checked against the document. A reply that cannot be used goes back
 * once, with the reasons.
 */
export async function runAiTurn(
  editor: AiEditor,
  transport: AiTransport,
  request: string,
  options: AiTurnOptions = {},
): Promise<AiOutcome> {
  const revision = editor.revision()
  let context: string
  try {
    context = await editor.context()
  } catch (error) {
    return { type: 'error', message: `The document could not be read: ${message(error)}` }
  }
  const input: AiFunctionInput = {
    app: editor.app,
    request,
    context,
    guide: options.sendGuide === false ? '' : editor.guide(),
    history: JSON.stringify(options.history ?? []),
    feedback: '',
  }
  let problem = ''
  let reads = 0
  for (let attempt = 0; attempt < 2; attempt++) {
    let raw: unknown
    try {
      raw = await transport.run(input)
    } catch (error) {
      return { type: 'error', message: `The AI function failed: ${message(error)}` }
    }
    const parsed = parseAiResponse(raw)
    if (!parsed.ok) {
      problem = parsed.error
      input.feedback = `Your previous reply could not be used: ${parsed.error} Reply again with a valid response.`
      continue
    }
    const response = parsed.response
    if (response.type === 'read') {
      // a read is not a mistake: it does not use up the corrective attempt
      attempt--
      if (!editor.read || reads >= MAX_READS) {
        attempt++
        problem = editor.read
          ? `it asked to read more than ${MAX_READS} times`
          : 'this editor has nothing more to read'
        input.feedback = editor.read
          ? `You have read ${MAX_READS} times this turn: reply now with "edit", "clarify" or "answer".`
          : 'There is nothing more to read: the context is the whole document. Reply with "edit", "clarify" or "answer".'
        continue
      }
      reads++
      let text: string
      try {
        text = await editor.read(response.items)
      } catch (error) {
        text = `That could not be read: ${message(error)}`
      }
      input.context = `${input.context}\n\nRead ${reads} (${JSON.stringify(response.items)}):\n${text}`
      input.feedback = ''
      continue
    }
    if (response.type !== 'edit') return response
    const check = await editor
      .check(response.ops)
      .catch((error): AiCheck => ({ ok: false, plan: [], errors: [message(error)] }))
    if (check.ok)
      return {
        type: 'proposal',
        summary: response.summary,
        ops: response.ops,
        plan: check.plan,
        revision,
      }
    problem = check.errors.join(' ')
    input.feedback =
      `Your previous ops were refused and nothing was changed. Fix them and reply again.\n` +
      `Previous ops: ${JSON.stringify(response.ops)}\nErrors:\n${check.errors.join('\n')}`
  }
  return {
    type: 'error',
    message: `The AI's reply could not be carried out: ${problem}`,
  }
}

/**
 * Carry out a proposal. A document that changed since the ops were checked
 * has them checked again first: ops that no longer fit are not applied.
 */
export async function acceptProposal(editor: AiEditor, proposal: AiProposal): Promise<AiCheck> {
  if (editor.revision() !== proposal.revision) {
    const again = await editor.check(proposal.ops)
    if (!again.ok)
      return {
        ok: false,
        plan: [],
        errors: [
          'The document changed since these changes were planned, and they no longer fit.',
          ...again.errors,
        ],
      }
  }
  return editor.apply(proposal.ops)
}

// ── the open editor ──────────────────────────────────────────────────────

let current: AiEditor | null = null
const editorListeners = new Set<(editor: AiEditor | null) => void>()

/** the editor on this page registers itself once it can be driven (null when it no longer can) */
export function setAiEditor(editor: AiEditor | null): void {
  current = editor
  for (const listener of editorListeners) listener(editor)
}

export function getAiEditor(): AiEditor | null {
  return current
}

export function onAiEditor(listener: (editor: AiEditor | null) => void): () => void {
  editorListeners.add(listener)
  return () => editorListeners.delete(listener)
}

// ── a transport for tests and local use ──────────────────────────────────

declare global {
  interface Window {
    /**
     * A stand-in for the AIP Logic function, for tests and local trials: the
     * page answers with it when no Foundry function is set up.
     */
    __GENOFFICE_AI__?: (input: AiFunctionInput) => unknown
  }
}

/** the page's stand-in function, when one is installed */
export function pageAiTransport(): AiTransport | null {
  if (typeof window === 'undefined' || typeof window.__GENOFFICE_AI__ !== 'function') return null
  return { run: async (input) => window.__GENOFFICE_AI__!(input) }
}

// ── outcomes from elsewhere (a Workshop variable) ────────────────────────

/** an outcome for the user to review, and what to report once they decide */
export interface OfferedOutcome {
  outcome: AiOutcome
  /** called with what became of it (applied, discarded, refused) */
  settle?: (result: AiCheck & { discarded?: boolean }) => void
}

const offerListeners = new Set<(offer: OfferedOutcome) => void>()

/** show an outcome in the AI panel (it opens to show it); false when no panel listens */
export function offerAiOutcome(offer: OfferedOutcome): boolean {
  for (const listener of offerListeners) listener(offer)
  return offerListeners.size > 0
}

export function onAiOutcomeOffered(listener: (offer: OfferedOutcome) => void): () => void {
  offerListeners.add(listener)
  return () => offerListeners.delete(listener)
}

/**
 * A response that arrived ready made (from a function run outside the editor)
 * checked against the document, as runAiTurn checks the function's reply.
 */
export async function outcomeOfResponse(editor: AiEditor, raw: unknown): Promise<AiOutcome> {
  const parsed = parseAiResponse(raw)
  if (!parsed.ok) return { type: 'error', message: parsed.error }
  const response = parsed.response
  if (response.type === 'read')
    return {
      type: 'error',
      message:
        'The reply asks to read more of the document, which only a call from the editor can answer: run the function from Ask AI.',
    }
  if (response.type !== 'edit') return response
  const revision = editor.revision()
  const check = await editor
    .check(response.ops)
    .catch((error): AiCheck => ({ ok: false, plan: [], errors: [message(error)] }))
  return check.ok
    ? { type: 'proposal', summary: response.summary, ops: response.ops, plan: check.plan, revision }
    : { type: 'error', message: check.errors.join('\n') }
}
