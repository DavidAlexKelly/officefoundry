import { afterEach, describe, expect, it, vi } from 'vitest'
import {
  acceptProposal,
  MAX_READS,
  offerAiOutcome,
  onAiOutcomeOffered,
  outcomeOfResponse,
  parseAiResponse,
  runAiTurn,
  setAiEditor,
  type AiCheck,
  type AiEditor,
  type AiFunctionInput,
} from '../src/ai'
import { connectAiWidget } from '../src/ai-widget'
import { createFoundryHost } from '../src/foundry'
import type { WidgetBridge } from '../src/widget'

/** an editor whose ops are {op:'ok'} (accepted) or anything else (refused) */
function fakeEditor(): AiEditor & { applied: unknown[][]; rev: number } {
  const check = (ops: unknown[]): AiCheck => {
    const bad = ops.findIndex((op) => (op as { op?: string }).op !== 'ok')
    return bad < 0
      ? { ok: true, plan: ops.map((_, i) => `change ${i + 1}`), errors: [] }
      : { ok: false, plan: [], errors: [`op ${bad + 1}: unknown op`] }
  }
  const editor = {
    app: 'word' as const,
    rev: 1,
    applied: [] as unknown[][],
    revision: () => editor.rev,
    context: async () => 'Document block list:\n[0] Hello',
    guide: () => 'GUIDE',
    check: async (ops: unknown[]) => check(ops),
    apply: async (ops: unknown[]) => {
      const result = check(ops)
      if (result.ok) {
        editor.applied.push(ops)
        editor.rev++
      }
      return result
    },
  }
  return editor
}

describe('parseAiResponse', () => {
  it('reads the response object, a JSON string of it and a fenced one', () => {
    const edit = { type: 'edit', summary: 'Bold it', ops: [{ op: 'ok' }] }
    for (const raw of [edit, JSON.stringify(edit), '```json\n' + JSON.stringify(edit) + '\n```'])
      expect(parseAiResponse(raw)).toEqual({ ok: true, response: edit })
  })

  it("unwraps Foundry's {value} and ops given as a JSON string", () => {
    const raw = { value: { type: 'edit', summary: 's', ops: JSON.stringify([{ op: 'ok' }]) } }
    expect(parseAiResponse(raw)).toEqual({
      ok: true,
      response: { type: 'edit', summary: 's', ops: [{ op: 'ok' }] },
    })
  })

  it('reads a bare array as ops, and plain text as an answer', () => {
    expect(parseAiResponse([{ op: 'ok' }])).toEqual({
      ok: true,
      response: { type: 'edit', summary: '', ops: [{ op: 'ok' }] },
    })
    expect(parseAiResponse('It has three headings.')).toEqual({
      ok: true,
      response: { type: 'answer', text: 'It has three headings.' },
    })
  })

  it('infers the type from the fields when none is given', () => {
    expect(parseAiResponse({ question: 'Which table?' })).toEqual({
      ok: true,
      response: { type: 'clarify', question: 'Which table?' },
    })
  })

  it('refuses an edit without ops, an empty reply and an unknown type', () => {
    expect(parseAiResponse({ type: 'edit', ops: [] }).ok).toBe(false)
    expect(parseAiResponse('').ok).toBe(false)
    expect(parseAiResponse({ type: 'dance' }).ok).toBe(false)
    expect(parseAiResponse({ type: 'edit', ops: [1] }).ok).toBe(false)
  })
})

describe('runAiTurn', () => {
  it('sends the request, context, guide and history, and returns checked ops', async () => {
    const editor = fakeEditor()
    const run = vi.fn(async () => ({ type: 'edit', summary: 'Done', ops: [{ op: 'ok' }] }))
    const outcome = await runAiTurn(editor, { run }, 'make it bold', {
      history: [{ role: 'user', text: 'hi' }],
    })
    expect(run).toHaveBeenCalledTimes(1)
    const input = (run.mock.calls[0] as unknown as [AiFunctionInput])[0]
    expect(input).toEqual({
      app: 'word',
      request: 'make it bold',
      context: 'Document block list:\n[0] Hello',
      guide: 'GUIDE',
      history: JSON.stringify([{ role: 'user', text: 'hi' }]),
      feedback: '',
    })
    expect(outcome).toEqual({
      type: 'proposal',
      summary: 'Done',
      ops: [{ op: 'ok' }],
      plan: ['change 1'],
      revision: 1,
    })
    expect(editor.applied).toEqual([])
  })

  it('asks once more with the reasons when the ops are refused', async () => {
    const editor = fakeEditor()
    const run = vi
      .fn()
      .mockResolvedValueOnce({ type: 'edit', summary: 's', ops: [{ op: 'nope' }] })
      .mockResolvedValueOnce({ type: 'edit', summary: 's', ops: [{ op: 'ok' }] })
    const outcome = await runAiTurn(editor, { run }, 'x', { sendGuide: false })
    expect(outcome.type).toBe('proposal')
    const second = (run.mock.calls[1] as [AiFunctionInput])[0]
    expect(second.guide).toBe('')
    expect(second.feedback).toContain('op 1: unknown op')
    expect(second.feedback).toContain('"op":"nope"')
  })

  it('gives up after the second refusal, and reports a failing function', async () => {
    const editor = fakeEditor()
    const run = vi.fn(async () => ({ type: 'edit', summary: 's', ops: [{ op: 'nope' }] }))
    const outcome = await runAiTurn(editor, { run }, 'x')
    expect(run).toHaveBeenCalledTimes(2)
    expect(outcome).toEqual({
      type: 'error',
      message: "The AI's reply could not be carried out: op 1: unknown op",
    })
    const broken = await runAiTurn(editor, { run: () => Promise.reject(new Error('503')) }, 'x')
    expect(broken).toEqual({ type: 'error', message: 'The AI function failed: 503' })
  })

  it('passes questions and answers straight through', async () => {
    const editor = fakeEditor()
    const asked = await runAiTurn(editor, { run: async () => ({ question: 'Which?' }) }, 'x')
    expect(asked).toEqual({ type: 'clarify', question: 'Which?' })
  })

  it('answers a read with what was asked for, then takes the edit', async () => {
    const editor = { ...fakeEditor(), read: vi.fn(async () => '[12] The full paragraph') }
    const inputs: AiFunctionInput[] = []
    const run = vi.fn(async (input: AiFunctionInput) => {
      inputs.push({ ...input })
      return inputs.length === 1
        ? { type: 'read', items: [{ blocks: [12, 12] }] }
        : { type: 'edit', summary: 's', ops: [{ op: 'ok' }] }
    })
    const outcome = await runAiTurn(editor, { run }, 'x')
    expect(outcome).toMatchObject({ type: 'proposal', ops: [{ op: 'ok' }] })
    expect(editor.read).toHaveBeenCalledWith([{ blocks: [12, 12] }])
    expect(inputs[1]!.context).toContain('Read 1 ([{"blocks":[12,12]}]):\n[12] The full paragraph')
    expect(inputs[1]!.feedback).toBe('')
  })

  it('reads at most MAX_READS times, and a read does not use up the corrective attempt', async () => {
    const editor = { ...fakeEditor(), read: vi.fn(async () => 'more') }
    let calls = 0
    const run = vi.fn(async () => {
      calls++
      if (calls === 1) return { type: 'edit', summary: 's', ops: [{ op: 'nope' }] }
      return { type: 'read', items: ['headers'] }
    })
    const outcome = await runAiTurn(editor, { run }, 'x')
    expect(editor.read).toHaveBeenCalledTimes(MAX_READS)
    expect(outcome).toMatchObject({ type: 'error' })
    expect((outcome as { message: string }).message).toContain(`more than ${MAX_READS} times`)
  })

  it('tells the function there is nothing more to read when the editor has no read', async () => {
    const editor = fakeEditor()
    const inputs: AiFunctionInput[] = []
    const run = vi.fn(async (input: AiFunctionInput) => {
      inputs.push({ ...input })
      return inputs.length === 1
        ? { type: 'read', items: ['all'] }
        : { type: 'answer', text: 'done' }
    })
    expect(await runAiTurn(editor, { run }, 'x')).toEqual({ type: 'answer', text: 'done' })
    expect(inputs[1]!.feedback).toContain('nothing more to read')
  })

  it('parses a read reply and refuses one with nothing to read', () => {
    expect(parseAiResponse({ type: 'read', items: [{ blocks: [1, 3] }] })).toEqual({
      ok: true,
      response: { type: 'read', items: [{ blocks: [1, 3] }] },
    })
    expect(parseAiResponse({ type: 'read' })).toMatchObject({ ok: false })
  })
})

describe('acceptProposal', () => {
  it('applies, and checks again when the document changed meanwhile', async () => {
    const editor = fakeEditor()
    const proposal = {
      type: 'proposal' as const,
      summary: '',
      ops: [{ op: 'ok' }],
      plan: [],
      revision: editor.rev,
    }
    const check = vi.spyOn(editor, 'check')
    expect((await acceptProposal(editor, proposal)).ok).toBe(true)
    expect(check).not.toHaveBeenCalled()
    // stale: the ops are checked again first, and refused ones are not applied
    const stale = { ...proposal, ops: [{ op: 'nope' }], revision: 0 }
    const result = await acceptProposal(editor, stale)
    expect(result.ok).toBe(false)
    expect(result.errors[0]).toMatch(/changed since/)
    expect(editor.applied).toHaveLength(1)
  })
})

describe('the Foundry transport', () => {
  afterEach(() => vi.unstubAllGlobals())

  const config = {
    baseUrl: '',
    ontology: 'ri.ontology.main.ontology.1',
    objectType: 'OfficeDocument',
    properties: { file: 'file', name: 'name' },
    saveVersionAction: 'save',
    createDocumentAction: 'create',
    getToken: async () => null,
  }

  it('is off without a function', () => {
    expect(createFoundryHost(config).ai).toBeUndefined()
  })

  it('executes the function as an ontology query and returns its value', async () => {
    const fetchMock = vi.fn(
      async () => new Response(JSON.stringify({ value: '{"type":"answer","text":"hi"}' })),
    )
    vi.stubGlobal('fetch', fetchMock)
    const host = createFoundryHost({
      ...config,
      aiFunction: 'officeAssistant',
      aiFunctionVersion: '1.2.0',
    })
    const input: AiFunctionInput = {
      app: 'excel',
      request: 'sum column B',
      context: '{}',
      guide: '',
      history: '[]',
      feedback: '',
    }
    expect(await host.ai!.run(input)).toBe('{"type":"answer","text":"hi"}')
    const [url, init] = fetchMock.mock.calls[0] as unknown as [string, RequestInit]
    expect(url).toBe(
      '/api/v2/ontologies/ri.ontology.main.ontology.1/queries/officeAssistant/execute?version=1.2.0',
    )
    expect(init.method).toBe('POST')
    expect(JSON.parse(String(init.body))).toEqual({ parameters: input })
  })
})

describe('the Workshop path', () => {
  afterEach(() => setAiEditor(null))

  function fakeBridge(values: Record<string, unknown>) {
    let listener: ((v: Record<string, unknown>) => void) | null = null
    const emitted: Array<[string, Record<string, unknown>]> = []
    const bridge = {
      values,
      onParameters: (l: (v: Record<string, unknown>) => void) => {
        listener = l
        return () => undefined
      },
      emit: (id: string, updates: Record<string, unknown>) => emitted.push([id, updates]),
    } as unknown as WidgetBridge
    const send = (next: Record<string, unknown>) => {
      Object.assign(values, next)
      listener!({ ...values })
    }
    return { bridge, emitted, send }
  }

  it('ignores the first values, publishes the context on request, and applies when asked to', async () => {
    const editor = fakeEditor()
    setAiEditor(editor)
    const { bridge, emitted, send } = fakeBridge({ aiContextRequest: 0, aiRequest: 'old' })
    connectAiWidget(bridge)
    send({}) // Workshop's first values
    expect(emitted).toEqual([])

    send({ aiContextRequest: 1 })
    await vi.waitFor(() => expect(emitted).toHaveLength(1))
    expect(emitted[0]).toEqual(['aiContextReady', { aiContext: 'Document block list:\n[0] Hello' }])

    send({ aiAutoApply: true, aiRequest: JSON.stringify({ summary: 's', ops: [{ op: 'ok' }] }) })
    await vi.waitFor(() => expect(emitted).toHaveLength(2))
    expect(emitted[1]![0]).toBe('aiFinished')
    expect(JSON.parse(String(emitted[1]![1].aiResult))).toEqual({
      status: 'applied',
      plan: ['change 1'],
      errors: [],
      summary: 's',
    })
    expect(editor.applied).toEqual([[{ op: 'ok' }]])
  })

  it('offers a proposal for review and reports what the user decided', async () => {
    const editor = fakeEditor()
    setAiEditor(editor)
    let settle: ((r: AiCheck & { discarded?: boolean }) => void) | undefined
    const stop = onAiOutcomeOffered((offer) => {
      settle = offer.settle
    })
    const { bridge, emitted, send } = fakeBridge({})
    connectAiWidget(bridge)
    send({})
    send({ aiRequest: JSON.stringify({ type: 'edit', summary: 's', ops: [{ op: 'ok' }] }) })
    await vi.waitFor(() => expect(settle).toBeDefined())
    settle!({ ok: false, plan: [], errors: [], discarded: true })
    expect(JSON.parse(String(emitted[0]![1].aiResult)).status).toBe('discarded')
    stop()
    expect(offerAiOutcome({ outcome: { type: 'answer', text: 'x' } })).toBe(false)
  })

  it('refuses a response whose ops the editor rejects', async () => {
    const editor = fakeEditor()
    const outcome = await outcomeOfResponse(editor, { ops: [{ op: 'nope' }] })
    expect(outcome).toEqual({ type: 'error', message: 'op 1: unknown op' })
  })
})
