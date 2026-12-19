/**
 * The bridge between an editor and Foundry Workshop when the editor runs as a
 * custom widget (built by tools/build-foundry-widgets.mjs).
 *
 * Foundry's widget runtime puts `window.__PALANTIR_WIDGET_API__` on the page.
 * Through it the widget says it is ready, Workshop sends the values of the
 * variables bound to the widget's parameters ("host.update-parameters"), and
 * the widget fires events that write parameters back into those variables
 * ("widget.emit-event"). This is the protocol of @osdk/widget.client
 * (HostMessage / WidgetMessage, version 1.0.0), spoken directly so the editors
 * carry no extra runtime.
 *
 * The parameter and event ids are declared once, in widgets.json.
 */
import definitions from './widgets.json'

/** what Foundry's runtime exposes on the widget's window */
interface PalantirWidgetApi {
  sendMessage(message: { type: string; payload: unknown }): void
  addEventListener(type: 'message', listener: (event: Event) => void): void
  removeEventListener(type: 'message', listener: (event: Event) => void): void
}

declare global {
  interface Window {
    __PALANTIR_WIDGET_API__?: PalantirWidgetApi
  }
}

const API_VERSION = '1.0.0'

export type WidgetParamValue = string | number | boolean | string[] | null

/** the editor-side state the widget reports to Workshop (each key is a parameter id) */
export interface WidgetReport {
  fileName?: string
  dirty?: boolean
  selectedText?: string
  // Word
  pageCount?: number
  wordCount?: number
  // Excel
  activeSheet?: string
  selectedRange?: string
  selectedValues?: string[]
  // PowerPoint / PDF
  currentSlide?: number
  slideCount?: number
  currentPage?: number
}

type WidgetKey = keyof typeof definitions.widgets

interface EventDefinition {
  parameterUpdateIds: string[]
}

export interface WidgetBridge {
  /** the widget's key in widgets.json: word, excel or powerpoint */
  readonly widget: WidgetKey
  /** latest loaded parameter values (absent until Workshop sends them) */
  readonly values: Readonly<Record<string, WidgetParamValue | undefined>>
  /** resolves once Workshop has sent the first values (or after a timeout) */
  whenParameters(): Promise<void>
  /** listen for parameter changes; returns an unsubscribe */
  onParameters(listener: (values: Record<string, WidgetParamValue | undefined>) => void): () => void
  /** fire an event, updating the parameters it lists */
  emit(eventId: string, updates: Record<string, WidgetParamValue>): void
  /**
   * report editor state: changed values go out through the events that carry
   * them (dirtyChanged, selectionChanged, statsChanged), debounced
   */
  report(state: WidgetReport): void
  /** the latest value reported for a parameter (a pending one included) */
  reportedValue(id: string): WidgetParamValue | undefined
  /** run `handler` whenever Workshop changes the saveRequest parameter */
  onSaveRequest(handler: () => void): () => void
  /** ask Foundry to reload the widget (a different document was chosen) */
  reload(): void
}

/** true when the page runs inside Foundry's custom widget runtime */
export function isWidgetRuntime(): boolean {
  return typeof window !== 'undefined' && !!window.__PALANTIR_WIDGET_API__
}

const WIDGET_FOR_APP: Record<string, WidgetKey> = {
  docs: 'word',
  sheets: 'excel',
  slides: 'powerpoint',
}

/** events of one widget: the common ones, with the widget's own taking precedence */
export function widgetEvents(widget: WidgetKey): Record<string, EventDefinition> {
  return { ...definitions.events, ...definitions.widgets[widget].events }
}

interface AsyncValue {
  type: 'not-started' | 'loading' | 'loaded' | 'reloading' | 'failed'
  value?: unknown
}

function plainValue(value: unknown): WidgetParamValue | undefined {
  if (value == null) return null
  if (typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean')
    return value
  if (Array.isArray(value)) return value.map(String)
  return undefined
}

let bridge: WidgetBridge | null = null

/** the bridge for this page, or null outside the widget runtime */
export function widgetBridge(): WidgetBridge | null {
  return bridge
}

/**
 * Connect to Foundry. Called once, first thing on the page, by
 * widget-runtime.ts; `app` names the editor (docs, sheets or slides).
 */
export function connectWidget(app: string): WidgetBridge | null {
  if (bridge) return bridge
  const api = typeof window !== 'undefined' ? window.__PALANTIR_WIDGET_API__ : undefined
  const widget = WIDGET_FOR_APP[app]
  if (!api || !widget) return null

  const events = widgetEvents(widget)
  const values: Record<string, WidgetParamValue | undefined> = {}
  const listeners = new Set<(values: Record<string, WidgetParamValue | undefined>) => void>()
  let received = false
  let resolveFirst!: () => void
  const first = new Promise<void>((resolve) => (resolveFirst = resolve))

  api.addEventListener('message', (event: Event) => {
    const message = (event as CustomEvent<{ type?: string; payload?: unknown }>).detail
    if (message?.type !== 'host.update-parameters') return
    const parameters = (message.payload as { parameters?: Record<string, AsyncValue> } | undefined)
      ?.parameters
    if (!parameters) return
    let changed = false
    for (const [id, param] of Object.entries(parameters)) {
      if (param?.type !== 'loaded' && param?.type !== 'reloading') continue
      const next = plainValue(param.value)
      if (next === undefined) continue
      if (JSON.stringify(values[id]) !== JSON.stringify(next)) {
        values[id] = next
        changed = true
      }
    }
    if (!received) {
      received = true
      resolveFirst()
    }
    if (changed) for (const listener of listeners) listener(values)
  })

  const send = (type: string, payload: unknown) => api.sendMessage({ type, payload })

  // what has been reported to Workshop, so only changes go out
  const reported: Record<string, WidgetParamValue> = {}
  const pending: Record<string, WidgetParamValue> = {}
  let flushTimer: number | undefined

  function emit(eventId: string, updates: Record<string, WidgetParamValue>): void {
    const allowed = events[eventId]?.parameterUpdateIds
    if (!allowed) return
    const parameterUpdates: Record<string, WidgetParamValue> = {}
    for (const id of allowed) {
      if (id in updates) parameterUpdates[id] = updates[id]!
      else if (id in reported) parameterUpdates[id] = reported[id]!
    }
    Object.assign(reported, parameterUpdates)
    send('widget.emit-event', { eventId, parameterUpdates })
  }

  function flush(): void {
    flushTimer = undefined
    const changes = { ...pending }
    for (const key of Object.keys(pending)) delete pending[key]
    const done = new Set<string>()
    for (const [eventId, event] of Object.entries(events)) {
      if (!['dirtyChanged', 'selectionChanged', 'statsChanged'].includes(eventId)) continue
      if (!event.parameterUpdateIds.some((id) => id in changes)) continue
      emit(eventId, changes)
      for (const id of event.parameterUpdateIds) done.add(id)
    }
    // values no event carries on its own (fileName) ride on the next event
    for (const [id, value] of Object.entries(changes)) if (!done.has(id)) reported[id] = value
  }

  bridge = {
    widget,
    values,
    whenParameters: () =>
      Promise.race([first, new Promise<void>((resolve) => window.setTimeout(resolve, 8000))]),
    onParameters(listener) {
      listeners.add(listener)
      return () => listeners.delete(listener)
    },
    emit,
    report(state) {
      for (const [id, raw] of Object.entries(state)) {
        const value = plainValue(raw)
        if (value === undefined) continue
        if (JSON.stringify(reported[id]) === JSON.stringify(value) && !(id in pending)) continue
        pending[id] = value
      }
      if (Object.keys(pending).length === 0 || flushTimer !== undefined) return
      flushTimer = window.setTimeout(flush, 250)
    },
    reportedValue: (id) => (id in pending ? pending[id] : reported[id]),
    onSaveRequest(handler) {
      let last = values.saveRequest
      return bridge!.onParameters((next) => {
        if (next.saveRequest === last) return
        const previous = last
        last = next.saveRequest
        // the first value Workshop sends is the variable's current value, not a request
        if (previous !== undefined) handler()
      })
    },
    reload: () => send('widget.reload', {}),
  }

  // Workshop sends the first parameter values once the widget says it is ready
  send('widget.ready', { apiVersion: API_VERSION })
  return bridge
}
