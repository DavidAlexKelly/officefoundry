/**
 * Word and the PDF editor share one page (the editor opens inside Word, see
 * pdf-view.ts), and both listen to the page itself — window, document, <html>
 * and <body> — for keys, pointer, clipboard and focus: Word's shortcuts and
 * menus, the editor's own. Only the app on screen may answer.
 *
 * Each such listener belongs to the app that was on screen when it was added
 * ("zone"), and runs only while that app is on screen again. Word's are added
 * while Word is on screen; the editor's are added after Word hands the page
 * to it (its modules load and its React tree mounts then). Listeners on the
 * apps' own elements are not involved: the two trees do not contain each
 * other, and React listens on each root.
 *
 * Imported first in Word's entry (after the widget runtime), before any other
 * module adds a listener.
 */

export type InputZone = 'word' | 'pdf'

let active: InputZone = 'word'

/** the input events the app on screen keeps to itself */
const GATED: ReadonlySet<string> = new Set([
  'keydown',
  'keyup',
  'keypress',
  'beforeinput',
  'input',
  'compositionstart',
  'compositionupdate',
  'compositionend',
  'mousedown',
  'mouseup',
  'mousemove',
  'click',
  'dblclick',
  'auxclick',
  'contextmenu',
  'pointerdown',
  'pointerup',
  'pointermove',
  'pointercancel',
  'touchstart',
  'touchmove',
  'touchend',
  'wheel',
  'copy',
  'cut',
  'paste',
  'dragstart',
  'dragenter',
  'dragover',
  'dragleave',
  'drop',
  'focusin',
  'focusout',
])

/** which app is on screen */
export function inputZone(): InputZone {
  return active
}

/** hand the page's input to `zone` */
export function setInputZone(zone: InputZone): void {
  active = zone
}

type Gated = EventListener & { zone: InputZone }

function pageTargetKey(target: unknown): string | null {
  if (typeof window === 'undefined') return null
  if (target === window) return 'w'
  if (target === document) return 'd'
  if (target === document.documentElement) return 'h'
  if (target === document.body) return 'b'
  return null
}

const captureOf = (options: boolean | EventListenerOptions | undefined): boolean =>
  typeof options === 'boolean' ? options : !!options?.capture

let installed = false

/** wrap page-level input listeners so each runs only in its own app's zone */
export function installInputZones(): void {
  if (installed || typeof EventTarget === 'undefined') return
  installed = true
  const proto = EventTarget.prototype
  const add = proto.addEventListener
  const remove = proto.removeEventListener
  // a listener's wrapper per target, type and phase: removeEventListener finds it again
  const wrappers = new WeakMap<object, Map<string, Gated>>()

  proto.addEventListener = function (
    this: EventTarget,
    type: string,
    listener: EventListenerOrEventListenerObject | null,
    options?: boolean | AddEventListenerOptions,
  ): void {
    const target = pageTargetKey(this)
    if (!listener || !target || !GATED.has(type)) return add.call(this, type, listener, options)
    const key = `${target} ${type} ${captureOf(options)}`
    let byKey = wrappers.get(listener)
    if (!byKey) wrappers.set(listener, (byKey = new Map()))
    let gated = byKey.get(key)
    if (!gated) {
      gated = function (this: unknown, event: Event) {
        if (active !== gated!.zone) return
        if (typeof listener === 'function') listener.call(this, event)
        else listener.handleEvent(event)
      } as Gated
      byKey.set(key, gated)
    }
    // added again: it belongs to the app on screen now
    gated.zone = active
    add.call(this, type, gated, options)
  }

  proto.removeEventListener = function (
    this: EventTarget,
    type: string,
    listener: EventListenerOrEventListenerObject | null,
    options?: boolean | EventListenerOptions,
  ): void {
    const target = pageTargetKey(this)
    if (listener && target && GATED.has(type)) {
      const gated = wrappers.get(listener)?.get(`${target} ${type} ${captureOf(options)}`)
      if (gated) return remove.call(this, type, gated, options)
    }
    remove.call(this, type, listener, options)
  }
}

installInputZones()
