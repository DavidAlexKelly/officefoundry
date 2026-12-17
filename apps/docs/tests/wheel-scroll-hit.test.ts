import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import {
  installWheelScrollHitGuard,
  WHEEL_SCROLL_IDLE_MS,
  WHEEL_SCROLLING_CLASS,
  WHEEL_SHIELD_CLASS,
} from '../src/renderer/editor/wheel-scroll-hit'

const mouse = (type: string, init: Record<string, unknown> = {}): Event => {
  const e = new MouseEvent(type, { bubbles: true, ...init })
  for (const [k, v] of Object.entries(init)) {
    if (!(k in e) || (e as unknown as Record<string, unknown>)[k] !== v)
      Object.defineProperty(e, k, { value: v })
  }
  return e
}

describe('wheel scroll hit shield', () => {
  let scroller: HTMLElement
  let shield: HTMLElement
  let off: () => void
  beforeEach(() => {
    vi.useFakeTimers()
    scroller = document.createElement('main')
    scroller.style.paddingTop = '26px'
    shield = document.createElement('div')
    shield.className = WHEEL_SHIELD_CLASS
    scroller.append(shield, document.createElement('div'))
    document.body.append(scroller)
    off = installWheelScrollHitGuard(scroller)
  })
  afterEach(() => {
    off()
    scroller.remove()
    vi.useRealTimers()
  })
  const up = () => scroller.classList.contains(WHEEL_SCROLLING_CLASS)

  it('goes up while the wheel scrolls and down once it rests', () => {
    scroller.dispatchEvent(mouse('wheel'))
    expect(up()).toBe(true)
    // reaches over the scroller's top padding
    expect(shield.style.top).toBe('-26px')
    vi.advanceTimersByTime(WHEEL_SCROLL_IDLE_MS - 10)
    scroller.dispatchEvent(new Event('scroll'))
    vi.advanceTimersByTime(WHEEL_SCROLL_IDLE_MS - 10)
    expect(up()).toBe(true)
    vi.advanceTimersByTime(20)
    expect(up()).toBe(false)
  })

  it('drops at once on real pointer movement, a press or a key', () => {
    for (const [type, init] of [
      ['pointermove', { movementX: 3, movementY: 0 }],
      ['pointerdown', {}],
      ['keydown', {}],
    ] as const) {
      scroller.dispatchEvent(mouse('wheel'))
      expect(up()).toBe(true)
      // the browser's post-scroll hover probe does not move the pointer
      scroller.dispatchEvent(mouse('pointermove', { movementX: 0, movementY: 0 }))
      expect(up()).toBe(true)
      scroller.dispatchEvent(mouse(type, init))
      expect(up()).toBe(false)
    }
  })

  it('leaves the content live for a zoom wheel or a wheel with a button held', () => {
    scroller.dispatchEvent(mouse('wheel', { ctrlKey: true }))
    scroller.dispatchEvent(mouse('wheel', { buttons: 1 }))
    expect(up()).toBe(false)
  })
})
