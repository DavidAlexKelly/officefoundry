/**
 * Wheel scrolling without hover hit tests. After every scroll step Chromium
 * hit-tests the element under the resting pointer to refresh hover state and
 * dispatch a synthetic mousemove, and it hit-tests each wheel event for its
 * target. On a long document that test walks every page's layers (column
 * blocks, floats, page furniture) and cost ~24 ms a step, more than the frame
 * itself: scrolling stuttered at 15–30 fps.
 *
 * While the wheel drives the scroller, a transparent shield (the scroller's
 * first child, sticky over its viewport) is shown, so those tests end at the
 * shield; wheel events landing on it still scroll its scroller. Only the
 * shield's own visibility changes, so showing it restyles nothing else. It
 * hides shortly after the last wheel or scroll event, and at once when the
 * pointer really moves (the browser's post-scroll hover probes carry no
 * movement), on any press or on a key, so hovering and clicking work as soon
 * as the hand leaves the wheel. A wheel turned with a button held (selection
 * auto-scroll) or with Ctrl/⌘ (zoom) leaves the content live.
 */

export const WHEEL_SCROLLING_CLASS = 'doc-wheel-scrolling'
export const WHEEL_SHIELD_CLASS = 'doc-wheel-shield'

/** how long after the last wheel or scroll event the shield stays up */
export const WHEEL_SCROLL_IDLE_MS = 150

/**
 * Size the shield to the scroller's viewport without giving it room in the
 * flow: it reaches out over the scroller's padding (which the view modes
 * vary) and pulls the content after it back up by its own height. Sticky
 * pins it at the padding edge, so a negative top lifts it to the viewport top.
 */
function fitShield(el: HTMLElement, scroller: HTMLElement): void {
  const cs = getComputedStyle(scroller)
  const pt = parseFloat(cs.paddingTop) || 0
  const pl = parseFloat(cs.paddingLeft) || 0
  const pr = parseFloat(cs.paddingRight) || 0
  const want: Record<string, string> = {
    top: `${-pt}px`,
    height: `${scroller.clientHeight}px`,
    marginTop: '0px',
    marginBottom: `${-scroller.clientHeight}px`,
    marginLeft: `${-pl}px`,
    marginRight: `${-pr}px`,
  }
  for (const [k, v] of Object.entries(want)) {
    const style = el.style as unknown as Record<string, string>
    if (style[k] !== v) style[k] = v
  }
}

export function installWheelScrollHitGuard(scroller: HTMLElement): () => void {
  let timer: ReturnType<typeof setTimeout> | undefined
  const shield = (): HTMLElement | null =>
    scroller.querySelector<HTMLElement>(`:scope > .${WHEEL_SHIELD_CLASS}`)
  const clear = (): void => {
    if (timer !== undefined) clearTimeout(timer)
    timer = undefined
    scroller.classList.remove(WHEEL_SCROLLING_CLASS)
  }
  const arm = (): void => {
    if (timer !== undefined) clearTimeout(timer)
    timer = setTimeout(clear, WHEEL_SCROLL_IDLE_MS)
  }
  const onWheel = (e: WheelEvent): void => {
    if (e.buttons !== 0 || e.ctrlKey || e.metaKey) return
    if (!scroller.classList.contains(WHEEL_SCROLLING_CLASS)) {
      const el = shield()
      if (!el) return
      fitShield(el, scroller)
      scroller.classList.add(WHEEL_SCROLLING_CLASS)
    }
    arm()
  }
  // momentum keeps scrolling after the last wheel event
  const onScroll = (): void => {
    if (timer !== undefined) arm()
  }
  const onMove = (e: PointerEvent): void => {
    if (timer !== undefined && (e.movementX !== 0 || e.movementY !== 0)) clear()
  }
  scroller.addEventListener('wheel', onWheel, { passive: true })
  scroller.addEventListener('scroll', onScroll, { passive: true })
  window.addEventListener('pointermove', onMove, true)
  window.addEventListener('pointerdown', clear, true)
  window.addEventListener('keydown', clear, true)
  return () => {
    clear()
    scroller.removeEventListener('wheel', onWheel)
    scroller.removeEventListener('scroll', onScroll)
    window.removeEventListener('pointermove', onMove, true)
    window.removeEventListener('pointerdown', clear, true)
    window.removeEventListener('keydown', clear, true)
  }
}
