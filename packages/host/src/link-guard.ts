/**
 * Links from documents must never take over the editor's own frame.
 *
 * Embedded as a Foundry widget, the editor frame holds the user's session; a
 * page an attacker's link loads in its place would sit where the editor was
 * and could talk to the embedding Workshop page. So, page-wide:
 *
 * - a click on an `<a href>` never navigates this frame: only downloads
 *   (`<a download>`) and new-tab links to http(s)/mailto go through, and the
 *   app's own handlers still see the click (it is not stopped, only its
 *   default action is cancelled);
 * - `window.open` opens only http(s)/mailto URLs, always without an opener
 *   or referrer.
 *
 * The one exception is `openSameOriginPopup`: the app's own page in a popup
 * window (the slide show's audience window), never another origin's.
 *
 * The page CSP already blocks `javascript:` URLs and forms; this closes plain
 * http(s) navigation of the frame, which CSP cannot.
 */

const SAFE_SCHEME = /^(?:https?|mailto):/i

/** the URL when it may be opened in a new tab: absolute http(s) or mailto */
export function safeExternalUrl(raw: unknown): string | null {
  if (typeof raw !== 'string') return null
  const text = raw.trim()
  if (!SAFE_SCHEME.test(text)) return null
  try {
    const url = new URL(text)
    return SAFE_SCHEME.test(url.protocol) ? url.href : null
  } catch {
    return null
  }
}

let installed = false
/** window.open as the browser gave it, kept before the guard replaces it */
let nativeOpen: typeof window.open | null = null

/** a popup's size and place; any other window feature is dropped */
export interface PopupPlacement {
  left?: number
  top?: number
  width?: number
  height?: number
  /** a full-screen popup (honoured by browsers that allow it, with the window-management permission) */
  fullscreen?: boolean
}

/** the window features string for a popup: only `popup`, whole-number geometry and `fullscreen` */
export function popupFeatures(placement: PopupPlacement = {}): string {
  const parts = ['popup']
  for (const key of ['left', 'top', 'width', 'height'] as const) {
    const value = placement[key]
    if (typeof value === 'number' && Number.isFinite(value))
      parts.push(`${key}=${Math.round(value)}`)
  }
  if (placement.fullscreen) parts.push('fullscreen')
  return parts.join(',')
}

/** the URL when it is an http(s) page of this page's own origin, else null */
export function sameOriginPageUrl(
  raw: unknown,
  base: string = window.location.href,
): string | null {
  if (typeof raw !== 'string') return null
  try {
    const url = new URL(raw, base)
    const own = new URL(base)
    if (!/^https?:$/.test(url.protocol) || url.origin !== own.origin) return null
    return url.href
  } catch {
    return null
  }
}

/**
 * Opens a page of this app's own origin in a popup window and returns it (null
 * when the URL is refused or the browser blocked the popup). Unlike the
 * guarded `window.open`, the opener keeps the window: same-origin pages are the
 * app itself, and the caller needs the reference to see a blocked popup, notice
 * the window closing and close it. Cross-origin and non-http(s) URLs are
 * refused.
 */
export function openSameOriginPopup(url: string, placement: PopupPlacement = {}): Window | null {
  if (typeof window === 'undefined') return null
  const safe = sameOriginPageUrl(url)
  if (!safe) {
    console.warn('[link-guard] refused to open a popup for', String(url).slice(0, 200))
    return null
  }
  const open = nativeOpen ?? window.open.bind(window)
  return open(safe, '_blank', popupFeatures(placement)) ?? null
}

export function installLinkGuard(): void {
  if (installed || typeof window === 'undefined') return
  installed = true

  const onClick = (event: MouseEvent) => {
    const target = event.target as Element | null
    const anchor = target?.closest?.('a[href]') as HTMLAnchorElement | null
    if (!anchor) return
    if (anchor.hasAttribute('download')) return
    const href = anchor.getAttribute('href') ?? ''
    // in-page fragments move nothing but the scroll position
    if (href.startsWith('#')) return
    const newTab = anchor.target === '_blank'
    if (newTab && safeExternalUrl(anchor.href)) {
      anchor.rel = 'noopener noreferrer'
      return
    }
    event.preventDefault()
  }
  // capture: runs before any handler, so even a handler that forgets to
  // cancel the default (or a cloned preview with no handler) cannot navigate
  window.addEventListener('click', onClick, true)
  window.addEventListener('auxclick', onClick, true)

  const open = window.open.bind(window)
  nativeOpen = open
  window.open = ((url?: string | URL, _target?: string, _features?: string) => {
    const safe = safeExternalUrl(url instanceof URL ? url.href : url)
    if (!safe) {
      console.warn('[link-guard] refused to open', String(url).slice(0, 200))
      return null
    }
    open(safe, '_blank', 'noopener,noreferrer')
    return null
  }) as typeof window.open
}
