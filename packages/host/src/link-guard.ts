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
