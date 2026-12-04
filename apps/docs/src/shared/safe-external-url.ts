/// Single validation gate for URLs the editor hands to the browser: anything
/// that is not a well-formed URL on the protocol allowlist is rejected so
/// file:, javascript: and custom schemes never reach window.open.

export interface SafeExternalUrlOptions {
  /** Protocol allowlist (with trailing colon). Defaults to http/https only. */
  allowedProtocols?: readonly string[]
}

const DEFAULT_PROTOCOLS: readonly string[] = ['http:', 'https:']

/**
 * Returns the trimmed URL string when it parses and its protocol is on the
 * allowlist, otherwise null. Callers must not fall back to opening the raw
 * input. Trims because the WHATWG parser silently strips surrounding
 * whitespace, so validating the raw input but returning it verbatim would
 * hand `shell.openExternal` a URL that fails there.
 */
export function safeExternalUrl(url: unknown, options?: SafeExternalUrlOptions): string | null {
  if (typeof url !== 'string') return null
  const text = url.trim()
  let parsed: URL
  try {
    parsed = new URL(text)
  } catch {
    return null
  }
  const allowed = options?.allowedProtocols ?? DEFAULT_PROTOCOLS
  return allowed.includes(parsed.protocol) ? text : null
}
