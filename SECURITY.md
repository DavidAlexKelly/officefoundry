# Security Policy

## Reporting a Vulnerability

Please report suspected vulnerabilities privately through GitHub's private
vulnerability reporting on this repository. Do not open public issues for
security reports.

## Security posture

The editors are static pages that run entirely in the browser.

- **Same-origin only.** Every page carries a Content-Security-Policy:
  `default-src 'self'`, scripts from the page's origin only (plus
  `'wasm-unsafe-eval'` for the Excel engine), and fetches, fonts, images,
  media, frames and workers limited to the origin and `blob:` / `data:`.
  `npm run check:no-network` checks the policies, keeps network APIs to an
  allow-list of files, and scans sources and builds for external endpoints; CI
  runs it.
- **No secrets in the page.** With Foundry, calls are authenticated by the
  stack's session cookie or by a bearer token the embedding Workshop page
  hands over with `postMessage`; replies are accepted only from the configured
  `parentOrigin` (see `docs/foundry.md`). Tokens are kept in memory only.
- **Untrusted documents.** Files are parsed in the page: zip entries pass
  through size and ratio limits (`packages/zip-gate`), legacy and Hancom
  importers run on bounded inputs, and pictures with oversized dimensions are
  refused before decoding. Embedded macros (`vbaProject.bin`) are preserved as
  bytes and never run.
- **Links.** Hyperlinks open only `http:`, `https:` and `mailto:` URLs, in a
  new tab with `noopener`; `file:`, `javascript:` and custom schemes are
  rejected.
- **Local state.** Preferences live in `localStorage` and recovery drafts of
  unsaved documents in IndexedDB, both scoped to the serving origin; a draft is
  deleted once its document is saved.

## Out of Scope

- The Foundry stack, its authentication and the actions an ontology defines
  are operated separately; report issues with them to their operator.
- Attacks that need control of the serving origin or of the user's browser.
