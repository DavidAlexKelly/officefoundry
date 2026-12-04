# Contributing to OfficeFoundry

This document covers the local setup, the checks a change must pass, and the
conventions used in this repository. The rules in [CLAUDE.md](CLAUDE.md)
(theming, Docs commands, i18n) apply to human contributors too.

## Repository layout

- `apps/docs`, `apps/sheets`, `apps/slides` — the Word, Excel and PowerPoint
  editors. Each is a Vite + React app built to a static site
  (`apps/<app>/dist`), with its UI in `src/renderer` and its tests in `tests/`.
  - Excel's file and calculation engine is the Rust crate
    `apps/sheets/native/xlsx-engine`, compiled to WebAssembly
    (`npm run wasm:build -w @genoffice/sheets`) and run in a worker
    (`src/worker`).
  - PowerPoint keeps its former main process (`src/main`) and preload
    (`src/preload`) and runs them in the page: `src/browser/electron.ts`
    provides the in-page IPC, dialogs and clipboard they were written against,
    and `src/browser/backend.ts` starts them.
- `packages/host` — the host layer: open/save/export, preferences and drafts,
  for a plain browser tab or Foundry (`docs/foundry.md`), plus the browser
  shims for the Node built-ins the engines use (`fs` over an in-memory file
  system, `zlib`, `crypto`, `path`, `url`, `buffer`).
- `packages/*` — the engines and shared code, all pure TypeScript:
  - `docx-engine` — docx parsing into a block tree (with `docxIndex` anchors
    and passthrough), OOXML fragment generation, byte-level paragraph patching.
  - `pptx-engine`, `pptx-render`, `pptx-ops` — the pptx model, rendering and
    edit operations.
  - `xlsx-gateway` — the OOXML gateway in front of the Excel engine.
  - `doc2docx`, `hwp2docx`, `odf2ooxml`, `ppt2pptx`, `html2docx`,
    `compound-file` — the importers that turn legacy, Hancom and ODF files
    into OOXML copies.
  - `font-metrics`, `zip-gate`, `redact`, `i18n`, `ui` — font measurement,
    zip safety limits, saved-redaction support, the i18n core and the React UI
    kit.

### The round trip

```
open docx ─► docx-engine parses word/document.xml top-level elements (w:p / w:tbl / …)
          ─► Block tree, each block anchored by docxIndex + original XML slice
          ─► Tiptap editor (dirty tracking)
save      ─► dirty blocks → OOXML fragments (referencing existing styles only)
          ─► splice into original document.xml (untouched blocks keep original bytes)
          ─► repack zip; all other entries copied byte-for-byte
```

Sheets and Slides follow the same rule: the original file is the source of
truth, edits are narrow patches, and everything the editor did not touch
survives unchanged.

## Getting started

Prerequisites: Node 22.12+, npm 10+, and a Rust toolchain with the
`wasm32-wasip1` target (Excel only).

```bash
npm install
```

```bash
npm run fixtures     # generate test .docx fixtures (one-time, and after docx-engine changes)
```

```bash
npm run dev:docs     # or dev:sheets / dev:slides
```

## Checks every change must pass

CI runs these on every PR; please run them locally first:

```bash
npm run format:check      # Prettier check for uncommitted changed/new files
npm run lint              # ESLint across the repo (0 errors required; warnings allowed)
npm run typecheck         # tsc --noEmit across every workspace
npm test                  # unit tests of every workspace
npm run check:no-network  # CSPs, network-API allow-list, no external endpoints
npm run licenses          # production dependency licenses within the permissive allowlist
```

Formatting is intentionally incremental: existing files are not reformatted
unless they are part of your change.

```bash
npm run format                              # format uncommitted changed/new files
npm run format:check -- --base origin/main  # verify committed files on your branch
```

## No external network calls

The editors must not contact anything but the origin that serves them. Bundle
assets instead of loading them from a CDN, read pictures and fonts from
`blob:` / `data:` URLs, and route storage through `packages/host`. A new call
to `fetch`, `XMLHttpRequest`, `WebSocket`, `EventSource` or `sendBeacon`
fails `check:no-network` until its file is added to the allow-list in
`tools/check-no-network.mjs` with a reason; do not widen the page CSPs.

## Coding conventions

- **English only**, in code, comments, commit messages, docs and the UI. User
  strings go through the i18n resources (`src/renderer/i18n/`).
- TypeScript everywhere; avoid adding new `any` surfaces where a precise type
  is cheap.
- Tests live in `apps/*/tests` and `packages/*/tests` (vitest). New engine
  behavior needs a unit test; renderer-only UI tweaks generally don't.
- Keep files from growing without bound: if you are adding a substantial new
  concern to an already-large file, prefer a new module.

## Commit and PR guidelines

- Small, focused commits with imperative English subject lines
  (e.g. `fix docx table border round-trip`, `add slides chart legend parsing`).
- A PR should explain _why_ the change is needed, and mention which of the
  checks above you ran.
- File format fidelity is the core promise: for changes touching open/save
  paths (docx/xlsx/pptx), include a round-trip test proving untouched content
  survives byte-for-byte.

## Reporting bugs

Use the issue templates. For suspected security issues, do **not** open a
public issue — follow [SECURITY.md](SECURITY.md).

## Code of conduct

All community spaces follow the [Contributor Covenant](CODE_OF_CONDUCT.md).

## License

By contributing, you agree that your contributions are licensed under the
[Apache License 2.0](LICENSE) that covers this project (inbound = outbound,
per Apache-2.0 §5).
