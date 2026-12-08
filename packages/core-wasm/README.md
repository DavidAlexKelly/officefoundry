# core-wasm

The byte-level cores of two packages, written in Rust and run as WebAssembly:

| Module                    | Used by                    | What it does                                                                                                                                                                                               |
| ------------------------- | -------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `zip` (`rust/src/zip.rs`) | `@genoffice/zip-gate`      | Reads a zip's central directory and inflates every part, refusing one byte past what each part declares (the zip-bomb gate), with zlib (via `zlib-rs`), the inflater browsers' `DecompressionStream` uses. |
| `ole` (`rust/src/ole.rs`) | `@genoffice/compound-file` | Reads OLE2 compound files (`.doc`, `.ppt`, embedded objects), a port of the `cfb` package's reader, and writes and reads OLE Package objects.                                                              |

The TypeScript APIs of both packages are unchanged; `src/zip.ts` and
`src/ole.ts` are the bridges they call.

## Behaviour

The rewrite keeps every answer the TypeScript and `cfb` code gave, and the
differential tests check it:

- `packages/zip-gate/tests/differential.test.ts` runs the old gate
  (`reference-gate.ts`, kept verbatim) and the new one over real packages and
  hundreds of damaged copies: same parts, same refusals, same messages.
- `packages/compound-file/tests/differential.test.ts` does the same against
  `cfb` (run in a VM context with a time limit, `sandboxed-cfb.ts`), over
  legacy files and Package objects and their damaged copies.

Differences, all on hostile input: where `cfb` never returns (a sector chain
that loops, a directory tree that loops) or overflows its stack (a DIFAT
chain thousands of sectors long), the wasm reader stops and reports the file
as corrupt. A refusal's own reason is worded here, not by `cfb`.

## Building

The modules are committed, base64-encoded, in `src/*.generated.ts`, so the
app builds need no Rust toolchain. After changing anything under `rust/`:

```bash
rustup target add wasm32-unknown-unknown
npm run build:core-wasm
cargo test --manifest-path packages/core-wasm/rust/Cargo.toml
```

The script checks that each module imports nothing. On wasm the crate is
`no_std`, with a bump allocator (`rust/src/heap.rs`): each operation gets a
fresh instance, so its memory goes when the operation ends, and leaving out
std's allocator and panic formatting keeps the modules small.

## Runtime

Each module is compiled once per page or worker (synchronously: both are
well under the size browsers compile on the main thread) and instantiated
per operation. The pages' CSP already allows wasm (`'wasm-unsafe-eval'`).
