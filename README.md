# OfficeFoundry

Word, Excel and PowerPoint editors that run entirely in the browser, built to
be embedded in Palantir Foundry Workshop as widgets. They open and save
native `.docx`, `.xlsx` and `.pptx` files, keep everything they did not edit
byte-for-byte, and make no network calls beyond the Foundry stack that serves
them.

This is a browser-only fork of [GenOffice](https://github.com/genspark-ai/genoffice)
(Apache-2.0). The desktop shell, the AI features, the PDF/Markdown/HTML apps,
the CLI and MCP server, auto-update, telemetry and every external service were
removed; the document engines and the three editors were kept.

## What is here

| App        | Folder        | Opens                                                                                        | Saves                   |
| ---------- | ------------- | -------------------------------------------------------------------------------------------- | ----------------------- |
| Word       | `apps/docs`   | `.docx`, plus `.doc` `.dot` `.odt` `.ott` `.hwp` `.hwpx` as converted copies                 | `.docx`                 |
| Excel      | `apps/sheets` | `.xlsx` `.xlsm` `.xltx` `.xltm` `.csv`, plus `.xls` `.ods` `.ots` `.tsv` as converted copies | `.xlsx` `.xlsm`, `.csv` |
| PowerPoint | `apps/slides` | `.pptx`, plus `.ppt` `.odp` `.otp` as converted copies                                       | `.pptx`                 |

- **Engines** (`packages/*`): pure TypeScript OOXML engines for Word and
  PowerPoint, the legacy and ODF importers, and the Excel gateway. Excel's
  calculation and file engine is the Rust crate in
  `apps/sheets/native/xlsx-engine`, compiled to WebAssembly and run in a
  worker.
- **Host layer** (`packages/host`): the one place an editor touches the outside
  world — open, save, export, preferences and recovery drafts. It runs either
  as a plain browser tab (local files and downloads) or against Foundry (see
  [docs/foundry.md](docs/foundry.md)). Node built-ins the engines use (`fs`,
  `zlib`, `crypto`, …) are shimmed onto an in-memory file system.
- **English only.** The UI ships one locale.

## No external network calls

Each page carries a Content-Security-Policy that confines scripts, styles,
fonts, images, frames, workers and fetches to its own origin (plus `blob:` and
`data:`). Fonts, the wasm engine and every other asset are bundled.
`npm run check:no-network` checks the CSPs, keeps network APIs to an
allow-list of files that only read bundled assets, `blob:` URLs or the Foundry
API, and scans sources and built bundles for telemetry, CDN and AI endpoints.
CI runs it on every change.

## Development

Requires Node 22.12+ and, for Excel, a Rust toolchain with the
`wasm32-wasip1` target (`rustup target add wasm32-wasip1`).

```bash
npm install
```

```bash
npm run dev:docs      # Word on a Vite dev server (also dev:sheets, dev:slides)
```

```bash
npm run build         # all three apps → apps/<app>/dist (Excel builds the wasm first)
```

```bash
npm test              # unit tests of every workspace
```

```bash
npm run typecheck && npm run lint && npm run check:no-network
```

Each `apps/<app>/dist` folder is a static site with relative asset paths: serve
it from any path, or upload it to Foundry as a widget set (see
[docs/foundry.md](docs/foundry.md)). `npm run preview -w @genoffice/<app>`
serves a build locally.

See [CONTRIBUTING.md](CONTRIBUTING.md) for the checks every change must pass
and [CLAUDE.md](CLAUDE.md) for the theming, command and i18n rules.

## How saving works

The original file is the source of truth. Edits are applied as narrow patches
to the parsed package, and every part the editor did not touch is copied
byte-for-byte into the saved file:

```
open docx ─► parse word/document.xml into blocks, each anchored to its original XML
          ─► Tiptap editor (dirty tracking per block)
save      ─► dirty blocks → OOXML fragments; untouched blocks keep their bytes
          ─► repack the zip; every other entry is copied unchanged
```

Legacy and ODF formats are imports: opening one converts it to OOXML in the
page, and saving writes the OOXML copy, never the source format.

## Acknowledgements

Built on [GenOffice](https://github.com/genspark-ai/genoffice) and on
[Univer](https://github.com/dream-num/univer) (the spreadsheet UI core),
[Tiptap](https://tiptap.dev/) / [ProseMirror](https://prosemirror.net/),
[Konva](https://konvajs.org/), [React](https://react.dev/),
[calamine](https://github.com/tafia/calamine) and
[IronCalc](https://github.com/ironcalc/IronCalc) (the Rust xlsx engine),
[rhwp](https://github.com/edwardkim/rhwp) (Hancom import),
[KaTeX](https://katex.org/), [opentype.js](https://opentype.js.org/),
[JSZip](https://stuk.github.io/jszip/),
[fast-xml-parser](https://github.com/NaturalIntelligence/fast-xml-parser),
[Fluent UI System Icons](https://github.com/microsoft/fluentui-system-icons)
and the Liberation, Carlito, Caladea and Noto fonts. `npm run notices`
regenerates the third-party license summary.

## License

[Apache License 2.0](LICENSE). See [NOTICE](NOTICE) for attributions. The
GenOffice and Genspark names and logos are trademarks of Mainfunc, Inc. and
are not used for this fork's branding.
