#!/usr/bin/env node
/**
 * Builds the Foundry widget set: one .zip with the Word, Excel and PowerPoint
 * widgets, ready for "Upload release" on a widget set's page in Foundry.
 *
 *   npm run build:foundry-widgets -- --widget-set ri.widgetregistry..widget-set.<id>
 *
 * Options:
 *   --widget-set <rid>  the widget set's RID (its page in Foundry shows it).
 *                       Without it the manifest carries a placeholder to edit.
 *   --version <x.y.z>   the release version (default: package.json version plus
 *                       a timestamp, so each build uploads as a new version)
 *   --out <file.zip>    where to write the zip (default: out/officefoundry-widgets-<version>.zip)
 *   --only <a,b>        build some widgets only (word, excel, powerpoint)
 *   --skip-build        reuse the last build in out/foundry-widgets
 *
 * The zip:
 *
 *   .palantir/widgets.config.json   the manifest Foundry reads (it must sit here)
 *   README.md                       what is inside and how to set it up in Workshop
 *   docs/                           the repo's docs/ folder as it stands (Foundry setup,
 *                                   the AI bridge, and the rest)
 *   word/  excel/  powerpoint/
 *     index.html                    the editor as a plain page (handy for a local look)
 *     ui/                           screens, ribbon, dialogs and styles
 *     logic/                        document engines, file formats, converters, workers, wasm
 *     libs/                         third-party libraries
 *     assets/                       fonts and images used only by this widget
 *     THIRD-PARTY-NOTICES.txt
 *   shared/                         files two or more widgets use, kept once
 *     assets/  logic/
 *
 * Word opens PDFs itself: the PDF editor runs inside Word's page and is part
 * of word/.
 */
import { spawnSync } from 'node:child_process'
import { createHash } from 'node:crypto'
import {
  cpSync,
  existsSync,
  mkdirSync,
  readFileSync,
  readdirSync,
  renameSync,
  rmSync,
  statSync,
  writeFileSync,
} from 'node:fs'
import { createRequire } from 'node:module'
import { dirname, join, posix, relative, resolve, sep } from 'node:path'
import { fileURLToPath } from 'node:url'

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const require = createRequire(import.meta.url)
const { zipSync } = require('fflate')

const definitions = JSON.parse(readFileSync(join(ROOT, 'packages/host/src/widgets.json'), 'utf8'))

/** widget folder → app workspace folder */
const APP_DIRS = {
  docs: 'apps/docs',
  sheets: 'apps/sheets',
  slides: 'apps/slides',
}
/** the folders a widget build writes; anything else at a widget's top level came from public/ */
const LAYOUT = new Set(['ui', 'logic', 'libs', 'assets', 'index.html', 'THIRD-PARTY-NOTICES.txt'])
const TEXT_EXT = /\.(m?js|css|html)$/i
const PLACEHOLDER_RID = 'ri.widgetregistry..widget-set.REPLACE-WITH-YOUR-WIDGET-SET-RID'

// ---------------------------------------------------------------- arguments

function parseArgs(argv) {
  const args = { widgetSet: null, version: null, out: null, only: null, skipBuild: false }
  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i]
    const value = () => {
      const next = argv[++i]
      if (!next || next.startsWith('--')) fail(`${arg} needs a value`)
      return next
    }
    if (arg === '--widget-set') args.widgetSet = value()
    else if (arg === '--version') args.version = value()
    else if (arg === '--out') args.out = value()
    else if (arg === '--only')
      args.only = value()
        .split(',')
        .map((s) => s.trim())
    else if (arg === '--skip-build') args.skipBuild = true
    else if (arg === '--help' || arg === '-h') {
      console.log(readFileSync(fileURLToPath(import.meta.url), 'utf8').split('*/')[0])
      process.exit(0)
    } else fail(`unknown option ${arg} (try --help)`)
  }
  return args
}

function fail(message) {
  console.error(`\n✖ ${message}`)
  process.exit(1)
}

function defaultVersion() {
  const base = JSON.parse(readFileSync(join(ROOT, 'package.json'), 'utf8')).version ?? '0.1.0'
  const d = new Date()
  const pad = (n) => String(n).padStart(2, '0')
  const stamp = `${d.getUTCFullYear()}${pad(d.getUTCMonth() + 1)}${pad(d.getUTCDate())}${pad(d.getUTCHours())}${pad(d.getUTCMinutes())}`
  return `${base}-build.${stamp}`
}

// ---------------------------------------------------------------- helpers

const toPosix = (p) => p.split(sep).join('/')

function walk(dir, base = dir) {
  const files = []
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    const full = join(dir, entry.name)
    if (entry.isDirectory()) files.push(...walk(full, base))
    else files.push(toPosix(relative(base, full)))
  }
  return files
}

function md5(file) {
  return createHash('md5').update(readFileSync(file)).digest('hex')
}

function run(command, args, options) {
  const result = spawnSync(command, args, {
    stdio: 'inherit',
    shell: process.platform === 'win32',
    ...options,
  })
  if (result.status !== 0) fail(`${command} ${args.join(' ')} failed (exit ${result.status})`)
}

const prettyBytes = (n) =>
  n >= 1 << 20
    ? `${(n / (1 << 20)).toFixed(1)} MB`
    : n >= 1024
      ? `${(n / 1024).toFixed(0)} KB`
      : `${n} B`

// ---------------------------------------------------------------- build

function buildWidget(key, widget, staging) {
  const appDir = join(ROOT, APP_DIRS[widget.app])
  const out = join(staging, key)
  console.log(`\n▶ Building ${widget.name} (${key}/)`)
  if (
    widget.app === 'sheets' &&
    !existsSync(join(appDir, 'src/renderer/public/xlsx-engine.wasm'))
  ) {
    console.log(
      '  the Excel engine is missing: building it (needs Rust, see apps/sheets/README.md)',
    )
    run('npm', ['run', 'wasm:build'], { cwd: appDir })
  }
  run('npx', ['vite', 'build', '--config', 'vite.renderer.config.ts', '--logLevel', 'warn'], {
    cwd: appDir,
    env: {
      ...process.env,
      GENOFFICE_WIDGET_BUILD: '1',
      GENOFFICE_WIDGET_OUT: out,
      // files from public/ (and PDF.js data) are moved under logic/ below
      VITE_GENOFFICE_PUBLIC_PREFIX: 'logic/',
    },
  })
  // what the app's public/ folder put at the top level (Excel's engine, PDF.js data) goes in logic/
  for (const name of readdirSync(out)) {
    if (LAYOUT.has(name)) continue
    mkdirSync(join(out, 'logic'), { recursive: true })
    renameSync(join(out, name), join(out, 'logic', name))
  }
}

/** the scripts and styles index.html loads: the widget's entry points */
function entrypoints(key, staging) {
  const html = readFileSync(join(staging, key, 'index.html'), 'utf8')
  const scripts = [...html.matchAll(/<script\b([^>]*)\bsrc="([^"]+)"[^>]*><\/script>/g)].map(
    ([, attrs, src]) => ({
      path: posix.join(key, src),
      type: /type="module"/.test(attrs) ? 'module' : 'text/javascript',
    }),
  )
  const styles = [...html.matchAll(/<link\b[^>]*rel="stylesheet"[^>]*href="([^"]+)"[^>]*>/g)].map(
    ([, href]) => ({ path: posix.join(key, href) }),
  )
  if (scripts.length === 0) fail(`${key}/index.html loads no script`)
  // the widget runtime (storage, asset folder, Workshop bridge) runs before the editor
  const runtime = readdirSync(join(staging, key, 'logic')).find((f) =>
    /^widget-runtime-[\w-]+\.js$/.test(f),
  )
  if (!runtime) fail(`${key}: logic/widget-runtime-*.js is missing from the build`)
  scripts.unshift({ path: posix.join(key, 'logic', runtime), type: 'module' })
  return { scripts, styles }
}

// ---------------------------------------------------------------- shared files

/**
 * Files byte-identical in two or more widgets (fonts, wasm) move to shared/,
 * and every reference to them is rewritten. A file moves out of a widget only
 * when each of its references there resolves to it and was rewritten; a file
 * reached some other way (a path built at run time) stays where it is.
 */
function shareDuplicates(staging, keys) {
  const byHash = new Map()
  for (const key of keys) {
    for (const file of walk(join(staging, key))) {
      if (TEXT_EXT.test(file) || file.endsWith('.txt') || file === 'index.html') continue
      if (!/^(assets|logic)\//.test(file) || file.startsWith('logic/pdfjs/')) continue
      const hash = md5(join(staging, key, file))
      if (!byHash.has(hash)) byHash.set(hash, [])
      byHash.get(hash).push({ key, file })
    }
  }
  const textFiles = new Map(
    keys.map((key) => [key, walk(join(staging, key)).filter((f) => TEXT_EXT.test(f))]),
  )
  let moved = 0
  let saved = 0
  for (const copies of byHash.values()) {
    if (new Set(copies.map((c) => c.key)).size < 2) continue
    const first = copies[0]
    const target = posix.join('shared', first.file) // shared/assets/fonts/x.ttf, shared/logic/x.wasm
    let placed = false
    for (const { key, file } of copies) {
      if (!rewriteReferences(staging, key, file, target, textFiles.get(key))) continue
      const from = join(staging, key, file)
      const size = statSync(from).size
      if (!placed) {
        mkdirSync(dirname(join(staging, target)), { recursive: true })
        renameSync(from, join(staging, target))
        placed = true
      } else {
        rmSync(from)
        saved += size
      }
      moved++
    }
  }
  return { moved, saved }
}

function rewriteReferences(staging, key, file, target, texts) {
  const base = posix.basename(file)
  const escaped = base.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
  const pattern = new RegExp(`([A-Za-z0-9_./-]*)${escaped}`, 'g')
  const edits = []
  let references = 0
  for (const text of texts) {
    const content = readFileSync(join(staging, key, text), 'utf8')
    if (!content.includes(base)) continue
    const dir = posix.dirname(text)
    let ok = true
    const next = content.replace(pattern, (match, prefix) => {
      references++
      const resolved = posix.normalize(posix.join(dir, prefix + base))
      if (resolved !== file) {
        ok = false
        return match
      }
      return posix.relative(dir, posix.join('..', target))
    })
    if (!ok) return false
    edits.push([join(staging, key, text), next])
  }
  if (references === 0) return false
  for (const [path, content] of edits) writeFileSync(path, content)
  return true
}

// ---------------------------------------------------------------- manifest and README

function widgetDefinition(key) {
  const widget = definitions.widgets[key]
  return {
    widget,
    parameters: { ...definitions.parameters, ...widget.parameters },
    events: { ...definitions.events, ...widget.events },
  }
}

function manifest(keys, staging, rid, version) {
  const widgets = {}
  for (const key of keys) {
    const { widget, parameters, events } = widgetDefinition(key)
    const { scripts, styles } = entrypoints(key, staging)
    for (const [id, event] of Object.entries(events))
      for (const param of event.parameterUpdateIds)
        if (!parameters[param]) fail(`${key}: event ${id} updates unknown parameter ${param}`)
    if (Object.keys(parameters).length > 50 || Object.keys(events).length > 50)
      fail(`${key}: Foundry allows at most 50 parameters and 50 events`)
    widgets[key] = {
      id: widget.id,
      name: widget.name,
      description: widget.description,
      type: 'workshopWidgetV1',
      entrypointJs: scripts,
      entrypointCss: styles,
      parameters,
      events,
      permissions: definitions.permissions,
    }
  }
  return { manifestVersion: '1.0.0', widgetSet: { rid, version, widgets } }
}

function readme(keys, version, rid) {
  const table = (rows) =>
    [
      '| Id | Type | Meaning |',
      '| --- | --- | --- |',
      ...rows.map((r) => `| \`${r[0]}\` | ${r[1]} | ${r[2]} |`),
    ].join('\n')
  const sections = keys.map((key) => {
    const { widget, parameters, events } = widgetDefinition(key)
    const params = Object.entries(parameters).map(([id, p]) => [
      id,
      p.type === 'array' ? `${p.subType}[]` : p.type,
      p.displayName,
    ])
    const evts = Object.entries(events).map(([id, e]) => [
      id,
      'event',
      `${e.displayName}; updates ${e.parameterUpdateIds.map((p) => `\`${p}\``).join(', ')}`,
    ])
    return `### ${widget.name} (\`${key}/\`)\n\n${widget.description}.\n\n${table(params)}\n\n${table(evts)}`
  })
  return `# OfficeFoundry widget set ${version}

Word, Excel and PowerPoint editors as Foundry custom widgets for Workshop. Word also opens
PDFs: they stay PDFs, edited and saved in Word's PDF editor (\`Edit in Word\` converts one).

Widget set: \`${rid}\`${rid === PLACEHOLDER_RID ? ' (placeholder: rebuild with `--widget-set <rid>`, or edit `.palantir/widgets.config.json` before uploading)' : ''}

## Contents

| Path | What it is |
| --- | --- |
| \`.palantir/widgets.config.json\` | The manifest Foundry reads: the widgets, their entry points, parameters and events |
| \`<widget>/index.html\` | The editor as a plain web page (local files, no Foundry) |
| \`<widget>/ui/\` | Screens, ribbon, dialogs and styles |
| \`<widget>/logic/\` | Document engines, file formats, converters, workers and WebAssembly |
| \`<widget>/libs/\` | Third-party libraries |
| \`<widget>/assets/\` | Fonts and images only this widget uses |
| \`shared/\` | Files used by more than one widget, kept once |
| \`docs/\` | The project's documentation: ${docList()} |

Widgets: ${keys.map((k) => `\`${k}/\``).join(', ')}.

## Set up in Foundry

1. **Ontology**: an object type for documents with an attachment property (the file) and a
   string property (the file name), plus two actions:
   - *save version*: parameters \`document\` (object reference), \`file\` (attachment), \`name\` (string);
     sets the object's file and name.
   - *create document*: parameters \`file\` (attachment), \`name\` (string), \`app\` (string:
     docs, sheets or slides); creates the object and returns it.
2. **Widget set**: Files ▸ New ▸ Widget set ("Outside of Foundry"). Ask an Information
   Security Officer to enable Ontology APIs for it (or use scoped token mode where offered).
3. **Upload**: on the widget set's page, Upload release, and drop this zip.
4. **Workshop**: add a *Custom widget*, choose this widget set and a widget, then in
   *Widget setup*:
   - fill in the **Setup** parameters (ontology, object type, properties, action API names);
   - bind **Document (primary key)** to a string variable (e.g. the selected object's key);
   - bind the **Out:** parameters to variables you want to read, and the events to Workshop
     events (refresh, toast, open a URL);
   - under **Permissions**, allow downloads, modals (print and confirmations) and popups;
   - turn on *keep mounted* in the widget's display settings, so unsaved work survives
     switching tabs.

For **Ask AI** (optional), set **Setup: AI function** to the API name of an AIP Logic
function that takes the editor's request and document state and returns the edits as JSON.
The function's inputs, its answer and a system prompt to start from are in
[docs/ai-bridge.md](docs/ai-bridge.md). The full Foundry setup is in
[docs/foundry.md](docs/foundry.md).

To save from a Workshop button, bind **Save trigger** to a numeric variable and have the
button increment it.

## Behaviour

- Saving writes a new version through the save version action; the first save of a new
  document runs the create document action and fires *Document created* with its key.
- File has two Open items. *Open from Foundry…* (Ctrl+O) lists the documents of the object
  type (search by name; newest first when **Setup: last modified property** names a
  timestamp property); a document chosen there keeps its key, so Save records a new
  version of it. *Open from This Computer…* takes a file from the computer, which is a new
  document until its first save.
- Whatever comes on screen (at start, from File ▸ Open, or chosen in Workshop) fires
  *Document loaded* with its key in \`documentId\` ('' for a file from the computer), so a
  Workshop variable bound to **Document** follows the editor.
- Choosing a different document in Workshop opens it in place; with unsaved changes the
  widget asks first, and puts the variable back if the answer is no.
- Preferences last for the widget's lifetime: Foundry widgets have no browser storage.
- Exports (PDF, images, CSV) are downloads.

## Widgets, parameters and events

${sections.join('\n\n')}
`
}

// ---------------------------------------------------------------- docs

const DOCS = join(ROOT, 'docs')

/** the docs/ folder's files, as the README lists them */
function docList() {
  return walk(DOCS)
    .map((f) => `\`docs/${f}\``)
    .join(', ')
}

/** the repo's docs/ go into the zip as they stand, rebuilt on every run */
function copyDocs(staging) {
  const to = join(staging, 'docs')
  rmSync(to, { recursive: true, force: true })
  cpSync(DOCS, to, { recursive: true })
}

// ---------------------------------------------------------------- main

function main() {
  const args = parseArgs(process.argv.slice(2))
  const allKeys = Object.keys(definitions.widgets)
  const keys = args.only ?? allKeys
  for (const key of keys) if (!allKeys.includes(key)) fail(`unknown widget ${key}`)
  const version = args.version ?? defaultVersion()
  const rid = args.widgetSet ?? PLACEHOLDER_RID
  const staging = join(ROOT, 'out/foundry-widgets')
  const zipPath = resolve(args.out ?? join(ROOT, `out/officefoundry-widgets-${version}.zip`))

  if (!args.skipBuild) {
    rmSync(staging, { recursive: true, force: true })
    mkdirSync(staging, { recursive: true })
    run('node', [join(ROOT, 'tools/gen-third-party-notices.mjs')], { cwd: ROOT })
    for (const key of keys) buildWidget(key, definitions.widgets[key], staging)
    const { moved, saved } = shareDuplicates(staging, keys)
    console.log(`\n▶ Shared ${moved} duplicate files (${prettyBytes(saved)} saved)`)
  } else if (!existsSync(staging)) fail('nothing to reuse: run once without --skip-build')

  mkdirSync(join(staging, '.palantir'), { recursive: true })
  writeFileSync(
    join(staging, '.palantir/widgets.config.json'),
    JSON.stringify(manifest(keys, staging, rid, version), null, 2) + '\n',
  )
  copyDocs(staging)
  writeFileSync(join(staging, 'README.md'), readme(keys, version, rid))

  // the zip holds the widget set's files at its top level (no enclosing folder)
  const files = {}
  let total = 0
  const sizes = []
  for (const file of walk(staging)) {
    const bytes = readFileSync(join(staging, file))
    total += bytes.length
    sizes.push([file, bytes.length])
    files[file] = [new Uint8Array(bytes), { level: /\.(png|jpe?g|woff2|zip)$/i.test(file) ? 0 : 6 }]
  }
  mkdirSync(dirname(zipPath), { recursive: true })
  const zipped = zipSync(files)
  writeFileSync(zipPath, zipped)

  sizes.sort((a, b) => b[1] - a[1])
  console.log(`\n✔ ${toPosix(relative(process.cwd(), zipPath))}`)
  console.log(`  version ${version}, widget set ${rid}`)
  console.log(
    `  ${sizes.length} files, ${prettyBytes(total)} unpacked, ${prettyBytes(zipped.length)} zipped`,
  )
  for (const key of [...keys, 'shared']) {
    const inside = sizes.filter(([f]) => f.startsWith(`${key}/`))
    if (inside.length)
      console.log(
        `  ${key.padEnd(11)} ${String(inside.length).padStart(4)} files  ${prettyBytes(inside.reduce((n, [, s]) => n + s, 0))}`,
      )
  }
  console.log('  largest files:')
  for (const [file, size] of sizes.slice(0, 5))
    console.log(`    ${prettyBytes(size).padStart(8)}  ${file}`)
  if (rid === PLACEHOLDER_RID)
    console.log('\n  ⚠ no --widget-set given: the manifest names a placeholder widget set')
  console.log(
    "\n  Upload it on the widget set's page in Foundry (Upload release); see README.md inside.",
  )
}

main()
