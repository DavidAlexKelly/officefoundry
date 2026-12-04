// Builds the xlsx engine (native/xlsx-engine, the Rust crate the desktop build
// ran as a sidecar process) for WebAssembly and puts it where the page loads it
// from: src/renderer/public/xlsx-engine.wasm.
//
// Needs the Rust toolchain with the wasm32-wasip1 target:
//   rustup target add wasm32-wasip1
import { execFileSync } from 'node:child_process'
import { copyFileSync, mkdirSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'

const app = join(dirname(fileURLToPath(import.meta.url)), '..')
const crate = join(app, 'native', 'xlsx-engine')
execFileSync(
  'cargo',
  [
    'rustc',
    '--lib',
    '--crate-type',
    'cdylib',
    '--release',
    '--target',
    'wasm32-wasip1',
    '--features',
    'single-thread',
  ],
  { cwd: crate, stdio: 'inherit' },
)
const out = join(app, 'src', 'renderer', 'public')
mkdirSync(out, { recursive: true })
copyFileSync(
  join(crate, 'target', 'wasm32-wasip1', 'release', 'xlsx_sidecar.wasm'),
  join(out, 'xlsx-engine.wasm'),
)
console.log('xlsx engine → src/renderer/public/xlsx-engine.wasm')
