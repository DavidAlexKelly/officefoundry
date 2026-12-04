import react from '@vitejs/plugin-react'
import { fileURLToPath } from 'node:url'
import { defineConfig, type Alias } from 'vite'
import { nodeShimAliases } from '@genoffice/host/vite-browser'

// Excel as a static browser app: `vite build` writes dist/ (relative URLs, so it
// can be served from any path, a Foundry widget set's included). The xlsx
// engine is the Rust crate built for WebAssembly by scripts/build-wasm.mjs into
// src/renderer/public/xlsx-engine.wasm, which the build copies next to index.html.

const memfs = fileURLToPath(new URL('./src/worker/memfs.ts', import.meta.url))

// The save pipeline the worker shares with the desktop build writes through
// node:fs; in the browser that is the worker's in-memory file system. The
// other node built-ins keep the host package's shims.
const alias: Alias[] = [
  { find: /^(node:)?fs(\/promises)?$/, replacement: memfs },
  ...nodeShimAliases,
]

export default defineConfig({
  root: 'src/renderer',
  base: './',
  plugins: [react()],
  resolve: { alias },
  build: {
    outDir: '../../dist',
    emptyOutDir: true,
    target: 'es2022',
    chunkSizeWarningLimit: 20_000,
  },
  worker: { format: 'es' },
  server: {
    port: Number(process.env.SHEETS_DEV_PORT) || 5174,
    strictPort: true,
  },
})
