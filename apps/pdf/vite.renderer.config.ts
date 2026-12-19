import { dirname, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import react from '@vitejs/plugin-react'
import { defineConfig } from 'vite'
import { nodeShimAliasesWithMemfs } from '@genoffice/host/vite-browser'
import { copyPdfjsAssets } from './vite-pdfjs-assets'

// The PDF editor's own page, a static browser app for development and its
// tests. Word runs the editor inside its own page (src/embedded.tsx) and
// builds it with itself. The back end (src/main, written for Electron's main
// process) runs in the page over the in-memory file system; src/browser
// stands in for Electron.
const here = dirname(fileURLToPath(import.meta.url))

export default defineConfig({
  root: 'src/renderer',
  base: './',
  plugins: [react(), copyPdfjsAssets()],
  resolve: { alias: nodeShimAliasesWithMemfs },
  build: {
    outDir: resolve(here, 'dist'),
    emptyOutDir: true,
    target: 'es2022',
    chunkSizeWarningLimit: 20_000,
  },
  worker: { format: 'es' },
  server: {
    port: Number(process.env.PDF_DEV_PORT) || 5176,
    strictPort: true,
  },
})
