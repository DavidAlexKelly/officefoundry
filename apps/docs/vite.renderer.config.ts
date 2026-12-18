import { fileURLToPath } from 'node:url'
import react from '@vitejs/plugin-react'
import { defineConfig } from 'vite'
import {
  nodeShimAliases,
  widgetOutDir,
  widgetRollupOptions,
  widgetWorkerRollupOptions,
} from '@genoffice/host/vite-browser'
import { prosemirrorFastSpans } from './vite-prosemirror-spans'
import { pdfEditor } from './vite-pdf-editor'

// Word as a static browser app: `vite build` writes dist/ (relative URLs, so it
// can be served from any path, a Foundry widget set's included)
export default defineConfig({
  root: 'src/renderer',
  base: './',
  plugins: [react(), prosemirrorFastSpans(), pdfEditor()],
  resolve: { alias: nodeShimAliases },
  build: {
    outDir: widgetOutDir('../../dist'),
    emptyOutDir: true,
    target: 'es2022',
    chunkSizeWarningLimit: 20_000,
    // a Foundry widget build sorts the output into ui/, logic/, libs/ and assets/
    rollupOptions: widgetRollupOptions(fileURLToPath(new URL('./src/renderer', import.meta.url))),
  },
  worker: { format: 'es', rollupOptions: widgetWorkerRollupOptions() },
  server: {
    port: Number(process.env.DOCS_DEV_PORT) || 5173,
    strictPort: true,
  },
})
