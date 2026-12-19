import { fileURLToPath } from 'node:url'
import react from '@vitejs/plugin-react'
import { defineConfig } from 'vite'
import {
  nodeShimAliasesWithMemfs,
  widgetOutDir,
  widgetRollupOptions,
  widgetWorkerRollupOptions,
} from '@genoffice/host/vite-browser'
import { copyPdfjsAssets } from '../pdf/vite-pdfjs-assets'
import { prosemirrorFastSpans } from './vite-prosemirror-spans'

// Word as a static browser app: `vite build` writes dist/ (relative URLs, so it
// can be served from any path, a Foundry widget set's included).
//
// Word opens PDFs in the PDF editor (apps/pdf), which runs inside Word's page
// and is built with it: its back end reads and writes the in-memory file
// system (node:fs), and PDF.js loads its data from pdfjs/ next to the page.
export default defineConfig({
  root: 'src/renderer',
  base: './',
  plugins: [react(), prosemirrorFastSpans(), copyPdfjsAssets()],
  resolve: { alias: nodeShimAliasesWithMemfs },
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
