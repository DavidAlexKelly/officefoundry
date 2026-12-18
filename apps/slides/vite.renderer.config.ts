import { fileURLToPath } from 'node:url'
import react from '@vitejs/plugin-react'
import { defineConfig } from 'vite'
import {
  nodeShimAliasesWithMemfs,
  widgetOutDir,
  widgetRollupOptions,
  widgetWorkerRollupOptions,
} from '@genoffice/host/vite-browser'

// PowerPoint as a static browser app: `vite build` writes dist/ (relative URLs,
// so it can be served from any path, a Foundry widget set's included). The
// document model (src/main, shared with the desktop build) runs in the page
// over the in-memory file system; src/browser stands in for Electron.
export default defineConfig({
  root: 'src/renderer',
  base: './',
  plugins: [react()],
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
    port: Number(process.env.SLIDES_DEV_PORT) || 5175,
    strictPort: true,
  },
})
