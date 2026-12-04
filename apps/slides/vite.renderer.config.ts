import react from '@vitejs/plugin-react'
import { defineConfig } from 'vite'
import { nodeShimAliasesWithMemfs } from '@genoffice/host/vite-browser'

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
    outDir: '../../dist',
    emptyOutDir: true,
    target: 'es2022',
    chunkSizeWarningLimit: 20_000,
  },
  worker: { format: 'es' },
  server: {
    port: Number(process.env.SLIDES_DEV_PORT) || 5175,
    strictPort: true,
  },
})
