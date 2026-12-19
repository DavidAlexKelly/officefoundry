import { cpSync, createReadStream, existsSync, statSync } from 'node:fs'
import { createRequire } from 'node:module'
import { dirname, join, resolve } from 'node:path'
import type { Plugin } from 'vite'

const require = createRequire(import.meta.url)
const pdfjsRoot = dirname(require.resolve('pdfjs-dist/package.json'))
const FOLDERS = ['cmaps', 'standard_fonts', 'wasm']

/**
 * PDF.js loads its CMaps, standard fonts and wasm decoders from pdfjs/ next
 * to the page: copied there by a build, served from the package in dev. The
 * PDF editor's own build uses it, and so does Word's, which runs the editor
 * in its page.
 */
export function copyPdfjsAssets(): Plugin {
  let outDir = ''
  return {
    name: 'copy-pdfjs-assets',
    configResolved(config) {
      if (config.command !== 'build') return
      outDir = resolve(config.root, config.build.outDir)
    },
    configureServer(server) {
      server.middlewares.use('/pdfjs/', (req, res, next) => {
        const sub = decodeURIComponent((req.url ?? '').split('?')[0]!)
        const file = resolve(pdfjsRoot, `.${sub}`)
        const inside = FOLDERS.some((d) => file.startsWith(join(pdfjsRoot, d) + '/'))
        if (!inside || !existsSync(file) || !statSync(file).isFile()) return next()
        createReadStream(file).pipe(res)
      })
    },
    closeBundle() {
      if (!outDir) return
      for (const sub of FOLDERS) {
        cpSync(join(pdfjsRoot, sub), join(outDir, 'pdfjs', sub), { recursive: true })
      }
    },
  }
}
