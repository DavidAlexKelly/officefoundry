import { fileURLToPath } from 'node:url'
import type { Alias } from 'vite'

/**
 * Vite aliases that let the engines shared with the desktop build run in the
 * page and its workers: node built-ins resolve to small browser shims
 * (src/node-shims). Each app entry imports '@genoffice/host/buffer-global'
 * first so Buffer exists before engine code runs.
 */
const shim = (name: string) =>
  fileURLToPath(new URL(`./src/node-shims/${name}.ts`, import.meta.url))

export const nodeShimAliases: Alias[] = [
  { find: /^(node:)?zlib$/, replacement: shim('zlib') },
  { find: /^(node:)?crypto$/, replacement: shim('crypto') },
  { find: /^(node:)?path$/, replacement: shim('path') },
  { find: /^(node:)?url$/, replacement: shim('url') },
  {
    find: /^(node:)?(fs|fs\/promises|os|stream|stream\/promises)$/,
    replacement: shim('unavailable'),
  },
  {
    find: /^(node:)?buffer$/,
    replacement: fileURLToPath(new URL('../../node_modules/buffer/index.js', import.meta.url)),
  },
]

/**
 * The same shims, with node:fs served by the in-memory file system
 * (src/node-shims/memfs.ts) instead of failing: for code that shares the
 * desktop build's file-based pipelines (the Excel worker, the PowerPoint
 * document model). Files live in memory only; the host stores documents.
 */
export const nodeShimAliasesWithMemfs: Alias[] = [
  { find: /^(node:)?fs(\/promises)?$/, replacement: shim('memfs') },
  ...nodeShimAliases,
]
