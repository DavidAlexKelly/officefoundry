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

/*
 * Foundry widget builds (tools/build-foundry-widgets.mjs sets
 * GENOFFICE_WIDGET_BUILD=1 and GENOFFICE_WIDGET_OUT). The output is sorted
 * into folders a reader can follow:
 *
 *   ui/      the editor's screens, ribbon, dialogs and styles
 *   logic/   document engines, file formats, converters, workers, wasm
 *   libs/    third-party libraries
 *   assets/  fonts and images
 *
 * Every script sits exactly one folder below the widget's folder, which the
 * widget runtime relies on to find that folder (widget-runtime.ts).
 */
type ChunkInfo = { name: string; isEntry: boolean; moduleIds: readonly string[] }
type AssetInfo = { names?: readonly string[] | undefined; name?: string | undefined }

export const isWidgetBuild = (): boolean => process.env.GENOFFICE_WIDGET_BUILD === '1'

/** the build's output folder: the widget staging folder in a widget build */
export function widgetOutDir(defaultDir: string): string {
  return isWidgetBuild() && process.env.GENOFFICE_WIDGET_OUT
    ? process.env.GENOFFICE_WIDGET_OUT
    : defaultDir
}

type Kind = 'ui' | 'logic' | 'libs'

function moduleKind(id: string): Kind | null {
  const path = id.replace(/\\/g, '/').replace(/^\0/, '')
  if (!path.startsWith('/')) return null // bundler helpers
  if (path.includes('/node_modules/')) return 'libs'
  if (/\/packages\/(ui|i18n)\//.test(path)) return 'ui'
  if (/worker/i.test(path)) return 'logic'
  if (/\/apps\/[^/]+\/src\/renderer\//.test(path) && !/\/renderer\/browser\//.test(path))
    return 'ui'
  return 'logic'
}

function chunkKind(chunk: ChunkInfo): Kind {
  if (chunk.isEntry) return 'ui'
  const counts = { ui: 0, logic: 0, libs: 0 }
  for (const id of chunk.moduleIds) {
    const kind = moduleKind(id)
    if (kind) counts[kind]++
  }
  if (counts.ui === 0 && counts.logic === 0) return 'libs'
  return counts.ui > counts.logic ? 'ui' : 'logic'
}

function assetFolder(asset: AssetInfo): string {
  const name = asset.names?.[0] ?? asset.name ?? ''
  if (/\.css$/i.test(name)) return 'ui'
  if (/\.(wasm|data|bin)$/i.test(name)) return 'logic'
  if (/\.(ttf|otf|woff2?|pfb|eot)$/i.test(name)) return 'assets/fonts'
  if (/\.(png|jpe?g|gif|svg|webp|ico|avif)$/i.test(name)) return 'assets/images'
  return 'assets'
}

/**
 * rollupOptions for the page in a widget build (none otherwise). `rendererRoot`
 * is the folder of the app's index.html and widget-runtime.ts: the runtime
 * becomes an entry of its own, which the manifest loads before the editor, so
 * storage, the asset folder and the Workshop bridge are ready before any of
 * the editor's modules run, whatever chunk they land in.
 */
export function widgetRollupOptions(rendererRoot: string) {
  if (!isWidgetBuild()) return {}
  return {
    input: {
      index: `${rendererRoot}/index.html`,
      'widget-runtime': `${rendererRoot}/widget-runtime.ts`,
    },
    output: {
      entryFileNames: (chunk: ChunkInfo) =>
        chunk.name === 'widget-runtime' ? 'logic/[name]-[hash].js' : 'ui/[name]-[hash].js',
      chunkFileNames: (chunk: ChunkInfo) => `${chunkKind(chunk)}/[name]-[hash].js`,
      assetFileNames: (asset: AssetInfo) => `${assetFolder(asset)}/[name]-[hash][extname]`,
    },
  }
}

/** rollupOptions for workers in a widget build: all of a worker's code is logic */
export function widgetWorkerRollupOptions() {
  if (!isWidgetBuild()) return {}
  return {
    output: {
      entryFileNames: 'logic/[name]-[hash].js',
      chunkFileNames: 'logic/[name]-[hash].js',
      assetFileNames: (asset: AssetInfo) => `${assetFolder(asset)}/[name]-[hash][extname]`,
    },
  }
}
