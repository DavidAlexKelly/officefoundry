/// <reference types="vite/client" />
/**
 * Where an editor finds the files that sit beside its page (PDF.js data, the
 * Excel engine, Word's PDF editor frame).
 *
 * In a browser tab that is the page's own folder (`document.baseURI`). In a
 * Foundry custom widget the runtime builds the page, so widget-runtime.ts sets
 * the widget's folder explicitly.
 *
 * A widget build also moves those files under `logic/` (the
 * VITE_GENOFFICE_PUBLIC_PREFIX the build sets); `publicAssetUrl` adds it.
 */
let base: string | null = null

export function setAssetBase(url: string): void {
  base = url
}

/** the folder of the editor's own files, as an absolute URL ending in '/' */
export function assetBase(): string {
  return base ?? (typeof document !== 'undefined' ? document.baseURI : '/')
}

/** URL of a file the build copied from the app's public folder (or pdfjs/) */
export function publicAssetUrl(path: string): string {
  const prefix = import.meta.env?.VITE_GENOFFICE_PUBLIC_PREFIX ?? ''
  return new URL(`${prefix}${path}`, assetBase()).href
}
