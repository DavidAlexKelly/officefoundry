/**
 * Opening a web page (.html / .htm) in Word: the page becomes a new, unsaved
 * document, filled the way pasting the page into a blank document fills it
 * (the editor's own HTML paste path: headings, lists, tables, runs, links,
 * pictures). Before that the markup is made inert: DOMParser runs no script
 * and loads nothing, and what is left is only what a paste may carry.
 *
 * The editor makes no network requests, so a picture that lives on the web
 * (an http(s) or protocol-relative source) is not fetched: its alternative
 * text stands in for it. Pictures carried in the file itself (data: URLs,
 * which is how File ▸ Export as HTML writes them) come through.
 */

import { applyDocHints, type HtmlDocExtras } from './html-doc-hints'

/** larger pages are not opened (the same cap as HTML carried inside a .docx) */
export const HTML_IMPORT_MAX_CHARS = 64 * 1024 * 1024

/** elements that are dropped with everything inside them */
const DROP = new Set([
  'SCRIPT',
  'NOSCRIPT',
  'TEMPLATE',
  'IFRAME',
  'FRAME',
  'FRAMESET',
  'OBJECT',
  'EMBED',
  'APPLET',
  'LINK',
  'META',
  'BASE',
  'STYLE',
  'TITLE',
  'HEAD',
  'NAV',
  'FORM',
  'INPUT',
  'BUTTON',
  'SELECT',
  'TEXTAREA',
  'DIALOG',
  'CANVAS',
  'VIDEO',
  'AUDIO',
  'SOURCE',
  'TRACK',
  'PORTAL',
])

/** URLs a link may keep; anything else (javascript:, vbscript:, data:) is dropped */
const SAFE_HREF = /^(https?:|mailto:|tel:|#)/i
/** the picture sources that come with the file */
const INLINE_IMAGE = /^data:image\/(png|jpeg|jpg|gif|webp|bmp|svg\+xml);/i

/** Word's text column on a Letter page with 1in margins (6.5in at 96 px/in) */
const TEXT_COLUMN_PX = 624

/**
 * The size the page shows a picture at (its width and height attributes, or
 * pixel widths in its style), passed to the editor, which otherwise takes the
 * picture's own pixel size; never wider than the text column.
 */
function sizePicture(img: Element): void {
  const style = img.getAttribute('style') ?? ''
  const px = (attr: string, prop: string) => {
    const fromStyle = new RegExp(`(?:^|;)\\s*${prop}\\s*:\\s*([\\d.]+)px`, 'i').exec(style)?.[1]
    const value = Number.parseFloat(fromStyle ?? img.getAttribute(attr) ?? '')
    return Number.isFinite(value) && value > 0 ? value : null
  }
  let width = px('width', 'width')
  let height = px('height', 'height')
  if (width === null || height === null) return
  if (width > TEXT_COLUMN_PX) {
    height = (height * TEXT_COLUMN_PX) / width
    width = TEXT_COLUMN_PX
  }
  if (img.hasAttribute('data-image-meta')) return
  img.setAttribute(
    'data-image-meta',
    JSON.stringify({ imageWidthPx: Math.round(width), imageHeightPx: Math.round(height) }),
  )
}

export function isHtmlPath(name: string): boolean {
  return /\.html?$/i.test(name.trim())
}

/** the document name a web page opens under */
export function docxNameForHtml(name: string): string {
  return name.replace(/\.html?$/i, '') + '.docx'
}

/** decodes the file's bytes as its meta charset says (UTF-8 when it says nothing) */
export function decodeHtml(bytes: Uint8Array): string {
  const head = new TextDecoder('latin1').decode(bytes.subarray(0, 2048))
  const declared = /<meta[^>]+charset\s*=\s*["']?\s*([\w-]+)/i.exec(head)?.[1]
  // a byte-order mark settles it
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes)
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder('utf-16be').decode(bytes)
  try {
    return new TextDecoder(declared ?? 'utf-8').decode(bytes)
  } catch {
    return new TextDecoder('utf-8').decode(bytes)
  }
}

/**
 * The page's body made inert, as HTML for the paste path: no scripts, frames,
 * forms or handlers; links only to web, mail and in-page targets; pictures
 * only from the file itself. Returns '' when nothing is left to show.
 */
export function sanitizeHtmlForImport(html: string): string {
  return prepareHtmlForImport(html).html
}

/**
 * The page made inert (sanitizeHtmlForImport), with the document features it
 * asks for (html-doc-hints: page breaks, named styles, paragraph formatting,
 * header, footer, table of contents) read out of it first.
 */
export function prepareHtmlForImport(html: string): { html: string; extras: HtmlDocExtras } {
  const doc = new DOMParser().parseFromString(html, 'text/html')
  const extras = applyDocHints(doc.body)
  const walk = (el: Element) => {
    for (const child of [...el.children]) {
      if (DROP.has(child.tagName)) {
        child.remove()
        continue
      }
      for (const attr of [...child.attributes]) {
        const name = attr.name.toLowerCase()
        if (name.startsWith('on') || name === 'srcset' || name === 'formaction') {
          child.removeAttribute(attr.name)
        }
      }
      if (child.tagName === 'A') {
        const href = child.getAttribute('href')?.trim() ?? ''
        if (href && !SAFE_HREF.test(href)) child.removeAttribute('href')
      }
      if (child.tagName === 'IMG') {
        const src = child.getAttribute('src')?.trim() ?? ''
        if (!INLINE_IMAGE.test(src)) {
          const alt = child.getAttribute('alt')?.trim()
          if (alt) child.replaceWith(doc.createTextNode(`[${alt}]`))
          else child.remove()
          continue
        }
        sizePicture(child)
      }
      // a background picture from the web would be fetched by the page
      const style = child.getAttribute('style')
      if (style && /url\s*\(/i.test(style)) {
        child.setAttribute('style', style.replace(/[\w-]*\s*:[^;]*url\s*\([^)]*\)[^;]*;?/gi, ''))
      }
      if (child.tagName === 'SVG' || child.tagName.toLowerCase() === 'svg') {
        child.remove()
        continue
      }
      walk(child)
    }
  }
  walk(doc.body)
  const body = doc.body.innerHTML.trim()
  const shown = doc.body.textContent?.trim() || doc.body.querySelector('img, table, hr')
  return { html: shown ? body : '', extras }
}
