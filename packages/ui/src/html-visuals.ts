/**
 * The look of a web page, for the editors that open one (Word, PowerPoint).
 *
 * Their importers read a page's structure (headings, lists, tables, text);
 * on their own they drop its stylesheet, so a page whose content is mostly
 * visual (gradients, glows, cards drawn with CSS) arrives as bare text. This
 * lays the page out off screen with its own stylesheet, then:
 *
 * - each visual block (an element painted by a gradient or picture, or a
 *   coloured panel holding painted shapes, with little text of its own)
 *   becomes a PNG <img> drawn through an SVG foreignObject, in place, with
 *   the caption that names it (a figure's figcaption) noted on it;
 * - optionally, the text keeps the styling the stylesheet gave it (colour,
 *   size, weight, family, background), written onto it inline, since the
 *   paste paths read inline styles and not style sheets;
 * - the page's own background colour is reported.
 *
 * The page's scripts never run (DOMParser runs none, and they are removed
 * before anything is laid out), so what a script would draw (a canvas, a
 * WebGL scene) stays as the block's own background. Nothing is fetched: only
 * data: URLs are kept, in markup and in CSS. Animations are drawn paused.
 */

/** the result's markers, read by the importers */
export const VISUAL_ATTR = 'data-page-visual'
/** on a visual: what its caption calls it, and the rest of the caption */
export const VISUAL_TITLE_ATTR = 'data-page-visual-title'
export const VISUAL_DETAIL_ATTR = 'data-page-visual-detail'
/** on a caption already carried by a visual (PowerPoint skips it; Word keeps it as text) */
export const CAPTION_OF_VISUAL_ATTR = 'data-page-visual-caption'

export interface PageVisualsOptions {
  /** the window width the page is laid out at (CSS px) */
  widthPx?: number
  /** canvas pixels per CSS pixel in the pictures */
  scale?: number
  /** write the stylesheet's text styling onto the text, inline */
  inlineTextStyles?: boolean
  /** at most this many pictures (the rest stay as they are) */
  maxVisuals?: number
}

export interface PageVisuals {
  /** the page as HTML, visual blocks replaced by pictures */
  html: string
  /** how many blocks became pictures */
  visuals: number
  /** the page's background colour as #rrggbb, when it has one that is not white */
  pageColor: string | null
}

const XHTML_NS = 'http://www.w3.org/1999/xhtml'
const DEFAULT_WIDTH = 1280
const DEFAULT_SCALE = 2
const DEFAULT_MAX = 40
/** Chromium refuses canvases past this many pixels on a side */
const CANVAS_MAX_PX = 16_384
/** smaller boxes are ornaments of the text, not pictures */
const MIN_W = 48
const MIN_H = 32
/** a block with more text than this is content, kept as text */
const MAX_VISUAL_TEXT = 160
const MAX_VISUAL_H = 2400
/** a step that may wait (fonts, pictures) gives up after this */
const WAIT_MS = 3000

/** active, embedded or interactive content: gone with everything inside it */
const DROP =
  'script, noscript, template, iframe, frame, frameset, object, embed, applet, link, meta, ' +
  'base, form, input, button, select, textarea, dialog, audio, video, source, track, portal, ' +
  'animate, set, animateMotion, animateTransform'

/** CSS url(...) other than data: (and @import), so laying the page out loads nothing */
const REMOTE_URL = /url\(\s*(?!['"]?\s*data:)[^)]*\)/gi
const IMPORT_RULE = /@import[^;]*;?/gi

function stripRemote(css: string): string {
  return css.replace(IMPORT_RULE, '').replace(REMOTE_URL, 'none')
}

/** `:root`, `html` and `body` name the wrappers standing in for them */
export function rewriteSelector(selector: string): string {
  return selector
    .replace(/:root\b/g, '.pv-html')
    .replace(/(^|[\s>+~,(])html(?=$|[\s.#:[>+~,)])/g, '$1.pv-html')
    .replace(/(^|[\s>+~,(])body(?=$|[\s.#:[>+~,)])/g, '$1.pv-body')
}

function rewriteRules(rules: CSSRuleList): void {
  for (const rule of [...rules]) {
    if (rule instanceof CSSStyleRule) {
      const next = rewriteSelector(rule.selectorText)
      if (next !== rule.selectorText) rule.selectorText = next
    }
    const nested = (rule as CSSRule & { cssRules?: CSSRuleList }).cssRules
    if (nested) rewriteRules(nested)
  }
}

/** the page's style sheets as one sheet for the stand-in wrappers; null when it has none */
function pageSheet(doc: Document): { sheet: CSSStyleSheet; text: string } | null {
  const source = [...doc.querySelectorAll('style')].map((s) => s.textContent ?? '').join('\n')
  if (!source.trim()) return null
  const sheet = new CSSStyleSheet()
  try {
    sheet.replaceSync(stripRemote(source))
  } catch {
    return null
  }
  rewriteRules(sheet.cssRules)
  const text = [...sheet.cssRules].map((r) => r.cssText).join('\n')
  return { sheet, text }
}

/** the browser's defaults for html and body, which the stand-ins lack */
const BASE_CSS =
  '.pv-html{display:block;font-family:"Times New Roman",serif;font-size:16px;color:#000;' +
  'line-height:normal;text-align:start}.pv-body{display:block;margin:8px}'
/** a still picture: animations paused on their first frame, no transitions */
const FREEZE_CSS =
  '*,*::before,*::after{animation-play-state:paused!important;transition:none!important;' +
  'caret-color:transparent!important}'

function makeSheet(text: string): CSSStyleSheet {
  const sheet = new CSSStyleSheet()
  sheet.replaceSync(text)
  return sheet
}

/** someone else's markup, inert: nothing runs, nothing loads, nothing navigates */
function makeInert(body: HTMLElement): void {
  for (const el of body.querySelectorAll(DROP)) el.remove()
  for (const el of body.querySelectorAll('*')) {
    for (const attr of [...el.attributes]) {
      const name = attr.name.toLowerCase()
      const value = attr.value.trim().toLowerCase()
      if (
        name.startsWith('on') ||
        name === 'srcset' ||
        name === 'srcdoc' ||
        name === 'ping' ||
        name === 'formaction' ||
        name === 'action' ||
        name === 'poster' ||
        name === 'background'
      ) {
        el.removeAttribute(attr.name)
      } else if (name === 'src' && !value.startsWith('data:')) {
        // kept aside, put back on the way out: the importers decide what a
        // web picture becomes; laying the page out must not fetch it
        el.setAttribute('data-pv-src', attr.value)
        el.removeAttribute(attr.name)
      } else if (
        (name === 'xlink:href' || (name === 'href' && el.tagName !== 'A')) &&
        !value.startsWith('data:') &&
        !value.startsWith('#')
      ) {
        el.removeAttribute(attr.name)
      } else if (name === 'style' && /url\s*\(/i.test(attr.value)) {
        el.setAttribute('style', stripRemote(attr.value))
      }
    }
  }
}

export function alphaOf(color: string): number {
  if (!color || color === 'transparent') return 0
  const m = /rgba?\(([^)]+)\)/.exec(color)
  if (!m) return 1
  const parts = m[1]!.split(/[\s,/]+/).filter(Boolean)
  return parts.length >= 4 ? Number.parseFloat(parts[3]!) : 1
}

/** #rrggbb of an opaque-enough computed colour */
export function hexOf(color: string): string | null {
  const m = /rgba?\(([^)]+)\)/.exec(color)
  if (!m) return null
  const [r, g, b] = m[1]!
    .split(/[\s,/]+/)
    .filter(Boolean)
    .map((v) => Math.round(Number.parseFloat(v)))
  if ([r, g, b].some((v) => v === undefined || Number.isNaN(v))) return null
  return (
    '#' +
    [r, g, b].map((v) => Math.max(0, Math.min(255, v!)).toString(16).padStart(2, '0')).join('')
  )
}

function paintsImage(el: Element, pseudo?: string): boolean {
  const image = getComputedStyle(el, pseudo).backgroundImage
  return Boolean(image) && image !== 'none'
}

/** painted by a gradient or picture, on itself or its ::before/::after */
function ownPicture(el: Element): boolean {
  return paintsImage(el) || paintsImage(el, '::before') || paintsImage(el, '::after')
}

/** a shape drawn for its looks: a painted box without text, a blur, gradient text */
function isOrnament(el: Element): boolean {
  const tag = el.tagName.toLowerCase()
  if (tag === 'svg' || tag === 'canvas') return true
  if (tag === 'img') return false
  const style = getComputedStyle(el)
  if (ownPicture(el)) return true
  if (style.filter !== 'none' || (style.backdropFilter && style.backdropFilter !== 'none'))
    return true
  const clip = style.backgroundClip || style.getPropertyValue('-webkit-background-clip')
  if (clip === 'text') return true
  if (alphaOf(style.backgroundColor) > 0 && !(el.textContent ?? '').trim()) {
    const box = el.getBoundingClientRect()
    return box.width >= 8 && box.height >= 8
  }
  return false
}

const TEXT_BLOCKS = 'p, ul, ol, table, pre, blockquote, h1, h2, h3, h4, h5, h6, li, dl'

/** a block drawn for its looks rather than a container of text */
function isVisualBlock(el: Element): boolean {
  if (el.tagName === 'IMG' || el.tagName === 'FIGCAPTION') return false
  const box = el.getBoundingClientRect()
  if (box.width < MIN_W || box.height < MIN_H || box.height > MAX_VISUAL_H) return false
  const text = (el.textContent ?? '').replace(/\s+/g, ' ').trim()
  if (text.length > MAX_VISUAL_TEXT) return false
  if (el.querySelectorAll(TEXT_BLOCKS).length > 2) return false
  const tag = el.tagName.toLowerCase()
  if (tag === 'svg') return true
  if (ownPicture(el)) return true
  if (alphaOf(getComputedStyle(el).backgroundColor) === 0) return false
  for (const inner of el.querySelectorAll('*')) if (isOrnament(inner)) return true
  return false
}

function findVisualBlocks(root: Element, max: number): Element[] {
  const found: Element[] = []
  const visit = (el: Element) => {
    if (found.length >= max) return
    for (const child of el.children) {
      if (found.length >= max) return
      if (isVisualBlock(child)) found.push(child)
      else visit(child)
    }
  }
  visit(root)
  return found
}

/** a block's caption: its figure's figcaption, as a title and the rest */
function captionOf(el: Element): { caption: Element | null; title: string; detail: string } {
  const figure = el.parentElement?.closest('figure')
  const caption =
    figure && !el.contains(figure)
      ? ([...figure.children].find((c) => c.tagName === 'FIGCAPTION') ?? null)
      : null
  const clean = (s: string | null | undefined) => (s ?? '').replace(/\s+/g, ' ').trim()
  if (caption) {
    const lead = caption.firstElementChild
    // the lead's own words ("1. Linear"), not a badge nested in it
    const own = lead
      ? clean(
          [...lead.childNodes]
            .filter((n) => n.nodeType === Node.TEXT_NODE)
            .map((n) => n.textContent)
            .join(' '),
        )
      : ''
    const title = own || clean(lead?.textContent) || clean(caption.textContent)
    const all = clean(caption.textContent)
    const leadText = clean(lead?.textContent)
    const detail = lead && all.startsWith(leadText) ? all.slice(leadText.length).trim() : ''
    return { caption, title, detail }
  }
  const named =
    el.getAttribute('aria-label') ?? el.getAttribute('title') ?? clean(el.textContent).slice(0, 80)
  return { caption: null, title: clean(named), detail: '' }
}

export interface DrawOptions {
  /** canvas pixels per CSS pixel */
  scale?: number
  /** draw only the element's own paint: its children and text hidden */
  hideChildren?: boolean
  /** extra room around the box, for paint past its edges (a blur's glow) */
  outsetPx?: number
}

export interface Drawing {
  dataUrl: string
  /** the drawing's size in CSS px, and where it sits in the page's viewport */
  widthPx: number
  heightPx: number
  left: number
  top: number
}

const HIDE_ATTR = 'data-pv-hide'
const HIDE_CSS =
  `[${HIDE_ATTR}]>*{visibility:hidden!important}` +
  `[${HIDE_ATTR}]{-webkit-text-fill-color:transparent!important;text-shadow:none!important}`

/**
 * The element alone, inside stand-ins for its ancestors, drawn to a PNG over
 * its box as laid out (a transformed element's box is the area it covers).
 * Null when nothing is drawn or the browser will not draw it.
 */
export async function drawElement(
  el: Element,
  css: string,
  options: DrawOptions = {},
): Promise<Drawing | null> {
  const box = el.getBoundingClientRect()
  const outset = Math.max(0, Math.ceil(options.outsetPx ?? 0))
  const width = Math.max(1, Math.ceil(box.width)) + 2 * outset
  const height = Math.max(1, Math.ceil(box.height)) + 2 * outset
  // the element's own size before any transform, centred where it covers
  const own =
    el instanceof HTMLElement
      ? { w: el.offsetWidth, h: el.offsetHeight }
      : { w: Math.ceil(box.width), h: Math.ceil(box.height) }
  const transformed = getComputedStyle(el).transform !== 'none'
  const ownW = transformed && own.w > 0 ? own.w : Math.max(1, Math.ceil(box.width))
  const ownH = transformed && own.h > 0 ? own.h : Math.max(1, Math.ceil(box.height))
  const dx = outset + (Math.ceil(box.width) - ownW) / 2
  const dy = outset + (Math.ceil(box.height) - ownH) / 2
  // the ancestors keep their tags, classes and custom properties (selectors
  // and var() still resolve) but none of their own boxes or paint
  const neutral =
    `display:block!important;position:static!important;margin:0!important;padding:0!important;` +
    `border:0!important;width:${width}px!important;height:auto!important;min-height:0!important;` +
    `max-height:none!important;transform:none!important;filter:none!important;` +
    `background:none!important;box-shadow:none!important;overflow:visible!important;` +
    `backdrop-filter:none!important;opacity:1!important;`
  const chain: Element[] = []
  for (let a = el.parentElement; a; a = a.parentElement) {
    chain.unshift(a)
    if (a.classList.contains('pv-html')) break
  }
  let top: Element | null = null
  let parent: Element | null = null
  for (const ancestor of chain) {
    const copy = ancestor.cloneNode(false) as HTMLElement
    copy.setAttribute('style', (copy.getAttribute('style') ?? '') + ';' + neutral)
    if (parent) parent.append(copy)
    else top = copy
    parent = copy
  }
  const position = getComputedStyle(el).position
  const copy = el.cloneNode(true) as HTMLElement
  copy.setAttribute(
    'style',
    (copy.getAttribute('style') ?? '') +
      `;width:${ownW}px!important;height:${ownH}px!important;margin:0!important;` +
      `margin-left:${dx}px!important;margin-top:${dy}px!important;` +
      `box-sizing:border-box!important;flex:none!important;` +
      (position === 'static' || position === 'relative'
        ? ''
        : 'position:relative!important;inset:auto!important;'),
  )
  if (options.hideChildren) copy.setAttribute(HIDE_ATTR, '')
  if (!top || !parent) return null
  // a margin-top would collapse through the stand-ins: the last one holds it
  parent.setAttribute(
    'style',
    (parent.getAttribute('style') ?? '') + ';display:flow-root!important',
  )
  parent.append(copy)
  const style = document.createElementNS(XHTML_NS, 'style')
  style.textContent = BASE_CSS + '\n' + css + '\n' + FREEZE_CSS + HIDE_CSS
  top.prepend(style)
  top.setAttribute('xmlns', XHTML_NS)
  const xhtml = new XMLSerializer().serializeToString(top)
  const svg =
    `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}">` +
    `<foreignObject x="0" y="0" width="${width}" height="${height}">${xhtml}</foreignObject></svg>`
  const image = new Image()
  image.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`
  try {
    await image.decode()
  } catch {
    return null
  }
  const scale = options.scale ?? DEFAULT_SCALE
  const s = Math.min(scale, CANVAS_MAX_PX / width, CANVAS_MAX_PX / height)
  const canvas = document.createElement('canvas')
  canvas.width = Math.max(1, Math.round(width * s))
  canvas.height = Math.max(1, Math.round(height * s))
  const ctx = canvas.getContext('2d')
  if (!ctx) return null
  ctx.scale(s, s)
  ctx.drawImage(image, 0, 0, width, height)
  try {
    if (isBlank(ctx, canvas.width, canvas.height)) return null
    return {
      dataUrl: canvas.toDataURL('image/png'),
      widthPx: width,
      heightPx: height,
      left: box.left - outset,
      top: box.top - outset,
    }
  } catch {
    // a browser that taints foreignObject drawings: no picture
    return null
  }
}

/** nothing drawn at all (every sampled pixel transparent) */
function isBlank(ctx: CanvasRenderingContext2D, w: number, h: number): boolean {
  const data = ctx.getImageData(0, 0, w, h).data
  const step = Math.max(4, Math.floor(data.length / 4 / 4096) * 4)
  for (let i = 3; i < data.length; i += step) if (data[i]! > 0) return false
  return true
}

/** inherited text properties the paste paths read from inline styles */
const TEXT_PROPS = ['color', 'font-size', 'font-weight', 'font-style', 'font-family'] as const

const INLINE_TAGS = /^(SPAN|STRONG|B|EM|I|A|SMALL|LABEL|CODE|MARK|U|S)$/
const BLOCK_DISPLAY = /^(block|flex|grid|list-item|table)$/

/** the first named family of a font-family list; generic and system families give "" */
export function firstFamily(value: string): string {
  const first =
    value
      .split(',')[0]
      ?.trim()
      .replace(/^["']|["']$/g, '') ?? ''
  // the generic and system families mean nothing in a document
  return /^(system-ui|-apple-system|blinkmacsystemfont|ui-\w+|sans-serif|serif|monospace|cursive|fantasy)$/i.test(
    first,
  )
    ? ''
    : first
}

/** the stylesheet's styling of the text, written onto it inline */
function inlineTextStyles(root: Element, pageColor: string | null): void {
  // the root's own style is not written out (only what is inside it is), so
  // its children take what they inherit from it as their own
  const all = [...root.querySelectorAll('*')] as HTMLElement[]
  // computed first, written after, so writing never changes what is read
  const plans: [HTMLElement, string][] = []
  const breaks: HTMLElement[] = []
  for (const el of all) {
    if (el.closest(`[${VISUAL_ATTR}]`) || el.tagName === 'IMG' || el.tagName === 'BR') continue
    const style = getComputedStyle(el)
    const parentStyle = el.parentElement ? getComputedStyle(el.parentElement) : null
    const parts: string[] = []
    for (const prop of TEXT_PROPS) {
      const value = style.getPropertyValue(prop)
      if (el.parentElement !== root && parentStyle?.getPropertyValue(prop) === value) continue
      if (prop === 'font-family') {
        const family = firstFamily(value)
        if (family) parts.push(`font-family:"${family}"`)
      } else if (prop === 'color') {
        const hex = hexOf(value)
        if (hex) parts.push(`color:${hex}`)
      } else {
        parts.push(`${prop}:${value}`)
      }
    }
    const line = style.textDecorationLine
    if (
      line &&
      line !== 'none' &&
      (el.parentElement === root || parentStyle?.textDecorationLine !== line)
    )
      parts.push(`text-decoration:${line}`)
    if (alphaOf(style.backgroundColor) >= 0.5) {
      const hex = hexOf(style.backgroundColor)
      if (hex && hex !== pageColor) parts.push(`background-color:${hex}`)
    }
    if (/^(P|H[1-6]|LI|TD|TH|DIV|BLOCKQUOTE)$/.test(el.tagName)) {
      const align = style.textAlign
      if (align === 'center' || align === 'right' || align === 'justify')
        parts.push(`text-align:${align}`)
    }
    // an indent the style sheet gives a block (not a centred box's equal margins)
    if (/^(P|H[1-6]|BLOCKQUOTE|DIV)$/.test(el.tagName)) {
      const left = Number.parseFloat(style.marginLeft) || 0
      const right = Number.parseFloat(style.marginRight) || 0
      if (
        left > 0 &&
        (el.tagName === 'BLOCKQUOTE' || /^(P|H[1-6])$/.test(el.tagName) || left !== right)
      )
        parts.push(`margin-left:${left}px`)
      const indent = Number.parseFloat(style.textIndent) || 0
      if (indent !== 0) parts.push(`text-indent:${indent}px`)
    }
    // a page break the style sheet asks for (Word reads it inline)
    for (const [prop, value] of [
      ['break-before', style.breakBefore],
      ['break-after', style.breakAfter],
    ] as const) {
      if (/^(page|always|left|right|recto|verso)$/.test(value)) parts.push(`${prop}:page`)
    }
    if (parts.length) plans.push([el, parts.join(';')])
    // an inline tag the style sheet makes a block (a caption's <strong>) ends
    // its line: the paste paths read the tag, not the display
    if (INLINE_TAGS.test(el.tagName) && BLOCK_DISPLAY.test(style.display) && el.nextSibling)
      breaks.push(el)
  }
  for (const el of breaks) el.after(document.createElement('br'))
  for (const [el, text] of plans) {
    const own = (el.getAttribute('style') ?? '').trim()
    el.setAttribute('style', own ? `${text};${own}` : text)
  }
}

function pageColorOf(htmlEl: Element, bodyEl: Element): string | null {
  for (const el of [bodyEl, htmlEl]) {
    const bg = getComputedStyle(el).backgroundColor
    if (alphaOf(bg) >= 0.5) {
      const hex = hexOf(bg)
      return hex && hex !== '#ffffff' ? hex : null
    }
  }
  return null
}

async function settle(root: ParentNode): Promise<void> {
  const waits: Promise<unknown>[] = [document.fonts?.ready ?? Promise.resolve()]
  for (const img of root.querySelectorAll('img')) waits.push(img.decode().catch(() => undefined))
  await Promise.race([Promise.all(waits), new Promise((resolve) => setTimeout(resolve, WAIT_MS))])
  await new Promise((resolve) => requestAnimationFrame(() => resolve(undefined)))
}

export interface LayoutOptions {
  /** the window width the page is laid out at (CSS px) */
  widthPx?: number
  /** more style, after the page's own (sizes the caller needs) */
  extraCss?: string
  /** lay out a page that has no style sheet of its own too */
  withoutSheet?: boolean
}

/** a page laid out off screen, inert; dispose() takes it away */
export interface LaidOutPage {
  title: string
  lang: string | null
  /** stand-ins for <html> and <body> */
  htmlEl: HTMLElement
  bodyEl: HTMLElement
  /** the style the page is drawn with (for drawElement) */
  css: string
  dispose(): void
}

/**
 * The page laid out off screen with its own style sheet, inert (see the file
 * comment). Null when there is no document to lay it out in, or the page has
 * no style sheet and `withoutSheet` is not set.
 */
export async function layOutPage(
  html: string,
  options: LayoutOptions = {},
): Promise<LaidOutPage | null> {
  if (typeof document === 'undefined' || typeof CSSStyleSheet === 'undefined') return null
  const doc = new DOMParser().parseFromString(html, 'text/html')
  const styles = pageSheet(doc) ?? (options.withoutSheet ? { sheet: null, text: '' } : null)
  if (!styles) return null
  const width = options.widthPx ?? DEFAULT_WIDTH
  makeInert(doc.body)
  const extra = options.extraCss ? makeSheet(options.extraCss) : null

  const host = document.createElement('div')
  host.setAttribute('aria-hidden', 'true')
  host.style.cssText = `position:fixed;left:${-(width + 4000)}px;top:0;width:${width}px;pointer-events:none;contain:layout style`
  const shadow = host.attachShadow({ mode: 'open' })
  shadow.adoptedStyleSheets = [
    makeSheet(':host{all:initial;display:block}' + BASE_CSS),
    ...(styles.sheet ? [styles.sheet] : []),
    ...(extra ? [extra] : []),
    makeSheet(FREEZE_CSS),
  ]
  const htmlEl = document.createElement('div')
  const bodyEl = document.createElement('div')
  for (const [from, to] of [
    [doc.documentElement, htmlEl],
    [doc.body, bodyEl],
  ] as const) {
    for (const attr of from.attributes) {
      if (
        attr.name === 'class' ||
        attr.name === 'id' ||
        attr.name === 'style' ||
        attr.name === 'lang' ||
        attr.name === 'dir'
      )
        to.setAttribute(attr.name, attr.value)
    }
  }
  htmlEl.classList.add('pv-html')
  bodyEl.classList.add('pv-body')
  for (const node of [...doc.body.childNodes]) bodyEl.append(document.importNode(node, true))
  htmlEl.append(bodyEl)
  shadow.append(htmlEl)
  document.body.append(host)
  try {
    await settle(shadow)
  } catch {
    host.remove()
    return null
  }
  return {
    title: doc.title,
    lang: doc.documentElement.getAttribute('lang'),
    htmlEl,
    bodyEl,
    css: styles.text + (options.extraCss ? '\n' + options.extraCss : ''),
    dispose: () => host.remove(),
  }
}

/**
 * The page with its visual blocks drawn as pictures (see the file comment).
 * A page without a style sheet comes back unchanged, as does any page when
 * the browser cannot lay it out.
 */
export async function renderPageVisuals(
  html: string,
  options: PageVisualsOptions = {},
): Promise<PageVisuals> {
  const unchanged: PageVisuals = { html, visuals: 0, pageColor: null }
  const page = await layOutPage(html, { widthPx: options.widthPx }).catch(() => null)
  if (!page) return unchanged
  const { htmlEl, bodyEl, title, lang } = page
  try {
    const pageColor = pageColorOf(htmlEl, bodyEl)
    const blocks = findVisualBlocks(bodyEl, options.maxVisuals ?? DEFAULT_MAX)
    const drawn: [Element, HTMLImageElement][] = []
    for (const block of blocks) {
      const picture = await drawElement(block, page.css, { scale: options.scale })
      if (!picture) continue
      const { caption, title: name, detail } = captionOf(block)
      const img = document.createElement('img')
      img.src = picture.dataUrl
      img.width = picture.widthPx
      img.height = picture.heightPx
      img.alt = name
      img.setAttribute(VISUAL_ATTR, '')
      if (name) img.setAttribute(VISUAL_TITLE_ATTR, name)
      if (detail) img.setAttribute(VISUAL_DETAIL_ATTR, detail)
      caption?.setAttribute(CAPTION_OF_VISUAL_ATTR, '')
      drawn.push([block, img])
    }
    for (const [block, img] of drawn) block.replaceWith(img)
    if (options.inlineTextStyles) inlineTextStyles(bodyEl, pageColor)
    for (const el of bodyEl.querySelectorAll('[data-pv-src]')) {
      el.setAttribute('src', el.getAttribute('data-pv-src') ?? '')
      el.removeAttribute('data-pv-src')
    }
    const escape = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;')
    const out =
      `<!DOCTYPE html><html${lang ? ` lang="${escape(lang).replace(/"/g, '&quot;')}"` : ''}>` +
      `<head><meta charset="utf-8"><title>${escape(title)}</title></head>` +
      `<body>${bodyEl.innerHTML}</body></html>`
    return { html: out, visuals: drawn.length, pageColor }
  } catch {
    return unchanged
  } finally {
    page.dispose()
  }
}
