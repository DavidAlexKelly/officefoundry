/**
 * The document features a web page can ask Word for (see docs/ai-html.md):
 * what HTML alone has no word for, carried as ordinary markup and CSS that
 * Word turns into the real thing.
 *
 * - `@page { size; margin }` sets the paper and margins;
 * - `break-before: page` (or `page-break-before: always`, or an
 *   `<hr data-page-break>` between two blocks) starts a new page;
 * - `data-style="Quote"` gives a paragraph that named style;
 * - text-align, margin-left, text-indent, margin-top/-bottom and a
 *   background colour on a paragraph become its own formatting;
 * - `<header data-doc-header>` / `<footer data-doc-footer>` are the page
 *   header and footer, `{PAGE}` and `{NUMPAGES}` in them the page fields;
 * - `<nav data-toc>` is where the table of contents goes.
 *
 * Paragraph formatting is written as the editor's own clipboard attribute
 * (data-para JSON), which its paste path reads back as paragraph properties.
 */

import type { HtmlDocExtras, PageSetup } from '../shared/ipc'

export type { HtmlDocExtras, PageSetup }

/** the text of the paragraph standing in for the table of contents until it is built */
export const TOC_MARK = '\u2063TOC\u2063'

const TWIPS_PER: Record<string, number> = {
  in: 1440,
  cm: 1440 / 2.54,
  mm: 1440 / 25.4,
  pt: 20,
  pc: 240,
  px: 15,
  em: 240,
  rem: 240,
}

/** a CSS length as twips (unitless 0 allowed); null when it is not a plain length */
export function cssLengthTwips(value: string): number | null {
  const m = /^\s*(-?[\d.]+)\s*(in|cm|mm|pt|pc|px|em|rem)?\s*$/i.exec(value)
  if (!m) return null
  const n = Number.parseFloat(m[1]!)
  if (!Number.isFinite(n)) return null
  const unit = m[2]?.toLowerCase()
  if (!unit) return n === 0 ? 0 : null
  return Math.round(n * TWIPS_PER[unit]!)
}

/** named paper sizes, portrait, in twips */
const PAPER: Record<string, [number, number]> = {
  a3: [16838, 23811],
  a4: [11906, 16838],
  a5: [8391, 11906],
  b5: [9978, 14173],
  letter: [12240, 15840],
  legal: [12240, 20160],
  ledger: [15840, 24480],
}

/** the page setup an `@page` rule in the page's style sheets asks for */
export function pageSetupOf(html: string): PageSetup | undefined {
  const doc = new DOMParser().parseFromString(html, 'text/html')
  const css = [...doc.querySelectorAll('style')].map((s) => s.textContent ?? '').join('\n')
  const rule = /@page\s*(?::first|:left|:right)?\s*\{([^}]*)\}/i.exec(css)?.[1]
  if (!rule) return undefined
  const decl = (name: string) =>
    new RegExp(`(?:^|;)\\s*${name}\\s*:\\s*([^;]+)`, 'i').exec(rule)?.[1]?.trim()
  const out: PageSetup = {}
  const size = decl('size')
  if (size) {
    const words = size.toLowerCase().split(/\s+/)
    out.landscape = words.includes('landscape')
    const named = words.find((w) => PAPER[w])
    if (named) [out.widthTw, out.heightTw] = PAPER[named]!
    const lengths = words.map(cssLengthTwips).filter((v): v is number => v !== null && v > 0)
    if (lengths.length >= 1) {
      out.widthTw = lengths[0]
      out.heightTw = lengths[1] ?? lengths[0]
      if (out.widthTw! > out.heightTw!) out.landscape = true
    }
    // a named paper turned on its side
    if (out.landscape && out.widthTw && out.heightTw && out.widthTw < out.heightTw)
      [out.widthTw, out.heightTw] = [out.heightTw, out.widthTw]
  }
  const margin = decl('margin')
  const sides = margin?.split(/\s+/).map(cssLengthTwips)
  if (sides && sides.every((v) => v !== null && v >= 0)) {
    const [t, r = t, b = t, l = r] = sides as number[]
    out.margins = { top: t!, right: r!, bottom: b!, left: l! }
  }
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    const one = decl(`margin-${side}`)
    const tw = one ? cssLengthTwips(one) : null
    if (tw !== null && tw >= 0) {
      out.margins ??= { top: 1440, right: 1440, bottom: 1440, left: 1440 }
      out.margins[side] = tw
    }
  }
  return Object.keys(out).length > 0 && (out.widthTw || out.margins || out.landscape)
    ? out
    : undefined
}

/** blocks the editor reads as paragraphs, which take formatting */
const PARAGRAPH = /^(P|H[1-6]|LI)$/
/** the style names a page may give; spaces are dropped (Intense Quote → IntenseQuote) */
const styleIdOf = (name: string) => name.replace(/\s+/g, '')

function declOf(style: string, name: string): string | undefined {
  return new RegExp(`(?:^|;)\\s*${name}\\s*:\\s*([^;]+)`, 'i').exec(style)?.[1]?.trim()
}

const breaksBefore = (style: string) =>
  /^(page|always|left|right|recto|verso)$/i.test(
    declOf(style, 'break-before') ?? declOf(style, 'page-break-before') ?? '',
  )
const breaksAfter = (style: string) =>
  /^(page|always|left|right|recto|verso)$/i.test(
    declOf(style, 'break-after') ?? declOf(style, 'page-break-after') ?? '',
  )

const isPageBreakMarker = (el: Element) =>
  el.hasAttribute('data-page-break') ||
  (el.tagName === 'HR' && /\bpage-break\b/.test(el.getAttribute('class') ?? ''))

const BLOCK =
  /^(P|H[1-6]|UL|OL|LI|DL|DT|DD|TABLE|DIV|BLOCKQUOTE|PRE|SECTION|ARTICLE|ASIDE|FIGURE|FIGCAPTION|HEADER|FOOTER|MAIN|NAV|HR|FORM|ADDRESS|DETAILS|SUMMARY)$/
const BARE_TEXT_HOLDER = /^(DIV|BLOCKQUOTE|SECTION|ARTICLE|ASIDE|ADDRESS|FIGCAPTION)$/

/** a block holding text and inline tags only */
function holdsOnlyText(el: Element): boolean {
  if (!BARE_TEXT_HOLDER.test(el.tagName)) return false
  if (
    ![...el.childNodes].some((n) => n.nodeType === 3 && (n.textContent ?? '').trim()) &&
    !el.children.length
  )
    return false
  for (const child of el.querySelectorAll('*'))
    if (BLOCK.test(child.tagName) || child.tagName === 'IMG') return false
  return (el.textContent ?? '').trim().length > 0
}

/** the first paragraph at or inside `el` */
function firstParagraph(el: Element): Element | null {
  if (PARAGRAPH.test(el.tagName)) return el
  for (const child of el.children) {
    const found = firstParagraph(child)
    if (found) return found
  }
  return null
}

function mergePara(el: Element, attrs: Record<string, unknown>): void {
  let current: Record<string, unknown> = {}
  try {
    current = JSON.parse(el.getAttribute('data-para') ?? '{}') as Record<string, unknown>
  } catch {
    /* a page's own data-para that is not ours: replaced */
  }
  el.setAttribute('data-para', JSON.stringify({ ...current, ...attrs }))
}

/** a paragraph's own formatting, from its inline style and data-style */
function paragraphAttrs(el: Element): Record<string, unknown> {
  const style = el.getAttribute('style') ?? ''
  const attrs: Record<string, unknown> = {}
  const named = el.getAttribute('data-style')?.trim()
  if (named) attrs.styleId = styleIdOf(named)
  const align = declOf(style, 'text-align')?.toLowerCase()
  if (align === 'center' || align === 'right' || align === 'justify') attrs.align = align
  else if (align === 'left' || align === 'start') attrs.align = 'left'
  const indent = declOf(style, 'margin-left') ?? declOf(style, 'padding-left')
  const left = indent ? cssLengthTwips(indent) : null
  if (left !== null && left > 0) attrs.indentLeft = left
  const first = declOf(style, 'text-indent')
  const firstTw = first ? cssLengthTwips(first) : null
  if (firstTw !== null && firstTw !== 0) attrs.indentFirstLine = firstTw
  const before = declOf(style, 'margin-top')
  const beforeTw = before ? cssLengthTwips(before) : null
  if (beforeTw !== null && beforeTw >= 0) attrs.spaceBefore = beforeTw
  const after = declOf(style, 'margin-bottom')
  const afterTw = after ? cssLengthTwips(after) : null
  if (afterTw !== null && afterTw >= 0) attrs.spaceAfter = afterTw
  const bg = declOf(style, 'background-color') ?? declOf(style, 'background')
  const hex = bg && /^#([0-9a-f]{6})$/i.exec(bg)?.[1]
  if (hex) attrs.shadingFill = hex.toUpperCase()
  return attrs
}

/** the lines of a header or footer element: one per block or <br> */
function linesOf(el: Element): string {
  const lines: string[] = []
  let line = ''
  const walk = (node: Node) => {
    if (node.nodeType === Node.TEXT_NODE) {
      line += (node.textContent ?? '').replace(/\s+/g, ' ')
      return
    }
    if (!(node instanceof Element)) return
    if (node.tagName === 'BR') {
      lines.push(line.trim())
      line = ''
      return
    }
    const block = /^(P|DIV|H[1-6]|LI|SECTION)$/.test(node.tagName)
    if (block && line.trim()) {
      lines.push(line.trim())
      line = ''
    }
    for (const child of node.childNodes) walk(child)
    if (block) {
      lines.push(line.trim())
      line = ''
    }
  }
  walk(el)
  if (line.trim()) lines.push(line.trim())
  return lines.filter(Boolean).join('\n')
}

/**
 * Takes the document features out of the page's body (header, footer, table
 * of contents, page breaks) and writes paragraph formatting as data-para, in
 * place. Returns what is applied after the paste.
 */
export function applyDocHints(body: HTMLElement): HtmlDocExtras {
  const extras: HtmlDocExtras = {}
  const header = body.querySelector('[data-doc-header]')
  if (header) {
    extras.header = linesOf(header)
    header.remove()
  }
  const footer = body.querySelector('[data-doc-footer]')
  if (footer) {
    extras.footer = linesOf(footer)
    footer.remove()
  }
  const toc = body.querySelector('[data-toc]')
  if (toc) {
    const p = body.ownerDocument.createElement('p')
    p.textContent = TOC_MARK
    toc.replaceWith(p)
    extras.toc = true
  }

  // page breaks: on the block itself, after a block, or a marker between two
  let pending = false
  const walk = (el: Element) => {
    for (const child of [...el.children]) {
      if (isPageBreakMarker(child)) {
        pending = true
        child.remove()
        continue
      }
      const style = child.getAttribute('style') ?? ''
      if (pending || breaksBefore(style)) {
        const target = firstParagraph(child)
        if (target) {
          mergePara(target, { pageBreakBefore: true })
          pending = false
        }
      }
      if (!PARAGRAPH.test(child.tagName) && holdsOnlyText(child)) {
        // a block of bare text (a <blockquote>, a <div>) is one paragraph:
        // made one, so its formatting has a paragraph to go on
        const p = child.ownerDocument.createElement('p')
        for (const name of ['style', 'data-style', 'data-para'])
          if (child.hasAttribute(name)) p.setAttribute(name, child.getAttribute(name)!)
        p.append(...child.childNodes)
        child.append(p)
        if (pending || breaksBefore(style)) {
          mergePara(p, { pageBreakBefore: true })
          pending = false
        }
        const attrs = paragraphAttrs(p)
        if (Object.keys(attrs).length > 0) mergePara(p, attrs)
      } else if (PARAGRAPH.test(child.tagName)) {
        const attrs = paragraphAttrs(child)
        if (Object.keys(attrs).length > 0) mergePara(child, attrs)
      } else {
        // a named style on a container names each paragraph directly in it
        const named = child.getAttribute('data-style')
        if (named) {
          for (const inner of child.children)
            if (PARAGRAPH.test(inner.tagName) && !inner.hasAttribute('data-style'))
              inner.setAttribute('data-style', named)
        }
        walk(child)
      }
      if (breaksAfter(style)) pending = true
    }
  }
  walk(body)
  return extras
}
