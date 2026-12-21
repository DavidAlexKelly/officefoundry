import {
  CAPTION_OF_VISUAL_ATTR,
  VISUAL_ATTR,
  VISUAL_DETAIL_ATTR,
  VISUAL_TITLE_ATTR,
} from '@genoffice/ui/html-visuals'
import { parseRtfParagraphs } from './outline-rtf'

/** One slide of an imported outline: its title and the body lines under it. */
export interface OutlineSlide {
  title: string
  bullets: { level: number; text: string }[]
  /** pictures carried in the source (data: URLs, from a web page), placed on the slide */
  pictures?: string[]
  /** a slide made for one picture of the page (its caption the body): the picture fills it */
  feature?: boolean
}

export type OutlineKind = 'tabs' | 'markdown' | 'rtf' | 'html'

export const OUTLINE_EXTENSIONS = ['txt', 'rtf', 'md', 'markdown', 'html', 'htm'] as const

export const MAX_OUTLINE_SLIDES = 500
const MAX_LEVEL = 8

/** the file's outline rule: Word files and Markdown carry headings, plain text carries tabs */
export function outlineKindFor(ext: string): OutlineKind {
  const kind = ext.toLowerCase()
  if (kind === 'html' || kind === 'htm') return 'html'
  return kind === 'txt' ? 'tabs' : kind === 'rtf' ? 'rtf' : 'markdown'
}

class Builder {
  readonly slides: OutlineSlide[] = []
  /** past the cap: the slides left out take their body lines with them */
  private full = false
  title(text: string): void {
    if (!text) return
    this.full = this.slides.length >= MAX_OUTLINE_SLIDES
    if (!this.full) this.slides.push({ title: text, bullets: [] })
  }
  bullet(level: number, text: string): void {
    if (!text || this.full) return
    if (this.slides.length === 0) return this.title(text)
    this.slides.at(-1)!.bullets.push({ level: Math.min(Math.max(level, 0), MAX_LEVEL), text })
  }
  picture(src: string): void {
    const slide = this.slides.at(-1)
    if (!slide || this.full) return
    const pictures = (slide.pictures ??= [])
    if (pictures.length < MAX_PICTURES && !pictures.includes(src)) pictures.push(src)
  }
}

/** pictures placed on one slide; more would only stack up */
const MAX_PICTURES = 4
/** a picture the file carries (never one fetched from the web) */
const INLINE_PICTURE = /^data:image\/(png|jpeg|jpg|gif|webp|bmp);base64,/i
/** what a web page shows that is not outline text */
const SKIP_TAGS = new Set([
  'SCRIPT',
  'STYLE',
  'NOSCRIPT',
  'TEMPLATE',
  'HEAD',
  'TITLE',
  'NAV',
  'FOOTER',
  'FORM',
  'BUTTON',
  'SELECT',
  'TEXTAREA',
  'INPUT',
  'IFRAME',
  'OBJECT',
  'EMBED',
  'SVG',
  'CANVAS',
  'VIDEO',
  'AUDIO',
  'ASIDE',
])
const HEADING_TAG = /^H([1-6])$/
/** blocks whose text is one line of the outline */
const TEXT_BLOCKS = new Set(['P', 'BLOCKQUOTE', 'PRE', 'DT', 'DD', 'FIGCAPTION', 'CAPTION'])

const textOf = (el: Element) => (el.textContent ?? '').replace(/\s+/g, ' ').trim()

/**
 * A web page: the page's top heading level starts a slide (h1, or h2 on a
 * page without one), each deeper heading is one level of body text, list
 * items nest under the heading above them, paragraphs and table rows are body
 * lines, and pictures the page carries are placed on the slide they follow.
 * A page without headings is an outline of paragraphs: each starts a slide.
 * Uses the page's DOMParser, which runs no script and loads nothing.
 */
function fromHtml(html: string): OutlineSlide[] {
  const doc = new DOMParser().parseFromString(html, 'text/html')
  const body = doc.body
  const pageTitle = doc.title.trim() || 'Picture'
  const levels = [1, 2, 3, 4, 5, 6].filter((n) => body.querySelector(`h${n}`))
  const top = levels[0] ?? 0
  const out = new Builder()
  let under = 0
  const line = (text: string, level: number) =>
    top === 0 ? out.title(text) : out.bullet(level, text)
  const walk = (el: Element, listDepth: number) => {
    for (const child of el.children) {
      const tag = child.tagName
      if (SKIP_TAGS.has(tag)) continue
      // a caption already carried by the picture it names
      if (child.hasAttribute(CAPTION_OF_VISUAL_ATTR)) continue
      if (tag === 'IMG' && child.hasAttribute(VISUAL_ATTR)) {
        visualSlide(child)
        under = 0
        continue
      }
      const heading = HEADING_TAG.exec(tag)
      if (heading) {
        const level = Number(heading[1])
        const text = textOf(child)
        if (!text) continue
        if (level <= top) {
          out.title(text)
          under = 0
        } else {
          out.bullet(level - top - 1, text)
          under = level - top
        }
        continue
      }
      if (tag === 'UL' || tag === 'OL') {
        walk(child, listDepth + 1)
        continue
      }
      if (tag === 'LI') {
        // the item's own text, without the lists nested in it
        const own = [...child.childNodes]
          .filter((n) => !(n instanceof Element && (n.tagName === 'UL' || n.tagName === 'OL')))
          .map((n) => n.textContent ?? '')
          .join(' ')
          .replace(/\s+/g, ' ')
          .trim()
        if (own) out.bullet(under + Math.max(listDepth - 1, 0), own)
        for (const nested of child.children) {
          if (nested.tagName === 'UL' || nested.tagName === 'OL') walk(nested, listDepth + 1)
        }
        for (const img of child.querySelectorAll('img')) addPicture(img)
        continue
      }
      if (tag === 'TR') {
        const cells = [...child.children].map(textOf).filter(Boolean)
        if (cells.length) line(cells.join(' · '), under)
        continue
      }
      if (tag === 'IMG') {
        addPicture(child)
        continue
      }
      if (TEXT_BLOCKS.has(tag)) {
        const text = textOf(child)
        if (text) line(text, under)
        for (const img of child.querySelectorAll('img')) addPicture(img)
        continue
      }
      walk(child, listDepth)
    }
  }
  // a block of the page drawn as a picture (renderPageVisuals) is a slide of
  // its own, titled by its caption; an unnamed one continues the slide before
  const visualSlide = (img: Element) => {
    const src = img.getAttribute('src')?.trim() ?? ''
    if (!INLINE_PICTURE.test(src)) return
    const title =
      img.getAttribute(VISUAL_TITLE_ATTR)?.trim() || out.slides.at(-1)?.title || pageTitle
    const before = out.slides.length
    out.title(title)
    if (out.slides.length === before) return
    out.slides.at(-1)!.feature = true
    const detail = img.getAttribute(VISUAL_DETAIL_ATTR)?.trim()
    if (detail) out.bullet(0, detail)
    out.picture(src)
  }
  const addPicture = (img: Element) => {
    const src = img.getAttribute('src')?.trim() ?? ''
    if (INLINE_PICTURE.test(src)) out.picture(src)
  }
  walk(body, 0)
  return out.slides
}

/** Plain text: a line with no tab starts a slide, each leading tab is one level deeper. */
function fromTabs(text: string): OutlineSlide[] {
  const out = new Builder()
  for (const raw of text.split(/\r?\n/)) {
    const line = raw.replace(/\s+$/, '')
    if (!line.trim()) continue
    const tabs = /^\t*/.exec(line)![0].length
    const body = line.trim()
    if (tabs === 0) out.title(body)
    else out.bullet(tabs - 1, body)
  }
  return out.slides
}

// a closing run of # counts only after a space: "# C#" is the heading C#
const HEADING = /^(#{1,6})\s+(.*?)(?:\s+#+)?\s*$/
const LIST_ITEM = /^(\s*)(?:[-*+]|\d+[.)])\s+(.*)$/

/**
 * Headings: level 1 starts a slide, each deeper heading is one level of body
 * text. List items and plain paragraphs sit under the heading above them. A
 * text without any heading is an outline of paragraphs: each starts a slide.
 */
function fromMarkdown(text: string): OutlineSlide[] {
  // what a code fence holds is not outline text, and a # in it is no heading
  let fenced = false
  const lines = text.split(/\r?\n/).filter((raw) => {
    if (/^(```|~~~)/.test(raw.trim())) {
      fenced = !fenced
      return false
    }
    return !fenced && raw.trim() !== ''
  })
  const hasHeading = lines.some((l) => HEADING.test(l.trim()))
  const out = new Builder()
  let under = 0
  for (const raw of lines) {
    const trimmed = raw.trim()
    const heading = HEADING.exec(trimmed)
    if (heading) {
      const level = heading[1]!.length
      const body = heading[2]!.trim()
      if (!body) continue
      if (level === 1) {
        out.title(body)
        under = 0
      } else {
        out.bullet(level - 2, body)
        under = level - 1
      }
      continue
    }
    const item = LIST_ITEM.exec(raw)
    if (item) {
      const indent = item[1]!.replace(/\t/g, '  ').length
      out.bullet(under + Math.floor(indent / 2), item[2]!.trim())
    } else if (hasHeading) {
      out.bullet(under, trimmed)
    } else {
      out.title(trimmed)
    }
  }
  return out.slides
}

/**
 * RTF: Heading 1 starts a slide and each deeper heading is one level of body
 * text, as in a Word outline. A file without headings is read like plain text.
 */
function fromRtf(rtf: string): OutlineSlide[] {
  const paragraphs = (parseRtfParagraphs(rtf) ?? []).filter((p) => p.text.trim())
  if (!paragraphs.some((p) => p.heading)) {
    return fromTabs(paragraphs.map((p) => '\t'.repeat(p.listLevel) + p.text).join('\n'))
  }
  const out = new Builder()
  let under = 0
  for (const p of paragraphs) {
    const body = p.text.trim()
    if (p.heading === 1) {
      out.title(body)
      under = 0
    } else if (p.heading) {
      out.bullet(p.heading - 2, body)
      under = p.heading - 1
    } else {
      out.bullet(under + p.listLevel, body)
    }
  }
  return out.slides
}

export function parseOutline(text: string, kind: OutlineKind): OutlineSlide[] {
  if (kind === 'html') return fromHtml(text)
  return kind === 'tabs' ? fromTabs(text) : kind === 'rtf' ? fromRtf(text) : fromMarkdown(text)
}

const TITLE_PH = new Set(['title', 'ctrTitle'])
const BODY_PH = new Set(['body', 'obj', ''])

/** the deck's title-and-content layout: by type, else the first with a title over a body */
export function outlineLayoutPath(
  layouts: readonly {
    path: string
    layoutType: string
    placeholders: readonly { type: string }[]
  }[],
): string | null {
  const byType = layouts.find((l) => l.layoutType === 'obj')
  if (byType) return byType.path
  const fits = layouts.find(
    (l) =>
      l.placeholders.some((p) => p.type === 'title') &&
      l.placeholders.some((p) => BODY_PH.has(p.type)),
  )
  return fits?.path ?? null
}

/** the title and body placeholders of a slide made from that layout */
export function outlinePlaceholders(
  elements: readonly { id: string; type: string; placeholder?: string }[],
): { title?: string; body?: string } {
  const texts = elements.filter((el) => el.type === 'text' || el.type === 'shape')
  const title = texts.find((el) => el.placeholder !== undefined && TITLE_PH.has(el.placeholder))
  const body = texts.find((el) => el.placeholder !== undefined && BODY_PH.has(el.placeholder))
  return { ...(title ? { title: title.id } : {}), ...(body ? { body: body.id } : {}) }
}
