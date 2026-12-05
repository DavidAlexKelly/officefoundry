/**
 * w:altChunk HTML, made into a small .docx in the page. The desktop build ran
 * the HTML app's html2docx chain in a hidden window; the browser build reads
 * the markup with DOMParser (which runs no script and loads nothing) and keeps
 * what a chunk mostly holds: paragraphs, headings, lists, line breaks, tables
 * and bold / italic / underline / strike / sub- and superscript runs. The
 * chunk part itself is kept as it was and written back on save.
 */
import JSZip from 'jszip'

/** the desktop's cap: larger markup is not converted */
export const ALT_CHUNK_HTML_MAX_CHARS = 64 * 1024 * 1024

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

interface RunStyle {
  b?: true
  i?: true
  u?: true
  strike?: true
  vertAlign?: 'superscript' | 'subscript'
  mono?: true
}

const BLOCK = new Set([
  'ADDRESS',
  'ARTICLE',
  'ASIDE',
  'BLOCKQUOTE',
  'DD',
  'DIV',
  'DL',
  'DT',
  'FIGCAPTION',
  'FIGURE',
  'FOOTER',
  'H1',
  'H2',
  'H3',
  'H4',
  'H5',
  'H6',
  'HEADER',
  'HR',
  'LI',
  'MAIN',
  'NAV',
  'OL',
  'P',
  'PRE',
  'SECTION',
  'TABLE',
  'UL',
])
const SKIPPED = new Set([
  'SCRIPT',
  'STYLE',
  'TEMPLATE',
  'NOSCRIPT',
  'HEAD',
  'TITLE',
  'META',
  'LINK',
])

const escapeXml = (text: string): string =>
  text.replace(/[<>&"]/g, (c) => ({ '<': '&lt;', '>': '&gt;', '&': '&amp;', '"': '&quot;' })[c]!)

/** characters XML 1.0 does not allow in a document */
const stripInvalid = (text: string): string =>
  [...text]
    .filter((c) => {
      const code = c.charCodeAt(0)
      return code >= 0x20 || code === 0x09 || code === 0x0a || code === 0x0d
    })
    .join('')

function runXml(text: string, style: RunStyle): string {
  const props = [
    style.mono ? '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Courier New"/>' : '',
    style.b ? '<w:b/>' : '',
    style.i ? '<w:i/>' : '',
    style.strike ? '<w:strike/>' : '',
    style.u ? '<w:u w:val="single"/>' : '',
    style.vertAlign ? `<w:vertAlign w:val="${style.vertAlign}"/>` : '',
  ].join('')
  return `<w:r>${props ? `<w:rPr>${props}</w:rPr>` : ''}<w:t xml:space="preserve">${escapeXml(stripInvalid(text))}</w:t></w:r>`
}

const BREAK_RUN = '<w:r><w:br/></w:r>'

function styleOf(el: Element, inherited: RunStyle): RunStyle {
  const next: RunStyle = { ...inherited }
  switch (el.tagName) {
    case 'B':
    case 'STRONG':
      next.b = true
      break
    case 'I':
    case 'EM':
    case 'CITE':
    case 'DFN':
      next.i = true
      break
    case 'U':
    case 'INS':
      next.u = true
      break
    case 'S':
    case 'STRIKE':
    case 'DEL':
      next.strike = true
      break
    case 'SUP':
      next.vertAlign = 'superscript'
      break
    case 'SUB':
      next.vertAlign = 'subscript'
      break
    case 'CODE':
    case 'KBD':
    case 'SAMP':
    case 'TT':
      next.mono = true
      break
  }
  const css = (el.getAttribute('style') ?? '').toLowerCase()
  if (/font-weight\s*:\s*(bold|[6-9]00)/.test(css)) next.b = true
  if (/font-style\s*:\s*italic/.test(css)) next.i = true
  if (/text-decoration[^;]*underline/.test(css)) next.u = true
  if (/text-decoration[^;]*line-through/.test(css)) next.strike = true
  return next
}

interface Para {
  style?: string
  runs: string[]
}

class Writer {
  readonly body: string[] = []
  private para: Para | null = null
  private pre = 0

  constructor(private readonly depthLimit = 64) {}

  private open(style?: string): Para {
    if (!this.para) this.para = { style, runs: [] }
    return this.para
  }

  /** ends the paragraph being written, if it holds anything */
  flush(): void {
    const para = this.para
    this.para = null
    if (!para || para.runs.length === 0) return
    const pPr = para.style ? `<w:pPr><w:pStyle w:val="${para.style}"/></w:pPr>` : ''
    this.body.push(`<w:p>${pPr}${para.runs.join('')}</w:p>`)
  }

  text(raw: string, style: RunStyle, paraStyle?: string): void {
    const text = this.pre > 0 ? raw : raw.replace(/\s+/g, ' ')
    if (!text) return
    const para = this.open(paraStyle)
    // a paragraph does not start with the space between two tags
    const leading = para.runs.length === 0 && this.pre === 0 ? text.replace(/^ /, '') : text
    if (!leading) return
    if (this.pre > 0) {
      leading.split('\n').forEach((line, index) => {
        if (index > 0) para.runs.push(BREAK_RUN)
        if (line) para.runs.push(runXml(line, style))
      })
    } else para.runs.push(runXml(leading, style))
  }

  lineBreak(paraStyle?: string): void {
    this.open(paraStyle).runs.push(BREAK_RUN)
  }

  /** the children of `el` into the document */
  walk(el: Element, style: RunStyle, paraStyle: string | undefined, depth: number): void {
    if (depth > this.depthLimit) return
    for (const node of el.childNodes) {
      if (node.nodeType === 3) {
        this.text(node.textContent ?? '', style, paraStyle)
        continue
      }
      if (node.nodeType !== 1) continue
      this.element(node as Element, style, paraStyle, depth + 1)
    }
  }

  private element(
    el: Element,
    style: RunStyle,
    paraStyle: string | undefined,
    depth: number,
  ): void {
    const tag = el.tagName
    if (SKIPPED.has(tag)) return
    if (tag === 'BR') return this.lineBreak(paraStyle)
    if (tag === 'IMG') {
      const alt = el.getAttribute('alt')
      if (alt) this.text(alt, style, paraStyle)
      return
    }
    if (tag === 'TABLE') {
      this.flush()
      this.table(el, style, depth)
      return
    }
    if (!BLOCK.has(tag)) {
      this.walk(el, styleOf(el, style), paraStyle, depth)
      return
    }
    this.flush()
    if (tag === 'HR') return
    const heading = /^H([1-6])$/.exec(tag)
    const own = heading ? `Heading${heading[1]}` : paraStyle
    if (tag === 'LI') {
      const list = el.parentElement
      const ordered = list?.tagName === 'OL'
      const index = list ? [...list.children].filter((c) => c.tagName === 'LI').indexOf(el) : 0
      const start = Number(list?.getAttribute('start') ?? 1) || 1
      this.text(ordered ? `${start + index}. ` : '• ', {}, own)
      // the marker's own trailing space is kept, not folded into the text after it
    }
    if (tag === 'PRE') this.pre++
    this.walk(el, styleOf(el, style), own, depth)
    if (tag === 'PRE') this.pre--
    this.flush()
  }

  private table(el: Element, style: RunStyle, depth: number): void {
    const rows = [...el.querySelectorAll('tr')].filter((tr) => tr.closest('table') === el)
    if (rows.length === 0) return
    const columns = Math.max(
      1,
      ...rows.map((tr) =>
        [...tr.children]
          .filter((c) => c.tagName === 'TD' || c.tagName === 'TH')
          .reduce((n, c) => n + (Number(c.getAttribute('colspan')) || 1), 0),
      ),
    )
    const width = Math.floor(9000 / columns)
    const out: string[] = [
      '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>',
      ...['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(
        (side) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`,
      ),
      '</w:tblBorders></w:tblPr><w:tblGrid>',
      ...Array.from({ length: columns }, () => `<w:gridCol w:w="${width}"/>`),
      '</w:tblGrid>',
    ]
    for (const tr of rows) {
      out.push('<w:tr>')
      const cells = [...tr.children].filter((c) => c.tagName === 'TD' || c.tagName === 'TH')
      let filled = 0
      for (const cell of cells) {
        const span = Math.max(1, Number(cell.getAttribute('colspan')) || 1)
        filled += span
        const inner = new Writer(this.depthLimit)
        inner.walk(cell, cell.tagName === 'TH' ? { ...style, b: true } : style, undefined, depth)
        inner.flush()
        const content = inner.body.length > 0 ? inner.body.join('') : '<w:p/>'
        const grid = span > 1 ? `<w:gridSpan w:val="${span}"/>` : ''
        out.push(
          `<w:tc><w:tcPr><w:tcW w:w="${width * span}" w:type="dxa"/>${grid}</w:tcPr>${content}</w:tc>`,
        )
      }
      for (; filled < columns; filled++)
        out.push(`<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr><w:p/></w:tc>`)
      out.push('</w:tr>')
    }
    out.push('</w:tbl>')
    this.body.push(out.join(''))
  }
}

const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  `<w:styles xmlns:w="${W}">` +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
  [1, 2, 3, 4, 5, 6]
    .map(
      (level) =>
        `<w:style w:type="paragraph" w:styleId="Heading${level}"><w:name w:val="heading ${level}"/>` +
        `<w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>` +
        `<w:pPr><w:keepNext/><w:outlineLvl w:val="${level - 1}"/></w:pPr>` +
        `<w:rPr><w:b/><w:sz w:val="${[32, 28, 26, 24, 22, 22][level - 1]}"/></w:rPr></w:style>`,
    )
    .join('') +
  '</w:styles>'

/** the chunk's markup as a .docx; null when there is nothing to show or it is too large */
export async function altChunkHtmlToDocx(html: string): Promise<Uint8Array | null> {
  if (typeof html !== 'string' || !html.trim() || html.length > ALT_CHUNK_HTML_MAX_CHARS)
    return null
  const doc = new DOMParser().parseFromString(html, 'text/html')
  const writer = new Writer()
  writer.walk(doc.body, {}, undefined, 0)
  writer.flush()
  if (writer.body.length === 0) return null
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
      '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
      '</Types>',
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      '</Relationships>',
  )
  zip.file(
    'word/_rels/document.xml.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '</Relationships>',
  )
  zip.file('word/styles.xml', STYLES)
  zip.file(
    'word/document.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<w:document xmlns:w="${W}"><w:body>${writer.body.join('')}</w:body></w:document>`,
  )
  return zip.generateAsync({ type: 'uint8array' })
}
