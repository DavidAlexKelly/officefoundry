/**
 * Code listings: text set in a monospace face keeps its lines. The paragraph
 * pass joins lines that wrap into each other, which is right for prose and
 * wrong for code: a listing reflowed into running text loses its line
 * structure and its indentation, and a blank line inside it splits it into
 * separate paragraphs.
 *
 * A block whose text is mostly monospace becomes one preformatted block:
 * every line after the first starts on a line of its own (<w:br/>), its
 * indentation comes back as spaces measured from the listing's left edge,
 * and the blank lines between code lines come back as empty lines. Adjacent
 * code blocks split at such a blank line are joined first.
 */
import { median, rectUnionAll } from '../geometry'
import type { Fill, Line, PageBlock, Span, TextBlock } from '../ir'

/** family names of monospace faces (subset prefixes are already stripped) */
const MONO_FAMILY_RE =
  /mono|courier|consol|menlo|monaco|inconsolata|fira ?code|source ?code|jetbrains|lucida ?console|lucida ?sans ?typewriter|andale|cousine|hack\b|ocr-?[ab]|typewriter|fixed(sys)?|pt ?mono|sf ?mono|cascadia|iosevka|terminal|letter ?gothic|prestige|nimbus ?mono/i

/**
 * well-known proportional families: the pitch fallback is for faces whose
 * name tells nothing (embedded subsets renamed F1, T3…), never for these
 */
const PROPORTIONAL_FAMILY_RE =
  /arial|helvet|times|calibri|cambria|georgia|verdana|tahoma|trebuchet|segoe|roboto(?! ?mono)|open ?sans|garamond|palatino|book ?antiqua|century|franklin|gill|futura|myriad|minion|frutiger|optima|candara|corbel|constantia|liberation ?(sans|serif)|dejavu ?(sans|serif)(?! ?mono)|noto ?(sans|serif)(?! ?mono)|carlito|caladea|inter\b|lato|source ?(sans|serif)|nimbus ?(sans|roman)|symbol|wingdings|cid/i

/** a block is code when at least this share of its characters is monospace */
const MONO_SHARE_MIN = 0.8
/**
 * fallback for faces with no telling name: spans of this many characters or
 * more, at least this many of them, whose ink width per character agrees
 * within the tolerance — a proportional face varies far more line to line
 */
const PITCH_SPAN_MIN_CHARS = 6
const PITCH_SPANS_MIN = 4
const PITCH_CV_MAX = 0.025
/** monospace advances sit between these shares of the em */
const PITCH_EM_MIN = 0.45
const PITCH_EM_MAX = 0.72
/** two code blocks closer than this many line pitches are one listing */
const JOIN_MAX_PITCHES = 3.2
/** blank lines are restored up to this many in a row */
const MAX_BLANK_LINES = 3

const visibleLength = (text: string): number => text.replace(/\s+/g, '').length

const isMonoSpan = (span: Span): boolean => MONO_FAMILY_RE.test(span.fontFamily)

/** ink width per character of a span, in ems; null when the span is too short to say */
function spanPitchEms(span: Span): number | null {
  const chars = [...span.text.trimEnd()].length
  if (chars < PITCH_SPAN_MIN_CHARS || span.fontSize <= 0) return null
  return (span.box.x1 - span.box.x0) / chars / span.fontSize
}

/** every long span shares one character pitch, a monospace one */
function hasUniformPitch(spans: readonly Span[]): boolean {
  if (spans.some((s) => PROPORTIONAL_FAMILY_RE.test(s.fontFamily))) return false
  const pitches = spans.map(spanPitchEms).filter((p): p is number => p !== null)
  if (pitches.length < PITCH_SPANS_MIN) return false
  const mean = pitches.reduce((a, b) => a + b, 0) / pitches.length
  if (mean < PITCH_EM_MIN || mean > PITCH_EM_MAX) return false
  const variance = pitches.reduce((a, p) => a + (p - mean) ** 2, 0) / pitches.length
  return Math.sqrt(variance) / mean <= PITCH_CV_MAX
}

/** the block is set (almost) entirely in a monospace face */
export function isCodeBlock(block: TextBlock): boolean {
  if (block.lines.length === 0 || block.tocEntry) return false
  if (block.dir === 'rtl') return false
  const spans = block.lines.flatMap((l) => l.spans)
  let total = 0
  let mono = 0
  for (const span of spans) {
    const n = visibleLength(span.text)
    total += n
    if (isMonoSpan(span)) mono += n
  }
  if (total === 0) return false
  if (mono / total >= MONO_SHARE_MIN) return true
  // a lone line is too little evidence for the pitch test: one inline
  // snippet of prose would pass it
  return block.lines.length >= 3 && hasUniformPitch(spans)
}

/** the listing's character advance (pt): the median per-char ink width of its spans */
function charWidthPt(lines: readonly Line[]): number {
  const widths: number[] = []
  let size = 0
  for (const line of lines) {
    for (const span of line.spans) {
      size = Math.max(size, span.fontSize)
      const chars = [...span.text.trimEnd()].length
      if (chars >= 2) widths.push((span.box.x1 - span.box.x0) / chars)
    }
  }
  return median(widths) || size * 0.6 || 6
}

/** line pitch (pt): the median baseline step between consecutive lines */
function linePitchPt(lines: readonly Line[]): number {
  const steps: number[] = []
  const size = median(lines.flatMap((l) => l.spans.map((s) => s.fontSize))) || 10
  for (let i = 1; i < lines.length; i++) {
    const step = lines[i - 1]!.baseline - lines[i]!.baseline
    if (step > 0.5 * size && step < 1.9 * size) steps.push(step)
  }
  return median(steps) || size * 1.2
}

/** an empty line standing for a blank line of the listing */
function blankLine(template: Line, baseline: number): Line {
  const span = template.spans[0]!
  const height = template.box.y1 - template.box.y0
  return {
    spans: [{ ...span, text: ' ', href: undefined, noteRef: undefined }],
    box: {
      x0: template.box.x0,
      x1: template.box.x0,
      y0: baseline - height / 4,
      y1: baseline + (height * 3) / 4,
    },
    baseline,
    endsWithHyphen: false,
    hardBreakBefore: true,
  }
}

/** the listing's lines, each on a line of its own and indented as in the source */
function preformat(block: TextBlock): TextBlock {
  const lines = [...block.lines].sort((a, b) => b.baseline - a.baseline)
  const left = Math.min(...lines.map((l) => l.box.x0))
  const advance = charWidthPt(lines)
  const pitch = linePitchPt(lines)
  const out: Line[] = []
  for (const [i, line] of lines.entries()) {
    if (i > 0) {
      const step = lines[i - 1]!.baseline - line.baseline
      const blanks = Math.min(MAX_BLANK_LINES, Math.max(0, Math.round(step / pitch) - 1))
      for (let k = 1; k <= blanks; k++) {
        out.push(blankLine(line, lines[i - 1]!.baseline - k * pitch))
      }
    }
    const indent = Math.max(0, Math.round((line.box.x0 - left) / advance))
    const [first, ...rest] = line.spans
    if (!first) continue
    out.push({
      ...line,
      spans: [{ ...first, text: ' '.repeat(indent) + first.text.trimStart() }, ...rest],
      endsWithHyphen: false,
      hardBreakBefore: i > 0 ? true : line.hardBreakBefore,
    })
  }
  const shade = commonHighlight(lines)
  const result: TextBlock = {
    ...block,
    lines: out.map((l) => (shade ? { ...l, spans: l.spans.map(dropHighlight(shade)) } : l)),
    align: 'left',
    firstLineIndentPt: 0,
    preformatted: true,
  }
  if (shade) result.shadingFill = shade
  delete result.list
  return result
}

/**
 * The fill every line of the listing sits on (the styling pass reports a
 * plate behind text as a highlight): it shades the whole paragraph instead,
 * gaps and indentation included, as the plate does in the source.
 */
function commonHighlight(lines: readonly Line[]): string | undefined {
  const spans = lines.flatMap((l) => l.spans).filter((s) => visibleLength(s.text) > 0)
  const first = spans[0]?.highlight
  if (!first) return undefined
  return spans.every((s) => s.highlight === first) ? first : undefined
}

const dropHighlight =
  (shade: string) =>
  (span: Span): Span => {
    if (span.highlight !== shade) return span
    const { highlight: _drop, ...rest } = span
    return rest
  }

/** the two blocks are parts of one listing split at a blank line */
function sameListing(above: TextBlock, below: TextBlock): boolean {
  const lines = [...above.lines, ...below.lines]
  const pitch = linePitchPt(lines)
  const gap =
    Math.min(...above.lines.map((l) => l.baseline)) -
    Math.max(...below.lines.map((l) => l.baseline))
  if (gap <= 0 || gap > JOIN_MAX_PITCHES * pitch) return false
  // side by side columns never join; an indented continuation does
  const overlap = Math.min(above.box.x1, below.box.x1) - Math.max(above.box.x0, below.box.x0)
  return overlap > 0
}

/**
 * Reading-order blocks with code listings preformatted: consecutive code
 * blocks that belong to one listing join, and each listing keeps its lines.
 */
export function detectCodeBlocks(blocks: readonly TextBlock[]): TextBlock[] {
  const out: TextBlock[] = []
  let listing: TextBlock | null = null
  for (const block of blocks) {
    if (!isCodeBlock(block)) {
      if (listing) out.push(preformat(listing))
      listing = null
      out.push(block)
    } else if (listing && sameListing(listing, block)) {
      const above: TextBlock = listing
      listing = {
        ...above,
        lines: [...above.lines, ...block.lines],
        box: rectUnionAll([above.box, block.box]),
      }
    } else {
      if (listing) out.push(preformat(listing))
      listing = block
    }
  }
  if (listing) out.push(preformat(listing))
  return out
}

/** a plate encloses its listing within this tolerance (pt) */
const PLATE_TOL_PT = 3
/** fills over this share of the page are page background, not a plate */
const PLATE_MAX_PAGE_SHARE = 0.5
/** near-white fills are paper */
const WHITE_FILL_RE = /^F[EF]F[EF]F[EF]$/i

/**
 * Code listings sitting on a plate (the grey box a listing is printed on)
 * take its colour as paragraph shading. The plate is taller than a text
 * highlight, so the styling pass leaves it in the fill pool, where nothing
 * else would draw it. Returns the plates that became shading.
 */
export function shadeCodeListings(
  blocks: readonly PageBlock[],
  fills: readonly Fill[],
  pageArea: number,
): Set<Fill> {
  const used = new Set<Fill>()
  for (const block of blocks) {
    if (block.kind !== 'text' || !block.preformatted || block.shadingFill) continue
    const { box } = block
    let best: Fill | undefined
    for (const fill of fills) {
      if (fill.alpha !== undefined || WHITE_FILL_RE.test(fill.color)) continue
      const f = fill.box
      const area = (f.x1 - f.x0) * (f.y1 - f.y0)
      if (area > PLATE_MAX_PAGE_SHARE * pageArea) continue
      const encloses =
        f.x0 <= box.x0 + PLATE_TOL_PT &&
        f.x1 >= box.x1 - PLATE_TOL_PT &&
        f.y0 <= box.y0 + PLATE_TOL_PT &&
        f.y1 >= box.y1 - PLATE_TOL_PT
      if (!encloses) continue
      // the tightest plate around the listing is its own
      const bestArea = best ? (best.box.x1 - best.box.x0) * (best.box.y1 - best.box.y0) : Infinity
      if (area < bestArea) best = fill
    }
    if (best) {
      block.shadingFill = best.color.toUpperCase()
      used.add(best)
    }
  }
  return used
}
