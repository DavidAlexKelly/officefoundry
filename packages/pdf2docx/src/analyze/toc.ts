/**
 * TOC-entry detection (P6). Dot-leader lines ("Heading ......... 42") read
 * naturally as one text line, but leaving them as plain paragraphs loses
 * their structure: the literal dots neither survive font substitution nor
 * mark the line as a table-of-contents entry. Detected lines become their
 * own blocks carrying `tocEntry`; the rebuild layer swaps the dots for a
 * right-aligned dot-leader tab and a TOC pStyle.
 *
 * Only unambiguous lines convert: a non-empty title, at least four leader
 * dots (or underscores, as some producers emit), and a trailing
 * arabic/roman page number.
 */
import type { Rect } from '../geometry'
import type { Line, PdfChar, Span, TextBlock } from '../ir'
import { analyzeChars } from './chars'
import { firstStrongDir } from './rtl'
import type { LineUnit } from './units'
import { clusterUnitRows } from './units'

/** title ... leader dots/underscores/dashes ... page number (arabic ≤4 digits
    like the leaderless PAGENUM_UNIT_RE below, so years/zip codes stay out;
    roman ≤6 chars) */
const TOC_LINE_RE = /^(.*?[^\s._\-–—])\s*([.·_\-–—]\s*){4,}\s*([0-9]{1,4}|[ivxlcdm]{1,6})\s*$/i
/** each this many points of extra indent nests the entry one level deeper */
const LEVEL_INDENT_PT = 14
const MAX_TOC_LEVEL = 9

// ── leaderless entries ("ACKNOWLEDGEMENTS        iv") — unit-row based ──
/** a page number unit: bare arabic (≤4 digits, so 1000+ page manuals convert)
    or roman page number. Five digits and up stay rejected (years, zip codes);
    the run-level ascending + right-align checks further screen collisions. */
const PAGENUM_UNIT_RE = /^(?:[0-9]{1,4}|[ivxlcdm]{1,6})$/i
/** at least this many consecutive rows make a leaderless TOC run */
const TOC_RUN_MIN_ROWS = 3
/** page-number right edges must line up within this many ems */
const PAGENUM_ALIGN_TOL_EMS = 1.5
/** rows further apart than this many row heights break the run */
const TOC_ROW_GAP_MAX_RATIO = 2.5

// ── dot-leader index pages (P22 D) ──
/** a run of at least this many dot glyphs (spaces between allowed) is a leader */
const LEADER_RUN_MIN_DOTS = 4
/** pages with at least this many leader lines… */
export const LEADER_PAGE_MIN_LINES = 10
/** …making up at least this share of the page's lines are index pages */
export const LEADER_PAGE_MIN_SHARE = 0.3

/**
 * The char sequence contains a dot-leader ENTRY: a run of dots followed by a
 * number ("entry .... 28"). The trailing number is load-bearing — dotted
 * fill-in lines on forms ("Name: ......") must not read as index entries.
 */
export function hasDotLeaderRun(chars: readonly PdfChar[]): boolean {
  let run = 0
  let armed = false
  let i = 0
  while (i < chars.length) {
    const c = chars[i]!
    if (
      c.text === '.' ||
      c.text === '·' ||
      c.text === '_' ||
      c.text === '-' ||
      c.text === '–' ||
      c.text === '—'
    ) {
      run++
      if (run >= LEADER_RUN_MIN_DOTS) armed = true
      i++
    } else if (c.text === ' ' || c.code === 0x20) {
      i++
    } else if (armed && c.text >= '0' && c.text <= '9') {
      // Possible arabic page number ("Intro .... 28"): gather the digits and
      // accept them only when they run to the end of the line, mirroring the
      // anchored TOC_LINE_RE — a mid-line year ("Intro .... 12 apples") must
      // not read as an index entry. Capped at 4 digits like PAGENUM_UNIT_RE.
      let j = i
      while (j < chars.length && chars[j]!.text >= '0' && chars[j]!.text <= '9') j++
      const restBlank = chars.slice(j).every((d) => d.text === ' ' || d.code === 0x20)
      if (restBlank && j - i >= 1 && j - i <= 4) return true
      run = 0
      armed = false
      i = j
    } else if (armed && /[ivxlcdm]/i.test(c.text)) {
      // Possible roman page number (front-matter entries like "Intro .... iv"):
      // gather the whole trailing token and accept it only when it runs to the
      // end of the line, mirroring the anchored TOC_LINE_RE.
      let j = i
      while (j < chars.length && /[0-9a-zA-Z]/.test(chars[j]!.text)) j++
      const token = chars
        .slice(i, j)
        .map((d) => d.text)
        .join('')
      const restBlank = chars.slice(j).every((d) => d.text === ' ' || d.code === 0x20)
      if (restBlank && /^(?:[0-9]{1,4}|[ivxlcdm]{1,6})$/i.test(token)) return true
      run = 0
      armed = false
      i = j
    } else {
      run = 0
      armed = false
      i++
    }
  }
  return false
}

/** split one line's spans at a text offset (span boundaries preserved) */
function spansBefore(spans: readonly Span[], end: number): Span[] {
  const out: Span[] = []
  let at = 0
  for (const span of spans) {
    const take = Math.min(span.text.length, Math.max(0, end - at))
    if (take > 0) {
      const text = span.text.slice(0, take).replace(/\s+$/u, '')
      if (text.length > 0) out.push({ ...span, text })
    }
    at += span.text.length
    if (at >= end) break
  }
  return out
}

/** a detected entry: title spans only; dots and number move to `tocEntry` */
function tocBlockOf(line: Line, src: TextBlock, level: number, pageNumber: string): TextBlock {
  const text = line.spans.map((s) => s.text).join('')
  const m = TOC_LINE_RE.exec(text)!
  const titleEnd = m[1]!.length
  const spans = spansBefore(line.spans, titleEnd)
  const titled: Line = { ...line, spans: spans.length > 0 ? spans : line.spans }
  return {
    kind: 'text',
    lines: [titled],
    box: line.box,
    align: 'left',
    firstLineIndentPt: 0,
    dir: firstStrongDir([titled]),
    tocEntry: { level, pageNumber },
  }
}

const romanRank = (s: string): number => {
  const one: Record<string, number> = { i: 1, v: 5, x: 10, l: 50, c: 100, d: 500, m: 1000 }
  let total = 0
  const t = s.toLowerCase()
  for (let i = 0; i < t.length; i++) {
    const cur = one[t[i]!] ?? 0
    const next = one[t[i + 1] ?? ''] ?? 0
    total += cur < next ? -cur : cur
  }
  return total
}

interface TocRowCand {
  units: LineUnit[]
  box: LineUnit['box']
  /** trailing page-number unit */
  num: LineUnit
  roman: boolean
  value: number
}

export interface DetectedTocRows {
  blocks: TextBlock[]
  /** units that stay in the regular flow */
  remainingUnits: LineUnit[]
}

/**
 * Leaderless TOC entries: runs of ≥3 consecutive rows whose LAST unit is a
 * bare page number, right edges aligned, values not decreasing (roman front
 * matter may precede arabic chapters). Detected rows leave the flow as
 * TOC-entry blocks; anything else stays put — miss rather than misfire.
 */
export function detectTocRows(units: readonly LineUnit[]): DetectedTocRows {
  const rows = clusterUnitRows(units)
  const cands: Array<TocRowCand | null> = rows.map((row) => {
    if (row.units.length < 2) return null
    const num = row.units[row.units.length - 1]!
    const text = num.chars
      .map((c) => c.text)
      .join('')
      .trim()
    if (!PAGENUM_UNIT_RE.test(text)) return null
    const roman = /^[ivxlcdm]+$/i.test(text) && !/^\d+$/.test(text)
    return {
      units: row.units,
      box: row.box,
      num,
      roman,
      value: roman ? romanRank(text) : parseInt(text, 10),
    }
  })

  const blocks: TextBlock[] = []
  const consumed = new Set<LineUnit>()
  const acceptRun = (run: TocRowCand[]): void => {
    if (run.length < TOC_RUN_MIN_ROWS) return
    const em = run[0]!.num.fontSize || 12
    const rights = run.map((c) => c.num.box.x1)
    if (Math.max(...rights) - Math.min(...rights) > PAGENUM_ALIGN_TOL_EMS * em) return
    // roman front matter first, then arabic; each part non-decreasing
    let sawArabic = false
    let prev = -1
    for (const c of run) {
      if (c.roman && sawArabic) return
      if (!c.roman && !sawArabic) {
        sawArabic = true
        prev = -1
      }
      if (c.value < prev) return
      prev = c.value
    }
    const minX0 = Math.min(...run.map((c) => c.box.x0))
    for (const c of run) {
      const titleChars = c.units.slice(0, -1).flatMap((u) => u.chars)
      const lines = analyzeChars(titleChars)
      if (lines.length === 0) continue
      const level = Math.min(
        MAX_TOC_LEVEL,
        1 + Math.max(0, Math.floor((c.box.x0 - minX0) / LEVEL_INDENT_PT)),
      )
      blocks.push({
        kind: 'text',
        lines,
        box: c.box,
        align: 'left',
        firstLineIndentPt: 0,
        dir: firstStrongDir(lines),
        tocEntry: {
          level,
          pageNumber: c.num.chars
            .map((ch) => ch.text)
            .join('')
            .trim(),
        },
      })
      for (const u of c.units) consumed.add(u)
    }
  }
  let run: TocRowCand[] = []
  const close = (): void => {
    acceptRun(run)
    run = []
  }
  for (let i = 0; i < rows.length; i++) {
    const cand = cands[i]
    if (!cand) {
      close()
      continue
    }
    const prev = run[run.length - 1]
    if (prev) {
      const gap = prev.box.y0 - cand.box.y1
      if (gap > TOC_ROW_GAP_MAX_RATIO * Math.max(prev.box.y1 - prev.box.y0, 1)) close()
    }
    run.push(cand)
  }
  close()
  return { blocks, remainingUnits: units.filter((u) => !consumed.has(u)) }
}

/**
 * Split dot-leader lines out of a column's blocks into TOC-entry blocks.
 * Non-matching lines pass through grouped as before.
 */
export function detectTocBlocks(blocks: TextBlock[]): TextBlock[] {
  const matches = new Map<Line, { title: string; pageNumber: string }>()
  for (const block of blocks) {
    if (block.list || block.preformatted) continue
    for (const line of block.lines) {
      const m = TOC_LINE_RE.exec(line.spans.map((s) => s.text).join(''))
      if (m) matches.set(line, { title: m[1]!, pageNumber: m[3]! })
    }
  }
  if (matches.size === 0) return blocks

  // nesting from indentation relative to the leftmost entry
  const minX0 = Math.min(...[...matches.keys()].map((l) => l.box.x0))
  const levelOf = (line: Line): number =>
    Math.min(MAX_TOC_LEVEL, 1 + Math.max(0, Math.floor((line.box.x0 - minX0) / LEVEL_INDENT_PT)))

  const out: TextBlock[] = []
  for (const block of blocks) {
    if (!block.lines.some((l) => matches.has(l))) {
      out.push(block)
      continue
    }
    let plain: Line[] = []
    const flush = (): void => {
      if (plain.length > 0) {
        out.push({
          ...block,
          lines: plain,
          box: plain
            .map((l) => l.box)
            .reduce((a, b) => ({
              x0: Math.min(a.x0, b.x0),
              y0: Math.min(a.y0, b.y0),
              x1: Math.max(a.x1, b.x1),
              y1: Math.max(a.y1, b.y1),
            })),
        })
      }
      plain = []
    }
    for (const line of block.lines) {
      const m = matches.get(line)
      if (m) {
        flush()
        out.push(tocBlockOf(line, block, levelOf(line), m.pageNumber))
      } else {
        plain.push(line)
      }
    }
    flush()
  }
  return joinWrappedTitles(out)
}

/** a wrapped title's first row sits at most this many line heights above its entry */
const WRAPPED_TITLE_GAP_LINES = 0.8
/** …starting within this many points of the entry's left edge */
const WRAPPED_TITLE_ALIGN_PT = 2

/**
 * A long contents title wraps: its first row ("3.2 Produce a CONOPS, Planning
 * Map,") stands alone with no number, the second carries the leader and the
 * number. Rebuilt apart, the first row is a stray paragraph; joined, the
 * entry wraps in Word wherever the column needs.
 */
function joinWrappedTitles(blocks: TextBlock[]): TextBlock[] {
  const out: TextBlock[] = []
  for (const block of blocks) {
    const prev = out[out.length - 1]
    const entry = block.tocEntry
    if (
      prev &&
      entry &&
      !prev.tocEntry &&
      !prev.list &&
      !prev.preformatted &&
      prev.lines.length <= 2 &&
      Math.abs(prev.box.x0 - block.box.x0) <= WRAPPED_TITLE_ALIGN_PT
    ) {
      const lineH = Math.max(block.box.y1 - block.box.y0, 1)
      const gap = prev.box.y0 - block.box.y1
      const prevText = prev.lines
        .map((l) => l.spans.map((sp) => sp.text).join(''))
        .join(' ')
        .trim()
      if (gap >= -1 && gap <= WRAPPED_TITLE_GAP_LINES * lineH && !/\d$/.test(prevText)) {
        out[out.length - 1] = {
          ...block,
          // the source's break stays: the number keeps its room on the last row
          lines: [...prev.lines, ...block.lines.map((l) => ({ ...l, hardBreakBefore: true }))],
          box: {
            x0: Math.min(prev.box.x0, block.box.x0),
            y0: Math.min(prev.box.y0, block.box.y0),
            x1: Math.max(prev.box.x1, block.box.x1),
            y1: Math.max(prev.box.y1, block.box.y1),
          },
        }
        continue
      }
    }
    out.push(block)
  }
  return out
}

// ── bar headings on a contents page (rulebook "1.0 OVERVIEW      3") ──
// Chapter rows set on a filled bar carry their page number at the bar's far
// end with no leader. Left as two units, the gap between title and number
// reads as a column gutter: the column sweep closes a section where that
// gutter ends and the two real contents columns fuse into one. Taken
// together, a bar's units are one TOC entry whose number right-aligns.

/** a bar holds the unit when the unit's box sits inside it, give or take (pt) */
const BAR_INSIDE_TOL_PT = 2
/** a bar is at most this many text rows tall (a wrapped chapter title) */
const BAR_MAX_ROWS = 3
/** pages with at least this many dot-leader entries are contents pages */
const BAR_TOC_MIN_LEADER_LINES = 3
/** title and number sit at least this many ems apart */
const BAR_NUMBER_GAP_EMS = 2

const insideBar = (box: Rect, bar: Rect): boolean =>
  box.x0 >= bar.x0 - BAR_INSIDE_TOL_PT &&
  box.x1 <= bar.x1 + BAR_INSIDE_TOL_PT &&
  box.y0 >= bar.y0 - BAR_INSIDE_TOL_PT &&
  box.y1 <= bar.y1 + BAR_INSIDE_TOL_PT

export interface DetectedBarEntries {
  blocks: TextBlock[]
  remainingUnits: LineUnit[]
}

/**
 * Contents headings set on filled bars: on a page with dot-leader entries, a
 * bar whose units end in a bare page number, set well apart from the title,
 * becomes one leaderless TOC entry (title lines + number).
 */
export function detectBarTocEntries(
  units: readonly LineUnit[],
  bars: readonly Rect[],
  leaderLineCount: number,
): DetectedBarEntries {
  if (leaderLineCount < BAR_TOC_MIN_LEADER_LINES || bars.length === 0) {
    return { blocks: [], remainingUnits: [...units] }
  }
  const consumed = new Set<LineUnit>()
  const found: { bar: Rect; title: LineUnit[]; num: LineUnit }[] = []
  for (const bar of bars) {
    const held = units.filter((u) => !consumed.has(u) && insideBar(u.box, bar))
    if (held.length < 2) continue
    const rows = clusterUnitRows(held)
    if (rows.length > BAR_MAX_ROWS) continue
    const lastRow = rows[rows.length - 1]!
    if (lastRow.units.length < 2) continue
    const num = lastRow.units[lastRow.units.length - 1]!
    const numText = num.chars
      .map((c) => c.text)
      .join('')
      .trim()
    if (!PAGENUM_UNIT_RE.test(numText)) continue
    const title = held.filter((u) => u !== num)
    const titleRight = Math.max(...lastRow.units.filter((u) => u !== num).map((u) => u.box.x1))
    if (num.box.x0 - titleRight < BAR_NUMBER_GAP_EMS * Math.max(num.fontSize, 1)) continue
    found.push({ bar, title, num })
    for (const u of held) consumed.add(u)
  }
  if (found.length === 0) return { blocks: [], remainingUnits: [...units] }

  const blocks: TextBlock[] = []
  for (const { title, num } of found) {
    const lines = analyzeChars(
      [...title]
        .sort((a, b) => b.baseline - a.baseline || a.box.x0 - b.box.x0)
        .flatMap((u) => u.chars),
    )
    if (lines.length === 0) continue
    // a wrapped chapter title keeps the source's break, so the number stays
    // on the last row with it ("4.0 SETTING UP THE FE / COUNTERS   11")
    for (const line of lines.slice(1)) line.hardBreakBefore = true
    const box = [...title, num]
      .map((u) => u.box)
      .reduce((a, b) => ({
        x0: Math.min(a.x0, b.x0),
        y0: Math.min(a.y0, b.y0),
        x1: Math.max(a.x1, b.x1),
        y1: Math.max(a.y1, b.y1),
      }))
    blocks.push({
      kind: 'text',
      lines,
      box,
      align: 'left',
      firstLineIndentPt: 0,
      dir: firstStrongDir(lines),
      // chapter rows: the top level (bars sit in several page columns, so
      // an x-derived level would nest the right column's chapters)
      tocEntry: {
        level: 1,
        pageNumber: num.chars
          .map((c) => c.text)
          .join('')
          .trim(),
        leader: 'none',
      },
    })
  }
  return { blocks, remainingUnits: units.filter((u) => !consumed.has(u)) }
}
