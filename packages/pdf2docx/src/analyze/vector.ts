/**
 * Vector-illustration region detection (P4): the paths shape normalization
 * ignores (curves, diagonals, non-rect fills) are exactly what charts, logos
 * and diagrams are made of. Dense clusters of such subpaths over text-sparse
 * areas become regions the EXTRACTION layer rasterizes via PDFium (replacing
 * the OpenCV step of the reference implementation). Pure geometry — the
 * caller does the rendering.
 */
import type { Rect } from '../geometry'
import { approxEq, bboxOfPoints, median, rectArea, rectUnion } from '../geometry'
import type { PdfChar, RawPath, RawSubpath } from '../ir'
import { rectOfSubpath } from './shapes'

/** subpath bboxes within this distance (pt) cluster into one region */
const ART_CLUSTER_TOL_PT = 10
/** clusters with fewer art subpaths are stray decorations, not illustrations */
const ART_MIN_SUBPATHS = 6
/** minimum region size (pt) */
const ART_MIN_DIM_PT = 24
/** char-ink share of the region area above this = text region, leave it alone */
const ART_TEXT_DENSITY_MAX = 0.15
/**
 * regions holding at most this many chars skip the density gate (P10 C): a
 * lone display glyph on a stamp/seal fills the region's area without being
 * running text — the density gate exists to protect paragraphs, not monograms
 */
const ART_MONOGRAM_MAX_CHARS = 2
/** padding around the final region (pt) so hairlines at the edge survive */
const ART_PAD_PT = 2
/** same tolerance as shape normalization uses for axis-aligned checks */
const AXIS_TOL = 0.5

// ── running-text veto (P5): magazine-style pages decorate whole text areas
// with curves (card corners, blob backgrounds); the ink-density gate alone
// misses them because generous padding dilutes the density. A candidate
// containing paragraphs of body-size text must never be rasterized. ──

/** this many body-size text lines inside a candidate region veto it */
export const ART_VETO_MIN_LINES = 3
/** a veto line needs at least this many visible characters */
const VETO_LINE_MIN_CHARS = 6
/** ... spanning at least this width (pt) — rules out chart tick labels */
const VETO_LINE_MIN_WIDTH_PT = 60
/** chars at or above this share of the page's dominant font size are "body" */
const VETO_BODY_SIZE_RATIO = 0.75
/**
 * …but never below this absolute size (pt): on a diagram-only page the
 * dominant font IS the annotation font (GEO5 reports: 4.5pt callouts), and a
 * relative-only threshold reads scattered chart labels as body paragraphs —
 * real running text is not set at 4-6pt
 */
const VETO_ABS_MIN_FONT_PT = 6.5

/** count body-size text lines (grouped by baseline) inside a region */
function bodyTextLineCount(
  visibleChars: readonly PdfChar[],
  region: Rect,
  pageBodySize: number,
): number {
  const rows = new Map<number, { count: number; x0: number; x1: number }>()
  const bodyMin = Math.max(VETO_BODY_SIZE_RATIO * pageBodySize, VETO_ABS_MIN_FONT_PT)
  for (const c of visibleChars) {
    if (c.fontSize < bodyMin) continue
    if (!centerInside(c.box, region)) continue
    // quantize the baseline to half the font size so one visual line = one bucket
    const key = Math.round(c.originY / Math.max(1, pageBodySize / 2))
    const row = rows.get(key)
    if (row) {
      row.count++
      row.x0 = Math.min(row.x0, c.box.x0)
      row.x1 = Math.max(row.x1, c.box.x1)
    } else {
      rows.set(key, { count: 1, x0: c.box.x0, x1: c.box.x1 })
    }
  }
  let lines = 0
  for (const row of rows.values()) {
    if (row.count >= VETO_LINE_MIN_CHARS && row.x1 - row.x0 >= VETO_LINE_MIN_WIDTH_PT) lines++
  }
  return lines
}

const bboxOfSubpath = (sub: RawSubpath): Rect | null =>
  sub.points.length === 0 ? null : bboxOfPoints(sub.points)

/** a subpath the P2 normalization cannot represent (the raw material of vector art) */
function isArtSubpath(path: RawPath, sub: RawSubpath): boolean {
  if (sub.hasCurves) return true
  if (rectOfSubpath(sub)) return false
  if (path.filled) return true // non-rect filled polygon
  // stroked polyline: art when any segment is diagonal
  const pts = sub.closed && sub.points.length > 2 ? [...sub.points, sub.points[0]!] : sub.points
  for (let i = 1; i < pts.length; i++) {
    const a = pts[i - 1]!
    const b = pts[i]!
    if (!approxEq(a.x, b.x, AXIS_TOL) && !approxEq(a.y, b.y, AXIS_TOL)) return true
  }
  return false
}

const touches = (a: Rect, b: Rect, tol: number): boolean =>
  a.x0 <= b.x1 + tol && b.x0 <= a.x1 + tol && a.y0 <= b.y1 + tol && b.y0 <= a.y1 + tol

/** union-find clustering of rects by proximity */
function clusterRects(boxes: readonly Rect[], tol: number): Rect[][] {
  const parent = boxes.map((_, i) => i)
  const find = (i: number): number => {
    while (parent[i] !== i) {
      parent[i] = parent[parent[i]!]!
      i = parent[i]!
    }
    return i
  }
  for (let i = 0; i < boxes.length; i++) {
    for (let j = i + 1; j < boxes.length; j++) {
      if (touches(boxes[i]!, boxes[j]!, tol)) {
        const ri = find(i)
        const rj = find(j)
        if (ri !== rj) parent[rj] = ri
      }
    }
  }
  const byRoot = new Map<number, Rect[]>()
  for (let i = 0; i < boxes.length; i++) {
    const root = find(i)
    let list = byRoot.get(root)
    if (!list) byRoot.set(root, (list = []))
    list.push(boxes[i]!)
  }
  return [...byRoot.values()]
}

const centerInside = (r: Rect, region: Rect): boolean => {
  const cx = (r.x0 + r.x1) / 2
  const cy = (r.y0 + r.y1) / 2
  return cx >= region.x0 && cx <= region.x1 && cy >= region.y0 && cy <= region.y1
}

/**
 * Detect vector-illustration regions on a page. Returns page-space rects the
 * caller should rasterize; text and paths inside them are covered by the
 * bitmap and must be dropped from normal extraction.
 */
export function detectVectorRegions(
  paths: readonly RawPath[],
  chars: readonly PdfChar[],
  pageRect: Rect,
): Rect[] {
  const artBoxes: Rect[] = []
  const allBoxes: Rect[] = []
  for (const path of paths) {
    if (!path.filled && !path.stroked) continue
    for (const sub of path.subpaths) {
      const box = bboxOfSubpath(sub)
      if (!box) continue
      allBoxes.push(box)
      if (isArtSubpath(path, sub)) artBoxes.push(box)
    }
  }
  if (artBoxes.length < ART_MIN_SUBPATHS) return []

  const visibleChars = chars.filter((c) => !c.isGenerated && c.code > 0x20)
  const pageBodySize = median(visibleChars.map((c) => c.fontSize)) || 12

  /** density + running-text gates; null = the candidate must not be rasterized */
  const admit = (candidate: Rect): Rect | null => {
    if (
      candidate.x1 - candidate.x0 < ART_MIN_DIM_PT ||
      candidate.y1 - candidate.y0 < ART_MIN_DIM_PT
    )
      return null
    // text-density gate: paragraphs decorated by a curve are NOT illustrations
    const area = rectArea(candidate)
    if (area <= 0) return null
    let charInk = 0
    let charCount = 0
    for (const c of visibleChars) {
      if (centerInside(c.box, candidate)) {
        charInk += rectArea(c.box)
        charCount++
      }
    }
    if (charCount > ART_MONOGRAM_MAX_CHARS && charInk / area > ART_TEXT_DENSITY_MAX) return null
    // running-text veto: body paragraphs inside the box → not an illustration
    if (bodyTextLineCount(visibleChars, candidate, pageBodySize) >= ART_VETO_MIN_LINES) return null
    return candidate
  }

  const regions: Rect[] = []
  for (const cluster of clusterRects(artBoxes, ART_CLUSTER_TOL_PT)) {
    if (cluster.length < ART_MIN_SUBPATHS) continue
    const base = cluster.reduce(rectUnion)
    let region = base

    // pull in the illustration's axis-aligned furniture (chart axes, frames):
    // any subpath box centered inside the region extends it; run twice so the
    // frame the first pass absorbed can pull its own overhang in
    for (let pass = 0; pass < 2; pass++) {
      for (const box of allBoxes) {
        if (centerInside(box, region)) region = rectUnion(region, box)
      }
    }

    // when the grown region fails (usually the running-text veto after the
    // furniture absorption swallowed a text area), fall back to the bare art
    // cluster; if that still contains paragraphs, the text pipeline wins and
    // nothing is rasterized here
    const admitted = admit(region) ?? (region !== base ? admit(base) : null)
    if (!admitted) continue

    regions.push({
      x0: Math.max(pageRect.x0, admitted.x0 - ART_PAD_PT),
      y0: Math.max(pageRect.y0, admitted.y0 - ART_PAD_PT),
      x1: Math.min(pageRect.x1, admitted.x1 + ART_PAD_PT),
      y1: Math.min(pageRect.y1, admitted.y1 + ART_PAD_PT),
    })
  }

  // merge regions that grew into each other
  const merged: Rect[] = []
  for (const cluster of clusterRects(regions, 0)) {
    merged.push(cluster.reduce(rectUnion))
  }
  return merged
}

// ── flowcharts (rulebook "action sub-phase breakdown") ──
// A flowchart is labelled boxes joined by arrows. Its boxes are plain rect
// fills, which the art detector above leaves to shape normalization, and its
// arrowheads sit a box apart, so they never cluster; its labels are body-size
// text, which trips the running-text veto. Rebuilt as flow text the labels
// scatter across the column and the boxes land as anchored slabs over them.
// Detected here as nodes plus connectors, it rasterizes as one picture, the
// way the page shows it.

/** a node box is at least this wide and tall (pt)… */
const NODE_MIN_W_PT = 30
const NODE_MIN_H_PT = 10
/** …at most this tall (pt) and this share of the page width (heading bars are wider) */
const NODE_MAX_H_PT = 90
const NODE_MAX_PAGE_W = 0.5
/** a connector stroke is at most this thick across (pt) */
const CONNECTOR_MAX_THICK_PT = 2
/** an arrowhead is at most this big (pt) */
const ARROWHEAD_MAX_PT = 24
/** nodes and connectors within this distance (pt) belong to one chart */
const FLOW_CLUSTER_TOL_PT = 12
/** a chart has at least this many nodes… */
const FLOW_MIN_NODES = 4
/** …and at least this many arrowheads or curved connectors */
const FLOW_MIN_ARROWS = 3
/** short labels this close (pt) to the chart join it */
const FLOW_LABEL_TOL_PT = 10
/** a label line holds at most this many chars (side notes, row titles) */
const FLOW_LABEL_MAX_CHARS = 40
/** this many stacked wide lines outside every node are a paragraph → veto */
const FLOW_PARAGRAPH_MIN_LINES = 3
const FLOW_PARAGRAPH_MIN_WIDTH_PT = 120
/** a chart never covers more than this share of the page */
const FLOW_MAX_PAGE_SHARE = 0.75

interface TextRow {
  box: Rect
  count: number
  fontSize: number
}

/** visible chars grouped into baseline rows (gaps over 2 em split a row) */
function textRows(chars: readonly PdfChar[]): TextRow[] {
  const sorted = [...chars].sort((a, b) => b.originY - a.originY || a.box.x0 - b.box.x0)
  const rows: TextRow[] = []
  let open: (TextRow & { y: number; lastX: number }) | null = null
  for (const c of sorted) {
    const fs = Math.max(c.fontSize, 1)
    if (open && Math.abs(open.y - c.originY) <= 0.3 * fs && c.box.x0 - open.lastX <= 2 * fs) {
      open.box = rectUnion(open.box, c.box)
      open.count++
      open.lastX = Math.max(open.lastX, c.box.x1)
      continue
    }
    if (open) rows.push(open)
    open = { box: c.box, count: 1, fontSize: fs, y: c.originY, lastX: c.box.x1 }
  }
  if (open) rows.push(open)
  return rows.map(({ box, count, fontSize }) => ({ box, count, fontSize }))
}

/**
 * Flowchart regions: clusters of node boxes and connectors (arrowheads,
 * curved arrows, thin lines) with enough of both, grown by the short labels
 * around them. Returns page-space rects to rasterize.
 */
export function detectFlowchartRegions(
  paths: readonly RawPath[],
  chars: readonly PdfChar[],
  pageRect: Rect,
): Rect[] {
  const pageW = pageRect.x1 - pageRect.x0
  const nodes: Rect[] = []
  const parts: { box: Rect; node: boolean; arrow: boolean }[] = []
  for (const path of paths) {
    if (!path.filled && !path.stroked) continue
    for (const sub of path.subpaths) {
      const box = bboxOfSubpath(sub)
      if (!box) continue
      const w = box.x1 - box.x0
      const h = box.y1 - box.y0
      const rect = rectOfSubpath(sub)
      if (rect && path.filled) {
        if (
          w >= NODE_MIN_W_PT &&
          h >= NODE_MIN_H_PT &&
          h <= NODE_MAX_H_PT &&
          w <= NODE_MAX_PAGE_W * pageW
        ) {
          nodes.push(box)
          parts.push({ box, node: true, arrow: false })
        } else if (Math.max(w, h) <= ARROWHEAD_MAX_PT) {
          parts.push({ box, node: false, arrow: false })
        }
        continue
      }
      const small = Math.max(w, h) <= ARROWHEAD_MAX_PT
      if (path.filled && !rect && small) {
        parts.push({ box, node: false, arrow: true }) // arrowhead
      } else if (sub.hasCurves && path.stroked && !path.filled) {
        parts.push({ box, node: false, arrow: true }) // curved connector
      } else if (path.stroked && Math.min(w, h) <= CONNECTOR_MAX_THICK_PT) {
        parts.push({ box, node: false, arrow: false }) // straight connector
      }
    }
  }
  if (nodes.length < FLOW_MIN_NODES) return []

  const visible = chars.filter((c) => !c.isGenerated && c.code > 0x20)
  const rows = textRows(visible)
  const regions: Rect[] = []
  const byBox = new Map(parts.map((p) => [p.box, p]))
  for (const cluster of clusterRects(
    parts.map((p) => p.box),
    FLOW_CLUSTER_TOL_PT,
  )) {
    const members = cluster.map((b) => byBox.get(b)!)
    const clusterNodes = members.filter((p) => p.node).map((p) => p.box)
    if (clusterNodes.length < FLOW_MIN_NODES) continue
    if (members.filter((p) => p.arrow).length < FLOW_MIN_ARROWS) continue
    let region = cluster.reduce(rectUnion)

    // labels: short rows touching the chart (row titles, side notes)
    const inNode = (r: Rect): boolean => clusterNodes.some((n) => centerInside(r, n))
    for (let pass = 0; pass < 2; pass++) {
      for (const row of rows) {
        if (row.count > FLOW_LABEL_MAX_CHARS) continue
        if (touches(row.box, region, FLOW_LABEL_TOL_PT)) region = rectUnion(region, row.box)
      }
    }
    if (rectArea(region) > FLOW_MAX_PAGE_SHARE * rectArea(pageRect)) continue

    // running-text veto: stacked wide rows outside every node are a paragraph
    const loose = rows
      .filter(
        (r) =>
          centerInside(r.box, region) &&
          !inNode(r.box) &&
          r.box.x1 - r.box.x0 >= FLOW_PARAGRAPH_MIN_WIDTH_PT,
      )
      .sort((a, b) => b.box.y1 - a.box.y1)
    let run = loose.length > 0 ? 1 : 0
    let paragraph = false
    for (let i = 1; i < loose.length; i++) {
      const pitch = loose[i - 1]!.box.y0 - loose[i]!.box.y1
      run = pitch <= 0.8 * loose[i]!.fontSize ? run + 1 : 1
      if (run >= FLOW_PARAGRAPH_MIN_LINES) paragraph = true
    }
    if (paragraph) continue

    regions.push({
      x0: Math.max(pageRect.x0, region.x0 - ART_PAD_PT),
      y0: Math.max(pageRect.y0, region.y0 - ART_PAD_PT),
      x1: Math.min(pageRect.x1, region.x1 + ART_PAD_PT),
      y1: Math.min(pageRect.y1, region.y1 + ART_PAD_PT),
    })
  }
  return regions
}

/** union regions that overlap or touch (art and chart detections can meet) */
export function mergeRegions(regions: readonly Rect[]): Rect[] {
  if (regions.length < 2) return [...regions]
  let current = [...regions]
  for (;;) {
    const next = clusterRects(current, 0).map((c) => c.reduce(rectUnion))
    if (next.length === current.length) return next
    current = next
  }
}
