import { listSlideLayouts, type OpenedPptx } from '@genoffice/pptx-engine'

/**
 * The layout PowerPoint's New Slide (Ctrl+M) gives the slide after `sourceIndex`:
 * the source slide's own layout, except that a Title Slide is followed by the
 * same master's Title and Content. Undefined when that layout has no
 * placeholders to fill (a blank layout), so the caller inserts an empty slide.
 */
export function newSlideLayoutPath(opened: OpenedPptx, sourceIndex: number): string | undefined {
  const source = opened.deck.slides[sourceIndex]?.layoutPath
  if (!source) return undefined
  const layouts = listSlideLayouts(opened.archive)
  const current = layouts.find((l) => l.path === source)
  if (!current) return undefined
  let next = current
  if (current.layoutType === 'title') {
    const masterOf = (path: string) =>
      [...opened.archive.readRels(path).values()].find((r) => r.type.endsWith('/slideMaster'))
        ?.target
    const master = masterOf(current.path)
    next =
      layouts.find(
        (l) => l.layoutType === 'obj' && l.placeholders.length > 0 && masterOf(l.path) === master,
      ) ?? current
  }
  return next.placeholders.length > 0 ? next.path : undefined
}
