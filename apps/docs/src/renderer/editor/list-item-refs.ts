import type { Node as PmNode } from '@tiptap/pm/model'
import type { ListItemRef } from './numbering'

/** the numbered paragraphs of the document in order, as the list counters take them */
export function listItemRefsOf(doc: PmNode): {
  refs: ListItemRef[]
  nodes: Array<{ pos: number; node: PmNode }>
} {
  const refs: ListItemRef[] = []
  const nodes: Array<{ pos: number; node: PmNode }> = []
  doc.descendants((node, pos) => {
    if (node.type.name === 'docListItem') {
      const deleted =
        !!node.attrs.paraMarkDel ||
        (node.attrs.blockRevision as { kind?: string } | null)?.kind === 'del'
      refs.push({
        numId: (node.attrs.numId as string | null) ?? null,
        ilvl: Number(node.attrs.ilvl) || 0,
        ...(deleted ? { deleted: true } : {}),
      })
      nodes.push({ pos, node })
      return false
    }
    // numbered anchor paragraph of a textbox block: Word keeps it in the
    // sequence, and its stray line shows the marker
    const strayList =
      node.type.name === 'docProtected' ? (node.attrs.strayList as ListItemRef | null) : null
    if (strayList) {
      refs.push({ numId: strayList.numId, ilvl: strayList.ilvl })
      nodes.push({ pos, node })
      return false
    }
    return true
  })
  return { refs, nodes }
}
