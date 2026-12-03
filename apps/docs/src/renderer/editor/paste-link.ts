/**
 * Edit > Paste Special > Paste link. A copy made in a saved document leaves a
 * token on the clipboard beside its content; the document itself remembers
 * the copied range. Pasting the link asks that document, through the main
 * process, to bookmark the range, and puts the content in as the result of a
 * LINK field naming the file and the bookmark, which Edit > Links lists and
 * updates. Nothing about the file travels on the clipboard.
 */
import type { Editor } from '@tiptap/core'
import { LINK_SOURCE_PREFIX, wordLinkInstruction } from '@genoffice/docx-engine'
import { collectBookmarks } from './cross-reference'
import { insertAsLinkResult } from './link-fields'
import { pastePayload, type ClipboardPayload } from './paste-actions'

const TOKEN = /<meta\b[^>]*\bname="genoffice-link"[^>]*\bcontent="([\w-]+)"/i
const MARK = 'docRangeBookmark'

/** the token a copy made in a document of this app left in the clipboard markup */
export const linkTokenOf = (html: string): string | null => TOKEN.exec(html)?.[1] ?? null

interface Copied {
  token: string
  from: number
  to: number
  /** the bookmark the range was given, once a link was pasted from it */
  bookmark?: string
}

/** the next free name for the range a link is pasted from */
function freeLinkName(editor: Editor): string {
  const taken = new Set(collectBookmarks(editor.state.doc, true).map((b) => b.name))
  editor.state.doc.descendants((node) => {
    for (const mark of node.marks) if (mark.type.name === MARK) taken.add(String(mark.attrs.name))
    return true
  })
  let n = 1
  while (taken.has(`${LINK_SOURCE_PREFIX}${n}`)) n++
  return `${LINK_SOURCE_PREFIX}${n}`
}

/**
 * Paste Link between documents needs the source document open beside the
 * target (the desktop app brokered that between its windows). A browser tab
 * holds one document, so copies are not offered as link sources and Paste Link
 * is unavailable; Edit ▸ Links still updates links a document already has.
 */
export function offerCopiesAsLinkSource(_editor: Editor, _hasFile: () => boolean): () => void {
  return () => undefined
}

/** whether what is on the clipboard can be pasted as a link: never, in the browser */
export async function canPasteLink(_payload: ClipboardPayload): Promise<boolean> {
  return false
}

export async function pasteLink(
  _editor: Editor,
  _payload: ClipboardPayload,
  _plain: boolean,
): Promise<boolean> {
  return false
}
