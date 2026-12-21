/**
 * Tell Me (Word's "Tell me what you want to do", Help ▸ Tell Me…, Alt+Q):
 * type a few words, get the commands that match, run one with Enter. The
 * commands are the same catalog Customize Keyboard lists (every menu item plus
 * the ribbon-only ones), so anything the menu bar or the ribbon can do is
 * found here, and running one goes through the one command path.
 */
import type { KeyCommand } from './keybindings'

/** a command as Tell Me lists it: its path ('Format ▸ Font…') is the row's second line */
export type TellMeItem = KeyCommand

/** most rows shown for a query */
export const TELL_ME_MAX = 12
/** most recently run commands kept, shown before anything is typed */
const RECENT_MAX = 6

/**
 * Words people search with that a command's name does not hold ("spacing"
 * for the Paragraph dialog). Matched like the menu path: never shown.
 */
const KEYWORDS: Readonly<Record<string, string>> = {
  'paragraph-dialog': 'spacing line spacing indent indentation alignment before after',
  'font-dialog': 'typeface size color colour underline character spacing',
  'page-setup': 'margins orientation landscape portrait paper size',
  'format-columns': 'newspaper two columns layout',
  'insert-link': 'link url web address',
  'insert-image': 'picture photo image',
  'insert-comment': 'note annotate',
  'insert-footnote-dialog': 'endnote reference',
  'insert-toc': 'contents toc table of contents',
  'insert-symbol': 'character special emoji',
  'tools-spelling': 'spell check grammar proofing',
  'track-changes': 'revisions redline review',
  'word-count': 'statistics characters pages count',
  'export-pdf': 'save as pdf',
  replace: 'find and replace substitute',
  watermark: 'draft confidential background',
  'page-color': 'background',
}

const fold = (text: string) =>
  text
    .normalize('NFKD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[…▸.:]/g, ' ')
    .toLowerCase()

const wordsOf = (text: string) =>
  fold(text)
    .split(/[^\p{L}\p{N}]+/u)
    .filter(Boolean)

/** how a query word meets a label's words: 3 the whole word, 2 a word's start, 1 inside one */
function wordScore(word: string, words: readonly string[]): number {
  let best = 0
  for (const w of words) {
    if (w === word) return 3
    if (w.startsWith(word)) best = Math.max(best, 2)
    else if (word.length >= 3 && w.includes(word)) best = Math.max(best, 1)
  }
  return best
}

/**
 * Score of one command for the query; 0 when it does not match. Every query
 * word must be found in the label or the path; label hits weigh more, and a
 * label that starts with the query comes first.
 */
export function tellMeScore(item: TellMeItem, query: string): number {
  const words = wordsOf(query)
  if (words.length === 0) return 0
  const label = wordsOf(item.label)
  const at = item.id.indexOf(':')
  const path = wordsOf(`${item.path} ${KEYWORDS[at < 0 ? item.id : item.id.slice(0, at)] ?? ''}`)
  let score = 0
  for (const word of words) {
    const inLabel = wordScore(word, label)
    const inPath = inLabel > 0 ? 0 : wordScore(word, path)
    if (inLabel === 0 && inPath === 0) return 0
    score += inLabel * 10 + inPath * 3
  }
  if (fold(item.label).trimStart().startsWith(fold(query).trim())) score += 25
  // shorter labels are the closer match for the same words
  return score - label.length * 0.5
}

/** the commands matching the query, best first */
export function searchCommands(
  items: readonly TellMeItem[],
  query: string,
  max = TELL_ME_MAX,
): TellMeItem[] {
  return items
    .map((item, index) => ({ item, index, score: tellMeScore(item, query) }))
    .filter((hit) => hit.score > 0)
    .sort((a, b) => b.score - a.score || a.index - b.index)
    .slice(0, max)
    .map((hit) => hit.item)
}

/** one entry per command: the menu item wins over a ribbon or shortcut twin with the same label */
export function dedupeCommands(items: readonly TellMeItem[]): TellMeItem[] {
  const seen = new Set<string>()
  const out: TellMeItem[] = []
  for (const item of items) {
    const key = `${item.id}\u0000${fold(item.label).trim()}`
    if (seen.has(item.id) || seen.has(key)) continue
    seen.add(item.id)
    seen.add(key)
    out.push(item)
  }
  return out
}

let recent: string[] = []

/** the commands run from Tell Me, most recent first (this session) */
export function recentCommandIds(): readonly string[] {
  return recent
}

export function noteCommandRun(id: string): void {
  recent = [id, ...recent.filter((other) => other !== id)].slice(0, RECENT_MAX)
}
