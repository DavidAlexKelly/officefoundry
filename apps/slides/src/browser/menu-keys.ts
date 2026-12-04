/**
 * The desktop menu bar's accelerators, in the page: a chord listed for a
 * command in shared/commands.ts reaches the renderer as that menu command,
 * exactly as Electron's menu sent it (`slides:menu`, viaKey true). Keys the
 * page already handled (preventDefault) and the clipboard and undo chords the
 * renderer's own keyboard handling owns are left alone.
 */
import { COMMANDS, acceleratorFor, type CommandId } from '../shared/commands'
import { webContents } from './electron'

const OWNED_BY_RENDERER = new Set<CommandId>(['undo', 'redo', 'cut', 'copy', 'paste'])

interface Chord {
  mod: boolean
  ctrl: boolean
  shift: boolean
  alt: boolean
  key: string
}

function parse(accelerator: string, mac: boolean): Chord | null {
  const parts = accelerator.split('+')
  const key = parts.pop()?.toLowerCase()
  if (!key) return null
  const chord: Chord = { mod: false, ctrl: false, shift: false, alt: false, key }
  for (const part of parts) {
    if (part === 'CmdOrCtrl' || part === (mac ? 'Cmd' : 'Ctrl')) chord.mod = true
    else if (part === 'Ctrl') chord.ctrl = true
    else if (part === 'Cmd') return null // a Mac-only chord off a Mac
    else if (part === 'Shift') chord.shift = true
    else if (part === 'Alt') chord.alt = true
  }
  return chord
}

function matches(chord: Chord, e: KeyboardEvent, mac: boolean): boolean {
  const mod = mac ? e.metaKey : e.ctrlKey
  const ctrl = mac ? e.ctrlKey : false
  if (chord.mod !== mod || chord.ctrl !== ctrl || chord.shift !== e.shiftKey || chord.alt !== e.altKey) return false
  const key = e.key.toLowerCase()
  if (key === chord.key) return true
  // Shift changes e.key for digits and punctuation: compare the physical key too
  if (/^[0-9]$/.test(chord.key)) return e.code === `Digit${chord.key}`
  if (chord.key === '=') return e.code === 'Equal'
  if (chord.key === '-') return e.code === 'Minus'
  if (chord.key === "'") return e.code === 'Quote'
  return false
}

export function installMenuKeys(): void {
  const mac = /mac/i.test(navigator.platform)
  const table: Array<[Chord, CommandId]> = []
  for (const id of Object.keys(COMMANDS) as CommandId[]) {
    if (OWNED_BY_RENDERER.has(id)) continue
    const accelerator = acceleratorFor(id, mac)
    const chord = accelerator ? parse(accelerator, mac) : null
    if (chord) table.push([chord, id])
  }
  window.addEventListener('keydown', (e) => {
    if (e.defaultPrevented || e.repeat) return
    const hit = table.find(([chord]) => matches(chord, e, mac))
    if (!hit) return
    e.preventDefault()
    webContents.fromId(1)?.send('slides:menu', hit[1], undefined, true)
  })
}
