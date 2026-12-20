import { describe, expect, it } from 'vitest'
import { NUDGE_PX, NUDGE_SHIFT_PX, nudgeOf } from '../src/renderer/editor/object-nudge'

const key = (
  k: string,
  mods: Partial<Record<'shiftKey' | 'altKey' | 'ctrlKey' | 'metaKey', boolean>> = {},
) => ({
  key: k,
  shiftKey: false,
  altKey: false,
  ctrlKey: false,
  metaKey: false,
  ...mods,
})

describe('arrow keys nudge the selected objects', () => {
  it('moves one px a press, ten with Shift', () => {
    expect(nudgeOf(key('ArrowLeft'))).toEqual([-NUDGE_PX, 0])
    expect(nudgeOf(key('ArrowRight'))).toEqual([NUDGE_PX, 0])
    expect(nudgeOf(key('ArrowUp'))).toEqual([0, -NUDGE_PX])
    expect(nudgeOf(key('ArrowDown', { shiftKey: true }))).toEqual([0, NUDGE_SHIFT_PX])
    expect(NUDGE_PX).toBe(1)
    expect(NUDGE_SHIFT_PX).toBe(10)
  })

  it('leaves other keys and modified arrows alone', () => {
    expect(nudgeOf(key('a'))).toBeNull()
    expect(nudgeOf(key('ArrowLeft', { ctrlKey: true }))).toBeNull()
    expect(nudgeOf(key('ArrowLeft', { altKey: true }))).toBeNull()
    expect(nudgeOf(key('ArrowLeft', { metaKey: true }))).toBeNull()
  })
})
