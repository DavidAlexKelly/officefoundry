import type { Editor } from '@tiptap/core'
import { Plugin, PluginKey } from '@tiptap/pm/state'
import { selectedObjectUnits } from './object-multi-select'
import { shiftSelectedObjects } from './object-align'

/** document px an arrow press moves the selected objects; Shift moves them this much further */
export const NUDGE_PX = 1
export const NUDGE_SHIFT_PX = 10

const STEPS: Record<string, [number, number]> = {
  ArrowLeft: [-1, 0],
  ArrowRight: [1, 0],
  ArrowUp: [0, -1],
  ArrowDown: [0, 1],
}

/** how far an arrow key moves the selected objects, document px; null for any other key */
export function nudgeOf(
  event: Pick<KeyboardEvent, 'key' | 'shiftKey' | 'altKey' | 'ctrlKey' | 'metaKey'>,
): [number, number] | null {
  const step = STEPS[event.key]
  if (!step || event.altKey || event.ctrlKey || event.metaKey) return null
  const by = event.shiftKey ? NUDGE_SHIFT_PX : NUDGE_PX
  return [step[0] * by, step[1] * by]
}

/**
 * Arrow keys nudge the selected floating objects (shapes, text boxes,
 * pictures, a drawing among those of its paragraph): one px a press, ten with
 * Shift, each press its own undo step. With no object selected the keys move
 * the caret as ever.
 */
export function objectNudgePlugin(editor: Editor): Plugin {
  return new Plugin({
    key: new PluginKey('objectNudge'),
    props: {
      handleKeyDown(view, event) {
        const by = nudgeOf(event)
        if (!by || !view.editable) return false
        if (selectedObjectUnits(view.state).length === 0) return false
        shiftSelectedObjects(editor, by[0], by[1])
        // the press is the object's either way: it must not walk the caret off it
        return true
      },
    },
  })
}
