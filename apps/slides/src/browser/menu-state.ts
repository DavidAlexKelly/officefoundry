import { toCommandMenuState, type CommandMenuState } from '../shared/commands'

/**
 * The checked and greyed-out commands the editor last reported
 * (`slides:command-state`). The desktop build fed them to the native menu bar;
 * the page's own menu bar reads them here.
 */
let current: CommandMenuState = { checked: [], disabled: [] }
const listeners = new Set<(state: CommandMenuState) => void>()

export function reportCommandState(value: unknown): void {
  current = toCommandMenuState(value)
  for (const listener of listeners) listener(current)
}

export function onCommandState(listener: (state: CommandMenuState) => void): () => void {
  listeners.add(listener)
  listener(current)
  return () => listeners.delete(listener)
}
