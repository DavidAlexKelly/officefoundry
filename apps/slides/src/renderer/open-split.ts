import { getHost } from '@genoffice/host'

/**
 * File ▸ Open comes as two items, Foundry's documents and the computer's
 * files, only where the host keeps documents of its own (a Foundry deployment).
 */
export function splitsOpen(): boolean {
  return getHost().kind === 'foundry'
}
