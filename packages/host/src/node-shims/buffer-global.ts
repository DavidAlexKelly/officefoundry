/**
 * The engines shared with the desktop build were written for Node and use
 * Buffer freely; in the browser a standards-based polyfill stands in. Import
 * this module first in every entry (page and worker), before any engine code.
 */
import { Buffer } from 'buffer'

const g = globalThis as { Buffer?: unknown; global?: unknown }
g.Buffer ??= Buffer
g.global ??= globalThis
