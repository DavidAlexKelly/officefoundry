import { writeFileSync } from '@genoffice/host/memfs'
import { setHost, type OfficeHost, type SaveRequest } from '@genoffice/host'
import { beforeEach, describe, expect, it } from 'vitest'
import {
  adoptHostDocument,
  hostUnsynced,
  installFileBridge,
  markRequestedSave,
  saveToHost,
  settleHostSave,
} from '../src/browser/files'

/**
 * A PDF opened from the computer has nothing the page can write back into
 * until the user saves it once. Writes the user did not ask for (a page
 * operation, the flush before Edit in Word, autosave) must not ask where the
 * document goes: they wait in the page's copy, and the document counts as
 * unsaved until a Save the user asked for lands.
 */

const saves: SaveRequest['mode'][] = []
let writable = false

setHost({
  kind: 'local',
  async saveDocument(request: SaveRequest) {
    saves.push(request.mode)
    // like the browser host: a file with no handle can only be saved by asking
    if (request.mode === 'auto' && !writable) return { ok: false, error: 'no-target' }
    writable = true
    return { ok: true, id: 'local/9/report.pdf', name: request.name }
  },
} as unknown as OfficeHost)
installFileBridge()

const bytes = (n: number) => new Uint8Array([0x25, 0x50, 0x44, 0x46, n])

beforeEach(() => {
  saves.length = 0
  writable = false
})

describe('writes to a PDF opened from the computer', () => {
  it('wait in the page until the user saves; then reach the file quietly', async () => {
    const path = adoptHostDocument({
      id: 'local/1/report.pdf',
      name: 'report.pdf',
      bytes: bytes(0),
    })

    // a page operation writes the file: nothing asks, the document is unsaved
    writeFileSync(path, bytes(1))
    expect(await settleHostSave(path)).toEqual({ ok: true })
    expect(saves).toEqual([])
    expect(hostUnsynced(path)).toBe(true)

    // Save with nothing else pending hands the held copy over, asking once
    expect(await saveToHost(path)).toEqual({ ok: true })
    expect(saves).toEqual(['save'])
    expect(hostUnsynced(path)).toBe(false)

    // from then on a write made on its own goes to the file without a question
    writeFileSync(path, bytes(2))
    expect(await settleHostSave(path)).toEqual({ ok: true })
    expect(saves).toEqual(['save', 'auto'])
    expect(hostUnsynced(path)).toBe(false)
  })

  it('a save the user asked for may ask where the document goes', async () => {
    const path = adoptHostDocument({ id: 'local/2/notes.pdf', name: 'notes.pdf', bytes: bytes(0) })
    markRequestedSave(path)
    writeFileSync(path, bytes(1))
    expect(await settleHostSave(path)).toEqual({ ok: true })
    expect(saves).toEqual(['save'])
    expect(hostUnsynced(path)).toBe(false)
  })
})
