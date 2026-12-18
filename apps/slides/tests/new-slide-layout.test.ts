import { describe, expect, it } from 'vitest'
import {
  createBlankPptx,
  ensureBuiltinLayout,
  insertSlideWithLayout,
  openPptx,
} from '@genoffice/pptx-engine'
import { newSlideLayoutPath } from '../src/main/new-slide-layout'

async function deck() {
  const opened = await openPptx(await createBlankPptx())
  const title = ensureBuiltinLayout(opened.archive, opened.deck.size, 'titleSlide')!
  const content = ensureBuiltinLayout(opened.archive, opened.deck.size, 'titleContent')!
  const section = ensureBuiltinLayout(opened.archive, opened.deck.size, 'sectionHeader')!
  return { opened, title, content, section }
}

describe('New Slide layout', () => {
  it('keeps a blank slide blank', async () => {
    const { opened } = await deck()
    expect(newSlideLayoutPath(opened, 0)).toBeUndefined()
  })

  it('follows a Title Slide with Title and Content', async () => {
    const { opened, title, content } = await deck()
    insertSlideWithLayout(opened, 0, title)
    expect(newSlideLayoutPath(opened, 1)).toBe(content)
  })

  it("reuses any other slide's layout", async () => {
    const { opened, section } = await deck()
    insertSlideWithLayout(opened, 0, section)
    expect(newSlideLayoutPath(opened, 1)).toBe(section)
  })
})
