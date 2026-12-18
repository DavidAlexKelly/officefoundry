import { describe, it, expect } from 'vitest'
import JSZip from 'jszip'
import { createBlankPptx } from '../src/blank'
import { parseMasterTextStyles } from '../src/placeholder'

describe('blank deck master text styles', () => {
  it("gives title and body placeholders PowerPoint's default sizes", async () => {
    const zip = await JSZip.loadAsync(await createBlankPptx())
    const xml = await zip.file('ppt/slideMasters/slideMaster1.xml')!.async('string')
    const styles = parseMasterTextStyles(xml)
    expect(styles.title?.levels[0]?.fontSize).toBe(44)
    expect(styles.body?.levels.slice(0, 5).map((l) => l?.fontSize)).toEqual([28, 24, 20, 18, 18])
  })
})
