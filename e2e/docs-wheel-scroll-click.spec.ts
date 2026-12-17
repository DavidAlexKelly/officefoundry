/**
 * Wheel scrolling raises a hit shield over the document so the browser's
 * per-step hover hit tests stop at it (editor/wheel-scroll-hit.ts). It must
 * never get in the way: once the pointer moves, a click lands in the
 * document and places the caret where it was clicked.
 */
import { test, expect } from '@playwright/test'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

test('a click right after wheel scrolling places the caret in the document', async () => {
  test.setTimeout(120_000)
  const launched = await launchShell({ onboardingSeen: true, videoDir: 'docs-wheel-scroll-click' })
  const { app, page } = launched
  try {
    await page.locator('.quick-card').first().click()
    const editor = await waitForPageWithUrl(app, '://docs/')
    const docPage = editor.locator('.doc-page[contenteditable="true"]')
    await docPage.waitFor()
    await docPage.click()
    // enough paragraphs to scroll through
    for (let i = 0; i < 60; i++) await editor.keyboard.type(`Line ${i}\n`)
    await editor.keyboard.press('ControlOrMeta+Home')
    const scroller = editor.locator('.editor-scroll')
    const box = (await scroller.boundingBox())!
    await editor.mouse.move(box.x + box.width / 2, box.y + box.height / 2)
    for (let i = 0; i < 4; i++) await editor.mouse.wheel(0, 200)
    // the shield is up while the wheel drives the scroller
    await expect(scroller).toHaveClass(/doc-wheel-scrolling/)
    expect(
      await editor.evaluate(
        ([x, y]) => document.elementFromPoint(x, y)?.className ?? '',
        [box.x + box.width / 2, box.y + box.height / 2],
      ),
    ).toContain('doc-wheel-shield')
    // moving the pointer drops it at once: the click reaches the paragraph
    const line = editor.locator('.doc-page p', { hasText: /^Line 30$/ })
    const r = (await line.boundingBox())!
    await editor.mouse.move(r.x + 2, r.y + r.height / 2, { steps: 2 })
    await expect(scroller).not.toHaveClass(/doc-wheel-scrolling/)
    await editor.mouse.click(r.x + 2, r.y + r.height / 2)
    await editor.keyboard.type('X')
    await expect(editor.locator('.doc-page p', { hasText: /^XLine 30$/ })).toHaveCount(1)
  } finally {
    await closeAndSaveVideo(launched, 'docs-wheel-scroll-click')
  }
})
