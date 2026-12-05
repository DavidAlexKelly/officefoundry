/**
 * Print a self-contained HTML document with the browser's print dialog, from
 * a hidden frame in this page. Slide printing and PDF export both land here:
 * the browser's dialog offers "Save as PDF", which is how the page makes a PDF.
 */
import { printHtmlForTests } from '@genoffice/host/e2e'

export async function printHtmlInPage(html: string): Promise<void> {
  if (await printHtmlForTests(html)) return
  const frame = document.createElement('iframe')
  frame.setAttribute('aria-hidden', 'true')
  // the printed document is built from file content: no scripts or forms run
  // in it and it cannot navigate; same-origin so this page can wait on it and print
  frame.setAttribute('sandbox', 'allow-same-origin allow-modals')
  frame.style.cssText =
    'position:fixed;right:0;bottom:0;width:0;height:0;border:0;visibility:hidden'
  document.body.append(frame)
  try {
    await new Promise<void>((resolve) => {
      frame.addEventListener('load', () => resolve(), { once: true })
      frame.srcdoc = html
    })
    const doc = frame.contentDocument
    const win = frame.contentWindow
    if (!doc || !win) throw new Error('The print frame did not load.')
    // pictures and fonts first, or the dialog previews blank pages
    await Promise.all(
      [...doc.images].map((img) =>
        img.complete
          ? null
          : new Promise((done) => {
              img.addEventListener('load', done)
              img.addEventListener('error', done)
            }),
      ),
    )
    await doc.fonts?.ready
    await new Promise<void>((resolve) => {
      win.addEventListener('afterprint', () => resolve(), { once: true })
      win.focus()
      win.print()
      // browsers without afterprint, or whose print() blocks until closed
      setTimeout(resolve, 1000)
    })
  } finally {
    setTimeout(() => frame.remove(), 1000)
  }
}
