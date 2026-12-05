/**
 * The seam the end-to-end suite (e2e/) drives the editors through, in place
 * of the desktop build's main process: the application menu and the messages
 * the main process sent to a window.
 *
 * Nothing is exposed unless the page was loaded by the suite, which defines
 * `window.GENOFFICE_E2E` before any of the page's own scripts run. A script
 * able to do that already runs in the page, so the seam gives it nothing new.
 */

/** an application-menu item as the suite reads it: the shape of Electron's MenuItem */
export interface E2eMenuItem {
  label: string
  enabled: boolean
  checked?: boolean
  accelerator?: string
  type: 'normal' | 'separator' | 'submenu' | 'checkbox'
  submenu?: E2eMenuItem[]
  click?: () => void
}

interface E2eSeam {
  menu?: () => E2eMenuItem[]
  send?: (channel: string, ...args: unknown[]) => void
  downloaded?: (name: string) => Promise<unknown>
  printPdf?: (name: string) => Promise<string | null>
  printHtml?: (html: string) => Promise<unknown>
}

function seam(): E2eSeam | null {
  if (typeof window === 'undefined') return null
  const value = (window as { GENOFFICE_E2E?: unknown }).GENOFFICE_E2E
  return value && typeof value === 'object' ? (value as E2eSeam) : null
}

/** under the suite: the page's menu bar, as Electron's application menu */
export function exposeMenuForTests(menu: () => E2eMenuItem[]): void {
  const target = seam()
  if (target) target.menu = menu
}

/** under the suite: what a main-process `webContents.send(channel, ...args)` did */
export function exposeSendForTests(send: (channel: string, ...args: unknown[]) => void): void {
  const target = seam()
  if (target) target.send = send
}

/**
 * Under the suite: wait until the suite has stored the download of `name` the
 * page just started, so an export resolves once its file exists, as a desktop
 * export resolved once its file was written. Nothing to wait for otherwise.
 */
export async function downloadSettledForTests(name: string): Promise<void> {
  const downloaded = seam()?.downloaded
  if (typeof downloaded !== 'function') return
  try {
    await downloaded(name)
  } catch {
    // the suite's own failure shows in the spec
  }
}

/**
 * Under the suite: the page's print job saved as a PDF, as the print dialog's
 * Save as PDF would (the suite prints the page with its print styles and
 * stores the file). Resolves the saved file's name, null when the suite's
 * save dialog was canceled, and undefined outside the suite.
 */
export async function printPdfForTests(name: string): Promise<string | null | undefined> {
  const printPdf = seam()?.printPdf
  if (typeof printPdf !== 'function') return undefined
  return printPdf(name)
}

/**
 * Under the suite: a document the page would print, handed to the suite in
 * place of the browser's print dialog (which a test cannot answer), as the
 * desktop build's hidden print window was. True when the suite took it.
 */
export async function printHtmlForTests(html: string): Promise<boolean> {
  const take = seam()?.printHtml
  if (typeof take !== 'function') return false
  await take(html)
  return true
}
