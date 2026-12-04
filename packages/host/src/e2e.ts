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
  type: 'normal' | 'separator' | 'submenu' | 'checkbox'
  submenu?: E2eMenuItem[]
  click?: () => void
}

interface E2eSeam {
  menu?: () => E2eMenuItem[]
  send?: (channel: string, ...args: unknown[]) => void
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
